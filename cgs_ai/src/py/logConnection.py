"""
=====================================================================
  Program Name  : logConnection.py
  Author        : Manuel Figallo
  Purpose       : Log the network connections to the SAS Object Spawner
                  port (default 8591) once per interval into a CSV time
                  series, to find WHEN an Enterprise Guide connection
                  disappears (idle timeout, network event or outage).
  Version       : 1.0beta
  Created       : 2026-12-24
  Last Modified : 2026-12-24

  Dependencies:
    Standard library only (socket, subprocess, csv). No psutil: the
    toolkit stays stdlib-only so it runs in a locked-down sandbox.

  Description:
    Python twin of src/ps/logConnection.ps1 and src/sas/logConnection.sas.
    It runs in either of two places:
      SERVER mode (default) - run it on the SAS compute server. Logs every
        client connected to the local port, optionally only client_ip.
        This is what the SAS macro does.
      CLIENT mode (server_host given) - run it on your own PC. Logs the
        PC's connections to that server's port AND whether the server port
        answers (ServerReachable).

    Reading the output: a connection that disappears while ServerReachable
    stays True points to an idle timeout on the path; ServerReachable False
    points to the network or the server. A sample with no connection is
    written as State=none, so a gap in the series is visible rather than
    being an absent row.

    HOW CONNECTIONS ARE READ. PowerShell has Get-NetTCPConnection; Python
    has no stdlib equivalent, so this reads whatever the platform offers:
      Windows - "netstat -ano -p TCP", parsed.
      Linux   - /proc/net/tcp and /proc/net/tcp6, parsed.
    Both yield the same three fields, so the CSV is identical either way.
    A platform with neither is reported as a configuration error rather
    than silently logging zero connections, which would look exactly like
    a real outage.

  Input Parameters (required first):
    output_file_path (REQUIRED, str) - CSV to append to; created with a
                       header if absent, so repeated runs extend one series.
    port             (optional, int, default 8591) - the Object Spawner port.
    interval_seconds (optional, int, default 60)   - seconds between samples.
    duration_minutes (optional, int, default 60)   - how long to sample for.
    client_ip        (optional, str) - SERVER mode: log only this client.
    server_host      (optional, str) - CLIENT mode: the server to watch.

  Output columns: Time, State, RemoteAddress, RemotePort, ServerReachable
    Time is local time, ISO 8601. ServerReachable is blank in SERVER mode.

  Usage:
      python logConnection.py --output-file-path C:\\logs\\spawner.csv ^
          --port 8591 --interval-seconds 60 --duration-minutes 120
=====================================================================
"""

from __future__ import annotations

import argparse
import platform
import re
import socket
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

_HERE = Path(__file__).resolve()
if str(_HERE.parent.parent.parent) not in sys.path:
    sys.path.insert(0, str(_HERE.parent.parent.parent))

from src.utils.helpers import ensureParent          # noqa: E402
from src.utils.logger import logError, logInfo      # noqa: E402

__version__ = "1.0beta"

#: Matches $script:Header in the PowerShell twin, column for column.
HEADER = "Time,State,RemoteAddress,RemotePort,ServerReachable"

#: Default SAS Object Spawner port.
DEFAULT_PORT = 8591

EXIT_OK, EXIT_CONFIG_ERROR, EXIT_IO_ERROR = 0, 2, 3

#: /proc/net/tcp state codes -> the names Get-NetTCPConnection reports, so
#: a CSV collected on Linux reads the same as one collected on Windows.
PROC_STATES = {
    "01": "Established", "02": "SynSent", "03": "SynReceived",
    "04": "FinWait1", "05": "FinWait2", "06": "TimeWait", "07": "Closed",
    "08": "CloseWait", "09": "LastAck", "0A": "Listen", "0B": "Closing",
}


def testTcpPort(Hostname: str = "", Port: int = DEFAULT_PORT,
                TimeoutMs: int = 5000) -> bool:
    """Can this machine open a TCP connection to Hostname:Port?

    Args:
        Hostname (str)  - server name or IP.
        Port (int)      - TCP port.
        TimeoutMs (int) - give up after this long (default 5000).

    Returns:
        bool - True when the port accepts a connection.

    Raises:
        Nothing. A refused port, an unknown name and a timeout are all
        "not reachable", which is the column's meaning; raising here would
        end the sampling run that exists to observe the failure.
    """
    if not Hostname:
        return False
    try:
        with socket.create_connection((Hostname, int(Port)),
                                      timeout=max(TimeoutMs, 1) / 1000.0):
            return True
    except (OSError, ValueError, socket.gaierror):
        return False


def _parseProcNet(path: Path) -> List[Dict[str, Any]]:
    """Parse one of /proc/net/tcp, /proc/net/tcp6 into connection rows."""
    rows: List[Dict[str, Any]] = []
    try:
        lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    except OSError:
        return rows
    for line in lines[1:]:                      # first line is the header
        fields = line.split()
        if len(fields) < 4:
            continue
        try:
            localHex, remoteHex, stateHex = fields[1], fields[2], fields[3]
            localPort = int(localHex.rsplit(":", 1)[1], 16)
            remoteRaw, remotePortHex = remoteHex.rsplit(":", 1)
            remotePort = int(remotePortHex, 16)
        except (IndexError, ValueError):
            continue
        rows.append({
            "LocalPort": localPort,
            "RemoteAddress": _hexToAddress(remoteRaw),
            "RemotePort": remotePort,
            "State": PROC_STATES.get(stateHex.upper(), stateHex),
        })
    return rows


def _hexToAddress(raw: str) -> str:
    """Convert /proc/net little-endian hex to a dotted or colon address."""
    if len(raw) == 8:                           # IPv4
        octets = [int(raw[index:index + 2], 16) for index in (6, 4, 2, 0)]
        return ".".join(str(octet) for octet in octets)
    if len(raw) == 32:                          # IPv6
        groups = [raw[index:index + 8] for index in range(0, 32, 8)]
        words: List[str] = []
        for group in groups:
            # Each 32-bit group is little-endian within itself.
            reordered = "".join(group[index:index + 2]
                                for index in (6, 4, 2, 0))
            words.extend([reordered[0:4], reordered[4:8]])
        try:
            return socket.inet_ntop(
                socket.AF_INET6,
                bytes.fromhex("".join(words)))
        except (OSError, ValueError):
            return ":".join(words)
    return raw


def _parseNetstat(text: str) -> List[Dict[str, Any]]:
    """Parse `netstat -ano -p TCP` output into connection rows."""
    rows: List[Dict[str, Any]] = []
    for line in text.splitlines():
        fields = line.split()
        # TCP  <local>  <foreign>  <state>  <pid>
        if len(fields) < 4 or fields[0].upper() != "TCP":
            continue
        try:
            localPort = int(fields[1].rsplit(":", 1)[1])
            remoteAddress, _, remotePortText = fields[2].rpartition(":")
            remotePort = int(remotePortText)
        except (IndexError, ValueError):
            continue
        rows.append({
            "LocalPort": localPort,
            "RemoteAddress": remoteAddress.strip("[]"),
            "RemotePort": remotePort,
            "State": fields[3],
        })
    return rows


def readConnections(port: int = DEFAULT_PORT, client_ip: str = "",
                    server_host: str = "") -> List[Dict[str, Any]]:
    """TCP connections on `port`, filtered for SERVER or CLIENT mode.

    Args:
        port (int)        - the port of interest.
        client_ip (str)   - SERVER mode: keep only this remote address.
        server_host (str) - CLIENT mode: keep only connections whose remote
                            address is one of this host's addresses.

    Returns:
        list[dict] with State, RemoteAddress and RemotePort. May be empty,
        which is a real observation (nobody is connected), not an error.

    Raises:
        RuntimeError - the platform offers no way to list connections.
    """
    system = platform.system()
    if system == "Windows":
        try:
            completed = subprocess.run(["netstat", "-ano", "-p", "TCP"],
                                       capture_output=True, text=True,
                                       timeout=30, check=False)
        except (OSError, subprocess.SubprocessError) as exc:
            raise RuntimeError(f"could not run netstat: {exc}") from exc
        found = _parseNetstat(completed.stdout)
    else:
        procTcp = Path("/proc/net/tcp")
        if not procTcp.is_file():
            raise RuntimeError(
                "no way to list TCP connections on this platform "
                f"({system}): /proc/net/tcp is absent and netstat is "
                "Windows-only here")
        found = _parseProcNet(procTcp) + _parseProcNet(Path("/proc/net/tcp6"))

    if server_host:
        try:
            targets = {entry[4][0] for entry in
                       socket.getaddrinfo(server_host, None)}
        except socket.gaierror:
            targets = {server_host}
        return [row for row in found
                if row["RemotePort"] == port and row["RemoteAddress"] in targets]
    if client_ip:
        return [row for row in found
                if row["LocalPort"] == port and row["RemoteAddress"] == client_ip]
    return [row for row in found if row["LocalPort"] == port]


def logConnection(output_file_path: str = "", port: int = DEFAULT_PORT,
                  interval_seconds: int = 60, duration_minutes: int = 60,
                  client_ip: str = "", server_host: str = "",
                  Samples: Optional[int] = None) -> Dict[str, Any]:
    """Sample the port on an interval and append each sample to a CSV.

    Args:
        output_file_path (str) - REQUIRED. CSV to append to; it is created
                       with a header when absent, so repeat runs extend one
                       series rather than starting a new one.
        port (int)             - the Object Spawner port (default 8591).
        interval_seconds (int) - seconds between samples (default 60).
        duration_minutes (int) - total sampling time (default 60).
        client_ip (str)        - SERVER mode: log only this client.
        server_host (str)      - CLIENT mode: the server to watch; turns the
                       ServerReachable column on.
        Samples (int)          - override the computed sample count. Present
                       for tests, which cannot wait out a 60-minute run;
                       the PowerShell twin has no equivalent because its
                       loop count is derived the same way.

    Returns:
        dict with OutputFilePath, Mode, Samples, RowsWritten and Port.

    Raises:
        ValueError    - a required parameter is missing, or an interval or
                        duration below 1.
        RuntimeError  - the platform cannot list TCP connections.
        OSError       - the output file cannot be written.

    Use in claims processing:
        Evidence for an Enterprise Guide session-drop ticket: run it on the
        client overnight and the CSV shows the minute the connection went
        and whether the server was still answering at the time.
    """
    if not output_file_path or not str(output_file_path).strip():
        raise ValueError("required parameter 'output_file_path' is missing or empty")
    if int(interval_seconds) < 1 or int(duration_minutes) < 1:
        raise ValueError("interval_seconds and duration_minutes must be 1 or more")

    mode = "CLIENT" if server_host else "SERVER"
    sampleCount = (int(Samples) if Samples is not None
                   else int(duration_minutes) * 60 // int(interval_seconds))
    if sampleCount < 1:
        raise ValueError(
            f"duration_minutes={duration_minutes} at interval_seconds="
            f"{interval_seconds} gives no samples at all; raise the duration")

    target = Path(output_file_path)
    ensureParent(str(target))
    if not target.exists():
        target.write_text(HEADER + "\n", encoding="utf-8")

    logInfo(f"logConnection {mode} mode, port {port}, {sampleCount} sample(s) "
            f"every {interval_seconds}s -> {target}")

    rowsWritten = 0
    for index in range(1, sampleCount + 1):
        stamp = datetime.now().isoformat(timespec="seconds")
        reachable = str(testTcpPort(server_host, port)) if server_host else ""
        connections = readConnections(port=port, client_ip=client_ip,
                                      server_host=server_host)
        if connections:
            lines = [f"{stamp},{row['State']},{row['RemoteAddress']},"
                     f"{row['RemotePort']},{reachable}" for row in connections]
        else:
            # A sample with no connection is still a sample: without this
            # row a drop is an absent line, indistinguishable from the
            # script having stopped.
            lines = [f"{stamp},none,,,{reachable}"]
        with target.open("a", encoding="utf-8") as handle:
            handle.write("\n".join(lines) + "\n")
        rowsWritten += len(lines)
        if index < sampleCount:
            time.sleep(int(interval_seconds))

    logInfo(f"logConnection finished. Samples written: {sampleCount}. "
            f"Output: {target}")
    return {"OutputFilePath": str(target), "Mode": mode,
            "Samples": sampleCount, "RowsWritten": rowsWritten, "Port": port}


def buildArgParser() -> argparse.ArgumentParser:
    """Command line for the SAS wrapper (engine=py uses --hyphenated flags)."""
    parser = argparse.ArgumentParser(
        prog="logConnection.py",
        description="Log connections to the SAS Object Spawner port into a "
                    "CSV time series.")
    parser.add_argument("--output-file-path", default="")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT)
    parser.add_argument("--interval-seconds", type=int, default=60)
    parser.add_argument("--duration-minutes", type=int, default=60)
    parser.add_argument("--client-ip", default="",
                        help="SERVER mode: log only this client address")
    parser.add_argument("--server-host", default="",
                        help="CLIENT mode: the server to watch; enables the "
                             "ServerReachable column")
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    """Parse the command line and sample. Returns 0, 2 or 3 as an exit code."""
    args = buildArgParser().parse_args(argv)
    try:
        logConnection(
            output_file_path=args.output_file_path,
            port=args.port,
            interval_seconds=args.interval_seconds,
            duration_minutes=args.duration_minutes,
            client_ip=args.client_ip,
            server_host=args.server_host,
        )
    except ValueError as exc:
        logError(f"invalid parameter: {exc}")
        return EXIT_CONFIG_ERROR
    except RuntimeError as exc:
        logError(str(exc))
        return EXIT_CONFIG_ERROR
    except OSError as exc:
        logError(f"cannot write {args.output_file_path}: {exc}")
        return EXIT_IO_ERROR
    return EXIT_OK


if __name__ == "__main__":
    sys.exit(main())
