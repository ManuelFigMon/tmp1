/*=====================================================================
  Program Name : Examples_cgs_ai.sas
  Author       : Manuel Figallo
  Purpose      : Example calls for every cgs_ai SAS wrapper macro.
  Version      : 1.0beta
  Created      : 2026-08-26

  HOW TO USE
    1. Edit the two %INCLUDE paths below.
    2. Optionally override PS_FOLDER_PATH / PYTHON_FOLDER_PATH.
    3. Un-comment ONE example and submit.

  Every example is commented out (%* ... ;) so submitting the whole file
  does nothing by accident. Add debug=1 to any call to build and print the
  command WITHOUT executing it -- the safe way to try a new call.
=====================================================================*/

%include "\\A70admed.com\r1\CGS\DEPTS\Nashville\GSIT\7_DataAnalytics\007_DataMart\DMW\UNIT\code\cgs_ai\src\sas\cgsCore.sas";
%include "\\A70admed.com\r1\CGS\DEPTS\Nashville\GSIT\7_DataAnalytics\007_DataMart\DMW\UNIT\code\cgs_ai\src\sas\cgsFunctions.sas";
%include "\\A70admed.com\r1\CGS\DEPTS\Nashville\GSIT\7_DataAnalytics\007_DataMart\DMW\UNIT\code\cgs_ai\src\sas\logConnection.sas";
%include "\\A70admed.com\r1\CGS\DEPTS\Nashville\GSIT\7_DataAnalytics\007_DataMart\DMW\UNIT\code\cgs_ai\src\sas\logEGProcess.sas";

/* Optional per-run overrides */
%*let PS_FOLDER_PATH     = \\a70admed.com\R1\...\cgs_ai\src\ps\;
%*let PYTHON_FOLDER_PATH = \\a70admed.com\R1\...\cgs_ai\src\py\;
%*let PYTHON_EXE         = C:\code\python\cgs_ai\.venv\Scripts\python.exe;


/* --- A. scanFileSystem: HHH Old_logs + DME Logs, metrics to Excel ------- */
%*
%scanFileSystem(
  input_folder_root=%str(\\A70admed.com\r1\CGS\APPS\SAS\UNIT\SAS_G\SAS\Manuel\data\logs\UNIT\HHH\Old_Programs\Old_logs;\\A70admed.com\r1\CGS\APPS\SAS\UNIT\SAS_G\SAS\Manuel\data\logs\UNIT\DME\Logs),
  extract_keyword=%str(real time;cpu time),
  output_file_path=\\A70admed.com\r1\CGS\DEPTS\Nashville\GSIT\7_DataAnalytics\007_DataMart\DMW\UNIT\code\cgs_ai\data\scan_ps_test5.csv,
  metric_profile=sas_log
);
*;

/* --- B. Same scan, wider context and the 2nd numeric token -------------- */
%*
%scanFileSystem(
  input_folder_root=%str(\\A70admed.com\r1\...\UNIT\DME\Logs),
  extract_keyword=%str(ERROR;WARNING),
  output_file_path=\\...\cgs_ai\data\errors.csv,
  lines_above=10, lines_below=10, numeric_token_after=2
);
*;

/* --- C. Same call, Python engine instead of PowerShell ------------------ */
%*
%scanFileSystem(
  input_folder_root=%str(\\A70admed.com\r1\...\UNIT\DME\Logs),
  extract_keyword=%str(real time),
  output_file_path=\\...\cgs_ai\data\scan_py.csv,
  engine=py
);
*;

/* --- D. runSQLServerQuery ---------------------------------------------- */
%*
%runSQLServerQuery(
  SQL_Statement=%str(select top 100 * from dbo.Claims),
  LOB_Catalog=DataMartKYA,
  OutputCsvPath=\\...\cgs_ai\data\claims_top100.csv
);
*;

/* --- E. formatCSV: styled corporate report ----------------------------- */
%*
%formatCSV(
  InputCsvPath=\\...\cgs_ai\data\scan_ps_test5.csv,
  OutputExcelPath=\\...\cgs_ai\data\scan_report.xlsx,
  FormatType=corporate
);
*;

/* --- F. downloadBulkFiles: CMS comment attachments --------------------- */
%*
%downloadBulkFiles(
  InputCsvPath=\\...\cgs_ai\data\comments.csv,
  OutputFolder=\\...\cgs_ai\data\attachments,
  LinkColumn=attachmentLinks
);
*;

/* --- G. sendEmail ------------------------------------------------------ */
%*
%sendEmail(
  To=%str(ops@example.com;analyst@example.com),
  From=cgs_ai@example.com,
  Subject=%str(Scan complete),
  Body=%str(The nightly scan finished successfully.)
);
*;

/* --- G2. sendEmail, corporate look, body declared first ----------------- */
/* Build the body into a macro variable BEFORE the call, so the layout is
   readable and can be reviewed on its own.

   %nrstr protects the & and % that HTML entities use -- &copy; would
   otherwise be read as a macro variable reference. It masks the semicolons
   and the embedded commas too, so neither ends the %let early nor splits
   the %sendEmail argument list. Nothing inside it resolves, so write the
   values literally rather than referring to other macro variables.

   HTML attributes are written with SINGLE quotes: the body travels inside a
   double-quoted command line argument, and a double quote would end it.     */
%*
%let CGS_BODY = %nrstr(<div style='font-family:Calibri,Segoe UI,Arial,sans-serif;font-size:11pt;color:#1F2937'>
<p>Dear Al,</p>
<p>The Issue Log of DB Tables is done. The nightly scan finished successfully.</p>
<p>You can review the detailed report here:</p>
<p style='font-family:Consolas,monospace;font-size:10pt'>
\\A70admed.com\r1\CGS\DEPTS\Nashville\GSIT\7_DataAnalytics\007_DataMart\DMW\UNIT\code\cgs_ai\data</p>
<p>Regards,</p>
<p style='margin-bottom:18px'>
Manuel A. Figallo | Statistical Programmer IV and Analyst | CGS<br>
26 Century Blvd., Ste NT600<br>
Nashville, TN 37214-3685<br>
email: manuel.figallo@cgsadmin.com</p>
<hr style='border:none;border-top:1px solid #D1D5DB'>
<div style='text-align:center;font-size:8pt;color:#6B7280'>
Confidential, unpublished property of CGS Administrators, LLC. Do not duplicate or distribute.<br>
Use and distribution limited solely to authorized personnel.<br>
&copy; 2026 Copyright, CGS Administrators, LLC.</div>
</div>);

%sendEmail(
  To=%str(Al Cordoba <al.cordoba@cgsadmin.com>),
  From=%str(Manuel Figallo <manuel.figallo@cgsadmin.com>),
  Subject=%str(Issue Log of DB Tables - Scan complete),
  Body=%superq(CGS_BODY),
  Html=true,
  Urgent=false
);
*;

/* --- H. convertSAS2Pandas ---------------------------------------------- */
%*
%convertSAS2Pandas(
  InputSas7bdatPath=\\...\data\claims.sas7bdat,
  OutputPath=\\...\data\claims.csv
);
*;

/* --- I. copyExcelSheet2CSV (HeaderRow=2 for formatCSV output) ----------- */
%*
%copyExcelSheet2CSV(
  InputExcelPath=\\...\cgs_ai\data\scan_report.xlsx,
  SheetName=Report,
  OutputCsvPath=\\...\cgs_ai\data\scan_report.csv,
  HeaderRow=2
);
*;

/* --- J. collectSystemMetrics ------------------------------------------- */
%*
%collectSystemMetrics(
  OutputCsvPath=\\...\cgs_ai\logs\host_metrics.csv,
  WriteMode=append
);
*;

/* --- K. zipFolder ------------------------------------------------------ */
%*
%zipFolder(
  FolderToZip=\\...\cgs_ai\data,
  OutputZipPath=\\...\cgs_ai\data_archive.zip,
  AccompanyFiles=%str(\\...\cgs_ai\README.docx)
);
*;

/* --- L. The end-to-end pipeline ---------------------------------------- */
%*
%runFilescanPipeline(
  extract_keyword=%str(real time;cpu time),
  metric_profile=sas_log,
  email_to=%str(ops@example.com),
  email_from=cgs_ai@example.com
);
*;

/* --- M. DEBUG: build and print the command WITHOUT running it ----------- */
%*
%scanFileSystem(
  input_folder_root=%str(\\A70admed.com\r1\...\UNIT\DME\Logs),
  extract_keyword=%str(real time),
  output_file_path=\\...\cgs_ai\data\scan.csv,
  metric_profile=sas_log,
  debug=1
);
*;

/* --- N. logConnection: log connections to the spawner port ---------------
   Pure SAS (needs XCMD). Runs on the SAS server, so submit it from a
   SEPARATE Enterprise Guide session; it keeps the session busy until done.
   The PowerShell twin (src\ps\logConnection.ps1) also runs on your own PC
   with -server_host to log the client side and test that the port answers. */
%*
%logConnection(
  port=8591,
  interval_seconds=60,
  duration_minutes=480,
  client_ip=10.0.0.25,
  output_file_path=D:\Temp\sas_conn_log_before.csv
);
*;

/* --- O. logConnection: DEBUG, print the plan WITHOUT running it --------- */
%*
%logConnection(
  output_file_path=D:\Temp\sas_conn_log_test.csv,
  debug=1
);
*;

/* --- P. logEGProcess: capture an Enterprise Guide process flow log --------
   Put the START call in the FIRST code node of the process flow and the STOP
   call in the LAST one, linked so they run first and last. The log goes to a
   file on the SAS server (UNC path or server drive, not your PC). While it is
   on, the node log tabs stay empty; replay=1 copies the run into the STOP
   node. Full step-by-step instructions are in the header of logEGProcess.sas.
   If a flow fails and STOP never runs, run the STOP call by hand.

   Each call is its own %* ... ; block because a %* comment ends at the first
   semicolon. Un-comment only the call you want.

   node 00_START_log:                                                        */
%*
%logEGProcess(
  action=start,
  output_file_path=\\a70tucgssasr006\custom\projects\sas_monitor\eg_flow_2026-11-12.log
);
*;

/* optional marker between steps:                                            */
%*
%logEGProcess(action=mark, label=Finished loading claims);
*;

/* node 99_STOP_log:                                                         */
%*
%logEGProcess(action=stop, replay=0);
*;

/* --- Q. logEGProcess: DEBUG, print the plan WITHOUT changing the log ------ */
%*
%logEGProcess(
  action=start,
  output_file_path=D:\Temp\eg_flow_test.log,
  debug=1
);
*;
