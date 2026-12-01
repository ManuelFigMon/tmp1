# -*- coding: utf-8 -*-
"""Revise the Copilot Studio request letter in place.

Editing the original rather than rebuilding it keeps the two screenshots
anchored where they are, and keeps the document's existing styling.
"""
import copy
from docx import Document

SRC = '/root/.claude/uploads/2db2c2d8-47eb-55b9-a566-250d777a95ef/b3af54ae-Copilot_Studio_Request.docx'
OUT = '/home/user/tmp1/DMW_UNIT/docs/Copilot_Studio_Request_v2.docx'

doc = Document(SRC)
P = doc.paragraphs

def set_text(par, text):
    """Replace a paragraph's words, keeping the first run's formatting.

    A run holding a picture is left alone: the first screenshot lives in a
    later run of the same paragraph as its lead-in sentence, and deleting
    every run but the first threw it away.
    """
    from docx.oxml.ns import qn
    runs = par.runs
    assert runs, 'paragraph has no runs to borrow formatting from'
    text_runs = [r for r in runs if not r._r.findall('.//' + qn('a:blip'))]
    assert text_runs, 'paragraph has no text run'
    text_runs[0].text = text
    for r in text_runs[1:]:
        r._r.getparent().remove(r._r)

def insert_after(par, text):
    """Clone a text paragraph so the new one inherits the same style."""
    new_p = copy.deepcopy(par._p)
    par._p.addnext(new_p)
    from docx.text.paragraph import Paragraph
    np = Paragraph(new_p, par._parent)
    set_text(np, text)
    return np

# ---------------------------------------------------------------- the letter
OPEN = (
    "I would like your support for a Copilot Studio licence. I have built a working "
    "proof of concept — an IT Management Solution that gives our IT administrators a "
    "single place to monitor SAS server health, job scheduling, pipeline performance and "
    "service levels. Built into it is a Copilot agent that lets an administrator ask a "
    "plain-English question and get an answer from our IT documentation, rather than "
    "searching through manuals or escalating to a colleague. The Solution runs on the DMW, "
    "our framework for bringing technologies like Copilot together in one place."
)

GAP = (
    "The agent works today when it is opened in its own browser tab. The problem is where "
    "it runs. Sending administrators out to a separate tab interrupts the work they are in "
    "the middle of, and it limits the Copilot capabilities I can use. What I want is for the "
    "agent to live inside the Solution itself, on the “Ask DMW Agent” tab, so asking a "
    "question happens on the same screen where the administrator is already troubleshooting. "
    "When I try that today, I get this error and a grey screen where the chat box should be:"
)

STUDIO = "And, if I access Copilot Studio, I get this error:"

TECH = (
    "The reason I get the Copilot error in the Solution is because the configured URL ends in "
    "source=embedded-builder, which is the authoring preview inside Copilot Studio rather than "
    "a published embed endpoint. Preview URLs are framable only by the studio itself: when our "
    "page tries to load one, Microsoft’s server returns headers — X-Frame-Options, or a "
    "Content-Security-Policy frame-ancestors list that does not include our address — that "
    "instruct the browser to refuse the frame. Those headers are set on Microsoft’s side, so no "
    "change to our page can affect them. The supported fix is to publish the agent to Copilot "
    "Studio’s “Custom website” channel, add our page’s address to its allowed list, and use the "
    "published embed URL it generates in place of the preview one."
)

LICENCE = (
    "That path requires Copilot Studio. The agent builder included with our Microsoft 365 "
    "Copilot subscription cannot be embedded — it only runs inside the Microsoft 365 Copilot "
    "app. This is a boundary in how the products are licensed, not a defect in what we have built."
)

COST = (
    "On cost: Copilot Studio is billed as tenant-wide capacity rather than per user. The "
    "smallest published pack is $200 per month for 25,000 Copilot Credits, and there is a "
    "pay-as-you-go option with no upfront commitment. I am asking for a single pack for my "
    "own development use to finish this proof of concept — not a rollout, and no other "
    "seats. Aaron or Nicholas can confirm the rate that applies to our government tenant, "
    "which may differ from the published list price."
)

VALUE = (
    "What approval gets us: the proof of concept is finished and the agent already answers "
    "questions correctly. The licence is what moves it from a separate tab into the tool our "
    "administrators actually work in — which is the difference between a demo and something "
    "people use. It also removes the capability limits we hit today, and the same integration "
    "pattern applies to the other DMW solutions, so the value does not stop at this proof of concept."
)

CLOSE = (
    "I have been working with Aaron and Nicholas on this, so I have cc’d them. Please let me "
    "know your thoughts about getting this request for Copilot Studio approved before I take it "
    "to Raghav and Tyler. Would you also like to meet to discuss?"
)

# [0] Hi Richard,  [1] intro  [2] gap + image1  [4] studio line  [5] image2
# [7] technical    [8] fix    [9] close         [10] Thanks,    [11] Manuel
set_text(P[1], OPEN)
set_text(P[2], GAP)
set_text(P[4], STUDIO)
set_text(P[7], TECH)
set_text(P[8], LICENCE)
cost_par = insert_after(P[8], COST)
insert_after(cost_par, VALUE)
set_text(P[9], CLOSE)

doc.save(OUT)
print('wrote', OUT)

chk = Document(OUT)
for i, p in enumerate(chk.paragraphs):
    if p.text.strip():
        print('[%02d] %s' % (i, p.text[:95]))
