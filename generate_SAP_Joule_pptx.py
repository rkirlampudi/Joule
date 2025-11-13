#!/usr/bin/env python3
# generate_SAP_Joule_pptx.py
# Creates SAP_Joule_for_Developers.pptx (15 slides, no notes, no branding)
# Requires: python-pptx (pip install python-pptx)

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

prs = Presentation()

# helper: add title slide
def add_title(title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    if slide.placeholders and len(slide.placeholders) > 1:
        slide.placeholders[1].text = subtitle

# helper: add title + bullets slide
def add_bullets(title, bullets):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title
    body = slide.shapes.placeholders[1].text_frame
    body.clear()
    first = True
    for b in bullets:
        if first:
            p = body.paragraphs[0]
            p.text = b
            first = False
        else:
            p = body.add_paragraph()
            p.text = b
        p.level = 0
        p.font.size = Pt(18)

# helper: add code slide (monospace)
def add_code_slide(title, code_text):
    slide = prs.slides.add_slide(prs.slide_layouts[5])  # blank layout
    # Title box
    left = Inches(0.5)
    top = Inches(0.35)
    width = Inches(9)
    height = Inches(1)
    title_box = slide.shapes.add_textbox(left, top, width, height)
    title_tf = title_box.text_frame
    title_tf.text = title
    title_tf.paragraphs[0].font.size = Pt(24)
    # Code box
    left = Inches(0.5)
    top = Inches(1.2)
    width = Inches(9)
    height = Inches(5.8)
    code_box = slide.shapes.add_textbox(left, top, width, height)
    tf = code_box.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(6)
    tf.margin_right = Pt(6)
    tf.margin_top = Pt(6)
    tf.margin_bottom = Pt(6)
    # add code as single paragraph preserving newlines
    paragraphs = code_text.splitlines()
    first = True
    for line in paragraphs:
        if first:
            p = tf.paragraphs[0]
            p.text = line
            first = False
        else:
            p = tf.add_paragraph()
            p.text = line
        p.font.name = 'Courier New'
        p.font.size = Pt(12)
        p.font.color.rgb = RGBColor(0, 0, 0)

# Slide contents (15 slides)
add_title("SAP Joule for Developers", "Build intelligent, business‑aware experiences on SAP\nPresenter: rkirlampudi — Date: 2025-11-13")

add_bullets("Agenda", [
    "What is SAP Joule?", 
    "Developer value & use cases", 
    "Architecture & integration patterns", 
    "Quickstart & code snippets", 
    "Demo ideas", 
    "Best practices, security & observability", 
    "Next steps"
])

add_bullets("What is SAP Joule?", [
    "Enterprise AI assistant & platform integrated with SAP systems.", 
    "Natural language + business context → actionable recommendations, code generation, document understanding.", 
    "Designed for governance, auditability and secure enterprise use."
])

add_bullets("Core Capabilities", [
    "Contextual conversational assistants (Fiori, mobile, chat).", 
    "Domain-aware generation (finance, logistics, HR).", 
    "Document extraction & structured output (invoices, POs).", 
    "Actionable payloads (suggestions → OData/RFC calls).", 
    "Developer productivity: code/SQL/ABAP generation.", 
    "Extensible via connectors and plugins."
])

add_bullets("Why Developers Should Care", [
    "Faster prototyping and automation of routine tasks.", 
    "Reduced friction: NL → SQL/ABAP/Actions.", 
    "Embed smart suggestions in UIs (Fiori sidecar).", 
    "Integrate with CI/CD, tests and monitoring.", 
    "Governed, auditable AI usage."
])

add_bullets("Typical Architecture", [
    "UI (Fiori / Web / Mobile) ↔ Backend Proxy (BTP / API Gateway) ↔ Joule API",
    "Joule ↔ SAP systems (OData, RFC, CDS, GraphQL) and external connectors.", 
    "Logging/Audit store and Policy & Access controls."
])

add_bullets("Integration Patterns", [
    "Sidecar Assistant in Fiori (read-only suggestions + one-click actions).",
    "Backend-Executed Actions (Joule returns action payload, backend performs OData/RFC).",
    "Document Ingestion Pipeline (OCR → Joule → structured data).",
    "Event-Driven Summaries (S/4 events → Joule summarises & routes alerts).",
    "Developer Helper (NL → ABAP/SQL/Clean code snippets)."
])

add_bullets("Quickstart (high level)", [
    "Prereqs: SAP BTP, Joule entitlement, API key/OAuth client, test S/4 system.", 
    "1) Create service instance / retrieve endpoint & credentials.", 
    "2) Start with a read-only prompt to validate outputs.", 
    "3) Add confirmation step before transactional calls.", 
    "4) Log prompts & outputs for audits."
])

add_bullets("Demo Ideas", [
    "PO Assistant: show late POs and suggest actions to create inbound deliveries.", 
    "Goods Receipt Chat: extract PO lines from invoice/PDF and propose GR posting.", 
    "Developer Helper: NL → ABAP SELECT or CDS view → import to ADT.", 
    "HR Onboarding: collate candidate docs → generate checklist."
])

add_bullets("Best Practices & Prompting", [
    "Provide structured business context (company, plant, user role).", 
    "Use system messages and templates; keep prompts constrained.", 
    "Validate outputs with business rules before executing.", 
    "Cache predictable responses and rate-limit heavy operations.", 
    "Human confirmation for high-risk transactions."
])

add_bullets("Security & Governance", [
    "Auth: OAuth2 / client credentials; short-lived tokens.", 
    "Authorization: role-based checks on returned actions.", 
    "Redaction: Remove or redact PII from prompts.", 
    "Data residency & model policy: enforce where model calls may route.", 
    "Audit: store prompts, responses, and action outcomes."
])

add_bullets("Observability & Testing", [
    "Log prompts and model outputs (secure store).", 
    "Unit-test prompt templates and output parsing.", 
    "End-to-end tests for action flows (sandbox).", 
    "Monitor latency, error rates, model drift and user feedback."
])

# Slide 13 - ABAP snippet
abap_code = r"""TYPES: BEGIN OF ty_final,
  aufnr    TYPE ztpp_web_int_in-aufnr, " adapt type
  pack_qty TYPE vepo-vemng,
  open_qty TYPE packpo-trgqty,
END OF ty_final.

" collect unique aufnr keys
DATA(lt_keys) = VALUE string_table( ).
APPEND LINES OF VALUE string_table( FOR v IN lt_vepo ( v-aufnr ) ) TO lt_keys.
APPEND LINES OF VALUE string_table( FOR o IN lt_open ( o-aufnr ) ) TO lt_keys.
SORT lt_keys.
DELETE ADJACENT DUPLICATES FROM lt_keys.

" build final using REDUCE
DATA(lt_final) = VALUE TABLE OF ty_final(
  FOR key IN lt_keys
  LET pack_sum = REDUCE #( INIT sum = 0
                           FOR v IN lt_vepo WHERE ( aufnr = key )
                           NEXT sum = sum + v-vemng )
      open_sum = REDUCE #( INIT sum = 0
                           FOR o IN lt_open WHERE ( aufnr = key )
                           NEXT sum = sum + o-trgqty )
  IN ( aufnr = key pack_qty = pack_sum open_qty = open_sum )
).
"""
add_code_slide("Code Snippets: ABAP (merge lt_vepo + lt_open)", abap_code)

# Slide 14 - Node.js + small ABAP HTTP snippet
node_code = r"""// Node.js minimal example (axios)
const axios = require('axios');

async function callJoule(prompt) {
  const endpoint = 'https://<joule-endpoint>/v1/assist';
  const token = process.env.JOULE_TOKEN;
  const resp = await axios.post(endpoint, {
    prompt,
    context: { system: 'S4', user: 'dev' },
    options: { return_format: 'json' }
  }, {
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' }
  });
  return resp.data;
}

callJoule('Summarize PO 1001').then(console.log).catch(console.error);

// ABAP HTTP example (simplified)
DATA(lo_http) = cl_http_client=>create_by_url( 'https://<joule-endpoint>/v1/assist' ).
lo_http->request->set_header_field( name = 'Authorization' value = |Bearer { lv_token }| ).
lo_http->request->set_header_field( name = 'Content-Type'  value = 'application/json' ).
lo_http->request->set_cdata( '{"prompt":"Summarize PO 1001"}' ).
lo_http->send( )->receive( ).
DATA(lv_resp) = lo_http->response->get_cdata( )."""
add_code_slide("Code Snippets: Node.js & ABAP HTTP", node_code)

add_bullets("Next Steps & Contacts", [
    "Proposed pilot: pick 1 app (PO/GR or Developer Helper), scope 2–4 weeks.", 
    "Deliverables: PoC integration, security review, success metrics.", 
    "Contact: rkirlampudi — propose dates for kickoff."
])

# Save the presentation
output_filename = "SAP_Joule_for_Developers.pptx"
prs.save(output_filename)
print(f"Saved {output_filename} in current folder.")
