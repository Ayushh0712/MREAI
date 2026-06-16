#!/usr/bin/env python3
"""Generate a 1-page PRD .docx for the Martinrea External Integrations module.

Builds a valid Office Open XML (.docx) package using only the Python
standard library (no python-docx / pandoc needed). A .docx is just a ZIP
of XML parts, so we assemble the parts by hand.
"""

import zipfile
from xml.sax.saxutils import escape

OUT = "Martinrea-Integrations-PRD.docx"

# ── Color palette ────────────────────────────────────────────────────
INK = "1A1A2E"      # near-black headings
ACCENT = "1F6FEB"   # blue accent
MUTE = "5B6472"     # muted gray
RULE = "D0D7DE"     # light rule / table border
HEAD_BG = "1F6FEB"  # table header fill
ZEBRA = "F2F6FC"    # table zebra fill


# ── Low-level run / paragraph builders ───────────────────────────────
def run(text, *, b=False, i=False, sz=18, color=INK, font="Calibri"):
    rpr = ["<w:rPr>", f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}"/>']
    if b:
        rpr.append("<w:b/>")
    if i:
        rpr.append("<w:i/>")
    rpr.append(f'<w:color w:val="{color}"/>')
    rpr.append(f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>')
    rpr.append("</w:rPr>")
    return (
        "<w:r>" + "".join(rpr)
        + f'<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'
    )


def para(runs, *, space_before=0, space_after=40, align=None, bullet=False,
         shd=None, border_bottom=None, line=None, indent=None):
    ppr = ["<w:pPr>"]
    if bullet:
        ppr.append('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
    if indent is not None:
        ppr.append(f'<w:ind w:left="{indent}"/>')
    if shd:
        ppr.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{shd}"/>')
    if border_bottom:
        ppr.append(
            '<w:pBdr><w:bottom w:val="single" '
            f'w:sz="6" w:space="2" w:color="{border_bottom}"/></w:pBdr>'
        )
    spacing = f'<w:spacing w:before="{space_before}" w:after="{space_after}"'
    if line is not None:
        spacing += f' w:line="{line}" w:lineRule="auto"'
    spacing += "/>"
    ppr.append(spacing)
    if align:
        ppr.append(f'<w:jc w:val="{align}"/>')
    ppr.append("</w:pPr>")
    if isinstance(runs, str):
        runs = [runs]
    return "<w:p>" + "".join(ppr) + "".join(runs) + "</w:p>"


def heading(text):
    return para(
        [run(text, b=True, sz=20, color=ACCENT)],
        space_before=110, space_after=40, border_bottom=RULE,
    )


def bullet(runs, after=20):
    if isinstance(runs, str):
        runs = [run(runs)]
    return para(runs, bullet=True, space_after=after, line=240)


# ── Table builder ────────────────────────────────────────────────────
def cell(runs, *, w, fill=None, valign="center"):
    tcpr = [f'<w:tcW w:w="{w}" w:type="dxa"/>']
    if fill:
        tcpr.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>')
    tcpr.append(f'<w:vAlign w:val="{valign}"/>')
    tc_mar = (
        '<w:tcMar><w:top w:w="30" w:type="dxa"/><w:bottom w:w="30" w:type="dxa"/>'
        '<w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tcMar>'
    )
    if isinstance(runs, str):
        runs = [run(runs)]
    body = para(runs, space_after=0, space_before=0, line=216)
    return (
        "<w:tc><w:tcPr>" + "".join(tcpr) + tc_mar + "</w:tcPr>" + body + "</w:tc>"
    )


def table(col_widths, header, rows):
    total = sum(col_widths)
    grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in col_widths)
    borders = (
        "<w:tblBorders>"
        + "".join(
            f'<w:{e} w:val="single" w:sz="4" w:space="0" w:color="{RULE}"/>'
            for e in ("top", "left", "bottom", "right", "insideH", "insideV")
        )
        + "</w:tblBorders>"
    )
    tblpr = (
        "<w:tblPr>"
        f'<w:tblW w:w="{total}" w:type="dxa"/>'
        '<w:tblLayout w:type="fixed"/>'
        + borders
        + "</w:tblPr>"
    )
    out = ["<w:tbl>", tblpr, "<w:tblGrid>", grid, "</w:tblGrid>"]
    # header row
    hcells = "".join(
        cell([run(h, b=True, sz=17, color="FFFFFF")], w=w, fill=HEAD_BG)
        for h, w in zip(header, col_widths)
    )
    out.append(f'<w:tr><w:trPr><w:tblHeader/></w:trPr>{hcells}</w:tr>')
    # body rows
    for r_idx, row in enumerate(rows):
        fill = ZEBRA if r_idx % 2 == 1 else None
        cells = ""
        for c_idx, (val, w) in enumerate(zip(row, col_widths)):
            if isinstance(val, list):
                runs = val
            else:
                runs = [run(val, b=(c_idx == 0), sz=17,
                            color=(ACCENT if c_idx == 0 else INK))]
            cells += cell(runs, w=w, fill=fill)
        out.append(f"<w:tr>{cells}</w:tr>")
    out.append("</w:tbl>")
    # spacer paragraph so the next block isn't glued to the table
    out.append(para([run("", sz=4)], space_after=0))
    return "".join(out)


# ── Document body ────────────────────────────────────────────────────
body = []

# Title block
body.append(para(
    [run("Martinrea AP Automation — External Integrations Module",
         b=True, sz=30, color=INK)],
    align="center", space_after=20,
))
body.append(para(
    [run("Product Requirements Document  ·  1-Pager  ·  v0.1 (Sprint 1)",
         sz=17, color=ACCENT, b=True)],
    align="center", space_after=20,
))
body.append(para(
    [run("Scope: Three-way-match enablement across 44 Epicor plants (US · Mexico · Canada)   |   "
         "Owner: Integrations   |   Status: Built (mock-backed), pending Martinrea credentials",
         sz=15, color=MUTE, i=True)],
    align="center", space_after=60, border_bottom=RULE,
))

# Summary
body.append(heading("Summary"))
body.append(para([run(
    "This module owns all outbound traffic between the AP Automation Platform and external systems. "
    "It syncs supplier, purchase-order, and goods-receipt master data from 44 on-prem Epicor CMS "
    "instances (20 US, 14 Mexico, 10 Canada) and validates Mexican CFDI tax invoices against SAT — "
    "delivering the trusted PO + Goods-Receipt + Invoice data that powers the three-way matching workbench.",
    sz=18)], space_after=50, line=240))

# Problem / Goals two-column feel via bullets
body.append(heading("Problem"))
for t in [
    "44 Epicor instances with divergent field names (English vs Spanish), currencies (USD/MXN/CAD) and connection types (ODBC/SFTP) — no canonical source of truth.",
    "Three-way match (PO \u2194 Goods Receipt \u2194 Invoice) needs normalised, reliable data; the matching UI cannot tolerate slow or inconsistent reads.",
    "Mexico invoices legally require CFDI / SAT validation before payment.",
]:
    body.append(bullet(t))

body.append(heading("Goals"))
for t in [
    "One canonical data shape regardless of source region or language.",
    "Reliable nightly + on-demand sync with per-plant failure isolation and full run logging.",
    "Sub-3-second live goods-receipt reads for the matching workbench.",
    "Automated CFDI / SAT compliance validation with graceful degradation.",
]:
    body.append(bullet(t))

# Scope table — what was built
body.append(heading("Scope — What Was Built"))
body.append(table(
    [900, 2100, 6400],
    ["ID", "Capability", "Description"],
    [
        ["INT-01", "Supplier sync", "Nightly + manual pull of supplier master from all 44 plants, normalised to a canonical SupplierDto."],
        ["INT-02", "Purchase-order sync", "Same for POs incl. line items; incremental pulls via a last-successful-run watermark."],
        ["INT-03", "Goods-receipts read API", "Live REST endpoint feeding the 3-way-match workbench; US/MX/CA normalised; hard 3s SLA \u2192 503 on timeout."],
        ["INT-04", "CFDI validation", "Parse CFDI XML, validate mandatory SAT fields, SOAP lookup with retry+backoff, append-only audit log."],
        ["Mock", "Epicor simulator", "In-memory 44-instance simulator (latency/flakiness/slow node) so demos run before real credentials land."],
    ],
))

# Tech stack
body.append(heading("What I Used (Tech Stack)"))
stack_line = [
    run("Framework: ", b=True, sz=17), run("NestJS 10 + TypeScript 5 on Node 20.   ", sz=17),
    run("Data: ", b=True, sz=17), run("PostgreSQL via TypeORM (snake_case strategy).   ", sz=17),
    run("Sync: ", b=True, sz=17), run("@nestjs/schedule cron, p-limit concurrency cap, Promise.allSettled isolation.   ", sz=17),
    run("CFDI/Integrations: ", b=True, sz=17), run("fast-xml-parser, axios (SAT SOAP + Slack/Datadog alerts).   ", sz=17),
    run("Validation/Docs: ", b=True, sz=17), run("class-validator/transformer, Swagger.   ", sz=17),
    run("Quality/Ops: ", b=True, sz=17), run("Jest (~50 tests / 7 suites), Docker Compose.", sz=17),
]
body.append(para(stack_line, space_after=50, line=240))

# Key decisions / NFRs + dependencies side by side as bullets
body.append(heading("Key Engineering Decisions & Reliability"))
for t in [
    "Per-instance error isolation — one bad plant never blocks the other 43; every run logged to sync_run_logs (RUNNING\u2192SUCCESS/PARTIAL/FAILED) with counters.",
    "3-second hard SLA on goods-receipt reads; timeout returns 503 instead of hanging the matching UI.",
    "SAT lookup retries with backoff (3 attempts); SAT_UNAVAILABLE degrades to cfdiValid=true (pending compliance sign-off).",
    "Failure alerting fans out to Slack + Datadog, with a safe console-mock fallback in dev/staging.",
]:
    body.append(bullet(t))

body.append(heading("Out of Scope / Dependencies"))
for t in [
    "Real Epicor credentials + plant VPN for all 44 instances — Martinrea.",
    "Canonical DB migrations & authoritative audit_logs entity — Roshni (DAT-01).",
    "SAT graceful-degradation business-rule sign-off — Martinrea compliance.",
    "Per-timezone scheduling and the real Azure Blob client — Sprint 2 / 3.",
]:
    body.append(bullet(t))

# Success metrics
body.append(heading("Success Metrics"))
body.append(para([
    run("\u2265 95% ", b=True, color=ACCENT, sz=18), run("of plants sync successfully nightly    ", sz=18),
    run("\u2022   p95 goods-receipt read ", sz=18), run("< 3s    ", b=True, color=ACCENT, sz=18),
    run("\u2022   ", sz=18), run("100% ", b=True, color=ACCENT, sz=18),
    run("of Mexico invoices CFDI-validated & audit-logged.", sz=18),
], space_after=0, line=240))

# Section properties (page size + narrow margins to keep to one page)
sect = (
    "<w:sectPr>"
    '<w:pgSz w:w="12240" w:h="15840"/>'
    '<w:pgMar w:top="600" w:right="720" w:bottom="600" w:left="720" '
    'w:header="0" w:footer="0" w:gutter="0"/>'
    "</w:sectPr>"
)

document_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    "<w:body>" + "".join(body) + sect + "</w:body></w:document>"
)

# ── Supporting parts ────────────────────────────────────────────────
content_types = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
    "</Types>"
)

root_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
    "</Relationships>"
)

document_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
    "</Relationships>"
)

styles_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    "<w:docDefaults><w:rPrDefault><w:rPr>"
    '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>'
    f'<w:color w:val="{INK}"/><w:sz w:val="18"/><w:szCs w:val="18"/>'
    "</w:rPr></w:rPrDefault>"
    '<w:pPrDefault><w:pPr><w:spacing w:after="40" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
    "</w:docDefaults>"
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
    '<w:name w:val="Normal"/></w:style>'
    "</w:styles>"
)

numbering_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>'
    '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
    '<w:lvlText w:val="\u2022"/><w:lvlJc w:val="left"/>'
    '<w:pPr><w:ind w:left="288" w:hanging="216"/></w:pPr>'
    '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/>'
    f'<w:color w:val="{ACCENT}"/></w:rPr></w:lvl>'
    "</w:abstractNum>"
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    "</w:numbering>"
)

core_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<cp:coreProperties '
    'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/" '
    'xmlns:dcterms="http://purl.org/dc/terms/" '
    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    "<dc:title>Martinrea External Integrations — PRD (1-Pager)</dc:title>"
    "<dc:creator>Integrations Team</dc:creator>"
    '<dcterms:created xsi:type="dcterms:W3CDTF">2026-06-15T00:00:00Z</dcterms:created>'
    "</cp:coreProperties>"
)

app_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
    "<Application>Custom OOXML Generator</Application></Properties>"
)

# ── Write the package ────────────────────────────────────────────────
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", content_types)
    z.writestr("_rels/.rels", root_rels)
    z.writestr("word/document.xml", document_xml)
    z.writestr("word/_rels/document.xml.rels", document_rels)
    z.writestr("word/styles.xml", styles_xml)
    z.writestr("word/numbering.xml", numbering_xml)
    z.writestr("docProps/core.xml", core_xml)
    z.writestr("docProps/app.xml", app_xml)

print(f"Wrote {OUT}")
