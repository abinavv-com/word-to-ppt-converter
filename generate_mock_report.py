"""
generate_mock_report.py
Generates a realistic mock Word document simulating a Welspun internal report.
Run: python generate_mock_report.py
Output: mock_report.docx
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os


def add_heading(doc, text, level):
    h = doc.add_heading(text, level=level)
    return h


def add_paragraph(doc, text, bold=False):
    p = doc.add_paragraph(text)
    if bold:
        for run in p.runs:
            run.bold = True
    return p


def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(text, style='List Bullet')
    return p


def add_numbered(doc, text):
    p = doc.add_paragraph(text, style='List Number')
    return p


def build_mock_report(output_path="mock_report.docx"):
    doc = Document()

    # ── Document Title ──────────────────────────────────────────────────────
    title = doc.add_heading("Pipe Division Monthly Operations Review — May 2026", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph(
        "Welspun Corp Ltd | Pipe Division | Internal Report | Prepared by: Operations Excellence Team"
    ).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("")

    # ── 1. Executive Summary ─────────────────────────────────────────────────
    add_heading(doc, "1. Executive Summary", level=1)

    add_paragraph(doc,
        "May 2026 marked a strong operational month for Welspun's Pipe Division, with overall "
        "production volumes reaching 98% of target. The division successfully commissioned the "
        "new ERW Line 4 at the Anjar facility, adding 12,000 MT/month incremental capacity. "
        "Export orders from the Middle East corridor continued to outperform domestic intake."
    )
    add_paragraph(doc,
        "Key challenges during the period included a planned shutdown of HSAW Line 2 for "
        "refractory overhaul (3 days) and intermittent raw material supply disruptions from "
        "a primary HRC supplier, which were mitigated through strategic inventory draw-down. "
        "The QC rejection rate improved to 0.8%, the best quarterly result in FY26."
    )
    add_paragraph(doc,
        "The safety performance remained strong with zero Lost Time Injuries (LTIs) for the "
        "eighth consecutive month. Three near-miss events were reported and corrective actions "
        "are under implementation. Overall, the division is on track to meet FY26 volume targets."
    )

    # ── 2. Production Update ─────────────────────────────────────────────────
    add_heading(doc, "2. Production Update", level=1)

    add_heading(doc, "2.1 Monthly Volume Summary", level=2)
    add_paragraph(doc,
        "Total production for May 2026 stood at 52,480 MT against a monthly target of 53,500 MT, "
        "achieving a utilization of 98.1%. This represents a 6.3% increase over April 2026 actuals "
        "of 49,400 MT. The improvement is primarily attributable to reduced planned downtime and "
        "faster grade changeover cycles on LSAW lines."
    )
    add_paragraph(doc,
        "ERW line production saw a significant jump post-commissioning of Line 4. Combined ERW "
        "output reached 22,100 MT, accounting for 42% of total divisional output. HSAW production "
        "was constrained by the scheduled overhaul but recovered to full capacity by May 24."
    )

    # Production targets vs actuals table
    add_heading(doc, "2.2 Production Targets vs Actuals", level=2)
    add_paragraph(doc, "The following table summarises production performance by line for May 2026:")

    table = doc.add_table(rows=6, cols=4)
    table.style = 'Table Grid'
    headers = ["Production Line", "Target (MT)", "Actual (MT)", "Variance (%)"]
    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = header
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = True

    data_rows = [
        ["LSAW Line 1", "12,000", "11,850", "-1.3%"],
        ["LSAW Line 2", "11,500", "11,680", "+1.6%"],
        ["ERW Lines 1–3", "14,000", "14,230", "+1.6%"],
        ["ERW Line 4 (new)", "8,000", "7,870", "-1.6%"],
        ["HSAW Line 2", "8,000", "6,850", "-14.4%"],
    ]
    for r_idx, row_data in enumerate(data_rows):
        row = table.rows[r_idx + 1]
        for c_idx, val in enumerate(row_data):
            row.cells[c_idx].text = val

    doc.add_paragraph("")

    # ── 3. Quality KPIs ──────────────────────────────────────────────────────
    add_heading(doc, "3. Quality KPIs", level=1)

    add_heading(doc, "3.1 Rejection Rate & NCR Trends", level=2)
    add_paragraph(doc,
        "The overall rejection rate for May 2026 was 0.8%, down from 1.1% in April and significantly "
        "better than the FY26 target of ≤1.2%. This improvement was driven by enhanced SOP compliance "
        "on weld seam inspection protocols and upgraded NDT equipment calibration cycles. "
        "Non-conformance reports (NCRs) totalled 14 for the month, of which 11 have been closed."
    )
    add_paragraph(doc,
        "Grade-wise, API 5L X65 and X70 grades maintained the lowest rejection rates at 0.6%, "
        "while structural grade pipes (IS:1978) showed slightly elevated rejection at 1.1% due to "
        "surface finish non-conformances. Corrective actions include re-calibration of surface "
        "treatment line speed parameters."
    )

    add_heading(doc, "3.2 Customer Audit Outcomes", level=2)
    add_paragraph(doc,
        "Two third-party customer audits were conducted in May — one for an Aramco-approved "
        "supplier qualification and one for a domestic PSU order. Both audits concluded with "
        "satisfactory ratings. The Aramco audit resulted in conditional approval with two "
        "minor observations on documentation traceability, which have been addressed."
    )
    add_bullet(doc, "Aramco audit: CONDITIONAL APPROVAL (2 minor observations closed)")
    add_bullet(doc, "ONGC PSU audit: FULL APPROVAL — no observations")
    add_bullet(doc, "Pending: Lloyd's Register surveillance audit scheduled for June 12")

    # ── 4. Maintenance Status ────────────────────────────────────────────────
    add_heading(doc, "4. Maintenance Status", level=1)

    add_heading(doc, "4.1 Planned Maintenance Activities", level=2)
    add_paragraph(doc,
        "Planned maintenance for May 2026 consumed 72 production hours across all lines, "
        "against a budget of 80 hours — a 10% improvement in maintenance efficiency. "
        "Key activities included the HSAW Line 2 refractory overhaul (48 hours), semi-annual "
        "hydraulic press servicing on LSAW Line 1, and routine preventive maintenance cycles "
        "on pipe end-facing machines across all ERW lines."
    )
    add_paragraph(doc,
        "The predictive maintenance (PdM) program flagged two critical bearings on the LSAW "
        "Line 2 forming section with elevated vibration signatures. Replacement was executed "
        "during a weekend slot, averting potential unplanned downtime estimated at 16–24 hours. "
        "MTBF for major equipment improved to 487 hours from 461 hours in April."
    )

    add_heading(doc, "4.2 Unplanned Downtime", level=2)
    add_paragraph(doc,
        "Unplanned downtime for May totalled 18.5 hours — below the monthly threshold of 24 hours. "
        "Root causes included a hydraulic seal failure on ERW Line 2 (6 hours), a cooling tower "
        "pump trip on HSAW (4.5 hours), and three minor electrical faults on ERW control panels "
        "totalling 8 hours. All events have been RCA'd and systemic fixes are scheduled."
    )
    add_bullet(doc, "ERW Line 2 hydraulic seal — replacement parts ordered, CAPA closed")
    add_bullet(doc, "HSAW cooling tower pump — backup pump brought online; primary pump rebuilt")
    add_bullet(doc, "ERW control panel faults — vendor service call raised; upgrade in Q1 FY27 budget")

    # ── 5. Safety Incidents ──────────────────────────────────────────────────
    add_heading(doc, "5. Safety Incidents & HSE Performance", level=1)

    add_heading(doc, "5.1 Incident Summary", level=2)
    add_paragraph(doc,
        "May 2026 recorded zero Lost Time Injuries (LTIs), extending the LTI-free streak to "
        "eight consecutive months (244 days). This is the longest LTI-free period in the "
        "division's history and reflects the impact of the Behaviour-Based Safety (BBS) program "
        "rolled out in Q3 FY25. Total Recordable Incident Rate (TRIR) stands at 0.42 YTD."
    )
    add_paragraph(doc,
        "Three near-miss events were formally reported during the month. Near-miss reporting "
        "continues to trend upward (+18% vs FY25 average), which is a positive leading indicator "
        "reflecting improved safety culture and reporting confidence among the workforce."
    )

    add_heading(doc, "5.2 Near-Miss Events & Corrective Actions", level=2)
    add_paragraph(doc, "Summary of near-miss events reported in May 2026:")
    add_numbered(doc, "NM-2026-047: Unsecured pipe bundle on storage rack — Racking procedure revised, floor marking updated")
    add_numbered(doc, "NM-2026-048: Elevated pressure reading on ERW hydraulics ignored by operator — Refresher training conducted for shift crew")
    add_numbered(doc, "NM-2026-049: Welding flash exposure to adjacent worker — Flash barriers installed at all LSAW welding stations")

    # ── 6. Way Forward ───────────────────────────────────────────────────────
    add_heading(doc, "6. Way Forward — June 2026 Priorities", level=1)

    add_heading(doc, "6.1 Production Targets", level=2)
    add_paragraph(doc,
        "June 2026 production target is set at 55,000 MT, a 4.8% stretch over May actuals. "
        "This is achievable given ERW Line 4 is now fully ramped and the HSAW overhaul is "
        "complete. Key enabler is ensuring HRC inventory levels remain above 15 days of cover "
        "given continued supply chain uncertainty from primary mills."
    )
    add_bullet(doc, "ERW Line 4: Target full ramp to 8,500 MT in June")
    add_bullet(doc, "LSAW: Push for 95%+ OEE with reduced changeover times")
    add_bullet(doc, "HSAW Line 2: Target 8,200 MT post full recovery from overhaul")

    add_heading(doc, "6.2 Quality & Compliance Actions", level=2)
    add_paragraph(doc,
        "The Quality team will focus on closing the two Aramco audit observations by June 6, "
        "ahead of the follow-up assessment. IS:1978 structural grade rejection root cause analysis "
        "is due for presentation to the QA steering committee by June 10. The Lloyd's Register "
        "surveillance audit on June 12 will require pre-audit document readiness review."
    )

    add_heading(doc, "6.3 Strategic Initiatives", level=2)
    add_paragraph(doc,
        "Two strategic initiatives are entering execution phase in June: (1) Digital twin pilot "
        "for LSAW Line 1 forming section, in collaboration with the IT/OT team, and (2) API 5L "
        "X80 grade qualification trials scheduled for the last week of June. Successful X80 "
        "qualification will unlock access to ultra-deepwater pipeline projects."
    )
    add_bullet(doc, "Digital twin pilot: Kickoff meeting June 3 with SAP PM & AVEVA MES team")
    add_bullet(doc, "X80 grade trials: Material procurement confirmed, trial schedule finalised")
    add_bullet(doc, "Capex review for FY27 to be presented to DivisionCFO by June 20")

    doc.save(output_path)
    print(f"Mock report saved: {output_path}")
    return output_path


if __name__ == "__main__":
    build_mock_report()
