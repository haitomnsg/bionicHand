from pathlib import Path

from docx import Document
from openpyxl import load_workbook


PROPOSAL = Path("D:/BionicHand/proposal/Bionic_Hand_Research_Proposal.docx")
PROPOSAL_OUT = Path("D:/BionicHand/proposal/Bionic_Hand_Research_Proposal_100k_Budget.docx")
PARTS = Path("D:/BionicHand/component/Bionic_Hand_Parts.xlsx")
PARTS_OUT = Path("D:/BionicHand/component/Bionic_Hand_Parts_100k_Budget.xlsx")


OLD_SERVO_DOC = "JX PDI-6225MG Servo or MG996R Servo"
NEW_SERVO_DOC = "High-torque digital metal-gear servo, 25 kg-cm class or better"

OLD_BUDGET_NOTE = (
    "The following budget is an estimated planning budget based on the finalized hardware list. "
    "Exact amounts should be updated after supplier quotation before submission."
)
NEW_BUDGET_NOTE = (
    "The following budget is an estimated planning budget based on the finalized hardware list. "
    "The budget prioritizes higher-torque digital metal-gear servos for improved grip strength, "
    "repeatability, and durability. Exact amounts should be updated after supplier quotation before submission."
)


def update_proposal():
    doc = Document(PROPOSAL)

    for para in doc.paragraphs:
        if para.text == OLD_BUDGET_NOTE:
            para.text = NEW_BUDGET_NOTE

    # Table 2: hardware BOM.
    bom = doc.tables[1]
    for row in bom.rows:
        cells = [cell.text.strip() for cell in row.cells]
        if len(cells) >= 3 and cells[1] == OLD_SERVO_DOC:
            row.cells[1].text = NEW_SERVO_DOC

    # Table 3: budget breakdown.
    budget = doc.tables[2]
    for row in budget.rows:
        cells = [cell.text.strip() for cell in row.cells]
        if len(cells) >= 4 and cells[1] == "Construction materials":
            row.cells[2].text = (
                "ESP32, PCA9685, higher-torque digital metal-gear servos, sensors, batteries, "
                "charger, buck converter, fasteners, springs, magnets, tendon line, PTFE tubing"
            )
            row.cells[3].text = "66,000"
        elif len(cells) >= 4 and cells[1] == "Total Amount":
            row.cells[3].text = "100,000"

    try:
        doc.save(PROPOSAL)
        return PROPOSAL
    except PermissionError:
        doc.save(PROPOSAL_OUT)
        return PROPOSAL_OUT


def update_parts_sheet():
    wb = load_workbook(PARTS)
    ws = wb.active
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and "JX PDI-6225MG or MG996R Servo" in cell.value:
                cell.value = "High-torque digital metal-gear servo, 25 kg-cm class or better"
    try:
        wb.save(PARTS)
        return PARTS
    except PermissionError:
        wb.save(PARTS_OUT)
        return PARTS_OUT


if __name__ == "__main__":
    print(update_proposal())
    print(update_parts_sheet())
