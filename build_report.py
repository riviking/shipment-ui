from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, Image as RLImage
from pathlib import Path
import shutil

OUT_DIR = Path(r"C:\Users\LENOVO\Desktop\sem 6 now\BECS 32263 - Full-stack Software Development\MY LABS\shipment-ui")
SCREENSHOT_DIR = OUT_DIR / "screenshots"
DOCX_PATH = OUT_DIR / "Lab12_Shipment_Management_Report_Template.docx"
PDF_PATH = OUT_DIR / "Lab12_Shipment_Management_Report_Template.pdf"
DESKTOP_PDF_PATH = Path(r"C:\Users\LENOVO\Desktop\Lab12_Shipment_Management_Report.pdf")
STUDENT_NAME = "B.A.D.R.Osada"
INDEX_NUMBER = "EC/2022/050"
SUBMISSION_DATE = "2026/12/23"

SCREENSHOTS = [
    ("Screenshot 01", "Spring Boot API running; GET /api/shipments displays three sample shipments."),
    ("Screenshot 02", "React Vite test page at http://localhost:3000 with the Bootstrap button."),
    ("Screenshot 03", "Header and Footer components shown in the application layout."),
    ("Screenshot 04", "Shipment list loaded from the REST API with the three sample shipments."),
    ("Screenshot 05", "Browser route test for http://localhost:3000/ displaying the shipment list."),
    ("Screenshot 06", "Browser route test for http://localhost:3000/abc displaying the Page not found message."),
    ("Screenshot 07", "Application header with the React Router Link."),
    ("Screenshot 08", "Shipment list route and page-not-found route."),
    ("Screenshot 09", "Add Shipment form with a spaces-only field and validation message."),
    ("Screenshot 10", "Browser console displaying the submitted shipment data before API integration."),
    ("Screenshot 11", "Shipment list after successfully adding a new shipment."),
    ("Screenshot 12", "Update and Delete actions displayed in the Actions column."),
    ("Screenshot 13", "Update form opened with the existing shipment data."),
    ("Screenshot 14", "Shipment list showing the status changed to DELIVERED."),
    ("Screenshot 15", "Shipment row removed after confirming deletion."),
    ("Screenshot 16", "Back end stopped and reload shows the API unreachable error."),
]

TASK8 = [
    ("1", "Open /", "Header, footer and three sample shipments are visible"),
    ("2", "Click Add Shipment, fill the form, submit", "Page returns to the list and the new shipment is shown"),
    ("3", "Submit the form with a field containing only spaces", "Red validation message is shown and no request is sent"),
    ("4", "Click Update on a shipment, change a field, submit", "List shows the changed data"),
    ("5", "Click Update, then Cancel", "List is shown and nothing has changed"),
    ("6", "Click Delete and press Cancel in the dialog", "Shipment stays in the list"),
    ("7", "Click Delete and press OK", "Shipment is removed without a page reload"),
    ("8", "Open /xyz", "\"Page not found\" message is shown"),
    ("9", "Stop the back end and reload /", "Red error message is shown"),
]

RESULTS = {
    "1": "PASS",
    "2": "PASS",
    "3": "PASS",
    "4": "PASS",
    "5": "PASS",
    "6": "PASS",
    "7": "PASS",
    "8": "PASS",
    "9": "PASS",
}

TASK9 = [
    ("1", "What is a REST API?", "An API that uses standard HTTP methods and resource URLs to perform operations on server-side resources."),
    ("2", "Which HTTP methods correspond to CRUD?", "Create: POST; Read: GET; Update: PUT; Delete: DELETE."),
    ("3", "What is CORS?", "Cross-Origin Resource Sharing is a browser security policy that controls whether a page from one origin may request a resource from another origin."),
    ("4", "Why is @CrossOrigin needed in this lab?", "The React app runs on localhost:3000 and the Spring Boot API runs on localhost:8080, so the browser sees different origins."),
    ("5", "What is the purpose of Axios?", "Axios sends typed asynchronous HTTP requests to the REST API and exposes the response body through response.data."),
    ("6", "Why is useEffect used with dependency []?", "It loads shipments once after the list component first renders. [] means the effect does not repeat for state changes."),
    ("7", "What is a controlled form?", "A form whose displayed values are stored in React state and updated through onChange handlers."),
    ("8", "How is one form reused for Add and Update?", "The route parameter id is read with useParams. An existing id uses the update flow and loads data; no id uses the add flow."),
    ("9", "How does the Delete operation update the UI?", "After DELETE succeeds, the shipment is removed from React state using filter(), causing React to redraw the table without a reload."),
]


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_text(cell, text, bold=False, size=9, color=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(str(text))
    r.bold = bold
    r.font.size = Pt(size)
    if color:
        r.font.color.rgb = RGBColor(*color)


def create_docx():
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

    styles = doc.styles
    styles["Normal"].font.name = "Aptos"
    styles["Normal"].font.size = Pt(10)
    styles["Title"].font.name = "Aptos Display"
    styles["Heading 1"].font.name = "Aptos Display"
    styles["Heading 1"].font.size = Pt(18)
    styles["Heading 1"].font.color.rgb = RGBColor(31, 78, 121)

    for i, sec in enumerate(doc.sections):
        footer = sec.footer
        p = footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run("COSC 32133 / BECS 32263 - Lab Sheet 12")
        r.font.size = Pt(8)
        r.font.color.rgb = RGBColor(100, 100, 100)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Department of Statistics & Computer Science")
    r.bold = True
    r.font.size = Pt(16)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("University of Kelaniya")
    r.bold = True
    r.font.size = Pt(14)

    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("LABORATORY REPORT")
    r.bold = True
    r.font.size = Pt(22)
    r.font.color.rgb = RGBColor(31, 78, 121)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("COSC 32133 / BECS 32263\nFull-Stack Software Development")
    r.bold = True
    r.font.size = Pt(14)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Lab Sheet 12: Shipment Management System")
    r.bold = True
    r.font.size = Pt(18)
    r.font.color.rgb = RGBColor(31, 78, 121)

    doc.add_paragraph()
    cover = doc.add_table(rows=6, cols=2)
    cover.style = "Table Grid"
    cover_data = [
        ("Student Name", STUDENT_NAME),
        ("Index Number", INDEX_NUMBER),
        ("Academic Year", "2024/2025 - Semester II"),
        ("Submission Date", SUBMISSION_DATE),
        ("Frontend Repository", "https://github.com/riviking/shipment-ui"),
        ("Backend Repository", "https://github.com/riviking/shipment-api"),
    ]
    for i, (label, value) in enumerate(cover_data):
        set_cell_text(cover.cell(i, 0), label, bold=True)
        set_cell_text(cover.cell(i, 1), value)
        set_cell_shading(cover.cell(i, 0), "D9EAF7")

    doc.add_page_break()
    doc.add_heading("1. Introduction", level=1)
    doc.add_paragraph(
        "This laboratory exercise implements a full-stack Shipment Management System for Ceylon Swift Shipping. "
        "The React and TypeScript frontend communicates with a Spring Boot REST API, while MongoDB Atlas stores the shipment records."
    )
    doc.add_heading("2. Technologies Used", level=1)
    for item in [
        "React with TypeScript",
        "Vite",
        "Bootstrap",
        "Axios",
        "React Router",
        "Spring Boot",
        "Spring Data MongoDB",
        "MongoDB Atlas",
    ]:
        doc.add_paragraph(item, style="List Bullet")

    doc.add_heading("3. Application Features", level=1)
    for item in [
        "Header and footer displayed across all pages",
        "Shipment list loaded through a GET REST API request",
        "Add shipment form with controlled inputs and validation",
        "Update shipment form reused through a route parameter",
        "Delete shipment confirmation and immediate list-state update",
        "API error handling and page-not-found route",
    ]:
        doc.add_paragraph(item, style="List Bullet")

    doc.add_heading("4. Screenshots", level=1)
    for title, description in SCREENSHOTS:
        doc.add_heading(title, level=2)
        doc.add_paragraph(description)
        number = title.replace("Screenshot ", "")
        image_path = SCREENSHOT_DIR / f"Screenshot_{number}.png"
        if image_path.exists():
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(image_path), width=Inches(6.5))
        else:
            table = doc.add_table(rows=1, cols=1)
            table.style = "Table Grid"
            cell = table.cell(0, 0)
            set_cell_text(cell, f"Insert {title} image here", bold=True, size=11, color=(100, 100, 100))
            cell.vertical_alignment = 1
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph()

    doc.add_page_break()
    doc.add_heading("5. Task 8 - Complete Application Test Table", level=1)
    table = doc.add_table(rows=1, cols=4)
    table.style = "Table Grid"
    headers = ["No.", "Action", "Expected Result", "Actual Result / Status"]
    for i, h in enumerate(headers):
        set_cell_text(table.cell(0, i), h, bold=True, size=9)
        set_cell_shading(table.cell(0, i), "1F4E79")
        table.cell(0, i).paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    for no, action, expected in TASK8:
        cells = table.add_row().cells
        set_cell_text(cells[0], no)
        set_cell_text(cells[1], action)
        set_cell_text(cells[2], expected)
        set_cell_text(cells[3], RESULTS[no])

    doc.add_page_break()
    doc.add_heading("6. Task 9 - Answers to Concept Questions", level=1)
    doc.add_paragraph(
        "Note: the supplied lab sheet lists Task 9 in the submission requirements but does not show individual question text. "
        "The following commonly relevant questions cover the completed lab concepts."
    )
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    for i, h in enumerate(["No.", "Question", "Answer"]):
        set_cell_text(table.cell(0, i), h, bold=True, size=9)
        set_cell_shading(table.cell(0, i), "1F4E79")
        table.cell(0, i).paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    for no, question, answer in TASK9:
        cells = table.add_row().cells
        set_cell_text(cells[0], no)
        set_cell_text(cells[1], question)
        set_cell_text(cells[2], answer)

    doc.add_page_break()
    doc.add_heading("7. GitHub Repository Links", level=1)
    doc.add_paragraph("Frontend repository: https://github.com/riviking/shipment-ui")
    doc.add_paragraph("Backend repository: https://github.com/riviking/shipment-api")
    doc.add_heading("8. Conclusion", level=1)
    doc.add_paragraph(
        "The Shipment Management System demonstrates complete frontend-backend integration using React, Axios, React Router, "
        "Spring Boot, and MongoDB. The application supports shipment listing, creation, updating, deletion, validation, routing, "
        "and API error reporting."
    )

    doc.save(DOCX_PATH)


def create_pdf():
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="CenterTitle", parent=styles["Title"], alignment=TA_CENTER, textColor=colors.HexColor("#1F4E79"), fontSize=20, leading=24))
    styles.add(ParagraphStyle(name="Center", parent=styles["Normal"], alignment=TA_CENTER))
    styles.add(ParagraphStyle(name="Section", parent=styles["Heading1"], textColor=colors.HexColor("#1F4E79"), fontSize=16, leading=20))
    styles.add(ParagraphStyle(name="Small", parent=styles["Normal"], fontSize=8, leading=10))

    doc = SimpleDocTemplate(str(PDF_PATH), pagesize=A4, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    story = []
    story += [
        Spacer(1, 35),
        Paragraph("Department of Statistics & Computer Science", styles["Center"]),
        Paragraph("University of Kelaniya", styles["Center"]),
        Spacer(1, 28),
        Paragraph("LABORATORY REPORT", styles["CenterTitle"]),
        Spacer(1, 12),
        Paragraph("COSC 32133 / BECS 32263<br/>Full-Stack Software Development", styles["Center"]),
        Spacer(1, 16),
        Paragraph("Lab Sheet 12: Shipment Management System", styles["CenterTitle"]),
        Spacer(1, 30),
    ]
    cover_data = [
        ["Student Name", STUDENT_NAME],
        ["Index Number", INDEX_NUMBER],
        ["Academic Year", "2024/2025 - Semester II"],
        ["Submission Date", SUBMISSION_DATE],
        ["Frontend Repository", "https://github.com/riviking/shipment-ui"],
        ["Backend Repository", "https://github.com/riviking/shipment-api"],
    ]
    cover = Table(cover_data, colWidths=[150, 300])
    cover.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#D9EAF7")),
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
    ]))
    story.append(cover)
    story.append(PageBreak())

    story.append(Paragraph("1. Introduction", styles["Section"]))
    story.append(Paragraph(
        "This laboratory exercise implements a full-stack Shipment Management System for Ceylon Swift Shipping. "
        "The React and TypeScript frontend communicates with a Spring Boot REST API, while MongoDB Atlas stores the shipment records.",
        styles["Normal"],
    ))
    story.append(Paragraph("2. Technologies Used", styles["Section"]))
    story.append(Paragraph("React, TypeScript, Vite, Bootstrap, Axios, React Router, Spring Boot, Spring Data MongoDB, and MongoDB Atlas.", styles["Normal"]))
    story.append(Paragraph("3. Application Features", styles["Section"]))
    story.append(Paragraph(
        "Header and footer; shipment list; add and update forms; validation; delete confirmation; routing; API error handling.",
        styles["Normal"],
    ))

    story.append(Paragraph("4. Screenshots", styles["Section"]))
    for title, description in SCREENSHOTS:
        story.append(Paragraph(title, styles["Heading2"]))
        story.append(Paragraph(description, styles["Normal"]))
        number = title.replace("Screenshot ", "")
        image_path = SCREENSHOT_DIR / f"Screenshot_{number}.png"
        if image_path.exists():
            story.append(RLImage(str(image_path), width=480, height=270))
        else:
            placeholder = Table([[f"Insert {title} image here"]], colWidths=[480], rowHeights=[150])
            placeholder.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.8, colors.grey),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TEXTCOLOR", (0, 0), (-1, -1), colors.grey),
            ]))
            story.append(placeholder)
        story.append(Spacer(1, 8))

    story.append(PageBreak())
    story.append(Paragraph("5. Task 8 - Complete Application Test Table", styles["Section"]))
    table_data = [["No.", "Action", "Expected Result", "Actual Result / Status"]]
    table_data += [[no, action, expected, RESULTS[no]] for no, action, expected in TASK8]
    task_table = Table(table_data, colWidths=[28, 155, 200, 97], repeatRows=1)
    task_table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E79")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(task_table)

    story.append(PageBreak())
    story.append(Paragraph("6. Task 9 - Answers to Concept Questions", styles["Section"]))
    story.append(Paragraph(
        "Note: the supplied lab sheet lists Task 9 in the submission requirements but does not show individual question text. "
        "The following commonly relevant questions cover the completed lab concepts.",
        styles["Small"],
    ))
    task9_data = [["No.", "Question", "Answer"]]
    task9_data += [[no, question, answer] for no, question, answer in TASK9]
    task9_table = Table(task9_data, colWidths=[28, 155, 297], repeatRows=1)
    task9_table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E79")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(task9_table)

    story.append(PageBreak())
    story.append(Paragraph("7. GitHub Repository Links", styles["Section"]))
    story.append(Paragraph("Frontend repository: https://github.com/riviking/shipment-ui", styles["Normal"]))
    story.append(Paragraph("Backend repository: https://github.com/riviking/shipment-api", styles["Normal"]))
    story.append(Paragraph("8. Conclusion", styles["Section"]))
    story.append(Paragraph(
        "The Shipment Management System demonstrates complete frontend-backend integration using React, Axios, React Router, "
        "Spring Boot, and MongoDB. The application supports shipment listing, creation, updating, deletion, validation, routing, "
        "and API error reporting.",
        styles["Normal"],
    ))
    doc.build(story)


if __name__ == "__main__":
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    create_docx()
    create_pdf()
    shutil.copy2(PDF_PATH, DESKTOP_PDF_PATH)
    print(DOCX_PATH)
    print(PDF_PATH)
