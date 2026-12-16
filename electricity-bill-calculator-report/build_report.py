import os
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.lib.units import inch
from reportlab.platypus import (
    BaseDocTemplate, PageTemplate, Frame, Paragraph, Spacer, Table, TableStyle,
    Image as RLImage, PageBreak, NextPageTemplate
)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT, TA_JUSTIFY

BASE_DIR = r"C:\Users\mdnik\.gemini\antigravity\scratch\electricity_bill_calculator_report"
ASSETS = os.path.join(BASE_DIR, "assets")
VTU_LOGO = os.path.join(ASSETS, "logo_0.jpeg")
VVIT_LOGO = os.path.join(ASSETS, "logo_1.jpeg")
FIG_4_1 = os.path.join(ASSETS, "fig_4_1_architecture.png")
FIG_4_2 = os.path.join(ASSETS, "fig_4_2_flowchart.png")
FIG_4_3 = os.path.join(ASSETS, "fig_4_3_sequence.png")
FIG_7_1 = os.path.join(ASSETS, "fig_7_1_dashboard.png")
FIG_7_2 = os.path.join(ASSETS, "fig_7_2_login.png")

OUT_DOCX = os.path.join(BASE_DIR, "Electricity_Bill_Calculator_Report.docx")
OUT_PDF = os.path.join(BASE_DIR, "Electricity_Bill_Calculator_Report.pdf")

MEMBERS = [
    ("Nikshith MD", "1VJ25AI024"),
    ("Puneeth AY", "1VJ25AI029"),
    ("Shrishant PS", "1VJ25AI039"),
]
TITLE_UPPER = "ELECTRICITY BILL CALCULATOR"
TITLE_CASE = "Electricity Bill Calculator"

# ==============================================================================
# CONTENT DATA
# ==============================================================================
CHAPTERS = {
    "abstract": [
        "The Electricity Bill Calculator is a Java-based application developed to automate electricity consumption tracking and monthly bill computation efficiently. The main purpose of this project is to simplify the process of calculating slab-based electricity tariffs, maintaining consumer meter records, and eliminating manual calculation errors.",
        "The system allows the administrator to add consumer details, record meter readings, compute electricity bills using tiered slab rates and fixed charges, view all generated bills, search for specific consumers, update meter readings, and delete obsolete records. Each consumer is identified using a unique Consumer ID and Meter Number.",
        "This project is developed using Java programming concepts such as classes, objects, constructors, methods, loops, conditional statements, and object-oriented programming (OOP). It provides an organized, accurate, and user-friendly solution that demonstrates how software applications solve practical utility billing problems.",
    ],
    "ch1": {
        "1.1": [
            "The Electricity Bill Calculator is a Java-based micro project designed to simplify and automate the computation of electricity bills for domestic and commercial consumers. It provides a systematic way to record meter readings, apply slab-wise tariff rates, and generate accurate billing summaries.",
            "The system allows the administrator to register new consumers, calculate monthly electricity bills based on units consumed (kWh), view all billing records, search for a specific consumer or bill, update consumer details, and remove outdated records. Each consumer is uniquely identified by a Consumer ID.",
            "The project uses core Java programming concepts such as classes, objects, constructors, methods, loops, conditional statements, and encapsulation. These concepts organize the billing logic cleanly and make the application easy to understand and maintain.",
        ],
        "modules_short": [
            "1. Consumer Registration: Adds new consumer details such as Consumer ID, Name, Meter Number, and Category.",
            "2. Bill Calculation: Computes slab-wise energy charges, fixed charges, and taxes from units consumed.",
            "3. Bill Display: Displays all registered consumers and their generated electricity bills.",
            "4. Bill Search: Finds a consumer bill using Consumer ID or Meter Number.",
            "5. Consumer Update: Modifies existing consumer details, category, or meter readings.",
            "6. Record Delete: Removes consumer and bill records that are no longer required.",
        ],
        "1.2": [
            "Calculating electricity bills manually using paper registers or spreadsheets is time-consuming and prone to arithmetic mistakes, especially when applying multi-tier tariff slabs, fixed charges, and category-specific rates.",
            "Without a centralized system, it becomes difficult for administrators to track Consumer IDs, Meter Numbers, previous and current readings, and historical billing amounts consistently.",
            "Therefore, there is a need to develop a Java-based Electricity Bill Calculator that automates slab-wise tariff computation and provides a simple, reliable way to store, search, update, and manage consumer billing records.",
            "The proposed system aims to reduce manual effort, improve billing accuracy, save processing time, and apply object-oriented Java principles to a real-world utility problem.",
        ],
        "1.3": [
            "The primary motivation behind developing the Electricity Bill Calculator is to eliminate human calculation errors and paperwork associated with manual electricity billing.",
            "This project aims to provide a simple, fast, and user-friendly application where administrators can enter units consumed and immediately obtain an accurate, itemized bill breakdown.",
            "Another key motivation is to apply Java programming concepts—such as classes, objects, constructors, conditional slab logic, loops, and encapsulation—to a practical, everyday engineering problem.",
        ],
        "1.4": [
            "The proposed Electricity Bill Calculator is a Java-based application built to overcome the limitations of manual bill calculation and record keeping. It offers a structured, menu-driven and graphical interface for managing consumer billing digitally.",
            "The system supports registering consumers, computing bills automatically using predefined domestic and commercial tariff slabs, viewing all generated bills, searching by Consumer ID, updating records, and deleting entries when needed.",
            "By encapsulating consumer attributes and billing methods inside dedicated Java classes, the application ensures data integrity, modular design, and reliable performance.",
        ],
        "1.5": [
            ("Chapter 1 Introduction:", "Presents the background, problem statement, motivation, and proposed system for the Electricity Bill Calculator."),
            ("Chapter 2 System Analysis:", "Specifies the feasibility study, along with the functional and non-functional requirements of the system."),
            ("Chapter 3 System Requirements:", "Lists hardware and software requirements, the modules involved, and the technologies used."),
            ("Chapter 4 System Design:", "Describes the logical and architectural design with the system architecture, flowchart, and sequence diagram."),
            ("Chapter 5 System Implementation:", "Gives a module-wise description of how each component was built and integrated."),
            ("Chapter 6 Testing:", "Explains the testing strategy and the test cases used to verify the system."),
            ("Chapter 7 Outputs and Screenshots:", "Shows the output screens of the application and how billing data is processed and displayed."),
            ("Chapter 8 Conclusion:", "Summarizes the project and presents the scope for future enhancements."),
        ],
        "1.6": "The Electricity Bill Calculator is a Java-based micro project developed to automate electricity tariff computation and consumer record management. It enables administrators to add consumers, calculate slab-based bills, view, search, update, and delete billing records efficiently while applying core OOP concepts.",
    },
    "ch2": {
        "2.1": [
            "System Analysis is the process of studying an existing workflow, identifying its bottlenecks, and designing an improved solution. In the Electricity Bill Calculator, system analysis helps define how meter readings, tariff slabs, and consumer records should be structured and processed.",
            "The analysis focuses on essential billing operations such as consumer registration, automated slab-wise calculation, bill viewing, searching, updating, and deletion.",
            "The goal is to minimize manual effort, eliminate billing discrepancies, and improve turnaround time using Java programming and object-oriented design.",
        ],
        "2.2": "A feasibility study evaluates whether the proposed Electricity Bill Calculator is practical and viable across technical, economic, and operational dimensions.",
        "2.2.1": [
            "Technical feasibility determines whether the required software and hardware are readily available to build and run the Electricity Bill Calculator.",
            "The system is developed in Java using OOP concepts such as classes, objects, constructors, methods, and conditional statements, and can be built in IDEs like VS Code, Eclipse, or IntelliJ IDEA.",
            "It requires only a standard computer with the Java Development Kit (JDK) installed.",
            "For persistent storage, MySQL can be integrated via JDBC to store consumer and bill records.",
            "The project is technically feasible because it relies on standard, lightweight, and widely supported technologies.",
        ],
        "2.2.2": "Economic feasibility assesses whether the project is cost-effective. The proposed system is highly economical because it uses Java and open-source development tools such as VS Code, Eclipse, or IntelliJ IDEA, requiring no paid licenses or specialized hardware.",
        "2.2.3": "Operational feasibility evaluates how easily administrators can adopt and operate the system. The Electricity Bill Calculator provides a clean, intuitive interface that simplifies entering meter readings, computing bills, and managing consumer records with minimal training.",
        "2.3": [
            "1. Admin Login: The system shall allow the administrator to log in using valid credentials.",
            "2. Add Consumer: The system shall allow entering and saving Consumer ID, Name, Meter Number, Category, and Units Consumed.",
            "3. Calculate Bill: The system shall compute energy charges using tiered tariff slabs, fixed charges, and applicable tax.",
            "4. View Bills: The system shall display a formatted list of all consumers and their calculated bills.",
            "5. Search Bill: The system shall allow searching for a bill using the unique Consumer ID.",
            "6. Update Consumer: The system shall allow modifying consumer details, category, or units consumed and recalculating the bill.",
            "7. Delete Record: The system shall allow removing a consumer bill record when no longer needed.",
            "8. Input Validation: The system shall validate numeric units and prevent negative values or duplicate Consumer IDs.",
        ],
        "2.4": [
            "1. Usability: The system shall provide a clean, user-friendly interface that is easy to navigate.",
            "2. Performance: Bill calculation, searching, and record updates shall execute instantaneously.",
            "3. Security: Consumer billing records shall be protected from unauthorized access via administrator login.",
            "4. Reliability: The system shall consistently apply tariff slabs and produce accurate totals without errors.",
            "5. Maintainability: Tariff rates and slab thresholds shall be easy to update in the codebase.",
            "6. Scalability: The system shall support adding more consumer records and new tariff categories in the future.",
            "7. Availability: The application shall be available whenever billing operations need to be performed.",
            "8. Data Accuracy: The system shall maintain consistent and validated consumer and billing data.",
        ],
        "2.5": "The system analysis identifies all functional and non-functional requirements needed to build a reliable Electricity Bill Calculator. The feasibility study confirms that the project is technically, economically, and operationally viable using Java programming concepts.",
    },
    "ch3": {
        "hw": [
            ("Processor", "Intel Core i3 or equivalent"),
            ("RAM", "4 GB"),
            ("Hard Disk", "500 GB HDD or 128 GB SSD"),
            ("Operating System", "Windows 10/11"),
            ("Monitor", "Standard display"),
            ("Keyboard", "Standard keyboard"),
            ("Mouse", "Standard mouse"),
        ],
        "sw": [
            ("Programming Language", "Java"),
            ("JDK", "JDK 8 or above"),
            ("IDE", "VS Code / Eclipse / IntelliJ IDEA"),
            ("Frontend", "HTML, CSS, JavaScript"),
            ("Database", "MySQL (if database integration is used)"),
            ("Operating System", "Windows 10/11"),
            ("Browser", "Google Chrome / Microsoft Edge"),
        ],
        "modules": [
            "1. Admin Login Module: Authenticates the administrator before granting access to billing operations.",
            "2. Add Consumer Module: Registers new consumer details including Consumer ID, Name, Meter Number, and Category.",
            "3. Bill Calculation Module: Applies slab-wise unit rates, fixed charges, and tax to compute the total payable amount.",
            "4. View Bills Module: Displays all registered consumers along with units consumed and calculated bill amounts.",
            "5. Search Bill Module: Retrieves a specific consumer's bill record using their unique Consumer ID.",
            "6. Update Consumer Module: Updates units consumed or consumer category and automatically recalculates the bill.",
            "7. Delete Record Module: Removes obsolete consumer and billing records from the system.",
        ],
        "tech": [
            "1. Java: Used as the primary programming language to implement consumer models, slab calculation logic, and billing operations.",
            "2. HTML: Used to structure the user interface in the web-based version.",
            "3. CSS: Used to style the dashboard, tables, and forms for a clean user experience.",
            "4. JavaScript: Used to handle client-side interactions, input validation, and dynamic bill previews.",
        ],
    },
    "ch4": {
        "intro": "System design defines the architecture, components, modules, interfaces, and data flow of the Electricity Bill Calculator to satisfy all specified requirements.",
        "4.1": [
            "Logical design describes the end-to-end data flow of the Electricity Bill Calculator, showing how consumer readings are captured, validated, processed through tariff slabs, stored, and displayed.",
            "1. Input: The administrator enters Consumer ID, Name, Meter Number, Category (Domestic/Commercial), and Units Consumed (kWh).",
            "2. Processing: Java classes and conditional slab logic compute energy charges, fixed meter charges, and tax.",
            "3. Validation: The system checks for non-negative unit values, non-empty fields, and unique Consumer IDs.",
            "4. Storage: Consumer and bill records are stored in an in-memory collection or MySQL database.",
            "5. Output: The system displays the itemized electricity bill and updated summary records.",
        ],
        "4.2": [
            "1. Provide an intuitive interface for administrators to calculate and manage electricity bills.",
            "2. Automate multi-slab tariff computation to eliminate manual arithmetic errors.",
            "3. Simplify adding, viewing, searching, updating, and deleting consumer records.",
            "4. Maintain accurate and organized billing records for every consumer.",
            "5. Improve billing speed and operational efficiency.",
            "6. Apply Java OOP concepts such as classes, objects, constructors, loops, and encapsulation.",
            "7. Keep the architecture modular for future tariff updates or database integration.",
        ],
        "4.3": [
            "1. Requirement Analysis: Identify tariff rules, consumer attributes, and billing features.",
            "2. System Planning: Plan the 3-tier structure, modules, and user workflow.",
            "3. Interface Design: Design a clean login screen and billing dashboard.",
            "4. Database Design: Structure Consumer ID, Name, Meter No., Category, Units, and Total Bill fields.",
            "5. Module Design: Divide the application into Login, Add, Calculate, View, Search, Update, and Delete modules.",
            "6. Coding and Implementation: Implement the billing engine and UI using Java.",
            "7. Testing: Verify slab calculations, edge cases, and CRUD operations.",
            "8. Maintenance: Update tariff rates and add enhancements as required.",
        ],
        "4.4": [
            "1. Presentation Layer: Provides the user interface through which the administrator enters meter readings and views generated bills.",
            "2. Application Layer: Uses Java classes, objects, constructors, and slab-calculation methods to process billing operations.",
            "3. Data Layer: Stores and manages consumer and bill records, including Consumer ID, Name, Meter Number, Units, and Total Amount.",
        ],
        "4.5_desc": "The flowchart illustrates the complete operation of the application step by step: the administrator enters login credentials and, if valid, reaches the main menu. From the main menu the administrator can add consumers, calculate bills, view all bills, search for a bill, update consumer details, or delete records. After each operation, the administrator can choose to continue or log out.",
    },
    "ch5": {
        "intro": [
            "System implementation translates the designed Electricity Bill Calculator into a working Java application by coding, integrating, and testing each module.",
            "Consumer and billing data are encapsulated in a ConsumerBill class containing fields for Consumer ID, Name, Meter Number, Category, Units Consumed, and Total Bill. Records are managed in a collection so every module can access and update them consistently.",
        ],
        "mods": [
            ("5.1 Admin Login Module", "The login module accepts the username and password entered by the administrator and validates them using conditional statements. If valid, the dashboard/main menu is displayed; otherwise an error message is shown and the user is prompted to retry."),
            ("5.2 Add Consumer Module", "This module collects Consumer ID, Name, Meter Number, and Category, and instantiates a new ConsumerBill object via its constructor. Input validation ensures the Consumer ID is unique and no required field is left blank."),
            ("5.3 Bill Calculation Module", "The calculation module accepts units consumed (kWh) and applies tiered slab rates using conditional statements (e.g., 0–100 units, 101–200 units, 201–500 units, and above 500 units), adds fixed meter charges and applicable tax, and stores the computed total."),
            ("5.4 View Bills Module", "The view module iterates through the collection of consumer bill records using loops and displays all details—Consumer ID, Name, Meter Number, Category, Units, and Total Bill—in a structured table."),
            ("5.5 Search Bill Module", "The search module accepts a Consumer ID and traverses the stored records. If a match is found, the consumer's itemized bill details are displayed; otherwise a \"Consumer record not found\" message is shown."),
            ("5.6 Update Consumer Module", "The update module locates a consumer record by Consumer ID and allows the administrator to modify the category or units consumed via setter methods, automatically triggering bill recalculation."),
            ("5.7 Delete Record Module", "The delete module locates the matching Consumer ID and removes the record from the collection while keeping all other records intact, displaying a confirmation message upon completion."),
        ],
    },
    "ch6": {
        "intro": [
            "System testing verifies that the Electricity Bill Calculator meets all functional requirements and computes slab-wise bills accurately across all input ranges.",
            "Each module was tested individually and then integrated end-to-end. The table below lists the executed test cases and their observed results.",
        ],
        "cases": [
            ("Add valid consumer details", "Consumer added successfully"),
            ("Calculate bill for 150 units (Domestic)", "Accurate slab total displayed (Rs. 710)"),
            ("Calculate bill for 410 units (Commercial)", "Accurate commercial slab total displayed (Rs. 3,485)"),
            ("View all bill records", "Complete consumer bill list displayed"),
            ("Search valid Consumer ID", "Matching bill details displayed"),
            ("Search invalid Consumer ID", "Record not found message displayed"),
            ("Update units consumed", "Details and bill total updated successfully"),
            ("Delete consumer record", "Record deleted successfully"),
            ("Enter negative units or invalid input", "Validation error message displayed"),
        ],
        "outro": "All test cases produced the expected results, confirming that the login, consumer management, slab calculation, search, update, and delete modules function reliably.",
    },
    "ch7": {
        "intro": "This chapter presents the output screens of the Electricity Bill Calculator and illustrates how consumer data and billing totals are displayed.",
        "7.1": "After logging in, the administrator reaches the Electricity Bill Calculator Dashboard. The dashboard displays summary cards for Total Consumers, Bills Generated, and Total Units (kWh), along with the Consumer & Bill Records table showing Consumer ID, Name, Meter No., Category, Units, and Total Bill. Action buttons for Add, Calculate, View, Search, Update, and Delete are directly accessible.",
        "7.2": "The Login Page serves as the secure entry point of the application. It restricts access to authorized administrators by requiring valid username and password credentials before opening the billing dashboard.",
    },
    "ch8": {
        "8.1": [
            "The Electricity Bill Calculator successfully demonstrates the practical application of Java programming concepts in automating utility billing. It provides an efficient, accurate way to register consumers, compute slab-based electricity bills, and manage billing records.",
            "Through this project, we gained hands-on experience with classes, objects, constructors, conditional slab logic, loops, encapsulation, and user interface design. Overall, the system eliminates manual calculation errors and provides a reliable foundation for utility bill management.",
        ],
        "8.2": [
            "1. Database Integration: Connect the application to MySQL via JDBC for permanent bill history storage.",
            "2. PDF Bill Receipt Export: Generate downloadable and printable PDF electricity bills for consumers.",
            "3. Online Payment Gateway: Integrate UPI/card payment tracking and paid/unpaid status management.",
            "4. Smart Meter API Integration: Automatically fetch monthly kWh readings from IoT smart meters.",
            "5. SMS / Email Alerts: Send automated bill due-date reminders and payment confirmations to consumers.",
            "6. Cloud Deployment: Host the web interface on the cloud for multi-branch utility access.",
        ],
    },
}

# ==============================================================================
# DOCX GENERATION (python-docx)
# ==============================================================================
def set_cell_shading(cell, fill_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_cell_margins(cell, top=60, bottom=60, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def add_page_border_to_section(section):
    sectPr = section._sectPr
    pgBorders = parse_xml(
        f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
        '<w:top w:val="single" w:sz="12" w:space="24" w:color="000000"/>'
        '<w:left w:val="single" w:sz="12" w:space="24" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="12" w:space="24" w:color="000000"/>'
        '<w:right w:val="single" w:sz="12" w:space="24" w:color="000000"/>'
        '</w:pgBorders>'
    )
    sectPr.append(pgBorders)

def set_para_bottom_border(p, color_hex="E36C0A", sz="12"):
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color_hex}"/></w:pBdr>')
    pPr.append(pBdr)

def set_para_top_border(p, color_hex="E36C0A", sz="12"):
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="{sz}" w:space="4" w:color="{color_hex}"/></w:pBdr>')
    pPr.append(pBdr)

def add_run(p, text, size=12, bold=False, italic=False, underline=False, color=RGBColor(0,0,0), font="Times New Roman"):
    r = p.add_run(text)
    r.font.name = font
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    r.underline = underline
    r.font.color.rgb = color
    return r

def add_p(doc, text="", align=WD_ALIGN_PARAGRAPH.LEFT, size=12, bold=False, italic=False, underline=False,
          color=RGBColor(0,0,0), space_before=0, space_after=6, line_spacing=1.15):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if text:
        add_run(p, text, size=size, bold=bold, italic=italic, underline=underline, color=color)
    return p

def add_page_number_field(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)

def set_section_page_numbering(section, fmt="decimal", start=None):
    sectPr = section._sectPr
    pgNumType = OxmlElement('w:pgNumType')
    pgNumType.set(qn('w:fmt'), fmt)
    if start is not None:
        pgNumType.set(qn('w:start'), str(start))
    sectPr.append(pgNumType)

def build_docx(pdf_page_map):
    doc = Document()
    PURPLE = RGBColor(0x70, 0x30, 0xA0)
    BLUE = RGBColor(0x00, 0x70, 0xC0)
    RED = RGBColor(0xC0, 0x00, 0x00)
    BLACK = RGBColor(0x00, 0x00, 0x00)

    # Section 0: Cover page (page border, no page number)
    s0 = doc.sections[0]
    s0.page_width = Inches(8.5)
    s0.page_height = Inches(11.0)
    s0.top_margin = Inches(0.85)
    s0.bottom_margin = Inches(0.85)
    s0.left_margin = Inches(0.95)
    s0.right_margin = Inches(0.95)
    add_page_border_to_section(s0)

    add_p(doc, "VISVESVARAYA TECHNOLOGICAL\nUNIVERSITY", WD_ALIGN_PARAGRAPH.CENTER, 18, bold=True, color=PURPLE, space_after=4, line_spacing=1.1)
    add_p(doc, "“JNANASANGAMA”, BELAGAVI-590018", WD_ALIGN_PARAGRAPH.CENTER, 14, bold=True, color=PURPLE, space_after=8)

    p_img1 = doc.add_paragraph()
    p_img1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img1.paragraph_format.space_after = Pt(8)
    p_img1.add_run().add_picture(VTU_LOGO, width=Inches(1.1))

    add_p(doc, "MICRO PROJECT", WD_ALIGN_PARAGRAPH.CENTER, 14, bold=True, color=BLACK, space_after=2)
    add_p(doc, "REPORT ON", WD_ALIGN_PARAGRAPH.CENTER, 14, bold=True, color=BLACK, space_after=8)
    add_p(doc, f"“{TITLE_UPPER}”", WD_ALIGN_PARAGRAPH.CENTER, 18, bold=True, italic=True, color=BLUE, space_after=8)
    add_p(doc, "BACHELOR OF ENGINEERING", WD_ALIGN_PARAGRAPH.CENTER, 16, bold=True, color=PURPLE, space_after=4)
    add_p(doc, "IN", WD_ALIGN_PARAGRAPH.CENTER, 13, bold=True, color=PURPLE, space_after=4)
    add_p(doc, "ARTIFICIAL INTELLIGENCE AND MACHINE LEARNING", WD_ALIGN_PARAGRAPH.CENTER, 14, bold=True, color=PURPLE, space_after=10)
    add_p(doc, "Submitted by", WD_ALIGN_PARAGRAPH.CENTER, 14, bold=True, color=RED, space_after=6)

    tbl = doc.add_table(rows=3, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = 'Table Grid'
    for i, (name, usn) in enumerate(MEMBERS):
        for j, val in enumerate([name, usn]):
            c = tbl.cell(i, j)
            c.width = Inches(2.5)
            set_cell_margins(c, top=60, bottom=60, left=100, right=100)
            cp = c.paragraphs[0]
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cp.paragraph_format.space_before = Pt(0)
            cp.paragraph_format.space_after = Pt(0)
            add_run(cp, val, size=12, bold=True, color=BLACK)

    add_p(doc, "Under the Guidance of", WD_ALIGN_PARAGRAPH.CENTER, 14, bold=True, color=BLUE, space_before=10, space_after=4)
    add_p(doc, "Prof. G AMALA", WD_ALIGN_PARAGRAPH.CENTER, 13, bold=True, color=BLUE, space_after=2)
    add_p(doc, "Assistant Professor,", WD_ALIGN_PARAGRAPH.CENTER, 12, color=BLUE, space_after=2)
    add_p(doc, "Dept. of AI&ML,", WD_ALIGN_PARAGRAPH.CENTER, 12, color=BLUE, space_after=2)
    add_p(doc, "VVIT, BENGALURU-560077", WD_ALIGN_PARAGRAPH.CENTER, 12, bold=True, color=BLUE, space_after=8)

    p_img2 = doc.add_paragraph()
    p_img2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img2.paragraph_format.space_after = Pt(8)
    p_img2.add_run().add_picture(VVIT_LOGO, width=Inches(1.05))

    add_p(doc, "DEPARTMENT OF ARTIFICIAL INTELLIGENCE AND MACHINE LEARNING", WD_ALIGN_PARAGRAPH.CENTER, 12, bold=True, color=RED, space_after=3)
    add_p(doc, "VIJAYA VITTALA INSTITUTE OF TECHNOLOGY", WD_ALIGN_PARAGRAPH.CENTER, 15, bold=True, color=RED, space_after=3)
    add_p(doc, "#35/1, Kothanur Post, Off Hennur-Bagalur Road, Bengaluru-560077\n(Affiliated to Visvesvaraya Technological University, Belagavi,\nRecognized by Govt. of Karnataka and Approved by AICTE, New Delhi)\nAccredited by NAAC",
          WD_ALIGN_PARAGRAPH.CENTER, 9, color=BLACK, space_after=0, line_spacing=1.1)

    # Section 1: Front Matter Pages II-VI (with page border, Roman footer)
    s1 = doc.add_section()
    s1.page_width = Inches(8.5)
    s1.page_height = Inches(11.0)
    s1.top_margin = Inches(0.85)
    s1.bottom_margin = Inches(0.85)
    s1.left_margin = Inches(1.0)
    s1.right_margin = Inches(1.0)
    s1.header.is_linked_to_previous = False
    s1.footer.is_linked_to_previous = False
    add_page_border_to_section(s1)
    set_section_page_numbering(s1, fmt="upperRoman", start=2)
    fp = s1.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = fp.add_run()
    fr.font.name = "Times New Roman"
    fr.font.size = Pt(11)
    add_page_number_field(fr)

    # Page II: Certificate
    add_p(doc, "VIJAYA VITTALA INSTITUTE OF TECHNOLOGY", WD_ALIGN_PARAGRAPH.CENTER, 17, bold=True, color=RED, space_after=4)
    add_p(doc, "#35/1, Kothanur Post, Off Hennur-Bagalur Road, Bengaluru-560077\n(Affiliated to Visvesvaraya Technological University, Belagavi,\nRecognized by Govt. of Karnataka and Approved by AICTE, New Delhi)\nAccredited by NAAC",
          WD_ALIGN_PARAGRAPH.CENTER, 10, color=BLACK, space_after=10, line_spacing=1.15)
    add_p(doc, "Department of Artificial Intelligence and Machine Learning", WD_ALIGN_PARAGRAPH.CENTER, 12, bold=True, color=BLACK, space_after=10)
    p_v2 = doc.add_paragraph()
    p_v2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_v2.paragraph_format.space_after = Pt(12)
    p_v2.add_run().add_picture(VVIT_LOGO, width=Inches(1.15))

    add_p(doc, "CERTIFICATE", WD_ALIGN_PARAGRAPH.CENTER, 16, bold=True, underline=True, color=BLUE, space_after=14)

    p_cert = add_p(doc, "", WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=10, line_spacing=1.4)
    add_run(p_cert, "This is to certify that the Micro Project work entitled ", 12)
    add_run(p_cert, f"“{TITLE_UPPER}”", 12, bold=True, italic=True)
    add_run(p_cert, " is a bonafide work carried out by ", 12)
    add_run(p_cert, f"{MEMBERS[0][0]} ({MEMBERS[0][1]})", 12, bold=True)
    add_run(p_cert, ", ", 12)
    add_run(p_cert, f"{MEMBERS[1][0]} ({MEMBERS[1][1]})", 12, bold=True)
    add_run(p_cert, " and ", 12)
    add_run(p_cert, f"{MEMBERS[2][0]} ({MEMBERS[2][1]})", 12, bold=True)
    add_run(p_cert, ", students of Vijaya Vittala Institute of Technology, in partial fulfilment of the requirements for the award of the degree of ", 12)
    add_run(p_cert, "Bachelor of Engineering in Artificial Intelligence and Machine Learning", 12, bold=True)
    add_run(p_cert, " of ", 12)
    add_run(p_cert, "Visvesvaraya Technological University", 12, italic=True)
    add_run(p_cert, ", Belagavi, during the academic year ", 12)
    add_run(p_cert, "2026–2027", 12, bold=True)
    add_run(p_cert, ".", 12)

    add_p(doc, "It is certified that all the corrections and suggestions indicated for internal assessment have been incorporated in the report deposited in the departmental library.", WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=10, line_spacing=1.4)
    p_cert3 = add_p(doc, "", WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=48, line_spacing=1.4)
    add_run(p_cert3, "The ", 12)
    add_run(p_cert3, "Micro Project", 12, bold=True)
    add_run(p_cert3, " report has been approved as it satisfies the academic requirements in respect of the project work prescribed for the said degree.", 12)

    sig_tbl = doc.add_table(rows=1, cols=3)
    sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    sigs = [
        ("Signature of Guide\n", "Prof. G AMALA\n", "Assistant Professor\nDept. of AI&ML\nVVIT"),
        ("Signature of HOD\n", "Dr. Naveen Ghorpade\n", "Professor & HOD\nDept. of AI&ML\nVVIT"),
        ("Signature of Principal\n", "Dr. S.G. Hiremath\n", "Principal,\nVVIT, Bengaluru"),
    ]
    for idx, (l1, l2, l3) in enumerate(sigs):
        c = sig_tbl.cell(0, idx)
        c.width = Inches(2.15)
        sp = c.paragraphs[0]
        sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(sp, "_____________________\n", 11)
        add_run(sp, l1, 11)
        add_run(sp, l2, 11, bold=True)
        add_run(sp, l3, 11)

    doc.add_page_break()

    # Page III: Declaration
    add_p(doc, "DECLARATION", WD_ALIGN_PARAGRAPH.CENTER, 16, bold=True, space_after=16)
    p_d1 = add_p(doc, "", WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=12, line_spacing=1.4)
    add_run(p_d1, "We, ", 12)
    add_run(p_d1, f"{MEMBERS[0][0]}, {MEMBERS[1][0]} and {MEMBERS[2][0]}", 12, bold=True)
    add_run(p_d1, ", students of III Semester, B.E., Department of Artificial Intelligence and Machine Learning, ", 12)
    add_run(p_d1, "Vijaya Vittala Institute of Technology", 12, bold=True)
    add_run(p_d1, ", Bengaluru, hereby declare that the project report entitled ", 12)
    add_run(p_d1, f"“{TITLE_UPPER}”", 12, bold=True, italic=True)
    add_run(p_d1, " embodies the report of our project work carried out independently by us under the guidance of ", 12)
    add_run(p_d1, "Prof. G AMALA", 12, bold=True)
    add_run(p_d1, ", Department of Artificial Intelligence and Machine Learning, ", 12)
    add_run(p_d1, "Vijaya Vittala Institute of Technology", 12, bold=True)
    add_run(p_d1, ", Bengaluru.", 12)

    p_d2 = add_p(doc, "", WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=12, line_spacing=1.4)
    add_run(p_d2, "This work has been undertaken in partial fulfilment of the requirements for the award of the degree of ", 12)
    add_run(p_d2, "Bachelor of Engineering in Artificial Intelligence and Machine Learning", 12, bold=True)
    add_run(p_d2, " by ", 12)
    add_run(p_d2, "Visvesvaraya Technological University (VTU)", 12, bold=True)
    add_run(p_d2, ", Belagavi, during the academic year ", 12)
    add_run(p_d2, "2026–2027", 12, bold=True)
    add_run(p_d2, ".", 12)

    add_p(doc, "We further declare that the contents of this dissertation have not been submitted previously by anyone for the award of any degree or diploma to any other university.",
          WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=56, line_spacing=1.4)

    dtbl = doc.add_table(rows=1, cols=2)
    dtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = dtbl.cell(0, 0), dtbl.cell(0, 1)
    c0.width, c1.width = Inches(3.2), Inches(3.2)
    dp0 = c0.paragraphs[0]
    add_run(dp0, "Place: Bengaluru\n\nDate:", 12)
    dp1 = c1.paragraphs[0]
    dp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_run(dp1, "\n".join(f"{n} ({u})" for n, u in MEMBERS), 12, bold=True)

    doc.add_page_break()

    # Page IV: Acknowledgement
    add_p(doc, "ACKNOWLEDGEMENT", WD_ALIGN_PARAGRAPH.CENTER, 16, bold=True, space_after=14)
    ack_paras = [
        [("We would like to express our sincere gratitude to our Chairperson, ", False), ("Smt. Rukmini", True), (", of ", False), ("Vijaya Vittala Institute of Technology", True), (", for providing the necessary infrastructure and creating a conducive environment for the successful completion of our project.", False)],
        [("We are deeply grateful to ", False), ("Dr. S G Hiremath", True), (", Principal, ", False), ("Vijaya Vittala Institute of Technology", True), (", for giving us the opportunity to undertake this project as part of our curriculum, in partial fulfilment of the requirements for the award of our degree.", False)],
        [("We extend our heartfelt thanks to ", False), ("Dr. Naveen Ghorpade", True), (", Professor and Head, Department of Artificial Intelligence and Machine Learning, ", False), ("Vijaya Vittala Institute of Technology", True), (", for his constant support, encouragement, and for providing the resources necessary to carry out this work.", False)],
        [("We would also like to express our special thanks to our project guide, ", False), ("Prof. G AMALA", True), (", Department of Artificial Intelligence and Machine Learning, ", False), ("Vijaya Vittala Institute of Technology", True), (", for the valuable guidance, consistent encouragement, and unwavering support throughout the course of our project.", False)],
        [("Our sincere thanks also go to all the ", False), ("faculty members", True), (" of the Department of Artificial Intelligence and Machine Learning, ", False), ("Vijaya Vittala Institute of Technology", True), (", for their constant support and guidance during the course of this project.", False)],
        [("Finally, we are immensely grateful to our ", False), ("families and friends", True), (" for their constant encouragement, motivation, and moral support, which were instrumental in the successful completion of this project.", False)],
    ]
    for runs in ack_paras:
        ap = add_p(doc, "", WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=10, line_spacing=1.35)
        for txt, b in runs:
            add_run(ap, txt, 12, bold=b)
    add_p(doc, "\n".join(f"{n} ({u})" for n, u in MEMBERS), WD_ALIGN_PARAGRAPH.RIGHT, 12, bold=True, space_before=30, line_spacing=1.5)

    doc.add_page_break()

    # Page V: Abstract
    add_p(doc, "ABSTRACT", WD_ALIGN_PARAGRAPH.CENTER, 16, bold=True, space_after=14)
    for para in CHAPTERS["abstract"]:
        add_p(doc, para, WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=12, line_spacing=1.45)

    doc.add_page_break()

    # Page VI: Index
    add_p(doc, "INDEX", WD_ALIGN_PARAGRAPH.CENTER, 16, bold=True, space_after=16)
    idx_tbl = doc.add_table(rows=9, cols=3)
    idx_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    idx_tbl.style = 'Table Grid'
    headers = ["Chapter\nNo.", "Title", "Page No."]
    widths = [Inches(1.1), Inches(4.1), Inches(1.2)]
    for j, h in enumerate(headers):
        c = idx_tbl.cell(0, j)
        c.width = widths[j]
        set_cell_margins(c, top=80, bottom=80, left=100, right=100)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(p, h, 12, bold=True)
    idx_rows = [
        ("1", "INTRODUCTION", str(pdf_page_map["ch1"])),
        ("2", "SYSTEM ANALYSIS", str(pdf_page_map["ch2"])),
        ("3", "SYSTEM REQUIREMENTS", str(pdf_page_map["ch3"])),
        ("4", "SYSTEM DESIGN", str(pdf_page_map["ch4"])),
        ("5", "SYSTEM IMPLEMENTATION", str(pdf_page_map["ch5"])),
        ("6", "TESTING", str(pdf_page_map["ch6"])),
        ("7", "OUTPUTS AND SCREENSHOTS", str(pdf_page_map["ch7"])),
        ("8", "CONCLUSION", str(pdf_page_map["ch8"])),
    ]
    for i, row in enumerate(idx_rows, start=1):
        for j, val in enumerate(row):
            c = idx_tbl.cell(i, j)
            c.width = widths[j]
            set_cell_margins(c, top=80, bottom=80, left=100, right=100)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if j != 1 else WD_ALIGN_PARAGRAPH.LEFT
            add_run(p, val, 12, bold=(j == 1))

    # Section 2: Main Chapters (no page border, Arabic page numbers starting at 1, orange header/footer)
    s2 = doc.add_section()
    s2.page_width = Inches(8.5)
    s2.page_height = Inches(11.0)
    s2.top_margin = Inches(0.9)
    s2.bottom_margin = Inches(0.9)
    s2.left_margin = Inches(1.0)
    s2.right_margin = Inches(1.0)
    s2.header.is_linked_to_previous = False
    s2.footer.is_linked_to_previous = False
    set_section_page_numbering(s2, fmt="decimal", start=1)

    hp = s2.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_run(hp, TITLE_CASE, 10)
    set_para_bottom_border(hp, "E36C0A", "12")

    fp2 = s2.footer.paragraphs[0]
    fp2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_para_top_border(fp2, "E36C0A", "12")
    add_run(fp2, "Dept. of AI & ML, VVIT\t2026-27\tPage ", 10)
    fr2 = fp2.add_run()
    fr2.font.name = "Times New Roman"
    fr2.font.size = Pt(10)
    add_page_number_field(fr2)
    # Add tab stops for footer
    tabs = fp2.paragraph_format.tab_stops
    tabs.add_tab_stop(Inches(3.25), WD_ALIGN_PARAGRAPH.CENTER)
    tabs.add_tab_stop(Inches(6.5), WD_ALIGN_PARAGRAPH.RIGHT)

    def ch_title(num, title):
        add_p(doc, f"CHAPTER {num}\n{title}", WD_ALIGN_PARAGRAPH.CENTER, 16, bold=True, space_before=4, space_after=12, line_spacing=1.15)

    def sub_title(title):
        add_p(doc, title, WD_ALIGN_PARAGRAPH.LEFT, 14, bold=True, space_before=10, space_after=6)

    def sub_sub_title(title):
        add_p(doc, title, WD_ALIGN_PARAGRAPH.LEFT, 12, bold=True, space_before=8, space_after=4)

    def body_p(text):
        add_p(doc, text, WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=7, line_spacing=1.3)

    def bullet_p(text):
        p = add_p(doc, "", WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=5, line_spacing=1.25)
        p.paragraph_format.left_indent = Inches(0.3)
        p.paragraph_format.first_line_indent = Inches(-0.18)
        add_run(p, "•  " + text, 12)

    # CHAPTER 1
    ch_title(1, "INTRODUCTION")
    sub_title("1.1 Overview")
    for t in CHAPTERS["ch1"]["1.1"]:
        body_p(t)
    body_p("Main modules of the system:")
    for m in CHAPTERS["ch1"]["modules_short"]:
        p = add_p(doc, m, WD_ALIGN_PARAGRAPH.LEFT, 12, space_after=4, line_spacing=1.25)
        p.paragraph_format.left_indent = Inches(0.25)

    sub_title("1.2 Problem Statement")
    for b in CHAPTERS["ch1"]["1.2"]:
        bullet_p(b)

    sub_title("1.3 Motivation")
    for b in CHAPTERS["ch1"]["1.3"]:
        bullet_p(b)

    sub_title("1.4 Proposed System")
    for t in CHAPTERS["ch1"]["1.4"]:
        body_p(t)

    sub_title("1.5 Report Organization")
    for head, desc in CHAPTERS["ch1"]["1.5"]:
        p = add_p(doc, "", WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=5, line_spacing=1.25)
        add_run(p, head + " ", 12, bold=True)
        add_run(p, desc, 12)

    sub_title("1.6 Introduction Summary")
    body_p(CHAPTERS["ch1"]["1.6"])

    doc.add_page_break()

    # CHAPTER 2
    ch_title(2, "SYSTEM ANALYSIS")
    sub_title("2.1 Introduction to System Analysis")
    for t in CHAPTERS["ch2"]["2.1"]:
        body_p(t)

    sub_title("2.2 Feasibility Study")
    body_p(CHAPTERS["ch2"]["2.2"])
    sub_sub_title("2.2.1 Technical Feasibility")
    for b in CHAPTERS["ch2"]["2.2.1"]:
        bullet_p(b)
    sub_sub_title("2.2.2 Economic Feasibility")
    body_p(CHAPTERS["ch2"]["2.2.2"])
    sub_sub_title("2.2.3 Operational Feasibility")
    body_p(CHAPTERS["ch2"]["2.2.3"])

    sub_title("2.3 Functional Requirements")
    for item in CHAPTERS["ch2"]["2.3"]:
        p = add_p(doc, item, WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=4, line_spacing=1.25)
        p.paragraph_format.left_indent = Inches(0.25)

    sub_title("2.4 Non-Functional Requirements")
    for item in CHAPTERS["ch2"]["2.4"]:
        p = add_p(doc, item, WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=4, line_spacing=1.25)
        p.paragraph_format.left_indent = Inches(0.25)

    sub_title("2.5 System Analysis Summary")
    body_p(CHAPTERS["ch2"]["2.5"])

    doc.add_page_break()

    # CHAPTER 3
    ch_title(3, "SYSTEM REQUIREMENTS")
    body_p("This chapter lists the hardware and software required to develop and run the Electricity Bill Calculator, the modules that make up the system, and the technologies used.")
    sub_title("3.1 Hardware Requirements")
    hw_tbl = doc.add_table(rows=len(CHAPTERS["ch3"]["hw"]) + 1, cols=2)
    hw_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hw_tbl.style = 'Table Grid'
    for j, h in enumerate(["Component", "Minimum Requirement"]):
        c = hw_tbl.cell(0, j)
        c.width = Inches(2.5 if j == 0 else 3.8)
        set_cell_margins(c, 70, 70, 100, 100)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(p, h, 12, bold=True)
    for i, (k, v) in enumerate(CHAPTERS["ch3"]["hw"], start=1):
        for j, val in enumerate([k, v]):
            c = hw_tbl.cell(i, j)
            c.width = Inches(2.5 if j == 0 else 3.8)
            set_cell_margins(c, 60, 60, 100, 100)
            add_run(c.paragraphs[0], val, 12)

    sub_title("3.2 Software Requirements")
    sw_tbl = doc.add_table(rows=len(CHAPTERS["ch3"]["sw"]) + 1, cols=2)
    sw_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    sw_tbl.style = 'Table Grid'
    for j, h in enumerate(["Software Requirement", "Specification"]):
        c = sw_tbl.cell(0, j)
        c.width = Inches(2.5 if j == 0 else 3.8)
        set_cell_margins(c, 70, 70, 100, 100)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(p, h, 12, bold=True)
    for i, (k, v) in enumerate(CHAPTERS["ch3"]["sw"], start=1):
        for j, val in enumerate([k, v]):
            c = sw_tbl.cell(i, j)
            c.width = Inches(2.5 if j == 0 else 3.8)
            set_cell_margins(c, 60, 60, 100, 100)
            add_run(c.paragraphs[0], val, 12)

    sub_title("3.3 Modules Involved")
    for m in CHAPTERS["ch3"]["modules"]:
        p = add_p(doc, m, WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=5, line_spacing=1.25)
        p.paragraph_format.left_indent = Inches(0.25)

    sub_title("3.4 Technologies Used")
    for t in CHAPTERS["ch3"]["tech"]:
        p = add_p(doc, t, WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=5, line_spacing=1.25)
        p.paragraph_format.left_indent = Inches(0.25)

    doc.add_page_break()

    # CHAPTER 4
    ch_title(4, "SYSTEM DESIGN")
    body_p(CHAPTERS["ch4"]["intro"])
    sub_title("4.1 Logical Design")
    body_p(CHAPTERS["ch4"]["4.1"][0])
    for item in CHAPTERS["ch4"]["4.1"][1:]:
        p = add_p(doc, item, WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=4, line_spacing=1.25)
        p.paragraph_format.left_indent = Inches(0.25)

    sub_title("4.2 Design Goal")
    for item in CHAPTERS["ch4"]["4.2"]:
        p = add_p(doc, item, WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=4, line_spacing=1.25)
        p.paragraph_format.left_indent = Inches(0.25)

    sub_title("4.3 The Activity of the Design Process")
    for item in CHAPTERS["ch4"]["4.3"]:
        p = add_p(doc, item, WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=4, line_spacing=1.25)
        p.paragraph_format.left_indent = Inches(0.25)

    sub_title("4.4 Architectural Design")
    for item in CHAPTERS["ch4"]["4.4"]:
        p = add_p(doc, item, WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=4, line_spacing=1.25)
        p.paragraph_format.left_indent = Inches(0.25)

    p_f1 = doc.add_paragraph()
    p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1.paragraph_format.space_before = Pt(8)
    p_f1.add_run().add_picture(FIG_4_1, width=Inches(5.8))
    add_p(doc, "Fig 4.1 System Architecture", WD_ALIGN_PARAGRAPH.CENTER, 11, bold=True, space_after=10)

    sub_title("4.5 Flow Chart")
    p_f2 = doc.add_paragraph()
    p_f2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f2.add_run().add_picture(FIG_4_2, width=Inches(5.2))
    add_p(doc, "Fig 4.2 Flow Chart", WD_ALIGN_PARAGRAPH.CENTER, 11, bold=True, space_after=8)
    body_p(CHAPTERS["ch4"]["4.5_desc"])

    sub_title("4.6 Sequence Diagram")
    p_f3 = doc.add_paragraph()
    p_f3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f3.add_run().add_picture(FIG_4_3, width=Inches(5.8))
    add_p(doc, "Fig 4.3 Sequence Diagram", WD_ALIGN_PARAGRAPH.CENTER, 11, bold=True, space_after=10)

    doc.add_page_break()

    # CHAPTER 5
    ch_title(5, "SYSTEM IMPLEMENTATION")
    for t in CHAPTERS["ch5"]["intro"]:
        body_p(t)
    for m_title, m_desc in CHAPTERS["ch5"]["mods"]:
        sub_title(m_title)
        body_p(m_desc)

    doc.add_page_break()

    # CHAPTER 6
    ch_title(6, "TESTING")
    sub_title("6.1 System Testing")
    for t in CHAPTERS["ch6"]["intro"]:
        body_p(t)
    t_tbl = doc.add_table(rows=len(CHAPTERS["ch6"]["cases"]) + 1, cols=2)
    t_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_tbl.style = 'Table Grid'
    for j, h in enumerate(["Test Case", "Expected Result"]):
        c = t_tbl.cell(0, j)
        c.width = Inches(3.15)
        set_cell_margins(c, 70, 70, 100, 100)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(p, h, 12, bold=True)
    for i, (tc, exp) in enumerate(CHAPTERS["ch6"]["cases"], start=1):
        for j, val in enumerate([tc, exp]):
            c = t_tbl.cell(i, j)
            c.width = Inches(3.15)
            set_cell_margins(c, 60, 60, 100, 100)
            add_run(c.paragraphs[0], val, 12)
    add_p(doc, CHAPTERS["ch6"]["outro"], WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_before=8, space_after=8, line_spacing=1.3)

    doc.add_page_break()

    # CHAPTER 7
    ch_title(7, "OUTPUTS AND SCREENSHOTS")
    body_p(CHAPTERS["ch7"]["intro"])
    sub_title("7.1 Electricity Bill Calculator Dashboard")
    body_p(CHAPTERS["ch7"]["7.1"])
    p_f71 = doc.add_paragraph()
    p_f71.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f71.add_run().add_picture(FIG_7_1, width=Inches(5.8))
    add_p(doc, "Fig 7.1 Electricity Bill Calculator Dashboard", WD_ALIGN_PARAGRAPH.CENTER, 11, bold=True, space_after=10)

    sub_title("7.2 Login Page")
    body_p(CHAPTERS["ch7"]["7.2"])
    p_f72 = doc.add_paragraph()
    p_f72.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f72.add_run().add_picture(FIG_7_2, width=Inches(5.6))
    add_p(doc, "Fig 7.2 Login Page", WD_ALIGN_PARAGRAPH.CENTER, 11, bold=True, space_after=10)

    doc.add_page_break()

    # CHAPTER 8
    ch_title(8, "CONCLUSION")
    sub_title("8.1 Conclusion")
    for t in CHAPTERS["ch8"]["8.1"]:
        body_p(t)
    sub_title("8.2 Scope for Future Work")
    for item in CHAPTERS["ch8"]["8.2"]:
        p = add_p(doc, item, WD_ALIGN_PARAGRAPH.JUSTIFY, 12, space_after=5, line_spacing=1.25)
        p.paragraph_format.left_indent = Inches(0.25)

    doc.save(OUT_DOCX)
    print("Saved DOCX:", OUT_DOCX)


# ==============================================================================
# PDF GENERATION (reportlab) - Exact visual match & auto-tracked Index pages
# ==============================================================================
def build_pdf(pass_num=1, page_map=None):
    if page_map is None:
        page_map = {f"ch{i}": 1 for i in range(1, 9)}

    PURPLE = colors.HexColor("#7030A0")
    BLUE = colors.HexColor("#0070C0")
    RED = colors.HexColor("#C00000")
    ORANGE = colors.HexColor("#E36C0A")
    BLACK = colors.black

    tracked_pages = {}

    class TrackingDocTemplate(BaseDocTemplate):
        def afterFlowable(self, flowable):
            if hasattr(flowable, "_ch_key"):
                tracked_pages[flowable._ch_key] = self.page - 6  # Chapter 1 starts at PDF page 7 -> Page 1

    def draw_cover(canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(BLACK)
        canvas.setLineWidth(1.2)
        canvas.rect(48, 36, letter[0] - 96, letter[1] - 72)
        canvas.restoreState()

    def draw_front_matter(canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(BLACK)
        canvas.setLineWidth(1.2)
        canvas.rect(48, 36, letter[0] - 96, letter[1] - 72)
        romans = {2: "II", 3: "III", 4: "IV", 5: "V", 6: "VI"}
        lbl = romans.get(doc.page, "")
        canvas.setFont("Times-Roman", 11)
        canvas.drawCentredString(letter[0] / 2, 52, lbl)
        canvas.restoreState()

    def draw_chapter(canvas, doc):
        canvas.saveState()
        # Header
        canvas.setFont("Times-Roman", 10)
        canvas.setFillColor(BLACK)
        canvas.drawString(72, letter[1] - 50, TITLE_CASE)
        canvas.setStrokeColor(ORANGE)
        canvas.setLineWidth(1.2)
        canvas.line(72, letter[1] - 56, letter[0] - 72, letter[1] - 56)
        # Footer
        canvas.line(72, 58, letter[0] - 72, 58)
        canvas.setFont("Times-Roman", 10)
        canvas.drawString(72, 44, "Dept. of AI & ML, VVIT")
        canvas.drawCentredString(letter[0] / 2, 44, "2026-27")
        canvas.drawRightString(letter[0] - 72, 44, f"Page {doc.page - 6}")
        canvas.restoreState()

    doc = TrackingDocTemplate(OUT_PDF, pagesize=letter, leftMargin=72, rightMargin=72, topMargin=72, bottomMargin=72)
    f_cover = Frame(64, 50, letter[0] - 128, letter[1] - 100, id="cover")
    f_front = Frame(72, 66, letter[0] - 144, letter[1] - 124, id="front")
    f_chap = Frame(72, 68, letter[0] - 144, letter[1] - 136, id="chap")

    doc.addPageTemplates([
        PageTemplate(id="Cover", frames=[f_cover], onPage=draw_cover),
        PageTemplate(id="Front", frames=[f_front], onPage=draw_front_matter),
        PageTemplate(id="Chap", frames=[f_chap], onPage=draw_chapter),
    ])

    def st(name, size=12, font="Times-Roman", color=BLACK, align=TA_LEFT, leading=None, sb=0, sa=6, li=0, fi=0):
        return ParagraphStyle(
            name, fontName=font, fontSize=size, textColor=color, alignment=align,
            leading=leading or round(size * 1.28, 1), spaceBefore=sb, spaceAfter=sa,
            leftIndent=li, firstLineIndent=fi
        )

    S_BODY = st("Body", 12, "Times-Roman", BLACK, TA_JUSTIFY, 16.5, 0, 7)
    S_BULLET = st("Bullet", 12, "Times-Roman", BLACK, TA_JUSTIFY, 16, 0, 5, li=20, fi=-12)
    S_NUM = st("Num", 12, "Times-Roman", BLACK, TA_JUSTIFY, 16, 0, 5, li=18)
    S_CH = st("Ch", 16, "Times-Bold", BLACK, TA_CENTER, 20, 4, 12)
    S_H1 = st("H1", 14, "Times-Bold", BLACK, TA_LEFT, 18, 10, 6)
    S_H2 = st("H2", 12, "Times-Bold", BLACK, TA_LEFT, 16, 8, 4)
    S_CAP = st("Cap", 11, "Times-Bold", BLACK, TA_CENTER, 14, 4, 10)

    story = []

    # --- PAGE 1: COVER ---
    story.append(Paragraph("VISVESVARAYA TECHNOLOGICAL<br/>UNIVERSITY", st("c1", 18, "Times-Bold", PURPLE, TA_CENTER, 22, 6, 4)))
    story.append(Paragraph("“JNANASANGAMA”, BELAGAVI-590018", st("c2", 14, "Times-Bold", PURPLE, TA_CENTER, 17, 0, 8)))
    story.append(RLImage(VTU_LOGO, width=1.08*inch, height=1.08*inch))
    story.append(Spacer(1, 8))
    story.append(Paragraph("MICRO PROJECT", st("c3", 14, "Times-Bold", BLACK, TA_CENTER, 17, 0, 2)))
    story.append(Paragraph("REPORT ON", st("c4", 14, "Times-Bold", BLACK, TA_CENTER, 17, 0, 8)))
    story.append(Paragraph(f"“{TITLE_UPPER}”", st("c5", 18, "Times-BoldItalic", BLUE, TA_CENTER, 22, 0, 10)))
    story.append(Paragraph("BACHELOR OF ENGINEERING", st("c6", 16, "Times-Bold", PURPLE, TA_CENTER, 19, 0, 4)))
    story.append(Paragraph("IN", st("c7", 13, "Times-Bold", PURPLE, TA_CENTER, 16, 0, 4)))
    story.append(Paragraph("ARTIFICIAL INTELLIGENCE AND MACHINE LEARNING", st("c8", 14, "Times-Bold", PURPLE, TA_CENTER, 17, 0, 10)))
    story.append(Paragraph("Submitted by", st("c9", 14, "Times-Bold", RED, TA_CENTER, 17, 0, 6)))

    mem_data = [[Paragraph(f"<b>{n}</b>", st("m", 12, "Times-Bold", BLACK, TA_CENTER, 14, 0, 0)),
                 Paragraph(f"<b>{u}</b>", st("m", 12, "Times-Bold", BLACK, TA_CENTER, 14, 0, 0))] for n, u in MEMBERS]
    mt = Table(mem_data, colWidths=[2.3*inch, 2.3*inch])
    mt.setStyle(TableStyle([
        ("GRID", (0,0), (-1,-1), 0.8, BLACK),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("TOPPADDING", (0,0), (-1,-1), 5),
        ("BOTTOMPADDING", (0,0), (-1,-1), 5),
    ]))
    story.append(mt)
    story.append(Spacer(1, 10))
    story.append(Paragraph("Under the Guidance of", st("g1", 14, "Times-Bold", BLUE, TA_CENTER, 17, 0, 4)))
    story.append(Paragraph("Prof. G AMALA", st("g2", 13, "Times-Bold", BLUE, TA_CENTER, 16, 0, 2)))
    story.append(Paragraph("Assistant Professor,", st("g3", 12, "Times-Roman", BLUE, TA_CENTER, 15, 0, 2)))
    story.append(Paragraph("Dept. of AI&amp;ML,", st("g4", 12, "Times-Roman", BLUE, TA_CENTER, 15, 0, 2)))
    story.append(Paragraph("VVIT, BENGALURU-560077", st("g5", 12, "Times-Bold", BLUE, TA_CENTER, 15, 0, 8)))
    story.append(RLImage(VVIT_LOGO, width=1.02*inch, height=1.02*inch))
    story.append(Spacer(1, 8))
    story.append(Paragraph("DEPARTMENT OF ARTIFICIAL INTELLIGENCE AND MACHINE LEARNING", st("d1", 11.5, "Times-Bold", RED, TA_CENTER, 14, 0, 3)))
    story.append(Paragraph("VIJAYA VITTALA INSTITUTE OF TECHNOLOGY", st("d2", 15, "Times-Bold", RED, TA_CENTER, 18, 0, 3)))
    story.append(Paragraph(
        "#35/1, Kothanur Post, Off Hennur-Bagalur Road, Bengaluru-560077<br/>"
        "(Affiliated to Visvesvaraya Technological University, Belagavi,<br/>"
        "Recognized by Govt. of Karnataka and Approved by AICTE, New Delhi)<br/>"
        "Accredited by NAAC",
        st("d3", 9, "Times-Roman", BLACK, TA_CENTER, 11.5, 0, 0)
    ))

    story.append(NextPageTemplate("Front"))
    story.append(PageBreak())

    # --- PAGE 2: CERTIFICATE (II) ---
    story.append(Paragraph("VIJAYA VITTALA INSTITUTE OF TECHNOLOGY", st("f2a", 16.5, "Times-Bold", RED, TA_CENTER, 20, 4, 4)))
    story.append(Paragraph(
        "#35/1, Kothanur Post, Off Hennur-Bagalur Road, Bengaluru-560077<br/>"
        "(Affiliated to Visvesvaraya Technological University, Belagavi,<br/>"
        "Recognized by Govt. of Karnataka and Approved by AICTE, New Delhi)<br/>"
        "Accredited by NAAC",
        st("f2b", 10, "Times-Roman", BLACK, TA_CENTER, 13, 0, 10)
    ))
    story.append(Paragraph("Department of Artificial Intelligence and Machine Learning", st("f2c", 12, "Times-Bold", BLACK, TA_CENTER, 15, 0, 10)))
    story.append(RLImage(VVIT_LOGO, width=1.15*inch, height=1.15*inch))
    story.append(Spacer(1, 10))
    story.append(Paragraph("<u>CERTIFICATE</u>", st("f2d", 16, "Times-Bold", BLUE, TA_CENTER, 20, 0, 14)))
    story.append(Paragraph(
        f"This is to certify that the Micro Project work entitled <b><i>“{TITLE_UPPER}”</i></b> is a bonafide work carried out by "
        f"<b>{MEMBERS[0][0]} ({MEMBERS[0][1]})</b>, <b>{MEMBERS[1][0]} ({MEMBERS[1][1]})</b> and <b>{MEMBERS[2][0]} ({MEMBERS[2][1]})</b>, "
        f"students of Vijaya Vittala Institute of Technology, in partial fulfilment of the requirements for the award of the degree of "
        f"<b>Bachelor of Engineering in Artificial Intelligence and Machine Learning</b> of <i>Visvesvaraya Technological University</i>, "
        f"Belagavi, during the academic year <b>2026–2027</b>.",
        st("f2e", 12, "Times-Roman", BLACK, TA_JUSTIFY, 18, 0, 10)
    ))
    story.append(Paragraph(
        "It is certified that all the corrections and suggestions indicated for internal assessment have been incorporated in the report deposited in the departmental library.",
        st("f2f", 12, "Times-Roman", BLACK, TA_JUSTIFY, 18, 0, 10)
    ))
    story.append(Paragraph(
        "The <b>Micro Project</b> report has been approved as it satisfies the academic requirements in respect of the project work prescribed for the said degree.",
        st("f2g", 12, "Times-Roman", BLACK, TA_JUSTIFY, 18, 0, 64)
    ))
    sig_s = st("sigs", 11, "Times-Roman", BLACK, TA_CENTER, 14, 0, 0)
    sig_tbl = Table([[
        Paragraph("____________________<br/>Signature of Guide<br/><b>Prof. G AMALA</b><br/>Assistant Professor<br/>Dept. of AI&amp;ML<br/>VVIT", sig_s),
        Paragraph("____________________<br/>Signature of HOD<br/><b>Dr. Naveen Ghorpade</b><br/>Professor &amp; HOD<br/>Dept. of AI&amp;ML<br/>VVIT", sig_s),
        Paragraph("____________________<br/>Signature of Principal<br/><b>Dr. S.G. Hiremath</b><br/>Principal,<br/>VVIT, Bengaluru", sig_s),
    ]], colWidths=[2.15*inch, 2.15*inch, 2.15*inch])
    sig_tbl.setStyle(TableStyle([("VALIGN", (0,0), (-1,-1), "TOP")]))
    story.append(sig_tbl)
    story.append(PageBreak())

    # --- PAGE 3: DECLARATION (III) ---
    story.append(Paragraph("DECLARATION", st("f3a", 16, "Times-Bold", BLACK, TA_CENTER, 20, 6, 18)))
    story.append(Paragraph(
        f"We, <b>{MEMBERS[0][0]}, {MEMBERS[1][0]} and {MEMBERS[2][0]}</b>, students of III Semester, B.E., Department of Artificial Intelligence and Machine Learning, "
        f"<b>Vijaya Vittala Institute of Technology</b>, Bengaluru, hereby declare that the project report entitled <b><i>“{TITLE_UPPER}”</i></b> embodies the report of our "
        f"project work carried out independently by us under the guidance of <b>Prof. G AMALA</b>, Department of Artificial Intelligence and Machine Learning, "
        f"<b>Vijaya Vittala Institute of Technology</b>, Bengaluru.",
        st("f3b", 12, "Times-Roman", BLACK, TA_JUSTIFY, 18, 0, 12)
    ))
    story.append(Paragraph(
        "This work has been undertaken in partial fulfilment of the requirements for the award of the degree of <b>Bachelor of Engineering in Artificial Intelligence and Machine Learning</b> "
        "by <b>Visvesvaraya Technological University (VTU)</b>, Belagavi, during the academic year <b>2026–2027</b>.",
        st("f3c", 12, "Times-Roman", BLACK, TA_JUSTIFY, 18, 0, 12)
    ))
    story.append(Paragraph(
        "We further declare that the contents of this dissertation have not been submitted previously by anyone for the award of any degree or diploma to any other university.",
        st("f3d", 12, "Times-Roman", BLACK, TA_JUSTIFY, 18, 0, 72)
    ))
    dec_tbl = Table([[
        Paragraph("Place: Bengaluru<br/><br/>Date:", st("dl", 12, "Times-Roman", BLACK, TA_LEFT, 16)),
        Paragraph("<br/>".join(f"<b>{n} ({u})</b>" for n, u in MEMBERS), st("dr", 12, "Times-Bold", BLACK, TA_RIGHT, 20)),
    ]], colWidths=[3.0*inch, 3.4*inch])
    story.append(dec_tbl)
    story.append(PageBreak())

    # --- PAGE 4: ACKNOWLEDGEMENT (IV) ---
    story.append(Paragraph("ACKNOWLEDGEMENT", st("f4a", 16, "Times-Bold", BLACK, TA_CENTER, 20, 6, 16)))
    acks = [
        "We would like to express our sincere gratitude to our Chairperson, <b>Smt. Rukmini</b>, of <b>Vijaya Vittala Institute of Technology</b>, for providing the necessary infrastructure and creating a conducive environment for the successful completion of our project.",
        "We are deeply grateful to <b>Dr. S G Hiremath</b>, Principal, <b>Vijaya Vittala Institute of Technology</b>, for giving us the opportunity to undertake this project as part of our curriculum, in partial fulfilment of the requirements for the award of our degree.",
        "We extend our heartfelt thanks to <b>Dr. Naveen Ghorpade</b>, Professor and Head, Department of Artificial Intelligence and Machine Learning, <b>Vijaya Vittala Institute of Technology</b>, for his constant support, encouragement, and for providing the resources necessary to carry out this work.",
        "We would also like to express our special thanks to our project guide, <b>Prof. G AMALA</b>, Department of Artificial Intelligence and Machine Learning, <b>Vijaya Vittala Institute of Technology</b>, for the valuable guidance, consistent encouragement, and unwavering support throughout the course of our project.",
        "Our sincere thanks also go to all the <b>faculty members</b> of the Department of Artificial Intelligence and Machine Learning, <b>Vijaya Vittala Institute of Technology</b>, for their constant support and guidance during the course of this project.",
        "Finally, we are immensely grateful to our <b>families and friends</b> for their constant encouragement, motivation, and moral support, which were instrumental in the successful completion of this project.",
    ]
    for a in acks:
        story.append(Paragraph(a, st("ak", 12, "Times-Roman", BLACK, TA_JUSTIFY, 17, 0, 10)))
    story.append(Spacer(1, 30))
    story.append(Paragraph("<br/>".join(f"<b>{n} ({u})</b>" for n, u in MEMBERS), st("akr", 12, "Times-Bold", BLACK, TA_RIGHT, 20)))
    story.append(PageBreak())

    # --- PAGE 5: ABSTRACT (V) ---
    story.append(Paragraph("ABSTRACT", st("f5a", 16, "Times-Bold", BLACK, TA_CENTER, 20, 6, 16)))
    for p in CHAPTERS["abstract"]:
        story.append(Paragraph(p, st("ab", 12, "Times-Roman", BLACK, TA_JUSTIFY, 18, 0, 12)))
    story.append(PageBreak())

    # --- PAGE 6: INDEX (VI) ---
    story.append(Paragraph("INDEX", st("f6a", 16, "Times-Bold", BLACK, TA_CENTER, 20, 6, 18)))
    idx_h = st("ih", 12, "Times-Bold", BLACK, TA_CENTER, 15)
    idx_l = st("il", 12, "Times-Bold", BLACK, TA_LEFT, 15)
    idx_c = st("ic", 12, "Times-Roman", BLACK, TA_CENTER, 15)
    idx_rows = [[Paragraph("Chapter<br/>No.", idx_h), Paragraph("Title", idx_h), Paragraph("Page No.", idx_h)]]
    ch_names = [
        ("1", "INTRODUCTION", "ch1"),
        ("2", "SYSTEM ANALYSIS", "ch2"),
        ("3", "SYSTEM REQUIREMENTS", "ch3"),
        ("4", "SYSTEM DESIGN", "ch4"),
        ("5", "SYSTEM IMPLEMENTATION", "ch5"),
        ("6", "TESTING", "ch6"),
        ("7", "OUTPUTS AND SCREENSHOTS", "ch7"),
        ("8", "CONCLUSION", "ch8"),
    ]
    for num, title, key in ch_names:
        idx_rows.append([Paragraph(num, idx_c), Paragraph(title, idx_l), Paragraph(str(page_map[key]), idx_c)])
    it = Table(idx_rows, colWidths=[1.1*inch, 4.1*inch, 1.2*inch])
    it.setStyle(TableStyle([
        ("GRID", (0,0), (-1,-1), 0.9, BLACK),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("TOPPADDING", (0,0), (-1,-1), 7),
        ("BOTTOMPADDING", (0,0), (-1,-1), 7),
        ("LEFTPADDING", (0,0), (-1,-1), 8),
    ]))
    story.append(it)

    story.append(NextPageTemplate("Chap"))
    story.append(PageBreak())

    def ch_marker(key, title):
        p = Paragraph(title, S_CH)
        p._ch_key = key
        story.append(p)

    # CHAPTER 1
    ch_marker("ch1", "CHAPTER 1<br/>INTRODUCTION")
    story.append(Paragraph("1.1 Overview", S_H1))
    for t in CHAPTERS["ch1"]["1.1"]:
        story.append(Paragraph(t, S_BODY))
    story.append(Paragraph("Main modules of the system:", S_BODY))
    for m in CHAPTERS["ch1"]["modules_short"]:
        story.append(Paragraph(m, S_NUM))
    story.append(Paragraph("1.2 Problem Statement", S_H1))
    for b in CHAPTERS["ch1"]["1.2"]:
        story.append(Paragraph("•  " + b, S_BULLET))
    story.append(Paragraph("1.3 Motivation", S_H1))
    for b in CHAPTERS["ch1"]["1.3"]:
        story.append(Paragraph("•  " + b, S_BULLET))
    story.append(Paragraph("1.4 Proposed System", S_H1))
    for t in CHAPTERS["ch1"]["1.4"]:
        story.append(Paragraph(t, S_BODY))
    story.append(Paragraph("1.5 Report Organization", S_H1))
    for h, d in CHAPTERS["ch1"]["1.5"]:
        story.append(Paragraph(f"<b>{h}</b> {d}", S_BODY))
    story.append(Paragraph("1.6 Introduction Summary", S_H1))
    story.append(Paragraph(CHAPTERS["ch1"]["1.6"], S_BODY))
    story.append(PageBreak())

    # CHAPTER 2
    ch_marker("ch2", "CHAPTER 2<br/>SYSTEM ANALYSIS")
    story.append(Paragraph("2.1 Introduction to System Analysis", S_H1))
    for t in CHAPTERS["ch2"]["2.1"]:
        story.append(Paragraph(t, S_BODY))
    story.append(Paragraph("2.2 Feasibility Study", S_H1))
    story.append(Paragraph(CHAPTERS["ch2"]["2.2"], S_BODY))
    story.append(Paragraph("2.2.1 Technical Feasibility", S_H2))
    for b in CHAPTERS["ch2"]["2.2.1"]:
        story.append(Paragraph("•  " + b, S_BULLET))
    story.append(Paragraph("2.2.2 Economic Feasibility", S_H2))
    story.append(Paragraph(CHAPTERS["ch2"]["2.2.2"], S_BODY))
    story.append(Paragraph("2.2.3 Operational Feasibility", S_H2))
    story.append(Paragraph(CHAPTERS["ch2"]["2.2.3"], S_BODY))
    story.append(Paragraph("2.3 Functional Requirements", S_H1))
    for item in CHAPTERS["ch2"]["2.3"]:
        story.append(Paragraph(item, S_NUM))
    story.append(Paragraph("2.4 Non-Functional Requirements", S_H1))
    for item in CHAPTERS["ch2"]["2.4"]:
        story.append(Paragraph(item, S_NUM))
    story.append(Paragraph("2.5 System Analysis Summary", S_H1))
    story.append(Paragraph(CHAPTERS["ch2"]["2.5"], S_BODY))
    story.append(PageBreak())

    # CHAPTER 3
    ch_marker("ch3", "CHAPTER 3<br/>SYSTEM REQUIREMENTS")
    story.append(Paragraph("This chapter lists the hardware and software required to develop and run the Electricity Bill Calculator, the modules that make up the system, and the technologies used.", S_BODY))
    story.append(Paragraph("3.1 Hardware Requirements", S_H1))
    th = st("th", 12, "Times-Bold", BLACK, TA_CENTER, 15)
    td = st("td", 12, "Times-Roman", BLACK, TA_LEFT, 15)
    hw_rows = [[Paragraph("Component", th), Paragraph("Minimum Requirement", th)]] + [[Paragraph(k, td), Paragraph(v, td)] for k, v in CHAPTERS["ch3"]["hw"]]
    t_hw = Table(hw_rows, colWidths=[2.5*inch, 3.9*inch])
    t_hw.setStyle(TableStyle([("GRID", (0,0), (-1,-1), 0.8, BLACK), ("TOPPADDING", (0,0), (-1,-1), 5), ("BOTTOMPADDING", (0,0), (-1,-1), 5)]))
    story.append(t_hw)

    story.append(Paragraph("3.2 Software Requirements", S_H1))
    sw_rows = [[Paragraph("Software Requirement", th), Paragraph("Specification", th)]] + [[Paragraph(k, td), Paragraph(v, td)] for k, v in CHAPTERS["ch3"]["sw"]]
    t_sw = Table(sw_rows, colWidths=[2.5*inch, 3.9*inch])
    t_sw.setStyle(TableStyle([("GRID", (0,0), (-1,-1), 0.8, BLACK), ("TOPPADDING", (0,0), (-1,-1), 5), ("BOTTOMPADDING", (0,0), (-1,-1), 5)]))
    story.append(t_sw)

    story.append(Paragraph("3.3 Modules Involved", S_H1))
    for m in CHAPTERS["ch3"]["modules"]:
        story.append(Paragraph(m, S_NUM))
    story.append(Paragraph("3.4 Technologies Used", S_H1))
    for t in CHAPTERS["ch3"]["tech"]:
        story.append(Paragraph(t, S_NUM))
    story.append(PageBreak())

    # CHAPTER 4
    ch_marker("ch4", "CHAPTER 4<br/>SYSTEM DESIGN")
    story.append(Paragraph(CHAPTERS["ch4"]["intro"], S_BODY))
    story.append(Paragraph("4.1 Logical Design", S_H1))
    story.append(Paragraph(CHAPTERS["ch4"]["4.1"][0], S_BODY))
    for item in CHAPTERS["ch4"]["4.1"][1:]:
        story.append(Paragraph(item, S_NUM))
    story.append(Paragraph("4.2 Design Goal", S_H1))
    for item in CHAPTERS["ch4"]["4.2"]:
        story.append(Paragraph(item, S_NUM))
    story.append(Paragraph("4.3 The Activity of the Design Process", S_H1))
    for item in CHAPTERS["ch4"]["4.3"]:
        story.append(Paragraph(item, S_NUM))
    story.append(Paragraph("4.4 Architectural Design", S_H1))
    for item in CHAPTERS["ch4"]["4.4"]:
        story.append(Paragraph(item, S_NUM))
    story.append(Spacer(1, 8))
    story.append(RLImage(FIG_4_1, width=5.8*inch, height=5.8*inch*(564/944)))
    story.append(Paragraph("Fig 4.1 System Architecture", S_CAP))

    story.append(Paragraph("4.5 Flow Chart", S_H1))
    story.append(RLImage(FIG_4_2, width=5.0*inch, height=5.0*inch*(638/776)))
    story.append(Paragraph("Fig 4.2 Flow Chart", S_CAP))
    story.append(Paragraph(CHAPTERS["ch4"]["4.5_desc"], S_BODY))

    story.append(Paragraph("4.6 Sequence Diagram", S_H1))
    story.append(RLImage(FIG_4_3, width=5.8*inch, height=5.8*inch*(472/836)))
    story.append(Paragraph("Fig 4.3 Sequence Diagram", S_CAP))
    story.append(PageBreak())

    # CHAPTER 5
    ch_marker("ch5", "CHAPTER 5<br/>SYSTEM IMPLEMENTATION")
    for t in CHAPTERS["ch5"]["intro"]:
        story.append(Paragraph(t, S_BODY))
    for mt_title, mt_desc in CHAPTERS["ch5"]["mods"]:
        story.append(Paragraph(mt_title, S_H1))
        story.append(Paragraph(mt_desc, S_BODY))
    story.append(PageBreak())

    # CHAPTER 6
    ch_marker("ch6", "CHAPTER 6<br/>TESTING")
    story.append(Paragraph("6.1 System Testing", S_H1))
    for t in CHAPTERS["ch6"]["intro"]:
        story.append(Paragraph(t, S_BODY))
    tc_rows = [[Paragraph("Test Case", th), Paragraph("Expected Result", th)]] + [[Paragraph(a, td), Paragraph(b, td)] for a, b in CHAPTERS["ch6"]["cases"]]
    t_tc = Table(tc_rows, colWidths=[3.2*inch, 3.2*inch])
    t_tc.setStyle(TableStyle([("GRID", (0,0), (-1,-1), 0.8, BLACK), ("TOPPADDING", (0,0), (-1,-1), 5), ("BOTTOMPADDING", (0,0), (-1,-1), 5)]))
    story.append(t_tc)
    story.append(Spacer(1, 8))
    story.append(Paragraph(CHAPTERS["ch6"]["outro"], S_BODY))
    story.append(PageBreak())

    # CHAPTER 7
    ch_marker("ch7", "CHAPTER 7<br/>OUTPUTS AND SCREENSHOTS")
    story.append(Paragraph(CHAPTERS["ch7"]["intro"], S_BODY))
    story.append(Paragraph("7.1 Electricity Bill Calculator Dashboard", S_H1))
    story.append(Paragraph(CHAPTERS["ch7"]["7.1"], S_BODY))
    story.append(RLImage(FIG_7_1, width=5.8*inch, height=5.8*inch*(477/932)))
    story.append(Paragraph("Fig 7.1 Electricity Bill Calculator Dashboard", S_CAP))
    story.append(Paragraph("7.2 Login Page", S_H1))
    story.append(Paragraph(CHAPTERS["ch7"]["7.2"], S_BODY))
    story.append(RLImage(FIG_7_2, width=5.6*inch, height=5.6*inch*(413/872)))
    story.append(Paragraph("Fig 7.2 Login Page", S_CAP))
    story.append(PageBreak())

    # CHAPTER 8
    ch_marker("ch8", "CHAPTER 8<br/>CONCLUSION")
    story.append(Paragraph("8.1 Conclusion", S_H1))
    for t in CHAPTERS["ch8"]["8.1"]:
        story.append(Paragraph(t, S_BODY))
    story.append(Paragraph("8.2 Scope for Future Work", S_H1))
    for item in CHAPTERS["ch8"]["8.2"]:
        story.append(Paragraph(item, S_NUM))

    doc.build(story)
    return tracked_pages

if __name__ == "__main__":
    p_map = build_pdf(pass_num=1)
    print("Pass 1 chapter pages:", p_map)
    p_map2 = build_pdf(pass_num=2, page_map=p_map)
    print("Saved PDF:", OUT_PDF)
    build_docx(p_map2)
