import os
import sys

# Reuse the exact layout/builder helpers from the first project while swapping content & members
sys.path.insert(0, r"C:\Users\mdnik\.gemini\antigravity\scratch\electricity_bill_calculator_report")
import build_report as br

BASE_DIR = r"C:\Users\mdnik\.gemini\antigravity\scratch\library_management_system_report"
ASSETS = os.path.join(BASE_DIR, "assets")

br.BASE_DIR = BASE_DIR
br.ASSETS = ASSETS
br.VTU_LOGO = os.path.join(ASSETS, "logo_0.jpeg")
br.VVIT_LOGO = os.path.join(ASSETS, "logo_1.jpeg")
br.FIG_4_1 = os.path.join(ASSETS, "fig_4_1_architecture.png")
br.FIG_4_2 = os.path.join(ASSETS, "fig_4_2_flowchart.png")
br.FIG_4_3 = os.path.join(ASSETS, "fig_4_3_sequence.png")
br.FIG_7_1 = os.path.join(ASSETS, "fig_7_1_dashboard.png")
br.FIG_7_2 = os.path.join(ASSETS, "fig_7_2_login.png")

br.OUT_DOCX = os.path.join(BASE_DIR, "Library_Management_System_Report.docx")
br.OUT_PDF = os.path.join(BASE_DIR, "Library_Management_System_Report.pdf")

br.MEMBERS = [
    ("Mahesh B", "1VJ25AI013"),
    ("Mahmadasakib K", "1VJ25AI014"),
    ("Nikeel B", "1VJ25AI023"),
]
br.TITLE_UPPER = "LIBRARY MANAGEMENT SYSTEM"
br.TITLE_CASE = "Library Management System"

br.CHAPTERS = {
    "abstract": [
        "The Library Management System is a Java-based application developed to automate book cataloging, circulation tracking, and member record management in an academic library. The main purpose of this project is to simplify maintaining book inventories and eliminate manual register errors.",
        "The system allows the librarian to add new books, view the complete book catalog, search for books by Book ID or Title, issue books to students, record book returns, and delete outdated records. Each book is uniquely identified by a Book ID for accurate tracking.",
        "This project is developed using Java programming concepts such as classes, objects, constructors, methods, loops, conditional statements, and object-oriented programming (OOP). It provides an organized, reliable, and user-friendly solution for managing library operations.",
    ],
    "ch1": {
        "1.1": [
            "The Library Management System is a Java-based micro project designed to simplify and modernize the management of books and circulation records in an institution. It provides a systematic workflow for librarians to maintain book inventories and track issued or available copies.",
            "The system enables the librarian to add new books, view all cataloged titles, search for specific books, issue books to members, process returns, and remove obsolete entries. Every book is tracked using a unique Book ID.",
            "The project uses Java programming concepts such as classes, objects, constructors, methods, loops, conditional statements, and encapsulation, making the application modular, readable, and easy to maintain.",
        ],
        "modules_short": [
            "1. Book Registration: Adds new books with Book ID, Title, Author, Category, and Availability.",
            "2. Catalog Display: Shows all books currently registered in the library.",
            "3. Book Search: Finds a specific book using Book ID or Title.",
            "4. Issue Book: Assigns an available book to a student or library member.",
            "5. Return Book: Updates book availability when a borrowed book is returned.",
            "6. Delete Book: Removes damaged or outdated book records from the catalog.",
        ],
        "1.2": [
            "Maintaining library book registers manually is time-consuming and prone to misplaced entries, duplicate records, and difficulty verifying whether a book is currently available or issued.",
            "Without a centralized digital system, librarians struggle to track Book IDs, Authors, Categories, and borrower details accurately.",
            "Therefore, there is a need to develop a Java-based Library Management System that streamlines cataloging, searching, issuing, returning, and deleting book records.",
            "The proposed system reduces manual paperwork, improves accuracy, saves time, and applies object-oriented Java principles to a real-world institutional workflow.",
        ],
        "1.3": [
            "The main motivation behind developing the Library Management System is to eliminate manual ledger errors and speed up daily book circulation tasks.",
            "This project aims to provide a clean, user-friendly interface where librarians can quickly check book availability, issue or return books, and keep the catalog up to date.",
            "Another motivation is to apply Java programming concepts—including classes, objects, constructors, loops, conditional statements, and encapsulation—to a practical software engineering problem.",
        ],
        "1.4": [
            "The proposed Library Management System is a Java-based application built to overcome the drawbacks of manual library record keeping. It offers an organized, digital platform for managing book inventories and circulation.",
            "The system supports adding books, viewing the catalog, searching by Book ID, issuing books to members, recording returns, and deleting records when necessary.",
            "By encapsulating book attributes and circulation logic within dedicated Java classes, the application ensures data consistency and clean maintainability.",
        ],
        "1.5": [
            ("Chapter 1 Introduction:", "Presents the background, problem statement, motivation, and proposed system for the Library Management System."),
            ("Chapter 2 System Analysis:", "Specifies the feasibility study, along with the functional and non-functional requirements of the system."),
            ("Chapter 3 System Requirements:", "Lists hardware and software requirements, the modules involved, and the technologies used."),
            ("Chapter 4 System Design:", "Describes the logical and architectural design with the system architecture, flowchart, and sequence diagram."),
            ("Chapter 5 System Implementation:", "Gives a module-wise description of how each component was built and integrated."),
            ("Chapter 6 Testing:", "Explains the testing strategy and the test cases used to verify the system."),
            ("Chapter 7 Outputs and Screenshots:", "Shows the output screens of the application and how catalog data is displayed."),
            ("Chapter 8 Conclusion:", "Summarizes the project and presents the scope for future enhancements."),
        ],
        "1.6": "The Library Management System is a Java-based micro project developed to simplify book cataloging and circulation management. It helps librarians add, view, search, issue, return, and delete book records efficiently while applying core OOP concepts.",
    },
    "ch2": {
        "2.1": [
            "System Analysis is the process of studying an existing workflow, identifying its limitations, and designing an effective digital solution. In the Library Management System, system analysis defines how books, availability status, and circulation actions are managed.",
            "The analysis focuses on core library operations such as adding books, displaying the catalog, searching by Book ID, issuing and returning books, and deleting records.",
            "The system aims to reduce manual effort, prevent inventory discrepancies, and improve efficiency using Java and object-oriented principles.",
        ],
        "2.2": "A feasibility study evaluates whether the proposed Library Management System is practical and viable across technical, economic, and operational dimensions.",
        "2.2.1": [
            "Technical feasibility determines whether the required software and hardware are available to develop and run the Library Management System.",
            "The system is built using Java and OOP concepts such as classes, objects, constructors, methods, and loops, and can be developed in IDEs like VS Code, Eclipse, or IntelliJ IDEA.",
            "It requires only a standard computer with the Java Development Kit (JDK) installed.",
            "If persistent storage is needed, MySQL can be integrated via JDBC to store book and circulation records.",
            "The project is technically feasible because it uses standard, lightweight, and widely available technologies.",
        ],
        "2.2.2": "Economic feasibility evaluates whether the project is cost-effective. The proposed system is economical because it uses Java and free development tools such as VS Code, Eclipse, or IntelliJ IDEA without requiring licensed software or expensive hardware.",
        "2.2.3": "Operational feasibility determines whether librarians can easily adopt and operate the system. The Library Management System provides an intuitive interface that simplifies cataloging, searching, and issuing books without extensive training.",
        "2.3": [
            "1. Librarian Login: The system shall allow the librarian to log in using valid credentials.",
            "2. Add Book: The system shall allow entering and saving Book ID, Title, Author, Category, and Status.",
            "3. View Books: The system shall display all books registered in the library catalog.",
            "4. Search Book: The system shall allow searching for a book using its unique Book ID.",
            "5. Issue Book: The system shall allow issuing an available book to a member and updating its status.",
            "6. Return Book: The system shall allow marking a returned book as available again.",
            "7. Delete Book: The system shall allow removing obsolete book records from the catalog.",
            "8. Input Validation: The system shall validate inputs and prevent duplicate Book IDs or empty fields.",
        ],
        "2.4": [
            "1. Usability: The system shall provide a simple, user-friendly interface for daily library tasks.",
            "2. Performance: Searching, issuing, and updating book records shall execute quickly.",
            "3. Security: Library catalog modifications shall be restricted to authenticated librarians.",
            "4. Reliability: The system shall accurately track book availability without status conflicts.",
            "5. Maintainability: The codebase shall be modular and easy to extend with new features.",
            "6. Scalability: The system shall support growing book catalogs and member records.",
            "7. Availability: The application shall be accessible whenever library operations are needed.",
            "8. Data Accuracy: The system shall maintain consistent book and circulation status.",
        ],
        "2.5": "The system analysis identifies all functional and non-functional requirements for an efficient Library Management System. The feasibility study confirms that the project is technically, economically, and operationally viable using Java.",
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
            "1. Librarian Login Module: Authenticates the librarian before granting access to the catalog.",
            "2. Add Book Module: Registers new book details including Book ID, Title, Author, and Category.",
            "3. View Books Module: Displays the complete list of books and their current availability status.",
            "4. Search Book Module: Locates a specific book using its unique Book ID.",
            "5. Issue Book Module: Assigns an available book to a member and updates its status to Issued.",
            "6. Return Book Module: Restores the status of a returned book back to Available.",
            "7. Delete Book Module: Removes outdated or damaged book records from the system.",
        ],
        "tech": [
            "1. Java: Used as the primary programming language to implement book models, circulation rules, and catalog operations.",
            "2. HTML: Used to create the structure of the web-based library interface.",
            "3. CSS: Used to style the dashboard, catalog tables, and forms for a clean layout.",
            "4. JavaScript: Used to handle frontend interactions, search filtering, and input validation.",
        ],
    },
    "ch4": {
        "intro": "System design defines the architecture, components, modules, interfaces, and data flow of the Library Management System to satisfy all specified requirements.",
        "4.1": [
            "Logical design describes how the Library Management System receives book and circulation requests, validates them, updates catalog state, and displays results.",
            "1. Input: The librarian enters Book ID, Title, Author, Category, or borrower details.",
            "2. Processing: Java classes and methods process catalog additions, searches, issues, and returns.",
            "3. Validation: The system verifies unique Book IDs, non-empty fields, and availability before issuing.",
            "4. Storage: Book and circulation records are stored in an in-memory collection or MySQL database.",
            "5. Output: The system displays the updated book catalog and confirmation messages.",
        ],
        "4.2": [
            "1. Provide an easy-to-use interface for librarians to manage books and circulation.",
            "2. Simplify adding, viewing, searching, issuing, returning, and deleting book records.",
            "3. Eliminate manual register errors and speed up book lookup.",
            "4. Maintain accurate real-time availability status for every book.",
            "5. Improve operational efficiency in library administration.",
            "6. Apply Java OOP concepts such as classes, objects, constructors, loops, and encapsulation.",
            "7. Keep the architecture flexible for future database and barcode enhancements.",
        ],
        "4.3": [
            "1. Requirement Analysis: Identify cataloging and circulation workflows needed by librarians.",
            "2. System Planning: Plan the 3-tier architecture, modules, and navigation flow.",
            "3. Interface Design: Design a clean login page and library management dashboard.",
            "4. Database Design: Structure Book ID, Title, Author, Category, and Status fields.",
            "5. Module Design: Divide the system into Login, Add, View, Search, Issue, Return, and Delete modules.",
            "6. Coding and Implementation: Build the application logic and UI using Java.",
            "7. Testing: Verify each module and circulation transition with test cases.",
            "8. Maintenance: Update catalog features and refine performance as needed.",
        ],
        "4.4": [
            "1. Presentation Layer: Provides the user interface through which the librarian manages books and views catalog status.",
            "2. Application Layer: Uses Java classes, objects, constructors, and methods to execute catalog and circulation logic.",
            "3. Data Layer: Stores and manages book records, including Book ID, Title, Author, Category, and Status.",
        ],
        "4.5_desc": "The flowchart illustrates the complete operation of the application step by step: the librarian enters login credentials and, if valid, reaches the main menu. From the main menu the librarian can add books, view the catalog, search for a book, issue or return books, or delete records. After each operation, the librarian can choose to continue or log out.",
    },
    "ch5": {
        "intro": [
            "System implementation converts the designed Library Management System into a working Java application by coding, integrating, and testing each module.",
            "Book details are encapsulated in a Book class with fields for Book ID, Title, Author, Category, and Availability Status. Records are stored in a collection so every module can access and update them consistently.",
        ],
        "mods": [
            ("5.1 Librarian Login Module", "The login module accepts the username and password entered by the librarian and validates them using conditional statements. If valid, the dashboard is displayed; otherwise an error message is shown and the user is prompted to try again."),
            ("5.2 Add Book Module", "This module collects Book ID, Title, Author, and Category, and creates a new Book object using its constructor. Input validation checks that the Book ID is unique and no required field is empty before saving."),
            ("5.3 View Books Module", "The view module uses loops to iterate over the collection of book records and displays all cataloged books along with their availability status in a structured format."),
            ("5.4 Search Book Module", "The search module accepts a Book ID from the librarian and traverses the catalog using conditional statements. If a match is found, the book details are displayed; otherwise a \"Book not found\" message is shown."),
            ("5.5 Issue Book Module", "The issue module locates the requested book by Book ID, verifies that its status is Available, assigns it to the specified member, and updates its status to Issued."),
            ("5.6 Return Book Module", "The return module locates an issued book record by Book ID and updates its status back to Available via controlled setter methods, ensuring accurate inventory tracking."),
            ("5.7 Delete Book Module", "The delete module finds the book record matching the given Book ID and removes it from the catalog while keeping all remaining records intact, displaying a confirmation message."),
        ],
    },
    "ch6": {
        "intro": [
            "System testing verifies that the Library Management System meets all functional requirements and handles cataloging and circulation accurately.",
            "Each module was tested individually and then integrated end-to-end. The table below lists the executed test cases and their expected results.",
        ],
        "cases": [
            ("Add valid book details", "Book added to catalog successfully"),
            ("View all cataloged books", "Complete book list displayed"),
            ("Search valid Book ID", "Matching book details displayed"),
            ("Search invalid Book ID", "Book not found message displayed"),
            ("Issue an available book", "Book status updated to Issued"),
            ("Return an issued book", "Book status updated to Available"),
            ("Delete book record", "Book record removed successfully"),
            ("Enter duplicate Book ID or empty field", "Validation error message displayed"),
        ],
        "outro": "All test cases produced the expected results, confirming that the login, add, view, search, issue, return, and delete modules operate reliably.",
    },
    "ch7": {
        "intro": "This chapter shows the output screens of the Library Management System and illustrates how book catalog and circulation data are displayed.",
        "7.1": "After logging in, the librarian reaches the Library Management Dashboard. The dashboard displays summary cards for Total Books, Issued Books, and Available Books, along with the Book Catalog & Circulation Records table showing Book ID, Title, Author, Category, and Status. Action buttons for Add, View, Search, Issue, Return, and Delete are directly available.",
        "7.2": "The Login Page is the entry point of the application. It restricts access to authorized librarians by requiring valid username and password credentials before opening the dashboard.",
    },
    "ch8": {
        "8.1": [
            "The Library Management System successfully demonstrates the use of Java programming concepts in building a practical institutional application. It provides a fast, reliable way to add, view, search, issue, return, and delete book records.",
            "Through this project, we gained practical experience with classes, objects, constructors, loops, conditional statements, encapsulation, and user interface design. Overall, the system reduces manual paperwork and improves the accuracy of library administration.",
        ],
        "8.2": [
            "1. Database Integration: Connect the application to MySQL via JDBC for permanent catalog storage.",
            "2. Barcode / QR Scanning: Support scanning book ISBNs and student IDs for instant issue and return.",
            "3. Fine Calculation: Automatically calculate overdue fines based on return dates.",
            "4. Member Portal: Allow students to search book availability and reserve books online.",
            "5. Report Generation: Export monthly circulation and inventory reports in PDF format.",
            "6. Cloud Deployment: Host the system on the cloud for multi-campus library access.",
        ],
    },
}

p_map = br.build_pdf(pass_num=1)
print("Pass 1 chapter pages:", p_map)
p_map2 = br.build_pdf(pass_num=2, page_map=p_map)
print("Saved PDF:", br.OUT_PDF)
br.build_docx(p_map2)
