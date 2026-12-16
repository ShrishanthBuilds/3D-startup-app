import os
import sys

sys.path.insert(0, r"C:\Users\mdnik\.gemini\antigravity\scratch\electricity_bill_calculator_report")
import build_report as br

BASE_DIR = r"C:\Users\mdnik\.gemini\antigravity\scratch\smart_expense_tracker_report"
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

br.OUT_DOCX = os.path.join(BASE_DIR, "Smart_Expense_Tracker_Report.docx")
br.OUT_PDF = os.path.join(BASE_DIR, "Smart_Expense_Tracker_Report.pdf")

br.MEMBERS = [
    ("Abhishek", "1VJ25AI001"),
    ("Ajay MG", "1VJ25AI002"),
    ("Shivanand", "1VJ25AI035"),
]
br.TITLE_UPPER = "SMART EXPENSE TRACKER"
br.TITLE_CASE = "Smart Expense Tracker"

br.CHAPTERS = {
    "abstract": [
        "The Smart Expense Tracker is a Java-based application developed to help users record, categorize, and analyze their daily expenses and monthly budgets efficiently. The main purpose of this project is to simplify personal finance tracking and eliminate manual bookkeeping errors.",
        "The system allows the user to add new expense entries, view all recorded transactions, filter or search expenses by ID or category, update existing entries, delete unwanted records, and view real-time budget summaries including total spent and remaining balance.",
        "This project is developed using Java programming concepts such as classes, objects, constructors, methods, loops, conditional statements, and object-oriented programming (OOP). It provides an organized, accurate, and user-friendly solution for everyday financial management.",
    ],
    "ch1": {
        "1.1": [
            "The Smart Expense Tracker is a Java-based micro project designed to simplify and automate personal expense tracking and budget monitoring. It provides a structured way to log daily spending across categories such as Food, Travel, Academics, and Utilities.",
            "The system enables the user to record new expenses, view all transactions, filter expenses by category or Expense ID, modify existing entries, delete obsolete records, and monitor remaining monthly budget. Each transaction is identified by a unique Expense ID.",
            "The project uses Java programming concepts such as classes, objects, constructors, methods, loops, conditional statements, and encapsulation, keeping the codebase modular and easy to maintain.",
        ],
        "modules_short": [
            "1. Expense Entry: Adds new expense details such as Expense ID, Title, Category, Date, and Amount.",
            "2. Expense Display: Shows all recorded transactions in an organized table.",
            "3. Filter & Search: Finds expenses using Expense ID or spending Category.",
            "4. Update Expense: Modifies existing expense amounts, categories, or notes.",
            "5. Delete Expense: Removes unwanted or duplicate expense records.",
            "6. Budget Summary: Computes total expenditure, category totals, and remaining balance.",
        ],
        "1.2": [
            "Tracking daily expenses manually using notebooks or scattered spreadsheets is tedious and error-prone, often resulting in forgotten entries and inaccurate monthly totals.",
            "Without a centralized system, users find it difficult to see how much they are spending per category or whether they are exceeding their monthly budget.",
            "Therefore, there is a need to develop a Java-based Smart Expense Tracker that provides a fast, organized way to log, categorize, search, update, and summarize expenses.",
            "The proposed system reduces manual effort, improves financial awareness, saves time, and applies object-oriented Java principles to a practical everyday problem.",
        ],
        "1.3": [
            "The primary motivation behind developing the Smart Expense Tracker is to help students and individuals manage their monthly budgets effortlessly without manual calculations.",
            "This project aims to provide a clean, user-friendly application where users can log expenses in seconds and immediately see their spending breakdown and remaining balance.",
            "Another motivation is to apply Java programming concepts—such as classes, objects, constructors, loops, conditional statements, and encapsulation—to a real-world software application.",
        ],
        "1.4": [
            "The proposed Smart Expense Tracker is a Java-based application built to overcome the limitations of manual expense tracking. It provides an organized digital platform for logging transactions and monitoring budgets.",
            "The system supports adding expenses, viewing transaction history, filtering by category or Expense ID, updating entries, deleting records, and generating budget summaries.",
            "By encapsulating transaction attributes and budget calculations within dedicated Java classes, the application ensures data accuracy and clean modularity.",
        ],
        "1.5": [
            ("Chapter 1 Introduction:", "Presents the background, problem statement, motivation, and proposed system for the Smart Expense Tracker."),
            ("Chapter 2 System Analysis:", "Specifies the feasibility study, along with the functional and non-functional requirements of the system."),
            ("Chapter 3 System Requirements:", "Lists hardware and software requirements, the modules involved, and the technologies used."),
            ("Chapter 4 System Design:", "Describes the logical and architectural design with the system architecture, flowchart, and sequence diagram."),
            ("Chapter 5 System Implementation:", "Gives a module-wise description of how each component was built and integrated."),
            ("Chapter 6 Testing:", "Explains the testing strategy and the test cases used to verify the system."),
            ("Chapter 7 Outputs and Screenshots:", "Shows the output screens of the application and how expense data is displayed."),
            ("Chapter 8 Conclusion:", "Summarizes the project and presents the scope for future enhancements."),
        ],
        "1.6": "The Smart Expense Tracker is a Java-based micro project developed to simplify personal expense logging and budget monitoring. It helps users add, view, filter, update, delete, and summarize expenses efficiently while applying core OOP concepts.",
    },
    "ch2": {
        "2.1": [
            "System Analysis is the process of studying an existing workflow, identifying its pain points, and designing a better digital solution. In the Smart Expense Tracker, system analysis defines how transactions, categories, and budget limits are structured and processed.",
            "The analysis focuses on essential operations such as adding expenses, viewing transaction lists, filtering by category, updating entries, deleting records, and computing budget totals.",
            "The goal is to eliminate manual arithmetic mistakes and give users instant visibility into their spending using Java and OOP principles.",
        ],
        "2.2": "A feasibility study evaluates whether the proposed Smart Expense Tracker is practical and viable across technical, economic, and operational dimensions.",
        "2.2.1": [
            "Technical feasibility determines whether the required software and hardware are available to develop and run the Smart Expense Tracker.",
            "The system is developed in Java using OOP concepts such as classes, objects, constructors, methods, and loops, and can be built in IDEs like VS Code, Eclipse, or IntelliJ IDEA.",
            "It requires only a standard computer with the Java Development Kit (JDK) installed.",
            "If persistent storage is required, MySQL can be integrated via JDBC to store expense and budget records.",
            "The project is technically feasible because it uses standard, lightweight, and widely available technologies.",
        ],
        "2.2.2": "Economic feasibility evaluates whether the project is cost-effective. The proposed system is highly economical because it uses Java and free development tools such as VS Code, Eclipse, or IntelliJ IDEA without requiring paid licenses or specialized hardware.",
        "2.2.3": "Operational feasibility assesses how easily users can adopt and operate the system. The Smart Expense Tracker offers a clean, intuitive interface that simplifies logging daily expenses and reviewing budget summaries with minimal effort.",
        "2.3": [
            "1. User Login: The system shall allow authorized users to log in using valid credentials.",
            "2. Add Expense: The system shall allow entering and saving Expense ID, Title, Category, Date, and Amount.",
            "3. View Expenses: The system shall display all recorded expenses in an organized list.",
            "4. Filter / Search: The system shall allow searching or filtering expenses by Expense ID or Category.",
            "5. Update Expense: The system shall allow modifying an existing expense's amount, category, or title.",
            "6. Delete Expense: The system shall allow removing an expense record when no longer needed.",
            "7. Budget Summary: The system shall calculate total spent and remaining monthly budget.",
            "8. Input Validation: The system shall validate positive numeric amounts and prevent duplicate Expense IDs.",
        ],
        "2.4": [
            "1. Usability: The system shall provide a clean, intuitive interface for daily expense logging.",
            "2. Performance: Adding, filtering, updating, and summarizing expenses shall execute instantaneously.",
            "3. Security: Personal financial records shall be protected behind user authentication.",
            "4. Reliability: The system shall compute category totals and remaining balances accurately.",
            "5. Maintainability: New expense categories and features shall be easy to add.",
            "6. Scalability: The system shall support a growing number of transactions over time.",
            "7. Availability: The application shall be accessible whenever expenses need to be recorded.",
            "8. Data Accuracy: The system shall maintain consistent and validated transaction amounts.",
        ],
        "2.5": "The system analysis identifies all functional and non-functional requirements for an effective Smart Expense Tracker. The feasibility study confirms that the project is technically, economically, and operationally viable using Java.",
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
            "1. User Login Module: Authenticates the user before granting access to personal expense records.",
            "2. Add Expense Module: Captures Expense ID, Title, Category, Date, and Amount for each transaction.",
            "3. View Expenses Module: Displays all logged transactions in a structured summary table.",
            "4. Filter / Search Module: Retrieves specific expenses by Expense ID or spending Category.",
            "5. Update Expense Module: Modifies existing transaction details and recalculates totals.",
            "6. Delete Expense Module: Removes obsolete or erroneous expense entries.",
            "7. Budget Summary Module: Computes total spending, category breakdown, and remaining budget.",
        ],
        "tech": [
            "1. Java: Used as the primary programming language to implement expense models, budget calculations, and CRUD operations.",
            "2. HTML: Used to structure the user interface in the web-based version.",
            "3. CSS: Used to style the dashboard, summary cards, and transaction tables.",
            "4. JavaScript: Used to handle client-side interactions, category filtering, and input validation.",
        ],
    },
    "ch4": {
        "intro": "System design defines the architecture, components, modules, interfaces, and data flow of the Smart Expense Tracker to satisfy all specified requirements.",
        "4.1": [
            "Logical design describes how the Smart Expense Tracker receives transaction inputs, validates them, updates budget totals, stores records, and displays summaries.",
            "1. Input: The user enters Expense ID, Title, Category, Date, and Amount.",
            "2. Processing: Java classes and methods process transactions and compute category and overall totals.",
            "3. Validation: The system checks for positive amounts, non-empty fields, and unique Expense IDs.",
            "4. Storage: Expense records are stored in an in-memory collection or MySQL database.",
            "5. Output: The system displays updated transaction tables and remaining budget summaries.",
        ],
        "4.2": [
            "1. Provide an intuitive interface for logging and reviewing daily expenses.",
            "2. Automate total expenditure and remaining budget calculations.",
            "3. Simplify adding, viewing, filtering, updating, and deleting transactions.",
            "4. Maintain accurate category-wise spending records.",
            "5. Improve personal financial visibility and budgeting speed.",
            "6. Apply Java OOP concepts such as classes, objects, constructors, loops, and encapsulation.",
            "7. Keep the architecture modular for future analytics and export features.",
        ],
        "4.3": [
            "1. Requirement Analysis: Identify expense attributes, categories, and budget tracking rules.",
            "2. System Planning: Plan the 3-tier architecture, modules, and user workflow.",
            "3. Interface Design: Design a clean login screen and expense tracking dashboard.",
            "4. Database Design: Structure Expense ID, Title, Category, Date, and Amount fields.",
            "5. Module Design: Divide the system into Login, Add, View, Filter, Update, Delete, and Summary modules.",
            "6. Coding and Implementation: Implement the tracking engine and UI using Java.",
            "7. Testing: Verify budget calculations, filtering, and CRUD operations.",
            "8. Maintenance: Add new categories and enhancements as required.",
        ],
        "4.4": [
            "1. Presentation Layer: Provides the user interface through which users log expenses and view budget cards.",
            "2. Application Layer: Uses Java classes, objects, constructors, and methods to process expense and budget logic.",
            "3. Data Layer: Stores and manages expense records, including Expense ID, Title, Category, Date, and Amount.",
        ],
        "4.5_desc": "The flowchart illustrates the complete operation of the application step by step: the user enters login credentials and, if valid, reaches the main menu. From the main menu the user can add expenses, view transactions, filter by category or ID, update or delete entries, or view the budget summary. After each operation, the user can continue or log out.",
    },
    "ch5": {
        "intro": [
            "System implementation translates the designed Smart Expense Tracker into a working Java application by coding, integrating, and testing each module.",
            "Transaction details are encapsulated in an Expense class with fields for Expense ID, Title, Category, Date, and Amount. Records are stored in a collection so every module can access and summarize them consistently.",
        ],
        "mods": [
            ("5.1 User Login Module", "The login module accepts the username and password entered by the user and validates them using conditional statements. If valid, the dashboard is displayed; otherwise an error message is shown and the user is prompted to retry."),
            ("5.2 Add Expense Module", "This module collects Expense ID, Title, Category, Date, and Amount, and creates a new Expense object using its constructor. Input validation verifies that the Expense ID is unique and the amount is positive before saving."),
            ("5.3 View Expenses Module", "The view module uses loops to iterate through the collection of expense records and displays every transaction in an organized table for quick review."),
            ("5.4 Filter & Search Module", "The search module accepts an Expense ID or Category and traverses the stored records using conditional statements. Matching transactions are displayed; otherwise a \"Record not found\" message is shown."),
            ("5.5 Update Expense Module", "The update module locates an expense by Expense ID and allows modifying its Title, Category, or Amount through setter methods, automatically updating budget totals."),
            ("5.6 Delete Expense Module", "The delete module finds the expense matching the given Expense ID and removes it from the collection while keeping all other records intact, displaying a confirmation message."),
            ("5.7 Budget Summary Module", "The summary module iterates over all stored expenses to compute total spent, compare it against the monthly budget, and display the remaining balance."),
        ],
    },
    "ch6": {
        "intro": [
            "System testing verifies that the Smart Expense Tracker meets all functional requirements and computes expense and budget totals accurately.",
            "Each module was tested individually and then integrated end-to-end. The table below lists the executed test cases and their expected results.",
        ],
        "cases": [
            ("Add valid expense (Rs. 1,200)", "Expense added and total updated"),
            ("View all expense records", "Complete transaction list displayed"),
            ("Filter expenses by category (Food)", "Matching Food expenses displayed"),
            ("Search invalid Expense ID", "Record not found message displayed"),
            ("Update expense amount", "Amount and remaining budget updated"),
            ("Delete expense record", "Expense removed and balance updated"),
            ("View monthly budget summary", "Total spent (Rs. 6,850) and remaining (Rs. 8,150) shown"),
            ("Enter negative amount or empty field", "Validation error message displayed"),
        ],
        "outro": "All test cases produced the expected results, confirming that the login, add, view, filter, update, delete, and budget summary modules work reliably.",
    },
    "ch7": {
        "intro": "This chapter shows the output screens of the Smart Expense Tracker and illustrates how transaction data and budget summaries are displayed.",
        "7.1": "After logging in, the user reaches the Smart Expense Tracker Dashboard. The dashboard displays summary cards for Monthly Budget, Total Spent, and Remaining Balance, along with the Recent Expense Records table showing Expense ID, Title, Category, Date, and Amount. Action buttons for Add, View, Filter, Update, Delete, and Summary are directly accessible.",
        "7.2": "The Login Page serves as the entry point of the application. It restricts access to authorized users by requiring valid username and password credentials before opening the expense dashboard.",
    },
    "ch8": {
        "8.1": [
            "The Smart Expense Tracker successfully demonstrates the use of Java programming concepts in building a practical personal finance application. It provides an efficient way to log, view, filter, update, delete, and summarize daily expenses.",
            "Through this project, we gained hands-on experience with classes, objects, constructors, loops, conditional statements, encapsulation, and user interface design. Overall, the system simplifies budgeting and improves financial tracking accuracy.",
        ],
        "8.2": [
            "1. Database Integration: Connect the application to MySQL via JDBC for permanent transaction history.",
            "2. Visual Charts & Analytics: Add pie and bar charts for category-wise monthly spending.",
            "3. Budget Alerts: Trigger warnings when spending crosses 80% of the monthly budget.",
            "4. Receipt Upload & OCR: Scan bills to auto-fill expense amounts and categories.",
            "5. PDF / CSV Export: Export monthly expense statements for personal records.",
            "6. Cloud Sync: Synchronize expenses across desktop and mobile devices.",
        ],
    },
}

p_map = br.build_pdf(pass_num=1)
print("Pass 1 chapter pages:", p_map)
p_map2 = br.build_pdf(pass_num=2, page_map=p_map)
print("Saved PDF:", br.OUT_PDF)
br.build_docx(p_map2)
