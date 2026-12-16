import os
import sys

sys.path.insert(0, r"C:\Users\mdnik\.gemini\antigravity\scratch\electricity_bill_calculator_report")
import build_report as br

BASE_DIR = r"C:\Users\mdnik\.gemini\antigravity\scratch\bank_account_management_system_report"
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

br.OUT_DOCX = os.path.join(BASE_DIR, "Bank_Account_Management_System_Report.docx")
br.OUT_PDF = os.path.join(BASE_DIR, "Bank_Account_Management_System_Report.pdf")

br.MEMBERS = [
    ("Kartik", "1VJ25AI012"),
    ("Vinay A Savanur", "1VJ25AI043"),
    ("Pavan H S", "1VJ25AI026"),
]
br.TITLE_UPPER = "BANK ACCOUNT MANAGEMENT SYSTEM"
br.TITLE_CASE = "Bank Account Management System"

br.CHAPTERS = {
    "abstract": [
        "The Bank Account Management System is a Java-based application developed to automate customer bank account operations and balance management efficiently. The main purpose of this project is to simplify handling account creation, deposits, withdrawals, and balance inquiries while reducing manual ledger errors.",
        "The system allows authorized bank staff to create new customer accounts, deposit funds, withdraw funds with balance validation, view all registered accounts, search for specific accounts by Account Number, and close inactive accounts.",
        "This project is developed using Java programming concepts such as classes, objects, constructors, methods, loops, conditional statements, and object-oriented programming (OOP). It provides a secure, organized, and user-friendly solution for core banking operations.",
    ],
    "ch1": {
        "1.1": [
            "The Bank Account Management System is a Java-based micro project designed to simplify and automate day-to-day customer account management. It provides a structured way to open accounts, process deposits and withdrawals, and maintain accurate balances.",
            "The system enables authorized staff to create Savings or Current accounts, credit deposits, debit withdrawals after checking sufficient funds, view all customer accounts, search by Account Number, and close accounts when requested. Each account is uniquely identified by an Account Number.",
            "The project uses Java programming concepts such as classes, objects, constructors, methods, loops, conditional statements, and encapsulation, making the application modular, secure, and easy to maintain.",
        ],
        "modules_short": [
            "1. Account Creation: Registers new customer accounts with Account No., Holder Name, Type, and Initial Balance.",
            "2. Deposit Module: Credits a valid positive amount to the customer's account balance.",
            "3. Withdraw Module: Debits funds after verifying sufficient available balance.",
            "4. View Accounts: Displays all active customer accounts and their current balances.",
            "5. Search Account: Retrieves account details using the unique Account Number.",
            "6. Close Account: Removes closed customer accounts from the active records.",
        ],
        "1.2": [
            "Managing customer bank accounts and transaction ledgers manually is time-consuming and prone to arithmetic errors, duplicate account numbers, and balance discrepancies.",
            "Without a centralized digital system, staff struggle to verify available balances before withdrawals or quickly retrieve customer account details.",
            "Therefore, there is a need to develop a Java-based Bank Account Management System that automates account creation, deposits, withdrawals, balance checks, and record management.",
            "The proposed system reduces manual paperwork, prevents overdraft errors, saves time, and applies object-oriented Java principles to a real-world banking workflow.",
        ],
        "1.3": [
            "The primary motivation behind developing the Bank Account Management System is to eliminate manual ledger mistakes and ensure accurate balance updates for every transaction.",
            "This project aims to provide a simple, reliable application where staff can perform deposits, withdrawals, and account lookups with instant validation.",
            "Another motivation is to apply Java programming concepts—such as classes, objects, constructors, loops, conditional statements, and encapsulation—to a practical financial software problem.",
        ],
        "1.4": [
            "The proposed Bank Account Management System is a Java-based application built to overcome the limitations of manual account book-keeping. It provides a clean digital platform for managing customer accounts and balances.",
            "The system supports creating accounts, depositing funds, withdrawing funds with insufficient-balance checks, viewing all accounts, searching by Account Number, and closing accounts.",
            "By encapsulating account balances behind controlled getter and setter methods, the application ensures data integrity and prevents unauthorized modifications.",
        ],
        "1.5": [
            ("Chapter 1 Introduction:", "Presents the background, problem statement, motivation, and proposed system for the Bank Account Management System."),
            ("Chapter 2 System Analysis:", "Specifies the feasibility study, along with the functional and non-functional requirements of the system."),
            ("Chapter 3 System Requirements:", "Lists hardware and software requirements, the modules involved, and the technologies used."),
            ("Chapter 4 System Design:", "Describes the logical and architectural design with the system architecture, flowchart, and sequence diagram."),
            ("Chapter 5 System Implementation:", "Gives a module-wise description of how each component was built and integrated."),
            ("Chapter 6 Testing:", "Explains the testing strategy and the test cases used to verify the system."),
            ("Chapter 7 Outputs and Screenshots:", "Shows the output screens of the application and how account data is displayed."),
            ("Chapter 8 Conclusion:", "Summarizes the project and presents the scope for future enhancements."),
        ],
        "1.6": "The Bank Account Management System is a Java-based micro project developed to automate customer account operations and balance tracking. It helps staff create, deposit, withdraw, view, search, and close accounts efficiently while applying core OOP concepts.",
    },
    "ch2": {
        "2.1": [
            "System Analysis is the process of studying an existing workflow, identifying its bottlenecks, and designing a reliable digital solution. In the Bank Account Management System, system analysis defines how account records, deposits, withdrawals, and balance checks are handled.",
            "The analysis focuses on essential banking operations such as account creation, fund deposits, validated withdrawals, account viewing, searching, and closure.",
            "The goal is to eliminate manual calculation errors and ensure consistent balance tracking using Java and object-oriented principles.",
        ],
        "2.2": "A feasibility study evaluates whether the proposed Bank Account Management System is practical and viable across technical, economic, and operational dimensions.",
        "2.2.1": [
            "Technical feasibility determines whether the required software and hardware are available to develop and run the Bank Account Management System.",
            "The system is developed in Java using OOP concepts such as classes, objects, constructors, methods, and encapsulation, and can be built in IDEs like VS Code, Eclipse, or IntelliJ IDEA.",
            "It requires only a standard computer with the Java Development Kit (JDK) installed.",
            "If persistent storage is required, MySQL can be integrated via JDBC to store account and transaction records.",
            "The project is technically feasible because it uses standard, lightweight, and widely available technologies.",
        ],
        "2.2.2": "Economic feasibility evaluates whether the project is cost-effective. The proposed system is highly economical because it uses Java and free development tools such as VS Code, Eclipse, or IntelliJ IDEA without requiring paid licenses or specialized hardware.",
        "2.2.3": "Operational feasibility assesses how easily bank staff can adopt and operate the system. The Bank Account Management System offers a clean, intuitive interface that simplifies account lookup, deposits, and withdrawals with minimal training.",
        "2.3": [
            "1. Staff Login: The system shall allow authorized staff to log in using valid credentials.",
            "2. Create Account: The system shall allow creating a new account with Account No., Holder Name, Type, Branch, and Initial Balance.",
            "3. Deposit Funds: The system shall allow crediting positive amounts to an existing account.",
            "4. Withdraw Funds: The system shall allow debiting funds only when sufficient balance is available.",
            "5. View Accounts: The system shall display all active accounts and their current balances.",
            "6. Search Account: The system shall allow searching for an account using its unique Account Number.",
            "7. Close Account: The system shall allow removing a closed account from active records.",
            "8. Input Validation: The system shall reject negative amounts, overdrafts, and duplicate Account Numbers.",
        ],
        "2.4": [
            "1. Usability: The system shall provide a clean, intuitive interface for daily banking tasks.",
            "2. Performance: Deposits, withdrawals, and account searches shall execute instantaneously.",
            "3. Security: Customer account records shall be protected behind staff authentication.",
            "4. Reliability: The system shall maintain exact balances without arithmetic or state errors.",
            "5. Maintainability: New account types and interest rules shall be easy to add.",
            "6. Scalability: The system shall support growing customer account volumes.",
            "7. Availability: The application shall be accessible whenever banking operations are needed.",
            "8. Data Accuracy: The system shall enforce strict balance validation on every transaction.",
        ],
        "2.5": "The system analysis identifies all functional and non-functional requirements for a secure Bank Account Management System. The feasibility study confirms that the project is technically, economically, and operationally viable using Java.",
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
            "1. Staff Login Module: Authenticates bank staff before granting access to customer accounts.",
            "2. Create Account Module: Registers new customer accounts with unique Account Number and initial balance.",
            "3. Deposit Module: Validates deposit amounts and credits them to the target account.",
            "4. Withdraw Module: Verifies sufficient balance before debiting funds from an account.",
            "5. View Accounts Module: Displays all customer accounts, types, branches, and balances.",
            "6. Search Account Module: Locates a specific customer account using its Account Number.",
            "7. Close Account Module: Removes closed accounts cleanly from the system.",
        ],
        "tech": [
            "1. Java: Used as the primary programming language to implement account models, balance validation, and transaction operations.",
            "2. HTML: Used to structure the user interface in the web-based version.",
            "3. CSS: Used to style the dashboard, summary cards, and account tables.",
            "4. JavaScript: Used to handle client-side interactions, search filtering, and input validation.",
        ],
    },
    "ch4": {
        "intro": "System design defines the architecture, components, modules, interfaces, and data flow of the Bank Account Management System to satisfy all specified requirements.",
        "4.1": [
            "Logical design describes how the Bank Account Management System captures transaction requests, validates balances, updates account state, and displays results.",
            "1. Input: Staff enters Account Number, Holder Name, Account Type, Branch, or Transaction Amount.",
            "2. Processing: Java classes and methods process account creation, deposits, and withdrawals.",
            "3. Validation: The system checks for positive amounts, sufficient funds, and unique Account Numbers.",
            "4. Storage: Account records are stored in an in-memory collection or MySQL database.",
            "5. Output: The system displays updated account balances and transaction confirmations.",
        ],
        "4.2": [
            "1. Provide an intuitive interface for staff to manage customer bank accounts.",
            "2. Enforce strict balance validation to prevent overdrafts and negative transactions.",
            "3. Simplify creating, depositing, withdrawing, viewing, searching, and closing accounts.",
            "4. Maintain accurate, real-time balances for every customer account.",
            "5. Improve speed and reliability in routine banking operations.",
            "6. Apply Java OOP concepts such as classes, objects, constructors, loops, and encapsulation.",
            "7. Keep the architecture modular for future fund transfer and statement features.",
        ],
        "4.3": [
            "1. Requirement Analysis: Identify account attributes, transaction rules, and security checks.",
            "2. System Planning: Plan the 3-tier architecture, modules, and staff workflow.",
            "3. Interface Design: Design a clean login screen and account management dashboard.",
            "4. Database Design: Structure Account No., Holder Name, Type, Branch, and Balance fields.",
            "5. Module Design: Divide the system into Login, Create, Deposit, Withdraw, View, Search, and Close modules.",
            "6. Coding and Implementation: Implement the banking logic and UI using Java.",
            "7. Testing: Verify balance updates, overdraft prevention, and CRUD operations.",
            "8. Maintenance: Refine features and add transaction logs as required.",
        ],
        "4.4": [
            "1. Presentation Layer: Provides the user interface through which staff manage accounts and view balances.",
            "2. Application Layer: Uses Java classes, objects, constructors, and methods to process deposits, withdrawals, and validations.",
            "3. Data Layer: Stores and manages account records, including Account No., Holder Name, Type, Branch, and Balance.",
        ],
        "4.5_desc": "The flowchart illustrates the complete operation of the application step by step: bank staff enter login credentials and, if valid, reach the main menu. From the main menu they can create accounts, deposit or withdraw funds, check balances, view all accounts, or close an account. After each operation, they can continue or log out.",
    },
    "ch5": {
        "intro": [
            "System implementation converts the designed Bank Account Management System into a working Java application by coding, integrating, and testing each module.",
            "Account details are encapsulated in a BankAccount class with private fields for Account Number, Holder Name, Account Type, Branch, and Balance. Controlled methods ensure balances are modified only through valid deposit and withdrawal operations.",
        ],
        "mods": [
            ("5.1 Staff Login Module", "The login module accepts the username and password entered by staff and validates them using conditional statements. If valid, the dashboard is displayed; otherwise an error message is shown and the user is prompted to retry."),
            ("5.2 Create Account Module", "This module collects Account Number, Holder Name, Account Type, Branch, and Initial Deposit, and creates a new BankAccount object via its constructor. Validation ensures the Account Number is unique and the initial balance is non-negative."),
            ("5.3 Deposit Module", "The deposit module locates the account by Account Number, validates that the deposit amount is greater than zero, and adds it to the account balance using a controlled deposit method."),
            ("5.4 Withdraw Module", "The withdraw module locates the account by Account Number, verifies that the withdrawal amount is positive and does not exceed the available balance, and debits the amount safely."),
            ("5.5 View Accounts Module", "The view module uses loops to iterate through all active BankAccount objects and displays Account Number, Holder Name, Type, Branch, and Current Balance in a structured table."),
            ("5.6 Search Account Module", "The search module accepts an Account Number and traverses the stored accounts using conditional statements. If found, the account details are displayed; otherwise an \"Account not found\" message is shown."),
            ("5.7 Close Account Module", "The close module locates the account matching the given Account Number and removes it from the active collection while keeping all other accounts intact, displaying a confirmation message."),
        ],
    },
    "ch6": {
        "intro": [
            "System testing verifies that the Bank Account Management System meets all functional requirements and handles transactions and balance validations accurately.",
            "Each module was tested individually and then integrated end-to-end. The table below lists the executed test cases and their expected results.",
        ],
        "cases": [
            ("Create valid account (ACC1001)", "Account created with Rs. 52,000 balance"),
            ("Deposit Rs. 5,000 into ACC1001", "Balance updated to Rs. 57,000"),
            ("Withdraw Rs. 2,000 from ACC1001", "Balance updated to Rs. 55,000"),
            ("Withdraw more than available balance", "Insufficient balance error displayed"),
            ("View all customer accounts", "Complete account list displayed"),
            ("Search valid Account Number", "Matching account details displayed"),
            ("Search invalid Account Number", "Account not found message displayed"),
            ("Close existing account", "Account removed successfully"),
        ],
        "outro": "All test cases produced the expected results, confirming that the login, account creation, deposit, withdrawal, view, search, and closure modules function reliably.",
    },
    "ch7": {
        "intro": "This chapter shows the output screens of the Bank Account Management System and illustrates how customer accounts and balances are displayed.",
        "7.1": "After logging in, staff reach the Bank Account Management Dashboard. The dashboard displays summary cards for Total Accounts, Total Balance, and Active Accounts, along with the Customer Bank Accounts table showing Account No., Holder Name, Account Type, Branch, and Balance. Action buttons for Create, Deposit, Withdraw, View, Search, and Close are directly accessible.",
        "7.2": "The Login Page serves as the secure entry point of the application. It restricts access to authorized bank staff by requiring valid username and password credentials before opening the dashboard.",
    },
    "ch8": {
        "8.1": [
            "The Bank Account Management System successfully demonstrates the use of Java programming concepts in building a practical financial application. It provides a secure, efficient way to create accounts, process deposits and withdrawals, and monitor balances.",
            "Through this project, we gained hands-on experience with classes, objects, constructors, loops, conditional statements, encapsulation, and user interface design. Overall, the system eliminates manual ledger errors and ensures reliable account management.",
        ],
        "8.2": [
            "1. Database Integration: Connect the application to MySQL via JDBC for permanent transaction history.",
            "2. Fund Transfer Module: Enable instant account-to-account money transfers.",
            "3. Mini Statement PDF: Export downloadable account statements with transaction timestamps.",
            "4. Interest Calculation: Automatically compute quarterly savings interest.",
            "5. Role-Based Access: Separate permissions for tellers, managers, and auditors.",
            "6. Cloud Deployment: Host the system on the cloud for multi-branch banking access.",
        ],
    },
}

p_map = br.build_pdf(pass_num=1)
print("Pass 1 chapter pages:", p_map)
p_map2 = br.build_pdf(pass_num=2, page_map=p_map)
print("Saved PDF:", br.OUT_PDF)
br.build_docx(p_map2)
