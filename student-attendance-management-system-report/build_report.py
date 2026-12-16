import os
import sys

sys.path.insert(0, r"C:\Users\mdnik\.gemini\antigravity\scratch\electricity_bill_calculator_report")
import build_report as br

BASE_DIR = r"C:\Users\mdnik\.gemini\antigravity\scratch\student_attendance_management_system_report"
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

br.OUT_DOCX = os.path.join(BASE_DIR, "Student_Attendance_Management_System_Report.docx")
br.OUT_PDF = os.path.join(BASE_DIR, "Student_Attendance_Management_System_Report.pdf")

br.MEMBERS = [
    ("Rajesh G", "1VJ25AI033"),
    ("R Lokith", "1VJ25AI030"),
    ("D R Tejas", "1VJ25AI005"),
]
br.TITLE_UPPER = "STUDENT ATTENDANCE MANAGEMENT SYSTEM"
br.TITLE_CASE = "Student Attendance Management System"

br.CHAPTERS = {
    "abstract": [
        "The Student Attendance Management System is a Java-based application developed to automate daily student attendance tracking and percentage calculation in academic institutions. The main purpose of this project is to replace manual paper attendance registers and eliminate calculation errors.",
        "The system allows faculty to register students, mark daily Present/Absent status, view class attendance records, search for individual students by USN, update attendance entries, and generate attendance percentage and shortfall reports.",
        "This project is developed using Java programming concepts such as classes, objects, constructors, methods, loops, conditional statements, and object-oriented programming (OOP). It provides an organized, accurate, and user-friendly solution for classroom attendance management.",
    ],
    "ch1": {
        "1.1": [
            "The Student Attendance Management System is a Java-based micro project designed to simplify and automate recording and analyzing student attendance. It provides a systematic workflow for faculty to maintain class attendance logs and compute attendance percentages.",
            "The system enables faculty to add student profiles, mark attendance for each session, view all student attendance records, search by University Seat Number (USN), update entries, and generate summary reports. Each student is uniquely identified by their USN.",
            "The project uses Java programming concepts such as classes, objects, constructors, methods, loops, conditional statements, and encapsulation, making the application modular and easy to maintain.",
        ],
        "modules_short": [
            "1. Student Registration: Adds student details such as USN, Name, Semester, and Subject.",
            "2. Mark Attendance: Records Present or Absent status for each class session.",
            "3. View Records: Displays all registered students with classes attended and percentage.",
            "4. Search Student: Finds a student's attendance record using their unique USN.",
            "5. Update Attendance: Corrects attendance counts or status when needed.",
            "6. Attendance Report: Generates class summaries and flags students below 75% attendance.",
        ],
        "1.2": [
            "Maintaining student attendance manually in paper registers is time-consuming and prone to tallying errors, especially when computing semester-end attendance percentages.",
            "Without a centralized digital system, faculty struggle to quickly look up a student's cumulative attendance or identify students with attendance shortfalls.",
            "Therefore, there is a need to develop a Java-based Student Attendance Management System that automates attendance marking, percentage calculation, searching, and reporting.",
            "The proposed system reduces manual paperwork, improves accuracy, saves faculty time, and applies object-oriented Java principles to a real-world academic workflow.",
        ],
        "1.3": [
            "The primary motivation behind developing the Student Attendance Management System is to eliminate manual register errors and speed up daily classroom attendance.",
            "This project aims to provide a clean, user-friendly interface where faculty can mark attendance in seconds and immediately view accurate attendance percentages.",
            "Another motivation is to apply Java programming concepts—such as classes, objects, constructors, loops, conditional statements, and encapsulation—to a practical institutional problem.",
        ],
        "1.4": [
            "The proposed Student Attendance Management System is a Java-based application built to overcome the limitations of manual attendance registers. It provides a structured digital platform for recording and reviewing student attendance.",
            "The system supports registering students, marking daily attendance, viewing class lists, searching by USN, updating records, and generating attendance shortfall summaries.",
            "By encapsulating student attributes and attendance calculations within dedicated Java classes, the application ensures data consistency and reliable performance.",
        ],
        "1.5": [
            ("Chapter 1 Introduction:", "Presents the background, problem statement, motivation, and proposed system for the Student Attendance Management System."),
            ("Chapter 2 System Analysis:", "Specifies the feasibility study, along with the functional and non-functional requirements of the system."),
            ("Chapter 3 System Requirements:", "Lists hardware and software requirements, the modules involved, and the technologies used."),
            ("Chapter 4 System Design:", "Describes the logical and architectural design with the system architecture, flowchart, and sequence diagram."),
            ("Chapter 5 System Implementation:", "Gives a module-wise description of how each component was built and integrated."),
            ("Chapter 6 Testing:", "Explains the testing strategy and the test cases used to verify the system."),
            ("Chapter 7 Outputs and Screenshots:", "Shows the output screens of the application and how attendance data is displayed."),
            ("Chapter 8 Conclusion:", "Summarizes the project and presents the scope for future enhancements."),
        ],
        "1.6": "The Student Attendance Management System is a Java-based micro project developed to automate classroom attendance tracking and percentage calculation. It helps faculty add, mark, view, search, update, and report student attendance efficiently while applying core OOP concepts.",
    },
    "ch2": {
        "2.1": [
            "System Analysis is the process of studying an existing workflow, identifying its bottlenecks, and designing an improved digital solution. In the Student Attendance Management System, system analysis defines how student profiles, session counts, and attendance percentages are managed.",
            "The analysis focuses on core operations such as adding students, marking attendance, viewing class records, searching by USN, updating entries, and generating reports.",
            "The goal is to minimize manual effort, eliminate calculation mistakes, and improve turnaround time using Java and object-oriented design.",
        ],
        "2.2": "A feasibility study evaluates whether the proposed Student Attendance Management System is practical and viable across technical, economic, and operational dimensions.",
        "2.2.1": [
            "Technical feasibility determines whether the required software and hardware are available to develop and run the Student Attendance Management System.",
            "The system is built in Java using OOP concepts such as classes, objects, constructors, methods, and loops, and can be developed in IDEs like VS Code, Eclipse, or IntelliJ IDEA.",
            "It requires only a standard computer with the Java Development Kit (JDK) installed.",
            "If persistent storage is required, MySQL can be integrated via JDBC to store student and attendance records.",
            "The project is technically feasible because it uses standard, lightweight, and widely available technologies.",
        ],
        "2.2.2": "Economic feasibility evaluates whether the project is cost-effective. The proposed system is highly economical because it uses Java and free development tools such as VS Code, Eclipse, or IntelliJ IDEA without requiring paid licenses or specialized hardware.",
        "2.2.3": "Operational feasibility assesses how easily faculty can adopt and operate the system. The Student Attendance Management System offers an intuitive interface that simplifies marking daily attendance and viewing student percentages with minimal training.",
        "2.3": [
            "1. Faculty Login: The system shall allow authorized faculty to log in using valid credentials.",
            "2. Add Student: The system shall allow entering and saving USN, Name, Subject, and initial counts.",
            "3. Mark Attendance: The system shall allow marking a student Present or Absent and updating total classes.",
            "4. View Records: The system shall display all students with classes attended, total classes, and percentage.",
            "5. Search Student: The system shall allow searching for a student's attendance using their unique USN.",
            "6. Update Attendance: The system shall allow correcting attendance records when required.",
            "7. Attendance Report: The system shall highlight students with attendance below the 75% threshold.",
            "8. Input Validation: The system shall validate inputs and prevent duplicate USNs or negative counts.",
        ],
        "2.4": [
            "1. Usability: The system shall provide a clean, user-friendly interface for daily attendance marking.",
            "2. Performance: Marking, searching, and percentage calculation shall execute instantaneously.",
            "3. Security: Attendance records shall be protected from unauthorized edits via faculty login.",
            "4. Reliability: The system shall compute attendance percentages accurately without rounding errors.",
            "5. Maintainability: New subjects and semester sections shall be easy to add.",
            "6. Scalability: The system shall support adding more students and classes over the semester.",
            "7. Availability: The application shall be accessible whenever classes are conducted.",
            "8. Data Accuracy: The system shall maintain consistent student and attendance counts.",
        ],
        "2.5": "The system analysis identifies all functional and non-functional requirements for a reliable Student Attendance Management System. The feasibility study confirms that the project is technically, economically, and operationally viable using Java.",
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
            "1. Faculty Login Module: Authenticates the faculty member before granting access to attendance records.",
            "2. Add Student Module: Registers new students with unique USN, Name, and Subject.",
            "3. Mark Attendance Module: Increments attended and total class counts based on Present/Absent input.",
            "4. View Records Module: Displays all students along with their calculated attendance percentages.",
            "5. Search Student Module: Retrieves an individual student's attendance record using their USN.",
            "6. Update Attendance Module: Modifies attended or total class counts and recalculates percentage.",
            "7. Attendance Report Module: Summarizes class averages and flags students below 75% attendance.",
        ],
        "tech": [
            "1. Java: Used as the primary programming language to implement student models, percentage calculations, and CRUD operations.",
            "2. HTML: Used to structure the user interface in the web-based version.",
            "3. CSS: Used to style the dashboard, summary cards, and attendance tables.",
            "4. JavaScript: Used to handle client-side interactions, search filtering, and input validation.",
        ],
    },
    "ch4": {
        "intro": "System design defines the architecture, components, modules, interfaces, and data flow of the Student Attendance Management System to satisfy all specified requirements.",
        "4.1": [
            "Logical design describes how the Student Attendance Management System captures attendance inputs, validates them, computes percentages, stores records, and displays summaries.",
            "1. Input: Faculty enters USN, Name, Subject, and Present/Absent status.",
            "2. Processing: Java classes and methods update attended/total counts and compute percentages.",
            "3. Validation: The system checks for unique USNs, non-empty fields, and valid counts.",
            "4. Storage: Student and attendance records are stored in an in-memory collection or MySQL database.",
            "5. Output: The system displays updated attendance tables and shortfall summaries.",
        ],
        "4.2": [
            "1. Provide an intuitive interface for faculty to mark and review attendance.",
            "2. Automate attendance percentage calculation to eliminate manual tallying errors.",
            "3. Simplify adding, marking, viewing, searching, and updating student records.",
            "4. Maintain accurate and organized attendance logs for every student.",
            "5. Improve efficiency in tracking semester-long class attendance.",
            "6. Apply Java OOP concepts such as classes, objects, constructors, loops, and encapsulation.",
            "7. Keep the architecture modular for future timetable and alert integrations.",
        ],
        "4.3": [
            "1. Requirement Analysis: Identify student attributes, attendance rules, and reporting needs.",
            "2. System Planning: Plan the 3-tier architecture, modules, and faculty workflow.",
            "3. Interface Design: Design a clean login screen and attendance dashboard.",
            "4. Database Design: Structure USN, Name, Subject, Attended, Total, and Percentage fields.",
            "5. Module Design: Divide the system into Login, Add, Mark, View, Search, Update, and Report modules.",
            "6. Coding and Implementation: Implement the attendance engine and UI using Java.",
            "7. Testing: Verify percentage calculations, search lookups, and CRUD operations.",
            "8. Maintenance: Refine features and add subject filters as required.",
        ],
        "4.4": [
            "1. Presentation Layer: Provides the user interface through which faculty mark attendance and view summary cards.",
            "2. Application Layer: Uses Java classes, objects, constructors, and methods to process attendance and percentage logic.",
            "3. Data Layer: Stores and manages student records, including USN, Name, Subject, Attended, and Total Classes.",
        ],
        "4.5_desc": "The flowchart illustrates the complete operation of the application step by step: the faculty member enters login credentials and, if valid, reaches the main menu. From the main menu they can add students, mark attendance, view records, search by USN, update attendance, or view the summary report. After each operation, they can continue or log out.",
    },
    "ch5": {
        "intro": [
            "System implementation translates the designed Student Attendance Management System into a working Java application by coding, integrating, and testing each module.",
            "Student details are encapsulated in a StudentAttendance class with fields for USN, Name, Subject, Classes Attended, and Total Classes. Records are stored in a collection so every module can access and update them consistently.",
        ],
        "mods": [
            ("5.1 Faculty Login Module", "The login module accepts the username and password entered by the faculty member and validates them using conditional statements. If valid, the dashboard is displayed; otherwise an error message is shown and the user is prompted to retry."),
            ("5.2 Add Student Module", "This module collects USN, Name, and Subject, and creates a new StudentAttendance object using its constructor. Input validation checks that the USN is unique and no required field is left empty."),
            ("5.3 Mark Attendance Module", "The mark module iterates through the student list or selects a student by USN, increments Total Classes, and increments Classes Attended if marked Present, automatically updating the percentage."),
            ("5.4 View Records Module", "The view module uses loops to iterate over the collection of student records and displays USN, Name, Subject, Attended/Total, and Percentage in a structured table."),
            ("5.5 Search Student Module", "The search module accepts a USN and traverses the stored records using conditional statements. If a match is found, the student's attendance details are displayed; otherwise a \"Student not found\" message is shown."),
            ("5.6 Update Attendance Module", "The update module locates a student record by USN and allows modifying attended or total counts through controlled setter methods, recalculating the attendance percentage immediately."),
            ("5.7 Attendance Report Module", "The report module computes the overall class attendance average and highlights any student whose attendance percentage falls below 75%."),
        ],
    },
    "ch6": {
        "intro": [
            "System testing verifies that the Student Attendance Management System meets all functional requirements and computes attendance percentages accurately.",
            "Each module was tested individually and then integrated end-to-end. The table below lists the executed test cases and their expected results.",
        ],
        "cases": [
            ("Add valid student (1VJ25AI033)", "Student added successfully"),
            ("Mark student Present (38 / 40)", "Percentage updated to 95.0%"),
            ("Mark student Absent", "Total classes incremented; percentage updated"),
            ("View all attendance records", "Complete class attendance table displayed"),
            ("Search valid USN (1VJ25AI030)", "Matching student attendance displayed"),
            ("Search invalid USN", "Student not found message displayed"),
            ("Update attended class count", "Attendance count and percentage updated"),
            ("Enter duplicate USN or invalid count", "Validation error message displayed"),
        ],
        "outro": "All test cases produced the expected results, confirming that the login, add, mark, view, search, update, and report modules function reliably.",
    },
    "ch7": {
        "intro": "This chapter shows the output screens of the Student Attendance Management System and illustrates how student attendance records and percentages are displayed.",
        "7.1": "After logging in, the faculty member reaches the Student Attendance Management Dashboard. The dashboard displays summary cards for Total Students, Avg. Attendance, and Classes Held, along with the Student Attendance Records table showing USN, Name, Subject, Attended, and Percentage. Action buttons for Add, Mark, View, Search, Update, and Report are directly accessible.",
        "7.2": "The Login Page serves as the secure entry point of the application. It restricts access to authorized faculty members by requiring valid username and password credentials before opening the dashboard.",
    },
    "ch8": {
        "8.1": [
            "The Student Attendance Management System successfully demonstrates the use of Java programming concepts in building a practical academic application. It provides an efficient way to register students, mark daily attendance, compute percentages, and review attendance reports.",
            "Through this project, we gained hands-on experience with classes, objects, constructors, loops, conditional statements, encapsulation, and user interface design. Overall, the system eliminates manual register errors and saves valuable classroom time.",
        ],
        "8.2": [
            "1. Database Integration: Connect the application to MySQL via JDBC for permanent semester-long storage.",
            "2. QR / Biometric Attendance: Allow students to check in via QR codes or biometric scanners.",
            "3. SMS / Email Alerts: Automatically notify parents and students when attendance drops below 75%.",
            "4. Subject-Wise Analytics: Provide visual charts comparing attendance across multiple subjects.",
            "5. PDF / Excel Export: Export monthly attendance registers in PDF and Excel formats.",
            "6. Cloud Deployment: Host the system on the cloud for multi-department faculty access.",
        ],
    },
}

p_map = br.build_pdf(pass_num=1)
print("Pass 1 chapter pages:", p_map)
p_map2 = br.build_pdf(pass_num=2, page_map=p_map)
print("Saved PDF:", br.OUT_PDF)
br.build_docx(p_map2)
