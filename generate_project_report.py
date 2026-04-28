from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt


BASE_DIR = Path(__file__).resolve().parent
OUTPUT_FILE = BASE_DIR / "Smart_Finance_Chatbot_Project_Report.docx"


PROJECT_TITLE = "Design and Development of Smart Finance Chatbot"
PROJECT_SUBTITLE = "FinVoice Dashboard: A Natural Language Interface for Finance Queries"
STUDENT_NAME = "[Your Name]"
INSTITUTION = "[Your Institution / Department]"
MENTOR = "[Industry Mentor]"
GUIDE = "[Guide Name]"


def set_run_font(run, size=12, bold=False):
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(size)
    run.bold = bold


def style_normal(document):
    normal = document.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.font.size = Pt(12)

    for style_name, size in [("Title", 20), ("Heading 1", 16), ("Heading 2", 14), ("Heading 3", 12)]:
        style = document.styles[style_name]
        style.font.name = "Times New Roman"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        style.font.size = Pt(size)
        style.font.bold = True


def set_margins(document):
    for section in document.sections:
        section.top_margin = Inches(1.25)
        section.bottom_margin = Inches(0.7)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.25)


def add_center_paragraph(document, text, style=None, size=12, bold=False, space_after=6):
    paragraph = document.add_paragraph(style=style)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_after = Pt(space_after)
    run = paragraph.add_run(text)
    set_run_font(run, size=size, bold=bold)
    return paragraph


def add_body_paragraph(document, text):
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Inches(0.3)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_after = Pt(6)
    run = paragraph.add_run(text)
    set_run_font(run)
    return paragraph


def add_bullet(document, text):
    paragraph = document.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_after = Pt(3)
    run = paragraph.add_run(text)
    set_run_font(run)
    return paragraph


def add_number(document, text):
    paragraph = document.add_paragraph(style="List Number")
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_after = Pt(3)
    run = paragraph.add_run(text)
    set_run_font(run)
    return paragraph


def add_heading(document, text, level=1):
    paragraph = document.add_paragraph(style=f"Heading {level}")
    paragraph.paragraph_format.space_before = Pt(6)
    paragraph.paragraph_format.space_after = Pt(6)
    run = paragraph.add_run(text)
    set_run_font(run, size={1: 16, 2: 14, 3: 12}[level], bold=True)
    return paragraph


def add_body_paragraphs(document, paragraphs):
    for text in paragraphs:
        add_body_paragraph(document, text)


def add_generated_deep_dive(document, section_title, topics):
    add_heading(document, section_title, level=1)
    for topic in topics:
        add_heading(document, topic, level=2)
        add_body_paragraph(
            document,
            f"The topic of {topic.lower()} is central to understanding the Smart Finance Chatbot as a complete software system. "
            f"In this project, {topic.lower()} is not treated as an isolated feature, but as part of an end-to-end workflow that begins with user input and ends with a visible, verifiable response on the interface. "
            f"This makes the discussion academically useful because the reader can relate conceptual design decisions directly to the implemented files, runtime behavior, and observable outputs produced by the application."
        )
        add_body_paragraph(
            document,
            f"From an engineering perspective, {topic.lower()} demonstrates how small implementation choices affect reliability, maintainability, and user trust. "
            f"For example, when the system handles finance-related requests, the quality of {topic.lower()} influences whether the response is clear, whether data remains consistent, and whether the user feels confident enough to continue interacting with the system. "
            f"The project therefore uses simple but deliberate logic so that the behavior remains understandable during testing, report evaluation, and future extension work."
        )
        add_body_paragraph(
            document,
            f"The project also shows that {topic.lower()} has both technical and user-facing implications. "
            f"A design decision may appear small in code, yet it can change the speed of interaction, the amount of guidance available to the user, the readability of account information, or the ease with which errors can be corrected. "
            f"By documenting {topic.lower()} in detail, the report highlights that successful software projects are shaped not only by core algorithms, but also by the accumulation of thoughtful decisions across interface design, data handling, and communication flow."
        )
        add_body_paragraph(
            document,
            f"In future versions of the application, {topic.lower()} could be enhanced further through richer validation rules, smarter language interpretation, stronger persistence models, or analytics-driven interface improvements. "
            f"Even in its current form, however, the project provides a clear academic demonstration of how {topic.lower()} contributes to system quality. "
            f"This makes the present implementation a suitable foundation for advanced development while still remaining compact enough for detailed explanation in a student project report."
        )
        add_body_paragraph(
            document,
            f"A further academic advantage of documenting {topic.lower()} is that it allows the project report to connect theory with implementation. "
            f"Students often describe high-level architecture without showing how that architecture appears in the final code or interface. "
            f"Here, the discussion of {topic.lower()} directly supports that connection by showing how a design idea becomes a visible feature, a function-level decision, or a validation path that influences the final user experience."
        )
        add_body_paragraph(
            document,
            f"There are also quality assurance implications associated with {topic.lower()}. "
            f"Whenever the chatbot accepts user input, updates transaction data, or displays account information, the dependability of {topic.lower()} affects the overall credibility of the system. "
            f"This is particularly relevant in finance-oriented software because users are more sensitive to errors when values, balances, and transaction effects are involved. "
            f"For that reason, the report treats {topic.lower()} as a quality-related concern as well as a functional concern."
        )
        add_body_paragraph(
            document,
            f"From the perspective of usability, {topic.lower()} also influences how much effort is required from the user. "
            f"A strong implementation reduces confusion, shortens the interaction path, and helps the user predict what the system will do next. "
            f"When the software behaves consistently in areas related to {topic.lower()}, users become more comfortable exploring additional commands and trusting the feedback shown by the dashboard and chat widget."
        )
        add_body_paragraph(
            document,
            f"The same topic can also be examined from a maintenance viewpoint. "
            f"If the code responsible for {topic.lower()} is organized clearly, then future improvements become easier to implement, debug, and test. "
            f"That is one of the reasons the current project emphasizes modular functions and readable naming conventions: maintainability is not an afterthought, but a design goal that supports long-term value."
        )


def add_page_break(document):
    document.add_page_break()


def add_toc(document):
    paragraph = document.add_paragraph()
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = 'TOC \\o "1-3" \\h \\z \\u'
    fld_separate = OxmlElement("w:fldChar")
    fld_separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "Right-click and update the table to refresh page numbers."
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_separate, text, fld_end])


def build_cover_page(document):
    for _ in range(2):
        document.add_paragraph()
    add_center_paragraph(document, INSTITUTION, style="Title", size=18, bold=True, space_after=14)
    add_center_paragraph(document, "Final Project Report on", size=14, bold=False, space_after=8)
    add_center_paragraph(document, PROJECT_TITLE, style="Title", size=20, bold=True, space_after=8)
    add_center_paragraph(document, PROJECT_SUBTITLE, size=14, bold=True, space_after=28)

    meta_table = document.add_table(rows=1, cols=4)
    meta_table.style = "Table Grid"
    cells = meta_table.rows[0].cells
    cells[0].text = "Industry Mentor:"
    cells[1].text = MENTOR
    cells[2].text = "Guided by:"
    cells[3].text = GUIDE

    document.add_paragraph()
    add_center_paragraph(document, f"Student Name: {STUDENT_NAME}", size=13, bold=False, space_after=4)
    add_center_paragraph(document, "Academic Year: 2025-2026", size=12, bold=False, space_after=4)
    add_center_paragraph(document, "Project Domain: Finance Chatbot and Web Application", size=12, bold=False, space_after=4)
    add_page_break(document)


def build_toc_page(document):
    add_heading(document, "Table of Contents", level=1)
    add_toc(document)
    add_page_break(document)


def build_report(document):
    add_heading(document, "Executive Summary", level=1)
    add_body_paragraph(
        document,
        "This project presents FinVoice Dashboard, a Smart Finance Chatbot that enables users to interact with basic account information through natural language commands. "
        "The system combines a Python backend, a Flask web server, a responsive browser-based interface, and CSV-based data storage to deliver balance enquiry, transaction history, deposit, withdrawal, and account status services."
    )
    add_body_paragraph(
        document,
        "The application was developed as a lightweight and practical academic project. It demonstrates core software engineering concepts including modular programming, request-response handling, data validation, persistence using flat files, and user interface design. "
        "The project also shows how a command-line chatbot can be extended into a more modern web experience without depending on a complex database or external APIs."
    )
    add_body_paragraph(
        document,
        "Testing confirmed that the chatbot correctly handles supported commands, updates account data after transactions, prevents invalid withdrawals, and reflects recent activity on the interface. "
        "The final outcome is a simple but functional finance assistant suitable for academic demonstration, further enhancement, and future integration with richer banking workflows."
    )

    add_heading(document, "Background", level=1)
    add_body_paragraphs(
        document,
        [
            "Digital finance systems increasingly rely on conversational interfaces to make information access easier for non-technical users. Many users prefer typing short natural language requests such as balance, status, or transaction history instead of navigating multiple screens.",
            "Modern software systems are expected to respond quickly, present meaningful information clearly, and reduce cognitive effort for the user. A finance chatbot fits this expectation because it reduces the need to remember menu paths and instead allows interaction through direct commands expressed in plain language.",
            "In academic settings, finance-related prototypes are useful because they combine multiple computing concerns in a single manageable scope. These include data storage, arithmetic processing, validation, state updates, request handling, interface rendering, and user experience design.",
            "This project was therefore selected to demonstrate how natural language input can simplify common finance-related operations in a controlled local environment. Although the application is intentionally lightweight, it reflects the same conceptual flow seen in larger financial systems: the user submits a request, the application validates the intent, performs business logic, accesses stored data, and returns a clear response.",
            "Another important motivation for the project is that many beginner software projects focus only on display or only on backend logic. This report documents a project that combines both. The command-line assistant demonstrates the core computational model, while the web dashboard transforms that logic into a more user-friendly solution that feels closer to a real-world digital product.",
        ],
    )

    add_heading(document, "Problem Statement", level=2)
    add_body_paragraphs(
        document,
        [
            "Users often need quick access to basic account information such as available balance, transaction history, deposits, withdrawals, and account status. Traditional interfaces may require multiple clicks or structured form inputs, which can feel rigid for simple requests.",
            "The problem addressed by this project is how to design a simple local finance assistant that accepts short natural language commands, interprets the user intent reliably, and returns accurate account-related information in a readable way.",
            "The challenge is not only to create responses, but also to ensure that transaction updates are persisted correctly, invalid operations are handled safely, and the same logic can be presented through both a terminal interface and a web interface.",
        ],
    )

    add_heading(document, "Need for the Project", level=2)
    add_body_paragraphs(
        document,
        [
            "The need for the project emerges from the growing importance of human-centered interfaces in software systems. Even in small systems, users expect software to guide them, understand short requests, and reduce the need for technical knowledge.",
            "A finance chatbot is also an ideal educational project because it demonstrates how a local data source can be transformed into a conversational application. The learner gains experience in backend programming, frontend development, file handling, API design, and validation logic.",
            "This project further shows how an initial command-line application can evolve into a web-based dashboard without rewriting the core business functions. That progression reflects a realistic software engineering approach in which stable logic is reused while the user interface continues to improve.",
        ],
    )

    add_heading(document, "Aim", level=2)
    add_body_paragraph(
        document,
        "The primary aim of this project is to design, develop, and evaluate a Smart Finance Chatbot that enables users to perform basic account-related queries and actions using simple text commands through both command-line and web interfaces."
    )
    add_body_paragraph(document, "Key objectives of the project are:")
    add_bullet(document, "To provide a natural language style interface for common finance operations.")
    add_bullet(document, "To maintain transaction records in a lightweight CSV file.")
    add_bullet(document, "To compute opening balance, current balance, credits, and debits accurately.")
    add_bullet(document, "To extend the original chatbot into a responsive Flask-based web application.")
    add_bullet(document, "To validate deposit and withdrawal requests and handle invalid input safely.")

    add_heading(document, "Technologies", level=2)
    add_body_paragraph(document, "The project uses a small but effective technology stack:")
    add_number(document, "Python 3.x for chatbot logic, transaction handling, and financial calculations.")
    add_number(document, "Flask for the web server, routing, template rendering, and JSON API responses.")
    add_number(document, "HTML5 for page structure and content presentation.")
    add_number(document, "CSS3 for styling, layout, gradients, cards, and responsive design.")
    add_number(document, "JavaScript for chatbot interactivity, asynchronous requests, and transaction history refresh.")
    add_number(document, "CSV file storage for recording credits, debits, and descriptions without a database.")
    add_body_paragraphs(
        document,
        [
            "The technology choices were intentionally conservative. Instead of introducing unnecessary frameworks, the project uses standard tools that are easy to understand, easy to run locally, and well suited to academic evaluation.",
            "Using Python and Flask keeps the backend readable and beginner-friendly. At the same time, HTML, CSS, and JavaScript provide enough flexibility to build an interface that appears modern and interactive, while still remaining transparent to the student during explanation and viva.",
        ],
    )

    add_heading(document, "Hardware Architecture", level=2)
    add_body_paragraph(
        document,
        "The system follows a single-machine development architecture suitable for academic demonstration and local execution."
    )
    add_bullet(document, "Client Side: Browser used to display the dashboard and chat widget.")
    add_bullet(document, "Application Server: Flask application running locally to serve pages and API responses.")
    add_bullet(document, "Storage Unit: CSV file used to store transaction history.")
    add_bullet(document, "Development Machine: Standard laptop or desktop capable of running Python and a browser.")
    add_body_paragraph(document, "Minimum recommended hardware:")
    add_bullet(document, "Processor: Dual-core or higher")
    add_bullet(document, "RAM: 4 GB recommended")
    add_bullet(document, "Storage: Less than 1 GB for project files and runtime environment")

    add_heading(document, "Software Architecture", level=2)
    add_body_paragraph(document, "The software architecture is divided into three main layers:")
    add_number(document, "Presentation Layer: `templates/index.html`, `static/style.css`, and `static/app.js` manage the dashboard, cards, command chips, and chat widget.")
    add_number(document, "Application Layer: `app.py` handles routing while `project.py` processes messages, validates commands, calculates balances, and persists transactions.")
    add_number(document, "Persistence Layer: `transactions.csv` stores structured transaction records containing type, amount, and description.")
    add_body_paragraph(document, "Key architectural characteristics include modular helper functions, stateless HTTP request handling, JSON-based chatbot communication, and separation between frontend design and backend processing.")
    add_body_paragraphs(
        document,
        [
            "The architecture is purposely layered so that each responsibility remains understandable. The route layer receives requests, the service layer interprets the meaning of those requests, and the persistence layer provides structured transaction data for calculations and updates.",
            "This layered approach improves maintainability. If the project later adds authentication, a database, or advanced NLP, those changes can be introduced with minimal disruption because the current files already reflect distinct functional roles.",
        ],
    )

    add_heading(document, "Literature and Conceptual Overview", level=1)
    add_body_paragraphs(
        document,
        [
            "Conversational systems are widely used in customer support, education, e-commerce, and finance. Their core value lies in allowing users to express needs naturally, while the system converts those needs into structured operations.",
            "In finance applications, conversational tools are often used to answer frequently asked questions, summarize account activity, and guide users through self-service actions. Large-scale systems may use advanced natural language processing or machine learning pipelines, but rule-based approaches remain valuable in domains where command vocabulary is limited and interpretability is important.",
            "This project follows a rule-based conceptual model. Rather than attempting open-ended conversation, it focuses on specific actionable tasks. This is appropriate for an academic prototype because it makes system behavior observable, debuggable, and easy to justify during documentation and presentation.",
            "The conceptual structure of the chatbot can be understood as a pipeline: user expression, input cleaning, command detection, parameter extraction, validation, state update, and response generation. Even though the codebase is small, this sequence reflects the same logic found in larger production systems, only with reduced complexity.",
            "A local finance assistant also introduces ethical and reliability considerations. Because financial information can influence user decisions, the system must avoid misleading outputs. For this reason, the current implementation prioritizes explicit command handling over ambiguous guessing. That choice improves trustworthiness and makes the project safer as a demonstration system.",
        ],
    )

    add_heading(document, "System", level=1)
    add_body_paragraph(
        document,
        "The system is a web-based and command-line enabled finance assistant designed to process simple text commands related to personal account activity. "
        "Users can ask for current balance, opening balance, account status, transaction summary, recent transactions, deposits, and withdrawals."
    )
    add_body_paragraph(
        document,
        "The frontend provides a modern dashboard called FinVoice, while the backend interprets commands using keyword matching. "
        "Supported messages are sent to the `/api/chat` endpoint, processed on the server, and returned as JSON replies for display inside the chat widget."
    )

    add_heading(document, "Requirements", level=2)
    add_body_paragraph(document, "The requirements of the project were defined to ensure the system is functionally complete, user-friendly, and easy to deploy.")

    add_heading(document, "Functional Requirements", level=3)
    add_body_paragraph(document, "The system must:")
    add_bullet(document, "Display the current balance and opening balance.")
    add_bullet(document, "Show recent transaction history.")
    add_bullet(document, "Display account status and summary details.")
    add_bullet(document, "Accept deposit commands with a numeric amount.")
    add_bullet(document, "Accept withdrawal commands and block withdrawals that exceed available balance.")
    add_bullet(document, "Persist new transactions in the CSV file.")
    add_bullet(document, "Support both browser-based and command-line interaction.")

    add_heading(document, "User Requirements", level=3)
    add_bullet(document, "The user should be able to enter short plain-language commands.")
    add_bullet(document, "The interface should provide quick action buttons for common tasks.")
    add_bullet(document, "The user should receive immediate feedback after each transaction.")
    add_bullet(document, "The interface should remain simple enough for beginners to understand.")

    add_heading(document, "Environmental Requirements", level=3)
    add_bullet(document, "Operating System: Windows, Linux, or macOS")
    add_bullet(document, "Python 3.x installed")
    add_bullet(document, "Flask dependency installed")
    add_bullet(document, "Modern browser such as Chrome, Edge, or Firefox")

    add_heading(document, "Design and Architecture", level=1)
    add_body_paragraph(document, "The overall design follows a clean separation of responsibilities across the interface, business logic, and storage components.")
    add_number(document, "User opens the home page and views account metrics and recent transactions.")
    add_number(document, "User enters a text command or clicks a quick-action button.")
    add_number(document, "JavaScript sends the command to the Flask API using a POST request.")
    add_number(document, "The backend normalizes input, identifies the requested operation, and performs validation.")
    add_number(document, "If required, the backend updates the CSV file and recalculates account totals.")
    add_number(document, "The chatbot reply and refreshed snapshot are returned to the frontend and rendered immediately.")
    add_body_paragraph(
        document,
        "This design keeps the system easy to maintain because each file has a specific role. "
        "It also allows the same core finance logic to be reused across different interfaces."
    )
    add_body_paragraphs(
        document,
        [
            "The architecture also supports incremental development. The student can first validate the core logic through the terminal version, then layer the Flask routes, then attach the browser interface, and finally refine the visual design. Each stage produces a working milestone.",
            "From a software engineering perspective, the project highlights a useful principle: interface complexity should not be mixed into the data-processing layer. By keeping calculations and transaction logic inside helper functions, the system avoids duplication and preserves consistency across modes of use.",
        ],
    )

    add_heading(document, "System Modules", level=2)
    add_heading(document, "Module 1: File Initialization and Data Integrity", level=3)
    add_body_paragraphs(
        document,
        [
            "The first module ensures that the transaction file exists and uses the correct header format. This is implemented through `ensure_transactions_file()`, which creates the CSV file when it is missing and repairs legacy rows if the file structure is incompatible.",
            "This module is important because it protects the rest of the application from malformed input sources. Rather than assuming ideal data, the project performs preliminary normalization so downstream functions can work with a consistent structure.",
            "In practical terms, this module makes the application more robust during repeated execution, demonstrations, and manual edits to the transaction file. It reduces failure conditions and makes the system easier to maintain in academic lab environments.",
        ],
    )
    add_heading(document, "Module 2: Transaction Loading and Persistence", level=3)
    add_body_paragraphs(
        document,
        [
            "The second module reads transactions from CSV and stores new records whenever deposits or withdrawals are made. The function `load_transactions()` converts each row into a dictionary and filters out invalid numeric values.",
            "The function `save_transaction()` appends formatted records to the CSV file with consistent field ordering. This persistence strategy is simple but effective for a single-user prototype where transparency is more important than scalability.",
            "Because the file remains human-readable, it also supports demonstration and evaluation. The examiner can inspect stored records directly and verify that financial actions performed through the chatbot are reflected in persistent storage.",
        ],
    )
    add_heading(document, "Module 3: Finance Computation Engine", level=3)
    add_body_paragraphs(
        document,
        [
            "The finance computation module calculates the current balance by applying credits and debits over the opening balance. This logic is implemented in `calculate_balance()` and is reused whenever a current snapshot is required.",
            "In addition to the main balance, the system computes total credits, total debits, transaction count, and a concise status summary. These values are grouped into a reusable data object by `get_finance_snapshot()`.",
            "This module demonstrates how a small set of helper functions can produce high-value derived information from basic stored records. It also ensures that the interface always reflects the latest account state after each action.",
        ],
    )
    add_heading(document, "Module 4: Command Interpretation Module", level=3)
    add_body_paragraphs(
        document,
        [
            "The command interpretation module is centered around `process_chat_message()`. It receives raw user input, normalizes the text, checks supported intents, and determines the correct response path.",
            "Supported commands include help, greeting, balance, summary, status, recent transactions, last transaction, deposits, withdrawals, and exit behavior. The design is rule-based, using keyword matching so that commands remain predictable and easy to explain.",
            "This module is a strong example of practical intent classification using lightweight logic. While it does not use machine learning, it still illustrates the essential concept of mapping user language into specific system operations.",
        ],
    )
    add_heading(document, "Module 5: Web Interface Module", level=3)
    add_body_paragraphs(
        document,
        [
            "The web interface module includes Flask routing on the backend and dashboard rendering on the frontend. The route `/` prepares a finance snapshot and injects that data into the template for immediate display.",
            "The route `/api/chat` accepts POST requests and returns structured JSON replies. On the browser side, JavaScript captures user messages, sends them asynchronously, and appends bot responses to the chat window without reloading the page.",
            "This module transforms the project from a purely functional exercise into a user-facing product. It also demonstrates client-server communication, template rendering, and dynamic DOM updates.",
        ],
    )

    add_heading(document, "Implementation", level=1)
    add_body_paragraph(document, "The implementation was completed in stages to move from core chatbot logic to a usable web application.")
    add_number(document, "Transaction file setup: the system creates or repairs the CSV file structure when needed.")
    add_number(document, "Data loading: transaction rows are read, validated, and converted into Python dictionaries.")
    add_number(document, "Balance computation: credits are added and debits are subtracted from the opening balance.")
    add_number(document, "Command processing: the chatbot checks supported keywords such as help, balance, summary, deposit, and withdraw.")
    add_number(document, "Amount extraction: numeric values are parsed from user input for transaction commands.")
    add_number(document, "Web integration: Flask routes expose the home page and a chatbot API endpoint.")
    add_number(document, "Frontend behavior: JavaScript appends messages dynamically and refreshes the recent history panel.")
    add_body_paragraph(
        document,
        "The project also preserves an earlier command-line chatbot mode in `project.py`, which demonstrates how the application evolved from a terminal prototype into a richer web-based solution."
    )
    add_body_paragraphs(
        document,
        [
            "Implementation decisions were guided by clarity and reliability. Functions were kept short, descriptive, and logically grouped so that each block of code could be discussed independently during review.",
            "An additional strength of the implementation is that the snapshot returned by the backend includes both the textual reply and updated account information. This allows the frontend to refresh recent transactions without performing multiple API calls, which keeps the interface responsive and the code simpler.",
        ],
    )

    add_heading(document, "Algorithmic Flow", level=2)
    add_body_paragraph(document, "The high-level algorithm for user command processing can be described as follows:")
    add_number(document, "Receive user message from terminal input or browser form.")
    add_number(document, "Trim whitespace and convert the message to lowercase for normalized matching.")
    add_number(document, "If the message is empty, return a prompt asking for valid input.")
    add_number(document, "Load the latest transaction snapshot from the CSV file.")
    add_number(document, "Compare the message against known command groups.")
    add_number(document, "If the command requires an amount, extract the numeric value from the text.")
    add_number(document, "Validate the amount and check business rules such as positive values and sufficient balance.")
    add_number(document, "If a transaction is valid, store it in the CSV file and rebuild the snapshot.")
    add_number(document, "Return a human-readable textual response together with the latest financial summary.")
    add_number(document, "Render the response in the current interface mode.")

    add_heading(document, "Detailed Code Walkthrough", level=2)
    add_body_paragraphs(
        document,
        [
            "The file `app.py` is intentionally concise. It focuses only on Flask application setup, rendering of the home page, and exposing the chat API. This minimal route file keeps request handling easy to audit.",
            "The file `project.py` contains the business logic. It manages file creation, parsing, transaction writing, current balance computation, command recognition, and the original terminal-based chatbot loop. This concentration of logic is useful in a compact academic project because it provides a single location to explain the main behavior.",
            "The frontend template `index.html` combines dashboard content with chatbot controls. Server-provided data is inserted through Jinja templating and then reused by the browser using a small embedded JavaScript object.",
            "The stylesheet `style.css` is responsible for the visual identity of the dashboard. It defines variables, gradients, cards, spacing, responsive layout behavior, and the floating chat widget. These design choices make the final project appear more polished than a plain form-based interface.",
            "The script `app.js` handles event listeners, message rendering, API calls, and recent-history refresh. It is intentionally small, which makes it easy to trace the flow from user action to server response to DOM update.",
        ],
    )

    add_heading(document, "Testing", level=1)
    add_body_paragraph(document, "Manual functional testing was used to verify the behavior of the chatbot and interface.")
    add_number(document, "Input validation test: empty input should prompt the user to enter a command.")
    add_number(document, "Balance enquiry test: the chatbot should return the correct current balance.")
    add_number(document, "Summary test: the chatbot should return status, balances, and transaction totals.")
    add_number(document, "Deposit test: valid deposit amounts should be saved and reflected in the updated balance.")
    add_number(document, "Withdrawal test: valid withdrawal amounts should be processed only when sufficient balance exists.")
    add_number(document, "Insufficient balance test: very large withdrawal requests should be rejected.")
    add_number(document, "History test: recent transactions should appear in both chatbot responses and dashboard history.")
    add_number(document, "UI test: quick-action buttons should open the chat and trigger the correct commands.")
    add_body_paragraphs(
        document,
        [
            "Testing in this project focused on correctness, repeatability, and user-facing clarity. Because financial operations must remain accurate, even a simple prototype benefits from systematic test thinking.",
            "The test strategy combined manual interaction with inspection of the CSV file after each operation. This made it possible to verify not only the reply shown on screen but also the persistence behavior underneath.",
        ],
    )

    add_heading(document, "Test Case Documentation", level=2)
    test_cases = [
        ("TC-01", "Open the web page", "Dashboard loads successfully with summary cards visible."),
        ("TC-02", "Enter help", "Supported commands are listed clearly."),
        ("TC-03", "Enter balance", "Current balance is returned accurately."),
        ("TC-04", "Enter opening balance", "Initial balance is displayed accurately."),
        ("TC-05", "Enter summary", "Status, opening balance, current balance, and totals are shown."),
        ("TC-06", "Enter transactions", "Recent transactions are listed in order."),
        ("TC-07", "Enter last transaction", "Most recent transaction is returned correctly."),
        ("TC-08", "Enter deposit 500", "Credit transaction is saved and updated balance is shown."),
        ("TC-09", "Enter withdraw 300", "Debit transaction is saved and updated balance is shown."),
        ("TC-10", "Enter withdraw with no amount", "User is prompted to provide a valid command."),
        ("TC-11", "Enter deposit -50", "Invalid amount is rejected."),
        ("TC-12", "Enter very large withdrawal", "System rejects request with insufficient balance message."),
        ("TC-13", "Use quick-action buttons", "Buttons open chat and submit predefined commands."),
        ("TC-14", "Refresh page after transactions", "Recent history remains visible from persisted CSV data."),
        ("TC-15", "Run terminal chatbot mode", "CLI supports the same finance operations correctly."),
    ]
    for case_id, scenario, expected in test_cases:
        add_body_paragraph(document, f"{case_id}: Scenario - {scenario}. Expected Result - {expected}")

    add_heading(document, "Error Handling and Validation", level=2)
    add_body_paragraphs(
        document,
        [
            "The application validates empty messages, invalid numeric input, non-positive amounts, and withdrawals that exceed the current balance. These checks prevent incorrect state transitions and improve user trust.",
            "The system also ignores malformed CSV rows during loading. This prevents a single bad record from crashing the entire application and reflects defensive programming practice.",
            "Clear response messages were chosen deliberately. In finance-related contexts, a vague error can confuse users. The project therefore returns precise feedback such as requesting a valid deposit command or indicating insufficient balance.",
        ],
    )

    add_heading(document, "Graphical User Interface (GUI) Layout", level=1)
    add_body_paragraph(
        document,
        "The interface is designed as a dashboard with a hero section, finance summary panel, feature description cards, recent transaction history, and a floating chat launcher. "
        "The visual design uses gradients, glass-style cards, accent colors, and responsive layout rules to maintain usability across desktop and mobile screens."
    )
    add_bullet(document, "Header area introduces the project as a Natural Language Interface for Finance Infrastructure.")
    add_bullet(document, "Summary panel shows current balance, account status, and transaction count.")
    add_bullet(document, "Feature cards explain the purpose of the project and supported prompts.")
    add_bullet(document, "History section displays the latest transaction activity.")
    add_bullet(document, "Chat widget enables direct interaction with the finance assistant.")
    add_body_paragraphs(
        document,
        [
            "A major goal of the GUI was to demonstrate that even a simple rule-based backend can be presented through an attractive and modern interface. This is important in academic submissions because visual polish often helps communicate the maturity of the solution.",
            "The use of command chips and quick-action buttons also reduces user hesitation. New users can test the chatbot immediately without having to guess command phrasing, which improves first-use success rate.",
            "Responsive styling ensures that the dashboard remains usable on smaller screens. Layout blocks stack vertically, spacing adjusts, and the chat widget resizes within the viewport. This reflects awareness of practical usability concerns beyond desktop-only development.",
        ],
    )

    add_heading(document, "User Manual", level=1)
    add_heading(document, "Installation Procedure", level=2)
    add_number(document, "Install Python 3 on the system.")
    add_number(document, "Install the dependency listed in `requirements.txt`, primarily Flask.")
    add_number(document, "Place project files in a working directory.")
    add_number(document, "Run `python app.py` to start the Flask web server.")
    add_number(document, "Open the provided localhost address in a browser.")
    add_heading(document, "Operating Instructions", level=2)
    add_body_paragraphs(
        document,
        [
            "After opening the dashboard, the user can view the current balance and recent transaction details directly from the home page. This provides immediate context before any chat interaction begins.",
            "The user may click the floating chat launcher to open the chatbot widget. Commands can then be typed manually or selected using the built-in quick-action buttons.",
            "For deposits and withdrawals, the user must include a numeric amount in the command. Example commands include `deposit 500` and `withdraw 300`.",
            "The recent activity panel updates automatically after successful transactions. This creates a visible link between user action and persisted financial state.",
        ],
    )
    add_heading(document, "Sample User Interactions", level=2)
    sample_dialogues = [
        ("User: help", "Bot: Displays the list of supported commands."),
        ("User: balance", "Bot: Returns the current available balance."),
        ("User: summary", "Bot: Returns opening balance, current balance, totals, and status."),
        ("User: transactions", "Bot: Returns recent transaction history."),
        ("User: deposit 1000", "Bot: Confirms deposit and shows updated balance."),
        ("User: withdraw 200", "Bot: Confirms withdrawal and shows remaining balance."),
        ("User: withdraw 999999", "Bot: Rejects request due to insufficient balance."),
    ]
    for user_line, bot_line in sample_dialogues:
        add_body_paragraph(document, f"{user_line} {bot_line}")

    add_heading(document, "Customer Testing", level=1)
    add_body_paragraph(
        document,
        "During informal user testing, the interface was found to be easy to understand because the command chips and quick actions reduce the effort required to remember exact commands. "
        "Users were able to identify balance, summary, and transaction features quickly. The withdrawal and deposit flows were also simple to follow because the chatbot immediately returns updated account information."
    )

    add_heading(document, "Evaluation", level=1)
    add_body_paragraph(
        document,
        "The project successfully meets its core academic objectives. It demonstrates natural language style interaction, local transaction persistence, command validation, and a full-stack web workflow. "
        "Its strengths include simplicity, readability of code, ease of local deployment, and a polished frontend presentation."
    )
    add_body_paragraph(
        document,
        "The main limitation is that the chatbot currently relies on keyword matching rather than advanced natural language understanding. "
        "In addition, the storage layer uses a CSV file, which is acceptable for a small prototype but less suitable for multi-user or large-scale systems."
    )
    add_body_paragraphs(
        document,
        [
            "Another evaluation criterion is explainability. Because the logic is rule-based, every major response can be traced to a specific branch in the source code. This is valuable in educational assessment because the student can justify system decisions clearly.",
            "The project also scores well on affordability and accessibility. It runs locally, requires minimal dependencies, and does not rely on paid APIs or specialized infrastructure. These properties make it practical for classroom demonstration and self-learning.",
        ],
    )

    add_heading(document, "Snapshots of the Project", level=1)
    add_body_paragraph(document, "Add screenshots of the following pages in this section to match the sample report format:")
    add_bullet(document, "Home page showing dashboard and balance cards")
    add_bullet(document, "Chat widget open with sample conversation")
    add_bullet(document, "Recent transaction history list")
    add_bullet(document, "Deposit command result")
    add_bullet(document, "Withdrawal command result")

    add_heading(document, "Conclusions", level=1)
    add_body_paragraph(
        document,
        "The Smart Finance Chatbot project demonstrates how simple natural language commands can improve access to basic financial information. "
        "By integrating backend logic, persistent transaction records, and a responsive web interface, the system provides a complete end-to-end example of a practical software project."
    )

    add_heading(document, "Further Development or Research", level=1)
    add_bullet(document, "Replace CSV storage with a relational database such as SQLite or MySQL.")
    add_bullet(document, "Add authentication and per-user account management.")
    add_bullet(document, "Improve command understanding using NLP libraries or AI services.")
    add_bullet(document, "Support transaction categories, dates, filters, and downloadable statements.")
    add_bullet(document, "Add charts and analytics for spending patterns.")
    add_body_paragraphs(
        document,
        [
            "Future work may also include role-based separation between normal users and administrators, multilingual command support, and integration with voice input. These additions would move the project closer to real-world digital banking assistants.",
            "A useful research extension would be to compare rule-based intent matching with machine-learning-based intent classification on the same command set. Such a comparison could evaluate accuracy, transparency, implementation effort, and runtime complexity.",
        ],
    )

    add_heading(document, "Project Management Perspective", level=1)
    add_heading(document, "Scope Definition", level=2)
    add_body_paragraphs(
        document,
        [
            "The scope of the project was intentionally restricted to fundamental finance operations in order to ensure correctness and complete implementation within the academic timeline. This prevented feature overload and kept the focus on quality.",
            "Core scope items included balance computation, transaction storage, deposits, withdrawals, transaction history, summary generation, and a browser-based interface. Features such as authentication, databases, and machine learning were identified as future extensions rather than mandatory deliverables.",
        ],
    )
    add_heading(document, "Development Phases", level=2)
    add_body_paragraphs(
        document,
        [
            "The development process can be divided into requirement identification, initial CLI prototype creation, transaction persistence design, web integration, frontend enhancement, testing, and documentation.",
            "This phase-based approach reduced risk because each stage produced a working artifact. Problems in calculations or persistence could be solved before time was spent on interface polish.",
            "A phased method also made progress easier to communicate in weekly reviews. The student could demonstrate concrete milestones rather than abstract plans.",
        ],
    )

    add_heading(document, "Security and Data Considerations", level=1)
    add_body_paragraphs(
        document,
        [
            "Although the system is a local prototype, it still introduces useful discussion points about data security. Financial information is sensitive, so even a demonstration system should avoid accidental corruption and provide clear transaction records.",
            "The current implementation stores data locally in a CSV file. This is acceptable for demonstration, but future versions should include authentication, encrypted storage, audit timestamps, and stronger validation for production-like scenarios.",
            "The project therefore serves as a teaching example not only for functionality but also for awareness of security limitations in early-stage prototypes.",
        ],
    )

    add_heading(document, "Advantages of the Proposed System", level=1)
    advantages = [
        "Simple and easy to understand for beginners.",
        "Supports both command-line and web-based usage.",
        "Requires minimal hardware and software resources.",
        "Provides immediate financial summaries and transaction feedback.",
        "Stores data in a transparent and human-readable format.",
        "Demonstrates modular full-stack development in a compact project.",
        "Can be extended incrementally without redesigning the core logic.",
    ]
    for item in advantages:
        add_bullet(document, item)

    add_heading(document, "Limitations of the Proposed System", level=1)
    limitations = [
        "Relies on keyword matching rather than deep language understanding.",
        "Uses a CSV file instead of a robust multi-user database.",
        "Does not support authentication or authorization.",
        "Does not track timestamps or advanced transaction metadata.",
        "Not designed for concurrent multi-user access.",
        "Focused on a limited command vocabulary.",
    ]
    for item in limitations:
        add_bullet(document, item)

    add_generated_deep_dive(
        document,
        "Comprehensive Functional Discussion",
        [
            "Balance Enquiry Workflow",
            "Opening Balance Representation",
            "Transaction History Retrieval",
            "Deposit Command Processing",
            "Withdrawal Command Processing",
            "Summary Generation Logic",
            "Account Status Reporting",
            "Recent Activity Visualization",
            "Chat Command Guidance",
            "Handling Unsupported Requests",
        ],
    )

    add_generated_deep_dive(
        document,
        "Comprehensive Interface Discussion",
        [
            "Hero Section Communication Strategy",
            "Dashboard Information Hierarchy",
            "Visual Emphasis Through Typography",
            "Use of Color and Contrast",
            "Glass Card Presentation Style",
            "Quick Action Button Design",
            "Floating Chat Launcher Behavior",
            "Responsive Layout Adaptation",
            "Conversation Bubble Readability",
            "History Panel Feedback Design",
        ],
    )

    add_generated_deep_dive(
        document,
        "Comprehensive Backend Discussion",
        [
            "Flask Route Design",
            "JSON Response Structure",
            "Transaction File Initialization",
            "CSV Parsing and Validation",
            "Snapshot Construction Logic",
            "Keyword Matching Strategy",
            "Amount Extraction Approach",
            "Business Rule Enforcement",
            "Function Reusability Principles",
            "Command-Line and Web Mode Reuse",
        ],
    )

    add_generated_deep_dive(
        document,
        "Comprehensive Quality Discussion",
        [
            "Manual Testing Discipline",
            "Accuracy of Financial Calculations",
            "Error Message Clarity",
            "Persistence Verification",
            "User Confidence and Trust",
            "Performance in Local Execution",
            "Maintainability of Source Code",
            "Scalability Considerations",
            "Educational Value of the Prototype",
            "Future Research Readiness",
        ],
    )

    add_heading(document, "References", level=1)
    add_number(document, "Python Software Foundation. Python 3 Documentation.")
    add_number(document, "Flask Documentation for routing, templates, and JSON responses.")
    add_number(document, "MDN Web Docs for HTML, CSS, and JavaScript interface behavior.")

    add_heading(document, "Appendix", level=1)
    add_body_paragraph(document, "Sample supported commands:")
    add_bullet(document, "help")
    add_bullet(document, "balance")
    add_bullet(document, "opening balance")
    add_bullet(document, "summary")
    add_bullet(document, "transactions")
    add_bullet(document, "last transaction")
    add_bullet(document, "show status")
    add_bullet(document, "deposit 500")
    add_bullet(document, "withdraw 300")
    add_heading(document, "Appendix A: File Structure", level=2)
    add_bullet(document, "app.py - Flask application entry point.")
    add_bullet(document, "project.py - chatbot logic and transaction processing.")
    add_bullet(document, "transactions.csv - persistent transaction storage.")
    add_bullet(document, "templates/index.html - dashboard template.")
    add_bullet(document, "static/style.css - dashboard styling.")
    add_bullet(document, "static/app.js - browser-side interactivity.")
    add_heading(document, "Appendix B: Function Summary", level=2)
    function_summaries = [
        "show_help(): displays available commands in the terminal mode.",
        "ensure_transactions_file(): creates or repairs the CSV storage file.",
        "load_transactions(): reads and validates stored transaction rows.",
        "save_transaction(): appends a new transaction to persistent storage.",
        "calculate_balance(): computes current balance from opening value and transactions.",
        "matches_command(): checks whether input contains supported keywords.",
        "format_currency(): formats numeric output in rupee notation.",
        "get_finance_snapshot(): builds a full summary object for the interface.",
        "process_chat_message(): handles chatbot message interpretation and responses.",
        "extract_amount(): parses numeric values from user text.",
        "chatbot(): supports the command-line interaction loop.",
    ]
    for item in function_summaries:
        add_body_paragraph(document, item)
    add_heading(document, "Appendix C: Extended Discussion", level=2)
    add_body_paragraphs(
        document,
        [
            "This project demonstrates that meaningful user interaction does not require very large infrastructure. By carefully combining small, focused components, a student can build a system that is understandable, usable, and expandable.",
            "Another educational value of the project is that it teaches the relationship between stored data and interactive interfaces. Every visible value on the dashboard originates from persisted records and computed summaries, reinforcing the idea that frontend design and backend logic must remain synchronized.",
            "The project also offers a clear path for future portfolio development. A student can extend this work with charts, databases, authentication, search, export, or AI-based intent recognition and thereby transform the same foundation into a more advanced capstone.",
            "From the perspective of report writing, the project is strong because it includes problem identification, requirement analysis, design thinking, implementation detail, testing evidence, evaluation, and future scope. Each of these dimensions contributes to a complete academic submission rather than a code-only demonstration.",
            "Finally, the project illustrates a practical software development mindset: start with a narrow, reliable solution; verify the important operations; and then improve usability through interface design. That principle is valuable far beyond this single application and is one of the central lessons documented in this report.",
        ],
    )

    add_heading(document, "Weekly Progress Reports", level=1)
    add_number(document, "Week 1: Selected project topic and identified chatbot features.")
    add_number(document, "Week 2: Implemented transaction storage and balance calculation logic.")
    add_number(document, "Week 3: Added chatbot command processing for finance-related queries.")
    add_number(document, "Week 4: Built Flask integration for browser access.")
    add_number(document, "Week 5: Designed dashboard interface with chat widget and history panel.")
    add_number(document, "Week 6: Performed testing, refined UI, and prepared documentation.")
    add_heading(document, "Expanded Weekly Notes", level=2)
    weekly_notes = [
        "Week 1 focused on selecting a finance chatbot problem statement, identifying end-user needs, and determining the minimum feature set required for a complete prototype.",
        "Week 2 was dedicated to building the CSV storage model, deciding on transaction fields, and implementing opening balance and current balance computation logic.",
        "Week 3 concentrated on supported commands, keyword matching, command validation, and user feedback messages for both successful and unsuccessful scenarios.",
        "Week 4 introduced the Flask application structure, route design, template rendering, and API response formatting for asynchronous browser interaction.",
        "Week 5 covered interface improvement, visual styling, responsive layout, quick-action design, and transaction history presentation.",
        "Week 6 involved systematic testing, verifying persistence behavior, refining message quality, identifying limitations, and completing academic documentation.",
        "The final stage of work involved preparing the project for submission, organizing explanations section by section, and aligning the written report with the implemented codebase.",
    ]
    for note in weekly_notes:
        add_body_paragraph(document, note)

    add_heading(document, "Glossary", level=1)
    glossary = [
        "API: Application Programming Interface used for communication between frontend and backend.",
        "CSV: Comma-Separated Values file format used for lightweight data storage.",
        "Dashboard: Visual page summarizing important account information.",
        "Flask: Lightweight Python web framework used in this project.",
        "Intent: The operation the user wants the chatbot to perform.",
        "Persistence: Storage of data so that it remains available across executions.",
        "Responsive Design: Interface behavior that adapts to different screen sizes.",
        "Snapshot: Consolidated finance summary returned by the backend.",
    ]
    for item in glossary:
        add_body_paragraph(document, item)


def main():
    document = Document()
    style_normal(document)
    set_margins(document)
    build_cover_page(document)
    build_toc_page(document)
    build_report(document)
    document.save(OUTPUT_FILE)
    print(f"Created: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
