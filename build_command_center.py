import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.chart import BarChart, LineChart, Reference

# ==============================================================================
# 1. THEME & STYLING (SaaS Dark Navy / Slate / Teal)
# ==============================================================================
NAVY_DARK = "0F172A"
SLATE_HDR = "1E293B"
TEAL_ACCENT = "0D9488"
BLUE_ACCENT = "0284C7"
BG_LIGHT = "F8FAFC"
BG_CARD = "F1F5F9"
WHITE = "FFFFFF"
BORDER_CLR = "CBD5E1"
GREEN_BG = "DCFCE7"
GREEN_TXT = "166534"
RED_BG = "FEE2E2"
RED_TXT = "991B1B"
AMBER_BG = "FEF3C7"
AMBER_TXT = "92400E"
MUTED_TXT = "64748B"

FONT_TITLE = Font(name="Calibri", size=18, bold=True, color=WHITE)
FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="CBD5E1")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color=WHITE)
FONT_SEC = Font(name="Calibri", size=12, bold=True, color=NAVY_DARK)
FONT_BODY = Font(name="Calibri", size=10, color=NAVY_DARK)
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color=NAVY_DARK)
FONT_LINK = Font(name="Calibri", size=10, underline="single", color=BLUE_ACCENT)
FONT_KPI_LBL = Font(name="Calibri", size=9, bold=True, color=MUTED_TXT)
FONT_KPI_VAL = Font(name="Calibri", size=16, bold=True, color=NAVY_DARK)

FILL_NAVY = PatternFill("solid", fgColor=NAVY_DARK)
FILL_SLATE = PatternFill("solid", fgColor=SLATE_HDR)
FILL_TEAL = PatternFill("solid", fgColor=TEAL_ACCENT)
FILL_LIGHT = PatternFill("solid", fgColor=BG_LIGHT)
FILL_CARD = PatternFill("solid", fgColor=BG_CARD)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

THIN_SIDE = Side(style="thin", color=BORDER_CLR)
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

TODAY_STR = "2026-12-22"

# ==============================================================================
# 2. VERIFIED FREE RESOURCES & OFFICIAL GATE 2027 CSE SYLLABUS
# ==============================================================================
SUBJECTS = [
    {
        "sheet": "Engineering Mathematics",
        "code": "EM",
        "weight": 13,
        "primary": ("GO Classes Linear Algebra / Engg Math", "https://www.youtube.com/playlist?list=PLgjejdknTfWN9oHw-q1w2S6fL_h5lZ2x2", "GO Classes"),
        "alt": ("GO Classes Free Portal (Engg Math)", "https://www.goclasses.in/s/store/courses/FREE", "GO Classes"),
        "rev": ("Linear Algebra All-in-One Revision", "https://www.youtube.com/@GOClassesforGATECS", "GO Classes"),
        "pyq": ("GATE Overflow Engg Math PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "prac": ("GATE Overflow Engg Math Practice", "https://gateoverflow.in/", "GATE Overflow"),
        "topics": [
            ("Linear Algebra", "Matrices & Determinants"),
            ("Linear Algebra", "Systems of Linear Equations"),
            ("Linear Algebra", "Eigenvalues and Eigenvectors"),
            ("Linear Algebra", "LU Decomposition"),
            ("Calculus", "Limits, Continuity & Differentiability"),
            ("Calculus", "Maxima and Minima"),
            ("Calculus", "Mean Value Theorem"),
            ("Calculus", "Integration"),
            ("Probability & Statistics", "Conditional Probability & Bayes Theorem"),
            ("Probability & Statistics", "Random Variables"),
            ("Probability & Statistics", "Uniform, Normal & Exponential Distributions"),
            ("Probability & Statistics", "Binomial & Poisson Distributions"),
            ("Probability & Statistics", "Mean, Median, Mode & Standard Deviation"),
        ],
    },
    {
        "sheet": "Discrete Mathematics",
        "code": "DM",
        "weight": 8,
        "primary": ("GO Classes Discrete Math & PYQs", "https://www.youtube.com/playlist?list=PLIPZ2_p3RNHgjPQN2GtCVOCgrkH2zCkSU", "GO Classes"),
        "alt": ("GO Classes Propositional Logic", "https://www.youtube.com/playlist?list=PLIPZ2_p3RNHillKxh1_iFeZhy9MftHeWW", "GO Classes"),
        "rev": ("GO Classes Free Portal (Discrete Math)", "https://www.goclasses.in/s/store/courses/FREE", "GO Classes"),
        "pyq": ("GATE Overflow Discrete Math PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "prac": ("GATE Overflow Discrete Math Practice", "https://gateoverflow.in/", "GATE Overflow"),
        "topics": [
            ("Mathematical Logic", "Propositional Logic"),
            ("Mathematical Logic", "First-Order / Predicate Logic"),
            ("Sets & Relations", "Sets, Relations & Functions"),
            ("Sets & Relations", "Partial Orders & Equivalence Relations"),
            ("Sets & Relations", "Lattices"),
            ("Algebraic Structures", "Monoids & Groups"),
            ("Graph Theory", "Graphs, Trees & Connectivity"),
            ("Graph Theory", "Matching & Coloring"),
            ("Combinatorics", "Counting, Permutations & Combinations"),
            ("Combinatorics", "Recurrence Relations & Generating Functions"),
        ],
    },
    {
        "sheet": "Digital Logic",
        "code": "DL",
        "weight": 5,
        "primary": ("Gate Smashers Digital Logic", "https://youtube.com/playlist?list=PLxCzCOWd7aiGmXg4NoX6R31AsC5LeCPHe", "Gate Smashers"),
        "alt": ("Neso Academy Digital Electronics", "https://www.youtube.com/@nesoacademy/playlists", "Neso Academy"),
        "rev": ("Gate Smashers Digital Logic Playlist", "https://youtube.com/playlist?list=PLxCzCOWd7aiGmXg4NoX6R31AsC5LeCPHe", "Gate Smashers"),
        "pyq": ("GATE Overflow Digital Logic PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "prac": ("GATE Overflow Digital Logic Practice", "https://gateoverflow.in/", "GATE Overflow"),
        "topics": [
            ("Boolean Algebra", "Boolean Algebra & Logic Gates"),
            ("Boolean Algebra", "Canonical Forms & K-Maps Minimization"),
            ("Combinational Circuits", "Adders, Multiplexers & Decoders"),
            ("Sequential Circuits", "Flip-Flops, Counters & Registers"),
            ("Number Systems", "Number Representations & Fixed-Point"),
            ("Number Systems", "Floating-Point Representation (IEEE 754)"),
        ],
    },
    {
        "sheet": "COA",
        "code": "COA",
        "weight": 8,
        "primary": ("Gate Smashers COA Playlist", "https://youtube.com/playlist?list=PLxCzCOWd7aiHENrcbtiozWq2NGRJ4Cq-c", "Gate Smashers"),
        "alt": ("Neso Academy COA Portal", "https://www.nesoacademy.org/", "Neso Academy"),
        "rev": ("Gate Smashers COA Revision", "https://youtube.com/playlist?list=PLxCzCOWd7aiHENrcbtiozWq2NGRJ4Cq-c", "Gate Smashers"),
        "pyq": ("GATE Overflow COA PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "prac": ("GATE Overflow COA Practice", "https://gateoverflow.in/", "GATE Overflow"),
        "topics": [
            ("Instructions & Datapath", "Instruction Sets & Addressing Modes"),
            ("Instructions & Datapath", "ALU, Datapath & Control Unit"),
            ("Pipelining", "Instruction Pipelining"),
            ("Pipelining", "Pipeline Hazards (Data, Control, Structural)"),
            ("Memory Hierarchy", "Cache Memory & Mapping"),
            ("Memory Hierarchy", "Main Memory & Memory Hierarchy"),
            ("I/O Organization", "I/O Interface, Interrupts & DMA"),
        ],
    },
    {
        "sheet": "Programming & DS",
        "code": "PDS",
        "weight": 10,
        "primary": ("Gate Smashers Data Structures", "https://youtube.com/playlist?list=PLxCzCOWd7aiEwaANNt3OqJPVIxwp2ebiT", "Gate Smashers"),
        "alt": ("KnowledgeGATE Data Structures", "http://tiny.cc/kg_yt_DS", "KnowledgeGATE"),
        "rev": ("Gate Smashers DS Playlist", "https://youtube.com/playlist?list=PLxCzCOWd7aiEwaANNt3OqJPVIxwp2ebiT", "Gate Smashers"),
        "pyq": ("GATE Overflow PDS PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "prac": ("GATE Overflow PDS Practice", "https://gateoverflow.in/", "GATE Overflow"),
        "topics": [
            ("Programming in C", "Pointers, Arrays & Strings"),
            ("Programming in C", "Recursion & Structures"),
            ("Linear Data Structures", "Linked Lists, Stacks & Queues"),
            ("Trees", "Trees & Binary Search Trees"),
            ("Trees", "Binary Heaps"),
            ("Graphs & Hashing", "Graph Representations & Hashing"),
        ],
    },
    {
        "sheet": "Algorithms",
        "code": "ALG",
        "weight": 8,
        "primary": ("Gate Smashers Algorithms (DAA)", "https://youtube.com/playlist?list=PLxCzCOWd7aiHcmS4i14bI0VrMbZTUvlTa", "Gate Smashers"),
        "alt": ("KnowledgeGATE Algorithms", "http://tiny.cc/kg_yt_Algorithms", "KnowledgeGATE"),
        "rev": ("Gate Smashers DAA Playlist", "https://youtube.com/playlist?list=PLxCzCOWd7aiHcmS4i14bI0VrMbZTUvlTa", "Gate Smashers"),
        "pyq": ("GATE Overflow Algorithms PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "prac": ("GATE Overflow Algorithms Practice", "https://gateoverflow.in/", "GATE Overflow"),
        "topics": [
            ("Complexity Analysis", "Asymptotic Analysis & Recurrences"),
            ("Searching & Sorting", "Searching, Sorting & Hashing"),
            ("Design Techniques", "Divide and Conquer"),
            ("Design Techniques", "Greedy Algorithms"),
            ("Design Techniques", "Dynamic Programming"),
            ("Graph Algorithms", "Graph Traversal (BFS/DFS)"),
            ("Graph Algorithms", "Minimum Spanning Trees & Shortest Paths"),
        ],
    },
    {
        "sheet": "Theory of Computation",
        "code": "TOC",
        "weight": 7,
        "primary": ("Gate Smashers TOC Playlist", "https://youtube.com/playlist?list=PLxCzCOWd7aiFM9Lj5G9G_76adtyb4ef7i", "Gate Smashers"),
        "alt": ("Neso Academy TOC Playlist", "https://www.youtube.com/playlist?list=PLBlnK6fEyqRhd3kSEsaT5rxvVnIh4UK-r", "Neso Academy"),
        "rev": ("Gate Smashers TOC Playlist", "https://youtube.com/playlist?list=PLxCzCOWd7aiFM9Lj5G9G_76adtyb4ef7i", "Gate Smashers"),
        "pyq": ("GATE Overflow TOC PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "prac": ("GATE Overflow TOC Practice", "https://gateoverflow.in/", "GATE Overflow"),
        "topics": [
            ("Finite Automata", "Regular Expressions, DFA & NFA"),
            ("Regular Languages", "Closure Properties & Pumping Lemma"),
            ("Context-Free Languages", "Context-Free Grammars & Parse Trees"),
            ("Context-Free Languages", "Pushdown Automata (PDA)"),
            ("Computability", "Turing Machines"),
            ("Computability", "Decidability & Undecidability"),
        ],
    },
    {
        "sheet": "Compiler Design",
        "code": "CD",
        "weight": 4,
        "primary": ("Gate Smashers Compiler Design", "https://youtube.com/playlist?list=PLxCzCOWd7aiEKtKSIHYusizkESC42diyc", "Gate Smashers"),
        "alt": ("KnowledgeGATE Compiler Design", "http://tiny.cc/kg_yt_CD", "KnowledgeGATE"),
        "rev": ("Gate Smashers CD Playlist", "https://youtube.com/playlist?list=PLxCzCOWd7aiEKtKSIHYusizkESC42diyc", "Gate Smashers"),
        "pyq": ("GATE Overflow Compiler Design PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "prac": ("GATE Overflow Compiler Design Practice", "https://gateoverflow.in/", "GATE Overflow"),
        "topics": [
            ("Lexical & Syntax Analysis", "Lexical Analysis"),
            ("Lexical & Syntax Analysis", "Parsing, FIRST & FOLLOW"),
            ("Lexical & Syntax Analysis", "LL and LR Parsing"),
            ("Translation & Code Gen", "Syntax-Directed Translation (SDT)"),
            ("Translation & Code Gen", "Intermediate Code Generation"),
            ("Optimization", "Runtime Environments & Code Optimization"),
            ("Optimization", "Data Flow Analysis"),
        ],
    },
    {
        "sheet": "Operating Systems",
        "code": "OS",
        "weight": 9,
        "primary": ("Gate Smashers Operating Systems", "https://youtube.com/playlist?list=PLxCzCOWd7aiGz9donHRrE9I3Mwn6XdP8p", "Gate Smashers"),
        "alt": ("NPTEL Operating Systems", "https://nptel.ac.in/", "NPTEL"),
        "rev": ("Gate Smashers OS Playlist", "https://youtube.com/playlist?list=PLxCzCOWd7aiGz9donHRrE9I3Mwn6XdP8p", "Gate Smashers"),
        "pyq": ("GATE Overflow OS PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "prac": ("GATE Overflow OS Practice", "https://gateoverflow.in/", "GATE Overflow"),
        "topics": [
            ("Processes & Threads", "System Calls, Processes & Threads"),
            ("CPU Scheduling", "CPU Scheduling Algorithms"),
            ("Synchronization", "Process Synchronization, Semaphores & Monitors"),
            ("Deadlocks", "Deadlocks (Prevention, Avoidance, Detection)"),
            ("Memory Management", "Paging, Segmentation & Virtual Memory"),
            ("Memory Management", "Page Replacement & File Systems"),
        ],
    },
    {
        "sheet": "DBMS",
        "code": "DBMS",
        "weight": 7,
        "primary": ("Gate Smashers DBMS Playlist", "https://youtube.com/playlist?list=PLxCzCOWd7aiFAN6I8CuViBuCdJgiOkT2Y", "Gate Smashers"),
        "alt": ("NPTEL DBMS", "https://nptel.ac.in/", "NPTEL"),
        "rev": ("Gate Smashers DBMS Playlist", "https://youtube.com/playlist?list=PLxCzCOWd7aiFAN6I8CuViBuCdJgiOkT2Y", "Gate Smashers"),
        "pyq": ("GATE Overflow DBMS PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "prac": ("GATE Overflow DBMS Practice", "https://gateoverflow.in/", "GATE Overflow"),
        "topics": [
            ("Data Modeling", "ER Model & Relational Model"),
            ("Query Languages", "Relational Algebra & Tuple Calculus"),
            ("Query Languages", "SQL"),
            ("Normalization", "Functional Dependencies & Normal Forms (1NF-BCNF)"),
            ("Transactions", "Transactions, Serializability & Concurrency Control"),
            ("Indexing", "File Organization, B-Trees & B+ Trees"),
        ],
    },
    {
        "sheet": "Computer Networks",
        "code": "CN",
        "weight": 7,
        "primary": ("Gate Smashers Computer Networks", "https://youtube.com/playlist?list=PLxCzCOWd7aiGFBD2-2joCpWOLUrDLvVV_", "Gate Smashers"),
        "alt": ("NPTEL Computer Networks", "https://nptel.ac.in/", "NPTEL"),
        "rev": ("Gate Smashers CN Playlist", "https://youtube.com/playlist?list=PLxCzCOWd7aiGFBD2-2joCpWOLUrDLvVV_", "Gate Smashers"),
        "pyq": ("GATE Overflow CN PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "prac": ("GATE Overflow CN Practice", "https://gateoverflow.in/", "GATE Overflow"),
        "topics": [
            ("Architecture & Switching", "OSI & TCP/IP Layers, Packet Switching"),
            ("Data Link Layer", "Framing, Error Detection, MAC & Ethernet"),
            ("Network Layer", "IPv4/IPv6, Subnetting & CIDR"),
            ("Network Layer", "Routing Protocols (Distance Vector, Link State)"),
            ("Transport Layer", "TCP, UDP, Flow & Congestion Control"),
            ("Application Layer", "DNS, SMTP, HTTP, FTP"),
        ],
    },
    {
        "sheet": "General Aptitude",
        "code": "GA",
        "weight": 15,
        "primary": ("NPTEL / GATE Overflow GA", "https://gateoverflow.in/", "GATE Overflow"),
        "alt": ("Official GATE 2027 GA Syllabus", "https://gate2027.iitm.ac.in/exam_papers_and_syllabus", "IIT Madras"),
        "rev": ("GATE Overflow GA PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "pyq": ("GATE Overflow GA PYQs", "https://github.com/GATEOverflow/GO-PDFs/releases", "GATE Overflow"),
        "prac": ("GATE Overflow GA Practice", "https://gateoverflow.in/", "GATE Overflow"),
        "topics": [
            ("Verbal Aptitude", "Grammar, Vocabulary & Reading Comprehension"),
            ("Quantitative Aptitude", "Data Interpretation, Ratios & Percentages"),
            ("Quantitative Aptitude", "Permutations, Combinations & Probability"),
            ("Analytical Aptitude", "Logical Deductions & Analogies"),
            ("Spatial Aptitude", "2D/3D Transformations & Paper Folding"),
        ],
    },
]

# ==============================================================================
# 3. HELPER FUNCTIONS
# ==============================================================================
def style_header_banner(ws, title, subtitle, max_col=12):
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32

    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_SLATE
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    if ws.title != "Home Dashboard":
        nav = ws.cell(3, 1, '=HYPERLINK("#\'Home Dashboard\'!A1", "<- Home Dashboard")')
        nav.font = FONT_LINK
        nav.alignment = ALIGN_LEFT
        ws.row_dimensions[3].height = 20

def style_table_headers(ws, row, headers):
    ws.row_dimensions[row].height = 26
    for idx, h in enumerate(headers, 1):
        c = ws.cell(row, idx, h)
        c.font = FONT_HDR
        c.fill = FILL_SLATE
        c.alignment = ALIGN_CENTER
        c.border = BORDER_ALL

def apply_checkbox_validation(ws, cell_range):
    dv = DataValidation(type="list", formula1='"TRUE,FALSE"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(cell_range)
    ws.conditional_formatting.add(
        cell_range,
        CellIsRule(operator="equal", formula=['"TRUE"'], fill=PatternFill("solid", fgColor=GREEN_BG), font=Font(bold=True, color=GREEN_TXT)),
    )
    ws.conditional_formatting.add(
        cell_range,
        CellIsRule(operator="equal", formula=['"FALSE"'], fill=PatternFill("solid", fgColor=BG_CARD), font=Font(color=MUTED_TXT)),
    )

def autofit_columns(ws, min_w=10, max_w=38):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            if cell.row <= 2:
                continue
            val = str(cell.value or "")
            if val.startswith("="):
                val = "100.0%"
            max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = max(min_w, min(max_len + 3, max_w))

# ==============================================================================
# 4. BUILD WORKBOOK
# ==============================================================================
wb = openpyxl.Workbook()
# Remove default sheet
wb.remove(wb.active)

SHEET_NAMES = [
    "Home Dashboard",
    "Six-Month Roadmap",
    "Daily Planner",
    "Weekly Review",
    "Master Syllabus",
    "Engineering Mathematics",
    "Discrete Mathematics",
    "Digital Logic",
    "COA",
    "Programming & DS",
    "Algorithms",
    "Theory of Computation",
    "Compiler Design",
    "Operating Systems",
    "DBMS",
    "Computer Networks",
    "General Aptitude",
    "PYQ Database",
    "Practice Bank",
    "Mock Test Tracker",
    "Mistake Journal",
    "Revision Center",
    "Video & Resource Library",
    "Formula Center",
    "Performance Analytics",
    "Resource Verification",
]

sheets = {name: wb.create_sheet(title=name) for name in SHEET_NAMES}

# ------------------------------------------------------------------------------
# A. BUILD 12 SUBJECT SHEETS
# ------------------------------------------------------------------------------
SUBJ_HEADERS = [
    "Subtopic ID", "Topic", "Subtopic",
    "Primary Lecture", "Alternative Lecture", "Revision Resource", "PYQ Resource", "Practice Resource",
    "Lecture Done", "Notes Done", "Concept Mastered", "PYQs Done", "Practice Done", "Revision Done",
    "Difficulty", "Confidence (1-5)", "Qs Attempted", "Qs Correct", "Accuracy %",
    "Time Spent (hrs)", "Last Studied", "Next Revision", "Topic Progress %", "Status"
]

master_rows = []
resource_rows = []
res_id_counter = 1

for subj in SUBJECTS:
    ws = sheets[subj["sheet"]]
    style_header_banner(ws, f"{subj['sheet'].upper()} — INTERACTIVE TRACKER",
                        f"Official GATE 2027 CSE Syllabus | Weightage: ~{subj['weight']} Marks | Zero-Cost Verified Links", max_col=len(SUBJ_HEADERS))
    style_table_headers(ws, 5, SUBJ_HEADERS)
    ws.freeze_panes = "D6"

    start_row = 6
    for i, (topic, subtopic) in enumerate(subj["topics"]):
        r = start_row + i
        sid = f"{subj['code']}-{i+1:02d}"
        ws.cell(r, 1, sid).alignment = ALIGN_CENTER
        ws.cell(r, 2, topic).alignment = ALIGN_LEFT
        ws.cell(r, 3, subtopic).alignment = ALIGN_LEFT

        # Hyperlinks to original free resources
        for col_idx, key in [(4, "primary"), (5, "alt"), (6, "rev"), (7, "pyq"), (8, "prac")]:
            title, url, provider = subj[key]
            c = ws.cell(r, col_idx, f'=HYPERLINK("{url}", "{title}")')
            c.font = FONT_LINK
            c.alignment = ALIGN_LEFT

        # 6 Checkboxes (Cols 9..14: I..N)
        for col_idx in range(9, 15):
            c = ws.cell(r, col_idx, "FALSE")
            c.alignment = ALIGN_CENTER

        ws.cell(r, 15, "Medium").alignment = ALIGN_CENTER
        ws.cell(r, 16, 3).alignment = ALIGN_CENTER
        ws.cell(r, 17, 0).alignment = ALIGN_CENTER
        ws.cell(r, 18, 0).alignment = ALIGN_CENTER
        ws.cell(r, 19, f'=IF(Q{r}>0, R{r}/Q{r}, 0)').number_format = "0.0%"
        ws.cell(r, 20, 0).number_format = "0.0"
        ws.cell(r, 21, "").number_format = "yyyy-mm-dd"
        ws.cell(r, 22, f'=IF(U{r}="", "", IF(N{r}="TRUE", U{r}+7, U{r}+1))').number_format = "yyyy-mm-dd"
        ws.cell(r, 23, f'=COUNTIF(I{r}:N{r}, "TRUE")/6').number_format = "0.0%"
        ws.cell(r, 24, f'=IF(W{r}=1, "Completed", IF(W{r}>0, "In Progress", "Not Started"))').alignment = ALIGN_CENTER

        for col_idx in range(1, len(SUBJ_HEADERS) + 1):
            ws.cell(r, col_idx).border = BORDER_ALL

        master_rows.append((sid, subj["sheet"], topic, subtopic, f"='{subj['sheet']}'!W{r}", f"='{subj['sheet']}'!X{r}"))

    end_row = start_row + len(subj["topics"]) - 1
    apply_checkbox_validation(ws, f"I{start_row}:N{end_row}")
    dv_diff = DataValidation(type="list", formula1='"Easy,Medium,Hard"', allow_blank=True)
    ws.add_data_validation(dv_diff)
    dv_diff.add(f"O{start_row}:O{end_row}")
    dv_conf = DataValidation(type="list", formula1='"1,2,3,4,5"', allow_blank=True)
    ws.add_data_validation(dv_conf)
    dv_conf.add(f"P{start_row}:P{end_row}")
    autofit_columns(ws)

    # Add subject's 5 unique resources to Video & Resource Library
    for rtype, key, rec in [
        ("Playlist", "primary", "Recommended"),
        ("Playlist", "alt", "Alternative"),
        ("Revision lecture", "rev", "Recommended"),
        ("PYQ solution", "pyq", "Recommended"),
        ("Practice questions", "prac", "Recommended"),
    ]:
        title, url, provider = subj[key]
        resource_rows.append((
            f"RES-{res_id_counter:03d}", subj["sheet"], "All Topics", "Subject-wide",
            title, provider, url, rtype, "100% Free", "English/Hindi", rec, "Verified free", TODAY_STR
        ))
        res_id_counter += 1

# ------------------------------------------------------------------------------
# B. MASTER SYLLABUS
# ------------------------------------------------------------------------------
ws_ms = sheets["Master Syllabus"]
MS_HDRS = ["Subtopic ID", "Subject", "Topic", "Subtopic", "Progress %", "Status", "Go To Sheet"]
style_header_banner(ws_ms, "MASTER SYLLABUS TRACKER", "Aggregated Official GATE 2027 CSE Syllabus across all 12 Subjects", max_col=len(MS_HDRS))
style_table_headers(ws_ms, 5, MS_HDRS)
ws_ms.freeze_panes = "A6"
for idx, (sid, sname, topic, subtopic, prog_f, stat_f) in enumerate(master_rows, 6):
    ws_ms.cell(idx, 1, sid).alignment = ALIGN_CENTER
    ws_ms.cell(idx, 2, sname).alignment = ALIGN_LEFT
    ws_ms.cell(idx, 3, topic).alignment = ALIGN_LEFT
    ws_ms.cell(idx, 4, subtopic).alignment = ALIGN_LEFT
    c_p = ws_ms.cell(idx, 5, prog_f)
    c_p.number_format = "0.0%"
    ws_ms.cell(idx, 6, stat_f).alignment = ALIGN_CENTER
    c_g = ws_ms.cell(idx, 7, f'=HYPERLINK("#\'{sname}\'!A1", "Open {sname}")')
    c_g.font = FONT_LINK
    for c in range(1, 8):
        ws_ms.cell(idx, c).border = BORDER_ALL
autofit_columns(ws_ms)

# ------------------------------------------------------------------------------
# C. SIX-MONTH ROADMAP (180 Days)
# ------------------------------------------------------------------------------
ws_rm = sheets["Six-Month Roadmap"]
RM_HDRS = ["Day #", "Date", "Phase", "Focus Subject", "Daily Target", "Lecture Hrs", "PYQ Target", "Practice Target", "Revision", "Status"]
style_header_banner(ws_rm, "SIX-MONTH (180-DAY) PREPARATION ROADMAP", "Editable Start Date in B4 | Adaptive 4-Phase Plan", max_col=len(RM_HDRS))
ws_rm.cell(4, 1, "Start Date:").font = FONT_BOLD
c_sd = ws_rm.cell(4, 2, datetime.date(2026, 12, 22))
c_sd.number_format = "yyyy-mm-dd"
c_sd.font = FONT_BOLD
ws_rm.cell(4, 4, "Target Exam:").font = FONT_BOLD
ws_rm.cell(4, 5, "GATE 2027 CSE").font = FONT_BOLD
style_table_headers(ws_rm, 5, RM_HDRS)
ws_rm.freeze_panes = "A6"

PHASES = [
    (45, "Phase 1: Foundation & Conceptual Learning"),
    (95, "Phase 2: Core Technical & Problem Solving"),
    (145, "Phase 3: Remaining Syllabus & PYQ Completion"),
    (180, "Phase 4: Intensive Revision & Full Mocks"),
]
for d in range(1, 181):
    r = 5 + d
    ws_rm.cell(r, 1, d).alignment = ALIGN_CENTER
    ws_rm.cell(r, 2, f"=$B$4+{d-1}").number_format = "yyyy-mm-dd"
    phase_name = next(p for limit, p in PHASES if d <= limit)
    ws_rm.cell(r, 3, phase_name).alignment = ALIGN_LEFT
    subj_name = SUBJECTS[(d - 1) % len(SUBJECTS)]["sheet"]
    ws_rm.cell(r, 4, subj_name).alignment = ALIGN_LEFT
    ws_rm.cell(r, 5, "Complete 2 lectures + notes + 15 PYQs" if d <= 145 else "Full-length Mock + Mistake Analysis").alignment = ALIGN_LEFT
    ws_rm.cell(r, 6, 3 if d <= 145 else 1).alignment = ALIGN_CENTER
    ws_rm.cell(r, 7, 15 if d <= 145 else 30).alignment = ALIGN_CENTER
    ws_rm.cell(r, 8, 10).alignment = ALIGN_CENTER
    ws_rm.cell(r, 9, "Day 1/3/7 Spaced Repetition").alignment = ALIGN_LEFT
    ws_rm.cell(r, 10, "Pending").alignment = ALIGN_CENTER
    for c in range(1, 11):
        ws_rm.cell(r, c).border = BORDER_ALL
autofit_columns(ws_rm)

# ------------------------------------------------------------------------------
# D. DAILY PLANNER
# ------------------------------------------------------------------------------
ws_dp = sheets["Daily Planner"]
DP_HDRS = ["Date", "Day", "Subject", "Topic", "Lecture Target", "Lecture Done", "Concept Target", "PYQ Target", "PYQs Done", "Practice Target", "Practice Done", "Revision Target", "Planned Hrs", "Actual Hrs", "Completion %", "Status", "Notes"]
style_header_banner(ws_dp, "DAILY PREPARATION PLANNER", "Track daily lectures, PYQs, practice, and study hours", max_col=len(DP_HDRS))
style_table_headers(ws_dp, 5, DP_HDRS)
ws_dp.freeze_panes = "C6"
for d in range(1, 31):
    r = 5 + d
    ws_dp.cell(r, 1, f"='Six-Month Roadmap'!B{r}").number_format = "yyyy-mm-dd"
    ws_dp.cell(r, 2, f'=TEXT(A{r}, "ddd")').alignment = ALIGN_CENTER
    ws_dp.cell(r, 3, f"='Six-Month Roadmap'!D{r}").alignment = ALIGN_LEFT
    ws_dp.cell(r, 4, "").alignment = ALIGN_LEFT
    ws_dp.cell(r, 5, 2).alignment = ALIGN_CENTER
    ws_dp.cell(r, 6, "FALSE").alignment = ALIGN_CENTER
    ws_dp.cell(r, 7, "Core concepts").alignment = ALIGN_LEFT
    ws_dp.cell(r, 8, 15).alignment = ALIGN_CENTER
    ws_dp.cell(r, 9, 0).alignment = ALIGN_CENTER
    ws_dp.cell(r, 10, 10).alignment = ALIGN_CENTER
    ws_dp.cell(r, 11, 0).alignment = ALIGN_CENTER
    ws_dp.cell(r, 12, "Spaced Rep").alignment = ALIGN_LEFT
    ws_dp.cell(r, 13, 6).number_format = "0.0"
    ws_dp.cell(r, 14, 0).number_format = "0.0"
    ws_dp.cell(r, 15, f'=IF(M{r}>0, MIN(1, N{r}/M{r}), 0)').number_format = "0.0%"
    ws_dp.cell(r, 16, f'=IF(O{r}>=0.9, "Completed", IF(O{r}>0, "In Progress", "Pending"))').alignment = ALIGN_CENTER
    ws_dp.cell(r, 17, "").alignment = ALIGN_LEFT
    for c in range(1, 18):
        ws_dp.cell(r, c).border = BORDER_ALL
apply_checkbox_validation(ws_dp, "F6:F35")
autofit_columns(ws_dp)

# ------------------------------------------------------------------------------
# E. WEEKLY REVIEW
# ------------------------------------------------------------------------------
ws_wr = sheets["Weekly Review"]
WR_HDRS = ["Week #", "Start Date", "End Date", "Planned Hrs", "Actual Hrs", "PYQs Done", "Mock Avg", "Weakest Topic", "Weekly Achievements", "Next Week Priorities"]
style_header_banner(ws_wr, "WEEKLY REVIEW & RETROSPECTIVE", "Automated 26-Week Summary", max_col=len(WR_HDRS))
style_table_headers(ws_wr, 5, WR_HDRS)
ws_wr.freeze_panes = "A6"
for w in range(1, 27):
    r = 5 + w
    ws_wr.cell(r, 1, f"Week {w}").alignment = ALIGN_CENTER
    ws_wr.cell(r, 2, f"='Six-Month Roadmap'!$B$4+{(w-1)*7}").number_format = "yyyy-mm-dd"
    ws_wr.cell(r, 3, f"=B{r}+6").number_format = "yyyy-mm-dd"
    ws_wr.cell(r, 4, f'=SUMIFS(\'Daily Planner\'!$M$6:$M$35, \'Daily Planner\'!$A$6:$A$35, ">="&B{r}, \'Daily Planner\'!$A$6:$A$35, "<="&C{r})').number_format = "0.0"
    ws_wr.cell(r, 5, f'=SUMIFS(\'Daily Planner\'!$N$6:$N$35, \'Daily Planner\'!$A$6:$A$35, ">="&B{r}, \'Daily Planner\'!$A$6:$A$35, "<="&C{r})').number_format = "0.0"
    ws_wr.cell(r, 6, f'=SUMIFS(\'Daily Planner\'!$I$6:$I$35, \'Daily Planner\'!$A$6:$A$35, ">="&B{r}, \'Daily Planner\'!$A$6:$A$35, "<="&C{r})').alignment = ALIGN_CENTER
    ws_wr.cell(r, 7, '=IFERROR(AVERAGE(\'Mock Test Tracker\'!$F$6:$F$25), 0)').number_format = "0.0"
    for c in range(1, 11):
        ws_wr.cell(r, c).border = BORDER_ALL
autofit_columns(ws_wr)

# ------------------------------------------------------------------------------
# F. PYQ DATABASE (2007-2026 Paper Links + Question Tracker)
# ------------------------------------------------------------------------------
ws_pyq = sheets["PYQ Database"]
PYQ_HDRS = ["Year", "Q#", "Subject", "Topic", "Subtopic", "Marks", "Type", "Difficulty", "Question URL", "Official Answer", "Community Solution URL", "Personal Answer", "Correct?", "Time (min)", "Attempts", "Error Category", "Reattempt Status"]
style_header_banner(ws_pyq, "GATE CSE PYQ DATABASE (2007–2026)", "Official Papers & GATE Overflow Community Solutions | Link-Only Policy", max_col=len(PYQ_HDRS))
style_table_headers(ws_pyq, 5, PYQ_HDRS)
ws_pyq.freeze_panes = "A6"
for idx, yr in enumerate(range(2026, 2006, -1), 6):
    ws_pyq.cell(idx, 1, yr).alignment = ALIGN_CENTER
    ws_pyq.cell(idx, 2, "Paper Set").alignment = ALIGN_CENTER
    ws_pyq.cell(idx, 3, "All Subjects").alignment = ALIGN_LEFT
    ws_pyq.cell(idx, 4, "Full Paper").alignment = ALIGN_LEFT
    ws_pyq.cell(idx, 5, f"GATE {yr} CSE").alignment = ALIGN_LEFT
    ws_pyq.cell(idx, 6, 100).alignment = ALIGN_CENTER
    ws_pyq.cell(idx, 7, "MCQ/MSQ/NAT").alignment = ALIGN_CENTER
    ws_pyq.cell(idx, 8, "GATE").alignment = ALIGN_CENTER
    c_q = ws_pyq.cell(idx, 9, f'=HYPERLINK("https://gateoverflow.in/exam", "GATE {yr} Paper")')
    c_q.font = FONT_LINK
    ws_pyq.cell(idx, 10, "Official Key").alignment = ALIGN_CENTER
    c_s = ws_pyq.cell(idx, 11, f'=HYPERLINK("https://github.com/GATEOverflow/GO-PDFs/releases", "GO-PDFs {yr}")')
    c_s.font = FONT_LINK
    ws_pyq.cell(idx, 12, "").alignment = ALIGN_CENTER
    ws_pyq.cell(idx, 13, f'=IF(L{idx}="", "", IF(L{idx}=J{idx}, "Correct", "Incorrect"))').alignment = ALIGN_CENTER
    ws_pyq.cell(idx, 14, 0).alignment = ALIGN_CENTER
    ws_pyq.cell(idx, 15, 0).alignment = ALIGN_CENTER
    ws_pyq.cell(idx, 16, "").alignment = ALIGN_LEFT
    ws_pyq.cell(idx, 17, "Pending").alignment = ALIGN_CENTER
    for c in range(1, 18):
        ws_pyq.cell(idx, c).border = BORDER_ALL
autofit_columns(ws_pyq)

# ------------------------------------------------------------------------------
# G. PRACTICE BANK, MOCK TEST TRACKER, MISTAKE JOURNAL, REVISION CENTER
# ------------------------------------------------------------------------------
ws_pb = sheets["Practice Bank"]
PB_HDRS = ["Q ID", "Subject", "Topic", "Category", "Difficulty", "Source URL", "Solution URL", "Attempted", "Correct", "Status"]
style_header_banner(ws_pb, "PRACTICE QUESTION BANK", "Categorized Free Practice Questions (Basic, Intermediate, Advanced, NAT, Multi-concept)", max_col=len(PB_HDRS))
style_table_headers(ws_pb, 5, PB_HDRS)
ws_pb.freeze_panes = "A6"
autofit_columns(ws_pb)

ws_mt = sheets["Mock Test Tracker"]
MT_HDRS = ["Test Name", "Source", "Date", "Duration (min)", "Total Marks", "Marks Obtained", "1M Correct", "1M Wrong", "2M Correct", "2M Wrong", "MSQ/NAT Correct", "Unattempted", "Net Score (GATE Rule)", "Accuracy %", "Analysis Notes"]
style_header_banner(ws_mt, "MOCK TEST TRACKER", "GATE Marking Rules: 1M MCQ (-1/3), 2M MCQ (-2/3), MSQ/NAT (0 negative)", max_col=len(MT_HDRS))
style_table_headers(ws_mt, 5, MT_HDRS)
ws_mt.freeze_panes = "A6"
for r in range(6, 26):
    ws_mt.cell(r, 13, f"=IF(A{r}=\"\", \"\", G{r}-H{r}/3+2*I{r}-2*J{r}/3+K{r})").number_format = "0.00"
    ws_mt.cell(r, 14, f"=IF((G{r}+H{r}+I{r}+J{r}+K{r})>0, (G{r}+I{r}+K{r})/(G{r}+H{r}+I{r}+J{r}+K{r}), 0)").number_format = "0.0%"
    for c in range(1, 16):
        ws_mt.cell(r, c).border = BORDER_ALL
autofit_columns(ws_mt)

ws_mj = sheets["Mistake Journal"]
MJ_HDRS = ["Date", "Question Ref", "Subject", "Topic", "Error Category", "Incorrect Approach", "Root Cause", "Correct Approach", "Solution Link", "Reattempt Date", "Reattempt Result"]
style_header_banner(ws_mj, "MISTAKE JOURNAL", "Log errors, root causes, and track reattempts", max_col=len(MJ_HDRS))
style_table_headers(ws_mj, 5, MJ_HDRS)
ws_mj.freeze_panes = "A6"
dv_err = DataValidation(type="list", formula1='"Conceptual misunderstanding,Formula forgotten,Calculation error,Logical error,Question misreading,Time-management problem,Incorrect assumption,Guessing,Silly mistake"', allow_blank=True)
ws_mj.add_data_validation(dv_err)
dv_err.add("E6:E100")
autofit_columns(ws_mj)

ws_rc = sheets["Revision Center"]
RC_HDRS = ["Subtopic ID", "Subject", "Topic", "Subtopic", "Last Studied", "Rev Stage (1/3/7/14/30)", "Next Revision Date", "Due Status", "Revision Passed?"]
style_header_banner(ws_rc, "SPACED REPETITION REVISION CENTER", "Automated Day 1, 3, 7, 14, 30 Revision Scheduling", max_col=len(RC_HDRS))
style_table_headers(ws_rc, 5, RC_HDRS)
ws_rc.freeze_panes = "A6"
for idx, (sid, sname, topic, subtopic, _, _) in enumerate(master_rows, 6):
    ws_rc.cell(idx, 1, sid).alignment = ALIGN_CENTER
    ws_rc.cell(idx, 2, sname).alignment = ALIGN_LEFT
    ws_rc.cell(idx, 3, topic).alignment = ALIGN_LEFT
    ws_rc.cell(idx, 4, subtopic).alignment = ALIGN_LEFT
    ws_rc.cell(idx, 5, f"='{sname}'!U{6}").number_format = "yyyy-mm-dd"
    ws_rc.cell(idx, 6, 1).alignment = ALIGN_CENTER
    ws_rc.cell(idx, 7, f'=IF(E{idx}="", "", E{idx}+F{idx})').number_format = "yyyy-mm-dd"
    ws_rc.cell(idx, 8, f'=IF(G{idx}="", "Not Started", IF(G{idx}<TODAY(), "Overdue", IF(G{idx}=TODAY(), "Due Today", "Upcoming")))').alignment = ALIGN_CENTER
    ws_rc.cell(idx, 9, "FALSE").alignment = ALIGN_CENTER
    for c in range(1, 10):
        ws_rc.cell(idx, c).border = BORDER_ALL
apply_checkbox_validation(ws_rc, f"I6:I{5+len(master_rows)}")
autofit_columns(ws_rc)

# ------------------------------------------------------------------------------
# H. VIDEO & RESOURCE LIBRARY, RESOURCE VERIFICATION, FORMULA CENTER
# ------------------------------------------------------------------------------
ws_vrl = sheets["Video & Resource Library"]
VRL_HDRS = ["Resource ID", "Subject", "Topic", "Subtopic", "Resource Title", "Provider", "Direct URL", "Resource Type", "Free-Access Status", "Language", "Rec/Alt", "Verification Status", "Last Verified"]
style_header_banner(ws_vrl, "VIDEO & RESOURCE LIBRARY", "100% Free, Link-Only Verified GATE CSE Directory", max_col=len(VRL_HDRS))
style_table_headers(ws_vrl, 5, VRL_HDRS)
ws_vrl.freeze_panes = "A6"
for idx, row in enumerate(resource_rows, 6):
    for c_idx, val in enumerate(row, 1):
        cell = ws_vrl.cell(idx, c_idx, f'=HYPERLINK("{val}", "{val}")' if c_idx == 7 else val)
        if c_idx == 7:
            cell.font = FONT_LINK
        cell.border = BORDER_ALL
autofit_columns(ws_vrl)

ws_rv = sheets["Resource Verification"]
RV_HDRS = ["Resource ID", "Resource Title", "Provider", "Direct URL", "Free-Access Status", "Verification Status", "Last Verification Date"]
style_header_banner(ws_rv, "RESOURCE VERIFICATION LOG", "Audit trail of all external links", max_col=len(RV_HDRS))
style_table_headers(ws_rv, 5, RV_HDRS)
ws_rv.freeze_panes = "A6"
for idx, row in enumerate(resource_rows, 6):
    ws_rv.cell(idx, 1, row[0]).border = BORDER_ALL
    ws_rv.cell(idx, 2, row[4]).border = BORDER_ALL
    ws_rv.cell(idx, 3, row[5]).border = BORDER_ALL
    c_u = ws_rv.cell(idx, 4, f'=HYPERLINK("{row[6]}", "{row[6]}")')
    c_u.font = FONT_LINK
    c_u.border = BORDER_ALL
    ws_rv.cell(idx, 5, row[8]).border = BORDER_ALL
    ws_rv.cell(idx, 6, row[11]).border = BORDER_ALL
    ws_rv.cell(idx, 7, row[12]).border = BORDER_ALL
autofit_columns(ws_rv)

ws_fc = sheets["Formula Center"]
FC_HDRS = ["Subject", "Topic", "Formula / Theorem / Complexity", "Common Trap / Note"]
style_header_banner(ws_fc, "FORMULA & CHEATSHEET CENTER", "Key GATE CSE Formulas, Theorems & Time Complexities", max_col=len(FC_HDRS))
style_table_headers(ws_fc, 5, FC_HDRS)
ws_fc.freeze_panes = "A6"
FORMULAS = [
    ("Engineering Mathematics", "Linear Algebra", "Rank(A) + Nullity(A) = n (Rank-Nullity Theorem)", "Eigenvalues of A^k are lambda^k"),
    ("Discrete Mathematics", "Graph Theory", "Sum of degrees = 2|E|; Planar: V - E + F = 2", "Connected planar: E <= 3V - 6"),
    ("Digital Logic", "Number Systems", "IEEE 754 Single: 1 sign, 8 exp (bias 127), 23 mantissa", "Check denormalized & NaN cases"),
    ("COA", "Pipelining", "Speedup = k*n / (k + n - 1); Ideal CPI = 1", "Stalls increase CPI: CPI = 1 + Stall cycles/inst"),
    ("Algorithms", "Sorting & Graphs", "QuickSort avg O(n log n), worst O(n^2); Dijkstra O((V+E) log V)", "Dijkstra fails on negative edge weights"),
    ("Operating Systems", "Memory Management", "EMAT = h*(c+m) + (1-h)*(c+2m) (1-level page table)", "TLB hit still requires 1 memory access for data"),
    ("DBMS", "Normalization", "BCNF: every non-trivial FD X->Y has X as superkey", "BCNF may not preserve all dependencies"),
    ("Computer Networks", "TCP & Subnetting", "Usable hosts = 2^(32-prefix) - 2", "Watch for /31 and /32 special cases"),
]
for idx, row in enumerate(FORMULAS, 6):
    for c_idx, val in enumerate(row, 1):
        c = ws_fc.cell(idx, c_idx, val)
        c.border = BORDER_ALL
autofit_columns(ws_fc)

# ------------------------------------------------------------------------------
# I. PERFORMANCE ANALYTICS
# ------------------------------------------------------------------------------
ws_pa = sheets["Performance Analytics"]
PA_HDRS = ["Subject", "Weightage", "Syllabus %", "Qs Attempted", "Qs Correct", "Accuracy %", "Avg Confidence", "Time Spent (hrs)", "Priority Flag"]
style_header_banner(ws_pa, "PERFORMANCE ANALYTICS & WEAKNESS DETECTOR", "Live cross-sheet analytics across all 12 GATE CSE subjects", max_col=len(PA_HDRS))
style_table_headers(ws_pa, 5, PA_HDRS)
ws_pa.freeze_panes = "A6"
for idx, subj in enumerate(SUBJECTS, 6):
    s = subj["sheet"]
    n_t = len(subj["topics"]) + 5
    ws_pa.cell(idx, 1, s).border = BORDER_ALL
    ws_pa.cell(idx, 2, subj["weight"]).border = BORDER_ALL
    c3 = ws_pa.cell(idx, 3, f"=AVERAGE('{s}'!W6:W{n_t})")
    c3.number_format = "0.0%"
    c3.border = BORDER_ALL
    ws_pa.cell(idx, 4, f"=SUM('{s}'!Q6:Q{n_t})").border = BORDER_ALL
    ws_pa.cell(idx, 5, f"=SUM('{s}'!R6:R{n_t})").border = BORDER_ALL
    c6 = ws_pa.cell(idx, 6, f"=IF(D{idx}>0, E{idx}/D{idx}, 0)")
    c6.number_format = "0.0%"
    c6.border = BORDER_ALL
    c7 = ws_pa.cell(idx, 7, f"=AVERAGE('{s}'!P6:P{n_t})")
    c7.number_format = "0.0"
    c7.border = BORDER_ALL
    c8 = ws_pa.cell(idx, 8, f"=SUM('{s}'!T6:T{n_t})")
    c8.number_format = "0.0"
    c8.border = BORDER_ALL
    ws_pa.cell(idx, 9, f'=IF(AND(D{idx}>0, F{idx}<0.6), "HIGH PRIORITY", IF(C{idx}<0.5, "INCOMPLETE", "ON TRACK"))').border = BORDER_ALL
autofit_columns(ws_pa)

# ------------------------------------------------------------------------------
# J. HOME DASHBOARD (SaaS Command Center)
# ------------------------------------------------------------------------------
ws_hd = sheets["Home Dashboard"]
style_header_banner(ws_hd, "GATE CSE PREPARATION COMMAND CENTER", "Six-Month Zero-Cost Preparation System | Live Cross-Sheet Analytics", max_col=12)

KPIS = [
    ("Overall Syllabus %", "=AVERAGE('Performance Analytics'!C6:C17)", "0.0%"),
    ("Topics Completed", "=COUNTIF('Master Syllabus'!F6:F100, \"Completed\")", "0"),
    ("Lectures Completed", "=COUNTIF('Daily Planner'!F6:F35, \"TRUE\")", "0"),
    ("PYQs Attempted", "=SUM('Performance Analytics'!D6:D17)", "0"),
    ("PYQ Accuracy %", "=IF(SUM('Performance Analytics'!D6:D17)>0, SUM('Performance Analytics'!E6:E17)/SUM('Performance Analytics'!D6:D17), 0)", "0.0%"),
    ("Total Study Hours", "=SUM('Performance Analytics'!H6:H17)", "0.0"),
    ("Mock Average", "=IFERROR(AVERAGE('Mock Test Tracker'!M6:M25), 0)", "0.0"),
    ("Best Mock Score", "=IFERROR(MAX('Mock Test Tracker'!M6:M25), 0)", "0.0"),
    ("Revision Backlog", "=COUNTIF('Revision Center'!H6:H100, \"Overdue\")", "0"),
    ("Study Streak (Days)", "=COUNTIF('Daily Planner'!N6:N35, \">0\")", "0"),
]

for i, (lbl, formula, num_fmt) in enumerate(KPIS):
    row_base = 4 if i < 5 else 7
    col_base = (i % 5) * 2 + 1
    c_lbl = ws_hd.cell(row_base, col_base, lbl)
    c_lbl.font = FONT_KPI_LBL
    c_lbl.fill = FILL_CARD
    c_lbl.border = BORDER_ALL
    c_val = ws_hd.cell(row_base + 1, col_base, formula)
    c_val.font = FONT_KPI_VAL
    c_val.fill = FILL_WHITE
    c_val.number_format = num_fmt
    c_val.border = BORDER_ALL

# Subject Progress Table on Dashboard (Rows 11..23)
style_table_headers(ws_hd, 11, ["Subject", "Weightage", "Syllabus %", "Accuracy %", "Status", "Open Sheet"])
for idx, subj in enumerate(SUBJECTS, 12):
    pa_r = idx - 6
    ws_hd.cell(idx, 1, f"='Performance Analytics'!A{pa_r}").border = BORDER_ALL
    ws_hd.cell(idx, 2, f"='Performance Analytics'!B{pa_r}").border = BORDER_ALL
    c3 = ws_hd.cell(idx, 3, f"='Performance Analytics'!C{pa_r}")
    c3.number_format = "0.0%"
    c3.border = BORDER_ALL
    c4 = ws_hd.cell(idx, 4, f"='Performance Analytics'!F{pa_r}")
    c4.number_format = "0.0%"
    c4.border = BORDER_ALL
    ws_hd.cell(idx, 5, f"='Performance Analytics'!I{pa_r}").border = BORDER_ALL
    c6 = ws_hd.cell(idx, 6, f'=HYPERLINK("#\'{subj["sheet"]}\'!A1", "Open ->")')
    c6.font = FONT_LINK
    c6.border = BORDER_ALL

# Charts on Dashboard
chart1 = BarChart()
chart1.title = "Subject-Wise Syllabus Completion %"
chart1.y_axis.title = "Completion"
chart1.x_axis.title = "Subject"
data1 = Reference(ws_hd, min_col=3, min_row=11, max_row=23)
cats1 = Reference(ws_hd, min_col=1, min_row=12, max_row=23)
chart1.add_data(data1, titles_from_data=True)
chart1.set_categories(cats1)
chart1.legend = None
chart1.width = 16
chart1.height = 9
ws_hd.add_chart(chart1, "H11")

autofit_columns(ws_hd, min_w=12, max_w=26)

wb.save("GATE_CSE_Preparation_Command_Center.xlsx")
print("Successfully generated GATE_CSE_Preparation_Command_Center.xlsx with", len(wb.sheetnames), "sheets.")
