import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

def create_final_tracker():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # Remove default active sheet
    
    # EXACT CHAPTERS MAPPED FROM YOUR AY 2026-2027 SYLLABUS DOCUMENT
    subjects_data = {
        "Physics": [
            "Ch 1: Electric Charges and Fields",
            "Ch 2: Electrostatic Potential and Capacitance",
            "Ch 3: Current Electricity",
            "Ch 4: Moving Charges and Magnetism",
            "Ch 5: Magnetism and Matter",
            "Ch 6: Electromagnetic Induction",
            "Ch 7: Alternating Current",
            "Ch 8: Electromagnetic Waves",
            "Ch 9: Ray Optics and Optical Instruments",
            "Ch 10: Wave Optics",
            "Ch 11: Dual Nature of Radiation and Matter",
            "Ch 12: Atoms",
            "Ch 13: Nuclei",
            "Ch 14: Semiconductor Electronics: Materials, Devices & Simple Circuits"
        ],
        "Chemistry": [
            "Ch 1: Solutions",
            "Ch 2: Electrochemistry",
            "Ch 3: Chemical Kinetics",
            "Ch 4: The d- and f-Block Elements",
            "Ch 5: Coordination Compounds",
            "Ch 6: Haloalkanes and Haloarenes",
            "Ch 7: Alcohols, Phenols and Ethers",
            "Ch 8: Aldehydes, Ketones and Carboxylic Acids",
            "Ch 9: Amines",
            "Ch 10: Biomolecules"
        ],
        "Mathematics": [
            "Ch 1: Relations and Functions",
            "Ch 2: Inverse Trigonometric Functions",
            "Ch 3: Matrices",
            "Ch 4: Determinants",
            "Ch 5: Continuity and Differentiability",
            "Ch 6: Application of Derivatives",
            "Ch 7: Integrals",
            "Ch 8: Application of Integrals",
            "Ch 9: Differential Equations",
            "Ch 10: Vector Algebra",
            "Ch 11: Three Dimensional Geometry",
            "Ch 12: Linear Programming",
            "Ch 13: Probability"
        ],
        "Computer Science": [
            "Ch 1: Review of Python Basics & Functions",
            "Ch 2: Text File Handling",
            "Ch 3: Binary File Handling",
            "Ch 4: CSV File Handling",
            "Ch 5: Data Structures (Stacks)",
            "Ch 6: Computer Networks - Evolution & Types",
            "Ch 7: Computer Networks - Protocols & Topologies",
            "Ch 8: Database Concepts",
            "Ch 9: Structured Query Language (SQL)",
            "Ch 10: Interface of Python with SQL"
        ],
        "English": [
            "Ch 1: The Last Lesson (Flamingo Prose - Term 1)",
            "Ch 2: Lost Spring (Flamingo Prose - Term 1)",
            "Ch 3: Deep Water (Flamingo Prose - Term 1)",
            "Ch 4: The Rattrap (Flamingo Prose - Term 1)",
            "Ch 5: Indigo (Flamingo Prose - Term 2)",
            "Ch 6: Poets and Pancakes (Flamingo Prose - Term 2)",
            "Ch 7: The Interview (Flamingo Prose - Term 2)",
            "Ch 8: Going Places (Flamingo Prose - Term 2)",
            "Ch 9: My Mother at Sixty-six (Flamingo Poem - Term 1)",
            "Ch 10: Keeping Quiet (Flamingo Poem - Term 1)",
            "Ch 11: A Thing of Beauty (Flamingo Poem - Added to Term 1)",
            "Ch 12: A Roadside Stand (Flamingo Poem - Term 2)",
            "Ch 13: Aunt Jennifer's Tigers (Flamingo Poem - Term 2)",
            "Ch 14: The Third Level (Vistas - Term 1)",
            "Ch 15: The Tiger King (Vistas - Added to Term 1)",
            "Ch 16: Journey to the End of the Earth (Vistas - Added to Term 1)",
            "Ch 17: The Enemy (Vistas - Added to Term 2)",
            "Ch 18: On the Face of It (Vistas - Term 2)",
            "Ch 19: Memories of Childhood (Vistas - Term 2)"
        ]
    }
    
    headers = [
        "Chapter No. & Name", "School Syllabus", "My Syllabus", "JEE Syllabus",
        "Detailed Notes", "Short Notes", "NCERT Questions", "CBSE Question Bank / PYQs",
        "JEE Questions / PYQs", "Study Level"
    ]
    
    # Professional Aesthetic Styles
    title_font = Font(name="Segoe UI", size=15, bold=True, color="FFFFFF")
    header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    data_font = Font(name="Segoe UI", size=10)
    na_font = Font(name="Segoe UI", size=10, italic=True, color="7F8C8D")
    
    title_fill = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
    header_fill = PatternFill(start_color="34495E", end_color="34495E", fill_type="solid")
    na_fill = PatternFill(start_color="EAEDED", end_color="EAEDED", fill_type="solid")
    
    grid_border = Border(
        left=Side(style='thin', color='BDC3C7'),
        right=Side(style='thin', color='BDC3C7'),
        top=Side(style='thin', color='BDC3C7'),
        bottom=Side(style='thin', color='BDC3C7')
    )
    
    # 1. Generate Matrix Guide Tab First
    ws_guide = wb.create_sheet(title="Study Level Guide")
    ws_guide.views.sheetView[0].showGridLines = True
    ws_guide.merge_cells("A1:B1")
    ws_guide["A1"] = "STUDY LEVEL MATRIX (1-5 SCALE)"
    ws_guide["A1"].font = title_font
    ws_guide["A1"].fill = title_fill
    ws_guide["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_guide.row_dimensions[1].height = 40
    
    guide_cols = ["Level", "Preparation Depth Criteria"]
    for i, col_title in enumerate(guide_cols, 1):
        cell = ws_guide.cell(row=3, column=i, value=col_title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_guide.row_dimensions[3].height = 25
    
    matrix = [
        ("Level 1", "Basic reading done / Class attended (Concept introduced)"),
        ("Level 2", "Detailed notes completed & NCERT text understood"),
        ("Level 3", "NCERT back-exercises and CBSE Question Bank solved"),
        ("Level 4", "JEE Main/Advanced PYQs or advanced CS/English assignments solved"),
        ("Level 5", "Formula sheet/Short notes ready & multi-time revision complete (Exam Ready)")
    ]
    for row_idx, (lvl, desc) in enumerate(matrix, 4):
        c1 = ws_guide.cell(row=row_idx, column=1, value=lvl)
        c2 = ws_guide.cell(row=row_idx, column=2, value=desc)
        for cell in [c1, c2]:
            cell.font = data_font
            cell.border = grid_border
            cell.alignment = Alignment(vertical="center", indent=1)
        c1.alignment = Alignment(horizontal="center", vertical="center")
        ws_guide.row_dimensions[row_idx].height = 24
    ws_guide.column_dimensions['A'].width = 15
    ws_guide.column_dimensions['B'].width = 80

    # 2. Generate Individual Subject Sheets
    for subject, chapters in subjects_data.items():
        ws = wb.create_sheet(title=subject)
        ws.views.sheetView[0].showGridLines = True
        
        # Header Banner
        ws.merge_cells("A1:J1")
        ws["A1"] = f"{subject.upper()} PREPARATION TRACKER"
        ws["A1"].font = title_font
        ws["A1"].fill = title_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 45
        
        # Columns Row Header
        for col_idx, h_text in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col_idx, value=h_text)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[3].height = 30
        
        # Data Insertion Loop
        current_row = 4
        for ch in chapters:
            ws.row_dimensions[current_row].height = 24
            
            # Chapter Name
            ch_cell = ws.cell(row=current_row, column=1, value=ch)
            ch_cell.font = data_font
            ch_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            ch_cell.border = grid_border
            
            # Grid Columns B through J
            for col_idx in range(2, 11):
                cell = ws.cell(row=current_row, column=col_idx)
                cell.border = grid_border
                cell.font = data_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                
                # Apply structural rules for English and Computer Science (No JEE requirements)
                if subject in ["Computer Science", "English"] and col_idx in [4, 9]:
                    cell.value = "N/A"
                    cell.font = na_font
                    cell.fill = na_fill
            
            current_row += 1
            
        # Clean spacing layout adjustment
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.row > 1 and cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = max(max_len + 4, 14)
            
    wb.save("Class_12_Comprehensive_Study_Tracker.xlsx")
    print("✨ Excel Tracker Generated successfully as 'Class_12_Comprehensive_Study_Tracker.xlsx'!")

if __name__ == "__main__":
    create_final_tracker()