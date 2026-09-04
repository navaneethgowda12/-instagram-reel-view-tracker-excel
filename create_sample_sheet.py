"""
Generates a sample Excel file containing Instagram Reel links for testing.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment


def create_sample_excel():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Instagram Reels"

    # Header styling
    headers = ["ID", "Creator / Topic", "Instagram Reel Link", "Notes"]
    ws.append(headers)

    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Sample rows
    sample_data = [
        (1, "Travel Reel", "https://www.instagram.com/reel/C8q4fP2M0b_/?igsh=MWQ1ZGUxMzBkMA==", "Test reel 1"),
        (2, "Tech Review", "https://www.instagram.com/reel/C7_Qe75y1gH/", "Test reel 2"),
        (3, "Cooking Recipe", "https://www.instagram.com/p/C69mX2bN_YQ/", "Post link format"),
        (4, "Fitness Workout", "https://www.instagram.com/reel/C51eRt0o_3E/?utm_source=ig_web_copy_link", "With tracking params"),
        (5, "Comedy Sketch", "https://www.instagram.com/reel/C4_m18nN6b_/", "Test reel 5"),
    ]

    for row in sample_data:
        ws.append(list(row))

    # Adjust column widths
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 15)

    output_path = "sample_reels.xlsx"
    wb.save(output_path)
    print(f"Sample Excel sheet generated: {output_path}")


if __name__ == "__main__":
    create_sample_excel()
