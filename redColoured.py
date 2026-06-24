import openpyxl
from openpyxl.styles import PatternFill
from datetime import datetime

def copy_colored_rows():
    # Convert hex color to aRGB format
    def hex_to_argb(hex_color):
        return 'FF' + hex_color[1:]

    # Define fill colors
    red_fill_hex = '#FF0000'
    red_fill_argb = hex_to_argb(red_fill_hex)
    redFill = PatternFill(start_color=red_fill_argb, end_color=red_fill_argb, fill_type='solid')

    # Get today's date
    today = datetime.now().date()

    # Format today's date in the required format for the subject filter
    formatted_date = today.strftime("%#m.%#d.%Y")  # Change the format here

    source_workbook_path = f"C:\\GBSProjects\\CIP-1\\Launch Schedule {formatted_date}.xlsx"
    #source_workbook_path = f"C:\\Users\\7000035179\\Documents\\Launch Schedule 5.13.2024.xlsx"
    source_workbook = openpyxl.load_workbook(source_workbook_path)

    # Create a new workbook
    destination_workbook = openpyxl.Workbook()

    # Iterate through each sheet in the source workbook
    for sheet_name in source_workbook.sheetnames[:9]:
        source_sheet = source_workbook[sheet_name]

        # Create a new sheet in the destination workbook
        destination_sheet = destination_workbook.create_sheet(title=sheet_name)

        # Copy the header row to the destination sheet
        header_row = [cell.value for cell in next(source_sheet.iter_rows(min_row=1))]
        destination_sheet.append(header_row)

        # Iterate through each row in the source sheet
        for row in source_sheet.iter_rows(min_row=1):  # min_row=1, include the header row
            is_target_color_row = any(
                cell.fill and (
                    cell.fill.start_color.rgb == redFill.start_color.rgb
                ) for cell in row
            )

            # If the row contains the desired color, copy it to the destination sheet
            if is_target_color_row:
                destination_sheet.append(cell.value for cell in row)

    # Save the destination workbook to the specified path
    destination_workbook_path = r"C:\GBSProjects\CIP-1\red_coloured_products.xlsx"
    destination_workbook.save(destination_workbook_path)

# Call the function from main script
if __name__ == "__main__":
    copy_colored_rows()
