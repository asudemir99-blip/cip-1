import openpyxl
from openpyxl.styles import PatternFill
from datetime import datetime
import os

def copy_colored_rows():
    # Convert hex color to aRGB format
    def hex_to_argb(hex_color):
        return 'FF' + hex_color[1:]

    # Define fill colors
    blue_fill_hex = '#0BB5FF'
    yellow_fill_hex = '#FFFF00'
    
    blue_fill_argb = hex_to_argb(blue_fill_hex)
    yellow_fill_argb = hex_to_argb(yellow_fill_hex)

    blueFill = PatternFill(start_color=blue_fill_argb, end_color=blue_fill_argb, fill_type='solid')
    yellowFill = PatternFill(start_color=yellow_fill_argb, end_color=yellow_fill_argb, fill_type='solid')

    # Get today's date
    today = datetime.now().date()

    # Format today's date in the required format for the subject filter
    formatted_date = today.strftime("%#m.%#d.%Y")  # Change the format here

    # Construct the source workbook path
    source_workbook_path = f"C:\\GBSProjects\\CIP-1\\Launch Schedule {formatted_date}.xlsx"

    # Check if the source workbook exists
    if os.path.exists(source_workbook_path):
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
                        cell.fill.start_color.rgb == blueFill.start_color.rgb or
                        cell.fill.start_color.rgb == yellowFill.start_color.rgb
                    ) for cell in row
                )

                # If the row contains the desired color, copy it to the destination sheet
                if is_target_color_row:
                    destination_sheet.append([cell.value for cell in row])

        # Save the destination workbook to the specified path
        destination_workbook_path = r"C:\GBSProjects\CIP-1\coloured_products.xlsx"
        destination_workbook.save(destination_workbook_path)
    else:
        print(f"File could not find: {source_workbook_path}")
        
        # Hedef dosyayı temizle
        clear_target_file()

def clear_target_file():
    # Hedef dosyanın yolu
    target_file_path = r"C:\GBSProjects\CIP-1\coloured_products.xlsx"

    # Eğer dosya varsa, içeriği sil
    if os.path.exists(target_file_path):
        # Open the workbook
        workbook = openpyxl.load_workbook(target_file_path)
        
        # Iterate through each sheet
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            
            # Clear the content of each sheet
            sheet.delete_rows(1, sheet.max_row)

        # Save the workbook to overwrite the existing file
        workbook.save(target_file_path)
    else:
        print(f"File could not find: {target_file_path}")

# Call the function from main script
if __name__ == "__main__":
    copy_colored_rows()
