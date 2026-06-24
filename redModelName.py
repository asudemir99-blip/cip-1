from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string

def find_sunrise_date_columns(sheet):
    sunrise_columns = []
    for row in sheet.iter_rows(min_row=1, max_row=1, values_only=True):
        for index, value in enumerate(row, start=1):
            if "Sunrise" in str(value):
                sunrise_columns.append((get_column_letter(index), value))
    return sunrise_columns

def print_model_names(file_path):
    try:
        workbook = load_workbook(filename=file_path)

        # Yeni Excel dosyası oluştur
        new_workbook = Workbook()
        new_sheet = new_workbook.active
        new_sheet.title = "Description"

        # Sütun başlıklarını yaz
        new_sheet["A1"] = "Description"
        new_sheet["B1"] = "Ürün"
        new_sheet["C1"] = "Mail"

        # Tüm sayfaları kontrol et
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            print(f"Checking sheet: {sheet_name}")

            sunrise_columns = find_sunrise_date_columns(sheet)
            if not sunrise_columns:
                print(f"Sunrise Date column not found in {sheet_name}")
                continue

            # Convert column letters to indexes
            sunrise_columns_indexes = [(column_index_from_string(col), header) for col, header in sunrise_columns]

            # Model name sütunundaki verileri işle
            for row_index, row in enumerate(sheet.iter_rows(values_only=True), start=1):
                if row[0] is not None and row[0] != "Model name":
                    model_name = row[0]
                    print(f"Found model name: {model_name}")

                    sunrise_info = []
                    for col_index, header in sunrise_columns_indexes:
                        sunrise_value = row[col_index - 1]
                        if sunrise_value is not None:
                            sunrise_info.append(f"{header} {sunrise_value}")

                    if sunrise_info:
                        sunrise_info_str = ", ".join(sunrise_info)
                        description = f"Model {model_name} has been dropped in {sheet_name} on {sunrise_info_str} in Launch Schedule. Please cancel this model's BAU go-live request."
                        new_sheet.append([description, model_name, "GWT GBS Team1"])

        # Yeni Excel dosyasını kaydet
        new_file_path = "Description.xlsx"
        new_workbook.save(new_file_path)
        print(f"Description.xlsx dosyası oluşturuldu.")
    except Exception as e:
        print(f"An error occurred: {e}")

file_path = r"C:\GBSProjects\CIP-1\red_coloured_products.xlsx"
print_model_names(file_path)


