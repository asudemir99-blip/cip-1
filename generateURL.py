import openpyxl

def generate_urls():
    # Load the workbook with colored products
    workbook_path = r"C:\Users\7000035179\Desktop\cip1\coloured_products.xlsx"
    workbook = openpyxl.load_workbook(workbook_path)

    # Base URL
    base_url = "https://author-sonyglobalsolutions-prd65.adobecqms.net/sites.html/content/sony/"

    # Iterate through sheets in the workbook
    for sheet_name in workbook.sheetnames:
        # Check if the sheet is empty
        if not workbook[sheet_name].max_row > 1:  # Assuming header row is present
            print(f"Sheet: {sheet_name} is empty, skipping.")
            continue

        # Determine the suffix based on the sheet name
        if "SNA" in sheet_name:
            suffix = "us"
        elif "EU" in sheet_name:
            suffix = "seu-group"
        elif "APAC" in sheet_name:
            suffix = "taiwan"
        elif "IN" in sheet_name:
            suffix = "in"
        elif "CIS" in sheet_name:
            suffix = "cis"
        elif "CSA" in sheet_name:
            suffix = "sola"
        elif "HK" in sheet_name:
            suffix = "hk"
        elif "GA" in sheet_name:
            suffix = "ga"
        else:
            suffix = None

        # If a valid suffix is determined, print the URL
        if suffix:
            url = f"{base_url}{suffix}"
            print(f"Sheet: {sheet_name}, URL: {url}")

# Call the function from your main script
if __name__ == "__main__":
    generate_urls()
