import pandas as pd

def extract_data_from_files(file_paths):
    all_data = {'URL': [], 'Ürün': [], 'Category': [], 'Sunrise': []}
    for file_path in file_paths:
        try:
            df = pd.read_excel(file_path)
            if 'URL' in df.columns and 'Ürün' in df.columns:
                urls = df['URL'].tolist()
                products = df['Ürün'].tolist()
                categories = df.get('Category', [''] * len(df))  # Get Category column if exists, otherwise empty list
                sunrises = df.get('Sunrise', [''] * len(df))  # Get Sunrise column if exists, otherwise empty list
                
                all_data['URL'].extend(urls)
                all_data['Ürün'].extend(products)
                all_data['Category'].extend(categories)
                all_data['Sunrise'].extend(sunrises)
            else:
                print(f'Warning: {file_path} does not contain "URL" or "Ürün" columns.')
        except Exception as e:
            print(f'Error reading {file_path}: {e}')

    return all_data

def save_data_to_excel(output_file_path, data):
    df_output = pd.DataFrame(data)
    df_output.to_excel(output_file_path, index=False)
    print(f'Data saved to {output_file_path}')

if __name__ == "__main__":
    input_file_paths = [
        r"C:\GBSProjects\CIP-1\EU_output_result.xlsx",
        r"C:\GBSProjects\CIP-1\CIS_output_result.xlsx",
        r"C:\GBSProjects\CIP-1\CSA_output_result.xlsx",
        r"C:\GBSProjects\CIP-1\SNA_output_result.xlsx",
        r"C:\GBSProjects\CIP-1\APAC_output_result.xlsx",
        r"C:\GBSProjects\CIP-1\APAC-taiwan_output_result.xlsx",
        r"C:\GBSProjects\CIP-1\APAC-id_output_result.xlsx",
        r"C:\GBSProjects\CIP-1\IN_output_result.xlsx",
        r"C:\GBSProjects\CIP-1\HK_output_result.xlsx",
        r"C:\GBSProjects\CIP-1\GA_output_result.xlsx",
        r"C:\GBSProjects\CIP-1\GA-ZA_output_result.xlsx",
        r"C:\GBSProjects\CIP-1\GA-EG_output_result.xlsx"

    ]

    output_file_path = r"C:\GBSProjects\CIP-1\all_urls_output.xlsx"

    all_data = extract_data_from_files(input_file_paths)
    save_data_to_excel(output_file_path, all_data)
