import pandas as pd

def convert_to_slug(text):
    # Metni küçük harfe çevir ve boşlukları tireye çevir
    return '-'.join(text.lower().split())

def process_product(row, base_url, category_df):
    product_name = row['Model name']
    regions = ['US', 'CA']
    product_data = {'Ürün': [], 'URL': [],'Category': [], 'Sunrise': []}  # Add 'Gallery1' column

    for region_code in regions:
        language_code = 'en' if region_code == 'US' else 'fr'

        if pd.notna(row[f'{region_code} Sunrise Date']):
            url = generate_url(base_url, row, region_code, category_df, language_code)
            product_data['Ürün'].append(f"{product_name} ({region_code}-{language_code})")
            product_data['URL'].append(url)
            product_data['Sunrise'].append(row[f'{region_code} Sunrise Date'])
            product_data['Category'].append(row['Gallery1'])  # Add Gallery1 value
            print(f"Ürün: {product_name}, URL ({region_code}-{language_code}): {url}")

            if region_code == 'CA':
                other_language_code = 'en' if language_code == 'fr' else 'fr'
                other_language_url = generate_url(base_url, row, region_code, category_df, other_language_code)
                product_data['Ürün'].append(f"{product_name} ({region_code}-{other_language_code})")
                product_data['URL'].append(other_language_url)
                product_data['Sunrise'].append(row[f'{region_code} Sunrise Date'])
                product_data['Category'].append(row['Gallery1'])  # Add Gallery1 value
                print(f"Ürün: {product_name}, URL ({region_code}-{other_language_code}): {other_language_url}")

    return pd.DataFrame(product_data)

def generate_url(base_url, row, region_code, category_df, lang):
    model_name = row['Model name']
    coloured_products_file = "C:\\GBSProjects\\CIP-1\\coloured_products.xlsx"
    colour_df = pd.read_excel(coloured_products_file)

    exception_file = "C:\\GBSProjects\\CIP-1\\exception.xlsx"
    except_df = pd.read_excel(exception_file)

    exceptLS_file = "C:\\GBSProjects\\CIP-1\\exceptionLS.xlsx"
    exceptLS_df = pd.read_excel(exceptLS_file)

    exception_product_names = exceptLS_df['LS OOFM Name'].tolist()

    if model_name in exception_product_names:
        except_row = exceptLS_df[exceptLS_df['LS OOFM Name'] == model_name].iloc[0]
        product_name = except_row['AEM OOFM Name']
        category_name = except_row['AEM Category Name']
        main_category = except_row['AEM Main Category']
        if pd.isna(main_category):
            url = f"{base_url}/{region_code.lower()}/{region_code.lower()}/{lang}-{region_code.lower()}/general/{category_name}/{product_name}"
        elif pd.isna(category_name):
            url = f"{base_url}/{region_code.lower()}/{region_code.lower()}/{lang}-{region_code.lower()}/general/{main_category}/{product_name}"
        else:
            url = f"{base_url}/{region_code.lower()}/{region_code.lower()}/{lang}-{region_code.lower()}/general/{main_category}/{category_name}/{product_name}"
    
    else:
        product_name = convert_to_slug(model_name)
        gallery_value = row['Gallery1']
        if gallery_value in category_df['Gallery'].values:
            matching_row = category_df[category_df['Gallery'] == gallery_value].iloc[0]
            category_name = matching_row['AEM Category Name']
            main_category = matching_row['AEM Main Category']
        else:
            return None

        # URL oluşturma
        url = f"{base_url}/{region_code.lower()}/{region_code.lower()}/{lang}-{region_code.lower()}/general/{main_category}/{category_name}/products/{product_name}"
    return url


excel_path = r"C:\GBSProjects\CIP-1\coloured_products.xlsx"
df = pd.read_excel(excel_path, sheet_name="SNA")

base_url = "https://author-sonyglobalsolutions-prd65.adobecqms.net/sites.html/content/sony"

excel = r"C:\GBSProjects\CIP-1\Category-mapping.xlsx"
category_df = pd.read_excel(excel, sheet_name="Sheet1")

valid_data_found = any(not process_product(row, base_url, category_df).empty for _, row in df.iterrows())

if valid_data_found:
    result_df = pd.concat([process_product(row, base_url, category_df) for _, row in df.iterrows()], ignore_index=True)
else:
    print("No valid data found. Creating an empty DataFrame.")
    result_df = pd.DataFrame(columns=['Ürün', 'URL', 'Sunrise', 'Category'])  # Include 'Gallery1' column

result_excel_path = r"C:\GBSProjects\CIP-1\SNA_output_result.xlsx"
result_df.to_excel(result_excel_path, index=False)
print(f"Products are saved in excel file: {result_excel_path}")