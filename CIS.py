import pandas as pd

def convert_to_slug(text):
    # Metni küçük harfe çevir ve boşlukları tireye çevir
    return '-'.join(text.lower().split())

def process_product(row, base_url, category_df):
    product_name = row['Model name']
    regions = ['RU', 'UA']
    product_data = {'Ürün': [], 'URL': [], 'Sunrise': [], 'Gallery1': []}  # Add 'Gallery1' column

    for region_code in regions:
        language_code = 'uk' if region_code == 'UA' else 'ru-ru'

        if pd.notna(row[f'{region_code} Sunrise Date']):
            gallery_value = row['Gallery1']
            if pd.isna(gallery_value):
                # Gallery datası boşsa, sadece product_name ve Sunrise Date'i ekleyin
                product_data['Ürün'].append(f"{product_name} ({region_code}-{language_code})")
                product_data['URL'].append(None)
                product_data['Sunrise'].append(row[f'{region_code} Sunrise Date'])
                product_data['Gallery1'].append(None)
            else:
                urls, sunrise = generate_url(base_url, row, region_code, category_df, language_code)
                if urls is not None and sunrise is not None:
                    for url in urls:
                        product_data['Ürün'].append(f"{product_name} ({region_code}-{language_code})")
                        product_data['URL'].append(url)
                        product_data['Sunrise'].append(sunrise)
                        product_data['Gallery1'].append(row['Gallery1'])  # Add Gallery1 value
                        print(f"Ürün: {product_name}, URL ({region_code}-{language_code}): {url}")

    return pd.DataFrame(product_data)


def generate_url(base_url, row, region_code, category_df, lang):
    model_name = row['Model name']
    gallery_value = row['Gallery1']
    coloured_products_file = "C:\\GBSProjects\\CIP-1\\coloured_products.xlsx"
    except_file = "C:\\GBSProjects\\CIP-1\\exception.xlsx"
    exceptLS_file = "C:\\GBSProjects\\CIP-1\\exceptionLS.xlsx"
    
    # Dosyaları bir kere oku
    colour_df = pd.read_excel(coloured_products_file)
    except_df = pd.read_excel(except_file)
    exceptLS_df = pd.read_excel(exceptLS_file)
    
    except_product_names = exceptLS_df['LS OOFM Name'].tolist()
    exception_product_names = except_df['LAUNCH SCHEDULE PRODUCT NAME'].tolist()

    if model_name in except_product_names:
        except_row = exceptLS_df[exceptLS_df['LS OOFM Name'] == model_name].iloc[0]
        product_name = except_row['AEM OOFM Name']
        category_name = except_row['AEM Category Name']
        main_category = except_row['AEM Main Category']

    elif model_name in exception_product_names:
        if gallery_value in category_df['Gallery'].values:
            matching_row = category_df[category_df['Gallery'] == gallery_value].iloc[0]
            category_name = matching_row['AEM Category Name']
            main_category = matching_row['AEM Main Category']
            exception_row = except_df[except_df['LAUNCH SCHEDULE PRODUCT NAME'] == model_name].iloc[0]
            product_name = exception_row['AEM PRODUCT NAME']
        else:
            print(f"Gallery value '{gallery_value}' not found in category_df.")
            return None, None

    else:
        product_name = convert_to_slug(model_name)
        matching_rows = category_df[category_df['Gallery'] == gallery_value]
        if matching_rows.empty:
            print(f"No matching row found for gallery value '{gallery_value}'.")
            return None, None
        matching_row = matching_rows.iloc[0]
        category_name = matching_row['AEM Category Name']
        main_category = matching_row['AEM Main Category']

    urls = []
    sunrise_date = row[f'{region_code} Sunrise Date']

    if region_code == 'RU':
        urls.append(f"{base_url}/ru/ru-ru/general/{main_category}/{category_name}/products/{product_name}")
        urls.append(f"{base_url}/kz/ru-kz/general/{main_category}/{category_name}/products/{product_name}")
    elif region_code == 'UA':
        urls.append(f"{base_url}/{region_code.lower()}/{lang}-{region_code.lower()}/general/{main_category}/{category_name}/products/{product_name}")
    return urls, sunrise_date


excel_path = r"C:\GBSProjects\CIP-1\coloured_products.xlsx"
df = pd.read_excel(excel_path, sheet_name="CIS")

base_url = "https://author-sonyglobalsolutions-prd65.adobecqms.net/sites.html/content/sony/cis"

excel = r"C:\GBSProjects\CIP-1\Category-mapping.xlsx"
category_df = pd.read_excel(excel, sheet_name="Sheet1")

valid_data_found = any(not process_product(row, base_url, category_df).empty for _, row in df.iterrows())

if valid_data_found:
    result_df = pd.concat([process_product(row, base_url, category_df) for _, row in df.iterrows()], ignore_index=True)
else:
    print("No valid data found. Creating an empty DataFrame.")
    result_df = pd.DataFrame(columns=['Ürün', 'URL', 'Sunrise', 'Gallery1'])  # Include 'Gallery1' column

result_excel_path = r"C:\GBSProjects\CIP-1\CIS_output_result.xlsx"
result_df.to_excel(result_excel_path, index=False)
print(f"Products are saved in excel file: {result_excel_path}")

