import pandas as pd

def convert_to_slug(text):
    # Metni küçük harfe çevir ve boşlukları tireye çevir
    return '-'.join(text.lower().split())


def process_product(row, base_url, category_df, exception_df, except_df):
    product_name = row['Model name']

    languages = ['ID', 'TH']

    product_data = {'Ürün': [], 'URL': [], 'Category': [], 'Sunrise': []}  

    for language_code in languages:
        if pd.notna(row[f'{language_code} Sunrise Date']):
            # Check if there is an exception for the current product
            exception_row = exception_df[exception_df['LAUNCH SCHEDULE PRODUCT NAME'] == product_name]
            if not exception_row.empty:
                product_name_mapping = convert_to_slug(exception_row.iloc[0]['AEM PRODUCT NAME'])
            else:
                product_name_mapping = convert_to_slug(product_name)
            
            if language_code == 'ID':  # ID Sunrise Date empty
                # Generate URL for en-id
                en_id_url = generate_url(base_url, row, language_code, category_df, 'en', product_name_mapping)
                product_data['Ürün'].append(f"{product_name} ({language_code})" if pd.isna(row['Gallery1']) else f"{product_name}")
                product_data['URL'].append(en_id_url)
                product_data['Category'].append(row['Gallery1'])  
                product_data['Sunrise'].append(row[f'{language_code} Sunrise Date'])  

                # Generate URL for id-id
                id_id_url = generate_url(base_url, row, language_code, category_df, 'id', product_name_mapping)
                product_data['Ürün'].append(f"{product_name} ({language_code})" if pd.isna(row['Gallery1']) else f"{product_name}")
                product_data['URL'].append(id_id_url)
                product_data['Category'].append(row['Gallery1'])  
                product_data['Sunrise'].append(row[f'{language_code} Sunrise Date'])  

            elif language_code == 'TH':  
                # Generate URL for en-th
                en_th_url = generate_url(base_url, row, language_code, category_df, 'en', product_name_mapping)
                product_data['Ürün'].append(f"{product_name} ({language_code})" if pd.isna(row['Gallery1']) else f"{product_name}")
                product_data['URL'].append(en_th_url)
                product_data['Category'].append(row['Gallery1'])  
                product_data['Sunrise'].append(row[f'{language_code} Sunrise Date'])

                # Generate URL for th-th
                th_th_url = generate_url(base_url, row, language_code, category_df, 'th', product_name_mapping)
                product_data['Ürün'].append(f"{product_name} ({language_code})" if pd.isna(row['Gallery1']) else f"{product_name}")
                product_data['URL'].append(th_th_url)
                product_data['Category'].append(row['Gallery1'])  
                product_data['Sunrise'].append(row[f'{language_code} Sunrise Date'])  

    return pd.DataFrame(product_data)

def generate_url(base_url, row, language_code, category_df, lang, product_name):
    model_name = row['Model name']

    except_product_names = except_df['LS OOFM Name'].tolist()

    gallery_value = row['Gallery1']
    # Check if 'Gallery1' value is in the 'Gallery' column of category_df
    if gallery_value in category_df['Gallery'].values:
        matching_row = category_df[category_df['Gallery'] == gallery_value].iloc[0]
        url = f"{base_url}/{language_code.lower()}/{lang}-{language_code.lower()}/general/{matching_row['AEM Main Category']}/{matching_row['AEM Category Name']}/products/{product_name} "
        return url
    
    else:
        model_name in except_product_names
        except_rows = except_df[except_df['LS OOFM Name'] == model_name]
        if not except_rows.empty:
            except_row = except_rows.iloc[0]
            product_name = except_row['AEM OOFM Name']
            category_name = except_row['AEM Category Name']
            main_category = except_row['AEM Main Category']
            if pd.isna(main_category):
                url = f"{base_url}/{language_code.lower()}/{lang}-{language_code.lower()}/general/{category_name}/{product_name}"
            elif pd.isna(category_name):
                url = f"{base_url}/{language_code.lower()}/{lang}-{language_code.lower()}/general/{main_category}/{product_name}"
            else:
                url = f"{base_url}/{language_code.lower()}/{lang}-{language_code.lower()}/general/{main_category}/{category_name}/{product_name}"
                return url    

# Excel dosyasını oku
excel_path = r"C:\GBSProjects\CIP-1\coloured_products.xlsx"
df = pd.read_excel(excel_path, sheet_name="APAC")

# Her ürün için URL oluştur
base_url = "https://author-sonyglobalsolutions-prd65.adobecqms.net/sites.html/content/sony/sea"

category_excel = r"C:\GBSProjects\CIP-1\Category-mapping.xlsx"
category_df = pd.read_excel(category_excel, sheet_name="Sheet1")

exception_excel = r"C:\GBSProjects\CIP-1\exception.xlsx"
exception_df = pd.read_excel(exception_excel)

except_excel = r"C:\GBSProjects\CIP-1\exceptionLS.xlsx"
except_df = pd.read_excel(except_excel)

valid_data_found = any(not process_product(row, base_url, category_df, exception_df, except_df).empty for _, row in df.iterrows())

if valid_data_found:
    result_df = pd.concat([process_product(row, base_url, category_df, exception_df, except_df) for _, row in df.iterrows()], ignore_index=True)
    result_df.to_excel(r"C:\GBSProjects\CIP-1\APAC-id_output_result.xlsx", index=False)
else:
    print("No valid data found. Creating an empty DataFrame.")
    result_df = pd.DataFrame(columns=['Ürün', 'URL', 'Category', 'Sunrise'])
    result_df.to_excel(r"C:\GBSProjects\CIP-1\APAC-id_output_result.xlsx", index=False)

print("Products are saved in excel file.")
