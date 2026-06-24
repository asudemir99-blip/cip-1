import pandas as pd

def convert_to_slug(text):
    return '-'.join(text.lower().split())

# Excel dosyalarının yolları
excel_path = r"C:\GBSProjects\CIP-1\coloured_products.xlsx"
excel = r"C:\GBSProjects\CIP-1\ME&AF Sunrise Date.xlsx"
category_mapping_path = r"C:\GBSProjects\CIP-1\Category-mapping.xlsx"
exception_path = r"C:\GBSProjects\CIP-1\exception.xlsx"
exception_LS_path = r"C:\GBSProjects\CIP-1\exceptionLS.xlsx"

# Excel dosyalarını oku
df = pd.read_excel(excel_path, sheet_name="GA")
d = pd.read_excel(excel, sheet_name="Sheet1")
category_df = pd.read_excel(category_mapping_path)
exception_df = pd.read_excel(exception_path)
exception_LS_df = pd.read_excel(exception_LS_path)

# Her ürün için URL oluştur
base_url = "https://author-sonyglobalsolutions-prd65.adobecqms.net/sites.html/content/sony/ga"

product_data = {'Ürün': [], 'URL': [], 'Sunrise': [], 'Category':[]}

for index, outer_row in df.iterrows():
    product_name = outer_row['Model name']
    
    # 'ME&AF Sunrise Date' sütununu kontrol et
    if not pd.isna(outer_row['ME&AF Sunrise Date']):
        sunrise_date = outer_row['ME&AF Sunrise Date']
    else:
        sunrise_date = None

    # Eğer Sunrise tarihi boşsa, işlem yapma
    if sunrise_date is None:
        continue

    # Eğer Gallery1 boşsa ve exceptionLS dosyasında eşleşen veri yoksa, Model Name'i 'Ürün' kolonuna ekle
    if pd.isna(outer_row['Gallery1']) and product_name not in exception_LS_df['LS OOFM Name'].values:
        product_data['Ürün'].append(product_name)
        product_data['URL'].append(None)
        product_data['Sunrise'].append(sunrise_date)
        product_data['Category'].append("")
        continue
    
    for i, inner_row in d.iterrows():
        column_a_value = inner_row['A']  
        column_b_value = inner_row['B']

        # Check if 'Gallery1' value is in the 'Gallery' column of category_df
        if outer_row['Gallery1'] in category_df['Gallery'].values:
            matching_row = category_df[category_df['Gallery'] == outer_row['Gallery1']].iloc[0]
            product_name_slug = convert_to_slug(outer_row['Model name'])
            product_url = f"{base_url}/{column_a_value}/{column_b_value}/general/{matching_row['AEM Main Category']}/{matching_row['AEM Category Name']}/products/{product_name_slug}"
            product_data['Ürün'].append(product_name)
            product_data['URL'].append(product_url)
            product_data['Sunrise'].append(sunrise_date)
            product_data['Category'].append(matching_row['AEM Category Name'])
            print(f"Ürün: {product_name}, URL: {product_url}, Sunrise Date: {sunrise_date}")

            # Eğer exception dosyasında eşleşen bir veri varsa, URL oluştururken product_name yerine aem_product_name kullan
            matching_exception_row = exception_df[exception_df['LAUNCH SCHEDULE PRODUCT NAME'] == product_name]
            if not matching_exception_row.empty:
                aem_product_name = matching_exception_row.iloc[0]['AEM PRODUCT NAME']
                updated_product_url = f"{base_url}/{column_a_value}/{column_b_value}/general/{matching_row['AEM Main Category']}/{matching_row['AEM Category Name']}/products/{convert_to_slug(aem_product_name)}"
                print(f"Model name: {product_name}, AEM PRODUCT NAME: {aem_product_name}, Updated URL: {updated_product_url}")

                # Güncellenmiş URL'yi product_data sözlüğüne ekle
                product_data['URL'][-1] = updated_product_url

        # matching_exception_LS_rows değişkenini güncelle
        matching_exception_LS_rows = exception_LS_df[exception_LS_df['LS OOFM Name'] == product_name]
        for _, matching_exception_LS_row in matching_exception_LS_rows.iterrows():
            aem_main_category = matching_exception_LS_row['AEM Main Category']
            aem_category_name = matching_exception_LS_row['AEM Category Name']
            aem_oofm_name = matching_exception_LS_row['AEM OOFM Name']
            # AEM Main Category boşsa
            if pd.isna(aem_main_category):
                exception_url = f"{base_url}/{column_a_value}/{column_b_value}/general/{aem_category_name}/{aem_oofm_name}"
            # AEM Category Name boşsa
            elif pd.isna(aem_category_name):
                exception_url = f"{base_url}/{column_a_value}/{column_b_value}/general/{aem_main_category}/{aem_oofm_name}"
            # Her ikisi de doluysa
            else:
                exception_url = f"{base_url}/{column_a_value}/{column_b_value}/general/{aem_main_category}/{aem_category_name}/{aem_oofm_name}"
            print(f"Model name: {product_name}, Exception URL: {exception_url}")
            product_data['URL'].append(exception_url)
            product_data['Ürün'].append(product_name)
            product_data['Sunrise'].append(sunrise_date)
            product_data['Category'].append(aem_oofm_name)

result_df = pd.DataFrame(product_data)

# Verileri Excel dosyasına kaydet
result_excel_path = r"C:\GBSProjects\CIP-1\GA_output_result.xlsx"
result_df.to_excel(result_excel_path, index=False, engine='xlsxwriter')
print(f"Products are saved in excel file: {result_excel_path}")
