import pandas as pd
from collections import defaultdict

def convert_to_slug(text):
    return '-'.join(text.lower().split())


def process_product(row, base_url, category_df, exception_df, except_df):
    product_name = row['Model name']
    languages = ['KR', 'AU', 'NZ', 'VN', 'SG', 'PH', 'MY', 'Asia.com']
    product_data = {'Ürün': [], 'URL': [], 'Category': [], 'Sunrise': []}

    for language_code in languages:
        sunrise_columns = [col for col in row.index if f'{language_code} Sunrise' in col]
        for sunrise_col in sunrise_columns:
            if pd.notna(row[sunrise_col]):
                url_category = generate_url(base_url, row, language_code, category_df, exception_df, except_df)
                if url_category:
                    product_url, category = url_category
                    product_data['Ürün'].append(f"{product_name} ({language_code})") 
                    product_data['URL'].append(product_url)
                    product_data['Category'].append(category)
                    product_data['Sunrise'].append(row[sunrise_col])  

    return pd.DataFrame(product_data)



def generate_url(base_url, row, language_code, category_df, exception_df, except_df):
    gallery_value = row['Gallery1']
    product_name = convert_to_slug(row['Model name'])
    model_name = row['Model name']
    except_product_names = except_df['LS OOFM Name'].tolist()

    exception_row = exception_df[exception_df['LAUNCH SCHEDULE PRODUCT NAME'] == model_name]

    if model_name in except_product_names:
        except_row = except_df[except_df['LS OOFM Name'] == model_name].iloc[0]
        product_name = except_row['AEM OOFM Name']
        category_name = except_row['AEM Category Name']
        main_category = except_row['AEM Main Category']
        if pd.isna(main_category):
            url = f"{base_url}/{language_code.lower()}/en-{language_code.lower()}/general/{category_name}/{product_name}"
        elif pd.isna(category_name):
            url = f"{base_url}/{language_code.lower()}/en-{language_code.lower()}/general/{main_category}/{product_name}"
        else:
            url = f"{base_url}/{language_code.lower()}/en-{language_code.lower()}/general/{main_category}/{category_name}/{product_name}"
        return url, category_name  # URL ve kategori bilgisini döndür

    else:
        if not exception_row.empty:
            product_name = convert_to_slug(exception_row.iloc[0]['AEM PRODUCT NAME'])

        if gallery_value in category_df['Gallery'].values:
            matching_row = category_df[category_df['Gallery'] == gallery_value].iloc[0]
            url = f"{base_url}/{language_code.lower()}/en-{language_code.lower()}/general/{matching_row['AEM Main Category']}/{matching_row['AEM Category Name']}/products/{product_name}"
            return url, matching_row['AEM Category Name']

    return None, None



excel_path = r"C:\GBSProjects\CIP-1\coloured_products.xlsx"
df = pd.read_excel(excel_path, sheet_name="APAC")

base_url = "https://author-sonyglobalsolutions-prd65.adobecqms.net/sites.html/content/sony"

category_excel = r"C:\GBSProjects\CIP-1\Category-mapping.xlsx"
category_df = pd.read_excel(category_excel, sheet_name="Sheet1")

exception_excel = r"C:\GBSProjects\CIP-1\exception.xlsx"
exception_df = pd.read_excel(exception_excel)

except_excel = r"C:\GBSProjects\CIP-1\exceptionLS.xlsx"
except_df = pd.read_excel(except_excel)

valid_data_found = any(not process_product(row, base_url, category_df, exception_df, except_df).empty for _, row in df.iterrows())

if valid_data_found:
    result_df = pd.concat([process_product(row, base_url, category_df, exception_df, except_df) for _, row in df.iterrows()], ignore_index=True)
else:
    print("No valid data found. Creating an empty DataFrame.")
    result_df = pd.DataFrame(columns=['Ürün', 'URL', 'Category', 'Sunrise'])

language_urls = {
    'AU': 'anz/au/en-au',
    'VN': 'sea/vn/vi-vn',
    'SG': 'sea/sg/en-sg',
    'PH': 'sea/ph/en-ph',
    'MY': 'sea/my/en-my',
    'KR': 'kr/kr/ko-kr',
    'NZ': 'anz/nz/en-nz',
    'Asia.com': 'sea/sj/en-sj'
}

#Update URL
for language_code in language_urls:
    mask = result_df['URL'].notna()
    result_df.loc[mask & result_df['URL'].str.contains(f"/{language_code.lower()}/en-{language_code.lower()}/"), 'URL'] = result_df[mask]['URL'].str.replace(f"/{language_code.lower()}/en-{language_code.lower()}/", f"/{language_urls[language_code]}/")

# Add Language Code
for index, row in result_df.iterrows():
    if pd.isna(row['URL']):
        for language_code in language_urls:
            sunrise_columns = [col for col in row.index if f'{language_code} Sunrise' in col]
            for sunrise_col in sunrise_columns:
                if pd.notna(row[sunrise_col]):
                    result_df.loc[index, 'Ürün'] += f" ({language_code})"
                    break

# Sonucu Excel dosyasına kaydet
result_excel_path = r"C:\GBSProjects\CIP-1\APAC_output_result.xlsx"
result_df.to_excel(result_excel_path, index=False)
print(f"Products are saved in excel file: {result_excel_path}")


