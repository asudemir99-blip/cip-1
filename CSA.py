import pandas as pd

def convert_to_slug(text):
    return '-'.join(text.lower().split())


def process_product(row, base_url, category_df, exception_df, except_df):
    product_name = row['Model name']
    languages = ['MX','AR','PE','CL','BO','CO','CR','SV','GT','HN','NI','EC','PA','DO']
    product_data = {'Ürün': [], 'URL': [], 'Category': [], 'Sunrise': []}

    for language_code in languages:
        if pd.notna(row[f'{language_code} Sunrise Date']):
            url_category = generate_url(base_url, row, language_code, category_df, exception_df, except_df)
            if url_category:
                product_url, category = url_category
                product_data['Ürün'].append(product_name)
                product_data['URL'].append(product_url)
                product_data['Category'].append(category)
                product_data['Sunrise'].append(row[f'{language_code} Sunrise Date'])
                print(f"Ürün: {product_name}, URL: {product_url}")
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
        return url, category_name  # Return URL and category

    else:
        if not exception_row.empty:
            product_name = convert_to_slug(exception_row.iloc[0]['AEM PRODUCT NAME'])

        if gallery_value in category_df['Gallery'].values:
            matching_row = category_df[category_df['Gallery'] == gallery_value].iloc[0]
            url = f"{base_url}/{language_code.lower()}/en-{language_code.lower()}/general/{matching_row['AEM Main Category']}/{matching_row['AEM Category Name']}/products/{product_name}"
            return url, matching_row['AEM Category Name']

    return None, None


excel_path = r"C:\GBSProjects\CIP-1\coloured_products.xlsx"
df = pd.read_excel(excel_path, sheet_name="CSA")

base_url = "https://author-sonyglobalsolutions-prd65.adobecqms.net/sites.html/content/sony/sola"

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

result_excel_path = r"C:\GBSProjects\CIP-1\CSA_output_result.xlsx"
result_df.to_excel(result_excel_path, index=False)
print(f"Products are saved in excel file: {result_excel_path}")
