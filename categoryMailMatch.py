import pandas as pd
from datetime import timedelta
import re

def extract_locale(url):
    # NaN değerler için kontrol ekle
    if pd.isna(url):
        return None
    
    # URL içindeki "general" kelimesinden önceki veriyi alarak dil kodunu döndür
    match = re.search(r'/([a-z]{2}-[a-z]{2})/general/', url)
    if match:
        return match.group(1)
    else:
        return None


def main():
    try:
        category_mail_df = pd.read_excel(r"C:\GBSProjects\CIP-1\category_mail.xlsx")
        all_urls_output_df = pd.read_excel(r"C:\GBSProjects\CIP-1\all_urls_output_with_status.xlsx")

        # all_urls_output_df boş ise işlem yapmadan çık
        if all_urls_output_df.empty:
            print("The DataFrame all_urls_output_df is empty.")
            return

        aem_main_categories = set(category_mail_df['AEM Category Name'].str.lower())
        launch_schedule_names = set(category_mail_df['Launch Schedule Name'].str.lower())
        all_urls_output_df['Category'].fillna('', inplace=True)

        categories = set(all_urls_output_df['Category'].str.lower())

        matching_data = aem_main_categories.intersection(categories) | launch_schedule_names.intersection(categories)

        if matching_data:
            print("Data is found")
            for data in matching_data:
                print(data)

            matching_mail = category_mail_df[category_mail_df['AEM Category Name'].str.lower().isin(matching_data) | category_mail_df['Launch Schedule Name'].str.lower().isin(matching_data)]
            mail_dict = dict(zip(matching_mail['AEM Category Name'].str.lower(), matching_mail['JIRA']))
            all_urls_output_df['Mail'] = all_urls_output_df['Category'].str.lower().map(mail_dict)
            print("Matching datas are written")
        else:
            print("Does not find matching data")

        # Eğer eşleşen data yoksa veya "Category" sütunu boşsa, "Mail" sütununa "GWT GBS Team1" yazdır
        all_urls_output_df['Mail'] = all_urls_output_df.apply(lambda row: row['Mail'] if pd.notna(row['Mail']) else 'GWT GBS Team1', axis=1)

        # 'Sunrise' sütunundaki tarih verilerini datetime nesnelerine dönüştür
        all_urls_output_df['Sunrise'] = pd.to_datetime(all_urls_output_df['Sunrise'])

        # Sunrise Date kolonunu güncelle: Failed ise 10 gün eksilt, Successful ise 10 iş günü eksilt
        all_urls_output_df['Sunrise Date'] = all_urls_output_df.apply(
            lambda row: row['Sunrise'] - timedelta(days=10) if row['Status'] == 'Failed' else (
                        row['Sunrise'] - pd.tseries.offsets.BDay(7)) if row['Status'] == 'Successful' else pd.NaT, axis=1)

        # URL'deki dil kodunu çıkar ve terminalde yazdır
        all_urls_output_df['Locale'] = all_urls_output_df['URL'].apply(extract_locale)
        all_urls_output_df['Locale'] = all_urls_output_df['Locale'].str.upper()  # Büyük harf yap

        locales = all_urls_output_df['Locale'].dropna().unique()
        print("Locales extracted from URLs:")
        for locale in locales:
            print(locale)

        # Description kolonunu oluştur ve içeriğini doldur
        all_urls_output_df['Description'] = all_urls_output_df.apply(
            lambda row: f'Model "{row["Ürün"]}" has a sunrise request in locale {row["Locale"]} on {row["Sunrise"]}. There is translation in AEM for this locale. Please make locale preview check and be sure if its localization is done. Open this page to CV on {row["Sunrise Date"]}' if row['Status'] == 'Successful' else
                        f'Model "{row["Ürün"]}" has a sunrise request in locale {row["Locale"]} on {row["Sunrise"]}. There is no translation in AEM for this locale. Please send this page to translation for {row["Locale"]} locale on {row["Sunrise Date"]}' if row['Status'] == 'Failed' else
                        f'This model  "{row["Ürün"]}" did not control in AEM, please check and sunrise on {row["Sunrise"]} date as requested.', axis=1)

        all_urls_output_df.to_excel(r"C:\GBSProjects\CIP-1\all_urls_output_with_status.xlsx", index=False)
        print("Default value 'GWT GBS Team1' is written to Mail column.")

    except FileNotFoundError:
        print("File is not found.")

if __name__ == "__main__":
    main()
