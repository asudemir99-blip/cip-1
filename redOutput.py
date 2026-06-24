import pandas as pd

# Dosya yolları
description_file_path = r'C:\GBSProjects\CIP-1\Description.xlsx'
urls_file_path = r'C:\GBSProjects\CIP-1\all_urls_output_with_status.xlsx'

# Excel dosyalarını oku
description_df = pd.read_excel(description_file_path)
urls_df = pd.read_excel(urls_file_path)

# Description ve Mail verilerini kopyala
description_data = description_df[['Description', 'Mail', 'Ürün']].copy()

# all_urls_output_with_status.xlsx dosyasındaki son satırın altına Description ve Mail verilerini yapıştır
urls_df = pd.concat([urls_df, description_data], ignore_index=True)

# Güncellenmiş veriyi yeni bir Excel dosyasına yaz
updated_file_path = r'C:\GBSProjects\CIP-1\all_urls_output_with_status.xlsx'
urls_df.to_excel(updated_file_path, index=False)

print("done")
