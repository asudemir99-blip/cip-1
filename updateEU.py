import pandas as pd

def merge_eu_products(file_path):
    # Excel dosyasını oku
    df = pd.read_excel(file_path)
    
    # Ürün kolonunda (EU) içeren satırları filtrele
    eu_products = df[df['Ürün'].str.contains(r'\(EU\)', na=False)]
    
    # Benzersiz ürün adlarını alın
    unique_products = eu_products['Ürün'].unique()
    
    # Sonuçları saklamak için boş bir DataFrame oluşturun
    result_df = pd.DataFrame(columns=df.columns)
    
    # Her bir benzersiz ürün adı için işlemleri yap
    for product in unique_products:
        # Aynı ürün adına sahip satırları alın
        product_rows = eu_products[eu_products['Ürün'] == product]
        
        # Description kolonundaki verileri birleştirin
        combined_description = '\n'.join(product_rows['Description'].astype(str))
        
        # İlk satırı al ve Description'ı güncelle
        combined_row = product_rows.iloc[0].copy()
        combined_row['Description'] = combined_description
        
        # Sonuçları DataFrame'e ekle
        result_df = pd.concat([result_df, pd.DataFrame([combined_row])], ignore_index=True)
    
    # Orijinal DataFrame'den (EU) içeren satırları çıkar ve birleştirilmiş sonuçları ekle
    df = df[~df['Ürün'].str.contains(r'\(EU\)', na=False)]
    df = pd.concat([df, result_df], ignore_index=True)
    
    # Sonucu yeni bir Excel dosyasına kaydet
    output_file_path = file_path.replace('.xlsx', '.xlsx')
    df.to_excel(output_file_path, index=False)
    print(f"{output_file_path} saved")

# Dosya yolu
file_path = "C:\\GBSProjects\\CIP-1\\all_urls_output_with_status.xlsx"


# İşlevi çalıştır
merge_eu_products(file_path)
