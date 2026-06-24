import pandas as pd

def remove_duplicate_descriptions(file_path):


    df = pd.read_excel(file_path)


    df_unique = df.drop_duplicates(subset=['Description'])


    df_unique.to_excel(file_path, index=False)

    print("Completed")

# Fonksiyonu çalıştırmak için:
file_path = r"C:\GBSProjects\CIP-1\all_urls_output_with_status.xlsx"
remove_duplicate_descriptions(file_path)
