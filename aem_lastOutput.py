import os
import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.service import Service
from webdriver_manager.microsoft import EdgeChromiumDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

def waitElement(xPath, waitTime, waitNumber, driver):
    for i in range(waitNumber):
        try:
            element = driver.find_element(By.XPATH, xPath)
            print("Element is found: " + xPath)
            return element
        except Exception as e:
            print(f"Attempt {i+1}: Element not found: {xPath}")
            if i == waitNumber - 1:
                raise Exception("Element is not found: " + xPath)
            else:
                time.sleep(waitTime)

def loginGWX(AEM_URL, AEM_Username, AEM_Password):
    # edge_service = Service(EdgeChromiumDriverManager().install())
    # driver = webdriver.Edge(service=edge_service)
    # driver = webdriver.Edge()
    from selenium.webdriver.edge.service import Service
    from selenium.webdriver.edge.options import Options

    edge_options = Options()

    service = Service(r"C:\GBSProjects\msedgedriver.exe")

    driver = webdriver.Edge(
        service=service,
        options=edge_options
    )

    driver.get(AEM_URL)
    driver.maximize_window()
    wait = WebDriverWait(driver, 20)

    waitElement('//*[@id="submit-button-ims"]', 3, 10, driver).click()
    waitElement('//*[@id="EmailPage-EmailField"]', 3, 10, driver).send_keys(AEM_Username)
    #waitElement('//*[@id="EmailForm"]/section[2]/div[2]/button', 3, 10, driver).click()
    continue_button = wait.until(EC.element_to_be_clickable((By.XPATH, "//button[.//span[normalize-space()='Continue']]")))
    continue_button.click()
    print("Login Operation Completed")
    time.sleep(5)
    return driver

def visit_url(driver, url, status_column, index):
    if url:
        driver.get(url)
        time.sleep(5)
        print(f"Visited URL: {url}")

        # Check page status and update the 'Status' column accordingly
        if check_page_status(driver):
            status_column.at[index] = "Successful"
        else:
            status_column.at[index] = "Failed"
    else:
        print("URL is empty. Skipping...")
        status_column.at[index] = ""

def check_page_status(driver):
    page_content = driver.page_source
    if "0 TIMER_START{Request Processing}" in page_content:
        print("Failed")
        return False
    else:
        print("Successful")
        return True

def main():
    # Excel dosyasından kullanıcı adı ve şifreyi al
    credentials_path = r"X:\Sony Global Business Services\001 GBS Common\018 GBS RPA\Projects\RPA_Username & Password Doc..xlsx"
    credentials_df = pd.read_excel(credentials_path, header=None)

    AEM_Username = credentials_df.iloc[10, 2]  # C11 hücresindeki kullanıcı adı
    AEM_Password = credentials_df.iloc[10, 3]  # D11 hücresindeki şifre

    AEM_URL = 'https://author-sonyglobalsolutions-prd65.adobecqms.net/editor.html'

    driver = loginGWX(AEM_URL, AEM_Username, AEM_Password)
    time.sleep(10)

    # Read URLs from Excel file
    url_df = pd.read_excel(r"C:\GBSProjects\CIP-1\all_urls_output.xlsx")
 
    # Create a new column 'Status' and initialize it with empty strings
    url_df['Status'] = ''
    url_df['Mail'] = ''
    # Fill NaN values in the 'URL' column with an empty string
    url_df['URL'] = url_df['URL'].fillna('')
    # Drop rows with empty URLs
    url_df.dropna(subset=['URL'], inplace=True)

    # Create a new column 'Product' and extract the last part of the URL
    url_df['Product'] = url_df['URL'].apply(lambda x: x.split('/')[-1].upper())

    for index, row in url_df.iterrows():
        visit_url(driver, row['URL'], url_df['Status'], index)

    # Update the Excel file with the 'Status' and 'Product' columns
    url_df.to_excel(r"C:\\GBSProjects\\CIP-1\\all_urls_output_with_status.xlsx", index=False)

    # Close the browser after visiting all URLs
    driver.quit()

if __name__ == "__main__":
    main()
