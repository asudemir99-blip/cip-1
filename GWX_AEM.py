import time
from selenium import webdriver
from time import sleep
import subprocess
from webdriver_manager.microsoft import EdgeChromiumDriverManager
from selenium.webdriver.edge.service import Service
import pandas as pd

def waitElement(xPath, waitTime, waitNumber, driver):
    for i in range(0, waitNumber):
        try:
            element = driver.find_element_by_xpath(xPath)
            print("Element is found." + xPath)
            break
        except:
            if i == waitNumber - 1:
                raise Exception("Element is not found." + xPath)
            else:
                sleep(waitTime)
    return element

def terminate_edge():
    subprocess.call("TASKKILL /f /IM msedge.exe")  # Edge sürecini sonlandır

def loginGWX(AEM_URL, AEM_Username, AEM_Password):
    # edge_service = Service(EdgeChromiumDriverManager().install())
    # driver = webdriver.Edge(service=edge_service)

    driver = webdriver.Edge()
    driver.get(AEM_URL)
    driver.maximize_window()
    
    waitElement('//*[@id="submit-button-ims"]/coral-button-label', 3, 10, driver).click()
    waitElement('//*[@id="EmailPage-EmailField"]', 3, 10, driver).send_keys(AEM_Username)
    waitElement('//*[@id="EmailForm"]/section[2]/div[2]/button/span', 3, 10, driver).click()
    return driver

if __name__ == "__main__":
    # Excel dosyasından kullanıcı adı ve şifreyi al
    credentials_path = r"X:\Sony Global Business Services\001 GBS Common\018 GBS RPA\Projects\RPA_Username & Password Doc..xlsx"
    credentials_df = pd.read_excel(credentials_path, header=None)

    # C11 ve D11 hücrelerinden kullanıcı adı ve şifreyi al
    AEM_Username = credentials_df.iloc[10, 2]  # C11 hücresindeki kullanıcı adı
    AEM_Password = credentials_df.iloc[10, 3]  # D11 hücresindeki şifre

    AEM_URL = 'https://author-sonyglobalsolutions-stg65a.adobecqms.net/libs/granite/core/content/login.html?resource=%2F&$$login$$=%24%24login%24%24&j_reason=session_timed_out&j_reason_code=invalid_login'
    
    try:
        driver = loginGWX(AEM_URL, AEM_Username, AEM_Password)
    except Exception as e:
        print(e)
        time.sleep(1000)
