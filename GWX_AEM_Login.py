import pandas as pd
from selenium import webdriver
from time import sleep
import subprocess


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


def loginGWX(driverPath, AEM_URL, AEM_Username, AEM_Password):
    driver = webdriver.Chrome(driverPath)
    driver.get(AEM_URL)
    driver.maximize_window()

    waitElement('//*[@id="coral-id-1"]/coral-icon', 3, 10, driver).click()
    waitElement('//*[@id="username"]', 3, 10, driver).send_keys(AEM_Username)
    waitElement('//*[@id="password"]', 3, 10, driver).send_keys(AEM_Password)
    waitElement('//*[@id="submit-button"]', 3, 10, driver).click()
    print("Login Operation Completed")
    return driver


def loginGWX1(driverPath, AEM_URL, AEM_Username, AEM_Password):
    subprocess.call("TASKKILL /f  /IM  CHROME.EXE")
    subprocess.Popen([r'C:/Program Files/Google/Chrome/Application/chrome.exe', '--remote-debugging-port=9222', AEM_URL, '--incognito'])
    options = webdriver.ChromeOptions()
    options.add_experimental_option("debuggerAddress", "127.0.0.1:9222")
    driver = webdriver.Chrome(options=options, executable_path=driverPath)

    waitElement('//*[@id="coral-id-1"]/coral-icon', 3, 10, driver).click()
    waitElement('//*[@id="username"]', 3, 10, driver).send_keys(AEM_Username)
    waitElement('//*[@id="password"]', 3, 10, driver).send_keys(AEM_Password)
    waitElement('//*[@id="submit-button"]', 3, 10, driver).click()
    print("Login Operation Completed")
    return driver


def loginGWX_PROD(driverPath, AEM_URL, AEM_Username, AEM_Password):
    i = 0
    while i < 10:
        try:
            subprocess.call("TASKKILL /f  /IM  CHROME.EXE")
            sleep(1)
            subprocess.Popen([r'C:\Program Files (x86)\Google\Chrome\Application\chrome.exe', '--remote-debugging-port=9222', AEM_URL, '--incognito'])
            options = webdriver.ChromeOptions()
            options.add_experimental_option("debuggerAddress", "127.0.0.1:9222")
            driver = webdriver.Chrome(options=options, executable_path=driverPath)
            try:
                driver.maximize_window()
            except:
                pass
            # Sign in with Adobe Button Click
            text = "coral3-Button coral3-Button--block coral3-Button--primary"
            waitElement('//button[contains(@class, "' + text + '")]', 2, 15, driver).click()
            # Write E-mail Address
            waitElement('//*[@id="EmailPage-EmailField"]', 3, 10, driver).send_keys(AEM_Username)
            # Click Continue Button
            waitElement('//*[@data-id="EmailPage-ContinueButton"]', 3, 10, driver).click()
            sleep(15)
            waitElement('//*[@name="loginfmt"]', 3, 10, driver).send_keys(AEM_Username)
            text = 'idSIButton9'
            waitElement('//input[contains(@id, "' + text + '")]', 2, 15, driver).click()
            sleep(2)
            waitElement('//*[@name="passwd"]', 3, 10, driver).send_keys(AEM_Password)
            text = 'idSIButton9'
            waitElement('//input[contains(@id, "' + text + '")]', 2, 15, driver).click()
            print("Login Operation Completed")
            i = 10
        except:
            i = i + 1
            sleep(5)
            continue
    return driver


if __name__ == "__main__":

    driverPath = r'C:\Users\7000035179\Desktop\cip2\chromedriver.exe'
    AEM_URL = 'https://author-sonyglobalsolutions-stg65a.adobecqms.net/libs/granite/core/content/login.html?resource=%2F&$$login$$=%24%24login%24%24&j_reason=session_timed_out&j_reason_code=invalid_login'
    
    # Excel dosyasından kullanıcı adı ve şifreyi al
    credentials_path = r"X:\Sony Global Business Services\001 GBS Common\018 GBS RPA\Projects\RPA_Username & Password Doc..xlsx"
    credentials_df = pd.read_excel(credentials_path, header=None)

    # C11 ve D11 hücrelerinden kullanıcı adı ve şifreyi al
    AEM_Username = credentials_df.iloc[10, 2]  # C11 hücresindeki kullanıcı adı
    AEM_Password = credentials_df.iloc[10, 3]  # D11 hücresindeki şifre

    driver = loginGWX_PROD(driverPath, AEM_URL, AEM_Username, AEM_Password)
