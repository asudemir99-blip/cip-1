import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from time import sleep
import time
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.microsoft import EdgeChromiumDriverManager
from selenium.webdriver.edge.service import Service
from selenium.common.exceptions import NoSuchElementException, TimeoutException, ElementNotInteractableException

def waitElement(xPath, waitTime, waitNumber, driver):
    try:
        element = WebDriverWait(driver, waitTime * waitNumber).until(
            EC.presence_of_element_located((By.XPATH, xPath))
        )
        WebDriverWait(driver, waitTime * waitNumber).until(
            EC.element_to_be_clickable((By.XPATH, xPath))
        )
        return element
    except TimeoutException:
        raise Exception(f"Element not found or not clickable: {xPath}")
    
def closeButtonCheck(driver):
    try:
        close_button = WebDriverWait(driver, 3).until(
            EC.presence_of_element_located((By.XPATH, '//span[@class="css-178ag6o" and text()="Close"]'))
        )
        close_button.click()
        print('"Close" button was found and clicked.')
    except (TimeoutException, NoSuchElementException):
        print('"Close" button not found')

#2 - step verification
def mfaCheck(driver):
    try:
        mfaXpath = '//*[@id="mfa-promote-dismiss"]/span'  # Pop-up'ın XPATH'ini belirt
        mfaXpath = WebDriverWait(driver, 3).until(EC.presence_of_element_located((By.XPATH, mfaXpath)))
        mfaXpath.click()
        print("2 step verification is skipped")
    except (TimeoutException, NoSuchElementException):
        print("There is no verification continue...")

# Main automation function
def main():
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
    driver.maximize_window()

    # Excel dosyasından kullanıcı adı ve şifreyi al
    credentials_path = r"X:\Sony Global Business Services\001 GBS Common\018 GBS RPA\Projects\RPA_Username & Password Doc..xlsx"
    credentials_df = pd.read_excel(credentials_path, header=None)

    # C11 ve D11 hücrelerinden kullanıcı adı ve şifreyi al
    AEM_Username = credentials_df.iloc[10, 2]  # C11 hücresindeki kullanıcı adı
    AEM_Password = credentials_df.iloc[10, 3]  # D11 hücresindeki şifre

    excel_file_path = r"C:\GBSProjects\CIP-1\all_urls_output_with_status.xlsx"
    df = pd.read_excel(excel_file_path)

    AEM_URL = 'https://gwt-platform.atlassian.net/jira/software/projects/GOLIVE/boards/233'
    
    driver.get(AEM_URL)

    # waitElement('//*[@id="username"]', 3, 10, driver).send_keys(AEM_Username)
    #waitElement('//*[@id="username-uid1"]', 3, 10, driver).send_keys(AEM_Username)
    username_input = WebDriverWait(driver, 10).until(
    EC.presence_of_element_located((By.XPATH, '//input[@type="email" and @placeholder="Enter your email"]'))
)
    username_input.send_keys(AEM_Username)
    waitElement('//*[@id="login-submit"]/span', 3, 10, driver).click()
    time.sleep(5)
    waitElement('//*[@id="password"]', 3, 10, driver).send_keys(AEM_Password)
    time.sleep(5)
    waitElement('//*[@id="login-submit"]/span', 3, 10, driver).click()

    print("Login is completed.")
    sleep(10)

    closeButtonCheck(driver)
    mfaCheck(driver)

    # "Create" button is found
    try:
        button_xpath = '//span[@class="_k48p1wq8" and text()="Create"]'
        create_button = WebDriverWait(driver, 5).until(EC.element_to_be_clickable((By.XPATH, button_xpath)))
        # create_button.click()
        print("Create button is found.")
    except (TimeoutException, NoSuchElementException):
        print("Create button could not find and go back...")
        driver.back()
        driver.back()

    # Excel operation
    for index, row in df.iterrows():
        product_name = row['Ürün']
        description = row['Description']
        mail = row['Mail']

        createButtonXpath = '//span[@class="_k48p1wq8" and text()="Create"]'
        create_button = driver.find_element(By.XPATH, createButtonXpath)
        create_button.click()

        summaryXpath = '//*[@id="summary-field"]'
        waitElement(summaryXpath, 3, 10, driver).send_keys(product_name + " BAU GO-Live Request")

        descriptionXpath = '//*[@id="ak-editor-textarea"]/p'
        waitElement(descriptionXpath, 3, 10, driver).send_keys(str(description))

        class_name = "fabric-user-picker__input-container"
        element = driver.find_element(By.CLASS_NAME, class_name)
        element.click()

        assigneButton = '//*[@id="assignee-field"]'
        elementAssigne = waitElement(assigneButton, 3, 10, driver)
        elementAssigne.send_keys(str(mail))
        time.sleep(3)
        elementAssigne.send_keys(Keys.ENTER)
        time.sleep(10)

        #create_button_xpath = '//button[contains(@class, "css-1jk3zmn") and .//span[text()="Create"]]'

        # create_button_xpath = '//button[contains(@class, "css-178ag6o) and .//span[text()="Create"]]'
        # waitElement(create_button_xpath, 3, 10, driver).click()
        # create_button_xpath = '//*[@id="jira"]/div[19]/div[3]/div/div[2]/div/div/section/div[3]/button/span'
        create_button_xpath = "//button[@form='issue-create.ui.modal.create-form' and @type='submit']"
        element = driver.find_element(By.XPATH, create_button_xpath)
        element.click()


        print(f"{index + 1}. rows are completed.")
        time.sleep(5)

    driver.quit()

if __name__ == "__main__":
    main()
