import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select

def read_credentials(file_path):
    df = pd.read_excel(file_path, dtype=str)
    df.columns = df.columns.str.strip()
    df['CUIT'] = df['CUIT'].astype(str).str.replace(r'\D', '', regex=True)
    df['ARBA'] = df['ARBA'].fillna("").astype(str).str.strip()

    print("Extracted Credentials:", df[['CUIT', 'ARBA']].to_dict(orient="records")) 
    return list(zip(df['CUIT'], df['ARBA']))


def initialize_driver():
    driver = webdriver.Chrome()
    return driver

def login(driver, username, password):
    driver.get("https://sso.arba.gov.ar/Login/login?service=https%3A//www.arba.gov.ar/Gestionar/PanelAutogestion.asp")
    WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.ID, "CUIT")))
    driver.find_element(By.ID, "CUIT").send_keys(username)
    driver.find_element(By.ID, "clave_Cuit").send_keys(password)
    driver.find_element(By.ID, "clave_Cuit").send_keys(Keys.RETURN)
    WebDriverWait(driver, 10).until(EC.url_contains("PanelAutogestion.asp"))

def navigate_to_first_option(driver):
    driver.get("https://app.arba.gov.ar/IBPresentaciones/welcome.do")
    WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.ID, "cmenu")))
    
    consultations_menu = driver.find_element(By.XPATH, "//ul[@id='cmenu']/li[2]")
    consultations_menu.click()
    
    WebDriverWait(driver, 10).until(EC.visibility_of_element_located((By.XPATH, "//ul[@id='cmenu']/li[2]//ul[@class='children']")))
    
    first_option = driver.find_element(By.XPATH, "//ul[@id='cmenu']/li[2]//ul[@class='children']/li[1]/a")
    first_option.click()

def click_second_tab(driver):
    second_tab = driver.find_element(By.XPATH, "//li[@aria-controls='tabs-2']")
    second_tab.click()

def scrape_data(driver, year, month):
    WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.ID, "anioMensualDesde")))

    select_year_since = Select(driver.find_element(By.ID, "anioMensualDesde"))
    select_year_since.select_by_value(str(year))

    select_month_since = Select(driver.find_element(By.ID, "mesDesde"))
    select_month_since.select_by_value(str(month))

    select_year_until = Select(driver.find_element(By.ID, "anioMensualHasta"))
    select_year_until.select_by_value(str(year))

    select_month_until = Select(driver.find_element(By.ID, "mesHasta"))
    select_month_until.select_by_value(str(month))

    driver.find_element(By.NAME, "buscar").click()

    try:
        WebDriverWait(driver, 5).until(EC.presence_of_element_located((By.CLASS_NAME, "iconoEditar")))
        driver.find_element(By.CLASS_NAME, "iconoEditar").click()
    except Exception:
        print(f"Skipping month {month}: No results found.")
        return None
    
    WebDriverWait(driver, 10).until(EC.visibility_of_element_located((By.XPATH, "//div[@class='ui-dialog-buttonset']//button[contains(@class, 'ui-button')]")))
    aceptar_button = driver.find_element(By.XPATH, "//div[@class='ui-dialog-buttonset']//button[contains(@class, 'ui-button')]")
    aceptar_button.click()

    data = {
        'Month': month,
        'Gravados': driver.find_element(By.ID, "importeGravados").text,
        'No gravados': driver.find_element(By.ID, "valorImpNoGrav").text,
        'Exentos/Gravados Tasa 0 %': driver.find_element(By.ID, "valorImpExento").text,
        'Deducciones declaradas por los agentes': driver.find_element(By.ID, "valorDeducAgentes").text,
        'Deducciones declaradas por el contribuyente': driver.find_element(By.ID, "valorDeducContri").text,
        'Compensaciones': driver.find_element(By.ID, "valorCompensaciones").text,
        'Impuesto determinado de período': driver.find_element(By.ID, "valorImpDetTotal").text,
        'Monto imponible declarado total': driver.find_element(By.ID, "valorImpDeclaTot").text,
    }

    return data

def logout(driver):
    driver.get("https://app.arba.gov.ar/IBPresentaciones/welcome.do")
    logout_button = driver.find_element(By.XPATH, "//td[contains(@class, 'textoEncabezado')]/a")
    logout_button.click()

def main():
    credentials = read_credentials('Input_arba.xlsx')
    driver = initialize_driver()

    print("Please set up your VPN profile and press Enter when ready...")
    input()

    for i, (username, password) in enumerate(credentials):
        print(f"Processing user {i+1}: {username}")
        login(driver, username, password)
        all_data = []

        for month in range(1, 13):  
            print(f"Scraping data for month {month}...")
            driver.get("https://app.arba.gov.ar/IBPresentaciones/welcome.do") 
            WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.ID, "cmenu")))  

            navigate_to_first_option(driver)  
            click_second_tab(driver) 

            data = scrape_data(driver, 2024, month)  
            if data:
                all_data.append(data)

        if all_data:
            df = pd.DataFrame(all_data)
            df.to_excel(f'user_{i+1}_{username}_all_months.xlsx', index=False)

        logout(driver)
        print(f"Logged out user {i+1}: {username}")

    driver.quit()

if __name__ == "__main__":
    main()