import os
import time
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By

url = os.environ["STREAMLIT_APP_URL"]

options = Options()
options.add_argument("--headless")
options.add_argument("--no-sandbox")
options.add_argument("--disable-dev-shm-usage")

driver = webdriver.Chrome(options=options)
driver.get(url)
time.sleep(10)

# Se l'app è addormentata, clicca sul pulsante di risveglio
buttons = driver.find_elements(By.XPATH, "//button[contains(text(), 'Yes, get this app back up')]")
if buttons:
    buttons[0].click()
    time.sleep(30)

driver.quit()
