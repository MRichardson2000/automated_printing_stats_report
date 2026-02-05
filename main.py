from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import win32com.client as win32
import pandas as pd
from pathlib import Path
import time
import os
import shutil
from glob import glob
from datetime import datetime


def click(wait, xpath, description):
    try:
        element = wait.until(EC.element_to_be_clickable((By.XPATH, xpath)))
        element.click()
        return element
    except Exception as e:
        raise RuntimeError(f"Failed while clicking: {description}") from e


def wait_for(wait, xpath, description):
    try:
        return wait.until(EC.presence_of_element_located((By.XPATH, xpath)))
    except Exception as e:
        raise RuntimeError(f"Failed while waiting for: {description}") from e


def extract_printing_stats():
    """Uses Selenium to automate opening the website, clicking reports, sample data and then export"""
    URL = "https://ecology.uk.uniflowonline.com"
    options = webdriver.ChromeOptions()
    options.add_argument("--start-maximized")
    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()), options=options
    )
    wait = WebDriverWait(driver, 60)
    try:
        driver.get(URL)
    except Exception as e:
        raise RuntimeError("Failed to load main URL") from e
    click(wait, "//*[@id='Main']/input", "Continue button")
    wait_for(wait, "//*[contains(@id,'verticalnavigation')]", "Navigation menu")
    time.sleep(3)
    click(
        wait,
        "//div[contains(@class,'main-item') and normalize-space()='Reports']",
        "Reports menu",
    )
    time.sleep(3)
    click(
        wait,
        "//div[contains(@class,'sub-item') and contains(., 'Sampling') and contains(., 'device')]",
        "Sampling by device",
    )
    wait_for(wait, "//div[contains(@class,'x-grid-item-container')]", "Grid container")
    time.sleep(2)
    click(wait, "//span[contains(text(),'Export')]", "Export button")
    time.sleep(2)


def move_file() -> str:
    """The file gets downloaded to the downloads folder so this moves it to the current working directory"""
    downloads = Path.home() / "Downloads"
    pattern = str(downloads / "Sampling_by_device_*")
    files: list[str] = glob(pattern)
    if not files:
        raise FileNotFoundError()
    newest = max(files, key=os.path.getmtime)
    base = os.path.basename(newest)  # type: ignore
    destination = os.path.join(os.getcwd(), base)
    shutil.move(newest, destination)  # type: ignore
    return str(destination)


def rename_file(file_path: str) -> str:
    """This gives it a friendly name for the stakeholder"""
    new_name = f"Printing_Stats{datetime.now().strftime('%Y-%m-%d')}.csv"
    new_path = Path.cwd() / new_name
    os.rename(file_path, new_path)
    return str(new_path)


def clean_and_overwrite_file(file_path: str) -> None:
    """We then strip out all other months because we're only interested in the current month"""
    df = pd.read_csv(file_path, parse_dates=[0], dayfirst=True)
    df.iloc[:, 0] = pd.to_datetime(df.iloc[:, 0], format="%d/%m/%Y, %H:%M:%S")
    today = datetime.now()
    df_this_month = df[
        (df.iloc[:, 0].dt.month == today.month) & (df.iloc[:, 0].dt.year == today.year)
    ]
    df_this_month.to_csv(file_path, index=False)


def send_to_stakeholder(
    file_path: str, stakeholder: str = "lara.clarkson@ecology.co.uk"
) -> None:
    """This sends the attachment to the stakeholder. Currently it's Lara but if this changes just
    change the argument passed in or overwrite when you call this function in the main"""
    outlook = win32.Dispatch("outlook.application")
    mail = outlook.CreateItem(0)
    mail.To = stakeholder
    mail.Subject = f"Printing stats - {datetime.now().strftime('%Y-%m-%d')}"
    mail.Body = """
    Hello, hope you're well.

    Please see attached for this months printing stats

    Marcus
    """
    mail.Attachments.Add(file_path)
    mail.Send()

def remove_csv(file_path: str) -> None:
    '''To clean things up we then remove the file so it can run again next month'''
    if os.path.exists(file_path):
        os.remove(file_path)


def main() -> None:
    extract_printing_stats()
    moved_file = move_file()
    renamed_file = rename_file(moved_file)
    clean_and_overwrite_file(renamed_file)
    send_to_stakeholder(renamed_file)
    remove_csv(renamed_file)



if __name__ == "__main__":
    main()
