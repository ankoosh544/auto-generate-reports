#!/usr/bin/env python3
"""
Automate the two-step login (email → Continue → password → Continue)
and save the authenticated session cookies to cookies.pkl
"""

import os
import sys
import time
import pickle
from dotenv import load_dotenv
import requests

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

load_dotenv()

USERNAME = os.getenv("CODI_EMAIL")
PASSWORD = os.getenv("CODI_PASSWORD")
if not USERNAME or not PASSWORD:
    print("❌  Please set CODI_EMAIL and CODI_PASSWORD in your .env")
    sys.exit(1)

LOGIN_URL = "https://app.prd.mcal.codistica.xyz/log-in"

def get_authenticated_session():
    options = webdriver.ChromeOptions()
    # options.add_argument("--headless")

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=options
    )
    wait = WebDriverWait(driver, 15)

    try:
        driver.get(LOGIN_URL)

        # Step 1: email → Continue
        wait.until(EC.presence_of_element_located((By.NAME, "email"))).send_keys(USERNAME)
        wait.until(EC.element_to_be_clickable((By.XPATH, "//button[normalize-space()='Continue']"))).click()

        # Step 2: password → Continue
        wait.until(EC.presence_of_element_located((By.NAME, "password"))).send_keys(PASSWORD)
        wait.until(EC.element_to_be_clickable((By.XPATH, "//button[normalize-space()='Continue']"))).click()

        # Give React a moment to set cookies
        time.sleep(2)

        # Harvest cookies into a requests.Session
        session = requests.Session()
        for ck in driver.get_cookies():
            session.cookies.set(ck["name"], ck["value"], domain=ck.get("domain"))
        return session

    finally:
        driver.quit()

def save_cookies(session, filename="cookies.pkl"):
    with open(filename, "wb") as f:
        # Just pickle the CookieJar object
        pickle.dump(session.cookies, f)
    print(f"✅  Session cookies saved to {filename}")

if __name__ == "__main__":
    sess = get_authenticated_session()
    save_cookies(sess)
