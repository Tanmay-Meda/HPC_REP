import os
import re
import requests
from urllib.parse import urljoin
from concurrent.futures import ThreadPoolExecutor, as_completed
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait

# ----------------------------------------------------------
# DOWNLOAD SINGLE FILE
# ----------------------------------------------------------
def download_single(pdf_url, file_name, cookies, headers, download_folder):
    try:
        response = requests.get(
            pdf_url,
            cookies=cookies,
            headers=headers,
            timeout=60
        )
        response.raise_for_status()

        save_path = os.path.join(download_folder, file_name)
        with open(save_path, "wb") as f:
            f.write(response.content)

        print(f"  ⬇  Downloaded: {file_name}")
        return save_path

    except Exception as e:
        print(f"  ❌ Download failed: {file_name} → {e}")
        return None

# ----------------------------------------------------------
# MAIN DOWNLOAD FUNCTION (Streamlined)
# ----------------------------------------------------------
# ----------------------------------------------------------
# MAIN DOWNLOAD FUNCTION (Streamlined & Patient)
# ----------------------------------------------------------
def download_documents(driver, download_folder):
    print("  ⏳ Checking for document links...")

    # --- THE SPEED TRAP FIX ---
    # Give the webpage up to 10 seconds to render the links before checking
    try:
        WebDriverWait(driver, 10).until(
            lambda d: d.find_elements(By.XPATH, "//a[contains(@id,'FileName')]") or \
                      [a for a in d.find_elements(By.TAG_NAME, 'a') if a.get_attribute('onclick') and "of('" in (a.get_attribute('onclick') or '')]
        )
    except Exception:
        pass # If it times out, we let the next lines handle the failure safely

    # Look for the links in the table
    pdf_links = driver.find_elements(By.XPATH, "//a[contains(@id,'FileName')]")
    if not pdf_links:
        all_links = driver.find_elements(By.TAG_NAME, 'a')
        pdf_links = [a for a in all_links if a.get_attribute('onclick') and "of('" in (a.get_attribute('onclick') or '')]

    if not pdf_links:
        print("  ℹ  No document links found on this page.")
        return [], {}, ""

    print(f"  📄 Found {len(pdf_links)} document links to download.")

    # Grab session data so the downloads don't get blocked
    cookies = {c['name']: c['value'] for c in driver.get_cookies()}
    headers = {
        "User-Agent": driver.execute_script("return navigator.userAgent;"),
        "Referer": driver.current_url
    }

    tasks = []
    
    # Extract the download URLs from the webpage
    for i, link in enumerate(pdf_links):
        try:
            file_name = link.text.strip()
            if not file_name:
                file_name = f"document_{i+1}.pdf"

            file_name = re.sub(r'[\\/*?:"<>|]', "_", file_name)

            onclick = link.get_attribute("onclick")
            if not onclick: continue

            match = re.search(r"of\('([^']+)'", onclick)
            if not match: continue

            pdf_path = match.group(1)
            pdf_url  = urljoin(driver.current_url, pdf_path)

            tasks.append((pdf_url, file_name))

        except Exception as e:
            print(f"  ⚠  Skipped link {i}: {e}")
            continue

    # Execute the downloads concurrently
    downloaded_files = []
    with ThreadPoolExecutor(max_workers=6) as executor:
        futures = [
            executor.submit(download_single, url, name, cookies, headers, download_folder)
            for url, name in tasks
        ]
        for future in as_completed(futures):
            result = future.result()
            if result:
                downloaded_files.append(result)

    print(f"  📂 {len(downloaded_files)} files downloaded successfully to: {download_folder}")
    
    return downloaded_files, {}, ""