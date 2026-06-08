import os
import unicodedata
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException, NoSuchElementException

def remove_accents(input_str: str) -> str:
    """Removes accents and normalizes a string."""
    if not input_str:
        return ""
    nfkd_form = unicodedata.normalize('NFKD', input_str)
    return u"".join([c for c in nfkd_form if not unicodedata.combining(c)])

def find_member_pdfs(base_month_dir: str, member_name: str = None) -> list[str]:
    """
    Searches for all PDFs inside the month folder.
    Returns a list of all PDF filenames.
    """
    if not os.path.exists(base_month_dir):
        return []
        
    matching_pdfs = []
    for item in os.listdir(base_month_dir):
        if item.lower().endswith('.pdf'):
            matching_pdfs.append(item)
                
    return matching_pdfs

def wait_for_element(driver, by, value, timeout=10, condition=EC.presence_of_element_located):
    """
    Helper to wait for an element.
    Returns the element if found, or raises TimeoutException.
    """
    return WebDriverWait(driver, timeout).until(condition((by, value)))

def wait_and_click(driver, by, value, timeout=10):
    """
    Waits for an element to be clickable and clicks it.
    """
    element = wait_for_element(driver, by, value, timeout, EC.element_to_be_clickable)
    element.click()
    return element

def wait_and_switch_to_frame(driver, frame_reference, timeout=10):
    """
    Waits for a frame to be available and switches to it.
    frame_reference can be an ID, name, or locator tuple (By.ID, "id").
    """
    return WebDriverWait(driver, timeout).until(EC.frame_to_be_available_and_switch_to_it(frame_reference))

def find_and_click_in_all_frames(driver, by, value):
    """
    Recursively searches all frames for the element. If found, clicks it and returns True.
    This avoids needing to know the exact iframe hierarchy of the SEI version.
    """
    # 1. Search in current context
    try:
        elements = driver.find_elements(by, value)
        for el in elements:
            if el.is_displayed():
                try:
                    # Tenta clique padrão do Selenium
                    el.click()
                except:
                    # Fallback robusto via JavaScript se o clique do Selenium for interceptado ou falhar
                    driver.execute_script("arguments[0].click();", el)
                return True
    except:
        pass
        
    # 2. Search in all child iframes
    frames = driver.find_elements(By.TAG_NAME, "iframe")
    for frame in frames:
        try:
            driver.switch_to.frame(frame)
            if find_and_click_in_all_frames(driver, by, value):
                return True
            driver.switch_to.parent_frame()
        except:
            try:
                driver.switch_to.parent_frame()
            except:
                pass
            continue
            
    return False
