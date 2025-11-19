import time
import os
import pandas as pd
import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException


PROGRESS_FILE = "last_page.txt"

def load_last_page():
    if os.path.exists(PROGRESS_FILE):
        try:
            with open(PROGRESS_FILE, "r") as f:
                return int(f.read().strip())
        except:
            return 1
    return 1

def save_last_page(page_number):
    with open(PROGRESS_FILE, "w") as f:
        f.write(str(page_number))


# ---------- CONFIG ----------
OUTPUT_FILE = "contactout_profiles_talent.xlsx"
PAGES = 100
SEARCH_URL = "https://contactout.com/dashboard/search?location=Pune%2C%20Maharashtra%2C%20India&page=1&title=Talent%20Acquisition%20Specialist&utm_content=home&utm_source=landing_page"

# ---------- DRIVER SETUP ----------
def new_driver():
    options = uc.ChromeOptions()
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--start-maximized")

    user_data_dir = os.path.abspath("chrome_profile")
    if not os.path.exists(user_data_dir):
        os.makedirs(user_data_dir)
        print(" Created new Chrome profile directory.")
    else:
        print(" Reusing existing Chrome profile.")

    options.add_argument(f"--user-data-dir={user_data_dir}")
    driver = uc.Chrome(version_main=141, options=options)
    return driver

# ---------- HELPERS ----------
def wait_for_profiles(driver, timeout=30):
    xpaths = [
        "//span[contains(@class,'text-base')]",
        "//img[@alt='avatar']",
        "//a[@data-testid='linkedin-link']",
        "//span[contains(@class,'font-semibold')]",
        "//div[contains(@class,'css') and .//span]"
    ]

    for xp in xpaths:
        try:
            WebDriverWait(driver, timeout).until(
                EC.presence_of_all_elements_located((By.XPATH, xp))
            )
            print(f" Matched profile elements using: {xp}")
            return
        except:
            continue

    raise TimeoutException(" Could not detect any profile card elements.")

def scroll_and_load(driver):
    last_height = driver.execute_script("return document.body.scrollHeight")
    for _ in range(5):
        driver.execute_script("window.scrollBy(0, document.body.scrollHeight/4);")
        time.sleep(2)

    new_height = driver.execute_script("return document.body.scrollHeight")
    if new_height == last_height:
        print(" All profiles loaded.")

def expand_more_sections(driver):
    try:
        more_buttons = driver.find_elements(By.XPATH, "//button[@aria-label='profile-card-more']")
        if more_buttons:
            print(f"↪ Found {len(more_buttons)} '..more' buttons. Expanding...")

        for btn in more_buttons:
            try:
                driver.execute_script("arguments[0].scrollIntoView(true);", btn)
                time.sleep(0.3)
                driver.execute_script("arguments[0].click();", btn)
                time.sleep(0.7)
            except:
                print(" Could not click a '..more' button.")
    except Exception as e:
        print(f" expand_more_sections() failed: {e}")

# ---------- PROFILE EXTRACTION ----------
def extract_profiles(driver):
    profiles = []

    cards_xpath = "//div[contains(@class,'css') and .//span[contains(@class,'font-semibold')]]"
    total_cards = len(driver.find_elements(By.XPATH, cards_xpath))

    for i in range(1, total_cards + 1):
        card_xpath = f"({cards_xpath})[{i}]"

        try:
            card = driver.find_element(By.XPATH, card_xpath)
        except:
            time.sleep(0.3)
            card = driver.find_element(By.XPATH, card_xpath)

        def safe_find(xpath):
            try:
                return card.find_element(By.XPATH, xpath).text.strip()
            except:
                return ""

        # BASIC FIELDS
        name = safe_find(".//span[contains(@class,'font-semibold')]")
        location = safe_find(".//div[contains(@class,'text-xs')]")

        # NAME SPLIT
        firstname = ""
        lastname = ""
        if name:
            parts = name.split()
            firstname = parts[0]
            lastname = " ".join(parts[1:]) if len(parts) > 1 else ""

        # LOCATION SPLIT
        city = ""
        state = ""
        country = ""
        if location:
            loc_parts = [p.strip() for p in location.split(",")]
            if len(loc_parts) >= 1:
                city = loc_parts[0]
            if len(loc_parts) >= 2:
                state = loc_parts[1]
            if len(loc_parts) >= 3:
                country = loc_parts[2]

        # CURRENT JOB ROLE
        try:
            strongs = card.find_elements(
                By.XPATH,
                ".//span[contains(@class,'text-sm') and contains(@class,'font-normal')]//strong"
            )
            current_job_role = " ".join([s.text.strip() for s in strongs])
        except:
            current_job_role = ""

        # PROFILE PIC
        try:
            img_elem = card.find_element(By.XPATH, ".//img[@alt='avatar']")
            profile_pic = img_elem.get_attribute("src")
        except:
            profile_pic = ""

        # LINKEDIN
        try:
            linkedin_elem = card.find_element(
                By.XPATH, ".//a[@data-testid='linkedin-link']"
            )
            linkedin_link = linkedin_elem.get_attribute("href")
        except:
            linkedin_link = ""

        # CLICK MORE
        try:
            more_btn = card.find_element(By.XPATH, ".//button[@aria-label='profile-card-more']")
            driver.execute_script("arguments[0].click();", more_btn)
            time.sleep(0.4)
        except:
            pass

        try:
            card = driver.find_element(By.XPATH, card_xpath)
        except:
            pass

        # JOB TITLES
        job_entries = []

        try:
            job_elems = card.find_elements(
                By.XPATH,
                ".//span[contains(@class,'text-sm') and contains(@class,'font-normal')]"
            )
            for elem in job_elems:
                text = elem.text.strip()
                if text:
                    job_entries.append(text)
        except:
            pass

        job_entries = list(dict.fromkeys(job_entries))
        
        # Normalize entries 
        clean_jobs = []
        for entry in job_entries:
            entry = entry.replace("–", "-").strip()
            if " at " in entry.lower() and " in " in entry.lower():
                 clean_jobs.append(entry)
                 
        clean_jobs = clean_jobs[:6] 
        
        # Prepare empty dictionary for 6 job titles
        job_data = {}
        for i in range(1, 7):
            job_data[f"Jobrole{i}"] = ""
            job_data[f"Jobname{i}"] = ""
            job_data[f"Jobstart{i}"] = ""
            job_data[f"Jobend{i}"] = ""
        
        # Function to split job entry into role, company, start/end years
        def split_job(entry):
            try:
                # job role
                 role_part, after_at = entry.split(" at ", 1)
                 jobrole = role_part.strip()
                 
                 # company + years section
                 if " in " in after_at:
                     company_part, year_part = after_at.split(" in ", 1)
                 else:
                     company_part = after_at
                     year_part = ""
                 jobname = company_part.strip()
                 
                 # Extract years
                 jobstart = ""
                 jobend = ""
                 if "-" in year_part:
                     yrs = year_part.split("-")
                     if len(yrs) == 2:
                         jobstart = yrs[0].strip()
                         jobend = yrs[1].strip()
                 return jobrole, jobname, jobstart, jobend
            except:
                return "", "", "", ""
        # Fill extracted job rows
        for idx, entry in enumerate(clean_jobs, start=1):
            role, company, start, end = split_job(entry)
            job_data[f"Jobrole{idx}"] = role
            job_data[f"Jobname{idx}"] = company
            job_data[f"Jobstart{idx}"] = start
            job_data[f"Jobend{idx}"] = end                     
                   

        # EDUCATION
        education_entries = []
        try:
            edu_elems = card.find_elements(
                By.XPATH,
                ".//div[contains(@class,'css-1o52pgu')]//span[contains(@class,'text-sm') and contains(@class,'text-gray-900')]"
            )
            for elem in edu_elems:
                text = elem.text.strip()
                if (
                    " at " in text.lower()
                    and any(k in text.lower() for k in [
                        "bachelor", "master", "mca", "bca", "btech",
                        "b.sc", "msc", "bsc", "diploma", "polytechnic",
                        "engineering", "university", "institute",
                        "academy", "school", "college"
                    ])
                    and any(y in text for y in ["201", "202"])
                ):
                    education_entries.append(text)
        except:
            pass

        education_entries = list(dict.fromkeys(education_entries))[:5]

        def split_education(entry):
            eduname = ""
            eduschool = ""
            edustart = ""
            eduend = ""

            if " at " in entry.lower():
                parts = entry.split(" at ")
                eduname = parts[0].strip()
                
                if " in " in parts[1]:
                    school_part, year_part = parts[1].split(" in ", 1)
                    eduschool = school_part.strip()
                    
                    years = year_part.replace("–", "-").split("-")
                    if len(years) == 2:
                        edustart = years[0].strip()
                        eduend = years[1].strip()
                                   
                    
            return eduname, eduschool, edustart, eduend
        # Prepare dictionary for 5 rows 
        edu_data = {}
        for i in range(1, 6):
            edu_data[f"Eduname{i}"] = ""
            edu_data[f"EduSchool{i}"] = ""
            edu_data[f"Edustart{i}"] = ""
            edu_data[f"Eduend{i}"] = ""
             
    
        
        # Fill extracted rows
        for idx, entry in enumerate(education_entries, start=1):
            eduname, school, start, end = split_education(entry)
            edu_data[f"Eduname{idx}"] = eduname
            edu_data[f"EduSchool{idx}"] = school
            edu_data[f"Edustart{idx}"] = start
            edu_data[f"Eduend{idx}"] = end                  


        # SKILLS
        skills = []
        try:
            skill_items = card.find_elements(
                By.XPATH,
                ".//span[contains(@class,'text-sm') and contains(@class,'text-gray-900')]"
            )
            for s in skill_items:
                text = s.text.strip().replace(",", "")
                if text and len(text) < 40:
                    skills.append(text)
        except:
            pass
        
        
        # FACEBOOK
        try:
            facebook_elem = card.find_element(
            By.XPATH, ".//a[contains(@data-tip,'Search Facebook Profile')]"
        )
            facebook_link = facebook_elem.get_attribute("href")
        except:
            facebook_link = ""

        # GITHUB
        try:
            github_elem = card.find_element(
            By.XPATH, ".//a[contains(@data-tip,'Search Github Profile')]"
        )
            github_link = github_elem.get_attribute("href")
        except:
            github_link = ""

        # TWITTER
        try:
            twitter_elem = card.find_element(
            By.XPATH, ".//a[contains(@data-tip,'Search Twitter Profile')]"
        )
            twitter_link = twitter_elem.get_attribute("href")
        except:
            twitter_link = ""


        # FINAL DATA ROW
        row = {
            "Firstname": firstname,
            "Lastname": lastname,
            "City": city,
            "State": state,
            "Country": country,
            "Profile_picture": profile_pic,
            "Linkedin": linkedin_link,
            "Facebook": facebook_link,
            "Github": github_link,
            "Twitter": twitter_link,
            "Skills": ", ".join(skills),
            "Current_job_role": current_job_role,
            
        }

        row.update(job_data)
        row.update(edu_data)
        profiles.append(row)

    return profiles

# ---------- SCRAPER ----------
def scrape_profiles():
    driver = new_driver()
    all_data = []

    try:
        print(" Opening ContactOut search page...")
        driver.get(SEARCH_URL)
        print(" Log in manually once if needed.")
        time.sleep(10)

        wait_for_profiles(driver)
        print(" Profiles loaded!")

        start_page = load_last_page()
        print(f"\n Last saved page: {start_page}")

        choice = input(" Continue from last page? (y/n): ").strip().lower()

        if choice != "y":
            print(" Starting from Page 1...")
            start_page = 1
        else:
            print(f" Resuming from Page {start_page}...")

        for page_num in range(start_page, PAGES + 1):

            print(f"\n Scraping Page {page_num}...")
            scroll_and_load(driver)
            time.sleep(3)

            profiles_data = extract_profiles(driver)

            if profiles_data:
                df = pd.DataFrame(profiles_data)

                if os.path.exists(OUTPUT_FILE):
                    old_df = pd.read_excel(OUTPUT_FILE)
                    final_df = pd.concat([old_df, df], ignore_index=True)
                    final_df.drop_duplicates(subset=["Linkedin"], keep="first", inplace=True)
                    final_df.to_excel(OUTPUT_FILE, index=False)
                else:
                    df.to_excel(OUTPUT_FILE, index=False)

                print(f" Saved page {page_num} ({len(df)} profiles)")
                save_last_page(page_num)

            else:
                print(f" Page {page_num} had no profiles.")

            # ---------- PAGINATION ----------
            try:
                next_btn = WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located(
                        (By.XPATH, "(//div[@data-testid='search-pagination']//button)[last()]")
                    )
                )

                classes = next_btn.get_attribute("class") or ""
                if "pointer-events-none" in classes or "text-gray-300" in classes:
                    print(" Next button disabled — LAST PAGE reached.")
                    break

                driver.execute_script("arguments[0].scrollIntoView(true);", next_btn)
                time.sleep(1)
                driver.execute_script("arguments[0].click();", next_btn)
                print(" Next page clicked.")
                time.sleep(5)
                wait_for_profiles(driver)

            except Exception as e:
                print(f" Pagination failed: {e}")
                print(" Saving final page before stopping...")
                save_last_page(page_num)
                break

    finally:
        driver.quit()

# ---------- RUN ----------
if __name__ == "__main__":
    scrape_profiles()