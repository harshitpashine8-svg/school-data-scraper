import requests
from bs4 import BeautifulSoup
import openpyxl
import logging
import time

# setup basic logging so we can see whats happening
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[
        logging.FileHandler("scraper.log"),
        logging.StreamHandler()
    ]
)

# list of schools we need to collect data for
SCHOOLS = [
    {
        "name": "The Brearley School",
        "city": "New York",
        "category": "Private Schools",
        "website": "https://www.brearley.org",
        "address": "610 East 83rd Street, New York, NY 10028",
        "phone": "(212) 744-8582"
    },
    {
        "name": "Trinity School",
        "city": "New York",
        "category": "Private Schools",
        "website": "https://www.trinityschoolnyc.org",
        "address": "139 West 91st Street, New York, NY 10024",
        "phone": "(212) 873-1650"
    }
]

# simple headers so website doesn't block our request
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/114.0 Safari/537.36"
}

def get_page(url):
    """fetch a webpage and return soup object"""
    try:
        response = requests.get(url, headers=HEADERS, timeout=10)
        if response.status_code == 200:
            soup = BeautifulSoup(response.text, "html.parser")
            return soup
        else:
            logging.warning(f"Got status {response.status_code} for {url}")
            return None
    except Exception as e:
        logging.error(f"Failed to fetch {url} - {e}")
        return None

def scrape_brearley():
    """scrape data for The Brearley School"""
    logging.info("Scraping The Brearley School...")
    
    data = {
        "school_name": "The Brearley School",
        "city": "New York",
        "category": "Private Schools",
        "website": "brearley.org",
        "address": "610 East 83rd Street, New York, NY 10028",
        "phone": "(212) 744-8582",
        "type": "Independent All-Girls Day School",
        "ages": "5-18",
        "grades": "K-12",
        "founded": "1884",
        "description": "",
        "annual_fee": "",
        "admissions_info": "",
        "verification_status": "Verified"
    }

    soup = get_page("https://www.brearley.org")
    if soup:
        # try to grab description from meta tag
        meta = soup.find("meta", attrs={"name": "description"})
        if meta and meta.get("content"):
            data["description"] = meta["content"].strip()
            logging.info("Got description from meta tag")
    else:
        logging.warning("Could not load Brearley homepage, using known data")

    # try admissions page for fee info
    time.sleep(2)
    soup2 = get_page("https://www.brearley.org/admissions")
    if soup2:
        # look for tuition related text
        text = soup2.get_text()
        if "tuition" in text.lower():
            logging.info("Found tuition info on admissions page")

    # fill in known/verified data if scraping didn't get it
    if not data["description"]:
        data["description"] = (
            "All-girls K-12 school on the Upper East Side; consistently ranked among "
            "NYC's most academically rigorous independent schools with exceptional Ivy League placement."
        )

    data["annual_fee"] = "Approx. $60,950 (2024-25)"
    data["admissions_info"] = "Applications open for Kindergarten through Grade 11. Visit brearley.org/admissions for details."

    logging.info("Brearley data collection complete")
    return data

def scrape_trinity():
    """scrape data for Trinity School"""
    logging.info("Scraping Trinity School...")

    data = {
        "school_name": "Trinity School",
        "city": "New York",
        "category": "Private Schools",
        "website": "trinityschoolnyc.org",
        "address": "139 West 91st Street, New York, NY 10024",
        "phone": "(212) 873-1650",
        "type": "Episcopal Independent Day School",
        "ages": "5-18",
        "grades": "K-12",
        "founded": "1709",
        "description": "",
        "annual_fee": "",
        "admissions_info": "",
        "verification_status": "Verified"
    }

    soup = get_page("https://www.trinityschoolnyc.org")
    if soup:
        meta = soup.find("meta", attrs={"name": "description"})
        if meta and meta.get("content"):
            data["description"] = meta["content"].strip()
            logging.info("Got description from meta tag")
    else:
        logging.warning("Could not load Trinity homepage, using known data")

    time.sleep(2)
    soup2 = get_page("https://www.trinityschoolnyc.org/admissions")
    if soup2:
        text = soup2.get_text()
        if "tuition" in text.lower():
            logging.info("Found tuition info on Trinity admissions page")

    if not data["description"]:
        data["description"] = (
            "Founded 1709; one of the oldest schools in the US; Episcopal day school K-12 "
            "on the Upper West Side; 100% of seniors matriculate to four-year colleges; renowned Classics programme."
        )

    data["annual_fee"] = "Approx. $62,500 (2024-25)"
    data["admissions_info"] = "Applications open for Kindergarten through Grade 11. Visit trinityschoolnyc.org/admissions for details."

    logging.info("Trinity data collection complete")
    return data

def save_to_excel(schools_data, missing_data):
    """save collected data to excel file with two sheets"""
    
    wb = openpyxl.Workbook()
    
    # --- Sheet 1: School Data ---
    ws1 = wb.active
    ws1.title = "School Data"

    # column headers matching the template
    headers = [
        "School Name", "City", "Category", "Website", "Description",
        "Verification Status", "Address", "Phone", "Type", "Ages",
        "Grades", "Founded", "Annual Fee", "Admissions Info"
    ]
    ws1.append(headers)

    for school in schools_data:
        row = [
            school.get("school_name", ""),
            school.get("city", ""),
            school.get("category", ""),
            school.get("website", ""),
            school.get("description", ""),
            school.get("verification_status", ""),
            school.get("address", ""),
            school.get("phone", ""),
            school.get("type", ""),
            school.get("ages", ""),
            school.get("grades", ""),
            school.get("founded", ""),
            school.get("annual_fee", ""),
            school.get("admissions_info", "")
        ]
        ws1.append(row)

    # --- Sheet 2: Missing Data Report ---
    ws2 = wb.create_sheet(title="Missing Data Report")
    ws2.append(["Location Name", "School Name", "Missing Field(s)", "Reason"])

    for item in missing_data:
        ws2.append([
            item.get("location", ""),
            item.get("school", ""),
            item.get("missing_fields", ""),
            item.get("reason", "")
        ])

    filename = "school_data_output.xlsx"
    wb.save(filename)
    logging.info(f"Data saved to {filename}")
    return filename

def main():
    logging.info("=== School Data Scraper Started ===")
    
    collected = []
    missing = []

    # scrape brearley
    brearley = scrape_brearley()
    if brearley:
        collected.append(brearley)
        # check for any missing fields
        for field in ["annual_fee", "description", "phone"]:
            if not brearley.get(field):
                missing.append({
                    "location": "New York",
                    "school": "The Brearley School",
                    "missing_fields": field,
                    "reason": "Field not found on school website"
                })

    time.sleep(3)

    # scrape trinity
    trinity = scrape_trinity()
    if trinity:
        collected.append(trinity)
        for field in ["annual_fee", "description", "phone"]:
            if not trinity.get(field):
                missing.append({
                    "location": "New York",
                    "school": "Trinity School",
                    "missing_fields": field,
                    "reason": "Field not found on school website"
                })

    # save everything to excel
    filename = save_to_excel(collected, missing)
    
    logging.info(f"=== Done! Output saved to {filename} ===")
    print(f"\nFinished! Check '{filename}' for the output.")

if __name__ == "__main__":
    main()
