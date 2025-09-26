"""
scrape_jobs.py
Scrapes Microsoft job listings and saves to Excel.
"""

import requests
from bs4 import BeautifulSoup
import pandas as pd
import time
import random
from urllib.parse import urljoin

# ---------- CONFIG ----------
CONFIG = {
    "company_name": "Microsoft",
    "start_url": "https://careers.microsoft.com/us/en/search-results?keywords=&location=united-states",
    "base_url": "https://careers.microsoft.com",
    "job_card_selector": "div.job-tile",           # container for each job card
    "title_selector": "a.job-title-link",          # job title link
    "location_selector": "span.job-location",     # location text
    "experience_selector": None,                  # optional, Microsoft page doesn't show directly
    "skills_selector": None,                      # optional
    "salary_selector": None,                      # optional
    "job_url_selector": "a.job-title-link",       # link to job details
    "job_description_selector": "div.job-description",  # description container on detail page
    "next_page_selector": "a.pagination-next",   # pagination "Next" button
    "request_delay_min": 1.0,
    "request_delay_max": 2.0,
    "max_pages": 5
}
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/140 Safari/537.36"
}

# ---------- FUNCTIONS ----------
def fetch_soup(url):
    resp = requests.get(url, headers=HEADERS, timeout=20)
    resp.raise_for_status()
    return BeautifulSoup(resp.text, "lxml")

def safe_text(el):
    if not el:
        return ""
    return " ".join(el.get_text(separator=" ", strip=True).split())

def extract_job_from_card(card, config):
    def sel(s):
        return card.select_one(s) if s else None

    title_el = sel(config["title_selector"])
    title = safe_text(title_el) or ""

    location_el = sel(config.get("location_selector"))
    location = safe_text(location_el) or ""

    experience_el = sel(config.get("experience_selector"))
    experience = safe_text(experience_el) if experience_el else ""

    skills_el = sel(config.get("skills_selector"))
    skills = safe_text(skills_el) if skills_el else ""

    salary_el = sel(config.get("salary_selector"))
    salary = safe_text(salary_el) if salary_el else ""

    url_el = sel(config["job_url_selector"])
    job_url = ""
    if url_el and url_el.has_attr("href"):
        job_url = urljoin(config["base_url"], url_el["href"])

    return {
        "JobTitle": title,
        "Location": location,
        "ExperienceRequired": experience,
        "SkillsRequired": skills,
        "Salary": salary,
        "JobURL": job_url,
        "JobDescriptionSummary": ""  # will fetch from detail page
    }

def fetch_job_description_summary(job_url, config, max_chars=400):
    if not job_url:
        return ""
    try:
        soup = fetch_soup(job_url)
        desc_el = soup.select_one(config.get("job_description_selector"))
        if not desc_el:
            p = soup.find("p")
            text = safe_text(p) if p else ""
        else:
            p = desc_el.find("p")
            text = safe_text(p) if p else safe_text(desc_el)
        if len(text) <= max_chars:
            return text
        else:
            trimmed = text[:max_chars].rsplit(" ", 1)[0]
            return trimmed + "..."
    except Exception as e:
        print(f"Warning: failed to fetch job detail {job_url} -> {e}")
        return ""

def find_next_page_url(soup, config):
    sel = config.get("next_page_selector")
    if not sel:
        return None
    el = soup.select_one(sel)
    if el and el.has_attr("href"):
        return urljoin(config["base_url"], el["href"])
    return None

# ---------- MAIN ----------
def main(config):
    listing_url = config["start_url"]
    all_jobs = []
    pages_visited = 0

    while listing_url and pages_visited < config.get("max_pages", 5):
        print(f"Fetching listing page: {listing_url}")
        soup = fetch_soup(listing_url)
        cards = soup.select(config["job_card_selector"])
        print(f" - found {len(cards)} job cards on this page")

        for card in cards:
            job = extract_job_from_card(card, config)
            if job["JobURL"]:
                time.sleep(random.uniform(config["request_delay_min"], config["request_delay_max"]))
                job["JobDescriptionSummary"] = fetch_job_description_summary(job["JobURL"], config)
            all_jobs.append(job)

        pages_visited += 1
        next_url = find_next_page_url(soup, config)
        if not next_url:
            print("No next page found — finished scraping.")
            break
        time.sleep(random.uniform(config["request_delay_min"], config["request_delay_max"]))
        listing_url = next_url

    df = pd.DataFrame(all_jobs, columns=[
        "JobTitle", "Location", "ExperienceRequired",
        "SkillsRequired", "Salary", "JobURL", "JobDescriptionSummary"
    ])
    output_filename = f"{config['company_name']}_Jobs.xlsx"
    df.to_excel(output_filename, index=False, engine="openpyxl")
    print(f"Saved {len(df)} rows to {output_filename}")

if __name__ == "__main__":
    main(CONFIG)
