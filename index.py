import os
import time
import json
import re
import datetime
from urllib.parse import urljoin

import pandas as pd
from dotenv import load_dotenv
from google import genai
from google.genai import types
from selenium import webdriver
from selenium.common.exceptions import ElementClickInterceptedException, NoSuchElementException, StaleElementReferenceException, TimeoutException
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# --- Configuration & Constants ---
LOGIN_URL = "https://isparkskills.ai/studashboard/internship/intelligent-ai-agents-rag-systems-for-real-world-applications"
OUTPUT_FILE = "course_data.xlsx"
DIARY_OUTPUT_FILE = "internship_diary_entries.xlsx"
COURSE_CARD_HREF_PART = "/studashboard/internship/1769166595122"
COURSE_CARD_TITLE = "Intelligent AI Agents & RAG Systems for Real-World Applications"
MIN_CONTENT_WORDS = 1500
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash-lite")
DIARY_SYSTEM_PROMPT = """You are an AI assistant responsible for generating structured internship diary entries.

Generate content for the following fields:

1. Work Summary
2. Hours worked
3. Learnings:
   - Learnings / Outcomes 
4.Blockers / Risks
5. Skills Used

Instructions:
- Keep the Work Summary detailed, clear, and professional (3-5 sentences).
- Focus on technical work related to AI, Machine Learning, Python, or system design (especially RAG, memory systems, or backend logic).
- Learnings should highlight concepts understood, implementation experience, or improvements made.
- Blockers should mention realistic but simple challenges (e.g., debugging, understanding concepts, integration issues).
- Do NOT include any reference links.
- Hours worked must ALWAYS be: 8
- Skills Used must ALWAYS be: Python, Machine Learning
- Do NOT change field names or structure.
- Keep tone formal and suitable for internship reporting.

Output Format:

Work Summary:
<generated content>

Hours worked:
8

Learnings / Outcomes:
<generated content>

Blockers / Risks:
<generated content>

Skills Used:
Python, Machine Learning"""

# Load environment variables
load_dotenv()

# --- Credentials from .env ---
EMAIL = os.getenv("ISPARK_EMAIL")
PASSWORD = os.getenv("ISPARK_PASSWORD")

VTU_LOGIN_URL = os.getenv("VTU_LOGIN_URL")
VTU_EMAIL = os.getenv("VTU_EMAIL")
VTU_PASSWORD = os.getenv("VTU_PASSWORD")


def build_driver():
    options = Options()
    options.add_argument("--start-maximized")
    # options.add_argument("--headless=new")
    return webdriver.Chrome(options=options)


def safe_text(element):
    return element.text.strip().replace("\n", " ")


def normalize_label(value):
    return " ".join(value.strip().lower().replace(":", " ").split())


def word_count(value):
    return len(value.split())


def is_quiz_like_text(value):
    normalized = normalize_label(value)
    return (
        "quiz" in normalized
        or "knowledge check" in normalized
        or "mcq" in normalized
        or "assessment" in normalized
    )


def scroll_until_stable(driver, pause=1.2, max_rounds=8):
    last_height = -1
    stable_rounds = 0

    while stable_rounds < 2 and max_rounds > 0:
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(pause)
        new_height = driver.execute_script("return document.body.scrollHeight")

        if new_height == last_height:
            stable_rounds += 1
        else:
            stable_rounds = 0

        last_height = new_height
        max_rounds -= 1

    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(1)


def scroll_element_until_stable(driver, element, pause=0.8, max_rounds=8):
    last_height = -1
    stable_rounds = 0

    while stable_rounds < 2 and max_rounds > 0:
        try:
            driver.execute_script("arguments[0].scrollTop = arguments[0].scrollHeight;", element)
            time.sleep(pause)
            new_height = driver.execute_script("return arguments[0].scrollHeight;", element)
        except StaleElementReferenceException:
            return

        if new_height == last_height:
            stable_rounds += 1
        else:
            stable_rounds = 0

        last_height = new_height
        max_rounds -= 1

    try:
        driver.execute_script("arguments[0].scrollTop = 0;", element)
        time.sleep(0.3)
    except StaleElementReferenceException:
        return


def extract_best_lesson_text(driver):
    content_text = ""
    content_candidates = driver.find_elements(
        By.XPATH,
        "//*[contains(@class,'LessonPage_content__') or contains(@class,'lessonpage_content_')]",
    )

    for _ in range(2):
        for index in range(len(content_candidates)):
            try:
                refreshed_candidates = driver.find_elements(
                    By.XPATH,
                    "//*[contains(@class,'LessonPage_content__') or contains(@class,'lessonpage_content_')]",
                )
                if index >= len(refreshed_candidates):
                    continue
                candidate = refreshed_candidates[index]
                scroll_element_until_stable(driver, candidate)
                candidate_text = extract_text_blocks(candidate)
                if candidate_text and word_count(candidate_text) > word_count(content_text):
                    content_text = candidate_text
            except StaleElementReferenceException:
                continue

    if content_text:
        return content_text

    main_content = driver.find_element(By.XPATH, "//main[contains(@class,'LessonPage_main__')]")
    scroll_element_until_stable(driver, main_content)
    return extract_text_blocks(main_content)


def login(driver, wait):
    driver.get(LOGIN_URL)

    email_input = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "input[type='email']")))
    password_input = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "input[type='password']")))

    email_input.clear()
    email_input.send_keys(EMAIL)
    password_input.clear()
    password_input.send_keys(PASSWORD)

    time.sleep(1)

    login_button = wait.until(
        EC.presence_of_element_located(
            (
                By.XPATH,
                "//button[@type='submit' or contains(translate(normalize-space(.),'LOGIN','login'),'login')]",
            )
        )
    )

    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", login_button)
    time.sleep(0.5)

    try:
        wait.until(EC.element_to_be_clickable((By.XPATH, "//button[@type='submit' or contains(translate(normalize-space(.),'LOGIN','login'),'login')]")))
        login_button.click()
    except (ElementClickInterceptedException, TimeoutException):
        try:
            driver.execute_script("arguments[0].click();", login_button)
        except Exception:
            password_input.send_keys(Keys.ENTER)

    wait.until(
        lambda d: (
            len(d.find_elements(By.XPATH, "//*[contains(normalize-space(),'PHASE 1')]")) > 0
            or len(d.find_elements(By.XPATH, "//*[contains(normalize-space(),'All Internships')]")) > 0
        )
    )


def open_course(driver, wait):
    if driver.find_elements(By.XPATH, "//*[contains(normalize-space(),'PHASE 1')]"):
        scroll_until_stable(driver)
        return

    wait.until(EC.presence_of_element_located((By.XPATH, "//*[contains(normalize-space(),'All Internships')]")))

    course_card = wait.until(
        EC.presence_of_element_located(
            (
                By.XPATH,
                "//a[contains(@class,'InternshipCard_card__')"
                f" and contains(@href,'{COURSE_CARD_HREF_PART}')]"
                f"[.//h3[@title=\"{COURSE_CARD_TITLE}\"]]",
            )
        )
    )

    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", course_card)
    time.sleep(1)

    try:
        wait.until(
            EC.element_to_be_clickable(
                (
                    By.XPATH,
                    "//a[contains(@class,'InternshipCard_card__')"
                    f" and contains(@href,'{COURSE_CARD_HREF_PART}')]"
                    f"[.//h3[@title=\"{COURSE_CARD_TITLE}\"]]",
                )
            )
        )
        course_card.click()
    except Exception:
        driver.execute_script("arguments[0].click();", course_card)

    wait.until(EC.presence_of_element_located((By.XPATH, "//*[contains(normalize-space(),'PHASE 1')]")))
    scroll_until_stable(driver)


def get_phase_sections(driver):
    sections = []
    phase_elements = driver.find_elements(By.XPATH, "//section[contains(@class,'PhaseSection_phase__')]")

    for section in phase_elements:
        try:
            header = section.find_element(By.XPATH, ".//*[starts-with(normalize-space(),'PHASE')]")
            sections.append((safe_text(header), section))
        except NoSuchElementException:
            continue

    return sections


def find_phase_section(driver, phase_input):
    target = normalize_label(phase_input)

    for phase_text, phase_section in get_phase_sections(driver):
        normalized_phase = normalize_label(phase_text)
        if normalized_phase == target or normalized_phase.startswith(target):
            return phase_text, phase_section

    available = [phase_text for phase_text, _ in get_phase_sections(driver)]
    raise NoSuchElementException(f"Could not find {phase_input}. Available phases: {available}")


def expand_day(day_header, driver):
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", day_header)
    time.sleep(0.5)
    if is_day_expanded(day_header):
        return
    driver.execute_script("arguments[0].click();", day_header)
    time.sleep(1)


def is_day_expanded(day_header):
    try:
        lesson_items = day_header.find_elements(By.XPATH, "./following-sibling::div[1]//a[contains(@class,'LessonList_item__')]")
        return len(lesson_items) > 0
    except NoSuchElementException:
        return False


def find_week_blocks(phase_section):
    return phase_section.find_elements(
        By.XPATH,
        ".//div[contains(@class,'WeekCard_week__')][.//div[contains(@class,'WeekCard_week__header__')]]",
    )


def find_day_headers(week_block):
    day_headers = week_block.find_elements(
        By.XPATH,
        ".//div[contains(@class,'WeekCard_dayTitle__')]",
    )
    if day_headers:
        return day_headers
    return week_block.find_elements(By.XPATH, ".//*[starts-with(normalize-space(),'Day')]")


def find_week_block(phase_section, week_input):
    target = normalize_label(week_input)
    available = []

    for week_block in find_week_blocks(phase_section):
        try:
            week_header = week_block.find_element(
                By.XPATH,
                ".//div[contains(@class,'WeekCard_week__header__')]//*[contains(normalize-space(),'Week')][1]",
            )
        except NoSuchElementException:
            continue

        week_text = safe_text(week_header)
        available.append(week_text)

        normalized_week = normalize_label(week_text)
        if normalized_week == target or normalized_week.startswith(target):
            return week_text, week_block

    raise NoSuchElementException(f"Could not find {week_input}. Available weeks: {available}")


def find_day_header(week_block, day_input):
    target = normalize_label(day_input)
    available = []

    for day_header in find_day_headers(week_block):
        day_text = safe_text(day_header)
        available.append(day_text)
        normalized_day = normalize_label(day_text)
        if normalized_day == target or normalized_day.startswith(target):
            return day_text, day_header

    raise NoSuchElementException(f"Could not find {day_input}. Available days: {available}")


def extract_lesson_links(day_container, day_text):
    topic_elements = day_container.find_elements(
        By.XPATH,
        ".//a[contains(@class,'LessonList_item__')]",
    )

    topics = []
    seen = set()

    for element in topic_elements:
        href = (element.get_attribute("href") or "").lower()
        try:
            title_element = element.find_element(By.XPATH, ".//*[self::h4 or self::span][normalize-space()]")
            text = safe_text(title_element)
        except NoSuchElementException:
            text = safe_text(element)

        normalized_text = normalize_label(text)

        if not text or text == day_text:
            continue
        if not any(char.isalpha() for char in text):
            continue
        if "/quiz/" in href or "quiz" == normalized_text or normalized_text.startswith("quiz "):
            continue
        if "knowledge check" in normalized_text:
            continue
        if text in seen:
            continue
        seen.add(text)
        topics.append(
            {
                "title": text,
                "href": element.get_attribute("href") or "",
            }
        )

    return topics


def extract_text_blocks(root):
    blocks = root.find_elements(
        By.XPATH,
        ".//*[self::h1 or self::h2 or self::h3 or self::h4 or self::h5 or self::h6 or self::p or self::li or self::pre or self::code or self::blockquote or self::td or self::th][normalize-space()]",
    )

    parts = []
    seen = set()

    for block in blocks:
        text = safe_text(block)
        normalized = normalize_label(text)
        if not text or normalized in seen:
            continue
        seen.add(normalized)
        parts.append(text)

    if not parts:
        raw_text = root.get_attribute("innerText") or ""
        raw_text = " ".join(raw_text.split())
        if raw_text:
            parts.append(raw_text)

    return "\n\n".join(parts)


def build_diary_prompt(row):
    return (
        f"Phase: {row.get('Phase', '')}\n"
        f"Week: {row.get('Week', '')}\n"
        f"Day: {row.get('Day', '')}\n"
        f"Topic: {row.get('Topic', '')}\n\n"
        f"Lesson Content:\n{row.get('Content', '')}"
    )


def build_combined_diary_prompt(rows):
    if not rows:
        return ""

    header = (
        f"Phase: {rows[0].get('Phase', '')}\n"
        f"Week: {rows[0].get('Week', '')}\n"
        f"Day: {rows[0].get('Day', '')}\n\n"
        "Subtopics Covered:\n"
    )

    topic_lines = [f"- {row.get('Topic', '')}" for row in rows if row.get("Topic", "").strip()]
    content_sections = []

    for index, row in enumerate(rows, start=1):
        topic = row.get("Topic", "").strip()
        content = row.get("Content", "").strip()
        if not content:
            continue
        content_sections.append(f"Subtopic {index}: {topic}\n{content}")

    return (
        header
        + "\n".join(topic_lines)
        + "\n\nCombined Lesson Content:\n"
        + "\n\n".join(content_sections)
    )


def parse_diary_text(content):
    fields = [
        "Work Summary",
        "Hours worked",
        "Learnings / Outcomes",
        "Blockers / Risks",
        "Skills Used",
    ]
    parsed = {field: "" for field in fields}
    aliases = {
        "Work Summary": [r"Work Summary"],
        "Hours worked": [r"Hours worked", r"Hours Worked"],
        "Learnings / Outcomes": [r"Learnings / Outcomes", r"Learnings", r"Outcomes"],
        "Blockers / Risks": [r"Blockers / Risks", r"Blockers", r"Risks", r"Blockers & Risks"],
        "Skills Used": [r"Skills Used"],
    }

    field_patterns = []
    for field in fields:
        for alias in aliases[field]:
            field_patterns.append(re.escape(alias))
    next_section_pattern = r"(?=^\s*(?:" + "|".join(field_patterns) + r")\s*:|\Z)"

    for field in fields:
        for alias in aliases[field]:
            pattern = rf"^\s*{re.escape(alias)}\s*:\s*(.*?){next_section_pattern}"
            match = re.search(pattern, content, flags=re.IGNORECASE | re.MULTILINE | re.DOTALL)
            if match:
                parsed[field] = match.group(1).strip()
                break

    if not parsed["Hours worked"]:
        parsed["Hours worked"] = "8"
    elif parsed["Hours worked"] != "8":
        parsed["Hours worked"] = "8"
    if not parsed["Skills Used"]:
        parsed["Skills Used"] = "Python, Machine Learning"
    else:
        parsed["Skills Used"] = "Python, Machine Learning"
    if not parsed["Blockers / Risks"]:
        parsed["Blockers / Risks"] = (
            "Minor challenges were encountered while interpreting lesson flow, extracting complete content, "
            "and handling dynamic page behavior, but these issues were resolved through selector refinement and debugging."
        )
    if not parsed["Learnings / Outcomes"]:
        parsed["Learnings / Outcomes"] = (
            "Improved understanding of the covered concepts, strengthened implementation familiarity, "
            "and gained clearer insight into practical system behavior and debugging considerations."
        )

    return parsed


# --- Robust API Generation Functions with Retry Logic ---
def generate_diary_entry(client, row, max_retries=3):
    for attempt in range(max_retries):
        try:
            response = client.models.generate_content(
                model=GEMINI_MODEL,
                contents=build_diary_prompt(row),
                config=types.GenerateContentConfig(
                    system_instruction=DIARY_SYSTEM_PROMPT,
                    temperature=0.3,
                    max_output_tokens=1200,
                    response_mime_type="text/plain",
                ),
            )
            content = (response.text or "").strip()
            return parse_diary_text(content)
        except Exception as e:
            if "503" in str(e) or "UNAVAILABLE" in str(e):
                print(f"Gemini API is busy (Attempt {attempt + 1}/{max_retries}). Waiting 10 seconds to retry...")
                time.sleep(10)
            else:
                raise e
    raise RuntimeError("Gemini API is repeatedly busy. Please try again later.")


def generate_combined_diary_entry(client, rows, max_retries=3):
    for attempt in range(max_retries):
        try:
            response = client.models.generate_content(
                model=GEMINI_MODEL,
                contents=build_combined_diary_prompt(rows),
                config=types.GenerateContentConfig(
                    system_instruction=DIARY_SYSTEM_PROMPT,
                    temperature=0.3,
                    max_output_tokens=1200,
                    response_mime_type="text/plain",
                ),
            )
            content = (response.text or "").strip()
            return parse_diary_text(content)
        except Exception as e:
            if "503" in str(e) or "UNAVAILABLE" in str(e):
                print(f"Gemini API is busy (Attempt {attempt + 1}/{max_retries}). Waiting 10 seconds to retry...")
                time.sleep(10)
            else:
                raise e
    raise RuntimeError("Gemini API is repeatedly busy. Please try again later.")


def extract_lesson_content(driver, wait, lesson_url, max_pages):
    original_window = driver.current_window_handle
    driver.switch_to.new_window("tab")

    try:
        driver.get(lesson_url)
        collected_parts = []
        visited_urls = set()
        pages_collected = 0

        while True:
            wait.until(
                EC.presence_of_element_located(
                    (
                        By.XPATH,
                        "//*[contains(@class,'LessonPage_content__') or contains(@class,'lessonpage_content_') or contains(@class,'LessonPage_main__')]",
                    )
                )
            )
            time.sleep(1)

            content_text = ""
            page_title = ""

            title_candidates = driver.find_elements(By.XPATH, "//h1 | //h2")
            for candidate in title_candidates:
                candidate_text = safe_text(candidate)
                if candidate_text:
                    page_title = candidate_text
                    break

            try:
                content_text = extract_best_lesson_text(driver)
            except StaleElementReferenceException:
                time.sleep(1)
                content_text = extract_best_lesson_text(driver)

            current_url = driver.current_url
            page_is_quiz = is_quiz_like_text(page_title) or is_quiz_like_text(current_url) or is_quiz_like_text(content_text[:400])

            if page_is_quiz:
                return "\n\n".join(collected_parts)

            if content_text and content_text not in collected_parts:
                collected_parts.append(content_text)
                pages_collected += 1

            visited_urls.add(current_url)

            full_text = "\n\n".join(collected_parts)
            if word_count(full_text) >= MIN_CONTENT_WORDS:
                return full_text
            if pages_collected >= max_pages:
                return full_text

            next_buttons = driver.find_elements(
                By.XPATH,
                "//a[normalize-space()='Next' or .//*[normalize-space()='Next']]"
                " | //button[normalize-space()='Next' or .//*[normalize-space()='Next']]",
            )

            next_button = None
            for candidate in next_buttons:
                if candidate.is_displayed():
                    next_button = candidate
                    break

            if not next_button:
                return full_text

            next_href = (next_button.get_attribute("href") or "").strip()
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", next_button)
            time.sleep(0.5)
            driver.execute_script("arguments[0].click();", next_button)

            wait.until(lambda d: d.current_url != current_url or (next_href and d.current_url == next_href))
            time.sleep(1)

            if driver.current_url in visited_urls:
                return full_text
    finally:
        driver.close()
        driver.switch_to.window(original_window)


def scrape_selected_day(driver, phase_input, week_input, day_input):
    phase_text, phase_section = find_phase_section(driver, phase_input)
    driver.execute_script("arguments[0].scrollIntoView({block: 'start'});", phase_section)
    time.sleep(1)

    week_text, week_block = find_week_block(phase_section, week_input)
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", week_block)
    time.sleep(1)

    day_text, day_header = find_day_header(week_block, day_input)

    open_day_headers = week_block.find_elements(
        By.XPATH,
        ".//div[contains(@class,'WeekCard_dayTitle__')][following-sibling::div[1]//a[contains(@class,'LessonList_item__')]]",
    )
    for open_header in open_day_headers:
        if open_header.id != day_header.id:
            driver.execute_script("arguments[0].click();", open_header)
            time.sleep(0.3)

    expand_day(day_header, driver)

    try:
        day_container = day_header.find_element(By.XPATH, "./parent::div")
    except NoSuchElementException:
        day_container = day_header.find_element(By.XPATH, "./ancestor::div[1]")

    try:
        lesson_list = day_header.find_element(By.XPATH, "./following-sibling::div[1]")
        day_container = lesson_list
    except NoSuchElementException:
        pass

    lessons = extract_lesson_links(day_container, day_text)
    subtopic_count = len(lessons)

    return [
        {
            "Phase": phase_text,
            "Week": week_text,
            "Day": day_text,
            "Topic": lesson["title"],
            "Lesson URL": lesson["href"],
            "Subtopic Count": subtopic_count,
            "Subtopic Index": index + 1,
            "Remaining In Day": subtopic_count - index,
        }
        for index, lesson in enumerate(lessons)
    ]


# --- VTU Automation Functions ---
def login_to_vtu(driver, wait):
    if not VTU_LOGIN_URL or not VTU_EMAIL or not VTU_PASSWORD:
        raise ValueError("VTU credentials or URL missing from .env file.")

    print("Navigating to VTU Portal...")
    driver.switch_to.new_window("tab")
    driver.get(VTU_LOGIN_URL)

    try:
        user_input = wait.until(EC.presence_of_element_located((
            By.XPATH, "//input[@placeholder='Enter your email address' or @autocomplete='email']"
        )))
        
        password_input = wait.until(EC.presence_of_element_located((
            By.ID, "password"
        )))
        
        user_input.clear()
        user_input.send_keys(VTU_EMAIL)
        
        password_input.clear()
        password_input.send_keys(VTU_PASSWORD)
        
        time.sleep(1)
        
        login_button = wait.until(
            EC.element_to_be_clickable((
                By.XPATH, "//button[@type='submit' and contains(text(), 'Sign In')]"
            ))
        )
        
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", login_button)
        time.sleep(0.5)
        
        try:
            login_button.click()
        except Exception:
            driver.execute_script("arguments[0].click();", login_button)
            
        print("Successfully clicked Sign In.")

        try:
            print("Looking for welcome popup to close (waiting up to 30 seconds)...")
            popup_wait = WebDriverWait(driver, 30) 
            
            close_button = popup_wait.until(
                EC.element_to_be_clickable((
                    By.XPATH, "//button[.//span[contains(text(), 'Close')] or .//*[contains(@class, 'lucide-x')]]"
                ))
            )
            time.sleep(1) 
            
            try:
                close_button.click()
            except Exception:
                driver.execute_script("arguments[0].click();", close_button)
                
            print("Popup closed successfully.")
            
        except TimeoutException:
            print("No popup appeared within 30 seconds. Moving on...")
            
    except Exception as e:
        print(f"Failed to log into VTU portal: {e}")


def open_internship_diary(driver, wait):
    diary_url = "https://vtu.internyet.in/dashboard/student/student-diary"
    print(f"Navigating to Internship Diary page...")
    
    try:
        # 1. Navigate to the Page
        driver.get(diary_url)
        wait.until(EC.url_contains("student-diary"))
        time.sleep(2)
        print("Successfully opened the Internship Diary page.")
        
        # 2. Select the Internship
        print("Selecting the internship from dropdown...")
        dropdown_btn = wait.until(EC.element_to_be_clickable((By.ID, "internship_id")))
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", dropdown_btn)
        time.sleep(0.5)
        driver.execute_script("arguments[0].click();", dropdown_btn)
        
        first_option = wait.until(EC.element_to_be_clickable((By.XPATH, "//div[@role='option']")))
        time.sleep(0.5) 
        driver.execute_script("arguments[0].click();", first_option)
        
        # 3. Select the Date (Today)
        print("Selecting today's date from the calendar...")
        date_btn = wait.until(EC.element_to_be_clickable((
            By.XPATH, "//button[.//span[contains(text(), 'Pick a Date')]]"
        )))
        time.sleep(0.5)
        driver.execute_script("arguments[0].click();", date_btn)
        
        today_day = str(datetime.datetime.now().day)
        
        try:
            today_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "//button[@aria-current='date']")))
        except TimeoutException:
            today_xpath = f"//button[(text()='{today_day}' or .//text()='{today_day}') and not(contains(@class, 'outside')) and not(contains(@class, 'muted'))]"
            today_btn = wait.until(EC.element_to_be_clickable((By.XPATH, today_xpath)))
            
        time.sleep(0.5)
        driver.execute_script("arguments[0].click();", today_btn)

        # 4. Click Continue
        print("Clicking Continue...")
        continue_btn = wait.until(EC.element_to_be_clickable((
            By.XPATH, "//button[@type='submit' and contains(text(), 'Continue') and not(@disabled)]"
        )))
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", continue_btn)
        time.sleep(0.5)
        driver.execute_script("arguments[0].click();", continue_btn)
        
        print("Successfully filled the initial form. Ready to paste diary text!")
        
    except TimeoutException:
        print("Timed out waiting for the Internship Diary elements. The portal might be slow.")
    except Exception as e:
        print(f"An error occurred while opening/filling the diary: {e}")


def fill_diary_fields(driver, wait, diary_entry):
    print("Pasting the AI-generated diary content into the form...")
    
    try:
        # --- 1. Fill Work Summary ---
        print("Pasting Work Summary...")
        work_summary_box = wait.until(EC.presence_of_element_located((By.NAME, "description")))
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", work_summary_box)
        time.sleep(0.5)
        work_summary_box.clear()
        work_summary_box.send_keys(diary_entry.get("Work Summary", ""))
        
        # --- 2. Fill Hours Worked ---
        print("Pasting Hours Worked...")
        hours_box = wait.until(EC.presence_of_element_located((By.XPATH, "//input[@placeholder='e.g. 6.5' or @type='number']")))
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", hours_box)
        time.sleep(0.5)
        hours_box.send_keys(Keys.CONTROL + "a")
        hours_box.send_keys(Keys.BACKSPACE)
        hours_box.send_keys(diary_entry.get("Hours worked", "8"))
        
        # --- 3. Fill Learnings / Outcomes ---
        print("Pasting Learnings / Outcomes...")
        learnings_box = wait.until(EC.presence_of_element_located((By.NAME, "learnings")))
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", learnings_box)
        time.sleep(0.5)
        learnings_box.clear()
        learnings_box.send_keys(diary_entry.get("Learnings / Outcomes", ""))
        
        # --- 4. Fill Blockers / Risks ---
        print("Pasting Blockers / Risks...")
        blockers_box = wait.until(EC.presence_of_element_located((By.NAME, "blockers")))
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", blockers_box)
        time.sleep(0.5)
        blockers_box.clear()
        blockers_box.send_keys(diary_entry.get("Blockers / Risks", ""))
        
        # --- 5. Fill Skills Used (React-Select) ---
        print("Adding Skills Used...")
        
        # Click the container to activate it
        skills_container = wait.until(EC.element_to_be_clickable((
            By.XPATH, "//div[contains(@class, 'react-select__input-container')]"
        )))
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", skills_container)
        time.sleep(0.5)
        
        try:
            skills_container.click()
        except Exception:
            driver.execute_script("arguments[0].click();", skills_container)
            
        time.sleep(0.5)
        
        # Get the skills string and split by comma
        skills = diary_entry.get("Skills Used", "Python, Machine Learning").split(",")
        
        for skill in skills:
            skill = skill.strip()
            if skill:
                # MOVED INSIDE THE LOOP: Re-find the input box every time so it never goes stale!
                skills_input = wait.until(EC.presence_of_element_located((
                    By.XPATH, "//input[@role='combobox' or contains(@class, 'react-select__input')]"
                )))
                
                skills_input.send_keys(skill)
                # Wait for the dropdown menu to filter/appear
                time.sleep(1) 
                skills_input.send_keys(Keys.ENTER)
                # Wait for React to re-draw the box with the new tag
                time.sleep(0.8) 

        # --- 6. Click Save ---
        print("Clicking Save...")
        save_btn = wait.until(EC.element_to_be_clickable((
            By.XPATH, "//button[@type='submit' and contains(text(), 'Save')]"
        )))
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", save_btn)
        time.sleep(0.5)
        
        try:
            save_btn.click()
        except Exception:
            driver.execute_script("arguments[0].click();", save_btn)
            
        print("Diary entry saved successfully! 🎉")
        
    except Exception as e:
        print(f"An error occurred while pasting the diary text: {e}")


def main():
    if not EMAIL or not PASSWORD:
        raise ValueError(
            "Set ISPARK_EMAIL and ISPARK_PASSWORD in your .env file before running this script."
        )
    if not os.getenv("GEMINI_API_KEY"):
        raise ValueError("Set GEMINI_API_KEY in your .env file before running this script.")

    driver = build_driver()
    wait = WebDriverWait(driver, 25)
    client = genai.Client()
    phase_input = input("Enter phase (example: PHASE 1): ").strip()
    week_input = input("Enter week (example: Week 1): ").strip()
    day_input = input("Enter day (example: Day 1): ").strip()

    try:
        # 1. Log into iSpark
        login(driver, wait)
        print("Logged into iSpark successfully.")

        # 2. Scrape data
        open_course(driver, wait)
        print("Opened course page.")

        rows = scrape_selected_day(driver, phase_input, week_input, day_input)

        if not rows:
            raise TimeoutException("No topic rows were extracted for the selected phase, week, and day.")

        for row in rows:
            lesson_url = row.get("Lesson URL", "").strip()
            if not lesson_url:
                row["Content"] = ""
                row["Word Count"] = 0
                continue
            row["Content"] = extract_lesson_content(
                driver,
                wait,
                urljoin(LOGIN_URL, lesson_url),
                row.get("Remaining In Day", 1),
            )
            row["Word Count"] = word_count(row["Content"])

        df = pd.DataFrame(rows).drop_duplicates().reset_index(drop=True)
        df.to_excel(OUTPUT_FILE, index=False)

        # 3. Generate Diary Entry
        combined_rows = df.to_dict(orient="records")
        diary_entry = generate_combined_diary_entry(client, combined_rows)
        diary_rows = [
            {
                "Phase": combined_rows[0].get("Phase", "") if combined_rows else "",
                "Week": combined_rows[0].get("Week", "") if combined_rows else "",
                "Day": combined_rows[0].get("Day", "") if combined_rows else "",
                "Topics Covered": "; ".join(row.get("Topic", "") for row in combined_rows if row.get("Topic", "").strip()),
                "Subtopic Count": len(combined_rows),
                "Combined Word Count": sum(int(row.get("Word Count", 0) or 0) for row in combined_rows),
                "Work Summary": diary_entry.get("Work Summary", ""),
                "Hours worked": diary_entry.get("Hours worked", "8"),
                "Learnings / Outcomes": diary_entry.get("Learnings / Outcomes", ""),
                "Blockers / Risks": diary_entry.get("Blockers / Risks", ""),
                "Skills Used": diary_entry.get("Skills Used", "Python, Machine Learning"),
            }
        ]

        pd.DataFrame(diary_rows).to_excel(DIARY_OUTPUT_FILE, index=False)

        print(f"Saved {len(df)} rows to {OUTPUT_FILE}")
        print(f"Saved {len(diary_rows)} diary rows to {DIARY_OUTPUT_FILE}")
        
        # 4. Log into VTU Portal
        login_to_vtu(driver, wait)
        
        # 5. Open the Internship Diary & fill initial form
        open_internship_diary(driver, wait)
        
        # 6. Paste the AI-generated text and Save
        fill_diary_fields(driver, wait, diary_entry)
        
        # Give you 8 seconds to visually confirm the submission worked before closing
        time.sleep(15) 

    finally:
        driver.quit()


if __name__ == "__main__":
    main()