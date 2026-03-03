import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import UnexpectedAlertPresentException, NoAlertPresentException, StaleElementReferenceException
from datetime import datetime, timedelta
import time
import sys

EXCEL_PATH = "active 246.xlsx"
DATE_TO_ENTER = "31/Jan/2025"  # Starting date for attendance marking (will increment per session, excluding Sundays)
ATTENDANCE_URL = "https://aptrack.asia/Academics/AC_57_EnterStudentwiseAttendance.aspx"

# Parse CLI args for mode: --mode all-modules (default) or --mode single-module
MODE = "all-modules"  # default
if "--mode" in sys.argv:
    idx = sys.argv.index("--mode")
    if idx + 1 < len(sys.argv):
        MODE = sys.argv[idx + 1]
        if MODE not in ["all-modules", "single-module"]:
            print(f"❌ Unknown mode '{MODE}'. Use '--mode all-modules' or '--mode single-module'.")
            sys.exit(1)
print(f"📋 Running in mode: {MODE}")
if MODE == "single-module":
    print("   → Will mark attendance for ONE module per student.")
else:
    print("   → Will mark attendance for all available sessions until reaching ATT target.")

# Read Excel file and detect sheet name
excel_file = pd.ExcelFile(EXCEL_PATH, engine='openpyxl')
SHEET_NAME = excel_file.sheet_names[0]  # Get first sheet name
print(f"📄 Reading from sheet: '{SHEET_NAME}'")

df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME, engine='openpyxl')

# Ensure 'ATT' column exists (target attendance count per student)
if 'ATT' not in df.columns:
    print(f"❌ ERROR: 'ATT' column not found in Excel file. Required columns: Enrollment No, ATT")
    sys.exit(1)

# Ensure 'Marked Count' column exists; initialize with 0 if not present
if 'Marked Count' not in df.columns:
    df['Marked Count'] = 0
    print(f"📝 Initialized 'Marked Count' column (tracking actual marked sessions)")
else:
    # Convert to numeric, treating NaN/null as 0
    df['Marked Count'] = pd.to_numeric(df['Marked Count'], errors='coerce').fillna(0).astype(int)
    print(f"📝 Converted 'Marked Count' column to integer type")

# Display initial marked status
total_marked = df['Marked Count'].sum()
total_target = df['ATT'].sum()
print(f"📊 Initial state: {total_marked}/{total_target} attendance sessions marked (across all students)")

driver = webdriver.Chrome()
wait = WebDriverWait(driver, 25)

# --- helper finders with retries ---
def retry_find(container, by, value, retries=6, delay=0.5):
    """Try to find an element multiple times to reduce flaky Stale/NoSuchElement errors."""
    last_exc = None
    for _ in range(retries):
        try:
            return container.find_element(by, value)
        except Exception as e:
            last_exc = e
            time.sleep(delay)
    raise last_exc

def retry_find_elements(container, by, value, retries=6, delay=0.5):
    """Try to find elements multiple times; returns list (may be empty)."""
    last_exc = None
    for _ in range(retries):
        try:
            elems = container.find_elements(by, value)
            return elems
        except Exception as e:
            last_exc = e
            time.sleep(delay)
    if last_exc:
        raise last_exc
    return []


def ensure_student_search_and_select(student_id, term_index=None, module_index=None, course_index=1):
    """Ensure the student is searched and the given term/module are selected.
    This helps recover after postbacks which may clear the search state.
    """
    try:
        # set student id and trigger search
        print(f"  📝 Setting student ID: {student_id}")
        input_field = retry_find(driver, By.NAME, "ctl00$cphContentPanel$txtStudentId")
        driver.execute_script("arguments[0].value = arguments[1]; arguments[0].dispatchEvent(new Event('input')); arguments[0].dispatchEvent(new Event('change'));", input_field, str(student_id))
        print(f"  🔍 Clicking search button...")
        retry_find(driver, By.NAME, "ctl00$cphContentPanel$btnSearch").click()

        # handle 'No Record Found' alert
        alert_text = handle_alert(silent=True)
        if alert_text and "No Record Found" in alert_text:
            print(f"  ❌ Student not found: {alert_text}")
            return False

        # Wait for course dropdown to be available
        print(f"  ⏳ Waiting for course dropdown to load...")
        wait.until(EC.presence_of_element_located((By.NAME, "ctl00$cphContentPanel$ddlCourse")))
        print(f"  ✅ Course dropdown loaded")

        # select course if present
        try:
            course_select = Select(retry_find(driver, By.NAME, "ctl00$cphContentPanel$ddlCourse"))
            course_options = len(course_select.options)
            print(f"  📌 Found {course_options} course options")
            if course_options > course_index:
                course_name = course_select.options[course_index].text.strip()
                course_select.select_by_index(course_index)
                print(f"  ✅ Selected course: {course_name}")
                print(f"  ⏳ Waiting for page reload after course selection...")
                time.sleep(0.8)  # Wait for course selection postback
        except Exception as ex:
            print(f"  ⚠️ Could not select course: {ex}")
            pass

        # select term if provided
        if term_index is not None:
            try:
                # Wait for term dropdown to have options
                print(f"  ⏳ Waiting for term dropdown to populate...")
                wait.until(lambda d: len(d.find_elements(By.XPATH, "//select[@name='ctl00$cphContentPanel$ddlterm']/option")) > 1)
                print(f"  ✅ Term dropdown populated")
                
                term_select = Select(retry_find(driver, By.NAME, "ctl00$cphContentPanel$ddlterm"))
                term_options = len(term_select.options)
                print(f"  📌 Found {term_options} term options")
                
                if term_index < term_options:
                    term_name = term_select.options[term_index].text.strip()
                    print(f"  🔄 Selecting term index {term_index}: {term_name}")
                    term_select.select_by_index(term_index)
                    print(f"  ⏳ Waiting for page reload after semester selection...")
                    time.sleep(1)  # Wait for semester postback
                    print(f"  ✅ Term selected, waiting for module dropdown...")
                    
                    # Wait for module dropdown to have options after term change
                    wait.until(lambda d: len(d.find_elements(By.XPATH, "//select[@name='ctl00$cphContentPanel$ddlModule']/option")) > 1)
                    print(f"  ✅ Module dropdown populated after term selection")
            except Exception as ex:
                print(f"  ⚠️ Error selecting term: {ex}")
                pass

        # select module if provided
        if module_index is not None:
            try:
                module_select = Select(retry_find(driver, By.NAME, "ctl00$cphContentPanel$ddlModule"))
                module_options = len(module_select.options)
                print(f"  📌 Found {module_options} module options")
                
                if module_index < module_options:
                    module_name = module_select.options[module_index].text.strip()
                    print(f"  🔄 Selecting module index {module_index}: {module_name}")
                    module_select.select_by_index(module_index)
                    print(f"  ⏳ Waiting for page reload after module selection...")
                    time.sleep(0.8)  # Wait for module selection postback
                    
                    # Click Fetch button and wait for page to reload
                    print(f"  🔘 Clicking 'Fetch Student' button...")
                    fetch_btn = retry_find(driver, By.NAME, "ctl00$cphContentPanel$btnFetchStudent")
                    fetch_btn.click()
                    print(f"  ⏳ Waiting for page to load after fetch...")
                    wait.until(EC.presence_of_element_located((By.XPATH, "//table[@id='cphContentPanel_gvwSessionList']")))
                    print(f"  ✅ Fetch completed")
            except Exception as ex:
                print(f"  ⚠️ Error selecting module: {ex}")
                pass

        print(f"  ✅ Student search and selection completed")
        return True
    except Exception as ex:
        print(f"  ❌ Error in ensure_student_search_and_select: {ex}")
        return False


def select_module_and_fetch(module_index, term_name):
    """Select a module and click Fetch without re-searching the student.
    Used when student is already searched and we're just changing modules.
    Returns True if successful, False otherwise.
    """
    try:
        print(f"      🔄 Selecting module index {module_index}...")
        module_select = Select(retry_find(driver, By.NAME, "ctl00$cphContentPanel$ddlModule"))
        module_options = len(module_select.options)
        
        if module_index < module_options:
            module_name = module_select.options[module_index].text.strip()
            print(f"      🔄 Module: {module_name}")
            module_select.select_by_index(module_index)
            print(f"      ⏳ Waiting for page reload after module selection...")
            time.sleep(0.8)  # Wait for module postback
            
            # Click Fetch button
            print(f"      🔘 Clicking Fetch...")
            fetch_btn = retry_find(driver, By.NAME, "ctl00$cphContentPanel$btnFetchStudent")
            fetch_btn.click()
            print(f"      ⏳ Waiting for page reload after fetch...")
            time.sleep(1)  # Wait for fetch postback
            
            # Check for alerts BEFORE trying to access table
            print(f"      ⏳ Checking for alerts...")
            alert_text = handle_alert(silent=True)
            if alert_text and ("No Sessions pending" in alert_text or "available for marking" in alert_text.lower()):
                print(f"      🚫 Alert: {alert_text}")
                return False
            
            print(f"      ⏳ Waiting for sessions table to load...")
            wait.until(EC.presence_of_element_located((By.XPATH, "//table[@id='cphContentPanel_gvwSessionList']")))
            print(f"      ✅ Fetch completed")
            return True
        else:
            print(f"      ⚠️ Module index {module_index} out of range")
            return False
    except Exception as ex:
        print(f"      ❌ Error selecting module: {ex}")
        return False

def ensure_module_table(student_id, term_index, module_index):
    """Re-search the student, select the term and module, click fetch and return the sessions table and module name.
    Returns (table_element, module_name) or (None, module_name) if no sessions found, or (None, None) on error.
    This centralizes postback recovery and avoids stale element references.
    """
    try:
        print(f"    🔄 Loading module table for term_index={term_index}, module_index={module_index}")
        ok = ensure_student_search_and_select(student_id, term_index=term_index, module_index=module_index)
        if not ok:
            print(f"    ❌ Failed to search/select student")
            return None, None

        # Check for alerts (short wait)
        print(f"    ⏳ Checking for alerts...")
        alert_text = handle_alert(silent=True)
        if alert_text:
            if "No Sessions pending" in alert_text or "available for marking" in alert_text.lower():
                print(f"    🚫 Alert: {alert_text}")
                return None, "No Sessions"

        # get module name ONLY if no alert occurred (re-find select to avoid stale reference)
        try:
            print(f"    📌 Retrieving module name...")
            module_select = Select(wait.until(EC.presence_of_element_located((By.NAME, "ctl00$cphContentPanel$ddlModule"))))
            if module_index < len(module_select.options):
                module_name = module_select.options[module_index].text.strip()
                print(f"    ✅ Module name: {module_name}")
            else:
                module_name = ""
                print(f"    ⚠️ Module index out of range")
        except Exception as ex:
            module_name = ""
            print(f"    ⚠️ Could not retrieve module name: {ex}")

        # Wait for sessions table to appear (with explicit waits)
        try:
            print(f"    ⏳ Waiting for sessions table to appear...")
            table = wait.until(EC.presence_of_element_located((By.XPATH, "//table[@id='cphContentPanel_gvwSessionList']")))
            print(f"    ✅ Sessions table found")
            
            # Also wait for table to have rows (at least header row)
            print(f"    ⏳ Waiting for table rows to load...")
            wait.until(lambda d: len(d.find_elements(By.XPATH, "//table[@id='cphContentPanel_gvwSessionList']//tr")) > 1)
            table_rows = len(driver.find_elements(By.XPATH, "//table[@id='cphContentPanel_gvwSessionList']//tr"))
            print(f"    ✅ Table has {table_rows} rows (including header)")
            return table, module_name
        except Exception as ex:
            print(f"    ⚠️ Sessions table did not load: {ex}")
            return None, module_name
    except Exception as ex:
        print(f"    ❌ Error in ensure_module_table: {ex}")
        return None, None

def handle_alert(silent=False):
    """Handle alert if exists and return its text. Always prints to console."""
    try:
        alert = WebDriverWait(driver, 3).until(EC.alert_is_present())
        text = alert.text.strip()
        # ALWAYS print alert message to console for visibility
        print(f"💬 Alert Message: {text}")
        alert.accept()
        return text
    except Exception:
        return None


def increment_date_excluding_sundays(date_obj, days=1):
    """Increment date by specified days, skipping Sundays (weekday 6 in Python)."""
    for _ in range(days):
        date_obj = date_obj + timedelta(days=1)
        # If it's Sunday (weekday() returns 6), skip to Monday
        while date_obj.weekday() == 6:
            date_obj = date_obj + timedelta(days=1)
    return date_obj

try:
    current_date = datetime.strptime(DATE_TO_ENTER, "%d/%b/%Y")
except Exception:
    # fallback: parse as dd/mm/YYYY if user used numeric month
    current_date = datetime.strptime(DATE_TO_ENTER, "%d/%m/%Y")
# --- Login manually first ---
driver.get("https://aptrack.asia/")
input("🔐 Press Enter after logging in manually...")

# Initialize counters for attendance marking
marked_count = df['Marked Count'].sum()  # Count already marked sessions
total_target = df['ATT'].sum()  # Total target sessions

total_students = len(df)
print(f"📊 Progress: {marked_count}/{total_target} attendance sessions marked")

# initialize runtime counters
students_processed = 0
total_marks_made = 0

for idx, record in df.iterrows():
    student_id = record.get("Enrollment No")
    if pd.isna(student_id):
        print(f"⏩ Skipping empty Enrollment at row {idx}")
        students_processed += 1
        continue

    # Handle ATT column: skip if #N/A or NaN
    att_value = record.get('ATT', 0)
    if pd.isna(att_value) or (isinstance(att_value, float) and att_value != att_value):  # NaN check
        print(f"⏩ Skipping {student_id} (ATT column is empty or #N/A)")
        students_processed += 1
        continue
    
    try:
        att_target = int(att_value)
    except (ValueError, TypeError):
        print(f"⏩ Skipping {student_id} (Invalid ATT value: {att_value})")
        students_processed += 1
        continue
    
    marked_count_for_student = int(record.get('Marked Count', 0))
    
    if att_target <= 0:
        print(f"⏩ Skipping {student_id} (ATT target is {att_target}, must be > 0)")
        students_processed += 1
        continue
    
    if marked_count_for_student >= att_target:
        print(f"⏩ Skipping {student_id} (already marked {marked_count_for_student}/{att_target} sessions)")
        students_processed += 1
        continue

    print(f"\n🎯 Processing Student: {student_id} (Target: {att_target} sessions, Already marked: {marked_count_for_student})")
    
    try:
        driver.get(ATTENDANCE_URL)
    except Exception as ex:
        print(f"⚠️ Error navigating to attendance URL: {ex}")
        if "invalid session id" in str(ex).lower() or "no such window" in str(ex).lower():
            print(f"❌ Chrome session lost. Stopping script.")
            break
        continue

    # Reset current date for this student
    current_date = datetime.strptime(DATE_TO_ENTER, "%d/%b/%Y")
    sessions_marked_for_student = 0  # Track sessions marked for THIS student

    try:
        # student id input (set value and fire events)
        input_field = wait.until(EC.presence_of_element_located((By.NAME, "ctl00$cphContentPanel$txtStudentId")))
        driver.execute_script("arguments[0].value = arguments[1]; arguments[0].dispatchEvent(new Event('input')); arguments[0].dispatchEvent(new Event('change'));", input_field, str(student_id))

        # search
        retry_find(driver, By.NAME, "ctl00$cphContentPanel$btnSearch").click()
        print(f"  ⏳ Waiting for page to reload after search...")
        time.sleep(1)  # Wait for search postback

        # handle 'No Record Found' alert
        alert_text = handle_alert(silent=True)
        if alert_text and "No Record Found" in alert_text:
            print(f"🚫 Skipping {student_id} — No record found.")
            students_processed += 1
            print(f"📊 Students processed: {students_processed}/{total_students} | Total marks made: {total_marks_made}")
            continue

        # wait and select course if available
        wait.until(EC.presence_of_element_located((By.NAME, "ctl00$cphContentPanel$ddlCourse")))
        course_select = Select(retry_find(driver, By.NAME, "ctl00$cphContentPanel$ddlCourse"))
        if len(course_select.options) > 1:
            course_select.select_by_index(1)

        # iterate all terms
        term_select = Select(retry_find(driver, By.NAME, "ctl00$cphContentPanel$ddlterm"))
        total_terms = len(term_select.options)

        for term_index in range(1, total_terms):
            # re-acquire term select to avoid stale reference
            term_select = Select(driver.find_element(By.NAME, "ctl00$cphContentPanel$ddlterm"))
            term_name = term_select.options[term_index].text.strip()
            print(f"\n📘 Checking Semester {term_name} ({term_index}/{total_terms - 1})")
            print(f"  🔄 Selecting term index {term_index}...")
            
            # Get the current module dropdown element before change (to detect staleness)
            try:
                old_module_dropdown = driver.find_element(By.NAME, "ctl00$cphContentPanel$ddlModule")
                print(f"  📌 Found old module dropdown to track staleness")
            except Exception:
                old_module_dropdown = None
                print(f"  ⚠️ No old module dropdown found")
            
            # Select term and wait for page reload
            term_select.select_by_index(term_index)
            print(f"  ⏳ Waiting for page reload after semester selection...")
            time.sleep(1)  # Wait for semester postback
            
            # Wait for module dropdown to be populated after term selection
            try:
                if old_module_dropdown:
                    print(f"  ⏳ Waiting for old dropdown to become stale...")
                    wait.until(EC.staleness_of(old_module_dropdown))
                    print(f"  ✅ Old dropdown became stale")
                
                # Wait for module dropdown to exist and be populated
                print(f"  ⏳ Waiting for new module dropdown...")
                wait.until(EC.presence_of_element_located((By.NAME, "ctl00$cphContentPanel$ddlModule")))
                print(f"  ✅ Module dropdown element found")
                
                # Wait for module options to load (should have more than 1 option)
                print(f"  ⏳ Waiting for module options to populate...")
                wait.until(lambda d: len(d.find_elements(By.XPATH, "//select[@name='ctl00$cphContentPanel$ddlModule']/option")) > 1)
                module_options_count = len(driver.find_elements(By.XPATH, "//select[@name='ctl00$cphContentPanel$ddlModule']/option"))
                print(f"  ✅ Module dropdown has {module_options_count} options")
            except Exception as ex:
                print(f"  ❌ Module dropdown not properly populated for term {term_name}. Error: {ex}")
                continue

            module_select = Select(driver.find_element(By.NAME, "ctl00$cphContentPanel$ddlModule"))
            module_count = len(module_select.options)
            print(f"  📌 Total modules for this semester: {module_count - 1}")

            # In single-module mode: iterate all modules but stop after first one with sessions
            # In all-modules mode: also stop after marking one module per term (move to next term)
            if MODE == "single-module":
                print(f"  🔹 Single-module mode: will process modules until finding one with sessions")
                module_range = range(1, module_count)  # Try all modules, but will break after first success
            else:
                print(f"  🔹 All-modules mode: mark one module per term, then move to next term")
                module_range = range(1, module_count)

            module_marked_this_term = False  # Track if we've marked ANY module in this term

            for mod_index in module_range:
                # Just select the module without re-searching the student
                print(f"  🧩 Processing module index {mod_index}...")
                
                # Select module and fetch (without re-searching student)
                ok = select_module_and_fetch(mod_index, term_name)
                if not ok:
                    print(f"    ⚠️ Could not select module or fetch - trying next module")
                    continue

                # Wait for alerts
                print(f"    ⏳ Waiting for alerts (2s)...")
                time.sleep(2)
                
                # Check for alerts
                alert_text = handle_alert(silent=True)
                if alert_text:
                    if "No Sessions pending" in alert_text or "available for marking" in alert_text.lower():
                        print(f"    🚫 Alert: {alert_text}")
                        print(f"    🚫 No sessions pending for this module — continuing to next module...")
                        continue

                # Get module name
                try:
                    module_select = Select(retry_find(driver, By.NAME, "ctl00$cphContentPanel$ddlModule"))
                    if mod_index < len(module_select.options):
                        module_name = module_select.options[mod_index].text.strip()
                        print(f"    ✅ Module name: {module_name}")
                    else:
                        module_name = "Unknown"
                except Exception:
                    module_name = "Unknown"

                # Wait for sessions table
                try:
                    print(f"    ⏳ Waiting for sessions table...")
                    table = wait.until(EC.presence_of_element_located((By.XPATH, "//table[@id='cphContentPanel_gvwSessionList']")))
                    print(f"    ✅ Sessions table found")
                    
                    wait.until(lambda d: len(d.find_elements(By.XPATH, "//table[@id='cphContentPanel_gvwSessionList']//tr")) > 1)
                    rows = retry_find_elements(table, By.XPATH, ".//tr[position()>1]")
                    print(f"    📊 Found {len(rows)} rows in session table")
                except Exception as ex:
                    print(f"    ⚠️ Could not load sessions table: {ex}")
                    continue

                # Loop: recompute remaining rows after each postback so we can re-enter student id if needed
                iteration = 0
                while True:
                    iteration += 1
                    print(f"    🔄 Processing batch iteration {iteration}...")
                    
                    # CRITICAL: Re-fetch table element fresh from driver to avoid stale element reference
                    # The previous iteration's postback may have invalidated the old reference
                    try:
                        table = wait.until(EC.presence_of_element_located((By.ID, 'cphContentPanel_gvwSessionList')))
                        print(f"      ⏳ Table element refreshed from driver")
                    except Exception as ex:
                        print(f"      ❌ Could not re-fetch table element: {ex}")
                        break
                    
                    # recompute rows present in table and their suffixes
                    rows = retry_find_elements(table, By.XPATH, ".//tr[position()>1]")
                    print(f"      📊 Found {len(rows)} rows to process")
                    rows_to_mark_idx = []
                    for r in rows:
                        try:
                            date_input = r.find_element(By.XPATH, ".//td[4]//input[@type='text']")
                            date_id = date_input.get_attribute('id') or date_input.get_attribute('name')
                            if date_id and '_' in date_id:
                                suffix = date_id.split('_')[-1]
                                rows_to_mark_idx.append(suffix)
                        except Exception:
                            continue

                    if not rows_to_mark_idx:
                        break

                    # Limit rows to mark based on how many sessions still needed to reach ATT target
                    remaining_to_mark = att_target - marked_count_for_student
                    rows_to_mark_idx = rows_to_mark_idx[:remaining_to_mark]  # Only mark what's needed
                    print(f"      🎯 Need {remaining_to_mark} more sessions to reach target. Marking {len(rows_to_mark_idx)} sessions.")

                    # In single-module mode: also mark only first row (1 session)
                    if MODE == "single-module":
                        rows_to_mark_idx = rows_to_mark_idx[:1]  # Limit to first row only
                        print(f"      🔹 Single-module mode: limiting to 1 session only")

                    # For this module: set incremented dates for each session (each row gets next date, excluding Sundays)
                    date_iter = current_date  # Iterator for dates

                    # STEP 1: Set date inputs for all rows in this module with incremented dates (no postback)
                    print(f"      📝 STEP 1: Setting incremented dates for all {len(rows_to_mark_idx)} sessions...")
                    for idx_in_batch, suffix in enumerate(rows_to_mark_idx):
                        try:
                            date_input_id = f'cphContentPanel_gvwSessionList_txtEffectiveDate_{suffix}'
                            date_input = retry_find(driver, By.ID, date_input_id)
                            date_str = date_iter.strftime('%d/%b/%Y')
                            driver.execute_script("arguments[0].value = arguments[1]; arguments[0].dispatchEvent(new Event('input')); arguments[0].dispatchEvent(new Event('change'));", date_input, date_str)
                            print(f"      📅   Session {idx_in_batch + 1}: Date set to {date_str}")
                            # Increment date for next session (excluding Sundays)
                            date_iter = increment_date_excluding_sundays(date_iter, days=1)
                        except Exception as ex:
                            print(f"⚠️ Could not set date for row index {suffix}: {ex}")
                            continue

                    # STEP 2: Click the "Select All" checkbox to mark all rows at once
                    # Dates persist in the form even after the postback triggered by checkbox click
                    print(f"      ☑️  STEP 2: Checking all session checkboxes...")
                    try:
                        # Use JavaScript to set all checkboxes to checked WITHOUT triggering click events
                        # This prevents postbacks and keeps selections intact
                        for suffix in rows_to_mark_idx:
                            chk_id = f'cphContentPanel_gvwSessionList_ChkSelect_{suffix}'
                            try:
                                driver.execute_script(f"document.getElementById('{chk_id}').checked = true;")
                                print(f"      ☑️    Checkbox {suffix} set to checked via JavaScript")
                            except Exception as ex:
                                print(f"⚠️ Could not check checkbox {suffix}: {ex}")
                        print(f"      ✅ All checkboxes marked as checked (via JavaScript, no postback)")
                    except Exception as ex:
                        print(f"⚠️ Error checking checkboxes: {ex}")

                    # click Mark once for the module with retries; only count when alert indicates success
                    attempts = 0
                    batch_success = False
                    last_alert_text = None
                    while attempts < 3 and not batch_success:
                        attempts += 1
                        try:
                            mark_btn = wait.until(EC.element_to_be_clickable((By.NAME, "ctl00$cphContentPanel$btnMark")))
                            mark_btn.click()
                            print(f"      ⏳ Waiting for page reload after Mark click...")
                            time.sleep(1)  # Wait for mark postback
                            print(f"      ⏳ Waiting for success/failure alert...")
                            confirm = wait.until(EC.alert_is_present())
                            alert_text = confirm.text.strip()
                            print(f"💬 {alert_text}")
                            last_alert_text = alert_text
                            confirm.accept()

                            low = alert_text.lower()
                            if 'registered' in low or 'success' in low:
                                batch_success = True
                                break
                            else:
                                print(f"⚠️ Mark attempt {attempts} returned non-success message; retrying if possible...")
                                ensure_student_search_and_select(student_id, term_index=term_index, module_index=mod_index)

                        except Exception as ex:
                            print(f"❌ Mark action attempt {attempts} failed: {ex}")

                    if batch_success:
                        # update counters
                        count_marked = len(rows_to_mark_idx)
                        print(f"✅ Attendance marked for {student_id}: {count_marked} sessions in module {module_name} ({term_name})")
                        
                        # Update Marked Count in DataFrame
                        df.at[idx, "Marked Count"] = marked_count_for_student + count_marked
                        marked_count_for_student += count_marked
                        sessions_marked_for_student += count_marked
                        
                        # Save immediately after successful marking
                        df['Marked Count'] = df['Marked Count'].astype(int)
                        df.to_excel(EXCEL_PATH, sheet_name=SHEET_NAME, index=False, engine='openpyxl')
                        print(f"   💾 Progress saved (Student: {marked_count_for_student}/{att_target} sessions marked)")
                        
                        total_marks_made += count_marked
                        
                        # Check if student has reached target
                        if marked_count_for_student >= att_target:
                            print(f"🎉 Student {student_id} has reached target: {marked_count_for_student}/{att_target} sessions marked")
                            module_marked_this_term = True
                            break  # Break from batch iteration loop (will trigger module loop break)
                        
                        # Increment date for next session (excluding Sundays)
                        current_date = increment_date_excluding_sundays(current_date, days=count_marked)
                        print(f"🔁 Next session will be marked on {current_date.strftime('%d/%b/%Y')}")
                        
                        module_marked_this_term = True  # Mark that we successfully marked a module

                        # NOTE: We don't re-select the same module here because:
                        # 1. We're about to break out of the batch loop anyway (module_marked_this_term=True)
                        # 2. The module we just marked has no more pending sessions
                        # 3. Trying to re-select it will trigger "No Sessions pending" alert
                        # The table will be re-fetched in the next iteration if there are more rows
                        
                        # re-acquire table after postback for next batch iteration
                        try:
                            table = wait.until(EC.presence_of_element_located((By.ID, 'cphContentPanel_gvwSessionList')))
                        except Exception:
                            pass
                    else:
                        print(f"❌ Module marking failed after {attempts} attempts. Last alert: {last_alert_text}")

                    # loop will recompute remaining rows and continue until none left
                    # loop will recompute remaining rows and continue until none left

                # If we successfully marked a module, break out of module loop
                if module_marked_this_term:
                    if MODE == "single-module":
                        print(f"  ✅ Single-module mode: Successfully marked a module. Breaking out of module loop.")
                    else:
                        print(f"  ✅ Marked a module in this term. Checking if student reached target...")
                    break

                # After completing all modules for this term, re-establish student search
                # so that ASP.NET postbacks don't clear the search state before next term.
                try:
                    ok = ensure_student_search_and_select(student_id, term_index=term_index)
                    if ok:
                        print(f"🔁 Re-established student search for next semester {term_name}.")
                    else:
                        print("⚠️ Could not re-establish student search before next semester; continuing anyway.")
                except Exception as ex:
                    print(f"⚠️ Error while re-establishing student search: {ex}")

            # In single-module mode, stop after first term (we've marked one module)
            # In all-modules mode, stop if student has reached target
            if MODE == "single-module" and sessions_marked_for_student > 0:
                print(f"✅ Single-module mode: marked one session for {student_id}. Stopping all term processing.")
                break
            
            # Check if student has reached target
            if marked_count_for_student >= att_target:
                print(f"✅ Student {student_id} reached target ({marked_count_for_student}/{att_target}). Stopping term processing.")
                break
        # end terms/modules iteration
        students_processed += 1

        print(f"📊 Students processed: {students_processed}/{total_students} | Total marks made: {total_marks_made}")
        
        # Final status for this student
        if sessions_marked_for_student > 0:
            print(f"✅ Student {student_id}: Marked {marked_count_for_student}/{att_target} sessions total")
        elif marked_count_for_student > 0:
            print(f"⚠️ Student {student_id}: Had {marked_count_for_student} previously marked (no new markings this run)")
        else:
            print(f"❌ Student {student_id}: No attendance marked")

    except Exception as e:
        print(f"❌ Error while processing {student_id}: {e}")
        handle_alert(silent=True)
        students_processed += 1
    finally:
        # Save after every student (in finally block to ensure it always happens)
        # Ensure Marked Count column is proper integer before saving
        df['Marked Count'] = df['Marked Count'].astype(int)
        
        # DEBUG: Check if marked count was updated for this student
        try:
            current_marked_value = df.at[idx, 'Marked Count']
            print(f"🔍 DEBUG: Before save - df.at[{idx}, 'Marked Count'] = {current_marked_value}")
        except:
            print(f"🔍 DEBUG: Could not access df.at[idx, 'Marked Count']")
        print(f"🔍 DEBUG: Total marked across all students: {df['Marked Count'].sum()}")
        
        df.to_excel(EXCEL_PATH, sheet_name=SHEET_NAME, index=False, engine='openpyxl')
        print("💾 Progress saved.")
        print(f"   📊 Current marked status in memory: {df['Marked Count'].sum()}/{df['ATT'].sum()} sessions marked total")
