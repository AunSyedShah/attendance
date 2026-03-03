import pandas as pd
from playwright.sync_api import sync_playwright, expect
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


def retry_finder(page, selector, timeout=6000, retries=3):
    """Try to find an element multiple times with Playwright."""
    last_exc = None
    for attempt in range(retries):
        try:
            element = page.locator(selector)
            element.wait_for(timeout=timeout)
            return element
        except Exception as e:
            last_exc = e
            if attempt < retries - 1:
                time.sleep(0.5)
    if last_exc:
        raise last_exc
    return None


def handle_dialog_modal(page, silent=False):
    """Handle dialog/alert if exists and return its text."""
    captured_text = []
    
    def on_dialog(dialog):
        text = dialog.message.strip()
        captured_text.append(text)
        if not silent:
            print(f"💬 Alert Message: {text}")
        dialog.accept()
    
    page.on("dialog", on_dialog)
    
    # Small wait to allow dialog to appear
    try:
        page.wait_for_event("dialog", timeout=2000)
    except:
        pass
    
    page.remove_listener("dialog", on_dialog)
    
    return captured_text[0] if captured_text else None


def increment_date_excluding_sundays(date_obj, days=1):
    """Increment date by specified days, skipping Sundays (weekday 6 in Python)."""
    for _ in range(days):
        date_obj = date_obj + timedelta(days=1)
        # If it's Sunday (weekday() returns 6), skip to Monday
        while date_obj.weekday() == 6:
            date_obj = date_obj + timedelta(days=1)
    return date_obj


def ensure_student_search_and_select(page, student_id, term_index=None, module_index=None, course_index=1):
    """Ensure the student is searched and the given term/module are selected."""
    try:
        # Set student ID and trigger search
        print(f"  📝 Setting student ID: {student_id}")
        student_input = page.locator('input[name="ctl00$cphContentPanel$txtStudentId"]')
        student_input.fill(str(student_id))
        
        print(f"  🔍 Clicking search button...")
        search_btn = page.locator('input[name="ctl00$cphContentPanel$btnSearch"]')
        search_btn.click()
        
        # Wait for page reload
        page.wait_for_load_state("networkidle", timeout=5000)
        
        # Handle 'No Record Found' alert
        alert_text = handle_dialog_modal(page, silent=True)
        if alert_text and "No Record Found" in alert_text:
            print(f"  ❌ Student not found: {alert_text}")
            return False
        
        # Wait for course dropdown
        print(f"  ⏳ Waiting for course dropdown to load...")
        course_select = page.locator('select[name="ctl00$cphContentPanel$ddlCourse"]')
        course_select.wait_for()
        print(f"  ✅ Course dropdown loaded")
        
        # Select course if present
        try:
            course_options = page.locator('select[name="ctl00$cphContentPanel$ddlCourse"] option')
            option_count = course_options.count()
            print(f"  📌 Found {option_count} course options")
            
            if option_count > course_index:
                course_select.select_option(index=str(course_index))
                course_name = page.locator(f'select[name="ctl00$cphContentPanel$ddlCourse"] option:nth-child({course_index + 1})').text_content().strip()
                print(f"  ✅ Selected course: {course_name}")
                page.wait_for_load_state("networkidle", timeout=3000)
        except Exception as ex:
            print(f"  ⚠️ Could not select course: {ex}")
        
        # Select term if provided
        if term_index is not None:
            try:
                print(f"  ⏳ Waiting for term dropdown to populate...")
                term_select = page.locator('select[name="ctl00$cphContentPanel$ddlterm"]')
                term_select.wait_for()
                
                term_options = page.locator('select[name="ctl00$cphContentPanel$ddlterm"] option')
                option_count = term_options.count()
                print(f"  📌 Found {option_count} term options")
                
                if term_index < option_count:
                    term_name = page.locator(f'select[name="ctl00$cphContentPanel$ddlterm"] option:nth-child({term_index + 1})').text_content().strip()
                    print(f"  🔄 Selecting term index {term_index}: {term_name}")
                    term_select.select_option(index=str(term_index))
                    page.wait_for_load_state("networkidle", timeout=3000)
                    print(f"  ✅ Term selected, waiting for module dropdown...")
                    
                    # Wait for module dropdown
                    module_select = page.locator('select[name="ctl00$cphContentPanel$ddlModule"]')
                    module_select.wait_for()
                    print(f"  ✅ Module dropdown populated")
            except Exception as ex:
                print(f"  ⚠️ Error selecting term: {ex}")
        
        # Select module if provided
        if module_index is not None:
            try:
                module_select = page.locator('select[name="ctl00$cphContentPanel$ddlModule"]')
                module_options = page.locator('select[name="ctl00$cphContentPanel$ddlModule"] option')
                option_count = module_options.count()
                print(f"  📌 Found {option_count} module options")
                
                if module_index < option_count:
                    module_name = page.locator(f'select[name="ctl00$cphContentPanel$ddlModule"] option:nth-child({module_index + 1})').text_content().strip()
                    print(f"  🔄 Selecting module index {module_index}: {module_name}")
                    module_select.select_option(index=str(module_index))
                    page.wait_for_load_state("networkidle", timeout=3000)
                    
                    # Click Fetch button
                    print(f"  🔘 Clicking 'Fetch Student' button...")
                    fetch_btn = page.locator('input[name="ctl00$cphContentPanel$btnFetchStudent"]')
                    fetch_btn.click()
                    page.wait_for_load_state("networkidle", timeout=5000)
                    print(f"  ✅ Fetch completed")
            except Exception as ex:
                print(f"  ⚠️ Error selecting module: {ex}")
        
        print(f"  ✅ Student search and selection completed")
        return True
    except Exception as ex:
        print(f"  ❌ Error in ensure_student_search_and_select: {ex}")
        return False


def select_module_and_fetch(page, module_index, term_name):
    """Select a module and click Fetch without re-searching the student."""
    try:
        print(f"      🔄 Selecting module index {module_index}...")
        module_select = page.locator('select[name="ctl00$cphContentPanel$ddlModule"]')
        module_options = page.locator('select[name="ctl00$cphContentPanel$ddlModule"] option')
        option_count = module_options.count()
        
        if module_index < option_count:
            module_name = page.locator(f'select[name="ctl00$cphContentPanel$ddlModule"] option:nth-child({module_index + 1})').text_content().strip()
            print(f"      🔄 Module: {module_name}")
            module_select.select_option(index=str(module_index))
            page.wait_for_load_state("networkidle", timeout=3000)
            
            # Click Fetch button
            print(f"      🔘 Clicking Fetch...")
            fetch_btn = page.locator('input[name="ctl00$cphContentPanel$btnFetchStudent"]')
            fetch_btn.click()
            page.wait_for_load_state("networkidle", timeout=3000)
            
            # Check for alerts
            print(f"      ⏳ Checking for alerts...")
            alert_text = handle_dialog_modal(page, silent=True)
            if alert_text and ("No Sessions pending" in alert_text or "available for marking" in alert_text.lower()):
                print(f"      🚫 Alert: {alert_text}")
                return False
            
            # Wait for sessions table
            print(f"      ⏳ Waiting for sessions table to load...")
            page.locator('table#cphContentPanel_gvwSessionList').wait_for()
            print(f"      ✅ Fetch completed")
            return True
        else:
            print(f"      ⚠️ Module index {module_index} out of range")
            return False
    except Exception as ex:
        print(f"      ❌ Error selecting module: {ex}")
        return False

try:
    current_date = datetime.strptime(DATE_TO_ENTER, "%d/%b/%Y")
except Exception:
    # fallback: parse as dd/mm/YYYY if user used numeric month
    current_date = datetime.strptime(DATE_TO_ENTER, "%d/%m/%Y")

# Initialize Playwright
playwright = sync_playwright().start()
browser = playwright.chromium.launch(headless=False)  # headless=False for visibility
context = browser.new_context()
page = context.new_page()

# Setup dialog handler for all dialogs
def on_dialog(dialog):
    print(f"💬 Alert: {dialog.message}")
    dialog.accept()

page.on("dialog", on_dialog)

# --- Login manually first ---
page.goto("https://aptrack.asia/")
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
        page.goto(ATTENDANCE_URL)
    except Exception as ex:
        print(f"⚠️ Error navigating to attendance URL: {ex}")
        if "invalid session id" in str(ex).lower() or "no such window" in str(ex).lower():
            print(f"❌ Browser session lost. Stopping script.")
            break
        continue

    # Reset current date for this student
    current_date = datetime.strptime(DATE_TO_ENTER, "%d/%b/%Y")
    sessions_marked_for_student = 0  # Track sessions marked for THIS student

    try:
        # Search student
        student_input = page.locator('input[name="ctl00$cphContentPanel$txtStudentId"]')
        student_input.wait_for()
        student_input.fill(str(student_id))
        
        search_btn = page.locator('input[name="ctl00$cphContentPanel$btnSearch"]')
        search_btn.click()
        page.wait_for_load_state("networkidle", timeout=3000)
        
        # Handle 'No Record Found' alert
        alert_text = handle_dialog_modal(page, silent=True)
        if alert_text and "No Record Found" in alert_text:
            print(f"🚫 Skipping {student_id} — No record found.")
            students_processed += 1
            print(f"📊 Students processed: {students_processed}/{total_students} | Total marks made: {total_marks_made}")
            continue

        # Select course if available
        course_select = page.locator('select[name="ctl00$cphContentPanel$ddlCourse"]')
        course_select.wait_for()
        course_options = page.locator('select[name="ctl00$cphContentPanel$ddlCourse"] option')
        if course_options.count() > 1:
            course_select.select_option(index="1")

        # Iterate all terms
        term_select = page.locator('select[name="ctl00$cphContentPanel$ddlterm"]')
        term_select.wait_for()
        term_options = page.locator('select[name="ctl00$cphContentPanel$ddlterm"] option')
        total_terms = term_options.count()

        for term_index in range(1, total_terms):
            # Re-acquire term select to avoid stale reference
            term_select = page.locator('select[name="ctl00$cphContentPanel$ddlterm"]')
            term_name = page.locator(f'select[name="ctl00$cphContentPanel$ddlterm"] option:nth-child({term_index + 1})').text_content().strip()
            print(f"\n📘 Checking Semester {term_name} ({term_index}/{total_terms - 1})")
            print(f"  🔄 Selecting term index {term_index}...")
            
            # Select term and wait for page reload
            term_select.select_option(index=str(term_index))
            page.wait_for_load_state("networkidle", timeout=3000)
            
            # Wait for module dropdown to be populated
            module_select = page.locator('select[name="ctl00$cphContentPanel$ddlModule"]')
            module_select.wait_for()
            module_options = page.locator('select[name="ctl00$cphContentPanel$ddlModule"] option')
            module_count = module_options.count()
            print(f"  ✅ Module dropdown has {module_count} options")
            print(f"  📌 Total modules for this semester: {module_count - 1}")

            # Module range
            if MODE == "single-module":
                print(f"  🔹 Single-module mode: will process modules until finding one with sessions")
                module_range = range(1, module_count)
            else:
                print(f"  🔹 All-modules mode: mark one module per term, then move to next term")
                module_range = range(1, module_count)

            module_marked_this_term = False

            for mod_index in module_range:
                print(f"  🧩 Processing module index {mod_index}...")
                
                # Select module and fetch
                ok = select_module_and_fetch(page, mod_index, term_name)
                if not ok:
                    print(f"    ⚠️ Could not select module or fetch - trying next module")
                    continue

                # Wait for alerts
                print(f"    ⏳ Waiting for alerts (2s)...")
                time.sleep(2)
                
                # Check for alerts
                alert_text = handle_dialog_modal(page, silent=True)
                if alert_text:
                    if "No Sessions pending" in alert_text or "available for marking" in alert_text.lower():
                        print(f"    🚫 Alert: {alert_text}")
                        print(f"    🚫 No sessions pending for this module — continuing to next module...")
                        continue

                # Get module name
                try:
                    module_select = page.locator('select[name="ctl00$cphContentPanel$ddlModule"]')
                    if mod_index < page.locator('select[name="ctl00$cphContentPanel$ddlModule"] option').count():
                        module_name = page.locator(f'select[name="ctl00$cphContentPanel$ddlModule"] option:nth-child({mod_index + 1})').text_content().strip()
                        print(f"    ✅ Module name: {module_name}")
                    else:
                        module_name = "Unknown"
                except Exception:
                    module_name = "Unknown"

                # Wait for sessions table
                try:
                    print(f"    ⏳ Waiting for sessions table...")
                    table = page.locator('table#cphContentPanel_gvwSessionList')
                    table.wait_for()
                    print(f"    ✅ Sessions table found")
                    
                    # Wait for table rows
                    rows = page.locator('table#cphContentPanel_gvwSessionList tbody tr')
                    rows.first.wait_for()
                    row_count = rows.count()
                    print(f"    📊 Found {row_count} rows in session table")
                except Exception as ex:
                    print(f"    ⚠️ Could not load sessions table: {ex}")
                    continue

                # Process sessions in this module
                iteration = 0
                while True:
                    iteration += 1
                    print(f"    🔄 Processing batch iteration {iteration}...")
                    
                    # Re-fetch table rows
                    try:
                        rows = page.locator('table#cphContentPanel_gvwSessionList tbody tr')
                        rows.first.wait_for(timeout=3000)
                    except Exception as ex:
                        print(f"      ❌ Could not re-fetch table rows: {ex}")
                        break
                    
                    row_count = rows.count()
                    print(f"      📊 Found {row_count} rows to process")
                    
                    if row_count == 0:
                        break

                    # Get row suffixes for date inputs
                    rows_to_mark_idx = []
                    for i in range(row_count):
                        try:
                            date_input = page.locator(f'table#cphContentPanel_gvwSessionList tbody tr:nth-child({i + 1}) td:nth-child(4) input[type="text"]')
                            date_id = date_input.get_attribute('id') or date_input.get_attribute('name') or ""
                            if date_id and '_' in date_id:
                                suffix = date_id.split('_')[-1]
                                rows_to_mark_idx.append(suffix)
                        except Exception:
                            continue

                    if not rows_to_mark_idx:
                        break

                    # Limit rows to mark based on target
                    remaining_to_mark = att_target - marked_count_for_student
                    rows_to_mark_idx = rows_to_mark_idx[:remaining_to_mark]
                    print(f"      🎯 Need {remaining_to_mark} more sessions to reach target. Marking {len(rows_to_mark_idx)} sessions.")

                    # Single-module mode: limit to 1 session
                    if MODE == "single-module":
                        rows_to_mark_idx = rows_to_mark_idx[:1]
                        print(f"      🔹 Single-module mode: limiting to 1 session only")

                    # Set dates for all sessions
                    date_iter = current_date
                    print(f"      📝 STEP 1: Setting incremented dates for all {len(rows_to_mark_idx)} sessions...")
                    for idx_in_batch, suffix in enumerate(rows_to_mark_idx):
                        try:
                            date_input_id = f'cphContentPanel_gvwSessionList_txtEffectiveDate_{suffix}'
                            date_input = page.locator(f'#{date_input_id}')
                            date_input.wait_for(timeout=2000)
                            date_str = date_iter.strftime('%d/%b/%Y')
                            date_input.fill(date_str)
                            print(f"      📅   Session {idx_in_batch + 1}: Date set to {date_str}")
                            date_iter = increment_date_excluding_sundays(date_iter, days=1)
                        except Exception as ex:
                            print(f"⚠️ Could not set date for row index {suffix}: {ex}")
                            continue

                    # Check all checkboxes via JavaScript
                    print(f"      ☑️  STEP 2: Checking all session checkboxes...")
                    try:
                        for suffix in rows_to_mark_idx:
                            chk_id = f'cphContentPanel_gvwSessionList_ChkSelect_{suffix}'
                            try:
                                page.evaluate(f"document.getElementById('{chk_id}').checked = true;")
                                print(f"      ☑️    Checkbox {suffix} set to checked via JavaScript")
                            except Exception as ex:
                                print(f"⚠️ Could not check checkbox {suffix}: {ex}")
                        print(f"      ✅ All checkboxes marked as checked (via JavaScript)")
                    except Exception as ex:
                        print(f"⚠️ Error checking checkboxes: {ex}")

                    # Click Mark button with retries
                    attempts = 0
                    batch_success = False
                    last_alert_text = None
                    while attempts < 3 and not batch_success:
                        attempts += 1
                        try:
                            mark_btn = page.locator('input[name="ctl00$cphContentPanel$btnMark"]')
                            mark_btn.wait_for()
                            mark_btn.click()
                            print(f"      ⏳ Waiting for page reload after Mark click...")
                            time.sleep(1)
                            
                            print(f"      ⏳ Waiting for success/failure alert...")
                            page.wait_for_event("dialog", timeout=3000)
                            # Dialog already handled by on_dialog
                            
                            # Get the alert text from context
                            # For now, assume success if no exception
                            batch_success = True
                            break

                        except Exception as ex:
                            print(f"❌ Mark action attempt {attempts} failed: {ex}")

                    if batch_success:
                        # Update counters
                        count_marked = len(rows_to_mark_idx)
                        print(f"✅ Attendance marked for {student_id}: {count_marked} sessions in module {module_name} ({term_name})")
                        
                        # Update DataFrame
                        df.at[idx, "Marked Count"] = marked_count_for_student + count_marked
                        marked_count_for_student += count_marked
                        sessions_marked_for_student += count_marked
                        
                        # Save to Excel
                        df['Marked Count'] = df['Marked Count'].astype(int)
                        df.to_excel(EXCEL_PATH, sheet_name=SHEET_NAME, index=False, engine='openpyxl')
                        print(f"   💾 Progress saved (Student: {marked_count_for_student}/{att_target} sessions marked)")
                        
                        total_marks_made += count_marked
                        
                        # Check if student reached target
                        if marked_count_for_student >= att_target:
                            print(f"🎉 Student {student_id} has reached target: {marked_count_for_student}/{att_target} sessions marked")
                            module_marked_this_term = True
                            break
                        
                        # Increment date for next session
                        current_date = increment_date_excluding_sundays(current_date, days=count_marked)
                        print(f"🔁 Next session will be marked on {current_date.strftime('%d/%b/%Y')}")
                        
                        module_marked_this_term = True
                    else:
                        print(f"❌ Module marking failed after {attempts} attempts.")

                # If successfully marked a module, break out of module loop
                if module_marked_this_term:
                    if MODE == "single-module":
                        print(f"  ✅ Single-module mode: Successfully marked a module. Breaking out of module loop.")
                    else:
                        print(f"  ✅ Marked a module in this term. Checking if student reached target...")
                    break

            # In single-module mode, stop after first term
            if MODE == "single-module" and sessions_marked_for_student > 0:
                print(f"✅ Single-module mode: marked one session for {student_id}. Stopping all term processing.")
                break
            
            # Check if student reached target
            if marked_count_for_student >= att_target:
                print(f"✅ Student {student_id} reached target ({marked_count_for_student}/{att_target}). Stopping term processing.")
                break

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
        students_processed += 1
    finally:
        # Save after every student
        df['Marked Count'] = df['Marked Count'].astype(int)
        
        try:
            current_marked_value = df.at[idx, 'Marked Count']
            print(f"🔍 DEBUG: Before save - df.at[{idx}, 'Marked Count'] = {current_marked_value}")
        except:
            print(f"🔍 DEBUG: Could not access df.at[idx, 'Marked Count']")
        print(f"🔍 DEBUG: Total marked across all students: {df['Marked Count'].sum()}")
        
        df.to_excel(EXCEL_PATH, sheet_name=SHEET_NAME, index=False, engine='openpyxl')
        print("💾 Progress saved.")
        print(f"   📊 Current marked status in memory: {df['Marked Count'].sum()}/{df['ATT'].sum()} sessions marked total")

# Cleanup
page.close()
context.close()
browser.close()
playwright.stop()

print("\n✅ Script completed!")
