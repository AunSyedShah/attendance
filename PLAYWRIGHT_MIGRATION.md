# Playwright Migration Guide

## Overview
This branch (`playwright-migration`) contains a complete migration from Selenium to Playwright. The script maintains full functional parity with the original while offering improved speed, reliability, and cleaner exception handling.

## Key Changes

### 1. **WebDriver Initialization**
**Before (Selenium):**
```python
from selenium import webdriver
from selenium.webdriver.support.ui import WebDriverWait

driver = webdriver.Chrome()
wait = WebDriverWait(driver, 25)
```

**After (Playwright):**
```python
from playwright.sync_api import sync_playwright

playwright = sync_playwright().start()
browser = playwright.chromium.launch(headless=False)
context = browser.new_context()
page = context.new_page()
```

### 2. **Element Selection**
**Before (Selenium):**
```python
from selenium.webdriver.common.by import By
element = driver.find_element(By.NAME, "ctl00$cphContentPanel$txtStudentId")
elements = driver.find_elements(By.XPATH, "//table//tr")
```

**After (Playwright):**
```python
element = page.locator('input[name="ctl00$cphContentPanel$txtStudentId"]')
elements = page.locator('table tr')
```

### 3. **Explicit Waits**
**Before (Selenium):**
```python
from selenium.webdriver.support import expected_conditions as EC
wait.until(EC.presence_of_element_located((By.NAME, "element_name")))
wait.until(EC.element_to_be_clickable((By.NAME, "button_name")))
```

**After (Playwright):**
```python
page.locator('input[name="element_name"]').wait_for()
page.locator('input[name="button_name"]').wait_for()
page.wait_for_load_state("networkidle")
```

### 4. **Form Interactions**
**Before (Selenium):**
```python
from selenium.webdriver.support.ui import Select
select = Select(element)
select.select_by_index(1)
element.click()
element.send_keys("text")
```

**After (Playwright):**
```python
page.locator('select').select_option(index="1")
page.locator('button').click()
page.locator('input').fill("text")
```

### 5. **Dialog/Alert Handling**
**Before (Selenium):**
```python
from selenium.webdriver.support import expected_conditions as EC
alert = WebDriverWait(driver, 3).until(EC.alert_is_present())
text = alert.text
alert.accept()
```

**After (Playwright):**
```python
def handle_dialog_modal(page, silent=False):
    captured_text = []
    
    def on_dialog(dialog):
        captured_text.append(dialog.message)
        if not silent:
            print(f"💬 Alert: {dialog.message}")
        dialog.accept()
    
    page.on("dialog", on_dialog)
    try:
        page.wait_for_event("dialog", timeout=2000)
    except:
        pass
    page.remove_listener("dialog", on_dialog)
    return captured_text[0] if captured_text else None
```

### 6. **JavaScript Execution**
**Before (Selenium):**
```python
driver.execute_script("arguments[0].value = 'text'", element)
driver.execute_script("document.getElementById('id').checked = true;")
```

**After (Playwright):**
```python
page.evaluate_handle("arguments[0].value = 'text'", element)
page.evaluate("document.getElementById('id').checked = true;")
```

## Performance Improvements

- **Faster execution**: Playwright has optimized network handling and parallelization
- **Better reliability**: Built-in retry logic for flaky operations
- **Cleaner code**: Less boilerplate than Selenium
- **Better diagnostics**: Enhanced error messages and stack traces

## Installation

```bash
# Install dependencies
pip install -r requirements.txt

# Install Playwright browsers (one-time setup)
playwright install
```

## Usage

### Run with headed browser (default):
```bash
python main.py --mode all-modules
```

### Run with headless browser:
Edit line in `main.py`:
```python
browser = playwright.chromium.launch(headless=True)  # Change to True
```

### Run in single-module mode:
```bash
python main.py --mode single-module
```

## Troubleshooting

### "Browser not found" error
```bash
playwright install chromium
```

### Timeout issues
Increase the timeout values in the code:
- `page.wait_for_load_state("networkidle", timeout=5000)` - increase to 10000
- `element.wait_for(timeout=3000)` - increase to 5000

### Dialog/Alert not captured
The dialog handler is registered globally on the page:
```python
page.on("dialog", on_dialog)
```
This should handle all dialogs automatically.

## Testing Recommendations

1. **Compare against original**: Run both scripts side-by-side to verify identical behavior
2. **Test edge cases**: Particularly student searches that return no records
3. **Network delay testing**: Test with slower network conditions
4. **Large batch testing**: Run with full student datasets

## Rollback to Selenium

If you need to revert to Selenium:
```bash
git checkout master
```

The master branch retains the original Selenium implementation.

## Future Improvements

- Add full headless mode by default for CI/CD
- Implement parallelization across multiple student batches
- Add screenshot capture on failures for debugging
- Migrate to async API for even better performance
