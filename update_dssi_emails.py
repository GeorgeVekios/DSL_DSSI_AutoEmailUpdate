"""
DSSI Email Updater
------------------
Reads the Excel sheet, finds users assigned to ASSIGNED_TO that are not yet
marked Complete, then drives Chrome to update their Username + Email fields
in the DSSI Manage Settings portal.

BEFORE RUNNING:
  1. Use 0_open_chrome_for_automation.bat to launch Chrome
  2. Log in and navigate to Settings > Users (Filter Users page)
  3. Then run this script

Usage:
    python update_dssi_emails.py           # normal run
    python update_dssi_emails.py --dry-run # preview only, no changes saved
"""

import sys
import time
import logging
import argparse

import openpyxl
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

# ── Configuration ─────────────────────────────────────────────────────────────
# Local overrides live in config.py (gitignored). If that file doesn't exist,
# the placeholders below are used — edit them before running.

try:
    from config import EXCEL_PATH, ASSIGNED_TO
except ImportError:
    EXCEL_PATH  = r"C:\path\to\your\Final_DSSI_DMG_List.xlsx"
    ASSIGNED_TO = "Your Name Here"

CHROME_DEBUG_PORT = 9222   # must match the port used in 0_open_chrome_for_automation.bat

# How long (seconds) to wait for page elements before giving up
PAGE_TIMEOUT = 30

# Max number of fill+save attempts per user (1 initial + N-1 page refreshes)
MAX_SAVE_ATTEMPTS = 2

# ─────────────────────────────────────────────────────────────────────────────

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)


# ── Excel helpers ─────────────────────────────────────────────────────────────

def load_pending_users(excel_path, assigned_to):
    """Return (workbook, worksheet, users_list, col_index_map)."""
    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Users"]

    headers = [cell.value for cell in ws[1]]
    col = {h: i for i, h in enumerate(headers)}   # 0-based index

    users = []
    for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        complete_val = str(row[col["Complete"]] or "").strip().upper()
        if row[col["Assigned To:"]] == assigned_to and complete_val != "Y":
            users.append({
                "row":        row_num,
                "first_name": row[col["User First Name"]],
                "last_name":  row[col["User Last Name"]],
                "username":   row[col["User Name"]],
                "old_email":  row[col["User Email Address"]],
                "new_email":  row[col["New Email Address"]],
            })

    return wb, ws, users, col


def mark_complete(wb, ws, row_num, col_map, excel_path):
    """Write 'Y' in the Complete column and save the workbook."""
    complete_col = col_map["Complete"] + 1   # openpyxl uses 1-based columns
    ws.cell(row=row_num, column=complete_col).value = "Y"
    wb.save(excel_path)


# ── Selenium helpers ──────────────────────────────────────────────────────────

def get_wait(driver, timeout=PAGE_TIMEOUT):
    return WebDriverWait(driver, timeout)


def wait_for_user_list(driver):
    """Block until the 'Filter Users' input is visible and clickable."""
    wait = get_wait(driver)
    return wait.until(
        EC.element_to_be_clickable((By.CSS_SELECTOR, "input[placeholder='Filter Users']"))
    )


def filter_users(driver, search_term):
    """Type search_term into the Filter Users box and wait for results."""
    box = wait_for_user_list(driver)
    box.click()
    # Select-all + delete to reliably clear (handles React-controlled inputs)
    box.send_keys(Keys.CONTROL + "a")
    box.send_keys(Keys.DELETE)
    time.sleep(0.3)
    box.send_keys(search_term)
    time.sleep(1.5)   # give the list time to filter


def find_and_click_user_row(driver, first_name, last_name):
    """
    After filtering, click the edit-user link for the matching user.
    DSSI renders each row with: <a href="/user-management-module/edit-user/{id}">
    """
    fn = first_name.strip().lower()
    ln = last_name.strip().lower()

    # Find all edit-user links on the page
    links = driver.find_elements(
        By.CSS_SELECTOR, "a[href*='/user-management-module/edit-user/']"
    )
    # Only consider links that are currently visible (filter hides non-matches)
    visible_links = [l for l in links if l.is_displayed()]

    if not visible_links:
        return False

    if len(visible_links) == 1:
        # Filter narrowed it to one — just click it
        visible_links[0].click()
        return True

    # Multiple visible results — find the one whose ancestor row contains
    # both first and last name
    for link in visible_links:
        el = link
        for _ in range(10):   # walk up at most 10 levels
            try:
                el = el.find_element(By.XPATH, "..")
                text = el.text.strip().lower()
                if fn in text and ln in text and len(text) < 500:
                    link.click()
                    return True
            except Exception:
                break

    # Last resort: click the first visible link (filter should have narrowed it)
    visible_links[0].click()
    return True


def clear_and_fill(driver, field_element, new_value):
    """
    Set the value of a React-controlled input reliably.
    Uses the native HTMLInputElement setter so React detects the change,
    then dispatches input/change events to trigger React state updates.
    """
    driver.execute_script("""
        var el = arguments[0];
        var val = arguments[1];
        var setter = Object.getOwnPropertyDescriptor(
            window.HTMLInputElement.prototype, 'value').set;
        setter.call(el, val);
        el.dispatchEvent(new Event('input',  { bubbles: true }));
        el.dispatchEvent(new Event('change', { bubbles: true }));
    """, field_element, new_value)


def find_field_by_label(driver, label_text):
    """
    Find an <input> that is associated with a <label> containing label_text.
    Tries several DOM patterns common in form frameworks.
    """
    xpaths = [
        # label immediately followed by input (siblings)
        f"//label[normalize-space()='{label_text}']/following-sibling::input[1]",
        # label text contains the text (handles 'Email (optional)')
        f"//label[contains(normalize-space(),'{label_text}')]/following-sibling::input[1]",
        # label and input share a parent container
        f"//label[contains(normalize-space(),'{label_text}')]/..//input",
        f"//label[contains(normalize-space(),'{label_text}')]/../..//input",
        # input whose placeholder or name matches
        f"//input[@placeholder='{label_text}' or @name='{label_text}']",
    ]
    for xp in xpaths:
        elements = driver.find_elements(By.XPATH, xp)
        if elements:
            return elements[0]
    return None


def _find_fields(driver, old_username):
    """
    Locate the Username and Email inputs on the User Details page.
    Returns (username_field, email_field) — either may be None.
    """
    all_inputs = driver.find_elements(By.CSS_SELECTOR, "input")
    visible_inputs = [i for i in all_inputs if i.is_displayed()]

    # Username: match by current value == old_username (no @ in username)
    old_un_lower = (old_username or "").strip().lower()
    username_field = None
    if old_un_lower:
        username_field = next(
            (i for i in visible_inputs
             if (i.get_attribute('value') or '').strip().lower() == old_un_lower),
            None
        )
    if username_field is None:
        username_field = find_field_by_label(driver, "Username")

    # Email: match by @ in current value
    email_field = next(
        (i for i in visible_inputs
         if '@' in (i.get_attribute('value') or '')),
        None
    )
    if email_field is None:
        email_field = find_field_by_label(driver, "Email")

    # Guard: same element matched for both
    if username_field is not None and email_field is not None and username_field == email_field:
        log.warning("    Username and Email resolved to the same element — clearing username_field")
        username_field = None

    return username_field, email_field


def update_user_detail(driver, old_username, new_email, dry_run=False):
    """
    On the User Details page: update Username and Email, then click Save.
    Always refreshes on entry to prevent the Save button from being stuck
    greyed-out (a consistent DSSI/React issue when fields are set via script).
    Confirmation pause shown BEFORE filling so the user can skip at any time.
    Returns True if saved, False if skipped.
    """
    _SAVE_XPATH = ("//button[@data-tag-button='true']"
                   "[contains(normalize-space(),'Save Details')]")
    _USER_DETAILS_XPATH = "//*[contains(normalize-space(),'User Details')]"

    # ── Wait for detail page to load, then refresh to unblock Save button ──
    get_wait(driver).until(EC.presence_of_element_located(
        (By.XPATH, _USER_DETAILS_XPATH)
    ))
    if not dry_run:
        log.info("    Refreshing page to ensure Save button will be active...")
        driver.refresh()
        dismiss_alert_if_present(driver, timeout=0.5)

    # Wait for form to fully render after refresh
    get_wait(driver).until(EC.presence_of_element_located(
        (By.XPATH, _USER_DETAILS_XPATH)
    ))
    time.sleep(0.8)

    # ── Dry-run: just report, no changes ───────────────────────────────────
    if dry_run:
        username_field, email_field = _find_fields(driver, old_username)
        fields_to_update = [f for f in [username_field, email_field] if f is not None]
        log.info("    [DRY RUN] Would update %d field(s) to %s", len(fields_to_update), new_email)
        return True

    # ── Confirmation pause BEFORE filling — skip available at any time ─────
    print(f"\n  >>> Ready to update: {old_username} -> {new_email}")
    print("      Press Enter to fill & save, or type 'skip' to skip this user: ", end="")
    response = input().strip().lower()
    if response == "skip":
        log.info("    Skipped by user.")
        driver.back()
        dismiss_alert_if_present(driver)
        return False

    # ── Fill fields + wait for Save button (retry with refresh if needed) ──
    save_button = None

    for attempt in range(1, MAX_SAVE_ATTEMPTS + 1):
        if attempt > 1:
            # Extra refresh on retry (first refresh already done above)
            log.warning("    Save button not enabled (attempt %d/%d) — "
                        "refreshing page and retrying...", attempt - 1, MAX_SAVE_ATTEMPTS)
            driver.refresh()
            dismiss_alert_if_present(driver, timeout=0.5)
            time.sleep(1.5)
            get_wait(driver).until(EC.presence_of_element_located(
                (By.XPATH, _USER_DETAILS_XPATH)
            ))
            time.sleep(0.8)

        username_field, email_field = _find_fields(driver, old_username)
        fields_to_update = [f for f in [username_field, email_field] if f is not None]

        if not fields_to_update:
            raise RuntimeError("Could not locate Username or Email fields.")

        log.info("    [Attempt %d/%d] Found %d field(s) (username=%s val=%r, email=%s)",
                 attempt, MAX_SAVE_ATTEMPTS, len(fields_to_update),
                 "yes" if username_field else "NO",
                 (username_field.get_attribute('value') if username_field else ""),
                 "yes" if email_field else "NO")

        for field in fields_to_update:
            log.info("    Updating field -> %s", new_email)
            clear_and_fill(driver, field, new_email)
            time.sleep(0.3)

        try:
            save_button = WebDriverWait(driver, 4).until(
                EC.element_to_be_clickable((By.XPATH, _SAVE_XPATH))
            )
            log.info("    Save button enabled on attempt %d.", attempt)
            break
        except Exception:
            if attempt >= MAX_SAVE_ATTEMPTS:
                log.warning("    Save button did not become enabled after %d attempt(s) "
                            "— skipping user.", MAX_SAVE_ATTEMPTS)
                driver.back()
                dismiss_alert_if_present(driver)
                return False

    # ── Final confirmation — verify fields look correct before saving ──────
    print(f"\n  >>> Fields filled. Check Chrome and confirm everything looks correct.")
    print("      Press Enter to SAVE, or type 'skip' to skip this user: ", end="")
    response = input().strip().lower()
    if response == "skip":
        log.info("    Skipped by user at final confirmation.")
        driver.back()
        dismiss_alert_if_present(driver)
        return False

    # ── Click Save ─────────────────────────────────────────────────────────
    log.info("    Clicking Save Details...")
    try:
        save_button.click()
    except Exception:
        log.warning("    Regular click failed — using JS click.")
        driver.execute_script("arguments[0].click();", save_button)

    # Wait for save confirmation toast; fall back to a fixed wait
    try:
        WebDriverWait(driver, 5).until(
            EC.presence_of_element_located(
                (By.XPATH, "//*[contains(normalize-space(),'saved') "
                           "or contains(normalize-space(),'success') "
                           "or contains(normalize-space(),'updated')]")
            )
        )
        log.info("    Save confirmation detected.")
    except Exception:
        log.info("    No explicit confirmation found — waiting 2 s then continuing.")
        time.sleep(2)

    return True


def dismiss_alert_if_present(driver, timeout=3):
    """Accept a browser alert if one appears within timeout seconds."""
    try:
        WebDriverWait(driver, timeout).until(EC.alert_is_present())
        alert = driver.switch_to.alert
        log.info("    Dismissing navigation alert: %r", alert.text)
        alert.accept()
    except Exception:
        pass  # No alert — that's fine


def return_to_user_list(driver):
    """Navigate back to the user list and wait for the filter box.
    Handles DSSI's 'Unsaved changes will be lost' alert that fires on back()
    even after a successful save (React navigation guard with stale state).
    """
    driver.back()
    dismiss_alert_if_present(driver)
    try:
        wait_for_user_list(driver)
    except Exception:
        # Save may have added an extra history entry — try one more back()
        driver.back()
        dismiss_alert_if_present(driver)
        wait_for_user_list(driver)


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="DSSI Email Updater")
    parser.add_argument("--dry-run", action="store_true",
                        help="Preview changes without saving them")
    args = parser.parse_args()

    if args.dry_run:
        log.info("*** DRY RUN MODE — no changes will be saved ***")

    # ── Load Excel ────────────────────────────────────────────────────────
    log.info("Loading Excel: %s", EXCEL_PATH)
    wb, ws, users, col_map = load_pending_users(EXCEL_PATH, ASSIGNED_TO)

    if not users:
        print(f"\nNo pending users found for '{ASSIGNED_TO}'. Nothing to do.")
        return

    print(f"\n{'='*65}")
    print(f"  Users to update for '{ASSIGNED_TO}': {len(users)}")
    print(f"{'='*65}")
    for u in users:
        print(f"  {u['first_name']:<15} {u['last_name']:<20}  ->  {u['new_email']}")
    print(f"{'='*65}\n")

    if args.dry_run:
        print("DRY RUN complete — no browser will be opened.")
        return

    print("Make sure you have:")
    print("  1. Opened Chrome using  0_open_chrome_for_automation.bat")
    print("  2. Logged in to DSSI")
    print("  3. Navigated to Settings → Users (the page with 'Filter Users')\n")
    input("Press Enter to connect to Chrome and begin automation...")

    # ── Attach to existing Chrome session ─────────────────────────────────
    log.info("Connecting to Chrome on port %d...", CHROME_DEBUG_PORT)
    options = Options()
    options.add_experimental_option("debuggerAddress", f"127.0.0.1:{CHROME_DEBUG_PORT}")
    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=options,
    )
    log.info("Connected. Verifying the Users list is visible...")
    wait_for_user_list(driver)   # fail fast if not on the right page
    log.info("Users list confirmed — starting automation.")

    success_count = 0
    skip_count    = 0
    fail_count    = 0
    failed_users  = []
    skipped_users = []

    for i, user in enumerate(users, 1):
        name = f"{user['first_name']} {user['last_name']}"
        log.info("[%d/%d] Processing: %s  (%s -> %s)",
                 i, len(users), name, user["username"], user["new_email"])

        try:
            # 1. Filter by full name — narrows list to one result in most cases
            filter_users(driver, f"{user['first_name']} {user['last_name']}")

            # 2. Click the matching row
            found = find_and_click_user_row(driver, user["first_name"], user["last_name"])
            if not found:
                raise RuntimeError(f"User row not found for '{name}' (username: {user['username']})")

            time.sleep(1)   # wait for detail page to load

            # 3. Update Username + Email and save
            #    Returns True = saved, False = skipped (user typed 'skip' or
            #    Save button never became enabled). When False, the function
            #    already navigated back to the user list.
            saved = update_user_detail(driver, user["username"], user["new_email"], dry_run=args.dry_run)

            if saved:
                # 4. Mark complete in Excel
                if not args.dry_run:
                    mark_complete(wb, ws, user["row"], col_map, EXCEL_PATH)
                success_count += 1
                log.info("    ✓ Done: %s", name)
                # 5. Go back to user list for next iteration
                return_to_user_list(driver)
            else:
                # Already navigated back inside update_user_detail
                skip_count += 1
                skipped_users.append(f"{name} ({user['username']})")
                log.info("    -- Skipped: %s", name)

        except Exception as exc:
            log.error("    ✗ FAILED: %s — %s", name, exc)
            fail_count += 1
            failed_users.append(f"{name} ({user['username']})")
            # Try to recover back to the user list
            try:
                return_to_user_list(driver)
            except Exception:
                log.critical("Could not return to user list. Stopping.")
                break

    # ── Summary ───────────────────────────────────────────────────────────
    print(f"\n{'='*65}")
    print(f"  COMPLETE  |  Success: {success_count}  |  Skipped: {skip_count}  |  Failed: {fail_count}")
    if skipped_users:
        print(f"\n  Skipped users (manually skipped or Save button inactive — review if needed):")
        for su in skipped_users:
            print(f"    - {su}")
    if failed_users:
        print(f"\n  Failed users (error — need manual update):")
        for fu in failed_users:
            print(f"    - {fu}")
    print(f"{'='*65}\n")

    input("Press Enter to close Chrome...")
    driver.quit()


if __name__ == "__main__":
    main()
