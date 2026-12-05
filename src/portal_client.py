"""Playwright automation for logging into Crizac portal and downloading the Excel sheet."""

from __future__ import annotations

import os
import stat
from datetime import datetime
from pathlib import Path
from typing import Callable, Iterable, Optional

from playwright.sync_api import Locator, Page, TimeoutError as PlaywrightTimeoutError, sync_playwright

from .config import AppConfig

LogCallback = Callable[[str], None]

DASHBOARD_URL = "https://www.crizac.com/agent/dashboard"

USERNAME_SELECTORS = (
    'input[type="email"]',
    'input[name="email"]',
    'input[name="username"]',
    'input[id*="email" i]',
    'input[placeholder*="email" i]',
)

PASSWORD_SELECTORS = (
    'input[type="password"]',
    'input[name="password"]',
    'input[id*="pass" i]',
    'input[placeholder*="pass" i]',
)

SUBMIT_SELECTORS = (
    'button:has-text("Log in")',
    'button[type="submit"]',
    'input[type="submit"]',
    'button:has-text("Sign in")',
)

EXPORT_BUTTON_SELECTORS = (
    'button:has-text("Download data")',
    'button:has-text("Export Excel")',
    'button:has-text("Download Excel")',
    'button:has-text("Export")',
    'a[download]',
)


def _noop_log(_: str) -> None:
    return


def _first_visible(
    page: Page,
    custom_selector: str,
    role_locator: Optional[Locator],
    fallbacks: Iterable[str],
    timeout_ms: int = 8000,
) -> Optional[Locator]:
    """Return the first visible locator checking custom selector, ARIA role, then CSS fallbacks."""
    if custom_selector:
        loc = page.locator(custom_selector).first
        try:
            loc.wait_for(state="visible", timeout=timeout_ms)
            return loc
        except PlaywrightTimeoutError:
            return None

    if role_locator is not None:
        try:
            role_locator.first.wait_for(state="visible", timeout=timeout_ms)
            return role_locator.first
        except PlaywrightTimeoutError:
            pass

    for selector in fallbacks:
        loc = page.locator(selector).first
        try:
            if loc.is_visible(timeout=400):
                return loc
        except Exception:
            continue
    return None


def _is_on_login_page(page: Page, login_url: str) -> bool:
    current = page.url.lower().rstrip("/")
    return "/authentication/login" in current or current == login_url.lower().rstrip("/")


def _wait_for_login_completion(
    page: Page,
    login_url: str,
    timeout_sec: int,
    headless: bool,
    log: LogCallback,
) -> None:
    """Wait until login leaves /authentication/login; let user solve Security check in visible UI."""
    deadline_ms = timeout_sec * 1000
    poll_ms = 500
    elapsed_ms = 0
    prompted_manual = False

    while elapsed_ms < deadline_ms:
        if not _is_on_login_page(page, login_url):
            return

        security_check_visible = False
        try:
            security_check_visible = page.get_by_role("textbox", name="Security check").first.is_visible(timeout=200)
        except Exception:
            pass

        if security_check_visible or (not prompted_manual and elapsed_ms >= 3000):
            if headless:
                raise RuntimeError(
                    "Crizac requires manual verification ('Security check') on login and cannot "
                    "proceed in headless mode. Uncheck headless (HEADLESS=false) so you can enter "
                    "the Security check directly in the browser window."
                )
            if not prompted_manual:
                log(
                    "Waiting on login page — please complete the 'Security check' (if shown) "
                    "and click 'Log in' in the browser window..."
                )
                prompted_manual = True

        page.wait_for_timeout(poll_ms)
        elapsed_ms += poll_ms

    raise TimeoutError(
        f"Timed out after {timeout_sec}s waiting for login to complete. "
        "Verify your credentials or increase LOGIN_TIMEOUT_SEC."
    )


def _save_session_state(context, session_file: Path) -> None:
    """Persist local browser session state with owner-only permissions (0600)."""
    try:
        session_file.parent.mkdir(parents=True, exist_ok=True)
        context.storage_state(path=str(session_file))
        os.chmod(session_file, stat.S_IRUSR | stat.S_IWUSR)
    except OSError:
        pass


def _dismiss_dashboard_popup_if_present(page: Page, log: LogCallback) -> None:
    """Close the post-login announcement modal if it appears."""
    close_btn = page.get_by_role("button", name="Close").first
    try:
        close_btn.wait_for(state="visible", timeout=4000)
        log("Closing dashboard popup modal...")
        close_btn.click()
    except PlaywrightTimeoutError:
        pass


def _launch_browser(p, headless: bool, log: LogCallback):
    """Launch Playwright Chromium, falling back to system Chrome or Edge if needed."""
    attempts: list[tuple[str, dict]] = [
        ("Playwright Chromium", {"headless": headless}),
        ("Google Chrome", {"channel": "chrome", "headless": headless}),
        ("Microsoft Edge", {"channel": "msedge", "headless": headless}),
    ]
    last_error: Optional[Exception] = None
    for label, kwargs in attempts:
        try:
            browser = p.chromium.launch(**kwargs)
            log(f"Launched {label} (headless={headless}).")
            return browser
        except Exception as exc:
            last_error = exc
    raise RuntimeError(
        "Could not launch Chromium, Chrome, or Microsoft Edge. "
        "Install Chrome/Edge or run 'playwright install chromium'."
    ) from last_error


def download_portal_excel(config: AppConfig, log: LogCallback = _noop_log) -> Path:
    """Log into Crizac, navigate to Applications, and download the Excel data export."""
    errors = config.validate_portal()
    if errors:
        raise ValueError("Invalid portal configuration:\n- " + "\n- ".join(errors))

    config.download_dir.mkdir(parents=True, exist_ok=True)
    session_file = config.env_file.parent / ".crizac_session.json"

    with sync_playwright() as p:
        browser = _launch_browser(p, config.headless, log)
        context_kwargs = {"accept_downloads": True}
        if session_file.exists():
            context_kwargs["storage_state"] = str(session_file)
            log("Found saved local session; checking if still active...")

        context = browser.new_context(**context_kwargs)
        page = context.new_page()

        try:
            if session_file.exists():
                page.goto(DASHBOARD_URL, wait_until="domcontentloaded", timeout=30000)
                try:
                    page.wait_for_load_state("networkidle", timeout=5000)
                except PlaywrightTimeoutError:
                    pass
            else:
                page.goto(config.portal_url, wait_until="domcontentloaded", timeout=30000)

            if _is_on_login_page(page, config.portal_url):
                log(f"On login page: {page.url}")
                user_input = _first_visible(
                    page,
                    config.username_selector,
                    page.get_by_role("textbox", name="Email address"),
                    USERNAME_SELECTORS,
                    timeout_ms=15000,
                )
                if user_input is None:
                    raise RuntimeError(
                        "Could not find the 'Email address' field. "
                        "Set USERNAME_SELECTOR in .env if the form changed."
                    )

                pass_input = _first_visible(
                    page,
                    config.password_selector,
                    page.get_by_role("textbox", name="Password"),
                    PASSWORD_SELECTORS,
                    timeout_ms=5000,
                )
                if pass_input is None:
                    raise RuntimeError(
                        "Could not find the 'Password' field. "
                        "Set PASSWORD_SELECTOR in .env if the form changed."
                    )

                log("Filling portal credentials (masked from logs)...")
                user_input.fill(config.portal_username)
                pass_input.fill(config.portal_password)

                submit_btn = _first_visible(
                    page,
                    config.submit_selector,
                    page.get_by_role("button", name="Log in"),
                    SUBMIT_SELECTORS,
                    timeout_ms=5000,
                )
                if submit_btn is not None:
                    submit_btn.click()
                else:
                    pass_input.press("Enter")

                _wait_for_login_completion(
                    page=page,
                    login_url=config.portal_url,
                    timeout_sec=config.login_timeout_sec,
                    headless=config.headless,
                    log=log,
                )
                log(f"Login succeeded. Current URL: {page.url}")
                _save_session_state(context, session_file)
            else:
                log(f"Reused active session. Current URL: {page.url}")

            if config.export_page_url:
                log(f"Navigating to configured export page: {config.export_page_url}")
                page.goto(config.export_page_url, wait_until="domcontentloaded", timeout=30000)
            else:
                _dismiss_dashboard_popup_if_present(page, log)
                apps_link = page.get_by_role("link", name="Applications").first
                try:
                    apps_link.wait_for(state="visible", timeout=10000)
                    log("Opening 'Applications' section...")
                    apps_link.click()
                except PlaywrightTimeoutError:
                    if "/applications" not in page.url.lower():
                        raise RuntimeError(
                            "Could not find the 'Applications' link after login. "
                            "Set EXPORT_PAGE_URL in .env if the navigation changed."
                        )

            try:
                page.wait_for_load_state("networkidle", timeout=10000)
            except PlaywrightTimeoutError:
                pass

            timeout_ms = config.download_timeout_sec * 1000
            with page.expect_download(timeout=timeout_ms) as download_info:
                export_btn = _first_visible(
                    page,
                    config.export_button_selector,
                    None if config.export_button_selector else page.get_by_role("button", name="Download data"),
                    () if config.export_button_selector else EXPORT_BUTTON_SELECTORS,
                    timeout_ms=12000,
                )
                if export_btn is not None:
                    log("Clicking 'Download data' button...")
                    export_btn.click()
                elif not config.headless:
                    log(
                        "Could not match the 'Download data' button automatically. "
                        f"Please click it in the open browser window (waiting up to {config.download_timeout_sec}s)..."
                    )
                else:
                    raise RuntimeError(
                        "Could not find the 'Download data' button in headless mode. "
                        "Set EXPORT_BUTTON_SELECTOR in .env or test with HEADLESS=false."
                    )

            download = download_info.value
            failure = download.failure()
            if failure:
                raise RuntimeError(f"Download failed: {failure}")

            suggested = download.suggested_filename or "crizac_export.xlsx"
            ext = Path(suggested).suffix or ".xlsx"
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            target_path = config.download_dir / f"crizac_export_{timestamp}{ext}"
            download.save_as(str(target_path))

            if not target_path.exists() or target_path.stat().st_size == 0:
                raise RuntimeError(f"Downloaded file is empty or missing: {target_path}")

            log(f"Saved Excel download to: {target_path} ({target_path.stat().st_size} bytes)")
            return target_path
        finally:
            context.close()
            browser.close()
