import pickle
import re
from pathlib import Path
from typing import Any, Dict, List

from playwright.sync_api import sync_playwright, TimeoutError as PWTimeoutError


URL = "https://app.tst.mcal.codistica.net/site/f9acd400-0c7d-435c-b094-34743a1bb20f/elevators/d7e105db-d3e2-4a67-9034-1b70474e74ac/settings/automatic-tests"
COOKIES_FILE = "cookies.pkl"


def _normalize_same_site(val: Any):
    if val is None:
        return None
    s = str(val).lower()
    if s in ("lax", "laxmode"):
        return "Lax"
    if s in ("strict", "strictmode"):
        return "Strict"
    if s in ("none", "nonemode"):
        return "None"
    return None


def convert_cookies_to_playwright(pickled_obj: Any) -> List[Dict[str, Any]]:
    """
    Tries to convert a pickled cookies object into Playwright-compatible cookies.
    Supports:
      - list[dict] (selenium/export style)
      - dict name->cookie dict
      - RequestsCookieJar / http.cookiejar.CookieJar
    """
    cookies_out: List[Dict[str, Any]] = []

    # Case 1: already a list of dicts
    if isinstance(pickled_obj, list) and all(isinstance(x, dict) for x in pickled_obj):
        raw_list = pickled_obj

    # Case 2: dict of cookies
    elif isinstance(pickled_obj, dict):
        raw_list = list(pickled_obj.values())

    # Case 3: CookieJar-like
    else:
        raw_list = []
        try:
            for c in pickled_obj:
                raw_list.append({
                    "name": getattr(c, "name", None),
                    "value": getattr(c, "value", None),
                    "domain": getattr(c, "domain", None),
                    "path": getattr(c, "path", "/"),
                    "secure": bool(getattr(c, "secure", False)),
                    "httpOnly": bool(getattr(c, "httponly", False)),
                    "expires": getattr(c, "expires", None),
                })
        except TypeError:
            raise ValueError(
                "Unsupported cookies.pkl format. "
                "Expected list/dict of cookie dicts or CookieJar-like object."
            )

    for c in raw_list:
        if not isinstance(c, dict):
            continue

        name = c.get("name")
        value = c.get("value")
        domain = c.get("domain")
        path = c.get("path", "/")

        if not name or value is None:
            continue

        # expiry can be called 'expiry', 'expires', or 'expirationDate'
        expires = (
            c.get("expires")
            if c.get("expires") is not None
            else c.get("expiry")
            if c.get("expiry") is not None
            else c.get("expirationDate")
        )

        pw_cookie = {
            "name": name,
            "value": value,
            "domain": domain,
            "path": path,
            "secure": bool(c.get("secure", False)),
            "httpOnly": bool(c.get("httpOnly", c.get("httponly", False))),
        }

        same_site = _normalize_same_site(c.get("sameSite"))
        if same_site:
            pw_cookie["sameSite"] = same_site

        # Playwright expects expires as unix seconds (int). Omit for session cookies.
        if expires:
            try:
                pw_cookie["expires"] = int(expires)
            except Exception:
                pass

        cookies_out.append(pw_cookie)

    return cookies_out


def load_cookies(path: str) -> List[Dict[str, Any]]:
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"Cookies file not found: {path}")

    with p.open("rb") as f:
        obj = pickle.load(f)

    cookies = convert_cookies_to_playwright(obj)
    if not cookies:
        raise ValueError("No cookies could be loaded from cookies.pkl")

    return cookies


def run_automatic_test():
    cookies = load_cookies(COOKIES_FILE)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)  # True if you want headless
        context = browser.new_context()

        # Add cookies BEFORE opening the page
        context.add_cookies(cookies)

        page = context.new_page()

        try:
            page.goto(URL, wait_until="domcontentloaded", timeout=60_000)
            page.wait_for_load_state("networkidle", timeout=60_000)

            # If cookies were wrong/expired, you might get redirected;
            # this check helps fail clearly.
            if "login" in page.url.lower() or "auth" in page.url.lower():
                raise RuntimeError("Looks like session cookies are invalid/expired (redirected to login).")

            # ✅ Check the acknowledgment checkbox
            ack_checkbox = page.get_by_role(
                "checkbox",
                name=re.compile("I acknowledge", re.I)
            )
            if ack_checkbox.count() == 0:
                ack_checkbox = page.locator(
                    "label:has-text('I acknowledge') input[type='checkbox']"
                )

            if not ack_checkbox.is_checked():
                ack_checkbox.check()

            # ✅ Click "Run automatic tests"
            run_btn = page.get_by_role(
                "button",
                name=re.compile("Run automatic tests", re.I)
            )
            if run_btn.count() == 0:
                run_btn = page.locator("text=Run automatic tests")

            run_btn.click()

            # wait a bit to let the request fire / UI update
            page.wait_for_timeout(5000)

            print("✅ Automatic tests triggered successfully.")

        except PWTimeoutError:
            page.screenshot(path="error_timeout.png", full_page=True)
            print("❌ Timeout. Screenshot: error_timeout.png")
            raise
        except Exception as e:
            page.screenshot(path="error.png", full_page=True)
            print("❌ Error. Screenshot: error.png")
            raise
        finally:
            context.close()
            browser.close()


if __name__ == "__main__":
    run_automatic_test()
