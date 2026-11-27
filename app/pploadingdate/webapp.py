from __future__ import annotations

import os
import time
from dataclasses import dataclass
from pathlib import Path


class WebappStopped(Exception):
    pass


@dataclass(frozen=True)
class WebappImportResult:
    downloaded_path: Path
    selected_plan: str


def _normal(value):
    return " ".join((value or "").split()).casefold()


def _visible_inputs(driver):
    return [element for element in driver.find_elements("css selector", "input:not([type='hidden'])")
            if element.is_displayed() and element.is_enabled()]


def _field_hint(element):
    return " ".join(str(element.get_attribute(name) or "") for name in
                    ("name", "id", "placeholder", "aria-label", "autocomplete", "title")).casefold()


def _find_username(driver):
    inputs = _visible_inputs(driver)
    preferred = [element for element in inputs
                 if element.get_attribute("type") in {"text", "email", None}
                 and any(word in _field_hint(element) for word in ("user", "login", "account", "email"))]
    return preferred[0] if preferred else next(
        (element for element in inputs if element.get_attribute("type") in {"text", "email", None}), None
    )


def _click_text(driver, labels, *, timeout=25, exact=True):
    from selenium.webdriver.support.ui import WebDriverWait

    labels = tuple(_normal(label) for label in labels)

    def find(_):
        candidates = driver.find_elements("css selector", "button, a, [role='button'], input[type='submit']")
        for element in candidates:
            if not element.is_displayed() or not element.is_enabled():
                continue
            text = _normal(element.text or element.get_attribute("value"))
            if any(text == label if exact else label in text for label in labels):
                return element
        # Some controls in the legacy Webapp are exposed as a label/span inside a clickable container.
        candidates = driver.find_elements("xpath", "//*[self::span or self::div or self::li or self::label]")
        for element in candidates:
            if not element.is_displayed():
                continue
            text = _normal(element.text)
            if any(text == label if exact else label in text for label in labels):
                return element
        return False

    element = WebDriverWait(driver, timeout, poll_frequency=0.4).until(find)
    element.click()
    return element


def _login_if_needed(driver, username, password):
    from selenium.webdriver.support.ui import WebDriverWait

    password_field = next((element for element in _visible_inputs(driver)
                           if (element.get_attribute("type") or "").casefold() == "password"), None)
    if password_field is None:
        return
    username_field = _find_username(driver)
    if username_field is None:
        raise RuntimeError("ไม่พบช่อง Username บนหน้า Webapp")
    username_field.clear()
    username_field.send_keys(username)
    password_field.clear()
    password_field.send_keys(password)
    _click_text(driver, ("Login", "Log in", "เข้าสู่ระบบ"), timeout=20, exact=False)
    try:
        WebDriverWait(driver, 35, poll_frequency=0.5).until(
            lambda current: not any((element.get_attribute("type") or "").casefold() == "password"
                                     for element in _visible_inputs(current))
        )
    except Exception as exc:
        raise RuntimeError("เข้าสู่ระบบ Webapp ไม่สำเร็จ กรุณาตรวจ Username และรหัสผ่าน") from exc


def _plan_for_filename(filename, options):
    stem = _normal(Path(filename).stem)
    matches = []
    for option in options:
        name = _normal(option)
        if not name or not stem.startswith(name):
            continue
        suffix = stem[len(name):]
        if not suffix or suffix[0] in " _.-(":
            matches.append(option)
    return max(matches, key=lambda value: len(_normal(value))) if matches else None


def _select_ppl_plan(driver, filename):
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support.ui import Select

    # Match the source file prefix to the corresponding Planning option. Never fall
    # back to a default option because that could import a file into the wrong plan.
    _click_text(driver, ("Planing", "Planning"), timeout=45, exact=True)

    def find_plan_select(current):
        for element in current.find_elements("css selector", "select"):
            try:
                if not element.is_displayed() or not element.is_enabled():
                    continue
                options = [option.text.strip() for option in Select(element).options if option.text.strip()]
                if options:
                    return element, options
            except Exception:
                continue
        return False

    try:
        select_element, option_texts = WebDriverWait(driver, 20, poll_frequency=0.4).until(find_plan_select)
    except Exception as exc:
        raise RuntimeError("ไม่พบ Dropdown รายการแผนในหน้า Planning") from exc

    option_text = _plan_for_filename(filename, option_texts)
    if option_text is None:
        raise RuntimeError(
            f"ไม่พบแผนที่ตรงกับชื่อไฟล์ {Path(filename).name}; "
            f"ตัวเลือกใน Webapp: {', '.join(option_texts)}"
        )

    def selected_plan_matches(current):
        for element in current.find_elements("css selector", "select"):
            try:
                if not element.is_displayed():
                    continue
                selector = Select(element)
                labels = [_normal(option.text) for option in selector.options]
                if _normal(option_text) in labels:
                    return _normal(selector.first_selected_option.text) == _normal(option_text)
            except Exception:
                continue
        return False

    try:
        if _normal(Select(select_element).first_selected_option.text) != _normal(option_text):
            Select(select_element).select_by_visible_text(option_text)
        WebDriverWait(driver, 15, poll_frequency=0.3).until(selected_plan_matches)
    except Exception as exc:
        # Selecting an option may rerender the Planning form. Accept the change only
        # if a fresh read confirms the requested option is still selected.
        if not selected_plan_matches(driver):
            raise RuntimeError(f"เลือกแผน {option_text} ตามชื่อไฟล์ไม่สำเร็จ") from exc
    return option_text


def _webapp_page_is_usable(driver, expected_url):
    from urllib.parse import urlsplit

    try:
        actual = urlsplit(driver.current_url)
        expected = urlsplit(expected_url)
        ready_state = driver.execute_script("return document.readyState")
        body = driver.find_element("tag name", "body")
        return (actual.hostname == expected.hostname and actual.path.startswith("/bi_service")
                and ready_state in {"interactive", "complete"} and bool(body))
    except Exception:
        return False


def _file_input_has_file(driver, expected_name):
    for element in driver.find_elements("css selector", "input[type='file']"):
        try:
            value = (element.get_attribute("value") or "").replace("\\", "/")
        except Exception:
            continue
        if value.rsplit("/", 1)[-1].casefold() == expected_name.casefold():
            return True
    return False


def _select_source_file(driver, source_path):
    from selenium.common.exceptions import StaleElementReferenceException, TimeoutException
    from selenium.webdriver.support.ui import WebDriverWait

    source = Path(source_path).resolve(strict=True)

    def find_file_input(current):
        elements = current.find_elements("css selector", "input[type='file']")
        return elements[0] if elements else False

    for attempt in range(3):
        try:
            if _file_input_has_file(driver, source.name):
                return
            try:
                file_input = WebDriverWait(driver, 30, poll_frequency=0.4).until(find_file_input)
            except TimeoutException:
                raise RuntimeError("ไม่พบช่องเลือกไฟล์บนหน้า Planning") from None
            # The legacy page hides the native input behind Choose file. Expose it briefly
            # so WebDriver can set the path without opening a native dialog.
            driver.execute_script(
                "arguments[0].style.display='block';arguments[0].style.visibility='visible';"
                "arguments[0].style.opacity='1';arguments[0].style.position='fixed';"
                "arguments[0].style.zIndex='2147483647';", file_input,
            )
            file_input.send_keys(str(source))
            # Chrome may not expose the selected filename through input.value on this
            # page. send_keys returning is the reliable file selection signal; the
            # Upload helper waits until the actual button is enabled before clicking.
            return
        except StaleElementReferenceException:
            # Selecting a file can rerender the upload panel. Reacquire the input and
            # first check whether the browser already accepted the file.
            if _file_input_has_file(driver, source.name):
                return
            if attempt == 2:
                raise


def _click_button(driver, labels, timeout=25):
    from selenium.webdriver.support.ui import WebDriverWait

    labels = tuple(_normal(label) for label in labels)
    # Find and click in one browser-side operation so a framework rerender between
    # locating the WebElement and clicking it cannot leave Selenium with a stale node.
    script = r"""
        const labels = arguments[0];
        const normalize = value => String(value || '').replace(/\s+/g, ' ').trim().toLowerCase();
        const visible = element => {
            const style = window.getComputedStyle(element);
            return style.display !== 'none' && style.visibility !== 'hidden'
                && style.opacity !== '0' && element.getClientRects().length > 0
                && !element.disabled && element.getAttribute('aria-disabled') !== 'true';
        };
        const exactLabel = element => labels.includes(normalize(element.innerText) || normalize(element.value));
        let target = Array.from(document.querySelectorAll(
            "button, a, [role='button'], input[type='submit']"
        )).find(element => visible(element) && exactLabel(element));
        if (!target) {
            const label = Array.from(document.querySelectorAll('span, div, li, label'))
                .find(element => visible(element) && labels.includes(normalize(element.innerText)));
            if (label) target = label.closest("button, a, [role='button']") || label;
        }
        if (!target || !visible(target)) return false;
        target.click();
        return true;
    """
    WebDriverWait(driver, timeout, poll_frequency=0.3).until(
        lambda current: current.execute_script(script, list(labels))
    )


def _click_upload(driver, timeout=25):
    _click_button(driver, ("Upload",), timeout)


def _click_button_native(driver, labels, timeout=25):
    from selenium.common.exceptions import (
        ElementClickInterceptedException,
        ElementNotInteractableException,
        StaleElementReferenceException,
    )
    from selenium.webdriver.support.ui import WebDriverWait

    labels = {_normal(label) for label in labels}

    def click_visible_button(current):
        for element in current.find_elements("css selector", "button"):
            try:
                if (element.is_displayed() and element.is_enabled()
                        and _normal(element.text or element.get_attribute("value")) in labels):
                    element.click()
                    return True
            except (ElementClickInterceptedException, ElementNotInteractableException,
                    StaleElementReferenceException):
                continue
        return False

    WebDriverWait(driver, timeout, poll_frequency=0.3).until(click_visible_button)


def _click_plan_import(driver, timeout=25):
    _click_button_native(driver, ("Import",), timeout)


def _has_success_notice(driver):
    body = _normal(driver.find_element("tag name", "body").text)
    return ("ตรวจสอบและบันทึกข้อมูล" in body or "upload successful" in body
            or "uploaded successfully" in body or "บันทึกข้อมูลเรียบร้อย" in body)


def _dismiss_success_notice(driver, stop_event):
    deadline = time.monotonic() + 120
    while time.monotonic() < deadline:
        if stop_event.is_set():
            raise WebappStopped("หยุดระหว่างรอ Webapp ยืนยัน Import")
        try:
            if _has_success_notice(driver):
                break
        except Exception:
            pass
        time.sleep(0.5)
    else:
        raise RuntimeError("Webapp ยังไม่ยืนยันผล Import")
    try:
        _click_text(driver, ("OK", "ตกลง"), timeout=5, exact=True)
    except Exception:
        pass


def _dismiss_bi_upload_success(driver, stop_event, timeout=120):
    from selenium.webdriver.support.ui import WebDriverWait

    if stop_event.is_set():
        raise WebappStopped("หยุดก่อนส่งไฟล์ผลกลับ Webapp")

    def success_visible(current):
        if stop_event.is_set():
            raise WebappStopped("หยุดระหว่างรอ Webapp ยืนยันการส่งไฟล์ผล")
        try:
            if any(element.is_displayed() and element.is_enabled()
                   and _normal(element.text or element.get_attribute("value")) in {"ok", "ตกลง"}
                   for element in current.find_elements("css selector", "button")):
                return True
            if any(element.is_displayed() for element in current.find_elements(
                    "css selector", ".swal2-icon.swal2-success")):
                return True
            return _has_success_notice(current)
        except Exception:
            return False

    try:
        WebDriverWait(driver, timeout, poll_frequency=0.5).until(success_visible)
    except WebappStopped:
        raise
    except Exception as exc:
        raise RuntimeError("Webapp ยังไม่ยืนยันการ Import ไฟล์ผล") from exc
    _click_button_native(driver, ("OK", "ตกลง"), timeout=15)


def _wait_for_download(download_dir, timeout, stop_event):
    deadline = time.monotonic() + timeout
    stable = {}
    while time.monotonic() < deadline:
        if stop_event.is_set():
            raise WebappStopped("หยุดระหว่างรอไฟล์จาก Webapp")
        partial = list(Path(download_dir).glob("*.crdownload")) + list(Path(download_dir).glob("*.tmp"))
        candidates = [path for path in Path(download_dir).iterdir()
                      if path.is_file() and path.suffix.casefold() == ".xlsx"]
        if candidates and not partial:
            if len(candidates) > 1:
                newest = max(candidates, key=lambda path: path.stat().st_mtime_ns)
                candidates = [newest]
            path = candidates[0]
            size = path.stat().st_size
            if size > 0 and stable.get(path) == size:
                return path
            stable[path] = size
        time.sleep(0.5)
    return None


def import_and_download(source_path, download_dir, settings, password, stop_event, progress, *, plan_filename=None):
    try:
        from selenium import webdriver
        from selenium.common.exceptions import TimeoutException
        from selenium.webdriver.chrome.options import Options
        from selenium.webdriver.chrome.service import Service
    except ImportError as exc:
        raise RuntimeError("ยังไม่ได้ติดตั้ง Selenium สำหรับขั้นตอน Webapp") from exc

    download_dir = Path(download_dir).resolve()
    download_dir.mkdir(parents=True, exist_ok=True)
    for child in download_dir.iterdir():
        if child.is_file():
            child.unlink()

    options = Options()
    options.page_load_strategy = "eager"
    options.add_argument("--start-maximized")
    options.add_argument("--disable-notifications")
    options.add_argument("--disable-popup-blocking")
    options.add_experimental_option("prefs", {
        "download.default_directory": str(download_dir),
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True,
    })
    driver_path = os.environ.get("SE_CHROMEDRIVER", "").strip()
    service = Service(executable_path=driver_path) if driver_path else Service()
    driver = None
    stage = "เริ่ม Chrome"
    try:
        if stop_event.is_set():
            raise WebappStopped("หยุดก่อนเริ่ม Webapp")
        progress({"type": "status", "message": "กำลังเปิด Webapp"})
        driver = webdriver.Chrome(service=service, options=options)
        driver.set_page_load_timeout(45)
        stage = "เปิดหน้า Webapp"
        try:
            driver.get(settings["webapp_url"])
        except TimeoutException:
            if not _webapp_page_is_usable(driver, settings["webapp_url"]):
                raise RuntimeError("Webapp โหลดไม่พร้อมภายในเวลาที่กำหนด") from None
            progress({"type": "status", "message": "หน้า Webapp เปิดแล้ว กำลังรอเมนู Planning"})
        stage = "เข้าสู่ระบบ Webapp"
        _login_if_needed(driver, settings["webapp_username"], password)
        if stop_event.is_set():
            raise WebappStopped("หยุดก่อน Import เข้า Webapp")
        source_name = plan_filename or Path(source_path).name
        stage = "เลือกแผนใน Planning ตามชื่อไฟล์"
        selected_plan = _select_ppl_plan(driver, source_name)
        progress({"type": "status", "message": f"เลือกแผน {selected_plan} ตามชื่อไฟล์แล้ว"})
        progress({"type": "status", "message": "กำลัง Import ไฟล์เข้า Webapp"})
        stage = "เลือกไฟล์จาก Source"
        _select_source_file(driver, source_path)
        stage = "กด Upload"
        _click_upload(driver)
        stage = "รอ Webapp ยืนยัน Import"
        _dismiss_success_notice(driver, stop_event)

        stage = "รอไฟล์ดาวน์โหลดจาก Webapp"
        progress({"type": "status", "message": "กำลัง Download ไฟล์ทำงานจาก Webapp"})
        downloaded = _wait_for_download(download_dir, 20, stop_event)
        if downloaded is None:
            try:
                _click_text(driver, ("Download", "Download file", "ดาวน์โหลด"), timeout=5, exact=False)
            except Exception:
                pass
            downloaded = _wait_for_download(download_dir, 90, stop_event)
        if downloaded is None:
            raise RuntimeError("Import สำเร็จ แต่ไม่พบไฟล์ Excel ที่ดาวน์โหลดจาก Webapp")
        return WebappImportResult(downloaded, selected_plan)
    except WebappStopped:
        raise
    except Exception as exc:
        if isinstance(exc, RuntimeError) and str(exc).startswith(("ไม่พบ", "เข้าสู่ระบบ", "Webapp", "Import ")):
            raise
        raise RuntimeError(f"ขั้นตอน Webapp Import/Download ไม่สำเร็จระหว่าง{stage}: {type(exc).__name__}") from exc
    finally:
        if driver is not None:
            try:
                driver.quit()
            except Exception:
                pass


def upload_processed_workbook(workbook_path, plan_name, settings, password, stop_event, progress):
    """Upload the clean plan workbook back to BI Service and confirm its success alert."""
    try:
        from selenium import webdriver
        from selenium.common.exceptions import TimeoutException
        from selenium.webdriver.chrome.options import Options
        from selenium.webdriver.chrome.service import Service
    except ImportError as exc:
        raise RuntimeError("ยังไม่ได้ติดตั้ง Selenium สำหรับขั้นตอน Webapp") from exc

    workbook_path = Path(workbook_path).resolve(strict=True)
    if workbook_path.suffix.casefold() != ".xlsx" or not workbook_path.is_file():
        raise RuntimeError("ไม่พบไฟล์ Excel สำหรับส่งผลกลับ Webapp")
    if (not isinstance(plan_name, str) or not plan_name.strip()
            or Path(plan_name).name != plan_name
            or any(char in plan_name for char in '<>:/\\|?*')):
        raise RuntimeError("ชื่อแผน Webapp ไม่ปลอดภัยสำหรับใช้ตั้งชื่อไฟล์ผล")
    if workbook_path.name.casefold() != f"{plan_name}.xlsx".casefold():
        raise RuntimeError("ชื่อไฟล์ผลต้องตรงกับชื่อแผนที่เลือกใน Webapp")
    try:
        from openpyxl import load_workbook
        workbook = load_workbook(workbook_path, read_only=True, data_only=False)
        try:
            if "Sheet1" not in workbook.sheetnames:
                raise RuntimeError("ไฟล์ส่งกลับ Webapp ไม่มี Sheet1 ตาม Template")
            sheet = workbook["Sheet1"]
            if any(_normal(sheet.cell(1, column).value) == "massage"
                   for column in range(1, sheet.max_column + 1)):
                raise RuntimeError("ไฟล์ส่งกลับ Webapp ต้องไม่มีคอลัมน์รายงาน Massage")
        finally:
            workbook.close()
    except RuntimeError:
        raise
    except Exception as exc:
        raise RuntimeError("ตรวจสอบไฟล์ Excel ก่อนส่งกลับ Webapp ไม่สำเร็จ") from exc

    options = Options()
    options.page_load_strategy = "eager"
    options.add_argument("--start-maximized")
    options.add_argument("--disable-notifications")
    options.add_argument("--disable-popup-blocking")
    driver_path = os.environ.get("SE_CHROMEDRIVER", "").strip()
    service = Service(executable_path=driver_path) if driver_path else Service()
    driver = None
    stage = "เริ่ม Chrome"
    try:
        if stop_event.is_set():
            raise WebappStopped("หยุดก่อนส่งไฟล์ผลกลับ Webapp")
        progress({"type": "status", "message": "กำลังเปิด Webapp เพื่อส่งไฟล์ผลกลับ"})
        driver = webdriver.Chrome(service=service, options=options)
        driver.set_page_load_timeout(45)
        stage = "เปิดหน้า Webapp"
        try:
            driver.get(settings["webapp_url"])
        except TimeoutException:
            if not _webapp_page_is_usable(driver, settings["webapp_url"]):
                raise RuntimeError("Webapp โหลดไม่พร้อมภายในเวลาที่กำหนด") from None
        stage = "เข้าสู่ระบบ Webapp"
        _login_if_needed(driver, settings["webapp_username"], password)
        if stop_event.is_set():
            raise WebappStopped("หยุดก่อนส่งไฟล์ผลกลับ Webapp")
        stage = "เลือกแผนเดิมใน Planning"
        selected_plan = _select_ppl_plan(driver, f"{plan_name}.xlsx")
        if _normal(selected_plan) != _normal(plan_name):
            raise RuntimeError("แผนที่เลือกไม่ตรงกับแผนที่ทำรายการไว้")
        progress({"type": "status", "message": f"เลือกแผน {selected_plan} เพื่อส่งผลกลับแล้ว"})
        stage = "เลือกไฟล์ผลสำหรับ Import กลับ"
        _select_source_file(driver, workbook_path)
        if stop_event.is_set():
            raise WebappStopped("หยุดก่อน Import ไฟล์ผลกลับ Webapp")
        progress({"type": "status", "message": "กำลังกด Import ไฟล์ผลกลับ Webapp"})
        stage = "กดปุ่ม Import ไฟล์ผลกลับ Webapp"
        _click_plan_import(driver)
        progress({"type": "status", "message": "กด Import แล้ว · กำลังรอปุ่ม OK จาก Webapp"})
        stage = "รอ Webapp ยืนยันการ Import ไฟล์ผล"
        _dismiss_bi_upload_success(driver, stop_event)
        progress({"type": "status", "message": "Webapp ยืนยันการ Import ไฟล์ผลแล้ว"})
        return True
    except WebappStopped:
        raise
    except Exception as exc:
        if isinstance(exc, RuntimeError) and str(exc).startswith(("ไม่พบ", "เข้าสู่ระบบ", "Webapp", "แผนที่")):
            raise
        raise RuntimeError(f"ขั้นตอน Webapp ส่งไฟล์ผลกลับไม่สำเร็จระหว่าง{stage}: {type(exc).__name__}") from exc
    finally:
        if driver is not None:
            try:
                driver.quit()
            except Exception:
                pass

