# -*- coding: utf-8 -*-
"""
腾讯营销 · 新后台自动化（v1.0）

步骤1（一次性，默认不跑）：活动库新建产品
  页面：https://ad.qq.com/cm/asset/activity
  1. 打开活动库 → 点「新建产品」
  2. 类目搜索并选择「网服活动」
  3. 活动页类型：自定义落地页 → 填入 config 落地页链接
  4. 活动类目：品牌推广活动
  5. 活动品牌 = 产品名；活动名称 = 计划名
  6. 点「确定」提交
  调用：python tencent_ads_auto_v1.0.py --create-activity

步骤3（日常默认）：新建营销单元 + 关键词-创意
  调用：python tencent_ads_auto_v1.0.py

数据来源：
  - 账户.xlsx 状态=「启用」→ 用账户id 替换 /atlas/{uid}/
  - 产品名.xlsx 状态=「启用/禁用」；「上线次数」区分首轮和后续轮次（未上过=0）
  - config.xlsx 匹配计划名、落地页链接、出价
  - 创意步骤默认选择品牌形象「信为扬」
  - 词包管理.xlsx / creatives.csv / 本地图片

文案注入（标题/描述等 contenteditable div）：
  - 统一使用 SET_CONTENTEDITABLE_JS：beforeinput → execCommand('insertText') → input/change/focusout
  - fill_react_value / fill_meta_text 自动识别 spaui-div-input、emoji-input
  - fill_wording_group 批量加点框时复用同一套 setContentEditable

使用本地 chromedriver.exe；登录态保存在 .browser_profile。
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path

from PIL import Image

from selenium import webdriver
from selenium.common.exceptions import (
    NoSuchElementException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.remote.webelement import WebElement

from asset_paths import IMAGE_DIR
from data_loader import (
    PLATFORM_DESC_COMBINED_MAX,
    PLATFORM_TITLE_MAX,
    _lookup_ci,
    clip_by_platform_len,
    dedupe_keywords,
    ensure_account_xlsx,
    ensure_config_for_product,
    ensure_product_keywords,
    ensure_upload_count_column,
    find_product_images,
    flush_pending_product_status,
    list_config_plans,
    load_config,
    load_creatives,
    load_enabled_accounts,
    load_keywords,
    load_product_list,
    load_upload_counts,
    next_round_plan_name,
    catalog_or_plan_match,
    record_product_round_success,
    same_product_name,
    count_unused_pids,
    pick_account,
    plan_cpc_seq,
    platform_len,
    product_key,
    product_name_equal,
    resolve_landing_url,
    update_config_plan,
)

ROOT = Path(__file__).resolve().parent
ACCOUNT_XLSX = ROOT / "账户.xlsx"
ACCOUNT_ID = ""
LOGIN_URL = (
    "https://sso.e.qq.com/login/hub?service_tag=10"
    "&sso_redirect_uri=https%3A%2F%2Fad.qq.com%2F"
)
ACTIVITY_URL = "https://ad.qq.com/cm/asset/activity"
ADGROUP_ADD_URL = ""
ADMANAGE_URL = ""
CREATIVE_ADD_URL = ""

CONFIG_XLSX = ROOT / "config.xlsx"
PRODUCT_XLSX = ROOT / "产品名.xlsx"
PID_CSV = ROOT / "PID管理.csv"
KEYWORD_XLSX = ROOT / "词包管理.xlsx"
KEYWORD_TEMPLATE = ROOT / "keyword_template.txt"
CREATIVES_CSV = ROOT / "creatives" / "creatives.csv"
CREATIVES_DIR = ROOT / "creatives"
CHROMEDRIVER = ROOT / "chromedriver.exe"
PROFILE_DIR = ROOT / ".browser_profile"
LOG_DIR = ROOT / "logs"
ADGROUP_ID_FILE = LOG_DIR / "adgroup_ids.json"
_MAIN_WINDOW_HANDLE = ""

CATEGORY_NAME = "网服活动"
PAGE_TYPE = "自定义落地页"
ACTIVITY_TYPE = "品牌推广活动"
FALLBACK_ACTIVITY_PRODUCT = "360安全卫士"
BRAND_NAME = "信为扬"
MIN_IMAGE_W = 1280
MIN_IMAGE_H = 720
IMAGE_LIMIT = 400 * 1024


# ---------------------------------------------------------------------------
# 基础工具
# ---------------------------------------------------------------------------


def log(msg: str) -> None:
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)


def apply_account(uid: str, name: str = "") -> None:
    """用账户表里的 uid 拼 /atlas/{uid}/ 链接。"""
    global ACCOUNT_ID, ADGROUP_ADD_URL, ADMANAGE_URL, CREATIVE_ADD_URL
    ACCOUNT_ID = str(uid or "").strip()
    if not ACCOUNT_ID:
        raise RuntimeError("账户id为空")
    ADGROUP_ADD_URL = f"https://ad.qq.com/atlas/{ACCOUNT_ID}/search-ad/adgroups-add"
    ADMANAGE_URL = (
        f"https://ad.qq.com/atlas/{ACCOUNT_ID}/admanage/index?type=search_v3&tab=adgroup"
        "&query=%7B%22operation_status%22:%5B%22CALCULATE_STATUS_EXCLUDE_DEL%22%5D,"
        "%22system_status%22:%5B%5D%7D"
    )
    CREATIVE_ADD_URL = (
        f"https://ad.qq.com/atlas/{ACCOUNT_ID}/delivery-page/search-creatives-add?adgroup_id="
    )
    log(f"使用账户：{name or ACCOUNT_ID}（uid={ACCOUNT_ID}）")


def resolve_account(query: str = "") -> dict:
    ensure_account_xlsx(ACCOUNT_XLSX)
    enabled = load_enabled_accounts(ACCOUNT_XLSX)
    if not enabled:
        raise RuntimeError(
            f"{ACCOUNT_XLSX.name} 没有状态为「启用」的账户，请把要用的账户状态改成启用"
        )
    acc = pick_account(enabled, query)
    if not query and len(enabled) > 1:
        names = "、".join(f"{a['账户名']}({a['账户id']})" for a in enabled)
        log(f"启用账户有 {len(enabled)} 个，本次使用第一个：{names}")
    apply_account(acc["账户id"], acc["账户名"])
    return acc


def screenshot(driver: webdriver.Chrome, name: str) -> Path:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    path = LOG_DIR / f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{name}.png"
    try:
        driver.save_screenshot(str(path))
        log(f"截图 {path.name}")
    except WebDriverException as exc:
        log(f"截图失败：{exc}")
    return path


SET_CONTENTEDITABLE_JS = r"""
/* 腾讯 spaui contenteditable：只走 insertText，禁止 innerText/textContent 赋值（会显示文字但字数仍是 0/80） */
function setContentEditable(el, value) {
  const text = String(value ?? '');
  const read = () => ((el.innerText || el.textContent || '') + '').replace(/\s+/g, '');
  const want = text.replace(/\s+/g, '');
  const selectAll = () => {
    const sel = window.getSelection();
    const range = document.createRange();
    range.selectNodeContents(el);
    sel.removeAllRanges();
    sel.addRange(range);
  };
  const insert = (chunk) => {
    try {
      el.dispatchEvent(new InputEvent('beforeinput', {
        bubbles: true, cancelable: true, inputType: 'insertText', data: chunk,
      }));
    } catch (e) {}
    try {
      return !!document.execCommand('insertText', false, chunk);
    } catch (e) {
      return false;
    }
  };
  const ok = () => !want || read().includes(want.slice(0, Math.min(6, want.length)));

  el.scrollIntoView({ block: 'center', inline: 'nearest' });
  el.focus();
  el.click();
  selectAll();
  try { document.execCommand('delete', false, null); } catch (e) {}
  if (el._valueTracker) {
    try { el._valueTracker.setValue(''); } catch (e) {}
  }

  insert(text);
  if (!ok()) {
    selectAll();
    try { document.execCommand('delete', false, null); } catch (e) {}
    const step = 8;
    for (let i = 0; i < text.length; i += step) {
      insert(text.slice(i, i + step));
    }
  }

  el.dispatchEvent(new InputEvent('input', {
    bubbles: true, cancelable: false, inputType: 'insertText', data: text,
  }));
  if (el.hasAttribute('value')) el.setAttribute('value', text);
  el.dispatchEvent(new Event('change', { bubbles: true }));
  el.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true, key: 'a' }));
  el.dispatchEvent(new FocusEvent('focusout', { bubbles: true }));
  el.blur();
  return ok();
}
"""


def fill_react_value(driver: webdriver.Chrome, el: WebElement, value: str) -> None:
    """填 input/textarea；contenteditable div 自动走 setContentEditable。"""
    is_editable = driver.execute_script(
        """
        const el = arguments[0];
        return !!(
          el.isContentEditable
          || el.getAttribute('contenteditable') === 'true'
          || (el.classList && (
            el.classList.contains('spaui-div-input')
            || el.classList.contains('emoji-input')
          ))
        );
        """,
        el,
    )
    if is_editable:
        fill_contenteditable(driver, el, value)
        return
    driver.execute_script(
        """
        const el = arguments[0];
        const value = arguments[1];
        const proto = el.tagName === 'TEXTAREA'
            ? window.HTMLTextAreaElement.prototype
            : window.HTMLInputElement.prototype;
        const setter = Object.getOwnPropertyDescriptor(proto, 'value').set;
        el.focus();
        setter.call(el, value);
        el.dispatchEvent(new Event('input', { bubbles: true }));
        el.dispatchEvent(new Event('change', { bubbles: true }));
        el.blur();
        """,
        el,
        value,
    )


def fill_contenteditable(driver: webdriver.Chrome, el: WebElement, value: str) -> None:
    ok = driver.execute_script(
        SET_CONTENTEDITABLE_JS
        + """
        return setContentEditable(arguments[0], arguments[1]);
        """,
        el,
        value,
    )
    if not ok:
        raise WebDriverException(f"contenteditable 填写未生效：{(value or '')[:24]}")


def compress_image(src: Path) -> Path:
    """上传前处理：尺寸 ≥1280x720（16:9），体积 ≤400KB。"""
    src = Path(src)
    img = Image.open(src)
    orig_w, orig_h = img.size
    if img.mode in {"RGBA", "P"}:
        if img.mode == "P":
            img = img.convert("RGBA")
        bg = Image.new("RGB", img.size, (255, 255, 255))
        alpha = img.split()[-1] if img.mode == "RGBA" else None
        bg.paste(img, mask=alpha)
        img = bg
    elif img.mode != "RGB":
        img = img.convert("RGB")

    w, h = img.size
    too_small = w < MIN_IMAGE_W or h < MIN_IMAGE_H
    too_heavy = src.stat().st_size > IMAGE_LIMIT
    if too_small:
        scale = max(MIN_IMAGE_W / w, MIN_IMAGE_H / h)
        nw = max(MIN_IMAGE_W, int(round(w * scale)))
        nh = max(MIN_IMAGE_H, int(round(h * scale)))
        img = img.resize((nw, nh), Image.Resampling.LANCZOS)
        w, h = img.size
        left = max(0, (w - MIN_IMAGE_W) // 2)
        top = max(0, (h - MIN_IMAGE_H) // 2)
        img = img.crop((left, top, left + MIN_IMAGE_W, top + MIN_IMAGE_H))
        log(f"图片已放大裁切 {src.name} {orig_w}x{orig_h} → {MIN_IMAGE_W}x{MIN_IMAGE_H}")
    elif not too_heavy and src.suffix.lower() in {".jpg", ".jpeg", ".png"}:
        return src
    else:
        if max(w, h) > 1920:
            img.thumbnail((1920, 1920), Image.Resampling.LANCZOS)

    dest = Path(tempfile.gettempdir()) / f"tencent_ad_{src.stem}.jpg"
    quality = 88
    while quality >= 35:
        img.save(dest, "JPEG", quality=quality, optimize=True)
        if dest.stat().st_size <= IMAGE_LIMIT:
            log(
                f"图片已处理 {src.name} → {img.size[0]}x{img.size[1]} "
                f"{dest.stat().st_size // 1024}KB (q={quality})"
            )
            return dest
        quality -= 8
    img.save(dest, "JPEG", quality=40, optimize=True)
    return dest


def _ensure_creatives(product: str, creatives: dict) -> dict:
    hit = creatives.get(product) or _lookup_ci(creatives, product)
    if hit and hit.get("标题") and hit.get("描述"):
        return creatives
    log(f"创意缺失，开始为「{product}」自动生成…")
    sys.path.insert(0, str(CREATIVES_DIR))
    try:
        import generate_creatives as gen  # noqa: WPS433
        gen.generate_for_products([product], output=CREATIVES_CSV, append=True)
    except Exception as exc:
        log(f"自动生成创意失败（{product}）：{exc}")
        return creatives
    return load_creatives(CREATIVES_CSV)


def _ensure_images(product: str) -> list[Path]:
    images = find_product_images(product, IMAGE_DIR)
    if images:
        return images
    try:
        from tencent_ads_auto import ensure_product_images

        return ensure_product_images(product, IMAGE_DIR) or []
    except Exception as exc:
        log(f"补图失败：{exc}")
        return []


def js_click(driver: webdriver.Chrome, el: WebElement) -> None:
    try:
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
        time.sleep(0.12)
    except (StaleElementReferenceException, NoSuchElementException, WebDriverException):
        return
    try:
        el.click()
        return
    except (StaleElementReferenceException, NoSuchElementException):
        return
    except WebDriverException:
        pass
    try:
        driver.execute_script("arguments[0].click();", el)
    except (StaleElementReferenceException, NoSuchElementException, WebDriverException):
        return


def human_click(driver: webdriver.Chrome, el: WebElement, pause: float = 0.15) -> None:
    try:
        driver.execute_script(
            "arguments[0].scrollIntoView({block:'center', inline:'nearest'});",
            el,
        )
    except WebDriverException:
        pass
    time.sleep(0.2)
    try:
        ActionChains(driver).move_to_element(el).pause(pause).click().perform()
        return
    except WebDriverException:
        pass
    try:
        el.click()
        return
    except WebDriverException:
        pass
    js_click(driver, el)


def safe_click(driver: webdriver.Chrome, el: WebElement) -> bool:
    if el is None:
        return False
    try:
        if not el.is_displayed():
            return False
    except (StaleElementReferenceException, NoSuchElementException, WebDriverException):
        return False
    try:
        human_click(driver, el)
        return True
    except (StaleElementReferenceException, NoSuchElementException, WebDriverException):
        try:
            driver.execute_script("arguments[0].click();", el)
            return True
        except WebDriverException:
            return False


def wait_visible_xpath(driver: webdriver.Chrome, xpath: str, timeout: float = 20) -> WebElement:
    end = time.time() + timeout
    last: Exception | None = None
    while time.time() < end:
        try:
            for el in driver.find_elements(By.XPATH, xpath):
                if el.is_displayed():
                    return el
        except WebDriverException as exc:
            last = exc
        time.sleep(0.25)
    raise TimeoutException(f"等待元素超时：{xpath}") from last


def click_visible_text(driver: webdriver.Chrome, text: str, timeout: float = 15) -> bool:
    """模拟点击可见文案（按钮 / 标题 / label）。"""
    end = time.time() + timeout
    xps = (
        f'//button[contains(normalize-space(.), "{text}")]',
        f'//h5[normalize-space()="{text}"]',
        f'//span[normalize-space()="{text}"]',
        f'//label[contains(normalize-space(.), "{text}")]',
        f'//*[normalize-space()="{text}"]',
        f'//*[contains(normalize-space(.), "{text}")]',
    )
    while time.time() < end:
        for xp in xps:
            try:
                for el in driver.find_elements(By.XPATH, xp):
                    try:
                        if not el.is_displayed():
                            continue
                        human_click(driver, el)
                        return True
                    except WebDriverException:
                        continue
            except WebDriverException:
                continue
        time.sleep(0.25)
    return False


def page_has_text(driver: webdriver.Chrome, text: str) -> bool:
    try:
        return bool(
            driver.execute_script(
                "return ((document.body && document.body.innerText) || '').includes(arguments[0]);",
                text,
            )
        )
    except WebDriverException:
        return False


def set_checkbox_text(driver: webdriver.Chrome, label_text: str, want_checked: bool) -> bool:
    """按文案勾选/取消 spaui-checkbox。"""
    labels = driver.find_elements(By.CSS_SELECTOR, "label.spaui-checkbox")
    for lb in labels:
        try:
            if not lb.is_displayed():
                continue
            t = (lb.text or "").strip()
            if label_text not in t:
                continue
            cls = lb.get_attribute("class") or ""
            is_on = "spaui-checkbox-checked" in cls
            if is_on == want_checked:
                return True
            human_click(driver, lb)
            time.sleep(0.25)
            return True
        except WebDriverException:
            continue
    return False


def dismiss_upload_popup(driver: webdriver.Chrome) -> None:
    try:
        driver.execute_script(
            """
            const nodes = Array.from(document.querySelectorAll('button,span,i,a'));
            for (const el of nodes) {
              const t = ((el.innerText || el.getAttribute('aria-label') || '') + '').trim();
              if (t === '×' || t === 'x' || t === '关闭') {
                const box = el.closest('[class*="upload"], [class*="我的"]') || el.parentElement;
                try { el.click(); } catch (e) {}
              }
            }
            """
        )
    except WebDriverException:
        pass


def dialog_open(driver: webdriver.Chrome) -> bool:
    try:
        return bool(
            driver.execute_script(
                """
                const t = (document.body && document.body.innerText) || '';
                return t.includes('新建产品') && !!document.querySelector('.spaui-dialog-body');
                """
            )
        )
    except WebDriverException:
        return False


# ---------------------------------------------------------------------------
# 浏览器 / 登录
# ---------------------------------------------------------------------------


def _safe_current_url(driver: webdriver.Chrome) -> str:
    """页面卡死时 driver.current_url 会等满 page load timeout，改走 JS。"""
    try:
        return driver.current_url or ""
    except TimeoutException:
        pass
    except WebDriverException:
        return ""
    try:
        return str(driver.execute_script("return location.href") or "")
    except WebDriverException:
        return ""


def is_logged_in(driver: webdriver.Chrome) -> bool:
    url = _safe_current_url(driver)
    if "sso.e.qq.com" in url or "login" in url:
        return False
    return "ad.qq.com" in url


def wait_for_login(driver: webdriver.Chrome, timeout_sec: int) -> None:
    log("请在打开的 Chrome 窗口用微信 / QQ 扫码登录腾讯营销")
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        if is_logged_in(driver):
            log("登录成功")
            return
        time.sleep(1.5)
    raise RuntimeError(f"等待登录超时（{timeout_sec} 秒）。请扫码后再运行。")


def _transient_nav_error(exc: BaseException) -> bool:
    msg = str(exc).lower()
    return any(
        k in msg
        for k in (
            "err_connection_reset",
            "err_connection_closed",
            "err_connection_refused",
            "err_connection_aborted",
            "err_timed_out",
            "err_network_changed",
            "err_internet_disconnected",
            "err_empty_response",
            "err_ssl_protocol_error",
            "err_name_not_resolved",
            "timeout",
            "timed out receiving message from renderer",
        )
    )


def ensure_login(driver: webdriver.Chrome, timeout_sec: int) -> None:
    try:
        safe_navigate(driver, LOGIN_URL)
    except WebDriverException as exc:
        if not _transient_nav_error(exc):
            raise
        log("登录页打开超时或被重置，改打开 ad.qq.com 检测登录态")
        try:
            safe_navigate(driver, "https://ad.qq.com/")
        except WebDriverException as exc2:
            if not _transient_nav_error(exc2):
                raise
            log("ad.qq.com 仍超时，继续用当前页判断登录")
    time.sleep(2)
    try:
        logged = is_logged_in(driver)
    except WebDriverException as exc:
        if not _transient_nav_error(exc):
            raise
        log(f"读取登录态超时：{exc}")
        logged = False
    if logged:
        log("已使用本地登录态")
        remember_main_window(driver)
        return
    wait_for_login(driver, timeout_sec)
    remember_main_window(driver)


def _chrome_major() -> int | None:
    candidates = [
        Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
        Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
        Path.home() / r"AppData\Local\Google\Chrome\Application\chrome.exe",
    ]
    for chrome in candidates:
        if not chrome.exists():
            continue
        try:
            import subprocess

            out = subprocess.check_output(
                [
                    "powershell",
                    "-NoProfile",
                    "-Command",
                    f'(Get-Item -LiteralPath "{chrome}").VersionInfo.ProductVersion',
                ],
                text=True,
                stderr=subprocess.STDOUT,
                timeout=10,
            ).strip()
            return int(out.split(".")[0])
        except Exception:
            continue
    return None


def _driver_major(path: Path) -> int | None:
    try:
        import subprocess

        out = subprocess.check_output(
            [str(path), "--version"],
            text=True,
            stderr=subprocess.STDOUT,
            timeout=10,
        ).strip()
        parts = out.replace("ChromeDriver", "").strip().split()
        return int(parts[0].split(".")[0]) if parts else None
    except Exception:
        return None


def _kill_stale_automation(profile_dir: Path) -> None:
    """关掉占用本项目 profile 的残留 Chrome / chromedriver，避免 session not created。"""
    import subprocess

    try:
        subprocess.run(
            ["taskkill", "/F", "/IM", "chromedriver.exe"],
            capture_output=True,
            text=True,
            timeout=8,
        )
    except Exception:
        pass
    marker = str(profile_dir.resolve())
    ps = (
        "$marker = '" + marker.replace("'", "''") + "'; "
        "Get-CimInstance Win32_Process -Filter \"Name='chrome.exe'\" | ForEach-Object { "
        "  if ($_.CommandLine -and $_.CommandLine.Contains($marker)) { "
        "    Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue "
        "  } "
        "}"
    )
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps],
            capture_output=True,
            text=True,
            timeout=15,
        )
    except Exception:
        pass


def _clean_profile_locks(profile_dir: Path) -> None:
    for name in (
        "SingletonLock",
        "SingletonCookie",
        "SingletonSocket",
        "DevToolsActivePort",
        "lockfile",
    ):
        path = profile_dir / name
        try:
            if path.exists():
                path.unlink()
                log(f"已清理残留：{name}")
        except Exception as exc:
            log(f"清理 {name} 失败：{exc}")


def _chrome_options(profile_dir: Path) -> Options:
    options = Options()
    options.add_argument(f"--user-data-dir={profile_dir}")
    options.add_argument("--profile-directory=Default")
    options.add_argument("--window-size=1440,960")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--no-first-run")
    options.add_argument("--no-default-browser-check")
    options.add_argument("--lang=zh-CN")
    options.add_argument("--remote-debugging-port=0")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-popup-blocking")
    options.page_load_strategy = "eager"
    options.add_experimental_option(
        "prefs",
        {
            "profile.default_content_setting_values.popups": 2,
            "profile.managed_default_content_settings.popups": 2,
        },
    )
    options.add_experimental_option("excludeSwitches", ["enable-automation", "enable-logging"])
    options.add_experimental_option("useAutomationExtension", False)
    return options


def _start_chrome(options: Options, service: Service | None, label: str) -> webdriver.Chrome:
    if service is None:
        old = os.environ.get("SE_MANAGER_TIMEOUT")
        os.environ["SE_MANAGER_TIMEOUT"] = "20"
        try:
            driver = webdriver.Chrome(options=options)
        finally:
            if old is None:
                os.environ.pop("SE_MANAGER_TIMEOUT", None)
            else:
                os.environ["SE_MANAGER_TIMEOUT"] = old
    else:
        driver = webdriver.Chrome(service=service, options=options)
    driver.set_page_load_timeout(45)
    driver.set_script_timeout(30)
    try:
        driver.execute_cdp_cmd(
            "Page.addScriptToEvaluateOnNewDocument",
            {
                "source": (
                    "Object.defineProperty(navigator, 'webdriver', {get: () => undefined});"
                    "window.open = function(url){"
                    "  if(!url) return window;"
                    "  const u = String(url);"
                    "  if (u.startsWith('http://') || u.startsWith('https://')) window.location.href = u;"
                    "  else if (u.startsWith('//')) window.location.href = 'https:' + u;"
                    "  else if (u.startsWith('/')) window.location.href = 'https://ad.qq.com' + u;"
                    "  else window.location.href = u;"
                    "  return window;"
                    "};"
                )
            },
        )
    except WebDriverException:
        pass
    remember_main_window(driver)
    log(f"浏览器已启动（{label}）")
    return driver


def driver_alive(driver: webdriver.Chrome) -> bool:
    try:
        _ = driver.current_window_handle
        return True
    except WebDriverException:
        return False


def remember_main_window(driver: webdriver.Chrome) -> str:
    global _MAIN_WINDOW_HANDLE
    try:
        handles = driver.window_handles
        if _MAIN_WINDOW_HANDLE and _MAIN_WINDOW_HANDLE in handles:
            driver.switch_to.window(_MAIN_WINDOW_HANDLE)
        elif handles:
            _MAIN_WINDOW_HANDLE = handles[0]
            driver.switch_to.window(_MAIN_WINDOW_HANDLE)
        else:
            _MAIN_WINDOW_HANDLE = driver.current_window_handle
    except WebDriverException:
        _MAIN_WINDOW_HANDLE = ""
    return _MAIN_WINDOW_HANDLE


def ensure_single_window(driver: webdriver.Chrome) -> None:
    """关闭脚本误开的额外标签页，始终回到主窗口。"""
    global _MAIN_WINDOW_HANDLE
    try:
        handles = driver.window_handles
    except WebDriverException:
        return
    if not handles:
        return
    main = _MAIN_WINDOW_HANDLE if _MAIN_WINDOW_HANDLE in handles else handles[0]
    _MAIN_WINDOW_HANDLE = main
    for handle in list(handles):
        if handle == main:
            continue
        try:
            driver.switch_to.window(handle)
            driver.close()
            log("已关闭多余浏览器标签页")
        except WebDriverException:
            pass
    try:
        driver.switch_to.window(main)
        driver.switch_to.default_content()
    except WebDriverException:
        pass


def normalize_qq_url(url: str) -> str:
    """把腾讯广告链接规范成可 driver.get 的绝对 URL，避免 //ad.qq.com 被拼成双重域名。"""
    url = (url or "").strip()
    if not url:
        return url
    if url.startswith("http://") or url.startswith("https://"):
        return url
    if url.startswith("//"):
        return "https:" + url
    if url.startswith("/"):
        return "https://ad.qq.com" + url
    if url.startswith("ad.qq.com"):
        return "https://" + url.lstrip("/")
    return url


def _malformed_qq_url(url: str) -> bool:
    """仅识别双重域名，避免把 https://ad.qq.com/atlas 误判成畸形。"""
    u = url or ""
    return "ad.qq.com//ad.qq.com" in u or "ad.qq.com///" in u


def _recover_malformed_nav(driver: webdriver.Chrome) -> bool:
    """修复 ad.qq.com//ad.qq.com/... 这类拼错的创意页 URL。"""
    cur = driver.current_url or ""
    if not _malformed_qq_url(cur):
        return False
    m_ag = re.search(r"adgroup_id=(\d+)", cur, re.I)
    m_dc = re.search(r"dynamic_creative_id=(\d+)", cur, re.I)
    if m_ag and m_dc and ACCOUNT_ID:
        fixed = (
            f"https://ad.qq.com/atlas/{ACCOUNT_ID}/delivery-page/search-creatives-update"
            f"?adgroup_id={m_ag.group(1)}&dynamic_creative_id={m_dc.group(1)}"
        )
    elif m_ag and CREATIVE_ADD_URL:
        fixed = CREATIVE_ADD_URL + m_ag.group(1)
    else:
        return False
    log(f"检测到畸形 URL，已纠正跳转：{cur} → {fixed}")
    remember_main_window(driver)
    driver.get(fixed)
    ensure_single_window(driver)
    return True


def safe_navigate(driver: webdriver.Chrome, url: str, retries: int = 3) -> None:
    """同一窗口内跳转，并清理意外弹出的新标签页。网络闪断会重试。"""
    url = normalize_qq_url(url)
    remember_main_window(driver)
    last: Exception | None = None
    for attempt in range(1, retries + 1):
        try:
            driver.get(url)
            last = None
            break
        except WebDriverException as exc:
            last = exc
            if not _transient_nav_error(exc) or attempt >= retries:
                raise
            wait = 1.2 * attempt
            log(f"打开页面失败（{attempt}/{retries}），{wait:.1f}s 后重试")
            time.sleep(wait)
    if last is not None:
        raise last
    if _malformed_qq_url(_safe_current_url(driver)):
        _recover_malformed_nav(driver)
    ensure_single_window(driver)


def ensure_driver_alive(
    driver: webdriver.Chrome,
    login_timeout: int,
) -> webdriver.Chrome:
    """浏览器被关或 session 失效时，重启并重新登录。"""
    if driver_alive(driver):
        ensure_single_window(driver)
        return driver
    log("浏览器窗口已关闭或 session 失效，正在重新启动…")
    try:
        driver.quit()
    except WebDriverException:
        pass
    driver = create_driver()
    ensure_login(driver, login_timeout)
    remember_main_window(driver)
    return driver


def _session_dead_error(exc: BaseException) -> bool:
    msg = str(exc).lower()
    return any(
        k in msg
        for k in (
            "target window already closed",
            "web view not found",
            "invalid session id",
            "no such window",
            "disconnected",
        )
    )


def create_driver() -> webdriver.Chrome:
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    log("正在关闭残留 Chrome / chromedriver…")
    _kill_stale_automation(PROFILE_DIR)
    time.sleep(1.2)
    _clean_profile_locks(PROFILE_DIR)

    chrome_major = _chrome_major()
    local_major = _driver_major(CHROMEDRIVER) if CHROMEDRIVER.exists() else None
    log(f"Chrome 主版本={chrome_major}，本地 chromedriver 主版本={local_major}")

    last_err: Exception | None = None
    use_local = (
        CHROMEDRIVER.exists()
        and chrome_major is not None
        and local_major is not None
        and chrome_major == local_major
    )
    attempts: list[tuple[str, Service | None]] = []
    if use_local:
        attempts.append(("本地 chromedriver", Service(executable_path=str(CHROMEDRIVER))))
    else:
        log("本地 chromedriver 与 Chrome 主版本不一致，将优先使用 Selenium 自动匹配")
    attempts.append(("Selenium 自动匹配驱动", None))
    if CHROMEDRIVER.exists() and not use_local:
        attempts.append(("本地 chromedriver(强制)", Service(executable_path=str(CHROMEDRIVER))))

    options = _chrome_options(PROFILE_DIR)
    for label, service in attempts:
        try:
            return _start_chrome(options, service, label)
        except WebDriverException as exc:
            last_err = exc
            log(f"{label} 启动失败：{exc.__class__.__name__}: {str(exc).splitlines()[0]}")

    log("主 profile 启动失败，清理占用后再试一次")
    _kill_stale_automation(PROFILE_DIR)
    time.sleep(1.5)
    _clean_profile_locks(PROFILE_DIR)
    try:
        return _start_chrome(options, attempts[0][1], "主 profile 重试")
    except WebDriverException as exc:
        last_err = exc
        log(f"主 profile 重试失败：{exc.__class__.__name__}: {str(exc).splitlines()[0]}")

    fallback_profile = ROOT / ".browser_profile_fallback"
    fallback_profile.mkdir(parents=True, exist_ok=True)
    _clean_profile_locks(fallback_profile)
    try:
        driver = _start_chrome(
            _chrome_options(fallback_profile),
            attempts[0][1],
            "备用 profile",
        )
        log("已用备用 profile 启动，请重新扫码登录")
        return driver
    except WebDriverException as exc:
        last_err = exc

    raise RuntimeError(
        "无法启动 Chrome。请先关掉本脚本弹出的 Chrome 窗口后重试。"
        f" 原始错误：{last_err}"
    ) from last_err


# ---------------------------------------------------------------------------
# 数据：启用产品 + config
# ---------------------------------------------------------------------------


def _lookup_config(config_rows: list[dict[str, str]], product: str) -> dict[str, str] | None:
    for row in config_rows:
        if product_name_equal(row.get("产品名") or "", product):
            return row
    cand = [
        r
        for r in config_rows
        if same_product_name(product, r.get("产品名") or "")
    ]
    if len(cand) == 1:
        return cand[0]
    if cand:
        return min(cand, key=lambda r: abs(len(r.get("产品名") or "") - len(product)))
    return None


def build_jobs(product_filter: list[str] | None = None) -> list[dict]:
    names = list(product_filter or [])
    if not names:
        names = load_product_list(
            PRODUCT_XLSX, status_filter="启用", max_upload_count=0
        )
    if not names:
        raise SystemExit("没有启用且上线次数为 0 的产品，或用 --product 指定。")

    config_rows = load_config(CONFIG_XLSX)
    keyword_book = load_keywords(KEYWORD_XLSX) if KEYWORD_XLSX.exists() else {}
    creatives = load_creatives(CREATIVES_CSV) if CREATIVES_CSV.exists() else {}
    upload_counts = load_upload_counts(PRODUCT_XLSX)
    jobs: list[dict] = []
    for name in names:
        cfg = _lookup_config(config_rows, name)
        if cfg is None:
            try:
                written = ensure_config_for_product(
                    CONFIG_XLSX,
                    name,
                    product_xlsx=PRODUCT_XLSX,
                    pid_csv=PID_CSV,
                )
            except Exception as exc:
                log(f"跳过 {name}：config 缺失且自动补全失败：{exc}")
                continue
            if written:
                log(
                    f"已补 config：{name} 软件号={written.get('软件号')} "
                    f"新PID={written.get('新PID')} 落地页={written.get('落地页链接')}"
                )
                config_rows.append(written)
                cfg = written
            else:
                log(f"跳过 {name}：config.xlsx 中找不到，且产品名表没有软件号")
                continue
        plan = (cfg.get("计划") or "").strip() or f"{name}-cpc-1"
        landing = resolve_landing_url(
            (cfg.get("落地页链接") or "").strip(),
            cfg.get("域名", ""),
            cfg.get("软件号", ""),
            cfg.get("新PID", ""),
        )
        bid = str(cfg.get("出价") or "").strip() or "0.5"
        if not landing:
            log(f"跳过 {name}：无法拼接落地页（需域名+软件号+新PID，或填写落地页链接）")
            continue
        if not re.match(r"^https://", landing, re.I):
            log(f"跳过 {name}：落地页不是 https 开头 → {landing}")
            continue

        words: list[str] = []
        titles: list[str] = []
        descs: list[str] = []
        images: list[Path] = []
        try:
            if KEYWORD_TEMPLATE.exists():
                words = ensure_product_keywords(
                    name, keyword_book, KEYWORD_XLSX, KEYWORD_TEMPLATE
                )
            else:
                pack = _lookup_ci(keyword_book, name) or {}
                words = list(pack.get("关键词") or [])
            words, _ = dedupe_keywords(words)
        except Exception as exc:
            log(f"警告：{name} 词包加载失败：{exc}")

        try:
            creatives = _ensure_creatives(name, creatives)
            hit = creatives.get(name) or _lookup_ci(creatives, name) or {}
            titles = list(hit.get("标题") or [])[:20]
            descs = list(hit.get("描述") or [])[:20]
        except Exception as exc:
            log(f"警告：{name} 创意加载失败：{exc}")

        try:
            images = _ensure_images(name)
        except Exception as exc:
            log(f"警告：{name} 图片加载失败：{exc}")

        jobs.append(
            {
                "产品名": name,
                "计划": plan,
                "落地页链接": landing,
                "出价": bid,
                "关键词": words,
                "标题": titles,
                "描述": descs,
                "图片": images,
                "上线次数": _upload_count_of(upload_counts, name),
            }
        )
    return jobs


def preview_job(job: dict) -> None:
    print("-" * 50)
    print(f"产品名　：{job['产品名']}")
    print(f"上线次数：{job.get('上线次数', 0)}")
    print(f"计划名　：{job['计划']}")
    print(f"出价　　：{job.get('出价') or '-'}")
    print(f"落地页　：{job['落地页链接']}")
    kws = job.get("关键词") or []
    print(f"关键词　：{len(kws)} 个")
    print(f"标题　　：{len(job.get('标题') or [])} 条")
    print(f"描述　　：{len(job.get('描述') or [])} 条")
    imgs = job.get("图片") or []
    print(f"图片　　：{imgs[0].name if imgs else '未找到'}")


def _uploaded_plan_names() -> set[str]:
    return set(_load_adgroup_ids().keys())


def _upload_count_of(counts: dict[str, int], product: str) -> int:
    if product in counts:
        return counts[product]
    for name, n in counts.items():
        if product_name_equal(name, product):
            return n
    return 0


def describe_next_round(names: list[str]) -> list[dict[str, str]]:
    """只规划下一轮计划名，不写表、不占 PID。"""
    uploaded = _uploaded_plan_names()
    counts = load_upload_counts(PRODUCT_XLSX)
    rows: list[dict[str, str]] = []
    for name in names:
        plans = list_config_plans(CONFIG_XLSX, name)
        count = _upload_count_of(counts, name)
        if not plans:
            rows.append(
                {
                    "产品名": name,
                    "上线次数": str(count),
                    "当前计划": "",
                    "下一计划": "",
                    "动作": "跳过：config 无此产品",
                }
            )
            continue
        current = max(plans, key=plan_cpc_seq)
        nxt = next_round_plan_name(name, plans, uploaded, upload_count=count)
        action = "复用未上传行" if nxt in plans else "新建计划+新PID"
        rows.append(
            {
                "产品名": name,
                "上线次数": str(count),
                "当前计划": current,
                "下一计划": nxt,
                "动作": action,
            }
        )
    return rows


def prepare_next_round_configs(names: list[str]) -> tuple[list[str], int]:
    """为下一轮写入 config（{产品}-cpc-{上线次数+1} + 未用 PID）。返回 (可上线产品, 新建行数)。"""
    uploaded = _uploaded_plan_names()
    counts = load_upload_counts(PRODUCT_XLSX)
    ready: list[str] = []
    created = 0
    for name in names:
        plans = list_config_plans(CONFIG_XLSX, name)
        if not plans:
            log(f"跳过 {name}：config.xlsx 中没有第一轮计划")
            continue
        count = _upload_count_of(counts, name)
        nxt = next_round_plan_name(name, plans, uploaded, upload_count=count)
        if nxt in plans:
            log(f"第 {count + 1} 轮复用已有计划：{name} / {nxt}（当前上线次数={count}）")
            ready.append(name)
            continue
        try:
            written = update_config_plan(CONFIG_XLSX, name, nxt, pid_csv=PID_CSV)
        except PermissionError:
            log(f"跳过 {name}：写入 config 失败，未能开下一轮")
            continue
        except Exception as exc:
            log(f"跳过 {name}：追加下一轮 config 失败：{exc}")
            continue
        if not written:
            log(f"跳过 {name}：未能写入 {nxt}")
            continue
        created += 1
        log(
            f"已追加第 {count + 1} 轮：{name} → {nxt}（当前上线次数={count}），"
            f"新PID={written.get('新PID')} 落地页={written.get('落地页链接')}"
        )
        ready.append(name)
    return ready, created


# ---------------------------------------------------------------------------
# 步骤1：新建活动产品
# ---------------------------------------------------------------------------


def open_activity_page(driver: webdriver.Chrome) -> None:
    safe_navigate(driver, ACTIVITY_URL)
    end = time.time() + 40
    while time.time() < end:
        url = driver.current_url or ""
        if "sso.e.qq.com" in url or "login" in url:
            raise RuntimeError("活动库跳回登录，请重新扫码后再试")
        ready = False
        try:
            ready = bool(
                driver.execute_script(
                    """
                    const t = (document.body && document.body.innerText) || '';
                    return t.includes('活动库') || t.includes('新建产品') || t.includes('推广产品');
                    """
                )
            )
        except WebDriverException:
            pass
        if ready:
            log("活动库页面已加载")
            time.sleep(0.8)
            return
        time.sleep(0.5)
    log("活动库可能未完全渲染，继续尝试")


def click_new_product(driver: webdriver.Chrome) -> None:
    """点页面「新建产品」按钮。"""
    # 优先按 class + 文案
    candidates = driver.find_elements(
        By.CSS_SELECTOR,
        "button.l-button.spaui-button-primary, button.spaui-button-primary",
    )
    for el in candidates:
        try:
            text = (el.text or "").replace(" ", "")
            if "新建产品" in text and el.is_displayed():
                human_click(driver, el)
                log("已点击：新建产品")
                time.sleep(0.8)
                return
        except WebDriverException:
            continue

    el = wait_visible_xpath(
        driver,
        '//button[.//strong[contains(normalize-space(.),"新建产品")] or contains(.,"新建产品")]',
        timeout=25,
    )
    human_click(driver, el)
    log("已点击：新建产品")
    time.sleep(0.8)


def wait_create_dialog(driver: webdriver.Chrome, timeout: float = 20) -> None:
    end = time.time() + timeout
    while time.time() < end:
        if dialog_open(driver):
            return
        time.sleep(0.25)
    screenshot(driver, "01_no_dialog")
    raise TimeoutException("新建产品弹窗未出现")


def open_category_select(driver: webdriver.Chrome) -> None:
    """点开「类目」下拉。"""
    # 点「请选择类目」或已选类目的 selection
    for xp in (
        '//div[contains(@class,"spaui-dialog-body")]'
        '//*[contains(@class,"selection-single")]'
        '[.//span[contains(@class,"selection-single-text")]]',
        '//div[contains(@class,"spaui-dialog-body")]'
        '//span[contains(@class,"selection-single-text") and contains(.,"请选择类目")]',
        '//label[contains(@class,"meta-name-label") and contains(.,"类目")]'
        '/ancestor::div[contains(@class,"meta")][1]'
        '//*[contains(@class,"selection-single")]',
    ):
        for el in driver.find_elements(By.XPATH, xp):
            try:
                if el.is_displayed():
                    human_click(driver, el)
                    time.sleep(0.45)
                    return
            except WebDriverException:
                continue
    raise NoSuchElementException("找不到类目下拉")


def search_and_select_category(driver: webdriver.Chrome, name: str = CATEGORY_NAME) -> None:
    """在类目搜索框输入并点选「网服活动」。"""
    open_category_select(driver)

    search = None
    end = time.time() + 12
    while time.time() < end:
        for el in driver.find_elements(
            By.CSS_SELECTOR,
            'input.spaui-input[placeholder="搜索"], input[placeholder="搜索"]',
        ):
            try:
                if el.is_displayed():
                    search = el
                    break
            except WebDriverException:
                continue
        if search is not None:
            break
        time.sleep(0.25)
    if search is None:
        screenshot(driver, "01_no_category_search")
        raise TimeoutException("类目搜索框未出现")

    human_click(driver, search)
    fill_react_value(driver, search, name)
    try:
        search.send_keys(Keys.SPACE)
        search.send_keys(Keys.BACK_SPACE)
    except WebDriverException:
        pass
    time.sleep(0.6)
    log(f"已搜索类目：{name}")

    # 点树节点「网服活动」
    end = time.time() + 12
    while time.time() < end:
        for el in driver.find_elements(
            By.XPATH,
            f'//div[contains(@class,"spaui-tree-name") and (@title="{name}" or normalize-space()="{name}")]'
            f'/ancestor::label[contains(@class,"spaui-tree-checkbox") or contains(@class,"spaui-radio")][1]',
        ):
            try:
                if el.is_displayed():
                    human_click(driver, el)
                    log(f"已选择类目：{name}")
                    time.sleep(0.8)
                    return
            except WebDriverException:
                continue
        # 直接点名称文字
        for el in driver.find_elements(
            By.XPATH,
            f'//div[contains(@class,"spaui-tree-name") and normalize-space()="{name}"]',
        ):
            try:
                if el.is_displayed():
                    human_click(driver, el)
                    log(f"已选择类目：{name}")
                    time.sleep(0.8)
                    return
            except WebDriverException:
                continue
        time.sleep(0.3)

    screenshot(driver, "01_no_category_option")
    raise TimeoutException(f"找不到类目选项：{name}")


def click_radio_by_text(driver: webdriver.Chrome, text: str, timeout: float = 15) -> None:
    """在弹窗内按文案点 spaui-radio。"""
    end = time.time() + timeout
    while time.time() < end:
        # 整块 label
        for el in driver.find_elements(
            By.XPATH,
            f'//div[contains(@class,"spaui-dialog-body")]'
            f'//label[contains(@class,"spaui-radio")]'
            f'[.//span[contains(@class,"spaui-radio-text") and normalize-space()="{text}"] '
            f'or contains(normalize-space(.), "{text}")]',
        ):
            try:
                if not el.is_displayed():
                    continue
                human_click(driver, el)
                log(f"已选择：{text}")
                time.sleep(0.45)
                return
            except WebDriverException:
                continue
        # 点 radio-indicator
        for el in driver.find_elements(
            By.XPATH,
            f'//div[contains(@class,"spaui-dialog-body")]'
            f'//span[contains(@class,"spaui-radio-text") and normalize-space()="{text}"]'
            f'/preceding-sibling::span[contains(@class,"spaui-radio-indicator")][1]',
        ):
            try:
                if el.is_displayed():
                    human_click(driver, el)
                    log(f"已选择：{text}")
                    time.sleep(0.45)
                    return
            except WebDriverException:
                continue
        time.sleep(0.25)
    screenshot(driver, f"01_no_radio_{text}")
    raise TimeoutException(f"找不到单选项：{text}")


def fill_dialog_input(driver: webdriver.Chrome, placeholder: str, value: str) -> None:
    """按 placeholder 填弹窗内 input。"""
    end = time.time() + 12
    target = None
    while time.time() < end:
        for el in driver.find_elements(
            By.CSS_SELECTOR,
            f'div.spaui-dialog-body input.meta-input[placeholder="{placeholder}"], '
            f'div.spaui-dialog-body input.spaui-input[placeholder="{placeholder}"]',
        ):
            try:
                if el.is_displayed():
                    target = el
                    break
            except WebDriverException:
                continue
        if target is not None:
            break
        time.sleep(0.25)
    if target is None:
        screenshot(driver, f"01_no_input_{placeholder[:8]}")
        raise TimeoutException(f"找不到输入框：{placeholder}")

    human_click(driver, target)
    fill_react_value(driver, target, value)
    # 再触发一次 input，确保 React 校验刷新「确定」按钮
    try:
        target.send_keys(Keys.END)
    except WebDriverException:
        pass
    time.sleep(0.25)
    log(f"已填写「{placeholder}」：{value[:80]}{'…' if len(value) > 80 else ''}")


def _is_disabled_btn(el: WebElement) -> bool:
    try:
        if el.get_attribute("disabled") is not None:
            # disabled="" 也算禁用；但空字符串属性在 Selenium 里可能是 ""
            disabled = el.get_attribute("disabled")
            if disabled is not None and str(disabled).lower() not in ("false", "null"):
                # HTML boolean: presence means disabled (including "")
                # 例外：某些框架写 disabled="false"
                if str(disabled).lower() == "false":
                    return False
                return True
        if el.get_attribute("aria-disabled") == "true":
            return True
        cls = el.get_attribute("class") or ""
        if "is-disabled" in cls or "spaui-button-disabled" in cls:
            return True
        return False
    except WebDriverException:
        return True


def find_dialog_confirm_button(driver: webdriver.Chrome) -> WebElement | None:
    """定位新建产品弹窗底部「确定」：<button class="spaui-button spaui-button-primary">确定</button>"""
    selectors = [
        # 用户提供的真实节点
        'div.spaui-dialog-footer button.spaui-button.spaui-button-primary',
        'div.spaui-dialog-content button.spaui-button.spaui-button-primary',
        'div.spaui-dialog-footer a.spaui-button.spaui-button-primary',
        'div.spaui-dialog-content a.spaui-button.spaui-button-primary',
        'button.spaui-button.spaui-button-primary',
    ]
    for css in selectors:
        try:
            for el in driver.find_elements(By.CSS_SELECTOR, css):
                try:
                    if not el.is_displayed():
                        continue
                    text = (el.text or "").strip().replace(" ", "")
                    if text not in {"确定", "确认"} and "确定" not in text and "确认" not in text:
                        continue
                    return el
                except WebDriverException:
                    continue
        except WebDriverException:
            continue
    # XPath 兜底
    for xp in (
        '//div[contains(@class,"spaui-dialog")]//button[contains(@class,"spaui-button-primary")'
        ' and (normalize-space()="确定" or normalize-space()="确认")]',
        '//div[contains(@class,"spaui-dialog")]//a[contains(@class,"spaui-button-primary")'
        ' and (normalize-space()="确定" or normalize-space()="确认")]',
        '//button[contains(@class,"spaui-button-primary") and normalize-space()="确定"]',
    ):
        try:
            for el in driver.find_elements(By.XPATH, xp):
                try:
                    if el.is_displayed():
                        return el
                except WebDriverException:
                    continue
        except WebDriverException:
            continue
    return None


def click_dialog_confirm(driver: webdriver.Chrome, timeout: float = 25) -> None:
    """填完后点弹窗「确定」按钮。"""
    end = time.time() + timeout
    last_disabled = False
    while time.time() < end:
        el = find_dialog_confirm_button(driver)
        if el is None:
            time.sleep(0.3)
            continue
        if _is_disabled_btn(el):
            last_disabled = True
            time.sleep(0.35)
            continue
        try:
            human_click(driver, el)
            log("已点击弹窗「确定」")
            time.sleep(1.0)
            # 若还有二次确认弹窗，再点一次
            time.sleep(0.5)
            again = find_dialog_confirm_button(driver)
            if again is not None and not _is_disabled_btn(again) and dialog_open(driver):
                # 仅当弹窗仍在且文案像确认框时再点
                body = ""
                try:
                    body = driver.execute_script(
                        "return (document.body && document.body.innerText) || '';"
                    ) or ""
                except WebDriverException:
                    pass
                if any(k in body for k in ("确认", "提交", "确定要", "新建产品")):
                    try:
                        human_click(driver, again)
                        log("已点击二次「确定/确认」")
                        time.sleep(0.8)
                    except WebDriverException:
                        pass
            return
        except WebDriverException:
            time.sleep(0.3)
            continue

    screenshot(driver, "01_confirm_disabled")
    hint = "仍处于禁用" if last_disabled else "未找到"
    raise TimeoutException(
        f"弹窗「确定」{hint}（<button class=\"spaui-button spaui-button-primary\">确定</button>）"
    )


def wait_dialog_closed(driver: webdriver.Chrome, timeout: float = 20) -> bool:
    end = time.time() + timeout
    while time.time() < end:
        if not dialog_open(driver):
            return True
        time.sleep(0.3)
    return False


def dismiss_create_dialog(driver: webdriver.Chrome) -> None:
    """关掉新建产品弹窗，方便继续下一条。"""
    try:
        for btn in driver.find_elements(
            By.CSS_SELECTOR,
            "button.spaui-dialog-close, "
            "div.spaui-dialog-footer button.spaui-button-default",
        ):
            if btn.is_displayed():
                human_click(driver, btn)
                time.sleep(0.4)
                break
    except WebDriverException:
        pass


def create_one_activity(
    driver: webdriver.Chrome,
    job: dict[str, str],
    skip_confirm: bool,
    *,
    reload_page: bool = True,
) -> None:
    """新建单个活动产品（步骤1 的单条）。"""
    product = job["产品名"]
    plan = job["计划"]
    landing = job["落地页链接"]

    log("=" * 60)
    log(f"新建活动产品：{product} / {plan}")

    if reload_page:
        open_activity_page(driver)
    click_new_product(driver)
    wait_create_dialog(driver)
    screenshot(driver, "01_dialog_open")

    # 1) 类目 → 网服活动
    search_and_select_category(driver, CATEGORY_NAME)
    time.sleep(0.5)

    # 2) 活动页类型 → 自定义落地页 → 填链接
    click_radio_by_text(driver, PAGE_TYPE)
    fill_dialog_input(driver, "请输入自定义链接，需要 https 开头", landing)

    # 3) 活动类目 → 品牌推广活动
    click_radio_by_text(driver, ACTIVITY_TYPE)

    # 4) 活动品牌 = 产品名；活动名称 = 计划名
    fill_dialog_input(driver, "请输入活动品牌", product)
    fill_dialog_input(driver, "请输入活动名称", plan)
    screenshot(driver, f"01_filled_{product}")

    if skip_confirm:
        log("已跳过点击确定（--skip-confirm）")
        return

    click_dialog_confirm(driver)
    if wait_dialog_closed(driver, timeout=25):
        log(f"完成：{product} 活动产品已提交")
    else:
        # 可能有校验提示
        hint = ""
        try:
            hint = driver.execute_script(
                """
                const t = (document.body && document.body.innerText) || '';
                const keys = ['请', '不能', '失败', '错误', '重复', '必填'];
                const lines = t.split(/\\n+/).map(s => s.trim()).filter(Boolean);
                const hits = [];
                for (const line of lines) {
                  if (line.length < 4 || line.length > 60) continue;
                  if (keys.some(k => line.includes(k))) hits.push(line);
                  if (hits.length >= 3) break;
                }
                return hits.join(' | ');
                """
            ) or ""
        except WebDriverException:
            pass
        screenshot(driver, f"01_still_open_{product}")
        raise TimeoutException(
            f"点确定后弹窗未关闭" + (f"；提示：{hint}" if hint else "")
        )


def step_batch_create_activities(
    driver: webdriver.Chrome,
    jobs: list[dict[str, str]],
    skip_confirm: bool = False,
) -> int:
    """步骤1（一次性）：批量在活动库新建产品。

    独立函数，可由 main() 调用；后续投放步骤不要写进这里。
    返回失败条数。
    """
    if not jobs:
        log("步骤1：没有待新建的活动产品，跳过")
        return 0

    log(f"步骤1：批量新建活动产品，共 {len(jobs)} 个（一次性）")
    open_activity_page(driver)
    failed = 0
    for i, job in enumerate(jobs):
        try:
            create_one_activity(
                driver,
                job,
                skip_confirm=skip_confirm,
                reload_page=False,
            )
            time.sleep(1.0)
        except Exception as exc:
            failed += 1
            log(f"{job['产品名']} 失败：{exc}")
            screenshot(driver, f"error_activity_{job['产品名']}")
            dismiss_create_dialog(driver)
            # 弹窗关不掉时刷新活动库再继续
            if dialog_open(driver):
                open_activity_page(driver)
            continue
        # 下一条前确保回到列表页
        if i + 1 < len(jobs) and dialog_open(driver) and not skip_confirm:
            dismiss_create_dialog(driver)
            if dialog_open(driver):
                open_activity_page(driver)

    if failed:
        log(f"步骤1完成：失败 {failed}/{len(jobs)} 个")
    else:
        log(f"步骤1完成：全部成功 {len(jobs)} 个")
    return failed


# ---------------------------------------------------------------------------
# 步骤3：新建营销单元 + 关键词-创意
# ---------------------------------------------------------------------------


def open_adgroup_page(driver: webdriver.Chrome) -> None:
    safe_navigate(driver, ADGROUP_ADD_URL)
    end = time.time() + 40
    while time.time() < end:
        url = driver.current_url or ""
        if "sso.e.qq.com" in url or "login" in url:
            raise RuntimeError("营销单元页跳回登录，请重新扫码后再试")
        if page_has_text(driver, "线索留资") or page_has_text(driver, "营销目的"):
            log("营销单元新建页已加载")
            time.sleep(0.8)
            return
        time.sleep(0.4)
    log("营销单元页可能未完全渲染，继续尝试")


def click_lead_goal(driver: webdriver.Chrome) -> None:
    """点营销目的「线索留资」。"""
    for el in driver.find_elements(By.CSS_SELECTOR, "button.l-scenes-btn"):
        try:
            if el.is_displayed() and "线索留资" in (el.text or ""):
                human_click(driver, el)
                log("已选择营销目的：线索留资")
                time.sleep(0.8)
                return
        except WebDriverException:
            continue
    if not click_visible_text(driver, "线索留资", timeout=12):
        screenshot(driver, "03_no_lead")
        raise TimeoutException("找不到「线索留资」")
    log("已选择营销目的：线索留资")
    time.sleep(0.8)


def click_activity_product_type(driver: webdriver.Chrome) -> None:
    """推广产品选「活动」。"""
    for el in driver.find_elements(
        By.CSS_SELECTOR,
        'button[data-value="MARKETING_TARGET_TYPE_ACTIVITY"]',
    ):
        try:
            if el.is_displayed():
                human_click(driver, el)
                log("推广产品已选：活动")
                time.sleep(0.5)
                return
        except WebDriverException:
            continue
    click_visible_text(driver, "活动", timeout=8)
    log("推广产品已选：活动")
    time.sleep(0.5)


def open_product_picker(driver: webdriver.Chrome) -> None:
    for el in driver.find_elements(
        By.CSS_SELECTOR,
        'button[data-hottag="EDU.AssetID.OpenDialog"], button.l-goto-button',
    ):
        try:
            if el.is_displayed() and "请选择产品" in (el.text or ""):
                human_click(driver, el)
                log("已点击：请选择产品")
                break
        except WebDriverException:
            continue
    else:
        if not click_visible_text(driver, "请选择产品", timeout=10):
            raise TimeoutException("找不到「请选择产品」")
        log("已点击：请选择产品")

    end = time.time() + 12
    while time.time() < end:
        if driver.find_elements(
            By.CSS_SELECTOR,
            ".spaui-dialog.lesson-dialog, #sdpa-product-search, .spaui-dialog-new",
        ) and (
            page_has_text(driver, "选择产品") or page_has_text(driver, "搜索产品名称")
        ):
            time.sleep(0.35)
            return
        time.sleep(0.25)
    log("警告：产品弹窗可能未完全打开，继续尝试")


def _product_dialog_names(driver: webdriver.Chrome) -> list[str]:
    try:
        names = driver.execute_script(
            """
            const dlg = document.querySelector(
              '.spaui-dialog.lesson-dialog, .spaui-dialog-new, .spaui-dialog'
            );
            if (!dlg) return [];
            return Array.from(dlg.querySelectorAll('ul.selection-results .odc-titlebar-title'))
              .map(el => ((el.innerText || '') + '').trim())
              .filter(Boolean)
              .slice(0, 20);
            """
        )
        return [str(x) for x in (names or [])]
    except WebDriverException:
        return []


def _open_product_dropdown(driver: webdriver.Chrome) -> None:
    """产品列表是弹窗里的下拉，未展开时要点「请选择」。"""
    try:
        opened = driver.execute_script(
            """
            const dlg = document.querySelector(
              '.spaui-dialog.lesson-dialog, .spaui-dialog-new, .spaui-dialog'
            );
            if (!dlg) return false;
            if (dlg.querySelector('ul.selection-results li')) return true;
            const ph = Array.from(dlg.querySelectorAll(
              '.selection-single, .spaui-selection-item-content, .selection-single-text'
            )).find(el => ((el.innerText || '') + '').includes('请选择'));
            if (ph) { ph.click(); return true; }
            return false;
            """
        )
        if opened:
            time.sleep(0.4)
    except WebDriverException:
        pass


def wait_product_results(driver: webdriver.Chrome, timeout: float = 15) -> bool:
    end = time.time() + timeout
    while time.time() < end:
        names = _product_dialog_names(driver)
        if names:
            return True
        _open_product_dropdown(driver)
        time.sleep(0.3)
    return False


def _click_product_list_item(driver: webdriver.Chrome, name: str) -> bool:
    """只点弹窗产品列表里的 radio，避开「产品信息」链接。"""
    try:
        hit = driver.execute_script(
            """
            const compact = (s) => ((s || '') + '').replace(/[\\s\\-_/]+/g, '').toLowerCase();
            const want = compact(arguments[0]);
            const dlg = document.querySelector(
              '.spaui-dialog.lesson-dialog, .spaui-dialog-new, .spaui-dialog'
            );
            if (!dlg || !want) return '';
            const items = Array.from(dlg.querySelectorAll('ul.selection-results li'));
            for (const li of items) {
              const titleEl = li.querySelector('.odc-titlebar-title');
              const title = ((titleEl && titleEl.innerText) || '').trim();
              if (!title) continue;
              const got = compact(title);
              if (got !== want && !got.includes(want) && !want.includes(got)) continue;
              li.scrollIntoView({block:'nearest'});
              const radio = li.querySelector('.spaui-radio-indicator')
                || li.querySelector('.spaui-radio')
                || li;
              radio.click();
              return title;
            }
            return '';
            """,
            name,
        )
        if hit:
            time.sleep(0.25)
            return True
    except WebDriverException:
        pass
    for el in driver.find_elements(
        By.CSS_SELECTOR,
        ".spaui-dialog ul.selection-results li .odc-titlebar-title",
    ):
        try:
            title = (el.text or "").strip()
            if not title:
                continue
            if title != name and not catalog_or_plan_match(name, title):
                continue
            row = el.find_element(By.XPATH, "./ancestor::li[1]")
            radio = None
            radios = row.find_elements(By.CSS_SELECTOR, ".spaui-radio-indicator, .spaui-radio")
            if radios:
                radio = radios[0]
            js_click(driver, radio or row)
            return True
        except WebDriverException:
            continue
    return False


def _search_activity_product(driver: webdriver.Chrome, query: str) -> None:
    search = None
    for css in (
        '#sdpa-product-search input.meta-input',
        'input[placeholder*="搜索产品名称"]',
        'input.meta-input[placeholder*="搜索产品"]',
    ):
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if el.is_displayed():
                    search = el
                    break
            except WebDriverException:
                continue
        if search is not None:
            break
    if search is None:
        return
    try:
        search.click()
    except WebDriverException:
        js_click(driver, search)
    try:
        search.send_keys(Keys.CONTROL, "a")
        search.send_keys(Keys.BACKSPACE)
        search.send_keys(query)
        search.send_keys(Keys.ENTER)
    except WebDriverException:
        fill_react_value(driver, search, query)
        try:
            search.send_keys(Keys.ENTER)
        except WebDriverException:
            pass
    time.sleep(0.6)


def _close_product_picker(driver: webdriver.Chrome) -> None:
    try:
        driver.execute_script(
            """
            const btn = document.querySelector(
              '.spaui-dialog.lesson-dialog .spaui-dialog-close, .spaui-dialog-new .spaui-dialog-close'
            );
            if (btn) btn.click();
            """
        )
        time.sleep(0.4)
    except WebDriverException:
        pass


def select_activity_product(driver: webdriver.Chrome, plan: str, product: str) -> str:
    """搜索并选择活动产品；找不到则用 360安全卫士。返回实际选中名称。"""
    candidates = [plan, product, FALLBACK_ACTIVITY_PRODUCT]
    chosen = ""
    for attempt in range(1, 3):
        if attempt > 1:
            log("产品弹窗列表为空，关闭后重开再搜")
            _close_product_picker(driver)
        open_product_picker(driver)
        if not wait_product_results(driver, timeout=18):
            log("警告：产品列表尚未出现，仍继续搜索")

        for query in candidates:
            if not query:
                continue
            names = _product_dialog_names(driver)
            if any(catalog_or_plan_match(query, n) for n in names):
                if _click_product_list_item(driver, query):
                    chosen = query
                    log(f"已选择活动产品：{query}")
                    break
            _search_activity_product(driver, query)
            end = time.time() + 10
            while time.time() < end:
                if _click_product_list_item(driver, query):
                    chosen = query
                    log(f"已选择活动产品：{query}")
                    break
                time.sleep(0.35)
            if chosen:
                break
            log(f"未匹配到「{query}」，当前列表：{_product_dialog_names(driver)[:8]}")
        if chosen:
            break
        if _product_dialog_names(driver):
            break

    if not chosen:
        screenshot(driver, "03_no_activity_product")
        raise TimeoutException(
            f"活动产品未找到（已试 {plan} / {product} / {FALLBACK_ACTIVITY_PRODUCT}）"
            f"，当前列表={_product_dialog_names(driver)}"
        )

    # 弹窗确定
    for el in driver.find_elements(
        By.CSS_SELECTOR,
        "div.spaui-dialog-footer button.spaui-button-primary",
    ):
        try:
            if el.is_displayed() and "确定" in (el.text or ""):
                human_click(driver, el)
                log("已确认活动产品")
                time.sleep(0.8)
                return chosen
        except WebDriverException:
            continue
    click_visible_text(driver, "确定", timeout=6)
    time.sleep(0.8)
    return chosen


def page_block_hint(driver: webdriver.Chrome) -> str:
    try:
        return (
            driver.execute_script(
                """
                const t = (document.body && document.body.innerText) || '';
                const keys = ['请','不能','失败','错误','必填','不可','至少','版位'];
                const lines = t.split(/\\n+/).map(s => s.trim()).filter(Boolean);
                const hits = [];
                for (const line of lines) {
                  if (line.length < 4 || line.length > 80) continue;
                  if (keys.some(k => line.includes(k))) hits.push(line);
                  if (hits.length >= 4) break;
                }
                return hits.join(' | ');
                """
            )
            or ""
        )
    except WebDriverException:
        return ""


# 投放版位树 data-value（不要用文案模糊匹配，避免点到预览/帮助/流量场景）
SITESET_VALUES = {
    "微信搜一搜": "115",
    "腾讯广告联盟搜索": "136",
    "QQ浏览器等": "118",
}


def click_adgroup_nav(driver: webdriver.Chrome, label: str) -> None:
    """点左侧步骤：投放版位 / 出价与预算 / 营销单元设置。"""
    hottags = {
        "投放版位": "taskSidebar.search30_adgroups_site_set",
        "出价与预算": "taskSidebar.search30_adgroups_bids_and_budgets",
        "营销单元设置": "taskSidebar.search30_adgroups_ad_settings",
    }
    tag = hottags.get(label)
    if tag:
        for el in driver.find_elements(By.CSS_SELECTOR, f'a[data-hottag="{tag}"]'):
            try:
                if el.is_displayed():
                    js_click(driver, el)
                    time.sleep(0.45)
                    return
            except WebDriverException:
                continue
    for el in driver.find_elements(By.CSS_SELECTOR, "a.l-task-a, span.l-task-label"):
        try:
            if el.is_displayed() and label in (el.text or ""):
                js_click(driver, el)
                time.sleep(0.45)
                return
        except WebDriverException:
            continue


def siteset_state(driver: webdriver.Chrome) -> dict:
    """读取版位勾选：{名称: True/False}。按 data-value，不看流量场景。"""
    try:
        return (
            driver.execute_script(
                """
                const names = { '115': '微信搜一搜', '136': '腾讯广告联盟搜索', '118': 'QQ浏览器等' };
                const out = {};
                for (const [val, name] of Object.entries(names)) {
                  const li = document.querySelector(
                    'ul.spaui-cascade-tree-ex li[data-value="' + val + '"]'
                  );
                  if (!li) { out[name] = null; continue; }
                  const label = li.querySelector('label.spaui-checkbox');
                  const on = !!(label && (label.className || '').includes('checked'))
                    || (li.className || '').includes('spaui-cascade-tree-selected');
                  out[name] = on;
                }
                return out;
                """
            )
            or {}
        )
    except WebDriverException:
        return {}


def overview_has_wechat_search(driver: webdriver.Chrome) -> bool:
    try:
        return bool(
            driver.execute_script(
                """
                const side = document.querySelector('.l-rside') || document.body;
                return ((side.innerText || '') + '').includes('微信搜一搜');
                """
            )
        )
    except WebDriverException:
        return False


def _click_siteset_checkbox(driver: webdriver.Chrome, value: str) -> str:
    """点版位树复选框：先滚出顶栏遮挡，再原生点击（React 需要可信点击）。"""
    css_list = (
        f'ul.spaui-cascade-tree-ex li[data-value="{value}"] span.spaui-cascade-tree-checkbox label.spaui-checkbox',
        f'ul.spaui-cascade-tree-ex li[data-value="{value}"] label.spaui-checkbox',
        f'ul.spaui-cascade-tree-ex li[data-value="{value}"] .spaui-checkbox-indicator',
    )
    el = None
    for css in css_list:
        for node in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if node.is_displayed():
                    el = node
                    break
            except WebDriverException:
                continue
        if el is not None:
            break
    if el is None:
        return "missing"
    try:
        driver.execute_script(
            """
            arguments[0].scrollIntoView({block:'center', inline:'nearest'});
            window.scrollBy(0, -96);
            """,
            el,
        )
    except WebDriverException:
        pass
    time.sleep(0.25)
    try:
        el.click()
        return "clicked"
    except WebDriverException:
        pass
    try:
        driver.execute_script(
            """
            const el = arguments[0];
            const label = el.closest('label') || el;
            ['pointerdown','mousedown','pointerup','mouseup','click'].forEach(type => {
              label.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}));
            });
            label.click();
            """,
            el,
        )
        return "js"
    except WebDriverException:
        return "error"


def toggle_siteset(driver: webdriver.Chrome, name: str, want_on: bool) -> str:
    value = SITESET_VALUES.get(name)
    if not value:
        return "unknown"
    state = siteset_state(driver)
    on = state.get(name)
    if on is True and want_on:
        return "ok"
    if on is False and not want_on:
        return "ok"
    return _click_siteset_checkbox(driver, value)


def keep_only_qq_browser_siteset(driver: webdriver.Chrome) -> None:
    """版位只保留 QQ浏览器等；循环校验，搜一搜必须关掉。"""
    wanted = {
        "微信搜一搜": False,
        "腾讯广告联盟搜索": False,
        "QQ浏览器等": True,
    }
    click_adgroup_nav(driver, "投放版位")
    time.sleep(0.35)

    last = {}
    for round_i in range(8):
        last = siteset_state(driver)
        for name, want in wanted.items():
            on = last.get(name)
            if on is None:
                log(f"警告：版位树未找到 {name}")
                continue
            if bool(on) == want:
                continue
            ret = toggle_siteset(driver, name, want)
            log(f"{'勾选' if want else '取消'}版位：{name}（{ret}，当前={on}）")
            time.sleep(0.55)
            try:
                driver.execute_script(
                    """
                    const dlgs = Array.from(document.querySelectorAll('.spaui-dialog, .spaui-modal'));
                    for (const dlg of dlgs) {
                      const t = (dlg.innerText || '');
                      if (t.includes('新建产品')) continue;
                      const btn = Array.from(dlg.querySelectorAll('button')).find(b => {
                        const x = (b.innerText || '').trim();
                        return x === '确定' || x === '知道了' || x === '我知道了';
                      });
                      if (btn) { btn.click(); return true; }
                    }
                    return false;
                    """
                )
            except WebDriverException:
                pass
        last = siteset_state(driver)
        qq_on = bool(last.get("QQ浏览器等"))
        others_on = any(bool(last.get(n)) for n in ("微信搜一搜", "腾讯广告联盟搜索"))
        if qq_on and not others_on:
            if overview_has_wechat_search(driver) and round_i < 3:
                log("版位树已正确，投放概览仍显示搜一搜，再等一拍")
                time.sleep(0.6)
                continue
            log(f"版位已仅保留：QQ浏览器等（第 {round_i + 1} 轮，状态={last}）")
            return
        log(
            f"版位校正第 {round_i + 1} 轮：{last}，"
            f"概览仍含搜一搜={overview_has_wechat_search(driver)}"
        )
        time.sleep(0.4)

    screenshot(driver, "03_siteset_failed")
    raise TimeoutException(f"无法把版位调整为仅「QQ浏览器等」，当前={last}")


def expand_more_settings(driver: webdriver.Chrome) -> None:
    try:
        already = driver.execute_script(
            """
            return Array.from(document.querySelectorAll('.meta-name-label'))
              .some(el => ((el.innerText || '') + '').includes('QQ浏览器等流量场景'));
            """
        )
        if already:
            return
    except WebDriverException:
        pass
    for el in driver.find_elements(By.CSS_SELECTOR, "button.meta-btn2text, button.base-collapse"):
        try:
            if el.is_displayed() and "更多设置" in (el.text or ""):
                human_click(driver, el)
                log("已点击：更多设置")
                time.sleep(0.7)
                return
        except WebDriverException:
            continue
    click_visible_text(driver, "更多设置", timeout=6)
    time.sleep(0.7)


def select_pc_scene_only(driver: webdriver.Chrome) -> None:
    """只改「QQ浏览器等流量场景」：仅 PC。不要动地理位置/搜一搜场景的「不限」。"""
    for _ in range(6):
        state = driver.execute_script(
            """
            const want = { '不限': false, '移动': false, 'PC': true };
            let changed = 0;
            const metas = Array.from(document.querySelectorAll('.meta-inner, .meta'));
            let box = null;
            for (const m of metas) {
              const lab = m.querySelector('.meta-name-label');
              const name = ((lab && lab.innerText) || '').trim();
              if (name.includes('QQ浏览器等流量场景')) { box = m; break; }
            }
            if (!box) return { changed: -1, detail: 'missing' };
            const labels = Array.from(box.querySelectorAll('label.spaui-checkbox'));
            const detail = {};
            for (const lb of labels) {
              const t = ((lb.querySelector('.spaui-checkbox-text') || lb).innerText || '').trim();
              if (!(t in want)) continue;
              const on = (lb.className || '').includes('checked');
              detail[t] = on;
              if (on !== want[t]) {
                const ind = lb.querySelector('.spaui-checkbox-indicator') || lb;
                ind.click();
                changed += 1;
              }
            }
            return { changed, detail };
            """
        ) or {}
        changed = int(state.get("changed") or 0)
        detail = state.get("detail") or {}
        if changed == -1:
            log("警告：未找到 QQ浏览器等流量场景，再点一次更多设置")
            expand_more_settings(driver)
            time.sleep(0.4)
            continue
        if changed == 0 and detail.get("PC") and not detail.get("不限") and not detail.get("移动"):
            log("流量场景已选：仅 PC")
            return
        if changed:
            log(f"流量场景校正：{detail}")
        time.sleep(0.35)
    log(f"警告：流量场景可能未完全选到仅 PC：{state}")


def cpc_cost_selected(driver: webdriver.Chrome) -> bool:
    try:
        return bool(
            driver.execute_script(
                """
                const btn = document.querySelector(
                  '#addelivery_adgroups_price button[data-hottag="Click.Function.Phoenix.CostGroup.CostType.1"]'
                );
                if (!btn) return false;
                const cls = btn.className || '';
                return cls.includes('active') && cls.includes('spaui-button-primary');
                """
            )
        )
    except WebDriverException:
        return False


def select_cpc_cost(driver: webdriver.Chrome) -> None:
    """出价与预算：默认是 oCPC，要点成 CPC。避开按钮里的帮助图标。"""
    click_adgroup_nav(driver, "出价与预算")
    time.sleep(0.35)
    css = '#addelivery_adgroups_price button[data-hottag="Click.Function.Phoenix.CostGroup.CostType.1"]'
    for round_i in range(5):
        if cpc_cost_selected(driver):
            log(f"计费方式已选：CPC（第 {round_i + 1} 轮）")
            return
        btn = None
        for node in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if node.is_displayed():
                    btn = node
                    break
            except WebDriverException:
                continue
        if btn is None:
            time.sleep(0.4)
            continue
        try:
            driver.execute_script(
                "arguments[0].scrollIntoView({block:'center', inline:'nearest'});",
                btn,
            )
        except WebDriverException:
            pass
        time.sleep(0.2)
        try:
            width = int(btn.size.get("width") or 0)
            offset_x = 12 - width // 2
            ActionChains(driver).move_to_element_with_offset(btn, offset_x, 0).pause(0.15).click().perform()
        except WebDriverException:
            human_click(driver, btn)
        time.sleep(0.5)
    screenshot(driver, "03_cpc_cost_failed")
    raise TimeoutException("无法选中计费方式「CPC」")


def fill_bid(driver: webdriver.Chrome, bid: str) -> None:
    el = None
    for css in (
        'input[data-input="cost_price"]',
        'input.meta-input[placeholder="请输入价格"]',
    ):
        for node in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if node.is_displayed():
                    el = node
                    break
            except WebDriverException:
                continue
        if el is not None:
            break
    if el is None:
        raise TimeoutException("找不到出价输入框")
    human_click(driver, el)
    fill_react_value(driver, el, str(bid))
    log(f"已填写出价：{bid}")
    time.sleep(0.3)


def long_term_selected(driver: webdriver.Chrome) -> bool:
    try:
        return bool(
            driver.execute_script(
                """
                const single = document.querySelector(
                  'label[data-hottag="Click.Function.Phoenix.Date.SINGLE"]'
                );
                const range = document.querySelector(
                  'label[data-hottag="Click.Function.Phoenix.Date.RANGE"]'
                );
                const singleOn = !!(single && (single.className || '').includes('checked'));
                const rangeOn = !!(range && (range.className || '').includes('checked'));
                return singleOn && !rangeOn;
                """
            )
        )
    except WebDriverException:
        return False


def select_long_term(driver: webdriver.Chrome) -> None:
    """点「长期投放」并核对 radio 已选中（Date.SINGLE），不能只点 Date.RANGE。"""
    click_adgroup_nav(driver, "营销单元设置")
    time.sleep(0.35)
    for round_i in range(6):
        if long_term_selected(driver):
            log(f"投放日期已选：长期投放（第 {round_i + 1} 轮）")
            return
        el = None
        for css in (
            'label[data-hottag="Click.Function.Phoenix.Date.SINGLE"] .spaui-radio-indicator',
            'label[data-hottag="Click.Function.Phoenix.Date.SINGLE"]',
        ):
            for node in driver.find_elements(By.CSS_SELECTOR, css):
                try:
                    if node.is_displayed():
                        el = node
                        break
                except WebDriverException:
                    continue
            if el is not None:
                break
        if el is None:
            click_visible_text(driver, "长期投放", timeout=4)
        else:
            try:
                driver.execute_script(
                    "arguments[0].scrollIntoView({block:'center'}); window.scrollBy(0, -96);",
                    el,
                )
            except WebDriverException:
                pass
            time.sleep(0.2)
            js_click(driver, el)
        time.sleep(0.45)
    screenshot(driver, "03_long_term_failed")
    raise TimeoutException("无法选中「长期投放」")


def fill_adgroup_name(driver: webdriver.Chrome, name: str) -> None:
    el = None
    for css in (
        'input[data-input="adgroup_name"]',
        'input[placeholder*="营销单元名称"]',
    ):
        for node in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if node.is_displayed():
                    el = node
                    break
            except WebDriverException:
                continue
        if el is not None:
            break
    if el is None:
        raise TimeoutException("找不到营销单元名称输入框")
    human_click(driver, el)
    fill_react_value(driver, el, name)
    log(f"已填写营销单元名称：{name}")
    time.sleep(0.3)


def form_error_hint(driver: webdriver.Chrome) -> str:
    try:
        texts = driver.execute_script(
            """
            const skip = [
              '不可设置转化', '当前计费方式为 CPC', '去调整', '请选择转化',
              '投放版位', '出价与预算', '营销单元设置'
            ];
            const out = [];
            const nodes = document.querySelectorAll(
              '.spaui-form-group-help-error, .spaui-form-item-error, .spaui-message-error, .spaui-toast'
            );
            for (const el of nodes) {
              const t = ((el.innerText || '') + '').trim().replace(/\\s+/g, ' ');
              if (!t || t.length >= 100) continue;
              if (skip.some(k => t === k || t.includes(k))) continue;
              if (!out.includes(t)) out.push(t);
            }
            const body = ((document.body && document.body.innerText) || '');
            for (const k of ['请选择投放版位', '名称重复', '已存在', '不能重名', '提交失败']) {
              if (body.includes(k) && !out.some(x => x.includes(k))) out.push(k);
            }
            return out.slice(0, 6);
            """
        ) or []
        return " | ".join(str(x) for x in texts if x)
    except WebDriverException:
        return ""


def click_submit_and_create_creative(driver: webdriver.Chrome) -> None:
    """必须点到底部 data-hottag=Click.AdgroupPage.SubmitToCreative，不能只靠文案误点。"""
    end = time.time() + 12
    btn = None
    while time.time() < end:
        for el in driver.find_elements(
            By.CSS_SELECTOR,
            'button[data-hottag="Click.AdgroupPage.SubmitToCreative"]',
        ):
            try:
                if not el.is_displayed():
                    continue
                disabled = (el.get_attribute("disabled") or "").lower() in ("true", "disabled")
                cls = el.get_attribute("class") or ""
                if disabled or "disabled" in cls or "is-disabled" in cls:
                    continue
                btn = el
                break
            except WebDriverException:
                continue
        if btn is not None:
            break
        time.sleep(0.3)

    if btn is None:
        screenshot(driver, "03_no_submit_adgroup")
        raise TimeoutException("找不到可点的「提交并新建创意」按钮")

    # 先滚到底部提交栏，再用原生 click（ActionChains 经常点空却不报错）
    try:
        driver.execute_script(
            """
            const btn = arguments[0];
            const bar = btn.closest('.l-step-submit') || btn;
            bar.scrollIntoView({block: 'end', inline: 'nearest'});
            window.scrollBy(0, 80);
            """,
            btn,
        )
        time.sleep(0.35)
    except WebDriverException:
        pass

    clicked = False
    try:
        driver.execute_script("arguments[0].click();", btn)
        clicked = True
    except WebDriverException:
        pass
    if not clicked:
        try:
            btn.click()
            clicked = True
        except WebDriverException:
            pass
    if not clicked:
        try:
            ActionChains(driver).move_to_element(btn).pause(0.1).click().perform()
            clicked = True
        except WebDriverException:
            pass
    if not clicked:
        screenshot(driver, "03_submit_click_failed")
        raise TimeoutException("「提交并新建创意」按钮点击失败")

    log("已点击：提交并新建创意")
    time.sleep(1.5)


def _adgroup_name_conflict(hint: str) -> bool:
    t = hint or ""
    return any(k in t for k in ("重复", "已存在", "不能重名", "名称已", "同名"))


def still_on_adgroup_form(driver: webdriver.Chrome) -> bool:
    url = driver.current_url or ""
    return "adgroups-add" in url or (
        page_has_text(driver, "提交并新建创意") and not creative_page_ready_v1(driver)
    )


def submit_adgroup_until_success(driver: webdriver.Chrome, plan: str = "") -> None:
    """提交营销单元：先等成功弹窗/进创意页；仍在表单页就校正后重试，不要一失败就跳投放管理。"""
    last_hint = ""
    for attempt in range(1, 4):
        keep_only_qq_browser_siteset(driver)
        expand_more_settings(driver)
        select_pc_scene_only(driver)
        select_long_term(driver)
        # 校正版位/场景后滚回底部，再点提交按钮
        try:
            driver.execute_script(
                """
                const bar = document.querySelector('.l-step-submit');
                if (bar) bar.scrollIntoView({block:'end'});
                """
            )
            time.sleep(0.4)
        except WebDriverException:
            pass
        click_submit_and_create_creative(driver)

        if click_create_creative_modal(driver, timeout=12):
            return

        url = driver.current_url or ""
        if "search-creatives-add" in url:
            if wait_creative_ui(driver, timeout=18):
                log("已直接进入关键词-创意页")
                return

        if still_on_adgroup_form(driver):
            last_hint = form_error_hint(driver) or page_block_hint(driver)
            log(
                f"营销单元仍在表单页，未提交成功（第 {attempt} 次）"
                + (f"：{last_hint}" if last_hint else "")
            )
            screenshot(driver, f"03_submit_retry_{attempt}")
            if _adgroup_name_conflict(last_hint):
                raise TimeoutException("营销单元名称已存在")
            time.sleep(0.8)
            continue

        # 已离开新建页但没进创意页：可能已创建成功，再去投放管理拿 ID
        break

    if creative_page_ready_v1(driver) and wait_creative_ui(driver, timeout=10):
        log("已进入关键词-创意页")
        return

    if plan:
        log("表单已离开且无成功弹窗，到投放管理确认单元是否已创建")
        aid = find_existing_adgroup_id(driver, plan, timeout=12)
        if aid:
            open_creative_by_id(driver, aid, plan=plan)
            return

    screenshot(driver, "03_adgroup_submit_failed")
    if _adgroup_name_conflict(last_hint):
        raise TimeoutException("营销单元名称已存在")
    raise TimeoutException(
        "营销单元没有提交成功"
        + (f"：{last_hint}" if last_hint else "（仍在表单页或未看到成功弹窗）")
    )


def click_create_creative_modal(driver: webdriver.Chrome, timeout: float = 20) -> bool:
    end = time.time() + timeout
    while time.time() < end:
        if page_has_text(driver, "营销单元提交成功") or page_has_text(driver, "请继续新建创意"):
            for el in driver.find_elements(By.CSS_SELECTOR, "button.spaui-button-primary"):
                try:
                    if el.is_displayed() and "创建创意" in (el.text or ""):
                        human_click(driver, el)
                        log("已点击弹窗「创建创意」")
                        time.sleep(1.5)
                        return True
                except WebDriverException:
                    continue
            click_visible_text(driver, "创建创意", timeout=4)
            time.sleep(1.5)
            return True
        time.sleep(0.35)
    return False


def creative_page_ready_v1(driver: webdriver.Chrome) -> bool:
    url = driver.current_url or ""
    if "search-creatives-add" in url:
        return True
    return page_has_text(driver, "提交关键词-创意") or page_has_text(driver, "手动填词")


def _load_adgroup_ids() -> dict:
    try:
        if ADGROUP_ID_FILE.exists():
            data = json.loads(ADGROUP_ID_FILE.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return {str(k): str(v) for k, v in data.items() if k and v}
    except Exception:
        pass
    return {}


def remember_adgroup_id(plan: str, adgroup_id: str) -> None:
    if not plan or not adgroup_id:
        return
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    data = _load_adgroup_ids()
    if data.get(plan) == str(adgroup_id):
        return
    data[plan] = str(adgroup_id)
    ADGROUP_ID_FILE.write_text(
        json.dumps(data, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    log(f"已记录营销单元 ID：{plan} → {adgroup_id}")


def forget_adgroup_id(plan: str) -> None:
    if not plan:
        return
    data = _load_adgroup_ids()
    if plan not in data:
        return
    old = data.pop(plan)
    ADGROUP_ID_FILE.write_text(
        json.dumps(data, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    log(f"已清除失效营销单元 ID 缓存：{plan} → {old}")


def cached_adgroup_id(plan: str) -> str:
    return _load_adgroup_ids().get(plan) or ""


def adgroup_id_from_url(driver: webdriver.Chrome) -> str:
    url = driver.current_url or ""
    m = re.search(r"adgroup_id=(\d+)", url, re.I)
    return m.group(1) if m else ""


def _try_filter_admanage(driver: webdriver.Chrome, plan: str) -> None:
    for css in (
        'input[placeholder*="营销单元名称"]',
        'input[placeholder*="多个用"]',
    ):
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if not el.is_displayed():
                    continue
                human_click(driver, el)
                time.sleep(0.15)
                try:
                    el.send_keys(Keys.CONTROL, "a")
                    el.send_keys(Keys.BACKSPACE)
                    el.send_keys(plan)
                except WebDriverException:
                    fill_react_value(driver, el, plan)
                    human_click(driver, el)
                try:
                    el.send_keys(Keys.ENTER)
                except WebDriverException:
                    pass
                time.sleep(1.8)
                return
            except WebDriverException:
                continue


def _read_adgroup_id_from_table(driver: webdriver.Chrome, plan: str) -> str:
    """从「添加关键词-创意」链接取 adgroup_id，其次用最后一列 ID。"""
    try:
        found = driver.execute_script(
            """
            const compact = (s) => ((s || '') + '').replace(/[\\s\\-_/]+/g, '').toLowerCase();
            const want = arguments[0];
            const wantK = compact(want);
            const rows = Array.from(document.querySelectorAll('tr.art-table-row'));
            const pickHref = (root) => {
              const link = root.querySelector(
                'a[data-operation="dc-create"], a[data-hottag*="addDcFromAdgroupId"]'
              );
              const href = (link && (link.getAttribute('href') || '')) || '';
              let m = href.match(/adgroup_id=(\\d+)/i);
              if (m) return m[1];
              for (const a of root.querySelectorAll('a[href]')) {
                const h = a.getAttribute('href') || '';
                m = h.match(/adgroup_id=(\\d+)/i) || h.match(/adgroupid=(\\d+)/i);
                if (m) return m[1];
              }
              const last = root.querySelector('td.art-table-cell.last');
              const id = ((last && last.innerText) || '').trim();
              if (/^\\d{8,}$/.test(id)) return id;
              return '';
            };
            for (const tr of rows) {
              const nameEl = tr.querySelector('span.odc-text-small');
              const name = ((nameEl && nameEl.innerText) || '').trim();
              const rowText = (tr.innerText || '').trim();
              const nameK = compact(name);
              const rowK = compact(rowText);
              if (name !== want && !rowText.includes(want)
                  && nameK !== wantK && !rowK.includes(wantK)) continue;
              const id = pickHref(tr);
              if (id) return id;
            }
            const links = Array.from(document.querySelectorAll(
              'a[data-operation="dc-create"], a[data-hottag*="addDcFromAdgroupId"]'
            ));
            if (links.length === 1) {
              const href = links[0].getAttribute('href') || '';
              const m = href.match(/adgroup_id=(\\d+)/i);
              if (m) return m[1];
            }
            if (rows.length === 1) return pickHref(rows[0]) || '';
            return '';
            """,
            plan,
        )
        return str(found) if found else ""
    except WebDriverException:
        return ""


def find_existing_adgroup_id(driver: webdriver.Chrome, plan: str, timeout: float = 10) -> str:
    """投放管理：先搜计划名，再从「添加关键词-创意」链接取 adgroup_id。"""
    safe_navigate(driver, ADMANAGE_URL)
    end = time.time() + 12
    while time.time() < end:
        if driver.find_elements(
            By.CSS_SELECTOR,
            'input[placeholder*="营销单元名称"], a[data-operation="dc-create"], tr.art-table-row',
        ):
            time.sleep(0.6)
            break
        time.sleep(0.3)
    _try_filter_admanage(driver, plan)
    end = time.time() + timeout
    while time.time() < end:
        found = _read_adgroup_id_from_table(driver, plan)
        if found:
            remember_adgroup_id(plan, found)
            log(f"投放管理已找到营销单元 ID：{found}（{plan}）")
            return found
        time.sleep(0.4)
    log(f"投放管理未找到营销单元：{plan}")
    return ""


def scrape_adgroup_id(driver: webdriver.Chrome, plan: str) -> str:
    found = find_existing_adgroup_id(driver, plan, timeout=20)
    if found:
        return found
    screenshot(driver, "03_no_adgroup_id")
    raise TimeoutException(f"广告管理页未找到营销单元：{plan}")


def _manual_kw_button(driver: webdriver.Chrome):
    for el in driver.find_elements(By.XPATH, '//button[contains(.,"手动填词")]'):
        try:
            if el.is_displayed():
                return el
        except WebDriverException:
            continue
    return None


def _keyword_textarea(driver: webdriver.Chrome):
    for css in (
        'textarea[placeholder*="每行填写"]',
        'textarea[placeholder*="关键词"]',
        'textarea[placeholder*="每个关键词"]',
        "textarea.spaui-textarea",
        "#manual-keyword-textarea",
        ".spaui-dialog textarea",
        ".spaui-drawer textarea",
    ):
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if el.is_displayed():
                    return el
            except WebDriverException:
                continue
    return None


def wait_creative_ui(driver: webdriver.Chrome, timeout: float = 25) -> bool:
    """创意页 URL 到了不等于可填，等到「手动填词」按钮真正可见。"""
    end = time.time() + timeout
    logged_error = False
    while time.time() < end:
        err = _page_is_error_response(driver)
        if err:
            if _recover_malformed_nav(driver):
                time.sleep(0.8)
                if _manual_kw_button(driver) is not None or _keyword_textarea(driver) is not None:
                    return True
            if not logged_error:
                log(f"创意页异常：{err}（{driver.current_url or ''}）")
                logged_error = True
            return False
        if page_has_text(driver, "加载中"):
            time.sleep(0.35)
            continue
        if _manual_kw_button(driver) is not None or _keyword_textarea(driver) is not None:
            time.sleep(0.35)
            return True
        if page_has_text(driver, "提交关键词-创意") and page_has_text(driver, "手动填词"):
            time.sleep(0.45)
            return True
        time.sleep(0.3)
    return False


def _page_is_error_response(driver: webdriver.Chrome) -> str:
    """404/页面不存在时快速失败，避免空等 25 秒。"""
    try:
        body = driver.execute_script(
            "return ((document.body && document.body.innerText) || '').slice(0, 1200);"
        ) or ""
        title = driver.title or ""
    except WebDriverException:
        return ""
    markers = ("404", "页面不存在", "Not Found", "找不到页面", "访问的页面不存在", "页面走丢了")
    if any(m in body for m in markers):
        return "404页面不存在"
    if "404" in title:
        return "404页面不存在"
    return ""


def dismiss_dialogs(driver: webdriver.Chrome) -> None:
    try:
        driver.execute_script(
            """
            document.querySelectorAll(
              '.spaui-dialog button, .spaui-modal button, .spaui-message button'
            ).forEach(btn => {
              const t = ((btn.innerText || '') + '').trim();
              if (t === '确定' || t === '关闭' || t === '取消' || t === '知道了') {
                try { btn.click(); } catch (e) {}
              }
            });
            """
        )
    except WebDriverException:
        pass


def recover_browser_state(driver: webdriver.Chrome) -> None:
    """连续失败后回到投放管理，避免 SPA 卡在弹窗/半开页。"""
    try:
        dismiss_upload_popup(driver)
        dismiss_dialogs(driver)
        driver.switch_to.default_content()
        safe_navigate(driver, ADMANAGE_URL)
        end = time.time() + 10
        while time.time() < end:
            if driver.find_elements(
                By.CSS_SELECTOR,
                'input[placeholder*="营销单元名称"], tr.art-table-row',
            ):
                time.sleep(0.8)
                return
            time.sleep(0.3)
    except WebDriverException:
        pass


def _creative_page_block_reason(driver: webdriver.Chrome) -> str:
    try:
        body = driver.execute_script(
            "return ((document.body && document.body.innerText) || '').slice(0, 4000);"
        ) or ""
    except WebDriverException:
        body = ""
    checks = (
        ("登录", "会话可能已过期，请重新登录"),
        ("已有创意", "该营销单元已有创意"),
        ("创意数量", "创意数量已达上限"),
        ("不存在", "营销单元不存在或无权访问"),
        ("无权限", "无权访问该营销单元"),
        ("加载失败", "页面加载失败"),
        ("系统繁忙", "系统繁忙，请稍后重试"),
        ("网络异常", "网络异常，请刷新重试"),
    )
    for key, msg in checks:
        if key in body:
            return msg
    hint = page_block_hint(driver)
    return hint or ""


def _open_creative_via_admanage(
    driver: webdriver.Chrome,
    plan: str,
    adgroup_id: str = "",
) -> bool:
    """投放管理确认 ID 后，用标准创意直链打开（不用表格 href，避免 404）。"""
    safe_navigate(driver, ADMANAGE_URL)
    end = time.time() + 12
    while time.time() < end:
        if driver.find_elements(
            By.CSS_SELECTOR,
            'input[placeholder*="营销单元名称"], tr.art-table-row',
        ):
            time.sleep(0.6)
            break
        time.sleep(0.3)
    _try_filter_admanage(driver, plan)
    found = _read_adgroup_id_from_table(driver, plan) or str(adgroup_id or "")
    if not found:
        return False
    if adgroup_id and found != adgroup_id:
        log(f"投放管理校正创意 ID：{adgroup_id} → {found}")
    url = CREATIVE_ADD_URL + str(found)
    safe_navigate(driver, url)
    time.sleep(0.9)
    if wait_creative_ui(driver, timeout=20):
        return True
    err = _page_is_error_response(driver)
    if err:
        log(f"创意直链仍 {err}：{url}")
    return False


def open_creative_by_id(
    driver: webdriver.Chrome,
    adgroup_id: str,
    plan: str = "",
) -> None:
    url = CREATIVE_ADD_URL + str(adgroup_id)
    last_reason = ""
    dismiss_dialogs(driver)
    for attempt in range(1, 4):
        if attempt > 1:
            log(f"创意页第 {attempt} 次重试…")
        safe_navigate(driver, url)
        time.sleep(0.9)
        if _malformed_qq_url(driver.current_url or ""):
            _recover_malformed_nav(driver)
            time.sleep(0.8)
        if _page_is_error_response(driver):
            last_reason = "404页面不存在"
            log(f"创意直链 404，跳过等待：{url}")
            continue
        if wait_creative_ui(driver, timeout=22):
            log(f"已打开创意页 {url}")
            return
        last_reason = _creative_page_block_reason(driver)
        if last_reason and any(k in last_reason for k in ("已有创意", "已达上限")):
            raise TimeoutException(f"该营销单元已有创意：{last_reason}")
        try:
            driver.refresh()
            ensure_single_window(driver)
            time.sleep(1.0)
            if wait_creative_ui(driver, timeout=14):
                log(f"刷新后已进入创意页 {url}")
                return
        except WebDriverException:
            pass
    if plan:
        log("直链打不开，改从投放管理点「添加关键词-创意」")
        if _open_creative_via_admanage(driver, plan, adgroup_id):
            log(f"已从投放管理进入创意页 adgroup_id={adgroup_id}")
            return
        last_reason = _creative_page_block_reason(driver) or last_reason
    screenshot(driver, "03_creative_not_ready")
    detail = last_reason or page_block_hint(driver) or "请查看截图 03_creative_not_ready"
    raise TimeoutException(f"关键词-创意页未加载：{detail}")


def _open_creative_page(driver: webdriver.Chrome, plan: str, adgroup_id: str) -> None:
    """优先创意直链（稳定）；直链失败再从投放管理确认 ID 后进入。"""
    try:
        open_creative_by_id(driver, adgroup_id, plan=plan)
        return
    except TimeoutException as exc:
        if "已有创意" in str(exc):
            raise
        log("创意直链未加载，改从投放管理确认 ID 后进入")
        if _open_creative_via_admanage(driver, plan, adgroup_id):
            log(f"已从投放管理进入创意页 adgroup_id={adgroup_id}")
            return
        fresh = find_existing_adgroup_id(driver, plan, timeout=15)
        if fresh and fresh != adgroup_id:
            log(f"缓存 ID 打不开，改用投放管理 ID：{adgroup_id} → {fresh}")
            remember_adgroup_id(plan, fresh)
            open_creative_by_id(driver, fresh, plan=plan)
            return
        if not fresh:
            log(f"投放管理仍未找到 {plan}，直链 ID {adgroup_id} 可能已失效")
            forget_adgroup_id(plan)
        raise


def goto_creative_page(driver: webdriver.Chrome, plan: str) -> None:
    end = time.time() + 18
    while time.time() < end:
        if creative_page_ready_v1(driver):
            aid = adgroup_id_from_url(driver)
            if aid:
                remember_adgroup_id(plan, aid)
            wait_creative_ui(driver, timeout=12)
            log("已进入关键词-创意页")
            return
        time.sleep(0.4)
    log("未自动跳转创意页，改从广告管理抓 ID")
    adgroup_id = scrape_adgroup_id(driver, plan)
    open_creative_by_id(driver, adgroup_id, plan=plan)
    remember_adgroup_id(plan, adgroup_id)


def click_sidebar_item(driver: webdriver.Chrome, name: str) -> None:
    for el in driver.find_elements(By.CSS_SELECTOR, "div.x-anchor-item, .x-anchor-key"):
        try:
            if el.is_displayed() and name in (el.text or ""):
                human_click(driver, el)
                time.sleep(0.55)
                return
        except WebDriverException:
            continue
    click_visible_text(driver, name, timeout=8)
    time.sleep(0.55)


def fill_creative_keywords(driver: webdriver.Chrome, keywords: list[str]) -> None:
    wait_creative_ui(driver, timeout=12)
    click_sidebar_item(driver, "关键词")
    words, dup_n = dedupe_keywords(keywords or [])
    if dup_n:
        log(f"关键词去重：删除 {dup_n} 个，保留 {len(words)}")
    if not words:
        raise RuntimeError("关键词为空")
    log(f"手动填词，共 {len(words)} 个")

    textarea = None
    end = time.time() + 28
    last_click = 0.0
    clicked = False
    while time.time() < end:
        textarea = _keyword_textarea(driver)
        if textarea is not None:
            break
        if time.time() - last_click < 2.5:
            time.sleep(0.3)
            continue
        btn = _manual_kw_button(driver)
        if btn is not None:
            try:
                human_click(driver, btn)
            except WebDriverException:
                js_click(driver, btn)
            last_click = time.time()
            if not clicked:
                log("已点击：手动填词")
                clicked = True
            time.sleep(0.7)
            continue
        if click_visible_text(driver, "手动填词", timeout=1.2):
            last_click = time.time()
            if not clicked:
                log("已点击：手动填词")
                clicked = True
        time.sleep(0.35)
    if textarea is None:
        screenshot(driver, "03_no_kw_textarea")
        raise TimeoutException("手动填词文本框未出现")

    def add_btn():
        for b in driver.find_elements(By.XPATH, '//button[contains(.,"添加关键词")]'):
            try:
                if b.is_displayed():
                    return b
            except WebDriverException:
                continue
        return None

    for i in range(0, len(words), 80):
        batch = words[i : i + 80]
        human_click(driver, textarea)
        fill_react_value(driver, textarea, "\n".join(batch))
        btn = add_btn()
        if btn is None:
            raise NoSuchElementException("找不到「添加关键词」")
        if not safe_click(driver, btn):
            js_click(driver, btn)
        time.sleep(0.7)
        try:
            fill_react_value(driver, textarea, "")
        except WebDriverException:
            pass
        log(f"已添加关键词 {i + 1}-{i + len(batch)}")
    time.sleep(0.6)


def _unify_edit_dialog_open(driver: webdriver.Chrome) -> bool:
    try:
        return bool(
            driver.execute_script(
                """
                const title = document.querySelector('.spaui-dialog-title');
                const text = ((title && title.innerText) || '').trim();
                return text.includes('统一修改')
                  && !!document.querySelector('.spaui-dialog-body');
                """
            )
        )
    except WebDriverException:
        return False


def _dialog_radio_checked(driver: webdriver.Chrome, text: str) -> bool:
    try:
        return bool(
            driver.execute_script(
                """
                const want = (arguments[0] || '').trim();
                const labels = Array.from(
                  document.querySelectorAll('div.spaui-dialog-body label.spaui-radio')
                );
                let loose = null;
                for (const lb of labels) {
                  const span = lb.querySelector('.spaui-radio-text');
                  const t = ((span && span.innerText) || lb.innerText || '')
                    .replace(/\\s+/g, ' ').trim();
                  const on = (lb.className || '').includes('spaui-radio-checked');
                  if (t === want) return on;
                  if (loose === null && t.includes(want)) loose = on;
                }
                return !!loose;
                """,
                text,
            )
        )
    except WebDriverException:
        return False


def _click_unify_edit_button(driver: webdriver.Chrome, timeout: float = 12) -> None:
    end = time.time() + timeout
    while time.time() < end:
        for el in driver.find_elements(
            By.XPATH,
            '//button[contains(@class,"spaui-button") and normalize-space()="统一修改"]',
        ):
            try:
                if not el.is_displayed():
                    continue
                human_click(driver, el)
                log("已点击：统一修改")
                return
            except WebDriverException:
                continue
        if click_visible_text(driver, "统一修改", timeout=1.0):
            log("已点击：统一修改")
            return
        time.sleep(0.25)
    screenshot(driver, "03_no_unify_edit")
    raise TimeoutException("找不到「统一修改」")


def _wait_unify_edit_dialog(driver: webdriver.Chrome, timeout: float = 12) -> None:
    end = time.time() + timeout
    while time.time() < end:
        if _unify_edit_dialog_open(driver):
            return
        time.sleep(0.25)
    screenshot(driver, "03_no_unify_dialog")
    raise TimeoutException("「统一修改」弹窗未出现")


def _select_dialog_radio(driver: webdriver.Chrome, text: str, timeout: float = 12) -> None:
    """优先点 radio-text 精确等于目标文案，避免「出价」误点到「使用营销单元出价」。"""
    end = time.time() + timeout
    while time.time() < end:
        if _dialog_radio_checked(driver, text):
            log(f"已选择：{text}")
            return
        clicked = False
        for el in driver.find_elements(
            By.XPATH,
            '//div[contains(@class,"spaui-dialog-body")]'
            '//label[contains(@class,"spaui-radio")]'
            f'[.//span[contains(@class,"spaui-radio-text") and normalize-space()="{text}"]]',
        ):
            try:
                if not el.is_displayed():
                    continue
                human_click(driver, el)
                clicked = True
                break
            except WebDriverException:
                continue
        if not clicked:
            time.sleep(0.25)
            continue
        time.sleep(0.4)
        if _dialog_radio_checked(driver, text):
            log(f"已选择：{text}")
            return
    screenshot(driver, f"03_no_radio_{text}")
    raise TimeoutException(f"无法选中「{text}」")


def _fill_unify_bid_input(driver: webdriver.Chrome, bid: str, timeout: float = 12) -> None:
    end = time.time() + timeout
    target = None
    while time.time() < end:
        for el in driver.find_elements(
            By.CSS_SELECTOR,
            "div.spaui-dialog-body input.meta-input, "
            "div.spaui-dialog-body input.spaui-input, "
            'div.spaui-dialog-body input[type="text"], '
            'div.spaui-dialog-body input[type="number"]',
        ):
            try:
                if el.is_displayed() and el.is_enabled():
                    target = el
                    break
            except WebDriverException:
                continue
        if target is not None:
            break
        time.sleep(0.25)
    if target is None:
        screenshot(driver, "03_no_unify_bid_input")
        raise TimeoutException("「设置新出价」后找不到出价输入框")
    human_click(driver, target)
    fill_react_value(driver, target, str(bid))
    try:
        target.send_keys(Keys.END)
    except WebDriverException:
        pass
    time.sleep(0.25)
    log(f"已填写关键词出价：{bid}")


def _click_unify_edit_confirm(driver: webdriver.Chrome, timeout: float = 15) -> None:
    end = time.time() + timeout
    last_disabled = False
    while time.time() < end:
        el = find_dialog_confirm_button(driver)
        if el is None:
            time.sleep(0.3)
            continue
        if _is_disabled_btn(el):
            last_disabled = True
            time.sleep(0.35)
            continue
        try:
            human_click(driver, el)
            log("已确认统一修改出价")
        except WebDriverException:
            time.sleep(0.3)
            continue
        closed_deadline = time.time() + 8
        while time.time() < closed_deadline:
            if not _unify_edit_dialog_open(driver):
                return
            time.sleep(0.25)
        # 弹窗还在，继续找可点的确定
        time.sleep(0.3)
    screenshot(driver, "03_unify_confirm_failed")
    hint = "仍处于禁用" if last_disabled else "未找到或未关闭"
    raise TimeoutException(f"统一修改「确定」{hint}")


def set_keyword_unified_bid(driver: webdriver.Chrome, bid: str) -> None:
    """填词后：统一修改 → 出价 → 设置新出价 → 写入单元出价 → 确定。"""
    price = str(bid or "").strip() or "0.5"
    click_sidebar_item(driver, "关键词")
    _click_unify_edit_button(driver)
    _wait_unify_edit_dialog(driver)
    _select_dialog_radio(driver, "出价")
    # 切到出价后，子选项才会出来
    end = time.time() + 10
    while time.time() < end:
        if page_has_text(driver, "设置新出价"):
            break
        time.sleep(0.25)
    else:
        screenshot(driver, "03_no_set_new_bid")
        raise TimeoutException("切到「出价」后未出现「设置新出价」")
    _select_dialog_radio(driver, "设置新出价")
    _fill_unify_bid_input(driver, price)
    _click_unify_edit_confirm(driver)
    time.sleep(0.4)


def upload_creative_image_v1(driver: webdriver.Chrome, images: list[Path]) -> None:
    click_sidebar_item(driver, "图片/视频")
    dismiss_upload_popup(driver)
    srcs = [compress_image(p) for p in (images or [])[:3] if Path(p).exists()]
    if not srcs:
        log("警告：没有可用图片，跳过上传")
        return
    src = srcs[0]
    log(f"准备上传图片：{src}")

    file_input = None
    for el in driver.find_elements(By.CSS_SELECTOR, 'input[type="file"]'):
        try:
            file_input = el
            break
        except WebDriverException:
            continue
    if file_input is None:
        for el in driver.find_elements(By.CSS_SELECTOR, "button.x-up-block, .x-imgmov-up"):
            try:
                if el.is_displayed():
                    human_click(driver, el)
                    time.sleep(0.5)
                    break
            except WebDriverException:
                continue
        for el in driver.find_elements(By.CSS_SELECTOR, 'input[type="file"]'):
            file_input = el
            break
    if file_input is None:
        screenshot(driver, "03_no_file_input")
        raise TimeoutException("找不到图片上传控件")
    file_input.send_keys(str(src))
    log("已选择本地图片，等待上传…")
    time.sleep(2.0)
    end = time.time() + 18
    while time.time() < end:
        if page_has_text(driver, "上传中") or page_has_text(driver, "正在上传"):
            time.sleep(0.4)
            continue
        break
    time.sleep(0.8)
    dismiss_upload_popup(driver)
    # 点素材确定（若有弹窗）
    for _ in range(8):
        clicked = False
        for el in driver.find_elements(By.CSS_SELECTOR, "button.spaui-button-primary, a.spaui-button-primary"):
            try:
                if not el.is_displayed():
                    continue
                t = (el.text or "").strip()
                if t in {"确定", "确认"}:
                    human_click(driver, el)
                    clicked = True
                    log("已点击素材确定")
                    time.sleep(0.8)
                    break
            except WebDriverException:
                continue
        if not clicked:
            break
    time.sleep(0.6)


def _visible_title_fp(title: str) -> str:
    """腾讯后台字数/查重都不计入 {} 通配槽里的字。"""
    visible = re.sub(r"\{[^{}]*\}", "", title or "")
    return re.sub(r"[-_\s]+", "", visible)


def normalize_creative_lines(kind: str, values: list[str]) -> list[str]:
    """标题≤30、描述合计≤80；超长时智能截断；标题按去掉{}后的字去重。"""
    limit = PLATFORM_TITLE_MAX if kind == "标题" else PLATFORM_DESC_COMBINED_MAX
    out: list[str] = []
    seen: set[str] = set()
    for raw in values or []:
        text = str(raw).strip()
        if not text:
            continue
        clipped = clip_by_platform_len(text, limit)
        before = platform_len(text)
        after = platform_len(clipped)
        if before > limit:
            log(f"{kind}截断 ({before}→{after}): {text[:48]}…")
        if kind == "标题":
            fp = _visible_title_fp(clipped)
            if not fp or fp in seen:
                log(f"跳过重复标题（去掉{{}}后相同）：{clipped}")
                continue
            seen.add(fp)
        out.append(clipped)
    if kind == "标题" and len(out) < 8:
        raise TimeoutException(
            f"可用标题不足 {len(out)} 条（去掉{{}}后互相重复）。请先重新生成该产品创意。"
        )
    if kind == "标题" and len(out) < 20:
        log(f"标题去重后剩余 {len(out)} 条（原 {len(values or [])} 条）")
    return out[:20]


def fill_meta_text(driver: webdriver.Chrome, el: WebElement, value: str) -> None:
    """统一填文案：input / textarea / contenteditable div 均走 React 可识别的事件链。"""
    fill_react_value(driver, el, value)


def _wording_boxes(driver) -> list[WebElement]:
    css = (
        'div.meta-input.spaui-div-input[contenteditable="true"], '
        'div.meta-input.spaui-input.spaui-div-input[contenteditable="true"], '
        'div.emoji-input[contenteditable="true"], '
        '[contenteditable="true"][placeholder*="请输入文案"]'
    )
    out: list[WebElement] = []
    for el in driver.find_elements(By.CSS_SELECTOR, css):
        try:
            if el.is_displayed():
                out.append(el)
        except WebDriverException:
            continue
    return out


def _wording_row_count(driver, el: WebElement) -> int:
    try:
        n = driver.execute_script(
            """
            let n = arguments[0] && arguments[0].parentElement;
            for (let i = 0; i < 8 && n; i++) {
              const m = ((n.innerText || '') + '').match(/(\\d+)\\s*\\/\\s*(30|80)\\b/);
              if (m) return parseInt(m[1], 10);
              n = n.parentElement;
            }
            return 0;
            """,
            el,
        )
        return int(n or 0)
    except (WebDriverException, TypeError, ValueError):
        return 0


def _click_add_wording(driver, add_label: str) -> bool:
    for css in ("button.x-twins-add", "button"):
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if not el.is_displayed():
                    continue
                t = (el.text or "")
                cls = el.get_attribute("class") or ""
                if "x-twins-add" in cls or add_label in t or "还可以添加" in t:
                    human_click(driver, el)
                    return True
            except WebDriverException:
                continue
    return False


def _fill_wording_group_send_keys(
    driver: webdriver.Chrome, kind: str, values: list[str], add_label: str
) -> None:
    """insertText 字数仍为 0 时：点框 + send_keys，模拟真人逐条录入。"""
    click_sidebar_item(driver, kind)
    need = min(20, len(values))
    for _ in range(28):
        boxes = _wording_boxes(driver)
        if len(boxes) >= need:
            break
        if not _click_add_wording(driver, add_label):
            break
        time.sleep(0.25)
    boxes = _wording_boxes(driver)
    ok = 0
    for i, text in enumerate(values[:need]):
        if i >= len(boxes):
            break
        el = boxes[i]
        if _wording_row_count(driver, el) > 0:
            ok += 1
            continue
        try:
            human_click(driver, el)
            time.sleep(0.08)
            el.send_keys(Keys.CONTROL, "a")
            el.send_keys(text)
            time.sleep(0.12)
            driver.execute_script(
                "arguments[0].dispatchEvent(new Event('change',{bubbles:true}));"
                "arguments[0].blur();",
                el,
            )
        except WebDriverException as exc:
            log(f"警告：{kind}第 {i + 1} 条 send_keys 失败：{exc}")
            continue
        boxes = _wording_boxes(driver)
        if i < len(boxes) and _wording_row_count(driver, boxes[i]) > 0:
            ok += 1
    log(f"{kind} 补录完成：字数已计数 {ok}/{need} 条")


def fill_wording_group(driver: webdriver.Chrome, kind: str, values: list[str], add_label: str) -> None:
    """标题 / 描述：先加够输入框，再逐条 insertText；以右侧字数（非空）为准。"""
    click_sidebar_item(driver, kind)
    values = normalize_creative_lines(kind, values)
    if not values:
        log(f"警告：没有{kind}文案")
        return
    time.sleep(0.25)
    try:
        driver.set_script_timeout(120)
    except WebDriverException:
        pass
    ret = driver.execute_async_script(
        SET_CONTENTEDITABLE_JS
        + r"""
        const addLabel = arguments[0];
        const values = arguments[1];
        const done = arguments[arguments.length - 1];
        const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

        const vis = (el) => {
          if (!el) return false;
          const st = window.getComputedStyle(el);
          if (st.display === 'none' || st.visibility === 'hidden') return false;
          return el.getClientRects().length > 0;
        };

        const boxesIn = (root) => Array.from((root || document).querySelectorAll(
          'div.meta-input.spaui-div-input[contenteditable="true"],' +
          'div.meta-input.spaui-input.spaui-div-input[contenteditable="true"],' +
          'div.emoji-input[contenteditable="true"],' +
          '[contenteditable="true"][placeholder*="请输入文案"]'
        )).filter(vis);

        const findAddBtn = (root) => {
          const scope = root || document;
          const twins = Array.from(scope.querySelectorAll('button.x-twins-add')).filter(vis);
          if (twins.length) return twins[0];
          return Array.from(scope.querySelectorAll('button')).find((b) => {
            if (!vis(b)) return false;
            const t = ((b.innerText || '') + '');
            return t.includes(addLabel) || t.includes('还可以添加');
          });
        };

        const sectionRoot = () => {
          const btn = findAddBtn(document);
          if (!btn) return document;
          let n = btn;
          for (let i = 0; i < 12 && n; i++) {
            n = n.parentElement;
            if (n && boxesIn(n).length) return n;
          }
          return btn.parentElement || document;
        };

        const rowCount = (el) => {
          let n = el && el.parentElement;
          for (let i = 0; i < 8 && n; i++) {
            const m = ((n.innerText || '') + '').match(/(\d+)\s*\/\s*(30|80)\b/);
            if (m) return parseInt(m[1], 10);
            n = n.parentElement;
          }
          return 0;
        };

        (async () => {
          const need = values.length;
          for (let i = 0; i < 28; i++) {
            const root = sectionRoot();
            const n = boxesIn(root).length;
            if (n >= need) break;
            const btn = findAddBtn(root) || findAddBtn(document);
            if (!btn) break;
            const before = n;
            btn.click();
            let grew = false;
            for (let w = 0; w < 12; w++) {
              await sleep(80);
              if (boxesIn(sectionRoot()).length > before) { grew = true; break; }
            }
            if (!grew) break;
          }
          const els = boxesIn(sectionRoot());
          let filled = 0;
          let counted = 0;
          for (let i = 0; i < Math.min(els.length, values.length); i++) {
            setContentEditable(els[i], values[i]);
            filled += 1;
            await sleep(120);
            if (rowCount(els[i]) > 0) counted += 1;
          }
          done({ boxes: els.length, filled, counted });
        })().catch((err) => done({ boxes: 0, filled: 0, counted: 0, error: String(err) }));
        """,
        add_label,
        values,
    ) or {}
    filled = int(ret.get("filled") or 0)
    counted = int(ret.get("counted") or 0)
    boxes = int(ret.get("boxes") or 0)
    if ret.get("error"):
        log(f"警告：{kind} JS 注入异常：{ret['error']}")
    log(f"已填入{kind} {filled} 条（字数已计数 {counted} 条，输入框 {boxes} 个）")
    if counted < min(len(values), max(filled, 1)) or boxes < min(len(values), 20):
        _fill_wording_group_send_keys(driver, kind, values, add_label)


def fill_landing_page(driver: webdriver.Chrome, url: str) -> None:
    click_sidebar_item(driver, "落地页")
    click_visible_text(driver, "自定义落地页", timeout=5)
    time.sleep(0.3)
    el = None
    for css in (
        'input[placeholder="请输入自定义链接"]',
        'input.meta-input[placeholder*="自定义链接"]',
    ):
        for node in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if node.is_displayed():
                    el = node
                    break
            except WebDriverException:
                continue
        if el is not None:
            break
    if el is None:
        raise TimeoutException("找不到落地页输入框")
    human_click(driver, el)
    fill_react_value(driver, el, url)
    log(f"已填写落地页：{url}")
    time.sleep(0.8)


def select_brand(driver: webdriver.Chrome, brand: str = BRAND_NAME) -> None:
    """品牌是下拉（请选择一个品牌形象），列表慢加载，点开后必须核对已选中。"""
    click_sidebar_item(driver, "品牌形象")
    end = time.time() + 42
    opened_at = 0.0
    while time.time() < end:
        if page_has_text(driver, "加载中"):
            time.sleep(0.4)
            continue
        selected = driver.execute_script(
            """
            const brand = arguments[0];
            const vis = (el) => el && el.offsetParent !== null && el.getClientRects().length > 0;
            const checked = Array.from(document.querySelectorAll(
              '.x-checkable-div.checked, .x-checkable-div.active, .x-checkable-product-item.checked'
            ));
            const wrong = checked.find((el) => {
              if (!vis(el)) return false;
              const t = ((el.innerText || '') + '').replace(/\\s+/g, '').trim();
              return t && !t.includes('请选择') && !t.includes(brand.replace(/\\s+/g, '')) && t.length < 24;
            });
            if (wrong) {
              const card = Array.from(document.querySelectorAll(
                '.x-checkable-div, .x-checkable-product-item, .x-checkable'
              )).find((el) => vis(el) && ((el.innerText || '') + '').includes(brand));
              if (card) { card.click(); return 'switching'; }
            }
            if (checked.some((el) => vis(el) && ((el.innerText || '') + '').includes(brand))) {
              return true;
            }
            const sel = Array.from(document.querySelectorAll(
              '.selection-single, .selection-single-text, .spaui-selection-item-content'
            )).find((el) => vis(el) && ((el.innerText || '') + '').includes(brand)
              && !((el.innerText || '') + '').includes('请选择'));
            return !!sel;
            """,
            brand,
        )
        if selected is True:
            log(f"已选择品牌形象：{brand}")
            time.sleep(0.25)
            return
        if selected == "switching":
            log(f"正在改选品牌形象为：{brand}")
            time.sleep(0.45)
            continue
        hit = driver.execute_script(
            """
            const brand = arguments[0];
            const vis = (el) => el && el.offsetParent !== null && el.getClientRects().length > 0;
            const label = Array.from(document.querySelectorAll('label.meta-name-label, label'))
              .find((el) => vis(el) && ((el.innerText || '') + '').includes('品牌形象'));
            if (label) label.scrollIntoView({block: 'center'});

            const cards = Array.from(document.querySelectorAll(
              '.x-checkable-div, .x-checkable-product-item, .x-checkable'
            )).filter(vis);
            const card = cards.find((el) => {
              const t = ((el.innerText || '') + '').trim();
              return t.includes(brand) && t.length < 80;
            });
            if (card) { card.click(); return 'card'; }

            const items = Array.from(document.querySelectorAll(
              'ul.selection-results li, li.selection-info, li.spaui-select-item, .spaui-select-item'
            )).filter(vis);
            const item = items.find((el) => ((el.innerText || '') + '').includes(brand));
            if (item) { item.click(); return 'item'; }

            const search = Array.from(document.querySelectorAll(
              '.selection-drop input, .selection-search input, input[placeholder="搜索"]'
            )).find(vis);
            if (search && document.querySelector('ul.selection-results')) {
              return 'need-search';
            }

            const trig = Array.from(document.querySelectorAll(
              '.selection-single, .meta-select .selection-container, span, div'
            )).find((el) => {
              if (!vis(el)) return false;
              const t = ((el.innerText || el.getAttribute('placeholder') || '') + '');
              return t.includes('请选择一个品牌形象') || t.includes('请选择品牌');
            });
            if (trig) { trig.click(); return 'open'; }
            return '';
            """,
            brand,
        )
        if hit == "card" or hit == "item":
            time.sleep(0.45)
            continue
        if hit == "need-search":
            for el in driver.find_elements(
                By.CSS_SELECTOR,
                '.selection-drop input, .selection-search input, input[placeholder="搜索"]',
            ):
                try:
                    if not el.is_displayed():
                        continue
                    human_click(driver, el)
                    fill_react_value(driver, el, brand)
                    try:
                        el.send_keys(Keys.ENTER)
                    except WebDriverException:
                        pass
                    time.sleep(0.6)
                    break
                except WebDriverException:
                    continue
            continue
        if hit == "open":
            opened_at = time.time()
            time.sleep(0.7)
            continue
        if opened_at and time.time() - opened_at > 8:
            click_sidebar_item(driver, "品牌形象")
            opened_at = 0.0
        time.sleep(0.45)
    screenshot(driver, "03_no_brand")
    raise TimeoutException(f"品牌形象未加载或未选中「{brand}」")


def fill_creative_name(driver: webdriver.Chrome, name: str) -> None:
    click_sidebar_item(driver, "创意设置")
    time.sleep(0.4)
    el = None
    for node in driver.find_elements(
        By.XPATH,
        '//label[contains(.,"创意名称")]/ancestor::div[contains(@class,"meta")][1]//input',
    ):
        try:
            if node.is_displayed():
                el = node
                break
        except WebDriverException:
            continue
    if el is None:
        for node in driver.find_elements(By.CSS_SELECTOR, "div.x-card input.meta-input"):
            try:
                if node.is_displayed() and node.get_attribute("value"):
                    el = node
                    break
            except WebDriverException:
                continue
    if el is None:
        log("警告：找不到创意名称输入框")
        return
    human_click(driver, el)
    fill_react_value(driver, el, name[:60])
    log(f"已填写创意名称：{name[:60]}")
    time.sleep(0.3)


def submit_keyword_creative(driver: webdriver.Chrome) -> None:
    end = time.time() + 12
    btn = None
    while time.time() < end:
        for el in driver.find_elements(By.CSS_SELECTOR, "button.spaui-button-primary"):
            try:
                if el.is_displayed() and "提交关键词-创意" in (el.text or "").replace(" ", ""):
                    if el.get_attribute("disabled"):
                        continue
                    btn = el
                    break
            except WebDriverException:
                continue
        if btn is not None:
            break
        time.sleep(0.3)
    if btn is not None:
        human_click(driver, btn)
        log("已点击：提交关键词-创意")
        time.sleep(1.5)
        return
    if not click_visible_text(driver, "提交关键词-创意", timeout=10):
        screenshot(driver, "03_no_submit_creative")
        raise TimeoutException("找不到「提交关键词-创意」")
    log("已点击：提交关键词-创意")
    time.sleep(1.5)


def wait_creative_success(driver: webdriver.Chrome, timeout: float = 50) -> None:
    end = time.time() + timeout
    while time.time() < end:
        if page_has_text(driver, "确认提交") or page_has_text(driver, "确认新建创意"):
            click_visible_text(driver, "确定", timeout=2)
            time.sleep(0.5)
        ok = False
        try:
            ok = bool(
                driver.execute_script(
                    """
                    const t = ((document.body && document.body.innerText) || '');
                    if (t.includes('创意提交成功') || t.includes('个创意提交成功')
                        || t.includes('关键词-创意提交成功')) return true;
                    const nodes = document.querySelectorAll(
                      '.spaui-toast, .spaui-message, .spaui-dialog-title, .spaui-dialog-body'
                    );
                    for (const el of nodes) {
                      const s = ((el.innerText || '') + '');
                      if (s.includes('成功') && (s.includes('创意') || s.includes('提交'))) return true;
                    }
                    return t.includes('返回创意管理') && t.includes('成功');
                    """
                )
            )
        except WebDriverException:
            ok = page_has_text(driver, "创意提交成功")
        url = driver.current_url or ""
        left_form = "search-creatives-add" not in url and (
            "admanage" in url or "creatives" in url
        )
        if ok or left_form:
            log("创意提交成功")
            for el in driver.find_elements(By.CSS_SELECTOR, "button.spaui-button-primary"):
                try:
                    if el.is_displayed() and "返回创意管理" in (el.text or ""):
                        human_click(driver, el)
                        log("已点击：返回创意管理")
                        time.sleep(1.2)
                        if "search-creatives-add" in (driver.current_url or ""):
                            recover_browser_state(driver)
                        return
                except WebDriverException:
                    continue
            click_visible_text(driver, "返回创意管理", timeout=3)
            time.sleep(0.8)
            if "search-creatives-add" in (driver.current_url or ""):
                recover_browser_state(driver)
            return
        hint = form_error_hint(driver)
        if hint and ("品牌" in hint or "提交失败" in hint or "重复内容" in hint):
            screenshot(driver, "03_creative_brand_error")
            raise TimeoutException(f"创意提交失败：{hint}")
        time.sleep(0.4)
    screenshot(driver, "03_creative_no_success")
    raise TimeoutException("未看到「创意提交成功」弹窗")


def _record_round_done(job: dict, reason: str = "") -> None:
    product = job["产品名"]
    plan = job["计划"]
    try:
        changed, new_count = record_product_round_success(PRODUCT_XLSX, product, plan)
        extra = f"（{reason}）" if reason else ""
        if changed:
            log(f"产品上线次数已更新：{product} 上线次数={new_count}{extra}")
        else:
            log(f"产品名表上线次数已是 {new_count}：{product}{extra}")
    except PermissionError:
        log(f"警告：未能改状态/上线次数：{product}")
    except Exception as exc:
        log(f"警告：更新产品状态/上线次数失败：{exc}")


def _mark_skipped_existing_creative(job: dict) -> None:
    product = job["产品名"]
    plan = job["计划"]
    log(f"跳过（已有创意）：{product} / {plan}")
    _record_round_done(job, "已有创意视为本轮完成")


def fill_and_submit_creative(
    driver: webdriver.Chrome,
    job: dict,
    skip_submit: bool = False,
) -> None:
    product = job["产品名"]
    plan = job["计划"]
    landing = job["落地页链接"]
    fill_creative_keywords(driver, job.get("关键词") or [])
    set_keyword_unified_bid(driver, job.get("出价") or "0.5")
    upload_creative_image_v1(driver, job.get("图片") or [])
    fill_wording_group(driver, "标题", job.get("标题") or [], "添加标题")
    fill_wording_group(driver, "描述", job.get("描述") or [], "添加描述")
    fill_landing_page(driver, landing)
    select_brand(driver)
    fill_creative_name(driver, plan)
    screenshot(driver, f"03_creative_filled_{product}")
    if skip_submit:
        log("已跳过提交创意（--skip-submit）")
        return
    submit_keyword_creative(driver)
    wait_creative_success(driver)
    ensure_single_window(driver)
    _record_round_done(job)
    log(f"完成：{product} / {plan}")


def _create_new_adgroup(driver: webdriver.Chrome, job: dict) -> None:
    plan = job["计划"]
    product = job["产品名"]
    bid = job.get("出价") or "0.5"
    open_adgroup_page(driver)
    click_lead_goal(driver)
    click_activity_product_type(driver)
    select_activity_product(driver, plan, product)
    keep_only_qq_browser_siteset(driver)
    expand_more_settings(driver)
    select_pc_scene_only(driver)
    click_adgroup_nav(driver, "出价与预算")
    select_cpc_cost(driver)
    fill_bid(driver, bid)
    select_long_term(driver)
    fill_adgroup_name(driver, plan)
    screenshot(driver, f"03_adgroup_filled_{product}")


def create_one_adgroup_and_creative(
    driver: webdriver.Chrome,
    job: dict,
    skip_submit: bool = False,
) -> None:
    product = job["产品名"]
    plan = job["计划"]

    log("=" * 60)
    log(f"步骤3：新建营销单元 + 创意：{product} / {plan}")

    cached = cached_adgroup_id(plan)
    log("到投放管理查找已有营销单元")
    adgroup_id = find_existing_adgroup_id(driver, plan, timeout=15)
    if adgroup_id:
        if cached and cached != adgroup_id:
            log(f"投放管理校正 ID：{cached} → {adgroup_id}")
        remember_adgroup_id(plan, adgroup_id)
    elif cached:
        log(f"投放管理未找到 {plan}，本地缓存 ID {cached} 已失效，清除后改为新建")
        forget_adgroup_id(plan)

    if adgroup_id:
        log(f"营销单元已存在，跳过新建，直接补创意 adgroup_id={adgroup_id}")
        try:
            _open_creative_page(driver, plan, adgroup_id)
        except TimeoutException as exc:
            if "已有创意" in str(exc):
                _mark_skipped_existing_creative(job)
                recover_browser_state(driver)
                return
            raise
    else:
        _create_new_adgroup(driver, job)
        if skip_submit:
            log("已跳过提交营销单元（--skip-submit）")
            return
        try:
            submit_adgroup_until_success(driver, plan)
            # 提交成功后可能已在创意页；未跳转时再等/从投放管理补 ID
            if not wait_creative_ui(driver, timeout=6):
                goto_creative_page(driver, plan)
        except TimeoutException as exc:
            if "营销单元名称已存在" not in str(exc):
                aid = adgroup_id_from_url(driver)
                if aid:
                    remember_adgroup_id(plan, aid)
                raise
            log("营销单元名称已存在，改为给原单元补创意")
            adgroup_id = find_existing_adgroup_id(driver, plan, timeout=18)
            if not adgroup_id:
                raise TimeoutException(f"名称重复但广告管理未找到营销单元：{plan}") from exc
            try:
                _open_creative_page(driver, plan, adgroup_id)
            except TimeoutException as exc2:
                if "已有创意" in str(exc2):
                    _mark_skipped_existing_creative(job)
                    recover_browser_state(driver)
                    return
                raise

    aid = adgroup_id_from_url(driver) or adgroup_id or cached_adgroup_id(plan)
    if aid:
        remember_adgroup_id(plan, aid)

    fill_and_submit_creative(driver, job, skip_submit=skip_submit)


def step_batch_create_adgroups(
    driver: webdriver.Chrome,
    jobs: list[dict],
    skip_submit: bool = False,
    login_timeout: int = 300,
) -> tuple[list[dict], webdriver.Chrome]:
    """步骤3：逐个新建营销单元并提交关键词-创意。返回本轮失败的 job。"""
    if not jobs:
        log("步骤3：没有待投放产品，跳过")
        return [], driver
    log(f"步骤3：新建营销单元 + 创意，本轮 {len(jobs)} 个")
    failed_jobs: list[dict] = []
    for job in jobs:
        driver = ensure_driver_alive(driver, login_timeout)
        try:
            create_one_adgroup_and_creative(driver, job, skip_submit=skip_submit)
            ensure_single_window(driver)
            time.sleep(1.0)
        except Exception as exc:
            failed_jobs.append(job)
            log(f"{job.get('产品名')} 失败：{exc}")
            if _session_dead_error(exc) or not driver_alive(driver):
                log("浏览器 session 已失效，下一产品前将重启浏览器")
            else:
                try:
                    screenshot(driver, f"error_adgroup_{job.get('产品名')}")
                except WebDriverException:
                    pass
                recover_browser_state(driver)
            continue
    if failed_jobs:
        names = "、".join(str(j.get("产品名") or "") for j in failed_jobs)
        log(f"本轮完成：失败 {len(failed_jobs)}/{len(jobs)} 个：{names}")
    else:
        log(f"本轮完成：全部成功 {len(jobs)} 个")
    return failed_jobs, driver


def run_adgroups_until_done(
    driver: webdriver.Chrome,
    jobs: list[dict],
    skip_submit: bool = False,
    login_timeout: int = 300,
) -> tuple[int, webdriver.Chrome]:
    """全部过一遍后，对失败项再扫再跑，直到全部完成。"""
    if skip_submit:
        failed, driver = step_batch_create_adgroups(
            driver, jobs, skip_submit=True, login_timeout=login_timeout
        )
        return len(failed), driver

    pending = list(jobs)
    total = len(pending)
    idle = 0
    round_i = 0
    while pending:
        round_i += 1
        log("=" * 60)
        log(f"第 {round_i} 轮扫描，待完成 {len(pending)}/{total} 个")
        failed, driver = step_batch_create_adgroups(
            driver, pending, skip_submit=False, login_timeout=login_timeout
        )
        progressed = len(pending) - len(failed)
        if not failed:
            log(f"全部完成：{total} 个")
            return 0, driver
        if progressed == 0:
            idle += 1
            log(f"本轮没有新成功，将再试失败项（连续无进展 {idle} 轮）")
            if idle >= 10:
                names = "、".join(str(j.get("产品名") or "") for j in failed)
                log(f"连续 10 轮仍失败，停止。剩余 {len(failed)} 个：{names}")
                return len(failed), driver
        else:
            idle = 0
            log(f"本轮新成功 {progressed} 个，继续处理失败 {len(failed)} 个")
        pending = failed
        time.sleep(2.0)
    return 0, driver


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="腾讯营销新后台自动化（v1.0）",
        formatter_class=argparse.RawTextHelpFormatter,
        epilog=(
            "示例：\n"
            "  python tencent_ads_auto_v1.0.py --dry-run --limit 1\n"
            "  python tencent_ads_auto_v1.0.py --product 迷你世界\n"
            "  python tencent_ads_auto_v1.0.py --account 默认账户\n"
            "  python tencent_ads_auto_v1.0.py --create-activity\n"
            "  python tencent_ads_auto_v1.0.py --create-activity --product 迷你世界\n"
            "  python tencent_ads_auto_v1.0.py --next-round --dry-run\n"
            "  python tencent_ads_auto_v1.0.py --next-round --limit 10\n"
        ),
    )
    p.add_argument(
        "--product",
        action="append",
        default=[],
        help="指定产品名，可重复；默认读启用且上线次数=0 的产品",
    )
    p.add_argument(
        "--account",
        default="",
        help="指定账户名或账户id；默认取 账户.xlsx 里状态=启用的第一条",
    )
    p.add_argument("--dry-run", action="store_true", help="只核对数据，不打开浏览器")
    p.add_argument(
        "--create-activity",
        action="store_true",
        help="只跑步骤1：活动库批量新建产品（一次性，默认不跑）",
    )
    p.add_argument("--skip-confirm", action="store_true", help="步骤1填完表单不点确定")
    p.add_argument(
        "--skip-create-activity",
        action="store_true",
        help=argparse.SUPPRESS,  # 兼容旧命令；步骤1已改为默认不跑
    )
    p.add_argument(
        "--skip-adgroup",
        action="store_true",
        help="跳过步骤3（新建营销单元 + 创意）",
    )
    p.add_argument("--skip-submit", action="store_true", help="填完营销单元不提交、不建创意")
    p.add_argument("--login-timeout", type=int, default=300, help="扫码登录等待秒数")
    p.add_argument("--limit", type=int, default=0, help="最多处理 N 个产品（0=不限）")
    p.add_argument(
        "--next-round",
        action="store_true",
        help="下一轮上线：读启用且上线次数≥1 的产品，新建 {产品}-cpc-{次数+1}（或下一号）和新落地页 PID",
    )
    return p.parse_args()


def main() -> int:
    args = parse_args()
    sys.stdout.reconfigure(encoding="utf-8")

    log("读取账户 / 产品库 / config / 词包 / 创意 / 图片")
    try:
        n_flush = flush_pending_product_status(PRODUCT_XLSX)
        if n_flush:
            log(f"已补写产品名表待处理状态 {n_flush} 条（此前 Excel 占用未能写入）")
    except Exception as exc:
        log(f"警告：补写产品名表状态失败：{exc}")
    try:
        resolve_account(args.account)
    except RuntimeError as exc:
        log(str(exc))
        return 1
    try:
        col = ensure_upload_count_column(PRODUCT_XLSX, _uploaded_plan_names())
        if col:
            log(f"产品名表列：{col}（完整上线成功 +1，未上过=0）")
        else:
            log("警告：未能写入「上线次数」")
    except PermissionError:
        log("警告：未能写入上线次数")
    names = list(args.product or [])
    if not names:
        if args.next_round:
            names = load_product_list(
                PRODUCT_XLSX,
                status_filter="启用",
                min_upload_count=1,
            )
        else:
            names = load_product_list(
                PRODUCT_XLSX, status_filter="启用", max_upload_count=0
            )
    if args.next_round and names:
        counts = load_upload_counts(PRODUCT_XLSX)
        enabled = load_product_list(PRODUCT_XLSX, status_filter="启用")

        def _is_enabled(product: str) -> bool:
            if product in enabled:
                return True
            return any(product_name_equal(product, x) for x in enabled)

        dropped0: list[str] = []
        dropped_st: list[str] = []
        kept: list[str] = []
        for name in names:
            if _upload_count_of(counts, name) < 1:
                dropped0.append(name)
            elif not _is_enabled(name):
                dropped_st.append(name)
            else:
                kept.append(name)
        if dropped0:
            log(
                "跳过上线次数=0（尚未完整上过第一轮，请先不加 --next-round）："
                + "、".join(dropped0)
            )
        if dropped_st:
            log(
                "跳过状态不是启用："
                + "、".join(dropped_st)
            )
        names = kept
    if args.limit and args.limit > 0:
        names = names[: args.limit]
    if not names:
        if args.next_round:
            log(
                "没有可开下一轮的产品。请确认「上线次数」≥1（未上过是 0），"
                "或用 --product 指定。"
            )
        else:
            log("没有启用且上线次数为 0 的产品，或用 --product 指定。")
        return 1

    if args.next_round:
        unused = count_unused_pids(PID_CSV)
        preview_rows = describe_next_round(names)
        need_new = sum(1 for r in preview_rows if r["动作"].startswith("新建"))
        log(
            f"下一轮规划：{len(names)} 个产品，其中 {need_new} 个要新 PID；"
            f"PID 池未用 {unused} 个"
        )
        for row in preview_rows:
            print(
                f"  {row['产品名']}：上线次数={row.get('上线次数') or '0'}  "
                f"{row['当前计划'] or '-'} → {row['下一计划'] or '-'}  ({row['动作']})"
            )
        if need_new > unused:
            log(
                f"未用 PID 不够（需要 {need_new}，仅剩 {unused}）。"
                f"请先往 PID 池加未用 PID，或加 --limit {unused} / --product 缩小范围。"
            )
            return 1
        if args.dry_run:
            log(f"dry-run 完成（未写 config、未占 PID），共 {len(names)} 个")
            return 0
        names, created = prepare_next_round_configs(names)
        log(f"下一轮 config 已就绪：{len(names)} 个（新建 {created} 行）")
        if not names:
            return 1

    jobs = build_jobs(names)

    if not jobs:
        log("没有可处理的产品")
        return 1

    for job in jobs:
        preview_job(job)

    if args.dry_run:
        log(f"dry-run 完成，共 {len(jobs)} 个")
        return 0

    LOG_DIR.mkdir(parents=True, exist_ok=True)
    driver = create_driver()
    failed = 0
    try:
        ensure_login(driver, args.login_timeout)

        if args.create_activity:
            failed += step_batch_create_activities(
                driver,
                jobs,
                skip_confirm=args.skip_confirm,
            )
        else:
            if args.skip_adgroup:
                log("已跳过步骤3：新建营销单元 + 创意")
            else:
                failed, driver = run_adgroups_until_done(
                    driver,
                    jobs,
                    skip_submit=args.skip_submit,
                    login_timeout=args.login_timeout,
                )

        if failed:
            log(f"本批完成，失败 {failed} 个")
            return 1
        log(f"本批全部完成：{len(jobs)} 个")
        return 0
    finally:
        driver.quit()


if __name__ == "__main__":
    raise SystemExit(main())
