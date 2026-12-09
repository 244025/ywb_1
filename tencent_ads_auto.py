# -*- coding: utf-8 -*-
"""
腾讯营销搜索广告全流程上线。

流程：扫码登录 → 新建计划（线索留资）→ 版位/出价 → 手动填词 → 创意/落地页/图片 → 提交。

使用本地 chromedriver.exe 驱动 Chrome。首次运行请扫码登录，登录态保存在 .browser_profile。
"""

from __future__ import annotations

import argparse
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
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

from asset_paths import IMAGE_DIR, LEGACY_IMAGE_DIR, adopt_file, ensure_asset_dirs
from data_loader import (
    load_config,
    load_creatives,
    load_keywords,
    load_product_list,
    merge_product,
    split_keywords,
    ensure_product_keywords,
    find_product_images,
    update_config_plan,
    record_product_round_success,
    flush_pending_product_status,
    dedupe_keywords,
    _lookup_ci,
)

ROOT = Path(__file__).resolve().parent
ACCOUNT_ID = "85506599"
LOGIN_URL = (
    "https://sso.e.qq.com/login/hub?service_tag=10"
    "&sso_redirect_uri=https%3A%2F%2Fad.qq.com%2F"
)
MANAGE_URL = (
    f"https://ad.qq.com/atlas/{ACCOUNT_ID}/admanage/index?type=search&tab=campaign"
    "&query=%7B%22operation_status%22:%5B%22CALCULATE_STATUS_EXCLUDE_DEL%22%5D%7D"
)
CREATE_URL = f"https://ad.qq.com/atlas/{ACCOUNT_ID}/ad/create?search-ad-3=true"

CONFIG_XLSX = ROOT / "config.xlsx"
PID_CSV = ROOT / "PID管理.csv"
KEYWORD_XLSX = ROOT / "词包管理.xlsx"
PRODUCT_XLSX = ROOT / "产品名.xlsx"
KEYWORD_TEMPLATE = ROOT / "keyword_template.txt"
CREATIVES_CSV = ROOT / "creatives" / "creatives.csv"
CREATIVES_DIR = ROOT / "creatives"
CHROMEDRIVER = ROOT / "chromedriver.exe"
PROFILE_DIR = ROOT / ".browser_profile"
LOG_DIR = ROOT / "logs"
IMAGE_LIMIT = 400 * 1024
MIN_IMAGE_W = 1280
MIN_IMAGE_H = 720


def compress_image(src: Path) -> Path:
    """上传前处理：尺寸 ≥1280x720，体积 ≤400KB，输出 JPEG。"""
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

    # 不足 1280x720：等比放大铺满后居中裁切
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
        # 已达标且够小，直接用原图
        return src
    else:
        # 仅体积过大：在不低于 1280x720 前提下可适度缩小长边
        if max(w, h) > 1920:
            img.thumbnail((1920, 1920), Image.Resampling.LANCZOS)
            w, h = img.size
            if w < MIN_IMAGE_W or h < MIN_IMAGE_H:
                scale = max(MIN_IMAGE_W / w, MIN_IMAGE_H / h)
                img = img.resize(
                    (max(MIN_IMAGE_W, int(round(w * scale))),
                     max(MIN_IMAGE_H, int(round(h * scale)))),
                    Image.Resampling.LANCZOS,
                )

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
    # 仍超限：略压分辨率但保持 ≥1280x720
    tw, th = img.size
    for factor in (0.92, 0.85, 0.78):
        nw = max(MIN_IMAGE_W, int(tw * factor))
        nh = max(MIN_IMAGE_H, int(th * factor))
        # 保持比例后再保证最小边
        scaled = img.resize((nw, nh), Image.Resampling.LANCZOS)
        sw, sh = scaled.size
        if sw < MIN_IMAGE_W or sh < MIN_IMAGE_H:
            sc = max(MIN_IMAGE_W / sw, MIN_IMAGE_H / sh)
            scaled = scaled.resize(
                (max(MIN_IMAGE_W, int(round(sw * sc))),
                 max(MIN_IMAGE_H, int(round(sh * sc)))),
                Image.Resampling.LANCZOS,
            )
        scaled.save(dest, "JPEG", quality=55, optimize=True)
        if dest.stat().st_size <= IMAGE_LIMIT:
            log(
                f"图片已二次压缩 {src.name} → {scaled.size[0]}x{scaled.size[1]} "
                f"{dest.stat().st_size // 1024}KB"
            )
            return dest
        img = scaled
    img.save(dest, "JPEG", quality=40, optimize=True)
    log(f"图片处理兜底 {src.name} → {dest.stat().st_size // 1024}KB（可能仍偏大）")
    return dest


def ensure_product_creatives(product: str, creatives: dict) -> dict:
    """creatives.csv 没有该产品时，调用创意生成并重新加载。"""
    hit = creatives.get(product) or _lookup_ci(creatives, product)
    if hit and hit.get("标题") and hit.get("描述"):
        return creatives
    log(f"创意缺失，开始为「{product}」自动生成…")
    sys.path.insert(0, str(CREATIVES_DIR))
    try:
        import generate_creatives as gen  # noqa: WPS433
    except Exception as exc:
        raise RuntimeError(
            f"无法导入创意生成模块，请检查 creatives/：{exc}"
        ) from exc
    try:
        gen.generate_for_products([product], output=CREATIVES_CSV, append=True)
    except Exception as exc:
        raise RuntimeError(f"自动生成创意失败（{product}）：{exc}") from exc
    return load_creatives(CREATIVES_CSV)


def ensure_product_images(product: str, image_dir: Path) -> list[Path]:
    """本地无图 → 联想截图 → 应用宝 → 微软商店 → 联想 Logo + 推广图。"""
    ensure_asset_dirs()
    images = find_product_images(product, image_dir)
    if not images and LEGACY_IMAGE_DIR.exists():
        legacy = find_product_images(product, LEGACY_IMAGE_DIR)
        if legacy:
            images = [adopt_file(p, image_dir) for p in legacy]
            log(f"已从旧目录拷入 {len(images)} 张图：{images[0].name}")
            return images
    if images:
        return images

    image_dir.mkdir(parents=True, exist_ok=True)

    log(f"本地无图，调用联想爬虫补「{product}」…")
    try:
        from spiders.lenovo_backdrop import crawl_one_product

        paths = crawl_one_product(product, output_dir=str(image_dir))
        images = [Path(p) for p in paths if Path(p).exists()]
    except Exception as exc:
        log(f"警告：联想爬取失败（{product}）：{exc}")
        images = []
    if not images:
        images = find_product_images(product, image_dir)
    if images:
        log(f"已补图(联想) {len(images)} 张：{images[0].name}")
        return images

    # 2) 应用宝 + 3) 微软商店
    try:
        from image_fallback import (
            crawl_baoku_logo_one,
            crawl_lenovo_logo_one,
            crawl_msstore_one,
            crawl_yyb_logo_one,
            crawl_yyb_one,
            generate_name_download_image,
            generate_promo_image,
        )
    except Exception as exc:
        log(f"警告：无法导入 image_fallback：{exc}")
        return find_product_images(product, image_dir)

    log(f"联想无图，尝试应用宝补「{product}」…")
    try:
        images = crawl_yyb_one(product, image_dir)
    except Exception as exc:
        log(f"警告：应用宝爬取失败：{exc}")
        images = []
    if not images:
        images = find_product_images(product, image_dir)
    if images:
        log(f"已补图(应用宝) {len(images)} 张：{images[0].name}")
        return images

    log(f"应用宝无图，尝试微软商店补「{product}」…")
    try:
        images = crawl_msstore_one(product, image_dir)
    except Exception as exc:
        log(f"警告：微软商店爬取失败：{exc}")
        images = []
    if not images:
        images = find_product_images(product, image_dir)
    if images:
        log(f"已补图(微软) {len(images)} 张：{images[0].name}")
        return images

    # 4) 360宝库 Logo（软件号=appid）→ 联想 → 应用宝，再拼推广图
    log(f"商店均无图，抓 Logo 并生成推广图「{product}」…")
    logo = None
    try:
        logo = crawl_baoku_logo_one(product)
    except Exception as exc:
        log(f"警告：360宝库 Logo 爬取失败：{exc}")
    if logo:
        log(f"已拿到360宝库 Logo：{logo}")
    if not logo:
        try:
            logo = crawl_lenovo_logo_one(product)
        except Exception as exc:
            log(f"警告：联想 Logo 爬取失败：{exc}")
    if not logo:
        try:
            logo = crawl_yyb_logo_one(product)
        except Exception as exc:
            log(f"警告：应用宝 Logo 爬取失败：{exc}")
        if logo:
            log(f"已拿到应用宝 Logo：{logo}")
    if not logo:
        log(f"Logo 未抓到，生成产品名+立即下载图：{product}")
        try:
            promo = generate_name_download_image(product, image_dir)
        except Exception as exc:
            log(f"警告：名称下载图生成失败：{exc}")
            promo = None
    else:
        log(f"已拿到 Logo：{logo}")
        try:
            promo = generate_promo_image(product, image_dir, logo_path=logo)
        except Exception as exc:
            log(f"警告：推广图生成失败：{exc}")
            promo = None
    if promo and promo.exists():
        log(f"已生成推广图：{promo.name}")
        return [promo]

    log(f"警告：仍未拿到「{product}」可用图片")
    return []



def log(msg: str) -> None:
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)


def screenshot(driver: webdriver.Chrome, name: str) -> None:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    path = LOG_DIR / f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{name}.png"
    try:
        driver.save_screenshot(str(path))
        log(f"截图 {path.name}")
    except Exception as exc:
        log(f"截图失败：{exc}")


def wait(driver: webdriver.Chrome, timeout: float = 30) -> WebDriverWait:
    return WebDriverWait(driver, timeout)


def find_first(driver: webdriver.Chrome, *css_list: str, timeout: float = 20) -> WebElement:
    end = time.time() + timeout
    last_err: Exception | None = None
    while time.time() < end:
        for css in css_list:
            try:
                els = driver.find_elements(By.CSS_SELECTOR, css)
                for el in els:
                    if el.is_displayed():
                        return el
            except WebDriverException as exc:
                last_err = exc
        time.sleep(0.3)
    raise TimeoutException(f"找不到元素：{css_list}") from last_err


def js_click(driver: webdriver.Chrome, el: WebElement) -> None:
    """点击元素；元素已失效时不抛致命错误（由调用方重找）。"""
    try:
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
        time.sleep(0.15)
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


def safe_click(driver: webdriver.Chrome, el: WebElement) -> bool:
    """尽量点一次；成功 True，元素失效/点不到 False。"""
    if el is None:
        return False
    try:
        # 先确认节点仍在 DOM，避免后续 click 抛致命错
        if not el.is_displayed():
            return False
    except (StaleElementReferenceException, NoSuchElementException, WebDriverException):
        return False
    try:
        human_click(driver, el)
        return True
    except (StaleElementReferenceException, NoSuchElementException):
        return False
    except WebDriverException:
        try:
            driver.execute_script("arguments[0].click();", el)
            return True
        except (StaleElementReferenceException, NoSuchElementException, WebDriverException):
            return False


def fill_react_value(driver: webdriver.Chrome, el: WebElement, value: str) -> None:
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


def fill_many_inputs(driver: webdriver.Chrome, placeholder: str, values: list[str]) -> int:
    return driver.execute_script(
        """
        const placeholder = arguments[0];
        const values = arguments[1];
        const inputs = Array.from(document.querySelectorAll('input.meta-input'))
            .filter(el => el.getAttribute('placeholder') === placeholder);
        const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value').set;
        let filled = 0;
        inputs.forEach((input, index) => {
            if (!values[index]) return;
            setter.call(input, values[index]);
            input.dispatchEvent(new Event('input', { bubbles: true }));
            input.dispatchEvent(new Event('change', { bubbles: true }));
            filled += 1;
        });
        return filled;
        """,
        placeholder,
        values,
    )


def page_is_loading(driver: webdriver.Chrome) -> bool:
    return bool(
        driver.execute_script(
            """
            const text = document.body ? (document.body.innerText || '') : '';
            if (text.includes('页面加载中')) return true;
            const nodes = Array.from(document.querySelectorAll('div,span'));
            return nodes.some(el => {
              const t = (el.textContent || '').trim();
              return t === '页面加载中' && el.offsetParent !== null;
            });
            """
        )
    )


def wait_page_idle(driver: webdriver.Chrome, timeout: float = 40) -> None:
    """等「页面加载中」消失，避免下一步点在半加载状态导致表单重置。"""
    end = time.time() + timeout
    # 先给一点时间让 loading 出现
    time.sleep(0.4)
    saw_loading = page_is_loading(driver)
    while time.time() < end:
        loading = page_is_loading(driver)
        if loading:
            saw_loading = True
            time.sleep(0.4)
            continue
        # 若见过 loading，再稳定一会儿；没见过也至少等稳
        time.sleep(0.6 if saw_loading else 0.3)
        if not page_is_loading(driver):
            return
    log("警告：等待页面加载超时，继续尝试")


def dismiss_blocking_modals(driver: webdriver.Chrome) -> bool:
    """关掉「修改推广目标」等挡路弹窗。"""
    clicked = False
    # 修改推广目标 → 确定（清空已填内容确认）
    try:
        body = driver.execute_script(
            "return (document.body && document.body.innerText) || '';"
        ) or ""
    except WebDriverException:
        body = ""
    if "修改推广目标" in body or "已填写的广告内容将会被清空" in body:
        for xp in (
            '//button[normalize-space()="确定"]',
            '//div[contains(@class,"modal")]//button[contains(@class,"primary")]',
        ):
            for el in driver.find_elements(By.XPATH, xp):
                try:
                    if el.is_displayed() and "确定" in (el.text or ""):
                        js_click(driver, el)
                        log("已确认弹窗：修改推广目标")
                        time.sleep(0.6)
                        clicked = True
                        break
                except WebDriverException:
                    continue
            if clicked:
                break
    return clicked


def next_unique_plan_name(base: str, attempt: int) -> str:
    """计划名冲突时生成新名：xxx-cpc-2 / 时间戳后缀。"""
    base = (base or "plan").strip()
    m = re.match(r"^(.*?)-cpc-(\d+)$", base)
    if m:
        stem, n = m.group(1), int(m.group(2))
        return f"{stem}-cpc-{n + attempt}"
    if attempt <= 1:
        return f"{base}-cpc-2"
    stamp = datetime.now().strftime("%H%M%S")
    return f"{base}-{stamp}"[:60]


def click_next(driver: webdriver.Chrome) -> None:
    dismiss_blocking_modals(driver)
    wait_page_idle(driver, timeout=25)
    btn = None
    for css in (
        'button[data-hottag="Click.Step.Phoenix.Campaign.Next"]',
        'button[data-hottag="Click.Step.Phoenix.Ad.Next"]',
        'button[data-hottag*="Next"]',
        "div.submit-section button.spaui-button-primary",
    ):
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if el.is_displayed() and "下一步" in (el.text or ""):
                    btn = el
                    break
            except WebDriverException:
                continue
        if btn is not None:
            break
    if btn is None:
        candidates = driver.find_elements(By.CSS_SELECTOR, "button.spaui-button-primary")
        btn = next(
            (b for b in reversed(candidates) if "下一步" in (b.text or "") and b.is_displayed()),
            None,
        )
    if btn is None:
        dismiss_blocking_modals(driver)
        raise NoSuchElementException("找不到「下一步」按钮")
    js_click(driver, btn)
    time.sleep(1.0)
    wait_page_idle(driver, timeout=40)


def set_checkbox_by_text(driver: webdriver.Chrome, label_text: str, checked: bool, timeout: float = 15) -> None:
    end = time.time() + timeout
    label = None
    while time.time() < end:
        labels = driver.find_elements(By.CSS_SELECTOR, "label.spaui-checkbox")
        for lb in labels:
            try:
                text = (lb.text or "").strip()
                if not text:
                    em = lb.find_elements(By.CSS_SELECTOR, "em.spaui-checkbox-text")
                    text = em[0].text.strip() if em else ""
                if label_text in text and lb.is_displayed():
                    label = lb
                    break
            except WebDriverException:
                continue
        if label is not None:
            break
        time.sleep(0.3)
    if label is None:
        raise NoSuchElementException(f"找不到复选框：{label_text}")

    current = False
    try:
        box = label.find_element(By.CSS_SELECTOR, "input.check")
        current = box.is_selected()
    except NoSuchElementException:
        current = "checked" in (label.get_attribute("class") or "")
    if current != checked:
        js_click(driver, label)
        time.sleep(0.35)


def site_set_buttons(driver: webdriver.Chrome) -> list[WebElement]:
    return driver.find_elements(
        By.CSS_SELECTOR,
        '#order_subcontainer_adgroup_site_set button[data-hottag="Click.Function.Phoenix.SiteSet.Option"]',
    )


def site_title(btn: WebElement) -> str:
    try:
        h3 = btn.find_element(By.CSS_SELECTOR, "h3.title")
        return (h3.get_attribute("title") or h3.text or "").strip()
    except NoSuchElementException:
        return (btn.text or "").strip()


def site_is_active(btn: WebElement) -> bool:
    cls = (btn.get_attribute("class") or "").split()
    return "active" in cls


def select_only_qq_browser(driver: webdriver.Chrome) -> None:
    """投放版位只保留「QQ浏览器等」。"""
    find_first(driver, "#order_subcontainer_adgroup_site_set", timeout=40)
    time.sleep(0.5)

    for round_i in range(6):
        buttons = site_set_buttons(driver)
        if not buttons:
            raise NoSuchElementException("找不到投放版位按钮")

        changed = False
        for btn in buttons:
            title = site_title(btn)
            active = site_is_active(btn)
            want = title == "QQ浏览器等" or title.startswith("QQ浏览器")
            if want and not active:
                log(f"勾选版位：{title}")
                js_click(driver, btn)
                changed = True
                time.sleep(0.45)
            elif (not want) and active:
                log(f"取消版位：{title}")
                js_click(driver, btn)
                changed = True
                time.sleep(0.45)

        # 复核
        buttons = site_set_buttons(driver)
        qq_on = False
        others_on = False
        for btn in buttons:
            title = site_title(btn)
            active = site_is_active(btn)
            if title == "QQ浏览器等" or title.startswith("QQ浏览器"):
                qq_on = active
            elif active:
                others_on = True
        if qq_on and not others_on:
            log("版位已仅保留：QQ浏览器等")
            return
        if not changed:
            time.sleep(0.4)
        log(f"版位校正第 {round_i + 1} 轮：QQ={qq_on}, 其它仍选中={others_on}")

    screenshot(driver, "02_siteset_failed")
    raise RuntimeError("无法把投放版位调整为仅「QQ浏览器等」")


def human_click(driver: webdriver.Chrome, el: WebElement, pause: float = 0.15) -> None:
    """模拟真人：滚到可见 → 移入 → 停顿 → 点击；失败再 JS 点击。"""
    try:
        driver.execute_script(
            "arguments[0].scrollIntoView({block:'center', inline:'nearest'});",
            el,
        )
    except WebDriverException:
        pass
    time.sleep(0.25)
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


def expand_more_options(driver: webdriver.Chrome) -> None:
    """点「更多选项」展开 QQ浏览器等流量场景（拟人点击 Collapse 按钮）。"""
    # 已展开且能看到场景切换按钮即可继续（真正勾选 PC 在后续步骤）
    if _scene_panel_visible(driver):
        return

    # 已展开（收起可见）则不必再点开
    closed_btns = driver.find_elements(
        By.CSS_SELECTOR,
        'button[data-hottag="adSceneContent.Collapse"][data-hottag-content="toClose"]',
    )
    if closed_btns:
        log("更多选项已展开（收起按钮可见）")
        if _scene_panel_visible(driver):
            return
        # 已展开但场景区未渲染完，稍等
        end = time.time() + 8
        while time.time() < end:
            if _scene_panel_visible(driver):
                return
            time.sleep(0.3)
        if _scene_panel_visible(driver):
            return
        # 继续往下尝试点一次 toOpen（极少情况）

    driver.execute_script(
        """
        const btn = document.querySelector('button[data-hottag="adSceneContent.Collapse"]');
        const scene = document.querySelector('#order_subcontainer_adgroup_adscene');
        const metas = document.querySelector('.collapse-toolbar.metas-toolbar');
        const target = btn || metas || scene;
        if (target) target.scrollIntoView({block:'center'});
        else window.scrollBy(0, 800);
        """
    )
    time.sleep(0.5)

    btn = None
    end = time.time() + 15
    while time.time() < end and btn is None:
        for css in (
            'button[data-hottag="adSceneContent.Collapse"][data-hottag-content="toOpen"]',
            'button.icon-button.base-collapse.collapsed[data-hottag="adSceneContent.Collapse"]',
            'button[data-hottag="adSceneContent.Collapse"]',
        ):
            for el in driver.find_elements(By.CSS_SELECTOR, css):
                try:
                    content = (el.get_attribute("data-hottag-content") or "").strip()
                    if content == "toClose":
                        continue
                    if content == "toOpen" or "更多选项" in (el.text or ""):
                        btn = el
                        break
                except WebDriverException:
                    continue
            if btn is not None:
                break
        if btn is not None:
            break
        if _scene_panel_visible(driver):
            return
        driver.execute_script("window.scrollBy(0, 400);")
        time.sleep(0.35)

    if btn is None:
        if _scene_panel_visible(driver):
            return
        screenshot(driver, "02_no_more_options")
        raise NoSuchElementException(
            "找不到「更多选项」按钮 data-hottag=adSceneContent.Collapse"
        )

    human_click(driver, btn)
    log("已点击：更多选项")
    time.sleep(0.5)

    end = time.time() + 15
    while time.time() < end:
        if _scene_panel_visible(driver):
            return
        time.sleep(0.3)
    screenshot(driver, "02_more_options_no_scene")
    raise TimeoutException("点击更多选项后仍未出现「QQ浏览器等流量场景」")


def _scene_panel_visible(driver: webdriver.Chrome) -> bool:
    """流量场景「不限/自定义」按钮可见（不代表已选自定义）。"""
    for css in (
        'button[data-hottag="Click.Function.Phoenix.TargetItem.qbsearch_scene.customize"]',
        '#target_item_qbsearch_scene button[data-value="target_custom_option"]',
        '#target_item_qbsearch_scene',
    ):
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if el.is_displayed():
                    return True
            except WebDriverException:
                continue
    return bool(
        driver.execute_script(
            """
            const root = document.querySelector('#target_item_qbsearch_scene');
            return !!(root && root.offsetParent !== null);
            """
        )
    )


def _pc_checkbox_ready(driver: webdriver.Chrome) -> bool:
    """自定义面板已展开且 PC 勾选框可见。"""
    return bool(
        driver.execute_script(
            """
            const pc = document.querySelector(
              '#target_item_qbsearch_scene input.check[value="2100174"], input.check[value="2100174"]'
            );
            return !!(pc && pc.offsetParent !== null);
            """
        )
    )


def _custom_tab_active(driver: webdriver.Chrome) -> bool:
    return bool(
        driver.execute_script(
            """
            const btn = document.querySelector(
              'button[data-hottag="Click.Function.Phoenix.TargetItem.qbsearch_scene.customize"], #target_item_qbsearch_scene button[data-value="target_custom_option"]'
            );
            if (!btn || btn.offsetParent === null) return false;
            return /\\bactive\\b/.test(btn.className || '');
            """
        )
    )


def activate_custom_scene(driver: webdriver.Chrome) -> None:
    """确保点开「自定义」，直到 PC/移动复选框出现。"""
    end = time.time() + 25
    attempt = 0
    while time.time() < end:
        attempt += 1
        if _pc_checkbox_ready(driver) and _custom_tab_active(driver):
            log("自定义流量场景已展开（PC 勾选框可见）")
            return

        custom = None
        for css in (
            'button[data-hottag="Click.Function.Phoenix.TargetItem.qbsearch_scene.customize"]',
            '#target_item_qbsearch_scene button[data-value="target_custom_option"]',
        ):
            for btn in driver.find_elements(By.CSS_SELECTOR, css):
                try:
                    if btn.is_displayed():
                        custom = btn
                        break
                except WebDriverException:
                    continue
            if custom is not None:
                break
        if custom is None:
            for btn in driver.find_elements(By.XPATH, '//button[contains(.,"自定义")]'):
                try:
                    if btn.is_displayed() and "不限" not in (btn.text or ""):
                        custom = btn
                        break
                except WebDriverException:
                    continue

        if custom is None:
            time.sleep(0.4)
            continue

        cls = custom.get_attribute("class") or ""
        # 未激活，或已激活但复选框还没出来 → 再点
        if "active" not in cls or not _pc_checkbox_ready(driver):
            human_click(driver, custom)
            log(f"已点击：自定义（第 {attempt} 次）")
            # 等面板渲染
            wait_end = time.time() + 5
            while time.time() < wait_end:
                if _pc_checkbox_ready(driver) and _custom_tab_active(driver):
                    log("自定义流量场景已展开（PC 勾选框可见）")
                    return
                time.sleep(0.25)
        else:
            time.sleep(0.3)

    screenshot(driver, "02_custom_no_checkbox")
    raise TimeoutException("点击「自定义」后未出现 PC QQ浏览器等 复选框")


def set_scene_checkbox(driver: webdriver.Chrome, value: str, checked: bool, name: str) -> None:
    """按 value 勾选/取消流量场景（2100174=PC，2100173=移动）。"""
    end = time.time() + 12
    box = None
    while time.time() < end:
        els = driver.find_elements(By.CSS_SELECTOR, f'input.check[value="{value}"]')
        for el in els:
            try:
                if el.is_displayed() or el.get_attribute("type") == "checkbox":
                    box = el
                    break
            except WebDriverException:
                continue
        if box is not None:
            break
        time.sleep(0.3)
    if box is None:
        raise NoSuchElementException(f"找不到复选框：{name} (value={value})")

    try:
        label = box.find_element(By.XPATH, "./ancestor::label[1]")
    except NoSuchElementException:
        label = box

    selected = False
    try:
        selected = box.is_selected()
    except WebDriverException:
        selected = "checked" in ((label.get_attribute("class") or ""))

    if selected != checked:
        human_click(driver, label)
        time.sleep(0.35)
        # 再确认
        try:
            selected2 = box.is_selected()
        except WebDriverException:
            selected2 = selected
        if selected2 != checked:
            js_click(driver, label)
            time.sleep(0.3)
    log(f"流量场景勾选：{name}={'开' if checked else '关'}")


def choose_pc_qq_scene(driver: webdriver.Chrome) -> None:
    """更多选项 → QQ浏览器等流量场景 → 自定义 → 仅 PC QQ浏览器等。"""
    wait_page_idle(driver, timeout=20)
    expand_more_options(driver)

    scene = driver.find_elements(By.CSS_SELECTOR, "#target_item_qbsearch_scene")
    if scene:
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", scene[0])
        time.sleep(0.3)

    activate_custom_scene(driver)

    # PC = 2100174，移动 = 2100173
    set_scene_checkbox(driver, "2100174", True, "PC QQ浏览器等")
    try:
        set_scene_checkbox(driver, "2100173", False, "移动QQ浏览器等")
    except NoSuchElementException:
        pass
    log("流量场景已选：仅 PC QQ浏览器等")


def keywords_page_ready(driver: webdriver.Chrome) -> bool:
    for css in (
        'a[data-name="manual"]',
        "#manual-keyword-textarea",
        'textarea[placeholder*="关键词"]',
    ):
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if el.is_displayed():
                    return True
            except WebDriverException:
                continue
    # 左侧菜单「新建关键词」已高亮也算到了关键词步
    return bool(
        driver.execute_script(
            """
            const nodes = Array.from(document.querySelectorAll('a,span,div'));
            return nodes.some(n => {
              const t = (n.textContent || '').trim();
              return t === '新建关键词' && n.offsetParent !== null;
            });
            """
        )
    )


def still_on_adgroup(driver: webdriver.Chrome) -> bool:
    """还在广告步骤（版位/出价），未进关键词。"""
    if keywords_page_ready(driver):
        return False
    markers = (
        'input[placeholder="营销单元名称仅用于管理广告，不会对外展示"]',
        'input[data-input="cost_price"]',
        "#order_subcontainer_adgroup_site_set",
    )
    for css in markers:
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if el.is_displayed():
                    return True
            except WebDriverException:
                continue
    return False


def fill_adgroup_unit_name(driver: webdriver.Chrome, plan_name: str) -> None:
    """填广告名称/营销单元名称，并校验写入成功。"""
    unit = None
    for css in (
        'input[placeholder="营销单元名称仅用于管理广告，不会对外展示"]',
        'input[placeholder*="营销单元名称"]',
        'input[placeholder*="广告名称"]',
    ):
        els = driver.find_elements(By.CSS_SELECTOR, css)
        for el in els:
            try:
                if el.is_displayed():
                    unit = el
                    break
            except WebDriverException:
                continue
        if unit is not None:
            break
    if unit is None:
        unit = find_first(
            driver,
            'input[placeholder="营销单元名称仅用于管理广告，不会对外展示"]',
            timeout=15,
        )

    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", unit)
    time.sleep(0.3)
    for _ in range(3):
        fill_react_value(driver, unit, plan_name)
        time.sleep(0.25)
        cur = unit.get_attribute("value") or ""
        if plan_name in cur:
            log(f"已填写广告名称：{plan_name}")
            return
        human_click(driver, unit)
        time.sleep(0.2)
    raise RuntimeError(f"广告名称未能写入，当前值：{unit.get_attribute('value')}")


def step_adgroup(driver: webdriver.Chrome, plan_name: str, bid: str) -> None:
    log("步骤2：版位 QQ浏览器等 / PC / CPC")
    wait_page_idle(driver, timeout=40)
    find_first(
        driver,
        "#order_subcontainer_adgroup_site_set",
        'h3.title[title="QQ浏览器等"]',
        timeout=50,
    )
    time.sleep(0.8)

    select_only_qq_browser(driver)
    wait_page_idle(driver, timeout=20)
    time.sleep(0.8)
    choose_pc_qq_scene(driver)

    cpc = find_first(
        driver,
        'button[data-hottag="Click.Function.Phoenix.CostGroup.CostType.1"]',
        'button[data-hottag-content="CPC"]',
        'button[data-value="1"]',
    )
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", cpc)
    driver.execute_script(
        """
        const btn = arguments[0];
        btn.focus();
        btn.click();
        """,
        cpc,
    )
    time.sleep(0.4)

    price = find_first(driver, 'input[data-input="cost_price"]', 'input[placeholder="输入价格"]')
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", price)
    fill_react_value(driver, price, str(bid))
    log(f"已填写出价：{bid}")

    fill_adgroup_unit_name(driver, plan_name)
    screenshot(driver, "02_adgroup")

    # 必须真正进入关键词页；卡在广告步就重填名称再点下一步
    for attempt in range(4):
        click_next(driver)
        end = time.time() + 25
        while time.time() < end:
            if page_is_loading(driver):
                time.sleep(0.4)
                continue
            if keywords_page_ready(driver):
                log("已进入关键词步骤")
                return
            time.sleep(0.4)

        if still_on_adgroup(driver):
            log(f"广告下一步未跳转，重试 {attempt + 1}/4")
            screenshot(driver, f"02_next_retry_{attempt + 1}")
            try:
                fill_adgroup_unit_name(driver, plan_name)
            except Exception as exc:
                log(f"重填广告名称失败：{exc}")
            continue
        # 可能已离开广告页但关键词控件还在加载
        time.sleep(1.0)
        if keywords_page_ready(driver):
            log("已进入关键词步骤")
            return

    screenshot(driver, "02_next_failed")
    raise TimeoutException("广告步骤点下一步后未进入关键词页")


def keyword_table_count(driver: webdriver.Chrome) -> int:
    """右侧已添加关键词数量（优先读页头统计，其次数表格行）。"""
    try:
        return int(
            driver.execute_script(
                """
                const body = ((document.body && document.body.innerText) || '');
                const patterns = [
                  /已选关键词\\s*[:：]?\\s*(\\d+)/,
                  /已添加关键词\\s*[:：]?\\s*(\\d+)/,
                  /已选\\s*[:：]?\\s*(\\d+)/,
                  /共\\s*(\\d+)\\s*个关键词/,
                  /关键词\\s*[（(]\\s*(\\d+)\\s*[)）]/,
                  /关键词[^\\d\\n]{0,12}(\\d+)\\s*个/,
                ];
                for (const p of patterns) {
                  const m = body.match(p);
                  if (m) {
                    const n = parseInt(m[1], 10);
                    if (Number.isFinite(n) && n >= 0) return n;
                  }
                }
                const rows = Array.from(document.querySelectorAll(
                  'table tbody tr, .spaui-table tbody tr, [class*="keyword"] table tbody tr'
                ));
                let n = 0;
                for (const tr of rows) {
                  const t = ((tr.innerText || '') + '').replace(/\\s+/g, ' ').trim();
                  if (!t || t.includes('请在左侧选择')) continue;
                  const tds = tr.querySelectorAll('td');
                  if (tds.length >= 2) n += 1;
                }
                return n;
                """
            )
            or 0
        )
    except (WebDriverException, TypeError, ValueError):
        return 0


def _keyword_norm(word: str) -> str:
    return re.sub(r"\s+", "", str(word or "")).strip().casefold()[:20]


def list_keyword_table_words(driver: webdriver.Chrome) -> list[str]:
    """读取右侧已选关键词表中的词面（当前 DOM 可见行）。"""
    try:
        words = driver.execute_script(
            """
            const rows = Array.from(document.querySelectorAll(
              'table tbody tr, .spaui-table tbody tr, [class*="keyword"] table tbody tr'
            ));
            const out = [];
            for (const tr of rows) {
              const tds = Array.from(tr.querySelectorAll('td'));
              if (tds.length < 2) continue;
              let word = '';
              for (const td of tds) {
                let t = ((td.innerText || '') + '').replace(/\\s+/g, ' ').trim();
                if (!t) continue;
                if (/请在左侧|操作|出价|匹配|状态/.test(t)) continue;
                if (/^(精确|短语|广泛)$/.test(t)) continue;
                if (/^[\\d.]+$/.test(t)) continue;
                // 取首行作为词面
                word = t.split(/\\n|\\s{2,}/)[0].trim();
                if (word) break;
              }
              if (word) out.push(word);
            }
            return out;
            """
        )
        return [str(w).strip() for w in (words or []) if str(w).strip()]
    except WebDriverException:
        return []


def keyword_duplicate_banner_visible(driver: webdriver.Chrome) -> bool:
    """右侧是否仍提示「关键词存在重复」。"""
    try:
        return bool(
            driver.execute_script(
                """
                const t = (document.body && document.body.innerText) || '';
                return t.includes('关键词存在重复');
                """
            )
        )
    except WebDriverException:
        return False


def click_keyword_duplicate_view(driver: webdriver.Chrome) -> bool:
    """点红条旁「查看」，让表只显示/高亮重复行。"""
    try:
        return bool(
            driver.execute_script(
                """
                const nodes = Array.from(document.querySelectorAll('a,button,span'));
                for (const el of nodes) {
                  const t = ((el.innerText || '') + '').trim();
                  if (t !== '查看') continue;
                  // 邻近文案含「重复」
                  let p = el;
                  for (let i = 0; i < 6 && p; i++) {
                    const pt = ((p.innerText || '') + '');
                    if (pt.includes('关键词存在重复') || pt.includes('存在重复')) {
                      try { el.click(); return true; } catch (e) {}
                    }
                    p = p.parentElement;
                  }
                }
                // 宽松兜底
                for (const el of nodes) {
                  if (((el.innerText || '') + '').trim() === '查看') {
                    try { el.click(); return true; } catch (e) {}
                  }
                }
                return false;
                """
            )
        )
    except WebDriverException:
        return False


def _scroll_keyword_table(driver: webdriver.Chrome, down: bool = True) -> bool:
    """滚动右侧关键词表（虚拟列表时需滚动才能扫全）。"""
    try:
        return bool(
            driver.execute_script(
                """
                const down = arguments[0];
                const cands = Array.from(document.querySelectorAll(
                  '.spaui-table-body, [class*="table-body"], [class*="keyword"] [style*="overflow"],'
                  + ' div[style*="overflow: auto"], div[style*="overflow:auto"],'
                  + ' div[style*="overflow-y"]'
                ));
                for (const el of cands) {
                  if (!el || el.scrollHeight <= el.clientHeight + 8) continue;
                  const before = el.scrollTop;
                  el.scrollTop = down
                    ? Math.min(el.scrollHeight, el.scrollTop + Math.max(120, el.clientHeight * 0.85))
                    : 0;
                  if (el.scrollTop !== before || !down) return true;
                }
                return false;
                """,
                down,
            )
        )
    except WebDriverException:
        return False


def remove_duplicate_keywords_in_table(driver: webdriver.Chrome) -> int:
    """删除表内重复词面 /「重复」标记行；会滚动虚拟列表尽量扫全。"""
    removed_total = 0
    # 先点「查看」缩小到重复集
    if keyword_duplicate_banner_visible(driver):
        if click_keyword_duplicate_view(driver):
            log("已点击「查看」定位重复关键词")
            time.sleep(0.6)

    idle_rounds = 0
    for _ in range(200):
        try:
            removed = int(
                driver.execute_script(
                    """
                    const rows = Array.from(document.querySelectorAll(
                      'table tbody tr, .spaui-table tbody tr, [class*="keyword"] table tbody tr'
                    ));
                    const seen = new Set();
                    const norm = (s) => (s || '').replace(/\\s+/g, '').toLowerCase();

                    function rowWord(tr) {
                      const tds = Array.from(tr.querySelectorAll('td'));
                      if (tds.length < 2) return '';
                      for (const td of tds) {
                        let t = ((td.innerText || '') + '').replace(/\\s+/g, ' ').trim();
                        if (!t) continue;
                        if (/请在左侧|操作|出价|匹配|状态|删除|编辑/.test(t) && t.length <= 6) continue;
                        if (/^(精确|短语|广泛)$/.test(t)) continue;
                        if (/^[\\d.]+$/.test(t)) continue;
                        if (/^\\d+$/.test(t) && t.length <= 4) continue; // 序号
                        const first = t.split(/\\n/)[0].trim();
                        if (first && first.length <= 40 && !/重复|无效|审核/.test(first)) {
                          return first;
                        }
                      }
                      return '';
                    }

                    function clickDelete(tr) {
                      for (const el of tr.querySelectorAll('a,button,span,i,div')) {
                        const txt = ((el.innerText || el.textContent || '') + '').trim();
                        const title = el.getAttribute('title') || '';
                        const cls = (el.className || '').toString();
                        if (txt === '删除' || title.includes('删除')
                            || /delete|remove|icon-trash|icon-delete/i.test(cls)) {
                          try { el.click(); return true; } catch (e) {}
                        }
                      }
                      const tds = Array.from(tr.querySelectorAll('td'));
                      const last = tds[tds.length - 1];
                      if (last) {
                        const btn = last.querySelector('a,button,span,i');
                        if (btn) { try { btn.click(); return true; } catch (e) {} }
                      }
                      return false;
                    }

                    // 1) 行内带「重复」
                    for (const tr of rows) {
                      const t = ((tr.innerText || '') + '').replace(/\\s+/g, ' ');
                      if (/重复/.test(t) && !/请确保关键词出价/.test(t)
                          && !/关键词存在重复/.test(t)) {
                        if (clickDelete(tr)) return 1;
                      }
                    }
                    // 2) 高亮/选中行（查看后常见）
                    for (const tr of rows) {
                      const cls = (tr.className || '').toString();
                      const style = (tr.getAttribute('style') || '');
                      if (/active|selected|error|warning|danger|duplicate|highlight/i.test(cls)
                          || /rgb\\(255|background.*ff/i.test(style)) {
                        if (clickDelete(tr)) return 1;
                      }
                    }
                    // 3) 词面重复
                    for (const tr of rows) {
                      const word = rowWord(tr);
                      if (!word) continue;
                      const key = norm(word);
                      if (!seen.has(key)) { seen.add(key); continue; }
                      if (clickDelete(tr)) return 1;
                    }
                    return 0;
                    """
                )
                or 0
            )
        except (WebDriverException, TypeError, ValueError):
            removed = 0
        if removed > 0:
            removed_total += removed
            idle_rounds = 0
            time.sleep(0.2)
            continue
        # 当前视口无重复：滚一下再扫；滚不动则结束
        if _scroll_keyword_table(driver, down=True):
            idle_rounds += 1
            time.sleep(0.25)
            if idle_rounds >= 8:
                break
            continue
        break
    # 滚回顶部，避免后续操作看不到表头
    _scroll_keyword_table(driver, down=False)
    return removed_total


def clear_keyword_table(driver: webdriver.Chrome) -> bool:
    """尽量清空右侧已选关键词（清空 / 全选删除 / 逐行删除）。"""
    try:
        driver.execute_script(
            """
            const nodes = Array.from(document.querySelectorAll('a,button,span,div'));
            for (const el of nodes) {
              const t = ((el.innerText || '') + '').trim();
              if (t === '清空' || t === '一键清空' || t === '清空关键词') {
                try { el.click(); return true; } catch (e) {}
              }
            }
            return false;
            """
        )
        time.sleep(0.5)
        if keyword_table_count(driver) <= 0:
            return True

        # 全选 + 批量删除
        driver.execute_script(
            """
            const boxes = Array.from(document.querySelectorAll(
              'table thead input[type=checkbox], .spaui-table thead input[type=checkbox],'
              + ' th input[type=checkbox], [class*="table"] thead input[type=checkbox]'
            ));
            for (const b of boxes) {
              try { if (!b.checked) b.click(); } catch (e) {}
            }
            """
        )
        time.sleep(0.3)
        driver.execute_script(
            """
            const nodes = Array.from(document.querySelectorAll('a,button,span'));
            for (const el of nodes) {
              const t = ((el.innerText || '') + '').trim();
              if (t === '删除' || t === '批量删除') {
                try { el.click(); return true; } catch (e) {}
              }
            }
            return false;
            """
        )
        time.sleep(0.6)
        if keyword_table_count(driver) <= 0:
            return True
    except WebDriverException:
        pass

    # 逐行删（含滚动），最多清 600 行
    for _ in range(600):
        if keyword_table_count(driver) <= 0:
            return True
        try:
            deleted = bool(
                driver.execute_script(
                    """
                    const rows = Array.from(document.querySelectorAll(
                      'table tbody tr, .spaui-table tbody tr'
                    ));
                    for (const tr of rows) {
                      for (const el of tr.querySelectorAll('a,button,span')) {
                        const t = ((el.innerText || '') + '').trim();
                        if (t === '删除') {
                          try { el.click(); return true; } catch (e) {}
                        }
                      }
                    }
                    return false;
                    """
                )
            )
        except WebDriverException:
            deleted = False
        if deleted:
            time.sleep(0.12)
            continue
        if not _scroll_keyword_table(driver, down=True):
            break
        time.sleep(0.2)
    return keyword_table_count(driver) <= 0


def step_keywords(driver: webdriver.Chrome, keywords: list[str]) -> None:
    # 平台限制：单个关键词 ≤20 字；先查重去重
    raw_n = len(keywords or [])
    keywords, dup_n = dedupe_keywords(keywords or [])
    if dup_n:
        log(f"关键词重复查询：删除多余 {dup_n} 个，保留 {len(keywords)} 个")
    log(f"步骤3：手动填词，共 {len(keywords)} 个" + (f"（原 {raw_n}）" if raw_n != len(keywords) else ""))
    if not keywords:
        raise RuntimeError("关键词为空（截短/去重后无有效词）")
    try:
        driver.switch_to.default_content()
    except WebDriverException:
        pass

    if still_on_adgroup(driver):
        log("仍在广告页，尝试进入关键词…")
        try:
            click_next(driver)
        except Exception:
            pass
        time.sleep(1.0)

    for xp in (
        '//*[normalize-space(text())="新建关键词"]',
        '//*[normalize-space(text())="手写词包"]',
        '//*[normalize-space(text())="手动填词"]',
        '//*[normalize-space(text())="关键词"]',
        '//a[contains(.,"关键词")]',
    ):
        for el in driver.find_elements(By.XPATH, xp):
            try:
                if el.is_displayed():
                    human_click(driver, el)
                    time.sleep(0.45)
                    break
            except WebDriverException:
                continue

    find_first(
        driver,
        'a[data-name="manual"]',
        "#manual-keyword-textarea",
        'textarea[placeholder*="关键词"]',
        'textarea[placeholder*="每行填写"]',
        'a[data-hottag*="manual"]',
        timeout=50,
    )
    time.sleep(0.4)

    # 切到手写/手动
    for sel in (
        'a[data-name="manual"]',
        '//a[contains(.,"手写词包")]',
        '//*[contains(text(),"手动填词")]',
        '//*[contains(text(),"手写词包")]',
    ):
        els = (
            driver.find_elements(By.CSS_SELECTOR, sel)
            if sel.startswith("a[")
            else driver.find_elements(By.XPATH, sel)
        )
        for el in els:
            try:
                if el.is_displayed():
                    human_click(driver, el)
                    time.sleep(0.4)
                    break
            except WebDriverException:
                continue

    textarea = None
    end = time.time() + 25
    while time.time() < end:
        textarea = find_keyword_textarea(driver)
        if textarea is not None:
            break
        manuals = driver.find_elements(By.CSS_SELECTOR, 'a[data-name="manual"]')
        if manuals:
            human_click(driver, manuals[0])
        time.sleep(0.4)
    if textarea is None:
        screenshot(driver, "03_no_keyword_textarea")
        raise TimeoutException("手动填词文本框未显示")

    # 表内已有词先剔除，避免重复添加
    existing = {_keyword_norm(w) for w in list_keyword_table_words(driver)}
    if existing:
        before = len(keywords)
        keywords = [k for k in keywords if _keyword_norm(k) not in existing]
        skipped = before - len(keywords)
        if skipped:
            log(f"已跳过表内重复关键词 {skipped} 个，待添加 {len(keywords)} 个")

    batch_size = 80
    before_total = keyword_table_count(driver)
    pending = list(keywords)
    start_idx = 0
    while pending:
        batch = pending[:batch_size]
        pending = pending[batch_size:]
        # 每批再对表内已有去重
        existing = {_keyword_norm(w) for w in list_keyword_table_words(driver)}
        batch = [k for k in batch if _keyword_norm(k) not in existing]
        if not batch:
            log(f"批次 {start_idx + 1} 起均为重复词，跳过")
            start_idx += batch_size
            continue

        text = "\n".join(batch)
        added_ok = False
        for attempt in range(3):
            textarea = find_keyword_textarea(driver) or textarea
            fill_keyword_textarea(driver, textarea, text)
            add_btn = find_add_keyword_btn(driver)
            if add_btn is None:
                raise NoSuchElementException("找不到「添加关键词」按钮")
            # 只点一次：连点会把同一批再加一遍，触发「关键词存在重复」且卡住下一步
            try:
                if not safe_click(driver, add_btn):
                    js_click(driver, add_btn)
            except WebDriverException:
                js_click(driver, add_btn)
            # 立刻清空输入框，避免残留导致再次提交同一批
            time.sleep(0.35)
            try:
                fill_react_value(driver, textarea, "")
            except WebDriverException:
                pass
            # 等右侧出现新行 / 或本批已被平台按重复吞掉
            end_wait = time.time() + 12
            while time.time() < end_wait:
                now_cnt = keyword_table_count(driver)
                if now_cnt > before_total:
                    log(
                        f"已添加关键词 {start_idx + 1}-{start_idx + len(batch)}"
                        f"（表内共 {now_cnt}）"
                    )
                    before_total = now_cnt
                    added_ok = True
                    break
                time.sleep(0.35)
            if added_ok:
                break
            # 若表内已覆盖本批词面，视为重复已处理
            existing = {_keyword_norm(w) for w in list_keyword_table_words(driver)}
            covered = sum(1 for k in batch if _keyword_norm(k) in existing)
            if covered >= max(1, len(batch) // 2) or covered == len(batch):
                log(
                    f"本批多为重复/已存在（命中 {covered}/{len(batch)}），"
                    f"清理后继续（表内 {keyword_table_count(driver)}）"
                )
                added_ok = True
                before_total = max(before_total, keyword_table_count(driver))
                break
            log(f"关键词未进表，重试添加 {attempt + 1}/3")
            screenshot(driver, f"03_add_retry_{attempt + 1}")
        if not added_ok:
            # 仍有有效词在表里则不整批失败，跳过本批继续
            if keyword_table_count(driver) > 0:
                log(
                    f"警告：批次 {start_idx + 1}-{start_idx + len(batch)} 未明显增加，"
                    f"可能全是重复/无效词，已跳过（表内 {keyword_table_count(driver)}）"
                )
            else:
                screenshot(driver, "03_add_failed")
                raise TimeoutException(
                    f"添加关键词失败：批次 {start_idx + 1}-{start_idx + len(batch)}，"
                    f"表内仍 {keyword_table_count(driver)} 行"
                )
        start_idx += len(batch)
        # 下一批前再确保清空
        textarea = find_keyword_textarea(driver) or textarea
        try:
            fill_react_value(driver, textarea, "")
        except WebDriverException:
            pass
        # 若本批触发了重复红条，立刻清一遍，避免红条一直挡住下一步
        if keyword_duplicate_banner_visible(driver):
            purged = remove_duplicate_keywords_in_table(driver)
            log(f"添加后出现重复提示，已清理 {purged} 行")
            before_total = keyword_table_count(driver)

    # 表内重复查询并删除多余
    removed = remove_duplicate_keywords_in_table(driver)
    if removed:
        log(f"关键词表重复清理：删除多余 {removed} 行")

    final_cnt = keyword_table_count(driver)
    if final_cnt <= 0:
        screenshot(driver, "03_empty_table")
        raise TimeoutException("关键词表仍为空，无法进入创意")
    log(f"关键词表确认：{final_cnt} 行")
    screenshot(driver, "03_keywords")

    # 大批量关键词后平台校验较慢，先等一会儿再点下一步
    if final_cnt >= 200:
        log("关键词较多，等待平台校验…")
        time.sleep(2.5)
        wait_page_idle(driver, timeout=40)

    def _goto_creative_via_menu() -> bool:
        dismiss_blocking_modals(driver)
        for xp in (
            '//*[normalize-space(text())="创意内容"]',
            '//*[normalize-space(text())="广告创意"]',
            '//aside//*[contains(normalize-space(.),"创意")]',
            '//a[contains(.,"创意")]',
            '//*[contains(@class,"step") and contains(.,"创意")]',
        ):
            for el in driver.find_elements(By.XPATH, xp):
                try:
                    if not el.is_displayed():
                        continue
                    human_click(driver, el)
                    time.sleep(1.2)
                    wait_page_idle(driver, timeout=30)
                    if creative_page_ready(driver):
                        return True
                except WebDriverException:
                    continue
        return False

    def _page_block_hint() -> str:
        try:
            return (
                driver.execute_script(
                    """
                    const t = (document.body && document.body.innerText) || '';
                    const keys = ['请','不能','失败','错误','上限','超出','重复','无效','必填'];
                    const lines = t.split(/\\n+/).map(s => s.trim()).filter(Boolean);
                    const hits = [];
                    for (const line of lines) {
                      if (line.length < 4 || line.length > 80) continue;
                      if (keys.some(k => line.includes(k)) && (
                        line.includes('关键词') || line.includes('下一步') ||
                        line.includes('创意') || line.includes('上限') || line.includes('重复')
                      )) hits.push(line);
                      if (hits.length >= 3) break;
                    }
                    return hits.join(' | ');
                    """
                )
                or ""
            )
        except WebDriverException:
            return ""

    def _readd_unique_keywords(limit: int = 450) -> None:
        """清空后重新添加去重词（只点一次添加，避免再次造重复）。"""
        words, _ = dedupe_keywords(keywords)
        # 再按 norm 去一次
        seen = set()
        uniq = []
        for w in words:
            k = _keyword_norm(w)
            if not k or k in seen:
                continue
            seen.add(k)
            uniq.append(w)
        words = uniq[:limit]
        log(f"兜底：清空关键词表后重加 {len(words)} 个去重词")
        cleared = clear_keyword_table(driver)
        log(f"清空结果：{'成功' if cleared else '未完全清空'}，当前 {keyword_table_count(driver)} 行")
        time.sleep(0.5)
        textarea = find_keyword_textarea(driver)
        if textarea is None:
            return
        before = keyword_table_count(driver)
        for i in range(0, len(words), 80):
            batch = words[i : i + 80]
            # 跳过表内已有
            existing = {_keyword_norm(w) for w in list_keyword_table_words(driver)}
            batch = [k for k in batch if _keyword_norm(k) not in existing]
            if not batch:
                continue
            textarea = find_keyword_textarea(driver) or textarea
            fill_keyword_textarea(driver, textarea, "\n".join(batch))
            add_btn = find_add_keyword_btn(driver)
            if add_btn is not None:
                try:
                    if not safe_click(driver, add_btn):
                        js_click(driver, add_btn)
                except WebDriverException:
                    js_click(driver, add_btn)
            time.sleep(0.6)
            try:
                fill_react_value(driver, textarea, "")
            except WebDriverException:
                pass
            if keyword_duplicate_banner_visible(driver):
                n = remove_duplicate_keywords_in_table(driver)
                if n:
                    log(f"重加过程清重复 {n} 行")
        log(f"重加后表内 {keyword_table_count(driver)} 行（原 {before}）")
        removed = remove_duplicate_keywords_in_table(driver)
        if removed:
            log(f"重加后再清重复 {removed} 行")

    def _resolve_duplicate_block(attempt: int) -> None:
        """处理「关键词存在重复」挡住下一步。"""
        if not keyword_duplicate_banner_visible(driver) and "重复" not in _page_block_hint():
            return
        purged = remove_duplicate_keywords_in_table(driver)
        log(f"检测到重复提示，已清理表内重复 {purged} 行；仍提示={keyword_duplicate_banner_visible(driver)}")
        # 清不动或红条还在：第 0 次就清空重加；之后再失败再清一次
        if keyword_duplicate_banner_visible(driver) or purged <= 0:
            if attempt <= 1 or attempt == 4:
                _readd_unique_keywords(450)
            time.sleep(0.5)

    # 必须真正进入创意页
    for attempt in range(8):
        dismiss_blocking_modals(driver)
        _resolve_duplicate_block(attempt)

        if attempt > 0 and attempt % 2 == 0:
            if _goto_creative_via_menu():
                log("已通过左侧菜单进入广告创意")
                return
        try:
            click_next(driver)
        except Exception as exc:
            log(f"点下一步异常：{exc}")
        wait_sec = 35 if final_cnt >= 200 else 25
        end = time.time() + wait_sec
        while time.time() < end:
            if page_is_loading(driver):
                time.sleep(0.5)
                continue
            if creative_page_ready(driver):
                log("已进入广告创意步骤")
                return
            time.sleep(0.4)
        if creative_page_ready(driver):
            log("已进入广告创意步骤")
            return
        hint = _page_block_hint()
        log(
            f"关键词下一步未跳转，重试 {attempt + 1}/8"
            f"（表内 {keyword_table_count(driver)} 行）"
            + (f"；提示：{hint}" if hint else "")
        )
        screenshot(driver, f"03_next_retry_{attempt + 1}")
        if "重复" in hint or keyword_duplicate_banner_visible(driver):
            _resolve_duplicate_block(attempt + 1)
        if _goto_creative_via_menu():
            log("已通过左侧菜单进入广告创意")
            return
        if keyword_table_count(driver) <= 0:
            raise TimeoutException("关键词表为空，无法进入创意")

    screenshot(driver, "03_next_failed")
    raise TimeoutException("关键词点下一步后未进入广告创意")


def creative_page_ready(driver: webdriver.Chrome) -> bool:
    for css in (
        'input[placeholder="请输入标题"]',
        'input[placeholder="请输入落地页链接"]',
        'input[placeholder*="落地页"]',
        'input.meta-input[placeholder*="标题"]',
    ):
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if el.is_displayed():
                    return True
            except WebDriverException:
                continue
    return bool(
        driver.execute_script(
            """
            const t = (document.body && document.body.innerText) || '';
            return t.includes('创意内容') && (
              t.includes('请输入标题') || t.includes('请输入落地页') || t.includes('品牌形象')
            );
            """
        )
    )


def still_on_keywords(driver: webdriver.Chrome) -> bool:
    if creative_page_ready(driver):
        return False
    if keyword_table_count(driver) >= 0 and keywords_page_ready(driver):
        # 关键词页特有：添加关键词按钮 / 手动填词区
        try:
            return bool(
                driver.execute_script(
                    """
                    const t = (document.body && document.body.innerText) || '';
                    return t.includes('添加关键词') && (
                      t.includes('手写词包') || t.includes('手动填词') || t.includes('大规模词包')
                    );
                    """
                )
            )
        except WebDriverException:
            return keywords_page_ready(driver)
    return False


def fill_keyword_textarea(driver: webdriver.Chrome, textarea: WebElement, text: str) -> None:
    """写入关键词文本框，优先原生输入以触发 React。"""
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", textarea)
    try:
        human_click(driver, textarea)
    except WebDriverException:
        js_click(driver, textarea)
    time.sleep(0.15)
    # 清空
    try:
        textarea.send_keys(Keys.CONTROL, "a")
        textarea.send_keys(Keys.BACKSPACE)
    except WebDriverException:
        pass
    fill_react_value(driver, textarea, "")
    # 先 React setter，再必要时 send_keys 兜底
    fill_react_value(driver, textarea, text)
    time.sleep(0.2)
    cur = (textarea.get_attribute("value") or "").strip()
    if len(cur) >= min(8, len(text) // 2):
        return
    # 兜底：分段 send_keys
    try:
        human_click(driver, textarea)
        textarea.send_keys(Keys.CONTROL, "a")
        textarea.send_keys(Keys.BACKSPACE)
        # 一次太长可能丢，按行
        for i, line in enumerate(text.split("\n")):
            if i:
                textarea.send_keys(Keys.ENTER)
            textarea.send_keys(line)
        time.sleep(0.2)
    except WebDriverException as exc:
        log(f"关键词 send_keys 失败：{exc}")
    cur = (textarea.get_attribute("value") or "").strip()
    if not cur:
        raise RuntimeError("关键词文本框写入失败（仍为空）")


def find_keyword_textarea(driver: webdriver.Chrome) -> WebElement | None:
    for css in (
        "#manual-keyword-textarea",
        'textarea[placeholder*="每行填写"]',
        'textarea[placeholder*="关键词"]',
        'textarea[id*="keyword"]',
        "textarea.spaui-textarea",
    ):
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if el.is_displayed():
                    return el
            except WebDriverException:
                continue
    return None


def find_add_keyword_btn(driver: webdriver.Chrome) -> WebElement | None:
    for b in driver.find_elements(By.CSS_SELECTOR, "button"):
        try:
            if not b.is_displayed():
                continue
            t = (b.text or "").replace(" ", "")
            if "添加关键词" in t:
                return b
        except WebDriverException:
            continue
    for b in driver.find_elements(By.XPATH, '//button[contains(.,"添加关键词")]'):
        try:
            if b.is_displayed():
                return b
        except WebDriverException:
            continue
    return None


def is_logged_in(driver: webdriver.Chrome) -> bool:
    url = driver.current_url or ""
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


def ensure_login(driver: webdriver.Chrome, timeout_sec: int) -> None:
    driver.get(LOGIN_URL)
    time.sleep(2)
    if is_logged_in(driver):
        log("已使用本地登录态")
        return
    wait_for_login(driver, timeout_sec)


def wait_manage_ready(driver: webdriver.Chrome) -> None:
    driver.get(MANAGE_URL)
    deadline = time.time() + 40
    while time.time() < deadline:
        url = driver.current_url or ""
        if "sso.e.qq.com" in url or "login" in url:
            raise RuntimeError("管理页跳回登录，请重新扫码登录后再试")
        # SPA 空白页时等主内容出来
        ready = driver.execute_script(
            """
            const text = document.body ? document.body.innerText : '';
            return text.includes('推广') || text.includes('新建') || text.includes('广告');
            """
        )
        if ready:
            log("管理页已加载")
            time.sleep(1)
            return
        time.sleep(1)
    log("管理页可能未完全渲染，继续尝试新建页")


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
        # ChromeDriver 151.0.xxxx.xx
        parts = out.replace("ChromeDriver", "").strip().split()
        return int(parts[0].split(".")[0]) if parts else None
    except Exception:
        return None


def _clean_profile_locks(profile_dir: Path) -> None:
    for name in ("SingletonLock", "SingletonCookie", "SingletonSocket", "DevToolsActivePort"):
        path = profile_dir / name
        try:
            if path.exists():
                path.unlink()
                log(f"已清理残留：{name}")
        except Exception as exc:
            log(f"清理 {name} 失败：{exc}")


def create_driver() -> webdriver.Chrome:
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    _clean_profile_locks(PROFILE_DIR)

    options = Options()
    options.add_argument(f"--user-data-dir={PROFILE_DIR}")
    options.add_argument("--profile-directory=Default")
    options.add_argument("--window-size=1440,960")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--no-first-run")
    options.add_argument("--no-default-browser-check")
    options.add_argument("--lang=zh-CN")
    options.add_experimental_option("excludeSwitches", ["enable-automation", "enable-logging"])
    options.add_experimental_option("useAutomationExtension", False)

    chrome_major = _chrome_major()
    local_major = _driver_major(CHROMEDRIVER) if CHROMEDRIVER.exists() else None
    log(f"Chrome 主版本={chrome_major}，本地 chromedriver 主版本={local_major}")

    last_err: Exception | None = None
    # 版本一致才优先用本地 chromedriver；否则交给 Selenium Manager 自动匹配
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
        log(
            "本地 chromedriver 与 Chrome 主版本不一致，"
            "将优先使用 Selenium 自动匹配；也可手动升级 chromedriver.exe"
        )
    # Selenium Manager 可能因网络卡住，限制等待
    attempts.append(("Selenium 自动匹配驱动", None))
    if CHROMEDRIVER.exists() and not use_local:
        attempts.append(("本地 chromedriver(强制)", Service(executable_path=str(CHROMEDRIVER))))

    for label, service in attempts:
        try:
            if service is None:
                # 给自动下载一个截止时间，避免一直卡住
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
            driver.set_page_load_timeout(60)
            driver.execute_cdp_cmd(
                "Page.addScriptToEvaluateOnNewDocument",
                {
                    "source": "Object.defineProperty(navigator, 'webdriver', {get: () => undefined});"
                },
            )
            log(f"浏览器已启动（{label}）")
            return driver
        except WebDriverException as exc:
            last_err = exc
            log(f"{label} 启动失败：{exc.__class__.__name__}: {str(exc).splitlines()[0]}")

    # 用户目录可能损坏，换干净 profile 再试一次（需要重新扫码）
    fallback_profile = ROOT / ".browser_profile_fallback"
    fallback_profile.mkdir(parents=True, exist_ok=True)
    _clean_profile_locks(fallback_profile)
    options2 = Options()
    for arg in options.arguments:
        if not arg.startswith("--user-data-dir="):
            options2.add_argument(arg)
    options2.add_argument(f"--user-data-dir={fallback_profile}")
    options2.add_argument("--profile-directory=Default")
    options2.add_experimental_option("excludeSwitches", ["enable-automation", "enable-logging"])
    options2.add_experimental_option("useAutomationExtension", False)
    try:
        driver = webdriver.Chrome(options=options2)
        driver.set_page_load_timeout(60)
        log("已用备用 profile 启动，请重新扫码登录")
        return driver
    except WebDriverException as exc:
        last_err = exc

    raise RuntimeError(
        "无法启动 Chrome。请关闭所有 Chrome 窗口后重试；"
        f"或把 chromedriver 升级到与 Chrome {chrome_major} 同主版本。\n"
        f"原始错误：{last_err}"
    ) from last_err


def click_by_text(driver: webdriver.Chrome, text: str, tag: str = "*", timeout: float = 15) -> WebElement:
    end = time.time() + timeout
    while time.time() < end:
        nodes = driver.find_elements(By.XPATH, f'//{tag}[contains(normalize-space(.), "{text}")]')
        for node in nodes:
            try:
                if node.is_displayed():
                    js_click(driver, node)
                    return node
            except WebDriverException:
                continue
        time.sleep(0.3)
    raise TimeoutException(f"找不到可点击文本：{text}")


def campaign_validation_errors(driver: webdriver.Chrome) -> list[str]:
    """读取计划页校验/气泡提示。"""
    texts: list[str] = []
    for css in (
        ".spaui-form-group-help-error",
        ".spaui-form-item-error",
        ".spaui-message-error",
        ".spaui-toast",
        ".spaui-tooltip",
        "[class*='error']",
        "[class*='Error']",
    ):
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if not el.is_displayed():
                    continue
                t = (el.text or "").strip()
                if t and t not in texts and len(t) < 80:
                    texts.append(t)
            except WebDriverException:
                continue
    # 正文里常见校验句
    try:
        body = driver.execute_script(
            """
            const keys = ['请正确选择','请选择','不能为空','已存在','请填写'];
            const nodes = Array.from(document.querySelectorAll('div,span,p,label'));
            const out = [];
            for (const el of nodes) {
              if (!el || el.offsetParent === null) continue;
              const t = (el.textContent || '').trim();
              if (!t || t.length > 40) continue;
              if (keys.some(k => t.includes(k))) out.push(t);
            }
            return out.slice(0, 8);
            """
        ) or []
        for t in body:
            if t not in texts:
                texts.append(t)
    except WebDriverException:
        pass
    return texts


def select_lead_goal(driver: webdriver.Chrome) -> None:
    """确保营销目的真正选中「线索留资」（仅视觉勾选不够，点下一步会报请正确选择推广目标）。"""
    def find_goal_btn(title: str):
        for css in (
            f'button.l-scenes-btn h5[title="{title}"]',
            f'h5[title="{title}"]',
        ):
            els = driver.find_elements(By.CSS_SELECTOR, css)
            for el in els:
                try:
                    if not el.is_displayed():
                        continue
                    try:
                        return el.find_element(By.XPATH, "./ancestor::button[1]")
                    except NoSuchElementException:
                        return el
                except WebDriverException:
                    continue
        return None

    def is_active(btn) -> bool:
        if btn is None:
            return False
        cls = (btn.get_attribute("class") or "").lower()
        aria = (btn.get_attribute("aria-pressed") or "").lower()
        if "active" in cls or "selected" in cls or "checked" in cls or aria == "true":
            return True
        # 卡片右上角勾选角标
        try:
            return bool(
                driver.execute_script(
                    """
                    const btn = arguments[0];
                    const wrap = btn.closest('button') || btn;
                    const svg = wrap.querySelector('svg circle');
                    return !!(svg && wrap.className && /active|selected|checked|is-active/i.test(wrap.className));
                    """,
                    btn,
                )
            )
        except WebDriverException:
            return False

    lead = find_goal_btn("线索留资")
    if lead is None:
        click_by_text(driver, "线索留资", timeout=10)
        lead = find_goal_btn("线索留资")

    # 已看似选中但表单未生效时：先点其它「可点」目的再点回来；若其它全灰则强制原生点击线索留资
    if lead is not None and is_active(lead):
        other = None
        for title in ("品牌宣传", "商品销售", "用户增长", "应用推广"):
            cand = find_goal_btn(title)
            if cand is None:
                continue
            try:
                cls = (cand.get_attribute("class") or "").lower()
                disabled = (
                    not cand.is_enabled()
                    or "disabled" in cls
                    or cand.get_attribute("disabled") is not None
                    or (cand.get_attribute("aria-disabled") or "") == "true"
                )
                if cand.is_displayed() and not disabled:
                    other = cand
                    break
            except WebDriverException:
                continue
        if other is not None:
            try:
                js_click(driver, other)
                time.sleep(0.35)
            except WebDriverException:
                pass
            lead = find_goal_btn("线索留资") or lead

    if lead is None:
        raise NoSuchElementException("找不到「线索留资」营销目的")

    # 页面可能因点其它目标而重渲染，点击前重找并防 stale
    clicked = False
    last_err: Exception | None = None
    for attempt in range(5):
        lead = find_goal_btn("线索留资") or lead
        try:
            driver.execute_script(
                "arguments[0].scrollIntoView({block:'center'});", lead
            )
            time.sleep(0.2)
            try:
                lead.click()
            except WebDriverException:
                pass
            try:
                ActionChains(driver).move_to_element(lead).pause(0.1).click().perform()
            except WebDriverException:
                pass
            js_click(driver, lead)
            clicked = True
            break
        except StaleElementReferenceException as exc:
            last_err = exc
            time.sleep(0.35)
            lead = find_goal_btn("线索留资")
            continue
        except WebDriverException as exc:
            last_err = exc
            time.sleep(0.35)
            lead = find_goal_btn("线索留资")
            continue
    if not clicked:
        raise TimeoutException("点击「线索留资」失败（元素失效）") from last_err
    time.sleep(0.5)
    wait_page_idle(driver, timeout=25)

    # 营销载体：页面跳转
    for css in (
        'button[data-hottag*="PromotedAssetType"]',
        'button[data-value*="PAGE"]',
    ):
        for btn in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if btn.is_displayed() and "页面跳转" in (btn.text or ""):
                    cls = btn.get_attribute("class") or ""
                    if "active" not in cls:
                        js_click(driver, btn)
                        log("已选择营销载体：页面跳转")
                        time.sleep(0.3)
                    break
            except WebDriverException:
                continue
    for btn in driver.find_elements(By.XPATH, '//button[contains(.,"页面跳转")]'):
        try:
            if btn.is_displayed():
                cls = btn.get_attribute("class") or ""
                if "active" not in cls:
                    js_click(driver, btn)
                    log("已选择营销载体：页面跳转")
                    time.sleep(0.3)
                break
        except WebDriverException:
            continue

    log("已选择营销目的：线索留资")
    dismiss_blocking_modals(driver)


def dismiss_resume_draft_modal(driver: webdriver.Chrome, timeout: float = 12) -> bool:
    """提交后再次进入新建页会弹「继续编辑之前的广告吗？」→ 点「创建新广告」。"""
    end = time.time() + timeout
    while time.time() < end:
        try:
            hit = bool(
                driver.execute_script(
                    """
                    const t = (document.body && document.body.innerText) || '';
                    return t.includes('继续编辑之前的广告') || t.includes('创建新广告');
                    """
                )
            )
        except WebDriverException:
            hit = False
        if not hit:
            time.sleep(0.35)
            continue

        # 优先点「创建新广告」
        for xp in (
            '//button[normalize-space()="创建新广告"]',
            '//a[normalize-space()="创建新广告"]',
            '//*[self::button or self::a][contains(.,"创建新广告")]',
            '//span[normalize-space()="创建新广告"]/ancestor::button[1]',
        ):
            for el in driver.find_elements(By.XPATH, xp):
                try:
                    if el.is_displayed():
                        js_click(driver, el)
                        log("已选择：创建新广告（放弃上次草稿）")
                        time.sleep(1.0)
                        wait_page_idle(driver, timeout=25)
                        return True
                except WebDriverException:
                    continue
        time.sleep(0.35)
    return False


def step_campaign(driver: webdriver.Chrome, plan_name: str) -> str:
    log("步骤1：新建推广计划 → 线索留资")
    try:
        driver.switch_to.default_content()
    except WebDriverException:
        pass
    driver.get(CREATE_URL)
    wait_page_idle(driver, timeout=45)
    dismiss_resume_draft_modal(driver, timeout=15)

    # 页面常默认停在「选择已有推广计划」，先切到新建
    deadline = time.time() + 50
    switched = False
    while time.time() < deadline:
        url = driver.current_url or ""
        if "sso.e.qq.com" in url or "login" in url:
            raise RuntimeError("新建页跳回登录，请重新扫码登录")

        # 草稿弹窗可能稍后才出
        dismiss_resume_draft_modal(driver, timeout=2)

        for css in (
            'a[data-hottag="Click.Function.Phoenix.Campaign.NEWTAB"]',
            'a[data-name="NEWTAB"]',
        ):
            tabs = driver.find_elements(By.CSS_SELECTOR, css)
            for tab in tabs:
                try:
                    if not tab.is_displayed():
                        continue
                    li = tab.find_elements(By.XPATH, "./ancestor::li[1]")
                    if li and "active" in (li[0].get_attribute("class") or ""):
                        switched = True
                        break
                    js_click(driver, tab)
                    switched = True
                    break
                except WebDriverException:
                    continue
            if switched:
                break
        if switched:
            break
        tabs = driver.find_elements(By.XPATH, '//a[contains(text(),"新建推广计划")]')
        for tab in tabs:
            try:
                if tab.is_displayed():
                    js_click(driver, tab)
                    switched = True
                    break
            except WebDriverException:
                continue
        if switched:
            break
        # 已在新建表单（有线索留资 / 计划名）也算成功
        if driver.find_elements(By.CSS_SELECTOR, 'h5[title="线索留资"]') or driver.find_elements(
            By.CSS_SELECTOR, 'input[placeholder="请输入推广计划名称"]'
        ):
            for el in driver.find_elements(By.CSS_SELECTOR, 'h5[title="线索留资"], input[placeholder="请输入推广计划名称"]'):
                try:
                    if el.is_displayed():
                        switched = True
                        break
                except WebDriverException:
                    continue
            if switched:
                log("已在新建计划表单")
                break
        time.sleep(0.5)
    if not switched:
        screenshot(driver, "01_no_new_plan_tab")
        raise TimeoutException("找不到「新建推广计划」标签页")

    wait_page_idle(driver, timeout=40)
    find_first(
        driver,
        'h5[title="线索留资"]',
        'input[placeholder="请输入推广计划名称"]',
        timeout=40,
    )

    select_lead_goal(driver)
    dismiss_blocking_modals(driver)

    working_name = plan_name
    name_input = find_first(driver, 'input[placeholder="请输入推广计划名称"]')
    fill_react_value(driver, name_input, working_name)
    cur = name_input.get_attribute("value") or ""
    if working_name not in cur:
        fill_react_value(driver, name_input, working_name)
        time.sleep(0.3)
    # 填完后等表单稳定，避免「页面加载中」时点下一步把名称重置成默认
    wait_page_idle(driver, timeout=40)
    time.sleep(0.8)
    log(f"已填写计划名：{working_name}")
    screenshot(driver, "01_campaign")

    # 必须等加载结束再点下一步；失败则重填重试（半加载点击会导致名称被重置）
    for attempt in range(5):
        dismiss_blocking_modals(driver)
        wait_page_idle(driver, timeout=35)
        try:
            name_input = find_first(
                driver, 'input[placeholder="请输入推广计划名称"]', timeout=8
            )
            cur = name_input.get_attribute("value") or ""
            if working_name not in cur:
                log(f"计划名被重置为「{cur}」，重新填写「{working_name}」")
                fill_react_value(driver, name_input, working_name)
                wait_page_idle(driver, timeout=25)
                time.sleep(0.5)
        except TimeoutException:
            # 名称框没了，可能已跳转
            if driver.find_elements(By.CSS_SELECTOR, "#order_subcontainer_adgroup_site_set"):
                log("已进入投放版位步骤")
                return working_name
            if driver.find_elements(By.CSS_SELECTOR, 'h3.title[title="QQ浏览器等"]'):
                log("已进入投放版位步骤")
                return working_name

        try:
            click_next(driver)
        except NoSuchElementException:
            dismiss_blocking_modals(driver)
            time.sleep(0.5)
            click_next(driver)
        time.sleep(0.8)

        errs = campaign_validation_errors(driver)
        if errs:
            log(f"计划页校验提示：{'；'.join(errs[:4])}")
            if any("已存在" in e for e in errs):
                working_name = next_unique_plan_name(plan_name, attempt + 1)
                log(f"计划名冲突，改用：{working_name}")
                try:
                    name_input = find_first(
                        driver, 'input[placeholder="请输入推广计划名称"]', timeout=8
                    )
                    fill_react_value(driver, name_input, working_name)
                    wait_page_idle(driver, timeout=15)
                except Exception as exc:
                    log(f"重填计划名失败：{exc}")
                continue
            if any("推广目标" in e or "营销目的" in e or "请正确选择" in e for e in errs):
                log("推广目标未生效，重新选择线索留资")
                select_lead_goal(driver)
                dismiss_blocking_modals(driver)
                name_input = find_first(driver, 'input[placeholder="请输入推广计划名称"]')
                fill_react_value(driver, name_input, working_name)
                wait_page_idle(driver, timeout=20)

        end = time.time() + 30
        while time.time() < end:
            dismiss_blocking_modals(driver)
            if page_is_loading(driver):
                time.sleep(0.4)
                continue
            if driver.find_elements(By.CSS_SELECTOR, "#order_subcontainer_adgroup_site_set"):
                log("已进入投放版位步骤")
                return working_name
            if driver.find_elements(By.CSS_SELECTOR, 'h3.title[title="QQ浏览器等"]'):
                log("已进入投放版位步骤")
                return working_name
            still = driver.find_elements(
                By.CSS_SELECTOR, 'input[placeholder="请输入推广计划名称"]'
            )
            if still and any(s.is_displayed() for s in still):
                # 仍停在计划页：检查名称是否被重置 / 冲突
                try:
                    cur = still[0].get_attribute("value") or ""
                    if working_name not in cur:
                        log(f"下一步后仍停在计划页且名称被重置为「{cur}」")
                        # 若系统自动改成了 -cpc-2，跟着用
                        if cur.strip():
                            working_name = cur.strip()
                        break
                except WebDriverException:
                    pass
                time.sleep(0.5)
                continue
            time.sleep(0.5)
        log(f"下一步未跳转，重试 {attempt + 1}/5")
        screenshot(driver, f"01_next_retry_{attempt + 1}")
        # 下一轮前强制重选目标
        try:
            select_lead_goal(driver)
            dismiss_blocking_modals(driver)
            name_input = find_first(driver, 'input[placeholder="请输入推广计划名称"]')
            fill_react_value(driver, name_input, working_name)
        except Exception as exc:
            log(f"重选营销目的失败：{exc}")

    screenshot(driver, "01_next_failed")
    errs = campaign_validation_errors(driver)
    detail = f"；页面提示：{'；'.join(errs[:3])}" if errs else ""
    raise TimeoutException(f"推广计划点下一步后未进入投放版位{detail}")


def add_all_groups(driver: webdriver.Chrome) -> None:
    log("步骤4：把标题 / 描述组加到上限")
    idle = 0
    while idle < 4:
        buttons = [
            b
            for b in driver.find_elements(By.CSS_SELECTOR, "button.meta-add-more")
            if "还可以添加" in (b.text or "") and b.is_displayed()
        ]
        if not buttons:
            idle += 1
            time.sleep(0.35)
            continue
        clicked = 0
        # 标题、描述各有一个添加按钮，一轮里都点
        for btn in buttons:
            try:
                js_click(driver, btn)
                clicked += 1
                time.sleep(0.2)
            except Exception:
                continue
        if clicked == 0:
            idle += 1
        else:
            idle = 0
        time.sleep(0.15)


def upload_creative_image(driver: webdriver.Chrome, data: dict) -> None:
    images = data.get("图片") or []
    if not images:
        log("警告：没有匹配到产品图片，跳过上传")
        return

    prepared: list[Path] = []
    for raw in images[:6]:
        try:
            prepared.append(compress_image(Path(raw)))
        except Exception as exc:
            log(f"警告：图片预处理失败 {Path(raw).name}：{exc}")
    if not prepared:
        log("警告：没有可用图片，跳过上传")
        return
    src_idx = 0
    src = prepared[src_idx]
    log(f"准备上传图片：{src}")

    # 若上传弹窗已开，跳过再次点击
    modal_open = bool(
        driver.execute_script(
            """
            const t = document.body ? (document.body.innerText || '') : '';
            return t.includes('本地上传') && (t.includes('点击或拖拽上传') || t.includes('点击上传'));
            """
        )
    )
    if not modal_open:
        media_btn = None
        for css in (
            'button[data-hottag="CreativeCenter.Click.Function.MaterialsDerive.matrialSelector.single.click"]',
            'button[data-hottag*="matrialSelector"]',
            'button[data-hottag*="Material"]',
        ):
            for b in driver.find_elements(By.CSS_SELECTOR, css):
                try:
                    if b.is_displayed():
                        media_btn = b
                        break
                except WebDriverException:
                    continue
            if media_btn is not None:
                break
        if media_btn is None:
            for text in ("图片/视频", "+ 图片", "添加图片"):
                for b in driver.find_elements(By.XPATH, f'//button[contains(.,"{text}")]'):
                    try:
                        if b.is_displayed():
                            media_btn = b
                            break
                    except WebDriverException:
                        continue
                if media_btn is not None:
                    break
        if media_btn is None:
            raise NoSuchElementException("找不到「图片/视频」或「+ 图片」按钮")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", media_btn)
        js_click(driver, media_btn)
        time.sleep(1.2)

    # 切到「本地上传」
    for tab in driver.find_elements(By.XPATH, '//*[self::a or self::button or self::div or self::span][contains(normalize-space(.),"本地上传")]'):
        try:
            if tab.is_displayed():
                js_click(driver, tab)
                time.sleep(0.4)
                break
        except WebDriverException:
            continue

    def pick_file_input(ctx_driver) -> WebElement | None:
        preferred = None
        fallback = None
        for el in ctx_driver.find_elements(By.CSS_SELECTOR, 'input[type="file"]'):
            try:
                accept = (el.get_attribute("accept") or "").lower()
                if "image" in accept or "png" in accept or "jpg" in accept or "jpeg" in accept:
                    preferred = el
                    break
                if fallback is None:
                    fallback = el
            except WebDriverException:
                continue
        return preferred or fallback

    file_input = None
    in_iframe = False
    end = time.time() + 12

    def frame_has_upload_ui() -> bool:
        try:
            return bool(
                driver.execute_script(
                    """
                    const t = (document.body && (document.body.innerText || document.body.textContent)) || '';
                    return t.includes('本地上传') || t.includes('点击或拖拽上传') || t.includes('点击上传');
                    """
                )
            )
        except WebDriverException:
            return False

    # 优先在「本地上传」所在 frame 找 input
    try:
        driver.switch_to.default_content()
    except WebDriverException:
        pass
    while time.time() < end and file_input is None:
        if frame_has_upload_ui():
            file_input = pick_file_input(driver)
            if file_input is not None:
                break
            for xp in (
                '//*[contains(text(),"点击或拖拽上传")]',
                '//*[contains(text(),"点击上传")]',
                '//*[contains(@class,"dragger")]',
                '//*[contains(@class,"uploader")]',
            ):
                for zone in driver.find_elements(By.XPATH, xp):
                    try:
                        if zone.is_displayed():
                            js_click(driver, zone)
                            time.sleep(0.35)
                            break
                    except WebDriverException:
                        continue
            file_input = pick_file_input(driver)
            if file_input is not None:
                break

        frames = list(driver.find_elements(By.CSS_SELECTOR, "iframe"))
        found = False
        for fr in frames:
            try:
                driver.switch_to.default_content()
                driver.switch_to.frame(fr)
            except WebDriverException:
                continue
            if not frame_has_upload_ui() and pick_file_input(driver) is None:
                try:
                    driver.switch_to.default_content()
                except WebDriverException:
                    pass
                continue
            file_input = pick_file_input(driver)
            if file_input is None:
                for xp in (
                    '//*[contains(text(),"点击或拖拽上传")]',
                    '//*[contains(text(),"点击上传")]',
                ):
                    for zone in driver.find_elements(By.XPATH, xp):
                        try:
                            if zone.is_displayed():
                                js_click(driver, zone)
                                time.sleep(0.35)
                                break
                        except WebDriverException:
                            continue
                file_input = pick_file_input(driver)
            if file_input is not None:
                in_iframe = True
                found = True
                log("已在 iframe 内定位到上传控件")
                break
            try:
                driver.switch_to.default_content()
            except WebDriverException:
                pass
        if found:
            break
        try:
            driver.switch_to.default_content()
        except WebDriverException:
            pass
        time.sleep(0.3)

    if file_input is None:
        try:
            driver.switch_to.default_content()
        except WebDriverException:
            pass
        screenshot(driver, "04_no_file_input")
        raise RuntimeError("找不到图片上传 input[type=file]")

    driver.execute_script(
        """
        const el = arguments[0];
        el.style.display = 'block';
        el.style.visibility = 'visible';
        el.style.opacity = '1';
        el.removeAttribute('hidden');
        el.disabled = false;
        """,
        file_input,
    )
    file_input.send_keys(str(src))
    log(f"已选择本地图片，等待上传完成…（iframe={in_iframe}）")

    product = str(data.get("产品名") or "").strip() or "软件下载"
    CONFIRM_HOTTAG = (
        'button[data-hottag="MaterialLibrary.DynamicCreativeMaterialDialog.Click.ConfirmDialog"]'
    )

    def to_default() -> None:
        try:
            driver.switch_to.default_content()
        except WebDriverException:
            pass

    def _is_disabled(el) -> bool:
        if el.get_attribute("disabled") is not None:
            return True
        if (el.get_attribute("aria-disabled") or "").lower() == "true":
            return True
        cls = (el.get_attribute("class") or "").lower()
        return "is-disabled" in cls or "btn-disabled" in cls

    def probe_current_ctx() -> dict:
        """在当前 frame 探测上传状态（含 open shadow root）。"""
        info = {"n": 0, "ok_text": False, "tag": False, "confirm": None, "size_err": False}
        try:
            data_js = driver.execute_script(
                """
                function deepText(root) {
                  let t = '';
                  const walk = (node) => {
                    if (!node) return;
                    if (node.nodeType === 3) { t += node.textContent || ''; return; }
                    if (node.shadowRoot) walk(node.shadowRoot);
                    const ch = node.childNodes || [];
                    for (let i = 0; i < ch.length; i++) walk(ch[i]);
                  };
                  walk(root);
                  return t;
                }
                function deepQuery(sel) {
                  const out = [];
                  const walk = (root) => {
                    if (!root || !root.querySelectorAll) return;
                    try {
                      root.querySelectorAll(sel).forEach(el => out.push(el));
                    } catch (e) {}
                    try {
                      root.querySelectorAll('*').forEach(el => {
                        if (el.shadowRoot) walk(el.shadowRoot);
                      });
                    } catch (e) {}
                  };
                  walk(document);
                  return out;
                }
                const t = deepText(document.body || document.documentElement);
                let n = 0;
                const re = /已选择\\s*(\\d+)\\s*[/／]\\s*\\d+/g;
                let m;
                while ((m = re.exec(t)) !== null) {
                  const v = parseInt(m[1], 10);
                  if (v > n) n = v;
                }
                const btns = deepQuery(
                  'button[data-hottag="MaterialLibrary.DynamicCreativeMaterialDialog.Click.ConfirmDialog"]'
                );
                return {
                  n,
                  ok: t.includes('上传成功') || t.includes('上传完成'),
                  tag: t.includes('添加图片标签'),
                  local: t.includes('本地上传') || t.includes('点击或拖拽'),
                  size_err: t.includes('请上传尺寸') || t.includes('尺寸 ≥') || t.includes('尺寸≥')
                            || /尺寸.*(1280|720)/.test(t),
                  confirm: btns.length ? btns[0] : null,
                };
                """
            ) or {}
            info["n"] = int(data_js.get("n") or 0)
            info["ok_text"] = bool(data_js.get("ok"))
            info["tag"] = bool(data_js.get("tag"))
            info["size_err"] = bool(data_js.get("size_err"))
            if data_js.get("confirm") is not None:
                info["confirm"] = data_js.get("confirm")
                return info
        except (WebDriverException, TypeError, ValueError):
            pass

        for el in driver.find_elements(By.CSS_SELECTOR, CONFIRM_HOTTAG):
            try:
                if el.is_displayed() and not _is_disabled(el):
                    info["confirm"] = el
                    return info
            except WebDriverException:
                continue
        for el in driver.find_elements(By.CSS_SELECTOR, CONFIRM_HOTTAG):
            try:
                if el.is_displayed():
                    info["confirm"] = el
                    return info
            except WebDriverException:
                continue
        for css in (
            "div.metrial-dra-foot a.spaui-button-primary",
            "div.metrial-dra-foot button.spaui-button-primary",
            'button.spaui-button-primary[type="button"]',
        ):
            for el in driver.find_elements(By.CSS_SELECTOR, css):
                try:
                    if not el.is_displayed():
                        continue
                    if "确定" not in (el.text or ""):
                        continue
                    if _is_disabled(el):
                        continue
                    info["confirm"] = el
                    return info
                except WebDriverException:
                    continue
        return info

    def scan_all_frames() -> tuple[str, dict]:
        """遍历 default + iframe（含一层嵌套），返回 (ctx, probe)。优先已就绪的上下文。"""
        candidates: list[tuple[str, dict]] = []

        def consider(label: str) -> None:
            info = probe_current_ctx()
            candidates.append((label, info))

        to_default()
        consider("default")
        frames = list(driver.find_elements(By.CSS_SELECTOR, "iframe"))
        for i, fr in enumerate(frames):
            to_default()
            try:
                driver.switch_to.frame(fr)
            except WebDriverException:
                continue
            consider(f"iframe:{i}")
            nested = list(driver.find_elements(By.CSS_SELECTOR, "iframe"))
            for j, nf in enumerate(nested):
                try:
                    driver.switch_to.frame(nf)
                    consider(f"iframe:{i}/{j}")
                    driver.switch_to.parent_frame()
                except WebDriverException:
                    try:
                        to_default()
                        driver.switch_to.frame(fr)
                    except WebDriverException:
                        break

        # 选最优：有确定 / 有标签 / 有已选择 / 有上传成功
        def score(item: tuple[str, dict]) -> tuple:
            _, info = item
            return (
                1 if info.get("confirm") is not None else 0,
                1 if info.get("tag") else 0,
                int(info.get("n") or 0),
                1 if info.get("ok_text") else 0,
            )

        best_label, best = max(candidates, key=score) if candidates else ("default", probe_current_ctx())
        # 任一 frame 出现尺寸错误都要向上抛出，便于换图重试
        if any(bool(info.get("size_err")) for _, info in candidates):
            best = dict(best)
            best["size_err"] = True
            for label, info in candidates:
                if info.get("size_err"):
                    best_label, best = label, dict(info)
                    best["size_err"] = True
                    break
        # 切到最优 frame
        to_default()
        if best_label == "default":
            return best_label, best
        parts = best_label.split(":")[1].split("/")
        try:
            fr = list(driver.find_elements(By.CSS_SELECTOR, "iframe"))[int(parts[0])]
            driver.switch_to.frame(fr)
            if len(parts) > 1:
                nf = list(driver.find_elements(By.CSS_SELECTOR, "iframe"))[int(parts[1])]
                driver.switch_to.frame(nf)
            # 重新 probe，拿当前 frame 的活元素
            return best_label, probe_current_ctx()
        except (WebDriverException, IndexError, ValueError):
            to_default()
            return "default", probe_current_ctx()

    def tag_modal_open() -> bool:
        _, info = scan_all_frames()
        return bool(info.get("tag"))

    def clear_image_tags() -> None:
        """清掉已有标签芯片（超字数时先清空再填）。"""
        for _ in range(12):
            removed = False
            for css in (
                ".spaui-labels-item .spaui-icon",
                ".spaui-label .spaui-icon",
                '[class*="labels"] [class*="close"]',
                ".spaui-labels-item svg",
            ):
                for el in driver.find_elements(By.CSS_SELECTOR, css):
                    try:
                        if not el.is_displayed():
                            continue
                        js_click(driver, el)
                        removed = True
                        time.sleep(0.12)
                        break
                    except WebDriverException:
                        continue
                if removed:
                    break
            if not removed:
                break

    def tag_total_chars() -> int:
        try:
            return int(
                driver.execute_script(
                    """
                    const t = (document.body && document.body.innerText) || '';
                    const m = t.match(/(\\d+)\\s*\\/\\s*20/);
                    if (m) return parseInt(m[1], 10);
                    // 累计已有标签芯片文字
                    let n = 0;
                    document.querySelectorAll('.spaui-labels-item, .spaui-label').forEach(el => {
                      const s = (el.innerText || '').replace(/[×xX关闭]/g, '').trim();
                      if (s && s.length <= 20) n += s.length;
                    });
                    return n;
                    """
                )
                or 0
            )
        except (WebDriverException, TypeError, ValueError):
            return 0

    def build_image_tags(prod: str) -> list[str]:
        """1–5 个标签，总字数 ≤20。"""
        prod = re.sub(r"\s+", "", prod or "").strip()
        pool: list[str] = []
        if prod:
            if len(prod) <= 10:
                pool.append(prod)
            else:
                pool.append(prod[:6])
                if len(prod) >= 8:
                    pool.append(prod[:8])
        for t in ("下载", "电脑版", "软件", "安装", "官网"):
            pool.append(t)
        chosen: list[str] = []
        total = 0
        for t in pool:
            t = t.strip()[:10]
            if not t or t in chosen:
                continue
            if total + len(t) > 20:
                continue
            chosen.append(t)
            total += len(t)
            if len(chosen) >= 5:
                break
        if not chosen and prod:
            chosen = [prod[:20]]
        if not chosen:
            chosen = ["软件下载"]
        return chosen

    def fill_image_tags() -> int:
        tag_input = None
        end_local = time.time() + 15
        while time.time() < end_local and tag_input is None:
            scan_all_frames()
            for css in (
                'input[placeholder*="请输入标签"]',
                'input[placeholder*="回车键生成"]',
                "input.spaui-labels-input-box",
            ):
                for el in driver.find_elements(By.CSS_SELECTOR, css):
                    try:
                        if el.is_displayed():
                            tag_input = el
                            break
                    except WebDriverException:
                        continue
                if tag_input is not None:
                    break
            time.sleep(0.3)
        if tag_input is None:
            log("警告：找不到图片标签输入框")
            return 0

        # 已有超限标签时先清空
        if tag_total_chars() > 20 or "不能超过" in (
            driver.execute_script("return (document.body && document.body.innerText) || '';") or ""
        ):
            log(f"标签字数超限（当前约 {tag_total_chars()}），先清空")
            clear_image_tags()
            time.sleep(0.3)

        candidates = build_image_tags(product)
        log(f"图片标签方案（总{sum(len(x) for x in candidates)}字）：{' / '.join(candidates)}")

        added = 0
        used = 0
        for tag in candidates:
            if used + len(tag) > 20:
                break
            try:
                # 重新定位输入框
                for el in driver.find_elements(
                    By.CSS_SELECTOR,
                    'input[placeholder*="请输入标签"], input.spaui-labels-input-box',
                ):
                    if el.is_displayed():
                        tag_input = el
                        break
                human_click(driver, tag_input)
                fill_react_value(driver, tag_input, tag)
                tag_input.send_keys(Keys.ENTER)
                added += 1
                used += len(tag)
                log(f"已添加图片标签：{tag}（累计 {used}/20）")
                time.sleep(0.35)
                if tag_total_chars() > 20:
                    log("添加后超限，撤销最后一个")
                    clear_image_tags()
                    # 只保留已成功的较短集合
                    shorter = build_image_tags(product)
                    # 去掉最后一个再填
                    shorter = shorter[: max(1, len(shorter) - 1)]
                    used = 0
                    added = 0
                    for t2 in shorter:
                        if used + len(t2) > 20:
                            break
                        for el in driver.find_elements(
                            By.CSS_SELECTOR,
                            'input[placeholder*="请输入标签"], input.spaui-labels-input-box',
                        ):
                            if el.is_displayed():
                                tag_input = el
                                break
                        human_click(driver, tag_input)
                        fill_react_value(driver, tag_input, t2)
                        tag_input.send_keys(Keys.ENTER)
                        added += 1
                        used += len(t2)
                        log(f"已添加图片标签：{t2}（累计 {used}/20）")
                        time.sleep(0.3)
                    break
            except WebDriverException as exc:
                log(f"添加标签失败 {tag}：{exc}")
        return added

    # 若刚上传后还在上传 frame，先留在那；否则全局扫描
    ok = False
    confirm_el = None
    end = time.time() + 100
    last_log = 0.0
    size_retry = 0
    while time.time() < end:
        ctx, info = scan_all_frames()
        n_sel = int(info.get("n") or 0)
        confirm_el = info.get("confirm")

        # 尺寸不符：删失败项，换下一张已处理图重传
        if info.get("size_err") and n_sel <= 0:
            size_retry += 1
            log(f"检测到尺寸错误提示，清理失败上传（第 {size_retry} 次）…")
            try:
                driver.execute_script(
                    """
                    const nodes = Array.from(document.querySelectorAll('a,button,span,i,div'));
                    for (const el of nodes) {
                      const t = ((el.innerText || el.textContent || '') + '').trim();
                      const title = el.getAttribute('title') || '';
                      if (t === '删除' || title.includes('删除')) {
                        try { el.click(); } catch (e) {}
                      }
                    }
                    """
                )
            except WebDriverException:
                pass
            time.sleep(0.5)
            if src_idx + 1 < len(prepared):
                src_idx += 1
                src = prepared[src_idx]
            else:
                # 无更多候选：再强制生成一张达标图
                try:
                    from image_fallback import (
                        crawl_baoku_logo_one,
                        crawl_lenovo_logo_one,
                        crawl_yyb_logo_one,
                        generate_name_download_image,
                        generate_promo_image,
                    )

                    product_name = str(data.get("产品名") or "").strip()
                    logo = crawl_baoku_logo_one(product_name) if product_name else None
                    if product_name and logo is None:
                        logo = crawl_lenovo_logo_one(product_name)
                    if product_name and logo is None:
                        logo = crawl_yyb_logo_one(product_name)
                    if logo:
                        promo = generate_promo_image(
                            product_name,
                            IMAGE_DIR,
                            logo_path=logo,
                            size=(MIN_IMAGE_W, MIN_IMAGE_H),
                        )
                    else:
                        promo = generate_name_download_image(
                            product_name or "软件",
                            IMAGE_DIR,
                            size=(MIN_IMAGE_W, MIN_IMAGE_H),
                        )
                    if promo and promo.exists():
                        src = compress_image(promo)
                        prepared.append(src)
                        src_idx = len(prepared) - 1
                        log(f"已生成达标推广图重试：{src}")
                    else:
                        raise RuntimeError("无可用推广图")
                except Exception as exc:
                    to_default()
                    raise TimeoutException(
                        f"图片尺寸不达标且无可用替代图：{exc}"
                    ) from exc
            log(f"换图重传：{src}")
            # 重新找 file input 并上传
            try:
                driver.switch_to.default_content()
            except WebDriverException:
                pass
            file_input = None
            for fr in driver.find_elements(By.CSS_SELECTOR, "iframe"):
                try:
                    driver.switch_to.default_content()
                    driver.switch_to.frame(fr)
                    file_input = pick_file_input(driver)
                    if file_input is not None:
                        break
                except WebDriverException:
                    continue
            if file_input is None:
                try:
                    driver.switch_to.default_content()
                except WebDriverException:
                    pass
                file_input = pick_file_input(driver)
            if file_input is None:
                to_default()
                raise NoSuchElementException("尺寸重试时找不到上传控件")
            driver.execute_script(
                """
                const el = arguments[0];
                el.style.display = 'block';
                el.style.visibility = 'visible';
                el.style.opacity = '1';
                el.removeAttribute('hidden');
                el.disabled = false;
                """,
                file_input,
            )
            file_input.send_keys(str(src))
            time.sleep(0.8)
            continue

        if info.get("tag"):
            ok = True
            log(f"已进入「添加图片标签」弹窗（{ctx}）")
            break
        if confirm_el is not None and (n_sel > 0 or info.get("ok_text")):
            log(f"素材就绪：已选择 {n_sel}/25 @ {ctx}")
            ok = True
            break
        if confirm_el is not None and info.get("ok_text"):
            log(f"素材上传成功且确定可用 @ {ctx}")
            ok = True
            break
        # 仅有成功文案/计数时，再找一次确定（含 disabled 放宽）
        if n_sel > 0 or info.get("ok_text"):
            for el in driver.find_elements(By.CSS_SELECTOR, CONFIRM_HOTTAG):
                try:
                    if el.is_displayed():
                        confirm_el = el
                        ok = True
                        log(f"素材已上传，定位到确定 @ {ctx}")
                        break
                except WebDriverException:
                    continue
            if ok:
                break
        now = time.time()
        if now - last_log > 12:
            log(
                f"等待素材确认中… ctx={ctx} 已选择={n_sel} "
                f"成功文案={bool(info.get('ok_text'))} 确定={confirm_el is not None} "
                f"尺寸错误={bool(info.get('size_err'))}"
            )
            last_log = now
        time.sleep(0.5)

    if not ok:
        screenshot(driver, "04_upload_timeout")
        ctx, info = scan_all_frames()
        n_sel = int(info.get("n") or 0)
        confirm_el = info.get("confirm")
        if confirm_el is not None and (n_sel > 0 or info.get("ok_text")):
            log(f"超时兜底：已选择 {n_sel}/25 @ {ctx}，继续点确定")
        else:
            to_default()
            raise TimeoutException(
                f"图片上传超时：已选择 {n_sel}/25（需在素材弹窗 iframe 内出现确定）"
            )

    def click_tag_or_material_confirm() -> bool:
        """点标签/素材确定；每次现找按钮，避免 stale。"""
        # 先看弹窗是否已关
        try:
            if not tag_modal_open() and not bool(
                driver.execute_script(
                    """
                    const t = (document.body && document.body.innerText) || '';
                    return t.includes('本地上传') && t.includes('已选择');
                    """
                )
            ):
                # 既不在标签弹窗也不在素材上传弹窗，可能已确认完
                pass
        except WebDriverException:
            pass

        _, info = scan_all_frames()
        btn = info.get("confirm")
        if btn is not None:
            try:
                if not _is_disabled(btn) and safe_click(driver, btn):
                    return True
            except WebDriverException:
                pass

        # 全页重找「确定」
        for css in (
            CONFIRM_HOTTAG,
            "div.metrial-dra-foot a.spaui-button-primary",
            "div.metrial-dra-foot button.spaui-button-primary",
            'button.spaui-button-primary[type="button"]',
            "a.spaui-button-primary",
        ):
            try:
                els = list(driver.find_elements(By.CSS_SELECTOR, css))
            except WebDriverException:
                continue
            for el in els:
                try:
                    if not el.is_displayed():
                        continue
                    text = (el.text or "").strip() or "确定"
                    if "确定" not in text and "确认" not in text:
                        continue
                    if _is_disabled(el):
                        continue
                    if safe_click(driver, el):
                        return True
                except (StaleElementReferenceException, NoSuchElementException, WebDriverException):
                    continue

        # XPath 兜底
        for xp in (
            '//button[normalize-space()="确定"]',
            '//a[normalize-space()="确定"]',
            '//button[contains(.,"确定")]',
        ):
            try:
                for el in driver.find_elements(By.XPATH, xp):
                    try:
                        if el.is_displayed() and not _is_disabled(el) and safe_click(driver, el):
                            return True
                    except WebDriverException:
                        continue
            except WebDriverException:
                continue
        return False

    def finish_tag_modal(timeout: float = 45) -> None:
        """填合规标签并点确定，直到「添加图片标签」关闭。"""
        end_local = time.time() + timeout
        while time.time() < end_local:
            try:
                if not tag_modal_open():
                    return
            except WebDriverException:
                return
            chars = tag_total_chars()
            body = ""
            try:
                body = driver.execute_script(
                    "return (document.body && document.body.innerText) || '';"
                ) or ""
            except WebDriverException:
                pass
            if chars > 20 or chars == 0 or "不能超过" in body:
                try:
                    fill_image_tags()
                except WebDriverException as exc:
                    log(f"警告：填标签失败：{exc}")
                time.sleep(0.35)
            try:
                if click_tag_or_material_confirm():
                    log("已点击标签确定")
                    time.sleep(0.8)
                    if not tag_modal_open():
                        return
                else:
                    # 点不到时再检查是否已关闭
                    if not tag_modal_open():
                        return
                    time.sleep(0.4)
            except (StaleElementReferenceException, NoSuchElementException, WebDriverException) as exc:
                log(f"警告：点标签确定异常（将重试）：{exc}")
                time.sleep(0.5)
                if not tag_modal_open():
                    return
        if tag_modal_open():
            screenshot(driver, "04_tag_stuck")
            # 不致命：尝试 ESC / 再点一次后继续后续提交流程
            try:
                driver.switch_to.active_element.send_keys(Keys.ESCAPE)
            except WebDriverException:
                pass
            time.sleep(0.5)
            if tag_modal_open():
                raise TimeoutException(
                    f"图片标签弹窗未关闭（字数约 {tag_total_chars()}/20，需 ≤20）"
                )
            log("标签弹窗已关闭（兜底）")

    # 顺序：素材确定 →（可能弹出）标签弹窗 → 标签确定
    if tag_modal_open():
        finish_tag_modal()
    else:
        # 先点素材库确定
        clicked_mat = False
        if confirm_el is not None:
            try:
                if not _is_disabled(confirm_el) and safe_click(driver, confirm_el):
                    clicked_mat = True
                    log("已点击素材弹窗确定（ConfirmDialog）")
                    time.sleep(0.8)
            except WebDriverException:
                pass
        if not clicked_mat:
            if click_tag_or_material_confirm():
                log("已点击素材弹窗确定")
                time.sleep(0.8)
            else:
                # 若标签弹窗已出现，说明素材已确认
                if not tag_modal_open():
                    screenshot(driver, "04_no_confirm")
                    to_default()
                    raise NoSuchElementException("找不到素材弹窗确定按钮 ConfirmDialog")
                log("未点到素材确定，但标签弹窗已出现，继续")
        # 点完后可能进入标签弹窗
        end = time.time() + 15
        while time.time() < end:
            if tag_modal_open():
                finish_tag_modal()
                break
            time.sleep(0.35)

    if tag_modal_open():
        finish_tag_modal()

    to_default()
    log("已确认选用上传图片")


def fill_tag(driver: webdriver.Chrome, product: str) -> None:
    tags = driver.find_elements(By.CSS_SELECTOR, "input.spaui-labels-input-box")
    tag = next((t for t in tags if t.is_displayed()), None)
    if tag is None:
        log("未找到标签输入框，跳过")
        return
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", tag)
    js_click(driver, tag)
    fill_react_value(driver, tag, product)
    tag.send_keys(Keys.ENTER)
    log(f"已添加标签：{product}")
    time.sleep(0.4)


def step_creative(driver: webdriver.Chrome, data: dict, skip_submit: bool) -> None:
    log("步骤4：填写创意、品牌、落地页、图片")
    try:
        driver.switch_to.default_content()
    except WebDriverException:
        pass

    # 若仍停在关键词，再点下一步 / 左侧创意
    if not creative_page_ready(driver):
        if still_on_keywords(driver) or keywords_page_ready(driver):
            log("创意页未就绪，尝试从关键词进入…")
            try:
                click_next(driver)
            except Exception:
                pass
            time.sleep(1.0)
        for xp in (
            '//*[normalize-space(text())="创意内容"]',
            '//*[normalize-space(text())="广告创意"]',
            '//a[contains(.,"创意内容")]',
        ):
            for el in driver.find_elements(By.XPATH, xp):
                try:
                    if el.is_displayed():
                        human_click(driver, el)
                        time.sleep(0.8)
                        break
                except WebDriverException:
                    continue

    find_first(
        driver,
        'input[placeholder="请输入标题"]',
        'input[placeholder="请输入落地页链接"]',
        'input[placeholder*="落地页"]',
        'input.meta-input[placeholder*="标题"]',
        timeout=60,
    )
    time.sleep(0.8)

    add_all_groups(driver)

    n_title = fill_many_inputs(driver, "请输入标题", data["标题"])
    n_desc = fill_many_inputs(driver, "请输入描述", data["描述"])
    log(f"已填入标题 {n_title} 条、描述 {n_desc} 条")

    # 品牌形象下拉
    brand_trigger = driver.find_elements(
        By.CSS_SELECTOR,
        ".selection-single.placeholder, .meta-select .selection-container",
    )
    clicked_brand = False
    for node in brand_trigger:
        try:
            if node.is_displayed() and "品牌形象" in (node.text or ""):
                js_click(driver, node)
                clicked_brand = True
                break
        except WebDriverException:
            continue
    if not clicked_brand:
        brand_nodes = driver.find_elements(By.XPATH, "//*[contains(text(),'请选择一个品牌形象')]")
        if brand_nodes:
            js_click(driver, brand_nodes[0])
            clicked_brand = True
    if clicked_brand:
        time.sleep(0.6)
        items = driver.find_elements(By.CSS_SELECTOR, "li.selection-info")
        target = next(
            (i for i in items if "信为扬" in (i.text or "")),
            items[0] if items else None,
        )
        if target is not None:
            js_click(driver, target)
            log("已选择品牌形象")
        else:
            log("警告：品牌形象下拉无选项")

    landing = find_first(driver, 'input[placeholder="请输入落地页链接"]')
    fill_react_value(driver, landing, data["落地页链接"])
    log(f"已填写落地页：{data['落地页链接']}")

    upload_creative_image(driver, data)
    fill_tag(driver, data["产品名"])

    screenshot(driver, "04_creative")
    if skip_submit:
        log("已跳过提交（--skip-submit）")
        return

    try:
        driver.switch_to.default_content()
    except WebDriverException:
        pass

    # 若标签弹窗仍在，无法点提交
    end = time.time() + 20
    while time.time() < end:
        still_tag = bool(
            driver.execute_script(
                "return ((document.body && document.body.innerText) || '').includes('添加图片标签');"
            )
        )
        if not still_tag:
            break
        time.sleep(0.5)
    if bool(
        driver.execute_script(
            "return ((document.body && document.body.innerText) || '').includes('添加图片标签');"
        )
    ):
        screenshot(driver, "04_submit_blocked_by_tag")
        raise TimeoutException("提交前仍有「添加图片标签」弹窗，请检查标签总字数≤20")

    submit = None
    end = time.time() + 25
    while time.time() < end and submit is None:
        for css in (
            'button[data-hottag="Click.Step.Phoenix.Creative.Submit"]',
            'button[data-hottag*="Creative.Submit"]',
            "div.submit-section button.spaui-button-primary",
        ):
            for el in driver.find_elements(By.CSS_SELECTOR, css):
                try:
                    txt = (el.text or "").strip()
                    # 只要底部「提交」，不要误点「提交广告」
                    if el.is_displayed() and txt == "提交":
                        submit = el
                        break
                except WebDriverException:
                    continue
            if submit is not None:
                break
        if submit is None:
            for el in driver.find_elements(By.XPATH, '//button[normalize-space()="提交"]'):
                try:
                    if el.is_displayed():
                        submit = el
                        break
                except WebDriverException:
                    continue
        time.sleep(0.4)
    if submit is None:
        screenshot(driver, "04_no_submit")
        raise TimeoutException("找不到创意页「提交」按钮")

    log("3 秒后点击提交...")
    time.sleep(3)
    js_click(driver, submit)
    log("已点击底部「提交」，等待确认弹窗…")
    time.sleep(1.0)

    def find_confirm_submit_ad() -> WebElement | None:
        """确认提交弹窗：.modal-footer-right-inner 里的「提交广告」。"""
        for css in (
            "div.modal-footer-right-inner button.spaui-button-primary",
            ".modal-footer-right-inner .spaui-button-primary",
            "div.modal-footer-right-inner button.spaui-button",
        ):
            for el in driver.find_elements(By.CSS_SELECTOR, css):
                try:
                    if el.is_displayed() and "提交广告" in (el.text or ""):
                        return el
                except WebDriverException:
                    continue
        for xp in (
            '//div[contains(@class,"modal-footer-right-inner")]//button[normalize-space()="提交广告"]',
            '//button[normalize-space()="提交广告"]',
        ):
            for el in driver.find_elements(By.XPATH, xp):
                try:
                    if el.is_displayed():
                        return el
                except WebDriverException:
                    continue
        return None

    # 第二步：确认提交弹窗 → 提交广告
    confirm_submit = None
    end = time.time() + 35
    while time.time() < end:
        confirm_submit = find_confirm_submit_ad()
        if confirm_submit is not None:
            break
        modal = bool(
            driver.execute_script(
                """
                const t = (document.body && document.body.innerText) || '';
                return t.includes('确认提交') || !!document.querySelector('.modal-footer-right-inner');
                """
            )
        )
        if not modal:
            ok = bool(
                driver.execute_script(
                    """
                    const t = (document.body && document.body.innerText) || '';
                    return t.includes('提交成功') || t.includes('创建成功')
                        || location.href.includes('admanage');
                    """
                )
            )
            if ok:
                log("未出现确认弹窗，已判定提交完成")
                screenshot(driver, "05_submitted")
                return
        time.sleep(0.4)

    if confirm_submit is None:
        screenshot(driver, "05_no_confirm_submit")
        raise TimeoutException("找不到确认弹窗「提交广告」按钮（.modal-footer-right-inner）")

    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", confirm_submit)
    time.sleep(0.2)
    try:
        confirm_submit.click()
    except WebDriverException:
        js_click(driver, confirm_submit)
    log("已点击确认弹窗「提交广告」")
    time.sleep(2.0)

    # 等弹窗关掉；若还在则再点一次
    end = time.time() + 40
    while time.time() < end:
        still_btn = find_confirm_submit_ad()
        still_modal = bool(
            driver.execute_script(
                """
                const t = (document.body && document.body.innerText) || '';
                return t.includes('确认提交') && !!document.querySelector('.modal-footer-right-inner');
                """
            )
        )
        if still_btn is None and not still_modal:
            break
        if still_btn is not None:
            try:
                js_click(driver, still_btn)
                log("再次点击「提交广告」")
                time.sleep(1.2)
            except WebDriverException:
                pass
        time.sleep(0.5)

    screenshot(driver, "05_submitted")
    log("已完成提交确认")


def run_one(driver: webdriver.Chrome, data: dict, skip_submit: bool) -> None:
    log("=" * 60)
    log(f"开始上线：{data['产品名']} / {data['计划']}")
    if not data["落地页链接"]:
        raise RuntimeError(f"{data['产品名']} 没有落地页链接")
    if not data["关键词"]:
        raise RuntimeError(f"{data['产品名']} 没有关键词，请先填写 词包管理.xlsx")
    if not data["出价"]:
        raise RuntimeError(f"{data['产品名']} 没有出价")

    old_plan = data["计划"]
    final_plan = step_campaign(driver, data["计划"]) or data["计划"]
    if final_plan != old_plan:
        data["计划"] = final_plan
        try:
            written = update_config_plan(
                CONFIG_XLSX, data["产品名"], final_plan, pid_csv=PID_CSV
            )
            if written:
                if written.get("落地页链接"):
                    data["落地页链接"] = written["落地页链接"]
                log(
                    f"已追加到 config.xlsx：{final_plan}（保留原 {old_plan}），"
                    f"新PID={written.get('新PID')}，落地页已换 channel"
                )
            else:
                log(f"计划名已变更未写入表（可能已存在同名行）：{final_plan}")
        except PermissionError as exc:
            log(f"警告：写回 config.xlsx 失败（请关闭 Excel 中的 config.xlsx）：{exc}")
        except Exception as exc:
            log(f"警告：写回 config.xlsx / PID 失败：{exc}")

    step_adgroup(driver, data["计划"], data["出价"])
    step_keywords(driver, data["关键词"])
    step_creative(driver, data, skip_submit=skip_submit)
    log(f"完成：{data['产品名']} / {data['计划']}")
    # 下一个产品前稍等，避免提交跳转未完成
    time.sleep(1.5)


def preview(data: dict) -> None:
    print("-" * 50)
    print(f"产品名　：{data['产品名']}")
    print(f"计划名　：{data['计划']}")
    print(f"出价　　：{data['出价']}")
    print(f"落地页　：{data['落地页链接']}")
    print(
        f"关键词　：{len(data['关键词'])} 个 → "
        f"{', '.join(data['关键词'][:8])}{'...' if len(data['关键词']) > 8 else ''}"
    )
    print(f"标题　　：{len(data['标题'])} 条")
    print(f"描述　　：{len(data['描述'])} 条")
    print(f"图片　　：{data['图片'][0].name if data['图片'] else '未找到'}")
    if data["标题"]:
        print(f"标题样例：{data['标题'][0]}")
    if data["描述"]:
        print(f"描述样例：{data['描述'][0][:40]}")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="腾讯营销搜索广告全流程上线",
        epilog=(
            "示例：\n"
            "  python tencent_ads_auto.py --product steam --dry-run\n"
            "  python tencent_ads_auto.py --product 搜狗拼音输入法 --bid 1 --skip-submit\n"
            "词包管理.xlsx 的关键词列支持 JSON 数组：\n"
            '  ["steam最新版下载","steam电脑版下载",...]\n'
            "浏览器使用本地 chromedriver.exe。"
        ),
        formatter_class=argparse.RawTextHelpFormatter,
    )
    parser.add_argument("--product", action="append", default=[], help="要上线的产品名，可重复")
    parser.add_argument("--bid", default="1", help="默认 CPC 出价，config/词包没有出价时使用")
    parser.add_argument("--keywords", default="", help="覆盖词包：支持 JSON 数组或逗号分隔")
    parser.add_argument("--dry-run", action="store_true", help="只核对数据，不打开浏览器")
    parser.add_argument("--skip-submit", action="store_true", help="填完创意后不点提交")
    parser.add_argument("--login-timeout", type=int, default=300, help="扫码登录等待秒数")
    return parser.parse_args()


def resolve_products(args: argparse.Namespace, config_rows: list[dict]) -> list[str]:
    names = list(args.product)
    if not names:
        # 首轮只跑启用且上线次数为 0 的产品
        names = load_product_list(
            PRODUCT_XLSX, status_filter="启用", max_upload_count=0
        )
    if not names:
        raise SystemExit(
            "请用 --product 指定产品，或在产品库启用产品并确认上线次数为 0。\n"
            "例如：python tencent_ads_auto.py --product 搜狗拼音输入法 --dry-run"
        )
    return names


def main() -> int:
    args = parse_args()
    sys.stdout.reconfigure(encoding="utf-8")

    log("读取配置表 / 词包 / 创意 / 图片")
    try:
        n_flush = flush_pending_product_status(PRODUCT_XLSX)
        if n_flush:
            log(f"已补写产品名表待处理状态 {n_flush} 条（此前 Excel 占用未能写入）")
    except Exception as exc:
        log(f"警告：补写产品名表状态失败：{exc}")
    config_rows = load_config(CONFIG_XLSX)
    keyword_book = load_keywords(KEYWORD_XLSX)
    creatives = load_creatives(CREATIVES_CSV)
    names = resolve_products(args, config_rows)

    jobs = []
    for name in names:
        try:
            had_kw = bool((_lookup_ci(keyword_book, name) or {}).get("关键词"))
            words = ensure_product_keywords(
                name, keyword_book, KEYWORD_XLSX, KEYWORD_TEMPLATE
            )
            if words and not had_kw:
                log(
                    f"词包缺失，已按模板为「{name}」生成 {len(words)} 个关键词，"
                    f"并写入 词包管理.xlsx"
                )

            creatives = ensure_product_creatives(name, creatives)

            data = merge_product(
                name,
                config_rows,
                keyword_book,
                creatives,
                IMAGE_DIR,
                default_bid=args.bid,
            )
            if not data.get("图片"):
                data["图片"] = ensure_product_images(name, IMAGE_DIR)
            if args.keywords:
                data["关键词"] = split_keywords(args.keywords)
            else:
                words, dup_n = dedupe_keywords(data.get("关键词") or [])
                data["关键词"] = words
                if dup_n:
                    log(f"{name} 关键词去重：删除多余 {dup_n} 个，保留 {len(words)} 个")
            preview(data)
            if not data["关键词"]:
                similar = [
                    k for k in keyword_book.keys()
                    if k != "__default__" and (name in k or k in name)
                ]
                hint = f"；词包里相近名称：{', '.join(similar)}" if similar else ""
                log(f"跳过 {name}：没有关键词。请在词包管理.xlsx 补全{hint}")
                continue
            if not data["落地页链接"]:
                log(f"跳过 {name}：没有落地页链接")
                continue
            if not data["图片"]:
                log(f"警告：{name} 没有匹配到图片，仍会继续（上传步骤会跳过）")
            jobs.append(data)
        except Exception as exc:
            log(f"跳过 {name}：{exc}")

    if not jobs:
        log("没有可上线的产品")
        return 1
    if args.dry_run:
        log(f"dry-run 完成，共 {len(jobs)} 个产品")
        return 0

    LOG_DIR.mkdir(parents=True, exist_ok=True)
    driver = create_driver()
    try:
        ensure_login(driver, args.login_timeout)
        wait_manage_ready(driver)
        failed = 0
        for data in jobs:
            try:
                run_one(driver, data, skip_submit=args.skip_submit)
                if not args.skip_submit:
                    try:
                        changed, new_count = record_product_round_success(
                            PRODUCT_XLSX, data["产品名"], data.get("计划") or ""
                        )
                        if changed:
                            log(
                                f"产品上线次数已更新：{data['产品名']} "
                                f"上线次数={new_count}"
                            )
                    except PermissionError as exc:
                        log(
                            f"警告：更新产品名表失败（请关闭 Excel 中的 产品名.xlsx）：{exc}"
                        )
                    except Exception as exc:
                        log(f"警告：更新产品名表状态失败：{exc}")
            except Exception as exc:
                failed += 1
                log(f"{data['产品名']} 失败：{exc}")
                screenshot(driver, f"error_{data['产品名']}")
                # 单品失败不中断整批，继续下一个
                try:
                    driver.switch_to.default_content()
                except WebDriverException:
                    pass
                continue
        if failed:
            log(f"本批完成，失败 {failed}/{len(jobs)} 个")
            return 1
    finally:
        driver.quit()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
