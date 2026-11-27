import argparse
from collections import Counter
from datetime import date, datetime, time
from decimal import Decimal, InvalidOperation, ROUND_CEILING, ROUND_HALF_UP
import json
from pathlib import Path
import re
import sqlite3
from tempfile import NamedTemporaryFile
import tkinter as tk
from tkinter import simpledialog, ttk

from openpyxl import load_workbook
from playwright.sync_api import Error, expect, sync_playwright


URL = "https://platform.dachser.com/"
MENU = '//*[@id="app"]/div/div/header/div/div[2]/div/div[1]/button'
NEW_ORDER = '//*[@id="v-menu-v-7"]/div/div/div[1]/div/div'
FIELDS = {
    "name": "Name",
    "country": "Country",
    "street + no.": "Street + No.|Street and house number|Street and number|Street",
    "postcode": "Postcode|Postal code|ZIP code|ZIP",
    "city": "City|Town",
    "quantity": "Quantity",
    "packaging": "Packaging",
    "length": "Length",
    "width": "Width",
    "height": "Height",
    "weight": "Weight (line)|Weight",
    "nature of goods": "Nature of goods",
    "goods value": "Goods value|Value of goods",
    "collection date": "Collection date|Pickup date|Pick-up date|Date",
    "product": "Product",
    "delivery option": "Delivery option|Delivery options",
    "contact name": "Contact name|Contact person",
    "phone number": "Phone number|Phone|Telephone",
    "incoterms": "Incoterms®|Incoterms|Incoterm|Terms of delivery",
    "order references": "Order number|Order reference|Customer order number|Customer reference",
}
OPTIONS = {
    "de": r"DE|(?:Germany|Deutschland)(?:\s*\(DE\))?|DE\s*[-–]\s*(?:Germany|Deutschland)",
    "pl": r"PL|(?:Poland|Polen)(?:\s*\(PL\))?|PL\s*[-–]\s*(?:Poland|Polen)",
    "es": r"ES|(?:Spain|España|Spanien)(?:\s*\(ES\))?|ES\s*[-–]\s*(?:Spain|España|Spanien)",
    "box": r"Box|Box\s*\([^)]*\)",
    "dap": r"DAP(?:\s*[-–:].+|\s*\(.+\))?",
}
CHOICES = {"country", "packaging", "product", "delivery option", "incoterms"}
COUNTRY_NAMES = {"de": ("Germany", "Deutschland"), "pl": ("Poland", "Polen"),
                 "es": ("Spain", "España", "Spanien")}
MONTHS = (
    "January|Januar", "February|Februar", "March|März", "April", "May|Mai",
    "June|Juni", "July|Juli", "August", "September", "October|Oktober",
    "November", "December|Dezember",
)
STATUS_HEADER = "处理状态"
SUCCESS = "已成功"
COLLECTION_TIMES = ("from", "to")
TARGOFLEX_SKIPPED_FIELDS = {"delivery option", "contact name", "phone number"}
DANGEROUS_GOODS_FIELDS = {
    "no. of packages", "un number", "dangerous goods packaging", "gross mass",
    "environmentally hazardous",
}


def order_fields(values):
    if values["product"].casefold() == "targoflex":
        return [field for field in FIELDS if field not in TARGOFLEX_SKIPPED_FIELDS]
    return list(FIELDS)


def cell_text(cell, field):
    value = cell.value
    if value is None:
        return ""
    if isinstance(value, (date, datetime)):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, time):
        return value.isoformat()
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if field in {"postcode", "phone number", "order references"}:
            if re.fullmatch("0+", cell.number_format):
                return str(int(value)).zfill(len(cell.number_format))
        return format(value, ".15g") if isinstance(value, float) else str(value)
    return str(value).strip()


def read_orders(path, sheet_name):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook[sheet_name] if sheet_name else workbook.active
        rows = iter(sheet.iter_rows())
        headers = [str(cell.value or "").strip().casefold() for cell in next(rows, ())]
        missing = FIELDS.keys() - set(headers)
        duplicates = [field for field, count in Counter(headers).items() if field and count > 1]
        if missing or duplicates:
            raise ValueError(f"缺少列 {sorted(missing)}，重复列 {duplicates}")
        orders = []
        seen = set()
        for number, row in enumerate(rows, start=2):
            if STATUS_HEADER in headers and row[headers.index(STATUS_HEADER)].value == SUCCESS:
                continue
            if not any(cell.value is not None for cell in row):
                continue
            values = {field: cell_text(row[headers.index(field)], field) for field in FIELDS}
            dangerous = {field: cell_text(row[index], field)
                         for index, field in enumerate(headers) if field in DANGEROUS_GOODS_FIELDS}
            if any(dangerous.values()):
                if any(not dangerous.get(field) for field in DANGEROUS_GOODS_FIELDS):
                    raise ValueError(f"Excel 第 {number} 行的危险品资料不完整")
                if not re.fullmatch(r"\d{4}", dangerous["un number"]):
                    raise ValueError(f"Excel 第 {number} 行的 UN number 需要四位数字")
                if not re.fullmatch(r"[1-9]\d*", dangerous["no. of packages"]):
                    raise ValueError(f"Excel 第 {number} 行的危险品件数无效")
                if dangerous["environmentally hazardous"].casefold() not in {"yes", "no"}:
                    raise ValueError(f"Excel 第 {number} 行的 Environmentally hazardous 需要 Yes 或 No")
                try:
                    mass = Decimal(dangerous["gross mass"].replace(",", "."))
                    if not mass.is_finite() or mass <= 0:
                        raise InvalidOperation
                except InvalidOperation as error:
                    raise ValueError(f"Excel 第 {number} 行的危险品毛重无效") from error
                dangerous["gross mass"] = format(mass.to_integral_value(rounding=ROUND_CEILING), "f")
                values.update(dangerous)
            for field in COLLECTION_TIMES:
                if field in headers:
                    value = cell_text(row[headers.index(field)], field)
                    if value:
                        try:
                            parsed = time.fromisoformat(value)
                            if parsed.second or parsed.microsecond or parsed.tzinfo:
                                raise ValueError
                            values[field] = parsed.strftime("%H:%M")
                        except ValueError as error:
                            raise ValueError(f"Excel 第 {number} 行 {field} 不是有效的小时和分钟") from error
            if any(field in values for field in COLLECTION_TIMES):
                if not all(field in values for field in COLLECTION_TIMES):
                    raise ValueError(f"Excel 第 {number} 行需要同时提供 from 和 to")
                if not values["collection date"] or values["from"] >= values["to"]:
                    raise ValueError(f"Excel 第 {number} 行需要取货日期，且 from 必须早于 to")
            required = list(FIELDS)[:12] + ["order references"]
            empty = [FIELDS[field].split("|")[0] for field in required if not values[field]]
            if empty:
                raise ValueError(f"Excel 第 {number} 行缺少字段 {', '.join(empty)}")
            reference = values["order references"]
            if reference.casefold() in seen:
                raise ValueError(f"Excel 第 {number} 行的订单参考号重复")
            seen.add(reference.casefold())
            orders.append((number, values))
        return orders
    finally:
        workbook.close()


def write_status(path, sheet_name, row=None, reference=None):
    while True:
        try:
            update_status(path, sheet_name, row, reference)
            return
        except PermissionError:
            review_notice("无法写入 Excel。请关闭 Excel 或 WPS 中打开的 dachser.xlsx，再点「确定」重试写入。")


def update_status(path, sheet_name, row, reference):
    workbook = load_workbook(path)
    temporary = None
    try:
        sheet = workbook[sheet_name] if sheet_name else workbook.active
        headers = [str(cell.value or "").strip().casefold() for cell in sheet[1]]
        column = headers.index(STATUS_HEADER) + 1 if STATUS_HEADER in headers else sheet.max_column + 1
        if column <= sheet.max_column and any(headers[column:]):
            raise ValueError("请将「处理状态」列移到最后一列。")
        if row is None and STATUS_HEADER in headers:
            return
        sheet.cell(1, column, STATUS_HEADER)
        if row is not None:
            reference_cell = sheet.cell(row, headers.index("order references") + 1)
            if cell_text(reference_cell, "order references").casefold() != reference:
                raise ValueError("Excel 行对应的参考号已变化，请重新打开脚本核对。")
            sheet.cell(row, column, SUCCESS)
        with NamedTemporaryFile(dir=path.parent, suffix=".xlsx", delete=False) as file:
            temporary = Path(file.name)
        workbook.save(temporary)
        temporary.replace(path)
    finally:
        workbook.close()
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def label_pattern(field):
    names = "|".join(re.escape(name) for name in FIELDS[field].split("|"))
    return re.compile(rf"^\s*(?:{names})\s*\*?\s*$", re.I)


def goods_value_region(scope):
    title = scope.get_by_text(re.compile(r"^\s*Goods value\s*:?\s*$", re.I)).filter(visible=True)
    title.wait_for(state="visible", timeout=5000)
    for depth in range(1, 7):
        region = title.locator("xpath=" + "/".join([".."] * depth))
        currency = region.locator('input[role="combobox"]').filter(visible=True)
        amount = region.locator('input[type="text"]:not([role="combobox"])').filter(visible=True)
        if currency.count() == 1 and amount.count() == 1:
            return amount, currency
        if currency.count() > 1 or amount.count() > 1:
            break
    raise ValueError("Goods value 区域没有唯一的金额框和 Currency 下拉框")


def find_control(scope, field):
    label = label_pattern(field)
    if field == "phone number":
        phone = scope.locator(".dfe-phone-input").filter(
            has=scope.locator('label[for="form-telephone"]').filter(has_text=label)
        ).locator('input[type="tel"]').filter(visible=True)
        phone.wait_for(state="visible", timeout=5000)
        return phone
    if field == "goods value":
        amount, _ = goods_value_region(scope)
        return amount
    associated = scope.locator("label[for]").filter(has_text=label, visible=True)
    if associated.count() == 1:
        identifier = associated.get_attribute("for")
        control = scope.locator(f'input[id={json.dumps(identifier)}], select[id={json.dumps(identifier)}], textarea[id={json.dumps(identifier)}]').filter(visible=True)
        if control.count() == 1:
            return control
    editable = 'input:not([type=hidden]):not([type=checkbox]), textarea, select, [role=combobox]'
    if field in CHOICES or field == "collection date":
        editable += ', button[aria-haspopup], [aria-haspopup=listbox], [aria-haspopup=dialog]'
    labelled = scope.get_by_label(label).and_(scope.locator(editable)).filter(visible=True)
    if labelled.count() == 1:
        return labelled
    titles = scope.get_by_text(label).filter(visible=True)
    candidates = []
    for title in titles.all():
        for depth in range(1, 4):
            parent = title.locator("xpath=" + "/".join([".."] * depth))
            controls = parent.locator(editable).filter(visible=True)
            inputs = controls.locator("xpath=self::input | self::textarea | self::select")
            if inputs.count() == 1:
                candidates.append(inputs)
                break
            if controls.count() == 1:
                candidates.append(controls)
                break
    if len(candidates) == 1:
        return candidates[0]
    raise ValueError("未找到唯一匹配的控件")


def shown_option(page, pattern):
    option = page.get_by_role("option", name=pattern).filter(visible=True)
    if option.count():
        return option
    return page.locator('[role=listbox], .v-overlay--active .v-list').get_by_text(pattern).filter(visible=True)


def select_currency(page):
    pattern = re.compile(r"^\s*EUR(?:\s*[-–]\s*Euro)?\s*$", re.I)
    _, currency = goods_value_region(page)
    if pattern.fullmatch(currency.input_value()):
        return currency.input_value().strip()
    wrapper = currency.locator("xpath=ancestor::div[contains(concat(' ',normalize-space(@class),' '),' v-field ')][1]")
    if wrapper.count() == 1:
        wrapper.evaluate("(element) => element.scrollIntoView({block: 'center', inline: 'nearest'})")
        wrapper.click(timeout=3500)
    else:
        currency.press("ArrowDown", timeout=3500)
    option = shown_option(page, pattern)
    option.click(timeout=4000)
    option.wait_for(state="hidden", timeout=4000)
    try:
        expect(currency).to_have_value(pattern, timeout=4000)
    except AssertionError as error:
        raise ValueError("下拉框关闭后未能读回 EUR") from error
    return currency.input_value().strip()


def select_collection_date(page, control, value):
    try:
        target = date.fromisoformat(value)
    except ValueError:
        target = datetime.strptime(value, "%d.%m.%Y").date()
    wrapper = control.locator("xpath=ancestor::*[contains(concat(' ',normalize-space(@class),' '),' v-field ')][1]")
    icon = wrapper.locator(".v-field__append-inner")
    (icon if icon.count() == 1 else control).click()
    calendar = page.locator('.v-date-picker').filter(visible=True)
    calendar.wait_for(state="visible", timeout=3500)
    iso = target.isoformat()
    full_date = re.compile(rf"(?:{re.escape(iso)}|(?:{MONTHS[target.month-1]})\s+{target.day}(?:st|nd|rd|th)?[,]?\s+{target.year}|{target.day}\.?\s+(?:{MONTHS[target.month-1]})\s+{target.year})", re.I)
    enabled = ':not([disabled]):not([aria-disabled=true])'
    for _ in range(25):
        exact = calendar.locator(f'[data-date="{iso}"]{enabled}')
        if exact.count() == 1:
            exact.click()
            return
        accessible = calendar.get_by_role("button", name=full_date)
        if accessible.count() == 1 and accessible.is_enabled():
            accessible.click()
            return
        month_control = calendar.get_by_role("button", name="Select month", exact=True)
        year_control = calendar.get_by_role("button", name="Select year", exact=True)
        month = month_control.inner_text(timeout=2000).strip().rstrip(".").casefold()
        year = int(year_control.inner_text(timeout=2000).strip())
        indices = [i for i, names in enumerate(MONTHS, 1)
                   if any(name.casefold() == month or name.casefold()[:3] == month for name in names.split("|"))]
        if len(indices) != 1 or (year, indices[0]) == (target.year, target.month):
            raise ValueError("目标日期不可选，或无法识别当前日历月份")
        forward = (target.year, target.month) > (year, indices[0])
        expression = r"next month|nächster monat|next" if forward else r"previous month|vorheriger monat|previous"
        calendar.get_by_role("button", name=re.compile(rf"^(?:{expression})$", re.I)).click(timeout=2500)
    raise ValueError("未到达目标月份")


def whole_kg(value):
    try:
        weight = Decimal(value.strip().replace(",", "."))
        if not weight.is_finite() or weight <= 0:
            raise ValueError("重量必须是正数")
        rounded = weight.quantize(Decimal("1"), rounding=ROUND_HALF_UP)
        if rounded == 0:
            raise ValueError("重量四舍五入后为 0 kg，请人工核对")
        return str(rounded)
    except InvalidOperation as error:
        raise ValueError("重量不是有效的公斤数") from error


def set_field(page, scope, field, value):
    control = find_control(scope, field)
    if field == "weight":
        value = whole_kg(value)
    if field == "collection date":
        select_collection_date(page, control, value)
        return
    value_pattern = OPTIONS.get(value.casefold(), re.escape(value))
    pattern = re.compile(rf"^\s*(?:{value_pattern})\s*$", re.I)
    if control.evaluate("(el) => el.tagName") == "SELECT":
        choices = [item for item in control.locator("option").all() if pattern.fullmatch(item.inner_text())]
        if len(choices) != 1:
            raise ValueError("下拉选项未唯一匹配")
        control.select_option(value=choices[0].get_attribute("value") or choices[0].inner_text())
        return
    if field in CHOICES:
        control.wait_for(state="visible")
        wrapper = control.locator("xpath=ancestor::*[contains(concat(' ',normalize-space(@class),' '),' v-select ')][1]")
        trigger = control
        if wrapper.count():
            trigger = wrapper.locator(".v-field")
            identifier = control.get_attribute("id")
            if identifier:
                page.wait_for_function("(id) => { const input = document.getElementById(id); return input && !input.disabled; }",
                                       arg=identifier, timeout=8000)
        if field == "packaging" and control.evaluate("(el) => el.tagName === 'INPUT' && !el.readOnly"):
            control.fill(value)
        else:
            trigger.click()
        if field == "incoterms":
            pattern = re.compile(rf"^\s*{re.escape(value)}(?:\s*[-–:].*)?$", re.I)
        option = shown_option(page, pattern)
        if not option.count() and control.evaluate("(el) => el.tagName === 'INPUT' && !el.readOnly"):
            terms = COUNTRY_NAMES.get(value.casefold(), ()) if field == "country" else ()
            for term in (*terms, value):
                control.fill(term)
                try:
                    shown_option(page, pattern).click(timeout=1800)
                    return
                except Error:
                    continue
        shown_option(page, pattern).click(timeout=3500)
        return
    if control.get_attribute("type") == "date":
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", value):
            value = datetime.strptime(value, "%d.%m.%Y").date().isoformat()
    control.fill(value)
    control.press("Tab")
    if field in {"length", "goods value", "weight"}:
        actual = re.sub(r"[\s\u00a0]", "", control.input_value())
        formats = (
            (r"\d+(?:\.\d+)?", actual),
            (r"(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?", actual.replace(",", "")),
            (r"(?:\d+|\d{1,3}(?:\.\d{3})+)(?:,\d+)?", actual.replace(".", "").replace(",", ".")),
        )
        if not any(re.fullmatch(pattern, actual) and float(normalized) == float(value)
                   for pattern, normalized in formats):
            raise ValueError("网页未保留表格数值")


def confirm_field(field, value, filled):
    window = tk.Tk()
    window.title("DACHSER · 核对字段")
    window.attributes("-topmost", True)
    window.resizable(False, False)
    accepted = False
    label = FIELDS[field].split("|")[0]
    message = f"{label}\nExcel 值：{value}"
    if field == "weight":
        try:
            message += f" → 填写 {whole_kg(value)} kg"
        except ValueError:
            message += " → 请人工核对重量"
    if field == "country" and value.casefold() in COUNTRY_NAMES:
        message += f" → {COUNTRY_NAMES[value.casefold()][0]}"
    message += "\n\n请核对网页上的填写结果。" if filled else "\n\n自动填写未完成。可在网页手动填写后确认。"
    ttk.Label(window, text=message, padding=18, wraplength=420).pack()
    buttons = ttk.Frame(window, padding=(12, 0, 12, 12))
    buttons.pack()

    def accept():
        nonlocal accepted
        accepted = True
        window.destroy()

    ttk.Button(buttons, text="对", command=accept).pack(side="left", padx=6)
    ttk.Button(buttons, text="不对", command=window.destroy).pack(side="left", padx=6)
    window.mainloop()
    if not accepted:
        print(f"已暂停在 {label}。请在聊天里告诉我网页实际显示和你期望的填写方式。", flush=True)
        review_notice(f"已暂停在 {label}。请在聊天里告诉我实际显示和期望的填写方式。\n点「确定」结束本次预览。")
        raise KeyboardInterrupt


def review_notice(message):
    window = tk.Tk()
    window.title("DACHSER · 单票预览")
    window.attributes("-topmost", True)
    window.resizable(False, False)
    continued = False
    ttk.Label(window, text=message, padding=18, wraplength=420).pack()

    def accept():
        nonlocal continued
        continued = True
        window.destroy()

    ttk.Button(window, text="确定", command=accept).pack(pady=(0, 12))
    window.mainloop()
    if not continued:
        raise KeyboardInterrupt


def fill_fields(page, scope, values, fields, step_review):
    for field in fields:
        if not values[field]:
            continue
        try:
            set_field(page, scope, field, values[field])
            filled = True
        except (Error, ValueError) as error:
            filled = False
            print(f"{FIELDS[field].split('|')[0]} 自动填写失败：{error}", flush=True)
            if getattr(page, "dachser_guided_preview", False):
                guide_preview(page, field, f"请在网页演示怎么填写 {FIELDS[field].split('|')[0]}。演示完成后点「确定」，脚本会记录点击并继续预览。")
                continue
            if step_review:
                confirm_field(field, values[field], filled)
                continue
            print(f"请在网页填写 {FIELDS[field].split('|')[0]} = {values[field]}。")
            print(f"定位或填写未完成（{type(error).__name__}）。")
            manual_value = values[field]
            if field == "weight":
                try:
                    manual_value = f"{whole_kg(manual_value)} kg"
                except ValueError:
                    review_notice("请核对重量并在网页填写正确的整数公斤，然后点「确定」。")
                    continue
            review_notice(f"请在网页手动填写 {FIELDS[field].split('|')[0]} = {manual_value}，然后点「确定」。")
        if step_review:
            confirm_field(field, values[field], filled)


def guide_preview(page, field, message):
    page.evaluate("""() => {
        window.dachserGuideClicks = [];
        if (window.dachserGuideInstalled) return;
        window.dachserGuideInstalled = true;
        document.addEventListener('click', event => {
            const el = event.target.closest('input, button, [role=option], [role=radio], tr, label');
            if (!el || window.dachserGuideClicks.length >= 40) return;
            const row = el.closest('tr');
            window.dachserGuideClicks.push({
                tag: el.tagName, type: el.getAttribute('type'), role: el.getAttribute('role'),
                label: el.getAttribute('aria-label'), id: el.id,
                option: el.matches('[role=option]') ? el.innerText.trim() : null,
                row: row ? row.innerText.trim().slice(0, 400) : null
            });
        }, true);
    }""")
    review_notice(message + "\n点右上角关闭可结束整票预览。")
    clicks = page.evaluate("() => window.dachserGuideClicks")
    print(f"演示记录 {field}: {json.dumps(clicks, ensure_ascii=False)}", flush=True)
    if not clicks:
        review_notice("这一步还没记录到网页点击。请先在 Edge 演示，再点「确定」。")
        clicks = page.evaluate("() => window.dachserGuideClicks")
        print(f"补充演示记录 {field}: {json.dumps(clicks, ensure_ascii=False)}", flush=True)


def order_form(page):
    return page.get_by_role("button", name="Check and save", exact=True).filter(visible=True)


def continue_notice(message, step_review):
    review_notice(message + " 完成后点「确定」。")


def ask_decision(message):
    window = tk.Tk()
    window.withdraw()
    window.attributes("-topmost", True)
    try:
        answer = simpledialog.askstring("DACHSER · 需要核对", message, parent=window)
        return (answer or "").strip().upper()
    finally:
        window.destroy()


def inspect_controls(page, output):
    stages = (
        ("form", "请打开 New transport order，并展开货值所在区块。保持下拉框关闭，然后点「确定」。"),
        ("currency", "请只打开币种下拉框，保持选项展开，再点「确定」。"),
        ("date", "请关闭币种下拉框，打开 Collection date 日历，保持日历展开，再点「确定」。"),
        ("product", "请关闭日历，打开 Product 下拉框，保持选项展开，再点「确定」。"),
        ("incoterms", "请关闭 Product 下拉框，打开 Incoterms 下拉框，保持选项展开，再点「确定」。"),
    )
    snapshots = {}
    for stage, message in stages:
        review_notice(message)
        snapshots[stage] = page.evaluate("""() => {
            const visible = el => Boolean(el.getClientRects().length);
            const info = el => ({
                tag: el.tagName, id: el.id, class: el.className, role: el.getAttribute('role'),
                name: el.getAttribute('name'), type: el.getAttribute('type'),
                label: el.getAttribute('aria-label'), labelledBy: el.getAttribute('aria-labelledby'),
                placeholder: el.getAttribute('placeholder'), readOnly: el.readOnly || false,
                disabled: el.disabled || el.getAttribute('aria-disabled') === 'true',
                date: el.getAttribute('data-date'), for: el.getAttribute('for')
            });
            return {
                controls: [...document.querySelectorAll('input, select, textarea, label, [role=combobox], [aria-haspopup]')]
                    .filter(visible).map(el => ({
                        ...info(el),
                        text: el.tagName === 'LABEL' ? el.innerText.trim() : undefined,
                        parents: [el.parentElement, el.parentElement?.parentElement,
                            el.parentElement?.parentElement?.parentElement].filter(Boolean).map(info)
                    })),
                overlays: [...document.querySelectorAll(
                    '.v-overlay--active [role=option], .v-overlay--active .v-list-item, .v-date-picker button, [role=listbox] [role=option], [role=grid] button'
                )].filter(visible).slice(0, 100).map(el => ({...info(el), text: el.innerText.trim()})),
                headings: [...document.querySelectorAll('h1,h2,h3,h4,legend')].filter(visible).map(el => el.innerText.trim())
            };
        }""")
        output.write_text(json.dumps(snapshots, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"诊断已记录：{stage}", flush=True)
    review_notice("已采集控件结构。点击「确定」结束诊断。")


def inspect_two_fields(page, output, collection_window=False, custom_stages=None):
    page.evaluate("""() => {
        window.dachserFieldFocus = null;
        document.addEventListener('focusin', event => {
            if (event.target.matches('input, textarea')) window.dachserFieldFocus = event.target;
        }, true);
        if (window.dachserCollectionWindow) {
            document.addEventListener('click', event => {
                const control = event.target.closest('input, button, label, [role=radio], [role=combobox], [role=option]');
                if (control) window.dachserFieldFocus = control;
            }, true);
        }
    }""")
    snapshots = {}
    stages = (
        ("goods value", "请在网页展开货值区域，点一下 Goods value 的金额输入框，然后回到此弹窗点「确定」。"),
        ("phone number", "请在网页完成必要的地址、日期和产品选择，再选 Phone delivery booking。电话号码框出现后，点一下该输入框，然后回到此弹窗点「确定」。"),
    )
    if collection_window:
        stages = (
            ("from", "请演示 O 列 from 的填写过程。完成后再点一下对应控件，然后回这里点「确定」。"),
            ("to", "请演示 P 列 to 的填写过程。完成后再点一下对应控件，然后回这里点「确定」。"),
        )
    for field, message in custom_stages or stages:
        while True:
            page.evaluate("() => { window.dachserFieldFocus = null; }")
            review_notice(message)
            result = page.evaluate("""() => {
                const input = window.dachserFieldFocus;
                if (!input?.isConnected) return null;
                const attrs = el => Object.fromEntries(
                    [...el.attributes]
                        .filter(attr => /^(id|class|role|name|type|placeholder|for|data-testid|aria-(label|labelledby|controls|haspopup))$/.test(attr.name))
                        .map(attr => [attr.name, attr.value])
                );
                const parents = [];
                for (let el = input.parentElement; el && parents.length < 7; el = el.parentElement) {
                    parents.push({
                        container: attrs(el),
                        labels: [...el.querySelectorAll('label')].slice(0, 12).map(label => ({
                            ...attrs(label), text: label.innerText.trim()
                        })),
                        controls: [...el.querySelectorAll('input, select, [role=combobox]')].slice(0, 12).map(attrs),
                        text: [...el.querySelectorAll('legend, h2, h3, h4, .v-label')].slice(0, 12).map(node => node.innerText.trim())
                    });
                }
                return {input: attrs(input), parents};
            }""")
            if result is not None:
                break
            review_notice("没有记录到网页输入框。请先点击网页上的输入框，再返回弹窗。")
        snapshots[field] = result
        output.write_text(json.dumps(snapshots, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"已记录控件：{field}", flush=True)
    review_notice("两列对应的控件均已记录。点「确定」结束。")


def open_order(page, step_review):
    save = order_form(page)
    if not step_review and not save.count():
        try:
            page.locator("xpath=" + MENU).click(timeout=3500)
            item = page.locator("xpath=" + NEW_ORDER).filter(visible=True)
            named = page.get_by_text("New transport order", exact=True).filter(visible=True)
            (named if named.count() == 1 else item).click(timeout=3500)
        except Error:
            continue_notice("请在网页手动打开 New transport order。", step_review)
    while True:
        try:
            save.wait_for(state="visible", timeout=8000)
            break
        except Error:
            if not step_review or page.is_closed():
                raise
            continue_notice("网页还未显示 Check and save。请登录并打开 New transport order。", True)
    return save


def fill_consignee(page, values, step_review):
    dialogs = page.get_by_role("dialog").filter(visible=True)
    initial_dialogs = dialogs.count()
    new_address = page.get_by_role("button", name="New address", exact=True).filter(visible=True)
    try:
        find_control(dialogs.last if initial_dialogs else page, "name")
    except ValueError:
        try:
            new_address.click(timeout=4000)
        except Error:
            continue_notice("未找到 New address。请在订单的收货人区域手动打开 New address，确认 Name 输入框已显示。", step_review)
    address_fields = list(FIELDS)[:5]
    address = dialogs.last if dialogs.count() else page
    fill_fields(page, address, values, address_fields, step_review)
    if dialogs.count() > initial_dialogs:
        apply = address.get_by_role("button", name=re.compile(r"^(Apply|Use address|Confirm|OK|Add|Save|Save address|Add address)$", re.I)).filter(visible=True)
        if apply.count() == 1:
            apply.click()
        try:
            dialogs.nth(initial_dialogs).wait_for(state="hidden", timeout=1500)
        except Error:
            continue_notice("请在网页确认收货地址并返回订单表单。", step_review)


def fill_order(page, values, step_review):
    save = open_order(page, step_review)
    fill_consignee(page, values, step_review)
    remaining = order_fields(values)[5:]
    cutoff = remaining.index("goods value") + 1
    goods_index = remaining.index("nature of goods") + 1
    fill_fields(page, page, values, remaining[:goods_index], step_review)
    if "un number" in values:
        try:
            fill_dangerous_goods(page, values)
        except (Error, ValueError) as error:
            print(f"危险品自动填写未通过：{error}", flush=True)
            review_notice("危险品字段未能核对，本票尚未保存。可查看当前表单，点「确定」结束。")
            raise
    fill_fields(page, page, values, remaining[goods_index:cutoff], step_review)
    if values["goods value"]:
        try:
            select_currency(page)
        except (Error, ValueError) as error:
            print(f"EUR 自动选择失败：{error}", flush=True)
            review_notice("无法自动确认货值币种。请在网页选择 EUR，再点「确定」。")
        else:
            if step_review:
                review_notice("已自动选择 EUR。请核对网页显示后点「确定」。")
    date_index = remaining.index("collection date")
    fill_fields(page, page, values, remaining[cutoff:date_index + 1], step_review)
    if "from" in values:
        fill_collection_times(page, values)
    fill_fields(page, page, values, remaining[date_index + 1:], step_review)
    return save


def fill_dangerous_goods(page, values):
    try:
        select_un_number(page, values["un number"])
    except (Error, ValueError) as error:
        print(f"UN number 自动选择失败：{error}", flush=True)
        message = f"请在危险品查找窗口搜索 {values['un number']}，核对结果，点正确行的圆钮，再点 Select。回到订单表单后点「确定」。"
        if getattr(page, "dachser_guided_preview", False):
            guide_preview(page, "UN number", message)
        else:
            review_notice(message)
        page.get_by_placeholder("UN number", exact=True).filter(visible=True).wait_for(state="hidden")
    for field in ("no. of packages", "dangerous goods packaging", "gross mass"):
        try:
            fill_dangerous_goods_field(page, field, values[field])
        except (Error, ValueError) as error:
            if not getattr(page, "dachser_guided_preview", False):
                raise
            print(f"{field} 自动填写失败：{error}", flush=True)
            guide_preview(page, field, f"请在危险品行演示 {field} 怎么填写或选择，完成后回弹窗点「确定」。")
    yes_no = values["environmentally hazardous"].capitalize()
    try:
        select_environmental_hazard(page, yes_no)
    except (Error, ValueError):
        if not getattr(page, "dachser_guided_preview", False):
            raise
        guide_preview(page, "environmentally hazardous", f"请在危险品行的 Environmentally hazardous 选择 {yes_no}，完成后回弹窗点「确定」。")
    print(f"危险品预览步骤结束：UN {values['un number']}，{yes_no}", flush=True)


def select_un_number(page, value):
    page.get_by_role("button", name="Add dangerous goods", exact=True).filter(visible=True).click()
    page.get_by_role("button", name="UN number", exact=True).filter(visible=True).click()
    page.get_by_placeholder("UN number", exact=True).filter(visible=True).fill(value)
    rows = page.locator("tr:not(:has(tr))").filter(
        has_text=re.compile(rf"^\s*{re.escape(value)}\b"), visible=True)
    if value == "3480":
        rows = rows.filter(has_text=re.compile(r"Cell\s*>\s*20Wh,\s*Battery\s*>\s*100Wh", re.I))
        target = page.locator('xpath=//*[@id="table-wrapper"]/table/tbody/tr[2]/td[1]/div/div[1]/div/div/div/div/div/i/svg')
        target_row = target.locator("xpath=ancestor::tr[1]").and_(rows)
        rows.first.wait_for(state="visible", timeout=5000)
        if target_row.count() == 1:
            target.click()
            if not target_row.locator('input[type="radio"]').is_checked():
                raise ValueError("UN 3480 的结果行未被选中")
        else:
            rows.locator('input[type="radio"]').filter(visible=True).check()
    else:
        rows.locator('input[type="radio"], input[type="checkbox"]').filter(visible=True).check()
    page.get_by_role("button", name="Select", exact=True).filter(visible=True).click()


def fill_dangerous_goods_field(page, field, value):
        label = page.locator("label[for]").filter(
            has_text=re.compile(rf"^\s*{re.escape(field)}\s*\*?\s*$", re.I), visible=True)
        identifier = label.get_attribute("for")
        control = page.locator(f'input[id={json.dumps(identifier)}]').filter(visible=True)
        if field == "dangerous goods packaging":
            option = "Carton" if value.casefold() == "box" else value
            control.fill(option)
            shown_option(page, re.compile(rf"^\s*{re.escape(option)}\s*$", re.I)).click()
            expect_value(control, re.compile(rf"^\s*{re.escape(option)}\s*$", re.I), field)
        else:
            control.fill(value)
            control.press("Tab")
            actual = control.input_value().strip()
            if not re.fullmatch(r"\d+(?:[.,]\d+)?", actual) or Decimal(actual.replace(",", ".")) != Decimal(value):
                raise ValueError(f"网页未保留危险品字段 {field} 的值")


def select_environmental_hazard(page, yes_no):
    group = page.get_by_text(re.compile(r"^\s*Environmentally hazardous\s*\*?\s*$", re.I)).filter(visible=True)
    for depth in range(1, 5):
        radio = group.locator("xpath=" + "/".join([".."] * depth)).get_by_role("radio", name=yes_no, exact=True)
        if radio.count() == 1:
            radio.check()
            if not radio.is_checked():
                raise ValueError("网页未保留 Environmentally hazardous 的选项")
            break
    else:
        raise ValueError("无法定位 Environmentally hazardous 选项")


def expect_value(control, pattern, field):
    try:
        expect(control).to_have_value(pattern, timeout=3000)
    except AssertionError as error:
        raise ValueError(f"网页未保留危险品字段 {field} 的值") from error


def fill_collection_times(page, values):
    region = page.locator('[data-test="book-section-collection-and-delivery"] .collection-time').filter(visible=True)
    controls = {}
    for field in COLLECTION_TIMES:
        label = re.compile(rf"^\s*{field}\s*\*?\s*$", re.I)
        control = region.locator('input[role="combobox"]').and_(region.get_by_label(label)).filter(visible=True)
        control.wait_for(state="visible", timeout=5000)
        controls[field] = control
        if control.input_value().strip() != values[field]:
            control.fill(values[field])
            option = shown_option(page, re.compile(rf"^\s*{re.escape(values[field])}\s*$"))
            if option.count() == 1:
                option.click()
            else:
                control.press("Tab")
    for field, control in controls.items():
        try:
            expect(control).to_have_value(values[field], timeout=3000)
        except AssertionError as error:
            raise ValueError(f"网页未保留取货时间 {field} {values[field]}，本票尚未保存") from error
    print(f"取货时间已核对：{values['from']}–{values['to']}", flush=True)


def preview_targoflex(page, values):
    open_order(page, step_review=True)
    fields = order_fields(values)
    start = fields.index("product")
    end = fields.index("incoterms")
    if fields[start:end + 1] != ["product", "incoterms"]:
        raise ValueError("专项预览需要一条 targoflex 订单及 Incoterms")
    if page.get_by_role("button", name="New address", exact=True).filter(visible=True).count():
        print("使用第 24 行填写收货地址，启用 Product 和 Incoterms。", flush=True)
        fill_consignee(page, values, step_review=False)
    if values["collection date"]:
        print("选择 Excel 中的取货日期。", flush=True)
        set_field(page, page, "collection date", values["collection date"])
    verified = []
    for field in fields[start:end + 1]:
        value = values[field]
        if not value:
            raise ValueError(f"预览行缺少 {field}")
        print(f"尝试选择 {field}: {value}", flush=True)
        try:
            set_field(page, page, field, value)
        except Error as error:
            raise ValueError(f"{field} 无法选择：{error}") from error
        control = find_control(page, field)
        wrapper = control.locator("xpath=ancestor::div[contains(concat(' ',normalize-space(@class),' '),' v-field ')][1]")
        selection = wrapper.locator(".v-select__selection-text, .v-select__selection").filter(visible=True)
        expected = re.compile(rf"^\s*{re.escape(value)}(?:\s*[-–:]\s*.+)?\s*$" if field == "incoterms"
                              else rf"^\s*{re.escape(value)}\s*$", re.I)
        actual = control.input_value()
        if not expected.fullmatch(actual):
            labels = [item.strip() for item in selection.all_inner_texts() if expected.fullmatch(item)]
            if not labels:
                raise ValueError(f"{field} 选中后未读回 {value}")
            actual = labels[0]
        verified.append(f"{field}: {actual}")
    result = "\n".join(verified)
    print(result, flush=True)
    review_notice(result + "\n中间三个字段已跳过。点「确定」结束预览。")


def run(args, orders):
    # The reference is the resume key, including across different input files.
    journal = Path(__file__).with_name("dachser_progress.sqlite3")
    with sqlite3.connect(":memory:" if args.preview else journal) as log:
        log.execute("CREATE TABLE IF NOT EXISTS orders (reference TEXT PRIMARY KEY, status TEXT NOT NULL)")
        if not args.preview:
            write_status(args.file, args.sheet)
        pending = orders
        print(f"Excel 共有 {len(pending)} 票尚未标记「已成功」。")
        if not pending:
            return
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(channel="msedge", headless=False)
            try:
                page = browser.new_page()
                page.dachser_guided_preview = args.preview and not args.step_review
                page.set_default_timeout(5000)
                page.goto(URL, wait_until="domcontentloaded")
                if args.step_review:
                    review_notice("请在 Edge 手动登录并点击 Create，打开 New transport order。看到 Check and save 后，回到这里点「确定」。")
                else:
                    review_notice("请在本次打开的 Edge 窗口手动登录并打开 New transport order，再点「确定」。")
                for index, (row, values) in enumerate(pending):
                    print(f"正在处理 Excel 第 {row} 行。")
                    key = values["order references"].casefold()
                    record = log.execute("SELECT status FROM orders WHERE reference = ?", (key,)).fetchone()
                    if record == ("saved",) and "un number" not in values:
                        write_status(args.file, args.sheet, row, key)
                        print(f"已补写第 {row} 行的「已成功」。")
                        continue
                    if record in {("saved",), ("pending",)}:
                        print(f"上次保存结果待核对。订单参考号：{values['order references']}")
                        detail = "请一并核对已保存订单的危险品资料是否与当前 Excel 一致。" if "un number" in values else ""
                        decision = ask_decision(f"请核对订单参考号 {values['order references']}。{detail}已保存且资料一致输入 YES，确认没保存且要重试输入 RETRY，取消则跳过本票。")
                        if decision == "YES":
                            log.execute("UPDATE orders SET status = 'saved' WHERE reference = ?", (key,))
                            log.commit()
                            write_status(args.file, args.sheet, row, key)
                            continue
                        if decision != "RETRY":
                            print(f"跳过第 {row} 行，保留待核对记录。")
                            continue
                        log.execute("DELETE FROM orders WHERE reference = ?", (key,))
                        log.commit()
                    save = fill_order(page, values, args.step_review)
                    if args.preview:
                        if args.step_review:
                            review_notice("本行字段已核对完毕。点「确定」结束预览。")
                        else:
                            review_notice("整票表单已填写，请核对。点「确定」结束预览。")
                        return
                    log.execute("INSERT INTO orders VALUES (?, 'pending')", (key,))
                    log.commit()
                    success = page.get_by_text(
                        re.compile(r"^(?:(?:The )?(?:transport )?order (?:has been )?saved successfully|Successfully saved|Saved successfully)[.!]?$", re.I)
                    ).filter(visible=True)
                    try:
                        success.first.wait_for(state="hidden", timeout=7000)
                        save.click()
                        success.first.wait_for(state="visible", timeout=3500)
                    except Error:
                        print(f"第 {row} 行的保存结果需要核对，脚本已暂停。")
                        if ask_decision(f"请在网页处理异常并核对参考号 {values['order references']}。确认已保存后输入 YES，取消则跳过本票。") != "YES":
                            print(f"跳过第 {row} 行。本行留空，下次启动会再次提示核对。")
                            if index + 1 < len(pending) and save.is_visible():
                                page.goto(URL, wait_until="domcontentloaded")
                            continue
                    log.execute("UPDATE orders SET status = 'saved' WHERE reference = ?", (key,))
                    log.commit()
                    write_status(args.file, args.sheet, row, key)
                    print(f"第 {row} 行已保存。")
                    if save.is_visible() and index + 1 < len(pending):
                        review_notice("请返回订单列表或打开一张空白新订单，再点「确定」。")
            finally:
                browser.close()


def main():
    parser = argparse.ArgumentParser(description="从 Excel 批量填写 DACHSER 运输订单")
    parser.add_argument("file", type=Path, help="Excel 文件路径")
    parser.add_argument("--sheet", help="工作表名，默认使用活动工作表")
    parser.add_argument("--row", type=int, help="只处理指定的 Excel 行号")
    parser.add_argument("--validate", action="store_true", help="只验证 Excel")
    parser.add_argument("--preview", action="store_true", help="只填写首票供核对")
    parser.add_argument("--step-review", action="store_true", help="逐字段弹窗确认，始终只预览")
    parser.add_argument("--goods-preview", action="store_true", help="只测试货值金额，必须指定 --row")
    parser.add_argument("--currency-preview", action="store_true", help="只测试 EUR 币种下拉框")
    parser.add_argument("--targoflex-preview", action="store_true", help="只验证 targoflex 和 Incoterms，必须指定 --row")
    parser.add_argument("--inspect-controls", type=Path, help="只采集页面控件结构")
    parser.add_argument("--inspect-two-fields", type=Path, help="只采集货值和电话号码输入框")
    parser.add_argument("--inspect-from-to", type=Path, help="只采集 from 和 to 控件")
    args = parser.parse_args()
    if args.targoflex_preview and args.row is None:
        parser.error("--targoflex-preview 需要指定 --row")
    if args.goods_preview and args.row is None:
        parser.error("--goods-preview 需要指定 --row")
    if args.step_review:
        args.preview = True
    try:
        if args.currency_preview:
            with sync_playwright() as playwright:
                browser = playwright.chromium.launch(channel="msedge", headless=False)
                try:
                    page = browser.new_page()
                    page.goto(URL, wait_until="domcontentloaded")
                    review_notice("请手动登录并打开 New transport order，再点「确定」。本次只测试 Currency。")
                    open_order(page, step_review=True)
                    try:
                        actual = select_currency(page)
                    except (Error, ValueError) as error:
                        print(f"Currency 测试未完成：{error}", flush=True)
                        review_notice("Currency 测试未完成，网页保留供检查。点「确定」后关闭。")
                        return
                    print(f"Currency 已验证：{actual}", flush=True)
                    review_notice(f"Currency 网页读回：{actual}。点「确定」结束测试。")
                finally:
                    browser.close()
            return
        if args.inspect_controls or args.inspect_two_fields or args.inspect_from_to:
            with sync_playwright() as playwright:
                browser = playwright.chromium.launch(channel="msedge", headless=False)
                try:
                    page = browser.new_page()
                    page.goto(URL, wait_until="domcontentloaded")
                    review_notice("只读诊断：请手动登录，打开 New transport order，再点「确定」。")
                    order_form(page).wait_for(state="visible", timeout=10000)
                    if args.inspect_from_to:
                        page.evaluate("() => { window.dachserCollectionWindow = true; }")
                        inspect_two_fields(page, args.inspect_from_to, collection_window=True)
                    elif args.inspect_two_fields:
                        inspect_two_fields(page, args.inspect_two_fields)
                    else:
                        inspect_controls(page, args.inspect_controls)
                finally:
                    browser.close()
            return
        orders = read_orders(args.file, args.sheet)
        if args.row is not None:
            orders = [(row, values) for row, values in orders if row == args.row]
        if not orders:
            print("没有未标记「已成功」的数据行。")
            return
        if args.validate:
            print(f"Excel 校验通过，共 {len(orders)} 票、{len(FIELDS)} 列。")
            return
        if args.targoflex_preview:
            with sync_playwright() as playwright:
                browser = playwright.chromium.launch(channel="msedge", headless=False)
                try:
                    page = browser.new_page()
                    page.goto(URL, wait_until="domcontentloaded")
                    review_notice("请登录并打开空白 New transport order，再点「确定」。脚本会先填写启用下拉框所需的收货地址和日期，再测试 Product 与 Incoterms。本次不保存。")
                    try:
                        preview_targoflex(page, orders[0][1])
                    except (Error, ValueError) as error:
                        print(f"targoflex 预览未通过：{error}", flush=True)
                        review_notice("预览未通过。页面保留供检查，点「确定」后关闭。")
                finally:
                    browser.close()
            return
        if args.goods_preview:
            _, values = orders[0]
            value = values["goods value"]
            if not value:
                raise ValueError("该行没有货值")
            with sync_playwright() as playwright:
                browser = playwright.chromium.launch(channel="msedge", headless=False)
                try:
                    page = browser.new_page()
                    page.goto(URL, wait_until="domcontentloaded")
                    review_notice("请手动登录并打开 New transport order，再点「确定」。本次只测试货值金额。")
                    open_order(page, step_review=True)
                    set_field(page, page, "goods value", value)
                    actual = find_control(page, "goods value").input_value()
                    print(f"Goods value 自动填写并读回成功：{actual}", flush=True)
                    review_notice(f"金额已自动填写，网页读回：{actual}。点「确定」结束预览。")
                finally:
                    browser.close()
            return
        run(args, orders)
    except (Error, OSError, ValueError, KeyError, sqlite3.Error) as error:
        parser.exit(1, f"处理已停止：{error}\n")
    except KeyboardInterrupt:
        parser.exit(130, "\n已停止。\n")


if __name__ == "__main__":
    main()
