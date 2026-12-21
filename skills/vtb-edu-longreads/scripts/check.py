"""Проверка лонгрида перед отдачей: python3 scripts/check.py файл.html [--shots папка]

Смотрит на 9 ширинах с раскрытыми ответами: прокрутка вбок, разорванные слова. Плюс id, якоря, капс, скрипты.
Нужен playwright: pip install playwright && playwright install chromium
"""
import argparse
import os
import re
import sys

from playwright.sync_api import sync_playwright

WIDTHS = (1440, 1240, 1000, 920, 820, 600, 430, 390, 360)
BROKEN = """() => {
  document.querySelectorAll('details').forEach(d => d.open = true);
  const out = [], walk = document.createTreeWalker(document.querySelector('.vl-root'), NodeFilter.SHOW_TEXT);
  for (let n; n = walk.nextNode();) {
    if (n.parentElement.closest('style')) continue;
    for (const m of n.data.matchAll(/[\\p{L}\\p{N}]{2,}/gu)) {
      const r = document.createRange(); r.setStart(n, m.index); r.setEnd(n, m.index + m[0].length);
      if (new Set([...r.getClientRects()].filter(c => c.width).map(c => Math.round(c.top))).size > 1) out.push(m[0]);
    }
  }
  return {width: document.documentElement.scrollWidth, broken: out};
}"""


def static(html):
    ids, links = re.findall(r'\bid="([^"]+)"', html), re.findall(r'href="#([^"]+)"', html)
    if len(ids) != len(set(ids)):
        yield "повторяются id"
    if set(links) - set(ids):
        yield f"ссылки в никуда: {sorted(set(links) - set(ids))}"
    if "ССЫЛКА-НА-ВИДЕО" in html:
        yield "в блоке видео нет ссылки: замените метку ССЫЛКА-НА-ВИДЕО"
    if "<script" in html:
        yield "есть <script>: Moodle его вырежет"
    if "text-transform: uppercase" in html:
        yield "есть капс"
    if re.search(r"font-weight: (?:[6-9]00|bold)", html):
        yield "начертание жирнее Medium"


def main():
    a = argparse.ArgumentParser()
    a.add_argument("file")
    a.add_argument("--shots", help="папка для скриншотов на 1240 и 390 px")
    a = a.parse_args()
    with open(a.file, encoding="utf-8-sig") as f:
        html = f.read()
    errors = list(static(html))
    with sync_playwright() as pw:
        browser = pw.chromium.launch()
        page = browser.new_page()
        page.set_content(html)
        for w in WIDTHS:
            page.set_viewport_size({"width": w, "height": 900})
            page.wait_for_timeout(150)
            r = page.evaluate(BROKEN)
            if r["width"] > w:
                errors.append(f"{w} px: страница шире экрана ({r['width']} px)")
            if r["broken"]:
                errors.append(f"{w} px: разорваны слова: {', '.join(r['broken'][:8])}")
            if a.shots and w in (1240, 390):
                os.makedirs(a.shots, exist_ok=True)
                page.screenshot(path=os.path.join(a.shots, f"{w}.png"), full_page=True)
        browser.close()
    print("\n".join("✕ " + e for e in errors) or "✓ Ошибок нет")
    return bool(errors)


if __name__ == "__main__":
    sys.exit(main())
