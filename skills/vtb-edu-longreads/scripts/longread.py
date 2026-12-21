"""Сборщик лонгридов ВТБ Образования для Moodle.

Три самостоятельных элемента, каждый — отдельный HTML-файл для вставки в Moodle:
build_intro — вводный блок, build_video — видео-лекция, build — лонгрид.
Каждый файл — один <div class="vl-root">: все стили внутри тегов, без скриптов.
Правила оформления и когда какой блок брать: references/style.md. Пример: examples/demo.py.
"""
import base64
import os
import re

ICONS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "assets", "icons")

# --- Токены стиля ---------------------------------------------------------------------------
BLUE, NAVY = "#1E4BD2", "#0A2896"                      # Medium Blue, Retail Blue
PAGE, WHITE = "#F3F5F9", "#FFFFFF"                     # подложка и ячейки / карточки разделов
TEXT, MUTED, BLACK = "#333333", "#666666", "#000000"
LINE, GRAY, RED, ROW = "#DCE0EB", "#ACB6C3", "#E62632", "#EAF3FE"
GRAD = f"linear-gradient(100deg,{NAVY} 0%,{BLUE} 100%)"
GRAD_HERO = f"linear-gradient(100deg,{NAVY} 0%,{BLUE} 62%,#3F8DF0 100%)"
FONT = ("font-family: 'VTB Omega UI','VTB Group UI','VTB Group','Segoe UI',Roboto,"
        "'Helvetica Neue',Arial,sans-serif;")
REGULAR, MEDIUM = 400, 500                             # жирнее Medium не используем
PAD_X, PAD_Y = "clamp(18px,3.4vw,44px)", "clamp(22px,3.6vw,44px)"
CARD_X, GAP = "clamp(18px,3.6vw,44px)", "clamp(12px,1.6vw,20px)"


# --- Служебное ------------------------------------------------------------------------------
def _data(path, mime):
    with open(path, "rb") as f:
        return f"data:{mime};base64," + base64.b64encode(f.read()).decode()


def _svg(color, body):
    s = (f'<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" fill="none" stroke="{color}" '
         f'stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/>{body}</svg>')
    return "data:image/svg+xml;base64," + base64.b64encode(s.encode()).decode()


CHECK = _svg(BLUE, '<path d="m8.5 12.3 2.4 2.4 4.6-4.9"/>')
CROSS = _svg(GRAY, '<path d="m9 9 6 6M15 9l-6 6"/>')
ALERT = '<path d="M12 7v6M12 16.6v.1"/>'


def _mark(src, size=22):
    return (f'<img src="{src}" alt="" width="{size}" height="{size}" style="display: block; flex: 0 0 {size}px; '
            f'width: {size}px; height: {size}px; margin: 1px 0 0; border: 0;">')


def _icon(name, white=False, size=40):
    path = os.path.join(ICONS, name + ("-white" if white else "") + ".webp")
    if not os.path.exists(path):
        raise ValueError(f"Нет иконки «{name}». Есть: {', '.join(icons())}")
    return (f'<img src="{_data(path, "image/webp")}" alt="" width="{size}" height="{size}" style="display: block; '
            f'width: {size}px; height: {size}px; margin: 0; border: 0;">')


def icons():
    """Имена доступных иконок."""
    return sorted(f[:-5] for f in os.listdir(ICONS) if f.endswith(".webp") and not f.endswith("-white.webp"))


def _inner(html, size, color, lh, strong=BLACK):
    """Текст внутри карточек, выносок и ячеек: свой кегль и цвет, без отступа после последнего блока."""
    if not html.lstrip().startswith(("<p>", "<ul>")):
        html = f"<p>{html}</p>"
    total, seen = len(re.findall("<p>|<ul>", html)), 0

    def open_tag(m):
        nonlocal seen
        seen += 1
        tag, pad = ("p", "") if m.group(0) == "<p>" else ("ul", " padding: 0 0 0 20px;")
        return (f'<{tag} style="margin: {"0" if seen == total else "0 0 8px"};{pad} {FONT} font-size: {size}px; '
                f'line-height: {lh}; color: {color};">')

    html = re.sub("<p>|<ul>", open_tag, html).replace("<li>", '<li style="margin: 0 0 6px;">')
    return html.replace("<b>", f'<strong style="font-weight: {MEDIUM}; color: {strong};">').replace("</b>", "</strong>")


def _box(html, id="", pad=f"{PAD_Y} {CARD_X}", gap=GAP):
    ident = f' id="{id}"' if id else ""
    return (f'<div{ident} class="vl-card" style="background: {WHITE}; border-radius: 20px; padding: {pad}; '
            f'margin: 0 0 {gap}; min-width: 0;">{html}</div>\n')


def _cap(t):
    return t[:1].upper() + t[1:]


_SHORT = ("а|и|в|во|на|о|об|от|до|за|из|к|ко|с|со|у|по|под|при|про|для|без|над|не|ни|но|или|что|как|это|их|её|его|"
          "п\\.|№")


def typo(html):
    """Неразрывные пробелы: короткие слова, тире, числа. Теги и <style> не трогает."""
    parts = re.split(r"(<style>.*?</style>|<[^>]+>)", html, flags=re.S)
    nb = "\u00a0"
    for i in range(0, len(parts), 2):
        t = parts[i]
        for _ in range(2):
            t = re.sub(rf"(?<![\w-])({_SHORT}) (?=\S)", lambda m: m.group(1) + nb, t, flags=re.I)
        t = re.sub(r"\b(IAS|IFRS|МСФО) (?=\d)", r"\1" + nb, t)
        t = t.replace(" = ", nb + "= ").replace(" × ", nb + "×" + nb).replace(" − ", " −" + nb).replace(" —", nb + "—")
        t = re.sub(r"(\d) (?=\d{3}(?!\d))", r"\1" + nb, t)
        t = re.sub(r"(\d) (?=(?:руб|тыс|млн|дн|лет|год|мес|мин|января|декабря))", r"\1" + nb, t)
        parts[i] = t
    return "".join(parts)


# --- Текст ----------------------------------------------------------------------------------
def p(text):
    return f"<p>{text}</p>"


def ul(*items):
    return "<ul>" + "".join(f"<li>{x}</li>" for x in items) + "</ul>"


def h2(text, color=BLUE):
    return (f'<h2 class="vl-h2" style="margin: 0; {FONT} font-size: clamp(25px,3.5vw,36px); line-height: 1.12; '
            f'font-weight: {MEDIUM}; color: {color}; letter-spacing: 0;">{text}</h2>')


def h3(text, top=36):
    """Подзаголовок внутри раздела. top=48 — если начинается новая подтема."""
    return (f'<h3 style="margin: {top}px 0 12px; {FONT} font-size: 21px; line-height: 1.2; font-weight: {MEDIUM}; '
            f'color: {BLACK}; letter-spacing: 0;">{text}</h3>')


# --- Блоки ----------------------------------------------------------------------------------
def card(title, text, icon=None, accent=False):
    """accent=True — синяя карточка, не больше одной в ряду."""
    return dict(title=title, text=text, icon=icon, accent=accent)


def cards(*items):
    """Ряд из 2–5 карточек. Без иконки в углу ставится галочка."""
    n = len(items)
    basis = {2: 270, 3: 240, 4: 200, 5: 170}[n]
    out = '<div style="display: flex; flex-wrap: wrap; gap: 12px; margin: 18px 0 26px;">'
    for c in items:
        hot = c["accent"]
        title, text = (WHITE, WHITE) if hot else (BLACK, MUTED)
        icon = f'<div style="margin: 0 0 16px;">{_icon(c["icon"], hot)}</div>' if c["icon"] else ""
        check = "" if c["icon"] or hot else _mark(CHECK)
        side = "clamp(14px,1.7vw,22px)" if n > 3 else "22px"
        out += (f'<div style="flex: 1 1 {basis}px; min-width: 0; box-sizing: border-box; background: {GRAD if hot else PAGE}; '
                f'border-radius: 16px; padding: 22px {side} 24px;">{icon}<div style="display: flex; justify-content: '
                f'space-between; align-items: flex-start; gap: 12px; margin: 0 0 10px;"><div style="{FONT} font-size: 18px; '
                f'line-height: 1.2; font-weight: {MEDIUM}; color: {title};">{c["title"]}</div>{check}</div>'
                f'{_inner(c["text"], 15 if n > 3 else 16, text, 1.35, title)}</div>')
    return out + "</div>"


def split(main, *rest):
    """Целое и его части: слева синяя карточка, справа серые друг под другом. Каждая — (заголовок, текст)."""
    def cell(item, hot):
        return (f'<div style="flex: 1 1 auto; box-sizing: border-box; background: {GRAD if hot else PAGE}; border-radius: 16px; '
                f'padding: 22px 24px;"><div style="{FONT} font-size: 19px; font-weight: {MEDIUM}; line-height: 1.2; '
                f'color: {WHITE if hot else BLACK}; margin: 0 0 10px;">{item[0]}</div><div style="{FONT} font-size: 16px; '
                f'line-height: 1.35; color: {WHITE if hot else MUTED};">{item[1]}</div></div>')
    return (f'<div style="display: flex; flex-wrap: wrap; gap: 12px; margin: 18px 0 26px;"><div style="flex: 1 1 260px; '
            f'display: flex; min-width: 0;">{cell(main, True)}</div><div style="flex: 1 1 260px; display: flex; flex-direction: '
            f'column; gap: 12px; min-width: 0;">{"".join(cell(x, False) for x in rest)}</div></div>')


def table(head, rows, num=(), total=(), first="auto"):
    """num — номера числовых колонок, total — номера итоговых строк, first — ширина первой колонки.

    Если в таблице три колонки и число только в последней, средняя уходит серой строкой под первую:
    так сумма всегда видна на телефоне.
    """
    if len(head) == 3 and tuple(num) == (2,):
        rows = [(f'{r[0]}<span style="display: block; margin: 3px 0 0; font-size: 15px; font-weight: {REGULAR}; '
                 f'color: {MUTED};">{r[1]}</span>', r[2]) for r in rows]
        head, num = (head[0], head[2]), (1,)
    pad = "clamp(11px,1.2vw,14px) clamp(8px,1.5vw,18px)"

    def align(i):
        return "right" if i in num else "left"

    out = (f'<div style="overflow-x: auto; margin: 18px 0 26px; border-radius: 16px; background: {WHITE}; border: 1px solid '
           f'{LINE};"><table style="width: 100%; border-collapse: collapse; border-spacing: 0; margin: 0; min-width: 0; '
           f'background: transparent;"><thead><tr>')
    for i, x in enumerate(head):
        out += (f'<th style="padding: {pad}; text-align: {align(i)}; {FONT} font-size: clamp(14px,1.3vw,15px); font-weight: '
                f'{REGULAR}; color: {WHITE}; background: {BLUE}; line-height: 1.25; border: none; width: '
                f'{first if i == 0 else "auto"};">{x or "&nbsp;"}</th>')
    out += "</tr></thead><tbody>"
    for k, r in enumerate(rows):
        hot = k in total
        border = "" if k == len(rows) - 1 else f"border-bottom: 1px solid {LINE};"
        out += "<tr>"
        for i, x in enumerate(r):
            color = BLUE if hot else BLACK if i == 0 or i in num else MUTED
            out += (f'<td style="padding: {pad}; text-align: {align(i)}; {FONT} font-size: clamp(14px,1.5vw,16px); line-height: '
                    f'1.35; color: {color}; font-weight: {MEDIUM if hot or i == 0 else REGULAR}; background: '
                    f'{ROW if hot else "transparent"}; border: none; {border} vertical-align: top;'
                    f'{" white-space: nowrap;" if i in num else ""}">{x}</td>')
        out += "</tr>"
    return out + "</tbody></table></div>"


def note(title, text, warn=False):
    """Выноска: вывод раздела, уточнение, новость. warn=True — красный значок, только для частых ошибок."""
    return (f'<div style="display: flex; gap: 14px; align-items: flex-start; background: {PAGE}; border-radius: 16px; padding: '
            f'22px 24px; margin: 24px 0;">{_mark(_svg(RED if warn else BLUE, ALERT), 24)}<div style="min-width: 0;"><div '
            f'style="{FONT} font-size: 18px; line-height: 1.25; font-weight: {MEDIUM}; color: {BLACK}; margin: 0 0 8px;">'
            f'{title}</div>{_inner(text, 16, MUTED, 1.4)}</div></div>')


def flow(*steps):
    """Цепочка шагов со стрелками. Ставить внутри task(): плашки белые."""
    arrow = (f'<span style="display: inline-block; margin: 0 8px 8px; color: {BLUE}; font-size: 16px; line-height: 1.3; '
             f'{FONT}">→</span>')
    return '<div style="margin: 4px 0 6px;">' + arrow.join(
        f'<span style="display: inline-block; padding: 9px 14px; margin: 0 0 8px; border-radius: 8px; background: {WHITE}; '
        f'{FONT} font-size: 15px; line-height: 1.25; color: {BLACK};">{x}</span>' for x in steps) + "</div>"


def reveal(label, *blocks):
    """Кнопка, по которой открывается ответ или решение (без скриптов)."""
    return (f'<details style="margin: 18px 0 0;"><summary style="display: inline-block; list-style: none; cursor: pointer; '
            f'background: {BLUE}; color: {WHITE}; border-radius: 8px; padding: 13px 28px; {FONT} font-size: 17px; line-height: '
            f'1.2;">{label}</summary><div style="padding: 18px 0 0;">{"".join(blocks)}</div></details>')


def task(title, *blocks, label="Пример из практики"):
    """Серый блок с задачей или разбором. Внутри — p, flow, table, reveal."""
    return (f'<div style="background: {PAGE}; border-radius: 16px; padding: clamp(20px,2.8vw,32px) clamp(16px,2.8vw,32px); '
            f'margin: 26px 0;"><div style="{FONT} font-size: 15px; line-height: 1.3; color: {MUTED}; margin: 0 0 8px;">{label}'
            f'</div><div style="{FONT} font-size: 20px; line-height: 1.25; font-weight: {MEDIUM}; color: {BLACK}; margin: 0 0 '
            f'18px; max-width: 820px;">{title}</div>{"".join(blocks)}</div>')


_quiz = 0


def quiz(question, *options, label="Выберите ответ и проверьте себя"):
    """Вопрос с вариантами. Вариант — (текст, верно ли, пояснение). Пояснение нужно каждому."""
    global _quiz
    _quiz += 1
    if not any(o[1] for o in options):
        raise ValueError(f"В вопросе нет верного ответа: {question}")
    listed = "".join(
        f'<label style="display: flex; gap: 12px; align-items: flex-start; background: {WHITE}; border-radius: 10px; padding: '
        f'13px 16px; margin: 0 0 8px; cursor: pointer; {FONT} font-size: 17px; line-height: 1.3; font-weight: {REGULAR}; color: '
        f'{BLACK};"><input type="radio" name="@ID@-q{_quiz}" style="flex: 0 0 20px; width: 20px; height: 20px; margin: 1px 0 0; '
        f'accent-color: {BLUE};"><span style="min-width: 0;">{_cap(t)}</span></label>' for t, _, _ in options)
    answers = "".join(
        f'<div style="display: flex; gap: 12px; align-items: flex-start; padding: 12px 0; border-top: 1px solid {LINE};">'
        f'{_mark(CHECK if ok else CROSS)}<div style="min-width: 0; {FONT} font-size: 16px; line-height: 1.4; color: {MUTED};">'
        f'<strong style="font-weight: {MEDIUM}; color: {BLUE if ok else BLACK};">{_cap(t)}.</strong> {why}</div></div>'
        for t, ok, why in sorted(options, key=lambda o: not o[1]))
    return task(question, listed, reveal("Показать ответ", answers), label=label)


# --- Страница -------------------------------------------------------------------------------
def _write(path, id, body, font, what):
    """Обернуть в vl-root, подставить стили текста и шрифт, записать файл."""
    font = font or os.environ.get("VTB_OMEGA_FONT")
    text = f"{FONT} font-size: 18px; line-height: 1.45; color: {TEXT}; max-width: 780px;"
    for a, b in (("<p>", f'<p style="margin: 0 0 16px; {text}">'),
                 ("<ul>", f'<ul style="margin: 0 0 18px; padding: 0 0 0 22px; {text}">'),
                 ("<li>", '<li style="margin: 0 0 8px;">'),
                 ("<b>", f'<strong style="font-weight: {MEDIUM}; color: {BLACK};">'), ("</b>", "</strong>")):
        body = body.replace(a, b)
    face = (f'<style>@font-face{{font-family:"VTB Omega UI";src:url({_data(font, "font/woff2")}) format("woff2");'
            f'font-weight:400 700;font-style:normal;font-display:swap}}</style>\n' if font else "")
    html = (f'<div id="vtb-lr-{id}" class="vl-root" style="{FONT} color: {TEXT}; font-size: 18px; line-height: 1.45; max-width: '
            f'1200px; box-sizing: border-box; margin: 0 auto; padding: clamp(8px,1.8vw,20px); background: {PAGE}; border-radius: '
            f'24px; text-align: left; overflow-wrap: break-word;">\n{face}{typo(body.replace("@ID@", id))}\n</div>\n')
    # BOM: фрагмент без <meta charset> правильно откроется и сам по себе, в браузере
    with open(path, "w", encoding="utf-8-sig") as f:
        f.write(html)
    print(f"{path}: {what}, {len(html.encode()) // 1024} КБ, шрифт {'встроен' if font else 'не встроен'}")
    return html


def section(title, lead, *blocks, time=""):
    """Раздел: белая карточка. lead — вывод одной фразой, time — таймкод «05:21 – 07:13»."""
    stamp = (f'<span style="display: inline-block; margin: 0 0 12px; padding: 5px 10px; border-radius: 8px; background: {PAGE}; '
             f'color: {MUTED}; {FONT} font-size: 13px; line-height: 1.3; white-space: nowrap;">В видео-лекции: {time}</span>'
             if time else "")
    head = (f'<div style="margin: 0 0 26px;">{stamp}{h2(title)}<p style="margin: 10px 0 0; {FONT} font-size: 18px; line-height: '
            f'1.35; color: {MUTED}; max-width: 860px;">{lead}</p></div>')
    return dict(title=title, html=head + "\n".join(blocks))


def _hero(title, lead, tags):
    chips = "".join(
        f'<span style="display: inline-block; padding: 8px 12px; margin: 0 8px 8px 0; border-radius: 8px; background: '
        f'rgba(255,255,255,.16); border: 1px solid rgba(255,255,255,.4); color: {WHITE}; {FONT} font-size: 14px; line-height: '
        f'1.2; white-space: nowrap;">{x}</span>' for x in tags)
    return (f'<div style="overflow: hidden; background: {GRAD_HERO}; border-radius: 20px; margin: 0 0 {GAP};"><div style="'
            f'display: flex; align-items: center; min-height: clamp(0px,32vw,390px); box-sizing: border-box; padding: '
            f'clamp(32px,5.4vw,68px) {PAD_X};"><div style="flex: 1 1 auto; min-width: 0;"><h1 class="vl-hero-title" style="'
            f'margin: 0; {FONT} font-size: clamp(27px,5vw,58px); line-height: 1.08; font-weight: {REGULAR}; color: {WHITE}; '
            f'letter-spacing: 0; max-width: 12em; text-wrap: balance;">{title}</h1><p class="vl-hero-sub" style="margin: '
            f'clamp(18px,2.6vw,30px) 0 clamp(14px,1.5vw,18px); {FONT} font-size: clamp(15px,1.45vw,17px); line-height: 1.4; '
            f'color: {WHITE}; max-width: 640px;">{lead}</p><div style="margin: 0 0 -8px;">{chips}</div></div></div></div>\n')


def lecturer(name, role, photo=None):
    """photo — ссылка на фото в Moodle или путь к файлу (встроится). Без фото стоит нейтральный значок."""
    return dict(name=name, role=role, photo=photo)


def _lecturer(who):
    circle = "display: block; width: 96px; height: 96px; border-radius: 50%; margin: 0 0 20px;"
    if who["photo"]:
        src = who["photo"]
        if not src.startswith(("http", "data:")):
            src = _data(src, "image/png" if src.lower().endswith(".png") else "image/jpeg")
        face = f'<img src="{src}" alt="{who["name"]}" width="96" height="96" style="{circle} object-fit: cover; border: 0;">'
    else:
        face = (f'<div style="{circle} background: {GRAD}; box-sizing: border-box; padding: 26px;">'
                f'{_icon("graduation", True, 44)}</div>')
    return (f'<div style="flex: 1 1 260px; align-self: flex-start; min-width: 0; box-sizing: border-box; background: {PAGE}; '
            f'border-radius: 16px; padding: 24px;">{face}<div style="{FONT} font-size: 15px; line-height: 1.3; color: {MUTED}; margin: 0 0 6px;">'
            f'Лекцию читает</div><div style="{FONT} font-size: 20px; line-height: 1.2; font-weight: {MEDIUM}; color: {BLACK}; '
            f'margin: 0 0 8px;">{who["name"]}</div><div style="{FONT} font-size: 15px; line-height: 1.4; color: {MUTED};">'
            f'{who["role"]}</div></div>')


def build_intro(path, id, title, lead, tags, learn, who=None, font=None):
    """Вводный блок отдельным файлом: теги, название, описание, «Чему научитесь» и лектор.

    tags — первый «Модуль N», затем темы; learn — 3–4 умения; who — lecturer(…).
    """
    def chip(x, main=False):
        return (f'<span style="display: inline-block; padding: 7px 12px; margin: 0 8px 8px 0; border-radius: 8px; background: '
                f'{BLUE if main else PAGE}; color: {WHITE if main else MUTED}; {FONT} font-size: 14px; line-height: 1.2; '
                f'white-space: nowrap;">{x}</span>')
    topics = "".join(chip(x) for x in tags[1:])
    marks = "".join(
        f'<div style="display: flex; gap: 14px; align-items: flex-start; border-top: 1px solid {LINE}; padding: 14px 0 15px;">'
        f'{_mark(CHECK, 24)}<div style="min-width: 0; {FONT} font-size: 17px; line-height: 1.35; color: {TEXT};">{x}</div></div>'
        for x in learn)
    left = (f'<div style="flex: 3 1 380px; min-width: 0;"><div style="margin: 0 0 10px;">{chip(tags[0], True)}</div>'
            f'{h2(title).replace("letter-spacing: 0;", "letter-spacing: 0; text-wrap: balance;")}'
            f'<p style="margin: 12px 0 0; {FONT} font-size: 18px; line-height: 1.4; color: {MUTED}; max-width: 640px; text-wrap: pretty;">{lead}</p>'
            f'{h3("Чему научитесь", 28)}<div>{marks}</div><div style="border-top: 1px solid {LINE}; padding: 18px 0 0; margin: 0 0 '
            f'-8px;">{topics}</div></div>')
    body = _box(f'<div style="display: flex; flex-wrap: wrap; gap: 24px clamp(20px,3vw,48px);">{left}'
                f'{_lecturer(who) if who else ""}</div>', gap="0")
    return _write(path, id, body, font, "вводный блок")


VIDEO_LINK = "ССЫЛКА-НА-ВИДЕО"


def build_video(path, id, title, url=None, duration="", embed=False, font=None,
                caption="Смотрите целиком или по таймкодам: они указаны в тексте лекции."):
    """Видео-лекция отдельным файлом: обложка с кнопкой, которая открывает url; embed=True — плеер на странице (iframe).

    Без url в HTML остаётся метка ССЫЛКА-НА-ВИДЕО, check.py о ней напомнит.
    """
    frame = "position: absolute; top: 0; left: 0; width: 100%; height: 100%; border: 0;"
    if embed and url:
        inner = (f'<iframe src="{url}" title="Видео-лекция: {title}" style="{frame}" allow="fullscreen; '
                 f'picture-in-picture" allowfullscreen="allowfullscreen" loading="lazy"></iframe>')
    else:
        play = ("data:image/svg+xml;base64," + base64.b64encode(
            f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 88 88"><circle cx="44" cy="44" r="44" fill="{WHITE}"/>'
            f'<path d="M36 28.5v31a2 2 0 0 0 3.1 1.7l23.4-15.5a2 2 0 0 0 0-3.4L39.1 26.8a2 2 0 0 0-3.1 1.7z" fill="{BLUE}"/></svg>'
            .encode()).decode())
        time = (f'<span style="flex: 0 0 auto; {FONT} font-size: clamp(13px,1.4vw,16px); line-height: 1.3; color: {WHITE};">'
                f'{duration}</span>' if duration else "")
        inner = (f'<a href="{url or VIDEO_LINK}" target="_blank" rel="noopener" style="{frame} display: flex; '
                 f'align-items: center; justify-content: center; background: {GRAD_HERO}; text-decoration: none;"><img '
                 f'src="{play}" alt="Смотреть видео-лекцию" style="display: block; width: clamp(56px,7vw,88px); height: auto; '
                 f'margin: 0; border: 0;"><span style="position: absolute; left: 0; right: 0; bottom: 0; display: flex; '
                 f'align-items: flex-end; justify-content: space-between; gap: 16px; padding: clamp(14px,2.4vw,30px);"><span '
                 f'style="min-width: 0; {FONT} font-size: clamp(15px,1.9vw,22px); line-height: 1.2; color: {WHITE};">{title}'
                 f'</span>{time}</span></a>')
    body = _box(f'{h2("Видео-лекция")}<p style="margin: 10px 0 24px; {FONT} font-size: 18px; line-height: 1.35; color: {MUTED}; '
                f'max-width: 860px;">{caption}</p><div style="position: relative; overflow: hidden; height: 0; padding: '
                f'0 0 56.25%; border-radius: 16px; background: {NAVY};">{inner}</div>', gap="0")
    return _write(path, id, body, font, "видео")


def _toc(id, titles):
    size = "font-size: clamp(16px,1.5vw,17px); line-height: 1.3;"
    links = [f'<a style="display: flex; align-items: baseline; gap: clamp(8px,1vw,16px); border-top: 1px solid {LINE}; padding: '
             f'15px 0 16px; text-decoration: none;" href="#{id}-s{i}"><span style="flex: 0 0 24px; {FONT} {size} font-weight: '
             f'{REGULAR}; color: {BLUE};">{i}</span><span style="min-width: 0; {FONT} {size} color: {BLACK};">{t}</span></a>'
             for i, t in enumerate(titles, 1)]
    half = (len(links) + 1) // 2
    cols = "".join(f'<div style="flex: 1 1 300px; min-width: 0;">{"".join(c)}</div>' for c in (links[:half], links[half:]))
    return _box(h2("Содержание") + f'<div style="display: flex; flex-wrap: wrap; gap: 0 clamp(20px,3vw,48px); margin: 24px 0 '
                f'0;">{cols}</div>', pad=f"{PAD_Y} {CARD_X} clamp(8px,2vw,24px)")


def _remember(items):
    cells = "".join(f'<div style="flex: 1 1 270px; box-sizing: border-box; min-width: 0; border-top: 1px solid '
                    f'rgba(255,255,255,.65); padding: 14px 0 6px; {FONT} font-size: 17px; line-height: 1.35; color: {WHITE};">'
                    f'{x}</div>' for x in items)
    return (f'<div style="background: {GRAD}; border-radius: 20px; padding: clamp(26px,3.6vw,44px) {PAD_X}; margin: 0 0 {GAP};">'
            f'{h2("Что запомнить", WHITE)}<div style="display: flex; flex-wrap: wrap; gap: 14px 32px; margin: 26px 0 0;">'
            f'{cells}</div></div>\n')


def build(path, id, title, lead, tags, sections, remember=(), practice="", next="", font=None):
    """Собрать лонгрид и записать в файл.

    id — латиницей, уникальный на странице Moodle. font — путь к vtb-OmegaUI-Regular-VF.woff2 (или переменная
    окружения VTB_OMEGA_FONT): шрифт встроится в файл. Без него сработает системный запасной.
    """
    body = _hero(title, lead, tags)
    body += _toc(id, [s["title"] for s in sections])
    for i, s in enumerate(sections, 1):
        body += _box(s["html"], id=f"{id}-s{i}", pad=f"{PAD_Y} {CARD_X} clamp(6px,1.7vw,20px)")
    if remember:
        body += _remember(remember)
    if practice:
        body += _box(h2("Примените на практике") + f'<div style="margin: 14px 0 0; max-width: 680px;">'
                     f'{_inner(practice, 18, MUTED, 1.35)}</div>')
    if next:
        body += _box(f'<div style="{FONT} font-size: 17px; line-height: 1.35; color: {MUTED};">{next}</div>',
                     pad=f"24px {CARD_X}")
    return _write(path, id, body, font, f"лонгрид, разделов {len(sections)}")
