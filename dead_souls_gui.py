import os, re, sys, json, datetime as dt, uuid
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font
import secrets, hikvision

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
_DEMO_REMOVED = set()
IGNORE_NAMES = ["Охрана","Технолог","Менеджер","Спутник","Дверь","Работник","Каменьщик","Администратор","Уборщица","Вахта","Тест","Каменщик"]

def parse_isapi_time(text):
    if not text: return None
    t = str(text).replace("Z", "+00:00")
    try:
        d = dt.datetime.fromisoformat(t)
        if d.tzinfo is not None: d = d.astimezone().replace(tzinfo=None)
        return d
    except ValueError: return None

HEADERS_DEFAULT = ["ФИО","Комната","Компания-заказчик","Дата заселения","Патент ","Патент до","Регистрация до","Телефон","ID в IVMS","Статус","Примечание"]

def load_journal():
    path = os.path.join(BASE_DIR, secrets.JOURNAL_FILE)
    if not os.path.exists(path):
        wb = Workbook(); ws = wb.active; ws.title = "Проживающие"; ws.append(HEADERS_DEFAULT); wb.save(path)
    wb = load_workbook(path); ws = wb.active
    it = ws.iter_rows(values_only=True)
    headers = [str(h).strip() if h is not None else "" for h in next(it)]
    records = []
    for row in it:
        rec = dict(zip(headers, row))
        if rec.get("ФИО"): records.append(rec)
    return wb, ws, headers, records

_CYR = {"а":"a","б":"b","в":"v","г":"g","д":"d","е":"e","ё":"e","ж":"zh","з":"z","и":"i","й":"i","к":"k","л":"l","м":"m","н":"n","о":"o","п":"p","р":"r","с":"s","т":"t","у":"u","ф":"f","х":"h","ц":"ts","ч":"ch","ш":"sh","щ":"sh","ъ":"","ы":"i","ь":"","э":"e","ю":"u","я":"a"}
def canon_token(tok):
    tok = tok.lower().replace("ё","е"); s = "".join(_CYR.get(c,c) for c in tok)
    for a,b in [("sch","sh"),("kh","h"),("yu","u"),("ya","a"),("yo","e"),("jo","e")]: s = s.replace(a,b)
    return s.translate(str.maketrans({"y":"i","j":"i","w":"v","x":"h","q":"k","c":"k"}))
def norm_tokens(name):
    return frozenset(canon_token(t) for t in re.split(r"[\s\.\,\-]+", str(name or "").strip().lower()) if t)
def names_match(t1, t2): return t1 == t2 or t1 < t2 or t2 < t1

def demo_persons():
    people = {"101":{"name":"Petrov Petr Sergeevich","org":""},"102":{"name":"Ahmedov Ahmed","org":""},"103":{"name":"Kadyrov Kamoliddin","org":""},"104":{"name":"Saidov Salim","org":""},"105":{"name":"Gusev Igor","org":""},"1009":{"name":"Ivanov Ivan","org":""}}
    return {k:v for k,v in people.items() if k not in _DEMO_REMOVED}
def demo_seen_by_id():
    now = dt.datetime.now()
    return {"101":now-dt.timedelta(days=8),"102":now-dt.timedelta(days=2),"103":now-dt.timedelta(days=1),"104":now-dt.timedelta(days=6),"105":now,"1009":None}

def fetch_persons_from_terminal(term):
    persons = {}; pos = 0; sid = str(uuid.uuid4())
    while True:
        body = json.dumps({"UserInfoSearchCond":{"searchID":sid,"searchResultPosition":pos,"maxResults":30}})
        st, txt = hikvision.api_call(term["ip"],term["user"],term["pass"],"/ISAPI/AccessControl/UserInfo/Search?format=json","POST",body,timeout=20)
        if st != 200: raise RuntimeError(f"{term['ip']}: UserInfo/Search HTTP {st} {hikvision.short_error(txt)}")
        data = json.loads(txt); sr = data.get("UserInfoSearch",{}); items = sr.get("UserInfo",[]) or []
        if isinstance(items, dict): items = [items]
        for ui in items:
            emp = str(ui.get("employeeNo","")).strip(); name = str(ui.get("name","")).strip()
            org = str(ui.get("organization","")).strip() if "organization" in ui else ""
            if emp and name: persons[emp] = {"name":name,"org":org}
        status = sr.get("responseStatusStrg",""); num = sr.get("numOfMatches",0) or 0
        if status != "MORE" or num == 0: break
        pos += num
    return persons

def fetch_events_from_terminal(term, start, end):
    events = []; pos = 0; sid = str(uuid.uuid4())
    start_str = start.strftime("%Y-%m-%dT%H:%M:%S+03:00"); end_str = end.strftime("%Y-%m-%dT%H:%M:%S+03:00")
    while True:
        body = json.dumps({"AcsEventCond":{"searchID":sid,"searchResultPosition":pos,"maxResults":30,"major":0,"minor":0,"timeReverseOrder":True,"startTime":start_str,"endTime":end_str}})
        st, txt = hikvision.api_call(term["ip"],term["user"],term["pass"],"/ISAPI/AccessControl/AcsEvent?format=json","POST",body,timeout=25)
        if st != 200: raise RuntimeError(f"{term['ip']}: AcsEvent HTTP {st} {hikvision.short_error(txt)}")
        data = json.loads(txt); acs = data.get("AcsEvent",{}); il = acs.get("InfoList",[]) or []
        if isinstance(il, dict): il = [il]
        for ev in il:
            emp = ev.get("employeeNoString") or ev.get("employeeNo"); when = parse_isapi_time(ev.get("time") or ev.get("dateTime"))
            if emp and when: events.append((str(emp), when))
        status = acs.get("responseStatusStrg",""); num = acs.get("numOfMatches",0) or 0
        if status != "MORE" or num == 0: break
        pos += num
    return events

def fetch_all_data(cfg):
    all_p = {}; last = {}; errs = []
    end = dt.datetime.now(); start = end - dt.timedelta(days=secrets.DAYS_THRESHOLD + 5)
    for t in cfg["terminals"]:
        try:
            p = fetch_persons_from_terminal(t)
            for emp, info in p.items():
                if emp not in all_p: all_p[emp] = info
            for emp, when in fetch_events_from_terminal(t, start, end):
                if emp not in last or when > last[emp]: last[emp] = when
        except Exception as e: errs.append(f"{t['ip']}: {e}")
    return all_p, last, errs

def journal_info_for(records, name):
    toks = norm_tokens(name)
    for rec in records:
        if names_match(norm_tokens(rec.get("ФИО")), toks):
            return rec.get("Комната"), rec.get("Компания-заказчик")
    return None, None

def collect(cfg, days):
    _, _, _, records = load_journal()
    if cfg["mode"] in ("live","readonly"):
        persons, last_seen, errors = fetch_all_data(cfg)
        if errors:
            print("[!] Ошибки при сборе данных:")
            for e in errors: print("   ", e)
        by_id = last_seen
    else:
        persons = demo_persons(); by_id = demo_seen_by_id()
        removed = {norm_tokens(str(r.get("ФИО",""))) for r in records if "удал" in str(r.get("Статус","")).lower()}
        persons = {k:v for k,v in persons.items() if norm_tokens(v["name"]) not in removed}
    items = []
    for emp, info in persons.items():
        room, company = journal_info_for(records, info["name"])
        if room is None and info.get("org"): room = info["org"]
        items.append({"id":emp,"name":info["name"],"org":info.get("org",""),"room":room,"company":company,"seen":by_id.get(emp)})
    return items

def candidates(items, threshold):
    now = dt.datetime.now(); cands, active = [], []
    for it in items:
        nl = str(it["name"]).lower()
        if any(ign.lower() in nl for ign in IGNORE_NAMES): continue
        if it["seen"] is None: cands.append((it, None, None))
        else:
            idle = (now - it["seen"]).days
            if idle > threshold: cands.append((it, it["seen"], idle))
            else: active.append((it, it["seen"], idle))
    return cands, active

def sync_journal(cfg):
    wb, ws, headers, records = load_journal(); id_col = headers.index("ID в IVMS") + 1
    if cfg["mode"] in ("live","readonly"):
        persons, _, errors = fetch_all_data(cfg)
        if errors: print("[!] Предупреждения:", *errors, sep="\n   ")
    else: persons = demo_persons()
    by_toks = {}
    for emp, info in persons.items():
        toks = norm_tokens(info["name"])
        if toks: by_toks.setdefault(toks, []).append((emp, info["name"]))
    filled, multi = 0, []
    for i, rec in enumerate(records):
        if "удал" in str(rec.get("Статус") or "").strip().lower(): continue
        if str(rec.get("ID в IVMS") or "").strip(): continue
        toks = norm_tokens(str(rec.get("ФИО",""))); hits = by_toks.get(toks, [])
        if not hits:
            for pt, pl in by_toks.items():
                if pt < toks: hits.extend(pl)
        emps = {h[0] for h in hits}
        if len(emps) == 1: ws.cell(row=i+2, column=id_col, value=str(next(iter(emps)))); filled += 1
        elif len(emps) > 1: multi.append((rec.get("ФИО"), hits))
    appended = []; jr = {norm_tokens(str(r.get("ФИО",""))) for r in records}; ns = dt.datetime.now().strftime("%d.%m.%Y")
    for emp, info in persons.items():
        toks = norm_tokens(info["name"])
        if any(names_match(toks, jt) for jt in jr): continue
        ws.append([info["name"],"","","","","","","",str(emp),"Активен",f"Автодобавлено ({ns})"]); appended.append(info["name"])
    wb.save(os.path.join(BASE_DIR, secrets.JOURNAL_FILE))
    return filled, appended, multi

def sync_report_text(filled, appended, multi):
    if not filled and not appended and not multi: return "Журнал актуален."
    lines = []
    if filled: lines.append(f"Заполнено ID: {filled}.")
    if appended: lines.append("Добавлены: " + ", ".join(appended[:15]))
    if multi: lines += [f"Неоднозначно: {n} -> {', '.join(h[0] for h in hs)}" for n, hs in multi[:15]]
    return "\n".join(lines)

def delete_user_from_terminal(term, emp_id):
    body = json.dumps({"UserInfoDelCond":{"EmployeeNoList":[{"employeeNo":str(emp_id)}]}})
    st, txt = hikvision.api_call(term["ip"],term["user"],term["pass"],"/ISAPI/AccessControl/UserInfo/Delete?format=json","PUT",body,timeout=20)
    if st == 200: return True, "OK"
    return False, f"HTTP {st} {hikvision.short_error(txt)}"

def do_remove(item, reason, cfg):
    emp_id, name = item["id"], item["name"]
    if cfg["mode"] == "readonly": return f"ОТКАЗ: режим readonly ({name})"
    if cfg["mode"] == "demo": _DEMO_REMOVED.add(emp_id); action = "Удалён (ДЕМО)"
    else:
        results = []; any_ok = False
        for t in cfg["terminals"]:
            ok, msg = delete_user_from_terminal(t, emp_id); results.append(f"{t['ip']}: {'OK' if ok else msg}")
            if ok: any_ok = True
        if not any_ok: return f"ОШИБКА удаления {name}: ни один терминал не подтвердил.\n" + "\n".join(results)
        action = f"Удалён (LIVE): {'; '.join(results)}"
    wb, ws, headers, records = load_journal(); id_col = headers.index("ID в IVMS") + 1; st_col = headers.index("Статус") + 1
    for i, rec in enumerate(records):
        if str(rec.get("ID в IVMS") or "").strip() == str(emp_id).strip():
            ws.cell(row=i+2, column=st_col, value="Удалён с терминалов"); wb.save(os.path.join(BASE_DIR, secrets.JOURNAL_FILE)); break
    seen = demo_seen_by_id().get(emp_id) if cfg["mode"] == "demo" else item.get("seen")
    seen_str = seen.strftime("%d.%m.%Y %H:%M") if seen else "не проходил"
    append_log([dt.datetime.now().strftime("%d.%m.%Y %H:%M"), name, emp_id, item.get("room") or "-", item.get("company") or "-", seen_str, reason, action, "оператор"])
    return f"{name}: {action}"

def append_log(entry):
    path = os.path.join(BASE_DIR, secrets.LOG_FILE)
    if os.path.exists(path): wb = load_workbook(path); ws = wb.active
    else:
        wb = Workbook(); ws = wb.active; ws.title = "Удаления"
        ws.append(["Дата и время","ФИО","ID в IVMS","Комната","Компания-заказчик","Последний проход","Причина","Действие","Подтвердил"])
        for c in range(1,10): ws.cell(row=1, column=c).font = Font(bold=True)
        ws.freeze_panes = "A2"
    ws.append(entry); wb.save(path)

def run_console(cfg):
    items = collect(cfg, secrets.DAYS_THRESHOLD); cands, active = candidates(items, secrets.DAYS_THRESHOLD)
    print(f"Мёртвые души — {dt.date.today().strftime('%d.%m.%Y')}")
    print(f"Режим: {cfg['mode'].upper()}")
    print(f"Людей: {len(items)}. Активных: {len(active)}.")
    if cands:
        print(f"\nКандидаты (не проходили > {secrets.DAYS_THRESHOLD} дн.):")
        for it, seen, idle in cands:
            tail = f"— не проходил {idle} дн. ({seen.strftime('%d.%m.%Y')})" if seen else "— проходов нет"
            print(f"  • {it['name']} (ID {it['id']}, к. {it['room'] or '-'}) {tail}")
    else: print("Тревог нет.")
    return 0

def run_sync_console(cfg):
    print("Синхронизация...")
    try: filled, appended, multi = sync_journal(cfg)
    except Exception as err: print(f"Ошибка: {err}"); return 1
    print(sync_report_text(filled, appended, multi)); return 0

def run_gui(cfg):
    import tkinter as tk
    from tkinter import ttk, messagebox
    items = collect(cfg, secrets.DAYS_THRESHOLD); cands, active = candidates(items, secrets.DAYS_THRESHOLD)
    if not cands:
        root = tk.Tk(); root.title("Сторож"); root.geometry("460x180")
        tk.Label(root, text=f"Всё чисто.\n\nЛюдей: {len(items)}. Активных: {len(active)}.", font=("Segoe UI", 11), justify="center", pady=20).pack(expand=True)
        tk.Button(root, text="Закрыть", command=root.destroy, width=14).pack(pady=8); root.after(15000, root.destroy); root.mainloop(); return 0
    root = tk.Tk(); root.title(f"Сторож — Мёртвые души [{cfg['mode'].upper()}]"); root.geometry("1050x480")
    top = tk.Frame(root); top.pack(fill="x", padx=10, pady=8)
    tk.Label(top, text=f"Не проходили > {secrets.DAYS_THRESHOLD} дн. Режим: {cfg['mode'].upper()}. Людей: {len(items)}.", font=("Segoe UI", 11, "bold")).pack(anchor="w")
    cols = ("Выбор","ФИО","ID","Комната","Компания","Последний проход","Дней")
    tree = ttk.Treeview(root, columns=cols, show="headings", selectmode="none")
    for c, (col, w) in enumerate(zip(cols, [50,230,80,80,180,150,80])):
        tree.heading(c, text=col); tree.column(c, width=w, anchor="center" if c in (0,2,3,5,6) else "w")
    for it, seen, idle in cands:
        last = seen.strftime("%d.%m.%Y %H:%M") if seen else "не проходил"
        tree.insert("", "end", values=("[X]", it["name"], it["id"], it["room"] or "-", it["company"] or "-", last, idle))
    def on_click(event):
        if tree.identify("region", event.x, event.y) == "cell" and tree.identify_column(event.x) == "#1":
            item = tree.identify_row(event.y)
            if item:
                vals = list(tree.item(item, "values")); vals[0] = "[ ]" if vals[0] == "[X]" else "[X]"; tree.item(item, values=vals); return "break"
    tree.bind("<Button-1>", on_click); tree.pack(fill="both", expand=True, padx=10, pady=4)
    bottom = tk.Frame(root); bottom.pack(fill="x", padx=10, pady=8)
    def do_sync():
        try: filled, appended, multi = sync_journal(cfg)
        except Exception as err: messagebox.showerror("Sync", str(err)); return
        messagebox.showinfo("Sync", sync_report_text(filled, appended, multi)); root.destroy(); run_gui(cfg)
    def sel_all():
        for i in tree.get_children(): vals = list(tree.item(i, "values")); vals[0] = "[X]"; tree.item(i, values=vals)
    def desel_all():
        for i in tree.get_children(): vals = list(tree.item(i, "values")); vals[0] = "[ ]"; tree.item(i, values=vals)
    def remove_sel():
        if cfg["mode"] == "readonly": messagebox.showwarning("Отказ", "Режим READONLY"); return
        rows = [tree.item(i, "values") for i in tree.get_children() if tree.item(i, "values")[0] == "[X]"]
        if not rows: messagebox.showinfo("Сторож", "Не выбран."); return
        if not messagebox.askyesno("Подтверждение", f"Удалить {len(rows)} чел.?\n" + "\n".join(f"• {r[1]} (ID {r[2]})" for r in rows)): return
        results = []
        for r in rows:
            for it, _, _ in cands:
                if str(it["id"]) == str(r[2]): results.append(do_remove(it, "Удалён из окна", cfg)); break
        messagebox.showinfo("Результат", "\n".join(results)); root.destroy(); run_gui(cfg)
    tk.Button(bottom, text="Синхронизировать", command=do_sync, width=18).pack(side="left", padx=3)
    tk.Button(bottom, text="Выделить всех", command=sel_all, width=15).pack(side="left", padx=3)
    tk.Button(bottom, text="Снять все", command=desel_all, width=15).pack(side="left", padx=3)
    tk.Button(bottom, text="Удалить выбранных", command=remove_sel, bg="#d9534f", fg="white", width=22).pack(side="left", padx=8)
    tk.Button(bottom, text="Закрыть", command=root.destroy, width=12).pack(side="right", padx=3)
    root.mainloop(); return 0

def main():
    cfg = {"mode": secrets.MODE, "terminals": secrets.get_terminals()}
    if cfg["mode"] not in ("demo","readonly","live"): cfg["mode"] = "demo"
    if "--check" in sys.argv: return run_console(cfg)
    if "--sync" in sys.argv: return run_sync_console(cfg)
    try: return run_gui(cfg)
    except Exception as err: print(f"Окно не открылось ({err}). Отчёт в консоли:"); return run_console(cfg)

if __name__ == "__main__": sys.exit(main())
