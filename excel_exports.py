"""Ready-to-read Excel export builders shared by the HTTP endpoints and the
automatic snapshot sidecars in backups/ready_exports/ — those are written on
every backup so the key views (Available Stock, Sell Record) can be opened
straight in Excel even when the app itself won't start.
"""
import datetime
import io
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties

_TITLE_FILL = PatternFill("solid", fgColor="00B0F0")
_THIN = Side(style="thin", color="9E9E9E")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _sheet_title(name: str, used: set) -> str:
    """Excel sheet names: max 31 chars, none of []:*?/\\, unique."""
    base = re.sub(r"[\[\]:*?/\\]", " ", str(name)).strip()[:31] or "Sheet"
    title, n = base, 2
    while title.lower() in used:
        suffix = f" ({n})"
        title = base[:31 - len(suffix)] + suffix
        n += 1
    used.add(title.lower())
    return title


def _fill_available_sheet(ws, keys, stock, booked, title="Available Stock"):
    """One sheet in the manual layout: NO | Model | Brand | TOTAL | Booking | Balance."""
    ws.sheet_view.zoomScale = 85

    ws.merge_cells("A1:F1")
    t = ws["A1"]
    t.value = title
    t.font = Font(bold=True, size=14)
    t.fill = _TITLE_FILL
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    headers = ["NO.", "Model", "Brand", "TOTAL", "Booking", "Balance"]
    center = Alignment(horizontal="center", vertical="center")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=c, value=h)
        cell.font = Font(bold=True)
        cell.alignment = center
        cell.border = _BORDER
    ws.auto_filter.ref = "A2:F2"
    ws.freeze_panes = "A3"

    num_fmt = "0.00"
    for i, (brand, model) in enumerate(keys, 1):
        r = i + 2
        total = stock.get((brand, model), 0) + booked.get((brand, model), 0)
        bking = booked.get((brand, model), 0)
        balance = total - bking
        vals = [i, model, brand, total, bking]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.border = _BORDER
            cell.alignment = center
        for c in (4, 5):
            ws.cell(row=r, column=c).number_format = num_fmt
        bal = ws.cell(row=r, column=6, value=f"=D{r}-E{r}")
        bal.number_format = num_fmt
        bal.border = _BORDER
        bal.alignment = center
        if balance <= 0:
            bal.font = Font(color="FF0000")

    for col, w in zip("ABCDEF", (10.3, 29.0, 11.9, 13.4, 13.9, 13.6)):
        ws.column_dimensions[col].width = w


def _count_stock(records, now):
    """({(brand, model): in-stock units}, {(brand, model): booked units}).
    Booked = sold with a Date Out still in the future, or a held booking whose date
    has arrived but that nobody has released yet."""
    from stock_store import IN_STOCK, SOLD, is_held, parse_datetime_safe

    stock, booked = {}, {}
    for rec in records:
        status = str(rec.get("Status") or "").strip()
        key = (str(rec.get("Brand") or "").strip() or "UNBRANDED",
               str(rec.get("Model") or "").strip())
        if status == IN_STOCK:
            stock[key] = stock.get(key, 0) + 1
        elif status == SOLD:
            dt = parse_datetime_safe(str(rec.get("Date Out") or ""))
            if is_held(rec.get("Batch")) or (dt and dt > now):
                booked[key] = booked.get(key, 0) + 1
    return stock, booked


def _booked_who(records, now):
    """{(brand, model): [[customer, units, [serials]], ...]} for the booked units (same rule as _count_stock)."""
    from stock_store import SOLD, is_held, parse_datetime_safe

    who = {}
    for rec in records:
        if str(rec.get("Status") or "").strip() != SOLD:
            continue
        dt = parse_datetime_safe(str(rec.get("Date Out") or ""))
        if not (is_held(rec.get("Batch")) or (dt and dt > now)):
            continue
        key = (str(rec.get("Brand") or "").strip() or "UNBRANDED", str(rec.get("Model") or "").strip())
        cust = str(rec.get("Customer") or "").strip() or "?"
        serial = str(rec.get("Serial") or "").strip()
        lst = who.setdefault(key, [])
        for e in lst:
            if e[0] == cust:
                e[1] += 1
                e[2].append(serial)
                break
        else:
            lst.append([cust, 1, [serial]])
    return who


def _fill_broken_sheet(ws, broken):
    """'Broken' sheet: NO | SERIAL/DESC | MODEL | CUSTOMER | NOTES."""
    center = Alignment(horizontal="center", vertical="center")
    for c, h in enumerate(["NO", "SERIAL/DESC", "MODEL", "CUSTOMER", "NOTES"], 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = Font(bold=True)
        cell.alignment = center
        cell.border = _BORDER
    ws.auto_filter.ref = "A1:E1"
    ws.freeze_panes = "A2"
    for i, (serial, model, customer, notes) in enumerate(broken, 1):
        for c, v in enumerate((i, serial, model, customer, notes), 1):
            cell = ws.cell(row=i + 1, column=c, value=v)
            cell.border = _BORDER
            if c == 1:
                cell.alignment = center
    for col, w in zip("ABCDE", (6.0, 18.0, 24.0, 18.0, 40.0)):
        ws.column_dimensions[col].width = w


def _broken_rows(records, returns):
    """Units that are Quarantined right now. Released units flip back to
    In Stock (and their Returns entry to 'Restocked'), so they drop out on
    their own. Notes come from the latest open 'Quarantined' Returns entry."""
    from stock_store import QUARANTINED

    def k(r):
        return (str(r.get("Serial") or "").strip().lower(),
                str(r.get("Model") or "").strip().lower())

    notes = {}
    for ret in returns or []:
        if str(ret.get("Action") or "").strip() == "Quarantined":
            notes[k(ret)] = str(ret.get("Notes") or "").strip()   # last one wins
    rows = []
    for rec in records:
        if str(rec.get("Status") or "").strip() == QUARANTINED:
            rows.append((str(rec.get("Serial") or "").strip(),
                         str(rec.get("Model") or "").strip(),
                         str(rec.get("Customer") or "").strip(),
                         notes.get(k(rec), "")))
    rows.sort(key=lambda r: (r[1].upper(), r[0].upper()))
    return rows


def build_available_workbook(records, now=None, brands=None, returns=None) -> bytes:
    """Per-model summary in the user's manual 'Available Stock' layout:
    NO | Model | Brand | TOTAL | Booking | Balance.
    TOTAL = physical units (in stock + booked for future dispatch);
    Balance = TOTAL - Booking = what can still be dispatched today.

    brands=None  -> one 'Available' sheet with every brand (the default export).
    brands=[...] -> one sheet per chosen brand (brands with no units are
                    skipped); returns b"" when nothing is left to export.

    The full export (brands=None) also gets a 'Broken' sheet listing the units
    that are Quarantined right now (omitted when there are none). Per-brand
    exports never include it."""
    now = now or datetime.datetime.now()
    stock, booked = _count_stock(records, now)

    keys = sorted(set(stock) | set(booked),
                  key=lambda k: (k[0].upper(), k[1].upper()))

    wb = Workbook()
    if brands is None:
        ws = wb.active
        ws.title = "Available"
        _fill_available_sheet(ws, keys, stock, booked)
        broken = _broken_rows(records, returns)
        if broken:
            _fill_broken_sheet(wb.create_sheet("Broken"), broken)
    else:
        wanted = []
        for b in brands:
            b = str(b).strip().upper()
            if b and b not in wanted:
                wanted.append(b)
        used, first = set(), True
        for b in sorted(wanted):
            bkeys = [k for k in keys if k[0].upper() == b]
            if not bkeys:
                continue                      # brand with no units: no sheet
            ws = wb.active if first else wb.create_sheet()
            first = False
            brand_name = bkeys[0][0]
            ws.title = _sheet_title(brand_name, used)
            _fill_available_sheet(ws, bkeys, stock, booked,
                                  title=f"Available Stock - {brand_name}")
        if first:
            return b""

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


_GROUP_FILL = PatternFill("solid", fgColor="A5A5A5")
# Same look as the hand-made Available sheet: Times New Roman 11, black thin borders
_MFONT = "Times New Roman"
_MBLACK = Side(style="thin", color="000000")
_MBORDER = Border(left=_MBLACK, right=_MBLACK, top=_MBLACK, bottom=_MBLACK)


def _roman(n: int) -> str:
    out = ""
    for v, sym in ((10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        while n >= v:
            out += sym
            n -= v
    return out


# these categories only hold indoor/outdoor SETS: a model without a pair goes to "Other"
_PAIR_REQUIRED = {"wall mounted", "ceiling cassette", "conceal duct"}


def _looks_outdoor(model):
    """Daikin outdoor models start with R (RZFC.., RC.., RKU..), indoor with F."""
    return bool(re.match(r"^R", str(model or "").strip(), re.I))


def _manual_groups(stock, booked, catalog, who=None):
    """Group the stock into the manual layout.
    Returns [(category, [row dict, ...]), ...] - categories in catalog order,
    empty ones left out, 'Other' (models without a pair in the three set
    categories, and models not in the catalog) last.
    Inside a category the Inverter rows come first, then other types, then
    Non inverter (catalog order inside each).

    A row can list several interchangeable outdoor models, and the same outdoor
    models can be listed by several indoor rows: their stock is ONE pool that
    the indoor rows use in catalog order (first listed outdoor first)."""
    from model_catalog import split_pair

    keys = set(stock) | set(booked)
    order = {}
    for e in catalog:
        order.setdefault(e["category"] or "Other", len(order))

    def counts(key):
        return stock.get(key, 0), booked.get(key, 0)

    whoq = {k: [[e[0], e[1], list(e[2])] for e in v] for k, v in (who or {}).items()}

    def take_who(key, name, n, role="x"):
        """The first n booked units of this model as [(model, customer, [serials])] (for the cell comment)."""
        out = []
        for e in whoq.get(key, []):
            if n <= 0:
                break
            m = min(n, e[1])
            if m:
                out.append((name, e[0], e[2][:m], role))
                e[2] = e[2][m:]
                e[1] -= m
                n -= m
        return out

    # indoor first: a row typed the other way round (outdoor in the Model column) is turned
    # round; rows with the same indoor are merged (outdoors added in order)
    ents, by_in = [], {}
    for e in catalog:
        model, outs = e["model"], split_pair(e["pair"])
        if len(outs) == 1 and _looks_outdoor(model) and not _looks_outdoor(outs[0]):
            model, outs = outs[0], [model]
        outs = [o for o in outs if o.lower() != model.lower()]
        t = by_in.get(model.lower())
        if t:
            have = {o.lower() for o in t["outs"]}
            t["outs"] += [o for o in outs if o.lower() not in have]
            continue
        t = {"model": model, "category": e["category"], "type": e["type"], "hp": e["hp"], "outs": outs}
        by_in[model.lower()] = t
        ents.append(t)
    outdoor_of = {}                      # outdoor (lower) -> how many indoor rows list it
    for t in ents:
        for o in t["outs"]:
            outdoor_of[o.lower()] = outdoor_of.get(o.lower(), 0) + 1

    kmap = {(b, m.lower()): (b, m) for b, m in keys}
    brands = {b for b, _ in keys}
    pool, last_row = {}, {}              # (brand, outdoor lower) -> [stock, booked] left / last row that lists it
    rows, consumed = [], set()
    for t in ents:
        if not t["outs"] and outdoor_of.get(t["model"].lower()):
            continue                     # listed as another row's outdoor: shown in that set
        for b in sorted(brands):
            ik = kmap.get((b, t["model"].lower()))
            oks = [kmap.get((b, o.lower())) for o in t["outs"]]
            if not ik and not any(oks):
                continue
            if not t["outs"]:
                consumed.add(ik)
                s, bk = counts(ik)
                cat = t["category"] or "Other"
                note = ""
                if cat.lower() in _PAIR_REQUIRED:
                    note = f"No pair set for {cat} in model_catalog.xlsx"
                    cat = "Other"
                rows.append({"cat": cat, "ord": len(rows), "type": t["type"],
                             "model": ik[1], "hp": t["hp"], "brand": b,
                             "stock": s, "booked": bk, "note": note,
                             "who": take_who(ik, ik[1], bk, "x")})
                continue
            si, bi = counts(ik) if ik else (0, 0)
            iname = ik[1] if ik else t["model"]
            # Phase 1 - sets you can sell now: indoors in stock pair with outdoors in stock, trying the
            # outdoors in the catalog order (the next outdoor takes the indoors the first one cannot).
            # Phase 2 - booked sets: booked indoors (and stock indoors that only have a booked outdoor)
            # pair with booked outdoors first, then count as a booked set on a free outdoor without using it up.
            parts = []
            for o, ok in zip(t["outs"], oks):
                oname = ok[1] if ok else o
                if ok:
                    consumed.add(ok)
                if (b, o.lower()) not in pool:
                    so, bo = counts(ok) if ok else (0, 0)
                    pool[(b, o.lower())] = [so, bo]            # [in-stock outdoors not on a row, booked outdoors left]
                parts.append([o, oname, 0, 0, ok])             # outdoor, name, sellable, booked, catalog key
            si_left = si
            for p in parts:
                rem = pool[(b, p[0].lower())]
                p[2] = min(si_left, rem[0])
                rem[0] -= p[2]
                si_left -= p[2]
            need2 = si_left + bi
            bo_pcs = [0] * len(parts)                          # booked outdoor pieces shown on each row
            for n, p in enumerate(parts):
                rem = pool[(b, p[0].lower())]
                tb = min(need2, rem[1])
                rem[1] -= tb
                need2 -= tb
                p[3] += tb
                bo_pcs[n] = tb
            for p in parts:
                f = min(need2, pool[(b, p[0].lower())][0])
                need2 -= f
                p[3] += f
            if ik:
                consumed.add(ik)
            # one row per outdoor that really supplies units: always one indoor + one outdoor.
            # An indoor that uses none of its outdoors keeps one row with the first outdoor.
            used = [(p, bo_pcs[n]) for n, p in enumerate(parts) if p[2] + p[3]] or [(parts[0], 0)]
            bi_left = bi
            lone = need2                        # indoor units left without an outdoor
            for n, (p, tbo) in enumerate(used):
                o, oname, sell, bk_n, ok = p
                take = sell + bk_n
                ib = min(take, bi_left)                 # booked indoor units on this row
                bi_left -= ib
                note = f"{lone} x {iname} without outdoor" if lone and n == len(used) - 1 else ""   # who booked what: see the Booking cell comment
                row = {"cat": t["category"] or "Other", "ord": len(rows), "type": t["type"],
                       "model": f"{iname}/{oname}", "hp": t["hp"], "brand": b,
                       "stock": sell, "booked": bk_n, "note": note,
                       "who": (take_who(ik, iname, ib, "i") if ik else []) + (take_who(ok, oname, tbo, "o") if ok else [])}
                rows.append(row)
                last_row[(b, o.lower())] = (row, oname)
            if bi_left and ik:                  # booked indoors that found no outdoor
                rows[-1]["who"] = rows[-1]["who"] + take_who(ik, iname, bi_left, "i")
            for o, oname, _, _, _ in parts:     # an unused outdoor can still show its leftover on the last row
                last_row.setdefault((b, o.lower()), (rows[-1], oname))
    for (b, o), (row, oname) in last_row.items():     # outdoor units nobody used
        bl = pool.get((b, o), [0, 0])[1]                # booked outdoors no set row showed: keep them in the comment
        if bl and kmap.get((b, o)):
            row["who"] = row["who"] + take_who(kmap[(b, o)], oname, bl, "o")
        left = pool.get((b, o), [0, 0])[0]       # in-stock outdoors that no set row uses
        if left > 0:
            row["note"] = "; ".join(x for x in (row["note"], f"{left} x {oname} without indoor") if x)

    def place(r):
        # Inverter first, then the other types, Non inverter last; catalog order inside each
        t = (r["type"] or "").strip().lower()
        rank = 0 if t == "inverter" else (2 if t.startswith("non") else 1)
        return (rank, r["ord"])

    groups = {}
    for r in rows:
        groups.setdefault(r["cat"], []).append(r)
    out = [(c, sorted(groups[c], key=lambda r: r["ord"] if c == "Other" else place(r)))
           for c in sorted(groups, key=lambda c: order.get(c, 10**6))]

    other = [r for g in out if g[0] == "Other" for r in g[1]]
    for k in sorted(keys - consumed, key=lambda k: (k[0].upper(), k[1].upper())):
        s, bk = counts(k)
        other.append({"cat": "Other", "ord": 0, "type": "", "model": k[1], "hp": "",
                      "brand": k[0], "stock": s, "booked": bk,
                      "note": "Not in model_catalog.xlsx", "who": take_who(k, k[1], bk, "x")})
    if other:
        out = [g for g in out if g[0] != "Other"]
        out.append(("Other", other))
    return out


def _fill_manual_sheet(ws, groups, title="Available Stock"):
    """NO | Type | Model | Horse power | Brand | TOTAL | Booking | Balance
    with a numbered (I, II, ...) grey heading row for each group."""
    ws.sheet_view.zoomScale = 85
    has_note = any(r["note"] for _, rows in groups for r in rows)
    last = "H"                  # the printed table ends at Balance; Note sits outside it
    ncols = 8
    center = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(f"A1:{last}1")
    t = ws["A1"]
    t.value = title
    t.font = Font(name=_MFONT, bold=True, size=20, color="000000")
    t.fill = _TITLE_FILL
    t.border = _MBORDER
    t.alignment = center
    ws.row_dimensions[1].height = 36.5

    heads = ["NO.", "Type", "Model", "Horse power", "Brand", "TOTAL", "Booking", "Balance"]
    for c, h in enumerate(heads, 1):
        cell = ws.cell(row=2, column=c, value=h)
        cell.font = Font(name=_MFONT, bold=True, size=11, color="000000")
        cell.fill = _TITLE_FILL
        cell.alignment = center
        cell.border = _MBORDER
    if has_note:                # for your own eyes only: same font and colour as the table, no fill / borders, not printed
        nh = ws.cell(row=2, column=9, value="Note")
        nh.font = Font(name=_MFONT, bold=True, size=11, color="000000")
        nh.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 28.5
    ws.freeze_panes = "A3"

    r = 3
    for gi, (cat, rows) in enumerate(groups, 1):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = _GROUP_FILL
            cell.border = _MBORDER
            cell.font = Font(name=_MFONT, bold=True, size=11, color="000000")
        ws.cell(row=r, column=1, value=_roman(gi)).alignment = center
        ws.cell(row=r, column=2, value=cat).alignment = Alignment(vertical="center")
        ws.row_dimensions[r].height = 24.5
        r += 1
        for i, row in enumerate(rows, 1):
            total = row["stock"] + row["booked"]
            vals = [i, row["type"], row["model"], row["hp"], row["brand"], total, row["booked"]]
            for c, v in enumerate(vals, 1):
                ws.cell(row=r, column=c, value=v if v != "" else None)
            ws.cell(row=r, column=8, value=f"=F{r}-G{r}")
            if row["booked"] and row.get("who"):          # hover the Booking number: who booked what
                by_cust = {}                       # customer -> {model: [serials]}, indoor / outdoor / single counts
                for mname, cust, sers, role in row["who"]:
                    d = by_cust.setdefault(cust, {"m": {}, "i": 0, "o": 0, "x": 0})
                    d["m"].setdefault(mname, []).extend(sers)
                    d[role] += len(sers)
                blocks, longest = [], 0
                for cust, d in by_cust.items():
                    sets = min(d["i"], d["o"])                         # complete indoor + outdoor sets
                    pcs = d["i"] + d["o"] - 2 * sets + d["x"]          # single units
                    parts = ([f"{sets}Set"] if sets else []) + ([f"{pcs}PCS"] if pcs else [])
                    lines = [f"BOOKED ({' + '.join(parts)}) : {cust}"] + \
                            [f"{m} ({len(v)}PCS) : {' , '.join(v)}" for m, v in d["m"].items()]
                    longest = max(longest, *(len(x) for x in lines))
                    blocks.append("\n".join(lines))
                cm = Comment("\n\n".join(blocks), "VRE AC Stock")
                cm.width = max(220, 8 * longest + 30)
                cm.height = 20 * (sum(b.count("\n") + 1 for b in blocks) + len(blocks)) + 20
                ws.cell(row=r, column=7).comment = cm
            if has_note and row["note"]:
                nc = ws.cell(row=r, column=9, value=row["note"])
                nc.font = Font(name=_MFONT, size=11, color="000000")
                nc.alignment = Alignment(horizontal="left", vertical="center")
            for c in range(1, ncols + 1):
                cell = ws.cell(row=r, column=c)
                cell.border = _MBORDER
                cell.alignment = center
                cell.font = Font(name=_MFONT, size=11, color="000000")
                if c == 4:
                    cell.number_format = "0.0"
                elif c in (6, 7, 8):
                    cell.number_format = "0.00"
            if row["stock"] <= 0:
                ws.cell(row=r, column=8).font = Font(name=_MFONT, size=11, color="9C0006")
            ws.row_dimensions[r].height = 24.5
            r += 1

    widths = [8.73, 18.18, 36.45, 14.18, 14.45, 13.73, 14.09, 15.0] + ([40.0] if has_note else [])
    # same widths as the hand-made sheet; only the Brand column grows when a
    # brand name would be cut off (e.g. "DAIKIN-AIR CONDITIONER")
    longest = max((len(r["brand"]) for _, rows in groups for r in rows), default=0)
    widths[4] = max(widths[4], min(longest * 1.15 + 2, 32.0))
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + c)].width = w

    # printing like the hand-made sheet: portrait A4, fit to one page wide, centred,
    # and only NO. .. Balance (the Note column is not printed)
    ws.print_area = f"A1:H{r - 1}"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True


def build_available_manual_workbook(records, now=None, returns=None, catalog=None, brands=None) -> bytes:
    """Available Stock in the manual (hand-made) layout: groups I, II, III...
    with indoor/outdoor sets on one row, driven by model_catalog.xlsx
    (`catalog` = model_catalog.load_catalog()). Adds the 'Broken' sheet
    (quarantined units) exactly like the standard full export."""
    import model_catalog

    now = now or datetime.datetime.now()
    if catalog is None:
        catalog = model_catalog.seed_entries()
    stock, booked = _count_stock(records, now)
    who = _booked_who(records, now)
    wb = Workbook()
    if brands:                       # ticked brands: one sheet per brand, each in the group (pair) layout
        want = []
        for b in brands:
            b = str(b).strip().upper()
            if b and b not in want:
                want.append(b)
        used, first = set(), True
        for b in sorted(want):
            st = {k: v for k, v in stock.items() if k[0].upper() == b}
            bk = {k: v for k, v in booked.items() if k[0].upper() == b}
            groups = _manual_groups(st, bk, catalog, who)
            if not groups:
                continue                  # brand with no units: no sheet
            name = next(k[0] for k in list(st) + list(bk))
            ws = wb.active if first else wb.create_sheet()
            first = False
            ws.title = _sheet_title(name, used)
            _fill_manual_sheet(ws, groups, title=f"Available Stock - {name}")
        if first:
            return b""
        records = [r for r in records if str(r.get("Brand") or "").strip().upper() in set(want)]
    else:
        ws = wb.active
        ws.title = "Available"
        _fill_manual_sheet(ws, _manual_groups(stock, booked, catalog, who))
    broken = _broken_rows(records, returns)
    if broken:
        _fill_broken_sheet(wb.create_sheet("Broken"), broken)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _warranty_label(w: dict) -> str:
    """Same wording the app shows: 'Active · 366 days' / Expiring / Expired."""
    if w.get("pending"):
        return "Not started"
    st, days = w.get("status"), w.get("daysRemaining")
    if st == "active":
        return f"Active · {days} days"
    if st == "expiring":
        return f"Expiring · {days} days"
    if st == "expired":
        return "Expired"
    return "—"


def sell_rows(track: list[dict], now=None) -> list[dict]:
    """store.track_list() dicts -> the row shape build_sell_workbook writes."""
    from stock_store import is_held, parse_datetime_safe

    now = now or datetime.datetime.now()
    rows = []
    for r in track:
        dt = parse_datetime_safe(str(r.get("dateOut") or ""))
        rows.append({
            "model": r.get("model", ""), "serial": r.get("serial", ""),
            "dateIn": r.get("dateIn", ""), "dateOut": r.get("dateOut", ""),
            "customer": r.get("customer", ""),
            "wstatus": _warranty_label(r.get("warranty") or {}),
            "wexpiry": (r.get("warranty") or {}).get("expiry", ""),
            "status": ("Due" if (dt and dt <= now) else "Booked")
                      if (is_held(r.get("batch")) or (dt and dt > now)) else "Dispatched",
        })
    return rows


def _fill_sell_sheet(ws, rows: list[dict], title: str = "Sell Records") -> None:
    """One row per sold unit: NO | Model | Serial | Date In | Dispatched At |
    Customer | Warranty Status | Warranty Expiry | Status."""
    ws.sheet_view.zoomScale = 85

    headers = ["NO.", "Model", "Serial Num/Desc", "Date In", "Dispatched At",
               "Customer Destination", "Warranty Status", "Warranty Expiry",
               "Status"]
    ws.merge_cells("A1:I1")
    t = ws["A1"]
    t.value = str(title or "Sell Records")[:80]
    t.font = Font(bold=True, size=14)
    t.fill = _TITLE_FILL
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    center = Alignment(horizontal="center", vertical="center")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=c, value=h)
        cell.font = Font(bold=True)
        cell.alignment = center
        cell.border = _BORDER
    ws.auto_filter.ref = "A2:I2"
    ws.freeze_panes = "A3"

    for i, row in enumerate(rows, 1):
        vals = [i,
                row.get("model", ""), row.get("serial", ""),
                row.get("dateIn", ""), row.get("dateOut", ""),
                row.get("customer", ""), row.get("wstatus", ""),
                row.get("wexpiry", ""), row.get("status", "Dispatched")]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=i + 2, column=c, value=v)
            cell.border = _BORDER
            cell.alignment = center

    for col, w in zip("ABCDEFGHI", (7, 24, 22, 14, 18, 24, 16, 16, 12)):
        ws.column_dimensions[col].width = w


def build_sell_workbook(rows: list[dict], title: str = "Sell Records") -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sell Record"
    _fill_sell_sheet(ws, rows, title)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_sell_workbook_multi(sheets: list[dict]) -> bytes:
    """One workbook, one sheet per customer: sheets = [{name, title, rows}, ...]."""
    wb = Workbook()
    used: set = set()
    first = True
    for sh in sheets:
        ws = wb.active if first else wb.create_sheet()
        first = False
        ws.title = _sheet_title(sh.get("name") or "Customer", used)
        _fill_sell_sheet(ws, sh.get("rows") or [], sh.get("title") or ws.title)
    if first:                       # no sheets given: still a valid, empty workbook
        _fill_sell_sheet(wb.active, [], "Sell Records")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def write_ready_exports(store, keep: int = 10) -> list[Path]:
    """Drop Available-Stock + Sell-Record workbooks beside the snapshots so a
    crash never leaves the user without a readable copy. Keeps the newest
    `keep` of each kind, overwriting in a loop."""
    from stock_store import DB_PATH

    out_dir = DB_PATH.parent / "backups" / "ready_exports"
    out_dir.mkdir(parents=True, exist_ok=True)
    now = datetime.datetime.now()
    stamp = now.strftime("%Y-%m-%d_%H%M%S")

    written = []
    for prefix, data in (
        ("Available-Stock", build_available_workbook(store.records, now,
                                 returns=store.returns)),
        ("Sell-Record", build_sell_workbook(
            sell_rows(store.track_list(), now),
            f"Sell Record — {now:%Y-%m-%d %H:%M}")),
    ):
        dest = out_dir / f"{prefix}_{stamp}.xlsx"
        i = 2
        while dest.exists():
            dest = out_dir / f"{prefix}_{stamp}_{i}.xlsx"
            i += 1
        dest.write_bytes(data)
        written.append(dest)

    for prefix in ("Available-Stock", "Sell-Record"):
        olds = sorted(out_dir.glob(f"{prefix}_*.xlsx"),
                      key=lambda p: p.stat().st_mtime)
        for f in olds[:-keep]:
            try:
                f.unlink()
            except OSError:
                pass
    return written
