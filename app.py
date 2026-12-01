#!/usr/bin/env python3
"""Gavhar nazorat — Telegram Mini App + бот (битта Railway сервиси).

Муҳит ўзгарувчилари:
  BOT_TOKEN       — @BotFather токени
  ALLOWED_USERS   — рухсат этилган Telegram ID лар (вергул билан)
  DATA_DIR        — Volume папкаси (стандарт /data)
  WEBAPP_URL      — mini app манзили (бўш бўлса RAILWAY_PUBLIC_DOMAIN дан олинади)
  PORT            — Railway ўзи беради
  DEV_NO_AUTH=1   — фақат локал синов учун: Telegram текширувисиз (DEV_USER ID билан)
"""
import asyncio
import datetime as dt
import hashlib
import hmac
import json
import logging
import os
import re
import tempfile
import time
from pathlib import Path
from urllib.parse import parse_qsl

from aiohttp import web

import bot as B
import nazorat as N

log = logging.getLogger("gavhar-app")
BASE = Path(__file__).resolve().parent
TOKEN = os.environ.get("BOT_TOKEN", "")
PORT = int(os.environ.get("PORT", "8080"))
DEV = os.environ.get("DEV_NO_AUTH") == "1"
WEBAPP_URL = os.environ.get("WEBAPP_URL") or (
    f"https://{os.environ['RAILWAY_PUBLIC_DOMAIN']}" if os.environ.get("RAILWAY_PUBLIC_DOMAIN") else "")
TG_APP = None  # telegram Application (ҳисобот юбориш учун)


# ---------------- Telegram initData текшируви ----------------
def verify_init_data(init_data: str):
    if DEV:
        return int(os.environ.get("DEV_USER", "0") or 0)
    if not init_data or not TOKEN:
        return None
    pairs = dict(parse_qsl(init_data, keep_blank_values=True))
    h = pairs.pop("hash", None)
    if not h:
        return None
    dcs = "\n".join(f"{k}={v}" for k, v in sorted(pairs.items()))
    secret = hmac.new(b"WebAppData", TOKEN.encode(), hashlib.sha256).digest()
    calc = hmac.new(secret, dcs.encode(), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(calc, h):
        return None
    if time.time() - int(pairs.get("auth_date", "0")) > 7 * 86400:
        return None
    try:
        return int(json.loads(pairs.get("user", "{}")).get("id"))
    except (TypeError, ValueError):
        return None


PERM_MAP = {("GET", "/api/holat"): "holat", ("GET", "/api/fakturalar"): "faktura", ("GET", "/api/xatolar"): "xatolar",
            ("GET", "/api/transhlar"): "transhlar", ("POST", "/api/transh/tekshir"): "transh_qoshish",
            ("POST", "/api/transh"): "transh_qoshish", ("POST", "/api/transh/yop"): "transh_qoshish",
            ("POST", "/api/chegara"): "transh_qoshish", ("POST", "/api/vozvrat/yop"): "transh_qoshish", ("POST", "/api/transh/faol"): "transh_qoshish", ("POST", "/api/transh/ochir"): "transh_qoshish",
            ("POST", "/api/transh/tahrir"): "transh_qoshish", ("POST", "/api/vozvrat/faol"): "transh_qoshish",
            ("POST", "/api/vozvrat/qism"): "transh_qoshish", ("POST", "/api/fiks"): "vozvrat_yuklash", ("GET", "/api/vozvrat/tovarlar"): "transhlar", ("POST", "/api/vozvrat/excel"): "hisobot", ("POST", "/api/oylar/excel"): "hisobot", ("POST", "/api/fiks/tahrir"): "transh_qoshish", ("POST", "/api/vozvrat/tahrir"): "transh_qoshish", ("POST", "/api/vozvrat/ochir"): "transh_qoshish", ("POST", "/api/fiks/faol"): "vozvrat_yuklash", ("GET", "/api/sozlama"): "transhlar", ("POST", "/api/seriya"): "transh_qoshish", ("POST", "/api/qqs"): "transh_qoshish", ("POST", "/api/qqs/metall"): "transh_qoshish", ("POST", "/api/hisobot"): "hisobot",
            ("POST", "/api/xatolar/excel"): "hisobot", ("POST", "/api/faktura/excel"): "hisobot"}


@web.middleware
async def auth_mw(request, handler):
    if request.path.startswith("/api/"):
        uid = verify_init_data(request.headers.get("X-Init-Data", ""))
        if uid is None:
            return web.json_response({"error": "Telegram орқали очинг"}, status=401)
        if not DEV and not B.allowed_id(uid):
            return web.json_response({"error": f"Рухсат йўқ. ID: {uid}"}, status=403)
        request["uid"] = uid
        need = PERM_MAP.get((request.method, request.path))
        if need and not DEV and not B.has_perm(uid, need):
            return web.json_response({"error": f"Рухсат йўқ: {B.PERMS[need]}"}, status=403)
    return await handler(request)


# ---------------- ҳисоб ----------------
def state():
    cfg = B.load_cfg()
    rets = N.load_returns(str(B.VOZVRAT))
    rows, trs = N.compute(cfg, N.load_ledger(str(B.LEDGER)), rets)
    st = N.stats(rows, trs)
    # ⏸ ўчирилган эски возвратлар (Excel рўйхат, 2-қисм) Holat да кўрсатилмайди — ҳозир возврат ой фиксацияси бўйича
    st["vozvrat"] = N.returns_stats(rets) if (cfg.get("vozvrat_1") or {}).get("faol", True) else dict(n=0)
    st["qismlar"] = [q for q in N.qism_stats(cfg) if q.get("faol") is not False and not (cfg.get("oy_boshi") or {}).get("sana")]
    st["vozvrat"]["yopilgan"] = (cfg.get("vozvrat_1") or {}).get("yopilgan_sana")
    st["fiks"] = [f for f in N.fiks_stats(cfg) if f["faol"]]
    st["nazorat"] = N.fiks_nazorat(rows, cfg)
    return cfg, rows, trs, st


def r2(x, n=2):
    return None if x is None else round(float(x), n)


def row_json(r):
    return dict(sana=r["sana"], faktura=r["faktura"], filial=r["filial"], kod=r["kod"], nomi=r["nomi"],
                kategoriya=r["kategoriya"], tur=r["tur"], gramm=r2(r["gramm"]), summa=r2(r["summa"]),
                fakt_1gr=r2(r.get("fakt_1gr")), hisob_1gr=r2(r.get("hisob_1gr")), farq_gr=r2(r.get("farq_gr")),
                farq=r2(r.get("farq")), holat=r.get("holat"), izoh=r.get("izoh"), transh=r.get("transh"),
                natija=r.get("natija"), asos=r.get("asos"), xato_turi=r.get("xato_turi"),
                vozvrat_qism=r.get("vozvrat_qism"), vozvrat_manba=r.get("vozvrat_manba"), fiks_ortiq=r2(r.get("fiks_ortiq")))


def sana_transh(cfg, sana):
    """Фактура тўлиқ возврат бўлса — шу санада амалда бўлган транш."""
    trs = sorted(cfg.get("transhlar", []), key=lambda t: t["sana"])
    if not trs:
        return None
    cand = [t for t in trs if t["sana"] <= (sana or "9999")] or trs[:1]
    return cand[-1]["no"]


def transh_no(r):
    m = re.search(r"№(\d+)", r.get("transh") or "")
    return int(m.group(1)) if m else None


def invoices(rows, cfg):
    """Фактуралар (фактура № + филиал + сана) — транш бўйича гуруҳланган."""
    inv = {}
    rows_by = {}
    for r in rows:
        rows_by.setdefault((r["faktura"], r["filial"], r["sana"]), []).append(r)
    for r in rows:
        k = (r["faktura"], r["filial"], r["sana"])
        a = inv.get(k)
        if a is None:
            a = inv[k] = dict(key="|".join(k), faktura=r["faktura"], filial=r["filial"], sana=r["sana"], transh=transh_no(r),
                              n=0, gramm=0.0, fakt=0.0, hisob=0.0, bad=0, qimmat=0.0, vozvrat=0, turlar={})
        if a["transh"] is None:
            a["transh"] = transh_no(r)
        a.setdefault("trs", set()).update(int(x) for x in re.findall(r"№(\d+)", str(r.get("transh") or "")))
        a["n"] += 1
        a["yuk"] = max(a.get("yuk", -1), r.get("_i", -1))  # юкланиш тартиби
        if r.get("transh") == "возврат":
            a["vozvrat"] += 1
            a.setdefault("vlist", []).append(dict(tur=r["tur"], gramm=r2(r["gramm"]), narx=r2(r.get("hisob_1gr")), summa=r2(r["summa"]),
                                                  kod=r["kod"], qism=r.get("vozvrat_qism") or 1, manba=r.get("vozvrat_manba") or ""))
        a["gramm"] += r["gramm"] or 0
        a["fakt"] += r["summa"] or 0
        a["hisob"] += r.get("hisob") or 0
        isbad = str(r.get("holat", "")).startswith("⚠")
        if isbad:
            a["bad"] += 1
            if (r.get("farq") or 0) > 0:
                a["qimmat"] += r["farq"]
        t = a["turlar"].setdefault(r["tur"], dict(tur=r["tur"], n=0, gramm=0.0, fakt=0.0, hisob=0.0, bad=0))
        t["n"] += 1; t["gramm"] += r["gramm"] or 0; t["fakt"] += r["summa"] or 0; t["hisob"] += r.get("hisob") or 0
        t["bad"] += 1 if isbad else 0
    tinfo = {t["no"]: t for t in cfg.get("transhlar", [])}
    out = []
    for a in inv.values():
        if a["transh"] is None:
            a["transh"] = sana_transh(cfg, a["sana"])
        a["xulosa"] = N.faktura_xulosa(rows_by[(a["faktura"], a["filial"], a["sana"])], tinfo)
        a["farq"] = a["fakt"] - a["hisob"]
        a["trs"] = [dict(no=n, sana=tinfo[n]["sana"], birja=tinfo[n].get("birja_999"))
                    for n in sorted(a.pop("trs", set())) if n in tinfo]
        tl = []
        for t in sorted(a["turlar"].values(), key=lambda t: -t["gramm"]):
            g = t["gramm"] or 1
            tl.append(dict(tur=t["tur"], n=t["n"], gramm=r2(t["gramm"]), fakt=r2(t["fakt"]), hisob=r2(t["hisob"]),
                           farq=r2(t["fakt"] - t["hisob"]), fakt_1gr=r2(t["fakt"] / g), hisob_1gr=r2(t["hisob"] / g), bad=t["bad"]))
        a["turlar"] = tl
        for f in ("gramm", "fakt", "hisob", "farq", "qimmat"):
            a[f] = r2(a[f])
        out.append(a)
    out.sort(key=lambda a: (a.get("yuk", -1), a["sana"] or ""), reverse=True)  # охирги юкланган — тепада
    return out


OY_NOMI = ["", "Yanvar", "Fevral", "Mart", "Aprel", "May", "Iyun", "Iyul", "Avgust", "Sentabr", "Oktabr", "Noyabr", "Dekabr"]


def parse_filter(request):
    tr = {int(x) for x in re.findall(r"\d+", request.query.get("tr", ""))}
    oy = request.query.get("oy", "")[:7]
    return tr, oy


def apply_filter(rows, trs, tr, oy):
    """Транш(лар) ва ой бўйича фильтр. Возврат қаторлари ўз фактурасининг траншига тегишли ҳисобланади."""
    inv_tr = {}
    for r in rows:
        k = (r["faktura"], r["filial"], r["sana"])
        if inv_tr.get(k) is None:
            inv_tr[k] = transh_no(r)
    for k, v in inv_tr.items():
        if v is None:  # фактура тўлиқ возврат — шу санадаги транш
            c = [t for t in sorted(trs, key=lambda t: t["sana"]) if t["sana"] <= (k[2] or "9999")]
            inv_tr[k] = c[-1]["no"] if c else None

    def keep(r):
        if oy and not (r["sana"] or "").startswith(oy):
            return False
        if tr:
            n = transh_no(r) or inv_tr.get((r["faktura"], r["filial"], r["sana"]))
            if n not in tr:
                return False
        return True
    return [r for r in rows if keep(r)], [t for t in trs if not tr or t["no"] in tr]


async def api_filtr(request):
    cfg, rows, trs, s = await asyncio.to_thread(state)
    months = sorted({(r["sana"] or "")[:7] for r in rows if r["sana"]}, reverse=True)
    return web.json_response(dict(
        transhlar=[dict(no=t["no"], sana=t["sana"], summa=t["summa"], birja=t["birja"]) for t in sorted(trs, key=lambda t: t["no"])],
        oylar=[dict(oy=m, nomi=f"{OY_NOMI[int(m[5:7])]} {m[:4]}") for m in months]))


async def api_fakturalar(request):
    cfg, rows, trs, s = await asyncio.to_thread(state)
    _, oy = parse_filter(request)
    inv = [a for a in invoices(rows, cfg) if not oy or (a["sana"] or "").startswith(oy)]
    groups = []
    for t in sorted(trs, key=lambda t: t["no"], reverse=True):
        items = [a for a in inv if a["transh"] == t["no"]]
        groups.append(dict(no=t["no"], sana=t["sana"], summa=t["summa"], birja=t["birja"], holat=t["holat"],
                           used=r2(t["used"]), left=r2(t["left"]), pct=r2(t["used"] / t["summa"] * 100, 1) if t["summa"] else 0,
                           count=len(items), n=sum(a["n"] for a in items), gramm=r2(sum(a["gramm"] for a in items)),
                           fakt=r2(sum(a["fakt"] for a in items)), hisob=r2(sum(a["hisob"] for a in items)),
                           farq=r2(sum(a["farq"] for a in items)), bad=sum(1 for a in items if a["bad"]), items=items))
    other = [a for a in inv if a["transh"] not in {t["no"] for t in trs}]
    return web.json_response({"chegara": cfg.get("chegara_usd_gr", 0.3), "groups": groups, "other": other})


async def api_holat(request):
    cfg, rows_all, trs_all, s_all = await asyncio.to_thread(state)
    tr_f, oy = parse_filter(request)
    rows, trs = apply_filter(rows_all, trs_all, tr_f, oy)
    s = N.stats(rows, trs)
    s["vozvrat"] = s_all["vozvrat"]
    s["qismlar"] = s_all.get("qismlar", [])
    s["fiks"] = s_all.get("fiks", [])
    inv = invoices(rows, cfg)
    ok = s["ok"]
    davr = None
    if tr_f or oy:
        rv = [r for r in rows if r.get("transh") == "возврат"]
        okn = [r for r in ok if r.get("transh") != "возврат"]
        davr = dict(oy=oy, oy_nomi=f"{OY_NOMI[int(oy[5:7])]} {oy[:4]}" if oy else "", tr=sorted(tr_f),
                    faktura_soni=len(inv), n=len(rows), gramm=r2(sum(r["gramm"] or 0 for r in rows)),
                    fakt=r2(sum(r["summa"] or 0 for r in ok)), hisob=r2(sum(r["hisob"] or 0 for r in ok)),
                    farq=r2(s["fakt_sum"] - s["hisob_sum"]), qimmat=r2(s["qimmat"]), arzon=r2(s["arzon"]),
                    bad_n=len(s["bad"]), vozvrat_n=len(rv), vozvrat_summa=r2(sum(r["summa"] or 0 for r in rv)),
                    olingan=r2(sum(r["hisob"] or 0 for r in okn)), filiallar=len({r["filial"] for r in rows}))
    days = sorted(s["by_day"])[-30:]
    agg = {}
    for r in ok:
        if r["sana"] in days:
            a = agg.setdefault(r["sana"], [0.0, 0.0, 0])
            a[0] += r["summa"]; a[1] += r["hisob"]; a[2] += 1
    turlar = {}
    for r in rows:
        t = turlar.setdefault(r["tur"], {"tur": r["tur"], "n": 0, "gramm": 0.0, "bad": 0, "farq": 0.0})
        t["n"] += 1; t["gramm"] += r["gramm"] or 0
        if str(r.get("holat", "")).startswith("⚠"):
            t["bad"] += 1; t["farq"] += r.get("farq") or 0
    act = s["active"]
    dates = [r["sana"] for r in rows if r["sana"]]
    return web.json_response(dict(
        given=s["tot_given"], used=r2(s["tot_used"]), left=r2(s["left_total"]),
        active=dict(no=act["no"], sana=act["sana"], birja=act["birja"]) if act else None,
        gramm999=r2(s["left_total"] / act["birja"], 1) if act else None,
        temp=r2(s["temp"], 0), tugash=s["tugash"].isoformat() if s["tugash"] else None,
        fakt=r2(s["fakt_sum"]), hisob=r2(s["hisob_sum"]), farq=r2(s["fakt_sum"] - s["hisob_sum"]),
        qimmat=r2(s["qimmat"]), arzon=r2(s["arzon"]), n=len(rows), bad_n=len(s["bad"]),
        filiallar=len({r["filial"] for r in rows}), sana_from=min(dates, default=None), sana_to=max(dates, default=None),
        chegara=cfg.get("chegara_usd_gr", 0.3),
        transhlar=[dict(no=t["no"], sana=t["sana"], summa=t["summa"], birja=t["birja"], used=r2(t["used"]),
                        left=r2(t["left"]), holat=t["holat"], pct=r2(t["used"] / t["summa"] * 100, 1) if t["summa"] else 0)
                   for t in trs],
        kunlik=[dict(sana=d, fakt=r2(agg[d][0]), hisob=r2(agg[d][1]), farq=r2(agg[d][0] - agg[d][1]), n=agg[d][2])
                for d in days if d in agg],
        turlar=sorted(({**t, "gramm": r2(t["gramm"]), "farq": r2(t["farq"])} for t in turlar.values()), key=lambda t: -t["n"]),
        faktura_soni=len(inv), oxirgi=inv[0] if inv else None,
        vozvrat={k: r2(v) if isinstance(v, float) else v for k, v in s["vozvrat"].items()},
        qismlar=[{k: (r2(v) if isinstance(v, float) else v) for k, v in q.items() if k != "narxlar"} for q in s.get("qismlar", [])],
        fiks=[dict(oy=f["oy"], nom=f["nom"], summa=r2(f["summa"]), used=r2(f["used"]), left=r2(f["left"]), n=f["n"],
                   gramm=r2(f.get("gramm")), g=r2(f.get("g")), gleft=r2(f.get("gleft")),
                   turlar=[{k: (r2(v) if isinstance(v, float) else v) for k, v in t.items()} for t in f["turlar"]]) for f in s.get("fiks", [])],
        nazorat=[{k: (r2(v) if isinstance(v, float) else v) for k, v in x.items()} for x in s_all.get("nazorat", [])],
        oy_pul=oy_pul_json(rows_all, cfg, oy),
        oylar=[oy_pul_json(rows_all, cfg, m) for m in sorted({(r.get("sana") or "")[:7] for r in rows_all if r.get("sana")}, reverse=True)
               if not oy or m == oy],
        royxat=[{k: (r2(v) if isinstance(v, float) else v) for k, v in x.items()}
                for x in N.holat_royxat(cfg, trs_all, s_all.get("vozvrat"), rows_all)],
        davr=davr,
        jami_tovar=r2(sum(r["summa"] or 0 for r in rows)),
        vozvrat_tovar=r2(sum(r["summa"] or 0 for r in rows if r.get("transh") == "возврат")),
        yetmadi=dict(n=sum(1 for r in rows_all if r.get("pul_yetmadi")),
                     summa=r2(sum(r["summa"] or 0 for r in rows_all if r.get("pul_yetmadi")))),
        yopiq_pullar=yopiq_pullar(cfg, trs_all),
    ))


def yopiq_pullar(cfg, trs):
    """Ёпилган / ўчирилган / «фақат текширув» турган, лекин ичида пули қолган траншлар — Holat да огоҳлантириш учун."""
    st = {t["no"]: t for t in trs}
    out = []
    for t in sorted(cfg.get("transhlar", []), key=lambda t: t["sana"]):
        x = st.get(t["no"], {})
        sab = ("yopilgan" if t.get("yopilgan_sana") else "ochirilgan" if not t.get("faol", True)
               else "tekshiruv" if t.get("faqat_tekshiruv") else None)
        if not sab:
            continue
        left = x.get("left", t["summa_usd"]) if x else t["summa_usd"]
        if left > 1:
            out.append(dict(no=t["no"], sana=t["sana"], summa=t["summa_usd"], used=r2(x.get("used", 0) if x else 0),
                            left=r2(left), sabab=sab, yopilgan=t.get("yopilgan_sana")))
    return out


def oy_pul_json(rows, cfg, oy):
    oy = oy or max(((r.get("sana") or "")[:7] for r in rows if r.get("sana")), default="")
    if not oy:
        return None
    pl, yt = N.oy_pullar(rows, cfg, oy)
    tv = {k: (r2(v) if isinstance(v, float) else v) for k, v in N.oy_tovar(rows, oy).items()}
    return dict(oy=oy, nomi=f"{OY_NOMI[int(oy[5:7])]} {oy[:4]}", yetmadi=dict(n=yt["n"], summa=r2(yt["summa"])), tovar=tv,
                pullar=[{k: (r2(v) if isinstance(v, float) else v) for k, v in p.items()} for p in pl])


async def api_xatolar(request):
    cfg, rows, trs, s = await asyncio.to_thread(state)
    tr_f, oy = parse_filter(request)
    rows, _ = apply_filter(rows, trs, tr_f, oy)
    bad = sorted([r for r in rows if str(r.get("holat", "")).startswith("⚠")], key=lambda r: -abs(r.get("farq") or 0))
    out = []
    for r in bad:
        j = row_json(r)
        j["xato_nima"], j["xato_izoh"] = N.xato_turi_aniq(r, cfg)
        out.append(j)
    turlar = [{**x, "gramm": r2(x["gramm"]), "farq": r2(x["farq"])} for x in N.xato_turlari(bad, cfg)]
    return web.json_response({"chegara": cfg.get("chegara_usd_gr", 0.3), "rows": out, "turlar": turlar})


async def _send_doc(uid, path, caption):
    if TG_APP is None:
        return
    try:
        with open(path, "rb") as f:
            await TG_APP.bot.send_document(uid, f, filename=Path(path).name, caption=caption)
    except Exception:
        log.exception("send_document")


async def api_yuklash(request):
    """Mini app орқали Excel юклаш (20 МБ дан катта файллар ҳам). tur: auto | faktura | oylik | vozvrat."""
    import tempfile, shutil, filecmp
    uid = request["uid"]
    tur_, mode, fname, td = "auto", "", "fayl.xlsx", tempfile.mkdtemp()
    path, paths = None, []
    try:
        reader = await request.multipart()
        async for part in reader:
            if part.name == "tur":
                tur_ = (await part.text()).strip() or "auto"
            elif part.name == "mode":
                mode = (await part.text()).strip()
            elif part.name == "file":
                fname = Path(part.filename or fname).name
                if not fname.lower().endswith((".xlsx", ".xlsm")):
                    return web.json_response({"errors": [f"Фақат Excel (.xlsx) файл: {fname}"]}, status=400)
                path = Path(td) / f"{len(paths):03d}_{fname}"
                with open(path, "wb") as f:
                    while True:
                        ch = await part.read_chunk(1 << 20)
                        if not ch:
                            break
                        f.write(ch)
                paths.append(path)
        if not paths:
            return web.json_response({"errors": ["Файл танланмаган"]}, status=400)
        if len(paths) > 1:  # бир нечта фактура бирдан
            if tur_ == "vozvrat":
                return web.json_response({"errors": ["Возврат рўйхатини битта файл қилиб юкланг"]}, status=400)
            allrows = []
            for pth in paths:
                allrows += await asyncio.to_thread(N.read_invoice, str(pth), [])
            if not allrows:
                return web.json_response({"errors": ["Файлларда фактура топилмади"]}, status=400)
            if tur_ == "auto":
                tur_ = "oylik" if (N.eski_faktura(B.load_cfg(), allrows) or N.otgan_oy(allrows)) else "faktura"
        has = lambda p: DEV or B.has_perm(uid, p)
        fx = await asyncio.to_thread(N.fiks_excel_parse, str(path), B.TYPE_ALIASES) if len(paths) == 1 and tur_ in ("auto", "vozvrat") else None
        if fx:  # Gavhar «Ноябрь — возврат» жадвали — возврат фиксацияси
            if not has("vozvrat_yuklash"):
                return web.json_response({"errors": ["Рухсат йўқ: возврат юклаш"]}, status=403)
            res, errs, jami = fx
            if errs or not res:
                return web.json_response({"errors": ["Возврат жадвали ўқилмади: " + "; ".join(errs or ["маълумот йўқ"])]}, status=400)
            async with B.LOCK:
                cfg = B.load_cfg()
                lst = cfg.setdefault("vozvrat_fiks", [])
                for oy, T in res.items():
                    lst[:] = [f for f in lst if f["oy"] != oy]
                    lst.append({"oy": oy, "turlar": T, "manba": f"Mini app Excel: {fname}, {dt.date.today()}"})
                B.save_cfg(cfg)
            text = "✅ Возврат фиксацияси сақланди:\n" + "\n".join(
                f"{N.oy_nom(oy)}: " + ", ".join(f"{'Браслет/Занжир' if n == 'Браслет' else n} {x.get('gramm') or 0:,.2f} гр / {x['summa']:,.2f} $" for n, x in T.items())
                + f" · жами {sum(x.get('gramm') or 0 for x in T.values()):,.2f} гр / {sum(x['summa'] for x in T.values()):,.2f} $" for oy, T in res.items())
            if jami:
                text += f"\nGavhar «Жами»: {jami['gramm']:,.2f} гр / {jami['summa']:,.2f} $"
            return web.json_response({"ok": True, "tur": "vozvrat", "text": text})
        if tur_ == "auto":
            if await asyncio.to_thread(B.looks_like_returns, str(path), fname):
                tur_ = "vozvrat"
            else:
                rows = await asyncio.to_thread(N.read_invoice, str(path), [])
                if not rows:
                    return web.json_response({"errors": ["Файлда фактура ёки приход қаторлари топилмади"]}, status=400)
                invs = {(r.get("faktura"), r.get("filial")) for r in rows}
                ds = sorted({r.get("sana") for r in rows if r.get("sana")})
                span = (dt.date.fromisoformat(ds[-1]) - dt.date.fromisoformat(ds[0])).days if ds else 0
                tur_ = "oylik" if (len(invs) > 5 or span > 3 or N.eski_faktura(B.load_cfg(), rows) or N.otgan_oy(rows)) else "faktura"
        if tur_ == "vozvrat":
            if not has("vozvrat_yuklash"):
                return web.json_response({"errors": ["Рухсат йўқ: возврат юклаш"]}, status=403)
            rows = await asyncio.to_thread(N.read_returns, str(path))
            if not rows:
                return web.json_response({"errors": ["Возврат рўйхати ўқилмади"]}, status=400)
            old = [r for r in N.load_returns(str(B.VOZVRAT)) if r.get("chiqdi_qator") is None and not r.get("chiqdi_sana")]
            nk = {N.ret_key(r) for r in rows}
            gone = sum(1 for r in old if N.ret_key(r) not in nk)
            if not mode and old and gone > 0.3 * len(old):
                return web.json_response({"ok": True, "sorov": True, "tur": "vozvrat",
                                          "text": f"Файлда {len(rows)} та товар. Ҳозирги рўйхатдаги {len(old)} тадан {gone} таси бу файлда йўқ.\n"
                                                  "Бу тўлиқ жорий рўйхатми ёки фақат қўшимчами?"})
            async with B.LOCK:
                B.backup(B.VOZVRAT)
                st = N.sync_returns(str(B.VOZVRAT), rows, len(N.load_ledger(str(B.LEDGER))), mode == "add")
            text = (f"✅ Возврат рўйхати янгиланди: ➕ {st['plus']} та ({st['plus_s']:,.0f} $), ➖ {st['minus']} та ({st['minus_s']:,.0f} $)"
                    f"\n📦 Ҳозир рўйхатда: {st['n']} та · {st['summa']:,.0f} $")
            return web.json_response({"ok": True, "tur": "vozvrat", "text": text})
        if not has("faktura_yuklash"):
            return web.json_response({"errors": ["Рухсат йўқ: фактура юклаш"]}, status=403)
        if tur_ == "oylik":
            cfg = B.load_cfg()
            out = Path(td) / f"Oylik_tekshiruv_{dt.date.today():%Y-%m-%d}.xlsx"
            mr, text = await asyncio.to_thread(N.oylik_tekshir, cfg, N.load_ledger(str(B.LEDGER)),
                                               N.load_returns(str(B.VOZVRAT)), [str(x) for x in paths], str(out))
            kxl = None
            try:  # дастур кирими ↔ ботдаги Gavhar фактуралари
                led_ = N.load_ledger(str(B.LEDGER))
                prog = []
                for pth in paths:
                    prog += N.read_invoice(str(pth), [])
                if prog and led_:
                    d0 = min(p["sana"] for p in prog if p.get("sana")); d1 = max(p["sana"] for p in prog if p.get("sana"))
                    kr = await asyncio.to_thread(N.kirim_solishtir, [r for r in led_ if d0 <= (r.get("sana") or "") <= d1], prog)
                    text += "\n" + "\n".join(N.kirim_matn(kr))
                    kxl = Path(td) / f"Kirim_solishtirish_{dt.date.today():%Y-%m-%d}.xlsx"
                    await asyncio.to_thread(N.write_kirim_report, str(kxl), kr)
            except Exception:
                log.exception("kirim solishtirish")
            sent = False
            if mr and has("hisobot"):
                await _send_doc(uid, out, "📑 Давр текшируви (mini app орқали юкланган)")
                if kxl and kxl.exists():
                    await _send_doc(uid, kxl, "🔄 Дастур кирими ↔ Gavhar фактуралари: нима қолиб кетгани")
                bad = [r for r in mr if str(r.get("holat", "")).startswith("⚠")]
                if bad:
                    ep = Path(td) / f"Xatoliklar_{dt.date.today():%Y-%m-%d}.xlsx"
                    await asyncio.to_thread(N.write_errors_report, str(ep), mr, "Давр приходи — хатоликлар",
                                            N.load_returns(str(B.VOZVRAT)))
                    await _send_doc(uid, ep, "❌ Хатоликлар (Gavhar га эътироз учун)")
                sent = True
            return web.json_response({"ok": True, "tur": "oylik", "text": text, "chatga": sent})
        eski = None if len(paths) > 1 else N.eski_faktura(B.load_cfg(), await asyncio.to_thread(N.read_invoice, str(path), []))
        if eski:
            return web.json_response({"errors": [f"Бу фактура санаси ({N._dmy(eski)}) кундалик пуллардан олдин — эски фактура. "
                                                 "«🔎 Faqat tekshirish» ни танланг ёки «Avto aniqlash» да қолдиринг."]}, status=400)
        # дастурдаги кирим файли (Gavhar фактуралари ботда бор) — реестрга қўшилмайди, фақат солиштирилади
        try:
            rows_ = []
            for pth in paths:
                rows_ += N.read_invoice(str(pth), [])
            led_ = N.load_ledger(str(B.LEDGER))
            ds_ = sorted({r["sana"] for r in rows_ if r.get("sana")})
            if rows_ and led_ and ds_ and not any(str(r.get("faktura") or "").upper().startswith("GVR") for r in rows_):
                kr = await asyncio.to_thread(N.kirim_solishtir, [r for r in led_ if ds_[0] <= (r.get("sana") or "") <= ds_[-1]], rows_)
                if len(rows_) - len(kr["dasturda"]) >= 0.5 * len(rows_):
                    text = ("🔄 Бу дастурдаги КИРИМ файли — реестрга қўшилмади (пул икки марта айирилмасин).\n"
                            + "\n".join(N.kirim_matn(kr)))
                    kxl = Path(td) / f"Kirim_solishtirish_{dt.date.today():%Y-%m-%d}.xlsx"
                    await asyncio.to_thread(N.write_kirim_report, str(kxl), kr)
                    if has("hisobot"):
                        await _send_doc(uid, kxl, "🔄 Дастур кирими ↔ Gavhar фактуралари: нима қолиб кетгани")
                    return web.json_response({"ok": True, "tur": "oylik", "text": text, "chatga": has("hisobot")})
        except Exception:
            log.exception("kirim aniqlash")
        # битта фактура — реестрга қўшилади
        async with B.LOCK:
            stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
            B.BACKUP.mkdir(parents=True, exist_ok=True)
            bk = B.BACKUP / f"ledger_{stamp}.csv"
            shutil.copy(B.LEDGER, bk)
            out = Path(td) / f"Gavhar_nazorat_{dt.date.today():%Y-%m-%d}.xlsx"
            text = await asyncio.to_thread(N.run, str(B.TRANSH), str(B.LEDGER), str(out), [str(x) for x in paths], str(B.VOZVRAT))
            if filecmp.cmp(bk, B.LEDGER, shallow=False):
                bk.unlink()
            else:
                (B.DATA / "last_backup.txt").write_text(str(bk))
        if has("hisobot"):
            for fp in sorted(Path(td).glob("Faktura_*.xlsx")):
                await _send_doc(uid, fp, "📑 Батафсил — " + fp.stem[8:].replace("_", " "))
            jp = Path(td) / "Fakturalar_jami.xlsx"
            if jp.exists():
                await _send_doc(uid, jp, "📑 Ҳамма фактура ва SKU — битта файлда")
        return web.json_response({"ok": True, "tur": "faktura", "text": text})
    except Exception as e:
        log.exception("yuklash")
        return web.json_response({"errors": [f"Файлни ўқиб бўлмади: {e}"]}, status=400)
    finally:
        shutil.rmtree(td, ignore_errors=True)


async def api_faktura_ochir(request):
    """Админ: битта фактурани реестрдан ўчириш (нусха олинади)."""
    if not is_admin_req(request):
        return web.json_response({"errors": ["Фақат админлар учун"]}, status=403)
    import shutil
    b = await request.json()
    fno, fil, sana = (b.get("key") or "||").split("|")[:3]
    async with B.LOCK:
        led = N.load_ledger(str(B.LEDGER))
        qol = [r for r in led if not (r.get("faktura") == fno and r.get("filial") == fil and r.get("sana") == sana)]
        if len(qol) == len(led):
            return web.json_response({"errors": ["Фактура топилмади"]}, status=404)
        B.BACKUP.mkdir(parents=True, exist_ok=True)
        bk = B.BACKUP / f"ledger_{dt.datetime.now():%Y%m%d_%H%M%S}.csv"
        shutil.copy(B.LEDGER, bk)
        N.save_ledger(str(B.LEDGER), qol)
        (B.DATA / "last_backup.txt").write_text(str(bk))  # /bekor билан қайтариш мумкин
    return web.json_response({"ok": True, "n": len(led) - len(qol)})


async def api_faktura_excel(request):
    """Битта фактуранинг ТЎЛИҚ Excel и (ҳамма SKU: тўғри/хато ва нима бўйича) — чатга юборилади."""
    if TG_APP is None:
        return web.json_response({"errors": ["Бот уланмаган"]}, status=503)
    import tempfile
    b = await request.json()
    fno, fil, sana = (b.get("key") or "||").split("|")[:3]
    cfg, rows, trs, s = await asyncio.to_thread(state)
    rs = [r for r in rows if r["faktura"] == fno and r["filial"] == fil and r["sana"] == sana]
    if not rs:
        return web.json_response({"errors": ["Фактура топилмади"]}, status=404)
    tmap = {t["no"]: t for t in cfg["transhlar"]}
    trn = sorted({str(r["transh"]).split(":")[0] for r in rs if r.get("transh") and r["transh"] != "возврат"})
    with tempfile.TemporaryDirectory() as td:
        safe = re.sub(r"[^\w\-]+", "_", f"{fno}_{fil}").strip("_")[:60] or "faktura"
        path = Path(td) / f"Faktura_{safe}.xlsx"
        await asyncio.to_thread(N.write_invoice_report, str(path), fno, fil, N._dmy(sana), rs, trn, tmap)
        bad = sum(1 for r in rs if str(r.get("holat", "")).startswith("⚠"))
        await _send_doc(request["uid"], path, f"📑 {fno} · {fil} — {len(rs)} та SKU, " + (f"{bad} тасида хато" if bad else "ҳаммаси тўғри"))
    return web.json_response({"ok": True})


async def api_xatolar_excel(request):
    """Танланган хатоликларни Excel қилиб чатга юбориш (фильтрлар билан)."""
    if TG_APP is None:
        return web.json_response({"errors": ["Бот уланмаган"]}, status=503)
    b = await request.json()
    cfg, rows, trs, s = await asyncio.to_thread(state)
    tr = {int(x) for x in b.get("tr") or []}
    oy = (b.get("oy") or "")[:7]
    rows, _ = apply_filter(rows, trs, tr, oy)
    k, fil, tur_, q = b.get("k", "all"), b.get("filial", ""), b.get("tur", ""), (b.get("q") or "").strip().lower()
    faktura = b.get("faktura", "")
    fset = set(b.get("filiallar") or [])

    def keep(r):
        h = str(r.get("holat", ""))
        if not h.startswith("⚠"):
            return False
        if k == "q" and "ҚИММАТ" not in h: return False
        if k == "a" and "арзон" not in h: return False
        if k == "o" and ("ҚИММАТ" in h or "арзон" in h): return False
        if fil and r["filial"] != fil: return False
        if fset and r["filial"] not in fset: return False
        if tur_ and r["tur"] != tur_: return False
        if faktura and r["faktura"] != faktura: return False
        if q and q not in f"{r['kod']} {r['faktura']} {r['nomi']} {r['filial']}".lower(): return False
        return True
    sel = [r for r in rows if keep(r)]
    if not sel:
        return web.json_response({"errors": ["Танланган хатолик йўқ"]}, status=400)
    parts = []
    if tr: parts.append("транш " + ", ".join(f"№{n}" for n in sorted(tr)))
    if oy: parts.append(f"{OY_NOMI[int(oy[5:7])]} {oy[:4]}")
    if faktura: parts.append(f"фактура {faktura}")
    if fil: parts.append(fil)
    if tur_: parts.append(tur_)
    if k != "all": parts.append({"q": "қиммат", "a": "арзон", "o": "бошқа"}.get(k, k))
    if q: parts.append(f"қидирув «{q}»")
    title = "Фильтр: " + (" · ".join(parts) if parts else "барча хатоликлар")
    with tempfile.TemporaryDirectory() as td:
        nm = "Xatoliklar_" + (re.sub(r"[^\w\-]+", "_", faktura or fil or oy or "barchasi")[:40]) + f"_{dt.date.today():%Y-%m-%d}.xlsx"
        out = Path(td) / nm
        st = await asyncio.to_thread(N.write_errors_report, str(out), sel, title, N.load_returns(str(B.VOZVRAT)))
        with open(out, "rb") as f:
            await TG_APP.bot.send_document(request["uid"], f, filename=nm,
                                           caption=f"⚠ Хатоликлар: {st['n']} позиция, {st['faktura']} фактура, фарқ {st['farq']:+,.2f} $\n{title}")
    return web.json_response({"ok": True, "n": st["n"], "farq": round(st["farq"], 2)})


async def api_transhlar(request):
    cfg, rows, trs, s = await asyncio.to_thread(state)
    st = {t["no"]: t for t in trs}
    out = []
    for t in cfg["transhlar"]:
        x = st.get(t["no"], {})
        out.append(dict(no=t["no"], sana=t["sana"], summa=t["summa_usd"], birja=t["birja_999"], narxlar=t["narxlar"],
                        yopilgan_sana=t.get("yopilgan_sana"), used=r2(x.get("used")), left=r2(x.get("left")),
                        holat=x.get("holat") if t.get("faol", True) else "Ўчирилган", faol=t.get("faol", True),
                        navbat=not t.get("faqat_tekshiruv"), lom=r2(t["birja_999"] * 585 / 999), tarkib=N.narx_tarkibi(t, cfg),
))
    vq = []
    for q in N.qism_stats(cfg):
        q0 = next((x for x in cfg.get("vozvrat_qismlar") or [] if x["no"] == q["no"]), {})
        vq.append(dict(no=q["no"], sana=q.get("sana"), summa=r2(q["summa"]), birja=q.get("birja"), narxlar=q.get("narxlar", {}),
                       used=r2(q["berilgan"]), left=r2(q["qolgan"]), n=q["n"], faol=q.get("faol", True), yopilgan=q.get("yopilgan"),
                       manba=q0.get("manba")))
    fk = []
    for f in N.fiks_stats(cfg):
        f0 = next((x for x in cfg.get("vozvrat_fiks") or [] if x["oy"] == f["oy"]), {})
        fk.append(dict(oy=f["oy"], nom=f["nom"], faol=f["faol"], summa=r2(f["summa"]), used=r2(f["used"]), left=r2(f["left"]), n=f["n"],
                       manba=f0.get("manba"),
                       turlar=[dict(key=k, tur="Браслет/Занжир" if k == "Браслет" else k, summa=r2(x["summa"]), gramm=x.get("gramm"), dona=x.get("dona"),
                                    used=r2(x.get("_used", 0)), left=r2(x["summa"] - x.get("_used", 0)), g=r2(x.get("_g", 0)), n=x.get("_n", 0),
                                    narx=r2(x["summa"] / x["gramm"]) if x.get("gramm") else None)
                               for k, x in f0.get("turlar", {}).items()]))
    return web.json_response({"chegara": cfg.get("chegara_usd_gr", 0.3), "transhlar": out, "vozvratlar": vq, "fiks": fk})


async def api_vozvrat_tovarlar(request):
    """Возврат манбаидан (q=2 ёки q=Ф2026-09) берилган товарлар рўйхати."""
    cfg, rows, trs, s = await asyncio.to_thread(state)
    q = request.query.get("q", "")
    T = N.vozvrat_tovarlar(rows, q or None)
    rs = [x for v in T.values() for x in v]
    turlar = {}
    for r in rs:
        t = turlar.setdefault(r["tur"], {"tur": r["tur"], "n": 0, "gramm": 0.0, "summa": 0.0})
        t["n"] += 1; t["gramm"] += r["gramm"] or 0; t["summa"] += r["summa"] or 0
    return web.json_response({"q": q, "n": len(rs), "gramm": r2(sum(r["gramm"] or 0 for r in rs)), "summa": r2(sum(r["summa"] or 0 for r in rs)),
                              "turlar": [{**t, "gramm": r2(t["gramm"]), "summa": r2(t["summa"])} for t in turlar.values()],
                              "rows": [dict(sana=r["sana"], faktura=r["faktura"], filial=r["filial"], model=N.model_of(r["nomi"]), tur=r["tur"],
                                            gramm=r2(r["gramm"]), narx=r2(r.get("fakt_1gr")), summa=r2(r["summa"]), nomi=r["nomi"]) for r in rs]})


async def api_vozvrat_excel(request):
    """Возвратдан берилган товарлар Excel файли — чатга юборилади."""
    if TG_APP is None:
        return web.json_response({"errors": ["Бот уланмаган"]}, status=503)
    cfg, rows, trs, s = await asyncio.to_thread(state)
    with tempfile.TemporaryDirectory() as td:
        p = Path(td) / f"Vozvrat_yigma_{dt.date.today():%Y-%m-%d}.xlsx"
        await asyncio.to_thread(N.write_vozvrat_tovarlar, str(p), rows, cfg)
        await _send_doc(request["uid"], p, "↩️ Возврат йиғмаси: ой × тур (берилди/қолди), фактуралар бўйича, возвратга кирмаганми, товарма-товар")
    return web.json_response({"ok": True})


async def api_oylar_excel(request):
    """Ойлар бўйича берилган юк — Excel чатга. {oy: "2026-11"} ёки бўш — ҳамма ойлар."""
    if TG_APP is None:
        return web.json_response({"errors": ["Бот уланмаган"]}, status=503)
    b = await request.json()
    oy = (b.get("oy") or "")[:7] or None
    cfg, rows, trs, s = await asyncio.to_thread(state)
    with tempfile.TemporaryDirectory() as td:
        p = Path(td) / f"Oylar_boyicha_yuk_{oy or 'hammasi'}_{dt.date.today():%Y-%m-%d}.xlsx"
        oylar = await asyncio.to_thread(N.write_oylik_tovar, str(p), rows, cfg, oy)
        if not oylar:
            return web.json_response({"errors": ["Бу давр учун товар йўқ"]}, status=400)
        await _send_doc(request["uid"], p, "📅 Ойлар бўйича берилган юк: " + ", ".join(f"{N.OYLAR[int(o[5:7])]} {o[:4]}" for o in oylar))
    return web.json_response({"ok": True})


async def api_vozvrat_tahrir(request):
    """Суммали возврат қисмини (мас. 2-қисм) ўзгартириш: сумма, сана, биржа, 1 гр нархлари."""
    b = await request.json()
    p = transh_from_body(b)
    async with B.LOCK:
        cfg = B.load_cfg()
        q = next((x for x in cfg.get("vozvrat_qismlar") or [] if x["no"] == int(b.get("no", 0))), None)
        if not q:
            return web.json_response({"errors": ["Бундай возврат қисми йўқ"]}, status=404)
        if p.get("sana"):
            q["sana"] = p["sana"]
        if p.get("summa"):
            q["summa_usd"] = p["summa"]
        if p.get("birja"):
            q["birja"] = p["birja"]
        if p.get("narxlar"):
            q.setdefault("narxlar", {}).update(p["narxlar"])
        q["manba"] = (q.get("manba") or "") + f" · таҳрирланди {dt.date.today()}"
        B.save_cfg(cfg)
    return web.json_response({"ok": True})


async def api_vozvrat_ochir(request):
    """Суммали возврат қисмини бутунлай ўчириш (нусха backup да қолади)."""
    b = await request.json()
    async with B.LOCK:
        cfg = B.load_cfg()
        lst = cfg.get("vozvrat_qismlar") or []
        n0 = len(lst)
        cfg["vozvrat_qismlar"] = [x for x in lst if x["no"] != int(b.get("no", 0))]
        if len(cfg["vozvrat_qismlar"]) == n0:
            return web.json_response({"errors": ["Бундай возврат қисми йўқ"]}, status=404)
        B.save_cfg(cfg)
    return web.json_response({"ok": True})


async def api_fiks_tahrir(request):
    """Возврат фиксациясини ўзгартириш: ҳар тош тури учун сумма ва грамм (бўш сумма — тур ўчади)."""
    b = await request.json()
    oy = str(b.get("oy") or "")
    async with B.LOCK:
        cfg = B.load_cfg()
        f = next((x for x in cfg.get("vozvrat_fiks") or [] if x["oy"] == oy), None)
        if not f:
            return web.json_response({"errors": ["Бундай фиксация йўқ"]}, status=404)
        T = {}
        for k, v in (b.get("turlar") or {}).items():
            sm, gr = N.to_num((v or {}).get("summa")), N.to_num((v or {}).get("gramm"))
            if sm and sm > 0:
                T[k] = dict(summa=round(sm, 2), gramm=gr if gr and gr > 0 else None, dona=(f["turlar"].get(k) or {}).get("dona"))
        if not T:
            return web.json_response({"errors": ["Камида битта тур суммаси керак"]}, status=400)
        f["turlar"] = T
        f["manba"] = (f.get("manba") or "") + f" · таҳрирланди {dt.date.today()}"
        B.save_cfg(cfg)
    return web.json_response({"ok": True})


def qqs_json(t, cfg, rows):
    a = N.qqs_tahlil(t, cfg)
    jami, gramm = N.qqs_ortiqcha_jami(rows, t, a) if a["metall_585"] else (0.0, 0.0)
    return dict(metall_585=a["metall_585"], metall_999=a["metall_999"], manba=a["manba"], kiritilgan=t.get("metall_585"),
                stavka=a["stavka"], qonun=a["qonun_qaytish"], gavhar=a["gavhar_qaytish"], ortiqcha_jami=jami, gramm=gramm,
                gramm_tur=N.qqs_gramm_tur(rows, t),
                rows=[{k: x.get(k) for k in ("tur", "lom", "ishchilik", "qqs", "jami", "qqs_toliq", "qqs_qonun", "jami_qonun", "ortiqcha")}
                      for x in a["rows"]])


async def api_qqs(request):
    """Админ: ҚҚС созламаси — ставка, қонун бўйича қайтиш улуши, Gavhar ҳисоблаган улуш, металл нархи манбаи."""
    b = await request.json()
    num = lambda x: float(str(x).replace(",", ".")) if x not in (None, "") else None
    q = {}
    for k in ("stavka", "qonun_qaytish", "gavhar_qaytish"):
        v = num(b.get(k))
        if v is not None:
            if not (0 <= v <= 100):
                return web.json_response({"errors": ["Фоиз 0 дан 100 гача бўлсин"]}, status=400)
            q[k] = v
    if b.get("manba"):
        q["manba"] = str(b["manba"])[:120]
    async with B.LOCK:
        cfg = B.load_cfg()
        cfg["qqs"] = {**(cfg.get("qqs") or {}), **q}
        B.save_cfg(cfg)
    return web.json_response({"ok": True, "qqs": N.qqs_cfg(cfg)})


async def api_qqs_metall(request):
    """Админ: ҚҚС таҳлили учун пулнинг металл қиймати (585, $/гр). Текширувга таъсир қилмайди."""
    b = await request.json()
    try:
        mv = float(str(b.get("metall_585") or "").replace(",", ".")) if str(b.get("metall_585") or "").strip() else None
    except ValueError:
        return web.json_response({"errors": ["Рақам киритинг"]}, status=400)
    async with B.LOCK:
        cfg = B.load_cfg()
        t = next((t for t in cfg["transhlar"] if t["no"] == int(b.get("no", 0))), None)
        if not t:
            return web.json_response({"errors": ["Бундай транш йўқ"]}, status=404)
        if mv:
            t["metall_585"] = mv
        else:
            t.pop("metall_585", None)
        B.save_cfg(cfg)
    return web.json_response({"ok": True})


def transh_from_body(b):
    narx = {}
    for k, v in (b.get("narxlar") or {}).items():
        try:
            if v not in (None, ""):
                narx[k] = float(str(v).replace(",", "."))
        except ValueError:
            pass
    if "Вакс" in narx and "Кузсиз" not in narx:
        narx["Кузсиз"] = narx["Вакс"]
    d = N.parse_date(b.get("sana"))
    num = lambda x: float(str(x).replace(" ", "").replace(",", ".")) if x not in (None, "") else None
    return {"sana": d.isoformat() if d else None, "birja": num(b.get("birja")), "lom": None,
            "summa": num(b.get("summa")), "narxlar": narx}


async def api_transh_tekshir(request):
    p = transh_from_body(await request.json())
    cfg = B.load_cfg()
    errs, notes = B.check_transh(p, cfg)
    qq = N.qqs_yangi(p, cfg) if not errs and p.get("birja") and p.get("narxlar") else None
    return web.json_response({"errors": errs, "notes": notes, "parsed": p, "qqs": qq})


async def api_transh_saqla(request):
    p = transh_from_body(await request.json())
    async with B.LOCK:
        cfg = B.load_cfg()
        errs, _ = B.check_transh(p, cfg)
        if errs:
            return web.json_response({"errors": errs}, status=400)
        dup = next((t for t in cfg["transhlar"] if t["sana"] == p["sana"] and abs(t["birja_999"] - p["birja"]) < 0.005), None)
        if dup:  # шу сана ва нархдаги транш бор — суммани қўшамиз
            dup["summa_usd"] += p["summa"]
            B.save_cfg(cfg)
            return web.json_response({"ok": True, "no": dup["no"], "qoshildi": True, "jami": dup["summa_usd"]})
        no = max((t["no"] for t in cfg["transhlar"]), default=0) + 1
        eng_yangi = max((t["sana"] for t in cfg["transhlar"] if not t.get("faqat_tekshiruv")), default="")
        eski = bool(eng_yangi and p["sana"] and p["sana"] < eng_yangi)
        cfg["transhlar"].append({"no": no, "sana": p["sana"], "summa_usd": p["summa"], "birja_999": p["birja"],
                                 "narxlar": p["narxlar"], "manba": f"Mini app, {dt.date.today()}", "yopilgan_sana": None,
                                 "faqat_tekshiruv": False})
        cfg["transhlar"].sort(key=lambda t: t["no"])
        B.save_cfg(cfg)
    return web.json_response({"ok": True, "no": no, "eski": eski})


async def api_transh_yop(request):
    b = await request.json()
    d = N.parse_date(b.get("sana")) if b.get("sana") else None
    async with B.LOCK:
        cfg = B.load_cfg()
        t = next((t for t in cfg["transhlar"] if t["no"] == int(b.get("no", 0))), None)
        if not t:
            return web.json_response({"errors": ["Бундай транш йўқ"]}, status=404)
        t["yopilgan_sana"] = d.isoformat() if d else None
        t["yopilgan_qator"] = len(N.load_ledger(str(B.LEDGER))) if d else None
        B.save_cfg(cfg)
    return web.json_response({"ok": True})


async def api_transh_ochir(request):
    """Траншни бутунлай ўчириш (нусха backup га олинади)."""
    b = await request.json()
    async with B.LOCK:
        cfg = B.load_cfg()
        n0 = len(cfg["transhlar"])
        cfg["transhlar"] = [t for t in cfg["transhlar"] if t["no"] != int(b.get("no", 0))]
        if len(cfg["transhlar"]) == n0:
            return web.json_response({"errors": ["Бундай транш йўқ"]}, status=404)
        B.save_cfg(cfg)
    return web.json_response({"ok": True})


async def api_transh_tahrir(request):
    """Транш суммаси, санаси, биржаси ва нархларини ўзгартириш."""
    b = await request.json()
    p = transh_from_body(b)
    async with B.LOCK:
        cfg = B.load_cfg()
        t = next((t for t in cfg["transhlar"] if t["no"] == int(b.get("no", 0))), None)
        if not t:
            return web.json_response({"errors": ["Бундай транш йўқ"]}, status=404)
        if p.get("sana"):
            t["sana"] = p["sana"]
        if p.get("summa"):
            t["summa_usd"] = p["summa"]
        if p.get("birja"):
            t["birja_999"] = p["birja"]
        if p.get("narxlar"):
            t["narxlar"].update(p["narxlar"])
        t["manba"] = (t.get("manba") or "") + f" · таҳрирланди {dt.date.today()}"
        B.save_cfg(cfg)
    return web.json_response({"ok": True})


async def api_transh_faol(request):
    """Траншни текширувга ёқиш / ўчириш."""
    b = await request.json()
    async with B.LOCK:
        cfg = B.load_cfg()
        t = next((t for t in cfg["transhlar"] if t["no"] == int(b.get("no", 0))), None)
        if not t:
            return web.json_response({"errors": ["Бундай транш йўқ"]}, status=404)
        if "faol" in b:
            t["faol"] = bool(b["faol"])
        if "navbat" in b:  # True — кундалик навбатда, False — фақат эски приход текшируви учун
            t["faqat_tekshiruv"] = not bool(b["navbat"])
        B.save_cfg(cfg)
    return web.json_response({"ok": True})


async def api_sozlama(request):
    """Админ: текширувда қайси пуллар ва возвратлар қатнашади."""
    cfg, rows, trs, s = await asyncio.to_thread(state)
    st = {t["no"]: t for t in trs}
    tr = [dict(no=t["no"], sana=t["sana"], summa=t["summa_usd"], birja=t["birja_999"], faol=t.get("faol", True),
               navbat=not t.get("faqat_tekshiruv"),
               yopilgan=t.get("yopilgan_sana"), used=r2(st.get(t["no"], {}).get("used")), left=r2(st.get(t["no"], {}).get("left")),
               holat=st.get(t["no"], {}).get("holat") if t.get("faol", True) else "Ўчирилган")
          for t in sorted(cfg["transhlar"], key=lambda t: (t["sana"], t["no"]))]
    v1 = cfg.get("vozvrat_1") or {}
    vz = s.get("vozvrat") or {}
    vozvrat = [dict(no=1, nomi="Возврат рўйхати (Excel)", n=vz.get("n", 0), summa=r2(vz.get("summa", 0)),
                    berilgan=r2(vz.get("berilgan_summa", 0)), qolgan=r2(vz.get("qolgan_summa", 0)),
                    faol=v1.get("faol", True), yopilgan=v1.get("yopilgan_sana"))]
    for q in s.get("qismlar", []):
        vozvrat.append(dict(no=q["no"], nomi=f"Сумма бўйича (биржа {q['birja']})", summa=r2(q["summa"]), berilgan=r2(q["berilgan"]),
                            qolgan=r2(q["qolgan"]), faol=q.get("faol", True), yopilgan=q.get("yopilgan"), birja=q["birja"]))
    seriya = cfg.get("seriya_tosh") if cfg.get("seriya_tosh") is not None else N.SERIYA_TOSH_DEFAULT
    model_tur = cfg.get("model_tur") if cfg.get("model_tur") is not None else N.MODEL_TUR_DEFAULT
    qq = []
    for t in sorted(cfg["transhlar"], key=lambda t: (t["sana"], t["no"])):
        x = qqs_json(t, cfg, rows)
        qq.append(dict(no=t["no"], sana=t["sana"], birja=t["birja_999"], **x))
    fiks = [dict(oy=f["oy"], nom=f["nom"], faol=f["faol"], summa=r2(f["summa"]), used=r2(f["used"]), left=r2(f["left"]), n=f["n"],
                 turlar=[dict(tur=t["tur"], summa=r2(t["summa"]), gramm=t["gramm"], used=r2(t["used"]), left=r2(t["left"]), n=t["n"],
                              ort=r2(t["ort"]) if t["ort"] else None, fiks_1gr=r2(t["fiks_1gr"]) if t["fiks_1gr"] else None)
                         for t in f["turlar"]]) for f in N.fiks_stats(cfg)]
    return web.json_response({"transhlar": tr, "vozvrat": vozvrat, "seriya_tosh": seriya, "model_tur": model_tur, "qqs": N.qqs_cfg(cfg), "qqs_pullar": qq,
                              "fiks": fiks})


async def api_fiks(request):
    """Возврат фиксацияси: Gavhar ой жадвали матни (Excel дан нусха) → шу ой(лар) қайта ёзилади."""
    b = await request.json()
    res, errs = N.fiks_matn_parse(str(b.get("matn") or ""), B.TYPE_ALIASES)
    if errs or not res:
        return web.json_response({"errors": errs or ["маълумот йўқ"]}, status=400)
    async with B.LOCK:
        cfg = B.load_cfg()
        lst = cfg.setdefault("vozvrat_fiks", [])
        for oy, T in res.items():
            lst[:] = [f for f in lst if f["oy"] != oy]
            lst.append({"oy": oy, "turlar": T, "manba": f"Mini app, {dt.date.today()}"})
        B.save_cfg(cfg)
    return web.json_response({"ok": True, "oylar": sorted(res), "jami": {oy: round(sum(x["summa"] for x in T.values()), 2) for oy, T in res.items()}})


async def api_fiks_faol(request):
    b = await request.json()
    oy, faol = str(b.get("oy") or ""), bool(b.get("faol", True))
    async with B.LOCK:
        cfg = B.load_cfg()
        f = next((x for x in cfg.get("vozvrat_fiks") or [] if x["oy"] == oy), None)
        if not f:
            return web.json_response({"errors": ["Бундай фиксация йўқ"]}, status=404)
        if b.get("ochir"):
            cfg["vozvrat_fiks"].remove(f)
        else:
            f["faol"] = faol
        B.save_cfg(cfg)
    return web.json_response({"ok": True})


async def api_seriya(request):
    """Билак узук / занжир: тош нархида ҳисобланадиган сериялар рўйхати (QSG, ZSG …)."""
    b = await request.json()
    lst = [x.strip().upper() for x in re.split(r"[,\s]+", str(b.get("seriya") or "")) if x.strip()]
    async with B.LOCK:
        cfg = B.load_cfg()
        cfg["seriya_tosh"] = lst
        if "model" in b:  # «ZSG001491=Дорика, QSG001492=Дорика» ёки «ZSG001491 ZSG001492» (Дорика)
            mt = {}
            for part in re.split(r"[,;\n]+", str(b.get("model") or "")):
                part = part.strip()
                if not part:
                    continue
                m_, _, t_ = part.partition("=")
                t_ = (t_.strip() or "Дорика").capitalize()
                for m1 in m_.split():
                    mt[m1.strip().upper()] = {"Dorika": "Дорика", "Braslet": "Браслет", "Vaks": "Вакс", "Brilliant": "Бриллиант",
                                              "Fianit": "Фианит"}.get(t_, t_)
            cfg["model_tur"] = mt
        B.save_cfg(cfg)
    return web.json_response({"ok": True, "seriya_tosh": lst, "model_tur": cfg.get("model_tur")})


async def api_vozvrat_faol(request):
    b = await request.json()
    no, faol = int(b.get("no", 0)), bool(b.get("faol", True))
    async with B.LOCK:
        cfg = B.load_cfg()
        if no == 1:
            cfg.setdefault("vozvrat_1", {})["faol"] = faol
        else:
            q = next((x for x in cfg.get("vozvrat_qismlar", []) if x["no"] == no), None)
            if not q:
                return web.json_response({"errors": ["Бундай возврат қисми йўқ"]}, status=404)
            q["faol"] = faol
        B.save_cfg(cfg)
    return web.json_response({"ok": True})


async def api_vozvrat_qism(request):
    """Админ: янги суммали возврат қисми (рўйхатсиз — сумма + биржа + 1 гр нархлари)."""
    p = transh_from_body(await request.json())
    if not p.get("summa") or not p.get("birja") or len(p.get("narxlar") or {}) < 2:
        return web.json_response({"errors": ["Сумма, биржа ва камида 2 та тур нархини киритинг"]}, status=400)
    async with B.LOCK:
        cfg = B.load_cfg()
        vq = cfg.setdefault("vozvrat_qismlar", [])
        no = max((q["no"] for q in vq), default=1) + 1
        vq.append({"no": no, "sana": dt.date.today().isoformat(), "summa_usd": p["summa"], "birja": p["birja"],
                   "narxlar": p["narxlar"], "manba": f"Mini app, {dt.date.today()}"})
        B.save_cfg(cfg)
    return web.json_response({"ok": True, "no": no})


async def api_vozvrat_yop(request):
    b = await request.json()
    async with B.LOCK:
        err = B.vozvrat_qism_yop(int(b.get("no", 0)), bool(b.get("yop", True)))
    if err:
        return web.json_response({"errors": [err]}, status=404)
    return web.json_response({"ok": True})


async def api_chegara(request):
    b = await request.json()
    try:
        v = float(str(b.get("v")).replace(",", "."))
        assert 0 < v < 50
    except Exception:
        return web.json_response({"errors": ["Чегара нотўғри"]}, status=400)
    async with B.LOCK:
        cfg = B.load_cfg()
        cfg["chegara_usd_gr"] = v
        B.save_cfg(cfg)
    return web.json_response({"ok": True})


async def api_hisobot(request):
    if TG_APP is None:
        return web.json_response({"errors": ["Бот уланмаган"]}, status=503)
    uid = request["uid"]
    with tempfile.TemporaryDirectory() as td:
        out = Path(td) / f"Gavhar_nazorat_{dt.date.today():%Y-%m-%d}.xlsx"
        async with B.LOCK:
            await asyncio.to_thread(N.run, str(B.TRANSH), str(B.LEDGER), str(out), [], str(B.VOZVRAT))
        with open(out, "rb") as f:
            await TG_APP.bot.send_document(uid, f, filename=out.name, caption="Ҳисобот (mini app дан)")
    return web.json_response({"ok": True})


# ---------------- админ (mini app) ----------------
def is_admin_req(request):
    return DEV or B.admin_id(request["uid"])


async def api_me(request):
    uid = request["uid"]
    rec = B.user_rec(uid) if uid else None
    perms = list(B.PERMS) if is_admin_req(request) else B.user_perms(uid)
    return web.json_response({"id": uid, "admin": is_admin_req(request), "name": (rec or {}).get("name", ""), "perms": perms,
                              "perm_names": B.PERMS})


def admin_state():
    u = B.load_users()
    names = u.get("names", {})
    users = [dict(id=aid, name="Asosiy admin (Railway)", role="admin", asosiy=True) for aid in sorted(B.ALLOWED)]
    users += [dict(id=int(x["id"]), name=x.get("name") or "", role=x.get("role", "user"), asosiy=False, sana=x.get("sana"),
                   perms=x.get("perms", B.DEFAULT_PERMS), preset=B.preset_of(x.get("perms", B.DEFAULT_PERMS)))
              for x in u["users"] if int(x["id"]) not in B.ALLOWED]
    pending = [dict(id=int(p), name=names.get(str(p), "")) for p in u["pending"]]
    inv = sum(1 for v in u["invites"].values() if B.inv_ok(v))
    return dict(users=users, pending=pending, invites=inv, perm_names=B.PERMS,
                presets={k: dict(nomi=t, perms=v) for k, (t, v) in B.PRESETS.items()})


async def notify(uid, text):
    if TG_APP is not None:
        try:
            await TG_APP.bot.send_message(int(uid), text)
        except Exception:
            log.warning("xabar yuborilmadi: %s", uid)


async def api_admin(request):
    if not is_admin_req(request):
        return web.json_response({"errors": ["Фақат админлар учун"]}, status=403)
    st = admin_state()
    st["link"] = await bot_link()
    return web.json_response(st)


async def bot_link():
    """Ботга кириш ҳаволаси — ким босса, админга рухсат сўрови келади."""
    if TG_APP is None:
        return "https://t.me/BOT_USERNAME?start=sorov"
    try:
        return f"https://t.me/{(await TG_APP.bot.get_me()).username}?start=sorov"
    except Exception:
        return ""


async def api_admin_act(request):
    if not is_admin_req(request):
        return web.json_response({"errors": ["Фақат админлар учун"]}, status=403)
    b = await request.json()
    act, uid, role = b.get("act"), b.get("id"), b.get("role", "user")
    preset = b.get("preset") if b.get("preset") in B.PRESETS else ""
    if role in B.PRESETS:  # role сифатида тўплам номи келса
        preset, role = role, "user"
    role = role if role in ("user", "admin") else "user"
    async with B.LOCK:
        if act in ("approve", "add"):
            try:
                uid = int(str(uid).strip())
            except ValueError:
                return web.json_response({"errors": ["ID нотўғри"]}, status=400)
            B.add_user(uid, role, by=request["uid"], perms=B.PRESETS[preset][1] if preset and role == "user" else None)
            nom = B.PRESETS[preset][0] if preset and role == "user" else B.ROLE_L[role]
            await notify(uid, f"✅ Сизга Gavhar назорат ботидан фойдаланишга рухсат берилди ({nom}). /start ни босинг.")
        elif act == "reject":
            u = B.load_users()
            u["pending"] = [p for p in u["pending"] if int(p) != int(uid)]
            B.save_users(u)
        elif act == "role":
            if int(uid) in B.ALLOWED:
                return web.json_response({"errors": ["Асосий админни ўзгартириб бўлмайди"]}, status=400)
            rec = B.user_rec(int(uid))
            if rec:
                B.add_user(int(uid), role, rec.get("name", ""))
        elif act == "preset":
            if preset:
                B.set_perms(int(uid), B.PRESETS[preset][1])
        elif act == "perms":
            B.set_perms(int(uid), b.get("perms") or [])
        elif act == "delete":
            if int(uid) in B.ALLOWED:
                return web.json_response({"errors": ["Асосий админни ўчириб бўлмайди"]}, status=400)
            if int(uid) == int(request["uid"] or 0):
                return web.json_response({"errors": ["Ўзингизни ўчира олмайсиз"]}, status=400)
            B.remove_user(int(uid))
        elif act == "invite":
            import secrets
            code = secrets.token_urlsafe(8)
            u = B.load_users()
            u["invites"] = {k: v for k, v in u["invites"].items() if B.inv_ok(v)}
            if role == "user" and not preset:
                preset = "tekshiruvchi"
            u["invites"][code] = {"role": role, "preset": preset if role == "user" else "", "exp": None, "by": request["uid"]}
            B.save_users(u)
            uname = None
            if TG_APP is not None:
                uname = (await TG_APP.bot.get_me()).username
            st = admin_state()
            st["link"] = f"https://t.me/{uname or 'BOT_USERNAME'}?start=inv_{code}"
            st["link_role"] = role
            st["link_nomi"] = B.PRESETS[preset][0] if role == "user" else "Admin"
            return web.json_response(st)
        else:
            return web.json_response({"errors": ["Номаълум амал"]}, status=400)
    st = admin_state()
    st["link"] = await bot_link()
    return web.json_response(st)


async def index(request):
    return web.FileResponse(BASE / "index.html", headers={"Cache-Control": "no-cache"})


def make_web():
    app = web.Application(middlewares=[auth_mw], client_max_size=300 * 1024 * 1024)  # Excel 300 МБ гача
    app.router.add_get("/", index)
    app.router.add_get("/api/holat", api_holat)
    app.router.add_get("/api/xatolar", api_xatolar)
    app.router.add_get("/api/fakturalar", api_fakturalar)
    app.router.add_get("/api/filtr", api_filtr)
    app.router.add_get("/api/me", api_me)
    app.router.add_post("/api/xatolar/excel", api_xatolar_excel)
    app.router.add_get("/api/admin", api_admin)
    app.router.add_post("/api/admin", api_admin_act)
    app.router.add_get("/api/transhlar", api_transhlar)
    app.router.add_post("/api/transh/tekshir", api_transh_tekshir)
    app.router.add_post("/api/transh", api_transh_saqla)
    app.router.add_post("/api/transh/yop", api_transh_yop)
    app.router.add_post("/api/chegara", api_chegara)
    app.router.add_post("/api/vozvrat/yop", api_vozvrat_yop)
    app.router.add_post("/api/transh/faol", api_transh_faol)
    app.router.add_post("/api/transh/ochir", api_transh_ochir)
    app.router.add_post("/api/transh/tahrir", api_transh_tahrir)
    app.router.add_get("/api/sozlama", api_sozlama)
    app.router.add_post("/api/seriya", api_seriya)
    app.router.add_post("/api/qqs", api_qqs)
    app.router.add_post("/api/qqs/metall", api_qqs_metall)
    app.router.add_post("/api/vozvrat/faol", api_vozvrat_faol)
    app.router.add_post("/api/vozvrat/qism", api_vozvrat_qism)
    app.router.add_post("/api/fiks", api_fiks)
    app.router.add_get("/api/vozvrat/tovarlar", api_vozvrat_tovarlar)
    app.router.add_post("/api/vozvrat/excel", api_vozvrat_excel)
    app.router.add_post("/api/oylar/excel", api_oylar_excel)
    app.router.add_post("/api/fiks/tahrir", api_fiks_tahrir)
    app.router.add_post("/api/vozvrat/tahrir", api_vozvrat_tahrir)
    app.router.add_post("/api/vozvrat/ochir", api_vozvrat_ochir)
    app.router.add_post("/api/fiks/faol", api_fiks_faol)
    app.router.add_post("/api/yuklash", api_yuklash)
    app.router.add_post("/api/faktura/excel", api_faktura_excel)
    app.router.add_post("/api/faktura/ochir", api_faktura_ochir)
    app.router.add_post("/api/hisobot", api_hisobot)
    app.router.add_get("/static/chart.umd.min.js", lambda r: web.FileResponse(BASE / "chart.umd.min.js"))
    app.router.add_get("/health", lambda r: web.Response(text="ok"))
    return app


# ---------------- бот ----------------
async def start_cmd(update, ctx):
    from telegram import InlineKeyboardButton, InlineKeyboardMarkup, WebAppInfo
    if ctx.args and ctx.args[0].startswith("inv_") and not B.allowed(update):
        if not await B.accept_invite(update, ctx, ctx.args[0][4:]):
            return
    if not B.allowed(update):
        return await B.deny(update, ctx)
    rec = B.user_rec(update.effective_user.id)
    if rec is not None and not rec.get("name"):
        B.add_user(update.effective_user.id, rec.get("role", "user"), B.uname(update.effective_user))
    kb = InlineKeyboardMarkup([[InlineKeyboardButton("🟡 Назоратни очиш", web_app=WebAppInfo(url=WEBAPP_URL))]]) if WEBAPP_URL else None
    await update.message.reply_text(
        "🟡 Gavhar — тилло нарх назорати\n\n"
        "📎 Фактура (Excel) ташланг — текшириб бераман\n"
        "💳 Янги пул — Gavhar нарх хабарини forward қилинг\n"
        "↩️ Возврат рўйхати — /vozvrat\n"
        "📊 Ҳолат — /holat\n"
        "❌ Хатолар Excel да — /xatolar\n"
        "🔎 Фақат текшириш (ойлик, 15 кунлик, эски фактура) — /tekshir\n"
        "📅 Ой якуни: пуллар қанча ишлатилди, кейинги ойга қанча ўтди — /oy_yakuni\n"
        "📑 Ойлар бўйича берилган юк Excel да — /oylar (битта ой: /oylar 2026-11)\n"
        "↩️ Возврат йиғмаси (грамм ва сумма) — /yigma\n"
        "🧾 ҚҚС (НДС) текшируви: Gavhar қўйган ↔ қонун бўйича — /qqs\n"
        "⏸ Пулни текширувдан ўчириш / ёқиш — /pul_ochir 1, /pul_yoq 1\n"
        "🔒 Возврат қисмини якунлаш — /vozvrat_yop 2\n"
        "↩️ Охирги фактурани бекор қилиш — /bekor\n\n"
        "Батафсил — «Назоратни очиш» тугмаси.", reply_markup=kb)


def make_bot():
    from telegram import Update
    from telegram.ext import Application, CallbackQueryHandler, CommandHandler, MessageHandler, filters
    app = Application.builder().token(TOKEN).build()
    app.add_handler(CommandHandler(["start", "help"], start_cmd))
    app.add_handler(CommandHandler("myid", B.myid))
    app.add_handler(CommandHandler("bekor", B.bekor))
    app.add_handler(CommandHandler("holat", B.holat))
    app.add_handler(CommandHandler("reestr", B.reestr))
    app.add_handler(CommandHandler("transh", B.transh))
    app.add_handler(CommandHandler("tozalash", B.tozalash))
    app.add_handler(CommandHandler("admin", B.admin))
    app.add_handler(CallbackQueryHandler(B.admin_cb, pattern="^ad_"))
    app.add_handler(CommandHandler("vozvrat", B.vozvrat))
    app.add_handler(CommandHandler(["fiks", "fiksatsiya", "yigma"], B.fiks_cmd))
    app.add_handler(CommandHandler(["oylar", "oylik_yuk"], B.oylar_cmd))
    app.add_handler(CommandHandler(["qayta", "qayta_tekshir"], B.qayta_cmd))
    app.add_handler(CommandHandler(["hammasi", "export"], B.hammasi_cmd))
    app.add_handler(CommandHandler("xatolar", B.xatolar_cmd))
    app.add_handler(CommandHandler("vozvrat_yop", B.vozvrat_yop))
    app.add_handler(CommandHandler("vozvrat_och", B.vozvrat_och))
    app.add_handler(CommandHandler(["oylik", "tekshir"], B.oylik))
    app.add_handler(CommandHandler("oy_yakuni", B.oy_yakuni))
    app.add_handler(CommandHandler(["qqs", "nds"], B.qqs_cmd))
    app.add_handler(CommandHandler("pul_ochir", B.pul_ochir))
    app.add_handler(CommandHandler("pul_yoq", B.pul_yoq))
    app.add_handler(CommandHandler("och", B.och))
    app.add_handler(CommandHandler("yop", B.yop))
    app.add_handler(CommandHandler("chegara", B.chegara))
    app.add_handler(CommandHandler("narxlar", B.narxlar))
    app.add_handler(CallbackQueryHandler(B.tozalash_cb, pattern="^rs_"))
    app.add_handler(CallbackQueryHandler(B.transh_cb, pattern="^tr_"))
    app.add_handler(CallbackQueryHandler(B.qqs_cb, pattern="^qq_"))
    app.add_handler(CallbackQueryHandler(B.returns_cb, pattern="^rv_"))
    app.add_handler(CallbackQueryHandler(B.qoshish_cb, pattern="^pq_"))
    app.add_handler(MessageHandler(filters.PHOTO | filters.Document.IMAGE, B.photo))
    app.add_handler(CallbackQueryHandler(B.fiks_rasm_cb, pattern="^fr_"))
    app.add_handler(MessageHandler(filters.Document.ALL, B.document))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, B.on_text))
    app.add_error_handler(B.on_error)
    return app, Update


async def main():
    global TG_APP
    B.ensure_data()
    runner = web.AppRunner(make_web())
    await runner.setup()
    await web.TCPSite(runner, "0.0.0.0", PORT).start()
    log.info("Mini app: порт %s, URL %s", PORT, WEBAPP_URL or "(WEBAPP_URL йўқ)")
    if TOKEN:
        from telegram import MenuButtonWebApp, WebAppInfo
        TG_APP, Update = make_bot()
        await TG_APP.initialize()
        await TG_APP.start()
        await TG_APP.updater.start_polling(allowed_updates=Update.ALL_TYPES)
        if WEBAPP_URL:
            await TG_APP.bot.set_chat_menu_button(menu_button=MenuButtonWebApp("Назорат", WebAppInfo(url=WEBAPP_URL)))
        log.info("Бот ишга тушди")
        if B.volume_yoq():
            log.warning("Volume уланмаган — маълумот деплойда ўчади")
            for aid in B.admin_ids():
                try:
                    await TG_APP.bot.send_message(aid, B.VOLUME_OGOH)
                except Exception:
                    pass
    else:
        log.warning("BOT_TOKEN йўқ — фақат веб сервер")
    await asyncio.Event().wait()


if __name__ == "__main__":
    asyncio.run(main())
