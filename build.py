# -*- coding: utf-8 -*-
"""
日程表.xlsx  ->  calendar.ics

日常用法：改完 Excel，双击「更新日历.bat」即可。

设计要点（都是踩过的坑）：
  * UID 稳定：来自「标题 + 开始时间」的内容哈希，无需手工编号
  * SEQUENCE 递增：内容一改就 +1，客户端才会认更新
  * 删除不消失：先输出 STATUS:CANCELLED 保留 30 天，避免别人日历里残留幽灵事件
  * 折行按 75 字节（不是字符），中文不会把 UTF-8 切断
  * 一律 CRLF 换行，时间统一转 UTC（Z 结尾）
"""

import csv
import hashlib
import json
import os
import sys
from datetime import date, datetime, time as dtime, timedelta, timezone

if hasattr(sys.stdout, "reconfigure"):
    try:
        # Windows 控制台下 Python 的 stdout 走 PEP 528 的 UTF-8 通道，
        # 必须用 utf-8 输出；改成 gbk 会出现一串问号
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

BASE = os.path.dirname(os.path.abspath(__file__))
SRC_XLSX = os.path.join(BASE, "日程表.xlsx")
SRC_CSV = os.path.join(BASE, "日程表.csv")
OUT_ICS = os.path.join(BASE, "calendar.ics")
MIRROR_ICS = os.path.join(BASE, "a-share.ics")   # 同一份内容的备用地址，用于绕开 Google 对旧 URL 的抓取缓存
STATE = os.path.join(BASE, "state.json")

# 中国无夏令时，固定 +8 就绝对准确，且不依赖 tzdata
TZ = timezone(timedelta(hours=8))

CAL_NAME = "A股事件日历"
UID_DOMAIN = "calendar.local"      # UID 后缀，仅作唯一性标识，不必是真实域名
CANCELLED_KEEP_DAYS = 30

EXCEL_EPOCH = datetime(1899, 12, 30)

# 表头别名：容忍列顺序变化、名字微调
ALIASES = {
    "title": ["标题", "主题", "summary", "名称"],
    "start": ["开始", "开始时间", "start", "起始"],
    "end":   ["结束", "结束时间", "end", "终止"],
    "loc":   ["地点", "location", "位置"],
    "desc":  ["备注", "说明", "description", "详情"],
    "status":["状态", "status"],
    "allday":["全天", "allday", "all day"],
}


# ---------------------------------------------------------------- 读取

def read_xlsx(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    return rows


def read_csv(path):
    for enc in ("utf-8-sig", "gbk", "utf-8"):
        try:
            with open(path, "r", encoding=enc, newline="") as f:
                return [tuple(r) for r in csv.reader(f)]
        except UnicodeDecodeError:
            continue
    raise RuntimeError("日程表.csv 编码无法识别，请另存为 UTF-8 或 GBK")


def map_columns(header):
    """表头 -> 内部字段名"""
    idx = {}
    for i, cell in enumerate(header):
        name = str(cell or "").strip().lower().replace(" ", "")
        for key, names in ALIASES.items():
            if key in idx:
                continue
            if name in [n.lower() for n in names]:
                idx[key] = i
                break
    missing = [k for k in ("title", "start") if k not in idx]
    if missing:
        raise RuntimeError(f"日程表缺少必需列：{missing}（至少要有「标题」和「开始」）")
    return idx


def parse_dt(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime.combine(v, dtime.min)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return EXCEL_EPOCH + timedelta(days=float(v))
    s = str(v).strip()
    if not s:
        return None
    s = s.replace("/", "-").replace("年", "-").replace("月", "-").replace("日", " ")
    s = s.replace("T", " ").strip()
    fmts = ["%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
            "%Y-%m-%d %H", "%y-%m-%d %H:%M"]
    for f in fmts:
        try:
            return datetime.strptime(s, f)
        except ValueError:
            pass
    # 最后兜底：交给 fromisoformat
    try:
        return datetime.fromisoformat(s)
    except ValueError:
        return None


def is_truthy(v):
    return str(v or "").strip().lower() in ("y", "yes", "是", "1", "true", "全天")


def load_events(path):
    rows = read_xlsx(path) if path.lower().endswith(".xlsx") else read_csv(path)
    if not rows:
        return []
    # 跳过开头的空行，找到表头
    header_i = 0
    for i, r in enumerate(rows[:10]):
        if any(str(c or "").strip() for c in r):
            header_i = i
            break
    idx = map_columns(rows[header_i])

    def cell(r, key):
        i = idx.get(key)
        if i is None or i >= len(r):
            return None
        return r[i]

    events = []
    for r in rows[header_i + 1:]:
        if not r or not any(str(c or "").strip() for c in r):
            continue
        title = str(cell(r, "title") or "").strip()
        start = parse_dt(cell(r, "start"))
        if not title or start is None:
            continue

        allday = is_truthy(cell(r, "allday"))
        end = parse_dt(cell(r, "end"))
        # 智能兜底：没标「全天」，但时间只精确到日期（00:00:00），
        # 且结束也是日期（00:00:00）或留空 → 自动按全天处理，
        # 避免退化成「凌晨 00:00 的会议」
        if (not allday
                and (start.hour, start.minute, start.second) == (0, 0, 0)
                and (end is None or (end.hour, end.minute, end.second) == (0, 0, 0))):
            allday = True
        if allday:
            start = start.replace(hour=0, minute=0, second=0, microsecond=0)
            if end is None:
                end = start + timedelta(days=1)
            else:
                end = end.replace(hour=0, minute=0, second=0, microsecond=0)
                if end <= start:
                    end = start + timedelta(days=1)
                else:
                    # 「结束」按含尾理解：填 2/5 到 2/13 就是放到 2/13，
                    # ICS 的 DTEND 是开区间，所以要再 +1 天
                    end = end + timedelta(days=1)
        else:
            start = start.replace(microsecond=0)
            end = end or start + timedelta(hours=1)
            if end <= start:
                end = start + timedelta(hours=1)

        status_raw = str(cell(r, "status") or "").strip().lower()
        if status_raw in ("取消", "已取消", "cancelled", "canceled", "x"):
            status = "CANCELLED"
        elif status_raw in ("暂定", "待定", "tentative", "?"):
            status = "TENTATIVE"
        else:
            status = "CONFIRMED"
        cancelled = status == "CANCELLED"

        # UID 只由「标题 + 开始时间」决定，不再依赖手工编号列：
        #   * 插入 / 删除 / 调整行序，都不影响其他条目的身份
        #   * 改地点 / 备注 / 结束时间，UID 不变，原地更新
        #   * 改标题或开始时间，会重建这一条（视觉上等价，只是换了身份）
        fp = f"{title}|{start.isoformat()}"
        uid = hashlib.md5(fp.encode("utf-8")).hexdigest()[:16] + f"@{UID_DOMAIN}"

        events.append({
            "uid": uid,
            "title": title,
            "start": start,
            "end": end,
            "loc": str(cell(r, "loc") or "").strip(),
            "desc": str(cell(r, "desc") or "").strip(),
            "allday": allday,
            "status": status,
            "cancelled": cancelled,
        })
    return events


# ---------------------------------------------------------------- ICS 语法

def esc(s):
    return (str(s).replace("\\", "\\\\")
                  .replace(";", "\\;")
                  .replace(",", "\\,")
                  .replace("\r\n", "\\n")
                  .replace("\n", "\\n")
                  .replace("\r", "\\n"))


def fold(line):
    """按 75 个八位组折行，续行前缀一个空格，且不切断 UTF-8 多字节"""
    b = line.encode("utf-8")
    parts, first = [], True
    while b:
        limit = 75 if first else 74
        cut = min(limit, len(b))
        if cut < len(b):
            while cut > 0 and (b[cut] & 0xC0) == 0x80:
                cut -= 1
        parts.append(b[:cut].decode("utf-8"))
        b = b[cut:]
        first = False
    return "\r\n ".join(parts)


def utc(dt):
    return dt.replace(tzinfo=TZ).astimezone(timezone.utc).strftime("%Y%m%dT%H%M%SZ")


def date_str(dt):
    return dt.strftime("%Y%m%d")


def fingerprint(ev):
    raw = json.dumps({k: (v.isoformat() if isinstance(v, datetime) else v)
                      for k, v in ev.items() if k not in ("seq",)}, sort_keys=True,
                     ensure_ascii=False)
    return hashlib.md5(raw.encode("utf-8")).hexdigest()


def build_vevent(ev, seq, stamp):
    L = ["BEGIN:VEVENT",
         f"UID:{ev['uid']}",
         f"DTSTAMP:{stamp}",
         f"LAST-MODIFIED:{stamp}",
         f"SEQUENCE:{seq}"]
    if ev.get("allday"):
        L.append(f"DTSTART;VALUE=DATE:{date_str(ev['start'])}")
        L.append(f"DTEND;VALUE=DATE:{date_str(ev['end'])}")
    else:
        L.append(f"DTSTART:{utc(ev['start'])}")
        L.append(f"DTEND:{utc(ev['end'])}")
    L.append(f"SUMMARY:{esc(ev['title'])}")
    if ev.get("loc"):
        L.append(f"LOCATION:{esc(ev['loc'])}")
    if ev.get("desc"):
        L.append(f"DESCRIPTION:{esc(ev['desc'])}")
    L.append("STATUS:" + ("CANCELLED" if ev.get("cancelled")
                          else (ev.get("status") or "CONFIRMED")))
    L.append("TRANSP:OPAQUE")
    # 提醒：开会前 15 分钟（-PT15M）。不想要就删掉这一行和 END 前那行
    L.append("BEGIN:VALARM")
    L.append("ACTION:DISPLAY")
    L.append("DESCRIPTION:" + esc(ev["title"]))
    L.append("TRIGGER:-PT15M")
    L.append("END:VALARM")
    L.append("END:VEVENT")
    return L


# ---------------------------------------------------------------- 主流程

def main():
    src = SRC_XLSX if os.path.exists(SRC_XLSX) else SRC_CSV
    if not os.path.exists(src):
        print(f"[×] 找不到 {os.path.basename(SRC_XLSX)} 或 {os.path.basename(SRC_CSV)}")
        return 1

    events = load_events(src)
    if not events:
        print("[!] 没读到任何有效日程，检查「标题」「开始时间」是否填写")
        return 1

    state = {}
    if os.path.exists(STATE):
        with open(STATE, "r", encoding="utf-8") as f:
            state = json.load(f)

    now = datetime.now(TZ)
    stamp = now.astimezone(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    new_state, lines = {}, []
    changed = added = removed = 0

    for ev in events:
        old = state.get(ev["uid"])
        fp = fingerprint(ev)
        if old is None:
            seq = 0
            added += 1
        elif old.get("fingerprint") == fp and not old.get("cancelled_at"):
            seq = old["seq"]
        else:
            seq = old["seq"] + 1
            changed += 1
        lines += build_vevent(ev, seq, stamp)
        new_state[ev["uid"]] = {
            "seq": seq, "fingerprint": fp,
            "snapshot": {k: (v.isoformat() if isinstance(v, datetime) else v)
                         for k, v in ev.items()},
            "cancelled_at": None,
        }

    # 本次消失的事件：补发 CANCELLED，保留 30 天
    for uid, old in state.items():
        if uid in new_state:
            continue
        snap = dict(old.get("snapshot") or {})
        if not snap:
            continue
        c_at = old.get("cancelled_at") or now.isoformat()
        age = (now - datetime.fromisoformat(c_at)).days
        if age > CANCELLED_KEEP_DAYS:
            continue
        for k in ("start", "end"):
            if isinstance(snap.get(k), str):
                snap[k] = datetime.fromisoformat(snap[k])
        snap["cancelled"] = True
        seq = old["seq"] + (0 if old.get("cancelled_at") else 1)
        lines += build_vevent(snap, seq, stamp)
        new_state[uid] = {"seq": seq, "fingerprint": old.get("fingerprint"),
                          "snapshot": old.get("snapshot"), "cancelled_at": c_at}
        removed += 1

    head = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//peizhi//My Calendar//CN",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        f"X-WR-CALNAME:{esc(CAL_NAME)}",
        "X-WR-TIMEZONE:Asia/Shanghai",
        "REFRESH-INTERVAL;VALUE=DURATION:PT1H",
        "X-PUBLISHED-TTL:PT1H",
    ]
    body = head + lines + ["END:VCALENDAR"]

    payload = "\r\n".join(fold(l) for l in body) + "\r\n"

    # 内容（除时间戳外）没变就不重写文件，避免每次双击都产生一条无意义提交
    def _strip(t):
        return "\n".join(x for x in t.replace("\r\n", "\n").split("\n")
                         if not x.startswith(("DTSTAMP:", "LAST-MODIFIED:")))

    if os.path.exists(OUT_ICS):
        try:
            with open(OUT_ICS, "r", encoding="utf-8") as f:
                old = f.read()
            if _strip(old) == _strip(payload):
                with open(STATE, "w", encoding="utf-8") as f:
                    json.dump(new_state, f, ensure_ascii=False, indent=1)
                with open(MIRROR_ICS, "wb") as f:
                    f.write(payload.encode("utf-8"))
                print(f"[=] 日程无变化，保持不变（{len(new_state)} 条）")
                return 0
        except Exception:
            pass

    with open(OUT_ICS, "wb") as f:      # 二进制写，防止 Windows 再补一层换行
        f.write(payload.encode("utf-8"))
    with open(MIRROR_ICS, "wb") as f:   # 备用地址，内容与主文件完全一致
        f.write(payload.encode("utf-8"))

    with open(STATE, "w", encoding="utf-8") as f:
        json.dump(new_state, f, ensure_ascii=False, indent=1)

    total = len(new_state)
    print(f"[√] 已生成 calendar.ics  （有效 {total} 条：新增 {added} / 更新 {changed} / 取消 {removed}）")
    print(f"    文件大小 {len(payload.encode('utf-8'))} 字节")
    return 0


if __name__ == "__main__":
    sys.exit(main())
