"""Generate a standard iCalendar (.ics) file for the 4-day training cycle."""

from datetime import datetime, timedelta
from pathlib import Path
import uuid

START_DATE = datetime(2026, 12, 1)
SWAP_EFFECTIVE_DATE = datetime(2026, 12, 6)  # From 2026-12-06 onward: Day 2 = 胸, Day 3 = 腿
CYCLES = 21  # 21 cycles * 4 days = 84 days (12 weeks)
WORKOUT_START_HOUR = 12
WORKOUT_START_MIN = 0
WORKOUT_DURATION_MIN = 70  # 12:00 - 13:10
REMINDER_MINUTES = 30

BACK_PLAN = {
    "title": "背 + 后束 + 二头 + 腹",
    "emoji": "🏋️",
    "description": (
        "【时间窗口】12:00-13:10（若午休开会/补觉，延至 18:00-22:00）\n\n"
        "【练前热身（4分钟）】\n"
        "1. 弹力带肩绕环 + 弹力带面拉：各 1组×15次\n"
        "2. 直臂下压（轻重量）：2组×15次（激活背阔肌，沉肩不耸肩）\n\n"
        "【正式训练（18组，约44分钟）】\n"
        "1. 高位下拉 / 引体向上：4组×8-12次（约35-40kg或自重）\n"
        "2. 宽距划船（坐姿器械/杠铃）：4组×10-12次（顶峰停顿1秒）\n"
        "3. 绳索面拉（带大拇指朝后外旋）：4组×12-15次（改圆肩核心）\n"
        "4. 上斜哑铃弯举（45°凳）：3组×10-12次（强手臂+拉肩前束）\n"
        "5. 练腹二选一（负重5kg卷腹 / 反向山羊5kg转体）：3组×15-20次\n\n"
        "【练后拉伸（4分钟）】\n"
        "扶墙背阔肌拉伸（每侧30秒×2）+ 婴儿式下背放松（45秒）\n\n"
        "【注意】下拉/划船不后仰借力；面拉宁轻勿重，避免斜方肌代偿。"
    ),
}

LEG_PLAN = {
    "title": "腿 + 髋 + 肩中束 + 手臂补充",
    "emoji": "🦵",
    "description": (
        "【时间窗口】12:00-13:10（若午休开会/补觉，延至 18:00-22:00）\n\n"
        "【练前热身（5分钟）】\n"
        "1. 伟大拉伸（World's Greatest Stretch）：每侧5次×1组（底部停顿2秒+胸椎转体）\n"
        "2. 徒手深蹲底部停顿：10次×1组 → 空杆深蹲：10次×1组\n\n"
        "【正式训练（19组，约43分钟）】\n"
        "1. 杠铃深蹲：4组×8-10次（前2周60-65kg找轨迹，第3周追75kg）\n"
        "2. 罗马尼亚硬拉 RDL（或传统硬拉）：3组×8-10次（护腰首选RDL 60-70kg）\n"
        "3. 倒蹬腿举（或分腿蹲2组）：3组×10-12次\n"
        "4. 【超级组】髋内收/外展（每次择一）+ 哑铃侧平举：各3-4组×12-15次\n"
        "5. 绳索锤式弯举：3组×12次（强肱肌与前臂）\n\n"
        "【练后拉伸（4分钟）】\n"
        "股四头肌拉伸（每侧30秒）+ 腘绳肌拉伸（每侧30秒）+ 蝴蝶式髋内收拉伸（45秒）\n\n"
        "【注意】深蹲/RDL留1-2次余力（RIR 1-2），下背发酸即停；午饭后至少消化25分钟再练。"
    ),
}

CHEST_PLAN = {
    "title": "胸 + 三头 + 后束 + 腹",
    "emoji": "💪",
    "description": (
        "【时间窗口】12:00-13:10（若午休开会/补觉，延至 18:00-22:00）\n\n"
        "【练前热身（4分钟）】\n"
        "1. 弹力带肩外旋：每侧15次×1-2组（护肩袖核心）\n"
        "2. 俯卧撑肩胛激活：10次 → 卧推空杆/30kg/42.5kg 各6-8次\n\n"
        "【正式训练（23组含超级组，约44分钟）】\n"
        "1. 平板杠铃卧推：4组×8-12次（当前55kg×11×4，满12次升57.5kg）\n"
        "2. 上斜哑铃卧推：4组×10-12次（当前16kg×12×4，可尝试升18kg）\n"
        "3. 助力双杠臂屈伸：3组×10-12次（当前助力26kg，下放至大臂平行地面）\n"
        "4. 【超级组】蝴蝶机夹胸 + 蝴蝶机反向飞鸟（后束）：各3组×12-15次\n"
        "5. 【超级组】绳索过顶臂屈伸 + 练腹二选一：各3组×12-15次\n\n"
        "【练后拉伸（4分钟，防圆肩必做）】\n"
        "门框推胸肌拉伸（上/中/下各25秒×2）+ 过顶三头拉伸（每侧30秒）\n\n"
        "【注意】卧推与臂屈伸全程沉肩；练后胸肌拉伸不要省，防止加重圆肩。"
    ),
}

DAYS_LEGACY = [
    {"summary": f"{BACK_PLAN['emoji']} Day 1：{BACK_PLAN['title']}", "description": BACK_PLAN["description"]},
    {"summary": f"{LEG_PLAN['emoji']} Day 2：{LEG_PLAN['title']}", "description": LEG_PLAN["description"]},
    {"summary": f"{CHEST_PLAN['emoji']} Day 3：{CHEST_PLAN['title']}", "description": CHEST_PLAN["description"]},
    None,
]

DAYS = [
    {"summary": f"{BACK_PLAN['emoji']} Day 1：{BACK_PLAN['title']}", "description": BACK_PLAN["description"]},
    {"summary": f"{CHEST_PLAN['emoji']} Day 2：{CHEST_PLAN['title']}", "description": CHEST_PLAN["description"]},
    {"summary": f"{LEG_PLAN['emoji']} Day 3：{LEG_PLAN['title']}", "description": LEG_PLAN["description"]},
    None,  # Day 4: Rest day (no calendar event needed)
]


def escape_ics(text: str) -> str:
    return (
        text.replace("\\", "\\\\")
        .replace(";", "\\;")
        .replace(",", "\\,")
        .replace("\n", "\\n")
    )


def fold_line(line: str) -> str:
    """Fold lines at 75 octets per RFC 5545."""
    encoded = line.encode("utf-8")
    if len(encoded) <= 75:
        return line
    parts = []
    current = bytearray()
    for ch in line:
        ch_bytes = ch.encode("utf-8")
        limit = 75 if not parts else 74
        if len(current) + len(ch_bytes) > limit:
            parts.append(current.decode("utf-8"))
            current = bytearray(ch_bytes)
        else:
            current.extend(ch_bytes)
    if current:
        parts.append(current.decode("utf-8"))
    return "\r\n ".join(parts)


def build_ics() -> str:
    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//Antigravity//Training Calendar//ZH",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        "X-WR-CALNAME:2026训练计划（背胸腿循环）",
        "X-WR-TIMEZONE:Asia/Shanghai",
        "REFRESH-INTERVAL;VALUE=DURATION:PT6H",
        "X-PUBLISHED-TTL:PT6H",
    ]

    now_utc = datetime.utcnow().strftime("%Y%m%dT%H%M%SZ")
    total_days = CYCLES * len(DAYS)

    for offset in range(total_days):
        day = START_DATE + timedelta(days=offset)
        schedule = DAYS if day >= SWAP_EFFECTIVE_DATE else DAYS_LEGACY
        plan = schedule[offset % len(schedule)]
        if plan is None:
            continue

        start_dt = day.replace(hour=WORKOUT_START_HOUR, minute=WORKOUT_START_MIN)
        end_dt = start_dt + timedelta(minutes=WORKOUT_DURATION_MIN)

        uid = f"training-{day.strftime('%Y%m%d')}@antigravity.local"
        seq = 1 if day >= SWAP_EFFECTIVE_DATE else 0
        event_lines = [
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{now_utc}",
            f"SEQUENCE:{seq}",
            f"DTSTART;TZID=Asia/Shanghai:{start_dt.strftime('%Y%m%dT%H%M%S')}",
            f"DTEND;TZID=Asia/Shanghai:{end_dt.strftime('%Y%m%dT%H%M%S')}",
            f"SUMMARY:{escape_ics(plan['summary'])}",
            f"DESCRIPTION:{escape_ics(plan['description'])}",
            "BEGIN:VALARM",
            "ACTION:DISPLAY",
            f"DESCRIPTION:{escape_ics('准备热身：' + plan['summary'])}",
            f"TRIGGER:-PT{REMINDER_MINUTES}M",
            "END:VALARM",
            "END:VEVENT",
        ]
        lines.extend(event_lines)

    lines.append("END:VCALENDAR")
    return "\r\n".join(fold_line(line) for line in lines) + "\r\n"


if __name__ == "__main__":
    out_path = Path(__file__).parent / "training.ics"
    out_path.write_text(build_ics(), encoding="utf-8", newline="")
    print(f"Generated {out_path} ({out_path.stat().st_size} bytes)")
