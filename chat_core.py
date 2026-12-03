# -*- coding: utf-8 -*-
"""
QQ 群聊天记录分析脚本（Excel → Word 总结报告）
==================================================

用途
    读取聊天记录导出工具生成的 xlsx（QQ 群导出常见格式，含 4 个工作表）：
        聊天记录  ：序号 / 时间 / 发送者 / 发送者QQ号 / 消息类型 / 消息内容 / 是否撤回 / 资源数量
        统计信息  ：统计项目 / 数值
        发送者统计：排名 / 发送者 / QQ号 / UID / 消息数量 / 占比(%)
        资源列表  ：序号 / 时间 / 发送者 / 发送者QQ号 / 资源类型 / 文件名 / 大小(字节) / URL
    统计后生成一份 Word 报告（群概况、消息结构、活跃度、讨论主题、资源分享、结语）。

依赖
    pip install openpyxl python-docx

用法
    python group_chat_summary.py -i "群聊.xlsx" -o "总结.docx"
    python group_chat_summary.py -i "群聊.xlsx" -o "总结.docx" -t "2027茶楠考研数学交流群" --limit-top 20

说明
    · 时间列是 ISO8601 的 UTC 时间（结尾 Z），脚本统一 +8 小时换算成北京时间再统计。
    · 表头按名称匹配，不依赖列的顺序；缺哪个工作表就跳过对应章节，不会报错。
    · 关键词统计 = 内置考研领域词表命中次数 + 语料里自动抽取的高频二元/三元词（已过滤口水词）。
"""

from __future__ import annotations

import argparse
import os
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta, timezone

from openpyxl import load_workbook

# --------------------------------------------------------------------------- #
# 领域词表：统计"讨论主题"用。想换群/换场景，直接改这里即可
# --------------------------------------------------------------------------- #
DOMAIN_KEYWORDS = [
    # 资源类
    "真题", "模拟卷", "模拟题", "押题", "讲义", "笔记", "答案", "解析", "资料",
    "网课", "视频", "课程", "教材", "书", "PDF", "pdf", "题库", "错题",
    # 数学分支
    "高数", "线代", "线性代数", "概率", "概率论", "数一", "数二", "数三",
    "极限", "导数", "微分", "积分", "二重积分", "三重积分", "曲线积分", "曲面积分",
    "级数", "无穷级数", "傅里叶", "中值定理", "泰勒", "洛必达", "夹逼", "等价无穷小",
    "矩阵", "行列式", "特征值", "特征向量", "秩", "线性方程组", "相似对角化", "二次型",
    "随机变量", "分布", "期望", "方差", "协方差", "大数定律", "中心极限", "假设检验", "参数估计",
    # 复习动作
    "答疑", "提问", "怎么做", "为什么", "求解", "证明", "思路", "公式", "定理", "定义",
    "推荐", "求推荐", "进度", "复习", "刷题", "打卡", "择校", "调剂", "复试", "初试",
]

# 自动抽词时过滤掉的"无意义高频词"（含引用/系统提示里的口水词）
STOP_GRAMS = {
    "这个", "那个", "什么", "怎么", "可以", "就是", "不是", "没有", "还是", "已经",
    "我们", "你们", "他们", "自己", "现在", "然后", "因为", "所以", "但是", "如果",
    "这样", "那样", "一下", "一个", "的话", "感觉", "知道", "觉得", "真的", "应该",
    "谢谢", "老师", "同学", "群友", "哈哈", "哈哈哈", "嗯嗯", "好的", "收到", "辛苦",
    "有没有", "是不是", "能不能", "为什么", "怎么样", "多少", "小时", "今天", "明天",
    # 引用前缀 / 系统消息带来的噪声
    "消息", "回复", "撤回", "一条", "群聊", "群主", "管理员", "全员", "图片", "文件",
    "链接", "表情", "红包", "发送", "查看", "加入", "邀请", "公告", "成员", "群成员",
    "回复了", "撤回了", "了一条", "条消息", "复了", "回了", "了群",
    # 通用口水词（在聊天语料里频次极高但不构成主题）
    "直接", "这么", "那么", "出来", "不会", "都是", "也是", "一直", "其实", "可能",
    "肯定", "一定", "不要", "不用", "还要", "需要", "看到", "发现", "开始", "结束",
    "时间", "东西", "事情", "有点", "比较", "非常", "特别", "已经", "估计", "确实",
    "问题", "情况", "地方", "时候", "以后", "之前", "最后", "第一", "第二", "然后",
    "是不", "我也", "还有", "大家", "这个", "真的", "感觉",
}

# 引用前缀：「[回复消息]@张三 内容」「回复 张三：内容」
QUOTE_PREFIX = re.compile(r"^\s*(?:\[回复消息\]\s*)?(?:@[^\s]{1,40}\s+)?\s*")
# 表情/图片占位符：「[图片]」「[表情]」
PLACEHOLDER = re.compile(r"\[[^\]\n]{1,10}\]")

# 不参与文本分析的噪声消息类型
NOISE_TYPES = {"系统消息", "撤回", "红包", "提示"}

# 资源类型中文化
RES_TYPE_LABELS = {
    "image": "图片", "file": "文件", "video": "视频", "audio": "语音",
    "voice": "语音", "emoji": "表情", "record": "语音", "flash": "闪照",
}

RESOURCE_THEME_RULES = [
    ("真题/模拟卷", ("真题", "模拟", "押题", "试卷", "套卷")),
    ("讲义/教材", ("讲义", "教材", "课本", "全书", "教程")),
    ("答案/解析", ("答案", "解析", "详解", "解答")),
    ("笔记/总结", ("笔记", "总结", "汇总", "梳理", "框架", "思维导图")),
    ("公式/定理卡", ("公式", "定理", "手册", "速查")),
    ("视频/音频", ("mp4", "avi", "mkv", "flv", "mp3", "m4a", "wav")),
    ("图片/截图", ("jpg", "jpeg", "png", "gif", "bmp", "webp")),
    ("压缩包", ("zip", "rar", "7z", "tar", "gz")),
]

CN_TZ = timezone(timedelta(hours=8))


# --------------------------------------------------------------------------- #
# 读表
# --------------------------------------------------------------------------- #
def parse_time(value):
    """把 '2026-08-18T06:54:04.000Z' 或 datetime 统一成北京时间。"""
    if value is None:
        return None
    if isinstance(value, datetime):
        dt = value
    else:
        text = str(value).strip()
        if not text:
            return None
        text = text.replace("Z", "+00:00")
        try:
            dt = datetime.fromisoformat(text)
        except ValueError:
            for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M"):
                try:
                    dt = datetime.strptime(text, fmt)
                    break
                except ValueError:
                    dt = None
            if dt is None:
                return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(CN_TZ).replace(tzinfo=None)


def sheet_rows(wb, name):
    """按表头名把工作表转成 list[dict]，找不到返回空列表。"""
    if name not in wb.sheetnames:
        return []
    ws = wb[name]
    rows = ws.iter_rows(values_only=True)
    try:
        header = [str(h).strip() if h is not None else "" for h in next(rows)]
    except StopIteration:
        return []
    out = []
    for values in rows:
        if values is None:
            continue
        item = {}
        for i, key in enumerate(header):
            if not key:
                continue
            item[key] = values[i] if i < len(values) else None
        if any(v not in (None, "") for v in item.values()):
            out.append(item)
    return out


def to_int(value, default=0):
    try:
        return int(float(str(value).strip()))
    except (TypeError, ValueError):
        return default


def human_size(num_bytes):
    size = float(num_bytes or 0)
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if size < 1024 or unit == "TB":
            return f"{size:.1f} {unit}" if unit != "B" else f"{int(size)} B"
        size /= 1024
    return f"{size:.1f} TB"


# --------------------------------------------------------------------------- #
# 统计
# --------------------------------------------------------------------------- #
def analyze(path, top_n=20, progress=None):
    def report(pct, msg):
        if progress:
            progress(pct, msg)

    report(5, "正在读取 Excel …")
    wb = load_workbook(path, read_only=True, data_only=True)
    messages = sheet_rows(wb, "聊天记录")
    resources = sheet_rows(wb, "资源列表")
    senders = sheet_rows(wb, "发送者统计")
    report(30, f"已读取 {len(messages):,} 条消息，开始统计 …")

    times, types, hour_counter, weekday_counter, day_counter = [], Counter(), Counter(), Counter(), Counter()
    type_chars = Counter()
    sender_msgs = Counter()
    pieces = []
    withdrawn = 0
    weekdays = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]

    for row in messages:
        dt = parse_time(row.get("时间"))
        mtype = str(row.get("消息类型") or "未知").strip() or "未知"
        types[mtype] += 1
        name = str(row.get("发送者") or "").strip() or "（未知）"
        sender_msgs[name] += 1
        content = row.get("消息内容")
        if isinstance(content, str) and content and mtype not in NOISE_TYPES:
            clean = PLACEHOLDER.sub(" ", QUOTE_PREFIX.sub("", content)).strip()
            if clean:
                pieces.append(clean)
                type_chars[mtype] += len(clean)
        if str(row.get("是否撤回") or "").strip() in ("是", "True", "true", "1"):
            withdrawn += 1
        if dt:
            times.append(dt)
            hour_counter[dt.hour] += 1
            weekday_counter[weekdays[dt.weekday()]] += 1
            day_counter[dt.strftime("%Y-%m-%d")] += 1

    total = len(messages)
    start = min(times) if times else None
    end = max(times) if times else None
    days = (end.date() - start.date()).days + 1 if start and end else 0

    # 发送者：优先用导出工具自带的统计表，没有就从聊天记录现算
    if senders:
        ranked = sorted(
            (
                (str(r.get("发送者") or "").strip(), to_int(r.get("消息数量")))
                for r in senders
                if str(r.get("发送者") or "").strip()
            ),
            key=lambda x: -x[1],
        )
    else:
        ranked = sender_msgs.most_common()
    active_senders = len([1 for _, c in ranked if c > 0])

    # 关键词命中
    keyword_hits = Counter()
    for kw in DOMAIN_KEYWORDS:
        hits = sum(p.count(kw) for p in pieces)
        if hits:
            keyword_hits[kw] = hits

    # 自动高频词（2~3 字纯中文），先剔除昵称碎片（@某人的名字会被反复切词）
    name_grams = set()
    for name, _ in (ranked[:100] or sender_msgs.most_common(100)):
        for seg in re.findall(r"[\u4e00-\u9fa5]{2,}", name):
            for n in (2, 3):
                for i in range(len(seg) - n + 1):
                    name_grams.add(seg[i:i + n])

    gram_counter = Counter()
    for text in pieces:
        for seg in re.findall(r"[\u4e00-\u9fa5]{2,}", text):
            for n in (2, 3):
                for i in range(len(seg) - n + 1):
                    g = seg[i:i + n]
                    if g in STOP_GRAMS or g in name_grams:
                        continue
                    gram_counter[g] += 1
    top_grams = [(g, c) for g, c in gram_counter.most_common(600) if c >= 20][:top_n]
    report(65, "完成关键词与话题统计 …")

    # 资源
    res_total = len(resources)
    res_bytes = sum(to_int(r.get("大小(字节)")) for r in resources)
    res_types = Counter(
        RES_TYPE_LABELS.get(str(r.get("资源类型") or "").strip().lower(),
                            str(r.get("资源类型") or "其他").strip() or "其他")
        for r in resources
    )
    res_senders = Counter(str(r.get("发送者") or "").strip() or "（未知）" for r in resources)
    res_themes = Counter()
    for r in resources:
        fname = str(r.get("文件名") or "").lower()
        for theme, keys in RESOURCE_THEME_RULES:
            if any(k in fname for k in keys):
                res_themes[theme] += 1
                break
        else:
            res_themes["其他"] += 1

    peak_day, peak_count = ("", 0)
    if day_counter:
        peak_day, peak_count = day_counter.most_common(1)[0]

    report(80, "统计数据就绪，准备生成 Word …")

    return {
        "total": total,
        "start": start,
        "end": end,
        "days": days,
        "avg_per_day": (total / days) if days else 0,
        "types": types,
        "withdrawn": withdrawn,
        "hours": hour_counter,
        "weekdays": weekday_counter,
        "days_counter": day_counter,
        "peak_day": peak_day,
        "peak_count": peak_count,
        "ranked": ranked[:top_n],
        "ranked_all": ranked,
        "active_senders": active_senders,
        "keywords": keyword_hits.most_common(top_n),
        "grams": top_grams,
        "chars": sum(type_chars.values()),
        "res_total": res_total,
        "res_bytes": res_bytes,
        "res_types": res_types,
        "res_senders": res_senders.most_common(10),
        "res_themes": res_themes,
    }


# --------------------------------------------------------------------------- #
# 生成 Word
# --------------------------------------------------------------------------- #
def build_doc(stats, title, out_path, top_n=20, progress=None):
    def report(pct, msg):
        if progress:
            progress(pct, msg)

    report(86, "正在排版文档 …")
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(2.2)
    section.bottom_margin = Cm(2.2)
    section.left_margin = Cm(2.4)
    section.right_margin = Cm(2.4)

    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal.font.size = Pt(10.5)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    def set_font(run, name="宋体", size=10.5, bold=False, color=None):
        run.font.name = name
        run.font.size = Pt(size)
        run.font.bold = bold
        run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
        if color:
            run.font.color.rgb = color

    def heading(text, level=1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(14 if level == 1 else 10)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(text)
        set_font(run, "微软雅黑", 14 if level == 1 else 12, True, RGBColor(0x1F, 0x3B, 0x66))
        return p

    def para(text, indent=True, size=10.5, space_after=4):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.4
        if indent:
            p.paragraph_format.first_line_indent = Pt(21)
        run = p.add_run(text)
        set_font(run, size=size)
        return p

    def shade(cell, color="E8EEF7"):
        tcPr = cell._tc.get_or_add_tcPr()
        sh = OxmlElement("w:shd")
        sh.set(qn("w:val"), "clear")
        sh.set(qn("w:color"), "auto")
        sh.set(qn("w:fill"), color)
        tcPr.append(sh)

    def table(headers, rows, widths=None):
        t = doc.add_table(rows=1, cols=len(headers))
        t.style = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, h in enumerate(headers):
            cell = t.rows[0].cells[i]
            cell.text = ""
            run = cell.paragraphs[0].add_run(str(h))
            set_font(run, "微软雅黑", 9.5, True)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            shade(cell)
        for row in rows:
            cells = t.add_row().cells
            for i, value in enumerate(row):
                cells[i].text = ""
                run = cells[i].paragraphs[0].add_run(str(value))
                set_font(run, size=9.5)
                cells[i].paragraphs[0].alignment = (
                    WD_ALIGN_PARAGRAPH.LEFT if i == 0 else WD_ALIGN_PARAGRAPH.CENTER
                )
        if widths:
            for row in t.rows:
                for i, w in enumerate(widths):
                    row.cells[i].width = Cm(w)
        doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    # ---- 封面标题 ----
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(24)
    run = p.add_run(f"{title} 聊天记录总结")
    set_font(run, "微软雅黑", 20, True, RGBColor(0x16, 0x2A, 0x4A))

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    span = ""
    if stats["start"] and stats["end"]:
        span = f"{stats['start']:%Y年%m月%d日} — {stats['end']:%Y年%m月%d日}"
    run = p.add_run(f"统计区间：{span}　｜　样本：{stats['total']:,} 条消息")
    set_font(run, size=10, color=RGBColor(0x5A, 0x63, 0x78))

    # ---- 一、群概况 ----
    heading("一、群概况")
    para(
        f"本次统计覆盖 {stats['days']} 天，共 {stats['total']:,} 条消息，"
        f"参与发言的成员 {stats['active_senders']:,} 人，日均 {stats['avg_per_day']:.0f} 条；"
        f"群内累计分享资源 {stats['res_total']:,} 个，合计约 {human_size(stats['res_bytes'])}。"
        f"消息量最高的一天是 {stats['peak_day']}，单日 {stats['peak_count']:,} 条。"
    )
    table(
        ["统计项目", "数值"],
        [
            ["消息总数", f"{stats['total']:,} 条"],
            ["统计区间", f"{stats['start']:%Y-%m-%d %H:%M} ~ {stats['end']:%Y-%m-%d %H:%M}" if stats["start"] else "—"],
            ["覆盖天数", f"{stats['days']} 天"],
            ["发言成员数", f"{stats['active_senders']:,} 人"],
            ["日均消息量", f"{stats['avg_per_day']:.0f} 条/天"],
            ["文字总量", f"{stats['chars']:,} 字"],
            ["撤回消息", f"{stats['withdrawn']:,} 条"],
            ["资源总数", f"{stats['res_total']:,} 个"],
            ["资源总体积", human_size(stats["res_bytes"])],
        ],
        widths=[6.0, 10.0],
    )

    # ---- 二、消息结构 ----
    heading("二、消息结构")
    type_rows = [[k, f"{v:,}", f"{v / stats['total'] * 100:.1f}%"] for k, v in stats["types"].most_common()]
    para("按导出工具标注的消息类型统计，可以看出发言是以文字交流为主，还是以文件、图片流转为主。")
    table(["消息类型", "数量", "占比"], type_rows, widths=[6.0, 5.0, 5.0])

    if stats["hours"]:
        peak_hours = stats["hours"].most_common(3)
        para(
            "活跃时段集中在 "
            + "、".join(f"{h} 点（{c:,} 条）" for h, c in peak_hours)
            + "，与考研复习的作息基本吻合：白天上课/自习间隙刷群，晚上集中讨论题目与资料。"
        )
        hour_rows = [[f"{h:02d}:00–{h:02d}:59", f"{stats['hours'].get(h, 0):,}"] for h in range(24)]
        table(["时段", "消息数"], hour_rows, widths=[8.0, 8.0])

    if stats["weekdays"]:
        wd_rows = [[d, f"{stats['weekdays'].get(d, 0):,}"] for d in ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]]
        para("按星期的分布如下，可以判断群活跃是否集中在周末。")
        table(["星期", "消息数"], wd_rows, widths=[8.0, 8.0])

    # ---- 三、活跃度 ----
    heading("三、活跃度分析")
    para(
        f"发言高度集中在少数活跃成员身上：前 {len(stats['ranked'])} 位成员贡献了 "
        f"{sum(c for _, c in stats['ranked']) / max(stats['total'], 1) * 100:.1f}% 的消息，"
        "长尾成员多为“潜水看资料”型。"
    )
    table(
        ["排名", "成员", "消息数", "占比"],
        [
            [i + 1, name, f"{count:,}", f"{count / max(stats['total'], 1) * 100:.2f}%"]
            for i, (name, count) in enumerate(stats["ranked"])
        ],
        widths=[2.2, 7.0, 3.4, 3.4],
    )

    if stats["days_counter"]:
        top_days = stats["days_counter"].most_common(10)
        para("单日消息量最高的 10 天，通常对应重要资料发布、模考出分或集中答疑的节点。")
        table(
            ["日期", "消息数"],
            [[d, f"{c:,}"] for d, c in top_days],
            widths=[8.0, 8.0],
        )

    # ---- 四、讨论主题 ----
    heading("四、讨论主题")
    if stats["keywords"]:
        para("对全部文字消息做关键词命中统计，命中次数越高说明该主题被反复讨论。")
        table(
            ["关键词", "出现次数"],
            [[k, f"{v:,}"] for k, v in stats["keywords"][:top_n]],
            widths=[8.0, 8.0],
        )
    if stats["grams"]:
        para("除人工词表外，另做了一次高频词自动抽取（已剔除“这个/可以/什么”等口水词），用于补充词表没覆盖到的话题。")
        table(
            ["高频词", "出现次数"],
            [[g, f"{c:,}"] for g, c in stats["grams"]],
            widths=[8.0, 8.0],
        )

    # ---- 五、资源分享 ----
    heading("五、资源分享")
    if stats["res_total"]:
        para(
            f"群内共流转 {stats['res_total']:,} 个资源文件，合计约 {human_size(stats['res_bytes'])}，"
            "以图片（题目截图、手写过程）和文档（讲义、真题、解析）为主。"
        )
        table(
            ["资源类型", "数量", "占比"],
            [
                [k, f"{v:,}", f"{v / stats['res_total'] * 100:.1f}%"]
                for k, v in stats["res_types"].most_common()
            ],
            widths=[6.0, 5.0, 5.0],
        )
        table(
            ["文件主题", "数量"],
            [[k, f"{v:,}"] for k, v in stats["res_themes"].most_common()],
            widths=[8.0, 8.0],
        )
        table(
            ["资源分享者", "分享数量"],
            [[n, f"{c:,}"] for n, c in stats["res_senders"]],
            widths=[9.0, 7.0],
        )
    else:
        para("该导出文件不含资源列表工作表，本章略。")

    # ---- 六、结语 ----
    heading("六、结语")
    para(
        "从数据看，这个群是典型的“答疑 + 资料中转”型学习群：消息量集中在少数活跃成员，"
        "讨论以真题、讲义、解题思路为主，资源分享密度高。对个人复习来说，"
        "更有效的用法是把它当资料库和答疑窗口，而不是全天候跟聊——"
        "按关键词（真题、解析、线代、概率）定期检索历史消息，比实时刷群收益更高。"
    )
    para("统计口径说明：时间统一换算为北京时间；消息数、发送者数、资源数均取自导出文件的原始记录；关键词为字符串命中次数，非语义分类。")

    doc.save(out_path)
    report(100, "报告已生成")
    return out_path


# --------------------------------------------------------------------------- #
def main(argv=None):
    ap = argparse.ArgumentParser(description="QQ 群聊天记录 Excel → Word 总结报告")
    ap.add_argument("-i", "--input", required=True, help="聊天记录 xlsx 路径")
    ap.add_argument("-o", "--output", default="", help="输出 docx 路径（默认与输入同目录）")
    ap.add_argument("-t", "--title", default="", help="群名称（默认取文件名）")
    ap.add_argument("--limit-top", type=int, default=20, help="排行榜取前多少名，默认 20")
    args = ap.parse_args(argv)

    src = os.path.abspath(args.input)
    if not os.path.exists(src):
        print(f"找不到文件：{src}")
        return 2
    out = args.output or os.path.splitext(src)[0] + "_总结.docx"
    out = os.path.abspath(out)
    title = args.title or os.path.splitext(os.path.basename(src))[0]

    print(f"读取：{src}")
    stats = analyze(src, top_n=args.limit_top)
    print(
        f"  消息 {stats['total']:,} 条 / {stats['days']} 天 / 成员 {stats['active_senders']:,} 人 / "
        f"资源 {stats['res_total']:,} 个（{human_size(stats['res_bytes'])}）"
    )
    build_doc(stats, title, out, top_n=args.limit_top)
    print(f"已生成：{out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
