"""
零 AI · 本地智能辅助模块 (V2.0)
1. 全中文“人话故障翻译官”：将底层文件占用、磁盘未挂载、老版 .xls 格式、SQLite 锁及企业微信错误码翻译成老板一眼能懂的大白话（原因 + 解决办法）。
2. 乱格式快递收件信息拆分器：纯本地规则识别微信复制粘贴的“姓名 + 手机号/座机 + 省市区街道地址 + 产品名称或编号 + 数量”，无需规整空格也能开单寄样。
3. 库存低量警报与定期自动播报管理：默认每月自动汇总一次低库存预警与经营简报（支持 每月 / 每月X号 / 每15天 / 每周 / 关闭），游标独立存于 .system/digest_state.json。
"""
from __future__ import annotations

import datetime as dt
import errno
import json
import math
import os
import re
import tempfile
import threading
from pathlib import Path
from typing import Any


_DIGEST_STATE_LOCK = threading.Lock()


class AmbiguousItemTokenError(ValueError):
    """同一标识同时命中一件商品的名称与另一件商品的编号时抛出，严禁不同指令静默指向不同商品。"""


def resolve_item_from_rows(items_rows: list[Any], query_tok: str) -> dict[str, Any] | None:
    """
    全系统唯一统一的【商品名称 / 简码】查找器（入库、出库、开单、寄样、改价、设预警、算成本共用）：
    - 精确匹配商品名称（含大小写不敏感）或商品编号（大小写不敏感）；
    - 若历史遗留账库中出现“甲商品名 == 乙商品编号”，立即抛 AmbiguousItemTokenError 明确拦截，绝不让出库和开单指向两件不同的货！
    """
    q = (query_tok or "").strip()
    if not q:
        return None
    q_up = q.upper()
    matched_by_id: dict[int, dict[str, Any]] = {}
    for raw in items_rows:
        d = dict(raw)
        nm = str(d.get("name") or "").strip()
        cd = str(d.get("code") or "").strip()
        if nm == q or nm.upper() == q_up or (cd and cd.upper() == q_up):
            matched_by_id[int(d["id"])] = d
    if not matched_by_id:
        return None
    if len(matched_by_id) > 1:
        conflict_desc = "、".join(f"【[{v['code']}] {v['name']}】" for v in matched_by_id.values())
        raise AmbiguousItemTokenError(
            f"“{q}”同时匹配到多件不同货品（{conflict_desc}），为防发错货或扣错库存已拦截！请改用无歧义的唯一编号。"
        )
    return next(iter(matched_by_id.values()))


# 企业微信官方常见错误码 -> 大白话原因与操作指引
WECOM_ERRCODE_PLAIN_MAP: dict[int, str] = {
    40001: "企业微信 Secret（应用密钥）填错了或已在后台重置。请打开企业微信管理后台 → 应用管理 → 自建应用，重新复制 Secret 填入本机设置。",
    40013: "企业微信 CorpID（企业ID）填错了。请到企业微信管理后台 → 我的企业 → 最底部复制正确的企业 ID。",
    40014: "企业微信访问凭证已过期或密钥有误，请检查 Secret 与 CorpID 是否对应同一家企业。",
    40056: "企业微信 AgentId（应用ID）格式不对，请填纯数字（例如 1000002）。",
    41001: "缺少企业微信凭证，请先在工作台右上角【设置】填好 CorpID、Secret 和 AgentId。",
    45009: "企业微信接口今日调用太频繁触发腾讯限流，请过几分钟再试（本地账目和 PDF 已正常保存）。",
    48002: "当前企业微信应用没有发消息权限，请在企微后台检查该自建应用是否已被停用。",
    60020: "企业微信后台拦截了本机发送请求（未配置企业可信 IP 白名单）。请打开企微管理后台 → 应用管理 → 点进该自建应用 → 拉到底部【企业可信IP】，把你当前的公网 IP 填进去即可。",
    60111: "找不到这位员工的企业微信账号，请确认该员工已加入企业通讯录。",
    81013: "这位员工不在该自建应用的“可见范围”内，企微拒绝推送。请在企微后台 → 该自建应用 → 修改【可见范围】，把需要用系统的员工或部门勾上。",
}

# 中国省级/常见行政区与地址特征词（零 AI 本地快递地址识别）
_PROVINCE_PREFIXES = (
    "北京", "天津", "上海", "重庆", "河北", "山西", "辽宁", "吉林", "黑龙江",
    "江苏", "浙江", "安徽", "福建", "江西", "山东", "河南", "湖北", "湖南",
    "广东", "海南", "四川", "贵州", "云南", "陕西", "甘肃", "青海", "台湾",
    "内蒙古", "广西", "西藏", "宁夏", "新疆", "香港", "澳门",
)
_ADDR_KEYWORDS = (
    "省", "市", "区", "县", "镇", "乡", "街道", "大道", "路", "街", "巷", "弄",
    "胡同", "村", "开发区", "工业区", "工业园", "产业园", "园区", "大厦", "广场",
    "中心", "城", "苑", "园", "小区", "花园", "公寓", "商贸城", "批发市场", "档口",
    "号楼", "栋", "幢", "单元", "室", "号", "层", "楼",
)


def translate_error_to_plain_chinese(exc_or_msg: BaseException | str, context: str = "") -> str:
    """把生硬的底层英文报错或企微错误码翻译成“哪里卡住了 + 原因 + 现在怎么做”的大白话。"""
    if isinstance(exc_or_msg, BaseException):
        raw = str(exc_or_msg).strip() or exc_or_msg.__class__.__name__
        err_no = getattr(exc_or_msg, "errno", None)
        win_err = getattr(exc_or_msg, "winerror", None)
    else:
        raw = str(exc_or_msg or "").strip()
        err_no = None
        win_err = None

    low = raw.lower()
    prefix = f"【{context}】" if context else ""

    # 1. 如果本身已经是清晰中文业务报错且不含底层英文异常前缀，原样保留并润色其中的企微错误码
    m_wx = re.search(r"errcode[=:\s]+(-?\d+)", low)
    if m_wx:
        code = int(m_wx.group(1))
        if code in WECOM_ERRCODE_PLAIN_MAP:
            return f"{prefix}{WECOM_ERRCODE_PLAIN_MAP[code]}（企微返回码：{code}）"

    # 2. 文件被 Excel / WPS / PDF 阅读器占用锁住
    if (
        isinstance(exc_or_msg, PermissionError)
        or err_no in (errno.EACCES, errno.EPERM)
        or win_err in (5, 32, 33)
        or "permission denied" in low
        or "being used by another process" in low
        or "另一个程序正在使用" in raw
    ):
        if any(k in raw for k in ("已经被", "模拟", "未能留存", "安全限制")) and not any(
            e in low for e in ("errno", "permission denied", "winerror")
        ):
            return raw
        return (
            f"{prefix}文件暂时写不进去：最常见原因是你电脑上的 Excel、WPS 或 PDF 阅读器正打开着这份文件占住了它"
            f"（或文件夹被设成了只读）。\n"
            f"👉 解决办法：请先把打开的 Excel 表格或合同 PDF 窗口关掉，再重新点一次操作（或发送【刷新文件夹】）。"
        )

    # 3. 路径不存在 / 外接移动硬盘未插好
    if (
        isinstance(exc_or_msg, FileNotFoundError)
        or err_no == errno.ENOENT
        or "no such file or directory" in low
    ):
        if "找不到初始化文件" in raw:
            return (
                f"{prefix}{raw}\n"
                f"👉 解决办法：请先点击工作台【下载初始化总表】填好上传，或检查账本存放文件夹是否正确。"
            )
        return (
            f"{prefix}找不到对应的账本文件或文件夹。\n"
            f"👉 解决办法：如果你把账本放在移动硬盘或 U 盘里，请检查移动硬盘是不是松了没插好；"
            f"也可以点右上角【设置 → 存储位置】重新核对文件夹。"
        )

    # 4. 磁盘空间已满
    if err_no == errno.ENOSPC or "no space left on device" in low or "database or disk is full" in low:
        return (
            f"{prefix}电脑硬盘或移动硬盘已经满了，写不下新数据。\n"
            f"👉 解决办法：请先清理一下磁盘里的无用大文件、腾出一点空间后再试。"
        )

    # 5. 老版 .xls 或损坏的表格文件
    if any(
        k in low
        for k in (
            "file is not a zip file",
            "not a zip file",
            "ole2",
            "xlrd",
            "badzipfile",
            "does not support old .xls",
        )
    ):
        return (
            f"{prefix}无法读取这份表格：它可能是老版本的 `.xls` 格式，或者不是标准 Excel 文件。\n"
            f"👉 解决办法：请用 Excel 或 WPS 打开它，点击左上角【另存为】，文件类型选择【Excel 工作簿 (*.xlsx)】保存后再上传。"
        )

    # 6. SQLite 并发繁忙
    if "database is locked" in low or "database table is locked" in low:
        return (
            f"{prefix}账本刚刚正在写入另一笔账，稍微撞车了。\n"
            f"👉 解决办法：不用担心，账不会乱，请等 1～2 秒再点一次发送即可。"
        )

    # 7. 数据库文件损坏
    if "database disk image is malformed" in low or "file is not a database" in low:
        return (
            f"{prefix}账本数据库文件读取异常（可能因突然拔掉移动硬盘或断电引起）。\n"
            f"👉 解决办法：你之前生成的 5 个分类 Excel 和 PDF 合同文件夹都还在，可先备份整个账本文件夹后再恢复。"
        )

    # 8. 网络不通（仅影响向手机企业微信主动推送文件，不影响本机记账）
    if any(k in low for k in ("urlopen error", "timed out", "connection refused", "name or service not known", "ssl:")):
        return (
            f"{prefix}电脑暂时连不上企业微信服务器（网络波动或断网了）。\n"
            f"👉 解决办法：本机账目和 PDF 合同已经正常保存在电脑文件夹里；等网络恢复后会继续处理。"
        )

    return raw


def detect_xls_binary_hint(raw_bytes: bytes) -> str | None:
    """识别用户误传的老版 Office 97-2003 (.xls) 复合文档头或纯文本 CSV，直接给大白话提示。"""
    if raw_bytes.startswith(b"\xd0\xcf\x11\xe0"):
        return (
            "你上传的是老版 Excel（.xls）格式文件，系统需要标准的 .xlsx 格式。"
            "请用 Excel 或 WPS 打开该文件，点【另存为 → Excel 工作簿 (.xlsx)】后再上传。"
        )
    if not raw_bytes.startswith(b"PK\x03\x04"):
        return (
            "你上传的文件不是有效的 Excel 工作簿（.xlsx）。"
            "请勿直接改文件后缀名；请用 Excel 或 WPS 打开后点【另存为 → Excel 工作簿 (.xlsx)】，或先点“下载初始化总表”填写。"
        )
    return None


def _is_number_token(tok: str) -> bool:
    try:
        v = float(tok)
        return math.isfinite(v)
    except ValueError:
        return False


_PHONE_LABEL_PAT = r"(?:收件人电话|收货人电话|联系电话|联系方式|手机号码|固定电话|电话号码|手机号|座机号|手机|电话|座机)"
_NAME_LABEL_PAT = r"(?:收件人姓名|收货人姓名|客户名称|收件人|收货人|联系人|收方|买家|客户|姓名|称呼)"
_REGION_LABEL_PAT = r"(?:所在地区|省市区县|省市区|所属地区|地区)"
_DETAIL_LABEL_PAT = r"(?:详细地址|收货地址|收件地址|寄件地址|街道地址|地址)"
_ALL_LABEL_PAT = rf"(?:{_PHONE_LABEL_PAT}|{_NAME_LABEL_PAT}|{_REGION_LABEL_PAT}|{_DETAIL_LABEL_PAT})"
_COLON_LABEL_RE = re.compile(
    rf"(?:(?P<phone>{_PHONE_LABEL_PAT})|(?P<name>{_NAME_LABEL_PAT})|(?P<region>{_REGION_LABEL_PAT})|(?P<detail>{_DETAIL_LABEL_PAT}))\s*[:：]"
)
_STANDALONE_LABEL_PREFIX_RE = re.compile(rf"^{_ALL_LABEL_PAT}\s*[:：]?\s*")
_STANDALONE_LABEL_WHOLE_RE = re.compile(rf"^{_ALL_LABEL_PAT}\s*[:：]?$")

_MULTI_CHAR_ADDR_KEYWORDS = (
    "街道", "大道", "公路", "胡同", "开发区", "高新区", "工业区", "工业园",
    "产业园", "科技园", "物流园", "创业园", "商贸城", "批发市场", "大厦",
    "广场", "中心", "小区", "花园", "公寓", "新村", "号楼", "号院", "档口",
)
_ADMIN_ROAD_SUFFIXES = (
    "省", "市", "区", "县", "镇", "乡", "路", "街", "巷", "弄", "村", "园", "苑", "城",
)
_BUILDING_ROOM_RE = re.compile(
    r"(?:\d+\s*(?:号楼|号院|号|栋|幢|座|单元|室|层|楼|弄|巷|组|队|档口)"
    r"|[A-Za-z]\d*\s*(?:栋|幢|座|单元|室|层|楼|区)"
    r"|(?:[一二三四五六七八九十百]+)(?:号楼|栋|幢|座|单元|室|层|楼))"
)
_COMPANY_NAME_SUFFIXES = (
    "有限公司", "股份公司", "集团公司", "责任公司", "有限合伙",
    "公司", "集团", "制衣厂", "纺织厂", "染整厂", "印染厂", "机械厂",
    "电子厂", "塑料厂", "包装厂", "加工厂", "工厂", "商行", "经营部",
    "门市部", "工作室", "合作社",
)
_STREET_OR_DOOR_MARKERS = (
    "路", "街", "大道", "巷", "弄", "号", "栋", "幢", "单元", "室", "楼", "层", "镇", "街道", "工业园", "开发区",
)


def _is_address_segment(seg: str) -> bool:
    """独立判断单个无标签文本片段是否属于收货地址（绝不把排在地址后面的收件人姓名吞进地址！）。"""
    s = (seg or "").strip()
    if not s:
        return False
    # 纯公司/商行名（不含街道门牌词）归为客户/收件方名称
    if s.endswith(_COMPANY_NAME_SUFFIXES) and not any(k in s for k in _STREET_OR_DOOR_MARKERS):
        return False
    if any(s.startswith(p) for p in _PROVINCE_PREFIXES):
        return True
    if _BUILDING_ROOM_RE.search(s):
        return True
    if any(kw in s for kw in _MULTI_CHAR_ADDR_KEYWORDS):
        return True
    if len(s) >= 3 and s.endswith(_ADMIN_ROAD_SUFFIXES):
        return True
    hit_cnt = sum(1 for kw in _ADDR_KEYWORDS if kw in s)
    return len(s) >= 7 and hit_cnt >= 2


def _strip_residual_label(seg: str) -> str:
    s = (seg or "").strip(" \t\r\n,，;；|")
    while s:
        if _STANDALONE_LABEL_WHOLE_RE.match(s):
            return ""
        new_s = _STANDALONE_LABEL_PREFIX_RE.sub("", s).strip(" \t\r\n,，;；|")
        if new_s == s:
            break
        s = new_s
    return s


def _clean_recipient_text(raw_block: str) -> tuple[str, str, str]:
    """
    从任意顺序、任意杂乱格式的微信/电商复制收件人文本中提取 (客户或收件人称呼, 电话号码, 收货地址)。
    支持：
    - 姓名在前：'王总 138****0000 江苏省苏州市工业园区星湖街88号'
    - 地址最前、姓名居中：'江苏省苏州市工业园区星湖街88号 张三 138****0000'
    - 多行电商标签：'所在地区：广东省佛山市顺德区\\n详细地址：工业大道66号\\n收货人：李四\\n手机号码：139-****-5678'
    - 无空格黏连或仅有简单称呼 '老王'
    """
    txt = (raw_block or "").strip()
    if not txt:
        return "", "", ""

    phone = ""
    # 先匹配带连字符/空格分隔或连续的 11 位手机号（掩码示例：138-****-0000 或 138 **** 0000）
    m_mob = re.search(r"(?<!\d)(1[3-9]\d[\s\-]?\d{4}[\s\-]?\d{4})(?!\d)", txt)
    if m_mob:
        phone = re.sub(r"[\s\-]+", "", m_mob.group(1))
        txt = (txt[: m_mob.start()] + " | " + txt[m_mob.end() :]).strip()
    else:
        # 备选：区号座机（掩码示例：0512-****8888）
        m_tel = re.search(r"(?<!\d)(0\d{2,3}-\d{7,8})(?!\d)", txt)
        if m_tel:
            phone = m_tel.group(1)
            txt = (txt[: m_tel.start()] + " | " + txt[m_tel.end() :]).strip()

    # 扫描全部带冒号的显式标签（支持多行“所在地区 + 详细地址 + 收件人 + 手机号码”任意顺序排列，零残片残留）
    explicit_names: list[str] = []
    region_parts: list[str] = []
    detail_parts: list[str] = []

    label_matches = list(_COLON_LABEL_RE.finditer(txt))
    if label_matches:
        rebuilt_chunks: list[str] = []
        cursor = 0
        for i, m_lbl in enumerate(label_matches):
            if m_lbl.start() > cursor:
                rebuilt_chunks.append(txt[cursor : m_lbl.start()])
            next_lbl_start = label_matches[i + 1].start() if (i + 1 < len(label_matches)) else len(txt)
            raw_between = txt[m_lbl.end() : next_lbl_start]
            # 在换行、竖线、分号、中英文逗号处截断当前标签值，防止吞掉同行的无标签姓名或下一行内容
            m_delim = re.search(r"[\r\n|,，;；]", raw_between)
            if m_delim:
                val_str = raw_between[: m_delim.start()]
                val_end_pos = m_lbl.end() + m_delim.start()
            else:
                val_str = raw_between
                val_end_pos = next_lbl_start
            clean_val = _strip_residual_label(val_str)
            if clean_val:
                if m_lbl.group("name"):
                    explicit_names.append(clean_val)
                elif m_lbl.group("region"):
                    region_parts.append(re.sub(r"\s+", "", clean_val))
                elif m_lbl.group("detail"):
                    detail_parts.append(clean_val)
                # phone 标签下若有残余非号码备注直接丢弃，避免污染姓名或地址
            rebuilt_chunks.append(" | ")
            cursor = val_end_pos
        if cursor < len(txt):
            rebuilt_chunks.append(txt[cursor:])
        txt = "".join(rebuilt_chunks)

    raw_segments = [
        _strip_residual_label(seg)
        for seg in re.split(r"[\n\r|,，;；]+", txt)
        if seg and seg.strip()
    ]

    expanded_segs: list[str] = []
    for seg in raw_segments:
        if not seg:
            continue
        for token_part in [p.strip() for p in seg.split() if p.strip()]:
            cleaned_tok = _strip_residual_label(token_part)
            if not cleaned_tok:
                continue
            # 处理无空格黏连的“张三江苏省苏州市...”
            splitted = False
            for prov in _PROVINCE_PREFIXES:
                pos = cleaned_tok.find(prov)
                if pos > 0 and not cleaned_tok[:pos].endswith(("省", "市", "区", "县")):
                    left = _strip_residual_label(cleaned_tok[:pos])
                    right = _strip_residual_label(cleaned_tok[pos:])
                    if left:
                        expanded_segs.append(left)
                    if right:
                        expanded_segs.append(right)
                    splitted = True
                    break
            if not splitted:
                expanded_segs.append(cleaned_tok)

    name_parts: list[str] = []
    unlabeled_addr_parts: list[str] = []

    for seg in expanded_segs:
        if not seg:
            continue
        if _is_address_segment(seg):
            unlabeled_addr_parts.append(seg)
        else:
            name_parts.append(seg)

    # 合并“所在地区” + “详细地址” + 无标签补充门牌段（自动消除省市区重复前缀与多余空格）
    combined_addr_list: list[str] = []
    region_joined = "".join(region_parts).strip()
    detail_joined = "".join(detail_parts).strip() if all(not d.isascii() for d in detail_parts) else " ".join(detail_parts).strip()
    detail_joined = re.sub(r"\s+", "", detail_joined) if (detail_joined and not any(ch.isascii() and ch.isalpha() for ch in detail_joined)) else detail_joined
    if region_joined and detail_joined:
        if detail_joined.startswith(region_joined):
            combined_addr_list.append(detail_joined)
        else:
            combined_addr_list.append(region_joined + detail_joined)
    elif region_joined:
        combined_addr_list.append(region_joined)
    elif detail_joined:
        combined_addr_list.append(detail_joined)

    for ua in unlabeled_addr_parts:
        if not combined_addr_list or ua not in combined_addr_list[-1]:
            combined_addr_list.append(ua)

    final_name = (" ".join(explicit_names).strip()) or (" ".join(name_parts).strip())
    final_addr = (
        "".join(combined_addr_list).strip()
        if all(not a.isascii() for a in combined_addr_list)
        else " ".join(combined_addr_list).strip()
    )
    final_addr = re.sub(r"\s+", " ", final_addr).strip(" ,，;；|")

    # 仅当整段文字里确实没有填写任何姓名/称呼时，才用“客户(尾号xxxx)”兜底
    if not final_name:
        if phone:
            final_name = f"客户({phone[-4:]})"
        elif final_addr:
            final_name = final_addr[:8]

    return final_name, phone, final_addr


def parse_smart_order_command(
    raw_body: str,
    doc_type: str,
    items_rows: list[dict[str, Any]],
    customers_rows: list[dict[str, Any]],
) -> dict[str, Any]:
    """
    零 AI 智能解析【开单 / 寄样】指令正文：
    - 既 100% 兼容原有的标准写法：'宏达示范客户公司 标准产品一号 10 [本单单价]'
    - 又支持产品简码输入：'老王 P001 10'
    - 又支持直接粘贴乱格式微信快递收件信息（含换行、逗号、手机号、省市区地址、多商品及快递单号）：
      例如：'王总138...浙江省杭州市萧山区XX路88号 P001 10 P002 5'
    返回：
      {
        "ok": True/False,
        "error": "...",
        "customer_name": "...",
        "phone": "...",
        "address": "...",
        "matched_customer": dict | None,
        "raw_items": [{"item": dict, "qty_token": str, "price_token": str | None}, ...],
        "tracking_no": "...",
      }
    """
    def _match_item(tok: str) -> dict[str, Any] | None:
        return resolve_item_from_rows(items_rows, tok)

    body_clean = (raw_body or "").strip()
    token_matches = list(re.finditer(r"[^\s,，;；]+", body_clean))
    tokens = [m.group(0) for m in token_matches]
    if len(tokens) < 3:
        return {"ok": False, "reason": "too_short"}

    # 从左到右找第一个“匹配商品库（名称或编号）且紧跟一个数字（数量）”的位置作为商品区起点！
    first_item_idx: int | None = None
    try:
        for i in range(1, len(tokens) - 1):
            cand_tok = tokens[i].strip("，,；;")
            next_tok = tokens[i + 1].strip("，,；;")
            if _match_item(cand_tok) is not None and _is_number_token(next_tok):
                first_item_idx = i
                break
    except AmbiguousItemTokenError as amb_exc:
        return {"ok": False, "error": f"❌ {amb_exc}"}

    if first_item_idx is None:
        # 兼容老提示语义：如果只有3~4个词且第1个词是普通客户名、第2个词不在商品库，报明确的“找不到该商品/编号”
        if len(tokens) <= 4 and not re.search(r"1[3-9]\d[\s\-]?\d{4}[\s\-]?\d{4}", body_clean):
            bad_tok = tokens[1].strip("，,；;")
            return {
                "ok": False,
                "error": (
                    f"❌ 账本里没有名称或编号为“{bad_tok}”的商品。\n"
                    f"👉 发送【编号】可查看所有产品编号与名称对照表（或发【库存】查看现有商品）。"
                ),
            }
        return {
            "ok": False,
            "error": (
                "❌ 未识别到要开单的【产品名称（或编号）和数量】。\n"
                "👉 你可以这样发（收件人电话地址直接粘贴在前面，最后写上产品编号和数量）：\n"
                "• 简写：开单 老王 P001 10\n"
                "• 带快递地址：寄样 张三 138****0000 江苏省苏州市XX路88号 P001 2"
            ),
        }

    # 如果 first_item_idx == 1 且客户词里不含手机号/冒号/省市区特征，按原样保留客户名（100% 兼容老测试）
    raw_customer_tokens = tokens[:first_item_idx]
    if (
        len(raw_customer_tokens) == 1
        and not re.search(
            r"(?:1[3-9]\d[\s\-]?\d{4}[\s\-]?\d{4}|0\d{2,3}-\d{7,8}|[:：,，]|省|市|区|县|路|街)",
            raw_customer_tokens[0],
        )
    ):
        customer_name = raw_customer_tokens[0]
        phone = ""
        address = ""
    else:
        # 直接按首个商品词在原始字符串中的精确字符偏移截取前半段，100% 保留原有换行、逗号与多行标签！
        item_char_start = token_matches[first_item_idx].start()
        raw_recip_str = body_clean[:item_char_start].strip(" \t\r\n,，;；|") if item_char_start > 0 else " ".join(raw_customer_tokens)
        customer_name, phone, address = _clean_recipient_text(raw_recip_str)
        if not customer_name:
            customer_name = raw_customer_tokens[0].strip("，,；;")

    # 解析从 first_item_idx 开始的商品明细与可选快递单号
    rest = [t.strip("，,；;") for t in tokens[first_item_idx:] if t.strip("，,；;")]
    idx = 0
    raw_items: list[dict[str, Any]] = []
    tracking_no = ""

    try:
        while idx < len(rest):
            tok = rest[idx]
            it_obj = _match_item(tok)
            if doc_type == "寄样" and idx == len(rest) - 1 and len(raw_items) >= 1 and it_obj is None:
                tracking_no = (
                    tok.split(":", 1)[-1].split("：", 1)[-1].strip()
                    if tok.startswith(("单号", "快递"))
                    else tok
                )
                break

            if it_obj is None:
                return {
                    "ok": False,
                    "error": (
                        f"❌ 账本里没有名称或编号为“{tok}”的商品。\n"
                        f"👉 发送【编号】可一键查看所有产品编号与名称。"
                    ),
                }
            if idx + 1 >= len(rest):
                return {
                    "ok": False,
                    "error": f"❌ 请在“{tok}”后面填上数量，例如：{it_obj['code']} 10",
                }
            qty_tok = rest[idx + 1]
            idx += 2

            price_tok: str | None = None
            if doc_type == "销售" and idx < len(rest) and _match_item(rest[idx]) is None:
                if _is_number_token(rest[idx]):
                    price_tok = rest[idx]
                    idx += 1
                elif rest[idx].startswith(("单号", "快递")) and idx == len(rest) - 1:
                    tracking_no = rest[idx].split(":", 1)[-1].split("：", 1)[-1].strip()
                    idx += 1

            raw_items.append({"item": it_obj, "qty_token": qty_tok, "price_token": price_tok})
    except AmbiguousItemTokenError as amb_exc:
        return {"ok": False, "error": f"❌ {amb_exc}"}

    # 匹配老客户（先按名称，若没匹配到且有手机号则按手机号匹配老客户！）
    cust_by_name = {str(c["name"]).strip(): dict(c) for c in customers_rows}
    cust_by_phone = {
        str(c["phone"]).strip(): dict(c)
        for c in customers_rows
        if str(c.get("phone") or "").strip() and "*" not in str(c.get("phone") or "")
    }
    matched_cust = cust_by_name.get(customer_name)
    if matched_cust is None and phone and phone in cust_by_phone:
        matched_cust = cust_by_phone[phone]

    # 如果本单没带电话/地址但匹配到了老客户档案，自动带出老客户电话和收货地址印上合同！
    if matched_cust is not None:
        if not phone and matched_cust.get("phone"):
            phone = str(matched_cust["phone"])
        if not address and matched_cust.get("address"):
            address = str(matched_cust["address"])

    return {
        "ok": True,
        "customer_name": customer_name,
        "phone": phone,
        "address": address,
        "matched_customer": matched_cust,
        "raw_items": raw_items,
        "tracking_no": tracking_no,
    }


# =============================================================================
# 定期自动播报管理（默认每月播报一次低库存预警与经营简报）
# =============================================================================
def normalize_broadcast_schedule(raw: str) -> str:
    """
    标准化定期播报周期设置：
    - '每月'（默认，每月 1 号起首次打开或定时检查触发一次）
    - '每月15号'（每月指定日 1~28 号起触发当月播报）
    - '每15天'（每半月上下半月各触发一次）
    - '每周'（每周触发一次）
    - '关闭'
    """
    s = (raw or "").strip().lower()
    if not s or s in {"默认", "每月", "月报", "每月一次", "一个月", "1个月", "monthly"}:
        return "每月"
    if s in {"关闭", "关", "否", "不播报", "无", "没有", "off", "none"}:
        return "关闭"
    if s in {"每周", "每周一次", "周报", "weekly"}:
        return "每周"
    if s in {"每15天", "半月", "每半月", "15天"}:
        return "每15天"
    m_day = re.match(r"^每月\s*(\d{1,2})\s*[号日]?$", s)
    if m_day:
        d = int(m_day.group(1))
        if 1 <= d <= 28:
            return f"每月{d}号"
        raise ValueError("每月指定播报日期请填 1～28 号之间（例如：每月1号 或 每月15号），避免小月没有 29～31 号")
    raise ValueError(
        f"不支持的播报周期“{raw}”。可选填：【每月】（默认）、【每月15号】（1~28号均可）、【每15天】、【每周】或【关闭】"
    )


def current_broadcast_period_key(
    schedule: str,
    now_dt: dt.datetime | None = None,
    *,
    allow_prev_month_catchup: bool = False,
) -> str | None:
    """
    计算当前时刻所属的播报周期键；若尚未到达本月指定日或已关闭则返回 None：
    - 对“每月15号”这类指定日期模式：当月尚未到达指定号数时（如 12 月 2 日），默认返回 None，
      确保首次设置或新开账本严格等到当月指定日才首次播报（绝不在 12 月 2 日提前发一份“11月周期”）；
    - 仅当 allow_prev_month_catchup=True（即该指定日规则在上月指定日之前早已生效、但上月整月未开机漏播）时，才允许补播上月周期。
    """
    norm = normalize_broadcast_schedule(schedule)
    if norm == "关闭":
        return None
    d = now_dt or dt.datetime.now()
    if norm == "每月":
        return f"M:{d.year:04d}-{d.month:02d}"
    if norm.startswith("每月") and norm.endswith("号"):
        target_day = int(norm[2:-1])
        if d.day < target_day:
            if not allow_prev_month_catchup:
                return None
            prev_month_last = d.replace(day=1) - dt.timedelta(days=1)
            return f"MD{target_day}:{prev_month_last.year:04d}-{prev_month_last.month:02d}"
        return f"MD{target_day}:{d.year:04d}-{d.month:02d}"
    if norm == "每15天":
        half = "H1" if d.day <= 15 else "H2"
        return f"SM:{d.year:04d}-{d.month:02d}-{half}"
    if norm == "每周":
        iso_y, iso_w, _ = d.isocalendar()
        return f"W:{iso_y:04d}-W{iso_w:02d}"
    return f"M:{d.year:04d}-{d.month:02d}"


def extract_target_month_from_period_key(period_key: str | None) -> str | None:
    """从周期键（如 'M:2027-01'、'MD15:2027-01'、'SM:2027-01-H2'）提取对应的目标账期月份 'YYYY-MM'。"""
    if not period_key:
        return None
    m = re.match(r"^(?:M|MD\d{1,2}|SM):(\d{4}-\d{2})", period_key.strip())
    return m.group(1) if m else None


def build_periodic_digest_text(
    db: Any,
    schedule: str = "每月",
    manual: bool = False,
    *,
    now_dt: dt.datetime | None = None,
    target_month: str | None = None,
) -> str:
    """
    生成《库存预警与经营定期播报》全中文简报：
    - 正常当期播报或手动播报：统计当前账期月份的销售与实际回款；
    - 跨月补播（如 2 月 2 日补播 1 月份 MD15:2027-01）：报表标题、新签销售与实际回款严格按待补播月份 (target_month='2027-01') 查询汇总，绝不把 2 月数据冒充 1 月补报！
    """
    eff_now = now_dt or dt.datetime.now()
    now_s = eff_now.strftime("%Y-%m-%d %H:%M")
    cur_month = eff_now.strftime("%Y-%m")
    month_prefix = target_month.strip()[:7] if (target_month and len(target_month.strip()) >= 7) else cur_month
    is_catchup = (not manual) and (month_prefix != cur_month)

    with db.connect() as conn:
        items = conn.execute("SELECT * FROM items ORDER BY category DESC, code").fetchall()
        month_sales = conn.execute(
            "SELECT * FROM orders WHERE doc_type='销售' AND ship_status!='已撤销' AND created_at LIKE ?",
            (f"{month_prefix}%",),
        ).fetchall()
        all_active_sales = conn.execute(
            "SELECT * FROM orders WHERE doc_type='销售' AND ship_status!='已撤销'"
        ).fetchall()
        month_payments = conn.execute(
            """
            SELECT COALESCE(SUM(fr.amount), 0) AS total_collected
            FROM finance_records fr
            JOIN orders o ON o.id = fr.order_id
            WHERE fr.record_type='收款' AND fr.is_reversed=0
              AND o.ship_status!='已撤销'
              AND fr.created_at LIKE ?
            """,
            (f"{month_prefix}%",),
        ).fetchone()

    low_items = [
        r for r in items
        if r["low_stock_alert"] is not None and float(r["stock"]) <= float(r["low_stock_alert"]) + 1e-9
    ]
    signed_amt = sum(float(s["total_amount"]) for s in month_sales)
    collected_amt = float(month_payments["total_collected"] or 0.0)
    unpaid_amt = sum(max(round(float(s["total_amount"]) - float(s["paid_amount"]), 2), 0.0) for s in all_active_sales)
    unbilled_cnt = sum(1 for s in all_active_sales if s["invoice_status"] == "未开票")

    if manual:
        title_tag = "手动即时播报"
    elif is_catchup:
        title_tag = f"定期自动补播 · 补报账期：{month_prefix} | 周期：{schedule}"
    else:
        title_tag = f"定期自动播报 · 周期：{schedule}"

    lines = [
        f"📢 【库存警报与经营简报】（{title_tag} | {now_s}）",
        "----------------",
    ]
    if low_items:
        lines.append(f"⚠️ 低库存警报（共 {len(low_items)} 种已达或低于警戒线，请及时补货/安排生产）：")
        for r in low_items:
            st_v = float(r["stock"])
            al_v = float(r["low_stock_alert"])
            st_s = str(int(st_v)) if st_v.is_integer() else f"{st_v:.2f}"
            al_s = str(int(al_v)) if al_v.is_integer() else f"{al_v:.2f}"
            lines.append(f"  • [{r['code']}] {r['name']}：仅剩 {st_s} {r['unit']}（警戒线 {al_s} {r['unit']}）")
    else:
        lines.append(f"✅ 库存健康：全部 {len(items)} 种原料与成品均高于警戒线，暂无缺货警报。")

    overview_head = f"📊 {month_prefix} 经营概况（跨月补报）：" if is_catchup else f"📊 {month_prefix} 经营概况："
    period_lbl = f"{month_prefix} " if is_catchup else "本月"
    lines.extend(
        [
            "----------------",
            overview_head,
            f"  • {period_lbl}新签销售：{len(month_sales)} 单（合计 ¥{signed_amt:,.2f}）",
            f"  • {period_lbl}实际回款：¥{collected_amt:,.2f}",
            f"  • 累计待收货款：¥{unpaid_amt:,.2f} | 待开发票：{unbilled_cnt} 单",
            "💡 调整周期请发：播报设置 每月（或 每月15号 / 每15天 / 每周 / 关闭） | 设单品警报发：设预警 编号 数量",
        ]
    )
    return "\n".join(lines)


def _load_digest_state_unlocked(state_file: Path) -> dict[str, Any]:
    if not state_file.is_file():
        return {}
    try:
        obj = json.loads(state_file.read_text(encoding="utf-8"))
        return obj if isinstance(obj, dict) else {}
    except Exception:
        return {}


def _write_digest_state_unlocked(sys_dir: Path, state_file: Path, state: dict[str, Any]) -> None:
    try:
        sys_dir.mkdir(parents=True, exist_ok=True)
        fd, tmp_p = tempfile.mkstemp(prefix=".tmp_digest_", suffix=".json", dir=str(sys_dir))
        os.close(fd)
        tmp_path = Path(tmp_p)
        try:
            tmp_path.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")
            tmp_path.replace(state_file)
        except BaseException:
            tmp_path.unlink(missing_ok=True)
            raise
    except OSError:
        pass


def peek_periodic_digest(
    db: Any,
    sys_dir: Path,
    now_dt: dt.datetime | None = None,
    channel: str = "wecom",
) -> tuple[str, str, str] | None:
    """
    只读检查指定通道（'web' 本地网页工作台 或 'wecom' 企业微信手机推送）在当前周期是否待播报：
    - 两个通道各自维护独立的游标键（last_web_period_key vs last_wecom_period_key），先打开网页工作台绝不会吞掉当月企微推送！
    - 对“每月X号”指定日模式：记录该规则首次生效日期 schedule_anchor_date，若当前日 < X 号且规则生效晚于上月 X 号（如 12 月 2 日新建账本设“每月15号”），
      严格等到当月 15 号才首次播报，绝不提前发上月周期！
    - 仅预览返回 (period_key, schedule, digest_text)，不提前标记已发送，确保企微首次发送失败时下次检查能自动重试！
    """
    if db.get_setting("initialized", "0") != "1":
        return None
    raw_sched = db.get_setting("report_schedule", "每月")
    try:
        sched = normalize_broadcast_schedule(raw_sched)
    except ValueError:
        sched = "每月"
    if sched == "关闭":
        return None

    d = now_dt or dt.datetime.now()
    today_iso = d.date().isoformat()
    cursor_field = f"last_{channel}_period_key"
    state_file = sys_dir / "digest_state.json"

    allow_prev_catchup = False
    with _DIGEST_STATE_LOCK:
        state = _load_digest_state_unlocked(state_file)
        if state.get("schedule_anchor_for") != sched or not state.get("schedule_anchor_date"):
            state["schedule_anchor_for"] = sched
            state["schedule_anchor_date"] = today_iso
            _write_digest_state_unlocked(sys_dir, state_file, state)
        anchor_iso = str(state.get("schedule_anchor_date") or today_iso)

    if sched.startswith("每月") and sched.endswith("号") and d.day < int(sched[2:-1]):
        target_day = int(sched[2:-1])
        prev_month_last = d.replace(day=1) - dt.timedelta(days=1)
        prev_due_iso = dt.date(prev_month_last.year, prev_month_last.month, target_day).isoformat()
        allow_prev_catchup = anchor_iso <= prev_due_iso

    period_key = current_broadcast_period_key(
        sched,
        now_dt=d,
        allow_prev_month_catchup=allow_prev_catchup,
    )
    if not period_key:
        return None

    if state.get(cursor_field) == period_key:
        return None

    target_month = extract_target_month_from_period_key(period_key)
    digest_txt = build_periodic_digest_text(
        db,
        schedule=sched,
        manual=False,
        now_dt=d,
        target_month=target_month,
    )
    return period_key, sched, digest_txt


def mark_periodic_digest_delivered(
    sys_dir: Path,
    period_key: str,
    sched: str,
    now_dt: dt.datetime | None = None,
    channel: str = "wecom",
) -> None:
    """仅在对应通道确实展示或收到企微接口 errcode==0 成功后，才落盘推进该通道的本周期游标。"""
    cursor_field = f"last_{channel}_period_key"
    ts = (now_dt or dt.datetime.now()).strftime("%Y-%m-%d %H:%M:%S")
    state_file = sys_dir / "digest_state.json"
    with _DIGEST_STATE_LOCK:
        state = _load_digest_state_unlocked(state_file)
        state[cursor_field] = period_key
        state["schedule"] = sched
        state[f"{channel}_broadcasted_at"] = ts
        if channel == "wecom":
            state.pop("last_wecom_error", None)
        _write_digest_state_unlocked(sys_dir, state_file, state)


def record_periodic_digest_error(
    sys_dir: Path,
    error_msg: str,
    now_dt: dt.datetime | None = None,
    channel: str = "wecom",
) -> None:
    """记录企微定期播报发送失败原因（不推进 last_wecom_period_key，确保下次检查继续自动重试！）。"""
    ts = (now_dt or dt.datetime.now()).strftime("%Y-%m-%d %H:%M:%S")
    state_file = sys_dir / "digest_state.json"
    with _DIGEST_STATE_LOCK:
        state = _load_digest_state_unlocked(state_file)
        state[f"last_{channel}_error"] = translate_error_to_plain_chinese(error_msg)[:240]
        state[f"last_{channel}_attempt_at"] = ts
        _write_digest_state_unlocked(sys_dir, state_file, state)


def check_and_consume_periodic_digest(
    db: Any,
    sys_dir: Path,
    now_dt: dt.datetime | None = None,
    channel: str = "web",
) -> str | None:
    """
    本地网页工作台专用的定期播报检查与展示消费入口（默认 channel='web'）：
    仅消费 last_web_period_key，绝不影响企业微信手机推送通道 (last_wecom_period_key)！
    """
    pending = peek_periodic_digest(db, sys_dir, now_dt=now_dt, channel=channel)
    if pending is None:
        return None
    period_key, sched, digest_txt = pending
    mark_periodic_digest_delivered(sys_dir, period_key, sched, now_dt=now_dt, channel=channel)
    return digest_txt
