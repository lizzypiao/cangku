"""
编号式成本/报价计算器 (V2.0 多行业增强版)
1. 支持加(+)、减(-)、乘(*或×)、除(/或÷)、多层括号 () 以及百分号 %（如 8% 或 [3]% 自动折算为除以100）！
2. 支持三种交互方式告诉系统怎么算：
   - 方式A（问答向导模板）：内置 4 类厂家现成算法模板（累加型 / 单价×用量×损耗型 / 多原料配比混合型 / 进价+运费+税点反推毛利报价型），老板不用写算式，填空即自动编号！
   - 方式B（直接写中文人话算式）：支持写“面料价*米数*(1+损耗%) + 工费 | 面料价=25 米数=1.6 损耗=8 工费=12”，甚至一行连写“面料价25 * 米数1.6 + 工费12”，系统自动拆出参数并编为 [1][2][3]！
   - 方式C（传统编号算式）：[1]*[2] + [3] + [4]，每次改价只发“1=28”秒算新成本与毛利。
3. 严格防错：填错格式明确指出具体编号错误，批量改参有错整条拦截不生效，绝不静默变成 0！
"""
from __future__ import annotations

import ast
import operator
import re
from typing import Any


_ALLOWED_OPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
    ast.USub: operator.neg,
    ast.UAdd: operator.pos,
}

EMPTY_PARAM_TOKENS = {"", "无", "没有", "否", "跳过", "-", "none", "null", "n/a"}

# 向导内置的 4 类跨行业常见算法模板
FORMULA_WIZARD_TEMPLATES: dict[str, dict[str, Any]] = {
    "1": {
        "title": "各项成本直接相加（如：原料 + 加工 + 包装 + 运费）",
        "prompt": (
            "已选【1. 各项成本直接相加】！\n"
            "请用空格隔开输入每一项的【名称=默认金额】（2～6 项均可），例如：\n"
            "👉 主料费=22 加工费=8 包装盒=3.5 运费=2"
        ),
    },
    "2": {
        "title": "单价 × 用量 + 其他费用（制造厂最常用，支持损耗%）",
        "expr": "[1]*[2]*(1+[3]/100) + [4] + [5]",
        "slots": [
            (1, "主料单价", ""),
            (2, "单件用量", ""),
            (3, "损耗比例", "%"),
            (4, "包装辅料", "元"),
            (5, "人工水电", "元"),
        ],
        "prompt": (
            "已选【2. 单价 × 用量 × (1+损耗%) + 包装 + 人工】！\n"
            "请按顺序输入 5 个默认数字（中间用空格隔开；没有损耗或某项为 0 就填 0）：\n"
            "格式：【主料单价】 【单件用量】 【损耗%】 【包装辅料】 【人工水电】\n"
            "👉 例如：18 1.2 5 3.5 8   （代表单价18×用量1.2×加5%损耗 + 包装3.5 + 人工8）"
        ),
    },
    "3": {
        "title": "多原料配比混合 ÷ 产出量 + 包装（化工/染助剂/食品配方常用）",
        "expr": "([1]*[2] + [3]*[4]) / [5] + [6]",
        "slots": [
            (1, "A料单价", ""),
            (2, "A料投入量", ""),
            (3, "B料单价", ""),
            (4, "B料投入量", ""),
            (5, "成品产出量", ""),
            (6, "单件包装加工", "元"),
        ],
        "prompt": (
            "已选【3. 多原料配比混合 ÷ 成品产出量 + 包装加工】！\n"
            "请按顺序输入 6 个默认数字（空格隔开；若只有一种主料，B料两项填 0 0）：\n"
            "格式：【A料单价】 【A料投入量】 【B料单价】 【B料投入量】 【成品产出总量】 【单件包装加工】\n"
            "👉 例如：30 60 12 40 100 2.5"
        ),
    },
    "4": {
        "title": "按进价/成本 + 运费 + 税点% + 目标毛利率% 反推销售报价",
        "expr": "([1] + [2]) * (1 + [3]/100) / (1 - [4]/100)",
        "slots": [
            (1, "进货或生产成本", "元"),
            (2, "单件运费杂费", "元"),
            (3, "开票税点", "%"),
            (4, "目标毛利率", "%"),
        ],
        "prompt": (
            "已选【4. 成本 + 运费 + 税点% → 按目标毛利率%反推报价】！\n"
            "请按顺序输入 4 个默认数字（空格隔开；不开票税点填 0）：\n"
            "格式：【成本】 【运费】 【税点%】 【目标毛利率%】\n"
            "👉 例如：40 3 6 25   （代表成本40+运费3，加6%税点，保25%毛利率算出建议报价）"
        ),
    },
    "5": {
        "title": "我自己写一句中文算式（系统自动帮我编 [1][2][3] 号）",
        "prompt": (
            "已选【5. 自由写中文算式】！\n"
            "请直接把中文项目名和默认数字连起来写算式（可用 + - * / 括号 和 %），系统会自动拆出参数编号！\n"
            "👉 例如：面料价25 * 米数1.6 * (1+8%) + 辅料3.5 + 工费12"
        ),
    },
}


def normalize_formula_expr(expr: str) -> str:
    s = (expr or "").strip()
    replacements = {
        "×": "*",
        "✕": "*",
        "÷": "/",
        "（": "(",
        "）": ")",
        "【": "[",
        "】": "]",
        "，": ",",
        "＋": "+",
        "－": "-",
        "％": "%",
    }
    for k, v in replacements.items():
        s = s.replace(k, v)
    if "=" in s and not re.search(r"[\u4e00-\u9fffA-Za-z_]+\s*=\s*\d", s):
        s = s.split("=", 1)[1].strip()
    return s


def _expand_percent_in_expr(expr: str) -> str:
    """将算式中的 [3]% 或 8.5% 安全展开为 ([3]/100) 与 (8.5/100)。"""
    out = re.sub(r"\[(\d+)\]\s*%", r"([\1]/100)", expr)
    out = re.sub(r"(\d+(?:\.\d+)?)\s*%", r"(\1/100)", out)
    return out


def parse_param_cell(cell_text: Any, idx: int) -> dict[str, Any] | None:
    """
    解析单个参数定义，例如 '主料单价=25'、'损耗=5%' 或 '主料用量=2.5公斤'。
    - 空白或填 '没有/无' -> 返回 None（跳过此编号）
    - 填了但无数字或格式错误（如 '主料价=填错'） -> 抛 ValueError 明确指出编号，绝不静默变 0！
    """
    if cell_text is None:
        return None
    raw = str(cell_text).strip()
    if raw.lower() in EMPTY_PARAM_TOKENS:
        return None

    cleaned = raw.replace("：", "=").replace(":", "=").replace("％", "%")
    cleaned = re.sub(r"^\[\d+\]\s*", "", cleaned)
    if "=" not in cleaned:
        raise ValueError(f"第 [{idx}] 号参数“{raw}”缺少等号和默认值，请写成“参数名=数字”（若不用此参数请填“没有”）")

    name, val_part = cleaned.split("=", 1)
    name = name.strip() or f"参数{idx}"
    val_part = val_part.strip()
    if not val_part:
        raise ValueError(f"第 [{idx}] 号参数“{name}”等号后面没有填数字（若不用此参数请填“没有”）")

    m = re.match(r"^([+-]?\d+(?:\.\d+)?)\s*([^\d\s\+\-\*\/\=]*)$", val_part)
    if not m:
        raise ValueError(f"第 [{idx}] 号参数“{name}”的数值“{val_part}”不是有效数字，请改为纯数字")

    val = float(m.group(1))
    unit = m.group(2).strip()
    return {"idx": idx, "name": name, "value": val, "unit": unit}


def validate_unique_param_names(params: list[dict[str, Any]]) -> None:
    """严禁同一条成本/价格公式中出现重名参数（防 '人工10 + 人工20' 静默合并导致少算成本）。"""
    seen: set[str] = set()
    for p in params:
        pname = str(p.get("name") or "").strip()
        if not pname:
            continue
        if pname in seen:
            raise ValueError(
                f"算式中参数名称“{pname}”重复出现，为防漏算成本已拦截！"
                f"如果是两笔不同费用，请区分名称（例如：前道{pname}、后道{pname}）。"
            )
        seen.add(pname)


def compile_human_formula(
    expr_raw: str,
    existing_params: list[dict[str, Any]] | None = None,
) -> tuple[str, list[dict[str, Any]]]:
    """
    把老板写的“中文人话算式”自动编译为标准的 ([1][2][3] 编号算式, 参数列表)：
    1. 若 expr_raw 已是纯 [1]*[2]+[3] 形式：保留原算式（支持 %），直接使用 existing_params；
    2. 若 existing_params 已提供（例如来自 Excel 右侧列或 '|' 右侧），且 expr_raw 里写的是中文参数名
       （如 '主料单价 * 每公斤耗料 + 包装纸箱'），自动按参数名替换为 [1] * [2] + [3]！
    3. 若 existing_params 为空，且 expr_raw 采用内联写法（如 '面料价25 * 米数1.6 * (1+8%) + 工费12' 或 '面料价=25 * 米数=1.6'），
       自动提取全部中文参数名与默认数值，依次编号 [1][2][3]（重名内联参数严格报错拦截，绝不静默覆盖）！
    """
    norm = normalize_formula_expr(expr_raw)
    if not norm:
        raise ValueError("计算公式不能为空")

    params = [dict(p) for p in (existing_params or [])]

    # 情况 A：已有参数列表时，先校验无重名参数，再将算式中出现的参数中文名替换为对应 [idx]（按名称长度降序防止短词误截长词）
    if params:
        validate_unique_param_names(params)
        for p in sorted(params, key=lambda x: len(str(x.get("name") or "")), reverse=True):
            pname = str(p.get("name") or "").strip()
            if pname and pname in norm:
                norm = norm.replace(pname, f"[{int(p['idx'])}]")
        return norm, params

    # 情况 B：无外部参数列表，尝试解析内联中文算式，例如 "面料价25 * 米数1.6 + 辅料3.5 + 工费12"
    if not re.search(r"\[\d+\]", norm) and re.search(r"[\u4e00-\u9fffA-Za-z]", norm):
        auto_params: list[dict[str, Any]] = []
        name_to_idx: dict[str, int] = {}
        inline_pattern = re.compile(
            r"(?:([\u4e00-\u9fffA-Za-z][\u4e00-\u9fffA-Za-z0-9_]*)\s*(?:=|:|：)\s*([+-]?\d+(?:\.\d+)?)"
            r"|([\u4e00-\u9fffA-Za-z_]+)\s*(\d+(?:\.\d+)?))\s*(%)?"
        )

        def _inline_sub(m: re.Match[str]) -> str:
            if m.group(1) is not None:
                pname = m.group(1).strip()
                pval = float(m.group(2))
            else:
                pname = m.group(3).strip()
                pval = float(m.group(4))
            has_pct = bool(m.group(5))
            if pname in name_to_idx:
                raise ValueError(
                    f"算式中参数名称“{pname}”重复带数字出现（例如写了两次“{pname}”），为防算错成本已拦截！"
                    f"如果是两项不同费用，请区分命名（例如：{pname}一 + {pname}二）；"
                    f"如果是同一参数参与多次运算，请写成“算式 | {pname}=默认数字”。"
                )
            idx = len(auto_params) + 1
            name_to_idx[pname] = idx
            auto_params.append(
                {
                    "idx": idx,
                    "name": pname,
                    "value": pval,
                    "unit": "%" if has_pct else "",
                }
            )
            return f"([{idx}]/100)" if has_pct else f"[{idx}]"

        compiled_expr = inline_pattern.sub(_inline_sub, norm)
        if auto_params:
            return compiled_expr, auto_params

    return norm, params


def _eval_ast(node: ast.AST) -> float:
    if isinstance(node, ast.Expression):
        return _eval_ast(node.body)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
        return float(node.value)
    if isinstance(node, ast.BinOp) and type(node.op) in _ALLOWED_OPS:
        left = _eval_ast(node.left)
        right = _eval_ast(node.right)
        if isinstance(node.op, ast.Div) and right == 0:
            raise ZeroDivisionError("算式中出现了除以 0（例如产出量填了 0 或毛利率填了 100%），请检查分母参数")
        return float(_ALLOWED_OPS[type(node.op)](left, right))
    if isinstance(node, ast.UnaryOp) and type(node.op) in _ALLOWED_OPS:
        return float(_ALLOWED_OPS[type(node.op)](_eval_ast(node.operand)))
    raise ValueError("算式中包含不支持的符号，请只使用 + - * / 括号、% 和 [1] [2] 编号（或中文参数名）")


def evaluate_cost_formula(expr: str, params: list[dict[str, Any]]) -> float:
    compiled_expr, compiled_params = compile_human_formula(expr, params)
    norm = _expand_percent_in_expr(normalize_formula_expr(compiled_expr))
    if not norm:
        raise ValueError("计算公式为空")
    param_map = {int(p["idx"]): float(p["value"]) for p in compiled_params}

    def _repl(match: re.Match[str]) -> str:
        idx = int(match.group(1))
        if idx not in param_map:
            raise ValueError(f"公式里用到了 [{idx}]，但没有设置第 [{idx}] 号参数")
        return f"({param_map[idx]})"

    substituted = re.sub(r"\[(\d+)\]", _repl, norm)
    if re.search(r"[^\d\.\+\-\*\/\(\)\s]", substituted):
        raise ValueError(
            f"公式“{expr}”里含有无法识别的文字（若写中文参数名，请确保与右侧参数名一致，或写成“面料价25*米数1.5”）"
        )
    try:
        tree = ast.parse(substituted, mode="eval")
    except SyntaxError as exc:
        raise ValueError(f"公式括号或加减乘除号格式不对（{expr}），请检查是否漏了运算符或括号未配对") from exc
    return round(_eval_ast(tree), 4)


def parse_number_updates(text: str) -> dict[int, float]:
    """
    严格解析编号改参输入（全对才生效，有错整条拦截并指出具体错误项）：
    支持：'1=28 2=3.5' / '改 1=28, 3=15' / '1 28'（单参数空格简写）
    如果输入 '1=28 2=填错'，将抛出 ValueError 指出 '2=填错' 格式错误，整条不生效！
    """
    s = (text or "").strip()
    if not s:
        raise ValueError("未输入任何参数编号和数字")
    s = re.sub(r"^(改|修改|参数)\s+", "", s).strip()
    s = s.replace("，", " ").replace(",", " ").replace("：", "=").replace(":", "=").replace("％", "%")
    s = re.sub(r"\s*=\s*", "=", s)

    tokens = [t for t in s.split() if t]
    if not tokens:
        raise ValueError("未识别到参数修改内容")

    if len(tokens) == 2 and "=" not in tokens[0] and "=" not in tokens[1]:
        m_idx = re.match(r"^\[?(\d+)\]?$", tokens[0])
        right_clean = tokens[1][:-1] if tokens[1].endswith("%") else tokens[1]
        m_val = re.match(r"^[+-]?\d+(?:\.\d+)?$", right_clean)
        if m_idx and m_val:
            return {int(m_idx.group(1)): float(right_clean)}

    updates: dict[int, float] = {}
    for pos, tok in enumerate(tokens, start=1):
        if "=" not in tok:
            raise ValueError(f"第 {pos} 项“{tok}”缺少等号，请写成【编号=数字】（如 1=28），整条修改未生效")
        left, right = tok.split("=", 1)
        m_idx = re.match(r"^\[?(\d+)\]?$", left)
        if not m_idx:
            raise ValueError(f"第 {pos} 项“{tok}”左边的“{left}”不是有效编号，请用纯数字编号（如 1=28），整条修改未生效")
        right_clean = right[:-1] if right.endswith("%") else right
        if not re.match(r"^[+-]?\d+(?:\.\d+)?$", right_clean):
            raise ValueError(f"第 {pos} 项（[{m_idx.group(1)}]号参数）的新数值“{right}”不是有效纯数字，整条修改未生效")
        updates[int(m_idx.group(1))] = float(right_clean)

    return updates


def describe_readable_formula(expr: str, params: list[dict[str, Any]]) -> str:
    """把 [1]*[2]+[3] 还原附带中文名的易读说明，方便老板一眼看懂公式含义。"""
    norm = normalize_formula_expr(expr)
    name_map = {int(p["idx"]): str(p.get("name") or f"参数{p['idx']}") for p in params}

    def _sub(m: re.Match[str]) -> str:
        idx = int(m.group(1))
        return f"[{idx}]{name_map[idx]}" if idx in name_map else m.group(0)

    return re.sub(r"\[(\d+)\]", _sub, norm)


def format_cost_card(
    product_name: str,
    expr: str,
    params: list[dict[str, Any]],
    result: float,
    selling_price: float | None = None,
    product_code: str = "",
) -> str:
    code_tag = f"[{product_code}] " if product_code else ""
    readable = describe_readable_formula(expr, params)
    lines = [
        f"🧮 【{code_tag}{product_name} · 价格/成本核算】",
        f"算法：{readable}",
        "----------------",
    ]
    for p in sorted(params, key=lambda x: int(x["idx"])):
        unit_str = f" {p['unit']}" if p.get("unit") else ""
        val = p["value"]
        val_disp = int(val) if float(val).is_integer() else round(float(val), 4)
        lines.append(f"[{p['idx']}] {p['name']}：{val_disp}{unit_str}")
    lines.append("----------------")
    lines.append(f"👉 算出结果：{result:.2f} 元")
    if selling_price is not None and selling_price > 0:
        profit = selling_price - result
        margin = (profit / selling_price) * 100
        lines.append(f"💰 对比当前售价 {selling_price:.2f} 元 → 差额/毛利 {profit:.2f} 元（{margin:.1f}%）")
    lines.append("")
    lines.append("✏️ 哪项变了直接发【编号=新数字】，如：1=28 或 1=28 2=3")
    lines.append("💾 发【保存】把当前数字存为新默认值（支持撤销） | 发【结束】退出")
    return "\n".join(lines)
