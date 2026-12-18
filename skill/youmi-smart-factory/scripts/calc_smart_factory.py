# -*- coding: utf-8 -*-
"""
悠米一下·智能工厂申报技能｜定级判断、场景统计与关键绩效指标计算  v2.1
用法：python calc_smart_factory.py 数据/data.json 数据/计算结果.md [--scenes 场景台账.md --annex 输出/附件3_场景建设清单.md]
      （不带参数时运行内置示例；有场景台账时以台账为准统计场景和AI）
依据：《智能工厂梯度培育要素条件（2026年版）》《智能制造典型场景参考指引（2025年版）》（工信厅通装函〔2025〕155号）。
当年当地通知另有口径（如场景数量下限、AI比例）时，在 data.json 的 rules 里写明，脚本按 rules 计算。
说明：只用Python标准库；结果为预判，以主管部门评审为准。
"""
import json
import math


SEG5 = ["工厂建设", "研发设计", "生产作业", "生产管理", "运营管理"]
_N = ["工厂数字化规划设计", "数字基础设施建设", "数字孪生工厂构建", "产品数字化设计", "产品虚拟验证", "工艺数字化设计",
      "制造工程优化", "生产计划优化", "车间智能排产", "生产进度跟踪", "生产动态调度", "仓储智能管理", "物料精准配送",
      "危险作业自动化", "安全一体化管控", "能源智能管控", "碳资产全生命周期管理", "污染在线管控", "网络协同制造",
      "柔性产线快速换产", "工艺动态优化", "先进过程控制", "人机协同作业", "在线智能检测", "质量精准追溯",
      "质量分析与改进", "设备运行监控", "设备故障诊断与预测", "设备维修维护", "智能经营决策", "数智精益管理",
      "规模化定制", "产品精准营销", "远程运维服务", "产品增值服务", "客户主动服务", "供应商数字化管理",
      "采购计划优化协同", "供应链风险预警与调度", "供应链物流智能配送"]


def _seg(no):
    if no <= 3:
        return "工厂建设"
    if no <= 7:
        return "研发设计"
    if no <= 19:
        return "生产管理"
    if no <= 29:
        return "生产作业"
    return "运营管理"


SCEN = {i + 1: (_seg(i + 1), n) for i, n in enumerate(_N)}
SEG8 = [("工厂建设", 1, 3), ("产品研发", 4, 5), ("工艺设计", 6, 7), ("生产管理", 8, 19), ("生产作业", 20, 29),
        ("运营管理", 30, 33), ("产品服务", 34, 36), ("供应链管理", 37, 40)]
LEVELS = ["基础级", "先进级", "卓越级", "领航级"]
RANK = {"无": 0, "基础级": 1, "先进级": 2, "卓越级": 3}
REQ = {"基础级": {"cmmm": 2, "pre": 0, "segs": ["生产作业"], "ai": None, "kpi": 1},
       "先进级": {"cmmm": 2, "pre": 1, "segs": ["生产作业", "生产管理", "运营管理"], "ai": None, "kpi": 2},
       "卓越级": {"cmmm": 3, "pre": 2, "segs": SEG5, "ai": 30, "kpi": 3},
       "领航级": {"cmmm": 4, "pre": 3, "segs": SEG5, "ai": 60, "kpi": 4, "leader": True}}
PRE_TXT = ["无前置要求", "已自评为基础级", "已获评先进级", "已获评卓越级"]
KPI_TXT = ["", "高于省内平均", "省内领先", "国内领先", "全球领先"]
CN = ["零", "一", "二", "三", "四", "五"]
KPI_DEF = [("关键设备数控化率", "%", "value"), ("先进过程控制投用率", "%", "value"), ("应用人工智能技术场景比例", "%", "auto"),
           ("应用人工智能模型数量", "个", "value"), ("开发工业智能体数量", "个", "value"), ("日均词元调用量", "词元/日", "value"),
           ("研制周期缩短", "%", "down"), ("销售增长率", "%", "up"), ("生产效率提升", "%", "up"), ("资源综合利用率提升", "%", "up"),
           ("产品不良率下降", "%", "down"), ("设备综合利用率提升", "%", "up"), ("库存周转率提升", "%", "up"),
           ("供应商准时交付率提升", "%", "up"), ("订单准时交付率提升", "%", "up"), ("单位产值运营成本下降", "%", "down"),
           ("全员劳动生产率提升", "%", "up"), ("单位产值综合能耗降低", "%", "down"), ("单位产值二氧化碳排放量降低", "%", "down"),
           ("一般固废综合利用率", "%", "value"), ("水资源重复利用率", "%", "value"), ("推广的上下游企业数量", "家", "value")]


def num(x):
    if x is None or isinstance(x, bool):
        return None
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).strip().replace(",", "").replace("%", "")
    try:
        return float(s)
    except ValueError:
        return None


def yn(v):
    if isinstance(v, bool):
        return "是" if v else "否"
    s = "" if v is None else str(v).strip()
    if s in ("是", "满足", "有", "yes", "true", "True"):
        return "是"
    if s in ("否", "不满足", "没有", "无", "no", "false", "False"):
        return "否"
    return "部分" if s in ("部分", "部分满足") else "不清楚"


def fmt(v, nd=2):
    return "—" if v is None else ("%." + str(nd) + "f") % v


# ---------------- 场景台账（悠米工作区/场景台账.md）：场景、AI、证据的唯一来源
LEDGER_COLS = {"no": ("编号", "场景编号"), "name": ("场景名称", "场景"), "seg": ("环节",), "status": ("状态",),
               "date": ("上线时间", "上线日期"), "scope": ("覆盖范围", "范围"), "sys": ("主要系统或装备", "系统或装备", "系统装备"),
               "dom": ("是否国产", "国产"), "ai": ("应用AI", "是否应用AI", "AI"), "model": ("AI模型或智能体", "模型或智能体", "AI模型"),
               "effect": ("成效", "应用成效"), "ev": ("证据编号", "证据", "佐证编号"), "note": ("备注",)}
BUILT = ("已建", "已上线", "在用", "运行", "已运行")
DOING = ("在建", "试点", "试运行", "建设中", "部分上线")
SEG8_OF = {}
for _nm, _a, _b in [("工厂建设", 1, 3), ("产品研发", 4, 5), ("工艺设计", 6, 7), ("生产管理", 8, 19), ("生产作业", 20, 29),
                    ("运营管理", 30, 33), ("产品服务", 34, 36), ("供应链管理", 37, 40)]:
    for _n in range(_a, _b + 1):
        SEG8_OF[_n] = _nm


def _cells(line):
    t = line.strip()
    if t.startswith("|"):
        t = t[1:]
    if t.endswith("|"):
        t = t[:-1]
    return [c.strip() for c in t.split("|")]


def read_ledger(path):
    """读场景台账，返回 (场景列表, 特色场景列表, 提醒列表, 台账行)。"""
    import re
    lines = open(path, encoding="utf-8-sig").read().replace("\r\n", "\n").split("\n")
    head, rows = None, []
    for i, l in enumerate(lines):
        if head is None and "|" in l and i + 1 < len(lines) and re.match(r"^\s*\|?\s*:?-{2,}", lines[i + 1]):
            cand = _cells(l)
            cc = [re.sub(r"[（(].*?[)）]", "", c).strip() for c in cand]
            if any(c in LEDGER_COLS["no"] for c in cc) and any(c in LEDGER_COLS["status"] for c in cc):
                head = cand
                continue
        if head is not None and "|" in l and not re.match(r"^\s*\|?\s*:?-{2,}", l):
            rows.append(_cells(l))
        elif head is not None and rows and not l.strip():
            break
    if head is None:
        raise ValueError("场景台账里没找到表头含\"编号\"和\"状态\"的表格")
    idx = {}
    clean = [re.sub(r"[（(].*?[)）]", "", h).strip() for h in head]
    for k, names in LEDGER_COLS.items():
        for j, h in enumerate(clean):
            if h in names:
                idx[k] = j
                break
    scen, special, warns, recs = [], [], [], []
    for r in rows:
        g = lambda k: (r[idx[k]].strip() if k in idx and idx[k] < len(r) else "")
        no_s = g("no")
        if not no_s or no_s.startswith("（") or no_s in ("—", "-"):
            continue
        st_raw = g("status")
        status = "已建" if any(x in st_raw for x in BUILT) else ("在建" if any(x in st_raw for x in DOING) else "未建")
        ai_raw = g("ai")
        ai = ai_raw in ("是", "有", "√", "✓", "Y", "y", "yes", "Yes", "应用")
        model = g("model")
        rec = {"no": no_s, "name": g("name"), "seg": g("seg"), "status": status, "date": g("date"), "scope": g("scope"),
               "sys": g("sys"), "dom": g("dom"), "ai": ai, "model": model, "effect": g("effect"), "ev": g("ev"), "note": g("note")}
        m = re.match(r"^[Ss]?0*(\d{1,2})$", no_s)
        if not m:
            if no_s.startswith("特色"):
                special.append(rec)
                warns.append("%s（%s）为特色场景，是否计入场景数和AI比例以平台和通知为准，本次单列不计入" % (no_s, rec["name"]))
            else:
                warns.append("场景编号\"%s\"看不懂（应为1～40，或\"特色1\"等），已忽略" % no_s)
            continue
        n = int(m.group(1))
        if n not in SCEN:
            warns.append("场景编号%d不在1～40之内，已忽略" % n)
            continue
        rec["no"] = n
        off = SCEN[n][1]
        if rec["name"] and rec["name"] != off and rec["name"] not in off and off not in rec["name"]:
            warns.append("场景%d名称\"%s\"与《场景指引》\"%s\"不一致，平台请按指引名称填写" % (n, rec["name"], off))
        if rec["seg"] and rec["seg"] not in (SCEN[n][0], SEG8_OF[n]):
            warns.append("场景%d环节写的是\"%s\"，按指引应为\"%s\"（要素条件环节：%s）" % (n, rec["seg"], SEG8_OF[n], SCEN[n][0]))
        if status == "已建":
            if ai and not model:
                warns.append("场景%d标了应用AI但没写模型或智能体名称，暂不计入AI场景（K11-3）" % n)
                ai = False
            if not rec["ev"]:
                warns.append("场景%d已建但没有证据编号（在佐证清单登记S%02d）" % (n, n))
            if not rec["date"]:
                warns.append("场景%d已建但没写上线时间" % n)
            if not rec["effect"]:
                warns.append("场景%d已建但没写成效数据（基期→当前，年份）" % n)
        elif ai:
            warns.append("场景%d状态为%s，AI应用不计入比例" % (n, status))
            ai = False
        rec["ai"] = ai
        recs.append(rec)
        scen.append({"no": n, "status": status, "ai": ai})
    return scen, special, warns, recs


def write_annex(recs, special, path):
    """由场景台账生成 附件3 智能制造场景建设清单：只列已建场景；在建场景单列，写入后续实施计划，不计入。"""
    built = sorted([x for x in recs if x["status"] == "已建"], key=lambda x: x["no"])
    doing = sorted([x for x in recs if x["status"] == "在建"], key=lambda x: x["no"])
    ai_n = sum(1 for x in built if x["ai"])
    L = ["## 附件3 智能制造场景建设清单", "",
         "| 编号 | 环节 | 场景名称 | 上线时间 | 主要系统或装备 | 是否国产 | 应用AI（模型或智能体） | 成效 | 证据编号 |",
         "|---|---|---|---|---|---|---|---|---|"]
    for x in built:
        L.append("| %d | %s | %s | %s | %s | %s | %s | %s | %s |" % (
            x["no"], SEG8_OF[x["no"]], SCEN[x["no"]][1], x["date"] or "【待补充】", x["sys"] or "【待补充】", x["dom"] or "【待核实】",
            (x["model"] if x["ai"] else "否"), x["effect"] or "【待补充】", x["ev"] or "【待补充】"))
    L += ["", "已建场景%d个，其中应用人工智能技术的场景%d个，应用人工智能技术场景比例%s%%。" % (
        len(built), ai_n, ("%.2f" % (ai_n * 100.0 / len(built))) if built else "—")]
    if special:
        L += ["", "特色场景（《场景指引》之外，是否计入以平台和通知为准）：" + "；".join(
            "%s %s（%s）" % (x["no"], x["name"], x["model"] or x["sys"] or "") for x in special) + "。"]
    if doing:
        L += ["", "在建场景（不计入，写入后续实施计划）：" + "；".join(
            "%d %s%s" % (x["no"], SCEN[x["no"]][1], ("（%s）" % x["note"]) if x["note"] else "") for x in doing) + "。"]
    d = __import__("os").path.dirname(path)
    if d and not __import__("os").path.isdir(d):
        __import__("os").makedirs(d)
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(L) + "\n")


def compute(data):
    warnings = []
    rules = data.get("rules") or {}
    req = {k: dict(v) for k, v in REQ.items()}
    for lv, thr in (rules.get("ai_threshold") or {}).items():
        if lv in req and num(thr) is not None:
            req[lv]["ai"] = num(thr)
    min_sc = {lv: int(num(v)) for lv, v in (rules.get("min_scenarios") or {}).items() if num(v) is not None}
    st = {}
    for it in data.get("scenarios") or []:
        try:
            no = int(it.get("no"))
        except (TypeError, ValueError):
            continue
        if no not in SCEN:
            warnings.append("场景编号%s不在1~40之内，已忽略" % no)
            continue
        status = str(it.get("status") or "未建")
        ai = bool(it.get("ai"))
        if ai and status != "已建":
            warnings.append("场景%d（%s）状态为%s，AI应用不计入比例" % (no, SCEN[no][1], status))
            ai = False
        st[no] = {"status": status, "ai": ai}
    built = sorted(n for n, v in st.items() if v["status"] == "已建")
    doing = sorted(n for n, v in st.items() if v["status"] == "在建")
    ai_built = [n for n in built if st[n]["ai"]]
    seg = {s: {"built": 0, "doing": 0, "ai": 0} for s in SEG5}
    for n in built:
        seg[SCEN[n][0]]["built"] += 1
        if st[n]["ai"]:
            seg[SCEN[n][0]]["ai"] += 1
    for n in doing:
        seg[SCEN[n][0]]["doing"] += 1
    ai_share = len(ai_built) * 100.0 / len(built) if built else None
    kin = data.get("kpi") or {}
    kpis = []
    for name, unit, d in KPI_DEF:
        it = kin.get(name)
        if d == "auto":
            kpis.append({"name": name, "unit": unit, "type": "自动", "before": None, "after": None, "result": ai_share})
            continue
        if it is None:
            kpis.append({"name": name, "unit": unit, "type": d, "before": None, "after": None, "result": None})
            continue
        if d == "value":
            kpis.append({"name": name, "unit": unit, "type": "数值", "before": None, "after": num(it.get("value")), "result": num(it.get("value"))})
            continue
        b, a = num(it.get("before")), num(it.get("after"))
        r = None if (b in (None, 0) or a is None) else ((a - b) / b * 100 if d == "up" else (b - a) / b * 100)
        kpis.append({"name": name, "unit": unit, "type": "提升" if d == "up" else "下降", "before": b, "after": a, "result": r})
    basic = {k: yn((data.get("basic") or {}).get(k)) for k in ("规上", "近三年合规", "安全可控", "组织人才")}
    basic_res = "满足" if all(v == "是" for v in basic.values()) else ("不满足" if any(v == "否" for v in basic.values()) else "待确认")
    cmmm = int(num(data.get("cmmm_level")) or 0)
    cur_name = data.get("current_level") or "无"
    cur = RANK.get(cur_name, 0)
    kpi_lv = KPI_TXT.index(data.get("kpi_level")) if data.get("kpi_level") in KPI_TXT[1:] else 0
    leader = yn(data.get("industry_leader"))
    checks = {}
    for L in LEVELS:
        r = req[L]
        items = [("基本要求", basic_res, "、".join("%s:%s" % (k, v) for k, v in basic.items())),
                 ("成熟度", "待确认" if cmmm == 0 else ("满足" if cmmm >= r["cmmm"] else "不满足"),
                  "要求%s级及以上，当前%s" % (CN[r["cmmm"]], (CN[cmmm] + "级") if cmmm else "未评估")),
                 ("前置级别", "满足" if cur >= r["pre"] else "不满足", "要求%s，已获%s" % (PRE_TXT[r["pre"]], cur_name))]
        miss = [s for s in r["segs"] if seg[s]["built"] == 0]
        if miss and L == "卓越级":
            items.append(("环节覆盖", "待确认", "原则上应覆盖全部五个环节，缺" + "、".join(miss) + "，须在申报书说明理由，风险较高"))
        else:
            items.append(("环节覆盖", "满足" if not miss else "不满足", ("缺" + "、".join(miss)) if miss else "已覆盖" + "、".join(r["segs"])))
        if r["ai"] is None:
            items.append(("AI场景比例", "不要求", "—"))
        else:
            items.append(("AI场景比例", "待确认" if ai_share is None else ("满足" if ai_share >= r["ai"] else "不满足"),
                          "要求≥%g%%，当前%s%%" % (r["ai"], fmt(ai_share))))
        items.append(("指标水平", "待确认" if kpi_lv == 0 else ("满足" if kpi_lv >= r["kpi"] else "不满足"),
                      "要求%s，自述%s（需对比依据）" % (KPI_TXT[r["kpi"]], data.get("kpi_level") or "不清楚")))
        if L in min_sc:
            items.append(("场景数量", "满足" if len(built) >= min_sc[L] else "不满足", "当地通知要求不少于%d个，已建%d个" % (min_sc[L], len(built))))
        else:
            items.append(("场景数量", "不要求", "以当年当地通知为准"))
        items.append(("行业领军", ("满足" if leader == "是" else ("不满足" if leader == "否" else "待确认")) if r.get("leader") else "不要求", ""))
        verdict = "暂不满足" if any(x[1] == "不满足" for x in items) else ("待确认" if any(x[1] == "待确认" for x in items) else "满足条件")
        checks[L] = {"items": items, "verdict": verdict}
    ok = [L for L in LEVELS if checks[L]["verdict"] == "满足条件"]
    best = ok[-1] if ok else "暂无"
    target = data.get("target_level") or ""
    gaps = []
    if target in checks:
        for name, res, note in checks[target]["items"]:
            if res in ("不满足", "待确认"):
                gaps.append({"item": name, "status": res, "note": note})
        thr = req[target]["ai"]
        if thr and built:
            need = math.ceil(len(built) * thr / 100.0) - len(ai_built)
            if need > 0:
                gaps.append({"item": "AI场景差额", "status": "不满足",
                             "note": "已建%d个场景，按%g%%需要%d个应用AI，现有%d个，还差%d个（在已建场景上落地真实运行的AI应用）"
                                     % (len(built), thr, math.ceil(len(built) * thr / 100.0), len(ai_built), need)})
    seg8 = [(nm, sum(1 for n in built if a <= n <= b), sum(1 for n in built if a <= n <= b and n in ai_built)) for nm, a, b in SEG8]
    return {"seg8": seg8, "rules": rules, "seg": seg, "built": built, "doing": doing, "ai_built": ai_built, "ai_share": ai_share, "kpis": kpis,
            "checks": checks, "best_level": best, "target": target, "gaps": gaps, "warnings": warnings,
            "disclaimer": "本结果为预判，仅供参考，正式以主管部门评审为准；指标水平需有对比依据；门槛以当年当地通知为准。"}


def to_markdown(r):
    L = ["### 一、场景建设情况", "| 环节 | 已建 | 在建 | 其中应用AI |", "|---|---|---|---|"]
    for s in SEG5:
        d = r["seg"][s]
        L.append("| %s | %d | %d | %d |" % (s, d["built"], d["doing"], d["ai"]))
    L.append("| 合计 | %d | %d | %d |" % (len(r["built"]), len(r["doing"]), len(r["ai_built"])))
    L.append("")
    L.append("应用AI的场景比例：%s%%（%d/%d）。已建场景：%s。" % (
        fmt(r["ai_share"]), len(r["ai_built"]), len(r["built"]),
        "、".join("%d%s%s" % (n, SCEN[n][1], "(AI)" if n in r["ai_built"] else "") for n in r["built"]) or "无"))
    L.append("")
    L.append("按《场景指引》8个环节：" + "；".join("%s %d个（AI %d）" % x for x in r["seg8"]) + "。")
    if r.get("rules"):
        L.append("")
        L.append("已按当年当地通知口径计算：%s。" % json.dumps(r["rules"], ensure_ascii=False))
    L.append("")
    L.append("### 二、四个级别条件对照")
    L.append("| 检查项 | 基础级 | 先进级 | 卓越级 | 领航级 |")
    L.append("|---|---|---|---|---|")
    icon = {"满足": "✅", "不满足": "❌", "待确认": "⚠️", "不要求": "—"}
    for i, name in enumerate(["基本要求", "成熟度", "前置级别", "环节覆盖", "AI场景比例", "指标水平", "场景数量", "行业领军"]):
        L.append("| %s | %s |" % (name, " | ".join(icon[r["checks"][lv]["items"][i][1]] + r["checks"][lv]["items"][i][1] for lv in LEVELS)))
    L.append("| **结论** | %s |" % " | ".join("**%s**" % r["checks"][lv]["verdict"] for lv in LEVELS))
    L.append("")
    L.append("目前满足条件的最高级别：**%s**。" % r["best_level"])
    if r["target"]:
        L.append("")
        L.append("### 三、目标级别（%s）差距" % r["target"])
        if r["gaps"]:
            L.append("| 要求 | 状态 | 说明 |")
            L.append("|---|---|---|")
            for g in r["gaps"]:
                L.append("| %s | %s | %s |" % (g["item"], g["status"], g["note"]))
        else:
            L.append("硬门槛全部满足，下一步重点是场景写法、指标对比依据和材料完整度。")
    L.append("")
    L.append("### 四、关键绩效指标")
    L.append("| 指标 | 单位 | 类型 | 基期 | 当前 | 结果 |")
    L.append("|---|---|---|---|---|---|")
    for k in r["kpis"]:
        if k["result"] is None and k["type"] != "自动":
            continue
        cnt = k["unit"] in ("个", "家", "词元/日")
        res = ("%g" % k["result"]) if cnt else (fmt(k["result"]) + "%")
        L.append("| %s | %s | %s | %s | %s | %s |" % (k["name"], k["unit"], k["type"], ("%g" % k["before"]) if k["before"] is not None else "—",
                                                     (("%g" % k["after"]) if k["after"] is not None else "—"), res))
    if r["warnings"]:
        L.append("")
        L.append("### 五、需要核实")
        for w in r["warnings"]:
            L.append("- " + w)
    L.append("")
    L.append("说明：" + r["disclaimer"])
    return "\n".join(L)


def run(raw):
    """raw：data.json 的文字内容；返回 Markdown 结果（出错时返回可读的错误说明）。"""
    try:
        data = json.loads(raw) if isinstance(raw, str) else (raw or {})
        return to_markdown(compute(data))
    except Exception as ex:
        return "计算失败：%s。请检查data.json格式（见A3_数据格式说明）。" % ex


SAMPLE_JSON = """{
 "target_level": "卓越级", "current_level": "先进级", "cmmm_level": 3, "kpi_level": "国内领先", "industry_leader": "否",
 "basic": {"规上": "是", "近三年合规": "是", "安全可控": "是", "组织人才": "是"},
 "scenarios": [
  {"no": 2, "status": "已建"}, {"no": 3, "status": "在建"}, {"no": 4, "status": "已建"}, {"no": 6, "status": "已建"},
  {"no": 8, "status": "已建"}, {"no": 9, "status": "已建", "ai": true}, {"no": 10, "status": "已建"}, {"no": 12, "status": "已建"},
  {"no": 13, "status": "已建"}, {"no": 15, "status": "已建", "ai": true}, {"no": 16, "status": "已建"},
  {"no": 24, "status": "已建", "ai": true}, {"no": 25, "status": "已建"}, {"no": 26, "status": "已建"}, {"no": 27, "status": "已建"},
  {"no": 28, "status": "已建", "ai": true}, {"no": 29, "status": "已建"},
  {"no": 30, "status": "已建", "ai": true}, {"no": 33, "status": "已建"}, {"no": 37, "status": "已建"}],
 "kpi": {"关键设备数控化率": {"value": 82}, "应用人工智能模型数量": {"value": 7}, "开发工业智能体数量": {"value": 1},
  "日均词元调用量": {"value": 120000}, "研制周期缩短": {"before": 180, "after": 135}, "生产效率提升": {"before": 100, "after": 128},
  "产品不良率下降": {"before": 1.8, "after": 1.1}, "设备综合利用率提升": {"before": 62, "after": 78},
  "库存周转率提升": {"before": 6.2, "after": 8.1}, "订单准时交付率提升": {"before": 88, "after": 97},
  "单位产值综合能耗降低": {"before": 0.062, "after": 0.051}},
 "_说明": "虚构演示数据"
}"""

if __name__ == "__main__":  # 用法：python calc_smart_factory.py [数据.json] [输出.md] [--scenes 场景台账.md] [--annex 附件3.md]
    import argparse
    import sys
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description="智能工厂定级与指标计算")
    ap.add_argument("data", nargs="?")
    ap.add_argument("out", nargs="?")
    ap.add_argument("--scenes", help="场景台账.md：以台账为准统计场景和AI（会覆盖data.json里的scenarios）")
    ap.add_argument("--annex", help="同时生成 附件3 智能制造场景建设清单（Markdown）")
    a = ap.parse_args()
    raw = open(a.data, encoding="utf-8-sig").read() if a.data else SAMPLE_JSON
    try:
        data = json.loads(raw)
    except Exception as ex:
        print("data.json格式有误：%s（见A3_数据格式说明）" % ex)
        sys.exit(2)
    extra = []
    if a.scenes:
        try:
            scen, special, warns, recs = read_ledger(a.scenes)
        except Exception as ex:
            print("场景台账读取失败：%s" % ex)
            sys.exit(2)
        data["scenarios"] = scen
        extra = warns
        if a.annex:
            write_annex(recs, special, a.annex)
            print("附件3已生成：" + a.annex)
    res = compute(data)
    res["warnings"] = extra + res["warnings"]
    md = to_markdown(res)
    if a.out:
        with open(a.out, "w", encoding="utf-8") as f:
            f.write(md)
        print("计算完成，结果已写入：" + a.out)
        if res["warnings"]:
            print("需要核实%d处，见结果文件\"需要核实\"部分。" % len(res["warnings"]))
    else:
        print(md)
