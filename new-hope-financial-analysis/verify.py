"""从两份 Excel 基准文件的原始输入复算，逐项对照保存的公式结果。"""

from decimal import Decimal as D
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

MODELS = Path(__file__).resolve().parent / "models"
YI = D("1e8")


def read_book(filename):
    """读取本项目固定版式的 Excel 数值、公式缓存及投票文本，不执行公式。"""
    sheets = {}
    with ZipFile(MODELS / filename) as archive:
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        for index, sheet in enumerate(workbook.findall(".//{*}sheet"), start=1):
            root = ET.fromstring(archive.read(f"xl/worksheets/sheet{index}.xml"))
            cells = sheets[sheet.get("name")] = {}
            for cell in root.findall(".//{*}c"):
                key, kind = cell.get("r"), cell.get("t", "n")
                value = cell.findtext("{*}v")
                if kind == "e" or (cell.find("{*}f") is not None and not value):
                    raise ValueError(f"{sheet.get('name')}!{key} 公式错误或缺少缓存，请重算并保存")
                if value and kind in ("n", "str"):
                    cells[key] = D(value) if kind == "n" else value
    return sheets


def check(cells, key, expected):
    actual = cells[key]
    if isinstance(expected, str):
        matches = actual == expected
    else:
        matches = abs(actual - expected) <= D("1e-9")
    if not matches:
        raise ValueError(f"{key} 工作簿为 {actual}，复算应为 {expected}")


def bridge():
    book = read_book("gross-profit-bridge.xlsx")
    raw, model = book["三年原值"], book["专题模型"]
    for col in "CDE":
        revenue, cost = raw[col + "6"], raw[col + "7"]
        check(raw, col + "15", (revenue - cost) / YI)
        check(raw, col + "16", (revenue - cost) / revenue)
        check(raw, col + "11", raw[col + "12"] + raw[col + "13"])

    # 用年度业务分项复建合并收入及成本。
    for src, dest in zip("BCDE", ("D6", "D7", "E6", "E7")):
        check(raw, dest, sum(model[f"{src}{i}"] for i in range(18, 21)))
    for i in range(18, 21):
        change = (model[f"D{i}"] - model[f"B{i}"]) - (model[f"E{i}"] - model[f"C{i}"])
        check(model, f"F{i}", change / YI)

    annual = (raw["D6"], raw["D7"], raw["E6"], raw["E7"])
    interim = tuple(model[k] for k in ("B8", "C8", "B9", "C9"))
    for row, label, values in [(12, "全年", annual), (13, "前三季", interim)]:
        r0, c0, r1, c1 = values
        change = (r1 - r0) - (c1 - c0)
        scale = (r1 - r0) * (r0 - c0) / r0
        for col, value in zip("BCDE", (scale, change - scale, change, 0)):
            check(model, f"{col}{row}", value / YI)
        print(f"{label}毛利变动 {change / YI:+.2f} 亿元，规模 {scale / YI:+.2f}，毛利率 {(change-scale) / YI:+.2f}")

    check(model, "C27", (raw["E6"] - raw["D6"]) - (raw["E7"] - raw["D7"]))
    r0, c0, r1, c1 = interim
    check(model, "D15", (r1 - c1 + r1 * model["B15"]) / YI)
    check(model, "E15", (r0 - c0) / r1)
    print(f"恢复同期毛利所需毛利率 {(r0-c0)/r1:.2%}")


def peers(book):
    monthly, base, topic = book["月度量价"], book["同业和全国"], book["专题"]
    for i, name in enumerate(("新希望", "牧原股份", "温氏股份"), 6):
        if i == 6:
            q0, q1, p0, p1 = (monthly[k] for k in ("C15", "C16", "E15", "E16"))
        else:
            q0, q1 = topic[f"C{i}"], base[f"C{i}"]
            p0, p1 = topic[f"F{i}"], base[f"E{i}"]
        volume, price = (q1 - q0) / q0, (p1 - p0) / p0
        check(topic, f"E{i}", volume)
        check(topic, f"H{i}", price)
        print(f"{name}  销量 {volume:+.2%}，均价 {price:+.2%}")


def stress(s):
    capital, limit, cash_min, cap, broad, holding = (s[c + "13"] for c in "BCDEFG")
    # 基金季报第 12 页公允价值除以第 3 页资产净值，按披露精度取值。
    ratio = D("422920526.36") / D("6510102704.54")
    check(s, "G13", ratio.quantize(D("0.0001")))
    shocks = [[s[f"{c}{i}"] for c in "CDEF"] for i in (16, 17, 18)]
    shocks.append([shocks[1][0], shocks[1][1], s["E19"], shocks[1][3]])
    for i, name in enumerate(("甲", "乙", "丙", "参考"), 16):
        stock, fund = s[f"H{i}"], s[f"I{i}"]
        cash = s[f"K{i}"] if i != 19 else 1 - stock - fund - broad
        weights = (stock, fund, broad, cash)
        check(s, f"J{i}", broad)
        check(s, f"K{i}", cash)
        exposure = stock + fund * holding
        # 按组合收益率乘本金。穿透持股只参与集中度检查。
        pnl = [capital * sum(w * r for w, r in zip(weights, shock)) for shock in shocks]
        first, second, extra = (max(0, -pnl[k]) for k in (0, 1, 3))
        eligible = min(weights) >= 0 and sum(weights) == 1 and cash >= cash_min and exposure <= cap

        def vote(loss):
            return "通过" if eligible and max(first, loss) <= limit else "否决"

        results = (exposure, first, limit-first, second, limit-second, pnl[2], vote(second), extra, vote(extra))
        for col, value in zip("CDEFGHIJK", results):
            check(s, f"{col}{i-10}", value)
        print(f"{name}  行业冲击损失 {second:.1f} 万元（{vote(second)}），加压后 {extra:.1f} 万元（{vote(extra)}）")


if __name__ == "__main__":
    bridge()
    industry = read_book("peer-and-risk.xlsx")
    peers(industry)
    stress(industry["表决"])
    print("全部复算项与工作簿一致。")
