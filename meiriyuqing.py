import json
import re
import pandas as pd

INPUT_XLSX = "261123五大海外数据明细.xlsx"
OUTPUT_JSON = "data.json"

REGION_ORDER = ["中东非", "东南亚", "中南美", "欧亚", "欧洲", "其他"]
BRAND_ORDER = ["长安", "比亚迪", "奇瑞", "吉利", "长城", "上汽"]


def classify_post_tag(title: str, tone: str) -> str:
    t = str(title or "").lower()
    if tone == "负面" or re.search(
        r"车祸|身亡|撞击|起诉|侵权|诉讼|召回|故障|诈骗|倒闭|自行移动|干扰", t
    ):
        return "noise"
    if re.search(
        r"促销|优惠|黑五|折扣|拍卖|二手|租车|分期|展厅|第纳尔|兰特|奈拉|比尔", t
    ):
        return "promo"
    if re.search(r"试驾|评测|车主|网红|博主|体验|分享|口碑", t):
        return "kol"
    return "pr"


def main():
    df = pd.read_excel(INPUT_XLSX)

    att_map = {r: {b: 0.0 for b in BRAND_ORDER} for r in REGION_ORDER}
    vol_map = {r: {b: 0 for b in BRAND_ORDER} for r in REGION_ORDER}
    pos_cnt = {r: {b: 0 for b in BRAND_ORDER} for r in REGION_ORDER}
    detail_tmp = {
        r: {b: {"ctyObj": {}, "pltObj": {}, "mdlObj": {}, "posts": []} for b in BRAND_ORDER}
        for r in REGION_ORDER
    }

    for _, row in df.iterrows():
        r = str(row.get("区域") or "其他").strip()
        b = str(row.get("车企") or "").strip()
        if not b:
            continue

        cty = str(row.get("国家") or "未知").strip()
        plt = str(row.get("来源") or "其他").strip()
        mdl = str(row.get("车型") or "品牌通用").strip()
        tone = str(row.get("调性") or "中性").strip()
        att = float(pd.to_numeric(row.get("传播关注度"), errors="coerce") or 0.0)

        raw_title = row.get("标题（中文）")
        if pd.isna(raw_title) or str(raw_title).strip() == "":
            raw_title = row.get("标题（原文）") or ""
        title = re.sub(r"\s+", " ", str(raw_title)).strip()
        url = str(row.get("链接") or "").strip()

        if r not in att_map:
            att_map[r], vol_map[r], pos_cnt[r], detail_tmp[r] = {}, {}, {}, {}
        if b not in att_map[r]:
            att_map[r][b] = 0.0
            vol_map[r][b] = 0
            pos_cnt[r][b] = 0
            detail_tmp[r][b] = {"ctyObj": {}, "pltObj": {}, "mdlObj": {}, "posts": []}

        att_map[r][b] += att
        vol_map[r][b] += 1
        if tone == "正面":
            pos_cnt[r][b] += 1

        d = detail_tmp[r][b]
        d["ctyObj"][cty] = d["ctyObj"].get(cty, 0.0) + att
        d["pltObj"][plt] = d["pltObj"].get(plt, 0.0) + att
        d["mdlObj"][mdl] = d["mdlObj"].get(mdl, 0.0) + att
        d["posts"].append(
            {
                "att": round(att, 2),
                "brand": b,
                "country": cty,
                "platform": plt,
                "model": mdl,
                "tone": tone,
                "tag": classify_post_tag(title, tone),
                "title": title[:160],
                "url": url,
            }
        )

    pos_pct_map = {}
    details_out = {}
    for r in att_map:
        pos_pct_map[r] = {}
        details_out[r] = {}
        for b in att_map[r]:
            att_map[r][b] = round(att_map[r][b], 2)
            v = vol_map[r][b]
            pos_pct_map[r][b] = round(pos_cnt[r][b] / v * 100, 2) if v > 0 else 0.0

            d = detail_tmp[r][b]
            details_out[r][b] = {
                "cty": [
                    {"name": k, "att": round(val, 2)}
                    for k, val in sorted(d["ctyObj"].items(), key=lambda x: x[1], reverse=True)[:6]
                ],
                "plt": [
                    {"name": k, "att": round(val, 2)}
                    for k, val in sorted(d["pltObj"].items(), key=lambda x: x[1], reverse=True)[:5]
                ],
                "mdl": [
                    {"name": k, "att": round(val, 2)}
                    for k, val in sorted(d["mdlObj"].items(), key=lambda x: x[1], reverse=True)[:6]
                ],
                "posts": sorted(d["posts"], key=lambda x: x["att"], reverse=True)[:15],
            }

    output = {
        "dateLabel": f"{INPUT_XLSX.rsplit('.', 1)[0]}（共 {len(df):,} 条）",
        "regions": REGION_ORDER,
        "brands": BRAND_ORDER,
        "matrix": {"att": att_map, "vol": vol_map, "pos": pos_pct_map},
        "details": details_out,
    }

    with open(OUTPUT_JSON, "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)
    print(f"已生成 {OUTPUT_JSON}，共处理 {len(df)} 条记录。")


if __name__ == "__main__":
    main()