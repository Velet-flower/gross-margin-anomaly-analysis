#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""毛利率异常下滑复核脚本。

复现 README / docs/分析报告.md 中的全部关键数字。
依赖：pandas, openpyxl

用法：
    python analysis/margin_analysis.py --data-dir /path/to/xlsx
"""

import argparse
import os
import sys

import pandas as pd

SALES_FILE = "商品销售明细表.xlsx"
STORE_FILE = "门店信息维度表.xlsx"
PRODUCT_FILE = "商品信息维度表.xlsx"

pd.set_option("display.width", 200)
pd.set_option("display.unicode.east_asian_width", True)


def load(data_dir):
    def read(name):
        path = os.path.join(data_dir, name)
        if not os.path.exists(path):
            sys.exit("找不到数据文件：%s（可用 --data-dir 指定目录）" % path)
        return pd.read_excel(path)

    sales = read(SALES_FILE)
    sales.columns = ["日期", "单据编码", "门店编码", "商品编码", "成本额", "数量", "销售额"]
    sales["日期"] = pd.to_datetime(sales["日期"])
    sales["年月"] = sales["日期"].dt.to_period("M").astype(str)

    store = read(STORE_FILE)
    product = read(PRODUCT_FILE)
    return sales, store, product


def ratio(df, keys):
    g = df.groupby(keys).agg(销售额=("销售额", "sum"), 成本额=("成本额", "sum"), 数量=("数量", "sum"))
    g["毛利"] = g["销售额"] - g["成本额"]
    g["毛利率%"] = (g["毛利"] / g["销售额"] * 100).round(2)
    g["毛利率_原值"] = g["毛利"] / g["销售额"] * 100
    return g


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data-dir", default=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    args = ap.parse_args()

    sales, store, product = load(args.data_dir)
    data = (
        sales.merge(store, on="门店编码", how="left", suffixes=("", "_门店"))
        .merge(product, on="商品编码", how="left", suffixes=("", "_商品"))
    )

    print("=" * 78)
    print("数据概览")
    print("=" * 78)
    total_sales, total_cost = sales["销售额"].sum(), sales["成本额"].sum()
    print("明细行数      : %d" % len(sales))
    print("日期范围      : %s ~ %s" % (sales["日期"].min().date(), sales["日期"].max().date()))
    print("单据数        : %d" % sales["单据编码"].nunique())
    print("有销售门店    : %d / 维度表 %d" % (sales["门店编码"].nunique(), len(store)))
    print("有销售商品    : %d / 维度表 %d" % (sales["商品编码"].nunique(), len(product)))
    print("销售额        : %s" % format(total_sales, ",.2f"))
    print("成本额        : %s" % format(total_cost, ",.2f"))
    print("整体毛利率    : %.2f%%" % ((total_sales - total_cost) / total_sales * 100))
    print("完全重复行    : %d 行 (%.1f%%)" % (sales.duplicated().sum(), sales.duplicated().mean() * 100))

    print("\n" + "=" * 78)
    print("1) 月度趋势：8 月毛利率断崖")
    print("=" * 78)
    month = ratio(sales, "年月").drop(columns="毛利率_原值")
    month["环比pp"] = month["毛利率%"].diff().round(2)
    print(month.round(2).to_string())

    print("\n" + "=" * 78)
    print("2) 品类归因：各品类对整体毛利率下滑的贡献")
    print("=" * 78)
    cat = ratio(data, ["年月", "商品类别"])["毛利率_原值"].unstack()
    last, prev = cat.index[-1], cat.index[-2]
    aug_share = data[data["年月"] == last].groupby("商品类别")["销售额"].sum()
    aug_share = aug_share / aug_share.sum() * 100
    contrib = pd.DataFrame({
        "8月销售占比%": aug_share.round(2),
        "上月毛利率": cat.loc[prev].round(2),
        "本月毛利率": cat.loc[last].round(2),
        "变化pp": (cat.loc[last] - cat.loc[prev]).round(2),
    })
    contrib["对大盘贡献pp"] = (contrib["8月销售占比%"] / 100 * contrib["变化pp"]).round(2)
    print(contrib.sort_values("对大盘贡献pp").to_string())

    print("\n" + "=" * 78)
    print("3) 城市归因：长沙跌幅居首")
    print("=" * 78)
    city = ratio(data[data["年月"].isin([prev, last])], ["年月", "城市"])["毛利率%"].unstack().T.dropna()
    city["变化pp"] = (city[last] - city[prev]).round(2)
    print(city.sort_values("变化pp").head(5).round(2).to_string())

    print("\n" + "=" * 78)
    print("4) 门店归因：长沙梅溪湖店")
    print("=" * 78)
    store_agg = data[data["年月"] == last].groupby(["城市", "门店名称"]).apply(
        lambda d: pd.Series({"销售额": d["销售额"].sum(), "成本额": d["成本额"].sum()}), include_groups=False)
    store_agg["毛利率%"] = ((store_agg["销售额"] - store_agg["成本额"]) / store_agg["销售额"] * 100).round(2)
    print(store_agg.sort_values("毛利率%").head(5).round(2).to_string())
    mh = data[data["门店名称"].astype(str).str.contains("梅溪湖")]
    print("\n长沙梅溪湖店月度：")
    print(ratio(mh, "年月").round(2).to_string())

    print("\n" + "=" * 78)
    print("5) 单日单品归因：2018-08-17 德芙巧克力")
    print("=" * 78)
    neg = data[data["成本额"] > data["销售额"]]
    print("负毛利明细：%d 行，涉 %d 家门店，成本合计 %s"
          % (len(neg), neg["门店编码"].nunique(), format(neg["成本额"].sum(), ",.2f")))
    if len(neg):
        top = neg.groupby(["日期", "门店名称", "商品名称"]).agg(
            单据数=("单据编码", "nunique"), 数量=("数量", "sum"),
            销售额=("销售额", "sum"), 成本额=("成本额", "sum"))
        top["毛利率%"] = ((top["销售额"] - top["成本额"]) / top["销售额"] * 100).round(2)
        print(top.sort_values("成本额", ascending=False).head(3).round(2).to_string())

    print("\n复核结论：8 月毛利率 %.2f%%，环比 %.2fpp；零食品类贡献 %.2fpp；"
          "根因为 2018-08-17 长沙梅溪湖店德芙巧克力低于成本价成交。"
          % (month["毛利率%"].iloc[-1], month["环比pp"].iloc[-1],
             contrib.loc["零食", "对大盘贡献pp"]))


if __name__ == "__main__":
    main()
