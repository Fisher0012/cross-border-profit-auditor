# 跨境电商选品净利精算与侵权排雷专家（`cross-border-profit-auditor` v1.0.0）

> 算错毛利亏底裤，踩中商标或 EPA 词直接全店下架。丢进 `.xlsx` / `.csv` 选品表或商品标题，10 秒算清真实净利与盈亏平衡 ROAS，并提前拦住 11 大商标陷阱与欧美监管红线。

## 为什么比纯大模型口算更可靠？

- **原生解析 `.xlsx` / `.csv` 批量选品表**：无需安装 `openpyxl` / `pandas` 等任何第三方包，100% 离线零外联，店铺选品底稿、采购价与头程数据不外泄。
- **戳破“表面高毛利”假象**：同时计入采购成本、头程、平台佣金、FBA 尾程、退货损耗（含不可退配送费与 50% 货损折算）、广告 ACOS 与汇损，精准给出 `real_net_margin_pct` 与 `breakeven_roas`。
- **上新前硬核防扫号排雷**：
  - 拦截 `Velcro`、`Onesie`、`Tupperware`、`PopSocket`、`Band-Aid`、`Post-it` 等 11 类高发注册商标陷阱词；
  - 拦截 `FDA Approved`、`Kills 99.9%` / `Antibacterial`（易触发 EPA 农药设备封店审查）及医疗治愈宣称；
  - 提示儿童玩具 `CPC`、无线带电 `FCC`、锂电池 `UN38.3`、护肤 `MoCRA` 准入认证，并支持否定语境防误杀。

## 快速开始

```bash
python3 audit_cross_border.py --file 选品表.xlsx
python3 audit_cross_border.py --file samples.csv --json
python3 audit_cross_border.py --text "Baby cotton bodysuit without Velcro, price 29.99"
```

## 安全认证
- 100% Python 标准库纯本地运行，零外部网络请求、零环境变量读取。
