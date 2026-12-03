# 会员空间平台 · 价格规则表模板（S1-RULE-001 / 工单 2646）

运营录入空间产品目录价的 Excel 模板 + 规则说明 + 可复现的生成与校验脚本。

## 交付内容

| 路径 | 说明 |
|---|---|
| `price_rule_template.xlsx` | 主交付物：工作表一「目录价」（14 列 + 12 行虚构示例 + 数据校验）、工作表二「系数表」（6 个系数） |
| `docs/field-spec.md` | 字段说明与四条规则（唯一性冲突判定 / 成交单价公式与按分取整 / 系数连乘 / 两条业务约束） |
| `tools/price_rules.py` | 规则纯函数实现（标准库，零第三方依赖） |
| `tools/build_xlsx.py` | xlsx 生成脚本，可复现 |
| `tools/check_workbook.py` | 工作簿断言脚本，末行 `RESULT=PASS` |
| `tools/dump_workbook.py` | 单元格内容转文本，供评审肉眼核对 |
| `tools/record_checks.py` | 统一跑检查并把真实输出落盘到 `docs/checks/` |
| `tools/reverse_check.py` | 反向对照：故意改坏必须变红 |
| `tests/` | 24 条规则单元测试 + 12 条工作簿断言 |
| `docs/checks/` | 真实运行日志（命令 / cwd / 退出码 / 末行） |

## 环境与依赖

* Python 3.11（`python --version` 实测 3.11.9）
* `openpyxl`（读写 xlsx，生成与校验必需）
* `pytest`（跑测试）

```
pip install openpyxl pytest
```

本仓库不读环境变量、不联网、不含任何密钥或配置文件；所有数据为虚构值。

## 运行与测试

```
python tools/build_xlsx.py        # 重新生成 price_rule_template.xlsx（幂等）
python tools/check_workbook.py    # 断言工作簿；末行输出 RESULT=PASS，退出码 0
python -m pytest tests -q        # 全部用例；末行 "36 passed"
python tools/reverse_check.py     # 反向对照；末行 REVERSE_RESULT=PASS
python tools/record_checks.py     # 把上面 4 条命令的真实输出落盘到 docs/checks/
```

预期输出（本次实测快照；耗时随机器不同会变化，以 `docs/checks/` 里的证据日志为准）：

```
python tools/check_workbook.py
  ... 31 项断言 ...
CHECKS_TOTAL=31 FAILURES=0
RESULT=PASS

python -m pytest tests -q
  ....................................                                  [100%]
  36 passed

python tools/reverse_check.py
  [reverse] header-14-columns   -> checker exit=1 expect_fail=True
  [reverse] sample-rows-12      -> checker exit=1 expect_fail=True
  [reverse] coefficient-values  -> checker exit=1 expect_fail=True
  [reverse] restored original    -> checker exit=0 expect_pass=True
  REVERSE_RESULT=PASS broken_cases=3 restored=PASS
```

## 目录价表 14 列

规则编号 / 站点 / 空间产品类型 / 房源等级 / 计价单位 / 目录价（元） / 目录价（分，整数） /
最短租期（月） / 物业费（元·平方米·月） / 押金月数 / 生效日期 / 失效日期 / 状态 / 备注。

产品类型 6 种：开放工位、固定工位、独立办公室、整层定制、会议室、活动场地；
计价单位 5 种：工位·月、平方米·月、小时、半天、整天；状态 3 种：草稿、生效、停用。

模板内已写入真实数据校验：3 个下拉（产品类型 / 计价单位 / 状态）、4 个数值范围校验
（目录价 > 0、最短租期 ≥ 1、物业费 ≥ 0、押金月数 ≥ 0）、失效日期 ≥ 生效日期的公式校验与条件格式、
以及「目录价（分，整数）= 目录价（元）× 100」的一致性校验。可录入区域为第 2 行到第 501 行。

## 系数表

付款方式系数：月付 1.00 / 季付 0.98 / 半年付 0.96 / 年付 0.93；
长租系数：满 12 个月 0.95 / 满 24 个月 0.92。全部为虚构值。

## 四条规则摘要

1. **唯一性冲突判定**：维度 = 站点 + 空间产品类型 + 房源等级 + 计价单位；只有「生效」行参与判定；
   区间取左闭右开 `[生效日期, 失效日期)`；相交即冲突；优先级为「生效日期早者优先，同日规则编号小者优先」。
2. **成交单价**：目录价 × 付款方式系数 × 长租系数 × (1 − 折扣率)，按 `ROUND_HALF_UP(元 × 100)` 取整到分（0.5 向上）。
3. **系数连乘**：不是相加；长租系数按满足的最高档单取，不叠加。
4. **业务约束**：生效日期不得早于录入日期；年付要求租期不少于 12 个月。

完整说明与计算样例见 `docs/field-spec.md`。

## 对接点

本单不依赖任何其他工单的接口，可独立验收。后续落地时的对接点：站点主数据（`site` 编码）、
报价/签约工单（调用 `tools/price_rules.py` 的同口径实现计算成交单价）、会员与合同（押金与折扣率由签约侧传入）。

## 数据与保密

12 行示例数据全部虚构：站点名为「北岸示例站 / 西溪示例站 / 滨江示例站 / 云栖示例站」，
价格、物业费、押金、日期均为编造值，不含任何真实企业名称或个人信息。
