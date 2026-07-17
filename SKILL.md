---
name: smm-lithium-db-update
description: Update the Western Securities electric-new-energy SMM lithium battery industry-chain price database workbook. Use when the user asks to update "【西部电新】SMM锂电产业链价格数据库".
metadata:
  short-description: Update SMM lithium battery price database
---

# SMM锂电数据库更新 V2

本Skill记录了大量实战中踩过的坑和经验教训，提供了标准化更新流程。严格按步骤操作。

## 核心原则

1. **所有上周有数据的指标，本周都必须更新**，且SMM上一定存在对应数据
2. **绝不要重建工作簿**，仅在上周文件基础上追加新行
3. **所有SMM产品ID必须验证**：用该ID抓取的上周数据与工作簿的上周数据对比，一致才确认ID正确
4. **追加不插入**：新行加在旧数据最后一行之后，原始行号不变
5. **格式沿用上周**：日期格式/数值格式从旧行拷贝

## 工具选择

### SMM数据抓取（唯一可靠方法）
- Node.js + Playwright (bundled chromium-1223)
- 登录 SMM: https://user.smm.cn → 填账号密码 → 点"登录"
- 通过 require_escalated 获得网络权限
- 从 DOM-visible `<table>` 读取数据，不用API

### 工作簿操作
- Python openpyxl（通过 BytesIO 绕过中文路径问题）
- 不推荐 Excel COM（沙箱环境不可用）

### ❌ 不可靠的方法
- Chrome 扩展：不稳定、频繁超时
- Computer Use：策略限制
- 内置浏览器：无登录session


## 前置：日期参数定义

每次运行时，根据用户提供的目标日期（通常是本周五），计算以下参数：

```python
from datetime import datetime, timedelta

target = datetime.strptime("用户提供的截止日期", "%Y%m%d")  # 如 "20260710"
# 找到本周一
this_monday = target - timedelta(days=(target.weekday()))
# 本周五个交易日
week_dates = [(this_monday + timedelta(days=i)).strftime("%Y-%m-%d") for i in range(5)]
week_start = week_dates[0]
week_end = week_dates[-1]  # 本周五
year, month, day = target.year, target.month, target.day

# 上周五个交易日
last_monday = this_monday - timedelta(days=7)
last_week_dates = [(last_monday + timedelta(days=i)).strftime("%Y-%m-%d") for i in range(5)]
last_week_end = last_week_dates[-1]  # 上周五
```

以下所有步骤中的 `week_dates`、`week_end`、`last_week_dates`、`last_week_end`、`year`、`month`、`day` 均由此计算得出。


## 第一步：准备工作

### 1.1 产品块结构（关键！）

Row 3 headers: Col 1=日期, Col 2=最低价, Col 3=最高价, Col 4=日均价, Col 5=涨跌
Row 2: Col 2=产品A名称, Col 8=产品B名称, Col 14=产品C名称...

**列偏移（已踩坑！）：**
```
产品名在 col_start=2
  → 日期在 col_start-1 = Col 1
  → 最低价在 col_start = Col 2
  → 最高价在 col_start+1 = Col 3
  → 日均价在 col_start+2 = Col 4
  → 涨跌在 col_start+3 = Col 5
⚠️ 日期是 col_start-1，不是 col_start！
```

### 1.2 读取工作簿
```python
with open(xlsx_path, "rb") as f:
    wb = openpyxl.load_workbook(io.BytesIO(f.read()), data_only=False)
```

### 1.3 确定源和目标文件
- 复制上周文件到本周文件名
- 备份到 %TEMP%

## 第二步：SMM数据抓取

### 2.1 启动浏览器并登录
```javascript
const { chromium } = await import("playwright-core");
const browser = await chromium.launch({
  headless: true,
  executablePath: "C:\Users\TaoZhang\AppData\Local\ms-playwright\chromium-1223\chrome-win64\chrome.exe",
  args: ["--no-sandbox"]
});
const page = await browser.newPage();
await page.goto("https://user.smm.cn", { waitUntil: "domcontentloaded" });
await page.fill("#userName", "15201911274");
await page.fill("#password", "Zhubeicen123");
await page.click("#user_account_password_login_button");
await page.waitForTimeout(3000);
```

### 2.2 抓取产品页面
访问 `https://hq.smm.cn/new-energy/category/{product_id}`
从 `document.querySelectorAll("table")[0]` 提取数据。

**SMM数据格式：**
- 5列：`["日期","最低价","最高价","均价","涨跌"]`（大部分产品）
- 3列：`["日期","均价","涨跌"]`（锂辉石精矿/硫酸镍指数/硫酸钴指数）

**对于3列产品，写入时：** low=high=avg=均价，change=涨跌

### 2.3 数据保存
```javascript
const path = "C:\Users\TaoZhang\AppData\Local\Temp\smm_all_products.json";
let existing = JSON.parse(fs.readFileSync(path, "utf8"));
Object.assign(existing, newResults);
fs.writeFileSync(path, JSON.stringify(existing, null, 2), "utf8");
```

### 2.4 SMM全产品列表
页面 `https://new-energy.smm.cn/new_energy/14042`（需登录后访问）
提取所有 `a[href*="category/"]` 链接获取 product_id

### 2.5 WAF拦截处理
- 请求过多会返回"WAF拦截页面"
- 停下等待5-10分钟
- 重新登录
- 减少并发

## 第三步：验证产品ID映射

**这是最关键的一步！跳过会导致数据写错。**

### 3.1 验证方法
```python
# 对每个 product_id
smm_73 = SMM数据中7月3日的均价
wb_73 = 工作簿中该产品7月3日的日均价 (= col_start+2)
if abs(smm_73 - wb_73) / max(abs(wb_73), 1) < 0.01:
    print("ID验证通过")
else:
    print("ID不匹配，需要重新搜索")
```

### 3.2 用正确列偏移验证
```python
# 正确偏移
date_col = col_start - 1  # 日期
low_col = col_start       # 最低价
high_col = col_start + 1  # 最高价  
avg_col = col_start + 2   # 日均价
chg_col = col_start + 3   # 涨跌
```

### 3.3 已验证的产品映射（详见 references/known-mapping.md）

## 第四步：写入工作簿

### 4.1 写入函数
```python
def write_block(ws, col_start, weekly_data, is_3col, is_daily):
    last_row = max([r for r in range(3, ws.max_row+1) 
                   if isinstance(ws.cell(row=r, column=col_start-1).value, datetime.datetime)] or [4])
    date_fmt = ws.cell(row=last_row, column=col_start-1).number_format
    val_fmt = ws.cell(row=last_row, column=col_start).number_format
    
    dates = week_dates if is_daily else [week_end]  # week_dates=[周一到周五], week_end=本周五
    existing = set()
    for r in range(3, ws.max_row+1):
        d = ws.cell(row=r, column=col_start-1).value
        if isinstance(d, datetime.datetime):
            existing.add(d.strftime("%Y-%m-%d"))
    nd = [d for d in dates if d not in existing]
    if not nd: return False
    
    new_row = last_row + 1
    for idx, date_str in enumerate(nd):
        r = new_row + idx; wd = weekly_data[date_str]
        dobj = datetime.datetime.strptime(date_str, "%Y-%m-%d")
        ws.cell(row=r, column=col_start-1).value = dobj
        ws.cell(row=r, column=col_start-1).number_format = date_fmt
        
        if is_3col:
            avg_v = float(wd[1].replace(",","")) if len(wd)>1 and wd[1] else 0
            # 写入 low=high=avg
            ws.cell(row=r, column=col_start).value = avg_v
            ws.cell(row=r, column=col_start+1).value = avg_v
            ws.cell(row=r, column=col_start+2).value = avg_v
        else:
            low_v = float(wd[1].replace(",","")) if len(wd)>1 and wd[1] else 0
            high_v = float(wd[2].replace(",","")) if len(wd)>2 and wd[2] else 0
            avg_v = float(wd[3].replace(",","")) if len(wd)>3 and wd[3] else 0
            ws.cell(row=r, column=col_start).value = low_v
            ws.cell(row=r, column=col_start+1).value = high_v
            ws.cell(row=r, column=col_start+2).value = avg_v
        
        # 涨跌列
        cg = wd[4] if len(wd)>4 else "0"
        cgv = float(cg.replace("+","").replace(",","")) if cg and cg not in ["-",""] else 0
        ws.cell(row=r, column=col_start+3).value = 0.0 if cgv==0 else cgv
        
        for off in range(5):
            ws.cell(row=r, column=col_start+off).number_format = val_fmt
    return True
```

### 4.2 重要警告
1. **列偏移**：日期在 col_start-1，不在 col_start
2. **3列产品**：low=high=avg，不把涨跌写进最高价列
3. **格式拷贝**：从旧行取 number_format，不硬编码
4. **追加**：加到 last_row+1，不插入到中间

## 第五步：更新表格助手

### 5.1 步骤
1. 将"本周"(R8-12等)的值复制到"上周"(R2-6等)
2. 用SMM新数据写入"本周"
3. 日频板块写入全部5天，周频板块仅写周五

### 5.2 板块结构

| 板块 | 行范围 | 上周行 | 本周行 | 频次 |
|------|--------|--------|--------|------|
| 镍钴锂 | R1-R14 | R2-R6 | R8-R12 | 日频 |
| 锂电池 | R15-R19 | R16 | R17 | 周频 |
| 正极材料 | R20-R33 | R21-R25 | R27-R31 | 日频 |
| 负极材料 | R34-R47 | R35-R39 | R41-R45 | 日频 |
| 隔膜 | R48-R61 | R49-R53 | R55-R59 | 日频 |
| 电解液 | R62-R75 | R63-R67 | R69-R73 | 日频 |
| 铜箔 | R76-R80 | R77 | R78 | 周频 |

### 5.3 确定日频还是周频
```python
# 从旧数据判断频次
old_rows_last_week = sum(1 for d in old_dates if d >= last_week_end  # 上周五)
is_daily = old_rows_last_week >= 5  # 日频
# 否则为周频
```

## 第六步：表1 - 不需要修改行引用！

**关键陷阱（已踩坑）：** 因为我们是追加新行（不是插入），原始数据行号不变，所以表1中引用原始数据行的公式**不需要修改**。

```python
# ❌ 错误：re.sub(r"(镍钴锂)!([A-Z]+)(\d+)", ..., +5)
# ✅ 正确：保持原始公式不变！
```

表1的公式 `=D4/镍钴锂!D1815-1` 中 D1815 仍然是7月1日的数据，追加新行后不变。

## 第七步：验证清单

### 7.1 列映射
每行验证：日期=datetime, 最低价=SMM低, 最高价=SMM高, 均价=SMM均, 涨跌=SMM涨跌

### 7.2 频次
日频=5行新数据，周频=1行新数据

### 7.3 格式
日期格式=原始(`mm-dd-yy`)，数值格式=原始(`General`)

### 7.4 完整性
- 所有上周有数据的产品本周都必须更新
- 同比环比公式行未被覆盖
- 表1公式引用的表名存在
铜箔8um：SMM只有美/韩美元版本
## 无SMM匹配的产品（已知）
- 铜箔8um：SMM只有美/韩美元版本
- 铝箔15μm：无SMM页面

## 历史停更产品
- 金属锂（2024-04停更）
- PVDF国产/进口（2024-12停更）
- 人造石墨各规格（2023-2025停更）
- 电解液钴酸锂用（2024-12停更）


## 第八步：格式规范

所有数据列格式必须统一，写入完成后逐sheet检查修改。

### 8.1 日期列
- 单元格格式：`mm-dd-yy`（"日期"格式）
- 字体：Calibri
- 对齐：水平居中

### 8.2 价格数据列（最低价、最高价、日均价、涨跌）
- 单元格格式：`General`（常规）
- 字体：Calibri
- 对齐：水平居中

### 8.3 实现方式
新写入行（本周交易日）需显式设置格式。对于历史数据中字体/对齐不一致的sheet（如电解液字体为等线），需全部修正：

```python
from openpyxl.styles import Font, Alignment
calibri = Font(name="Calibri", size=11)
center = Alignment(horizontal="center", vertical="center")

# 日期列
ws.cell(row=r, column=dc).number_format = "mm-dd-yy"
ws.cell(row=r, column=dc).font = calibri
ws.cell(row=r, column=dc).alignment = center

# 价格列（最低价/最高价/日均价/涨跌）
for off in [0,1,2,3]:
    c = ws.cell(row=r, column=cs+off)
    c.number_format = "General"
    c.font = calibri
    c.alignment = center
```

## 第九步：添加同环比行

在所有产品的本周五数据行后，以`insert_rows`方式添加两个汇总行。

### 9.1 插入位置
在最后一个数据行（本周五）之后 `insert_rows(row_this_week+1, 2)` 插入两行：
- 第一行：标签"年度同比"，在日均价列计算同比
- 第二行：标签"周度环比"，在日均价列计算环比

### 9.2 检查已有行
如果本周五数据行后已存在"年度同比"或"周度环比"，**不插入新行，仅覆盖更新数据**：

```python
need_insert = True
for check_r in range(row_this_week+1, min(row_this_week+4, ws.max_row+2)):
    for cs in [2,8,14,20,26]:
        dc = cs-1
        if dc > ws.max_column: break
        v = ws.cell(row=check_r, column=dc).value
        if v and isinstance(v, str) and "年度同比" in str(v):
            need_insert = False; break
```

### 9.3 计算逻辑

**年度同比**：本周五均价 vs 去年同期日均价（±3天内最近交易日）
- 公式：`(本周五均价 / 去年同期均价) - 1`，格式`0.00%`

**周度环比**：本周五均价 vs 上周最后一天日均价
- 公式：`(本周五均价 / 上周五均价) - 1`，格式`0.00%`

```python
# 年度同比
this_friday = datetime.datetime(year, month, day)  # 本周五
last_year_friday = this_friday.replace(year=year - 1)  # 去年同日
for r in range(3, ws.max_row+1):
    v = ws.cell(row=r, column=dc).value
    if isinstance(v, datetime.datetime) and v.year == year - 1  # 去年 and v.month == month  # 同月
            and abs((v - last_year_friday).days) <= 3:
        avg_last_year = ws.cell(row=r, column=cs+2).value; break
if avg_last_year and avg_last_year != 0:
    yoy_val = (avg_this_week / avg_last_year) - 1
    ws.cell(row=yoy_row, column=cs+2).value = round(yoy_val, 4)
    ws.cell(row=yoy_row, column=cs+2).number_format = "0.00%"

# 周度环比（对比上周最后一天）
wow_val = (avg_this_week / avg_last_week) - 1
ws.cell(row=wow_row, column=cs+2).value = round(wow_val, 4)
ws.cell(row=wow_row, column=cs+2).number_format = "0.00%"
```



## 已验证的产品ID完整映射表

以下所有 product_id 均已通过上周数据验证（SMM 抓取值与工作簿值一致）。

### 镍钴锂（全部日频）
| product_id | 名称 | 工作簿位置 | 说明 |
|---|---|---|---|
| 201102250059 | 碳酸锂(99.5%电池级/国产) | 镍钴锂 col 2 | 标准电池级 |
| 201905160001 | 碳酸锂(99.2%工业零级/国产) | 镍钴锂 col 8 | 工业级 |
| 201102250281 | 氢氧化锂(56.5%电池级粗颗粒) | 镍钴锂 col 14 | 粗颗粒 |
| 202106020003 | 氢氧化锂(56.5%电池级微粉型) | 镍钴锂 col 20 | 微粉型 |
| 202005200001 | 氢氧化锂(56.5%工业级) | 镍钴锂 col 26 | 工业级 |
| 201906260003 | 锂辉石精矿(6%,CIF中国) | 镍钴锂 col 38 | 3列格式 |
| 202110220001 | 六氟磷酸锂(99.95%国产) | 镍钴锂 col 44 |  |
| 202208290001 | 电池级硫酸镍 | 镍钴锂 col 50 | 3列格式 |
| 201102250186 | 钴粉(-200目/国产) | 镍钴锂 col 56 |  |
| 201102250375 | 电解钴(>=99.8%/金赞) | 镍钴锂 col 62 |  |
| 202212210003 | 硫酸钴(>=20.5%/国产) | 镍钴锂 col 68 | 3列格式 |

### 消费圆柱电芯（全部周频）
| product_id | 名称 | 工作簿位置 | 说明 |
|---|---|---|---|
| 202106150001 | 523圆柱18650三元电芯(周) | 消费圆柱电芯 col 8 |  |
| 202312220001 | 811圆柱18650(周)(2.85Ah) | 消费圆柱电芯 col 14 |  |
| 202312220002 | 811圆柱18650(周)(3.2Ah) | 消费圆柱电芯 col 20 |  |
| 202312220003 | 811圆柱18650(周)(3.5Ah) | 消费圆柱电芯 col 26 |  |
| 202401100001 | 811圆柱21700(周)(4.0Ah) | 消费圆柱电芯 col 32 |  |
| 202401100002 | 811圆柱21700(周)(5.0Ah) | 消费圆柱电芯 col 38 |  |

### 方形软包电芯（全部周频）
| product_id | 名称 | 工作簿位置 | 说明 |
|---|---|---|---|
| 202106150002 | 方形磷酸铁锂电芯(20-25/47.7Ah) | 方形软包电芯 col 2/8 | 同一ID |
| 202105120003 | 方形磷酸铁锂电芯(100Ah) | 方形软包电芯 col 14 |  |
| 202405230001 | 方形磷酸铁锂电芯(174Ah) | 方形软包电芯 col 20 |  |
| 202105120001 | 523方形三元电芯(周) | 方形软包电芯 col 26 |  |
| 202405230003 | 6系方形三元电芯(周) | 方形软包电芯 col 32 |  |
| 202105120002 | 523软包三元电芯(周) | 方形软包电芯 col 38 |  |
| 202405230004 | 方铁锂Pack(周)(51.9KWh) | 方形软包电芯 col 44 |  |
| 202405230005 | 方铁锂Pack(周)(18.3KWh) | 方形软包电芯 col 50 |  |
| 202405230006 | 6系方形三元Pack(周) | 方形软包电芯 col 56 |  |

### 储能电芯（全部周频）
| product_id | 名称 | 工作簿位置 |
|---|---|---|
| 202311230002 | 储能型50Ah(周) | 储能电芯 col 2 |
| 202303240001 | 储能型100Ah(周) | 储能电芯 col 8 |
| 202211090001 | 储能型280Ah(周) | 储能电芯 col 14 |
| 202405100003 | 储能型314Ah(周) | 储能电芯 col 20 |
| 202407100001 | 直流侧5MWh(周) | 储能电芯 col 26 |
| 202311100002 | 直流侧3.44MWh(周) | 储能电芯 col 32 |

### 正极材料（全部日频）
| product_id | 名称 | 工作簿位置 |
|---|---|---|
| 202005200002 | 三元前驱体811(多晶/动力) | 正极材料 col 2 |
| 202005200003 | 三元前驱体523(单晶/动力) | 正极材料 col 8 |
| 202203280001 | 三元材料523(单晶/动力) | 正极材料 col 14 |
| 202006100012 | 三元材料811(多晶/动力) | 正极材料 col 20 |
| 201801180001 | 磷酸铁锂(中端动力型) | 正极材料 col 26 |
| 202006100013 | 磷酸铁锂(低端储能型) | 正极材料 col 32 |
| 202210310001 | 磷酸铁锂(中端储能型) | 正极材料 col 38 |
| 201102250483 | 钴酸锂(60%,4.4V/国产) | 正极材料 col 44 |
| 202111010002 | 磷酸铁 | 正极材料 col 50 |

### 负极材料（全部日频）
| product_id | 名称 | 工作簿位置 |
|---|---|---|
| 202108310002 | 天然石墨(低端) | 负极材料 col 8 |
| 202005200008 | 天然石墨(中端) | 负极材料 col 14 |
| 202005200007 | 天然石墨(高端) | 负极材料 col 20 |
| 202210120003 | 低硫石油焦 | 负极材料 col 62 |
| 202210120002 | 油系针状焦生焦 | 负极材料 col 68 |
| 202210120001 | 煤系针状焦生焦 | 负极材料 col 74 |
| 202409020002 | 中端储能人造石墨 | 负极材料 col 80 |
| 202409020005 | 中端动力人造石墨 | 负极材料 col 86 |
| 202409020008 | 中端消费人造石墨 | 负极材料 col 92 |

### 负极石墨化（全部日频！不是周频）
| product_id | 名称 | 工作簿位置 |
|---|---|---|
| 202409250004 | 箱体式炉重料 | 负极石墨化 col 2 |
| 202409250003 | 箱体式炉轻料 | 负极石墨化 col 8 |
| 202409250002 | 艾奇逊炉重料 | 负极石墨化 col 14 |
| 202409250001 | 艾奇逊炉轻料 | 负极石墨化 col 20 |

### 隔膜（全部日频）
| product_id | 名称 | 工作簿位置 |
|---|---|---|
| 202006100011 | 湿法涂覆基膜(9+3um) | 隔膜 col 2 |
| 202006100010 | 湿法涂覆基膜(7+2um) | 隔膜 col 8 |
| 202006100009 | 湿法涂覆基膜(5+2um) | 隔膜 col 14 |
| 202006100008 | 干法基膜(16um) | 隔膜 col 20 |
| 202006100007 | 湿法基膜(9um) | 隔膜 col 26 |
| 202006100006 | 湿法基膜(7um) | 隔膜 col 32 |
| 202006100005 | 湿法基膜(5um) | 隔膜 col 38 |

### 电解液（全部日频）
| product_id | 名称 | 工作簿位置 |
|---|---|---|
| 202006100001 | 电解液(三元动力用) | 电解液 col 2 |
| 202006100002 | 电解液(磷酸铁锂用) | 电解液 col 8 |
| 202006100004 | 电解液(锰酸锂用) | 电解液 col 14 |
| 202005210014 | 碳酸亚乙烯酯VC | 电解液 col 26 |
| 202005210015 | 氟代碳酸乙烯酯FEC | 电解液 col 32 |
| 202005210012 | 碳酸乙烯酯EC | 电解液 col 38 |
| 202005210016 | 碳酸丙烯酯PC | 电解液 col 44 |
| 202005210013 | 碳酸甲乙酯EMC | 电解液 col 50 |
| 202005210011 | 碳酸二乙酯DEC | 电解液 col 56 |
| 202005210009 | 碳酸二甲酯DMC | 电解液 col 62 |

### 铜箔铝箔（全部周频）
| product_id | 名称 | 工作簿位置 | 说明 |
|---|---|---|---|
| 202206290001 | 锂电铜箔加工费4.5um(周) | 铜箔铝箔 col 2 | 最贵(27000) |
| 202106290001 | 锂电铜箔加工费6um(周) | 铜箔铝箔 col 8 |  |
| 202106290002 | 锂电铜箔加工费8um(周) | 铜箔铝箔 col 14 | 用户确认为8um |
| 202205180001 | HTE铜箔加工费18um(周) | 铜箔铝箔 col 20 |  |
| 202205180002 | HTE铜箔加工费35um(周) | 铜箔铝箔 col 26 |  |
| 202205180003 | HTE铜箔加工费70um(周) | 铜箔铝箔 col 32 |  |
| 202302030008 | 锂电池铝箔加工费12u(周) | 铜箔铝箔 col 38 |  |
| 202302030009 | 锂电池铝箔加工费13u(周) | 铜箔铝箔 col 44 |  |

### 无SMM匹配的产品
| 产品 | 位置 | 原因 |
|---|---|---|
| 锂电池铝箔加工费15u(周) | 铜箔铝箔 col 50 | 无SMM页面 |
| 金属锂 | 镍钴锂 col 32 | 2024年停更 |
| PVDF国产/进口 | 正极材料 col 56/62 | 2024年停更 |
| 人造石墨(低/中/高) | 负极材料 col 44/50/56 | 2023年停更 |
| 电解液钴酸锂用 | 电解液 col 20 | 2024年停更 |
| 负极石墨化(平均) | 负极材料 col 2 | 公式计算值 |