# Fango-wechat 作业流程

## 项目概要

本项目用于自动化日本不动产系统（REINS / REBC / マンションレビュー）的日常数据采集与分析工作。使用 Python + Playwright 实现网页自动登录、搜索、数据抓取、交叉分析与 Excel 导出。

---

## 环境准备

### 依赖

- Python 3
- Playwright (`pip install playwright && playwright install`)
- python-dotenv (`pip install python-dotenv`)
- openpyxl (`pip install openpyxl`)

### 配置

在项目根目录创建 `.env` 文件，填入以下凭据：

```
REINS_USERNAME=你的REINS用户名
REINS_PASSWORD=你的REINS密码
REBC_USERNAME=你的REBC邮箱
REBC_PASSWORD=你的REBC密码
```

> `.env` 已加入 `.gitignore`，不会被提交到仓库。

---

## 脚本一览

| 脚本 | 用途 | 运行命令 |
|------|------|----------|
| `login_reins.py` | 登录 REINS + 搜索，保持浏览器打开 | `python login_reins.py` |
| `export_reins.py` | 登录 REINS + 搜索 + 翻页抓取 + 导出 Excel | `python export_reins.py` |
| `reins_mr_pipeline.py` | REINS + マンションレビュー 全流程分析管线 | `python reins_mr_pipeline.py` |
| `login_rebc.py` | 登录 REBC，保持浏览器打开 | `python login_rebc.py` |
| `check_paginator.py` | 调试用：检查 REINS 翻页组件 HTML 结构 | `python check_paginator.py` |

---

## 每日作业流程

### 1. REINS 数据导出（主要作业）

**运行脚本：** `python export_reins.py`

**自动执行的步骤：**

1. **登录 REINS**
   - 访问 `https://system.reins.jp/login/main/KG/GKG001200`
   - 输入用户名 / 密码
   - 勾选「遵守します」→ 点击「ログイン」

2. **进入売買物件検索**
   - 点击菜单「売買 物件検索」

3. **填写搜索条件**

   | 条件 | 设定值 |
   |------|--------|
   | 対象区分 | 在庫 |
   | 物件種別１ | 売マンション |
   | 土地権利 | 所有権のみ |
   | 都道府県名 | 東京都 |
   | 所在地名１ | 新宿区 |
   | 専有面積 | 30㎡ 以上 |
   | 登録年月日 | 当日 |
   | 変更年月日 | 当日 |

4. **执行搜索**
   - 点击「検索」按钮

5. **翻页抓取数据**
   - 逐页读取搜索结果表格
   - 翻页选择器：`li.page-item:has(.p-pagination-next-icon) button.page-link`
   - 直到最后一页（下一页按钮 disabled）

6. **获取詳細信息（バルコニー方向 + 地上階層）**
   - 在搜索结果中，逐个物件点击【詳細】按钮打开详情页
   - 通过 JavaScript 解析页面文本，提取：
     - **バルコニー方向**（阳台朝向）
     - **地上階層**（地上总层数）
   - 提取完成后 `go_back()` 返回列表页，继续下一个物件
   - 将每个物件的信息添加到导出数据中

7. **导出 Excel**
   - 文件保存在项目目录下
   - 命名格式：`REINS_売買物件_YYYYMMDD.xlsx`
   - 包含以下列：

   | 列名 | 说明 |
   |------|------|
   | No. | 序号 |
   | 物件番号 | 物件编号 |
   | 物件種目 | 物件类型 |
   | 価格 | 价格 |
   | 専有面積 | 专有面积 |
   | ㎡単価 | 每平米单价 |
   | 坪単価 | 每坪单价 |
   | 所在地 | 所在地址 |
   | 建物名 | 建筑名称 |
   | 所在階 | 所在楼层 |
   | 地上階層 | 地上总层数（从詳細页获取） |
   | 間取 | 户型 |
   | バルコニー方向 | 阳台朝向（从詳細页获取） |
   | 用途地域 | 用途地域 |
   | 取引態様 | 交易方式 |
   | 取引状況 | 交易状态 |
   | 管理費 | 管理费 |
   | 沿線駅 | 沿线车站 |
   | 交通 | 交通信息 |
   | 築年月 | 建筑年月 |
   | 商号（業者名） | 业者名称 |
   | 電話番号 | 电话号码 |

---

### 2. REINS + マンションレビュー 全流程分析（核心作业）

**运行脚本：** `python reins_mr_pipeline.py`

一键完成 REINS 数据采集 + マンションレビュー交叉分析，分三个步骤自动执行：

#### STEP 1: REINS 検索 → Excel 出力

与上面的 REINS 数据导出一致，搜索条件可在脚本顶部 `CONFIG` 中修改：

```python
CONFIG = {
    "todofuken": "東京都",        # 都道府県名（可改）
    "shozaichi": "新宿区",        # 所在地名１（可改）
    "senyuu_menseki_min": "30",   # 専有面積下限
    ...
}
```

输出：`REINS_売買物件_YYYYMMDD.xlsx`

#### STEP 2: マンションレビュー 販売履歴取得

- 自动登录 マンションレビュー（mansion-review.jp）
- 根据 REINS 结果中的每个**建物名**，逐一在 MR 上搜索
- 抓取该建物的全部**販売履歴**（販売年月、価格、坪単価、㎡単価、間取り、面積等）
- 计算 2025/10 以降的**建物別平均㎡単価**

输出：`REINS_売買物件_YYYYMMDD_MR.xlsx`，包含三个 Sheet：

| Sheet | 内容 |
|-------|------|
| REINS物件+MR販売履歴 | REINS 物件数据 + 对应的 MR 販売履歴（有 MR 数据的物件） |
| 未検索物件 | MR 上未找到销售记录的物件 |
| 建物別平均㎡単価 | 各建物 2025/10 以降的平均㎡単価汇总 |

MR 販売履歴包含的列：

| 列名 | 说明 |
|------|------|
| MR販売年月 | 销售开始年月 |
| MR販売終了 | 销售结束时间 |
| MR販売価格(万円) | 销售价格 |
| MR坪単価(万円) | 每坪单价 |
| MR㎡単価(万円) | 每平米单价 |
| MR所在階 | 所在楼层 |
| MR間取り | 户型 |
| MR専有面積(㎡) | 专有面积 |
| MR向き | 朝向 |

#### STEP 3: REINS Excel 强化

在 REINS Excel（`REINS_売買物件_YYYYMMDD.xlsx`）中自动追加两列：

| 追加列 | 说明 |
|--------|------|
| MR履歴㎡単価(万円) | 该建物在 MR 上 2025/10 以降的平均㎡単価 |
| 偏离率 | `(REINS㎡単価 - MR平均㎡単価) / MR平均㎡単価 × 100%`，偏离率越低 = 越便宜 |

最终按**偏离率升序排列**，方便快速找到低于市场均价的物件。

---

### 4. REINS 手动浏览（辅助）

**运行脚本：** `python login_reins.py`

与导出脚本搜索条件一致，但不自动抓取数据，而是保持浏览器打开，方便手动查看和操作搜索结果。

---

### 5. REBC 登录

**运行脚本：** `python login_rebc.py`

- 访问 `https://www.rebc.jp/service/login`
- 自动输入邮箱和密码并登录
- 保持浏览器打开，供手动操作

---

## 注意事项

- REINS 系统仅在工作时间可用，非工作时间可能无法登录
- 搜索条件设置了「登録年月日」和「変更年月日」为当日，所以应每日运行以获取最新数据
- `.env` 文件包含登录凭据，切勿上传到 GitHub
- 截图文件 (`screenshot_*.png`) 已加入 `.gitignore`
