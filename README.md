# 腾讯营销自动化上线

这是从上级目录迁出来的运行副本。产品名、产品详情、config、PID 存在 MySQL 的 `catalog_products`、`catalog_product_details`、`catalog_configs`、`catalog_pid_pool`。连接读取本目录或上一级的 `mysql.json`。账户、词包、创意 csv 仍是原文件。上级目录的脚本和 Excel 没有改。

重新从上级 Excel / CSV 导入：

```bat
python import_catalog.py
```

导入旧产品表时，原来的「待上线 / 已上线」会合并为「启用」，「禁用」保留；名称带 `360` 的产品会继续按禁用处理。首轮和后续轮次由「上线次数」区分。

用 Selenium 操作腾讯营销新后台，批量新建营销单元并提交关键词-创意。主脚本是 `tencent_ads_auto_v1.0.py`。

日常默认只跑**步骤 3**（营销单元 + 创意）。活动库新建产品是一次性的**步骤 1**，需要加 `--create-activity`。

---

## 怎么用

1. 确认 MySQL 连接可用（本目录或上级目录的 `mysql.json`）。
2. 在 `账户.xlsx` 里把当前登录的账户设为 **启用**，其它设为 **禁用**。
3. 在产品库 `catalog_products` 里把本次要上的产品状态设为 **启用**；首轮产品的上线次数应为 `0`。
4. 确认 MySQL 的 `catalog_configs` 有对应产品的计划名、落地页、出价。
5. 项目目录下执行：

```bat
python tencent_ads_auto_v1.0.py
```

首次会打开 Chrome，用微信 / QQ 扫码登录。登录态保存在 `.browser_profile`，下次一般不用再扫。

跑之前只核对数据、不打开浏览器：

```bat
python tencent_ads_auto_v1.0.py --dry-run
```

---

## 常用命令

```bat
python tencent_ads_auto_v1.0.py
python tencent_ads_auto_v1.0.py --dry-run --limit 1
python tencent_ads_auto_v1.0.py --account 默认账户
python tencent_ads_auto_v1.0.py --product 迷你世界
python tencent_ads_auto_v1.0.py --create-activity
python tencent_ads_auto_v1.0.py --skip-submit
python tencent_ads_auto_v1.0.py --next-round --dry-run
python tencent_ads_auto_v1.0.py --next-round --limit 10
```

| 参数 | 作用 |
|---|---|
| `--dry-run` | 只拼任务、打印预览，不打开浏览器 |
| `--limit N` | 最多处理 N 个产品 |
| `--account 名称或id` | 指定账户；不填则用启用账户里的第一条 |
| `--product 产品名` | 指定产品，可重复。**会绕过启用状态和上线次数筛选** |
| `--next-round` | 下一轮：读启用且上线次数≥1 的产品，建 `{产品}-cpc-{次数+1}` 和新 PID |
| `--create-activity` | 只跑步骤 1：活动库新建产品 |
| `--skip-confirm` | 步骤 1 填完不点确定 |
| `--skip-adgroup` | 跳过步骤 3 |
| `--skip-submit` | 营销单元填完不提交、不建创意 |
| `--login-timeout 秒` | 扫码等待时间，默认 300 |

依赖：本目录的 `chromedriver.exe`，Chrome 主版本要和它一致。

---

## 数据表

### 账户.xlsx

| 列 | 说明 |
|---|---|
| 账户名 | 方便辨认 |
| 账户id | 网址 `/atlas/` 后面那串数字 |
| 状态 | `启用` / `禁用` |

脚本只用 **启用** 的账户 id 拼链接，例如：

- `https://ad.qq.com/atlas/{账户id}/search-ad/adgroups-add`
- `https://ad.qq.com/atlas/{账户id}/admanage/index?...`
- `https://ad.qq.com/atlas/{账户id}/delivery-page/search-creatives-add?adgroup_id=`

换账户：改账户 id，把要用的改成启用。Chrome 登录的必须是这个账户。

### 产品库（`catalog_products`，由 `产品名.xlsx` 导入）

| 状态 | 含义 |
|---|---|
| 启用 | 允许参与自动上线；首轮/后续轮次由上线次数决定 |
| 禁用 | 默认跳过，不参与首轮或下一轮 |

| 上线次数 | 含义 |
|---|---|
| 0 | 还没完整上过 |
| 1 | 已完整上过 1 轮 |
| N | 已完整上过 N 轮 |

创意提交成功后：状态保持「启用」，**上线次数更新**（按当前计划 `cpc-N` 写入，不会因为「已有创意跳过」而多加）。

默认命令处理 **启用且上线次数 = 0** 的产品；`--next-round` 处理 **启用且上线次数 ≥ 1** 的产品，开 `{产品}-cpc-{次数+1}`。

`--product` 指定时不看状态/上线次数，禁用的也会跑。

### 投放配置（`catalog_configs`，源自 `config.xlsx`）

按产品名匹配：计划名、落地页链接、出价。没有落地页、或不是 `https://` 开头会跳过。计划名为空时用 `{产品名}-cpc-1`。

### 其它

- `词包管理.xlsx`：关键词。没有该产品词包、且存在 `keyword_template.txt` 时会按模板生成并写回词包表。
- `creatives/creatives.csv`：标题、描述（各最多 20 条）。没有则调用 `creatives/generate_creatives.py`，默认读启用且上线次数为 0 的产品。默认往 CSV **后面追加**，已有产品会跳过；只有加 `--overwrite` 才会清空重写。
- `PID管理.csv`：落地页相关配置（由 config 流程使用）。

---

## 执行逻辑

```
读账户（启用）→ 拼 /atlas/{uid}/
读产品名（启用且上线次数=0；`--next-round` 则启用且上线次数≥1）
对每个产品：配 config + 词包 + 标题描述 + 图片
打印预览
打开 Chrome → 扫码登录（如需要）
  ├─ --create-activity → 步骤1 活动库
  └─ 默认 → 步骤3 营销单元 + 创意（失败会多轮重试）
成功则上线次数更新；状态保持启用
```

### 步骤 1：活动库（一次性）

页面：`https://ad.qq.com/cm/asset/activity`

1. 新建产品  
2. 类目选「网服活动」  
3. 自定义落地页，填 config 里的 URL  
4. 活动类目：品牌推广活动  
5. 活动品牌 = 产品名，活动名称 = 计划名  
6. 确定  

日常不要带 `--create-activity`。

### 步骤 3：营销单元 + 创意（默认）

对每个产品：

1. 查本地缓存 `logs/adgroup_ids.json`，再去投放管理按计划名搜已有单元。  
   已有则跳过新建，直接打开创意页。
2. 没有则新建营销单元：
   - 营销目的：线索留资
   - 推广产品：活动（按计划名 / 产品名搜；找不到会试「360安全卫士」）
   - 版位只留「QQ浏览器等」（取消微信搜一搜、腾讯广告联盟搜索）
   - 流量场景：仅 PC
   - 出价、长期投放、单元名称 = 计划名
   - 点「提交并新建创意」，等成功弹窗再进创意页  
   - 仍在表单页就校正后重试，不立刻跳走
3. 创意页：
   - 手动填词（关键词去重，单条 ≤20 字，按 80 个一批）
   - 「统一修改」把关键词出价改成单元出价（出价 → 设置新出价 → 确定）
   - 上传图片（先压到 ≥1280×720 且 ≤400KB）
   - 填标题、描述
   - 填落地页
   - 品牌形象：信为扬科技
   - 创意名称 = 计划名
   - 提交关键词-创意
4. 成功后上线次数更新；产品保持启用。

一轮没全成功会再扫失败项，最多连续 10 轮无进展才停。

---

## 缺图时怎么补

本地先在这个目录找图：

`assets/images`

优先匹配 `{产品名}软件图.png`。没有则按顺序：

1. 联想应用商店软件截图  
2. 应用宝  
3. 微软商店  
4. 联想 Logo 爬虫再拼 1280×720 推广图  

| 类型 | 保存位置 |
|---|---|
| 软件截图 / 推广图（实际上传） | `assets/images`（`{产品名}软件图.png`） |
| Logo | `assets/logos`（`{产品名}_logo.png` 原图标；`{产品名}.png` 卡片） |

本项目还没有该文件时，会只读回退旧目录 `D:\Desktop\apng生成` 并拷贝进 `assets/`，之后只走本项目。

还是没有图：创意页会跳过上传并打警告，其它字段照填。

---

## 目录说明

| 文件 / 目录 | 用途 |
|---|---|
| `tencent_ads_auto_v1.0.py` | 主脚本（日常用这个） |
| `tencent_ads_auto.py` | 旧后台脚本，新后台不要用 |
| `data_loader.py` | 读 Excel / 词包 / 创意 / 找图 |
| `image_fallback.py` | 缺图兜底 |
| `asset_paths.py` | 本项目素材目录（`assets/logos`、`assets/images`） |
| `spiders/` | 联想 Logo / 软件截图、应用宝截图爬虫 |
| `assets/logos/` | 产品 Logo |
| `assets/images/` | 实际上传的软件截图 / 推广图 |
| `creatives/` | 标题描述生成与 csv |
| `chromedriver.exe` | 本地 Chrome 驱动 |
| `.browser_profile/` | 登录态 |
| `logs/` | 截图、`adgroup_ids.json` |

`控制台文本` 是以前手动往输入框贴标题/描述的浏览器脚本，主流程已经不读它。
