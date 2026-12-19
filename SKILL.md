---
name: fastmoss-daren-export
description: 使用 ego-browser 在 FastMoss 按竞品店铺榜单逐店导出带货达人，核对并合并为 xlsx，完成后清理本次任务的下载副本与临时截图。
---

# FastMoss 竞品达人批量导出 Skill

**触发场景**：用户提到 FastMoss 达人导出、竞品达人收集、导出 xlsx 达人数据时使用。

## 目标

用 ego-browser 控制浏览器，在 FastMoss 按用户确认的国家、类目和店铺销量榜逐店导出带货达人，每店通常约 300 位（1-60 页）。核对后合并为 xlsx 总表，供用户筛选联系；最终总表验证通过后，按下文清理本次任务的中间文件。

---

## 前置确认（开工前必问）

**开工前确认以下信息；当前对话已经明确的项目直接沿用，不重复询问：**

| 项目 | 默认值 | 说明 |
|------|--------|------|
| 国家 | 越南 (VN) | 可改 |
| 时间榜单 | 日榜 | 日榜 / 周榜 / 月榜 |
| 类目 | 美妆个护 | 按 FastMoss 类目 |
| 要导出的店铺排名范围 | 用户确认 | 明确起止排名及已导出、需跳过的店铺，不沿用其他任务的历史排名 |
| 每店导出页数 | 1-60 页（约 300 位） | 可调整 |
| FastMoss 登录状态 | 优先由用户在浏览器中登录 | 不要求用户发送密码，**不要在文档中记录密码** |
| xlsx 保存目录 | 用户指定，例如 `D:/达人数据/` | 确认本地目录 |

---

## 额度警告

每月共 100 次导出额度。**每次导出前必须读取弹窗里的"本月导出次数使用情况"并告知用户当前剩余次数。** 如果剩余次数与预期不符，立即停止并报告用户。

## 批量续跑与核验节奏（当前执行规则）

1. **逐店导出、快速检查、立即落盘**：每完成一家店，立即把下载文件保存到本任务目录，完成非零字节、ZIP/XLSX 结构、工作表、关键列和达人 ID 的快速检查，并更新续跑进度表；不得等到一批结束才保存。
2. **每 5 家集中完整核验**：累计完成 5 家（或任务最后不足 5 家）后，对这 5 家执行完整数据核验，包括行数、字段、重复 ID、阻断空值、国家分布、空昵称例外、排序和来源映射。完整核验失败按异常规则停止。
3. **续跑跳过规则**：续跑时先读取本任务进度表，再按进度表中的规范文件路径、文件哈希和核验状态检查本地文件；已完成且文件仍通过快速检查的店铺直接跳过，已登记但文件缺失、损坏或状态未完成的店铺才进入处理队列。
4. **减少重复读取**：只读取当前店铺必要的局部页面信息、额度弹窗和导出状态；避免重复读取整页、整张表和长日志。日志以店铺排名、店铺 ID、状态、文件路径、额度和错误摘要为主。
5. **提交前额度核对不变**：每次点击最终导出按钮前仍必须读取实际额度并记录；下载状态不明时先检查新导出页、下载记录和本任务登记文件，禁止刷新成功页和盲目重导。
6. **收尾清理**：最终合并文件重新打开并验证成功后，只清理本任务产生的原始下载、重复副本、临时截图和临时图片；保留最终合并文件、进度表和续跑记录。

7. **导出确认不能省略**：打开“数据导出/基本信息导出”弹窗后，只能视为“已准备导出”，不能视为已开始采集或该店已完成。必须在额度、页数和导出类型核对无误后，明确点击弹窗中的最终“导出”按钮；如果弹窗仍显示“尚未点击导出”，任务应停留在当前店铺，不能进入下一家，也不能把等待弹窗的时间计入采集速度。
8. **完成判定以文件为准**：点击最终“导出”后，必须收到本次新生成的下载文件或确认导出页已生成并完成下载，再执行非零字节、ZIP/XLSX结构、表头和达人ID快速检查，并把文件路径和核验状态写入进度表。只有“最终按钮已点击 + 本次文件已落盘并通过快速检查”同时满足时，才可把店铺标记为完成、消耗一次额度并继续下一家。

## 达人国家差异处理

达人所在国家与店铺榜单国家不同是正常的数据分布现象，不属于异常，也不表示导出或核对失败。保留这些达人及其原始国家字段，记录各国家的行数和明细，并继续当前店铺及后续店铺；不得因此删除、排除、暂停、重导或再次向用户请求确认。国家差异不参与 `all_pass`/“核对通过”判定。额度不符、文件损坏、缺少关键字段、重复 ID、未被下文允许的空值或其他明确核对失败仍按异常规则处理。

---

## 达人昵称为空的处理

达人昵称为空或仅含空白，但该行达人 ID、TikTok 主页链接和 FastMoss 详情页链接均非空时，属于可接受的源数据缺失，不属于异常。保留该行和原始空昵称，记录对应 ID 与链接并继续，不编造或补写昵称，不删除、不暂停、不重导、不再请求确认。昵称列本身缺失、达人 ID 或关键链接为空，以及其他未获允许的字段缺失仍按核对规则处理。国家差异与此类空昵称均不参与失败判定。

## 自动化脚本结构

### 总体流程

```
1. 打开 FastMoss 销量榜 → 核对筛选条件
2. 循环每个店铺：
   a. 进入店铺详情
   b. 点"达人分析" → 选"近 28 天"
   c. 点"数据导出" → 选"基本信息导出" → 读取并报告剩余额度
   d. 填入用户确认的页数 → 记录本次尝试 → 只点一次导出
   e. 跟踪实际导出页（可能在新标签页）及下载事件，不刷新成功页
   f. 识别文件真实格式 → 保存为可读 xlsx → 核对 → 记录实际额度
3. 按本次任务文件清单合并 → 重新打开验证 → 清理中间文件 → 报告汇总
```

---

## 脚本模板

> **重要**：这是 PowerShell 环境，所有脚本必须写入 `.mjs` 文件再执行。
> 保存路径格式：`C:/Users/<用户名>/ego/fastmoss-<目标>-<时间>/round-NN.mjs`
> 路径中使用正斜杠，非 ASCII 字符（中文）写在文件里，不要放在 `-e` 参数中。

### round-01.mjs — 登录并打开榜单

```js
// 目标：打开 FastMoss，核对筛选条件，准备开始逐店导出
const SPACE_ID = null; // 新目标，第一次运行填 null
const entry = SPACE_ID === null
  ? undefined
  : (await listTaskSpaces()).find(s => s.id === SPACE_ID);
const task = !entry
  ? await taskSpace("fastmoss-daren-export")
  : entry.ownership === "user"
    ? await claimTaskSpace(SPACE_ID)
    : entry.ownership === "agentDelegatedToUser"
      ? await takeOverTaskSpace(SPACE_ID)
      : await taskSpace(SPACE_ID);

console.log({ taskSpaceId: task.spaceId });

const page = task.page("p1");
await page.goto(
  "https://www.fastmoss.com/zh/shop-marketing/tiktok?region=VN&l1_cid=14&page=1&pagesize=10",
  { timeout: 30_000 }
);
await page.waitForLoadState("networkidle", { timeout: 20_000 });
console.log(await page.snapshot());
// 如果跳转到登录页，直接输出 "需要登录" 并 handOff
const url = await page.url();
if (url.includes("login") || url.includes("signin")) {
  console.log("需要登录，请用户在浏览器中登录 FastMoss");
  await task.handOff();
}
```

**运行后**：
- 如果看到登录页，调用 `task.handOff()`，提示用户在浏览器里登录，并告知"登录完成后告诉我继续"。
- 如果看到榜单页，核对筛选条件是否正确（国家=越南、类目=美妆个护、时间=用户确认的日期），截图告知用户，然后进入 round-02。

---

### round-02.mjs — 进入一家店铺，导出达人

> 每家店铺执行一次此脚本。`SHOP_RANK` 取本次任务确认的当前排名；示例数值不能代替用户确认。

```js
// 目标：导出排名第 SHOP_RANK 的店铺的带货达人 xlsx
const SPACE_ID = 7; // 替换为 round-01 输出的 taskSpaceId
const SHOP_RANK = 2; // 当前处理的店铺排名
const SAVE_DIR = "D:/达人数据"; // 用户指定的保存目录（正斜杠）

const entry = (await listTaskSpaces()).find(s => s.id === SPACE_ID);
const task = entry.ownership === "agentDelegatedToUser"
  ? await takeOverTaskSpace(SPACE_ID)
  : await taskSpace(SPACE_ID);
const page = (await task.pages())[0]
  ?? await task.adopt((await task.tabs())[0].page);

// 1. 在榜单页找到第 SHOP_RANK 名店铺，点进去
// 榜单每页10家，计算在第几页
const pageNum = Math.ceil(SHOP_RANK / 10);
const posInPage = ((SHOP_RANK - 1) % 10) + 1;

const listUrl = `https://www.fastmoss.com/zh/shop-marketing/tiktok?region=VN&l1_cid=14&page=${pageNum}&pagesize=10`;
await page.goto(listUrl, { timeout: 30_000 });
await page.waitForLoadState("networkidle", { timeout: 20_000 });

// 获取第 posInPage 个店铺条目并点击
const snap = await page.snapshot();
console.log("榜单快照:", snap.slice(0, 2000));

// 点击第 posInPage 个店铺（通过排名序号定位）
// 注意：先截图确认页面结构，再决定选择器
const screenshot = await page.screenshot();
console.log({ screenshot_before_click: screenshot });
```

> ⚠️ **动态选择器说明**：FastMoss 的 DOM 结构可能随版本变化。运行 round-02 时先用 `snapshot()` 或 `screenshot()` 观察实际页面结构，再确定点击目标的选择器。不要硬编码选择器，每轮根据快照决定。

---

### round-03.mjs — 在店铺内完成导出

以下是操作示意，不可原样重放。先读取当前版本的 ego-browser skill；同页存在多个近28天和数据导出按钮，须根据实际快照限定到达人分析区块。页数输入控件也以实际页面为准。

```js
// 目标：在已进入的店铺页面，完成"达人分析 → 近28天 → 数据导出 → 基本信息导出 1-60页 → 下载"
const SPACE_ID = 7; // 替换为实际 spaceId
const SHOP_NAME = "Hasaki Vietnam Official"; // 当前处理的店铺名，用于文件命名
const SAVE_DIR = "D:/达人数据"; // 用户指定保存目录

const { promises: fs } = await import("node:fs");
await fs.mkdir(SAVE_DIR, { recursive: true });

const entry = (await listTaskSpaces()).find(s => s.id === SPACE_ID);
const task = entry.ownership === "agentDelegatedToUser"
  ? await takeOverTaskSpace(SPACE_ID)
  : await taskSpace(SPACE_ID);
const page = (await task.pages())[0]
  ?? await task.adopt((await task.tabs())[0].page);

// 2. 点击"达人分析"标签
await page.click("text=达人分析", { label: "点击达人分析标签" });
await page.waitForLoadState("networkidle", { timeout: 15_000 });

// 3. 时间选择"近 28 天"
await page.click("text=近 28 天", { label: "选择近28天" });
await page.waitForTimeout(1500);

// 4. 点"数据导出"按钮
await page.click("text=数据导出", { label: "打开数据导出弹窗" });
await page.click("text=基本信息导出", { label: "选基本信息导出" });
await page.waitForSelector("text=本月导出次数使用情况", { timeout: 10_000 });

// 5. 读取额度信息（截图确认）
const quotaScreenshot = await page.screenshot();
console.log({ quota_screenshot: quotaScreenshot });
const quotaSnap = await page.snapshot();
console.log("额度弹窗:", quotaSnap);
// 人工确认：从快照里读取"剩余X次"，输出给用户

// 7. 填写页数范围 1-60
// 先找到起始页和结束页输入框（根据实际快照确定选择器）
const exportSnap = await page.snapshot();
console.log("导出设置弹窗:", exportSnap);
// 示例：填写起始页
await page.fill("input[placeholder*='起始']", "1");
await page.fill("input[placeholder*='结束']", "60");

// 8-10. 按下文“下载与真实文件格式”完成导出、保存和额度记录。
// 点击前监听新标签页和下载；实际 API 以当前 ego-browser skill/help 为准。
// 不假定下载发生在旧店铺页，也不假定下载对象与 Playwright 接口相同。
```

---

## 下载与真实文件格式

- 最终导出按钮只点击一次。点击前监听下载和新标签页事件；FastMoss 可能打开独立导出页并在那里自动下载。接到新页后检查该页状态，不要只在旧店铺页等待成功提示。若有现成下载入口，只下载已生成的文件，不重新申请导出、不刷新成功页。
- 无扩展名的 UUID 下载文件不一定格式有误。从本次下载事件或下载记录取得对应文件路径及建议文件名，不猜测其他任务的缓存文件。检查非零字节数、ZIP 完整性、[Content_Types].xml、xl/workbook.xml，并用表格读取工具完整解析；仅有 PK 文件头不足以确认为 XLSX。
- 确认为 XLSX 后，按原字节复制成带 .xlsx 后缀的规范文件，检查副本与原文件字节数及 SHA-256 一致，无需用 WPS 转换。读取库拒绝无后缀时，可通过二进制流或 BytesIO 读取并明确指定引擎。HTML 登录页、错误页或其他格式不能仅改后缀冒充 XLSX。
- 建立本次任务文件清单，登记店铺排名、名称、ID、榜单日期、统计周期、页数、下载原路径、建议文件名、规范副本路径、字节数、哈希、核对结果和实际导出前后额度。重名时使用排名或店铺 ID 区分，不覆盖不同文件。额度尚未读取时标记待核实，不用推算值冒充实测。
- 下载超时或状态不明时，先检查本次新导出页、当前下载记录和已登记缓存文件；若有现成文件，直接核对保存。仍不能确认时停止报告，不刷新、不重导。页面标签、选择器和缓存目录根据本次实际环境获取。

---

## 异常处理规则

以下情况按表中规则处理；达人国家差异与符合上述条件的空昵称只作记录，不属于异常。真正的异常须立即停止并报告用户，不得自行重导：

| 异常情况 | 处理方式 |
|---------|---------|
| 页面要求登录或验证码 | `task.handOff()`，提示用户手动处理，不要猜密码 |
| 达人国家与榜单国家不同 | 记录国家分布和差异明细，保留全部行并继续；不暂停、不重导、不再请求确认 |
| 额度弹窗显示剩余次数与预期不符 | 截图，停止，报用户，等确认 |
| 导出等待超时或下载状态不明 | 按“下载与真实文件格式”先确认现有导出页与文件；仍不能确认时停止报告，**不刷新、不重导** |
| 下载后文件大小为 0 或无法写入 | 报告路径和错误，不重导 |
| 某店铺达人不足 300 位 | 照实记录实际行数，继续下一家，汇总时注明 |
| 页面打不开或按钮点不动 | 截图，记录报错原文，`handOff()`，等用户确认 |
| 达人昵称为空，但 ID 和两个主页/详情链接完整 | 保留原值并记录，继续下一家；不暂停、不重导、不再请求确认 |
| 核对不通过 | 停止报告，不连续重导 |

**三条铁律（写在每次操作前提示用户）：**
1. 本次任务已导出的店铺及用户指定跳过的店铺不重导
2. 导出按钮点击后立即等下载，**不刷新导出成功页**
3. 任何异常先停下报 JY，不擅自重导

---

## 核对步骤（每店 xlsx 收到后）

导出并保存成功后，用 Python 对 xlsx 进行自动核对：

```python
import pandas as pd

EXPECTED_COLS = [
    "达人昵称", "达人ID", "达人分类", "国家",
    "达人TikTok主页链接", "达人FastMoss详情页链接",
    "粉丝数", "[天]带货销量", "[天]带货销售额",
    "直播GPM", "视频GPM", "此店铺商品数"
]

def check_xlsx(path, shop_name):
    from io import BytesIO
    from pathlib import Path
    df = pd.read_excel(BytesIO(Path(path).read_bytes()), sheet_name="FastMoss",
                       engine="openpyxl", dtype={"达人ID": str})
    results = {}
    # 行数
    results["行数"] = len(df)
    results["行数通过"] = len(df) == 300
    # 列数与列名（允许实际列名与预期有差异，记录差异）
    results["列数"] = len(df.columns)
    results["缺少的列"] = [c for c in EXPECTED_COLS if c not in df.columns]
    results["多余的列"] = [c for c in df.columns if c not in EXPECTED_COLS]
    # 达人ID去重
    results["达人ID重复数"] = df["达人ID"].duplicated().sum() if "达人ID" in df.columns else "列不存在"
    # 国家
    if "国家" in df.columns:
        non_vn = df[df["国家"] != "VN"]
        results["非VN国家行数"] = len(non_vn)
        results["国家分布"] = df["国家"].value_counts(dropna=False).to_dict()
    # 空值
    blank = df.isna() | df.astype(str).apply(lambda col: col.str.strip().eq(""))
    results["空单元格总数"] = int(blank.sum().sum())
    required = ["达人ID", "达人TikTok主页链接", "达人FastMoss详情页链接"]
    accepted = (blank["达人昵称"] & ~blank[required].any(axis=1)
                if all(c in df.columns for c in ["达人昵称", *required])
                else pd.Series(False, index=df.index))
    results["可接受空昵称行数"] = int(accepted.sum())
    results["阻断空值数"] = int(blank.sum().sum() - accepted.sum())
    # 按导出时实际选择的排序核对，不假定第1行为官方账号
    if "[天]带货销量" in df.columns:
        is_sorted = df["[天]带货销量"].is_monotonic_decreasing
        results["按销量降序"] = is_sorted
    print(f"\n=== {shop_name} 核对结果 ===")
    for k, v in results.items():
        print(f"  {k}: {v}")
    all_pass = (
        results.get("行数通过") and
        len(results.get("缺少的列", [])) == 0 and
        results.get("达人ID重复数") == 0 and
        results.get("阻断空值数") == 0
    )
    print(f"  → {'✅ 通过' if all_pass else '❌ 不通过，停止并报JY'}")
    return all_pass
```

---

## 汇总总表

只读取本次任务清单中已保存、已核对的单店文件，不用整个下载目录或保存目录的通配符合并，避免混入历史文件、重复副本及已有汇总表。

最终交付一个合并工作簿，至少保留：

- **去重达人**：按非空达人 ID 去重，汇集每位达人全部来源店铺名称、ID、排名及店铺数，保留 TikTok 和 FastMoss 链接。不同店铺的销售指标不随意取第一条或直接相加。
- **店铺达人明细**：保留各店铺导出数据的全部原始列和值，另加来源店铺排名、名称、ID、榜单日期、统计周期和来源文件名。跨店出现同一达人是正常合作关系，不能在此明细表中全局去重。只排除已证实重复导入的同一源文件。
- **导出与核对记录**：记录实际店铺数、每店条数、国家分布/差异记录、字段异常、导出前后额度和输入文件哈希。

删除单店文件前，重新打开最终保存的工作簿，核对源文件数量、原始明细总条数、去重后人数、全部来源店铺、关键链接和原始字段，保留已核实的例外说明。总表无法读取、漏店漏行、关键字段丢失或核对尚未完成时，不得清理源文件。

---

## 合并验证后的中间文件清理

这是默认收尾流程；用户要求保留原文件或截图时，以用户要求为准。路径从当前任务清单和运行环境获取，不写死用户名、盘符、某个下载 UUID 或截图路径。

1. **登记清理对象**：收集过程中登记本次下载原件、规范命名的单店副本、重复副本、任务生成的页面截图、看图临时副本和图片预览文件的绝对路径及用途。只清理确认属于本次任务的文件。
2. **先合并验证**：最终总表已保存、可重新打开，并通过上述内容与来源核对后才清理。未合并、导出中断或异常未解决时，保留恢复任务所需的文件。
3. **精确删除**：清理已完整纳入总表的单店原件、对应浏览器下载缓存和重复副本，以及本任务生成的临时截图、看图副本和预览。不删除最终工作簿、必要摘要、简短台账、用户提供的原始素材及其他任务文件。
4. **核实路径边界**：删除前解析绝对路径，确认对象位于本任务目录或已登记的对应下载缓存位置，并排除需保留项。不得递归清空共享下载目录，也不能仅按扩展名、日期、UUID 外观或关键词批量删除。Windows 使用原生 PowerShell 的 Remove-Item -LiteralPath 等精确文件操作，不拼接跨 shell 删除命令。
5. **报告清理结果**：删除后确认最终工作簿仍存在且可读；用简短文字记录已清理数量、未删除项及原因，代替逐店截图。删除失败时报告具体文件，不扩大删除范围。

清理不消耗 FastMoss 导出额度，不重新申请导出。不清除浏览器全局历史、登录状态或系统访问记录；删除本地临时图片也不会删除已发送的聊天附件或工具消息，不能声称聊天看图记录已经抹去。

---

## 交付物

- 已核对的最终合并 xlsx，含去重达人及店铺达人明细，可追溯各店铺来源。
- 简短导出、额度、核对及清理记录，可放在最终工作簿中。
- 单店文件、无扩展名缓存副本和临时截图为过程文件，合并验证完成后默认清理；用户要求保留时列明保留位置。

---

## 额度管理记录表

每次导出后更新；下表仅为字段示例，不能作为其他任务的历史额度或已导出证据：

| 店铺排名 | 店铺名 | 导出前剩余 | 导出后剩余 | 消耗次数 | 文件名 |
|---------|-------|-----------|-----------|---------|-------|
| 1 | COLORKEY（已导） | 99 | 99 | 0 | COLORKEY_... |
| 2 | Hasaki Vietnam Official | 99 | 98 | 1 | Hasaki_... |
| 3 | （待导） | - | - | - | - |
