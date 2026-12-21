# 教育数据隐私价值认知调查（网页版）

**在线地址**：https://wangzezhaooo-vplp-survey-app-gyqfoj.streamlit.app/
**管理密码**：vplp-8k3qn（在 Streamlit Cloud → 应用 → Settings → Secrets 里改）
**代码仓库**：https://github.com/wangzezhaooo/vplp-survey
**云端数据库**：已接通 Supabase（项目 evbnpeticxgrphwgrexx，表 `responses`，与服务器 CSV 同时写入）
  查看/导出数据：Supabase 控制台 → Table Editor → `responses` → 右上角导出 CSV

由本地 tkinter 版问卷（`7多级价格表.py`）逐页改写而成，逻辑与原版一致：

| 环节 | 内容 |
| --- | --- |
| 1 | 知情同意 + 人口统计（性别/年龄段/学历/收入） |
| 2 | 注意事项 |
| 3 | **操作教学**：文字说明 + 7 行彩色示例表（第 4 行为绿色"转变点"），讲清"点一行 = 该行及以上选 A、以下选 B" |
| 4 | **练习**：虚拟表格（100/90/…/40，B=获得 100 元、25% 概率损失 50 元），可点行或下拉，点"检查我的选择"给反馈，不计分 |
| 5 | 7 组决策任务：现金风险1 → 个人基础数据 → 现金风险2 → 奖惩数据 → 现金风险3 → 学生管理数据 → 学习数据（每组都是"表格点选 + 下方下拉框常显"双通道，手机端也能填） |
| 6 | 每组提交后随机抽一行结算，累计实验币按 **500:1** 折算 |
| 7 | 结束页保存数据并生成被试编号 |

## 如何把本地改动同步到线上

线上应用自动读取 GitHub 仓库 `main` 分支的 `app.py`，推一次提交就会自动重建。

- 常规做法：`https://github.com/wangzezhaooo/vplp-survey/edit/main/app.py` 直接粘贴整份文件后提交。
- 备用通道：仓库里的 `.github/workflows/sync_app.yml` 会从固定的下载地址拉取 `app.py` 并自动提交（仅在它自己被修改时触发）。换新版代码时把里面那行 `https://aka.doubaocdn.com/...` 换成新的分享链接即可。

## 数据保存在哪里

1. **服务器本地 CSV**：`data/web_edu_privacy_survey.csv`（容器重启会丢，需要定期下载）
2. **研究者管理页（推荐日常使用）**：左侧边栏 → 输入管理密码 → 查看份数、预览、**一键下载全部数据（CSV / Excel）** 到自己电脑
3. **在线数据库（可选，永久保存）**：配置 Supabase 或 Google 表格后，每份答卷会同时写入，不会因重启丢失

### 管理密码

在 Streamlit Cloud 的 **Settings → Secrets** 里设置：

```toml
[admin]
password = "你的密码"
```

未设置时默认密码是 `vplp2026`，**部署后请务必改掉**。

### 可选：Supabase（免费、永久、可在线看数据）

1. 在 https://supabase.com 建一个项目
2. SQL Editor 里建表（列名与 CSV 一致，全部 text 即可，或直接建宽表）：

```sql
create table responses (
  "时间" text, "被试编号" text, "性别" text, "年龄段" text, "学历" text, "收入" text,
  "现金风险1_转换行" text, "现金风险2_转换行" text, "现金风险3_转换行" text,
  "个人基础数据_隐私转换行" text, "奖惩数据_隐私转换行" text,
  "学生管理数据_隐私转换行" text, "学习数据_隐私转换行" text,
  "累计结算金额（实验币）" text, "折算实际支付（元）" text,
  "现金风险1_r" text, "现金风险2_r" text, "现金风险3_r" text,
  "个人基础数据_VPLP" text, "奖惩数据_VPLP" text, "学生管理数据_VPLP" text, "学习数据_VPLP" text,
  "结算明细" text
);
```

3. 在 Secrets 里加：

```toml
[supabase]
url = "https://xxxx.supabase.co"
key = "你的 anon key"
table = "responses"
```

### 可选：Google 表格（Apps Script，无需装库）

1. 新建 Google 表格 → 扩展程序 → Apps Script，粘贴：

```javascript
function doPost(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var data = JSON.parse(e.postData.contents);
  if (sheet.getLastRow() === 0) sheet.appendRow(Object.keys(data));
  sheet.appendRow(Object.values(data));
  return ContentService.createTextOutput('ok');
}
```

2. 部署 → 新部署 → 类型「网页应用」→ 执行身份「我」→ 访问权限「任何人」→ 复制网址
3. Secrets 里加：

```toml
[gsheet]
webhook_url = "https://script.google.com/macros/s/xxxx/exec"
```

## 本机运行

双击 `本地运行.bat`（自动装依赖并打开 http://localhost:8501），数据直接写在本机 `data/` 目录。

## 关于风险系数 r 与 VPLP 的计算口径（2026-12-21 更新）

问卷内的 r / VPLP 已**完全按离线 Excel 后处理脚本的口径**重写（`crra_u / solve_r / vplp_value / compute_r / compute_vplp`），全部改用 `Decimal`（精度 260 位），不再用 float。

| 项目 | 规则 |
| --- | --- |
| 等价点的定义 | **「第一行愿意选风险方案B」那一行的安全金额**（firstB 口径，与原 tkinter 程序、离线 Excel 脚本一致）：该行以上视为 A，该行及以下视为 B |
| 转换行入库存值 | **0-based 行号**，与表格「行号」列、原 tkinter 程序、历史 CSV 完全同构（第 1 行记 0）；即该值就是 `cash_list` 的下标 |
| r 的方程 | \(0.75u(H)+0.25u(H/2)=u(w_0)\)，\(u\) 为 CRRA 效用，r=1 走 ln 分支 |
| r 的求解 | Decimal 二分，起点 [−60, 60]，若右端仍同号则按脚本 guard 逻辑继续外扩（所以 w=355、H=700 的真值 98.7 不会被压成 60） |
| r 无有限解 | w0 = H/2（等价点落在最低档）→ flag `inf`，表里记 `∞`；w0 = H（首行就选 B）→ flag `nofind`，表里留空 |
| VPLP 的方程 | \(0.75H^{1-r}+0.25(H-\mathrm{VPLP})^{1-r}=w_0'^{1-r}\) |
| r 无有限解时 | 取极限 \(\mathrm{VPLP}=H-w_0'\) |
| 两题等价点相同 | 恒等解 \(\mathrm{VPLP}=H-H/2\)（即 L） |
| 内部解不存在（b ≤ 0） | 封顶 \(H\)，不再返回空值 |
| 标注 | 上述特殊口径写入「结算明细」末尾的「标注：」段，便于论文筛选 |

**回归验证**：3 个现金块 × 3 个隐私块的 **1595 种 (w_风险, w_隐私) 组合逐一对拍，r 与 VPLP 全部一致（0 处差异）**；脚本见 `_check_vs_user_script.py`。

与改造前的旧网页版相比，主要修正三处：① r 在 w=最低档/最高档时不再被压成 ±60，而是按 ∞ / 空 记录；② H=700、w=355 这类 r 超过 60 的真实值不再被截断；③ 原来 `calc_vplp` 在极端 r 下返回 None（数据表里表现为空单元格），现在按极限或封顶给出数值，**空单元格不再出现**。

另外新增两道防漏答校验：每组任务的转换行为必选，结束页保存前再核对 7 组是否齐全，缺组不允许写库。

### 关于「差一档」的结论（2026-12-21 补记）

点选语义本身一直是 firstB（`w = cash_list[转换行]`，且结算 `i < 转换行` 记 A），与原 tkinter 程序一致；此前看到的整一档偏差来自**行号基准**：网页表格显示 1 起、却把 0 起下标存进 `转换行`，Excel 按 1 起行号回读时整体错位一行，等价点就差一档（Q5/Q6 差 15 元、Q7/Q8 差 10 元、Q9–Q11 差 8 元）。现已统一为**表格显示行号 0 起、`转换行` 存 0 起下标**，与线下程序、历史 405 份 CSV 同构，Excel 侧直接按 `cash_list[转换行]` 取等价点即可，无需再 ±1。

