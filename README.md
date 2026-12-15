# 教育数据隐私价值认知调查（网页版）

**在线地址**：https://wangzezhaooo-vplp-survey-app-gyqfoj.streamlit.app/
**管理密码**：vplp-8k3qn（在 Streamlit Cloud → 应用 → Settings → Secrets 里改）
**代码仓库**：https://github.com/wangzezhaooo/vplp-survey

由本地 tkinter 版问卷（`7多级价格表.py`）逐页改写而成，逻辑与原版一致：

| 环节 | 内容 |
| --- | --- |
| 1 | 知情同意 + 人口统计（性别/年龄段/学历/收入） |
| 2 | 注意事项 |
| 3 | 7 组决策任务：现金风险1 → 个人基础数据 → 现金风险2 → 奖惩数据 → 现金风险3 → 学生管理数据 → 学习数据 |
| 4 | 每组提交后随机抽一行结算，累计实验币按 **500:1** 折算 |
| 5 | 结束页保存数据并生成被试编号 |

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

## 关于风险系数 r 的修正说明

原桌面版 `calc_r` 在 |r| 较大时 `x^(1-r)` 会下溢为 0，使目标函数在远处恒等于 0 并被误判为根，导致**极端选择的人 r 会被错算（返回 25.0 这类边界值）**。网页版改为「符号扫描定区间 + 区间内二分」，数学形式与原算法等价。

**已用历史数据验证**：拿 2026-11-05 那批 405 份数据（`analysis_data.csv`，含 ce5/ce7/ce9 与 r1/r2/r3）复算，网页版算法对 405 人三个 r **逐个完全一致（最大误差 0.0000，相关系数 1.000000）**，VPLP 四列同样完全一致（有效样本 mean|diff| = 0.00）。所以网页版与当年出论文数据的算法是同一套，可以放心与旧数据合并。

r 的可识别区间取 `R_MIN, R_MAX = -60.0, 60.0`（历史真实取值在 -12.28 ~ 32.19，留足余量；只做兜底，不改变正常取值）。
