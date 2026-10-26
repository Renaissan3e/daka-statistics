# AGENTS.md — 打卡成绩统计项目规则

## 1. 项目与仓库

供英语教师使用的**本地数据处理网页**，由 Netlify 托管。主要功能：CSV 导入、班级筛选、成绩统计、日期筛选、Excel 导出、Markdown 复制。

- 远程 `origin`：https://github.com/Renaissan3e/daka-statistics（**私有**，内含学生成绩数据；不得改成公开，也不得把数据拷到别处）
- 生产分支 `main`，正式网址 https://daka-statistics.netlify.app
- Netlify 关联本仓库 `main`，**合并即自动部署**，无需手动上传；`netlify.toml` 无构建步骤，发布目录为仓库根目录 `.`
- 因此，**合并进 `main` 就等于发布上线**。

**页面本身不含任何数据。** 学生数据只在使用者自己的浏览器里：`localStorage` 存设置，IndexedDB 数据库 `dakaStats` → `session` → `current` 存导入数据。页面代码中没有 `fetch` / `XMLHttpRequest` / `sendBeacon` / WebSocket，也没有表单提交，**没有上传数据的能力**；服务器上的 `index.html` 永远是个空壳。

## 2. 部署平台设置（两个互不相干的可见性开关）

### 2.1 正式站必须保持 public

Netlify 自 2026-07-28 起，新建团队默认「项目私有」。私有项目在免费版只有 Team Owner 能看，同事打开会撞上登录墙（**HTTP 401**，跳转 `app.netlify.com/edge-access`）。

修法：**Project configuration → General → Visitor access → Project visibility**，把 Production deploys 改回 **Public**。

### 2.2 Deploy Preview 可见性

这是**另一个独立开关**，与 2.1 无关。它默认也是私有；预览链接打开后若显示 Netlify 登录页，需单独把预览可见性调成 public。免费版对 Deploy Preview 有额度限制。

## 3. 线上与本地比对

### 3.1 先排除 Netlify 注入的内容

Netlify 会在返回的 HTML 里插入**仓库中并不存在**的内容。比对线上与本地时先排除，其余**应当逐字节一致**。

**正式站**（2026-10-24 实测）：

| 注入内容 | 位置 | 说明 |
|---|---|---|
| 3 行 HTML 注释（含 `netlify.new` 链接，共 325 字符） | `<head>` 里，`<meta charset="UTF-8">` 与 `<meta name="viewport">` 之间（当前落在第 5–7 行） | 纯注释，不可见、无副作用。**文案与位置都会变**（曾是一行 `<!-- netlify.new … -->` 挂在文档最开头，后来变成 3 行「This site is hosted on Netlify…」挪进 `<head>`），所以按「含 `netlify.new` 的注释」识别，**不要按行号或首行文字去匹配** |
| `/.netlify/scripts/hud` | 文档末尾 | 「Powered by Netlify」角标脚本。已在项目设置里关闭角标，故当前**不再出现** |

按内容剥离这条注释（位置会变，别写死行号）：

```powershell
$i = $html.IndexOf('netlify.new')
$s = $html.LastIndexOf('<!--', $i); $e = $html.IndexOf('-->', $i) + 3
$stripped = $html.Remove($s, $e - $s)   # 再删掉它留下的一个空行即可逐字节比对
```

**Deploy Preview** 另有**预览专用**注入，正式站没有（2026-10-25 实测：共多 4 行，整块位于 `</html>` 之后）：

| 注入内容 | 位置 | 说明 |
|---|---|---|
| 4 行 `<div data-netlify-deploy-id="…" data-netlify-site-id="…" data-vcs="github" style="position:fixed">` | `</html>` 之后 | 预览评论工具的挂载点，**内部还包着**下面两行，整块都是预览专用 |
| 块内一行 `<!-- This div is automatically inserted by Netlify for all Deploy Preview URLs. -->` | 上面那个 div 内部 | 纯注释 |
| 块内一行 `<script async src="/.netlify/scripts/cdp"></script>` | 上面那个 div 内部 | 预览协作脚本 |

预览站控制台里的 `ERR_CONNECTION_CLOSED` 通常来自 `/.netlify/scripts/cdp`，**不是页面本身的问题**——正式站的外部脚本数为 0、控制台报错为 0。

### 3.2 行尾一律 LF

`core.autocrlf = true`，并在 `.gitattributes` 中声明 `* text=auto eol=lf`，**仓库内与工作区统一使用 LF**。

**判别口诀**：比对线上与本地时，若差异数**恰好等于文件行数**，先怀疑行尾，不要当成代码问题。旧版没有 `.gitattributes`，`git checkout` 会把 `index.html` 换成 CRLF，出现过 4,723 处差异（正好等于行数）。比对前先把本地归一化再比：

```powershell
(Get-Content index.html -Raw) -replace "`r`n", "`n"
```

## 4. 代码结构

`index.html` 是单一自包含文件，5074 行 / 1.1 MB：

| 部分 | 位置 | 体积 |
|---|---|---|
| 业务代码（网页 + 脚本） | 第 1–1656 行、第 1678–5074 行 | 约 193 KB |
| 第三方库（ExcelJS、JSZip、buffer、safe-buffer） | 第 **1657、1664、1676、1677** 四行 | 约 919 KB |

- 那 4 个巨行约占全文 83%，是压缩后的第三方库，**永远不要碰**；改业务代码时不要重新格式化全文，否则会产生无意义的巨大 diff。
- 第 1630–1654 行是 ExcelJS 的 **MIT 许可证全文与来源声明**（紧邻库区块）。**法律上必须保留**：整理注释、精简文件时不得删除或改写；库内所有 `/*!` 许可证注释同理。
- 上表行号是 2026-10-26 的快照。增删业务代码会让它们平移，**引用行号前先重新确认**（数长度大于 5000 字符的行即可）。

## 5. 修改原则

1. 动手前先检查当前代码、Git 状态和相关业务逻辑。
2. 未经用户要求，不得重构无关代码，不得删除现有功能。
3. **网页显示表格与 Excel 导出表格分别维护样式。** 修改 Excel 格式、列宽或表头时，不得擅自改变网页显示效果。
4. Excel 导出必须生成有效的 `.xlsx` 文件，并保留列宽、合并表头、颜色、统计说明和多班级导出功能。
5. 最终网页保持**单文件运行**，必要依赖内嵌在 HTML 中，不得引入必须联网加载的 JS 依赖或 CDN。
6. 不得将真实学生 CSV、成绩文件、导出文件或任何敏感数据提交到 GitHub。

## 6. 自检要求

1. 修改前确认当前分支。
2. 修改后检查代码差异、JavaScript 语法、控件引用和相关功能。
3. 用浏览器实际打开页面，确认能正常渲染、控制台无报错。
4. 涉及 Excel 导出时，应实际生成 `.xlsx` 文件并检查表头、列宽、单元格样式。
5. **未实际执行的测试必须明确标记为「未验证」，不得宣称已经通过。**
6. 不得覆盖用户未提交的修改，不得擅自重置工作区或删除文件。

## 7. 开发与发布流程

1. **开分支**：从 `main` 开 `feat/...`、`fix/...` 或 `docs/...` 分支。不得直接在 `main` 上开发（用户明确说「直接在 main 上改」时除外）。
2. **修改并自检**：见第 6 节。
3. **推分支**：提交并推送该功能分支。
4. **建 PR**：向 `main` 创建 Pull Request，Netlify 会为其生成 Deploy Preview。
5. **报告**：按下面的交付格式汇报，附 PR 地址和预览网址。
6. **等批准**：停下来等用户在对话中明确批准。**未经批准不得合并。**
7. **合并**：批准后合并 PR，**这一步由 Agent 执行**，不必让用户去 GitHub 手动点击。
8. **验证**：等 Netlify 部署完成后，打开线上正式网址确认新版本真的生效，再报告实际部署状态。**不得把代码提交成功等同于网站部署成功。**

回滚用 `git revert` / `git restore`，**禁止** `git push --force`。

### 交付格式

每次完成任务后报告：

- 修改了哪些功能和文件
- 执行了哪些检查及其结果
- 还有哪些问题**没有验证**
- Pull Request 地址和预览网址
- 是否需要用户执行合并发布

## 8. 权限红线

严禁：

- 自行合并 PR 或推送到 `main`（仅第 7.7 步用户已明确批准的情形除外）
- 强制推送、删除远程分支、覆盖远程历史
- 擅自修改仓库或部署平台的安全设置（含 2.1 / 2.2 的可见性开关）
- 把敏感数据提交到仓库

## 9. 已知易错点（改相关代码前先读）

以下各条都**从代码本身看不出来**，历史上各踩过一次。它们原本写在 `index.html` 的注释里，整理注释时移到这里集中记录。

1. **`display:grid` 会盖掉 `[hidden]`**：浏览器默认样式的 `[hidden]` 只是 `display:none`，会被网格容器的 `display:grid` 覆盖。切换显示状态的网格容器都要显式声明隐藏规则。
2. **不支持 `:has()` 的旧浏览器需要 `.on` 类兜底**（班级筛选标签）：`.on` 由 JS 同步加上，不要以为它多余而删掉。
3. **日期范围里 `from` / `to` 为 `null` 表示「不限」**（`dateRanges`）：**单边端点不要自动补成对边**，否则「从 10 月 9 日起」会被错误地收成「10 月 9 日当天」。
4. **班级名要取末段**（`guessClassName`）：ClassIn 导出文件名形如「平台_活动_机构_学期_班级名_时间戳.csv」，不能用宽松正则匹配，否则「E4」会匹配到「E4A」等，把多个班合并成同一个。
5. **列宽正好等于 9 会被丢列**（`exportExcel` 的列结构）：ExcelJS 把宽度正好为 9 视为「未自定义」并丢弃整列。宽度为 9 的列（如「平均分」列）必须补一个列级默认格式，才能被强制写进 `<cols>`，否则 Excel 打开时按默认宽度 8.43 显示。
6. **导出的右侧统计列只能各自合并自身上下两格**（导出表头合并）：一旦写成从「总天数」一路合并到最后一列，会连带吞掉「平均分」和右侧重复姓名列的表头文字。
7. **结果卡片标题行必须允许换行**（`.card-title`）：它是 flex 行，里面的按钮都是 `flex: none`。去掉 `flex-wrap: wrap` 后，窗口窄于约 420px 时按钮会撑出卡片、页面出现横向滚动，标题文字还会被压成一列（每行一个字）；标题 `<span>` 也需要 `flex: none`，否则会被压到极窄。
