# sessionize-slides-merge skill

[English](README.md) · [示例目录](#示例目录)

根据 Sessionize 或本地日程，把讲者的 PPTX、PDF 和串场页合并成现场放映稿。输出单位是 **日期 × 论坛 × 上午或下午场**。同一论坛连续办两天活动，会按天分别出稿。

### 快速上手

将完整的 [skill 目录](skills/sessionize-slides-merge/) 复制到 agent 的 skills 目录，然后告诉 agent 要处理哪个活动目录。首次使用时提供该活动的 Sessionize Sessions API 地址，agent 会用 `configure` 保存它，后续可复用。

完整流程依次执行以下三步。你可以指定只做其中一步，也可以指定从哪一步开始、做到哪一步为止。

| 步骤 | 作用 | 直接从这里开始的条件 |
|---|---|---|
| 1. 同步日程（`fetch`） | 从 Sessionize 更新活动目录中的 `sessions.json` | 已提供或保存活动 API 地址 |
| 2. 收集讲稿（`download`） | 下载远程讲稿，检查本地文件，为未交稿议题生成占位 | 已有本次要使用的 `sessions.json` |
| 3. 合并放映稿（`merge`） | 按日期、论坛和上下午场生成并验收 PPTX | 已有日程。本地讲稿可读取，远程讲稿已下载且有匹配的缓存记录 |

**可以直接对 agent 说：**

- “只同步最新日程，写好 `sessions.json` 就停。” → 只执行 `fetch`。
- “按现有日程收集讲稿，列出还没交稿的议题就停。” → 只执行 `download`。
- “沿用这份日程，从下载讲稿开始，一直做到生成放映稿。” → 依次执行 `download`、`merge`。
- “讲稿都在本地，我只换了公共首页，请重新合并。” → 只执行 `merge`，检查每个场次并重建受影响的放映稿。

### 为自己的活动准备日程和讲稿

开始处理活动前，先向组织者索取该活动的 Sessionize Sessions API 地址。首次使用时，运行 `configure --api` 将用户提供的地址记录到活动目录的 `.sessionize-slides/config.json`，此操作不会改动日程。后续同步沿用已记录的地址；组织者提供新地址时再更新。如果活动已有本地日程，也先收集并记录该 API 地址作为活动来源，再根据本地日程继续处理。

Sessionize 接口地址通常如下：

```text
https://sessionize.com/api/v2/<EVENT_ID>/view/Sessions
```

例如本工作流使用过的 KCD 地址是 [https://sessionize.com/api/v2/ta8mh7lz/view/Sessions](https://sessionize.com/api/v2/ta8mh7lz/view/Sessions)。endpoint 创建和字段设置可参考 [Sessionize API 说明](https://sessionize.com/playbook/api)。每场活动都有自己的 endpoint ID。接口需要启用议程以及演讲议题中用于上传讲稿的自定义字段。已排期议题的返回数据应包含类似下面的文件上传答案：

```json
{
  "questionType": "File_upload",
  "question": "Upload your presentation slides",
  "answer": "https://sessionize.com/download/example~slides.pptx"
}
```

`answer` 是讲稿的下载地址。如果活动表单有多个文件上传问题，先确认哪个问题对应演讲稿。工作流会把选中的地址写入 `sessions.json`，并把已提交的文件下载到活动目录。未提交项会生成英文 `[MISSING-SLIDES]` 标记。如果已有本地 `sessions.json`，则从中读取讲题来源。讲稿来源可以是相对活动目录的文件路径、远程 URL，或表示缺稿的 `null`。串场项使用 `"kind": "service"`，当天所有论坛共用的串场将 `"room": null`。可参考[完整示例日程](examples/two-forum-event/sessions.json)。

API 地址保存在 `.sessionize-slides/config.json`，日程保存在 `sessions.json`，单日活动的下载稿件和缺稿占位直接放在 `<论坛>/`，放映稿直接写入 `merged/`。多日活动分别使用 `<论坛>/<日期>/` 和 `merged/<日期>/`。[Skill 工作流参考](skills/sessionize-slides-merge/references/workflow.md)详细说明重试、跳过论坛、保留旧文件和完成汇报。

### 一份放映稿如何合并

1. **分场。** 先按活动当地日期和论坛分组，再按开始时间划分上午和下午。默认从 12:00 起算下午；`merge --split-at 13:00` 可调整分界，单条日程的 `"period": "AM"` 或 `"PM"` 优先。仅含串场的场次不出稿。若接口返回带时区偏移的时间，可在 `fetch` 前加 `--timezone Asia/Shanghai` 转为活动当地时间。
2. **排节。** 先加入首页，再按时间交替加入演讲和 Service Session，最后为上午场加午休、为下午场加结束页。同一服务出现两次就插入两次。若日程末条已是该场对应的午休或结束服务，末尾只加一次。
3. **逐个位置找素材。** 先查论坛目录，再查活动根目录。论坛目录中的非空 PPTX 覆盖公共版本；零字节同名文件会跳过该位置，后缀任意，也可无后缀。例如 `Forum A/Lunch.skip` 可以跳过公共的 `午休.pptx`。英文名匹配忽略大小写。同一层有多个候选会报告冲突；两层都无素材则略过。
4. **生成并验收。** 每份讲稿成为一个 PowerPoint 节。PPTX 保留原生对象；PDF 按 300 DPI 逐页转为图片。输出采用最常见的源页面尺寸，其余页面等比缩放并居中。候选稿通过节序、源内容和资源关系校验后才替换正式文件。

| 串场位置 | 自动识别的文件名 |
|---|---|
| 每场开头 | `首页.pptx`、`Opening.pptx` |
| 日程中的服务 | `<Service Name>.pptx`，如 `Coffee Break.pptx` |
| 上午场末尾 | `午休.pptx`、`Lunch.pptx` |
| 下午场末尾 | `结束.pptx` 或 `Closing.pptx` |


### 缺稿、重跑和现场复核

- 讲者尚未交稿时，`download` 生成 `HHMM-[MISSING-SLIDES] 标题.txt`，合并时报告并略过该议题。已指定的讲稿找不到、已损坏或无法通过验收时，该场发布失败，旧稿保留，其它场次继续处理。
- 更换素材、修改日程或新增空文件后，重新运行 `merge`。节序、源路径、输入和输出哈希以及验收策略均匹配时，日志显示 `[unchanged]`。用 `merge --all` 强制重新验收；`download` 和 `merge` 均支持重复指定 `--skip-room "Forum A"`。
- 正式稿位于 `merged/` 下。验收记录保存在 `.sessionize-slides/verified/`。在现场播放设备上按日志中的复核页码检查字体、图表、动画和媒体。[合并验收说明](skills/sessionize-slides-merge/references/merge-verification.md)

<a id="example-workspace"></a>

## 示例目录

双论坛示例运行 `download` 和 `merge` 后的活动目录。 / The example event directory after running both commands.

```text
event/
├── sessions.json
├── Opening.pptx
├── 午休.pptx
├── Coffee Break.pptx
├── 结束.pptx
├── materials/
│   ├── Welcome.pptx
│   └── Workshop.pdf
├── Forum A/
│   ├── 首页.pptx
│   ├── Coffee Break.skip                 # 0 bytes
│   └── 2026-05-20/
│       └── 1000-[MISSING-SLIDES] Panel.txt
├── merged/
│   ├── 2026-05-20/
│   │   ├── Forum A-AM.pptx
│   │   ├── Forum A-PM.pptx
│   │   └── Forum B-PM.pptx
│   └── 2026-05-21/
│       └── Forum A-AM.pptx
└── .sessionize-slides/
    ├── config.json                       # 已保存的 Sessionize API 地址
    └── verified/                         # 验收记录
```

## 命令行用法

将 `event` 设为活动目录，并将 `script` 设为本仓库中的 skill 脚本路径。首次 fetch 需要组织者提供 API 地址，成功读取后会保存。后续 fetch 会复用已保存的地址。接口有多个文件上传字段时，用 `--question` 指定讲稿字段。

```sh
uv run "$script" --workspace "$event" configure --api "$SESSIONS_API"
uv run "$script" --workspace "$event" fetch
uv run "$script" --workspace "$event" download
uv run "$script" --workspace "$event" merge
```

已有本地日程时，从 `download` 或 `merge` 开始。两者都支持重复指定 `--skip-room "Forum A"`。用 `merge --split-at 13:00` 调整默认上午下午分界，用 `merge --all` 强制验收。

### 运行双论坛示例

在仓库根目录运行，需要 Python 3.11+ 和 uv。首次运行会安装依赖，之后可离线使用示例自带的日程和讲稿。

```sh
script="$PWD/skills/sessionize-slides-merge/scripts/sessionize_slides.py"
event=$(mktemp -d)
cp -R examples/two-forum-event/. "$event/"
uv run "$script" --workspace "$event" download
uv run "$script" --workspace "$event" merge
ls -R "$event/merged"
```

这会生成四份 PPTX。打开 5 月 20 日两份下午稿即可看到论坛覆盖规则的效果：Forum A 使用自己的首页并跳过两场茶歇；Forum B 使用公共首页，14:00 和 15:00 的茶歇各占一节。[示例目录树](#示例目录)

## 开发验证

在仓库根目录运行。三项真实稿件测试在当前目录有 KCD 样本时执行。

```sh
uv run --with 'python-pptx==1.0.2' --with 'pymupdf>=1.26,<2' --with 'filelock>=3.13,<4' python -m unittest discover -s tests
skills-ref validate skills/sessionize-slides-merge
```
