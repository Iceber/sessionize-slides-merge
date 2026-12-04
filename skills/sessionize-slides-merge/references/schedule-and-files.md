# 日程与文件

每个活动使用独立工作目录。首次处理活动时先向用户索取 Sessionize Sessions API 地址。地址一般为 `https://sessionize.com/api/v2/<EVENT_ID>/view/Sessions`。使用 `configure --api URL` 可先记录地址而不改动日程；成功 fetch 后也会把地址写入 `.sessionize-slides/config.json`，后续 fetch 可从中读取。用户提供新地址时更新配置。

`fetch --api URL` 读取 Sessionize Sessions 分组数组，仅保留有起止时间的已排期条目。endpoint 必须返回 sessions、日程字段以及讲稿上传问题的自定义字段。演讲还须有论坛，服务条目可以无论坛，表示同日各论坛共用。若有多项文件上传题，用 `--question` 指定题目 ID 或完整题名。fetch 校验成功后整体替换 `sessions.json`。

本地 sessions.json 也是一个数组。最小示例：

```json
[
  {"id":"101","room":"Forum A","title":"Welcome","start":"2026-05-20T09:00","end":"2026-05-20T10:00","source":"materials/welcome.pptx"},
  {"id":"102","room":null,"title":"Coffee Break","start":"2026-05-20T10:00","end":"2026-05-20T10:15","kind":"service"}
]
```

以下路径中的日期层仅用于多日活动。按整份日程条目的当地开始日期判断，再应用论坛筛选。单日活动直接使用论坛目录。

- `kind` 默认为 `talk`。`source` 可为工作区相对路径、HTTP(S) 链接或 null；未提交的演讲会在 download 时生成 `<论坛>/[日期/]HHMM-[MISSING-SLIDES] 标题.txt`。每个论坛内可用 `id` 标识议题，无 ID 时用论坛、时间和标题识别。
- `start` 和 `end` 为 ISO 日期时间。无偏移的时间按活动当地时间解释；有偏移时默认保留原时间的钟面值，若需换算，在子命令前加 `--timezone Asia/Shanghai` 等 IANA 时区。fetch 将换算结果存为活动当地时间。
- 每项可用 `period` 显式指定 `AM` 或 `PM`。默认按开始时间、当地 12:00 分界，使用 `merge --split-at 13:00` 可调整。处于上午议题结束与下午议题开始之间的午休服务默认归上午。只有含演讲的场次会生成放映稿。
- 同一论坛同一天，议题的 HHMM 和规范化标题应能唯一命名讲稿。发生目录或文件名冲突时会报告。论坛名、服务名和标题中的文件名保留字符会转换为下划线。
- 首页使用 `Opening.pptx` 或 `首页.pptx`，加在所有放映稿开头。上午场末尾使用 `Lunch.pptx` 或 `午休.pptx`，下午场末尾使用 `结束.pptx` 或 `Closing.pptx`。其它服务按日程位置查找 `<服务名称>.pptx`。重复的服务带开始时间分别入节；同一场次边界已有同用途服务时只加入一次。
- 每个位置先查论坛目录，再查活动根目录。匹配不区分英文大小写，中英文别名等价。论坛目录中非空的匹配 PPTX 会覆盖公共素材。零字节同名文件可以无后缀，也可用任意后缀，例如 `Lunch`、`午休.skip`、`Lunch.pptx`。它会阻止回退。根目录无素材或只有空文件时略过该位置。一个目录有多个候选时报告冲突并列出路径。
- download 把远程稿件存为 `<论坛>/[日期/]HHMM-标题.<扩展名>`。重跑时检查 URL 和本地哈希；下载失败不会覆盖旧文件。merge 要求远程稿有匹配的下载记录，本地稿直接读取。目录布局变化后，merge 可直接复用另一布局中 URL 和哈希匹配的文件。download 会将其复制到当前布局。旧版中文字段的 sessions.json 可直接使用；同 URL、同哈希的旧版平铺文件可通过 .downloads.json 复用。旧日程里被过滤的服务需重新同步或补入。过期讲稿仅报告，由组织者决定如何处置。
