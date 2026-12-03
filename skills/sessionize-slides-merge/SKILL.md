---
name: sessionize-slides-merge
description: 按会议日程收集讲者的 PPTX/PDF，按论坛、日期和上午/下午场合并为带节的现场放映稿。适用于同步 Sessionize Sessions、整理本地会议日程、处理缺稿，以及用论坛专属文件覆盖或跳过公共串场页。
---

# 会议放映稿

运行环境为 Python 3.11+，可用 `uv run` 安装脚本声明的依赖。同步 Sessionize 或下载远程讲稿时需要网络。

活动目录与本 skill 可分别存放。开始整理活动时，先确认 Sessionize Sessions API 地址。若活动目录已有 `.sessionize-slides/config.json`，复用其中已保存的地址；否则先请用户提供，并用 `configure --api` 将其记录到活动目录。成功同步日程后 fetch 也会更新配置，后续同步可复用。不要臆测或替用户选择活动 API。

Sessionize 地址通常形如 `https://sessionize.com/api/v2/<EVENT_ID>/view/Sessions`。例如 `https://sessionize.com/api/v2/ta8mh7lz/view/Sessions`。请确认该 endpoint 已启用 sessions、schedule 以及讲稿文件上传问题对应的自定义字段。响应中的 `questionAnswers` 应包含文件上传答案，问题类型为 `File_upload`，答案为讲稿下载链接。若有多个文件上传问题，先让用户指出哪个是 PPT。

了解 API 与上传字段后，按用户提供的数据选择工作流。存在本地日程时可直接读取 `sessions.json`，但开始活动处理前仍需先收集并记录该活动的 Sessionize API 地址。讲稿都是本地文件时可直接合并。需要整理缺稿占位时先执行 download。

- 按 [工作流说明](references/workflow.md) 选择步骤，处理部分论坛时保留其跳过状态。
- 日程字段、时区、场次和串场文件查找规则见 [日程与文件](references/schedule-and-files.md)。
- 候选发布、验收失败和现场复核的说明见 [合并验收](references/merge-verification.md)。
- 向用户汇报实际运行结果，包括发布或跳过的放映稿、缺稿、下载或验收失败、旧文件提示，以及串场覆盖或跳过情况。不要把失败场次的旧产物汇报为本次成功。
