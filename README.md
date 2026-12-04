# sessionize-slides-merge skill

[中文](README.zh-CN.md) · [Example workspace](#example-workspace)

Build playback-ready PowerPoint decks from a Sessionize or local schedule, speaker PPTX/PDF files, and interlude slides. Each output covers **one forum on one date for one half-day**.

### Quick start

Copy the entire [skill directory](skills/sessionize-slides-merge/) to your agent’s skills directory, then tell the agent which event workspace to use. For a new event, supply its Sessionize Sessions API URL. The agent saves it with `configure` and reuses it on later runs.

A full run follows these three steps in order. You can also ask for a single step or specify where to start and where to stop.

| Step | What it does | When you can start here |
|---|---|---|
| 1. Sync the schedule (`fetch`) | Update the workspace’s `sessions.json` from Sessionize. | You have supplied or saved the event API URL. |
| 2. Collect slides (`download`) | Download remote decks, check local files, and create placeholders for missing submissions. | The workspace contains the `sessions.json` you want to use. |
| 3. Build playback decks (`merge`) | Assemble and verify one PPTX per date, forum, and half-day. | You have the schedule. Local decks are readable, and remote decks have been downloaded with matching cache records. |

**Example requests**

- “Just sync the latest schedule. Stop once `sessions.json` is updated.” → Run `fetch` only.
- “Collect slides for the existing schedule and stop after listing the missing submissions.” → Run `download` only.
- “Use the existing schedule. Start with slide downloads and continue through building the playback decks.” → Run `download`, then `merge`.
- “The decks are already here. I replaced the shared opening slide. Please merge again.” → Run `merge` only. It checks each group and rebuilds the affected decks.

### Prepare your own event

Before processing an event, ask the organizer for its Sessionize Sessions API URL. On first use, save the supplied address in `.sessionize-slides/config.json` with `configure --api`, without changing the schedule. Reuse the saved URL for later syncs unless the organizer provides a replacement. If a local schedule is already supplied, still collect and record the API URL as the event source, then continue from that local schedule.

A Sessionize endpoint usually has this form:

```text
https://sessionize.com/api/v2/<EVENT_ID>/view/Sessions
```

For example, the KCD endpoint used with this workflow is [https://sessionize.com/api/v2/ta8mh7lz/view/Sessions](https://sessionize.com/api/v2/ta8mh7lz/view/Sessions). See [Sessionize’s API guide](https://sessionize.com/playbook/api) for endpoint setup and available fields. Each event has its own endpoint ID. The endpoint must expose the schedule and the session custom field used for slide uploads. A scheduled talk should include an upload answer similar to:

```json
{
  "questionType": "File_upload",
  "question": "Upload your presentation slides",
  "answer": "https://sessionize.com/download/example~slides.pptx"
}
```

The answer is the downloadable deck URL. If the event form contains several file upload questions, ask which one contains the presentation. The workflow stores the selected answer in `sessions.json`, then downloads submitted files into the event workspace. Missing submissions get an English `[MISSING-SLIDES]` marker. For an event that already has a local `sessions.json`, read its talk sources from that file. Local sources can be workspace-relative paths, remote URLs, or `null` for a missing deck. Mark interludes with `"kind": "service"`, and use `"room": null` for services shared by forums that day. [Complete example schedule](examples/two-forum-event/sessions.json)

The saved endpoint is stored in `.sessionize-slides/config.json`. Schedule data lives in `sessions.json`. For a single-day event, downloads and missing-slide placeholders go directly in `<forum>/` and playback decks in `merged/`. Multi-day events use `<forum>/<date>/` and `merged/<date>/`. The [Agent Skill workflow reference](skills/sessionize-slides-merge/references/workflow.md) documents retries, skipped forums, retained files, and completion reporting.

### How a deck is assembled

1. **Group the schedule.** Group entries by event-local date and forum, then by start time. PM begins at 12:00 by default. Change the cutoff with `merge --split-at 13:00`, or set `"period": "AM"` or `"PM"` on an individual entry to override it. Only periods containing talks produce a deck. To convert timestamps with UTC offsets, pass an event timezone such as `--timezone Asia/Shanghai` before the `fetch` subcommand.
2. **Order the sections.** Start with the opening, interleave talks and services in chronological order, then append lunch for AM or the closing for PM. A recurring service appears at each scheduled occurrence. A matching lunch or closing service at the end of the schedule contributes one final section.
3. **Resolve each interlude independently.** Look in the forum directory first, then in the workspace root. A nonempty forum PPTX overrides the shared asset. A zero-byte file with a matching name suppresses it, with any extension or none. For example, `Forum A/Lunch.skip` suppresses a shared `午休.pptx`. English names match case-insensitively. Multiple candidates in the same directory cause a conflict; an absent asset leaves that slot empty.
4. **Build and verify.** Each speaker deck becomes a PowerPoint section. PPTX inputs retain native objects; each PDF page becomes a 300 DPI image. The most common source canvas size is used, with other sizes scaled proportionally and centered. The new file replaces the published deck only after section order, source content, and package relationships pass verification.

| Slot | Recognized filenames |
|---|---|
| Start of every deck | `Opening.pptx` or `首页.pptx` |
| Scheduled service | `<Service Name>.pptx`, e.g. `Coffee Break.pptx` |
| End of AM | `Lunch.pptx` or `午休.pptx` |
| End of PM | `结束.pptx` or `Closing.pptx` |

For every PM deck, either `结束.pptx` or `Closing.pptx` in the workspace root adds the closing section. A forum-local file with either name overrides the shared closing. These two names are aliases for the automatic PM closing slot.

### Missing slides, reruns, and playback checks

- For an unsubmitted deck, `download` creates `HHMM-[MISSING-SLIDES] title.txt`. The merge reports and skips that talk. A missing, damaged, or unverifiable *submitted* deck blocks publication for its forum and half-day. The previous output stays in place and other groups continue.
- After editing the schedule, replacing an asset, or adding a suppression file, rerun `merge`. It reports `[unchanged]` when the verification policy, section sequence, source paths, and input/output hashes still match. Force verification with `merge --all`. Both `download` and `merge` accept repeatable `--skip-room "Forum A"` options.
- Published decks are under `merged/`. Verification receipts live in `.sessionize-slides/verified/`. Use the review page numbers printed by the CLI to check fonts, charts, animations, and media on the playback device.

<a id="example-workspace"></a>

## Example workspace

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
    ├── config.json                       # saved Sessionize endpoint
    └── verified/                         # verification receipts
```

## CLI commands

Set `event` to the event directory and `script` to this repository’s skill script path. Run `configure --api` once with the organizer’s URL. To replace it, configure the new address or pass it to fetch. A successful fetch saves an explicitly supplied URL. Add `--question` if the API exposes multiple file-upload fields.

```sh
uv run "$script" --workspace "$event" configure --api "$SESSIONS_API"
uv run "$script" --workspace "$event" fetch
uv run "$script" --workspace "$event" download
uv run "$script" --workspace "$event" merge
```

For local schedules, start at `download` or `merge`. Both commands accept repeatable `--skip-room "Forum A"`. Use `merge --split-at 13:00` to change the default half-day boundary, or `merge --all` to force verification.

### Run the two-forum example

Run the following from the repository root with Python 3.11+ and uv. The first run installs the dependencies. The example includes its own schedule and slides and can run offline once those dependencies are available.

```sh
script="$PWD/skills/sessionize-slides-merge/scripts/sessionize_slides.py"
event=$(mktemp -d)
cp -R examples/two-forum-event/. "$event/"
uv run "$script" --workspace "$event" download
uv run "$script" --workspace "$event" merge
ls -R "$event/merged"
```

The example produces four decks. Open the two afternoon decks for May 20 to compare them. Forum A uses its own opening and skips both coffee breaks. Forum B uses the shared opening and includes separate sections for the 14:00 and 15:00 breaks. [Example workspace](#example-workspace)

## Development checks

Run from the repository root. Three additional real-deck checks require KCD samples in the test process’s working directory and are skipped when unavailable.

```sh
uv run --with 'python-pptx==1.0.2' --with 'pymupdf>=1.26,<2' --with 'filelock>=3.13,<4' python -m unittest discover -s tests
skills-ref validate skills/sessionize-slides-merge
```
