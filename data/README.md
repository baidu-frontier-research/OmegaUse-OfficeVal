# OmegaUse-OfficeVal

**Benchmarking LLM Agents on Long-Horizon Office-Suite Tasks with Economic Grounding**

OmegaUse-OfficeVal is a benchmark for evaluating LLM agents on long-horizon,
real-world office-suite tasks spanning word-processing documents, spreadsheets,
presentations, and cross-file productivity workflows. The tasks are derived from
authentic office requests proposed by practitioners and adapted through a
privacy-preserving pipeline that removes sensitive information while preserving
the original user intent, constraints, and natural request phrasing.

A distinctive feature of the benchmark is its **economic grounding**: every task
is annotated with two complementary signals — *human labor time* and a
*task price proxy* — enabling evaluation not only of task completion, but also of
the human effort and economic value associated with each task.

The dataset comprises **100 tasks** collected from real office scenarios.

## Directory Structure

For each identifier from `officeval_001` through `officeval_100`, this directory
contains a task definition and an evaluation rubric in both Chinese and English.

```
data/
  tasks/
    officeval_001.json      # original Chinese task metadata
    ...
    officeval_100.json
  rubrics/
    officeval_001.json      # original Chinese evaluation rubric
    ...
    officeval_100.json
  task-en/
    officeval_001.json      # English task metadata
    ...
    officeval_100.json
  rubrics-en/
    officeval_001.json      # English evaluation rubric
    ...
    officeval_100.json
  README.md
```

- **`tasks/`** — One file per task holding the instruction, task attributes,
  economic-grounding signals, and the list of input files in the original
  Chinese.
- **`rubrics/`** — One original Chinese evaluation rubric per task. A rubric
  file matches its task file by identical `id` / filename.
- **`task-en/`** — English translations of `tasks/`. All non-language fields
  and input-file references are identical to the corresponding Chinese task.
- **`rubrics-en/`** — English translations of `rubrics/`, with the same
  dimensions, item ordering, scores, and non-language fields.

The input artifacts referenced by each task are hosted on the Hugging Face Hub:

```
https://huggingface.co/datasets/baidu-frontier-research/OmegaUse-OfficeVal/tree/main/task_files
```

Artifacts are grouped by task identifier. JSON `url` fields use the
direct-download form:

```
https://huggingface.co/datasets/baidu-frontier-research/OmegaUse-OfficeVal/resolve/main/task_files/officeval_<NNN>/<filename>
```

## Task Schema (`tasks/` and `task-en/`)

- **`id`** *(string)* — Task identifier, `"officeval_001"`–`"officeval_100"`.

- **`instruction`** *(string)* — The natural-language user request describing the
  task. Instructions preserve the original colloquial style and phrasing of real
  office requests; line breaks separate individual sub-requirements. The
  `tasks/` version is in Chinese, while the `task-en/` version is its faithful
  English translation.

- **`operation_intent`** *(string)* — The primary operation the task requires.
  One of: `Reformat`, `Restructure`, `Annotate`, `Extract`, `Compute`,
  `Beautify`, `Other`.

- **`domain`** *(string)* — The professional domain of the task. One of:
  `Academic Papers`, `Education & Examination`, `Financial Data`,
  `Engineering & Technology`, `Administrative Affairs`, `Business Operations`,
  `Other`.

- **`human_labor_time`** *(number)* — **Unit: minutes (min).** The recorded time
  required by recruited human annotators to complete the task *without* LLM
  assistance. Each task is completed by at least two annotators under quality
  control, and the reported value is the average of the two shortest valid
  completion times.

- **`task_price_proxy`** *(number)* — **Unit: yuan (CNY).** A task-level price
  signal estimating the market price of completing the task. It reflects the
  perceived importance / willingness to pay and captures the economic value of the
  task.

- **`price_source`** *(string)* — Indicates how `task_price_proxy` was obtained:
  - `explicit_price` — a real price signal provided by practitioners
    (e.g., a task previously outsourced on a freelance platform).
  - `estimated_price` — an expert estimate produced through a consistency-based
    aggregation of independent expert annotations, used when no explicit price is
    available.

- **`origin_files`** *(array of objects)* — The input files required to complete
  the task. Each entry contains:
  - **`url`** — A direct-download link to the file on the Hugging Face Hub
    (`.../resolve/main/task_files/officeval_<NNN>/<filename>`).
  - **`dest`** — The local filename the artifact should be saved as.

## Rubric Schema (`rubrics/` and `rubrics-en/`)

- **`id`** *(string)* — Matches the corresponding task id, e.g. `"officeval_001"`.

- **`instruction`** *(string)* — The same instruction text as the task file,
  duplicated so the rubric is self-contained. It is Chinese in `rubrics/` and
  English in `rubrics-en/`.

- **`rubrics`** *(object)* — The task evaluation rubric, split into two dimensions.
  Each dimension is a list of strings. Both languages use the same item order
  and scoring weights.
  - **`dim1`** — *Usability rubric.* Basic usability requirements that the
    delivered artifact must satisfy (e.g., correct file format, the file opens
    normally, content/layout is not corrupted, the file remains editable). If
    a deliverable fails a usability check, the task rubric specifies how this
    affects scoring. For example, task 001 assigns zero to each unusable Word
    file and still scores the usable files.
  - **`dim2`** — *Task-completion rubric.* Fine-grained, user-centered scoring
    points that measure how well the specific task requirements are met. Positive
    items (prefixed `+n`) reward correctly completed requirements. Negative items
    (prefixed `-n` or `−n`) penalize unintended changes or avoidable damage that
    increase the user's downstream repair cost. The signed integer gives the
    item's weight. Some entries give prerequisites or scoring notes.

### Example

These excerpts show the first input file and the beginning of each rubric for task 001.

`tasks/officeval_001.json`

```json
{
  "id": "officeval_001",
  "instruction": "按照下述要求修改给到你的word文档\n1、...",
  "operation_intent": "Restructure",
  "domain": "Education & Examination",
  "human_labor_time": 204,
  "task_price_proxy": 50,
  "price_source": "estimated_price",
  "origin_files": [
    {
      "url": "https://huggingface.co/datasets/baidu-frontier-research/OmegaUse-OfficeVal/resolve/main/task_files/officeval_001/01_课时学习方案_观察一位校园志愿者_第一课时.docx",
      "dest": "01_课时学习方案_观察一位校园志愿者_第一课时.docx"
    }
  ]
}
```

`rubrics/officeval_001.json`

```json
{
  "id": "officeval_001",
  "instruction": "按照下述要求修改给到你的word文档\n1、...",
  "rubrics": {
    "dim1": ["交付物为 8 个可正常打开的 Word 文档（.docx），内容为可单独点选、编辑的文字与表格（非整页位图或截图粘贴）。..."],
    "dim2": ["+1：保留\"一、课时学习目标\"标题文字，且该标题所在单元格内不再出现任何目标描述文字...", "..."]
  }
}
```

`task-en/officeval_001.json`

```json
{
  "id": "officeval_001",
  "instruction": "Modify the provided Word documents according to the following requirements:\n1. Delete the content under \"Lesson Learning Objectives\" and \"Lesson Assessment Tasks\" (but keep the headings).\n2. ...",
  "operation_intent": "Restructure",
  "domain": "Education & Examination",
  "human_labor_time": 204,
  "task_price_proxy": 50,
  "price_source": "estimated_price",
  "origin_files": [
    {
      "url": "https://huggingface.co/datasets/baidu-frontier-research/OmegaUse-OfficeVal/resolve/main/task_files/officeval_001/01_课时学习方案_观察一位校园志愿者_第一课时.docx",
      "dest": "01_课时学习方案_观察一位校园志愿者_第一课时.docx"
    }
  ]
}
```

`rubrics-en/officeval_001.json`

```json
{
  "id": "officeval_001",
  "instruction": "Modify the provided Word documents according to the following requirements:\n1. Delete the content under \"Lesson Learning Objectives\" and \"Lesson Assessment Tasks\" (but keep the headings).\n2. ...",
  "rubrics": {
    "dim1": [
      "The deliverables are 8 Word documents (.docx) that open normally, containing individually selectable and editable text and tables, ..."
    ],
    "dim2": [
      "+1: Retain the heading text \"一、课时学习目标\", with no objective descriptions remaining in its table cell ...",
      "..."
    ]
  }
}
```

## Dataset Statistics

- **Tasks:** 100
- **Output modalities:** Word, PowerPoint, Excel, PDF, and cross-file tasks.
- **Operation intent:** Other (43), Reformat (29), Restructure (14), Extract (6),
  Beautify (4), Annotate (3), Compute (1).
- **Domain:** Education & Examination (25), Business Operations (20), Other (18),
  Academic Papers (14), Engineering & Technology (10), Administrative Affairs (9),
  Financial Data (4).
- **Human labor time (min):** min 5, max 501, mean ≈ 139.
- **Task price proxy (yuan):** min 6, max 200, mean ≈ 47.
- **Price source:** `explicit_price` for 20 tasks, `estimated_price` for 80 tasks.

## Evaluation

OmegaUse-OfficeVal is evaluated with deterministic, code-based verifiers on the
final delivered artifacts rather than on a fixed execution trajectory. Agents may
use GUI actions, scripts, APIs, or hybrid strategies to complete a task. A task
score follows the usability conditions (`dim1`) and the weighted completion
criteria (`dim2`) in its rubric. Each task defines how to combine credits and
penalties. For example, the rubric for task 071 allows a negative raw score.
The evaluation framework records a negative total as zero in its JSON and CSV reports.

## Data Construction & Privacy

All tasks originate from authentic workplace requests and were adapted through a
multi-stage pipeline: privacy-preserving instruction rewriting, expert review,
input-file reconstruction and manual de-identification, rubric generation with
expert revision, code-verifier generation, and human–code discrepancy resolution.
Sensitive and identifying information has been removed while preserving user
intent, constraints, and task-critical details.

## Citation

```bibtex
@inproceedings{omegause_officeval_2026,
  title     = {OmegaUse-OfficeVal: Benchmarking LLM Agents on Long-Horizon Office-Suite Tasks with Economic Grounding},
  booktitle = {tech report},
  year      = {July, 2026}
}
```
