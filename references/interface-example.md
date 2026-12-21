# Minimal interface example (illustrative, synthetic)

> **Illustrative only.** The numbers and the study below are synthetic and exist solely to show the interface and the expected artifacts. They are not a formal case answer or a real paper. Copy `templates/example_plan.json` as a starting skeleton and replace everything with your actual case material.

## 1. Input layout (what the runtime provides)

```
/input/
  case.json
  task.md
  materials/
    paper.pdf            # or paper.md / .docx + figures
    figure_1.png
    Academic_Template.pptx   # actual master/layout-based template
  environment/resources.yaml
```

Example `case.json`:

```json
{
  "case_id": "example-000",
  "title": "Example Study: Template-Aware Slide Adaptation",
  "audience": "lab meeting",
  "duration_min": 6,
  "slide_count": 3,
  "language": "zh",
  "template": "materials/Academic_Template.pptx",
  "output_contract": {
    "case_id": "<case_id>",
    "status": "<success|partial|failed>",
    "deck_path": "<path to editable pptx>",
    "artifacts": {
      "presentation": "output/deck.pptx",
      "pdf": "output/deck.pdf",
      "evidence_map": "output/page_evidence_map.json",
      "report": "<path to audit report>"
    },
    "checks": {"slide_count_target": "<slide_count_target>", "render_status": "<render status>"},
    "sources": "<list>",
    "uncertainty": "<list>",
    "limitations": "<list>"
  }
}
```

## 2. Commands

```bash
SKILL_DIR=/skills/weekly-skill
cd /app/work
python3 $SKILL_DIR/scripts/deckctl.py doctor --work /app/work
python3 $SKILL_DIR/scripts/deckctl.py extract-source /input --out /app/work/source
python3 $SKILL_DIR/scripts/deckctl.py inspect-template /input/materials/Academic_Template.pptx --out /app/work --brief
# write /app/work/deck_plan.json (see excerpt below)
python3 $SKILL_DIR/scripts/deckctl.py validate-plan /app/work/deck_plan.json \
    --template /input/materials/Academic_Template.pptx --out /app/work
python3 $SKILL_DIR/scripts/deckctl.py build /app/work/deck_plan.json \
    --template /input/materials/Academic_Template.pptx --out /app/work/deck.pptx --work /app/work
python3 $SKILL_DIR/scripts/deckctl.py audit /app/work/deck.pptx \
    --template /input/materials/Academic_Template.pptx --plan /app/work/deck_plan.json \
    --source-manifest /app/work/source/source_manifest.json --work /app/work
python3 $SKILL_DIR/scripts/deckctl.py render /app/work/deck.pptx \
    --pdf-out /app/work/deck.pdf --previews-dir /app/work/previews --work /app/work
python3 $SKILL_DIR/scripts/deckctl.py finalize /app/work/deck.pptx --case /input/case.json \
    --plan /app/work/deck_plan.json --pdf /app/work/deck.pdf --previews-dir /app/work/previews \
    --work /app/work --out /app/output
python3 $SKILL_DIR/scripts/deckctl.py verify-output /app/output --case /input/case.json
```

Or, after the plan exists:

```bash
python3 $SKILL_DIR/scripts/deckctl.py pipeline --input-dir /input \
    --template /input/materials/Academic_Template.pptx --plan /app/work/deck_plan.json \
    --case /input/case.json --work-dir /app/work --out-dir /app/output
```

## 3. Plan excerpt (`/app/work/deck_plan.json`)

```json
{
  "schema_version": "1.0",
  "case_id": "example-000",
  "meta": {
    "title": "模板感知的学术幻灯片适配",
    "subtitle": "示例研究：从论文证据到可编辑模板化演示",
    "author": "A. Example",
    "date": "2025",
    "language": "zh",
    "audience": "实验室组会",
    "duration_min": 6,
    "slide_count_target": 3,
    "footer": "Example Study (synthetic demo)",
    "page_numbers": true
  },
  "slides": [
    {
      "id": "S01", "kind": "cover",
      "title": "模板感知的学术幻灯片适配",
      "subtitle": "示例研究：从论文证据到可编辑模板化演示",
      "notes": "开场：本次汇报说明如何把论文内容组织进指定模板，并保留逐页证据定位。示例数据均为合成。",
      "evidence": [{"anchor": "p.1 title/abstract", "claim": "示例论文主题", "type": "text"}],
      "uncertainty": "示例数据为合成，仅用于演示流程。"
    },
    {
      "id": "S02", "kind": "claim", "layout_hint": "Title and Content",
      "title": "五折评估中 Method A 平均准确率达到 0.83",
      "bullets": ["Method A 0.83，基线 0.70", "相对提升 **18.6%**", "准备时间由 45 分钟降至 18 分钟"],
      "notes": "结果上，Method A 的平均准确率为 0.83，基线为 0.70，相对提升 18.6%；准备时间由 45 分钟降至 18 分钟。",
      "evidence": [
        {"anchor": "p.1 Abstract", "claim": "准确率 0.83 vs 0.70，相对提升 18.6%", "type": "data"},
        {"anchor": "p.1 §3 Results", "claim": "准备时间 45→18 分钟", "type": "data"}
      ]
    },
    {
      "id": "S03", "kind": "figure", "layout_name": "Picture with Caption",
      "title": "五折准确率：Method A 持续高于基线",
      "figure": {
        "path": "assets/figure_1.png",
        "caption": "Figure 1 | Accuracy across five evaluation folds.",
        "source_ref": "p.1 Fig. 1",
        "mode": "cover", "focal": [0.5, 0.5],
        "alt": "折线图：Method A 与基线在五折上的准确率"
      },
      "notes": "图 1 给出五折上的准确率，Method A 在每一折都高于基线。",
      "evidence": [{"anchor": "p.1 Fig. 1", "claim": "五折准确率对比", "type": "figure"}]
    }
  ]
}
```

## 4. Expected artifacts

```
/app/output/
  deck.pptx                 # 3 slides, each built from a layout of Academic_Template.pptx
  deck.pdf                  # 3 pages (when a renderer is available)
  previews/slide-01.png … slide-03.png
  result.json               # case_id="example-000", all output_contract fields filled/preserved
  page_evidence_map.json/.md
  speaker_notes.md
  template_report.json/.md
  template_brief.md/.json
  audit_report.json/.md     # overall: pass or warn, fail: 0 for a clean run
  render_report.json/.md    # status ok/warn; pages=3; page_count_match=true
  build_report.json/.md
  change_log.json
  run_log.jsonl
```

Illustrative `result.json` excerpt (values are synthetic):

```json
{
  "case_id": "example-000",
  "status": "success",
  "summary": "3 slides; status=success; audit_fails=0; audit_warns=0; render=ok",
  "slide_count": 3,
  "deck_path": "deck.pptx",
  "pptx": "deck.pptx",
  "pdf": "deck.pdf",
  "artifacts": {
    "presentation": "output/deck.pptx",
    "pdf": "output/deck.pdf",
    "evidence_map": "output/page_evidence_map.json",
    "report": "audit_report.json"
  },
  "checks": {"slide_count_target": 3, "render_status": "success"},
  "contract_fill": {"contract_present": true, "fields_filled": 9, "unresolved": []},
  "page_evidence_map": "page_evidence_map.json",
  "speaker_notes": "speaker_notes.md",
  "template_compliance": {
    "audit_overall": "pass",
    "audit_counts": {"fail": 0, "warn": 0, "issues": 0},
    "placeholder_inheritance_pct": 100.0,
    "layout_usage": {"Title Slide": 1, "Title and Content": 1, "Picture with Caption": 1}
  },
  "evidence_verification": {"anchors_total": 4, "anchors_verified": 4, "page_scoped_checks": true},
  "render_check": {"status": "ok", "pages": 3, "page_count_match": true},
  "limitations": [],
  "output_contract_preserved": true
}
```

If the renderer is unavailable, `status` becomes `partial`, `render_check.status` is `unavailable`, `limitations` names the reason, and the PPTX/audit/evidence map are still delivered.

## v1.2 result additions

`result.json` also includes additive standard aliases (`main_result`, `evidence`, `rendering`, `files`, `template`, `audit`), `contract_fill` and `output_manifest.json` hashes every delivered file. A Chinese/nested/absolute contract example is in `templates/contracts/example_contract.json`; contract aliases (`案例编号`, `状态`, `摘要`, `幻灯片数量`, `演示文稿路径`, `主结果`, `文件清单`, `检查`, `限制`, `不确定性`) are mapped semantically, literals are preserved, and `<int>`/`<list>` placeholders are coerced. `verify-output --strict` additionally fails on unresolved placeholders, non-ok render status, missing PDF/previews, or a manifest mismatch; the non-strict mode lists them as warnings. The JSON field contract is documented in `templates/schemas/result.schema.json`.

## v1.3 result additions

`result.json` schema is `pgdeck-result/1.3` and adds `executive_summary` (status, slide count/target, audit fail/warn, render status/pages, contract fields filled/unresolved, key limitations, headline), `primary_limitations`, and `status_rationale`. Render issue levels are `info` (Type3/mock diagnostics, not counted), `warn`, `fail`; a mock preview can therefore end with render `status=ok` while still reporting diagnostics in `font_diagnostics`. Novel contract keys can map by placeholder extension (`<presentation.pptx>`, `<audit.json>`, `<executive_summary>`, `<list>`); `pipeline` reports per-stage `timings_s`.
