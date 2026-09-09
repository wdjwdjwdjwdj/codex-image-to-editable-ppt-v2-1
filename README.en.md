# codeximage-to-editable-ppt-v2-1

[简体中文](README.md) | **English**

Codex skill for rebuilding image-based PowerPoint decks and slide screenshots
into source-faithful editable PPTX files with fail-closed delivery validation.

This skill is designed for flattened raster slides: full-slide screenshots,
image-only PPT/PPTX files, scanned slide pages, or decks where most visible
content is not represented by native PowerPoint objects. It uses a mixed-fidelity
rebuild strategy:

- readable text becomes editable PowerPoint text boxes;
- simple structure becomes native PowerPoint shapes;
- complex or style-sensitive visuals remain independent semantic PNG assets;
- complex full-page backgrounds may require reviewed Image Gen reconstruction;
- final delivery is blocked until the required manifest, crop, background, and
  rendered-PowerPoint quality gates pass.

The automated decomposition scripts provide a baseline and review evidence. They
do not, by themselves, constitute a finished v2.1 refined delivery.

## Choosing Between V1 and V2

- **[V1: token-efficient edition](https://github.com/wiltonesten-web/codeximage-to-editable-ppt-v1).**
  It primarily crops and reuses complex source images while rebuilding text and
  simple structure as editable objects. It uses fewer tokens and less processing
  time, making it suitable for routine lab meetings, internal presentations, and
  quick slide preparation.
- **V2: refined edition.** It applies stricter visual and structural refinement.
  Complex images may be repaired with `imagegen`, cleaned to reconstruct
  backgrounds, or even redrawn when necessary. It is intended for formal
  defenses, external presentations, and high-fidelity delivery, but generally
  requires more tokens and processing time.

Tutorial and showcase video: [watch on Douyin](https://v.douyin.com/kEuzE5mgFko/)

## What It Produces

- Immutable source page images
- Independent semantic PNG elements
- CSV and JSON visual-element manifests
- Crop and background visual audits
- Review overlays and checkerboard previews
- A baseline recomposed PPTX for reference
- A refined editable PPTX produced through the Codex workflow
- PowerPoint-rendered previews and per-slide quality reports
- Fail-closed delivery-validation reports
- Deterministic batch summaries and merged baseline decks

## Examples

### Case 01 — C-S-H Neuroevolution Academic Slide

The image supplied second is the original flattened slide. The image supplied
first shows the v2.1 reconstruction in PowerPoint, where selection outlines and
handles demonstrate that the page contains independently editable objects.

<table>
  <tr>
    <th width="50%">Original flattened slide</th>
    <th width="50%">Editable PowerPoint result</th>
  </tr>
  <tr>
    <td width="50%">
      <a href="examples/case-01-csh-neuroevolution-slide/original-slide.png">
        <img src="examples/case-01-csh-neuroevolution-slide/original-slide.png" alt="Original flattened academic slide" width="100%">
      </a>
    </td>
    <td width="50%">
      <a href="examples/case-01-csh-neuroevolution-slide/editable-powerpoint-view.png">
        <img src="examples/case-01-csh-neuroevolution-slide/editable-powerpoint-view.png" alt="Editable PowerPoint result with independently selectable objects" width="100%">
      </a>
    </td>
  </tr>
</table>

[View the case details](examples/case-01-csh-neuroevolution-slide/).

### Case 02 — C-S-H Three Challenges Academic Slide

The image supplied second is the original flattened slide. The image supplied
first shows the v2.1 reconstruction in PowerPoint, where selection outlines and
handles demonstrate that the page contains independently editable objects.

<table>
  <tr>
    <th width="50%">Original flattened slide</th>
    <th width="50%">Editable PowerPoint result</th>
  </tr>
  <tr>
    <td width="50%">
      <a href="examples/case-02-csh-three-challenges-slide/original-slide.png">
        <img src="examples/case-02-csh-three-challenges-slide/original-slide.png" alt="Original flattened C-S-H three challenges academic slide" width="100%">
      </a>
    </td>
    <td width="50%">
      <a href="examples/case-02-csh-three-challenges-slide/editable-powerpoint-view.png">
        <img src="examples/case-02-csh-three-challenges-slide/editable-powerpoint-view.png" alt="Editable PowerPoint result for the C-S-H three challenges slide" width="100%">
      </a>
    </td>
  </tr>
</table>

[View the case details](examples/case-02-csh-three-challenges-slide/).

## Repository Layout

The actual Codex skill is stored under:

```text
skills/codeximage-to-editable-ppt-v2-1
```

This is a separate skill from `codeximage-to-editable-ppt-v1`. Installing it
does not modify or replace the v1 skill.

## Install As A Codex Skill

Install from GitHub with the Codex skill installer:

```bash
python ~/.codex/skills/.system/skill-installer/scripts/install-skill-from-github.py \
  --repo wiltonesten-web/codeximage-to-editable-ppt-v2-1 \
  --path skills/codeximage-to-editable-ppt-v2-1
```

PowerShell:

```powershell
python "$env:USERPROFILE\.codex\skills\.system\skill-installer\scripts\install-skill-from-github.py" `
  --repo wiltonesten-web/codeximage-to-editable-ppt-v2-1 `
  --path skills/codeximage-to-editable-ppt-v2-1
```

The final installed folder should be:

```text
%USERPROFILE%\.codex\skills\codeximage-to-editable-ppt-v2-1
```

For a manual installation, copy only the
`skills/codeximage-to-editable-ppt-v2-1` folder into the Codex skills directory.
Do not copy the repository root as the skill folder.

Restart Codex after installing the skill so that it is rediscovered.

## Python Dependencies

Install the Python packages from the repository root:

```bash
pip install -r skills/codeximage-to-editable-ppt-v2-1/requirements.txt
```

Conditional system dependencies:

- LibreOffice on `PATH`, for PPT/PPTX fallback conversion and preview export
- Poppler utilities, including `pdftoppm`, for PDF/page rasterization
- Tesseract OCR, plus the required language packs such as `eng` and `chi_sim`
- Microsoft PowerPoint or an equivalent faithful renderer for strict final QA
- The Codex `imagegen` skill when complex-background reconstruction is required

Ubuntu/Debian example:

```bash
sudo apt-get update
sudo apt-get install -y \
  libreoffice \
  poppler-utils \
  tesseract-ocr \
  tesseract-ocr-eng \
  tesseract-ocr-chi-sim
```

## Baseline Decomposition

Run the automated baseline:

```bash
python skills/codeximage-to-editable-ppt-v2-1/scripts/decompose_visual_elements.py \
  input.pptx \
  --outdir baseline_output \
  --dpi 300 \
  --granularity fine \
  --ocr \
  --ocr-lang chi_sim+eng \
  --ocr-confidence-threshold 75 \
  --editable-text \
  --review \
  --quality-check
```

Run with the example configuration:

```bash
python skills/codeximage-to-editable-ppt-v2-1/scripts/decompose_visual_elements.py \
  input.pptx \
  --config skills/codeximage-to-editable-ppt-v2-1/config.example.yaml \
  --outdir baseline_output
```

The baseline output is a discovery and review artifact. Do not present it as a
strict v2.1 final delivery.

## Refined Editable Rebuild

Invoke the skill from Codex with a prompt such as:

```text
Use $codeximage-to-editable-ppt-v2-1 to rebuild input.pptx into a
source-faithful editable PowerPoint deck and pass every mandatory delivery gate.
```

The skill instructs Codex to:

1. preserve the source pages unchanged;
2. use the automated baseline only for discovery;
3. classify every visible object by final representation;
4. rebuild text and simple structure as editable PowerPoint objects;
5. isolate complex visuals as independent semantic PNGs;
6. produce crop, background, manifest, and quality-review evidence;
7. inspect a render exported from the final PPTX;
8. fail delivery when any mandatory validation gate remains unresolved.

## Delivery Validation

Validate a curated refined output before delivery:

```bash
python skills/codeximage-to-editable-ppt-v2-1/scripts/validate_delivery.py \
  refined_output \
  --pptx presentation_refined_editable.pptx
```

Exit code `0` means that the machine-checkable gates passed. A nonzero exit code
means the deck must not be presented as a completed strict delivery.

Validation checks include:

- source/PPTX aspect-ratio consistency;
- readable-text editability and native simple structure;
- semantic-PNG independence and ownership;
- crop transparency, residue, duplication, and overlap evidence;
- large-background origin and foreground-removal evidence;
- unresolved review items;
- PowerPoint object overflow and manifest/PPTX correspondence;
- per-slide pass/fail status and required quality counters.

## Batch Processing

Run repeated baseline decomposition in deterministic batches:

```bash
python skills/codeximage-to-editable-ppt-v2-1/scripts/run_batches.py \
  input_folder \
  --outdir batch_output \
  --recursive \
  --batch-size 2 \
  --batch-workers 2 \
  --dpi 300 \
  --granularity fine \
  --ocr \
  --ocr-lang chi_sim+eng \
  --ocr-confidence-threshold 75 \
  --editable-text \
  --review \
  --quality-check
```

A successful batch run means the baseline scripts completed. Each curated
refined deck must still pass `validate_delivery.py` separately.

## Refined Output Layout

```text
<name>_refined_editable.pptx
<name>_refined_editable_output/
|-- source_pages/
|-- split_png_elements/
|-- split_png_elements.zip
|-- visual_elements_manifest.csv
|-- visual_elements_manifest.json
|-- image_source_report.csv
|-- image_source_report.json
|-- review/
|   |-- <page>_refined_elements_overlay.png
|   |-- background_visual_audit/
|   |   |-- background_audit.csv
|   |   `-- <page>_<background>_audit.png
|   `-- crop_visual_audit/
|       |-- crop_audit.csv
|       |-- crop_audit.json
|       `-- all_crop_audit.png
|-- quality_preview/
|   `-- powerpoint_export/
|-- quality_report/
|   |-- quality_report.csv
|   |-- quality_report.json
|   |-- <page>_original.png
|   |-- <page>_recomposed.png
|   |-- <page>_diff.png
|   |-- delivery_validation.csv
|   `-- delivery_validation.json
`-- recomposed_from_elements.pptx
```

## Important Limitations

- Raster input cannot perfectly recover original vectors, hidden text, chart
  data, fonts, animation, or object semantics.
- OCR must be reviewed, especially for Chinese, formulas, small type, charts,
  and dense labels.
- Complex visuals may remain raster assets when a native redraw would reduce
  fidelity.
- Image Gen completion is not proof of a valid cleaned background; visual audit
  and final rendered-PowerPoint review are still required.
- Do not upload confidential source decks or proprietary assets to public issues
  or example folders.

## Project Status

This repository packages the v2.1 skill as an independent community project. It
is not affiliated with or endorsed by OpenAI or Microsoft.

## License

MIT License. See [LICENSE](LICENSE).
