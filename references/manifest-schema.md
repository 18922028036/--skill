# Manifest Schema

Use a manifest JSON to drive the batch processor.

## Minimum structure

```json
{
  "work_dir": "/absolute/path/for/intermediate-files",
  "background_image": "/absolute/path/to/background.png",
  "output_suffix": "_教学反思手写版",
  "files": [
    {
      "alias": "doc-1",
      "source_path": "/absolute/path/to/source.docx",
      "lessons": [
        {
          "title": "体育与健康",
          "kind": "theory_health_intro"
        }
      ]
    }
  ]
}
```

## Top-level fields

- `work_dir`
  Absolute directory for generated images, converted temp files, and reports.
- `background_image`
  Absolute path to the handwriting background image.
- `output_suffix`
  Optional. Defaults to `_教学反思手写版`.
- `font_option`
  Optional. Defaults to `李国夫手写体.ttf`.
- `files`
  Array of source files to process.

## File fields

- `alias`
  Short stable identifier for generated image folders.
- `source_path`
  Absolute path to `.docx` or `.doc`.
- `lessons`
  Ordered list of lesson specs. The order must match the order of reflection tables in the document.

## Lesson fields

Two modes are supported.

### 1. Built-in generator mode

```json
{
  "title": "羽毛球握拍方法与发球",
  "kind": "badminton_grip_serve",
  "detail": "正手握拍、反手握拍、发球"
}
```

- `title`
  Human-readable lesson title for the report.
- `kind`
  One of the supported lesson kinds in `lesson-kinds.md`.
- `detail`
  Optional lesson detail used by some generators.

### 2. Custom reflection mode

```json
{
  "title": "特殊课程",
  "kind": "custom",
  "effect": "……",
  "feature": "……",
  "improve": "……"
}
```

Use `custom` when the built-in kinds are insufficient.

## Output behavior

For each source document:
- `.doc` is converted to a temporary `.docx` before editing
- a new output file is written next to the source
- the source file is never overwritten

The processor also writes:
- `reflection_report.md`
- `manifest.resolved.json`
- `generated_images/<alias>/...png`

## Validation tips

- Lesson count in the manifest must equal reflection-table count in the document.
- When titles are ambiguous, inspect the implementation table before picking `kind`.
- If a lesson combines multiple technical themes, either pick the closest built-in kind or switch to `custom`.
