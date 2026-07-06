---
name: pe-lesson-handwrite-docx
description: Create or batch-process Chinese PE lesson plan Word files (.docx or legacy .doc) that contain reflection sections such as “教学反思（课后手写）” or “课后反思”, by writing lesson-specific reflection text, converting it into handwriting-style images via handwriting-web, and inserting the images back into the correct table cells without changing the rest of the document.
---

# PE Lesson Handwrite DOCX

## Overview

Use this skill when a user wants to batch-fill PE lesson plan reflection sections in Word documents and replace the blank reflection cells with handwriting-style images.

This skill is for the workflow we validated locally:
- Chinese PE lesson plans with repeated reflection tables
- Reflection items such as `学习效果 / 特色创新 / 反思改进` or `教学效果 / 特色创新 / 诊断改进`
- Handwriting image generation via [14790897/handwriting-web](https://github.com/14790897/handwriting-web)
- Preserve original body content, tables, page structure, and non-reflection text

## When To Use

Use this skill when the user asks to:
- batch process PE lesson plan Word files
- fill “教学反思（课后手写）” or “课后反思” sections
- generate handwriting images for reflection text
- insert handwriting-style reflection content back into Word tables
- process `.docx` files or legacy `.doc` files that need temporary conversion

Do not use this skill for:
- generic Word editing with no reflection workflow
- handwritten image generation unrelated to PE lesson plan reflections
- single-pass prose drafting where no document round-trip is required

## Workflow

1. Inspect the source documents.
Read the document structure first. Use `scripts/inspect_reflection_tables.py` to locate reflection tables, count lesson plans, and extract nearby lesson titles or teaching content.

2. Build a manifest.
Read [references/manifest-schema.md](references/manifest-schema.md) and [references/lesson-kinds.md](references/lesson-kinds.md).
Create a manifest JSON that lists each source file and each lesson in order.

3. Decide reflection source.
- If the lesson kind is already covered in `references/lesson-kinds.md`, use the built-in text generator in `scripts/process_manifest.py`.
- If the lesson is unusual or the built-in kind is not suitable, use `kind: "custom"` and provide `effect`, `feature`, and `improve` directly in the manifest.

4. Run the batch processor.
Use:

```bash
python scripts/process_manifest.py /abs/path/to/manifest.json
```

The processor will:
- convert `.doc` to temporary `.docx` when needed
- generate handwriting images through `handwriting-web`
- use the validated parameters from this workflow
- insert images into the correct reflection cells
- save new files with the default suffix `_教学反思手写版.docx`
- write a reflection report and generated image cache into the manifest work directory

5. Validate outputs.
Check that:
- every lesson has 3 inserted handwriting images
- no image is truncated
- no underline is enabled
- the inserted image is in the reflection cell, not in nearby “学习检测设计” rows
- the original document content outside reflection sections remains unchanged

## Required Conventions

- Prefer direct API calls to `handwriting-web` over browser automation. UI clicking is less stable and slower.
- Use `李国夫手写体.ttf` unless the user explicitly requests another font.
- Use the background image supplied by the user.
- Keep `isUnderlined=false`.
- Favor complete text over aggressive page compression. If a sentence is cut off, regenerate with more vertical space instead of shortening the reflection.
- For merged reflection cells, locate the label row first, then insert into the blank cell to the right. Do not assume the same row index across templates.
- When table labels contain “教学效果”, avoid accidentally matching “学习检测设计” rows. Prefer exact label-cell matching before substring fallback.

## Resources

- [references/manifest-schema.md](references/manifest-schema.md)
  Use before writing the manifest JSON.
- [references/lesson-kinds.md](references/lesson-kinds.md)
  Use to choose a supported lesson kind or decide when `custom` is required.
- [references/handwriting-web.md](references/handwriting-web.md)
  Use for the validated `handwriting-web` settings and API notes.
- `scripts/inspect_reflection_tables.py`
  Use to inspect unknown document layouts before processing.
- `scripts/process_manifest.py`
  Main batch processor.
