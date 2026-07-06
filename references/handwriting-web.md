# handwriting-web Notes

Project link:
- [14790897/handwriting-web](https://github.com/14790897/handwriting-web)

This skill uses the project through its HTTP API instead of browser clicking.

## Validated settings

- Font: `李国夫手写体.ttf`
- Background image: user-supplied
- `font_size=40`
- `line_spacing=80`
- `width=1090`
- `height=320`
- `top_margin=35`
- `bottom_margin=25`
- `left_margin=40`
- `right_margin=40`
- `isUnderlined=false`
- `enableEnglishSpacing=false`
- `preview=true`

These settings were chosen to avoid:
- missing last characters
- line truncation
- underlines that look unlike teacher handwriting

## Endpoint pattern

The workflow used by the script is:

1. `POST /api/generate_handwriting`
2. Poll `GET /api/generate_handwriting/task/{task_id}`
3. Download `GET /api/generate_handwriting/task/{task_id}/result`

## Reliability rules

- Always retry result download when curl reports partial transfer.
- Verify each downloaded PNG with Pillow before accepting it.
- If a sentence is cut off, regenerate with more height instead of shortening the text.

## UI rule from this workflow

Do not check “增加下划线”.
