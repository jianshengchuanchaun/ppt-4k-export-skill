---
name: ppt-4k-export
description: Export PowerPoint PPT/PPTX slides to high-resolution 4K/8K images using Microsoft PowerPoint automation on Windows. Use when a user needs crisp slide images for video editing, thumbnails, manuscripts, Bilibili/YouTube production, or wants to avoid blurry default PowerPoint exports.
---

# PPT 4K Export

Use this skill when the task is to export `.ppt` or `.pptx` slides as high-resolution images, especially when default JPG/TIF/PNG exports look blurry.

## Requirements

- Windows.
- Microsoft PowerPoint installed.
- PowerShell available.

The bundled script uses PowerPoint COM automation. It does not modify the source PPT/PPTX.

## Quick Start

Run the script from this skill directory:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\export_ppt_4k.ps1 -InputPath "C:\path\deck.pptx"
```

Default output:

- Format: PNG
- Size: `3840x2160`
- Output folder: next to the PPT, named `<ppt-name>_4k_png`
- Filenames: `slide_001.png`, `slide_002.png`, ...

## Common Commands

Export one deck as 4K PNG:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\export_ppt_4k.ps1 -InputPath "C:\slides\demo.pptx" -Width 3840 -Height 2160 -Format PNG
```

Export as 8K PNG:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\export_ppt_4k.ps1 -InputPath "C:\slides\demo.pptx" -Width 7680 -Height 4320
```

Export only slides 3 through 8:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\export_ppt_4k.ps1 -InputPath "C:\slides\demo.pptx" -StartSlide 3 -EndSlide 8
```

Export all PPT/PPTX files in a folder:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\export_ppt_4k.ps1 -InputPath "C:\slides" -Recurse
```

Choose an output folder:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\export_ppt_4k.ps1 -InputPath "C:\slides\demo.pptx" -OutputDir "C:\exports\demo_4k"
```

## Recommendations

- Prefer `PNG` for video editing and crisp text.
- Use `3840x2160` for 16:9 4K video workflows.
- Use `7680x4320` only when zooming deeply into slides; files are larger and export is slower.
- Avoid JPG for slides with small text unless file size matters more than clarity.
- If a slide contains low-resolution embedded screenshots, exporting at 4K cannot recover the missing detail. It will only preserve vector text/shapes and avoid extra downsampling.

## Troubleshooting

- If PowerShell blocks script execution, run with `-ExecutionPolicy Bypass` as shown above.
- If PowerPoint prompts about external links/macros, open and save the deck manually once, then retry.
- If images are still blurry, inspect whether the blurry element is an embedded low-resolution bitmap inside the PPT. Replacing that source image is the only true fix.
- If output aspect ratio looks stretched, pass dimensions matching the deck aspect ratio, usually `3840x2160` for 16:9 or `2880x2160` for 4:3.

