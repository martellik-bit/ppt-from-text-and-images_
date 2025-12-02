# CLAUDE.md

# Project: PPT Generator from Text + Images

This project builds a command-line tool that takes:
1. A JSON outline describing slide titles and bodies.
2. A folder of images (one per slide, in order).
3. An optional PPTX template file.

And produces:
- A finished PowerPoint presentation (.pptx) using python-pptx, saved in output/.

All code must live in the src/ directory.

---

## Primary Responsibilities for Claude

Claude should:
- Create and maintain clean Python modules related to PPT generation.
- Use python-pptx for slide creation and layout.
- Ensure compatibility with MacOS Python environments.
- Provide clear, editable code.
- Never overwrite existing files without asking for confirmation.
- Recommend structural improvements when needed.

---

## Required File Structure

The final project must include:

