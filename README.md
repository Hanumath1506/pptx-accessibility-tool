# ACC tool: accessible copies of PowerPoint decks

We give it a folder, a `.zip` or one `.pptx`. It makes a fixed copy of every deck, with `ACC_` at the start of the name. **The original files are never changed.**

It works on Windows, Mac and Linux. It needs Python 3.9 or newer, but not PowerPoint, and no AI models are downloaded.

## Set up (once)

```
git clone https://github.com/Hanumath1506/pptx-accessibility-tool.git
cd pptx-accessibility-tool
python -m pip install -r requirements.txt
```

## Use it

**1. Make the copies and draft the alt text**

```
python accessible.py "path/to/folder" --ai
```

The first time, it asks for a free Gemini key from https://aistudio.google.com/api-keys. Each person makes their own (Google requires you to be 18 or older). Don't turn on billing for it, so it can't cost anything. Leave out `--ai` to skip Gemini and type the descriptions yourself.

If we hit Google's daily free limit, we run the same command the next day and it continues where it stopped.

**2. Review.** Open `review.html` in the new `ACC_...` folder. Compare each description with its picture, fix it, tick Approve, then press **Save answers**. **Approve all** approves everything except blank items and ones the AI wasn't sure about. The report says how many were approved that way.

**3. Put the approved text in the decks**

```
python accessible.py "path/to/folder" --apply
```

It finds the newest saved answers for that folder in Downloads, so we can do several folders in a row and "(1)" in the file name doesn't matter. If the browser saves somewhere else, or a teammate sent us the file, add its path after `--apply`.

**4. Final check.** Read `report.html`, then open each `ACC_` file in PowerPoint and use Review > Check Accessibility. Export a PDF from PowerPoint if we need one.

## What it does

| Problem | What happens |
|---|---|
| Missing alt text | Gemini drafts it and a person approves it. Good existing alt text is kept |
| Missing slide title | Uses a clear heading if there is one, otherwise shows us a preview of the slide and asks. If our title matches text on the slide, that text becomes the title, otherwise a hidden title is added just above the slide |
| Repeated titles | Adds "(1 of 3)". This is visible on the slide |
| Bare web addresses | Readable text that is still clickable. The address no longer shows on the slide |
| Tables | Turns on the header row when the first row looks like one |
| Hard-to-read text | Darkens or lightens it, when the text has its own color and the background is a plain color |
| Reading order | Sorts items without changing how the slide looks |
| Lines and shapes with no text | Marked decorative. Glance at arrows and highlights that carry meaning |
| Merged cells, videos, overlapping items | Listed in the report for a person |

## Good to know

- On the free tier, Google may use the pictures and slide text to improve its products, and people may read them. Ask the owner of the slides first, and don't send anything with student names or grades.
- Approved descriptions are saved in `alt_text_library.json`, so a picture that comes up again is filled in automatically. Git ignores this file and the API key.
- If someone edits an `ACC_` file, the tool won't replace it unless we add `--overwrite`.
- Older `.ppt` files need to be saved as `.pptx` first.
- Always start from the untouched originals, not files that another tool has already changed.

Tests: `python -m unittest test_tool`
