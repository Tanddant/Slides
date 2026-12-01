# Dan Toft's slides 🚀

Here you'll find slides from all the public speaking I do. 📢 They're also listed, with abstracts and recordings,
on [dan-toft.dk/talks](https://dan-toft.dk/talks/), which reads this repository every night.

<sub>I'll try to keep them up to date, but if you find something missing, please let me know. 🤫</sub>

## How it's organised

Each talk has a folder:

```
Year-Month-Day - Event - Short title            (one talk at an event)
Year-Month-Day - Event/Short title              (several talks at the same event)
```

Folder names can't contain `:` `?` `*` `"` `<` `>` `|` (Windows can't check them out); put the real title, colons and
all, in the README.

Each talk's `README.md` starts with a small block of details that dan-toft.dk reads (GitHub shows it as a table).
For a new talk, copy the [`_template`](_template/README.md) folder, rename it and fill in its README (it explains
every line). Filled in, it looks like this; leave out what doesn't apply:

```yaml
---
title: "The Full Title: As in the Programme"
date: 2027-02-09
event: Experts Live Denmark
event_url: https://expertslive.dk/
format: session            # session | workshop | community-call | keynote | panel
language: en               # en | da
co_speakers:
  - name: Kasper Larsen
    url: https://dk.linkedin.com/in/kasperbolarsen
recording: https://www.youtube.com/watch?v=...
code: https://github.com/...        # or ./a-file-in-this-folder
summary: |
  The abstract. Blank lines between paragraphs are kept.
---
```

The rest of the README is free text: resources, snippets, links.

## PDFs

Each deck gets a PDF copy next to it (same name), so it can be read without PowerPoint. The PDFs are made
**automatically** (LibreOffice, by `.github/workflows/pdf.yml`, whenever a .pptx is added or changed) and **may not
be accurate**: fonts PowerPoint has are swapped for similar ones, so text and layout can shift. The .pptx is the
original.

I hope you'll find them useful 🤞

Questions? 🤔 Reach out on [LinkedIn](https://www.linkedin.com/in/dan-toft/) or [Bluesky](https://bsky.app/profile/dan-toft.dk). 🙋‍♂️
