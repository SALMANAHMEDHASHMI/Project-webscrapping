# Project Web Scrapping

This project provides a small command-line utility that can ingest 5 to 10
(or more) article URLs, scrape their content, extract SEO-friendly keywords,
and assemble a fresh article that links back to the original sources. The
resulting synthesis is exported as a Word document (`.docx`).

## Features

- Fetches each supplied URL and extracts the primary article content using
  BeautifulSoup.
- Calculates SEO keywords per article via TF-IDF scoring.
- Builds concise summaries for every source and combines them into a
  cohesive narrative.
- Generates a Word document that includes the synthesised article,
  highlighted keywords, and references to the original posts.

## Installation

1. Ensure you have Python 3.9 or later installed.
2. Install the dependencies:

   ```bash
   pip install -r requirements.txt
   ```

## Usage

You can provide URLs directly on the command line:

```bash
python scrape_and_generate.py output.docx \
    https://example.com/article-one \
    https://example.com/article-two
```

Alternatively, list the URLs in a text file (one per line) and use
`--urls-file`:

```bash
python scrape_and_generate.py output.docx --urls-file urls.txt
```

Additional options:

- `--log-level`: control verbosity (`DEBUG`, `INFO`, `WARNING`, `ERROR`, `CRITICAL`).

The script will save the generated Word document to the path you specify.

## Notes

- Some websites may block automated requests. If a page cannot be retrieved,
  the generated document will include a notice indicating the issue.
- For best results, provide well-structured articles or blog posts containing
  meaningful textual content.
