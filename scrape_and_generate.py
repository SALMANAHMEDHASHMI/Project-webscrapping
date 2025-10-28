"""Generate a consolidated article from a collection of source URLs.

This module downloads the content of each provided URL, extracts the
main article text, identifies SEO-friendly keywords, and produces a new
article that weaves together the information in a cohesive narrative.
The final article is exported as a Word document (.docx).

Example
-------
Run the script from the command line and provide the output path along
with the URLs that should be analysed::

    python scrape_and_generate.py output.docx \
        https://example.com/post-one \
        https://example.com/post-two

Alternatively, pass ``--urls-file`` with the path to a text file that
contains one URL per line.
"""

from __future__ import annotations

import argparse
import dataclasses
import logging
import re
from collections import Counter
from pathlib import Path
from typing import List, Optional, Sequence

import requests
from bs4 import BeautifulSoup
from docx import Document
from sklearn.feature_extraction.text import TfidfVectorizer


LOGGER = logging.getLogger(__name__)
USER_AGENT = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/120.0.0.0 Safari/537.36"
)
DEFAULT_TIMEOUT = 20


@dataclasses.dataclass
class SourceArticle:
    """Container for the metadata and textual content of a source URL."""

    url: str
    title: str
    text: str
    keywords: List[str]
    summary: str
    error: Optional[str] = None


def read_urls(args: argparse.Namespace) -> List[str]:
    """Collect the list of URLs from CLI arguments or an input file."""

    urls: List[str] = []
    if args.urls:
        urls.extend(args.urls)
    if args.urls_file:
        path = Path(args.urls_file)
        file_urls = [line.strip() for line in path.read_text().splitlines() if line.strip()]
        urls.extend(file_urls)
    # De-duplicate while preserving order
    seen = set()
    ordered_urls = []
    for url in urls:
        if url not in seen:
            ordered_urls.append(url)
            seen.add(url)
    return ordered_urls


def fetch_html(url: str) -> str:
    """Download the HTML document at ``url`` and return its text."""

    LOGGER.info("Fetching %s", url)
    response = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=DEFAULT_TIMEOUT)
    response.raise_for_status()
    return response.text


def extract_article_text(html: str) -> tuple[str, str]:
    """Extract the article title and body text from raw HTML."""

    soup = BeautifulSoup(html, "html.parser")
    title = soup.title.string.strip() if soup.title and soup.title.string else "Untitled"

    # Prioritise article tags, otherwise fall back to paragraph extraction.
    article_nodes = soup.find_all("article")
    paragraphs: List[str] = []
    if article_nodes:
        for node in article_nodes:
            paragraphs.extend(_extract_paragraphs(node))
    else:
        paragraphs.extend(_extract_paragraphs(soup))

    cleaned_paragraphs = [para for para in paragraphs if len(para.split()) > 5]
    text = "\n\n".join(cleaned_paragraphs)
    return title, text


def _extract_paragraphs(node: BeautifulSoup) -> List[str]:
    """Return cleaned paragraph text from ``node``."""

    paragraphs: List[str] = []
    for para in node.find_all("p"):
        content = para.get_text(separator=" ", strip=True)
        if content:
            paragraphs.append(_normalise_whitespace(content))
    return paragraphs


def _normalise_whitespace(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def sentence_tokenise(text: str) -> List[str]:
    """Split the text into sentences using punctuation heuristics."""

    sentence_endings = re.compile(r"(?<=[.!?])\s+")
    raw_sentences = sentence_endings.split(_normalise_whitespace(text))
    sentences = [sentence.strip() for sentence in raw_sentences if sentence.strip()]
    return sentences


def summarise(text: str, max_sentences: int = 5) -> str:
    """Create a frequency-based summary of ``text``."""

    sentences = sentence_tokenise(text)
    if not sentences:
        return ""

    # Compute word frequencies ignoring stopwords.
    words = re.findall(r"[A-Za-z][A-Za-z'-]+", text.lower())
    stopwords = _load_stopwords()
    filtered_words = [word for word in words if word not in stopwords]
    if not filtered_words:
        filtered_words = words

    frequency = Counter(filtered_words)
    max_frequency = max(frequency.values()) if frequency else 1
    for word in frequency:
        frequency[word] /= max_frequency

    sentence_scores = []
    for index, sentence in enumerate(sentences):
        sentence_words = re.findall(r"[A-Za-z][A-Za-z'-]+", sentence.lower())
        score = sum(frequency.get(word, 0.0) for word in sentence_words)
        sentence_scores.append((index, score, sentence))

    top_sentences = sorted(sentence_scores, key=lambda item: item[1], reverse=True)[:max_sentences]
    ordered_sentences = [sentence for index, _, sentence in sorted(top_sentences, key=lambda item: item[0])]
    return " ".join(ordered_sentences)


def _load_stopwords() -> set[str]:
    """Return a small collection of English stopwords."""

    return {
        "a",
        "an",
        "and",
        "are",
        "as",
        "at",
        "be",
        "but",
        "by",
        "for",
        "if",
        "in",
        "into",
        "is",
        "it",
        "no",
        "not",
        "of",
        "on",
        "or",
        "such",
        "that",
        "the",
        "their",
        "then",
        "there",
        "these",
        "they",
        "this",
        "to",
        "was",
        "will",
        "with",
    }


def extract_keywords(texts: Sequence[str], top_n: int = 10) -> List[List[str]]:
    """Generate a list of SEO-friendly keywords for each text."""

    if not any(text.strip() for text in texts):
        return [[] for _ in texts]

    vectorizer = TfidfVectorizer(stop_words="english", ngram_range=(1, 2), max_features=5000)
    tfidf_matrix = vectorizer.fit_transform(texts)
    feature_names = vectorizer.get_feature_names_out()

    keywords_per_doc: List[List[str]] = []
    for doc_index in range(tfidf_matrix.shape[0]):
        row = tfidf_matrix.getrow(doc_index)
        if row.nnz == 0:
            keywords_per_doc.append([])
            continue
        indices = row.indices
        data = row.data
        top_indices = data.argsort()[::-1][:top_n]
        keywords = [feature_names[indices[i]] for i in top_indices]
        keywords_per_doc.append(keywords)
    return keywords_per_doc


def build_sources(urls: Sequence[str]) -> List[SourceArticle]:
    records: List[SourceArticle] = []
    raw_texts: List[str] = []

    for url in urls:
        try:
            html = fetch_html(url)
            title, text = extract_article_text(html)
            raw_texts.append(text)
            records.append(
                SourceArticle(
                    url=url,
                    title=title,
                    text=text,
                    keywords=[],
                    summary="",
                )
            )
        except Exception as exc:  # pragma: no cover - defensive logging
            LOGGER.error("Failed to process %s: %s", url, exc)
            records.append(
                SourceArticle(
                    url=url,
                    title="Unavailable",
                    text="",
                    keywords=[],
                    summary="",
                    error=str(exc),
                )
            )
            raw_texts.append("")

    keywords_by_article = extract_keywords(raw_texts)

    for record, keywords in zip(records, keywords_by_article):
        record.keywords = keywords
        if record.text:
            record.summary = summarise(record.text)
        elif record.error:
            record.summary = (
                "The content from this source could not be retrieved automatically. "
                "Please review the original link for details."
            )
    return records


def generate_article(
    sources: Sequence[SourceArticle],
    extra_keywords: Sequence[str] | None = None,
) -> Document:
    """Compose the consolidated article and return a Word document."""

    document = Document()

    master_keywords = _collect_master_keywords(sources, extra_keywords)

    document.add_heading("Consolidated Insights", level=1)
    intro_paragraph = document.add_paragraph()
    intro_paragraph.add_run(
        "This article curates perspectives from multiple sources to "
        "offer an updated take on the topic. Key focus areas include "
    )
    if master_keywords:
        intro_paragraph.add_run(", ".join(master_keywords[:8])).bold = True
    else:
        intro_paragraph.add_run("emerging themes")
    intro_paragraph.add_run(".\n\nThe following sections synthesise their findings and insights.")

    for source in sources:
        document.add_heading(source.title, level=2)
        section_paragraph = document.add_paragraph()
        if source.summary:
            section_paragraph.add_run(source.summary + " ")
        else:
            section_paragraph.add_run(
                "Detailed insights were gathered from the source, but a "
                "concise summary could not be produced automatically. "
            )
        if source.keywords:
            document.add_paragraph(
                "SEO keywords: " + ", ".join(source.keywords[:10]), style="Intense Quote"
            )
        document.add_paragraph(f"Original article: {source.url}")

    if extra_keywords:
        keyword_note = document.add_paragraph()
        keyword_note.add_run("Additional SEO focus areas: ").bold = True
        keyword_note.add_run(", ".join(dict.fromkeys(extra_keywords)))

    document.add_heading("Synthesis", level=2)
    synthesis_paragraph = document.add_paragraph()
    synthesis_paragraph.add_run(
        "By cross-referencing the shared themes, the combined narrative "
        "reveals overarching trends and actionable takeaways."
    )
    synthesis_paragraph.add_run(
        " The selected keywords reinforce the topical relevance and "
        "support search visibility across related queries."
    )

    document.add_heading("References", level=2)
    for index, source in enumerate(sources, start=1):
        document.add_paragraph(f"[{index}] {source.title} — {source.url}", style="List Number")

    return document


def _collect_master_keywords(
    sources: Sequence[SourceArticle],
    extra_keywords: Sequence[str] | None = None,
    limit: int = 20,
) -> List[str]:
    keyword_counter = Counter()
    for source in sources:
        keyword_counter.update(source.keywords)
    ordered_keywords = [keyword for keyword, _ in keyword_counter.most_common(limit)]
    if extra_keywords:
        for keyword in extra_keywords:
            if keyword not in ordered_keywords:
                ordered_keywords.append(keyword)
    max_items = limit + (len(extra_keywords) if extra_keywords else 0)
    return ordered_keywords[:max_items]


def save_document(document: Document, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Scrape URLs and generate a consolidated article.")
    parser.add_argument("output", type=Path, help="Path to the output .docx file")
    parser.add_argument("urls", nargs="*", help="List of URLs to analyse")
    parser.add_argument(
        "--urls-file",
        type=Path,
        help="Optional path to a text file containing URLs (one per line)",
    )
    parser.add_argument(
        "--log-level",
        default="INFO",
        choices=["DEBUG", "INFO", "WARNING", "ERROR", "CRITICAL"],
        help="Logging verbosity",
    )
    parser.add_argument(
        "--extra-keyword",
        action="append",
        default=[],
        help="Additional SEO keyword to weave into the generated article. Repeat the flag for multiple keywords.",
    )
    return parser.parse_args(argv)


def run_pipeline(
    output_path: Path,
    urls: Sequence[str],
    extra_keywords: Sequence[str] | None = None,
) -> Path:
    """Execute the scraping and article-generation workflow."""

    if not urls:
        raise ValueError("At least one URL must be provided to build the article.")

    sources = build_sources(urls)
    document = generate_article(sources, extra_keywords)
    save_document(document, output_path)
    LOGGER.info("Article saved to %s", output_path)
    return output_path


def main(argv: Sequence[str] | None = None) -> None:
    args = parse_args(argv)
    logging.basicConfig(level=getattr(logging, args.log_level))
    urls = read_urls(args)
    if not urls:
        raise SystemExit("No URLs were provided. Provide URLs as arguments or via --urls-file.")

    run_pipeline(args.output, urls, args.extra_keyword)


if __name__ == "__main__":
    main()
