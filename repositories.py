"""Collect open documents and bibliographic metadata from selected repositories."""

import http.client
from collections import deque
from html.parser import HTMLParser
from urllib.parse import parse_qsl, urlencode, urljoin, urlsplit, urlunsplit
from xml.etree import ElementTree

from pypdf.errors import PyPdfError

from analysis_engine import download_public, public_document
from evidence import YEAR, doi_for


OAI = "{http://www.openarchives.org/OAI/2.0/}"
DC = "{http://purl.org/dc/elements/1.1/}"
DOWNLOAD_ERRORS = (ValueError, OSError, http.client.HTTPException, LookupError, PyPdfError)


class RepositoryPage(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.meta = {}
        self.links = []
        self.pdf_links = []

    def handle_starttag(self, tag, attrs):
        values = dict(attrs)
        if tag == "meta":
            name = str(values.get("name") or values.get("property") or "").lower()
            content = values.get("content")
            if name and content:
                self.meta.setdefault(name, []).append(content.strip())
        if tag == "a" and values.get("href"):
            self.links.append(values["href"])
        if tag == "link" and values.get("href") and values.get("type") == "application/pdf":
            self.pdf_links.append(values["href"])


def is_file(url):
    try:
        path = urlsplit(url).path.lower()
    except ValueError:
        return False
    return path.endswith((".pdf", ".docx")) or any(
        part in path for part in ("/bitstreams/", "/bitstream/", "/download", "/article/viewfile/")
    )


def publication_metadata(meta):
    def first(*names):
        return next((meta[name][0] for name in names if meta.get(name)), "")

    date = first("citation_publication_date", "citation_date", "dc.date", "dcterms.issued")
    dois = (doi_for(value) for name in ("citation_doi", "dc.identifier.doi", "dc.identifier")
            for value in meta.get(name, []))
    return {
        "title": first("citation_title", "dc.title"),
        "authors": meta.get("citation_author", meta.get("dc.creator", []))[:30],
        "doi": next((doi for doi in dois if doi), ""),
        "date": date[:32] if YEAR.search(date) else "",
    }


def request_oai(endpoint, **parameters):
    parts = urlsplit(endpoint)
    query = dict(parse_qsl(parts.query))
    for name in ("verb", "metadataPrefix", "resumptionToken", "set", "from", "until", "identifier"):
        query.pop(name, None)
    query.update(parameters)
    url = urlunsplit((parts.scheme, parts.netloc, parts.path, urlencode(query), ""))
    raw, _, _, _ = download_public(url)
    if b"<!DOCTYPE" in raw.upper() or b"<!ENTITY" in raw.upper():
        raise ValueError("XML містить непідтримувані оголошення.")
    return ElementTree.fromstring(raw)


def read_repository(url, mode, maximum, options, stop, step):
    report = {"url": url, "records": 0, "imported": 0, "unavailable": 0, "limited": False}
    documents, downloaded = [], set()

    def import_file(href, meta, record_url=""):
        if href in downloaded:
            return False
        downloaded.add(href)
        if len(downloaded) > maximum * 5 or stop.is_set():
            return False
        try:
            document = public_document(href, meta.get("title", ""), options, files_only=True)
        except DOWNLOAD_ERRORS:
            return False
        document.metadata.update({key: value for key, value in meta.items() if value})
        if record_url:
            document.metadata["record_url"] = record_url
        documents.append(document)
        report["imported"] += 1
        return True

    def read_page(href):
        raw, media, charset, _ = download_public(href)
        if media not in {"text/html", "application/xhtml+xml", "text/plain"}:
            raise ValueError("Очікувалася сторінка каталогу.")
        page = RepositoryPage()
        page.feed(raw.decode(charset, errors="replace"))
        return page

    def read_record(href, meta):
        if is_file(href):
            return import_file(href, meta)
        try:
            page = read_page(href)
        except DOWNLOAD_ERRORS:
            return False
        merged = dict(meta)
        merged.update({key: value for key, value in publication_metadata(page.meta).items() if value})
        files = page.meta.get("citation_pdf_url", []) + [item for item in page.links if is_file(item)]
        return any(import_file(urljoin(href, file), merged, href) for file in dict.fromkeys(files[:20]))

    try:
        if mode == "oai":
            parameters = {"verb": "ListRecords", "metadataPrefix": "oai_dc"}
            for _ in range(20):
                if stop.is_set() or report["records"] >= maximum:
                    break
                root = request_oai(url, **parameters)
                if root.tag != OAI + "OAI-PMH":
                    raise ValueError("Адреса не відповідає протоколу OAI-PMH.")
                error = root.find(OAI + "error")
                if error is not None and error.get("code") != "noRecordsMatch":
                    raise ValueError("OAI-PMH повернув помилку " + str(error.get("code", "")))
                for record in root.findall(f"{OAI}ListRecords/{OAI}record"):
                    if stop.is_set() or report["records"] >= maximum:
                        report["limited"] = True
                        break
                    metadata = record.find(OAI + "metadata")
                    if metadata is None:
                        continue
                    report["records"] += 1
                    step(report["records"])
                    values = {}
                    for entry in metadata.iter():
                        if entry.tag.startswith(DC) and entry.text:
                            values.setdefault("dc." + entry.tag.removeprefix(DC), []).append(entry.text.strip())
                    meta = publication_metadata(values)
                    links = values.get("dc.identifier", []) + values.get("dc.relation", [])
                    ordered = sorted({link for link in links if link.startswith("https://")}, key=lambda link: not is_file(link))
                    found = any(read_record(href, meta) for href in ordered[:5])
                    report["unavailable"] += not found
                token = root.findtext(f"{OAI}ListRecords/{OAI}resumptionToken")
                if not token:
                    break
                report["limited"] = report["records"] >= maximum
                parameters = {"verb": "ListRecords", "resumptionToken": token}
        else:
            host = urlsplit(url).hostname
            queue = deque([(url, 0)])
            visited = set()
            while queue and len(visited) < maximum * 3 and report["records"] < maximum and not stop.is_set():
                href, depth = queue.popleft()
                if href in visited:
                    continue
                visited.add(href)
                if is_file(href):
                    report["records"] += 1
                    step(report["records"])
                    report["unavailable"] += not import_file(href, {})
                    continue
                try:
                    page = read_page(href)
                except DOWNLOAD_ERRORS:
                    if depth == 0:
                        raise
                    continue
                meta = publication_metadata(page.meta)
                pdf = page.meta.get("citation_pdf_url", [])
                if pdf:
                    report["records"] += 1
                    step(report["records"])
                    report["unavailable"] += not any(import_file(urljoin(href, item), meta, href) for item in pdf[:5])
                    continue
                if depth >= 2:
                    continue
                for link in page.links:
                    target = urljoin(href, link).split("#", 1)[0]
                    try:
                        parts = urlsplit(target)
                        if parts.scheme == "https" and (is_file(target) or (
                            parts.hostname == host and any(fragment in parts.path.lower()
                            for fragment in ("/handle/", "/items/", "/record/", "/article/", "/collections/"))
                        )):
                            queue.append((target, depth + 1))
                    except ValueError:
                        continue
            report["limited"] = bool(queue) and not stop.is_set()
    except (*DOWNLOAD_ERRORS, ElementTree.ParseError) as error:
        report["problem"] = str(error) if isinstance(error, ValueError) else "Не вдалося прочитати віддалений репозитарій."
    return documents, report
