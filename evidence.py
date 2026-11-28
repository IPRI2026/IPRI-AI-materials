"""Normalization, document metadata and review calculations."""

import hashlib
import io
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass

from PIL import Image, ImageOps


# Common Cyrillic and Greek glyphs that resemble Latin letters.
LOOKALIKES = str.maketrans({
    **dict(zip("АВСЕНІЈКМОРЅТХУ", "ABCEHIJKMOPSTXY")),
    **dict(zip("аеорсухіјѕһԁԛӏ", "aeopcyxijshdql")),
    **dict(zip("ΑΒΕΖΗΙΚΜΝΟΡΤΥΧ", "ABEZHIKMNOPTYX")),
    **dict(zip("οριϲ", "opic")),
})
INVISIBLE = re.compile(r"[\u00ad\u034f\u061c\u180e\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff]")
DOI = re.compile(r"10\.\d{4,9}/[-._;()/:A-Z0-9]+", re.I)
YEAR = re.compile(r"\b(?:19|20)\d{2}\b")
WORDLIKE = re.compile(r"[^\W\d_]{3,}", re.UNICODE)
COUNTED_KINDS = {"exact", "normalized", "near", "citation"}


def word_key(word):
    return word.lower().replace("’", "'").replace("ʼ", "'")


def visual_key(word):
    return word_key(INVISIBLE.sub("", word).translate(LOOKALIKES))


def doi_for(value):
    found = DOI.search(value)
    if not found:
        return ""
    value = found.group().rstrip(".,;")
    while value.endswith(")") and value.count(")") > value.count("("):
        value = value[:-1]
    return value.lower()


def plain_key(text):
    return " ".join(re.findall(r"\w+", unicodedata.normalize("NFKC", text).casefold()))


def author_names(value):
    return [part.strip() for part in re.split(r"\s*;\s*|\s+\band\b\s+", value, flags=re.I) if part.strip()]


def author_key(value):
    words = WORDLIKE.findall(value.casefold())
    if not words:
        return ""
    return words[0] if "," in value else words[-1]


def authors_overlap(left, right):
    return sorted(({author_key(name) for name in left} & {author_key(name) for name in right}) - {""})


def work_key(source):
    doi = source.get("doi", "")
    return f"doi:{doi}" if doi else version_key(source)


def version_key(source):
    title = plain_key(source.get("title", ""))
    authors = sorted({author_key(author) for author in source.get("authors", [])} - {""})
    if len(title) >= 18 and authors:
        return "work:" + title + "|" + "|".join(authors)
    return "file:" + (source.get("url") or source["name"])


def link_versions(matches):
    known = defaultdict(set)
    for match in matches:
        meta = match["source_meta"]
        alias = version_key(meta)
        if meta.get("doi") and alias.startswith("work:"):
            known[alias].add(match["source_key"])
    for match in matches:
        candidates = known.get(match["source_key"], ())
        if len(candidates) == 1:
            match["source_key"] = next(iter(candidates))


def metadata_dict(doc):
    return dict(doc.metadata, name=doc.name, url=doc.url)


def span_count(items):
    end = total = 0
    for begin, right in sorted((item["start"], item["end"]) for item in items):
        total += max(0, right - max(begin, end))
        end = max(end, right)
    return total


def subtract_spans(items, masks):
    if not masks:
        return items
    remaining = []
    for item in items:
        fragments = [(item["start"], item["end"])]
        for start, end in masks:
            trimmed = []
            for left, right in fragments:
                if end <= left or start >= right:
                    trimmed.append((left, right))
                else:
                    if left < start:
                        trimmed.append((left, start))
                    if end < right:
                        trimmed.append((end, right))
            fragments = trimmed
            if not fragments:
                break
        remaining.extend(dict(item, start=left, end=right) for left, right in fragments)
    return remaining


def report_statistics(words, sections, matches, eligible):
    templates = {(m["start"], m["end"]) for m in matches if m["source_meta"].get("template")
                 and m["kind"] in COUNTED_KINDS}
    quoted = {(m["start"], m["end"]) for m in matches if m.get("quote_excluded")}
    masks = sorted(templates | quoted)
    counted = subtract_spans(
        [m for m in matches if m["kind"] in COUNTED_KINDS and not m.get("excluded")], masks)
    groups = defaultdict(list)
    for match in matches:
        groups[match["source_key"]].append(match)
    sources = []
    for key, group in groups.items():
        versions = {}
        for match in group:
            meta = match["source_meta"]
            versions[(meta["name"], meta["url"])] = meta
        alternatives = sorted(versions.values(), key=lambda meta: (meta.get("date") or "9999", meta["name"]))
        active = [m for m in counted if m["source_key"] == key]
        sources.append({
            "key": key, "versions": alternatives, "matches": len(group),
            "words": span_count(active), "excluded": sum(bool(m.get("excluded")) for m in group),
        })
    sources.sort(key=lambda source: (-source["words"], -source["matches"], source["key"]))
    per_section = []
    for name, start, count in sections:
        within = [dict(m, start=max(start, m["start"]), end=min(start + count, m["end"]))
                  for m in counted if m["end"] > start and m["start"] < start + count]
        per_section.append({"name": name, "words": count, "matched": span_count(within)})
    literal = span_count(m for m in counted if m["kind"] != "near")
    matched = span_count(counted)
    return {
        "literal_words": literal, "matched_words": matched,
        "literal": 100 * literal / words if eligible and words else None,
        "similarity": 100 * matched / words if eligible and words else None,
        "template_words": span_count({"start": start, "end": end} for start, end in templates),
        "source_summary": sources, "section_summary": per_section,
    }


def match_identifier(match):
    basis = repr(tuple(match[field] for field in (
        "kind", "location", "source", "url", "source_location", "start", "end", "fragment", "source_fragment",
    )) + (bool(match["source_meta"].get("template")),))
    return hashlib.sha256(basis.encode()).hexdigest()[:24]


@dataclass
class Figure:
    place: str
    signature: int
    digest: str
    ratio: float
    preview: bytes


def figure_signature(data, place, image=None):
    if image is None:
        image = Image.open(io.BytesIO(data))
    if min(image.size) < 48 or image.width * image.height > 18_000_000:
        return None
    image = ImageOps.exif_transpose(image)
    if "A" in image.getbands():
        rgba = image.convert("RGBA")
        layer = Image.new("RGBA", rgba.size, "white")
        layer.alpha_composite(rgba)
        image = layer
    image = image.convert("RGB")
    ratio = image.width / image.height
    gray = image.convert("L").resize((17, 16), Image.Resampling.LANCZOS)
    signature = 0
    for y in range(16):
        for x in range(16):
            signature = (signature << 1) | int(gray.getpixel((x, y)) > gray.getpixel((x + 1, y)))
    pixels = image.resize((96, 96), Image.Resampling.LANCZOS)
    digest = hashlib.sha256(pixels.tobytes()).hexdigest()
    # Skip blank images and flat fills that have little evidentiary value.
    if max(high - low for low, high in pixels.getextrema()) < 18:
        return None
    image.thumbnail((320, 210), Image.Resampling.LANCZOS)
    buffer = io.BytesIO()
    image.save(buffer, "JPEG", quality=78, optimize=True)
    return Figure(place, signature, digest, ratio, buffer.getvalue())


def figure_distance(left, right):
    if max(left.ratio, right.ratio) / min(left.ratio, right.ratio) > 1.18:
        return None
    distance = (left.signature ^ right.signature).bit_count()
    if left.digest == right.digest:
        return 0
    if min(left.signature.bit_count(), right.signature.bit_count()) < 20:
        return None
    return max(1, distance) if distance <= 20 else None


def table_values(rows):
    return [[str(cell or "").strip() for cell in row] for row in rows if row and any(row)]


def table_signature(rows):
    numbers = re.findall(r"(?<!\w)[-−+]?\d+(?:[.,]\d+)?(?:[eE][-+]?\d+)?", " ".join(
        " ".join(row) for row in rows))
    return [value.replace(",", ".").replace("−", "-") for value in numbers]
