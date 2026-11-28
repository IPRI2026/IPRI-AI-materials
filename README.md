# IPRI AI Materials

Documentation and presentation materials for **IPRI AI**, a tool developed at the Institute for Information Recording of the National Academy of Sciences of Ukraine (IPRI NAS of Ukraine).

## About IPRI AI

IPRI AI helps review research documents for textual similarity and stylistic signals that may be associated with AI-generated writing. It supports document-based analysis and presents findings in a visual report with matched passages and source information when available.

## Main capabilities

- **Textual similarity analysis** against a local reference collection in the baza directory, including exact copies and near matches.
- **Source discovery** using a document's title or DOI, with available online source files considered during analysis.
- **Matched passage review**, so users can compare highlighted text with the corresponding source excerpts.
- **AI-writing style indicators** generated with the Luna model. The displayed estimate includes both characteristic and ambiguous signals.
- **DOCX and PDF document workflows** with downloadable visual reports.

## Materials

The repository is intended for user and presentation materials. The following files can be added under Descrizione/:

- User guide: IPRI AI Посібник користувача.docx
- User guide (PDF): IPRI AI Посібник користувача.pdf
- Presentation: IPRI AI Презентація.pptx
- Test reports: Descrizione/Test/, if included

## Interpreting the results

Similarity and AI-style values are analytical indicators, not a final determination of plagiarism or authorship. Similarity depends on the sources available to the software and on document text extraction. AI-writing detection is probabilistic; results should be reviewed by a qualified person in context.

## Attribution

**Institute for Information Recording of the National Academy of Sciences of Ukraine**  
IPRI NAS of Ukraine

## License

This repository is published under the Apache License 2.0. See the LICENSE file for details.
