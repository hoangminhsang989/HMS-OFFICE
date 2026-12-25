use pyo3::exceptions::PyValueError;
use pyo3::prelude::*;
use std::path::Path;

pub mod mail_msg;
pub mod note_pack;
mod ppt_frame;
mod ppt_inherit;
mod ppt_keep;
mod ppt_legacy;
mod ppt_look;
mod ppt_object;
pub mod ppt_ooxml;
mod ppt_outline;
mod ppt_rich;
pub mod pub_pack;
mod safe_write;
mod word_doc;
mod word_keep;
pub mod word_ooxml;
pub mod word_page_layout;
mod word_rtf;
mod word_styles;
mod xml_util;

pub use hms_shared::{excel_formula_xll_calc, office_chart_engine};

#[pyfunction]
fn version() -> &'static str {
    env!("CARGO_PKG_VERSION")
}

#[pyfunction]
fn suite_brand() -> &'static str {
    "HMS-ESUITE"
}

#[pyfunction]
fn word_read_docx_json(path: &str) -> PyResult<String> {
    let doc = word_ooxml::read_docx_file(Path::new(path)).map_err(PyValueError::new_err)?;
    serde_json::to_string(&doc).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn word_read_docx_bytes_json(data: &[u8]) -> PyResult<String> {
    let doc = word_ooxml::read_docx_bytes(data).map_err(PyValueError::new_err)?;
    serde_json::to_string(&doc).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn word_write_docx_json(doc_json: &str, path: &str, is_template: bool) -> PyResult<()> {
    let doc: word_ooxml::WordDocumentModel =
        serde_json::from_str(doc_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    word_ooxml::write_docx_file(&doc, Path::new(path), is_template).map_err(PyValueError::new_err)
}

/// Write the document into the file it was read from, `original`; what did not change stays as it was.
/// `base_json` is the model as it was after reading. A file that cannot be kept like that is an error that
/// starts with "cannot keep", or with `anew` it is written new, without what the model does not know.
#[pyfunction]
#[pyo3(signature = (doc_json, base_json, original, path, is_template, anew = false))]
fn word_write_docx_keeping(
    doc_json: &str,
    base_json: &str,
    original: &[u8],
    path: &str,
    is_template: bool,
    anew: bool,
) -> PyResult<()> {
    let parse = |json: &str| {
        serde_json::from_str::<word_ooxml::WordDocumentModel>(json)
            .map_err(|e| PyValueError::new_err(e.to_string()))
    };
    let doc = parse(doc_json)?;
    let macros = path.to_lowercase().ends_with('m');
    let bytes = word_keep::merge(&doc, &parse(base_json)?, original, is_template)
        .or_else(|e| {
            if anew {
                word_ooxml::write_docx_bytes(&doc, is_template)
            } else {
                Err(format!("cannot keep: {e}"))
            }
        })
        .and_then(|bytes| word_keep::set_macros(&bytes, macros, is_template))
        .map_err(PyValueError::new_err)?;
    safe_write::write_file(Path::new(path), &bytes)
        .map_err(|e| PyValueError::new_err(format!("Write failed: {e}")))
}

#[pyfunction]
fn word_to_docx_bytes(doc_json: &str, is_template: bool) -> PyResult<Vec<u8>> {
    let doc: word_ooxml::WordDocumentModel =
        serde_json::from_str(doc_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    word_ooxml::write_docx_bytes(&doc, is_template).map_err(PyValueError::new_err)
}

#[pyfunction]
fn word_read_rtf_json(path: &str) -> PyResult<String> {
    let text = std::fs::read_to_string(path).map_err(|e| PyValueError::new_err(e.to_string()))?;
    let doc = word_ooxml::rtf_to_doc(&text);
    serde_json::to_string(&doc).map_err(|e| PyValueError::new_err(e.to_string()))
}

/// Read an RTF file, which may contain bytes of any code page.
#[pyfunction]
fn word_read_rtf_bytes_json(data: &[u8]) -> PyResult<String> {
    let doc = word_rtf::read(data).map_err(PyValueError::new_err)?;
    serde_json::to_string(&doc).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn word_write_rtf_json(doc_json: &str, path: &str) -> PyResult<()> {
    let doc: word_ooxml::WordDocumentModel =
        serde_json::from_str(doc_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    let rtf = word_ooxml::doc_to_rtf(&doc);
    safe_write::write_file(std::path::Path::new(path), rtf.as_bytes())
        .map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn word_read_legacy_doc_json(path: &str) -> PyResult<String> {
    let doc = word_ooxml::extract_legacy_doc(Path::new(path)).map_err(PyValueError::new_err)?;
    serde_json::to_string(&doc).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn word_evaluate_docx_page_layout_json(path: &str) -> PyResult<String> {
    let res = word_page_layout::evaluate_docx_file_layout(Path::new(path))
        .map_err(|e| PyValueError::new_err(e.to_string()))?;
    serde_json::to_string(&res).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn word_evaluate_page_layout_rules_json(req_json: &str) -> PyResult<String> {
    let res = word_page_layout::evaluate_layout_rules_json(req_json)
        .map_err(|e| PyValueError::new_err(e.to_string()))?;
    serde_json::to_string(&res).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn chart_evaluate_axis_scale_json(req_json: &str) -> PyResult<String> {
    let res = office_chart_engine::evaluate_axis_scale_json(req_json)
        .map_err(|e| PyValueError::new_err(e.to_string()))?;
    serde_json::to_string(&res).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn chart_evaluate_trendline_json(req_json: &str) -> PyResult<String> {
    let res = office_chart_engine::evaluate_trendline_json(req_json)
        .map_err(|e| PyValueError::new_err(e.to_string()))?;
    serde_json::to_string(&res).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn chart_evaluate_error_bars_json(req_json: &str) -> PyResult<String> {
    let res = office_chart_engine::evaluate_error_bars_json(req_json)
        .map_err(|e| PyValueError::new_err(e.to_string()))?;
    serde_json::to_string(&res).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn excel_evaluate_calc_probe_json(req_json: &str) -> PyResult<String> {
    let res = excel_formula_xll_calc::evaluate_calc_probe_json(req_json)
        .map_err(PyValueError::new_err)?;
    serde_json::to_string(&res).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn ppt_read_pptx_json(path: &str) -> PyResult<String> {
    let deck = ppt_ooxml::read_pptx_file(Path::new(path)).map_err(PyValueError::new_err)?;
    serde_json::to_string(&deck).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn ppt_read_pptx_bytes_json(data: &[u8]) -> PyResult<String> {
    let deck = ppt_ooxml::read_pptx_bytes(data).map_err(PyValueError::new_err)?;
    serde_json::to_string(&deck).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn ppt_write_pptx_json(deck_json: &str, path: &str, is_template: bool) -> PyResult<()> {
    let deck: ppt_ooxml::PptDeckModel =
        serde_json::from_str(deck_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    ppt_ooxml::write_pptx_file(&deck, Path::new(path), is_template).map_err(PyValueError::new_err)
}

#[pyfunction]
fn ppt_to_pptx_bytes(deck_json: &str, is_template: bool) -> PyResult<Vec<u8>> {
    let deck: ppt_ooxml::PptDeckModel =
        serde_json::from_str(deck_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    ppt_ooxml::write_pptx_bytes(&deck, is_template).map_err(PyValueError::new_err)
}

/// The format of each paragraph of an element, or `None` if all of its text has the same one.
#[pyfunction]
fn ppt_rich_text_json(element_json: &str) -> PyResult<Option<String>> {
    let error = |e: serde_json::Error| PyValueError::new_err(e.to_string());
    let el: ppt_ooxml::PptElement = serde_json::from_str(element_json).map_err(error)?;
    ppt_rich::rich_text(&el)
        .map(|text| serde_json::to_string(&text).map_err(error))
        .transpose()
}

/// A table after rows and columns were added or deleted. `rows` and `cols` have the old place of
/// each one, or `None` for a new one.
#[pyfunction]
fn ppt_edit_table_json(
    element_json: &str,
    rows: Vec<Option<usize>>,
    cols: Vec<Option<usize>>,
    text: Vec<Vec<String>>,
) -> PyResult<String> {
    let error = |e: serde_json::Error| PyValueError::new_err(e.to_string());
    let el: ppt_ooxml::PptElement = serde_json::from_str(element_json).map_err(error)?;
    serde_json::to_string(&ppt_frame::edit_table(el, &rows, &cols, text)).map_err(error)
}

#[pyfunction]
fn ppt_read_legacy_ppt_json(path: &str) -> PyResult<String> {
    let deck = ppt_ooxml::extract_legacy_ppt(Path::new(path)).map_err(PyValueError::new_err)?;
    serde_json::to_string(&deck).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn outlok_read_msg_json(path: &str) -> PyResult<String> {
    let msg = mail_msg::read_msg_file(Path::new(path)).map_err(PyValueError::new_err)?;
    serde_json::to_string(&msg).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn outlok_read_msg_attachments(path: &str) -> PyResult<Vec<(String, Vec<u8>)>> {
    mail_msg::read_msg_attachments(Path::new(path)).map_err(PyValueError::new_err)
}

#[pyfunction]
fn outlok_parse_ics_json(text: &str) -> PyResult<String> {
    serde_json::to_string(&mail_msg::parse_ics(text))
        .map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn outlok_build_ics(events_json: &str) -> PyResult<String> {
    let evs: Vec<mail_msg::CalendarEvent> =
        serde_json::from_str(events_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    Ok(mail_msg::build_ics(&evs))
}

#[pyfunction]
fn outlok_parse_vcf_json(text: &str) -> PyResult<String> {
    serde_json::to_string(&mail_msg::parse_vcf(text))
        .map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn outlok_build_vcf(cards_json: &str) -> PyResult<String> {
    let cards: Vec<mail_msg::ContactCard> =
        serde_json::from_str(cards_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    Ok(mail_msg::build_vcf(&cards))
}

#[pyfunction]
fn outlok_normalize_thread_subject(subject: &str) -> String {
    mail_msg::normalize_thread_subject(subject)
}

#[pyfunction]
fn outlok_parse_mbox_json(text: &str) -> PyResult<String> {
    serde_json::to_string(&mail_msg::parse_mbox(text))
        .map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn outlok_build_mbox(msgs_json: &str) -> PyResult<String> {
    let msgs: Vec<mail_msg::ParsedMsg> =
        serde_json::from_str(msgs_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    Ok(mail_msg::build_mbox(&msgs))
}

#[pyfunction]
fn outlok_decode_mime_header(raw: &str) -> String {
    mail_msg::decode_mime_header(raw)
}

#[pyfunction]
fn onote_read_hnote_json(path: &str) -> PyResult<String> {
    let nb = note_pack::read_hnote_file(Path::new(path)).map_err(PyValueError::new_err)?;
    serde_json::to_string(&nb).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn onote_write_hnote_json(nb_json: &str, path: &str) -> PyResult<()> {
    let nb: note_pack::NotebookModel =
        serde_json::from_str(nb_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    note_pack::write_hnote_file(&nb, Path::new(path)).map_err(PyValueError::new_err)
}

#[pyfunction]
fn onote_search_json(nb_json: &str, query: &str) -> PyResult<String> {
    let nb: note_pack::NotebookModel =
        serde_json::from_str(nb_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    serde_json::to_string(&note_pack::search_notebook(&nb, query))
        .map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn onote_page_markdown(page_json: &str) -> PyResult<String> {
    let page: note_pack::NotePage =
        serde_json::from_str(page_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    Ok(note_pack::page_to_markdown(&page))
}

#[pyfunction]
fn onote_find_backlinks_json(nb_json: &str, target_page_id: &str) -> PyResult<String> {
    let nb: note_pack::NotebookModel =
        serde_json::from_str(nb_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    serde_json::to_string(&note_pack::find_backlinks(&nb, target_page_id))
        .map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn publi_read_hpub_json(path: &str) -> PyResult<String> {
    let d = pub_pack::read_hpub_file(Path::new(path)).map_err(PyValueError::new_err)?;
    serde_json::to_string(&d).map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn publi_write_hpub_json(pub_json: &str, path: &str) -> PyResult<()> {
    let d: pub_pack::PubDocModel =
        serde_json::from_str(pub_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    pub_pack::write_hpub_file(&d, Path::new(path)).map_err(PyValueError::new_err)
}

#[pyfunction]
fn publi_page_svg(pub_json: &str, page_idx: usize) -> PyResult<String> {
    let d: pub_pack::PubDocModel =
        serde_json::from_str(pub_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    Ok(pub_pack::page_to_svg(&d, page_idx))
}

#[pyfunction]
fn publi_preflight_json(pub_json: &str) -> PyResult<String> {
    let d: pub_pack::PubDocModel =
        serde_json::from_str(pub_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    serde_json::to_string(&pub_pack::preflight_check(&d))
        .map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pyfunction]
fn publi_booklet_order(page_count: usize) -> Vec<(usize, usize)> {
    pub_pack::build_booklet_imposition_order(page_count)
}

#[pyfunction]
fn publi_ink_coverage_json(pub_json: &str) -> PyResult<String> {
    let d: pub_pack::PubDocModel =
        serde_json::from_str(pub_json).map_err(|e| PyValueError::new_err(e.to_string()))?;
    serde_json::to_string(&pub_pack::estimate_ink_coverage(&d))
        .map_err(|e| PyValueError::new_err(e.to_string()))
}

#[pymodule]
fn hms_office_core(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_function(wrap_pyfunction!(version, m)?)?;
    m.add_function(wrap_pyfunction!(suite_brand, m)?)?;
    m.add_function(wrap_pyfunction!(word_read_docx_json, m)?)?;
    m.add_function(wrap_pyfunction!(word_read_docx_bytes_json, m)?)?;
    m.add_function(wrap_pyfunction!(word_write_docx_json, m)?)?;
    m.add_function(wrap_pyfunction!(word_to_docx_bytes, m)?)?;
    m.add_function(wrap_pyfunction!(word_write_docx_keeping, m)?)?;
    m.add_function(wrap_pyfunction!(word_read_rtf_json, m)?)?;
    m.add_function(wrap_pyfunction!(word_read_rtf_bytes_json, m)?)?;
    m.add_function(wrap_pyfunction!(word_write_rtf_json, m)?)?;
    m.add_function(wrap_pyfunction!(word_read_legacy_doc_json, m)?)?;
    m.add_function(wrap_pyfunction!(word_evaluate_docx_page_layout_json, m)?)?;
    m.add_function(wrap_pyfunction!(word_evaluate_page_layout_rules_json, m)?)?;
    m.add_function(wrap_pyfunction!(chart_evaluate_axis_scale_json, m)?)?;
    m.add_function(wrap_pyfunction!(chart_evaluate_trendline_json, m)?)?;
    m.add_function(wrap_pyfunction!(chart_evaluate_error_bars_json, m)?)?;
    m.add_function(wrap_pyfunction!(excel_evaluate_calc_probe_json, m)?)?;
    m.add_function(wrap_pyfunction!(ppt_read_pptx_json, m)?)?;
    m.add_function(wrap_pyfunction!(ppt_read_pptx_bytes_json, m)?)?;
    m.add_function(wrap_pyfunction!(ppt_write_pptx_json, m)?)?;
    m.add_function(wrap_pyfunction!(ppt_to_pptx_bytes, m)?)?;
    m.add_function(wrap_pyfunction!(ppt_rich_text_json, m)?)?;
    m.add_function(wrap_pyfunction!(ppt_edit_table_json, m)?)?;
    m.add_function(wrap_pyfunction!(ppt_read_legacy_ppt_json, m)?)?;
    m.add_function(wrap_pyfunction!(outlok_read_msg_json, m)?)?;
    m.add_function(wrap_pyfunction!(outlok_read_msg_attachments, m)?)?;
    m.add_function(wrap_pyfunction!(outlok_parse_ics_json, m)?)?;
    m.add_function(wrap_pyfunction!(outlok_build_ics, m)?)?;
    m.add_function(wrap_pyfunction!(outlok_parse_vcf_json, m)?)?;
    m.add_function(wrap_pyfunction!(outlok_build_vcf, m)?)?;
    m.add_function(wrap_pyfunction!(outlok_normalize_thread_subject, m)?)?;
    m.add_function(wrap_pyfunction!(outlok_parse_mbox_json, m)?)?;
    m.add_function(wrap_pyfunction!(outlok_build_mbox, m)?)?;
    m.add_function(wrap_pyfunction!(outlok_decode_mime_header, m)?)?;
    m.add_function(wrap_pyfunction!(onote_read_hnote_json, m)?)?;
    m.add_function(wrap_pyfunction!(onote_write_hnote_json, m)?)?;
    m.add_function(wrap_pyfunction!(onote_search_json, m)?)?;
    m.add_function(wrap_pyfunction!(onote_page_markdown, m)?)?;
    m.add_function(wrap_pyfunction!(onote_find_backlinks_json, m)?)?;
    m.add_function(wrap_pyfunction!(publi_read_hpub_json, m)?)?;
    m.add_function(wrap_pyfunction!(publi_write_hpub_json, m)?)?;
    m.add_function(wrap_pyfunction!(publi_page_svg, m)?)?;
    m.add_function(wrap_pyfunction!(publi_preflight_json, m)?)?;
    m.add_function(wrap_pyfunction!(publi_booklet_order, m)?)?;
    m.add_function(wrap_pyfunction!(publi_ink_coverage_json, m)?)?;
    Ok(())
}
