use std::collections::HashMap;
use std::io::{Cursor, Write};
use wasm_bindgen::prelude::*;
use wasm_bindgen::JsCast;
use zip::{write::FileOptions, CompressionMethod, ZipWriter};

// #[wasm_bindgen]
#[wasm_bindgen]
pub async fn xlsx_conso_writer_stream(file_content: &str, sink: JsValue) -> Result<(), JsValue> {
    // -------- 1) Parse input and build shared-string table --------
    let mut shared_strings: Vec<String> = Vec::new();
    let mut sst_index: HashMap<String, usize> = HashMap::new();
    let mut sheet_rows: HashMap<&str, Vec<Vec<usize>>> = HashMap::new();
    let mut total_cells: usize = 0;

    // Define headers for each section
    let headers: HashMap<&str, Vec<&str>> = [
        ("FH", vec!["Line number","Record Type","File Type","Upload Type","File Creation Date","File Sequence number","Uploader Type","TFC ID / Organization ID","Total number of Batches","Count of line in file","Data as on","Filler","Filler","Filler","File Hash","Filler","Filler","Filler"]),
        ("BH", vec!["Line number","Record Type","Batch number","Count of Challan/transfer voucher Records","Form number","Transaction Type","Batch Updation Indicator","Original RRR number","Previous RRR number","RRR number","RRR Date","Last TAN of Deductor / Employer / Collector","TAN of Deductor / Employer / Collector","Expected challan record number","PAN of Deductor / Employer","Assessment Yr","Financial Yr","Period","Name of Deductor / Collector","Deductor / Collector Branch/ Division","Deductor / Collector Address1","Deductor / Collector Address2","Deductor / Collector Address3","Deductor / Collector Address4","Deductor / Collector Address5","Deductor / Collector State","Deductor / Collector PIN","Deductor / Collector's Email ID","Deductor / Collector's STD","Deductor / Collector's Telephone number","Change of Address of Deductor / Collector since last Return","Deductor / Collector Type","Name of Person responsible for Deduction / Collection","Designation of the Person responsible for paying Deduction / Collection","Responsible Person's Address1","Responsible Person's Address2","Responsible Person's Address3","Responsible Person's Address4","Responsible Person's Address5","Responsible Person's State","Responsible Person's PIN","Responsible Person's Email ID -1","Remark","Responsible Person's STD CODE","Responsible Person's Telephone number","Change of Address of Responsible person since last Return","Batch Total of - Total of Deposit Amount as per Challan","Mobile no.","Count of Salary Details Records","Batch Total of Gross Total Income as per Salary Detail","AO Approval","AO Approval number","Last Deductor/ Collector Type","State Name","PAO Code","DDO Code","Ministry Name","Ministry Name (Other)","Registration ID","PAO Registration number","DDO Registration number","Record Hash","Employer / Deductor's STD code (Alternate)","Employer / Deductor's Tel-Phone No. (Alternate)","Employer / Deductor Email ID (Alternate)","Responsible Person's STD Code (Alternate)","Responsible Person's Tel-Phone No. (Alternate)","Responsible Person's Email ID (Alternate)","Account Office Identification Number (AIN) of PAO/ TO/ CDDO"]),
        ("CD", vec!["Line number","Record Type","Batch number","Challan-Detail Record number","Count of Deductee / Party Records","NIL Challan Indicator","Challan Updation Indicator","Expected Deductee serial number","Challan Matching Indicator","Filler","Last Bank Challan No","Bank Challan No","Last Transfer Voucher / DDO serial Number","Transfer Voucher / DDO serial Number","Last Bank-Branch Code/ 24G Receipt Number","Bank-Branch Code/ 24G Receipt Number","Last Date of 'Bank Challan No / Transfer Voucher No'","Date of 'Bank Challan No / Transfer Voucher No'","Filler 5","Filler 6","Section / Collection Code","Oltas TDS / TCS -Income Tax","Oltas TDS / TCS -Surcharge","Oltas TDS / TCS - Cess","Oltas TDS / TCS - Interest Amount","Oltas TDS / TCS - Others (amount)","Total of Deposit Amount as per Challan/Transfer Voucher number","Last Total of Deposit Amount as per Challan","Total Tax Deposit Amount as per deductee annexure","TDS / TCS -Income Tax","TDS / TCS -Surcharge","TDS / TCS - Cess","Sum of Total Income Tax Deducted at Source","TDS/ TCS - Interest Amount","TDS / TCS - Others (amount)","Cheque / DD number (if any)","By Book entry / Cash","Pending Amount","Record Hash","Late Fee","Minor Head of Challan"]),
        ("DD", vec!["Line number","Record Type","Batch number","Challan-Detail Record number","Deductee / Party Detail Record No","Mode","Employee Serial No","Deductee / Party Code","Last Employee / Party PAN","Employee / Party PAN","Last Employee/Party PAN Ref. number","PAN Ref. number","Name of Deductee / Collectee","TDS / TCS -Income Tax for the period","TDS / TCS -Surcharge for the period","TDS / TCS -Cess","Total Income Tax Deducted at Source","Last Total Income Tax Deducted at Source","Total Tax Deposited","Last Total Tax Deposited","Total Value of Purchase","Amount of Payment / Credit / Debited","Date on which Amount paid / Credited / Debited","Date on which tax Deducted / Collected","Date of Deposit","Rate at which Tax Deducted / Collected","Grossing up Indicator","Book Entry / Cash Indicator","Date of furnishing Tax Deduction Certificate","Remarks 1","PAN Flag","PAN counter","Record Hash","Section Code under which payment made","Certificate number issued by the Assessing Officer u/s 197 for non-deduction/lower deduction.","Whether TDS rate of TDS is IT act (a) and DTAA (b)","Nature of remittance","Unique acknowledgement of the corrosponding form no 15CA","Country to which remittance is made"]),
    ].iter().cloned().collect();

    for section in ["FH", "BH", "CD", "DD"] {
        sheet_rows.insert(section, Vec::new());
    }

    // Insert header row as the first row for each section
    for section in ["FH", "BH", "CD", "DD"] {
        if let Some(hdr) = headers.get(section) {
            let mut row_idx_vec: Vec<usize> = Vec::with_capacity(hdr.len());
            for cell in hdr {
                let formatted = if cell.len() == 8 && cell.chars().all(|c| c.is_ascii_digit()) {
                    let day = &cell[0..2];
                    let mon = &cell[2..4];
                    let yr = &cell[4..8];
                    let months = [
                        "JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT",
                        "NOV", "DEC",
                    ];
                    if let Ok(mon_idx) = mon.parse::<usize>() {
                        if mon_idx >= 1 && mon_idx <= 12 {
                            format!("{}-{}-{}", day, months[mon_idx - 1], yr)
                        } else {
                            cell.to_string()
                        }
                    } else {
                        cell.to_string()
                    }
                } else {
                    cell.to_string()
                };
                let escaped = xml_escape(&formatted);
                let idx = *sst_index.entry(escaped.clone()).or_insert_with(|| {
                    let idx = shared_strings.len();
                    shared_strings.push(escaped);
                    idx
                });
                row_idx_vec.push(idx);
            }
            sheet_rows.get_mut(section).unwrap().push(row_idx_vec);
        }
    }

    for line in file_content.lines() {
        let parts: Vec<&str> = line.trim_end().split('^').collect();
        if parts.len() < 2 {
            continue;
        }
        let section = parts[1];
        if !sheet_rows.contains_key(section) {
            continue;
        }
        let mut row_idx_vec: Vec<usize> = Vec::with_capacity(parts.len());
        for cell in parts {
            total_cells += 1;
            let formatted = if cell.len() == 8 && cell.chars().all(|c| c.is_ascii_digit()) {
                let day = &cell[0..2];
                let mon = &cell[2..4];
                let yr = &cell[4..8];
                let months = [
                    "JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV",
                    "DEC",
                ];
                if let Ok(mon_idx) = mon.parse::<usize>() {
                    if mon_idx >= 1 && mon_idx <= 12 {
                        format!("{}-{}-{}", day, months[mon_idx - 1], yr)
                    } else {
                        cell.to_string()
                    }
                } else {
                    cell.to_string()
                }
            } else {
                cell.to_string()
            };
            let escaped = xml_escape(&formatted);
            let idx = *sst_index.entry(escaped.clone()).or_insert_with(|| {
                let idx = shared_strings.len();
                shared_strings.push(escaped);
                idx
            });
            row_idx_vec.push(idx);
        }
        sheet_rows.get_mut(section).unwrap().push(row_idx_vec);
    }

    // -------- 2) Build sharedStrings.xml --------
    let mut sst_xml = String::with_capacity(shared_strings.len() * 64);
    sst_xml.push_str(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#);
    sst_xml.push_str(&format!(
        r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{}" uniqueCount="{}">"#,
        total_cells,
        shared_strings.len()
    ));
    for s in &shared_strings {
        sst_xml.push_str("<si><t>");
        sst_xml.push_str(s);
        sst_xml.push_str("</t></si>");
    }
    sst_xml.push_str("</sst>");

    // -------- 3) Build xl/worksheets/sheet1.xml ... sheet4.xml --------
    let mut worksheet_xmls: HashMap<&str, String> = HashMap::new();
    for section in ["FH", "BH", "CD", "DD"] {
        let rows = sheet_rows.get(section).unwrap();

        let mut sheet_xml = String::new();
        sheet_xml.push_str(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#);
        sheet_xml.push_str(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
        );

        // Dynamically calculate max width for each column
        let max_cols = rows.iter().map(|r| r.len()).max().unwrap_or(0);
        let mut col_widths = vec![0usize; max_cols];
        for row in rows {
            for (c, sidx) in row.iter().enumerate() {
                let s = &shared_strings[*sidx];
                let cell_width = s.chars().count();
                if cell_width > col_widths[c] {
                    col_widths[c] = cell_width;
                }
            }
        }
        // Excel's width is not exactly char count, but this is a good approximation
        if max_cols > 0 {
            sheet_xml.push_str("<cols>");
            for (col, width) in col_widths.iter().enumerate() {
                // Add a little padding, and clamp to a reasonable range
                let excel_width = (width + 2).min(60).max(8);
                sheet_xml.push_str(&format!(
                    r#"<col min="{0}" max="{0}" width="{1}" customWidth="1"/>"#,
                    col + 1,
                    excel_width
                ));
            }
            sheet_xml.push_str("</cols>");
        }
        // Need to use rows again, so get it again
        let rows = sheet_rows.get(section).unwrap();

        sheet_xml.push_str("<sheetData>");
        for (r, row) in rows.iter().enumerate() {
            sheet_xml.push_str(&format!(r#"<row r="{}">"#, r + 1));
            for (c, sidx) in row.iter().enumerate() {
                let col_letters = to_col_letters(c + 1);
                // All rows: border
                let style = if r == 0 { 4 } else { 1 };
                sheet_xml.push_str(&format!(
                    r#"<c r="{}{}" t="s" s="{}"><v>{}</v></c>"#,
                    col_letters,
                    r + 1,
                    style,
                    sidx
                ));
            }
            sheet_xml.push_str("</row>");
        }
        sheet_xml.push_str("</sheetData></worksheet>");
        worksheet_xmls.insert(section, sheet_xml);
    }

    // -------- 4) Constant minimal files for a valid XLSX --------
    const CONTENT_TYPES_XML: &str = r#"
<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>
"#;

    const RELS_XML: &str = r#"
<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"#;

    const WORKBOOK_XML: &str = r#"
<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="FH" sheetId="1" r:id="rId1"/>
    <sheet name="BH" sheetId="2" r:id="rId2"/>
    <sheet name="CD" sheetId="3" r:id="rId3"/>
    <sheet name="DD" sheetId="4" r:id="rId4"/>
  </sheets>
</workbook>
"#;

    const WORKBOOK_RELS_XML: &str = r#"
<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>
"#;

    const STYLES_XML: &str = r#"
<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><b/></font>
    <font/>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="2">
    <border/>
    <border>
      <left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
<cellXfs count="5">
  <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyFont="1"/>
  <xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
  <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"/>
  <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>
  <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">
    <alignment wrapText="1"/>
  </xf>
</cellXfs>
</styleSheet>
"#;

    // -------- 5) Write ZIP (XLSX) --------
    let mut cursor = Cursor::new(Vec::<u8>::new());
    let mut zip = ZipWriter::new(&mut cursor);
    let options = FileOptions::default()
        .compression_method(CompressionMethod::Deflated)
        .compression_level(Some(1));

    zip.start_file("[Content_Types].xml", options)
        .map_err(to_js_err)?;
    zip.write_all(CONTENT_TYPES_XML.trim_start().as_bytes())
        .map_err(to_js_err)?;

    zip.start_file("_rels/.rels", options).map_err(to_js_err)?;
    zip.write_all(RELS_XML.trim_start().as_bytes())
        .map_err(to_js_err)?;

    zip.start_file("xl/workbook.xml", options)
        .map_err(to_js_err)?;
    zip.write_all(WORKBOOK_XML.trim_start().as_bytes())
        .map_err(to_js_err)?;

    zip.start_file("xl/_rels/workbook.xml.rels", options)
        .map_err(to_js_err)?;
    zip.write_all(WORKBOOK_RELS_XML.trim_start().as_bytes())
        .map_err(to_js_err)?;

    zip.start_file("xl/styles.xml", options)
        .map_err(to_js_err)?;
    zip.write_all(STYLES_XML.trim_start().as_bytes())
        .map_err(to_js_err)?;

    zip.start_file("xl/sharedStrings.xml", options)
        .map_err(to_js_err)?;
    zip.write_all(sst_xml.as_bytes()).map_err(to_js_err)?;

    zip.start_file("xl/worksheets/sheet1.xml", options)
        .map_err(to_js_err)?;
    zip.write_all(worksheet_xmls["FH"].as_bytes())
        .map_err(to_js_err)?;

    zip.start_file("xl/worksheets/sheet2.xml", options)
        .map_err(to_js_err)?;
    zip.write_all(worksheet_xmls["BH"].as_bytes())
        .map_err(to_js_err)?;

    zip.start_file("xl/worksheets/sheet3.xml", options)
        .map_err(to_js_err)?;
    zip.write_all(worksheet_xmls["CD"].as_bytes())
        .map_err(to_js_err)?;

    zip.start_file("xl/worksheets/sheet4.xml", options)
        .map_err(to_js_err)?;
    zip.write_all(worksheet_xmls["DD"].as_bytes())
        .map_err(to_js_err)?;

    zip.finish().map_err(to_js_err)?;
    drop(zip);

    // -------- 6) Write ZIP buffer to JS sink --------
    let zip_data = cursor.into_inner();
    let js_chunk = unsafe { js_sys::Uint8Array::view(&zip_data) };
    let write_fn = js_sys::Reflect::get(&sink, &JsValue::from_str("write"))?;
    let write_fn = write_fn
        .dyn_ref::<js_sys::Function>()
        .ok_or(JsValue::from_str("sink.write not a function"))?;
    write_fn.call1(&sink, &js_chunk)?;

    Ok(())
}

// ---------- Helpers ----------
fn to_js_err<E: std::fmt::Display>(e: E) -> JsValue {
    JsValue::from_str(&format!("{}", e))
}

// Escape XML special characters
fn xml_escape(s: &str) -> String {
    let mut out = String::with_capacity(s.len() + 8);
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            _ => out.push(ch),
        }
    }
    out
}

// Convert 1-based column index to Excel letters: 1->A, 26->Z, 27->AA, ...
fn to_col_letters(mut n: usize) -> String {
    let mut s = String::new();
    while n > 0 {
        n -= 1;
        s.insert(0, (b'A' + (n % 26) as u8) as char);
        n /= 26;
    }
    s
}
