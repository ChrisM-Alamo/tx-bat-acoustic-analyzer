/**
 * Zero-server browser OOXML generators for:
 *  - Official TPWD BAT Project Landowner Report (.docx)
 *  - Official TPWD BAT Project Summary Report (.xlsx)
 *
 * Uses JSZip (loaded globally as `window.JSZip`) so valid Word and Excel files
 * are generated 100% locally in the volunteer's browser with zero server uploads.
 */

(function (global) {
  "use strict";

  function xmlEscape(value) {
    return String(value ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function wParagraph(runs, opts = {}) {
    const pPrParts = [];
    if (opts.align) {
      pPrParts.push(`<w:jc w:val="${opts.align}"/>`);
    }
    const before = opts.spaceBefore != null ? ` w:before="${opts.spaceBefore}"` : "";
    const after = opts.spaceAfter != null ? ` w:after="${opts.spaceAfter}"` : ' w:after="120"';
    pPrParts.push(`<w:spacing${before}${after}/>`);
    const pPr = `<w:pPr>${pPrParts.join("")}</w:pPr>`;

    const runXml = runs
      .map((r) => {
        const rPr = [];
        if (r.bold) rPr.push("<w:b/>");
        if (r.italic) rPr.push("<w:i/>");
        if (r.color) rPr.push(`<w:color w:val="${r.color}"/>`);
        if (r.size) rPr.push(`<w:sz w:val="${r.size}"/><w:szCs w:val="${r.size}"/>`);
        rPr.push('<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>');
        const lines = String(r.text ?? "").split("\n");
        const content = lines
          .map((line, i) => `${i > 0 ? "<w:br/>" : ""}<w:t xml:space="preserve">${xmlEscape(line)}</w:t>`)
          .join("");
        return `<w:r><w:rPr>${rPr.join("")}</w:rPr>${content}</w:r>`;
      })
      .join("");

    return `<w:p>${pPr}${runXml}</w:p>`;
  }

  function buildLandownerDocxXml(site, options = {}) {
    const lo = site.landowner || {};
    const fullName = (lo.landowner_name || "").trim() || "Valued Landowner";
    const firstName = fullName !== "Valued Landowner" ? fullName.split(/\s+/)[0] : "Landowner";
    const chapter = (lo.chapter_name || "").trim() || "Texas Master Naturalist Chapter";
    const analyst = (lo.analyst_names || "").trim() || "Chapter Acoustic Analysis Team";
    const grtsQuad = site.siteCode || site.label || "Unknown_Site";
    const dateStr =
      options.reportDate ||
      new Date().toLocaleDateString("en-US", {
        timeZone: "America/Chicago",
        year: "numeric",
        month: "long",
        day: "numeric",
      });

    const addressLines = [`${fullName}    —    ${dateStr}`];
    if ((lo.title || "").trim()) addressLines.push(lo.title.trim());
    if ((lo.place_name || "").trim()) addressLines.push(lo.place_name.trim());
    if ((lo.address || "").trim()) {
      lo.address
        .replace(/\$/g, "\n")
        .split(/\r?\n/)
        .map((s) => s.trim())
        .filter(Boolean)
        .forEach((line) => addressLines.push(line));
    }

    const placeRef = (lo.place_name || "").trim()
      ? `yourselves (${lo.place_name.trim()})`
      : "yourselves";

    const tiers = site.tiers;
    const cols = [
      { key: "Highly Likely", label: "Highly Likely", fill: "1E3A5F" },
      { key: "Likely", label: "Likely", fill: "0F766E" },
      { key: "Possible", label: "Possible", fill: "B45309" },
      { key: "Need More Data", label: "Need More Data", fill: "475569" },
    ];

    const headerCells = cols
      .map(
        (c) => `
        <w:tc>
          <w:tcPr>
            <w:tcW w:w="2340" w:type="dxa"/>
            <w:shd w:val="clear" w:color="auto" w:fill="${c.fill}"/>
            <w:tcMar><w:top w:w="90" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar>
          </w:tcPr>
          ${wParagraph([{ text: c.label, bold: true, color: "FFFFFF", size: 21 }], { align: "center", spaceAfter: 0 })}
        </w:tc>`
      )
      .join("");

    const bodyCells = cols
      .map((c) => {
        const items = tiers[c.key] || [];
        let inner;
        if (!items.length) {
          inner = wParagraph([{ text: "None detected", italic: true, color: "64748B", size: 20 }], {
            spaceAfter: 0,
          });
        } else {
          const text = items
            .map((st) =>
              options.includeScientificNames && st.scientificName
                ? `${st.commonName} (${st.scientificName})`
                : st.commonName
            )
            .join("\n");
          inner = wParagraph([{ text, size: 21 }], { spaceAfter: 0 });
        }
        return `
        <w:tc>
          <w:tcPr>
            <w:tcW w:w="2340" w:type="dxa"/>
            <w:tcMar><w:top w:w="100" w:type="dxa"/><w:bottom w:w="100" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar>
          </w:tcPr>
          ${inner}
        </w:tc>`;
      })
      .join("");

    const tableXml = `
      <w:tbl>
        <w:tblPr>
          <w:tblW w:w="9360" w:type="dxa"/>
          <w:jc w:val="center"/>
          <w:tblBorders>
            <w:top w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>
            <w:left w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>
            <w:bottom w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>
            <w:right w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
            <w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
          </w:tblBorders>
        </w:tblPr>
        <w:tblGrid>
          <w:gridCol w:w="2340"/><w:gridCol w:w="2340"/><w:gridCol w:w="2340"/><w:gridCol w:w="2340"/>
        </w:tblGrid>
        <w:tr>${headerCells}</w:tr>
        <w:tr>${bodyCells}</w:tr>
      </w:tbl>`;

    const curationParagraph =
      site.curationAlerts && site.curationAlerts.length
        ? wParagraph(
            [
              { text: "Regional Acoustic Curation Note: ", bold: true, size: 19 },
              { text: site.curationAlerts.join(" "), italic: true, size: 19 },
            ],
            { spaceBefore: 80, spaceAfter: 80 }
          )
        : "";

    const bodyContent = [
      wParagraph(
        [{ text: "Texas Nature Trackers & Texas Master Naturalists", bold: true, color: "1E3A5F", size: 30 }],
        { align: "center", spaceAfter: 40 }
      ),
      wParagraph([{ text: "BAT Project Data Summary", bold: true, color: "0F766E", size: 26 }], {
        align: "center",
        spaceAfter: 240,
      }),
      wParagraph([{ text: addressLines.join("\n"), size: 22 }], { spaceAfter: 180 }),
      wParagraph([{ text: `Dear ${firstName},`, size: 22 }]),
      wParagraph([
        {
          text:
            "Thank you for helping improve our understanding of Texas's more than thirty bat species " +
            "by allowing us to record bat echolocation calls on your property. With the aid of private " +
            `landowners, like ${placeRef}, and public land managers, we are gaining a better ` +
            "understanding of bat distribution across Texas. With many bat species under pressure, " +
            "your participation provides essential real-time data that has previously been lacking.",
          size: 22,
        },
      ]),
      wParagraph([
        { text: "We are pleased to share the enclosed report of our findings from your property.", size: 22 },
      ]),
      wParagraph([
        {
          text:
            "Over the course of the monitoring deployment, we used an electronic acoustic bat detector " +
            "designed to capture the echolocation calls of bats flying overhead or near the device. " +
            "This specialized equipment captures the ultrasonic calls made by bats, which are inaudible " +
            "to the human ear.",
          size: 22,
        },
      ]),
      wParagraph([
        {
          text:
            "We analyzed the recordings from your property with software designed to identify potentially " +
            "present bat species. The software employs advanced methods to match the recordings with a " +
            "curated library of verified bat calls. While this system is effective, it is not infallible. " +
            "The results indicate which bat species are likely to be present, although definitive " +
            "identification requires physical examination of individual bats. However, combining software " +
            "analysis with conservative reporting criteria and manual verification provides high confidence " +
            "in the findings presented below.",
          size: 22,
        },
      ]),
      wParagraph(
        [{ text: `Sincerely,\nTexas Nature Trackers Team\n${chapter}\nAnalyst(s): ${analyst}`, size: 22 }],
        { spaceAfter: 220 }
      ),
      wParagraph([{ text: `Summary Report for "${fullName}"`, bold: true, color: "1E3A5F", size: 26 }], {
        align: "center",
        spaceBefore: 80,
        spaceAfter: 120,
      }),
      wParagraph(
        [
          { text: "NABat GRTS Cell Number_Quadrant: ", bold: true, size: 22 },
          { text: `${grtsQuad}\n`, size: 22 },
          { text: "Chapter Name: ", bold: true, size: 22 },
          { text: `${chapter}\n`, size: 22 },
          { text: "Monitoring Period: ", bold: true, size: 22 },
          { text: `${site.dateRangeStr}\n`, size: 22 },
          { text: "Bat Call Files Analyzed: ", bold: true, size: 22 },
          {
            text: `${site.nonNoiseCount.toLocaleString()} bat call files (${site.noIdCount.toLocaleString()} NO ID; ${site.noiseCount.toLocaleString()} noise files filtered)`,
            size: 22,
          },
        ],
        { spaceAfter: 140 }
      ),
      wParagraph([{ text: "Bat Species Present*", bold: true, size: 22 }], { spaceAfter: 80 }),
      tableXml,
      wParagraph(
        [
          { text: "*Highly Likely: ", bold: true, size: 19 },
          { text: "Indicates the bat is present to the best of our analysis ability (≥15 pulses & ≥0.860 match ratio).\n", size: 19 },
          { text: "Likely: ", bold: true, size: 19 },
          { text: "Indicates the bat is probably present (≥15 pulses & 0.750–0.859 match ratio).\n", size: 19 },
          { text: "Possible: ", bold: true, size: 19 },
          { text: "Indicates the bat may be present (5–14 pulses with ≥0.600 ratio, or ≥15 pulses with 0.600–0.749 ratio).\n", size: 19 },
          { text: "Need More Data: ", bold: true, size: 19 },
          { text: "Indicates that while calls were present, automated analysis was inconclusive (<0.600 ratio or <5 pulses).", size: 19 },
        ],
        { spaceBefore: 160, spaceAfter: 80 }
      ),
      curationParagraph,
      `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1152" w:right="1224" w:bottom="1152" w:left="1224"/></w:sectPr>`,
    ].join("");

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>${bodyContent}</w:body>
</w:document>`;
  }

  async function generateLandownerDocxBlob(site, options = {}) {
    if (!global.JSZip) {
      throw new Error("JSZip library is required to generate Word (.docx) reports.");
    }
    const zip = new global.JSZip();
    zip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`
    );
    zip.folder("_rels").file(
      ".rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
    );
    zip.folder("word").file("document.xml", buildLandownerDocxXml(site, options));
    return zip.generateAsync({
      type: "blob",
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
  }

  // ---- Pure-JSZip OOXML Excel (.xlsx) Builder for TPWD Summary Report ----
  function colLetter(n) {
    let s = "";
    let num = n;
    while (num > 0) {
      const rem = (num - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      num = Math.floor((num - 1) / 26);
    }
    return s;
  }

  function buildSheetXml(rows, colWidths, freezeRow) {
    const colsXml = colWidths
      .map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`)
      .join("");

    const rowsXml = rows
      .map((rowObj, rIdx) => {
        const rNum = rIdx + 1;
        const ht = rowObj.height ? ` ht="${rowObj.height}" customHeight="1"` : "";
        const cellsXml = rowObj.cells
          .map((cell, cIdx) => {
            if (cell == null || cell === "") return "";
            const ref = `${colLetter(cIdx + 1)}${rNum}`;
            const val = typeof cell === "object" ? cell.v : cell;
            const style = typeof cell === "object" && cell.s != null ? ` s="${cell.s}"` : "";
            if (typeof val === "number" && Number.isFinite(val)) {
              return `<c r="${ref}"${style}><v>${val}</v></c>`;
            }
            return `<c r="${ref}" t="inlineStr"${style}><is><t xml:space="preserve">${xmlEscape(val)}</t></is></c>`;
          })
          .join("");
        return `<row r="${rNum}"${ht}>${cellsXml}</row>`;
      })
      .join("");

    const sheetViews = freezeRow
      ? `<sheetViews><sheetView workbookViewId="0"><pane ySplit="${freezeRow}" topLeftCell="A${freezeRow + 1}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>`
      : `<sheetViews><sheetView workbookViewId="0"/></sheetViews>`;

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  ${sheetViews}
  <cols>${colsXml}</cols>
  <sheetData>${rowsXml}</sheetData>
</worksheet>`;
  }

  async function generateTpwdSummaryXlsxBlob(sites, options = {}) {
    if (!global.JSZip) {
      throw new Error("JSZip library is required to generate Excel (.xlsx) reports.");
    }
    const chapter =
      (options.chapterName || "").trim() ||
      (sites.find((s) => s.landowner && s.landowner.chapter_name)?.landowner.chapter_name) ||
      "TMN Chapter";
    const stamp = new Date().toLocaleString("en-US", { timeZone: "America/Chicago" }) + " CT";

    // Style indices: 0=default, 1=header(navy/white bold wrap), 2=total(blue bold), 3=week(slate bold), 4=warn(amber bold), 5=wrap regular, 6=center num
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="4">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF92400E"/><name val="Calibri"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E3A5F"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDBEAFE"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="7">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
</styleSheet>`;

    const summaryRows = [];
    summaryRows.push({
      height: 22,
      cells: [
        {
          v: "IMPORTANT: Do NOT merge cells or combine likelihood categories. Species are reported hierarchically (Highly Likely > Likely > Possible > Need More Data) per TPWD SOP (28 May 2026).",
          s: 4,
        },
      ],
    });
    summaryRows.push({
      height: 20,
      cells: [
        `Generated: ${stamp}`,
        options.volunteerHours ? `Volunteer Hours: ${options.volunteerHours}` : "",
      ],
    });
    summaryRows.push({
      height: 48,
      cells: [
        chapter,
        "Number of Recordings that met criteria (Both 15 pulses AND .860 or higher ratio)",
        "Number of Recordings that did not meet criteria",
        "Number of NO ID recordings",
        "Number of Species that were Highly Likely Present",
        "Number of Species that were Likely Present",
        "Number of Species that were Possibly Present",
        "Number of Species that were Auto ID'ed but not enough data to confirm",
        "Total Number of Auto ID'ed species",
        "Species (6-letter KPro codes) run through Auto-ID for this location",
      ].map((h) => ({ v: h, s: 1 })),
    });

    const totalMet = sites.reduce((acc, s) => acc + s.metCriteriaCount, 0);
    const totalNotMet = sites.reduce((acc, s) => acc + s.notMetCriteriaCount, 0);
    const totalNoId = sites.reduce((acc, s) => acc + s.noIdCount, 0);
    const sumHl = sites.reduce((acc, s) => acc + s.tiers["Highly Likely"].length, 0);
    const sumLk = sites.reduce((acc, s) => acc + s.tiers["Likely"].length, 0);
    const sumPos = sites.reduce((acc, s) => acc + s.tiers["Possible"].length, 0);
    const sumNmd = sites.reduce((acc, s) => acc + s.tiers["Need More Data"].length, 0);
    const allTested = Array.from(new Set(sites.flatMap((s) => s.speciesTested || []))).sort();

    summaryRows.push({
      height: 28,
      cells: [
        { v: "Summary For All Reporting Periods / Locations", s: 2 },
        { v: totalMet, s: 2 },
        { v: totalNotMet, s: 2 },
        { v: totalNoId, s: 2 },
        { v: sumHl, s: 2 },
        { v: sumLk, s: 2 },
        { v: sumPos, s: 2 },
        { v: sumNmd, s: 2 },
        { v: sumHl + sumLk + sumPos + sumNmd, s: 2 },
        { v: allTested.join(", "), s: 2 },
      ],
    });
    summaryRows.push({ cells: [] });

    sites.forEach((site, idx) => {
      const weekNum = (site.landowner && site.landowner.week_number) || idx + 1;
      const hl = site.tiers["Highly Likely"].map((x) => x.kproCode);
      const lk = site.tiers["Likely"].map((x) => x.kproCode);
      const pos = site.tiers["Possible"].map((x) => x.kproCode);
      const nmd = site.tiers["Need More Data"].map((x) => x.kproCode);

      summaryRows.push({
        height: 24,
        cells: [
          { v: `Week ${weekNum} - ${site.dateRangeStr}`, s: 3 },
          { v: site.metCriteriaCount, s: 6 },
          { v: site.notMetCriteriaCount, s: 6 },
          { v: site.noIdCount, s: 6 },
          { v: hl.length, s: 6 },
          { v: lk.length, s: 6 },
          { v: pos.length, s: 6 },
          { v: nmd.length, s: 6 },
          { v: hl.length + lk.length + pos.length + nmd.length, s: 6 },
          { v: (site.speciesTested || []).join(", "), s: 5 },
        ],
      });
      summaryRows.push({
        height: 28,
        cells: [
          { v: `Location Name: ${site.siteCode || site.label}`, s: 5 },
          { v: `NOISE excluded: ${site.noiseCount} files`, s: 5 },
          { v: "", s: 5 },
          { v: "", s: 5 },
          { v: hl.join(", "), s: 5 },
          { v: lk.join(", "), s: 5 },
          { v: pos.join(", "), s: 5 },
          { v: nmd.join(", "), s: 5 },
          { v: "", s: 5 },
          { v: (site.landowner && site.landowner.landowner_name) || "", s: 5 },
        ],
      });
      summaryRows.push({ cells: [] });
    });

    // Sheet 2: Species Details & QA
    const qaRows = [
      {
        height: 30,
        cells: [
          "Site / Period",
          "Date Range",
          "KPro Code",
          "NABat Code",
          "Common Name",
          "Scientific Name",
          "Highest Tier (Hierarchical)",
          "Total Files",
          "Highly Likely",
          "Likely",
          "Possible",
          "Need More Data",
          "Max Pulses",
          "Max Match Ratio",
        ].map((h) => ({ v: h, s: 1 })),
      },
    ];
    sites.forEach((site) => {
      site.speciesStats.forEach((st) => {
        qaRows.push({
          height: 20,
          cells: [
            { v: site.label, s: 5 },
            { v: site.dateRangeStr, s: 5 },
            { v: st.kproCode, s: 5 },
            { v: st.nabatCode, s: 5 },
            { v: st.commonName, s: 5 },
            { v: st.scientificName, s: 5 },
            { v: st.highestTier, s: 5 },
            { v: st.totalFiles, s: 5 },
            { v: st.hlFiles, s: 5 },
            { v: st.lkFiles, s: 5 },
            { v: st.posFiles, s: 5 },
            { v: st.nmdFiles, s: 5 },
            { v: st.maxPulses, s: 5 },
            { v: Number(st.maxRatio.toFixed(3)), s: 5 },
          ],
        });
      });
    });

    const zip = new global.JSZip();
    zip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`
    );
    zip.folder("_rels").file(
      ".rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
    );
    const xl = zip.folder("xl");
    xl.file(
      "workbook.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Summary Report" sheetId="1" r:id="rId1"/>
    <sheet name="Species Details &amp; QA" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>`
    );
    xl.folder("_rels").file(
      "workbook.xml.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
    );
    xl.file("styles.xml", stylesXml);
    const wsFolder = xl.folder("worksheets");
    wsFolder.file(
      "sheet1.xml",
      buildSheetXml(summaryRows, [38, 18, 18, 16, 22, 22, 22, 22, 16, 42], 4)
    );
    wsFolder.file(
      "sheet2.xml",
      buildSheetXml(qaRows, [24, 22, 12, 12, 24, 26, 22, 11, 13, 11, 11, 14, 11, 14], 1)
    );

    return zip.generateAsync({
      type: "blob",
      mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
  }

  global.TxBatOOXML = {
    generateLandownerDocxBlob,
    generateTpwdSummaryXlsxBlob,
  };
})(window);
