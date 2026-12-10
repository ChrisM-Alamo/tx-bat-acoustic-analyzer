/**
 * TX Bat Acoustic Analyzer — Client-side TPWD / TMN SOP (2026) Automation Engine.
 * 100% browser-local: zero server uploads, runs on Windows, macOS, Linux, and Chromebooks.
 */

(function () {
  "use strict";

  const REF = window.TX_BAT_REFERENCE || { species: [], grts: [], sop_version: "" };
  const STORAGE_KEY = "tx_bat_analyzer_profile_v1";

  const TIERS = ["Highly Likely", "Likely", "Possible", "Need More Data"];
  const TIER_RANK = { "Highly Likely": 0, Likely: 1, Possible: 2, "Need More Data": 3 };
  const NOISE_SET = new Set(["NOISE"]);
  const NOID_SET = new Set(["NOID", "NO ID", "NO_ID", "NO-ID", "UNKNOWN", ""]);

  const FILENAME_TS_RE = /(20\d{2})(\d{2})(\d{2})[_-](\d{2})(\d{2})(\d{2})/;
  const GRTS_QUAD_RE = /\b(\d{4,7})(?:\.00?)?[\s_-]?(NW|NE|SW|SE)\b/i;

  // Build species lookup map (KPro 6-letter, NABat 4-letter, aliases)
  const speciesByCode = new Map();
  for (const sp of REF.species) {
    const keys = [sp.kpro_code, sp.nabat_code, ...(sp.aliases || "").split("|")];
    for (const k of keys) {
      const clean = (k || "").trim().toUpperCase();
      if (clean) speciesByCode.set(clean, sp);
    }
  }

  function resolveSpecies(code) {
    const key = (code || "").trim().toUpperCase();
    return speciesByCode.get(key) || null;
  }

  function toKproCode(code) {
    const sp = resolveSpecies(code);
    return sp ? sp.kpro_code : (code || "").trim().toUpperCase();
  }

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function showToast(msg) {
    const el = document.getElementById("status-toast");
    if (!el) return;
    el.textContent = msg;
    el.classList.add("show");
    clearTimeout(el._t);
    el._t = setTimeout(() => el.classList.remove("show"), 3200);
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      URL.revokeObjectURL(url);
      a.remove();
    }, 250);
  }

  function safeSlug(text) {
    return (
      String(text || "site")
        .trim()
        .replace(/[^a-zA-Z0-9_-]+/g, "_")
        .replace(/^_+|_+$/g, "") || "site"
    );
  }

  // ---- RFC-4180 CSV parser & writer ----
  function parseCsvText(text) {
    const rows = [];
    let cur = [];
    let val = "";
    let inQuotes = false;
    const cleanText = text.replace(/^\uFEFF/, "");

    for (let i = 0; i < cleanText.length; i++) {
      const ch = cleanText[i];
      if (inQuotes) {
        if (ch === '"') {
          if (cleanText[i + 1] === '"') {
            val += '"';
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          val += ch;
        }
      } else {
        if (ch === '"') {
          inQuotes = true;
        } else if (ch === ",") {
          cur.push(val);
          val = "";
        } else if (ch === "\n") {
          cur.push(val);
          rows.push(cur);
          cur = [];
          val = "";
        } else if (ch === "\r") {
          if (cleanText[i + 1] === "\n") i++;
          cur.push(val);
          rows.push(cur);
          cur = [];
          val = "";
        } else {
          val += ch;
        }
      }
    }
    if (val.length > 0 || cur.length > 0) {
      cur.push(val);
      rows.push(cur);
    }
    if (!rows.length) return { headers: [], rows: [] };
    const headers = rows[0].map((h, i) => (h || "").trim() || `Col${i + 1}`);
    const records = [];
    for (let r = 1; r < rows.length; r++) {
      const line = rows[r];
      if (!line.some((c) => (c || "").trim() !== "")) continue;
      const obj = {};
      headers.forEach((h, idx) => {
        obj[h] = (line[idx] ?? "").trim();
      });
      records.push(obj);
    }
    return { headers, rows: records };
  }

  function toCsvText(headers, rowObjs) {
    const esc = (v) => {
      const s = String(v ?? "");
      return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
    };
    const lines = [headers.map(esc).join(",")];
    for (const r of rowObjs) {
      lines.push(headers.map((h) => esc(r[h] ?? "")).join(","));
    }
    return lines.join("\r\n") + "\r\n";
  }

  async function readUploadedFile(file) {
    const ext = file.name.split(".").pop().toLowerCase();
    if (ext === "xlsx" || ext === "xlsm" || ext === "xls") {
      const buf = await file.arrayBuffer();
      if (window.XLSX) {
        const wb = window.XLSX.read(buf, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const matrix = window.XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: "" });
        if (!matrix.length) return { headers: [], rows: [] };
        const headers = matrix[0].map((h, i) => String(h || "").trim() || `Col${i + 1}`);
        const rows = [];
        for (let i = 1; i < matrix.length; i++) {
          const arr = matrix[i];
          if (!arr || !arr.some((c) => String(c || "").trim() !== "")) continue;
          const obj = {};
          headers.forEach((h, idx) => {
            obj[h] = String(arr[idx] ?? "").trim();
          });
          rows.push(obj);
        }
        return { headers, rows };
      }
      throw new Error("Excel parser (SheetJS) failed to load. Please export as CSV or check your connection.");
    }
    const text = await file.text();
    return parseCsvText(text);
  }

  // ---- Column resolution & SOP classification ----
  function normHeader(s) {
    return String(s || "")
      .trim()
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, "");
  }

  function pickCol(headers, candidates) {
    const map = new Map(headers.map((h) => [normHeader(h), h]));
    for (const c of candidates) {
      const hit = map.get(normHeader(c));
      if (hit) return hit;
    }
    return null;
  }

  function parseDateStr(str) {
    const s = String(str || "").trim();
    if (!s) return null;
    let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
    if (m) return { y: +m[1], m: +m[2], d: +m[3] };
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
    if (m) {
      const yr = +m[3] < 100 ? 2000 + +m[3] : +m[3];
      return { y: yr, m: +m[1], d: +m[2] };
    }
    m = s.match(/^(\d{4})(\d{2})(\d{2})$/);
    if (m) return { y: +m[1], m: +m[2], d: +m[3] };
    return null;
  }

  function parseTimeStr(str) {
    const s = String(str || "").trim();
    const m = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?/);
    if (!m) return null;
    return { h: +m[1], min: +m[2], sec: +(m[3] || 0) };
  }

  function formatIsoDate(y, m, d) {
    return `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
  }

  function shiftDateDays(isoDate, deltaDays) {
    const [y, m, d] = isoDate.split("-").map(Number);
    const dt = new Date(Date.UTC(y, m - 1, d + deltaDays));
    return formatIsoDate(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
  }

  function parseRecordingTiming(row, dateCol, timeCol, date12Col, inFile) {
    let explicitDate12 = null;
    if (date12Col && row[date12Col]) {
      const p = parseDateStr(row[date12Col]);
      if (p) explicitDate12 = formatIsoDate(p.y, p.m, p.d);
    }

    let dObj = dateCol ? parseDateStr(row[dateCol]) : null;
    let tObj = timeCol ? parseTimeStr(row[timeCol]) : null;

    if (!dObj && inFile) {
      const m = inFile.match(FILENAME_TS_RE);
      if (m) {
        dObj = { y: +m[1], m: +m[2], d: +m[3] };
        tObj = { h: +m[4], min: +m[5], sec: +m[6] };
      }
    }

    let isoTimestamp = "";
    let surveyNight = explicitDate12;
    if (dObj) {
      const isoD = formatIsoDate(dObj.y, dObj.m, dObj.d);
      const h = tObj ? tObj.h : 0;
      const min = tObj ? tObj.min : 0;
      const sec = tObj ? tObj.sec : 0;
      isoTimestamp = `${isoD}T${String(h).padStart(2, "0")}:${String(min).padStart(2, "0")}:${String(sec).padStart(2, "0")}`;
      if (!surveyNight) {
        // Acoustic night (DATE-12): recordings before 12:00 noon belong to previous night
        surveyNight = tObj && h < 12 ? shiftDateDays(isoD, -1) : isoD;
      }
    }
    return { isoTimestamp, surveyNight };
  }

  function classifyRecording(autoId, pulses, ratio, strictPossible) {
    if (NOISE_SET.has(autoId)) return "NOISE";
    if (NOID_SET.has(autoId)) return "NO ID";
    if (pulses >= 15 && ratio >= 0.86) return "Highly Likely";
    if (pulses >= 15 && ratio >= 0.75) return "Likely";
    if (pulses >= 5 && ratio >= 0.6) {
      if (!strictPossible || pulses < 15) return "Possible";
    }
    return "Need More Data";
  }

  function formatDateRange(startIso, endIso) {
    if (!startIso || !endIso) return "Dates not detected";
    const fmt = (iso) => {
      const [y, m, d] = iso.split("-").map(Number);
      return new Date(Date.UTC(y, m - 1, d)).toLocaleDateString("en-US", {
        timeZone: "UTC",
        month: "short",
        day: "numeric",
        year: "numeric",
      });
    };
    return startIso === endIso ? fmt(startIso) : `${fmt(startIso)} – ${fmt(endIso)}`;
  }

  function computeCurationAlerts(kproCodes) {
    const reds = new Set();
    const yellows = new Set();
    let hasNycmac = false;
    for (const c of kproCodes) {
      const sp = resolveSpecies(c);
      if (!sp) continue;
      if (sp.acoustic_group === "red_bat") reds.add(sp.kpro_code);
      if (sp.acoustic_group === "yellow_bat") yellows.add(sp.kpro_code);
      if (sp.kpro_code === "NYCMAC") hasNycmac = true;
    }
    const alerts = [];
    if (reds.size > 1) {
      alerts.push(
        `Red Bat Complex (${Array.from(reds).sort().join(", ")}): TPWD curation notes advise grouping overlapping red bats as "Red Bat" unless calls are manually vetted.`
      );
    }
    if (yellows.size > 1) {
      alerts.push(
        `Yellow Bat Complex (${Array.from(yellows).sort().join(", ")}): TPWD curation notes advise grouping overlapping yellow bats as "Yellow Bat" unless calls are manually vetted.`
      );
    }
    if (hasNycmac) {
      alerts.push("Big Free-tailed Bat (NYCMAC): Sporadic TX detections; manual vetting recommended.");
    }
    return alerts;
  }

  function extractIdSummarySpecies(parsed) {
    const skip = new Set(["FOLDER", "INDIR", "OUTDIR", "DATE", "DATE12", "TOTAL", "NOID", "NOISE", "FILES", "SITE", "SPECIES"]);
    const found = new Set();
    for (const h of parsed.headers) {
      if (skip.has(normHeader(h).toUpperCase())) continue;
      const sp = resolveSpecies(h);
      if (sp) found.add(sp.kpro_code);
    }
    if (!found.size) {
      const col = pickCol(parsed.headers, ["AUTO ID*", "AUTO ID", "SPECIES", "Audio ID"]);
      if (col) {
        for (const r of parsed.rows) {
          const sp = resolveSpecies(r[col]);
          if (sp) found.add(sp.kpro_code);
        }
      }
    }
    return Array.from(found).sort();
  }

  // ---- Application State ----
  const state = {
    uploadedFiles: [], // { name, parsed, isSummary }
    sites: [],
    selectedGrtsRule: null,
  };

  function getProfileFromForm() {
    return {
      chapter_name: document.getElementById("inp-chapter").value.trim(),
      analyst_names: document.getElementById("inp-analyst").value.trim(),
      landowner_name: document.getElementById("inp-landowner").value.trim(),
      title: document.getElementById("inp-title").value.trim(),
      place_name: document.getElementById("inp-place").value.trim(),
      grts_id: document.getElementById("inp-grts").value.trim().replace(/\.00?$/, ""),
      quadrant: document.getElementById("inp-quad").value.trim().toUpperCase(),
      address: document.getElementById("inp-address").value.trim(),
      volunteer_hours: document.getElementById("inp-hours").value.trim(),
      split_mode: document.getElementById("inp-split").value,
      strict_possible: document.getElementById("chk-strict-possible").checked,
      include_sci: document.getElementById("chk-sci-names").checked,
      include_tier_col: document.getElementById("chk-tier-col").checked,
    };
  }

  function saveProfileToStorage() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(getProfileFromForm()));
    } catch (_) {}
  }

  function restoreProfileFromStorage() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return;
      const p = JSON.parse(raw);
      const map = {
        "inp-chapter": p.chapter_name,
        "inp-analyst": p.analyst_names,
        "inp-landowner": p.landowner_name,
        "inp-title": p.title,
        "inp-place": p.place_name,
        "inp-grts": p.grts_id,
        "inp-quad": p.quadrant,
        "inp-address": p.address,
        "inp-hours": p.volunteer_hours,
        "inp-split": p.split_mode,
      };
      for (const [id, val] of Object.entries(map)) {
        const el = document.getElementById(id);
        if (el && val != null && val !== "") el.value = val;
      }
      if (typeof p.strict_possible === "boolean") {
        document.getElementById("chk-strict-possible").checked = p.strict_possible;
      }
      if (typeof p.include_sci === "boolean") {
        document.getElementById("chk-sci-names").checked = p.include_sci;
      }
      if (typeof p.include_tier_col === "boolean") {
        document.getElementById("chk-tier-col").checked = p.include_tier_col;
      }
    } catch (_) {}
  }

  function analyzeUploadedFiles() {
    saveProfileToStorage();
    const profile = getProfileFromForm();
    const dataFiles = state.uploadedFiles.filter((f) => !f.isSummary);
    const summaryFiles = state.uploadedFiles.filter((f) => f.isSummary);
    const summarySpecies = Array.from(
      new Set(summaryFiles.flatMap((sf) => extractIdSummarySpecies(sf.parsed)))
    ).sort();

    if (!dataFiles.length) {
      state.sites = [];
      renderResults();
      return;
    }

    const builtSites = [];
    let weekCounter = 1;

    for (const fileObj of dataFiles) {
      const { headers, rows } = fileObj.parsed;
      const folderCol = pickCol(headers, ["FOLDER", "Folder", "INDIR"]);
      const inFileCol = pickCol(headers, ["IN FILE", "In File", "Audio Recording Name", "FILENAME"]);
      const outFsCol = pickCol(headers, ["OUT FILE FS", "Out Files", "OUT FILE"]);
      const autoIdCol = pickCol(headers, ["AUTO ID*", "AUTO ID", "Audio ID", "AUTO_ID", "SPECIES"]);
      const pulsesCol = pickCol(headers, ["PULSES", "Pulses", "N"]);
      const matchingCol = pickCol(headers, ["MATCHING", "Matching"]);
      const ratioCol = pickCol(headers, ["MATCH RATIO", "Match Ratio", "MATCH_RATIO"]);
      const manualCol = pickCol(headers, ["MANUAL ID", "Manual ID", "MANUAL_ID"]);
      const dateCol = pickCol(headers, ["DATE", "Date", "Audio Recording Date"]);
      const timeCol = pickCol(headers, ["TIME", "Time", "Audio Recording Time"]);
      const date12Col = pickCol(headers, ["DATE-12", "DATE 12", "Date-12"]);

      const recordings = rows.map((row) => {
        const folder = folderCol ? row[folderCol] : "";
        const inFile = inFileCol ? row[inFileCol] : "";
        const outFs = outFsCol ? row[outFsCol] : "";
        const rawAuto = autoIdCol ? row[autoIdCol] : "";
        const upperAuto = rawAuto.trim().toUpperCase();
        let autoId;
        if (NOISE_SET.has(upperAuto)) autoId = "NOISE";
        else if (NOID_SET.has(upperAuto)) autoId = "NO ID";
        else autoId = toKproCode(upperAuto);

        const pulses = pulsesCol ? Math.round(Number(row[pulsesCol]) || 0) : 0;
        const matching = matchingCol ? Math.round(Number(row[matchingCol]) || 0) : 0;
        let rawRatio = ratioCol ? String(row[ratioCol] || "").trim() : "0";
        let matchRatio = parseFloat(rawRatio.replace("%", "")) || 0;
        if (rawRatio.endsWith("%") && matchRatio > 1) matchRatio /= 100;

        const manualId = manualCol ? row[manualCol].trim() : "";
        const { isoTimestamp, surveyNight } = parseRecordingTiming(
          row,
          dateCol,
          timeCol,
          date12Col,
          inFile || outFs
        );
        const tier = classifyRecording(autoId, pulses, matchRatio, profile.strict_possible);
        return {
          rawRow: row,
          folder,
          inFile,
          outFs,
          autoId,
          pulses,
          matching,
          matchRatio,
          manualId,
          isoTimestamp,
          surveyNight,
          tier,
        };
      });

      // Infer GRTS_QUAD from filename if not manually entered
      const fnMatch = fileObj.name.match(GRTS_QUAD_RE);
      const grtsId = profile.grts_id || (fnMatch ? fnMatch[1] : "");
      const quadrant = profile.quadrant || (fnMatch ? fnMatch[2].toUpperCase() : "");

      // Determine species tested list
      let tested = [...summarySpecies];
      if (!tested.length && grtsId) {
        const hit = REF.grts.find(
          (g) => g.grts_id === grtsId && (!quadrant || g.quadrant === quadrant)
        );
        if (hit && hit.final_kpro_codes) {
          tested = hit.final_kpro_codes
            .split(",")
            .map((s) => s.trim())
            .filter(Boolean);
        }
      }

      // Split recordings based on split_mode
      const groups = splitRecordings(recordings, profile.split_mode);
      for (const grp of groups) {
        const nights = grp.recs.map((r) => r.surveyNight).filter(Boolean).sort();
        const startIso = nights[0] || "";
        const endIso = nights[nights.length - 1] || "";

        const noiseCount = grp.recs.filter((r) => r.tier === "NOISE").length;
        const noIdCount = grp.recs.filter((r) => r.tier === "NO ID").length;
        const speciesRecs = grp.recs.filter((r) => r.tier in TIER_RANK);
        const metCriteriaCount = speciesRecs.filter((r) => r.tier === "Highly Likely").length;
        const notMetCriteriaCount = speciesRecs.length - metCriteriaCount;

        // Per-species hierarchical aggregation
        const bySp = new Map();
        for (const r of speciesRecs) {
          if (!bySp.has(r.autoId)) bySp.set(r.autoId, []);
          bySp.get(r.autoId).push(r);
        }

        const speciesStats = [];
        const tiers = { "Highly Likely": [], Likely: [], Possible: [], "Need More Data": [] };

        for (const [code, list] of Array.from(bySp.entries()).sort((a, b) => a[0].localeCompare(b[0]))) {
          const spInfo = resolveSpecies(code);
          let bestTier = "Need More Data";
          for (const r of list) {
            if (TIER_RANK[r.tier] < TIER_RANK[bestTier]) bestTier = r.tier;
          }
          const stat = {
            kproCode: code,
            nabatCode: spInfo ? spInfo.nabat_code : code,
            commonName: spInfo ? spInfo.common_name : code,
            scientificName: spInfo ? spInfo.scientific_name : "",
            highestTier: bestTier,
            totalFiles: list.length,
            hlFiles: list.filter((x) => x.tier === "Highly Likely").length,
            lkFiles: list.filter((x) => x.tier === "Likely").length,
            posFiles: list.filter((x) => x.tier === "Possible").length,
            nmdFiles: list.filter((x) => x.tier === "Need More Data").length,
            maxPulses: Math.max(...list.map((x) => x.pulses)),
            maxRatio: Math.max(...list.map((x) => x.matchRatio)),
          };
          speciesStats.push(stat);
          tiers[bestTier].push(stat);
        }

        const siteCode = grtsId && quadrant ? `${grtsId}_${quadrant}` : grtsId || fileObj.name.replace(/\.[^.]+$/, "");
        const label = groups.length > 1 ? `${siteCode} — ${grp.label}` : siteCode;

        builtSites.push({
          id: safeSlug(label),
          siteCode,
          label,
          sourceName: fileObj.name,
          headers,
          recordings: grp.recs,
          totalRows: grp.recs.length,
          noiseCount,
          noIdCount,
          nonNoiseCount: grp.recs.length - noiseCount,
          metCriteriaCount,
          notMetCriteriaCount,
          startIso,
          endIso,
          dateRangeStr: formatDateRange(startIso, endIso),
          speciesStats,
          tiers,
          speciesTested: tested,
          curationAlerts: computeCurationAlerts(speciesStats.map((s) => s.kproCode)),
          landowner: {
            ...profile,
            grts_id: grtsId,
            quadrant,
            week_number: weekCounter++,
          },
        });
      }
    }

    state.sites = builtSites;
    renderResults();
  }

  function splitRecordings(recs, mode) {
    if (!recs.length) return [];
    if (mode === "single") return [{ label: "All Recordings", recs }];

    if (mode === "week") {
      const buckets = new Map();
      for (const r of recs) {
        let key = "Undated";
        if (r.surveyNight) {
          const [y, m, d] = r.surveyNight.split("-").map(Number);
          const dt = new Date(Date.UTC(y, m - 1, d));
          const dow = (dt.getUTCDay() + 6) % 7; // Monday = 0
          const mon = shiftDateDays(r.surveyNight, -dow);
          const fri = shiftDateDays(mon, 4);
          key = `Week ${mon} to ${fri}`;
        }
        if (!buckets.has(key)) buckets.set(key, []);
        buckets.get(key).push(r);
      }
      return Array.from(buckets.entries())
        .sort((a, b) => a[0].localeCompare(b[0]))
        .map(([label, list]) => ({ label, recs: list }));
    }

    // gap mode (> 2 days between consecutive acoustic nights)
    const dated = recs.filter((r) => r.surveyNight).sort((a, b) => a.surveyNight.localeCompare(b.surveyNight));
    const undated = recs.filter((r) => !r.surveyNight);
    const sessions = [];
    for (const r of dated) {
      if (!sessions.length) {
        sessions.push([r]);
      } else {
        const prev = sessions[sessions.length - 1][sessions[sessions.length - 1].length - 1].surveyNight;
        const diffDays = (Date.parse(r.surveyNight) - Date.parse(prev)) / 86400000;
        if (diffDays > 2) sessions.push([r]);
        else sessions[sessions.length - 1].push(r);
      }
    }
    const out = sessions.map((list, idx) => ({
      label: `Session ${idx + 1} (${list[0].surveyNight} to ${list[list.length - 1].surveyNight})`,
      recs: list,
    }));
    if (undated.length) out.push({ label: "Undated", recs: undated });
    return out;
  }

  function buildCleanedCsvForSite(site, includeTierCol) {
    const nonNoise = site.recordings
      .filter((r) => r.tier !== "NOISE")
      .sort((a, b) => {
        const aId = a.tier === "NO ID" ? "~" : a.autoId;
        const bId = b.tier === "NO ID" ? "~" : b.autoId;
        if (aId !== bId) return aId.localeCompare(bId);
        if (b.matchRatio !== a.matchRatio) return b.matchRatio - a.matchRatio;
        if (b.pulses !== a.pulses) return b.pulses - a.pulses;
        return (a.inFile || "").localeCompare(b.inFile || "");
      });

    const headers = [...site.headers];
    if (includeTierCol) {
      if (!headers.includes("SOP_LIKELIHOOD")) headers.push("SOP_LIKELIHOOD");
      if (!headers.includes("SURVEY_NIGHT")) headers.push("SURVEY_NIGHT");
    }
    const rows = nonNoise.map((r) => {
      const copy = { ...r.rawRow };
      if (includeTierCol) {
        copy.SOP_LIKELIHOOD = r.tier;
        copy.SURVEY_NIGHT = r.surveyNight || "";
      }
      return copy;
    });
    return toCsvText(headers, rows);
  }

  function renderFileChips() {
    const box = document.getElementById("file-chips");
    if (!state.uploadedFiles.length) {
      box.innerHTML = "";
      return;
    }
    box.innerHTML = state.uploadedFiles
      .map(
        (f, i) => `
      <span class="file-chip">
        ${escapeHtml(f.name)} (${f.parsed.rows.length.toLocaleString()} rows${f.isSummary ? " · idsummary" : ""})
        <button type="button" class="btn btn-sm" style="padding:1px 6px;border:none;background:transparent;" data-remove-file="${i}" aria-label="Remove file">&times;</button>
      </span>`
      )
      .join("");
    box.querySelectorAll("[data-remove-file]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.uploadedFiles.splice(Number(btn.dataset.removeFile), 1);
        renderFileChips();
        analyzeUploadedFiles();
      });
    });
  }

  function renderResults() {
    const container = document.getElementById("results-container");
    const exportBar = document.getElementById("export-actions");

    if (!state.sites.length) {
      exportBar.style.display = "none";
      container.innerHTML =
        '<div class="empty-state">Drop a Kaleidoscope Pro <code>id.csv</code> or Excel workbook (<code>.xlsx</code>) above to filter NOISE, classify Texas bat species per the 2026 TPWD SOP, and generate ready-to-submit reports.</div>';
      return;
    }

    exportBar.style.display = "flex";
    const profile = getProfileFromForm();

    container.innerHTML = state.sites
      .map((site, idx) => {
        const tierBlocks = [
          { key: "Highly Likely", cls: "tier-hl", hint: "≥15p, ≥0.86" },
          { key: "Likely", cls: "tier-lk", hint: "≥15p, 0.75–0.859" },
          { key: "Possible", cls: "tier-pos", hint: "≥5p, ≥0.60" },
          { key: "Need More Data", cls: "tier-nmd", hint: "<0.60 or <5p" },
        ]
          .map((t) => {
            const list = site.tiers[t.key];
            const itemsHtml = list.length
              ? `<ul>${list
                  .map(
                    (sp) =>
                      `<li><span>${escapeHtml(sp.commonName)}</span><span class="code-tag">${escapeHtml(sp.kproCode)}</span></li>`
                  )
                  .join("")}</ul>`
              : `<span style="color:var(--text-muted);font-style:italic;font-size:0.84rem;">None</span>`;
            return `
            <div class="tier-col ${t.cls}">
              <div class="tier-head"><span>${t.key} (${list.length})</span><span style="font-weight:500;font-size:0.74rem;opacity:0.85;">${t.hint}</span></div>
              <div class="tier-body">${itemsHtml}</div>
            </div>`;
          })
          .join("");

        const alertsHtml = site.curationAlerts
          .map((a) => `<div class="alert-box"><strong>TPWD Curation Note:</strong> ${escapeHtml(a)}</div>`)
          .join("");

        const tableRows = site.speciesStats
          .map((sp) => {
            const badgeCls =
              sp.highestTier === "Highly Likely"
                ? "badge-hl"
                : sp.highestTier === "Likely"
                ? "badge-lk"
                : sp.highestTier === "Possible"
                ? "badge-pos"
                : "badge-nmd";
            return `
            <tr>
              <td><strong>${escapeHtml(sp.commonName)}</strong><br/><span style="color:var(--text-muted);font-style:italic;font-size:0.78rem;">${escapeHtml(sp.scientificName)}</span></td>
              <td><code>${escapeHtml(sp.kproCode)}</code> / <code>${escapeHtml(sp.nabatCode)}</code></td>
              <td><span class="badge ${badgeCls}">${escapeHtml(sp.highestTier)}</span></td>
              <td class="num">${sp.totalFiles}</td>
              <td class="num">${sp.hlFiles}</td>
              <td class="num">${sp.lkFiles}</td>
              <td class="num">${sp.posFiles}</td>
              <td class="num">${sp.nmdFiles}</td>
              <td class="num">${sp.maxPulses}</td>
              <td class="num">${sp.maxRatio.toFixed(3)}</td>
            </tr>`;
          })
          .join("");

        return `
        <div class="site-card" data-site-index="${idx}">
          <div class="site-card-header">
            <div>
              <h3>${escapeHtml(site.label)}</h3>
              <div style="font-size:0.84rem;color:var(--text-secondary);">
                ${escapeHtml(site.dateRangeStr)} · Source: <code>${escapeHtml(site.sourceName)}</code>
              </div>
            </div>
            <div class="btn-row">
              <button type="button" class="btn btn-sm" data-dl-csv="${idx}">Download Cleaned id.csv</button>
              <button type="button" class="btn btn-sm btn-primary" data-dl-docx="${idx}">Landowner Report (.docx)</button>
            </div>
          </div>

          <div class="metrics-grid">
            <div class="metric-box"><div class="metric-label">Total Rows</div><div class="metric-value">${site.totalRows.toLocaleString()}</div></div>
            <div class="metric-box"><div class="metric-label">NOISE Filtered</div><div class="metric-value">${site.noiseCount.toLocaleString()}</div></div>
            <div class="metric-box"><div class="metric-label">NO ID Retained</div><div class="metric-value">${site.noIdCount.toLocaleString()}</div></div>
            <div class="metric-box"><div class="metric-label">Met Criteria</div><div class="metric-value">${site.metCriteriaCount.toLocaleString()}</div></div>
            <div class="metric-box"><div class="metric-label">Below Criteria</div><div class="metric-value">${site.notMetCriteriaCount.toLocaleString()}</div></div>
            <div class="metric-box"><div class="metric-label">Auto-ID Species</div><div class="metric-value">${site.speciesStats.length}</div></div>
          </div>

          ${alertsHtml}
          <div class="tier-grid">${tierBlocks}</div>

          ${
            site.speciesStats.length
              ? `<div class="table-wrap">
                  <table class="data-table">
                    <thead>
                      <tr>
                        <th>Species</th>
                        <th>KPro / NABat</th>
                        <th>Hierarchical Tier</th>
                        <th class="num">Total</th>
                        <th class="num">HL</th>
                        <th class="num">Likely</th>
                        <th class="num">Pos</th>
                        <th class="num">NMD</th>
                        <th class="num">Max Pulses</th>
                        <th class="num">Max Ratio</th>
                      </tr>
                    </thead>
                    <tbody>${tableRows}</tbody>
                  </table>
                </div>`
              : `<p style="color:var(--text-muted);font-size:0.88rem;margin:0;">No bat species Auto-ID recordings found in this period.</p>`
          }
        </div>`;
      })
      .join("");

    // Bind per-site download buttons
    container.querySelectorAll("[data-dl-csv]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const site = state.sites[Number(btn.dataset.dlCsv)];
        const csv = buildCleanedCsvForSite(site, profile.include_tier_col);
        downloadBlob(new Blob([csv], { type: "text/csv;charset=utf-8" }), `${site.id}_cleaned_id.csv`);
        showToast(`Downloaded ${site.id}_cleaned_id.csv (NOISE removed, NO ID preserved)`);
      });
    });

    container.querySelectorAll("[data-dl-docx]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const site = state.sites[Number(btn.dataset.dlDocx)];
        try {
          const blob = await window.TxBatOOXML.generateLandownerDocxBlob(site, {
            includeScientificNames: profile.include_sci,
          });
          const loSlug = safeSlug(site.landowner.landowner_name || site.id);
          downloadBlob(blob, `${site.id}_${loSlug}_Landowner_Report.docx`);
          showToast(`Generated Landowner Report (.docx) for ${site.label}`);
        } catch (err) {
          alert(err.message);
        }
      });
    });
  }

  // ---- Tab 2: Curated GRTS Species Lookup (All 37 Chapters) ----
  function initGrtsLookup() {
    const chapSel = document.getElementById("grts-chapter-select");
    const chapters = Array.from(new Set(REF.grts.map((g) => g.chapter).filter(Boolean))).sort();
    chapSel.innerHTML =
      `<option value="">All 37 TMN Chapters (${REF.grts.length} sites)</option>` +
      chapters.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");

    const renderGrtsTable = () => {
      const chap = chapSel.value;
      const query = document.getElementById("grts-search-input").value.trim().toLowerCase();
      const filtered = REF.grts.filter((r) => {
        if (chap && r.chapter !== chap) return false;
        if (!query) return true;
        return (
          r.grts_id.toLowerCase().includes(query) ||
          r.county.toLowerCase().includes(query) ||
          r.quadrant.toLowerCase().includes(query) ||
          r.chapter.toLowerCase().includes(query) ||
          r.final_kpro_codes.toLowerCase().includes(query)
        );
      });

      document.getElementById("grts-count-label").textContent = `Showing ${filtered.length} curated GRTS quadrant${filtered.length === 1 ? "" : "s"}`;
      const tbody = document.getElementById("grts-table-body");
      tbody.innerHTML = filtered
        .slice(0, 120)
        .map((r, i) => {
          const adds = r.bats_to_add
            ? r.bats_to_add
                .split(",")
                .map((c) => `<span class="species-pill add">+${escapeHtml(c.trim())}</span>`)
                .join("")
            : '<span style="color:var(--text-muted)">—</span>';
          const subs = r.bats_to_subtract
            ? r.bats_to_subtract
                .split(",")
                .map((c) => `<span class="species-pill sub">−${escapeHtml(c.trim())}</span>`)
                .join("")
            : '<span style="color:var(--text-muted)">—</span>';
          return `
          <tr>
            <td><strong>${escapeHtml(r.grts_id)}_${escapeHtml(r.quadrant)}</strong><br/><span style="font-size:0.78rem;color:var(--text-muted);">${escapeHtml(r.county)} Co. · ${escapeHtml(r.chapter)}</span></td>
            <td><div class="species-pill-list">${adds}</div></td>
            <td><div class="species-pill-list">${subs}</div></td>
            <td><code style="font-size:0.8rem;">${escapeHtml(r.final_kpro_codes)}</code></td>
            <td>
              <div class="btn-row" style="gap:6px;">
                <button type="button" class="btn btn-sm" data-copy-kpro="${escapeHtml(r.final_kpro_codes)}">Copy KPro</button>
                <button type="button" class="btn btn-sm btn-primary" data-use-grts="${escapeHtml(r.grts_id)}" data-use-quad="${escapeHtml(r.quadrant)}" data-use-chap="${escapeHtml(r.chapter)}" data-use-sp="${escapeHtml(r.final_kpro_codes)}">Use in Scripts</button>
              </div>
            </td>
          </tr>`;
        })
        .join("");

      tbody.querySelectorAll("[data-copy-kpro]").forEach((btn) => {
        btn.addEventListener("click", async () => {
          try {
            await navigator.clipboard.writeText(btn.dataset.copyKpro);
            showToast("Copied curated 6-letter KPro species list to clipboard");
          } catch (_) {
            showToast(btn.dataset.copyKpro);
          }
        });
      });

      tbody.querySelectorAll("[data-use-grts]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const siteCode = `${btn.dataset.useGrts}_${btn.dataset.useQuad}`;
          document.getElementById("script-site-label").value = siteCode;
          document.getElementById("script-species").value = btn.dataset.useSp;
          document.getElementById("inp-grts").value = btn.dataset.useGrts;
          document.getElementById("inp-quad").value = btn.dataset.useQuad;
          document.getElementById("inp-chapter").value = btn.dataset.useChap;
          updateScriptPreviews();
          activateTab("tab-scripts");
          showToast(`Loaded curated species list for GRTS ${siteCode}`);
        });
      });
    };

    chapSel.addEventListener("change", renderGrtsTable);
    document.getElementById("grts-search-input").addEventListener("input", renderGrtsTable);
    renderGrtsTable();
  }

  // ---- Tab 3: KPro CLI Batch & Cross-Platform NOISE Cleanup Script Generator ----
  function buildKproScripts() {
    const label = safeSlug(document.getElementById("script-site-label").value || "75090_SE");
    const wavIn = document.getElementById("script-in-dir").value.trim() || `C:\\BatData\\WAV\\${label}`;
    const kproOut = document.getElementById("script-out-dir").value.trim() || `C:\\BatData\\KPro\\${label}`;
    const species = document
      .getElementById("script-species")
      .value.split(/[,\s]+/)
      .map((s) => s.trim().toUpperCase())
      .filter(Boolean)
      .join(",");

    const ini = [
      `# Wildlife Acoustics Kaleidoscope Pro Settings Reference`,
      `# Site: ${label}`,
      `[Batch]`,
      `InputDirectory=${wavIn}`,
      `OutputDirectory=${kproOut}`,
      `IncludeSubdirectories=1`,
      `OutputWav=1`,
      `CreateSubdirectories=Nightly`,
      `DeleteNoise=0`,
      ``,
      `[AutoID]`,
      `Classifier=Bats of North America`,
      `Sensitivity=0`,
      `Species=${species}`,
    ].join("\n");

    const winBat = [
      `@echo off`,
      `setlocal`,
      `echo === Running Kaleidoscope Pro CLI for ${label} ===`,
      `set "KCLI=C:\\Program Files (x86)\\Wildlife Acoustics\\kaleidoscope\\kaleidoscope-cli.exe"`,
      `if not exist "%KCLI%" set "KCLI=C:\\Program Files\\Wildlife Acoustics\\kaleidoscope\\kaleidoscope-cli.exe"`,
      `if not exist "%KCLI%" (`,
      `  echo ERROR: kaleidoscope-cli.exe not found. Activate a Kaleidoscope Pro license first.`,
      `  pause & exit /b 1`,
      `)`,
      `mkdir "${kproOut}" 2>nul`,
      `"%KCLI%" "%~dp0${label}_kpro_settings.ini"`,
      `echo Done! Drag the output id.csv into TX Bat Acoustic Analyzer to generate reports.`,
      `pause`,
    ].join("\r\n");

    const unixSh = [
      `#!/usr/bin/env bash`,
      `set -euo pipefail`,
      `echo "=== Running Kaleidoscope Pro CLI for ${label} ==="`,
      `KCLI="$(command -v kaleidoscope-cli || true)"`,
      `if [ -z "$KCLI" ] && [ -x "/Applications/Kaleidoscope.app/Contents/MacOS/kaleidoscope-cli" ]; then`,
      `  KCLI="/Applications/Kaleidoscope.app/Contents/MacOS/kaleidoscope-cli"`,
      `fi`,
      `if [ -z "$KCLI" ]; then`,
      `  echo "ERROR: kaleidoscope-cli not found. Install Kaleidoscope Pro and activate a license."`,
      `  exit 1`,
      `fi`,
      `SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"`,
      `mkdir -p "${kproOut}"`,
      `"$KCLI" "$SCRIPT_DIR/${label}_kpro_settings.ini"`,
      `echo "Done! Drag the output id.csv into TX Bat Acoustic Analyzer to generate reports."`,
    ].join("\n");

    const noiseWin = [
      `@echo off`,
      `echo === Safe NOISE Folder & macOS ._* Cleaner (Windows) ===`,
      `set "ROOT=${kproOut}"`,
      `echo Scanning: %ROOT%`,
      `for /d /r "%ROOT%" %%D in (NOISE) do (`,
      `  if exist "%%D" (`,
      `    echo Removing NOISE folder: %%D`,
      `    rmdir /s /q "%%D"`,
      `  )`,
      `)`,
      `del /s /q "%ROOT%\\._*" 2>nul`,
      `echo Cleanup complete.`,
      `pause`,
    ].join("\r\n");

    const noiseUnix = [
      `#!/usr/bin/env bash`,
      `set -euo pipefail`,
      `ROOT="${kproOut}"`,
      `echo "=== Safe NOISE Folder & macOS ._* Cleaner (macOS / Linux) ==="`,
      `echo "Scanning: $ROOT"`,
      `find "$ROOT" -type d -name "NOISE" -print -exec rm -rf {} +`,
      `find "$ROOT" -type f -name "._*" -print -delete`,
      `echo "Cleanup complete."`,
    ].join("\n");

    return { label, ini, winBat, unixSh, noiseWin, noiseUnix };
  }

  function updateScriptPreviews() {
    const b = buildKproScripts();
    document.getElementById("preview-kpro-ini").textContent = b.ini;
    document.getElementById("preview-noise-script").textContent =
      "# macOS / Linux (.sh):\n" + b.noiseUnix + "\n\n:: Windows (.bat):\n" + b.noiseWin;
  }

  // ---- Navigation & Wiring ----
  function activateTab(tabId) {
    document.querySelectorAll(".nav-tab").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.tab === tabId);
    });
    document.querySelectorAll(".tab-panel").forEach((p) => {
      p.classList.toggle("active", p.id === tabId);
    });
  }

  async function handleFileSelection(fileList) {
    for (const file of Array.from(fileList)) {
      try {
        const parsed = await readUploadedFile(file);
        const isSummary = /idsummary/i.test(file.name);
        state.uploadedFiles.push({ name: file.name, parsed, isSummary });
      } catch (err) {
        alert(`Could not read ${file.name}: ${err.message}`);
      }
    }
    renderFileChips();
    analyzeUploadedFiles();
    showToast(`Loaded ${fileList.length} file(s) locally`);
  }

  function init() {
    restoreProfileFromStorage();

    // Tabs
    document.querySelectorAll(".nav-tab").forEach((btn) => {
      btn.addEventListener("click", () => activateTab(btn.dataset.tab));
    });

    // Dropzone
    const dz = document.getElementById("dropzone");
    const fileInput = document.getElementById("file-input");
    dz.addEventListener("click", () => fileInput.click());
    dz.addEventListener("dragover", (e) => {
      e.preventDefault();
      dz.classList.add("dragover");
    });
    dz.addEventListener("dragleave", () => dz.classList.remove("dragover"));
    dz.addEventListener("drop", (e) => {
      e.preventDefault();
      dz.classList.remove("dragover");
      if (e.dataTransfer.files && e.dataTransfer.files.length) {
        handleFileSelection(e.dataTransfer.files);
      }
    });
    fileInput.addEventListener("change", () => {
      if (fileInput.files && fileInput.files.length) {
        handleFileSelection(fileInput.files);
        fileInput.value = "";
      }
    });

    // Re-analyze on any form control change
    [
      "inp-chapter",
      "inp-analyst",
      "inp-landowner",
      "inp-title",
      "inp-place",
      "inp-grts",
      "inp-quad",
      "inp-address",
      "inp-hours",
      "inp-split",
      "chk-strict-possible",
      "chk-sci-names",
      "chk-tier-col",
    ].forEach((id) => {
      const el = document.getElementById(id);
      if (el) {
        el.addEventListener("change", analyzeUploadedFiles);
        el.addEventListener("input", saveProfileToStorage);
      }
    });

    // Global export buttons
    document.getElementById("btn-export-tpwd").addEventListener("click", async () => {
      if (!state.sites.length) return;
      const profile = getProfileFromForm();
      try {
        const blob = await window.TxBatOOXML.generateTpwdSummaryXlsxBlob(state.sites, {
          chapterName: profile.chapter_name,
          volunteerHours: profile.volunteer_hours,
        });
        downloadBlob(blob, `${safeSlug(profile.chapter_name || "TPWD")}_Summary_Report.xlsx`);
        showToast("Generated TPWD Summary Report (.xlsx)");
      } catch (err) {
        alert(err.message);
      }
    });

    document.getElementById("btn-export-bundle").addEventListener("click", async () => {
      if (!state.sites.length || !window.JSZip) return;
      const profile = getProfileFromForm();
      const zip = new window.JSZip();
      const xlsxBlob = await window.TxBatOOXML.generateTpwdSummaryXlsxBlob(state.sites, {
        chapterName: profile.chapter_name,
        volunteerHours: profile.volunteer_hours,
      });
      zip.file("TPWD_Summary_Report.xlsx", xlsxBlob);
      const csvDir = zip.folder("cleaned_csv");
      const docxDir = zip.folder("landowner_reports");

      for (const site of state.sites) {
        csvDir.file(`${site.id}_cleaned_id.csv`, buildCleanedCsvForSite(site, profile.include_tier_col));
        const docxBlob = await window.TxBatOOXML.generateLandownerDocxBlob(site, {
          includeScientificNames: profile.include_sci,
        });
        const loSlug = safeSlug(site.landowner.landowner_name || site.id);
        docxDir.file(`${site.id}_${loSlug}_Landowner_Report.docx`, docxBlob);
      }
      const bundleBlob = await zip.generateAsync({ type: "blob" });
      downloadBlob(bundleBlob, `${safeSlug(profile.chapter_name || "TX_Bat")}_Complete_Package.zip`);
      showToast("Downloaded complete ZIP package (Summary XLSX + Cleaned CSVs + Landowner DOCXs)");
    });

    document.getElementById("btn-clear-files").addEventListener("click", () => {
      state.uploadedFiles = [];
      state.sites = [];
      renderFileChips();
      renderResults();
    });

    // Script tab
    ["script-site-label", "script-in-dir", "script-out-dir", "script-species"].forEach((id) => {
      document.getElementById(id).addEventListener("input", updateScriptPreviews);
    });

    document.getElementById("btn-dl-kpro-zip").addEventListener("click", async () => {
      const b = buildKproScripts();
      if (!window.JSZip) {
        downloadBlob(new Blob([b.ini], { type: "text/plain" }), `${b.label}_kpro_settings.ini`);
        return;
      }
      const zip = new window.JSZip();
      zip.file(`${b.label}_kpro_settings.ini`, b.ini);
      zip.file(`run_kpro_${b.label}.bat`, b.winBat);
      zip.file(`run_kpro_${b.label}.sh`, b.unixSh);
      zip.file(`clean_noise_${b.label}.bat`, b.noiseWin);
      zip.file(`clean_noise_${b.label}.sh`, b.noiseUnix);
      const blob = await zip.generateAsync({ type: "blob" });
      downloadBlob(blob, `${b.label}_kpro_and_cleanup_scripts.zip`);
      showToast(`Downloaded cross-platform KPro & NOISE cleanup scripts for ${b.label}`);
    });

    initGrtsLookup();
    updateScriptPreviews();
    renderResults();
  }

  document.addEventListener("DOMContentLoaded", init);
})();
