import { compactInspectorKey, inspectorNameSimilarity } from './normalizer.js';

export const INSPECTOR_AUTO = '__AUTO__';
export const INSPECTOR_ALL = '__ALL__';
export const DATE_ALL = '__ALL__';

/**
 * Determine the best default target date given Excel dates and uploaded PDFs.
 */
export function resolveDefaultDate(excelParsed, pdfList = []) {
  const excelDates = excelParsed?.availableDates || [];
  const excelDateSet = new Set(excelDates);

  // 1. Prefer a date detected from uploaded PDFs that also exists in Excel
  const pdfDates = pdfList.map((p) => p.detectedDate).filter(Boolean);
  for (const d of pdfDates) {
    if (excelDateSet.has(d)) return d;
  }
  // 2. Otherwise first PDF detected date
  if (pdfDates.length > 0) return pdfDates[0];
  // 3. Otherwise latest date in Excel
  if (excelDates.length > 0) return excelDates[0];
  return DATE_ALL;
}

/**
 * Auto-detect which Excel inspector a PDF belongs to using:
 *   1) Container overlap with Excel rows on targetDate
 *   2) Name similarity from PDF header lines / detectedInspector / filename
 */
export function detectPdfInspector(pdf, dateRowsByInspector, allInspectorsList) {
  const pdfUnique = new Set(pdf.records.map((r) => r.container));
  const headerBlob = compactInspectorKey((pdf.headerLines || []).join(' '));
  const fileBlob = compactInspectorKey(pdf.fileName || '');

  let bestOverlap = { key: '', name: '', count: 0 };
  for (const [key, group] of dateRowsByInspector.entries()) {
    let overlap = 0;
    for (const c of pdfUnique) {
      if (group.containerSet.has(c)) overlap++;
    }
    if (overlap > bestOverlap.count) {
      bestOverlap = { key, name: group.displayName, count: overlap };
    }
  }

  let bestName = { key: '', name: '', score: 0 };
  const candidates = Array.from(dateRowsByInspector.values()).map((g) => ({
    key: g.key,
    name: g.displayName,
  }));
  // Include inspectors from other dates as secondary fallback
  const seenKeys = new Set(candidates.map((c) => c.key));
  for (const insp of allInspectorsList || []) {
    const k = compactInspectorKey(insp);
    if (k && !seenKeys.has(k)) {
      candidates.push({ key: k, name: insp });
      seenKeys.add(k);
    }
  }

  for (const cand of candidates) {
    let score = 0;
    if (pdf.detectedInspector) {
      score = Math.max(score, inspectorNameSimilarity(pdf.detectedInspector, cand.name));
    }
    if (cand.key.length >= 4 && headerBlob.includes(cand.key)) {
      score = Math.max(score, 0.96);
    }
    if (cand.key.length >= 4 && fileBlob.includes(cand.key)) {
      score = Math.max(score, 0.85);
    }
    if (score > bestName.score) {
      bestName = { key: cand.key, name: cand.name, score };
    }
  }

  // Combined decision:
  // If strong container overlap (>= 2 containers or >= 30% of PDF) exists, trust overlap!
  const overlapRatio = pdfUnique.size > 0 ? bestOverlap.count / pdfUnique.size : 0;
  const strongOverlap = bestOverlap.count >= 2 || (pdfUnique.size > 0 && overlapRatio >= 0.3);

  if (strongOverlap) {
    const headerAgrees = bestName.key === bestOverlap.key && bestName.score >= 0.65;
    return {
      inspectorName: bestOverlap.name,
      inspectorKey: bestOverlap.key,
      method: headerAgrees ? 'header+overlap' : 'overlap',
      overlapCount: bestOverlap.count,
      nameScore: headerAgrees ? bestName.score : 0,
      confidence: headerAgrees ? 'high' : overlapRatio >= 0.5 ? 'high' : 'medium',
    };
  }

  if (bestName.score >= 0.68) {
    return {
      inspectorName: bestName.name,
      inspectorKey: bestName.key,
      method: 'header',
      overlapCount: dateRowsByInspector.get(bestName.key)
        ? [...pdfUnique].filter((c) => dateRowsByInspector.get(bestName.key).containerSet.has(c)).length
        : 0,
      nameScore: bestName.score,
      confidence: bestName.score >= 0.9 ? 'high' : 'medium',
    };
  }

  return {
    inspectorName: pdf.detectedInspector || '',
    inspectorKey: INSPECTOR_ALL,
    method: 'all',
    overlapCount: 0,
    nameScore: 0,
    confidence: 'low',
  };
}

/**
 * Compare normalized fields between a PDF record and an Excel row.
 */
function compareFields(pdfRec, excelRow) {
  const diffs = [];

  const checks = [
    {
      field: 'DMG',
      label: 'الإصابة (DMG)',
      pdfVal: pdfRec.dmg,
      pdfRaw: pdfRec.rawDmg || pdfRec.dmg,
      excelVal: excelRow.dmg,
      excelRaw: excelRow.rawDmg || excelRow.dmg,
      severity: 'high',
    },
    {
      field: 'SIZE',
      label: 'المقاس (Size)',
      pdfVal: pdfRec.size,
      pdfRaw: pdfRec.rawSize || pdfRec.size,
      excelVal: excelRow.size,
      excelRaw: excelRow.rawSize || excelRow.size,
      severity: 'medium',
    },
    {
      field: 'TYPE',
      label: 'النوع (Type)',
      pdfVal: pdfRec.type,
      pdfRaw: pdfRec.rawType || pdfRec.type,
      excelVal: excelRow.type,
      excelRaw: excelRow.rawType || excelRow.type,
      severity: 'medium',
    },
    {
      field: 'LINE',
      label: 'الخط الملاحي (Line)',
      pdfVal: pdfRec.line,
      pdfRaw: pdfRec.rawLine || pdfRec.line,
      excelVal: excelRow.line,
      excelRaw: excelRow.rawLine || excelRow.line,
      severity: 'medium',
    },
  ];

  for (const c of checks) {
    // Both empty -> no mismatch
    if (!c.pdfVal && !c.excelVal) continue;
    // Both present and equal -> ok
    if (c.pdfVal && c.excelVal && c.pdfVal === c.excelVal) continue;
    // PDF empty (N/A) but Excel filled -> not an error (Excel is actually more complete)
    if (!c.pdfVal && c.excelVal) continue;

    // Either value differs OR Excel is missing a value that PDF has
    diffs.push({
      field: c.field,
      label: c.label,
      pdfValue: c.pdfRaw || c.pdfVal || '—',
      excelValue: c.excelRaw || c.excelVal || '(فارغ)',
      kind: !c.excelVal ? 'excel_empty' : 'value_diff',
      severity: !c.excelVal ? 'low' : c.severity,
    });
  }

  return diffs;
}

/**
 * Full container audit reconciliation across 1 or multiple PDFs against an Excel sheet.
 *
 * @param {object} excelParsed - Result of parseExcelSheet()
 * @param {Array<object>} pdfEntries - Array of { id, parsed, selectedInspector }
 * @param {object} options - { targetDate }
 */
export function runReconciliation(excelParsed, pdfEntries = [], options = {}) {
  const allRows = excelParsed?.rows || [];
  const targetDate = options.targetDate || resolveDefaultDate(excelParsed, pdfEntries.map((e) => e.parsed));
  const filterByDate = targetDate && targetDate !== DATE_ALL;

  const dateRows = filterByDate ? allRows.filter((r) => r.date === targetDate) : allRows;

  // 1. Index Excel rows
  const allByContainer = new Map();
  for (const row of allRows) {
    if (!allByContainer.has(row.container)) allByContainer.set(row.container, []);
    allByContainer.get(row.container).push(row);
  }

  const dateByContainer = new Map();
  const dateRowsByInspector = new Map();

  for (const row of dateRows) {
    if (!dateByContainer.has(row.container)) dateByContainer.set(row.container, []);
    dateByContainer.get(row.container).push(row);

    const key = row.inspectorKey || '__UNASSIGNED__';
    if (!dateRowsByInspector.has(key)) {
      dateRowsByInspector.set(key, {
        key,
        displayName: row.inspector || '(بدون مفتش)',
        rawVariants: new Set(),
        rows: [],
        containerSet: new Set(),
        byContainer: new Map(),
      });
    }
    const grp = dateRowsByInspector.get(key);
    if (row.rawInspector !== '') grp.rawVariants.add(String(row.rawInspector));
    grp.rows.push(row);
    grp.containerSet.add(row.container);
    if (!grp.byContainer.has(row.container)) grp.byContainer.set(row.container, []);
    grp.byContainer.get(row.container).push(row);
  }

  // Global same-day Excel duplicates
  const excelDateDuplicates = [];
  for (const [container, rows] of dateByContainer.entries()) {
    if (rows.length > 1) {
      const distinctInspectors = [...new Set(rows.map((r) => r.inspector || '(بدون مفتش)'))];
      excelDateDuplicates.push({
        source: 'excel',
        scope: distinctInspectors.length > 1 ? 'cross_inspector' : 'same_inspector',
        container,
        count: rows.length,
        inspectors: distinctInspectors,
        rows,
      });
    }
  }

  // Formatting anomalies on targetDate
  const dateFormattingAnomalies = dateRows.filter((r) => r.hasFormattingAnomaly || !r.isValidISO);
  // Missing cells on targetDate
  const dateMissingCellRows = dateRows.filter((r) => r.missingFields.length > 0);

  // 2. Resolve inspector assignment for each PDF & run per-PDF reconciliation
  const perPdfResults = [];
  const pdfContainerPresence = new Map(); // container -> [{ pdfId, fileName, inspectorName, pdfNo, page }]
  const pdfContainersByInspectorKey = new Map(); // inspectorKey -> Set<container>
  const pdfsByInspectorKey = new Map(); // inspectorKey -> pdfMeta[]

  for (const entry of pdfEntries) {
    const pdf = entry.parsed;
    const requestedInspector = entry.selectedInspector || INSPECTOR_AUTO;

    let resolvedInspectorName = '';
    let resolvedInspectorKey = INSPECTOR_ALL;
    let detectionMethod = 'manual';
    let detectionConfidence = 'high';
    let overlapCount = 0;

    if (requestedInspector === INSPECTOR_AUTO) {
      const detected = detectPdfInspector(pdf, dateRowsByInspector, excelParsed?.availableInspectors);
      resolvedInspectorName = detected.inspectorName;
      resolvedInspectorKey = detected.inspectorKey;
      detectionMethod = detected.method;
      detectionConfidence = detected.confidence;
      overlapCount = detected.overlapCount;
    } else if (requestedInspector === INSPECTOR_ALL) {
      resolvedInspectorName = 'كل المفتشين';
      resolvedInspectorKey = INSPECTOR_ALL;
      detectionMethod = 'manual';
      detectionConfidence = 'high';
    } else {
      resolvedInspectorName = requestedInspector;
      resolvedInspectorKey = compactInspectorKey(requestedInspector);
      detectionMethod = 'manual';
      detectionConfidence = 'high';
      const grp = dateRowsByInspector.get(resolvedInspectorKey);
      if (grp) {
        const uniq = new Set(pdf.records.map((r) => r.container));
        overlapCount = [...uniq].filter((c) => grp.containerSet.has(c)).length;
      }
    }

    const inspectorGroup =
      resolvedInspectorKey !== INSPECTOR_ALL ? dateRowsByInspector.get(resolvedInspectorKey) : null;

    // Track internal PDF duplicates
    const seenInPdf = new Map();
    for (const rec of pdf.records) {
      if (!seenInPdf.has(rec.container)) seenInPdf.set(rec.container, []);
      seenInPdf.get(rec.container).push(rec);

      if (!pdfContainerPresence.has(rec.container)) pdfContainerPresence.set(rec.container, []);
      pdfContainerPresence.get(rec.container).push({
        pdfId: entry.id,
        fileName: pdf.fileName,
        inspectorName: resolvedInspectorName || pdf.detectedInspector || '—',
        pdfNo: rec.pdfNo,
        page: rec.page,
        time: rec.time,
      });
    }

    const pdfInternalDuplicates = [];
    for (const [container, recs] of seenInPdf.entries()) {
      if (recs.length > 1) {
        pdfInternalDuplicates.push({
          source: 'pdf_internal',
          pdfId: entry.id,
          fileName: pdf.fileName,
          inspectorName: resolvedInspectorName || pdf.detectedInspector || '—',
          container,
          count: recs.length,
          records: recs,
        });
      }
    }

    // Track union of PDF containers per resolved inspector (supports split multi-PDF per inspector)
    if (resolvedInspectorKey !== INSPECTOR_ALL) {
      if (!pdfContainersByInspectorKey.has(resolvedInspectorKey)) {
        pdfContainersByInspectorKey.set(resolvedInspectorKey, new Set());
        pdfsByInspectorKey.set(resolvedInspectorKey, []);
      }
      const cSet = pdfContainersByInspectorKey.get(resolvedInspectorKey);
      for (const rec of pdf.records) cSet.add(rec.container);
      pdfsByInspectorKey.get(resolvedInspectorKey).push({
        pdfId: entry.id,
        fileName: pdf.fileName,
        totalRecords: pdf.totalRecords,
        uniqueCount: pdf.uniqueCount,
      });
    }

    // Classify every unique container (and keep exact PDF record reference)
    const matched = [];
    const missingCompletely = [];
    const wrongInspector = [];
    const wrongDate = [];
    const fieldMismatches = [];

    const processedUnique = new Set();
    for (const rec of pdf.records) {
      if (processedUnique.has(rec.container)) continue;
      processedUnique.add(rec.container);

      const baseItem = {
        pdfId: entry.id,
        fileName: pdf.fileName,
        pdfInspector: resolvedInspectorName || pdf.detectedInspector || '—',
        container: rec.container,
        pdfRecord: rec,
      };

      const targetMatchRows =
        resolvedInspectorKey === INSPECTOR_ALL
          ? dateByContainer.get(rec.container) || []
          : inspectorGroup?.byContainer.get(rec.container) || [];

      if (targetMatchRows.length > 0) {
        const primaryExcel = targetMatchRows[0];
        const diffs = compareFields(rec, primaryExcel);
        const item = {
          ...baseItem,
          status: 'matched',
          excelRow: primaryExcel,
          allExcelMatches: targetMatchRows,
          diffs,
        };
        matched.push(item);

        if (diffs.length > 0) {
          fieldMismatches.push({
            ...item,
            diffs,
            hasValueDiff: diffs.some((d) => d.kind === 'value_diff'),
            hasExcelEmpty: diffs.some((d) => d.kind === 'excel_empty'),
          });
        }
        continue;
      }

      // Not found under target inspector on targetDate -> check same date under ANY other inspector
      const sameDateOtherRows = dateByContainer.get(rec.container) || [];
      if (sameDateOtherRows.length > 0) {
        wrongInspector.push({
          ...baseItem,
          status: 'wrong_inspector',
          excelRow: sameDateOtherRows[0],
          allExcelMatches: sameDateOtherRows,
          diffs: compareFields(rec, sameDateOtherRows[0]),
        });
        continue;
      }

      // Not found on targetDate -> check ENTIRE Excel sheet (other dates)
      const otherDateRows = allByContainer.get(rec.container) || [];
      if (otherDateRows.length > 0) {
        wrongDate.push({
          ...baseItem,
          status: 'wrong_date',
          excelRow: otherDateRows[0],
          allExcelMatches: otherDateRows,
          diffs: compareFields(rec, otherDateRows[0]),
        });
        continue;
      }

      // Completely missing from entire Excel sheet
      missingCompletely.push({
        ...baseItem,
        status: 'missing',
        excelRow: null,
        allExcelMatches: [],
        diffs: [],
      });
    }

    // Per-PDF extra in Excel (relative to this PDF alone; aggregated inspector-level extra is also computed below)
    const extraInExcel = [];
    if (inspectorGroup) {
      for (const row of inspectorGroup.rows) {
        if (!seenInPdf.has(row.container)) {
          extraInExcel.push({
            pdfId: entry.id,
            fileName: pdf.fileName,
            inspectorName: inspectorGroup.displayName,
            container: row.container,
            excelRow: row,
          });
        }
      }
    }

    perPdfResults.push({
      pdfId: entry.id,
      fileName: pdf.fileName,
      pageCount: pdf.pageCount,
      detectedDate: pdf.detectedDate,
      detectedInspector: pdf.detectedInspector,
      isScannedWarning: pdf.isScannedWarning,
      resolvedInspectorName: resolvedInspectorName || '(كل المفتشين)',
      resolvedInspectorKey,
      detectionMethod,
      detectionConfidence,
      overlapCount,
      pdfTotalRecords: pdf.totalRecords,
      pdfUniqueCount: pdf.uniqueCount,
      excelInspectorRows: inspectorGroup ? inspectorGroup.rows.length : dateRows.length,
      excelInspectorUnique: inspectorGroup ? inspectorGroup.containerSet.size : dateByContainer.size,
      matched,
      missingCompletely,
      wrongInspector,
      wrongDate,
      extraInExcel,
      fieldMismatches,
      pdfInternalDuplicates,
    });
  }

  // 3. Cross-PDF duplicates (same container appears in >= 2 distinct PDFs)
  const crossPdfDuplicates = [];
  for (const [container, occurrences] of pdfContainerPresence.entries()) {
    const distinctPdfIds = new Set(occurrences.map((o) => o.pdfId));
    if (distinctPdfIds.size > 1) {
      crossPdfDuplicates.push({
        source: 'cross_pdf',
        container,
        count: occurrences.length,
        pdfCount: distinctPdfIds.size,
        occurrences,
      });
    }
  }

  // 4. Aggregated Extra in Excel (computed per inspector across ALL uploaded PDFs for that inspector,
  // so an inspector with 2 split PDFs doesn't create false "extra" rows!)
  const aggregatedExtraInExcel = [];
  for (const [inspKey, pdfContainerSet] of pdfContainersByInspectorKey.entries()) {
    const grp = dateRowsByInspector.get(inspKey);
    if (!grp) continue;
    const linkedPdfs = pdfsByInspectorKey.get(inspKey) || [];
    const linkedFileNames = linkedPdfs.map((p) => p.fileName).join(' + ');
    const linkedPdfIds = linkedPdfs.map((p) => p.pdfId);

    for (const row of grp.rows) {
      if (!pdfContainerSet.has(row.container)) {
        aggregatedExtraInExcel.push({
          pdfId: linkedPdfIds[0] || '',
          linkedPdfIds,
          fileName: linkedFileNames,
          inspectorName: grp.displayName,
          inspectorKey: inspKey,
          container: row.container,
          excelRow: row,
        });
      }
    }
  }

  // 5. Daily Inspectors Summary Table (every inspector in Excel on targetDate + any unmatched PDF inspector)
  const inspectorsSummary = [];
  const handledInspectorKeys = new Set();

  for (const [inspKey, grp] of dateRowsByInspector.entries()) {
    handledInspectorKeys.add(inspKey);
    const linkedResults = perPdfResults.filter((r) => r.resolvedInspectorKey === inspKey);
    const hasPdf = linkedResults.length > 0;
    const pdfUniqueSet = pdfContainersByInspectorKey.get(inspKey) || new Set();

    const matchedCount = linkedResults.reduce((acc, r) => acc + r.matched.length, 0);
    const missingCount = linkedResults.reduce((acc, r) => acc + r.missingCompletely.length, 0);
    const wrongInspCount = linkedResults.reduce((acc, r) => acc + r.wrongInspector.length, 0);
    const wrongDateCount = linkedResults.reduce((acc, r) => acc + r.wrongDate.length, 0);
    const mismatchCount = linkedResults.reduce((acc, r) => acc + r.fieldMismatches.length, 0);
    const extraCount = hasPdf
      ? grp.rows.filter((r) => !pdfUniqueSet.has(r.container)).length
      : 0;
    const excelDupCount = grp.rows.length - grp.containerSet.size;
    const missingCellCount = grp.rows.filter((r) => r.missingFields.length > 0).length;

    let auditStatus = 'pending_pdf';
    if (hasPdf) {
      auditStatus =
        missingCount === 0 && wrongInspCount === 0 && wrongDateCount === 0 && extraCount === 0 && excelDupCount === 0
          ? 'exact_match'
          : 'has_issues';
    }

    inspectorsSummary.push({
      inspectorKey: inspKey,
      inspectorName: grp.displayName,
      rawVariants: [...grp.rawVariants],
      excelRows: grp.rows.length,
      excelUnique: grp.containerSet.size,
      excelDuplicates: excelDupCount,
      missingCellRows: missingCellCount,
      hasPdf,
      pdfFiles: linkedResults.map((r) => ({ pdfId: r.pdfId, fileName: r.fileName })),
      pdfTotal: linkedResults.reduce((acc, r) => acc + r.pdfTotalRecords, 0),
      pdfUnique: pdfUniqueSet.size,
      matchedCount,
      missingCount,
      wrongInspCount,
      wrongDateCount,
      extraCount,
      mismatchCount,
      auditStatus,
    });
  }

  // Also include PDFs whose inspector is NOT in Excel on targetDate (e.g. inspector has 0 rows in Excel!)
  for (const r of perPdfResults) {
    if (r.resolvedInspectorKey !== INSPECTOR_ALL && !handledInspectorKeys.has(r.resolvedInspectorKey)) {
      handledInspectorKeys.add(r.resolvedInspectorKey);
      inspectorsSummary.push({
        inspectorKey: r.resolvedInspectorKey,
        inspectorName: r.resolvedInspectorName,
        rawVariants: [],
        excelRows: 0,
        excelUnique: 0,
        excelDuplicates: 0,
        missingCellRows: 0,
        hasPdf: true,
        pdfFiles: [{ pdfId: r.pdfId, fileName: r.fileName }],
        pdfTotal: r.pdfTotalRecords,
        pdfUnique: r.pdfUniqueCount,
        matchedCount: r.matched.length,
        missingCount: r.missingCompletely.length,
        wrongInspCount: r.wrongInspector.length,
        wrongDateCount: r.wrongDate.length,
        extraCount: 0,
        mismatchCount: r.fieldMismatches.length,
        auditStatus: 'has_issues',
      });
    }
  }

  inspectorsSummary.sort((a, b) => b.excelRows - a.excelRows || b.pdfUnique - a.pdfUnique);

  // 6. Flatten aggregated lists across all PDFs
  const allMatched = perPdfResults.flatMap((r) => r.matched);
  const allMissingCompletely = perPdfResults.flatMap((r) => r.missingCompletely);
  const allWrongInspector = perPdfResults.flatMap((r) => r.wrongInspector);
  const allWrongDate = perPdfResults.flatMap((r) => r.wrongDate);
  const allFieldMismatches = perPdfResults.flatMap((r) => r.fieldMismatches);
  const allPdfInternalDuplicates = perPdfResults.flatMap((r) => r.pdfInternalDuplicates);

  const summary = {
    targetDate,
    isFilteredByDate: Boolean(filterByDate),
    excelTotalRowsAllDates: allRows.length,
    excelRowsOnDate: dateRows.length,
    excelUniqueOnDate: dateByContainer.size,
    excelInspectorsCountOnDate: dateRowsByInspector.size,
    pdfFilesCount: perPdfResults.length,
    pdfTotalRecords: perPdfResults.reduce((s, r) => s + r.pdfTotalRecords, 0),
    pdfUniqueRecords: perPdfResults.reduce((s, r) => s + r.pdfUniqueCount, 0),
    matchedCount: allMatched.length,
    missingCompletelyCount: allMissingCompletely.length,
    wrongInspectorCount: allWrongInspector.length,
    wrongDateCount: allWrongDate.length,
    extraInExcelCount: aggregatedExtraInExcel.length,
    fieldMismatchesCount: allFieldMismatches.length,
    pdfInternalDuplicatesCount: allPdfInternalDuplicates.length,
    crossPdfDuplicatesCount: crossPdfDuplicates.length,
    excelDateDuplicatesCount: excelDateDuplicates.length,
    totalDuplicatesCount:
      allPdfInternalDuplicates.length + crossPdfDuplicates.length + excelDateDuplicates.length,
    dateMissingCellRowsCount: dateMissingCellRows.length,
    dateFormattingAnomaliesCount: dateFormattingAnomalies.length,
  };

  return {
    summary,
    perPdfResults,
    inspectorsSummary,
    matched: allMatched,
    missingCompletely: allMissingCompletely,
    wrongInspector: allWrongInspector,
    wrongDate: allWrongDate,
    extraInExcel: aggregatedExtraInExcel,
    fieldMismatches: allFieldMismatches,
    duplicates: {
      pdfInternal: allPdfInternalDuplicates,
      crossPdf: crossPdfDuplicates,
      excelSameDay: excelDateDuplicates,
    },
    missingCellRows: dateMissingCellRows,
    formattingAnomalies: dateFormattingAnomalies,
  };
}
