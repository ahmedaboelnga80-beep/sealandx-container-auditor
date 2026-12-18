import { compactInspectorKey, inspectorNameSimilarity } from './normalizer.js';

export const INSPECTOR_AUTO = '__AUTO__';
export const INSPECTOR_ALL = '__ALL__';
export const DATE_ALL = '__ALL__';
export const DATE_PER_PDF = '__PER_PDF__';

/**
 * Determine the best default target date given Excel dates and uploaded PDFs.
 * If uploaded PDFs span 2+ distinct dates, automatically choose DATE_PER_PDF (multi-day/monthly batch audit).
 */
export function resolveDefaultDate(excelParsed, pdfList = []) {
  const excelDates = excelParsed?.availableDates || [];
  const excelDateSet = new Set(excelDates);

  const pdfDates = pdfList.map((p) => p.detectedDate).filter(Boolean);
  const matchingUniqueDates = [...new Set(pdfDates.filter((d) => excelDateSet.has(d)))];

  if (matchingUniqueDates.length >= 2) {
    return DATE_PER_PDF;
  }
  if (matchingUniqueDates.length === 1) {
    return matchingUniqueDates[0];
  }

  const allUniquePdfDates = [...new Set(pdfDates)];
  if (allUniquePdfDates.length >= 2) {
    return DATE_PER_PDF;
  }
  if (allUniquePdfDates.length === 1) {
    return allUniquePdfDates[0];
  }
  if (excelDates.length > 0) return excelDates[0];
  return DATE_ALL;
}

/**
 * Build fast O(1) lookup structures for a list of Excel rows.
 */
function buildRowSliceIndex(rows) {
  const byContainer = new Map();
  const byInspector = new Map();

  for (const row of rows) {
    if (!byContainer.has(row.container)) byContainer.set(row.container, []);
    byContainer.get(row.container).push(row);

    const key = row.inspectorKey || '__UNASSIGNED__';
    if (!byInspector.has(key)) {
      byInspector.set(key, {
        key,
        displayName: row.inspector || '(بدون مفتش)',
        rawVariants: new Set(),
        rows: [],
        containerSet: new Set(),
        byContainer: new Map(),
      });
    }
    const grp = byInspector.get(key);
    if (row.rawInspector !== '') grp.rawVariants.add(String(row.rawInspector));
    grp.rows.push(row);
    grp.containerSet.add(row.container);
    if (!grp.byContainer.has(row.container)) grp.byContainer.set(row.container, []);
    grp.byContainer.get(row.container).push(row);
  }

  return { rows, byContainer, byInspector };
}

/**
 * Auto-detect which Excel inspector a PDF belongs to using:
 *   1) Container overlap with Excel rows on the PDF's target date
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
    if (!c.pdfVal && !c.excelVal) continue;
    if (c.pdfVal && c.excelVal && c.pdfVal === c.excelVal) continue;
    if (!c.pdfVal && c.excelVal) continue;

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
 * Full container audit reconciliation supporting 1 to 100+ PDFs (single-day or multi-day/monthly)
 * against an Excel sheet.
 *
 * @param {object} excelParsed - Result of parseExcelSheet()
 * @param {Array<object>} pdfEntries - Array of { id, parsed, selectedInspector }
 * @param {object} options - { targetDate }
 */
export function runReconciliation(excelParsed, pdfEntries = [], options = {}) {
  const allRows = excelParsed?.rows || [];
  const targetDate = options.targetDate || resolveDefaultDate(excelParsed, pdfEntries.map((e) => e.parsed));
  const isPerPdfDateMode = targetDate === DATE_PER_PDF;
  const filterBySingleDate = Boolean(targetDate && targetDate !== DATE_ALL && !isPerPdfDateMode);

  // 1. Pre-index all Excel rows globally and by date in a single O(N) pass
  const allByContainer = new Map();
  const rowsByDateMap = new Map();

  for (const row of allRows) {
    if (!allByContainer.has(row.container)) allByContainer.set(row.container, []);
    allByContainer.get(row.container).push(row);

    const dKey = row.date || '__NO_DATE__';
    if (!rowsByDateMap.has(dKey)) rowsByDateMap.set(dKey, []);
    rowsByDateMap.get(dKey).push(row);
  }

  // Lazy cache for per-date slice indices
  const sliceIndexCache = new Map();
  function getSliceIndexForDate(dateKey) {
    const key = dateKey || DATE_ALL;
    if (sliceIndexCache.has(key)) return sliceIndexCache.get(key);
    const sliceRows = key === DATE_ALL ? allRows : rowsByDateMap.get(key) || [];
    const idx = buildRowSliceIndex(sliceRows);
    sliceIndexCache.set(key, idx);
    return idx;
  }

  // Determine active Excel scope for global stats & duplicates
  let scopedDates = [];
  let scopedExcelRows = [];
  if (filterBySingleDate) {
    scopedDates = [targetDate];
    scopedExcelRows = rowsByDateMap.get(targetDate) || [];
  } else if (isPerPdfDateMode) {
    const pdfDateSet = new Set(pdfEntries.map((e) => e.parsed?.detectedDate).filter(Boolean));
    if (pdfDateSet.size > 0) {
      scopedDates = [...pdfDateSet].sort((a, b) => b.localeCompare(a));
      scopedExcelRows = allRows.filter((r) => pdfDateSet.has(r.date));
    } else {
      scopedDates = [...rowsByDateMap.keys()].filter((d) => d !== '__NO_DATE__').sort((a, b) => b.localeCompare(a));
      scopedExcelRows = allRows;
    }
  } else {
    scopedDates = [...rowsByDateMap.keys()].filter((d) => d !== '__NO_DATE__').sort((a, b) => b.localeCompare(a));
    scopedExcelRows = allRows;
  }

  const globalScopeSlice = filterBySingleDate
    ? getSliceIndexForDate(targetDate)
    : buildRowSliceIndex(scopedExcelRows);

  // Global same-day Excel duplicates (checked per-date so two inspections on different days aren't falsely flagged!)
  const excelDateDuplicates = [];
  const datesToCheckDups = filterBySingleDate
    ? [targetDate]
    : scopedDates.length > 0
    ? scopedDates
    : [DATE_ALL];

  for (const d of datesToCheckDups) {
    const slice = getSliceIndexForDate(d);
    for (const [container, rows] of slice.byContainer.entries()) {
      if (rows.length > 1) {
        const distinctInspectors = [...new Set(rows.map((r) => r.inspector || '(بدون مفتش)'))];
        excelDateDuplicates.push({
          source: 'excel',
          date: d === DATE_ALL ? '' : d,
          scope: distinctInspectors.length > 1 ? 'cross_inspector' : 'same_inspector',
          container,
          count: rows.length,
          inspectors: distinctInspectors,
          rows,
        });
      }
    }
  }

  // Formatting anomalies & missing cells within audited Excel scope
  const dateFormattingAnomalies = scopedExcelRows.filter((r) => r.hasFormattingAnomaly || !r.isValidISO);
  const dateMissingCellRows = scopedExcelRows.filter((r) => r.missingFields.length > 0);

  // 2. Resolve date & inspector assignment per PDF and run per-PDF reconciliation
  const perPdfResults = [];
  // Track cross-PDF duplicates per (date, container) so same container on different dates isn't a false duplicate
  const pdfContainerPresence = new Map();
  // Union of PDF containers per (effectiveDate || ALL) + inspectorKey
  const pdfContainersByDateInspector = new Map();
  const pdfsByDateInspector = new Map();

  for (const entry of pdfEntries) {
    const pdf = entry.parsed;
    const requestedInspector = entry.selectedInspector || INSPECTOR_AUTO;

    const effectiveDate = isPerPdfDateMode
      ? pdf.detectedDate || DATE_ALL
      : filterBySingleDate
      ? targetDate
      : DATE_ALL;

    const slice = getSliceIndexForDate(effectiveDate);
    const dateByContainer = slice.byContainer;
    const dateRowsByInspector = slice.byInspector;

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

    // Track internal PDF duplicates & cross-PDF presence
    const seenInPdf = new Map();
    for (const rec of pdf.records) {
      if (!seenInPdf.has(rec.container)) seenInPdf.set(rec.container, []);
      seenInPdf.get(rec.container).push(rec);

      const presenceKey = isPerPdfDateMode ? `${effectiveDate}::${rec.container}` : rec.container;
      if (!pdfContainerPresence.has(presenceKey)) {
        pdfContainerPresence.set(presenceKey, {
          container: rec.container,
          date: effectiveDate === DATE_ALL ? '' : effectiveDate,
          occurrences: [],
        });
      }
      pdfContainerPresence.get(presenceKey).occurrences.push({
        pdfId: entry.id,
        fileName: pdf.fileName,
        inspectorName: resolvedInspectorName || pdf.detectedInspector || '—',
        pdfNo: rec.pdfNo,
        page: rec.page,
        time: rec.time,
        date: effectiveDate === DATE_ALL ? '' : effectiveDate,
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
          date: effectiveDate === DATE_ALL ? '' : effectiveDate,
          container,
          count: recs.length,
          records: recs,
        });
      }
    }

    // Track union of PDF containers per (effectiveDate, resolvedInspectorKey)
    if (resolvedInspectorKey !== INSPECTOR_ALL) {
      const diKey = `${effectiveDate}::${resolvedInspectorKey}`;
      if (!pdfContainersByDateInspector.has(diKey)) {
        pdfContainersByDateInspector.set(diKey, {
          effectiveDate,
          inspectorKey: resolvedInspectorKey,
          containerSet: new Set(),
        });
        pdfsByDateInspector.set(diKey, []);
      }
      const cSet = pdfContainersByDateInspector.get(diKey).containerSet;
      for (const rec of pdf.records) cSet.add(rec.container);
      pdfsByDateInspector.get(diKey).push({
        pdfId: entry.id,
        fileName: pdf.fileName,
        totalRecords: pdf.totalRecords,
        uniqueCount: pdf.uniqueCount,
      });
    }

    // Classify every unique container in this PDF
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
        pdfDate: effectiveDate === DATE_ALL ? '' : effectiveDate,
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

      // Not found under target inspector on effectiveDate -> check same date under ANY other inspector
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

      // Not found on effectiveDate -> check ENTIRE Excel sheet (other dates)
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

    const extraInExcel = [];
    if (inspectorGroup) {
      for (const row of inspectorGroup.rows) {
        if (!seenInPdf.has(row.container)) {
          extraInExcel.push({
            pdfId: entry.id,
            fileName: pdf.fileName,
            pdfDate: effectiveDate === DATE_ALL ? '' : effectiveDate,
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
      effectiveDate: effectiveDate === DATE_ALL ? '' : effectiveDate,
      detectedInspector: pdf.detectedInspector,
      isScannedWarning: pdf.isScannedWarning,
      resolvedInspectorName: resolvedInspectorName || '(كل المفتشين)',
      resolvedInspectorKey,
      detectionMethod,
      detectionConfidence,
      overlapCount,
      pdfTotalRecords: pdf.totalRecords,
      pdfUniqueCount: pdf.uniqueCount,
      excelInspectorRows: inspectorGroup ? inspectorGroup.rows.length : slice.rows.length,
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

  // 3. Cross-PDF duplicates
  const crossPdfDuplicates = [];
  for (const entry of pdfContainerPresence.values()) {
    const distinctPdfIds = new Set(entry.occurrences.map((o) => o.pdfId));
    if (distinctPdfIds.size > 1) {
      crossPdfDuplicates.push({
        source: 'cross_pdf',
        container: entry.container,
        date: entry.date,
        count: entry.occurrences.length,
        pdfCount: distinctPdfIds.size,
        occurrences: entry.occurrences,
      });
    }
  }

  // 4. Aggregated Extra in Excel (computed per (effectiveDate, inspectorKey) across ALL linked PDFs)
  const aggregatedExtraInExcel = [];
  for (const [diKey, meta] of pdfContainersByDateInspector.entries()) {
    const slice = getSliceIndexForDate(meta.effectiveDate);
    const grp = slice.byInspector.get(meta.inspectorKey);
    if (!grp) continue;
    const linkedPdfs = pdfsByDateInspector.get(diKey) || [];
    const linkedFileNames =
      linkedPdfs.length <= 2
        ? linkedPdfs.map((p) => p.fileName).join(' + ')
        : `${linkedPdfs[0].fileName} (+${linkedPdfs.length - 1} ملفات)`;
    const linkedPdfIds = linkedPdfs.map((p) => p.pdfId);

    for (const row of grp.rows) {
      if (!meta.containerSet.has(row.container)) {
        aggregatedExtraInExcel.push({
          pdfId: linkedPdfIds[0] || '',
          linkedPdfIds,
          fileName: linkedFileNames,
          pdfDate: meta.effectiveDate === DATE_ALL ? '' : meta.effectiveDate,
          inspectorName: grp.displayName,
          inspectorKey: meta.inspectorKey,
          container: row.container,
          excelRow: row,
        });
      }
    }
  }

  // 5. Inspectors Summary Table (aggregated across scopedExcelRows by inspectorKey)
  const inspectorsSummary = [];
  const handledInspectorKeys = new Set();

  for (const [inspKey, grp] of globalScopeSlice.byInspector.entries()) {
    handledInspectorKeys.add(inspKey);
    const linkedResults = perPdfResults.filter((r) => r.resolvedInspectorKey === inspKey);
    const hasPdf = linkedResults.length > 0;

    const matchedCount = linkedResults.reduce((acc, r) => acc + r.matched.length, 0);
    const missingCount = linkedResults.reduce((acc, r) => acc + r.missingCompletely.length, 0);
    const wrongInspCount = linkedResults.reduce((acc, r) => acc + r.wrongInspector.length, 0);
    const wrongDateCount = linkedResults.reduce((acc, r) => acc + r.wrongDate.length, 0);
    const mismatchCount = linkedResults.reduce((acc, r) => acc + r.fieldMismatches.length, 0);
    const extraCount = aggregatedExtraInExcel.filter((x) => x.inspectorKey === inspKey).length;
    const excelDupCount = excelDateDuplicates.filter((d) =>
      d.rows.some((r) => (r.inspectorKey || '__UNASSIGNED__') === inspKey)
    ).length;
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
      pdfUnique: linkedResults.reduce((acc, r) => acc + r.pdfUniqueCount, 0),
      matchedCount,
      missingCount,
      wrongInspCount,
      wrongDateCount,
      extraCount,
      mismatchCount,
      auditStatus,
    });
  }

  for (const r of perPdfResults) {
    if (r.resolvedInspectorKey !== INSPECTOR_ALL && !handledInspectorKeys.has(r.resolvedInspectorKey)) {
      handledInspectorKeys.add(r.resolvedInspectorKey);
      const linkedResults = perPdfResults.filter((x) => x.resolvedInspectorKey === r.resolvedInspectorKey);
      inspectorsSummary.push({
        inspectorKey: r.resolvedInspectorKey,
        inspectorName: r.resolvedInspectorName,
        rawVariants: [],
        excelRows: 0,
        excelUnique: 0,
        excelDuplicates: 0,
        missingCellRows: 0,
        hasPdf: true,
        pdfFiles: linkedResults.map((x) => ({ pdfId: x.pdfId, fileName: x.fileName })),
        pdfTotal: linkedResults.reduce((s, x) => s + x.pdfTotalRecords, 0),
        pdfUnique: linkedResults.reduce((s, x) => s + x.pdfUniqueCount, 0),
        matchedCount: linkedResults.reduce((s, x) => s + x.matched.length, 0),
        missingCount: linkedResults.reduce((s, x) => s + x.missingCompletely.length, 0),
        wrongInspCount: linkedResults.reduce((s, x) => s + x.wrongInspector.length, 0),
        wrongDateCount: linkedResults.reduce((s, x) => s + x.wrongDate.length, 0),
        extraCount: 0,
        mismatchCount: linkedResults.reduce((s, x) => s + x.fieldMismatches.length, 0),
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
    isPerPdfDateMode,
    scopedDatesCount: scopedDates.length,
    isFilteredByDate: Boolean(filterBySingleDate || isPerPdfDateMode),
    excelTotalRowsAllDates: allRows.length,
    excelRowsOnDate: scopedExcelRows.length,
    excelUniqueOnDate: globalScopeSlice.byContainer.size,
    excelInspectorsCountOnDate: globalScopeSlice.byInspector.size,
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
