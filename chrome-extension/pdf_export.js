(function (global) {
  "use strict";

  const ROLE_FILLS = {
    sample: [230, 244, 241],
    blank: [254, 243, 199],
    control: [219, 234, 254],
    standard: [237, 233, 254],
    empty: [248, 250, 252],
  };

  const ROLE_BORDERS = {
    sample: [13, 148, 136],
    blank: [217, 119, 6],
    control: [37, 99, 235],
    standard: [124, 58, 237],
    empty: [203, 213, 225],
  };

  function indexToAlpha(idx) {
    let n = idx;
    let out = "";
    while (true) {
      const rem = n % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor(n / 26);
      if (n === 0) break;
      n -= 1;
    }
    return out;
  }

  function safePdfText(text) {
    return String(text ?? "")
      .replace(/\u03bc/g, "\u00b5") // Greek mu -> Latin-1 micro sign
      .replace(/\u2026/g, "...")
      .replace(/\u2212/g, "-")
      .replace(/[^\x20-\xFF]/g, "?");
  }

  function truncate(text, maxChars) {
    const s = safePdfText(text);
    if (s.length <= maxChars) return s;
    if (maxChars <= 3) return s.slice(0, maxChars);
    return s.slice(0, maxChars - 3) + "...";
  }

  function fmtNum(val, decimals = 4) {
    if (val === null || val === undefined || !Number.isFinite(val)) return "-";
    let s = val.toFixed(decimals);
    if (s.includes(".")) s = s.replace(/\.?0+$/, "");
    return s === "-0" ? "0" : s;
  }

  function exportPlatePdf(state, analysis) {
    if (!global.jspdf || !global.jspdf.jsPDF) {
      throw new Error("jsPDF library is not loaded.");
    }
    const { jsPDF } = global.jspdf;
    const doc = new jsPDF({
      orientation: "landscape",
      unit: "pt",
      format: "a4",
      compress: true,
    });

    const pageW = doc.internal.pageSize.getWidth();
    const pageH = doc.internal.pageSize.getHeight();
    const marginX = 36;
    const marginY = 34;

    const title = safePdfText((state.title || "Well Plate Assay Report").trim());
    const plateLabel = safePdfText((state.plateLabel || `${state.rows * state.cols}-Well`).trim());
    const notes = safePdfText((state.notes || "").trim());
    const now = new Date();
    const timestamp = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(
      now.getDate()
    ).padStart(2, "0")} ${String(now.getHours()).padStart(2, "0")}:${String(
      now.getMinutes()
    ).padStart(2, "0")}`;

    // ---------- Page 1: Visual Plate Map ----------
    let cursorY = marginY + 4;
    doc.setFont("helvetica", "bold");
    doc.setFontSize(15);
    doc.setTextColor(15, 23, 42);
    doc.text(title, marginX, cursorY);

    cursorY += 15;
    doc.setFont("helvetica", "normal");
    doc.setFontSize(9);
    doc.setTextColor(71, 85, 105);
    doc.text(
      `Layout: ${plateLabel} (${state.rows} rows x ${state.cols} cols = ${state.rows * state.cols} wells)   |   Generated: ${timestamp}`,
      marginX,
      cursorY
    );

    if (notes) {
      cursorY += 13;
      doc.setFont("helvetica", "italic");
      doc.setFontSize(8.5);
      doc.text(truncate(`Notes: ${notes}`, 140), marginX, cursorY);
    }

    cursorY += 10;
    // Blank Summary Banner
    const boxH = 21;
    doc.setFillColor(255, 251, 235);
    doc.setDrawColor(245, 158, 11);
    doc.setLineWidth(0.8);
    doc.roundedRect(marginX, cursorY, pageW - 2 * marginX, boxH, 3, 3, "FD");

    doc.setFont("helvetica", "bold");
    doc.setFontSize(8.5);
    doc.setTextColor(146, 64, 14);
    let blankSummaryLine = "Blank Wells: None marked";
    if (analysis.blankIds.length > 0) {
      const listStr =
        analysis.blankIds.length <= 16
          ? analysis.blankIds.join(", ")
          : `${analysis.blankIds.slice(0, 16).join(", ")}...`;
      const meanStr =
        analysis.blankMean !== null ? fmtNum(analysis.blankMean) : "No numeric values";
      const sdStr = analysis.blankSd !== null ? fmtNum(analysis.blankSd) : "-";
      blankSummaryLine = `Blank Wells (${analysis.blankIds.length}): ${listStr}   |   Mean Blank: ${meanStr}   |   SD: ${sdStr}`;
    }
    doc.text(truncate(blankSummaryLine, 145), marginX + 8, cursorY + 13.5);
    cursorY += boxH + 10;

    // Plate Grid Geometry
    const rows = state.rows;
    const cols = state.cols;
    const legendY = pageH - 28;
    const availW = pageW - 2 * marginX;
    const availH = legendY - 12 - cursorY;

    const rowHdrW = 18;
    const colHdrH = 14;
    const gap = rows <= 10 && cols <= 14 ? 2.5 : 1.2;

    const cellW = (availW - rowHdrW - (cols - 1) * gap) / Math.max(cols, 1);
    const cellH = (availH - colHdrH - (rows - 1) * gap) / Math.max(rows, 1);
    const gridX = marginX + rowHdrW;
    const gridY = cursorY + colHdrH;

    const hdrFont = cols <= 14 ? 8.5 : 6.5;
    doc.setFont("helvetica", "bold");
    doc.setFontSize(hdrFont);
    doc.setTextColor(51, 65, 85);

    for (let c = 0; c < cols; c++) {
      const cx = gridX + c * (cellW + gap) + cellW / 2;
      doc.text(String(c + 1), cx, cursorY + 9, { align: "center" });
    }

    for (let r = 0; r < rows; r++) {
      const cy = gridY + r * (cellH + gap);
      doc.setFont("helvetica", "bold");
      doc.setFontSize(hdrFont);
      doc.setTextColor(51, 65, 85);
      doc.text(indexToAlpha(r), marginX + rowHdrW / 2, cy + cellH / 2 + 3, { align: "center" });

      for (let c = 0; c < cols; c++) {
        const cx = gridX + c * (cellW + gap);
        const wid = `${indexToAlpha(r)}${c + 1}`;
        const w = analysis.wells[wid];
        const role = w.role || "empty";
        const fill = ROLE_FILLS[role] || ROLE_FILLS.empty;
        const border = ROLE_BORDERS[role] || ROLE_BORDERS.empty;

        doc.setFillColor(fill[0], fill[1], fill[2]);
        doc.setDrawColor(border[0], border[1], border[2]);
        doc.setLineWidth(role === "blank" ? 1.1 : 0.7);
        doc.roundedRect(cx, cy, cellW, cellH, 2.5, 2.5, "FD");

        const smallCell = cellW < 46 || cellH < 34;
        const idFont = smallCell ? 5.5 : 6.5;
        const txtFont = smallCell ? 5.6 : 6.8;
        const valFont = smallCell ? 6.0 : 7.4;
        const maxChars = Math.max(5, Math.floor(cellW / (txtFont * 0.56)));

        // Well ID top-left
        doc.setFont("helvetica", "bold");
        doc.setFontSize(idFont);
        doc.setTextColor(100, 116, 139);
        doc.text(wid, cx + 2.5, cy + idFont + 1.5);

        // Badge top-right
        if (role === "blank") {
          doc.setFontSize(idFont - 0.5);
          doc.setTextColor(180, 83, 9);
          doc.text("BLK", cx + cellW - 2.5, cy + idFont + 1.5, { align: "right" });
        } else if (w.subtractBlank) {
          doc.setFontSize(idFont - 0.5);
          doc.setTextColor(15, 118, 110);
          doc.text("-BLK", cx + cellW - 2.5, cy + idFont + 1.5, { align: "right" });
        }

        // Centered Label / Conc / Value
        let lineY = cy + idFont + (smallCell ? 8.5 : 10.5);
        const step = smallCell ? 7.2 : 9.0;
        const bottomLimit = cy + cellH - 2.5;

        if (w.label && lineY <= bottomLimit) {
          doc.setFont("helvetica", "bold");
          doc.setFontSize(txtFont);
          doc.setTextColor(15, 23, 42);
          doc.text(truncate(w.label, maxChars), cx + cellW / 2, lineY, { align: "center" });
          lineY += step;
        }

        if (w.concentration && lineY <= bottomLimit) {
          const concTxt = w.unit ? `${w.concentration} ${w.unit}` : w.concentration;
          doc.setFont("helvetica", "normal");
          doc.setFontSize(txtFont - 0.4);
          doc.setTextColor(71, 85, 105);
          doc.text(truncate(concTxt, maxChars + 2), cx + cellW / 2, lineY, { align: "center" });
          lineY += step;
        }

        if (w.correctedNum !== null && lineY <= bottomLimit) {
          doc.setFont("helvetica", "bold");
          doc.setFontSize(valFont);
          doc.setTextColor(15, 118, 110);
          doc.text(truncate(fmtNum(w.correctedNum), maxChars + 2), cx + cellW / 2, lineY, {
            align: "center",
          });
          lineY += step - 1;
          if (w.rawNum !== null && lineY <= bottomLimit && !smallCell) {
            doc.setFont("helvetica", "normal");
            doc.setFontSize(txtFont - 0.9);
            doc.setTextColor(100, 116, 139);
            doc.text(`raw ${fmtNum(w.rawNum)}`, cx + cellW / 2, lineY, { align: "center" });
          }
        } else if (w.rawNum !== null && lineY <= bottomLimit) {
          doc.setFont("helvetica", "bold");
          doc.setFontSize(valFont);
          doc.setTextColor(30, 41, 59);
          doc.text(truncate(fmtNum(w.rawNum), maxChars + 2), cx + cellW / 2, lineY, {
            align: "center",
          });
        }
      }
    }

    // Legend Strip at Bottom of Page 1
    const legendItems = [
      ["Sample", "sample"],
      ["Blank (BLK)", "blank"],
      ["Control", "control"],
      ["Standard", "standard"],
      ["Empty", "empty"],
    ];
    let lx = marginX;
    doc.setFont("helvetica", "normal");
    doc.setFontSize(8);
    for (const [lbl, rkey] of legendItems) {
      const fill = ROLE_FILLS[rkey];
      const border = ROLE_BORDERS[rkey];
      doc.setFillColor(fill[0], fill[1], fill[2]);
      doc.setDrawColor(border[0], border[1], border[2]);
      doc.setLineWidth(0.8);
      doc.roundedRect(lx, legendY - 8, 10, 10, 2, 2, "FD");
      doc.setTextColor(51, 65, 85);
      doc.text(lbl, lx + 14, legendY);
      lx += 78;
    }
    doc.setFont("helvetica", "bold");
    doc.setTextColor(15, 118, 110);
    doc.text("-BLK = Blank-subtracted value shown (Raw - Mean Blank)", lx + 8, legendY);

    // ---------- Page 2+: Data Tables ----------
    let currentPage = 1;
    let tableY = marginY;

    function startNewPage() {
      doc.addPage();
      currentPage += 1;
      tableY = marginY + 4;
      doc.setFont("helvetica", "normal");
      doc.setFontSize(8);
      doc.setTextColor(100, 116, 139);
      doc.text(title, marginX, pageH - 18);
      doc.text(`Page ${currentPage}`, pageW - marginX, pageH - 18, { align: "right" });
    }

    function drawTableSection(heading, subNote, headers, colWidths, rowsData, alignments) {
      const rowH = 17;
      const hdrH = 19;
      if (currentPage === 1) {
        startNewPage();
      } else if (tableY + 60 > pageH - 36) {
        startNewPage();
      }

      doc.setFont("helvetica", "bold");
      doc.setFontSize(12);
      doc.setTextColor(15, 23, 42);
      doc.text(heading, marginX, tableY);
      tableY += 14;

      if (subNote) {
        doc.setFont("helvetica", "normal");
        doc.setFontSize(8.5);
        doc.setTextColor(71, 85, 105);
        doc.text(safePdfText(subNote), marginX, tableY);
        tableY += 12;
      }

      function drawHeaderRow() {
        let x = marginX;
        const totalW = colWidths.reduce((a, b) => a + b, 0);
        doc.setFillColor(15, 23, 42);
        doc.rect(marginX, tableY, totalW, hdrH, "F");
        doc.setFont("helvetica", "bold");
        doc.setFontSize(8);
        doc.setTextColor(255, 255, 255);
        for (let i = 0; i < headers.length; i++) {
          const w = colWidths[i];
          const align = alignments[i] || "left";
          const tx = align === "right" ? x + w - 5 : align === "center" ? x + w / 2 : x + 5;
          doc.text(headers[i], tx, tableY + 12.5, { align });
          x += w;
        }
        tableY += hdrH;
      }

      drawHeaderRow();

      for (let rIdx = 0; rIdx < rowsData.length; rIdx++) {
        if (tableY + rowH > pageH - 36) {
          startNewPage();
          drawHeaderRow();
        }
        const row = rowsData[rIdx];
        const totalW = colWidths.reduce((a, b) => a + b, 0);
        if (rIdx % 2 === 1) {
          doc.setFillColor(248, 250, 252);
          doc.rect(marginX, tableY, totalW, rowH, "F");
        }
        doc.setDrawColor(203, 213, 225);
        doc.setLineWidth(0.4);
        doc.rect(marginX, tableY, totalW, rowH, "S");

        let x = marginX;
        doc.setFont("helvetica", "normal");
        doc.setFontSize(8);
        doc.setTextColor(15, 23, 42);
        for (let i = 0; i < row.length; i++) {
          const w = colWidths[i];
          const align = alignments[i] || "left";
          const tx = align === "right" ? x + w - 5 : align === "center" ? x + w / 2 : x + 5;
          const approxChars = Math.max(4, Math.floor((w - 8) / 4.4));
          doc.text(truncate(row[i], approxChars), tx, tableY + 11.5, { align });
          x += w;
        }
        tableY += rowH;
      }

      tableY += 18;
    }

    // Replicate Summary Table
    if (analysis.replicates.length > 0) {
      const repRows = analysis.replicates.map((g) => {
        const conc = g.concentration
          ? `${g.concentration}${g.unit ? " " + g.unit : ""}`
          : "-";
        return [
          g.role.charAt(0).toUpperCase() + g.role.slice(1),
          g.label,
          conc,
          g.wells.join(", "),
          String(g.n),
          fmtNum(g.meanRaw),
          fmtNum(g.sdRaw),
          fmtNum(g.meanCorrected),
          fmtNum(g.sdCorrected),
        ];
      });
      drawTableSection(
        "Replicate Summary (Grouped by Label & Concentration)",
        `Mean Blank subtracted: ${fmtNum(analysis.blankMean)} (from ${analysis.blankNumericCount} blank well(s))`,
        ["Role", "Label", "Concentration", "Wells", "N", "Mean Raw", "SD Raw", "Mean Corrected", "SD Corr."],
        [62, 130, 90, 146, 32, 72, 64, 96, 76],
        repRows,
        ["left", "left", "left", "left", "right", "right", "right", "right", "right"]
      );
    }

    // Well-by-Well Data Table
    const allWells = [];
    for (let r = 0; r < state.rows; r++) {
      for (let c = 0; c < state.cols; c++) {
        const wid = `${indexToAlpha(r)}${c + 1}`;
        allWells.push(analysis.wells[wid]);
      }
    }
    const populated = allWells.filter(
      (w) =>
        w.role !== "empty" ||
        w.label ||
        w.concentration ||
        w.rawNum !== null ||
        w.subtractBlank
    );
    const targetWells = populated.length > 0 ? populated : allWells;
    const wellRows = targetWells.map((w) => {
      const conc = w.concentration ? `${w.concentration}${w.unit ? " " + w.unit : ""}` : "-";
      return [
        w.id,
        w.role.charAt(0).toUpperCase() + w.role.slice(1),
        w.label || "-",
        conc,
        fmtNum(w.rawNum),
        w.subtractBlank ? "Yes" : "No",
        fmtNum(w.correctedNum),
      ];
    });

    drawTableSection(
      `Well-by-Well Data (${targetWells.length} wells)`,
      null,
      ["Well", "Role", "Label", "Concentration", "Raw Value", "Subtract Blank", "Blank-Subtracted"],
      [56, 72, 224, 114, 98, 92, 112],
      wellRows,
      ["left", "left", "left", "left", "right", "center", "right"]
    );

    const safeFileName = (state.title || "well-plate-report")
      .trim()
      .replace(/[^A-Za-z0-9._-]+/g, "_")
      .replace(/^_+|_+$/g, "") || "well-plate-report";
    doc.save(`${safeFileName}.pdf`);
  }

  global.WellPlatePdf = { exportPlatePdf };
})(window);
