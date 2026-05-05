import { useState, useEffect } from "react";
import * as XLSX from "xlsx";

let _id = 1;
const mkInv = () => ({ id: _id++, name: "", commitment: "" });

const fl = Math.floor;
const ceilP = (v) => Math.ceil(v * 100) / 100;
const parseNum = (s) => parseFloat(String(s).replace(/,/g, "")) || 0;
const fmtInt = (n) => Math.round(n).toLocaleString("en-GB");
const fmtGBP = (n, d = 2) =>
  "£" + n.toLocaleString("en-GB", { minimumFractionDigits: d, maximumFractionDigits: d });

const COL = {
  bg: "#06080e",
  card: "#0b0e18",
  cardBorder: "#161b2e",
  gold: "#c9a050",
  goldDim: "rgba(201,160,80,0.18)",
  goldFaint: "rgba(201,160,80,0.07)",
  text: "#e8e2d5",
  muted: "#5a5748",
  dim: "#9a9080",
  red: "#c0392b",
  redFaint: "rgba(192,57,43,0.06)",
  redDim: "rgba(192,57,43,0.28)",
  green: "#27ae60",
};

export default function App() {
  const [roundTarget, setRoundTarget] = useState("");
  const [pricePerShare, setPricePerShare] = useState("");
  const [investors, setInvestors] = useState([mkInv()]);

  useEffect(() => {
    const el = document.createElement("style");
    el.textContent = `
      @import url('https://fonts.googleapis.com/css2?family=Cormorant+Garamond:ital,wght@0,300;0,400;0,600;1,300&family=DM+Mono:wght@300;400;500&family=DM+Sans:wght@300;400;500;600&display=swap');
      *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
      body { background: ${COL.bg}; font-family: 'DM Sans', sans-serif; }
      ::-webkit-scrollbar { width: 6px; }
      ::-webkit-scrollbar-track { background: ${COL.bg}; }
      ::-webkit-scrollbar-thumb { background: #1e2435; border-radius: 3px; }
      input[type=number]::-webkit-inner-spin-button { -webkit-appearance: none; }
    `;
    document.head.appendChild(el);
    return () => document.head.removeChild(el);
  }, []);

  const rt = parseNum(roundTarget);
  const pps = parseNum(pricePerShare);
  const sharesAllotted = rt > 0 && pps > 0 ? fl(rt / pps) : 0;
  const hasRoundData = rt > 0 && pps > 0;

  const invCalc = investors.map((inv) => {
    const c = parseNum(inv.commitment);
    const shares = pps > 0 && c > 0 ? fl(c / pps) : 0;
    const sub = shares > 0 ? ceilP(shares * pps) : 0;
    return { ...inv, commitmentNum: c, shares, sub };
  });

  const totalInvShares = invCalc.reduce((s, i) => s + i.shares, 0);
  const totalInvSub = invCalc.reduce((s, i) => s + i.sub, 0);
  const headroomShares = sharesAllotted - totalInvShares;
  const headroomGBP = headroomShares * pps;
  const over = headroomShares < 0;
  const pctFilled = sharesAllotted > 0 ? Math.min(100, (totalInvShares / sharesAllotted) * 100) : 0;

  const addInvestor = () => setInvestors((p) => [...p, mkInv()]);
  const removeInvestor = (id) =>
    setInvestors((p) => (p.length > 1 ? p.filter((i) => i.id !== id) : p));
  const updateInvestor = (id, field, val) =>
    setInvestors((p) => p.map((i) => (i.id === id ? { ...i, [field]: val } : i)));

  const downloadExcel = () => {
    const wb = XLSX.utils.book_new();
    const n = invCalc.length;

    // Row layout (1-indexed Excel rows):
    // 1: Title
    // 2: empty
    // 3: ROUND PARAMETERS header
    // 4: Round Target        → B4
    // 5: Price Per Share     → B5
    // 6: Shares to be Allotted → B6 (formula)
    // 7: empty
    // 8: INVESTOR SCHEDULE header
    // 9: Column headers
    // 10...(9+n): investor rows
    // 10+n: Totals
    // 11+n: Headroom (Shares)
    // 12+n: Headroom (£)

    const firstInvRow = 10;
    const lastInvRow = 9 + n;
    const totalRow = 10 + n;
    const hrSharesRow = 11 + n;
    const hrGBPRow = 12 + n;

    const aoa = [
      ["FUNDING ROUND CALCULATOR — SHARE ALLOTMENT SCHEDULE", "", "", ""],
      [],
      ["ROUND PARAMETERS", "", "", ""],
      ["Round Target (£)", rt, "", ""],
      ["Price Per Share (£)", pps, "", ""],
      ["Shares to be Allotted", sharesAllotted, "", ""],
      [],
      ["INVESTOR SCHEDULE", "", "", ""],
      ["Investor", "Commitment (£)", "No. of Shares", "Subscription Amount (£)"],
      ...invCalc.map((inv) => [inv.name || "(Unnamed)", inv.commitmentNum, inv.shares, inv.sub]),
      ["TOTAL", "", totalInvShares, totalInvSub],
      ["Headroom (Shares)", "", headroomShares, ""],
      ["Headroom (£)", "", headroomGBP, ""],
    ];

    const ws = XLSX.utils.aoa_to_sheet(aoa);

    // Overwrite with formulas
    ws["B6"] = { t: "n", f: "FLOOR(B4/B5,1)", v: sharesAllotted };

    invCalc.forEach((inv, i) => {
      const row = firstInvRow + i;
      ws[`C${row}`] = { t: "n", f: `FLOOR(B${row}/$B$5,1)`, v: inv.shares };
      ws[`D${row}`] = { t: "n", f: `CEILING(C${row}*$B$5,0.01)`, v: inv.sub };
    });

    if (n > 0) {
      ws[`C${totalRow}`] = { t: "n", f: `SUM(C${firstInvRow}:C${lastInvRow})`, v: totalInvShares };
      ws[`D${totalRow}`] = { t: "n", f: `SUM(D${firstInvRow}:D${lastInvRow})`, v: totalInvSub };
    }

    ws[`C${hrSharesRow}`] = { t: "n", f: `B6-C${totalRow}`, v: headroomShares };
    ws[`C${hrGBPRow}`] = { t: "n", f: `C${hrSharesRow}*$B$5`, v: headroomGBP };

    // Number formats
    const gbpFmt = '£#,##0.00';
    const shareFmt = '#,##0';
    ["B4"].forEach((c) => { if (ws[c]) ws[c].z = gbpFmt; });
    ["B5"].forEach((c) => { if (ws[c]) ws[c].z = '£#,##0.0000'; });
    ["B6"].forEach((c) => { if (ws[c]) ws[c].z = shareFmt; });
    invCalc.forEach((_, i) => {
      const row = firstInvRow + i;
      if (ws[`B${row}`]) ws[`B${row}`].z = gbpFmt;
      if (ws[`C${row}`]) ws[`C${row}`].z = shareFmt;
      if (ws[`D${row}`]) ws[`D${row}`].z = gbpFmt;
    });
    if (ws[`C${totalRow}`]) ws[`C${totalRow}`].z = shareFmt;
    if (ws[`D${totalRow}`]) ws[`D${totalRow}`].z = gbpFmt;
    if (ws[`C${hrSharesRow}`]) ws[`C${hrSharesRow}`].z = shareFmt;
    if (ws[`C${hrGBPRow}`]) ws[`C${hrGBPRow}`].z = gbpFmt;

    ws["!cols"] = [{ wch: 34 }, { wch: 22 }, { wch: 22 }, { wch: 26 }];
    ws["!ref"] = `A1:D${hrGBPRow}`;

    XLSX.utils.book_append_sheet(wb, ws, "Funding Round");

    const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const blob = new Blob([out], { type: "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "funding_round_calculator.xlsx";
    a.click();
    URL.revokeObjectURL(url);
  };

  // ─── styles ──────────────────────────────────────────────────────────────

  const S = {
    wrap: {
      minHeight: "100vh",
      background: COL.bg,
      color: COL.text,
      padding: "40px 20px 80px",
    },
    inner: { maxWidth: 880, margin: "0 auto" },
    header: {
      textAlign: "center",
      marginBottom: 48,
      paddingBottom: 32,
      borderBottom: `1px solid ${COL.cardBorder}`,
    },
    eyebrow: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 10,
      letterSpacing: "0.35em",
      color: COL.gold,
      textTransform: "uppercase",
      marginBottom: 12,
    },
    title: {
      fontFamily: "'Cormorant Garamond', serif",
      fontSize: "clamp(28px,5vw,48px)",
      fontWeight: 300,
      color: "#f0ead5",
      letterSpacing: "-0.01em",
      lineHeight: 1.1,
    },
    subtitle: { fontSize: 13, color: COL.muted, marginTop: 8, fontWeight: 300 },

    card: {
      background: COL.card,
      border: `1px solid ${COL.cardBorder}`,
      borderRadius: 3,
      padding: "28px 30px",
      marginBottom: 20,
    },
    cardTitle: {
      fontFamily: "'Cormorant Garamond', serif",
      fontSize: 18,
      fontWeight: 400,
      color: COL.gold,
      letterSpacing: "0.06em",
      marginBottom: 22,
      display: "flex",
      alignItems: "center",
      gap: 14,
    },
    cardTitleLine: { flex: 1, height: 1, background: "rgba(201,160,80,0.15)" },

    row2: { display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 20 },
    field: {},
    label: {
      display: "block",
      fontFamily: "'DM Mono', monospace",
      fontSize: 9,
      letterSpacing: "0.22em",
      color: COL.muted,
      textTransform: "uppercase",
      marginBottom: 8,
    },
    inputWrap: {
      display: "flex",
      alignItems: "center",
      background: "#050710",
      border: `1px solid ${COL.cardBorder}`,
      borderRadius: 2,
      padding: "0 14px",
      transition: "border-color 0.2s",
    },
    prefix: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 14,
      color: COL.gold,
      marginRight: 8,
      userSelect: "none",
    },
    input: {
      flex: 1,
      background: "transparent",
      border: "none",
      outline: "none",
      color: COL.text,
      fontFamily: "'DM Mono', monospace",
      fontSize: 15,
      padding: "13px 0",
    },

    resultBox: {
      background: COL.goldFaint,
      border: `1px solid rgba(201,160,80,0.22)`,
      borderRadius: 2,
      padding: "18px 22px",
      display: "flex",
      justifyContent: "space-between",
      alignItems: "center",
    },
    resultLabel: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 9,
      letterSpacing: "0.22em",
      textTransform: "uppercase",
      color: COL.dim,
    },
    resultVal: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 24,
      color: COL.gold,
      fontWeight: 500,
    },

    // Investor table
    tableWrap: { overflowX: "auto", marginBottom: 16 },
    table: { width: "100%", borderCollapse: "collapse" },
    th: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 9,
      letterSpacing: "0.2em",
      textTransform: "uppercase",
      color: COL.muted,
      textAlign: "left",
      padding: "0 10px 12px",
      borderBottom: `1px solid ${COL.cardBorder}`,
      whiteSpace: "nowrap",
    },
    td: {
      padding: "8px 10px",
      borderBottom: `1px solid rgba(22,27,46,0.6)`,
      verticalAlign: "middle",
    },
    tInput: {
      width: "100%",
      background: "#050710",
      border: `1px solid ${COL.cardBorder}`,
      borderRadius: 2,
      color: COL.text,
      fontFamily: "'DM Sans', sans-serif",
      fontSize: 14,
      padding: "8px 10px",
      outline: "none",
    },
    tInputMono: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 13,
    },
    calcCell: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 13,
      color: COL.dim,
      textAlign: "right",
      whiteSpace: "nowrap",
    },
    calcCellBright: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 13,
      color: COL.text,
      textAlign: "right",
      whiteSpace: "nowrap",
    },
    btnRemove: {
      background: "none",
      border: `1px solid ${COL.cardBorder}`,
      color: COL.muted,
      cursor: "pointer",
      width: 28,
      height: 28,
      borderRadius: 2,
      fontSize: 14,
      display: "flex",
      alignItems: "center",
      justifyContent: "center",
      transition: "all 0.2s",
      margin: "0 auto",
    },
    btnAdd: {
      background: "none",
      border: `1px solid rgba(201,160,80,0.3)`,
      color: COL.gold,
      cursor: "pointer",
      padding: "9px 18px",
      borderRadius: 2,
      fontFamily: "'DM Mono', monospace",
      fontSize: 10,
      letterSpacing: "0.15em",
      textTransform: "uppercase",
      transition: "all 0.2s",
    },

    // Summary
    summGrid: { display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 },
    summItem: {
      background: "#050710",
      border: `1px solid ${COL.cardBorder}`,
      borderRadius: 2,
      padding: "20px 22px",
    },
    summItemGold: {
      background: COL.goldFaint,
      border: `1px solid rgba(201,160,80,0.2)`,
      borderRadius: 2,
      padding: "20px 22px",
    },
    summItemRed: {
      background: COL.redFaint,
      border: `1px solid ${COL.redDim}`,
      borderRadius: 2,
      padding: "20px 22px",
    },
    summLabel: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 9,
      letterSpacing: "0.2em",
      textTransform: "uppercase",
      color: COL.muted,
      marginBottom: 8,
    },
    summVal: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 22,
      color: COL.text,
      fontWeight: 400,
    },
    summValGold: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 22,
      color: COL.gold,
    },
    summValRed: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 22,
      color: COL.red,
    },
    summSub: { fontSize: 11, color: COL.muted, marginTop: 4 },

    progressBar: {
      height: 3,
      background: COL.cardBorder,
      borderRadius: 2,
      marginTop: 24,
      overflow: "hidden",
    },
    progressFill: {
      height: "100%",
      width: pctFilled + "%",
      background: over
        ? COL.red
        : pctFilled >= 90
        ? COL.green
        : COL.gold,
      borderRadius: 2,
      transition: "width 0.4s ease",
    },
    progressLabel: {
      display: "flex",
      justifyContent: "space-between",
      marginTop: 6,
      fontFamily: "'DM Mono', monospace",
      fontSize: 10,
      color: COL.muted,
    },

    btnDownload: {
      display: "flex",
      alignItems: "center",
      justifyContent: "center",
      gap: 10,
      background: COL.goldDim,
      border: `1px solid rgba(201,160,80,0.4)`,
      color: COL.gold,
      cursor: "pointer",
      padding: "15px 28px",
      borderRadius: 2,
      fontFamily: "'DM Mono', monospace",
      fontSize: 10,
      letterSpacing: "0.2em",
      textTransform: "uppercase",
      transition: "all 0.2s",
      width: "100%",
      marginTop: 20,
    },

    totalRow: {
      background: "rgba(201,160,80,0.04)",
      borderTop: `1px solid rgba(201,160,80,0.2)`,
    },
    totalLabel: {
      fontFamily: "'DM Mono', monospace",
      fontSize: 9,
      letterSpacing: "0.2em",
      textTransform: "uppercase",
      color: COL.dim,
      padding: "10px 10px",
    },
  };

  const placeholder = (field) =>
    field === "name" ? "Investor name" : "0.00";

  return (
    <div style={S.wrap}>
      <div style={S.inner}>
        {/* ── Header ── */}
        <header style={S.header}>
          <div style={S.eyebrow}>Equity Financing Tool</div>
          <h1 style={S.title}>Funding Round Calculator</h1>
          <p style={S.subtitle}>Share allotment · Subscription amounts · Headroom analysis</p>
        </header>

        {/* ── Round Parameters ── */}
        <section style={S.card}>
          <div style={S.cardTitle}>
            Round Parameters
            <div style={S.cardTitleLine} />
          </div>

          <div style={S.row2}>
            <div style={S.field}>
              <label style={S.label}>Round Target</label>
              <div style={S.inputWrap}>
                <span style={S.prefix}>£</span>
                <input
                  style={S.input}
                  type="number"
                  placeholder="e.g. 4600000"
                  value={roundTarget}
                  onChange={(e) => setRoundTarget(e.target.value)}
                />
              </div>
            </div>

            <div style={S.field}>
              <label style={S.label}>Price Per Share</label>
              <div style={S.inputWrap}>
                <span style={S.prefix}>£</span>
                <input
                  style={S.input}
                  type="number"
                  placeholder="e.g. 0.9676"
                  value={pricePerShare}
                  onChange={(e) => setPricePerShare(e.target.value)}
                />
              </div>
            </div>
          </div>

          <div style={S.resultBox}>
            <div>
              <div style={S.resultLabel}>Shares to be Allotted</div>
              <div style={{ ...S.resultVal, marginTop: 4 }}>
                {hasRoundData ? fmtInt(sharesAllotted) : "—"}
              </div>
            </div>
            {hasRoundData && (
              <div style={{ textAlign: "right" }}>
                <div style={S.resultLabel}>Formula</div>
                <div
                  style={{
                    fontFamily: "'DM Mono', monospace",
                    fontSize: 11,
                    color: "rgba(201,160,80,0.5)",
                    marginTop: 4,
                  }}
                >
                  FLOOR( £{fmtInt(rt)} ÷ £{pps} )
                </div>
              </div>
            )}
          </div>
        </section>

        {/* ── Investor Schedule ── */}
        <section style={S.card}>
          <div style={S.cardTitle}>
            Investor Schedule
            <div style={S.cardTitleLine} />
          </div>

          <div style={S.tableWrap}>
            <table style={S.table}>
              <thead>
                <tr>
                  <th style={{ ...S.th, width: "28%" }}>Investor</th>
                  <th style={{ ...S.th, width: "20%" }}>Commitment (£)</th>
                  <th style={{ ...S.th, width: "22%", textAlign: "right" }}>
                    No. of Shares
                  </th>
                  <th style={{ ...S.th, width: "24%", textAlign: "right" }}>
                    Subscription Amount
                  </th>
                  <th style={{ ...S.th, width: "6%", textAlign: "center" }}>
                    ×
                  </th>
                </tr>
              </thead>
              <tbody>
                {invCalc.map((inv) => (
                  <tr key={inv.id}>
                    <td style={S.td}>
                      <input
                        style={S.tInput}
                        placeholder="Investor name"
                        value={inv.name}
                        onChange={(e) =>
                          updateInvestor(inv.id, "name", e.target.value)
                        }
                      />
                    </td>
                    <td style={S.td}>
                      <input
                        style={{ ...S.tInput, ...S.tInputMono }}
                        type="number"
                        placeholder="0.00"
                        value={inv.commitment}
                        onChange={(e) =>
                          updateInvestor(inv.id, "commitment", e.target.value)
                        }
                      />
                    </td>
                    <td style={S.td}>
                      <div style={hasRoundData && inv.shares ? S.calcCellBright : S.calcCell}>
                        {hasRoundData && inv.commitmentNum > 0
                          ? fmtInt(inv.shares)
                          : "—"}
                      </div>
                    </td>
                    <td style={S.td}>
                      <div style={hasRoundData && inv.sub ? S.calcCellBright : S.calcCell}>
                        {hasRoundData && inv.sub > 0
                          ? fmtGBP(inv.sub)
                          : "—"}
                      </div>
                    </td>
                    <td style={S.td}>
                      <button
                        style={S.btnRemove}
                        onClick={() => removeInvestor(inv.id)}
                        title="Remove investor"
                      >
                        ×
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
              {invCalc.some((i) => i.shares > 0) && (
                <tfoot>
                  <tr style={S.totalRow}>
                    <td colSpan={2} style={S.totalLabel}>
                      Total
                    </td>
                    <td style={{ ...S.td, ...S.calcCellBright, fontWeight: 500 }}>
                      {fmtInt(totalInvShares)}
                    </td>
                    <td style={{ ...S.td, ...S.calcCellBright, fontWeight: 500 }}>
                      {fmtGBP(totalInvSub)}
                    </td>
                    <td style={S.td} />
                  </tr>
                </tfoot>
              )}
            </table>
          </div>

          <button style={S.btnAdd} onClick={addInvestor}>
            + Add Investor
          </button>
        </section>

        {/* ── Summary / Headroom ── */}
        <section style={S.card}>
          <div style={S.cardTitle}>
            Headroom Analysis
            <div style={S.cardTitleLine} />
          </div>

          <div style={S.summGrid}>
            <div style={S.summItem}>
              <div style={S.summLabel}>Total Shares Allotted</div>
              <div style={S.summValGold}>
                {hasRoundData ? fmtInt(sharesAllotted) : "—"}
              </div>
              {hasRoundData && (
                <div style={S.summSub}>at {fmtGBP(pps, 4)} per share</div>
              )}
            </div>

            <div style={S.summItem}>
              <div style={S.summLabel}>Total Shares Subscribed</div>
              <div style={S.summVal}>{fmtInt(totalInvShares)}</div>
              <div style={S.summSub}>{fmtGBP(totalInvSub)} committed</div>
            </div>

            <div style={over ? S.summItemRed : S.summItemGold}>
              <div style={S.summLabel}>Headroom (Shares)</div>
              <div style={over ? S.summValRed : S.summValGold}>
                {hasRoundData
                  ? (over ? "" : "") + fmtInt(headroomShares)
                  : "—"}
              </div>
              {over && (
                <div style={{ ...S.summSub, color: COL.red }}>
                  Oversubscribed
                </div>
              )}
            </div>

            <div style={over ? S.summItemRed : S.summItemGold}>
              <div style={S.summLabel}>Headroom (£)</div>
              <div style={over ? S.summValRed : S.summValGold}>
                {hasRoundData ? fmtGBP(headroomGBP) : "—"}
              </div>
              {hasRoundData && !over && (
                <div style={S.summSub}>
                  = {fmtInt(headroomShares)} shares × {fmtGBP(pps, 4)}
                </div>
              )}
            </div>
          </div>

          {/* Progress bar */}
          {hasRoundData && (
            <>
              <div style={S.progressBar}>
                <div style={S.progressFill} />
              </div>
              <div style={S.progressLabel}>
                <span>
                  {pctFilled.toFixed(1)}% of round filled
                </span>
                <span>
                  {fmtInt(totalInvShares)} / {fmtInt(sharesAllotted)} shares
                </span>
              </div>
            </>
          )}
        </section>

        {/* ── Download ── */}
        <button
          style={S.btnDownload}
          onClick={downloadExcel}
          disabled={!hasRoundData}
          title={!hasRoundData ? "Enter round parameters first" : ""}
        >
          <svg width="14" height="14" viewBox="0 0 14 14" fill="none">
            <path
              d="M7 1v8M4 6l3 3 3-3M1 10v1a2 2 0 002 2h8a2 2 0 002-2v-1"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
          Export to Excel (.xlsx) with Formulas
        </button>
      </div>
    </div>
  );
}
