/* Talks to Excel through Office.js. The task pane only uses window.Host. */
window.Host = {
  name: "excel",

  ready() {
    return new Promise((resolve) => Office.onReady((info) => resolve(info && info.host === Office.HostType.Excel)));
  },

  docKey() {
    return (Office.context.document && Office.context.document.url) || "untitled-workbook";
  },

  docName() {
    const url = this.docKey();
    try { return decodeURIComponent(url.split(/[\\/]/).pop().split("?")[0]); } catch (e) { return url; }
  },

  /** Read visible sheets (or only `names`) as raw values + number formats. */
  async read(names) {
    return Excel.run(async (ctx) => {
      const wss = ctx.workbook.worksheets;
      wss.load("items/name,items/visibility");
      await ctx.sync();
      const list = wss.items.filter((w) => w.visibility === "Visible" && (!names || names.includes(w.name)));
      const ranges = list.map((w) => {
        const r = w.getUsedRangeOrNullObject(true);
        r.load("values,numberFormat,rowIndex,columnIndex");
        return [w.name, r];
      });
      await ctx.sync();
      return ranges.filter(([, r]) => !r.isNullObject).map(([name, r]) => ({
        name, startRow: r.rowIndex + 1, startCol: r.columnIndex, values: r.values, formats: r.numberFormat,
      }));
    });
  },

  /** Write text into one cell (row is 1-based, col is 0-based). Refuses to overwrite a formula. */
  async writeCell(sheet, row, col, text) {
    return Excel.run(async (ctx) => {
      const cell = ctx.workbook.worksheets.getItem(sheet).getCell(row - 1, col);
      cell.load("formulas");
      await ctx.sync();
      const f = cell.formulas[0][0];
      if (typeof f === "string" && f.startsWith("=")) throw new Error("That cell contains a formula, so the reply was not written.");
      const safe = /^[=+\-@]/.test(text) ? "'" + text : text;
      cell.values = [[safe]];
      await ctx.sync();
    });
  },

  async goTo(sheet, row) {
    return Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(sheet);
      ws.activate();
      ws.getRange(`${row}:${row}`).select();
      await ctx.sync();
    });
  },

  /** Whether the panel opens by itself with this workbook (a hidden setting stored in the workbook). */
  async getAutoOpen() {
    return !!Office.context.document.settings.get("Office.AutoShowTaskpaneWithDocument");
  },

  setAutoOpen(on) {
    const s = Office.context.document.settings;
    if (on) s.set("Office.AutoShowTaskpaneWithDocument", true); else s.remove("Office.AutoShowTaskpaneWithDocument");
    return new Promise((resolve, reject) => s.saveAsync((r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error(r.error.message)))));
  },

  /** Call cb(source) whenever any worksheet changes ("Local" = this user, "Remote" = a co-author). */
  onChange(cb) {
    Excel.run(async (ctx) => {
      ctx.workbook.worksheets.onChanged.add(async (e) => cb(e.source));
      await ctx.sync();
    }).catch(() => { /* older Excel: no change events, Refresh still works */ });
  },
};
