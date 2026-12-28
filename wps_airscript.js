function main() {
  try {
    const argv = (typeof Context !== "undefined" && Context.argv) ? Context.argv : {};
    const action = argv.action || "list";

    const sheet = Application.ActiveSheet;
    if (!sheet) {
      return { success: false, error: "未获取到当前工作表(ActiveSheet为空)" };
    }

    // 1. 初始化表头（使用 AirScript 2.0 标准的 Value2 属性）
    const firstCell = sheet.Range("A1").Value2;
    if (!firstCell) {
      const headers = ["记录ID", "阅读日期", "系列", "书名", "书籍ID", "封面文件名", "阅读备注"];
      const cols = ["A", "B", "C", "D", "E", "F", "G"];
      for (let c = 0; c < headers.length; c++) {
        sheet.Range(`${cols[c]}1`).Value2 = headers[c];
      }
    }

    // 2. 新增记录
    if (action === "add") {
      const rec = argv.record;
      if (!rec || !rec.title || !rec.date) {
        return { success: false, error: "缺少必要字段(date 或 title)" };
      }

      const usedRange = sheet.UsedRange;
      const lastRow = usedRange ? usedRange.Rows.Count : 1;
      const targetRow = lastRow + 1;

      const rowData = [
        String(rec.id || Date.now()),
        String(rec.date || ""),
        String(rec.series || ""),
        String(rec.title || ""),
        String(rec.bookId || ""),
        String(rec.cover || ""),
        String(rec.note || "")
      ];
      const cols = ["A", "B", "C", "D", "E", "F", "G"];

      for (let c = 0; c < rowData.length; c++) {
        sheet.Range(`${cols[c]}${targetRow}`).Value2 = rowData[c];
      }

      return { success: true, message: "记录已写入", row: targetRow };
    }

    // 3. 删除记录
    if (action === "delete") {
      const id = argv.id || (argv.record && argv.record.id);
      if (!id) return { success: false, error: "缺少记录ID" };

      const usedRange = sheet.UsedRange;
      const totalRows = usedRange ? usedRange.Rows.Count : 0;
      if (totalRows <= 1) return { success: false, error: "表格为空" };

      const searchStr = String(id).trim();
      for (let r = 2; r <= totalRows; r++) {
        const cellVal = sheet.Range(`A${r}`).Value2;
        if (cellVal !== null && cellVal !== undefined && String(cellVal).trim() === searchStr) {
          sheet.Rows(r).Delete();
          return { success: true, message: "记录已删除" };
        }
      }
      return { success: false, error: "未找到记录ID: " + id };
    }

    // 4. 查询列表
    if (action === "list") {
      const usedRange = sheet.UsedRange;
      const totalRows = usedRange ? usedRange.Rows.Count : 0;
      if (totalRows <= 1) return { success: true, records: [] };

      const records = [];
      for (let r = 2; r <= totalRows; r++) {
        const dateVal = sheet.Range(`B${r}`).Value2;
        const titleVal = sheet.Range(`D${r}`).Value2;
        if (!dateVal && !titleVal) continue;

        records.push({
          id: String(sheet.Range(`A${r}`).Value2 || ""),
          date: formatDateCell(dateVal),
          series: String(sheet.Range(`C${r}`).Value2 || ""),
          title: String(titleVal || ""),
          bookId: String(sheet.Range(`E${r}`).Value2 || ""),
          cover: String(sheet.Range(`F${r}`).Value2 || ""),
          note: String(sheet.Range(`G${r}`).Value2 || "")
        });
      }

      records.reverse();
      return { success: true, records: records };
    }

    return { success: false, error: "未知 action: " + action };
  } catch (e) {
    return { success: false, error: "脚本执行异常: " + (e.message || String(e)) };
  }
}

function formatDateCell(val) {
  if (!val) return "";
  if (typeof val === "string") return val.trim();
  if (val instanceof Date) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, "0");
    const d = String(val.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }
  if (typeof val === "number" && val > 20000) {
    const date = new Date(Math.round((val - 25569) * 86400 * 1000));
    const y = date.getUTCFullYear();
    const m = String(date.getUTCMonth() + 1).padStart(2, "0");
    const d = String(date.getUTCDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }
  return String(val);
}

return main();
