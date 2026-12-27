/**
 * WPS 多维表 / 表格 AirScript 后端脚本
 * 配合前端 index.html 与 /api/wps 接口使用
 * 
 * 表格列结构建议（第1行为表头，脚本会自动初始化）：
 * A列: 记录ID (id)
 * B列: 阅读日期 (date)
 * C列: 系列 (series)
 * D列: 书名 (title)
 * E列: 书籍ID (bookId)
 * F列: 封面文件名 (cover)
 * G列: 阅读备注 (note)
 */

function main() {
  const argv = Context.argv || {};
  const action = argv.action || "list";

  // 获取当前激活的工作表
  const sheet = Application.ActiveSheet;

  // 若表格为空，自动写入第1行表头
  const firstCell = sheet.Range("A1").Value;
  if (!firstCell) {
    sheet.Range("A1:G1").Value = [[
      "记录ID",
      "阅读日期",
      "系列",
      "书名",
      "书籍ID",
      "封面文件名",
      "阅读备注"
    ]];
  }

  // 1. 新增阅读记录
  if (action === "add") {
    const rec = argv.record;
    if (!rec || !rec.title || !rec.date) {
      return { success: false, error: "缺少必要字段(date 或 title)" };
    }

    // 找到当前最后一行
    const usedRange = sheet.UsedRange;
    const lastRow = usedRange ? usedRange.Rows.Count : 1;
    const targetRow = lastRow + 1;

    sheet.Range(`A${targetRow}:G${targetRow}`).Value = [[
      String(rec.id || Date.now()),
      String(rec.date || ""),
      String(rec.series || ""),
      String(rec.title || ""),
      String(rec.bookId || ""),
      String(rec.cover || ""),
      String(rec.note || "")
    ]];

    return {
      success: true,
      message: "记录已写入",
      row: targetRow
    };
  }

  // 2. 查询所有历史阅读记录
  if (action === "list") {
    const usedRange = sheet.UsedRange;
    const totalRows = usedRange ? usedRange.Rows.Count : 0;

    if (totalRows <= 1) {
      return { success: true, records: [] };
    }

    // 一次性批量读取 A2:G{totalRows} 提高性能
    const values = sheet.Range(`A2:G${totalRows}`).Value;
    const records = [];

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      // 跳过空行
      if (!row || (!row[1] && !row[3])) continue;

      records.push({
        id: String(row[0] || ""),
        date: formatDateCell(row[1]),
        series: String(row[2] || ""),
        title: String(row[3] || ""),
        bookId: String(row[4] || ""),
        cover: String(row[5] || ""),
        note: String(row[6] || "")
      });
    }

    // 按日期倒序返回（最新的在前面）
    records.reverse();

    return {
      success: true,
      records: records
    };
  }

  return { success: false, error: "未知的 action 类型: " + action };
}

/**
 * 兼容 WPS 表格可能将日期自动转为 Date 对象或数字序列号的情况
 */
function formatDateCell(val) {
  if (!val) return "";
  if (typeof val === "string") return val.trim();
  if (val instanceof Date) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, "0");
    const d = String(val.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }
  return String(val);
}

main();
