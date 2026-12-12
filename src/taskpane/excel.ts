/* global Excel */

export interface AttendanceRecord {
  name: string;
  status: "Belum ditandai" | "Hadir" | "Izin" | "Alpa";
}

export async function saveAttendanceToWorkbook(
  eventName: string,
  eventDate: string,
  attendees: readonly AttendanceRecord[]
): Promise<void> {
  await Excel.run(async (context: Excel.RequestContext) => {
    const rows: (string | number)[][] = [
      ["Nama kegiatan", eventName, ""],
      ["Tanggal", eventDate, ""],
      ["", "", ""],
      ["No.", "Nama", "Status kehadiran"],
      ...attendees.map((attendee, index) => [index + 1, attendee.name, attendee.status]),
    ];
    const worksheet = context.workbook.worksheets.add();
    worksheet.getRangeByIndexes(0, 0, rows.length, 3).values = rows;
    const table = worksheet.tables.add(`A4:C${rows.length}`, true);
    table.style = "TableStyleMedium2";
    worksheet.getRange("A1:A2").format.font.bold = true;
    worksheet.getUsedRange().format.autofitColumns();
    worksheet.activate();
    await context.sync();
  });
}
