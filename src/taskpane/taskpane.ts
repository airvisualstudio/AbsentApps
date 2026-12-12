/* global Blob, document, HTMLButtonElement, HTMLDivElement, HTMLInputElement, HTMLParagraphElement, HTMLTableSectionElement, HTMLTextAreaElement, Office, URL, window */

import { saveAttendanceToWorkbook, type AttendanceRecord } from "./excel";

type AttendanceStatus = AttendanceRecord["status"];

const statuses: AttendanceStatus[] = ["Belum ditandai", "Hadir", "Izin", "Alpa"];
const eventName = document.querySelector<HTMLInputElement>("#event-name")!;
const eventDate = document.querySelector<HTMLInputElement>("#event-date")!;
const attendeeInput = document.querySelector<HTMLTextAreaElement>("#attendees")!;
const attendeeList = document.querySelector<HTMLTableSectionElement>("#attendee-list")!;
const summary = document.querySelector<HTMLDivElement>("#summary")!;
const eventDetails = document.querySelector<HTMLParagraphElement>("#event-details")!;
const formMessage = document.querySelector<HTMLParagraphElement>("#form-message")!;
const excelMessage = document.querySelector<HTMLParagraphElement>("#excel-message")!;
const saveExcelButton = document.querySelector<HTMLButtonElement>("#save-excel")!;
const downloadCsvButton = document.querySelector<HTMLButtonElement>("#download-csv")!;

let attendees: AttendanceRecord[] = [];
let isExcelHost = false;

const today = new Date();
eventDate.value = [
  today.getFullYear(),
  String(today.getMonth() + 1).padStart(2, "0"),
  String(today.getDate()).padStart(2, "0"),
].join("-");

Office.onReady((info) => {
  isExcelHost = info.host === Office.HostType.Excel;
  saveExcelButton.disabled = !isExcelHost || attendees.length === 0;
  excelMessage.textContent = isExcelHost
    ? "Terhubung dengan Excel. Buat daftar, lalu simpan ke workbook."
    : "Buka halaman ini sebagai add-in Excel untuk menyimpan langsung ke workbook.";
});

function renderEventDetails(): void {
  const dateLabel = eventDate.value
    ? new Intl.DateTimeFormat("id-ID", { dateStyle: "long" }).format(
        new Date(`${eventDate.value}T00:00:00`)
      )
    : "Tanggal belum diisi";
  eventDetails.textContent = `${eventName.value.trim() || "Kegiatan tanpa nama"} · ${dateLabel}`;
}

function renderSummary(): void {
  const counts: Record<AttendanceStatus, number> = {
    "Belum ditandai": 0,
    Hadir: 0,
    Izin: 0,
    Alpa: 0,
  };
  attendees.forEach((attendee) => {
    counts[attendee.status] += 1;
  });

  summary.replaceChildren();
  (["Hadir", "Izin", "Alpa", "Belum ditandai"] as AttendanceStatus[]).forEach((status) => {
    const badge = document.createElement("span");
    badge.className = "badge";
    badge.textContent = `${status}: ${counts[status]}`;
    summary.append(badge);
  });
}

function render(): void {
  if (attendees.length === 0) {
    attendeeList.innerHTML =
      '<tr><td class="empty" colspan="3">Daftar kehadiran akan muncul di sini.</td></tr>';
    summary.replaceChildren();
    eventDetails.textContent = "Belum ada daftar kehadiran.";
    saveExcelButton.disabled = true;
    downloadCsvButton.disabled = true;
    return;
  }

  attendeeList.replaceChildren();
  attendees.forEach((attendee, index) => {
    const row = document.createElement("tr");
    const numberCell = document.createElement("td");
    const nameCell = document.createElement("td");
    const statusCell = document.createElement("td");
    const select = document.createElement("select");

    numberCell.textContent = String(index + 1);
    nameCell.textContent = attendee.name;
    select.setAttribute("aria-label", `Status kehadiran ${attendee.name}`);
    statuses.forEach((status) => {
      const option = document.createElement("option");
      option.value = status;
      option.textContent = status;
      select.append(option);
    });
    select.value = attendee.status;
    select.addEventListener("change", () => {
      const selectedStatus = statuses.find((status) => status === select.value);
      if (selectedStatus) {
        attendee.status = selectedStatus;
        renderSummary();
      }
    });

    statusCell.append(select);
    row.append(numberCell, nameCell, statusCell);
    attendeeList.append(row);
  });

  renderEventDetails();
  saveExcelButton.disabled = !isExcelHost;
  downloadCsvButton.disabled = false;
  renderSummary();
}

function escapeCsv(value: string | number): string {
  let safeValue = String(value);
  if (/^[=+\-@\t\r]/.test(safeValue)) {
    safeValue = `'${safeValue}`;
  }
  return `"${safeValue.replace(/"/g, '""')}"`;
}

document.querySelector<HTMLButtonElement>("#generate")!.addEventListener("click", () => {
  const names = attendeeInput.value
    .split(/\r?\n/)
    .map((name) => name.trim())
    .filter(Boolean);

  if (names.length === 0) {
    formMessage.textContent = "Masukkan setidaknya satu nama peserta.";
    attendeeInput.focus();
    return;
  }

  attendees = names.map((name) => ({ name, status: "Belum ditandai" }));
  formMessage.textContent = `${names.length} peserta berhasil ditambahkan.`;
  render();
});

eventName.addEventListener("input", () => {
  if (attendees.length > 0) {
    renderEventDetails();
  }
});
eventDate.addEventListener("change", () => {
  if (attendees.length > 0) {
    renderEventDetails();
  }
});

saveExcelButton.addEventListener("click", async () => {
  if (!isExcelHost || attendees.length === 0) {
    return;
  }

  saveExcelButton.disabled = true;
  excelMessage.textContent = "Menyimpan rekap ke workbook...";
  try {
    await saveAttendanceToWorkbook(
      eventName.value.trim() || "Kegiatan tanpa nama",
      eventDate.value,
      attendees
    );
    excelMessage.textContent = "Rekap berhasil disimpan ke sheet baru di workbook.";
  } catch (error) {
    const errorMessage = error instanceof Error ? error.message : String(error);
    excelMessage.textContent = `Tidak dapat menyimpan rekap ke Excel: ${errorMessage}`;
  } finally {
    saveExcelButton.disabled = !isExcelHost || attendees.length === 0;
  }
});

downloadCsvButton.addEventListener("click", () => {
  if (attendees.length === 0) {
    return;
  }

  const rows: (string | number)[][] = [
    ["Nama kegiatan", eventName.value.trim() || "Kegiatan tanpa nama"],
    ["Tanggal", eventDate.value],
    [],
    ["No.", "Nama", "Status kehadiran"],
    ...attendees.map((attendee, index) => [index + 1, attendee.name, attendee.status]),
  ];
  const csv = `\uFEFF${rows.map((row) => row.map(escapeCsv).join(",")).join("\r\n")}`;
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  const safeName =
    (eventName.value.trim() || "rekap-kehadiran")
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, "-")
      .replace(/^-|-$/g, "")
      .slice(0, 60) || "rekap-kehadiran";

  link.href = url;
  link.download = `${safeName}-${eventDate.value || "tanggal"}.csv`;
  link.hidden = true;
  document.body.append(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
});
