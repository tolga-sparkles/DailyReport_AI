"use strict";

const entrySection = document.getElementById("entrySection");
const previewSection = document.getElementById("previewSection");
const entryForm = document.getElementById("entryForm");
const previewForm = document.getElementById("previewForm");
const messageBox = document.getElementById("message");
const workText = document.getElementById("workText");
let liveExcelLoading = false;
let autoSaveTimer = null;
let autoSaveInProgress = false;
let activeNoteRow = null;
let activeDateContext = null;
let dateDialogSelectedIso = "";
let dateDialogViewDate = new Date();
let mailOptions = null;
let toastTimer = null;
let mailButtonFeedbackTimer = null;
const availableOptions = { sorumlular: [], katilanlar: [] };

const recordFields = [
  "kategori", "is_alani", "is_adi", "aciklama", "talep_eden", "sorumlu",
  "stajyer_iup", "baslama_tarihi", "bitis_tarihi", "etkilenen_kullanicilar",
  "oncelik", "statu", "notlar_link"
];
const excelColumnFields = [
  "id", "kategori", "is_alani", "is_adi", "aciklama", "talep_eden", "sorumlu",
  "stajyer_iup", "baslama_tarihi", "bitis_tarihi", "sure",
  "etkilenen_kullanicilar", "oncelik", "statu", "notlar_link"
];
const priorityValues = ["Düşük", "Orta", "Yüksek", "Kritik"];
const statusValues = ["Planlandı", "Devam Ediyor", "Beklemede", "Tamamlandı", "İptal Edildi"];
const noteDialog = document.getElementById("noteDialog");
const noteDialogText = document.getElementById("noteDialogText");
const dateDialog = document.getElementById("dateDialog");
const mailDialog = document.getElementById("mailDialog");

function showMessage(message, type = "danger") {
  messageBox.textContent = message;
  messageBox.className = `alert alert-${type}`;
  messageBox.classList.remove("d-none");
  messageBox.scrollIntoView({ behavior: "smooth", block: "nearest" });
}

function clearMessage() {
  messageBox.textContent = "";
  messageBox.className = "alert d-none";
}

function showMailStatus(message, type = "warning") {
  const status = document.getElementById("mailDialogStatus");
  status.textContent = message;
  status.className = `alert alert-${type} small`;
}

function clearMailStatus() {
  const status = document.getElementById("mailDialogStatus");
  status.textContent = "";
  status.className = "alert d-none small";
}

function hideToast() {
  document.getElementById("appToast").classList.remove("show");
  if (toastTimer) window.clearTimeout(toastTimer);
  toastTimer = null;
}

function showToast(title, message) {
  document.getElementById("appToastTitle").textContent = title;
  document.getElementById("appToastMessage").textContent = message;
  document.getElementById("appToast").classList.add("show");
  if (toastTimer) window.clearTimeout(toastTimer);
  toastTimer = window.setTimeout(hideToast, 6000);
}

function showMailSentFeedback(message) {
  const button = document.getElementById("mailOpenButton");
  const label = document.getElementById("mailOpenButtonLabel");
  if (mailButtonFeedbackTimer) window.clearTimeout(mailButtonFeedbackTimer);
  button.classList.add("mail-sent");
  label.textContent = "Gönderildi ✓";
  document.getElementById("liveExcelStatus").textContent =
    `Mail gönderildi: ${new Date().toLocaleTimeString("tr-TR")}`;
  showToast("Mail gönderildi", message);
  mailButtonFeedbackTimer = window.setTimeout(() => {
    button.classList.remove("mail-sent");
    label.textContent = "Mail Olarak Gönder";
    mailButtonFeedbackTimer = null;
  }, 6000);
}

function setBusy(button, busy) {
  button.disabled = busy;
  const spinner = button.querySelector(".spinner-border");
  if (spinner) spinner.classList.toggle("d-none", !busy);
}

async function errorMessage(response) {
  try {
    const body = await response.json();
    return typeof body.detail === "string" ? body.detail : "İşlem tamamlanamadı. Formu kontrol edin.";
  } catch (_error) {
    return "Sunucudan geçerli bir yanıt alınamadı. Lütfen yeniden deneyin.";
  }
}

function fillDatalist(id, values) {
  const list = document.getElementById(id);
  list.replaceChildren();
  for (const value of values || []) {
    const option = document.createElement("option");
    option.value = value;
    list.appendChild(option);
  }
}

function fillSelect(id, values) {
  const select = document.getElementById(id);
  const currentValue = select.value;
  select.replaceChildren();
  const blankOption = document.createElement("option");
  blankOption.value = "";
  blankOption.textContent = "Seçiniz";
  select.appendChild(blankOption);
  for (const value of values || []) {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = value;
    select.appendChild(option);
  }
  select.value = currentValue;
}

function scheduleAutoSave(delay = 900) {
  if (autoSaveTimer) window.clearTimeout(autoSaveTimer);
  autoSaveTimer = window.setTimeout(() => {
    autoSaveTimer = null;
    saveTableChanges();
  }, delay);
}

function markRowDirty(row) {
  row.dataset.changeVersion = String(Number(row.dataset.changeVersion || "0") + 1);
  row.classList.add("dirty-row");
  document.getElementById("liveExcelStatus").textContent = "Değişiklik algılandı; otomatik kaydedilecek…";
  scheduleAutoSave();
}

function displayDateToIso(value) {
  const parts = String(value || "").split(".");
  if (parts.length !== 3) return value || "";
  return `${parts[2]}-${parts[1]}-${parts[0]}`;
}

function isoToDisplayDate(value) {
  const parts = String(value || "").split("-");
  if (parts.length !== 3) return value || "";
  return `${parts[2]}.${parts[1]}.${parts[0]}`;
}

function localDateIso(dayOffset = 0) {
  const value = new Date();
  value.setHours(12, 0, 0, 0);
  value.setDate(value.getDate() + dayOffset);
  const year = value.getFullYear();
  const month = String(value.getMonth() + 1).padStart(2, "0");
  const day = String(value.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function dateToIso(value) {
  const year = value.getFullYear();
  const month = String(value.getMonth() + 1).padStart(2, "0");
  const day = String(value.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function isoToLocalDate(value) {
  const match = String(value || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return null;
  return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]), 12);
}

function renderDateCalendar() {
  const year = dateDialogViewDate.getFullYear();
  const month = dateDialogViewDate.getMonth();
  document.getElementById("dateCalendarMonth").textContent =
    new Intl.DateTimeFormat("tr-TR", { month: "long", year: "numeric" })
      .format(new Date(year, month, 1));

  const days = document.getElementById("dateCalendarDays");
  days.replaceChildren();
  const firstDay = new Date(year, month, 1, 12);
  const mondayOffset = (firstDay.getDay() + 6) % 7;
  const gridStart = new Date(year, month, 1 - mondayOffset, 12);
  const daysInMonth = new Date(year, month + 1, 0, 12).getDate();
  const calendarCellCount = mondayOffset + daysInMonth <= 35 ? 35 : 42;
  const todayIso = localDateIso();

  for (let index = 0; index < calendarCellCount; index += 1) {
    const day = new Date(gridStart);
    day.setDate(gridStart.getDate() + index);
    const iso = dateToIso(day);
    const button = document.createElement("button");
    button.type = "button";
    button.className = "date-calendar-day";
    button.textContent = String(day.getDate());
    button.dataset.date = iso;
    button.setAttribute(
      "aria-label",
      new Intl.DateTimeFormat("tr-TR", { dateStyle: "full" }).format(day)
    );
    button.setAttribute("aria-pressed", String(iso === dateDialogSelectedIso));
    button.classList.toggle("outside-month", day.getMonth() !== month);
    button.classList.toggle("weekend", day.getDay() === 0 || day.getDay() === 6);
    button.classList.toggle("today", iso === todayIso);
    button.classList.toggle("selected", iso === dateDialogSelectedIso);
    button.addEventListener("click", () => {
      dateDialogSelectedIso = iso;
      dateDialogViewDate = new Date(day.getFullYear(), day.getMonth(), 1, 12);
      renderDateCalendar();
    });
    days.appendChild(button);
  }

  const selection = document.getElementById("dateSelectionText");
  const selectedDate = isoToLocalDate(dateDialogSelectedIso);
  selection.textContent = selectedDate
    ? new Intl.DateTimeFormat("tr-TR", { dateStyle: "full" }).format(selectedDate)
    : "Henüz tarih seçilmedi";
}

function updateDateButtonDisplay(button, notRequired = false) {
  const label = button.querySelector(".date-cell-label");
  button.classList.toggle("date-not-required", notRequired);
  button.classList.toggle("date-empty", !notRequired && !button.value);
  if (notRequired) {
    label.textContent = "Gerekmez";
    button.title = "Bu statüde bitiş tarihi gerekmez.";
  } else if (button.value) {
    label.textContent = isoToDisplayDate(button.value);
    button.title = `${label.textContent} tarihini değiştir`;
  } else {
    label.textContent = "Tarih seç";
    button.title = "Tarih seçmek için tıklayın";
  }
}

function createDateEditor(field, value, row) {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "table-cell-editor date-cell-button";
  button.dataset.field = field;
  button.value = displayDateToIso(value);
  button.innerHTML = `
    <svg viewBox="0 0 24 24" aria-hidden="true">
      <path d="M7 2h2v2h6V2h2v2h3v18H4V4h3V2Zm11 8H6v10h12V10ZM6 6v2h12V6H6Z"></path>
    </svg>
    <span class="date-cell-label"></span>`;
  updateDateButtonDisplay(button);
  button.addEventListener("click", () => openDateDialog(row, button, field));
  return button;
}

function statusNeedsNoEndDate(status) {
  return ["Planlandı", "Devam Ediyor", "Beklemede"].includes(status);
}

function syncRowEndDate(row) {
  const statusEditor = row.querySelector('[data-field="statu"]');
  const endDateEditor = row.querySelector('[data-field="bitis_tarihi"]');
  if (!statusEditor || !endDateEditor) return;
  const noEndDate = statusNeedsNoEndDate(statusEditor.value);
  if (noEndDate) endDateEditor.value = "";
  endDateEditor.disabled = noEndDate;
  updateDateButtonDisplay(endDateEditor, noEndDate);
}

function syncPreviewEndDate() {
  const statusEditor = document.getElementById("statu");
  const endDateEditor = document.getElementById("bitis_tarihi");
  const noEndDate = statusNeedsNoEndDate(statusEditor.value);
  if (noEndDate) endDateEditor.value = "";
  endDateEditor.disabled = noEndDate;
}

function applyPriorityColor(element) {
  element.classList.remove("priority-low", "priority-medium", "priority-high", "priority-critical");
  const classes = {
    "Düşük": "priority-low",
    "Orta": "priority-medium",
    "Yüksek": "priority-high",
    "Kritik": "priority-critical"
  };
  if (classes[element.value]) element.classList.add(classes[element.value]);
}

function createTableEditor(field, value, row) {
  if (field === "baslama_tarihi" || field === "bitis_tarihi") {
    return createDateEditor(field, value, row);
  }
  let editor;
  if (field === "oncelik" || field === "statu" || field === "sorumlu" || field === "stajyer_iup") {
    editor = document.createElement("select");
    let values;
    if (field === "oncelik") values = priorityValues;
    else if (field === "statu") values = statusValues;
    else if (field === "sorumlu") values = availableOptions.sorumlular;
    else values = availableOptions.katilanlar;
    if (field === "sorumlu" || field === "stajyer_iup") {
      const blankOption = document.createElement("option");
      blankOption.value = "";
      blankOption.textContent = "Seçiniz";
      editor.appendChild(blankOption);
    }
    for (const optionValue of values) {
      const option = document.createElement("option");
      option.value = optionValue;
      option.textContent = optionValue;
      option.selected = optionValue === value;
      editor.appendChild(option);
    }
  }
  editor.className = "table-cell-editor";
  editor.dataset.field = field;
  if (field === "oncelik") {
    editor.classList.add("priority-editor");
    applyPriorityColor(editor);
  }
  editor.addEventListener("change", () => {
    if (field === "oncelik") applyPriorityColor(editor);
    if (field === "statu") syncRowEndDate(row);
    markRowDirty(row);
  });
  return editor;
}

async function loadOptions() {
  try {
    const response = await fetch("/api/options", { headers: { "Accept": "application/json" } });
    if (!response.ok) return;
    const options = await response.json();
    availableOptions.sorumlular = options.sorumlular || [];
    availableOptions.katilanlar = options.katilanlar || [];
    fillSelect("sorumlu", availableOptions.sorumlular);
    fillSelect("stajyer_iup", availableOptions.katilanlar);
    fillDatalist("kategorilerList", options.kategoriler);
    fillDatalist("isAlanlariList", options.is_alanlari);
    fillDatalist("talepEdenlerList", options.talep_edenler);
    fillDatalist("etkilenenList", options.etkilenen_kullanicilar);
  } catch (_error) {
    // Seçenekler alınamazsa seçim alanları güvenli biçimde boş kalır.
  }
}

async function loadMailOptions() {
  const openButton = document.getElementById("mailOpenButton");
  try {
    const response = await fetch("/api/mail/options", {
      headers: { "Accept": "application/json" }
    });
    if (!response.ok) throw new Error(await errorMessage(response));
    mailOptions = await response.json();
    document.getElementById("mailSenderAddress").textContent = mailOptions.sender;
    document.getElementById("mailAttachmentName").textContent = mailOptions.attachment_filename;
    document.getElementById("mailSubject").value = mailOptions.default_subject;
    document.getElementById("mailMessage").value = mailOptions.default_message;
    const recipient = document.getElementById("mailRecipient");
    recipient.replaceChildren();
    for (const address of mailOptions.recipients) {
      const option = document.createElement("option");
      option.value = address;
      option.textContent = address;
      recipient.appendChild(option);
    }
    openButton.disabled = false;
  } catch (_error) {
    openButton.disabled = true;
  }
}

function renderLiveExcel(data) {
  const head = document.getElementById("liveExcelHead");
  const body = document.getElementById("liveExcelBody");
  head.replaceChildren();
  body.replaceChildren();

  const headerRow = document.createElement("tr");
  for (let index = 0; index < (data.headers || []).length; index += 1) {
    if (excelColumnFields[index] === "notlar_link") continue;
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = data.headers[index];
    headerRow.appendChild(cell);
  }
  const actionHeader = document.createElement("th");
  actionHeader.scope = "col";
  actionHeader.textContent = "İşlem";
  headerRow.appendChild(actionHeader);
  head.appendChild(headerRow);

  if (!data.rows || !data.rows.length) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = excelColumnFields.length;
    cell.className = "text-center text-secondary py-4";
    cell.textContent = "Bu oturumda henüz kayıt yok.";
    row.appendChild(cell);
    body.appendChild(row);
    return;
  }

  for (const values of data.rows) {
    const row = document.createElement("tr");
    row.dataset.recordId = values[0];
    for (let index = 0; index < values.length; index += 1) {
      const value = values[index];
      const field = excelColumnFields[index];
      if (field === "notlar_link") {
        row.dataset.note = value == null ? "" : value;
        continue;
      }
      const cell = document.createElement("td");
      if (field === "id" || field === "sure") {
        cell.textContent = value == null ? "" : value;
        cell.classList.add("readonly-cell");
      } else if (field === "baslama_tarihi" || field === "bitis_tarihi" || field === "oncelik" || field === "statu" || field === "sorumlu" || field === "stajyer_iup") {
        cell.appendChild(createTableEditor(field, value, row));
      } else {
        cell.textContent = value == null ? "" : value;
        cell.contentEditable = "true";
        cell.dataset.field = field;
        cell.classList.add("editable-cell");
        cell.title = "Düzenlemek için tıklayın";
        cell.addEventListener("input", () => markRowDirty(row));
      }
      row.appendChild(cell);
    }
    const actionCell = document.createElement("td");
    actionCell.className = "action-cell";
    const actionButtons = document.createElement("div");
    actionButtons.className = "action-buttons";
    const noteButton = document.createElement("button");
    noteButton.type = "button";
    noteButton.className = "btn btn-sm note-row-button";
    noteButton.textContent = row.dataset.note ? "Notu düzenle" : "Not ekle";
    noteButton.title = row.dataset.note || "Bu kayda not veya link ekle";
    noteButton.addEventListener("click", () => openNoteDialog(row));
    const deleteButton = document.createElement("button");
    deleteButton.type = "button";
    deleteButton.className = "btn btn-outline-danger btn-sm delete-row-button";
    deleteButton.innerHTML = `
      <svg viewBox="0 0 24 24" aria-hidden="true">
        <path d="M9 3h6l1 2h4v2H4V5h4l1-2Zm-3 6h12l-1 12H7L6 9Zm4 2v7h2v-7h-2Zm4 0v7h2v-7h-2Z"></path>
      </svg>`;
    deleteButton.setAttribute("aria-label", `ID ${values[0]} kaydını sil`);
    deleteButton.title = `ID ${values[0]} kaydını sil`;
    deleteButton.addEventListener("click", () => deleteRecord(row));
    actionButtons.append(noteButton, deleteButton);
    actionCell.appendChild(actionButtons);
    row.appendChild(actionCell);
    syncRowEndDate(row);
    body.appendChild(row);
  }
}

async function loadLiveExcel(force = false) {
  if (liveExcelLoading) return;
  const tableHasFocus = document.getElementById("liveExcelSection").contains(document.activeElement);
  if (!force && (document.querySelector("#liveExcelBody .dirty-row") || tableHasFocus)) return;
  liveExcelLoading = true;
  const status = document.getElementById("liveExcelStatus");
  try {
    const response = await fetch("/api/records", { headers: { "Accept": "application/json" } });
    if (!response.ok) throw new Error(await errorMessage(response));
    renderLiveExcel(await response.json());
    status.textContent = `Son güncelleme: ${new Date().toLocaleTimeString("tr-TR")}`;
  } catch (error) {
    status.textContent = error.message || "Güncel Excel görünümü yüklenemedi.";
  } finally {
    liveExcelLoading = false;
  }
}

function populatePreview(record) {
  for (const field of recordFields) {
    const element = document.getElementById(field);
    element.value = record[field] == null ? "" : record[field];
  }
  applyPriorityColor(document.getElementById("oncelik"));
  syncPreviewEndDate();
  entrySection.classList.add("d-none");
  previewSection.classList.remove("d-none");
  previewSection.scrollIntoView({ behavior: "smooth", block: "start" });
}

async function analyze() {
  if (!entryForm.reportValidity()) return;
  clearMessage();
  const button = document.getElementById("analyzeButton");
  setBusy(button, true);
  try {
    const response = await fetch("/api/analyze-and-save", {
      method: "POST",
      headers: { "Content-Type": "application/json", "Accept": "application/json" },
      body: JSON.stringify({
        text: workText.value
      })
    });
    if (!response.ok) throw new Error(await errorMessage(response));
    const result = await response.json();
    previewSection.classList.add("d-none");
    entrySection.classList.remove("d-none");
    showMessage(
      `${result.message} Kayıt ID: ${result.record_id}, Excel satırı: ${result.excel_row}.`,
      "success"
    );
    await loadLiveExcel(true);
    document.getElementById("liveExcelSection").scrollIntoView({ behavior: "smooth", block: "start" });
  } catch (error) {
    showMessage(error.message || "Rapor hazırlanıp kaydedilemedi.");
  } finally {
    setBusy(button, false);
  }
}

function previewPayload() {
  const payload = {};
  for (const field of recordFields) {
    const value = document.getElementById(field).value.trim();
    payload[field] = value || null;
  }
  return payload;
}

function editableRowPayload(row) {
  const payload = {};
  for (const field of recordFields) {
    if (field === "notlar_link") {
      payload[field] = row.dataset.note || null;
      continue;
    }
    const editor = row.querySelector(`[data-field="${field}"]`);
    const value = editor && (
      editor.tagName === "INPUT" || editor.tagName === "SELECT" || editor.tagName === "BUTTON"
    )
      ? editor.value.trim()
      : (editor ? editor.textContent.trim() : "");
    payload[field] = value || null;
  }
  return payload;
}

function openNoteDialog(row) {
  activeNoteRow = row;
  noteDialogText.value = row.dataset.note || "";
  noteDialog.showModal();
  noteDialogText.focus();
}

function closeNoteDialog() {
  activeNoteRow = null;
  noteDialog.close();
}

document.getElementById("noteDialogForm").addEventListener("submit", (event) => {
  event.preventDefault();
  if (!activeNoteRow) return;
  activeNoteRow.dataset.note = noteDialogText.value.trim();
  const noteButton = activeNoteRow.querySelector(".note-row-button");
  noteButton.textContent = activeNoteRow.dataset.note ? "Notu düzenle" : "Not ekle";
  noteButton.title = activeNoteRow.dataset.note || "Bu kayda not veya link ekle";
  markRowDirty(activeNoteRow);
  closeNoteDialog();
});

document.getElementById("noteDialogCancel").addEventListener("click", closeNoteDialog);
document.getElementById("noteDialogClose").addEventListener("click", closeNoteDialog);

function openDateDialog(row, editor, field) {
  activeDateContext = { row, editor, field };
  dateDialogSelectedIso = editor.value || "";
  const selectedDate = isoToLocalDate(dateDialogSelectedIso);
  const today = isoToLocalDate(localDateIso());
  dateDialogViewDate = selectedDate || today;
  document.getElementById("dateDialogTitle").textContent =
    field === "baslama_tarihi" ? "Başlama Tarihi" : "Bitiş Tarihi";
  document.getElementById("dateDialogHelp").textContent =
    field === "baslama_tarihi"
      ? "Çalışmanın başladığı günü seçin."
      : "Çalışmanın tamamlandığı günü seçin.";
  renderDateCalendar();
  dateDialog.showModal();
  window.requestAnimationFrame(() => {
    const selectedButton = document.querySelector("#dateCalendarDays .selected");
    (selectedButton || document.getElementById("dateCalendarPrevious")).focus();
  });
}

function closeDateDialog() {
  activeDateContext = null;
  dateDialog.close();
}

document.querySelectorAll("[data-date-shortcut]").forEach((button) => {
  button.addEventListener("click", () => {
    if (button.dataset.dateShortcut === "today") dateDialogSelectedIso = localDateIso();
    if (button.dataset.dateShortcut === "yesterday") dateDialogSelectedIso = localDateIso(-1);
    if (button.dataset.dateShortcut === "clear") dateDialogSelectedIso = "";
    const selectedDate = isoToLocalDate(dateDialogSelectedIso);
    if (selectedDate) {
      dateDialogViewDate = new Date(selectedDate.getFullYear(), selectedDate.getMonth(), 1, 12);
    }
    renderDateCalendar();
  });
});

document.getElementById("dateCalendarPrevious").addEventListener("click", () => {
  dateDialogViewDate = new Date(
    dateDialogViewDate.getFullYear(), dateDialogViewDate.getMonth() - 1, 1, 12
  );
  renderDateCalendar();
});

document.getElementById("dateCalendarNext").addEventListener("click", () => {
  dateDialogViewDate = new Date(
    dateDialogViewDate.getFullYear(), dateDialogViewDate.getMonth() + 1, 1, 12
  );
  renderDateCalendar();
});

document.getElementById("dateDialogForm").addEventListener("submit", (event) => {
  event.preventDefault();
  if (!activeDateContext) return;
  const { row, editor } = activeDateContext;
  const changed = editor.value !== dateDialogSelectedIso;
  editor.value = dateDialogSelectedIso;
  updateDateButtonDisplay(editor);
  closeDateDialog();
  if (changed) markRowDirty(row);
});

document.getElementById("dateDialogCancel").addEventListener("click", closeDateDialog);
document.getElementById("dateDialogClose").addEventListener("click", closeDateDialog);

function openMailDialog() {
  if (!mailOptions) return;
  if (mailOptions.configured) {
    clearMailStatus();
  } else {
    showMailStatus(
      "Mail gönderimi için 16 karakterlik Gmail uygulama şifresi henüz sunucuda yapılandırılmamış.",
      "warning"
    );
  }
  document.getElementById("mailSendButton").disabled = !mailOptions.configured;
  mailDialog.showModal();
}

function closeMailDialog() {
  mailDialog.close();
}

document.getElementById("mailOpenButton").addEventListener("click", openMailDialog);
document.getElementById("mailDialogCancel").addEventListener("click", closeMailDialog);
document.getElementById("mailDialogClose").addEventListener("click", closeMailDialog);
document.getElementById("appToastClose").addEventListener("click", hideToast);

document.getElementById("mailDialogForm").addEventListener("submit", async (event) => {
  event.preventDefault();
  if (!event.currentTarget.reportValidity()) return;
  const button = document.getElementById("mailSendButton");
  clearMailStatus();
  setBusy(button, true);
  try {
    const response = await fetch("/api/mail/send", {
      method: "POST",
      headers: { "Content-Type": "application/json", "Accept": "application/json" },
      body: JSON.stringify({
        recipient: document.getElementById("mailRecipient").value,
        subject: document.getElementById("mailSubject").value,
        message: document.getElementById("mailMessage").value
      })
    });
    if (!response.ok) throw new Error(await errorMessage(response));
    const result = await response.json();
    closeMailDialog();
    showMailSentFeedback(result.message);
  } catch (error) {
    showMailStatus(error.message || "Mail gönderilemedi.", "danger");
  } finally {
    setBusy(button, false);
  }
});

async function saveTableChanges() {
  if (autoSaveInProgress) {
    scheduleAutoSave(600);
    return;
  }
  const dirtyRows = Array.from(document.querySelectorAll("#liveExcelBody .dirty-row"));
  if (!dirtyRows.length) return;
  autoSaveInProgress = true;
  const status = document.getElementById("liveExcelStatus");
  status.textContent = "Değişiklikler kaydediliyor…";
  let savedCount = 0;
  let saveFailed = false;
  try {
    for (const row of dirtyRows) {
      const versionAtStart = row.dataset.changeVersion || "0";
      const payload = editableRowPayload(row);
      row.classList.add("saving-row");
      const response = await fetch(`/api/records/${row.dataset.recordId}`, {
        method: "PUT",
        headers: { "Content-Type": "application/json", "Accept": "application/json" },
        body: JSON.stringify(payload)
      });
      if (!response.ok) throw new Error(await errorMessage(response));
      if ((row.dataset.changeVersion || "0") === versionAtStart) {
        row.classList.remove("dirty-row");
        row.classList.add("saved-row");
        window.setTimeout(() => {
          if (row.isConnected) row.classList.remove("saved-row");
        }, 1200);
      }
      row.classList.remove("saving-row");
      savedCount += 1;
    }
    status.textContent = `${savedCount} kayıt otomatik kaydedildi: ${new Date().toLocaleTimeString("tr-TR")}`;
  } catch (error) {
    saveFailed = true;
    for (const row of dirtyRows) row.classList.remove("saving-row");
    status.textContent = "Otomatik kayıt başarısız oldu.";
    showMessage(error.message || "Düzenlemeler kaydedilemedi.");
  } finally {
    autoSaveInProgress = false;
    if (!saveFailed && document.querySelector("#liveExcelBody .dirty-row")) {
      scheduleAutoSave(600);
    }
  }
}

async function deleteRecord(row) {
  const recordId = row.dataset.recordId;
  const approved = window.confirm(
    `ID ${recordId} numaralı kaydı silmek istediğinize emin misiniz? Bu işlem geri alınamaz.`
  );
  if (!approved) return;

  if (autoSaveTimer) {
    window.clearTimeout(autoSaveTimer);
    autoSaveTimer = null;
  }
  row.classList.remove("dirty-row");
  const status = document.getElementById("liveExcelStatus");
  status.textContent = `ID ${recordId} siliniyor…`;
  try {
    const response = await fetch(`/api/records/${recordId}`, {
      method: "DELETE",
      headers: { "Accept": "application/json" }
    });
    if (!response.ok) throw new Error(await errorMessage(response));
    const result = await response.json();
    showMessage(result.message, "success");
    await loadLiveExcel(true);
  } catch (error) {
    showMessage(error.message || "Kayıt silinemedi.");
    status.textContent = "Silme işlemi başarısız oldu.";
  } finally {
    if (document.querySelector("#liveExcelBody .dirty-row")) scheduleAutoSave(600);
  }
}

async function saveRecord() {
  if (!previewForm.reportValidity()) return;
  clearMessage();
  const button = document.getElementById("saveButton");
  setBusy(button, true);
  try {
    const response = await fetch("/api/save", {
      method: "POST",
      headers: { "Content-Type": "application/json", "Accept": "application/json" },
      body: JSON.stringify(previewPayload())
    });
    if (!response.ok) throw new Error(await errorMessage(response));
    const result = await response.json();
    showMessage(`${result.message} Kayıt ID: ${result.record_id}, Excel satırı: ${result.excel_row}.`, "success");
    await loadLiveExcel(true);
  } catch (error) {
    showMessage(error.message || "Rapor Excel’e kaydedilemedi.");
  } finally {
    setBusy(button, false);
  }
}

entryForm.addEventListener("submit", (event) => {
  event.preventDefault();
  analyze();
});

previewForm.addEventListener("submit", (event) => {
  event.preventDefault();
  saveRecord();
});

document.getElementById("backButton").addEventListener("click", () => {
  clearMessage();
  previewSection.classList.add("d-none");
  entrySection.classList.remove("d-none");
  entrySection.scrollIntoView({ behavior: "smooth", block: "start" });
});

document.getElementById("reanalyzeButton").addEventListener("click", analyze);
document.getElementById("oncelik").addEventListener("change", (event) => applyPriorityColor(event.target));
document.getElementById("statu").addEventListener("change", syncPreviewEndDate);
applyPriorityColor(document.getElementById("oncelik"));
syncPreviewEndDate();
workText.addEventListener("input", () => {
  document.getElementById("characterCount").textContent = workText.value.length;
});

async function initializePage() {
  await Promise.all([loadOptions(), loadMailOptions()]);
  await loadLiveExcel();
}

initializePage();
window.setInterval(loadLiveExcel, 5000);
