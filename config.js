/* Pengaturan sumber data referensi (Google Sheets "REF Kalkulator Gizi SPPG").
 * sheetId = bagian ID dari link spreadsheet:
 *   https://docs.google.com/spreadsheets/d/<sheetId>/edit
 * Spreadsheet harus dibagikan "Siapa saja yang memiliki link: Pelihat".
 * Susunan tab & kolom sama dengan sheet REF_ di template Excel (data mulai baris 4).
 * Kosongkan sheetId ("") untuk hanya memakai data bawaan di data.js.
 */
window.GIZI_CONFIG = {
  sheetId: '1glJzQpX1CFT55TIVEY-sT3oc1Y9C05Q78wNj6V_73xw',
  tabs: { tkpi: 'REF_TKPI', akg: 'REF_AKG_SASARAN', std: 'REF_STANDAR_PORSI' },
  ranges: { tkpi: 'A4:T5000', akg: 'A4:R200', std: 'A4:K200' },
};

/* Arsip PDF ke Google Drive (tombol "Tarik data"): URL /exec Apps Script MANDIRI TakarGizi
 * (file "TakarGizi_Drive.gs"). Kosongkan ("") bila belum dipasang — tarik data tetap bisa
 * membuat PDF dan membagikannya ke WhatsApp, hanya tanpa arsip Drive. */
window.TG_GS_URL = 'https://script.google.com/macros/s/AKfycbyjqEOU67BNQu718s4tUb9WSlStzZWcvdoFOXuxzfL8YW3i_jGxjYiNu6efds5SEGTl/exec';
