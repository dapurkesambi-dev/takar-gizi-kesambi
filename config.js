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
