/**
 * Entry point WAJIB untuk Google Apps Script Web App.
 * Nama fungsi harus persis "doGet" (huruf besar G).
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('SIM-PRODI | AMIK Taruna Probolinggo')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/**
 * Helper menyisipkan file HTML parsial (CSS.html, JavaScript.html).
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
