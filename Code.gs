/**
 * Code.gs — Entrypoint Web App Google Apps Script untuk pengujian mandiri (sandbox).
 * Gunakan ?page=publik untuk membuka PortalKegiatan.html, atau default untuk CMS Kegiatan.html.
 * Saat di-merge ke repository utama tim, cukup gabungkan Config.gs, Kgt.gs, Kegiatan.html, dan PortalKegiatan.html.
 */
function doGet(e) {
  var page = (e && e.parameter && e.parameter.page) ? String(e.parameter.page).toLowerCase() : 'cms';
  var file = (page === 'publik' || page === 'portal') ? 'PortalKegiatan' : 'Kegiatan';
  var title = (file === 'PortalKegiatan')
    ? 'Portal Event Kampus — AMIK Taruna Probolinggo'
    : 'CMS Kegiatan — AMIK Taruna Probolinggo';

  return HtmlService.createTemplateFromFile(file)
    .evaluate()
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
