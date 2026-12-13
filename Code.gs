/**
 * ============================================================================
 * FILE: Code.gs / GS_Main.gs
 * DESKRIPSI: Entry Point Web App & Helper Include File HTML
 * ============================================================================
 */

function doGet() {
  return HtmlService.createTemplateFromFile('index')
      .evaluate()
      .setTitle('NAKA-Pass - Sistem Antrian Multi-Tenant Perbankan')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * MENG-INCLUDE FILE HTML LAIN (Wajib ada agar tidak error "not defined")
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}