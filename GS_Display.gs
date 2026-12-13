
// ============================================================================
// FILE: GS_Display.gs (VERSI FINAL UPGRADE LENGKAP)
// FUNGSI: Backend Tampilan TV Display & Fallback TTS Audio MP3 Tanpa API Key
// ============================================================================

function getDisplayMetaData() {
  return {
    appName: "NAKA-Pass",
    developer: "Ardinaka Digital",
    systemVersion: "v3.1 Multi-Tenant Realtime (Android TV Hybrid Audio)",
    targetRatio: "16:9 (15-inch Display Fit)"
  };
}

/**
 * Mengambil Audio MP3 Kalimat Utuh (Tanpa API Key) untuk Fallback Browser Smart TV / Android TV
 * Dipakai otomatis oleh HTML_Display.html jika speechSynthesis browser TV kosong/tidak bersuara.
 */
function getFreeTtsAudioBase64(text, lang) {
  try {
    if (!text) return { success: false, error: "Teks kosong" };
    const cleanText = text.toString().trim().substring(0, 200);
    const targetLang = (lang || "id-ID").toString().split("-")[0] || "id";

    const url =
      "https://translate.google.com/translate_tts?ie=UTF-8" +
      "&client=tw-ob" +
      "&tl=" + encodeURIComponent(targetLang) +
      "&q=" + encodeURIComponent(cleanText);

    const response = UrlFetchApp.fetch(url, {
      method: "get",
      headers: {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Referer": "https://translate.google.com/"
      },
      muteHttpExceptions: true
    });

    if (response.getResponseCode() !== 200) {
      return { success: false, error: "HTTP " + response.getResponseCode() };
    }

    const bytes = response.getContent();
    const base64 = Utilities.base64Encode(bytes);
    return {
      success: true,
      audioBase64: "data:audio/mpeg;base64," + base64
    };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}
