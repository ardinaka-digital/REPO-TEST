// ============================================================================
// FILE: GS_Migration.gs (VERSI FINAL UPGRADE LENGKAP)
// FUNGSI: Migrasi Otomatis Struktur Drive Lama ke NAKA_PASS_SYSTEM/Tenants/
// ============================================================================

/**
 * JALANKAN FUNGSI INI SEKALI SAJA DARI APPS SCRIPT EDITOR:
 * Pilih "migrateDriveStorageStructure" di dropdown atas lalu klik "Jalankan" (Run).
 *
 * Aman & Non-Destruktif:
 * - Hanya memindahkan (.moveTo) file & folder tanpa mengubah File/Folder ID.
 * - Koneksi Database Pusat, DB Tenant, dan URL gambar (lh3.googleusercontent.com) tetap 100% utuh.
 * - Folder uji coba lama yang tidak terdaftar di Master Sheet dipindah ke _Archive_Unused (tidak dihapus).
 */
function migrateDriveStorageStructure() {
  const report = {
    systemRootId: "",
    tenantsFolderId: "",
    centralMoved: false,
    tenantsMigrated: [],
    archivedUnusedFolders: [],
    errors: []
  };

  try {
    // 1. Siapkan Folder Induk NAKA_PASS_SYSTEM, Tenants, dan _Archive_Unused
    const sysRoot = getSystemRootFolder_();
    const tenantsParent = getTenantsParentFolder_();
    const archiveFolder = getOrCreateFolderByName_(sysRoot, ARCHIVE_FOLDER_NAME);

    report.systemRootId = sysRoot.getId();
    report.tenantsFolderId = tenantsParent.getId();

    // 2. Pindahkan Master Spreadsheet ("Aplikasi Antrian Bank") ke NAKA_PASS_SYSTEM
    try {
      const centralFile = DriveApp.getFileById(CENTRAL_SHEET_ID);
      if (!isFileInFolder_(centralFile, sysRoot.getId())) {
        centralFile.moveTo(sysRoot);
        report.centralMoved = true;
      }
    } catch (e) {
      report.errors.push("Gagal memindahkan Master Sheet: " + e.toString());
    }

    // 3. Migrasi Seluruh Tenant Terdaftar di Database Pusat
    const centralSheet = getCentralSheet();
    const activeFolderIds = {};

    if (centralSheet) {
      const data = centralSheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        const tenantId = data[i][0] ? data[i][0].toString().trim() : "";
        const bankName = data[i][4] ? data[i][4].toString().trim() : "TENANT";
        const folderId = data[i][8] ? data[i][8].toString().trim() : "";

        if (!tenantId || !folderId) continue;
        activeFolderIds[folderId] = true;

        try {
          const tenantFolder = DriveApp.getFolderById(folderId);

          // Pindahkan folder akun tenant ke NAKA_PASS_SYSTEM/Tenants/
          if (!isFolderInFolder_(tenantFolder, tenantsParent.getId())) {
            tenantFolder.moveTo(tenantsParent);
          }

          // Buat 3 Subfolder Rapi di Dalam Folder Akun Tenant
          const logoSub = getOrCreateFolderByName_(tenantFolder, TENANT_SUBFOLDERS.LOGO);
          const mediaSub = getOrCreateFolderByName_(tenantFolder, TENANT_SUBFOLDERS.MEDIA);
          const photoSub = getOrCreateFolderByName_(tenantFolder, TENANT_SUBFOLDERS.PHOTO);

          // Pilah File yang Masih Menumpuk di Level Utama Folder Tenant
          let movedLogos = 0;
          let movedMedia = 0;
          let movedPhotos = 0;

          const files = tenantFolder.getFiles();
          while (files.hasNext()) {
            const file = files.next();
            const mime = file.getMimeType();
            const fname = file.getName();
            const fnameLower = fname.toLowerCase();

            // Biarkan Spreadsheet Database (DB_NAKA_PASS_*) tetap di folder utama akun tenant
            if (mime === MimeType.GOOGLE_SHEETS || fnameLower.indexOf("db_naka_pass_") === 0) {
              continue;
            }

            if (fnameLower.indexOf("logo_") === 0) {
              file.moveTo(logoSub);
              movedLogos++;
            } else if (fnameLower.indexOf("foto_") === 0) {
              file.moveTo(photoSub);
              movedPhotos++;
            } else if (
              fnameLower.indexOf("promo_") === 0 ||
              fnameLower.indexOf("master") === 0 ||
              mime.indexOf("image/") === 0
            ) {
              file.moveTo(mediaSub);
              movedMedia++;
            }
          }

          report.tenantsMigrated.push({
            tenantId: tenantId,
            bankName: bankName,
            movedLogos: movedLogos,
            movedMedia: movedMedia,
            movedPhotos: movedPhotos
          });
        } catch (errTenant) {
          report.errors.push(`Tenant ${tenantId} (${bankName}): ` + errTenant.toString());
        }
      }
    }

    // 4. Rapikan Sisa Folder Uji Coba NAKA_PASS_* di Root Drive yang Tidak Terdaftar di Master Sheet
    const rootFolders = DriveApp.getRootFolder().getFolders();
    while (rootFolders.hasNext()) {
      const f = rootFolders.next();
      const fName = f.getName();
      const fId = f.getId();
      if (fName.indexOf("NAKA_PASS_") === 0 && fId !== sysRoot.getId() && !activeFolderIds[fId]) {
        try {
          f.moveTo(archiveFolder);
          report.archivedUnusedFolders.push({ name: fName, id: fId });
        } catch (e) {
          report.errors.push(`Gagal arsip folder ${fName}: ` + e.toString());
        }
      }
    }

    Logger.log("MIGRASI SELESAI: " + JSON.stringify(report, null, 2));
    return { success: true, report: report };
  } catch (err) {
    Logger.log("ERROR MIGRASI: " + err.toString());
    return { success: false, error: err.toString(), report: report };
  }
}

/**
 * Helper Cek Parent File
 */
function isFileInFolder_(file, targetFolderId) {
  const parents = file.getParents();
  while (parents.hasNext()) {
    if (parents.next().getId() === targetFolderId) return true;
  }
  return false;
}

/**
 * Helper Cek Parent Folder
 */
function isFolderInFolder_(folder, targetFolderId) {
  const parents = folder.getParents();
  while (parents.hasNext()) {
    if (parents.next().getId() === targetFolderId) return true;
  }
  return false;
}
