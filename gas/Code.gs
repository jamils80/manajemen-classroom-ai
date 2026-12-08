// ============================================================================
// KONFIGURASI MASTER DATABASE (TERIKAT PADA SPREADSHEET MASTER ANDA)
// ============================================================================
const MASTER_SISWA_SPREADSHEET_ID = "1L7A2QlJFv5xYRQT0zb1mmTSzrXJ3MBU-Y0Jqjw1V76Q";
const TEMPLATE_SPREADSHEET_ID     = "1L7A2QlJFv5xYRQT0zb1mmTSzrXJ3MBU-Y0Jqjw1V76Q";

/**
 * Render Halaman Utama Web App
 */
function doGet(e) {
  var output = HtmlService.createHtmlOutputFromFile('Index');
  output.setTitle('Manajemen Google Classroom dengan AI - SMKN 1 Purwoasri');
  output.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  output.addMetaTag('viewport', 'width=device-width, initial-scale=1');
  return output;
}

// ============================================================================
// 1. SISTEM MULTI-GURU & PENDAFTARAN AKUN BELAJAR.ID
// ============================================================================

function getTeacherAccountStatus() {
  try {
    var userEmail = Session.getActiveUser().getEmail() || "";
    var userProps = PropertiesService.getUserProperties();
    var savedSheetId = userProps.getProperty('TEACHER_SPREADSHEET_ID') || "";
    var teacherName = userProps.getProperty('TEACHER_NAME') || "";
    var teacherNip = userProps.getProperty('TEACHER_NIP') || "";
    var teacherMapel = userProps.getProperty('TEACHER_MAPEL') || "";

    var isBelajarId = userEmail.toLowerCase().indexOf("belajar.id") !== -1;
    var sheetValid = false;
    var sheetUrl = "";

    if (savedSheetId) {
      try {
        var ss = SpreadsheetApp.openById(savedSheetId);
        sheetValid = true;
        sheetUrl = ss.getUrl();
      } catch (err) {
        sheetValid = false;
      }
    }

    return {
      success: true,
      email: userEmail,
      isBelajarId: isBelajarId,
      isRegistered: sheetValid,
      spreadsheetId: savedSheetId,
      spreadsheetUrl: sheetUrl,
      teacherName: teacherName,
      teacherNip: teacherNip,
      teacherMapel: teacherMapel
    };
  } catch (e) {
    return {
      success: false,
      message: "Gagal memeriksa status akun: " + e.message
    };
  }
}

/**
 * Mendaftarkan Guru baru (@belajar.id), menyalin Template Spreadsheet ke Drive Guru,
 * menyisipkan formula IMPORTRANGE pada sheet 'Siswa', dan mengotorisasi akses IMPORTRANGE secara otomatis.
 */
function registerTeacherAccount(payload) {
  try {
    var userEmail = Session.getActiveUser().getEmail() || "";
    if (!userEmail) {
      throw new Error("Email akun Google tidak terdeteksi. Pastikan Anda login menggunakan akun belajar.id.");
    }

    if (userEmail.toLowerCase().indexOf("belajar.id") === -1) {
      throw new Error("Pendaftaran khusus menggunakan akun belajar.id. Akun Anda saat ini: " + userEmail);
    }

    var namaGuru = (payload.namaGuru || "").trim();
    var nipGuru  = (payload.nipGuru || "-").trim();
    var mapelGuru = (payload.mapelGuru || "").trim();

    if (!namaGuru) {
      throw new Error("Nama Lengkap & Gelar Guru wajib diisi!");
    }

    // 1. Salin Template Spreadsheet ke Google Drive milik Guru yang bersangkutan
    var templateFile = DriveApp.getFileById(TEMPLATE_SPREADSHEET_ID);
    var newFileName = "Database Nilai & Presensi Classroom - " + namaGuru;
    var copiedFile = templateFile.makeCopy(newFileName);
    var newSpreadsheetId = copiedFile.getId();
    var newSs = SpreadsheetApp.openById(newSpreadsheetId);

    // 2. Pastikan tab 'Nilai' tersedia & bersih dari data lama template
    var sheetNilai = newSs.getSheetByName("Nilai");
    if (!sheetNilai) {
      sheetNilai = newSs.insertSheet("Nilai");
    } else {
      var maxR = sheetNilai.getMaxRows();
      if (maxR >= 10) {
        sheetNilai.getRange(10, 3, maxR - 9, 30).clearContent();
      }
    }

    try {
      sheetNilai.getRange("B3").setValue("Guru Pengampu: " + namaGuru + " (" + userEmail + ")");
      if (mapelGuru) sheetNilai.getRange("B4").setValue("Mata Pelajaran: " + mapelGuru);
    } catch (eHeader) {}

    // 3. Siapkan tab 'Siswa' dengan Formula IMPORTRANGE dari Master Data Siswa
    var sheetSiswa = newSs.getSheetByName("Siswa");
    if (!sheetSiswa) {
      sheetSiswa = newSs.insertSheet("Siswa");
    } else {
      sheetSiswa.clearContents();
    }

    var importFormula = '=IMPORTRANGE("' + MASTER_SISWA_SPREADSHEET_ID + '"; "Siswa!A1:Z500")';
    sheetSiswa.getRange("A1").setFormula(importFormula);

    // 4. Otorisasi otomatis izin IMPORTRANGE antar spreadsheet milik guru tersebut
    authorizeImportRangeAutomatically(newSpreadsheetId, MASTER_SISWA_SPREADSHEET_ID);

    // Simpan profil & ID Spreadsheet pribadi guru ke UserProperties
    var userProps = PropertiesService.getUserProperties();
    userProps.setProperty('TEACHER_SPREADSHEET_ID', newSpreadsheetId);
    userProps.setProperty('TEACHER_NAME', namaGuru);
    userProps.setProperty('TEACHER_NIP', nipGuru);
    userProps.setProperty('TEACHER_MAPEL', mapelGuru);

    SpreadsheetApp.flush();

    return {
      success: true,
      message: "Pendaftaran berhasil! Database pribadi Anda telah dibuat di Google Drive.",
      spreadsheetId: newSpreadsheetId,
      spreadsheetUrl: newSs.getUrl()
    };

  } catch (e) {
    return {
      success: false,
      message: e.message
    };
  }
}

/**
 * Mengaktifkan izin IMPORTRANGE secara otomatis tanpa perlu klik manual "Allow Access"
 */
function authorizeImportRangeAutomatically(targetSsId, sourceSsId) {
  try {
    var token = ScriptApp.getOAuthToken();
    var url = "https://docs.google.com/spreadsheets/d/" + encodeURIComponent(targetSsId) +
              "/externaldata/addimportrangepermissions?donorDocId=" + encodeURIComponent(sourceSsId);
    UrlFetchApp.fetch(url, {
      method: "post",
      headers: { Authorization: "Bearer " + token },
      muteHttpExceptions: true
    });
  } catch (e) {
    Logger.log("Auto-authorize IMPORTRANGE info: " + e.message);
  }
}

function getTeacherSpreadsheet() {
  var userProps = PropertiesService.getUserProperties();
  var ssId = userProps.getProperty('TEACHER_SPREADSHEET_ID');
  if (!ssId) {
    throw new Error("Anda belum terdaftar! Silakan lengkapi pendaftaran akun belajar.id terlebih dahulu.");
  }
  return SpreadsheetApp.openById(ssId);
}

// ============================================================================
// 2. KONFIGURASI GEMINI API KEY (PER USER GURU)
// ============================================================================

function saveGeminiApiKey(apiKey) {
  try {
    if (!apiKey) throw new Error("API Key tidak boleh kosong.");
    PropertiesService.getUserProperties().setProperty('GEMINI_API_KEY', apiKey.trim());
    return "Gemini API Key berhasil disimpan untuk akun Anda!";
  } catch (e) {
    throw new Error("Gagal menyimpan API Key: " + e.message);
  }
}

function getSavedGeminiApiKey() {
  try {
    return PropertiesService.getUserProperties().getProperty('GEMINI_API_KEY') || "";
  } catch (e) {
    return "";
  }
}

function verifyGeminiApiKey(apiKey) {
  if (!apiKey) return { success: false, message: "Key kosong" };
  try {
    var url = "https://generativelanguage.googleapis.com/v1beta/models?key=" + encodeURIComponent(apiKey.trim());
    var response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (response.getResponseCode() === 200) {
      return { success: true };
    } else {
      return { success: false, message: "Response code " + response.getResponseCode() };
    }
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ============================================================================
// 3. KOREKSI AI MULTIMODAL (TEKS, GAMBAR/FOTO BUKU, PDF, DOKUMEN)
// ============================================================================

function getSubmissionsList(courseId, courseworkId) {
  try {
    if (!courseId || !courseworkId) return [];

    var token = ScriptApp.getOAuthToken();
    var headers = { Authorization: "Bearer " + token };

    var studentsMap = {};
    try {
      var studentsList = Classroom.Courses.Students.list(courseId).students || [];
      studentsList.forEach(function(s) {
        if (s.profile) {
          studentsMap[s.userId] = s.profile.name ? s.profile.name.fullName : s.userId;
        }
      });
    } catch (e) {}

    var urlSub = "https://classroom.googleapis.com/v1/courses/" + encodeURIComponent(courseId) +
                 "/courseWork/" + encodeURIComponent(courseworkId) + "/studentSubmissions?pageSize=100";
    var resSub = UrlFetchApp.fetch(urlSub, { headers: headers, muteHttpExceptions: true });

    if (resSub.getResponseCode() !== 200) return [];

    var jsonSub = JSON.parse(resSub.getContentText());
    var submissions = jsonSub.studentSubmissions || [];

    var list = [];
    var counter = 1;

    submissions.forEach(function(sub) {
      var studentName = studentsMap[sub.userId] || ("Siswa ID: " + sub.userId);
      var attachmentsList = [];
      var primaryFileId = "";
      var primaryFileName = "Tanpa Lampiran";

      if (sub.assignmentSubmission && Array.isArray(sub.assignmentSubmission.attachments)) {
        sub.assignmentSubmission.attachments.forEach(function(att) {
          if (att.driveFile && att.driveFile.id) {
            attachmentsList.push({
              id: att.driveFile.id,
              title: att.driveFile.title || "File Drive"
            });
          } else if (att.link && att.link.url) {
            attachmentsList.push({
              id: "",
              title: "Link: " + att.link.url,
              url: att.link.url
            });
          }
        });
      }

      var shortAnswerText = "";
      if (sub.shortAnswerSubmission && sub.shortAnswerSubmission.answer) {
        shortAnswerText = sub.shortAnswerSubmission.answer;
      }

      if (attachmentsList.length > 0) {
        var firstDrive = attachmentsList.find(function(a) { return a.id !== ""; });
        if (firstDrive) {
          primaryFileId = firstDrive.id;
          primaryFileName = attachmentsList.length > 1
            ? firstDrive.title + " (+" + (attachmentsList.length - 1) + " file lainnya)"
            : firstDrive.title;
        } else {
          primaryFileName = attachmentsList[0].title;
        }
      } else if (shortAnswerText) {
        primaryFileName = "Jawaban Teks Langsung";
      }

      var existingGrade = null;
      if (sub.assignedGrade !== undefined && sub.assignedGrade !== null) {
        existingGrade = sub.assignedGrade;
      } else if (sub.draftGrade !== undefined && sub.draftGrade !== null) {
        existingGrade = sub.draftGrade;
      }

      list.push({
        no: counter++,
        studentId: sub.userId,
        studentName: studentName,
        submissionId: sub.id,
        fileId: primaryFileId,
        fileName: primaryFileName,
        attachments: attachmentsList,
        shortAnswerText: shortAnswerText,
        alreadyGraded: (existingGrade !== null),
        existingGrade: existingGrade !== null ? existingGrade : 0,
        submissionState: sub.state
      });
    });

    return list;
  } catch (err) {
    throw new Error("Gagal mengambil daftar siswa: " + err.message);
  }
}

function processSingleStudent(studentObj, soal, kunci, forceRegrade) {
  try {
    if (studentObj.alreadyGraded && !forceRegrade) {
      var stateText = (studentObj.submissionState === "RETURNED") ? "Sudah Dikembalikan" : "Draf Nilai di Classroom";
      return {
        no: studentObj.no,
        studentId: studentObj.studentId,
        studentName: studentObj.studentName,
        submissionId: studentObj.submissionId,
        fileId: studentObj.fileId,
        fileName: studentObj.fileName,
        alreadyGraded: true,
        analysis: "NILAI: " + studentObj.existingGrade + "\n" +
                  "STATUS: Sudah Dinilai di Classroom (" + stateText + ")\n" +
                  "EVALUASI: Siswa ini telah memiliki nilai sebelumnya di Classroom. Aktifkan 'Koreksi Ulang Semua' jika ingin mengevaluasi ulang.\n" +
                  "FEEDBACK: Nilai diambil langsung dari Google Classroom."
      };
    }

    var attachments = studentObj.attachments || [];
    if (attachments.length === 0 && studentObj.fileId) {
      attachments.push({ id: studentObj.fileId, title: studentObj.fileName });
    }

    var hasShortAnswer = studentObj.shortAnswerText && studentObj.shortAnswerText.trim() !== "";

    if (attachments.length === 0 && !hasShortAnswer) {
      return {
        no: studentObj.no,
        studentId: studentObj.studentId,
        studentName: studentObj.studentName,
        submissionId: studentObj.submissionId,
        fileId: "",
        fileName: "Tanpa File",
        alreadyGraded: false,
        analysis: "NILAI: 0\n" +
                  "STATUS: Tidak Ada Lampiran\n" +
                  "EVALUASI: Siswa menyerahkan tugas tanpa melampirkan file dokumen/gambar maupun jawaban teks.\n" +
                  "FEEDBACK: Harap unggah file bukti pekerjaan Anda sesuai instruksi tugas."
      };
    }

    var multimodalData = prepareStudentMultimodalParts(attachments, studentObj.shortAnswerText);
    var aiResult = callGeminiMultimodalEvaluation(multimodalData, soal, kunci);

    return {
      no: studentObj.no,
      studentId: studentObj.studentId,
      studentName: studentObj.studentName,
      submissionId: studentObj.submissionId,
      fileId: studentObj.fileId,
      fileName: studentObj.fileName,
      alreadyGraded: false,
      analysis: aiResult
    };

  } catch (err) {
    return {
      no: studentObj.no,
      studentId: studentObj.studentId,
      studentName: studentObj.studentName,
      submissionId: studentObj.submissionId,
      fileId: studentObj.fileId,
      fileName: studentObj.fileName,
      alreadyGraded: false,
      analysis: "NILAI: 0\n" +
                "STATUS: Error Sistem\n" +
                "EVALUASI: Gagal memproses lampiran: " + err.message + "\n" +
                "FEEDBACK: Perlu pemeriksaan manual oleh guru."
    };
  }
}

function prepareStudentMultimodalParts(attachments, shortAnswerText) {
  var parts = [];
  var textLogs = [];

  if (shortAnswerText && shortAnswerText.trim() !== "") {
    textLogs.push("=== JAWABAN TEKS LANGSUNG SISWA ===\n" + shortAnswerText.trim());
  }

  for (var i = 0; i < attachments.length; i++) {
    var att = attachments[i];

    if (!att.id) {
      if (att.url) textLogs.push("=== LAMPIRAN TAUTAN ===\nURL: " + att.url);
      continue;
    }

    try {
      var file = DriveApp.getFileById(att.id);
      var fileName = file.getName();
      var mimeType = file.getMimeType();
      var sizeMB = file.getSize() / (1024 * 1024);

      if (mimeType.indexOf("image/") === 0) {
        if (sizeMB <= 15) {
          var imgBlob = file.getBlob();
          var base64Img = Utilities.base64Encode(imgBlob.getBytes());
          textLogs.push("[Lampiran Gambar #" + (i + 1) + ": " + fileName + "]");
          parts.push({
            inlineData: {
              mimeType: mimeType,
              data: base64Img
            }
          });
        } else {
          textLogs.push("[Lampiran Gambar '" + fileName + "' terlalu besar (" + sizeMB.toFixed(1) + " MB)]");
        }
      } else if (mimeType === "application/pdf") {
        if (sizeMB <= 15) {
          var pdfBlob = file.getBlob();
          var base64Pdf = Utilities.base64Encode(pdfBlob.getBytes());
          textLogs.push("[Lampiran Dokumen PDF #" + (i + 1) + ": " + fileName + "]");
          parts.push({
            inlineData: {
              mimeType: "application/pdf",
              data: base64Pdf
            }
          });
        } else {
          var ocrFallback = extractTextFromDriveFile(att.id, fileName);
          textLogs.push("=== ISI FILE PDF: " + fileName + " ===\n" + ocrFallback);
        }
      } else if (mimeType === MimeType.GOOGLE_DOCS) {
        var docText = DocumentApp.openById(att.id).getBody().getText().trim();
        textLogs.push("=== ISI GOOGLE DOCS: " + fileName + " ===\n" + docText);
      } else if (mimeType === MimeType.GOOGLE_SHEETS) {
        var ssStudent = SpreadsheetApp.openById(att.id);
        var sheetText = "";
        ssStudent.getSheets().forEach(function(sh) {
          sheetText += "\n[Sheet: " + sh.getName() + "]\n";
          var vals = sh.getDataRange().getDisplayValues();
          vals.slice(0, 60).forEach(function(row) {
            sheetText += row.join(" | ") + "\n";
          });
        });
        textLogs.push("=== ISI GOOGLE SHEETS: " + fileName + " ===" + sheetText);
      } else if (mimeType.indexOf("text/") === 0 || /\.(txt|py|html|css|js|json|csv|sql|rsc|cfg|log)$/i.test(fileName)) {
        var rawCode = file.getBlob().getDataAsString();
        textLogs.push("=== ISI FILE TEKS/KODE: " + fileName + " ===\n" + rawCode);
      } else {
        var extracted = extractTextFromDriveFile(att.id, fileName);
        textLogs.push("=== ISI FILE: " + fileName + " ===\n" + extracted);
      }

    } catch (eFile) {
      textLogs.push("[Gagal membaca file '" + (att.title || att.id) + "': " + eFile.message + "]");
    }
  }

  return {
    combinedText: textLogs.join("\n\n").substring(0, 12000),
    mediaParts: parts
  };
}

function callGeminiMultimodalEvaluation(multimodalData, soalText, kunciText) {
  try {
    var apiKey = PropertiesService.getUserProperties().getProperty('GEMINI_API_KEY');
    if (!apiKey) {
      return "[ERROR] Gemini API Key belum disimpan! Silakan atur API Key pada panel konfigurasi di bagian atas.";
    }

    var instructionPrompt =
      "Anda adalah Guru Evaluator SMK yang teliti, objektif, dan adil dalam menilai tugas siswa.\n\n" +
      "DESKRIPSI / INSTRUKSI SOAL:\n" + (soalText || "-") + "\n\n" +
      "KUNCI JAWABAN / RUBRIK & BOBOT PENILAIAN:\n" + (kunciText || "-") + "\n\n" +
      "KETERANGAN LAMPIRAN JAWABAN SISWA:\n" + (multimodalData.combinedText || "Lihat lampiran gambar/dokumen terlampir.") + "\n\n" +
      "INSTRUKSI PENILAIAN:\n" +
      "1. Periksa seluruh isi teks maupun gambar/dokumen PDF yang dilampirkan siswa secara cermat.\n" +
      "2. Hitung skor berdasarkan bobot kriteria pada rubrik/kunci jawaban di atas (rentang angka bulat 0 - 100).\n" +
      "3. Jika siswa melampirkan foto praktikum/catatan, periksa kejelasan, kebenaran hasil/konfigurasi, dan kelengkapannya.\n" +
      "4. Tentukan STATUS berdasarkan nilai:\n" +
      "   - NILAI 80-100 -> STATUS: Sangat Sesuai\n" +
      "   - NILAI 60-79  -> STATUS: Cukup Sesuai\n" +
      "   - NILAI 0-59   -> STATUS: Tidak Sesuai\n\n" +
      "FORMAT OUTPUT WAJIB (PERSIS SEPERTI DI BAWAH INI TANPA TAMBAHAN MARKDOWN):\n" +
      "NILAI: [Angka bulat 0-100]\n" +
      "STATUS: [Sangat Sesuai / Cukup Sesuai / Tidak Sesuai]\n" +
      "EVALUASI: [Rincian poin penilaian yang terpenuhi dan kekurangan jawaban siswa dalam 1-2 kalimat jelas]\n" +
      "FEEDBACK: [Saran perbaikan singkat dan konstruktif untuk siswa dalam 1 kalimat]";

    var requestParts = [{ text: instructionPrompt }];
    if (multimodalData.mediaParts && multimodalData.mediaParts.length > 0) {
      multimodalData.mediaParts.forEach(function(mp) {
        requestParts.push(mp);
      });
    }

    var modelConfigs = [
      { endpoint: "v1beta", model: "gemini-2.5-flash" },
      { endpoint: "v1beta", model: "gemini-2.5-flash-lite" }
    ];

    var payload = {
      contents: [{ parts: requestParts }],
      generationConfig: {
        temperature: 0.15
      }
    };

    var options = {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };

    var lastError = "";

    for (var i = 0; i < modelConfigs.length; i++) {
      var cfg = modelConfigs[i];
      var url = "https://generativelanguage.googleapis.com/" + cfg.endpoint + "/models/" + cfg.model + ":generateContent?key=" + encodeURIComponent(apiKey.trim());

      for (var attempt = 1; attempt <= 2; attempt++) {
        var response = UrlFetchApp.fetch(url, options);
        var responseCode = response.getResponseCode();
        var jsonText = response.getContentText();
        var result = JSON.parse(jsonText);

        if (responseCode === 200 && result.candidates && result.candidates[0] && result.candidates[0].content) {
          return result.candidates[0].content.parts[0].text.trim();
        }

        if (result.error && result.error.message) {
          lastError = result.error.message;
        } else {
          lastError = "HTTP " + responseCode;
        }

        if (responseCode === 503 || responseCode === 429) {
          Utilities.sleep(1500);
        } else {
          break;
        }
      }
    }

    return "NILAI: 0\nSTATUS: Error API\nEVALUASI: Gagal terhubung ke Gemini AI (" + lastError + ")\nFEEDBACK: Periksa kuota API Key Gemini Anda.";

  } catch (e) {
    return "NILAI: 0\nSTATUS: Error Server\nEVALUASI: " + e.message + "\nFEEDBACK: Perlu pemeriksaan manual.";
  }
}

function extractTextFromDriveFile(fileId, fileName) {
  try {
    const file = DriveApp.getFileById(fileId);
    const fileSizeMB = file.getSize() / (1024 * 1024);
    const mimeType = file.getMimeType();

    if (mimeType === MimeType.GOOGLE_DOCS) {
      return DocumentApp.openById(fileId).getBody().getText().trim();
    }

    if (fileSizeMB > 35) {
      return "[CATATAN]: Ukuran file '" + fileName + "' (" + fileSizeMB.toFixed(1) + " MB) melebihi batas 35 MB.";
    }

    let extractedText = "";
    try {
      const blob = file.getBlob();
      const token = ScriptApp.getOAuthToken();
      const metadata = {
        name: "temp_ocr_" + fileId,
        mimeType: "application/vnd.google-apps.document"
      };

      const response = UrlFetchApp.fetch("https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=id", {
        method: "post",
        headers: { Authorization: "Bearer " + token },
        contentType: "multipart/related; boundary=baris_pemisah",
        payload: Utilities.newBlob(
          "--baris_pemisah\r\n" +
          "Content-Type: application/json; charset=UTF-8\r\n\r\n" +
          JSON.stringify(metadata) + "\r\n" +
          "--baris_pemisah\r\n" +
          "Content-Type: " + blob.getContentType() + "\r\n\r\n"
        ).getBytes().concat(blob.getBytes()).concat(Utilities.newBlob("\r\n--baris_pemisah--").getBytes()),
        muteHttpExceptions: true
      });

      if (response.getResponseCode() === 200) {
        const result = JSON.parse(response.getContentText());
        if (result.id) {
          const doc = DocumentApp.openById(result.id);
          extractedText = doc.getBody().getText();
          DriveApp.getFileById(result.id).setTrashed(true);
        }
      }
    } catch (errMethod1) {
      Logger.log("OCR Gagal: " + errMethod1.message);
    }

    return extractedText ? extractedText.trim() : "File '" + fileName + "' tidak memiliki teks yang dapat diekstrak.";
  } catch (e) {
    return "[ERROR] Gagal membaca file " + fileName + ": " + e.message;
  }
}

// ============================================================================
// 4. GENERATOR KUIS AI MULTI-TIPE (PG, PG KOMPLEKS >1 JAWABAN, B/S, URAIAN)
// ============================================================================

function generateQuizMultiTypeFromGemini(tpAtpText, counts) {
  try {
    var apiKey = PropertiesService.getUserProperties().getProperty('GEMINI_API_KEY') || getSavedGeminiApiKey();
    if (!apiKey || !apiKey.trim()) {
      return { success: false, message: "Gemini API Key belum disimpan atau kosong!" };
    }

    var jmlPG       = parseInt(counts.pg, 10) || 0;
    var jmlKompleks = parseInt(counts.kompleks, 10) || 0;
    var jmlBS       = parseInt(counts.bs, 10) || 0;
    var jmlEsai     = parseInt(counts.esai, 10) || 0;
    var totalSoal   = jmlPG + jmlKompleks + jmlBS + jmlEsai;

    if (totalSoal <= 0) {
      return { success: false, message: "Total jumlah soal minimal harus 1 soal!" };
    }

    var driveUrlMatch = tpAtpText.match(/https:\/\/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]+)/i);
    var detectedImageUrl = driveUrlMatch ? driveUrlMatch[0] : "";
    var promptClean = tpAtpText.replace(/[\r\n]+/g, " ");

    var rincianPrompt = [];
    if (jmlPG > 0) {
      rincianPrompt.push(
        "- " + jmlPG + " soal tipe \"PG\" (Pilihan Ganda Tunggal): 5 opsi [\"A. ...\", \"B. ...\", \"C. ...\", \"D. ...\", \"E. ...\"], dengan TEPAT 1 jawaban benar pada array \"jawaban\": [\"A. ...\"]."
      );
    }
    if (jmlKompleks > 0) {
      rincianPrompt.push(
        "- " + jmlKompleks + " soal tipe \"COMPLEX\" (Pilihan Ganda Kompleks Jawaban Lebih Dari Satu): 5 opsi pernyataan/pilihan [\"A. ...\", \"B. ...\", \"C. ...\", \"D. ...\", \"E. ...\"], dengan 2 atau 3 jawaban benar pada array \"jawaban\" (contoh: [\"A. ...\", \"C. ...\"])."
      );
    }
    if (jmlBS > 0) {
      rincianPrompt.push(
        "- " + jmlBS + " soal tipe \"TRUEFALSE\" (Pilihan Ganda Kompleks Benar/Salah): berisi pernyataan analitis terkait materi, opsi wajib [\"Benar\", \"Salah\"], dan array \"jawaban\" berisi [\"Benar\"] atau [\"Salah\"]."
      );
    }
    if (jmlEsai > 0) {
      rincianPrompt.push(
        "- " + jmlEsai + " soal tipe \"ESSAY\" (Uraian / Esai): pertanyaan analitis/HOTS, array \"pilihan\" dikosongkan [], dan array \"jawaban\" berisi 1 string kunci/rubrik jawaban ideal (contoh: [\"Kunci jawaban...\"])."
      );
    }

    var systemInstruction =
      "Buatkan total " + totalSoal + " soal kuis bermutu tinggi (HOTS & kontekstual) berdasarkan materi/TP berikut:\n" +
      promptClean + "\n\n" +
      "KOMPOSISI JUMLAH & BENTUK SOAL WAJIB:\n" +
      rincianPrompt.join("\n") + "\n\n" +
      "ATURAN FORMAT OUTPUT:\n" +
      "- KEMBALIKAN HANYA ARRAY JSON MURNI TANPA MARKDOWN (```json) ATAU TEKS PEMBUKA/PENUTUP.\n" +
      "- Struktur wajib tiap elemen JSON:\n" +
      "  {\"tipe\": \"PG|COMPLEX|TRUEFALSE|ESSAY\", \"soal\": \"...\", \"imageUrl\": \"\", \"pilihan\": [...], \"jawaban\": [...]}\n" +
      "- Jika materi menyertakan link gambar " + (detectedImageUrl || "tidak ada") + ", masukkan pada soal yang relevan di field imageUrl.";

    var modelConfigs = [
      { endpoint: "v1beta", model: "gemini-2.5-flash" },
      { endpoint: "v1beta", model: "gemini-2.5-flash-lite" }
    ];

    var payload = {
      contents: [{ parts: [{ text: systemInstruction }] }],
      generationConfig: { temperature: 0.25 }
    };

    var options = {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };

    var lastErrorMessage = "";

    for (var i = 0; i < modelConfigs.length; i++) {
      var cfg = modelConfigs[i];
      var url = "[https://generativelanguage.googleapis.com/](https://generativelanguage.googleapis.com/)" + cfg.endpoint + "/models/" + cfg.model + ":generateContent?key=" + encodeURIComponent(apiKey.trim());

      try {
        var response = UrlFetchApp.fetch(url, options);
        var responseCode = response.getResponseCode();
        var jsonText = response.getContentText();
        var result = JSON.parse(jsonText);

        if (responseCode === 200 && result.candidates && result.candidates[0] && result.candidates[0].content) {
          var rawText = result.candidates[0].content.parts[0].text;
          rawText = rawText.replace(/```json/gi, "").replace(/```/g, "").trim();

          var jsonMatch = rawText.match(/\[[\s\S]*\]/);
          if (jsonMatch) {
            var parsedData = JSON.parse(jsonMatch[0]);
            var formattedQuestions = parsedData.map(function(q) {
              var qTipe = (q.tipe || q.type || "PG").toUpperCase();
              var rawOpts = Array.isArray(q.pilihan) ? q.pilihan : (Array.isArray(q.options) ? q.options : []);
              var rawAns = q.jawaban || q.correctAnswer || [];
              var ansArray = Array.isArray(rawAns) ? rawAns : (rawAns ? [String(rawAns)] : []);

              if (qTipe === "TRUEFALSE" && rawOpts.length === 0) {
                rawOpts = ["Benar", "Salah"];
              }

              return {
                tipe: qTipe,
                question: q.soal || q.question || "",
                imageUrl: q.imageUrl || detectedImageUrl || "",
                options: rawOpts,
                correctAnswers: ansArray,
                selected: true
              };
            });

            return { success: true, data: formattedQuestions };
          }
        }

        if (result.error && result.error.message) {
          lastErrorMessage = result.error.message;
        } else {
          lastErrorMessage = "HTTP Response " + responseCode;
        }
      } catch (errFetch) {
        lastErrorMessage = errFetch.message;
      }
    }

    return { success: false, message: "Gagal terhubung ke Gemini AI: " + lastErrorMessage };

  } catch (e) {
    return { success: false, message: "Error Server: " + e.message };
  }
}

function createFormAndPublishToClassroom(payload) {
  try {
    var courseId = payload.courseId;
    var title = payload.title;
    var questions = payload.questions || [];

    if (!courseId || !title) {
      return { success: false, message: "Data kelas dan judul kuis tidak boleh kosong." };
    }
    if (questions.length === 0) {
      return { success: false, message: "Tidak ada soal yang dipilih!" };
    }

    var totalQuestions = questions.length;
    var basePoint = Math.floor(100 / totalQuestions);
    var remainder = 100 % totalQuestions;

    var form = FormApp.create(title);
    form.setIsQuiz(true);
    form.setRequireLogin(true);

    var studentNames = getStudentListByCourse(courseId);
    if (studentNames.length > 0) {
      var itemNama = form.addListItem();
      itemNama.setTitle("Nama Siswa")
              .setRequired(true)
              .setChoiceValues(studentNames);
    } else {
      var itemNamaText = form.addTextItem();
      itemNamaText.setTitle("Nama Siswa").setRequired(true);
    }

    questions.forEach(function(q, index) {
      var qTipe = (q.tipe || "PG").toUpperCase();
      var qText = q.question || q.soal || "";
      var options = q.options || q.pilihan || [];
      var ansList = Array.isArray(q.correctAnswers) ? q.correctAnswers : (q.correctAnswer ? [String(q.correctAnswer)] : []);
      var cleanAnsList = ansList.map(function(a) { return String(a).trim(); });

      if (q.imageUrl && q.imageUrl.trim() !== "") {
        var imgBlob = fetchImageBlob(q.imageUrl.trim());
        if (imgBlob) {
          try {
            form.addImageItem().setImage(imgBlob).setTitle("Gambar untuk Soal Nomor " + (index + 1));
          } catch (eImg) {}
        }
      }

      var currentPoint = basePoint + (index === totalQuestions - 1 ? remainder : 0);

      var checkOptionIsCorrect = function(optText) {
        var optClean = String(optText).trim();
        var optLetter = optClean.charAt(0).toUpperCase();
        return cleanAnsList.some(function(ans) {
          if (!ans) return false;
          if (optClean.toLowerCase() === ans.toLowerCase()) return true;
          if (ans.length === 1 && optLetter === ans.toUpperCase() && (optClean.charAt(1) === "." || optClean.charAt(1) === ")")) return true;
          if (optClean.toLowerCase().indexOf(ans.toLowerCase()) === 0) return true;
          return false;
        });
      };

      if (qTipe === "COMPLEX" && options.length > 0) {
        var itemCheck = form.addCheckboxItem();
        itemCheck.setTitle(qText + " (Pilih lebih dari satu jawaban yang benar)")
                 .setRequired(true);
        var choicesCheck = options.map(function(opt) {
          var optText = typeof opt === 'object' ? opt.text : String(opt);
          return itemCheck.createChoice(optText, checkOptionIsCorrect(optText));
        });
        itemCheck.setChoices(choicesCheck);
        itemCheck.setPoints(currentPoint);
      } else if ((qTipe === "PG" || qTipe === "TRUEFALSE") && options.length > 0) {
        var itemPG = form.addMultipleChoiceItem();
        itemPG.setTitle(qText).setRequired(true);
        var choicesPG = options.map(function(opt) {
          var optText = typeof opt === 'object' ? opt.text : String(opt);
          return itemPG.createChoice(optText, checkOptionIsCorrect(optText));
        });
        itemPG.setChoices(choicesPG);
        itemPG.setPoints(currentPoint);
      } else {
        var itemEssay = form.addParagraphTextItem();
        itemEssay.setTitle(qText).setRequired(true);
        if (cleanAnsList.length > 0) {
          itemEssay.setHelpText("Pedoman / Kunci Jawaban Guru: " + cleanAnsList.join("; "));
        }
        itemEssay.setPoints(currentPoint);
      }
    });

    var formUrl = form.getPublishedUrl();
    publishFormToClassroom(
      courseId,
      title,
      payload.description,
      formUrl,
      payload.topicName,
      payload.dueDate,
      payload.dueTime
    );

    return {
      success: true,
      message: "Berhasil membuat Google Form (" + totalQuestions + " soal campuran, Total Nilai: 100) dengan " + studentNames.length + " data siswa!",
      formUrl: formUrl
    };

  } catch (err) {
    return { success: false, message: "Gagal membuat Form: " + err.message };
  }
}

// ============================================================================
// 5. OPERASIONAL CLASSROOM, PRESENSI & REKAP NILAI (SPREADSHEET PRIBADI GURU)
// ============================================================================

function getCourses() {
  try {
    const response = Classroom.Courses.list({ teacherId: 'me', courseStates: ['ACTIVE'] });
    const courses = response.courses;
    return courses ? courses.map(c => ({ id: c.id, name: c.name, section: c.section || '' })) : [];
  } catch (e) {
    throw new Error("Gagal mengambil daftar kelas: " + e.message);
  }
}

function getClassroomTopics(courseId) {
  if (!courseId) return [];
  try {
    let response = Classroom.Courses.Topics.list(courseId);
    let topics = response.topic || [];
    return topics.map(t => t.name).filter(name => name && name.trim() !== "");
  } catch (e) {
    throw new Error("Gagal mengambil topik: " + e.message);
  }
}

function getCoursework(courseId) {
  try {
    if (!courseId) return [];
    var token = ScriptApp.getOAuthToken();
    var headers = { Authorization: "Bearer " + token };

    var topicsMap = {};
    var topicsUrl = "[https://classroom.googleapis.com/v1/courses/](https://classroom.googleapis.com/v1/courses/)" + encodeURIComponent(courseId) + "/topics?pageSize=100";
    var topicsRes = UrlFetchApp.fetch(topicsUrl, { headers: headers, muteHttpExceptions: true });

    if (topicsRes.getResponseCode() === 200) {
      var topicsJson = JSON.parse(topicsRes.getContentText());
      (topicsJson.topic || []).forEach(function(t) {
        if (t.topicId && t.name) topicsMap[String(t.topicId)] = String(t.name);
      });
    }

    var url = "[https://classroom.googleapis.com/v1/courses/](https://classroom.googleapis.com/v1/courses/)" + encodeURIComponent(courseId) + "/courseWork?pageSize=100";
    var res = UrlFetchApp.fetch(url, { headers: headers, muteHttpExceptions: true });

    if (res.getResponseCode() === 200) {
      var json = JSON.parse(res.getContentText());
      var works = json.courseWork || [];
      return works.map(function(w) {
        var tId = w.topicId ? String(w.topicId) : "";
        return {
          id: String(w.id),
          title: String(w.title || "Tugas Tanpa Judul"),
          description: w.description || "",
          topicId: tId,
          topicName: tId ? (topicsMap[tId] || "") : ""
        };
      });
    }
    return [];
  } catch (e) {
    Logger.log("Error getCoursework: " + e.message);
    return [];
  }
}

function createPresensiTask(courseId, mapel, tanggal, jam) {
  try {
    var title = "PRESENSI - " + mapel + " (" + tanggal + ")";
    var description = "Silakan isi presensi sebelum pukul " + jam + " WIB.\n\n" +
                      "📌 PETUNJUK PRESENSI:\n" +
                      "1. Bagi siswa HADIR: Langsung klik tombol 'Tandai Selesai' / 'Serahkan' (Turn In).\n" +
                      "2. Bagi siswa SAKIT / IZIN: Wajib mengunggah foto Surat Keterangan / Dokter terlebih dahulu, baru klik 'Serahkan'.";

    var dateTimeArray = tanggal.split("-");
    var timeArray = jam.split(":");
    var localDate = new Date(
      parseInt(dateTimeArray[0]), parseInt(dateTimeArray[1]) - 1, parseInt(dateTimeArray[2]),
      parseInt(timeArray[0]), parseInt(timeArray[1])
    );

    var coursework = {
      title: title,
      description: description,
      workType: "ASSIGNMENT",
      submissionModificationMode: "MODIFIABLE_UNTIL_TURNED_IN",
      state: "PUBLISHED",
      dueDate: { year: localDate.getUTCFullYear(), month: localDate.getUTCMonth() + 1, day: localDate.getUTCDate() },
      dueTime: { hours: localDate.getUTCHours(), minutes: localDate.getUTCMinutes() }
    };

    var createdWork = Classroom.Courses.CourseWork.create(coursework, courseId);

    var trigger = ScriptApp.newTrigger("eksekusiTutupPresensiOtomatis")
      .timeBased()
      .at(localDate)
      .create();

    PropertiesService.getScriptProperties().setProperty(
      'TRIGGER_' + trigger.getUniqueId(),
      JSON.stringify({ courseId: courseId, courseworkId: createdWork.id })
    );

    return "Berhasil menerbitkan Penugasan Presensi dengan Jam Sesuai (WIB)!";
  } catch (err) {
    throw new Error("Gagal menerbitkan presensi: " + err.message);
  }
}

function prosesTerbitPresensi(courseId, mapelName, tanggalString, jamTutupString) {
  return createPresensiTask(courseId, mapelName, tanggalString, jamTutupString);
}

function eksekusiTutupPresensiOtomatis(e) {
  if (!e || !e.triggerUid) return;
  var triggerId = e.triggerUid;
  var scriptProps = PropertiesService.getScriptProperties();
  var rawData = scriptProps.getProperty('TRIGGER_' + triggerId);

  if (rawData) {
    var data = JSON.parse(rawData);
    try {
      closeAndMovePresensi(data.courseId, data.courseworkId);
    } catch (err) {
      Logger.log("Gagal menutup otomatis: " + err.message);
    }
    scriptProps.deleteProperty('TRIGGER_' + triggerId);
  }

  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getUniqueId() === triggerId) ScriptApp.deleteTrigger(t);
  });
}

function closeAndMovePresensi(courseId, courseworkId, targetColLetter) {
  try {
    if (!courseId || !courseworkId) {
      return { success: false, message: "Pilih Kelas dan Penugasan Presensi terlebih dahulu!" };
    }

    var ss = getTeacherSpreadsheet();
    var sheets = ss.getSheets();
    var sheet = null;
    for (var s = 0; s < sheets.length; s++) {
      if (sheets[s].getName().trim().toLowerCase() === "nilai") {
        sheet = sheets[s];
        break;
      }
    }

    if (!sheet) {
      return { success: false, message: "Tab bernama 'Nilai' tidak ditemukan pada Spreadsheet pribadi Anda!" };
    }

    var cleanColStr = (targetColLetter || "C").toString().trim().toUpperCase();
    var targetColIndex = columnToNumber(cleanColStr);

    var courseWork = Classroom.Courses.CourseWork.get(courseId, courseworkId);
    var titlePresensi = courseWork.title || "";

    var displayTitle = "";
    var matchYmd = titlePresensi.match(/\d{4}-(\d{2})-(\d{2})/);
    var matchDm = titlePresensi.match(/\d{2}\/\d{2}/);

    if (matchYmd) {
      displayTitle = matchYmd[2] + "/" + matchYmd[1];
    } else if (matchDm) {
      displayTitle = matchDm[0];
    } else if (courseWork.dueDate) {
      displayTitle = ("0" + courseWork.dueDate.day).slice(-2) + "/" + ("0" + courseWork.dueDate.month).slice(-2);
    } else {
      var today = new Date();
      displayTitle = ("0" + today.getDate()).slice(-2) + "/" + ("0" + (today.getMonth() + 1)).slice(-2);
    }

    sheet.getRange(8, targetColIndex).setValue(displayTitle);

    var submissions = Classroom.Courses.CourseWork.StudentSubmissions.list(courseId, courseworkId, { pageSize: 100 }).studentSubmissions || [];
    var studentMap = {};
    try {
      var studentsList = Classroom.Courses.Students.list(courseId).students || [];
      studentsList.forEach(function(st) {
        if (st.profile && st.profile.name) studentMap[st.userId] = st.profile.name.fullName || "";
      });
    } catch (eSt) {}

    var rekapData = [];
    var classroomResults = {};
    var counter = 1;

    submissions.forEach(function(sub) {
      var studentName = studentMap[sub.userId] || sub.userId;
      var state = sub.state;
      var attachments = (sub.assignmentSubmission && sub.assignmentSubmission.attachments) ? sub.assignmentSubmission.attachments : [];
      var statusCode = "A";
      var statusText = "ALPHA / TIDAK HADIR";
      var lampiranUrl = "-";

      if (attachments.length > 0 && attachments[0].driveFile) {
        lampiranUrl = attachments[0].driveFile.alternateLink || ("[https://drive.google.com/file/d/](https://drive.google.com/file/d/)" + attachments[0].driveFile.id + "/view");
      }

      if ((state === "TURNED_IN" || state === "RETURNED") && !sub.late) {
        if (attachments.length > 0) {
          statusCode = "I";
          statusText = "SAKIT / IZIN";
        } else {
          statusCode = "H";
          statusText = "HADIR";
        }
      }

      var cleanName = cleanText(studentName).replace(/\s+/g, "");
      if (cleanName) classroomResults[cleanName] = statusCode;

      rekapData.push({
        no: counter++,
        studentName: studentName,
        status: statusText,
        code: statusCode,
        lampiran: lampiranUrl
      });
    });

    var nameValues = sheet.getRange("B10:B" + sheet.getMaxRows()).getValues();
    var outputValues = [];
    var totalSiswaSheet = 0;

    for (var n = 0; n < nameValues.length; n++) {
      if (nameValues[n][0].toString().trim() !== "") totalSiswaSheet = n + 1;
    }

    if (totalSiswaSheet === 0) {
      return { success: false, message: "Tidak ada nama siswa ditemukan di Kolom B mulai baris 10 pada Sheet Nilai Anda!" };
    }

    for (var i = 0; i < totalSiswaSheet; i++) {
      var rawSheetName = nameValues[i][0].toString().trim();
      var cleanSheetName = cleanText(rawSheetName).replace(/\s+/g, "");

      if (!cleanSheetName) {
        outputValues.push([""]);
        continue;
      }

      var matchedStatus = "A";
      var found = false;

      for (var clsName in classroomResults) {
        if (cleanSheetName === clsName || cleanSheetName.indexOf(clsName) !== -1 || clsName.indexOf(cleanSheetName) !== -1) {
          matchedStatus = classroomResults[clsName];
          found = true;
          break;
        }
      }

      if (!found && i < rekapData.length) {
        matchedStatus = rekapData[i].code;
      }

      outputValues.push([matchedStatus]);
    }

    sheet.getRange(10, targetColIndex, outputValues.length, 1).setValues(outputValues);
    SpreadsheetApp.flush();

    return {
      success: true,
      message: "Rekap presensi berhasil disimpan di Kolom " + cleanColStr + " (" + outputValues.length + " baris siswa)!",
      rekapData: rekapData
    };
  } catch (err) {
    return { success: false, message: "Gagal rekap ke Sheet: " + err.message };
  }
}

function returnGradeToClassroom(courseId, courseworkId, submissionId, grade, commentText) {
  try {
    const draftSubmission = {
      draftGrade: parseFloat(grade) || 0,
      assignedGrade: parseFloat(grade) || 0
    };

    Classroom.Courses.CourseWork.StudentSubmissions.patch(
      draftSubmission, courseId, courseworkId, submissionId, { updateMask: "draftGrade,assignedGrade" }
    );

    Classroom.Courses.CourseWork.StudentSubmissions.return({}, courseId, courseworkId, submissionId);
    return "Nilai " + grade + " berhasil dikembalikan ke siswa!";
  } catch (e) {
    throw new Error("Gagal mengembalikan nilai: " + e.message);
  }
}

function simpanNilaiSiswaToSheet(courseId, courseworkId, submissionId, grade, commentText, studentName, targetColLetter) {
  let classroomMsg = "";
  try {
    classroomMsg = returnGradeToClassroom(courseId, courseworkId, submissionId, grade, commentText);
  } catch (e) {
    classroomMsg = "Gagal kirim ke Classroom: " + e.message;
  }

  try {
    var ss = getTeacherSpreadsheet();
    var sheet = ss.getSheetByName("Nilai");
    if (!sheet) throw new Error("Sheet 'Nilai' tidak ditemukan!");

    var cleanCol = (targetColLetter || "W").toString().trim().toUpperCase();
    var targetColIndex = columnToNumber(cleanCol);

    var lastRow = sheet.getLastRow();
    if (lastRow < 10) lastRow = 10;

    var nameRange = sheet.getRange(10, 2, lastRow - 9, 1).getValues();
    var cleanInputName = cleanText(studentName);
    var targetRow = -1;
    var bestScore = 0;

    for (var i = 0; i < nameRange.length; i++) {
      var cleanSheetName = cleanText(nameRange[i][0].toString());
      if (!cleanSheetName) continue;

      if (cleanSheetName === cleanInputName || cleanSheetName.indexOf(cleanInputName) !== -1 || cleanInputName.indexOf(cleanSheetName) !== -1) {
        targetRow = 10 + i;
        break;
      }

      var score = getSimilarity(cleanSheetName, cleanInputName);
      if (score > bestScore && score >= 0.70) {
        bestScore = score;
        targetRow = 10 + i;
      }
    }

    if (targetRow === -1) {
      throw new Error("Nama '" + studentName + "' tidak ditemukan di Kolom B Sheet Nilai Anda.");
    }

    var gradeValue = parseFloat(grade) || 0;
    sheet.getRange(targetRow, targetColIndex).setValue(gradeValue);
    SpreadsheetApp.flush();

    return "Nilai " + gradeValue + " berhasil dikirim ke Classroom & dicatat di Sheet Nilai (" + cleanCol + targetRow + ")!";
  } catch (err) {
    return classroomMsg + " (Catatan Sheet: " + err.message + ")";
  }
}

function simpanSemuaNilaiToSheet(courseId, courseworkId, dataNilaiArray, targetColLetter) {
  try {
    var ss = getTeacherSpreadsheet();
    var sheet = ss.getSheetByName("Nilai");
    if (!sheet) throw new Error("Tab 'Nilai' tidak ditemukan di Spreadsheet Anda!");

    var cleanCol = (targetColLetter || "W").toString().trim().toUpperCase();
    var targetColIndex = columnToNumber(cleanCol);

    var lastRow = sheet.getLastRow();
    if (lastRow < 10) lastRow = 10;

    var sheetNamesRange = sheet.getRange(10, 2, lastRow - 9, 1).getValues();
    var outputValues = [];
    var countSuccess = 0;

    for (var i = 0; i < sheetNamesRange.length; i++) {
      var cleanSheetName = cleanText(sheetNamesRange[i][0].toString());
      if (!cleanSheetName) {
        outputValues.push([""]);
        continue;
      }

      var matchedGrade = "";
      var bestScore = 0;

      for (var j = 0; j < dataNilaiArray.length; j++) {
        var item = dataNilaiArray[j];
        if (item.grade === "" || item.grade === null || item.grade === undefined) continue;

        var cleanInputName = cleanText(item.studentName);
        if (cleanSheetName === cleanInputName || cleanSheetName.indexOf(cleanInputName) !== -1 || cleanInputName.indexOf(cleanSheetName) !== -1) {
          matchedGrade = parseFloat(item.grade) || 0;
          countSuccess++;
          break;
        }

        var score = getSimilarity(cleanSheetName, cleanInputName);
        if (score > bestScore && score >= 0.70) {
          bestScore = score;
          matchedGrade = parseFloat(item.grade) || 0;
          countSuccess++;
        }
      }

      outputValues.push([matchedGrade]);
    }

    sheet.getRange(10, targetColIndex, outputValues.length, 1).setValues(outputValues);
    SpreadsheetApp.flush();

    return {
      success: true,
      message: "Berhasil menyimpan " + countSuccess + " nilai siswa ke Kolom " + cleanCol + " di Sheet Nilai pribadi Anda!"
    };
  } catch (err) {
    return { success: false, message: "Gagal menyimpan ke Sheet: " + err.message };
  }
}

function kirimSemuaNilaiToClassroom(courseId, courseworkId, dataKirimSiswa, targetCol) {
  try {
    let successCount = 0;
    dataKirimSiswa.forEach(function(item) {
      if (item.submissionId) {
        let studentSubmission = {
          draftGrade: Number(item.grade),
          assignedGrade: Number(item.grade)
        };
        Classroom.Courses.CourseWork.StudentSubmissions.patch(
          studentSubmission, courseId, courseworkId, item.submissionId, { updateMask: 'draftGrade,assignedGrade' }
        );
        Classroom.Courses.CourseWork.StudentSubmissions.return({}, courseId, courseworkId, item.submissionId);
        successCount++;
      }
    });

    simpanSemuaNilaiToSheet(courseId, courseworkId, dataKirimSiswa, targetCol);

    return {
      success: true,
      message: "Berhasil mengembalikan nilai " + successCount + " siswa ke Classroom & memperbarui Sheet Nilai Anda!"
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getStudentListByCourse(courseId) {
  var studentNames = [];
  try {
    var ss = getTeacherSpreadsheet();
    var sheet = ss.getSheetByName("Siswa");

    if (sheet) {
      var className = "";
      try {
        var token = ScriptApp.getOAuthToken();
        var resCourse = UrlFetchApp.fetch("[https://classroom.googleapis.com/v1/courses/](https://classroom.googleapis.com/v1/courses/)" + encodeURIComponent(courseId), {
          headers: { Authorization: "Bearer " + token },
          muteHttpExceptions: true
        });
        if (resCourse.getResponseCode() === 200) {
          className = (JSON.parse(resCourse.getContentText()).name || "").trim().toLowerCase();
        }
      } catch (eC) {}

      var data = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        var cellKelas = String(data[i][2] || "").trim().toLowerCase();
        var cellNama = String(data[i][3] || "").trim();

        if (cellNama !== "") {
          if (!className || cellKelas === className || className.indexOf(cellKelas) !== -1 || cellKelas.indexOf(className) !== -1) {
            studentNames.push(cellNama);
          }
        }
      }
    }
  } catch (eSheet) {}

  if (studentNames.length === 0) {
    try {
      var tokenApi = ScriptApp.getOAuthToken();
      var url = "[https://classroom.googleapis.com/v1/courses/](https://classroom.googleapis.com/v1/courses/)" + encodeURIComponent(courseId) + "/students?pageSize=100";
      var res = UrlFetchApp.fetch(url, { headers: { Authorization: "Bearer " + tokenApi }, muteHttpExceptions: true });
      if (res.getResponseCode() === 200) {
        var json = JSON.parse(res.getContentText());
        (json.students || []).forEach(function(s) {
          studentNames.push((s.profile && s.profile.name) ? s.profile.name.fullName : s.userId);
        });
      }
    } catch (eApi) {}
  }

  studentNames.sort();
  return studentNames;
}

function imporNilaiLangsungDariForm(formUrl, targetColLetter) {
  try {
    if (!formUrl || formUrl.trim() === "") {
      return { success: false, message: "Link/URL Google Form tidak boleh kosong!" };
    }

    var form = FormApp.openByUrl(formUrl.trim());
    var responses = form.getResponses();
    if (responses.length === 0) {
      return { success: false, message: "Belum ada siswa yang mengerjakan / mengisi Google Form ini." };
    }

    var formGrades = {};
    responses.forEach(function(response) {
      var itemResponses = response.getItemResponses();
      var studentName = "";
      var score = 0;

      itemResponses.forEach(function(itemResp) {
        var title = itemResp.getItem().getTitle().toLowerCase();
        if (title.indexOf("nama") !== -1 || title.indexOf("siswa") !== -1) {
          studentName = itemResp.getResponse();
        }
      });

      response.getGradableItemResponses().forEach(function(gItem) {
        if (gItem.getScore() !== null) score += gItem.getScore();
      });

      if (studentName) formGrades[cleanText(studentName)] = Math.round(score);
    });

    var ss = getTeacherSpreadsheet();
    var sheet = ss.getSheetByName("Nilai");
    if (!sheet) return { success: false, message: "Tab 'Nilai' tidak ditemukan!" };

    var cleanCol = (targetColLetter || "W").toString().trim().toUpperCase();
    var targetColIndex = columnToNumber(cleanCol);
    var lastRow = Math.max(sheet.getLastRow(), 10);

    var sheetNamesRange = sheet.getRange(10, 2, lastRow - 9, 1).getValues();
    var outputValues = [];
    var countSuccess = 0;

    for (var i = 0; i < sheetNamesRange.length; i++) {
      var cleanSheetName = cleanText(sheetNamesRange[i][0].toString());
      if (!cleanSheetName) {
        outputValues.push([""]);
        continue;
      }

      var matchedGrade = "";
      var bestScore = 0;
      for (var fName in formGrades) {
        if (cleanSheetName === fName || cleanSheetName.indexOf(fName) !== -1 || fName.indexOf(cleanSheetName) !== -1) {
          matchedGrade = formGrades[fName];
          countSuccess++;
          break;
        }
        var simScore = getSimilarity(cleanSheetName, fName);
        if (simScore > bestScore && simScore >= 0.70) {
          bestScore = simScore;
          matchedGrade = formGrades[fName];
          countSuccess++;
        }
      }
      outputValues.push([matchedGrade]);
    }

    sheet.getRange(10, targetColIndex, outputValues.length, 1).setValues(outputValues);
    return {
      success: true,
      message: "Berhasil mengimpor " + countSuccess + " nilai langsung dari Google Form ke Kolom " + cleanCol + "!"
    };
  } catch (err) {
    return { success: false, message: "Gagal membaca Google Form: " + err.message };
  }
}

function imporNilaiDariClassroom(courseId, courseworkId, targetColLetter) {
  try {
    if (!courseId || !courseworkId) {
      return { success: false, message: "Pilih Kelas dan Judul Tugas terlebih dahulu!" };
    }

    var ss = getTeacherSpreadsheet();
    var sheet = ss.getSheetByName("Nilai");
    if (!sheet) return { success: false, message: "Tab 'Nilai' tidak ditemukan!" };

    var cleanCol = (targetColLetter || "W").toString().trim().toUpperCase();
    var targetColIndex = columnToNumber(cleanCol);

    var submissions = Classroom.Courses.CourseWork.StudentSubmissions.list(courseId, courseworkId, { pageSize: 100 }).studentSubmissions || [];
    if (submissions.length === 0) {
      return { success: false, message: "Tidak ada data nilai siswa di tugas Classroom ini." };
    }

    var studentsList = Classroom.Courses.Students.list(courseId).students || [];
    var studentMap = {};
    studentsList.forEach(function(s) { studentMap[s.userId] = s.profile.name.fullName; });

    var classroomGrades = {};
    submissions.forEach(function(sub) {
      var studentName = studentMap[sub.userId] || "";
      if (studentName) {
        var gradeVal = sub.assignedGrade !== undefined ? sub.assignedGrade : (sub.draftGrade !== undefined ? sub.draftGrade : "");
        if (gradeVal !== "") classroomGrades[cleanText(studentName)] = parseFloat(gradeVal);
      }
    });

    var lastRow = Math.max(sheet.getLastRow(), 10);
    var sheetNamesRange = sheet.getRange(10, 2, lastRow - 9, 1).getValues();
    var outputValues = [];
    var countSuccess = 0;

    for (var i = 0; i < sheetNamesRange.length; i++) {
      var cleanSheetName = cleanText(sheetNamesRange[i][0].toString());
      if (!cleanSheetName) {
        outputValues.push([""]);
        continue;
      }

      var matchedGrade = "";
      var bestScore = 0;
      for (var clsName in classroomGrades) {
        if (cleanSheetName === clsName || cleanSheetName.indexOf(clsName) !== -1 || clsName.indexOf(cleanSheetName) !== -1) {
          matchedGrade = classroomGrades[clsName];
          countSuccess++;
          break;
        }
        var score = getSimilarity(cleanSheetName, clsName);
        if (score > bestScore && score >= 0.70) {
          bestScore = score;
          matchedGrade = classroomGrades[clsName];
          countSuccess++;
        }
      }
      outputValues.push([matchedGrade]);
    }

    sheet.getRange(10, targetColIndex, outputValues.length, 1).setValues(outputValues);
    return {
      success: true,
      message: "Berhasil mengambil " + countSuccess + " nilai dari Classroom ke Kolom " + cleanCol + "!"
    };
  } catch (err) {
    return { success: false, message: "Gagal impor nilai: " + err.message };
  }
}

function createNewCoursework(payload) {
  try {
    let topicId = null;
    if (payload.topicName && payload.topicName.trim() !== "") {
      topicId = getOrCreateTopicId(payload.courseId, payload.topicName.trim());
    }

    let materials = [];
    if (payload.attachmentType === 'FILE' && payload.fileData) {
      let blob = Utilities.newBlob(
        Utilities.base64Decode(payload.fileData.base64),
        payload.fileData.mimeType,
        payload.fileData.fileName
      );
      let driveFile = DriveApp.createFile(blob);
      driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      materials.push({
        driveFile: { driveFile: { id: driveFile.getId(), title: driveFile.getName() }, shareMode: 'VIEW' }
      });
    } else if (payload.attachmentType === 'LINK' && payload.linkUrl) {
      let url = payload.linkUrl.trim();
      let driveMatch = url.match(/[-\w]{25,}/);
      if (url.includes('drive.google.com') && driveMatch) {
        materials.push({ driveFile: { driveFile: { id: driveMatch[0] }, shareMode: 'VIEW' } });
      } else if (url.includes('youtube.com') || url.includes('youtu.be')) {
        materials.push({ youtubeVideo: { id: extractYouTubeId(url), title: payload.title } });
      } else {
        materials.push({ link: { url: url, title: payload.title } });
      }
    }

    if (payload.postType === 'MATERIAL') {
      let materialObj = { title: payload.title, description: payload.description, state: 'PUBLISHED' };
      if (topicId) materialObj.topicId = topicId;
      if (materials.length > 0) materialObj.materials = materials;
      Classroom.Courses.CourseworkMaterials.create(materialObj, payload.courseId);
      return { success: true, message: "Materi '" + payload.title + "' berhasil diterbitkan!" };
    }

    let courseworkType = payload.postType === 'QUESTION' ? 'SHORT_ANSWER_QUESTION' : 'ASSIGNMENT';
    let courseworkObj = {
      title: payload.title,
      description: payload.description,
      workType: courseworkType,
      state: 'PUBLISHED',
      maxPoints: Number(payload.maxPoints) || 100
    };
    if (topicId) courseworkObj.topicId = topicId;
    if (materials.length > 0) courseworkObj.materials = materials;

    if (payload.dueDate) {
      let dParts = payload.dueDate.split('-');
      courseworkObj.dueDate = { year: parseInt(dParts[0]), month: parseInt(dParts[1]), day: parseInt(dParts[2]) };
      if (payload.dueTime) {
        let tParts = payload.dueTime.split(':');
        courseworkObj.dueTime = { hours: parseInt(tParts[0]), minutes: parseInt(tParts[1]) };
      }
    }

    Classroom.Courses.CourseWork.create(courseworkObj, payload.courseId);
    return { success: true, message: "Postingan (" + payload.postType + ") '" + payload.title + "' berhasil diterbitkan!" };
  } catch (err) {
    return { success: false, message: "Gagal menerbitkan: " + err.message };
  }
}

function postAnnouncementToClassroom(payload) {
  try {
    if (!payload.courseId || !payload.text) {
      return { success: false, message: "Kelas dan Isi Pengumuman wajib diisi!" };
    }

    var announcementObj = { text: payload.text, state: "PUBLISHED" };
    var materials = [];

    if (payload.attachmentType === "LINK" && payload.linkUrl) {
      materials.push({ link: { url: payload.linkUrl, title: "Tautan Forum" } });
    }

    if (payload.attachmentType === "FILE" && payload.fileData) {
      var folderName = "Classroom_Forum_Attachments";
      var folders = DriveApp.getFoldersByName(folderName);
      var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

      var decodedData = Utilities.base64Decode(payload.fileData.base64);
      var blob = Utilities.newBlob(decodedData, payload.fileData.mimeType, payload.fileData.fileName);
      var driveFile = folder.createFile(blob);
      driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

      materials.push({
        driveFile: { driveFile: { id: driveFile.getId(), title: driveFile.getName() }, shareMode: "VIEW" }
      });
    }

    if (materials.length > 0) announcementObj.materials = materials;
    var createdPost = Classroom.Courses.Announcements.create(announcementObj, payload.courseId);

    return {
      success: true,
      message: "Berhasil memposting pengumuman ke Forum Classroom!",
      postUrl: createdPost.alternateLink
    };
  } catch (err) {
    return { success: false, message: "Gagal memposting ke Forum: " + err.message };
  }
}

function publishFormToClassroom(courseId, title, description, formUrl, topicName, dueDate, dueTime) {
  try {
    var token = ScriptApp.getOAuthToken();
    var headers = { "Authorization": "Bearer " + token, "Content-Type": "application/json" };

    var postData = {
      title: title,
      description: description || "Silakan kerjakan kuis evaluasi berikut melalui tautan Google Form yang tersedia.",
      workType: "ASSIGNMENT",
      state: "PUBLISHED",
      materials: [{ link: { url: formUrl, title: title } }]
    };

    if (dueDate) {
      var parts = dueDate.split("-");
      if (parts.length === 3) {
        postData.dueDate = { year: parseInt(parts[0], 10), month: parseInt(parts[1], 10), day: parseInt(parts[2], 10) };
      }
    }
    if (dueTime) {
      var tParts = dueTime.split(":");
      if (tParts.length >= 2) {
        postData.dueTime = { hours: parseInt(tParts[0], 10), minutes: parseInt(tParts[1], 10) };
      }
    }
    if (topicName && topicName.trim() !== "") {
      postData.topicId = getOrCreateTopicId(courseId, topicName);
    }

    var url = "[https://classroom.googleapis.com/v1/courses/](https://classroom.googleapis.com/v1/courses/)" + encodeURIComponent(courseId) + "/courseWork";
    var response = UrlFetchApp.fetch(url, { method: "post", headers: headers, payload: JSON.stringify(postData), muteHttpExceptions: true });
    return { success: (response.getResponseCode() === 200 || response.getResponseCode() === 201) };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function getOrCreateTopicId(courseId, topicName) {
  try {
    var token = ScriptApp.getOAuthToken();
    var headers = { "Authorization": "Bearer " + token };
    var getUrl = "[https://classroom.googleapis.com/v1/courses/](https://classroom.googleapis.com/v1/courses/)" + encodeURIComponent(courseId) + "/topics";
    var resGet = UrlFetchApp.fetch(getUrl, { headers: headers, muteHttpExceptions: true });

    if (resGet.getResponseCode() === 200) {
      var topics = JSON.parse(resGet.getContentText()).topic || [];
      for (var i = 0; i < topics.length; i++) {
        if (topics[i].name && topics[i].name.toLowerCase() === topicName.toLowerCase()) return topics[i].topicId;
      }
    }

    var resPost = UrlFetchApp.fetch(getUrl, {
      method: "post",
      headers: { "Authorization": "Bearer " + token, "Content-Type": "application/json" },
      payload: JSON.stringify({ name: topicName }),
      muteHttpExceptions: true
    });
    if (resPost.getResponseCode() === 200 || resPost.getResponseCode() === 201) {
      return JSON.parse(resPost.getContentText()).topicId;
    }
  } catch (e) {}
  return null;
}

function fetchImageBlob(imageUrl) {
  try {
    if (!imageUrl) return null;
    if (!imageUrl.startsWith('http')) return DriveApp.getFileById(imageUrl).getBlob();
    let driveMatch = imageUrl.match(/[-\w]{25,}/);
    if (imageUrl.includes('drive.google.com') && driveMatch) return DriveApp.getFileById(driveMatch[0]).getBlob();
    let response = UrlFetchApp.fetch(imageUrl, { muteHttpExceptions: true });
    if (response.getResponseCode() === 200) return response.getBlob();
  } catch (e) {}
  return null;
}

function extractYouTubeId(url) {
  let regExp = /^.*(youtu.be\/|v\/|u\/\w\/|embed\/|watch\?v=|\&v=)([^#\&\?]*).*/;
  let match = url.match(regExp);
  return (match && match[2].length == 11) ? match[2] : url;
}

function cleanText(text) {
  if (!text) return "";
  return text.toString().toLowerCase().replace(/[^a-z0-9\s]/g, "").replace(/\s+/g, " ").trim();
}

function getSimilarity(s1, s2) {
  var longer = s1.length < s2.length ? s2 : s1;
  var shorter = s1.length < s2.length ? s1 : s2;
  var longerLength = longer.length;
  if (longerLength === 0) return 1.0;
  var costs = [];
  for (var i = 0; i <= s1.length; i++) {
    var lastValue = i;
    for (var j = 0; j <= s2.length; j++) {
      if (i === 0) costs[j] = j;
      else if (j > 0) {
        var newValue = costs[j - 1];
        if (s1.charAt(i - 1) !== s2.charAt(j - 1)) newValue = Math.min(Math.min(newValue, lastValue), costs[j]) + 1;
        costs[j - 1] = lastValue;
        lastValue = newValue;
      }
    }
    if (i > 0) costs[s2.length] = lastValue;
  }
  return (longerLength - costs[s2.length]) / parseFloat(longerLength);
}

function columnToNumber(col) {
  var base = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', i, j, result = 0;
  for (i = 0, j = col.length - 1; i < col.length; i++, j--) {
    result += Math.pow(26, j) * (base.indexOf(col[i]) + 1);
  }
  return result;
}
