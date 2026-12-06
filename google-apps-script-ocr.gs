/**
 * ============================================================================
 * Bulk Poster Generator — Free Google Drive Khmer OCR Auto-Bridge (Zero API Key)
 * ============================================================================
 * វិធីដំឡើង (ចំណាយពេល ២ នាទី — ធ្វើតែម្ដងគត់)៖
 *   1. បើក https://script.google.com → ចុច "New project"
 *   2. លុបកូដចាស់ទាំងអស់ចោល រួច Paste កូដនេះចូល → ចុច Ctrl+S
 *   3. នៅរបារខាងឆ្វេង ចុច "Services (+)" → រើស "Drive API" → ចុច "Add"
 *   4. ចុច "Deploy" → "New deployment" → រើស "Web app"
 *      - Execute as: Me
 *      - Who has access: Anyone
 *      → ចុច "Deploy" → Authorize គណនី Google របស់អ្នក → Copy Web app URL
 *   5. យក Web app URL មកបិទភ្ជាប់ក្នុង Bulk Poster Generator → "⚡ Auto OCR"
 * ============================================================================
 */

function doGet(e) {
  var driveReady = (typeof Drive !== 'undefined') &&
    Drive.Files &&
    (typeof Drive.Files.create === 'function' || typeof Drive.Files.insert === 'function');

  return jsonResponse({
    ok: true,
    service: 'bulk-poster-khmer-ocr',
    version: '1.0.0',
    driveReady: driveReady,
    driveApiVersion: driveReady ? (typeof Drive.Files.create === 'function' ? 'v3' : 'v2') : 'none'
  });
}

function doPost(e) {
  var tempFileId = null;
  try {
    if (typeof Drive === 'undefined' || !Drive.Files) {
      return jsonResponse({
        ok: false,
        error: 'មិនទាន់បានបើក Drive API ទេ! សូមចូល Google Apps Script → ចុច Services (+) → ជ្រើស Drive API → ចុច Add រួច Deploy ម្ដងទៀត។'
      });
    }

    var rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '';
    if (!rawBody) {
      return jsonResponse({ ok: false, error: 'គ្មានទិន្នន័យបញ្ជូនមកទេ (Empty request body)។' });
    }

    var payload = JSON.parse(rawBody);
    var base64Data = payload.base64 || '';
    var mimeType = payload.mimeType || 'image/jpeg';
    var fileName = payload.fileName || 'page_ocr.jpg';
    var ocrLang = payload.ocrLanguage || 'km';

    if (!base64Data) {
      return jsonResponse({ ok: false, error: 'គ្មានទិន្នន័យរូបភាព/PDF ទេ (Missing base64 data)។' });
    }

    // Strip optional data URL prefix if present
    var commaIdx = base64Data.indexOf(',');
    if (commaIdx !== -1 && base64Data.indexOf('data:') === 0) {
      base64Data = base64Data.substring(commaIdx + 1);
    }

    var bytes = Utilities.base64Decode(base64Data);
    var blob = Utilities.newBlob(bytes, mimeType, fileName);

    var created = null;
    if (typeof Drive.Files.create === 'function') {
      // Google Drive API v3 (default in modern Apps Script)
      created = Drive.Files.create(
        {
          name: 'bpg_ocr_temp_' + new Date().getTime(),
          mimeType: 'application/vnd.google-apps.document'
        },
        blob,
        { ocrLanguage: ocrLang }
      );
    } else if (typeof Drive.Files.insert === 'function') {
      // Google Drive API v2 fallback
      created = Drive.Files.insert(
        {
          title: 'bpg_ocr_temp_' + new Date().getTime(),
          mimeType: 'application/vnd.google-apps.document'
        },
        blob,
        { ocr: true, ocrLanguage: ocrLang }
      );
    } else {
      return jsonResponse({
        ok: false,
        error: 'Drive API មិនត្រឹមត្រូវ — សូមបើក Drive API ក្នុង Services (+)។'
      });
    }

    tempFileId = created && created.id ? created.id : null;
    if (!tempFileId) {
      return jsonResponse({ ok: false, error: 'Google Drive មិនអាចបង្កើតឯកសារ OCR បានទេ។' });
    }

    var doc = DocumentApp.openById(tempFileId);
    var body = doc.getBody();
    var tableRows = [];
    var textLines = [];

    var numChildren = body.getNumChildren();
    for (var i = 0; i < numChildren; i++) {
      var child = body.getChild(i);
      var type = child.getType();

      if (type === DocumentApp.ElementType.TABLE) {
        var table = child.asTable();
        var numRows = table.getNumRows();
        for (var r = 0; r < numRows; r++) {
          var tr = table.getRow(r);
          var numCells = tr.getNumCells();
          var rowVals = [];
          for (var c = 0; c < numCells; c++) {
            var cellText = tr.getCell(c).getText().replace(/\s+/g, ' ').trim();
            rowVals.push(cellText);
          }
          if (rowVals.some(function (v) { return v.length > 0; })) {
            tableRows.push(rowVals);
          }
        }
      } else if (type === DocumentApp.ElementType.PARAGRAPH) {
        var pText = child.asParagraph().getText();
        pushCleanLines(textLines, pText);
      } else if (type === DocumentApp.ElementType.LIST_ITEM) {
        var lText = child.asListItem().getText();
        pushCleanLines(textLines, lText);
      }
    }

    var fullText = body.getText() || '';

    return jsonResponse({
      ok: true,
      engine: 'google-drive-ocr',
      tableRows: tableRows,
      textLines: textLines,
      fullText: fullText
    });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: (err && err.message) ? err.message : String(err)
    });
  } finally {
    // Always delete temporary OCR document from Google Drive so Drive stays clean
    if (tempFileId) {
      try {
        if (typeof Drive !== 'undefined' && Drive.Files) {
          if (typeof Drive.Files.remove === 'function') {
            Drive.Files.remove(tempFileId);
          } else if (typeof Drive.Files.delete === 'function') {
            Drive.Files.delete(tempFileId);
          } else {
            DriveApp.getFileById(tempFileId).setTrashed(true);
          }
        } else {
          DriveApp.getFileById(tempFileId).setTrashed(true);
        }
      } catch (cleanupErr) {
        try { DriveApp.getFileById(tempFileId).setTrashed(true); } catch (_) {}
      }
    }
  }
}

function pushCleanLines(arr, rawText) {
  if (!rawText) return;
  var parts = String(rawText).split(/\r?\n/);
  for (var i = 0; i < parts.length; i++) {
    var line = parts[i].replace(/\u00A0/g, ' ').trim();
    if (line.length > 0) arr.push(line);
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
