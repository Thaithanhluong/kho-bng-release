// Kho BNG • readPDF
function readPDF(fileId) {
  const source = DriveApp.getFileById(fileId);
  if (source.getMimeType() !== MimeType.PDF) throw Error('Tệp không phải PDF.');
  const doc = Drive.Files.create({
    name:'BNG_OCR_' + Utilities.getUuid(),
    mimeType:'application/vnd.google-apps.document'
  }, source.getBlob(), {ocrLanguage:'vi',fields:'id'});
  try {
    const text = DocumentApp.openById(doc.id).getBody().getText();
    if (!text.trim()) throw Error('OCR không nhận được văn bản.');
    return text;
  } finally {
    DriveApp.getFileById(doc.id).setTrashed(true);
  }
}
