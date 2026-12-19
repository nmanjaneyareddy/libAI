
function doGet() {
  return ContentService
    .createTextOutput("LibAI Usage Analytics API is running.")
    .setMimeType(ContentService.MimeType.TEXT);
}
