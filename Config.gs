const APP_CFG = {
  DATA_ANALYSIS_ROOT_ID: '1d6SIwk4rwlt5YeaQO-AVJEeni0y6Z3YB',
  FINDING_ROOT_ID: '1nSNdRVzE58lvDUgxU0iDFVWhW3DaUI-v',
  TIMEZONE: Session.getScriptTimeZone() || 'Asia/Jakarta'
};

const MONTHS = [
  { value: 1,  name: 'Januari',   aliases: ['JANUARI', 'JANUARY', 'JAN'] },
  { value: 2,  name: 'Februari',  aliases: ['FEBRUARI', 'FEBRUARY', 'FEB'] },
  { value: 3,  name: 'Maret',     aliases: ['MARET', 'MARCH', 'MAR'] },
  { value: 4,  name: 'April',     aliases: ['APRIL', 'APR'] },
  { value: 5,  name: 'Mei',       aliases: ['MEI', 'MAY'] },
  { value: 6,  name: 'Juni',      aliases: ['JUNI', 'JUNE', 'JUN'] },
  { value: 7,  name: 'Juli',      aliases: ['JULI', 'JULY', 'JUL'] },
  { value: 8,  name: 'Agustus',   aliases: ['AGUSTUS', 'AUGUST', 'AGU', 'AUG'] },
  { value: 9,  name: 'September', aliases: ['SEPTEMBER', 'SEP', 'SEPT'] },
  { value: 10, name: 'Oktober',   aliases: ['OKTOBER', 'OCTOBER', 'OKT', 'OCT'] },
  { value: 11, name: 'November',  aliases: ['NOVEMBER', 'NOV'] },
  { value: 12, name: 'Desember',  aliases: ['DESEMBER', 'DECEMBER', 'DES', 'DEC'] }
];

// WAJIB: addMetaTag viewport di sini agar tampilan di HP penuh (full screen)
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Evidence & TITO Checker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=5, user-scalable=yes')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}