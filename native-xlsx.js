// SheetJS download adapted to Android's file save dialog.
if (window.AndroidFileBridge && window.XLSX) {
  XLSX.writeFile = function (workbook, filename, options) {
    const opts = Object.assign({}, options || {}, {bookType: 'xlsx', type: 'array'});
    const bytes = XLSX.write(workbook, opts);
    window.saveAndroidBlob(new Blob([bytes], {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}), filename);
  };
}