// Android-only download bridge. On Windows, Electron handles downloads normally.
(function () {
  if (!window.AndroidFileBridge) return;
  const objectBlobs = new Map();
  const makeURL = URL.createObjectURL.bind(URL);
  const revokeURL = URL.revokeObjectURL.bind(URL);
  URL.createObjectURL = function (blob) { const url = makeURL(blob); objectBlobs.set(url, blob); return url; };
  URL.revokeObjectURL = function (url) { objectBlobs.delete(url); revokeURL(url); };
  window.saveAndroidBlob = function (blob, name) {
    const reader = new FileReader();
    reader.onload = function () {
      const encoded = String(reader.result).split(',')[1];
      if (!encoded) { alert('Не удалось подготовить файл.'); return; }
      AndroidFileBridge.save(name || 'export', blob.type || 'application/octet-stream', encoded);
    };
    reader.onerror = function () { alert('Не удалось подготовить файл.'); };
    reader.readAsDataURL(blob);
  };
  const click = HTMLAnchorElement.prototype.click;
  HTMLAnchorElement.prototype.click = function () {
    const blob = objectBlobs.get(this.href);
    if (this.download && blob) { window.saveAndroidBlob(blob, this.download); return; }
    return click.call(this);
  };
})();