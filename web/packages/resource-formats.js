"use strict";
window.RNowFormats = (() => {
  function imageType(bytes) {
    const prefix = Array.from(bytes.subarray(0,12), v => String.fromCharCode(v)).join("");
    if (prefix.startsWith("\x89PNG\r\n\x1a\n")) return "image/png";
    if (prefix.startsWith("\xff\xd8\xff")) return "image/jpeg";
    if (/^GIF8[79]a/.test(prefix)) return "image/gif";
    if (prefix.startsWith("RIFF") && prefix.slice(8) === "WEBP") return "image/webp";
    return "";
  }
  async function imageInfo(bytes) {
    const type = imageType(bytes);
    if (!type) throw Error("Выберите изображение PNG, JPEG, GIF или WebP.");
    const bitmap = await createImageBitmap(new Blob([bytes],{type}));
    try { return {type,width:bitmap.width,height:bitmap.height,size:bytes.byteLength}; }
    finally { bitmap.close(); }
  }
  return {imageType,imageInfo};
})();
