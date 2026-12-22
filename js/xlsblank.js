/* 엑셀로 받을 때 빈칸을 "진짜 빈칸"으로 저장한다 (모든 화면 공통).
   SheetJS 는 빈칸을 빈 글자(t="str")로 써서, 엑셀에서 그 칸을 더하거나 빼면 #VALUE! 가 난다.
   XLSX.write · XLSX.writeFile 결과에서 빈 글자 칸만 서식만 있는 빈칸으로 바꾼다. 빈칸은 0으로 계산되고, 테두리·색은 그대로. */
(function () {
  if (typeof XLSX === "undefined" || !XLSX.write || XLSX.__xlsblank) return;
  const orig = XLSX.write.bind(XLSX), EMPTY = /<c ([^>]*?) t="str"><v><\/v><\/c>/g;
  function fix(bytes, compression) {
    const zip = XLSX.CFB.read(bytes, { type: "array" }); let n = 0;
    zip.FullPaths.forEach((p, i) => {
      if (!/worksheets\/sheet\d+\.xml$/.test(p)) return;
      const f = zip.FileIndex[i], x = new TextDecoder().decode(new Uint8Array(f.content)), y = x.replace(EMPTY, "<c $1/>");
      if (y !== x) { f.content = new TextEncoder().encode(y); f.size = f.content.length; n++; }
    });
    return n ? new Uint8Array(XLSX.CFB.write(zip, { type: "array", fileType: "zip", compression: !!compression })) : bytes;
  }
  XLSX.write = function (wb, opts) {
    const o = opts || {}, type = o.type || "buffer";
    if ((o.bookType || "xlsx") !== "xlsx" || !/^(array|base64)$/.test(type) || o.password) return orig(wb, opts);
    const raw = new Uint8Array(orig(wb, Object.assign({}, o, { type: "array" })));
    let u8 = raw;
    try { u8 = fix(raw, o.compression); } catch (e) { console.error(e); }   // 못 바꿔도 파일은 그대로 받는다
    if (type === "array") return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
    let s = ""; for (let i = 0; i < u8.length; i += 32768) s += String.fromCharCode.apply(null, u8.subarray(i, i + 32768));
    return btoa(s);
  };
  const origFile = XLSX.writeFile.bind(XLSX);
  XLSX.writeFile = function (wb, name, opts) {
    if (!/\.xlsx$/i.test(name) || (opts && opts.bookType && opts.bookType !== "xlsx")) return origFile(wb, name, opts);
    const url = URL.createObjectURL(new Blob([XLSX.write(wb, Object.assign({}, opts, { type: "array", bookType: "xlsx" }))], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    const a = document.createElement("a"); a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  };
  XLSX.__xlsblank = true;
})();
