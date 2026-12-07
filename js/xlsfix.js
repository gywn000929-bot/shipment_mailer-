/* 전산(ERP)에서 받은 일부 .xls 는 EXTERNSHEET 기록의 개수 칸이 잘못 적혀 있어(예: 1개인데 430)
   엑셀은 열지만 SheetJS 는 "Bad ExternSheet" 로 멈춘다. 그때만 개수를 실제 길이에 맞게 고쳐서 다시 읽는다. */
(function () {
  if (typeof XLSX === "undefined" || !XLSX.read || XLSX.__xlsfix) return;
  const orig = XLSX.read.bind(XLSX);
  function fixBytes(u8) {
    const cfb = XLSX.CFB.read(u8, { type: "array" });
    let fixed = 0;
    for (const name of ["Workbook", "Book"]) {
      const ent = XLSX.CFB.find(cfb, name); if (!ent || !ent.content) continue;
      const d = ent.content;
      for (let i = 0; i + 4 <= d.length;) {
        const t = d[i] | (d[i + 1] << 8), l = d[i + 2] | (d[i + 3] << 8);
        if (t === 0x17 && l >= 2 && (l - 2) % 6 === 0) {
          const cnt = d[i + 4] | (d[i + 5] << 8), real = (l - 2) / 6;
          if (cnt !== real) { d[i + 4] = real & 255; d[i + 5] = real >> 8; fixed++; }
        }
        i += 4 + l;
      }
    }
    return fixed ? XLSX.CFB.write(cfb, { type: "array" }) : null;
  }
  XLSX.read = function (data, opts) {
    try { return orig(data, opts); }
    catch (e) {
      if (!/ExternSheet/i.test(String(e && e.message))) throw e;
      const u8 = data instanceof Uint8Array ? data : data instanceof ArrayBuffer ? new Uint8Array(data) : null;
      if (!u8) throw e;
      const out = fixBytes(new Uint8Array(u8)); if (!out) throw e;
      return orig(out instanceof Uint8Array ? out : new Uint8Array(out), Object.assign({}, opts, { type: "array" }));
    }
  };
  XLSX.__xlsfix = true;
})();
