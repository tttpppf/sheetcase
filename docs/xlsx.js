"use strict";

// Only the selected cells and their direct numeric dependencies are evaluated.
const Sheetcase = (() => {
  const tolerance = 1e-7;
  const asciiNumber = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;
  const sum = /^SUM\(\s*(\$?[A-Z]{1,3}\$?\d+):(\$?[A-Z]{1,3}\$?\d+)\s*\)$/i;
  const xmlDecoder = new TextDecoder("utf-8", { fatal: true });
  const maxExpanded = 20_000_000;
  const get = (parent, tag) => [...parent.getElementsByTagNameNS("*", tag)];
  const child = (parent, tag) => [...parent.children].find(el => el.localName === tag);

  function requireThat(condition, message) {
    if (!condition) throw new Error(message);
  }

  // Check integrity of the parts we actually use, including stored (uncompressed) XML.
  const crcTable = Uint32Array.from({ length: 256 }, (_, n) => {
    for (let i = 0; i < 8; i++) n = (n >>> 1) ^ ((n & 1) ? 0xedb88320 : 0);
    return n;
  });

  function archive(bytes) {
    const view = new DataView(bytes.buffer);
    const u16 = pos => view.getUint16(pos, true);
    const u32 = pos => view.getUint32(pos, true);
    const damaged = "Invalid XLSX archive. Save an unencrypted .xlsx copy and try again.";
    let end = bytes.length - 22;
    while (end >= 0 && end >= bytes.length - 65557) {
      if (u32(end) === 0x06054b50 && end + 22 + u16(end + 20) === bytes.length) break;
      end--;
    }
    requireThat(end >= 0 && end >= bytes.length - 65557 && u32(end + 4) === 0, damaged);
    let offset = u32(end + 16);
    const count = u16(end + 10);
    requireThat(count <= 512 && offset + u32(end + 12) === end, damaged);
    const entries = new Map();
    let expanded = 0;
    for (let i = 0; i < count; i++) {
      requireThat(offset + 46 <= end && u32(offset) === 0x02014b50, damaged);
      const length = u16(offset + 28);
      const name = xmlDecoder.decode(bytes.subarray(offset + 46, offset + 46 + length));
      requireThat(!entries.has(name) && !(u16(offset + 8) & 1), damaged);
      requireThat(!/vbaProject|^xl\/(externalLinks|connections|queryTables|macrosheets)/i.test(name),
        "Macros, workbook links and data connections are unsupported.");
      expanded += u32(offset + 24);
      requireThat(expanded <= maxExpanded, "The workbook exceeds 20 MB expanded.");
      entries.set(name, offset);
      offset += 46 + length + u16(offset + 30) + u16(offset + 32);
    }
    requireThat(offset === end, damaged);

    async function readXML(name) {
      requireThat(entries.has(name), "Missing workbook part. Use a standard one-sheet XLSX file.");
      const entry = entries.get(name);
      const size = u32(entry + 24);
      const packed = u32(entry + 20);
      const local = u32(entry + 42);
      const method = u16(entry + 10);
      requireThat(local + 30 <= end && u32(local) === 0x04034b50 && u16(local + 8) === method, damaged);
      const start = local + 30 + u16(local + 26) + u16(local + 28);
      requireThat(start + packed <= end, damaged);
      requireThat(size <= 5_000_000, "This XML part exceeds 5 MB. Try a smaller workbook.");
      const source = bytes.subarray(start, start + packed);
      let data = source;
      if (method === 8) {
        requireThat(typeof DecompressionStream === "function", "Use a current browser with ZIP decompression support.");
        const reader = new Blob([source]).stream().pipeThrough(new DecompressionStream("deflate-raw")).getReader();
        data = new Uint8Array(size);
        let used = 0;
        while (true) {
          const { done, value } = await reader.read();
          if (done) break;
          if (used + value.length > size) {
            await reader.cancel();
            throw new Error(damaged);
          }
          data.set(value, used);
          used += value.length;
        }
        requireThat(used === size, damaged);
      } else {
        requireThat(method === 0 && data.length === size, damaged);
      }
      let crc = 0xffffffff;
      for (const b of data) crc = (crc >>> 8) ^ crcTable[(crc ^ b) & 255];
      requireThat((~crc >>> 0) === u32(entry + 16), damaged);
      const text = xmlDecoder.decode(data);
      requireThat(!/<!DOCTYPE|<!ENTITY/i.test(text), "XML declarations with a DTD are unsupported.");
      const doc = new DOMParser().parseFromString(text, "application/xml");
      requireThat(!get(doc, "parsererror").length, "Unreadable XML inside the workbook.");
      return doc;
    }
    return { entries, readXML };
  }

  function address(spec) {
    const m = /^([A-Z]{1,3})([1-9]\d{0,4})$/.exec(spec);
    requireThat(m, "Use an A1 address such as B9.");
    const col = [...m[1]].reduce((n, c) => 26 * n + c.charCodeAt(0) - 64, 0);
    requireThat(col <= 256 && +m[2] <= 10000, "Use an address between A1 and IV10000.");
    return [col, +m[2]];
  }

  function column(n) {
    return n <= 26 ? String.fromCharCode(64 + n) : column(Math.floor((n - 1) / 26)) + column((n - 1) % 26 + 1);
  }

  function range(spec, limit) {
    const endpoints = spec.split(":");
    requireThat(endpoints.length <= 2, "Use one range such as B3:B7.");
    const [x, y] = address(endpoints[0]);
    const [X, Y] = address(endpoints.at(-1));
    requireThat(x <= X && y <= Y && (X - x + 1) * (Y - y + 1) <= limit,
      "Use a forward range of up to " + limit + " cells.");
    const names = [];
    for (let row = y; row <= Y; row++) {
      for (let col = x; col <= X; col++) names.push(column(col) + row);
    }
    return names;
  }

  function dateStyles(xml) {
    const formats = new Map(get(xml, "numFmt").map(el => [+el.getAttribute("numFmtId"), el.getAttribute("formatCode")]));
    const styles = get(xml, "cellXfs")[0];
    const dates = new Set();
    if (styles) [...styles.children].forEach((xf, index) => {
      const id = +xf.getAttribute("numFmtId");
      const raw = formats.get(id) || "";
      const code = raw.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, "");
      if ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) ||
          (id >= 50 && id <= 58) || /\[(?:hh?|mm?|ss?)\]/i.test(raw) || /[ydhsm]/i.test(code)) dates.add(index);
    });
    return dates;
  }

  async function load(file) {
    requireThat(/\.xlsx$/i.test(file.name) && file.size <= 5_000_000, "Choose a trusted .xlsx file no larger than 5 MB.");
    const { entries, readXML } = archive(new Uint8Array(await file.arrayBuffer()));
    const sheets = get(await readXML("xl/workbook.xml"), "sheet");
    requireThat(sheets.length === 1, "The browser checker needs exactly one worksheet. Try the CLI to select one.");
    const id = [...sheets[0].attributes].find(attr => attr.localName === "id")?.value;
    const relationships = get(await readXML("xl/_rels/workbook.xml.rels"), "Relationship");
    const rel = relationships.find(el => el.getAttribute("Id") === id);
    requireThat(rel && /\/worksheet$/.test(rel.getAttribute("Type")) && !rel.hasAttribute("TargetMode"),
      "The sheet must be an internal worksheet.");
    const target = rel.getAttribute("Target") || "";
    requireThat(/^(?:\/xl\/)?worksheets\/[\w.-]+\.xml$/.test(target), "Unsupported worksheet path.");
    const xml = await readXML(target.startsWith("/") ? target.slice(1) : "xl/" + target);
    const dates = entries.has("xl/styles.xml") ? dateStyles(await readXML("xl/styles.xml")) : new Set();
    const rows = get(xml, "sheetData");
    requireThat(rows.length === 1, "The worksheet has no readable cell grid.");
    const cells = new Map();
    for (const cell of get(rows[0], "c")) {
      const key = cell.getAttribute("r");
      requireThat(key && !cells.has(key), "Missing or duplicate cell address.");
      requireThat(cells.size < 30000, "The sheet exceeds 30,000 stored cells.");
      const formula = child(cell, "f");
      // Array results can occupy extra cells that look like independent literals.
      requireThat(!formula || !["array", "dataTable"].includes(formula.getAttribute("t")),
        "Array formulas and data tables are unsupported.");
      const value = child(cell, "v")?.textContent.trim();
      const kind = cell.getAttribute("t") || "n";
      if (dates.has(+cell.getAttribute("s")) || kind !== "n") cells.set(key, null);
      else if (formula) {
        const plain = (formula.getAttribute("t") || "normal") === "normal";
        cells.set(key, plain ? "=" + formula.textContent.trim() : null);
      } else cells.set(key, value && asciiNumber.test(value) ? Number(value) : null);
    }
    return { name: file.name, sheet: sheets[0].getAttribute("name"), cells };
  }

  function check(model, inputs, target, step, expected) {
    const keys = range(inputs.trim().toUpperCase(), 100);
    const output = target.trim().toUpperCase();
    address(output);
    requireThat(!keys.includes(output), "Choose an output outside the input range.");
    requireThat(Number.isFinite(step) && step !== 0, "Enter a nonzero input change.");
    requireThat(Number.isFinite(expected), "Enter a numeric expected change.");
    const cell = model.cells.get(output);
    const formula = typeof cell === "string" ? sum.exec(cell.slice(1)) : null;
    requireThat(formula || Number.isFinite(cell), output + " must contain a number or one SUM range such as =SUM(B3:B7).");
    const refs = formula ? range((formula[1] + ":" + formula[2]).replaceAll("$", "").toUpperCase(), 10000) : [];
    const literal = key => {
      const value = model.cells.get(key);
      requireThat(Number.isFinite(value), key + " must be a populated numeric input. Text, dates, blanks and nested formulas are unsupported.");
      return value;
    };
    // Recompute from the literal values each time. A cached formula result may be stale.
    const evaluate = (changed, next) => {
      const result = formula ? refs.reduce((total, key) => total + (changed === key ? next : literal(key)), 0) : cell;
      requireThat(Number.isFinite(result), "The calculated total is outside the supported numeric range.");
      return result;
    };
    const base = evaluate();
    const wanted = base + expected;
    requireThat(Number.isFinite(wanted) && (!expected || wanted !== base)
      && Math.abs((wanted - base) - expected) <= tolerance,
      "The expected change loses precision at this total. Use a different change.");
    const tests = keys.map(key => {
      const value = literal(key);
      const next = value + step;
      requireThat(Number.isFinite(next) && value !== next && Math.abs((next - value) - step) <= tolerance,
        "Input change loses precision at " + key + ". Use a different change.");
      const actual = evaluate(key, next);
      const delta = actual - base;
      // A real change can disappear when a small input is added to a very large total.
      requireThat(!refs.includes(key) || (delta !== 0 && Math.abs(delta - step) <= tolerance),
        "The total loses precision when changing " + key + ". Use a different change.");
      return { key, value, next, actual, ok: Math.abs(delta - expected) <= tolerance };
    });
    return { output, base, wanted, cell, tests };
  }

  return { load, check };
})();
