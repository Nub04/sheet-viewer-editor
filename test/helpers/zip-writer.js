// A zip written field by field, for tests that need an exact layout (zip64, data descriptors,
// comments, directory order). Used to show which layouts the PowerPoint check accepts.
const zlib = require("zlib");

/** An extra field: id, then its data. */
function extraField(id, data) {
  const head = Buffer.alloc(4);
  head.writeUInt16LE(id, 0);
  head.writeUInt16LE(data.length, 2);
  return Buffer.concat([head, data]);
}
const u64s = (values) => {
  const b = Buffer.alloc(8 * values.length);
  values.forEach((v, i) => b.writeBigUInt64LE(BigInt(v), 8 * i));
  return b;
};
/** An extended timestamp field as Info-ZIP writes it: three times in a local header, one in the directory. */
const timestamp = (local) => extraField(0x5455, Buffer.concat([Buffer.from([local ? 7 : 1]), Buffer.alloc(local ? 12 : 4, 1)]));

/**
 * A zip written field by field, so each layout is exact.
 * opts.zip64: "sentinel" (32-bit end record fields 0xFFFF / 0xFFFFFFFF, sizes and offsets in
 * zip64 extra fields, as a large archive is written) or "equal" (a zip64 record and locator
 * that repeat the 32-bit values); opts.descriptor: "signed" or "bare" (a data descriptor
 * after each entry, with or without its signature); opts.comment; opts.order (directory order);
 * opts.extras (timestamp fields, longer in local headers than in the directory);
 * opts.utf8 (the UTF-8 name flag); opts.stored (no compression); opts.localUtf8 (the flag
 * in local headers, when it differs); opts.directoryExtra (bytes added to each directory
 * record's extra fields).
 */
function writeZip(parts, opts = {}) {
  const big = opts.zip64 === "sentinel";
  const local = [];
  const records = [];
  let at = 0;
  for (const [entryName, text] of parts) {
    const name = Buffer.from(entryName, "utf8");
    const raw = Buffer.isBuffer(text) || text instanceof Uint8Array ? Buffer.from(text) : Buffer.from(text, "utf8");
    const method = opts.stored ? 0 : 8;
    const body = method === 8 ? zlib.deflateRawSync(raw) : raw;
    const crc = zlib.crc32(raw);
    const flags = (opts.descriptor ? 8 : 0) | (opts.utf8 ? 0x800 : 0);
    const localFlags = opts.localUtf8 === undefined ? flags : (flags & ~0x800) | (opts.localUtf8 ? 0x800 : 0);
    const lextra = Buffer.concat([big ? extraField(1, u64s(opts.descriptor ? [0, 0] : [raw.length, body.length])) : Buffer.alloc(0), opts.extras ? timestamp(true) : Buffer.alloc(0)]);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(big ? 45 : 20, 4);
    lh.writeUInt16LE(localFlags, 6);
    lh.writeUInt16LE(method, 8);
    lh.writeUInt16LE(0, 10);
    lh.writeUInt16LE(0x21, 12);
    if (!opts.descriptor) {
      lh.writeUInt32LE(crc, 14);
      lh.writeUInt32LE(big ? 0xffffffff : body.length, 18);
      lh.writeUInt32LE(big ? 0xffffffff : raw.length, 22);
    } else if (big) {
      lh.writeUInt32LE(0xffffffff, 18);
      lh.writeUInt32LE(0xffffffff, 22);
    }
    lh.writeUInt16LE(name.length, 26);
    lh.writeUInt16LE(lextra.length, 28);
    let dd = Buffer.alloc(0);
    if (opts.descriptor) {
      const sig = opts.descriptor === "signed" ? Buffer.from([0x50, 0x4b, 0x07, 0x08]) : Buffer.alloc(0);
      const crcBytes = Buffer.alloc(4);
      crcBytes.writeUInt32LE(crc, 0);
      let sizes;
      if (big) sizes = u64s([body.length, raw.length]);
      else {
        sizes = Buffer.alloc(8);
        sizes.writeUInt32LE(body.length, 0);
        sizes.writeUInt32LE(raw.length, 4);
      }
      dd = Buffer.concat([sig, crcBytes, sizes]);
    }
    const offset = at;
    const entry = Buffer.concat([lh, name, lextra, body, dd]);
    local.push(entry);
    at += entry.length;
    const cextra = Buffer.concat([
      big ? extraField(1, u64s([raw.length, body.length, offset])) : Buffer.alloc(0),
      opts.extras ? timestamp(false) : Buffer.alloc(0),
      opts.directoryExtra ?? Buffer.alloc(0),
    ]);
    const cr = Buffer.alloc(46);
    cr.writeUInt32LE(0x02014b50, 0);
    cr.writeUInt16LE(big ? 45 : 20, 4);
    cr.writeUInt16LE(big ? 45 : 20, 6);
    cr.writeUInt16LE(flags, 8);
    cr.writeUInt16LE(method, 10);
    cr.writeUInt16LE(0, 12);
    cr.writeUInt16LE(0x21, 14);
    cr.writeUInt32LE(crc, 16);
    cr.writeUInt32LE(big ? 0xffffffff : body.length, 20);
    cr.writeUInt32LE(big ? 0xffffffff : raw.length, 24);
    cr.writeUInt16LE(name.length, 28);
    cr.writeUInt16LE(cextra.length, 30);
    cr.writeUInt32LE(big ? 0xffffffff : offset, 42);
    records.push(Buffer.concat([cr, name, cextra]));
  }
  const order = opts.order ?? records.map((_, i) => i);
  const cd = Buffer.concat(order.map((i) => records[i]));
  const cdOff = at;
  const count = records.length;
  const tail = [];
  if (opts.zip64) {
    const rec = Buffer.alloc(56);
    rec.writeUInt32LE(0x06064b50, 0);
    rec.writeBigUInt64LE(44n, 4);
    rec.writeUInt16LE(45, 12);
    rec.writeUInt16LE(45, 14);
    rec.writeBigUInt64LE(BigInt(count), 24);
    rec.writeBigUInt64LE(BigInt(count), 32);
    rec.writeBigUInt64LE(BigInt(cd.length), 40);
    rec.writeBigUInt64LE(BigInt(cdOff), 48);
    const loc = Buffer.alloc(20);
    loc.writeUInt32LE(0x07064b50, 0);
    loc.writeBigUInt64LE(BigInt(cdOff + cd.length), 8);
    loc.writeUInt32LE(1, 16);
    tail.push(rec, loc);
  }
  const comment = Buffer.from(opts.comment ?? "", "latin1");
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(big ? 0xffff : count, 8);
  end.writeUInt16LE(big ? 0xffff : count, 10);
  end.writeUInt32LE(big ? 0xffffffff : cd.length, 12);
  end.writeUInt32LE(big ? 0xffffffff : cdOff, 16);
  end.writeUInt16LE(comment.length, 20);
  return Buffer.concat([...local, cd, ...tail, end, comment]);
}

/**
 * Zip entries whose local headers and directory records are given field by field, so a test
 * can make them disagree. Each entry: { name, data (the bytes after the local header), method,
 * cdMethod (default method), flags, localFlags (default flags), crc, localCrc (default crc),
 * local: [compressed, original], cd: [compressed, original], localExtra, cdExtra, after (bytes
 * after the data, such as a data descriptor) }.
 * Returns the entries and their directory, and where the directory is, without an end record.
 */
function rawEntries(entries) {
  const local = [];
  const records = [];
  let at = 0;
  for (const e of entries) {
    const name = Buffer.from(e.name, "latin1");
    const lextra = e.localExtra ?? Buffer.alloc(0);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(e.localFlags ?? e.flags ?? 0, 6);
    lh.writeUInt16LE(e.method, 8);
    lh.writeUInt32LE((e.localCrc ?? e.crc ?? 0) >>> 0, 14);
    lh.writeUInt32LE(e.local[0], 18);
    lh.writeUInt32LE(e.local[1], 22);
    lh.writeUInt16LE(name.length, 26);
    lh.writeUInt16LE(lextra.length, 28);
    const entry = Buffer.concat([lh, name, lextra, e.data, e.after ?? Buffer.alloc(0)]);
    const cextra = e.cdExtra ?? Buffer.alloc(0);
    const cr = Buffer.alloc(46);
    cr.writeUInt32LE(0x02014b50, 0);
    cr.writeUInt16LE(20, 4);
    cr.writeUInt16LE(20, 6);
    cr.writeUInt16LE(e.flags ?? 0, 8);
    cr.writeUInt16LE(e.cdMethod ?? e.method, 10);
    cr.writeUInt32LE((e.crc ?? 0) >>> 0, 16);
    cr.writeUInt32LE(e.cd[0], 20);
    cr.writeUInt32LE(e.cd[1], 24);
    cr.writeUInt16LE(name.length, 28);
    cr.writeUInt16LE(cextra.length, 30);
    cr.writeUInt32LE(at, 42);
    records.push(Buffer.concat([cr, name, cextra]));
    local.push(entry);
    at += entry.length;
  }
  const cd = Buffer.concat(records);
  return { body: Buffer.concat([...local, cd]), cdOff: at, cdSize: cd.length, count: entries.length };
}

/** An end record for a directory of `count` records, `cdSize` bytes at `cdOff`, then its comment. */
function endRecord({ count, cdSize, cdOff }, comment = Buffer.alloc(0)) {
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(count, 8);
  end.writeUInt16LE(count, 10);
  end.writeUInt32LE(cdSize, 12);
  end.writeUInt32LE(cdOff, 16);
  end.writeUInt16LE(comment.length, 20);
  return Buffer.concat([end, comment]);
}

/** A zip64 end record for that directory at `at`, and the locator that points to it. */
function zip64Tail({ count, cdSize, cdOff }, at) {
  const rec = Buffer.alloc(56);
  rec.writeUInt32LE(0x06064b50, 0);
  rec.writeBigUInt64LE(44n, 4);
  rec.writeUInt16LE(45, 12);
  rec.writeUInt16LE(45, 14);
  rec.writeBigUInt64LE(BigInt(count), 24);
  rec.writeBigUInt64LE(BigInt(count), 32);
  rec.writeBigUInt64LE(BigInt(cdSize), 40);
  rec.writeBigUInt64LE(BigInt(cdOff), 48);
  const loc = Buffer.alloc(20);
  loc.writeUInt32LE(0x07064b50, 0);
  loc.writeBigUInt64LE(BigInt(at), 8);
  loc.writeUInt32LE(1, 16);
  return Buffer.concat([rec, loc]);
}

module.exports = { writeZip, extraField, u64s, rawEntries, endRecord, zip64Tail };
