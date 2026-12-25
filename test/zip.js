'use strict';
const zlib = require('zlib');

/** A small .xlsx, built by hand: { path: xml }. Every second file is stored without compression. */
module.exports = function zip(files) {
  const parts = [], list = [];
  let at = 0;
  Object.entries(files).forEach(([name, xml], i) => {
    const raw = Buffer.from(xml), method = i % 2 ? 0 : 8, data = method ? zlib.deflateRawSync(raw) : raw, n = Buffer.from(name);
    const local = Buffer.alloc(30), central = Buffer.alloc(46);
    local.writeUInt32LE(0x04034b50, 0); local.writeUInt16LE(method, 8); local.writeUInt32LE(data.length, 18); local.writeUInt32LE(raw.length, 22); local.writeUInt32LE(zlib.crc32 ? zlib.crc32(raw) : 0, 14); local.writeUInt16LE(n.length, 26);
    central.writeUInt32LE(0x02014b50, 0); central.writeUInt16LE(method, 10); central.writeUInt32LE(data.length, 20); central.writeUInt32LE(raw.length, 24); central.writeUInt32LE(zlib.crc32 ? zlib.crc32(raw) : 0, 16); central.writeUInt16LE(n.length, 28); central.writeUInt32LE(at, 42);
    parts.push(local, n, data); list.push(central, n);
    at += 30 + n.length + data.length;
  });
  const dir = Buffer.concat(list), end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(list.length / 2, 8); end.writeUInt16LE(list.length / 2, 10); end.writeUInt32LE(dir.length, 12); end.writeUInt32LE(at, 16);
  const all = Buffer.concat([...parts, dir, end]);
  return all.buffer.slice(all.byteOffset, all.byteOffset + all.length);
};
