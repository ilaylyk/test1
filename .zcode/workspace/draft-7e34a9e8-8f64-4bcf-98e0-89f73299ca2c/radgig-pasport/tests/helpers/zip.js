"use strict";

// Reads one entry out of an in-memory .docx (a ZIP file) with the standard library only.

const zlib = require("node:zlib");

const LOCAL_FILE_HEADER = Buffer.from([0x50, 0x4b, 0x03, 0x04]);

function readEntry(buffer, name) {
  let offset = buffer.indexOf(LOCAL_FILE_HEADER);
  while (offset !== -1) {
    const nameLength = buffer.readUInt16LE(offset + 26);
    const extraLength = buffer.readUInt16LE(offset + 28);
    const entryName = buffer.subarray(offset + 30, offset + 30 + nameLength).toString("utf8");
    const dataStart = offset + 30 + nameLength + extraLength;
    if (entryName === name) {
      const method = buffer.readUInt16LE(offset + 8);
      const size = buffer.readUInt32LE(offset + 18);
      const data = buffer.subarray(dataStart, dataStart + size);
      return method === 0 ? data : zlib.inflateRawSync(data);
    }
    offset = buffer.indexOf(LOCAL_FILE_HEADER, dataStart);
  }
  return null;
}

module.exports = { readEntry };
