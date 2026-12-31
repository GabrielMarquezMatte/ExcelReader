import { readSheet } from "#read-excel-file";
import writeExcelFile from "#write-excel-file";

export function read(bytes) {
  return readSheet(bytes.buffer);
}

export async function write(rows) {
  const file = writeExcelFile(rows, { dateFormat: "yyyy-mm-dd hh:mm" });
  if (file.toBuffer) {
    return file.toBuffer();
  }
  const blob = await file.toBlob();
  return new Uint8Array(await blob.arrayBuffer());
}
