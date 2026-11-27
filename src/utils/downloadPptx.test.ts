import test from 'node:test';
import assert from 'node:assert/strict';
import { isValidZipBytes } from './downloadPptx';

test('isValidZipBytes accepts PK ZIP archives and rejects JSON/HTML error payloads or empty buffers', () => {
  assert.equal(isValidZipBytes(new ArrayBuffer(0)), false);
  assert.equal(isValidZipBytes(new TextEncoder().encode('{"error":"File not found."}')), false);
  assert.equal(isValidZipBytes(new TextEncoder().encode('<!doctype html><html></html>')), false);

  const validZip = new Uint8Array(64);
  validZip[0] = 0x50;
  validZip[1] = 0x4b;
  validZip[2] = 0x03;
  validZip[3] = 0x04;
  assert.equal(isValidZipBytes(validZip), true);
  assert.equal(isValidZipBytes(validZip.buffer), true);
});
