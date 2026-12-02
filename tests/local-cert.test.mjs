import assert from "node:assert/strict";
import { createPrivateKey, X509Certificate } from "node:crypto";
import { lstat, mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { createLocalCertificate, verifyAfterTrustWrite } from "../scripts/local-cert.mjs";

test("creates a private key and a self-signed leaf limited to localhost", async (t) => {
  const root = await mkdtemp(join(tmpdir(), "abs-local-cert-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  const path = join(root, "https");
  await createLocalCertificate(path);

  const key = join(path, "localhost.key");
  const bytes = await readFile(join(path, "localhost.crt"));
  const certificate = new X509Certificate(bytes);
  assert.equal(certificate.ca, false);
  assert.equal(certificate.verify(certificate.publicKey), true);
  assert.equal(certificate.checkPrivateKey(createPrivateKey(await readFile(key))), true);
  assert.equal(certificate.subjectAltName.split(", ").length, 3);
  assert.equal(certificate.checkHost("localhost"), "localhost");
  assert.equal(certificate.checkHost("example.com"), undefined);
  assert.equal(certificate.checkIP("127.0.0.1"), "127.0.0.1");
  assert.equal(certificate.checkIP("::1"), "::1");
  assert.equal(certificate.checkIP("::2"), undefined);
  assert.equal((await lstat(key)).mode & 0o777, 0o600);
  const owner = JSON.parse(await readFile(join(path, "owner.json"), "utf8"));
  assert.match(owner.owner, /^[a-f0-9]{64}$/);
  assert.equal(owner.fingerprint, certificate.fingerprint256.replaceAll(":", ""));

  await assert.rejects(createLocalCertificate(path), { code: "EEXIST" });
  assert.deepEqual(await readFile(join(path, "localhost.crt")), bytes);
});

test("waits for localhost trust to take effect and stops after it verifies", async () => {
  let attempts = 0;
  const waits = [];
  const result = await verifyAfterTrustWrite(async () => ++attempts === 3, async (ms) => waits.push(ms));
  assert.equal(result, true);
  assert.equal(attempts, 3);
  assert.deepEqual(waits, [250, 750]);
});

test("bounds localhost trust retries to five seconds of waiting", async () => {
  let attempts = 0;
  const waits = [];
  const result = await verifyAfterTrustWrite(async () => {
    attempts++;
    return false;
  }, async (ms) => waits.push(ms));
  assert.equal(result, false);
  assert.equal(attempts, 5);
  assert.equal(waits.reduce((total, ms) => total + ms, 0), 5000);
});
