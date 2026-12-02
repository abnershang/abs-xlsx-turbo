import { execFile } from "node:child_process";
import { createHash, createPrivateKey, X509Certificate } from "node:crypto";
import { realpathSync } from "node:fs";
import { chmod, lstat, mkdir, readFile, rm, rmdir, writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { setTimeout as delay } from "node:timers/promises";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

const run = promisify(execFile);
const checkout = realpathSync(fileURLToPath(new URL("../", import.meta.url)));
const owner = createHash("sha256").update(checkout).digest("hex");
const directory = join(checkout, ".local", "https");
const configuration = `[req]
distinguished_name = subject
prompt = no
x509_extensions = server
[subject]
CN = localhost
[server]
basicConstraints = critical, CA:FALSE
keyUsage = critical, digitalSignature, keyEncipherment
extendedKeyUsage = serverAuth
subjectAltName = DNS:localhost, IP:127.0.0.1, IP:::1
`;

function fingerprint(certificate) {
  return certificate.fingerprint256.replaceAll(":", "");
}

async function fileInfo(path) {
  return lstat(path).catch(error => {
    if (error.code !== "ENOENT") throw error;
  });
}

async function removeGeneratedFiles(path) {
  for (const name of ["localhost.key", "localhost.crt", "owner.json"]) {
    await rm(join(path, name), { force: true });
  }
  await rmdir(path).catch(error => {
    if (error.code !== "ENOTEMPTY") throw error;
  });
}

export async function createLocalCertificate(path) {
  const parent = dirname(path);
  await mkdir(parent, { recursive: true, mode: 0o700 });
  if (!(await lstat(parent)).isDirectory()) throw new Error("The local TLS parent path must be a real directory.");
  // A directory already in use may have another developer's certificate.
  await mkdir(path, { mode: 0o700 });
  const cert = join(path, "localhost.crt");
  const key = join(path, "localhost.key");
  const config = join(path, "openssl.conf");
  try {
    await writeFile(config, configuration, { flag: "wx", mode: 0o600 });
    await run("/usr/bin/openssl", [
      "req", "-x509", "-newkey", "rsa:2048", "-nodes", "-sha256", "-days", "30",
      "-config", config, "-keyout", key, "-out", cert,
    ]);
    await chmod(key, 0o600);
    const certificate = new X509Certificate(await readFile(cert));
    await writeFile(join(path, "owner.json"), JSON.stringify({
      owner, fingerprint: fingerprint(certificate),
    }) + "\n", { flag: "wx", mode: 0o600 });
    await rm(config);
  } catch (error) {
    await rm(config, { force: true });
    await removeGeneratedFiles(path);
    throw error;
  }
}

async function readOwnedCertificate(path) {
  const directoryInfo = await fileInfo(path);
  if (!directoryInfo) return undefined;
  const cert = join(path, "localhost.crt");
  const key = join(path, "localhost.key");
  const marker = join(path, "owner.json");
  if (!directoryInfo.isDirectory() ||
      !(await fileInfo(cert))?.isFile() ||
      !(await fileInfo(marker))?.isFile()) {
    throw new Error("Existing .local/https files do not belong to this checkout.");
  }
  const certificate = new X509Certificate(await readFile(cert));
  const metadata = JSON.parse(await readFile(marker, "utf8"));
  const hash = fingerprint(certificate);
  const keyInfo = await fileInfo(key);
  const keyMatches = keyInfo?.isFile() && certificate.checkPrivateKey(createPrivateKey(await readFile(key)));
  if (metadata.owner !== owner || metadata.fingerprint !== hash || certificate.ca ||
      !certificate.verify(certificate.publicKey) || !certificate.checkHost("localhost") ||
      !certificate.checkIP("127.0.0.1") || !certificate.checkIP("::1") ||
      (keyInfo && !keyMatches)) {
    throw new Error("Existing .local/https files do not belong to this checkout.");
  }
  return { cert, certificate, hash, keyInfo };
}

async function existsInKeychain(keychain, hash) {
  const { stdout } = await run("/usr/bin/security", [
    "find-certificate", "-a", "-Z", "-c", "localhost", keychain,
  ]);
  return stdout.split("\n").some(line => line.trim() === "SHA-256 hash: " + hash);
}

async function trusted(keychain, cert) {
  try {
    await run("/usr/bin/security", [
      "verify-cert", "-c", cert, "-p", "ssl", "-n", "localhost", "-L", "-q", "-k", keychain,
    ]);
    return true;
  } catch (error) {
    if (typeof error.code !== "number") throw error;
    return false;
  }
}

// trustd can briefly return the previous result after security writes trust.
export async function verifyAfterTrustWrite(check, wait = delay) {
  if (await check()) return true;
  for (const milliseconds of [250, 750, 1500, 2500]) {
    await wait(milliseconds);
    if (await check()) return true;
  }
  return false;
}

async function manageCertificate(action) {
  if (process.platform !== "darwin") throw new Error("Local certificate trust setup requires macOS.");
  if (!["install", "verify", "remove"].includes(action)) throw new Error("Expected install, verify, or remove.");
  const loginKeychain = join(homedir(), "Library", "Keychains", "login.keychain-db");
  let owned = await readOwnedCertificate(directory);
  if (!owned && action === "install") {
    await createLocalCertificate(directory);
    owned = await readOwnedCertificate(directory);
  }
  if (action === "remove") {
    if (!owned) return;
    if (await existsInKeychain(loginKeychain, owned.hash)) {
      await run("/usr/bin/security", ["delete-certificate", "-t", "-Z", owned.hash, loginKeychain]);
      if (await existsInKeychain(loginKeychain, owned.hash)) {
        throw new Error("The localhost certificate is still in the login keychain.");
      }
    }
    await removeGeneratedFiles(directory);
    console.log("Removed this checkout’s localhost certificate and project files.");
    return;
  }
  if (!owned) throw new Error("Run npm run certs:install to set up localhost HTTPS.");
  if (!owned.keyInfo || (owned.keyInfo.mode & 0o777) !== 0o600) {
    throw new Error("The localhost private key is missing or has changed permissions. Run npm run certs:remove and npm run certs:install.");
  }
  if (Date.now() >= Date.parse(owned.certificate.validTo)) {
    throw new Error("The localhost certificate has expired. Run npm run certs:remove and npm run certs:install.");
  }
  const verifyTrust = () => trusted(loginKeychain, owned.cert);
  let confirmed = await verifyTrust();
  if (action === "install" && !confirmed) {
    await run("/usr/bin/security", [
      "add-trusted-cert", "-r", "trustRoot", "-p", "ssl", "-s", "localhost",
      "-k", loginKeychain, owned.cert,
    ]);
    confirmed = await verifyAfterTrustWrite(verifyTrust);
    if (!confirmed) {
      throw new Error("macOS accepted the localhost trust update, but SSL verification still fails after five seconds. Run npm run certs:verify.");
    }
  }
  if (!confirmed) {
    throw new Error("macOS does not trust this certificate for localhost. Run npm run certs:install.");
  }
  console.log("macOS trusts this checkout’s certificate for https://localhost.");
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  process.umask(0o077);
  try {
    await manageCertificate(process.argv[2]);
  } catch (error) {
    console.error(error.message);
    process.exitCode = 1;
  }
}
