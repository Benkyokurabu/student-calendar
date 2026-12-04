import {constants,createCipheriv,publicEncrypt,randomBytes} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';

const source = readFileSync(0);
const key = randomBytes(32);
const iv = randomBytes(12);
const cipher = createCipheriv('aes-256-gcm', key, iv);
const ciphertext = Buffer.concat([cipher.update(source), cipher.final()]);
const encryptedKey = publicEncrypt({
  key: readFileSync(new URL('./transfer-public.pem',import.meta.url)),
  padding: constants.RSA_PKCS1_OAEP_PADDING,
  oaepHash: 'sha256'
}, key);
writeFileSync('encrypted-recording.json', JSON.stringify({
  key: encryptedKey.toString('base64'), iv: iv.toString('base64'),
  tag: cipher.getAuthTag().toString('base64'), body: ciphertext.toString('base64')
}));

