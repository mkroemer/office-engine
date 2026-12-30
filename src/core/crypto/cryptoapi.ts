/**
 * The RC4 encryptions of .doc, .xls and .ppt files ([MS-OFFCRYPTO]): RC4 CryptoAPI (2.3.5), of Office XP and later, and
 * the 40-bit RC4 before it (2.3.6), of .doc and .xls files of Office 97 and 2000. The description of the encryption,
 * the check of a password against it, and the cipher of each block of the file.
 *
 * The description is whatever the file's author wrote: each size is checked before it is used.
 */
import { PASSWORD_MESSAGE, PasswordError } from '../filetype'
import { md5 } from './md5'
import { concat, DEFAULT_PASSWORD, le32, same, utf16 } from './office'
import { Rc4 } from './rc4'
import { newHash } from './sha'

const ALG_RC4 = 0x6801
const ALG_SHA1 = 0x8004

export interface Rc4Encryption {
  /** the cipher of a block, from the start of its key stream */
  block(n: number): Rc4
  /** it took the password given: what is written has none */
  byPassword: boolean
}

/** what the methods differ in */
interface Method {
  hash(data: Uint8Array): Uint8Array
  /** the keys of a password: of each block */
  keys(password: string): (n: number) => Uint8Array
  /** random bytes and their hash, both encrypted: with the right password the one is the other's */
  verifier: Uint8Array
  verifierHash: Uint8Array
}

const sha1 = (data: Uint8Array) => newHash('SHA1').update(data).digest()
const damaged = () => new Error('The file is damaged: the description of its encryption cannot be read')

/**
 * `info`: the description, from its version on. Fails with a `PasswordError` when a password would open the file but
 * none was given, or another one; with an ordinary error for an encryption not read here (so none is asked for).
 */
export function openRc4(info: Uint8Array, password: string | undefined): Rc4Encryption {
  if (info.length < 12) throw damaged()
  const dv = new DataView(info.buffer, info.byteOffset, info.byteLength)
  const major = dv.getUint16(0, true)
  const minor = dv.getUint16(2, true)
  const old = major === 1 && minor === 1
  if (!old && (major < 2 || major > 4 || minor !== 2)) throw new Error(PASSWORD_MESSAGE)
  const { hash, keys, verifier, verifierHash } = old ? rc40(info) : cryptoApi(info, dv)

  const open = (pw: string): ((n: number) => Rc4) | null => {
    const key = keys(pw)
    // one key stream over the verifier and then its hash
    const cipher = new Rc4(key(0))
    return same(hash(cipher.apply(verifier.slice())), cipher.apply(verifierHash.slice())) ? (n) => new Rc4(key(n)) : null
  }
  const { opened, byPassword } = tryPasswords(open, password)
  return { block: opened, byPassword }
}

/** What `open` gives (null: not the password) for Excel's own password, or else for the one given (`byPassword`). */
export function tryPasswords<T>(open: (password: string) => T | null, password: string | undefined): { opened: T; byPassword: boolean } {
  const unasked = open(DEFAULT_PASSWORD)
  if (unasked) return { opened: unasked, byPassword: false }
  if (password === undefined) throw new PasswordError('password-required')
  const opened = open(password)
  if (!opened) throw new PasswordError('wrong-password')
  return { opened, byPassword: true }
}

/** the 40-bit RC4: salt, verifier and its hash, 16 bytes each */
function rc40(info: Uint8Array): Method {
  if (info.length < 52) throw damaged()
  const salt = info.subarray(4, 20)
  return {
    hash: md5,
    keys(password) {
      const part = concat(md5(utf16(password)).subarray(0, 5), salt)
      const all = new Uint8Array(part.length * 16)
      for (let i = 0; i < 16; i++) all.set(part, i * part.length)
      const base = md5(all).subarray(0, 5)
      return (n) => md5(concat(base, le32(new Uint8Array(4), n)))
    },
    verifier: info.subarray(20, 36),
    verifierHash: info.subarray(36, 52),
  }
}

function cryptoApi(info: Uint8Array, dv: DataView): Method {
  // EncryptionHeader: 32 bytes and the provider's name, then the EncryptionVerifier: salt size, salt, verifier, hash size, hash
  const headerSize = dv.getUint32(8, true)
  const at = 12 + headerSize
  if (headerSize < 32 || at + 60 > info.length) throw damaged()
  const algId = dv.getUint32(20, true)
  const hashId = dv.getUint32(24, true)
  // (0: what the flags say, which for this version is RC4 and SHA-1)
  if ((algId && algId !== ALG_RC4) || (hashId && hashId !== ALG_SHA1)) throw new Error(PASSWORD_MESSAGE)
  const keyBits = dv.getUint32(28, true) || 40
  if (keyBits < 40 || keyBits > 128 || keyBits % 8) throw damaged()
  if (dv.getUint32(at, true) !== 16 || dv.getUint32(at + 36, true) !== 20) throw damaged()
  const salt = info.subarray(at + 4, at + 20)

  return {
    hash: sha1,
    keys(password) {
      const h0 = sha1(concat(salt, utf16(password)))
      return (n) => {
        const key = sha1(concat(h0, le32(new Uint8Array(4), n))).subarray(0, keyBits / 8)
        // a 40-bit key is 16 bytes to RC4, the rest zeros (2.3.5.2)
        return keyBits === 40 ? concat(key, new Uint8Array(11)) : key
      }
    },
    verifier: info.subarray(at + 20, at + 36),
    verifierHash: info.subarray(at + 40, at + 60),
  }
}
