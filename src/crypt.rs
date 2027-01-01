//! Files protected with a password: the encryption of Excel's and OpenDocument's files.
//!
//! * .xlsx: a compound file holding the encrypted package (MS-OFFCRYPTO). "Agile" encryption, which
//!   Excel 2010 and later use, is read and written (AES-256, SHA-512); "Standard", of Excel 2007, is read.
//! * .xls: the records of the Workbook stream are encrypted in place with RC4, which is weak but all
//!   that these files have. All three kinds are read, and the strongest (128 bits) is written.
//! * .ods: each part of the package is encrypted (ODF 1.2: AES-256, PBKDF2), or, as LibreOffice's newer
//!   files have it, the package as a whole (AES-GCM, Argon2id). Both are read, and the first is written,
//!   as more programs know it.

use crate::io::xlsx_styles::{Node, parse_xml};
use aes::cipher::{BlockDecrypt, BlockDecryptMut, BlockEncrypt, BlockEncryptMut, KeyInit, KeyIvInit, block_padding::NoPadding, generic_array::GenericArray};
use base64::Engine;
use base64::engine::general_purpose::STANDARD as B64;
use sha2::Digest;
use std::io::{Read, Write};
use std::path::{Path, PathBuf};

/// What `io::open` says when a file needs a password, and when the one given isn't right.
pub const NEEDED: &str = "This file is protected with a password.";
pub const WRONG: &str = "The password you typed isn't correct. Check that Caps Lock is off, and use the same capital letters as when it was set.";
const UNKNOWN: &str = "This file is protected with a kind of encryption that Tabula doesn't know.";
const DAMAGED: &str = "This file has been damaged, or changed since it was protected with a password.";
/// Excel protects some files that open freely with this password, and tries it before asking.
const FREE: &str = "VelvetSweatshop";
/// How many times the password is hashed: what makes guessing slow (Excel's own number).
const SPIN: u32 = 100_000;

pub fn random<const N: usize>() -> [u8; N] {
    let mut b = [0; N];
    getrandom::fill(&mut b).expect("random numbers");
    b
}

pub fn utf16(s: &str) -> Vec<u8> {
    s.encode_utf16().flat_map(|c| c.to_le_bytes()).collect()
}

/// Whether two digests are the same, without the time taken saying how much of them is.
pub fn same(a: &[u8], b: &[u8]) -> bool {
    a.len() == b.len() && a.iter().zip(b).fold(0, |x, (p, q)| x | (p ^ q)) == 0
}

// ---- digests ----

#[derive(Clone, Copy, PartialEq, Debug)]
pub enum Hash {
    Md5,
    Sha1,
    Sha256,
    Sha384,
    Sha512,
}

impl Hash {
    /// By its name in Excel's files, "SHA512" or "SHA-512".
    pub fn named(n: &str) -> Option<Hash> {
        Some(match n.to_uppercase().replace('-', "").as_str() {
            "MD5" => Hash::Md5,
            "SHA1" => Hash::Sha1,
            "SHA256" => Hash::Sha256,
            "SHA384" => Hash::Sha384,
            "SHA512" => Hash::Sha512,
            _ => return None,
        })
    }

    pub fn of(self, parts: &[&[u8]]) -> Vec<u8> {
        fn run<D: Digest>(parts: &[&[u8]]) -> Vec<u8> {
            let mut d = D::new();
            parts.iter().for_each(|p| d.update(p));
            d.finalize().to_vec()
        }
        match self {
            Hash::Md5 => run::<md5::Md5>(parts),
            Hash::Sha1 => run::<sha1::Sha1>(parts),
            Hash::Sha256 => run::<sha2::Sha256>(parts),
            Hash::Sha384 => run::<sha2::Sha384>(parts),
            Hash::Sha512 => run::<sha2::Sha512>(parts),
        }
    }

    pub fn hmac(self, key: &[u8], parts: &[&[u8]]) -> Vec<u8> {
        let size = if matches!(self, Hash::Sha384 | Hash::Sha512) { 128 } else { 64 };
        let mut k = if key.len() > size { self.of(&[key]) } else { key.to_vec() };
        k.resize(size, 0);
        let pad = |x: u8| k.iter().map(|b| b ^ x).collect::<Vec<u8>>();
        let (i, o) = (pad(0x36), pad(0x5C));
        let inner = self.of(&[&[&i[..]], parts].concat());
        self.of(&[&o, &inner])
    }

    /// A password hashed over and over, with the number of the turn before what's hashed (as files are
    /// encrypted) or after it (as sheets are protected).
    pub fn spun(self, salt: &[u8], password: &str, turns: u32, before: bool) -> Vec<u8> {
        let mut h = self.of(&[salt, &utf16(password)]);
        for i in 0..turns.min(10_000_000) {
            let n = i.to_le_bytes();
            h = if before { self.of(&[&n, &h]) } else { self.of(&[&h, &n]) };
        }
        h
    }
}

// ---- ciphers ----

/// AES in CBC mode over whole blocks.
fn cbc(encrypt: bool, key: &[u8], iv: &[u8], data: &mut [u8]) -> Option<()> {
    let n = data.len() / 16 * 16;
    macro_rules! run {
        ($t:ty) => {
            if encrypt {
                cbc::Encryptor::<$t>::new_from_slices(key, iv).ok()?.encrypt_padded_mut::<NoPadding>(&mut data[..n], n).ok()?;
            } else {
                cbc::Decryptor::<$t>::new_from_slices(key, iv).ok()?.decrypt_padded_mut::<NoPadding>(&mut data[..n]).ok()?;
            }
        };
    }
    match key.len() {
        16 => run!(aes::Aes128),
        24 => run!(aes::Aes192),
        32 => run!(aes::Aes256),
        _ => return None,
    }
    Some(())
}

/// AES a block at a time, as Excel 2007's files have it.
fn ecb(encrypt: bool, key: &[u8], data: &mut [u8]) -> Option<()> {
    macro_rules! run {
        ($t:ty) => {{
            let c = <$t>::new_from_slice(key).ok()?;
            for b in data.chunks_exact_mut(16) {
                let b = GenericArray::from_mut_slice(b);
                if encrypt { c.encrypt_block(b) } else { c.decrypt_block(b) }
            }
        }};
    }
    match key.len() {
        16 => run!(aes::Aes128),
        24 => run!(aes::Aes192),
        32 => run!(aes::Aes256),
        _ => return None,
    }
    Some(())
}

struct Rc4 {
    s: [u8; 256],
    i: u8,
    j: u8,
}

impl Rc4 {
    fn new(key: &[u8]) -> Rc4 {
        let mut s: [u8; 256] = std::array::from_fn(|i| i as u8);
        let mut j = 0u8;
        for i in 0..256 {
            j = j.wrapping_add(s[i]).wrapping_add(key[i % key.len()]);
            s.swap(i, j as usize);
        }
        Rc4 { s, i: 0, j: 0 }
    }

    fn next(&mut self) -> u8 {
        self.i = self.i.wrapping_add(1);
        self.j = self.j.wrapping_add(self.s[self.i as usize]);
        self.s.swap(self.i as usize, self.j as usize);
        self.s[self.s[self.i as usize].wrapping_add(self.s[self.j as usize]) as usize]
    }

    fn run(&mut self, d: &mut [u8]) {
        d.iter_mut().for_each(|b| *b ^= self.next());
    }
}

// ---- a private place for the opened package ----

/// A folder only this user can look into, kept in memory where the system has room for that, and
/// removed when done with: the readers and writers work on files, and what's in a protected
/// workbook shouldn't be left on the disk.
pub struct Private(PathBuf);

impl Private {
    fn made_in(d: &Path) -> Option<Private> {
        use std::os::unix::fs::DirBuilderExt;
        let p = d.join(format!("tabula-{}", random::<12>().iter().map(|b| format!("{:02x}", b)).collect::<String>()));
        std::fs::DirBuilder::new().mode(0o700).create(&p).ok()?;
        Some(Private(p))
    }

    fn places() -> impl Iterator<Item = PathBuf> {
        std::env::var_os("XDG_RUNTIME_DIR").map(PathBuf::from).into_iter().chain([PathBuf::from("/dev/shm"), std::env::temp_dir()]).filter(|d| d.is_absolute())
    }

    /// Runs `f` with a path in a private folder, trying another place if it runs out of room.
    pub fn with<T>(name: &str, mut f: impl FnMut(&Path) -> Result<T, String>) -> Result<T, String> {
        let mut last = "There's nowhere to keep the file while it's worked on.".to_string();
        for d in Private::places() {
            let Some(p) = Private::made_in(&d) else { continue };
            match f(&p.0.join(name)) {
                Err(e) if e.contains("os error 28") || e.contains("os error 122") => last = e,
                r => return r,
            }
        }
        Err(last)
    }
}

impl Drop for Private {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

// ---- opening ----

/// The file with its protection taken off, ready to read as usual, and the password if it needed
/// one. None if it isn't protected.
pub fn unlock(path: &Path, ext: &str, password: Option<&str>) -> Result<Option<(Vec<u8>, Option<String>)>, String> {
    let mut f = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut head = vec![];
    Read::by_ref(&mut f).take(8).read_to_end(&mut head).map_err(|e| e.to_string())?;
    let all = |mut f: std::fs::File| -> Result<Vec<u8>, String> {
        let mut b = head.clone();
        f.read_to_end(&mut b).map_err(|e| e.to_string())?;
        Ok(b)
    };
    let compound = head == [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    let open: Box<dyn Fn(&str) -> Result<Option<Vec<u8>>, String>> = match ext {
        "xlsx" | "xlsm" if compound => {
            let mut c = cfb::CompoundFile::open(std::io::Cursor::new(all(f)?)).map_err(|e| e.to_string())?;
            let mut part = |n: &str| -> Result<Vec<u8>, String> {
                let mut b = vec![];
                c.open_stream(n).and_then(|mut s| s.read_to_end(&mut b)).map_err(|_| "This isn't a workbook that Tabula can open, whatever its name says.".to_string())?;
                Ok(b)
            };
            let (info, package) = (part("/EncryptionInfo")?, part("/EncryptedPackage")?);
            Box::new(move |p| package_open(&info, &package, p))
        }
        "xls" if compound => {
            let b = all(f)?;
            let mut c = cfb::CompoundFile::open(std::io::Cursor::new(b.clone())).map_err(|e| e.to_string())?;
            let Some(name) = ["/Workbook", "/Book"].into_iter().find(|n| c.is_stream(n)) else { return Ok(None) };
            let mut s = vec![];
            c.open_stream(name).and_then(|mut x| x.read_to_end(&mut s)).map_err(|e| e.to_string())?;
            let Some(pass) = file_pass(&s) else { return Ok(None) };
            Box::new(move |p| {
                let mut plain = s.clone();
                if !xls_open(&mut plain, &pass, p)? {
                    return Ok(None);
                }
                let mut c = cfb::CompoundFile::open(std::io::Cursor::new(b.clone())).map_err(|e| e.to_string())?;
                c.open_stream(name).and_then(|mut x| x.write_all(&plain)).map_err(|e| e.to_string())?;
                c.flush().map_err(|e| e.to_string())?;
                Ok(Some(c.into_inner().into_inner()))
            })
        }
        "ods" if head.starts_with(b"PK") => {
            let Some(mut z) = zip::ZipArchive::new(std::fs::File::open(path).map_err(|e| e.to_string())?).ok() else { return Ok(None) };
            let mut manifest = String::new();
            if z.by_name("META-INF/manifest.xml").ok().and_then(|mut m| m.read_to_string(&mut manifest).ok()).is_none() || !manifest.contains("encryption-data") {
                return Ok(None);
            }
            let Some(password) = password else { return Err(NEEDED.into()) };
            return ods_open(z, &manifest, password).map(|b| Some((b, Some(password.to_string()))));
        }
        _ => return Ok(None),
    };
    if let Some(b) = open(FREE)? {
        return Ok(Some((b, None)));
    }
    let Some(password) = password else { return Err(NEEDED.into()) };
    match open(password)? {
        Some(b) => Ok(Some((b, Some(password.to_string())))),
        None => Err(WRONG.into()),
    }
}

fn u16a(b: &[u8], i: usize) -> Option<u16> {
    b.get(i..i + 2).map(|x| u16::from_le_bytes([x[0], x[1]]))
}

fn u32a(b: &[u8], i: usize) -> Option<u32> {
    b.get(i..i + 4).map(|x| u32::from_le_bytes([x[0], x[1], x[2], x[3]]))
}

// ---- .xlsx ----

/// What each key made from the password is for.
const VERIFIER_INPUT: [u8; 8] = [0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79];
const VERIFIER_VALUE: [u8; 8] = [0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E];
const KEY_VALUE: [u8; 8] = [0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6];
const HMAC_KEY: [u8; 8] = [0x5F, 0xB2, 0xAD, 0x01, 0x0C, 0xB9, 0xE1, 0xF6];
const HMAC_VALUE: [u8; 8] = [0xA0, 0x67, 0x7F, 0x02, 0xB2, 0x2C, 0x84, 0x33];
const SEGMENT: usize = 4096;

fn fitted(mut v: Vec<u8>, n: usize) -> Vec<u8> {
    v.resize(n, 0x36);
    v
}

struct Agile {
    hash: Hash,
    key_len: usize,
    block: usize,
    salt: Vec<u8>,
}

impl Agile {
    fn read(n: &Node) -> Option<Agile> {
        if n.get("cipherAlgorithm") != Some("AES") || n.get("cipherChaining") != Some("ChainingModeCBC") {
            return None;
        }
        Some(Agile {
            hash: Hash::named(n.get("hashAlgorithm")?)?,
            key_len: n.num::<usize>("keyBits")? / 8,
            block: n.num::<usize>("blockSize").filter(|b| *b == 16)?,
            salt: B64.decode(n.get("saltValue")?).ok()?,
        })
    }

    fn iv(&self, with: &[u8]) -> Vec<u8> {
        fitted(self.hash.of(&[&self.salt, with]), self.block)
    }
}

fn read_node(xml: &[u8], name: &str) -> Option<Node> {
    let mut v = vec![];
    let n = parse_xml(xml)?;
    n.find_all(name, &mut v);
    v.into_iter().next().cloned()
}

/// The package, or None if the password isn't right.
fn package_open(info: &[u8], package: &[u8], password: &str) -> Result<Option<Vec<u8>>, String> {
    let (major, minor) = (u16a(info, 0).ok_or(DAMAGED)?, u16a(info, 2).ok_or(DAMAGED)?);
    if (major, minor) != (4, 4) {
        return if minor == 2 { standard_open(info, package, password) } else { Err(UNKNOWN.into()) };
    }
    let xml = &info[8.min(info.len())..];
    let (data, by_password) = (read_node(xml, "keyData").ok_or(UNKNOWN)?, read_node(xml, "encryptedKey").ok_or(UNKNOWN)?);
    let (d, p) = (Agile::read(&data).ok_or(UNKNOWN)?, Agile::read(&by_password).ok_or(UNKNOWN)?);
    let b64 = |n: &Node, k: &str| n.get(k).and_then(|v| B64.decode(v).ok()).ok_or(DAMAGED);
    let spun = p.hash.spun(&p.salt, password, by_password.num("spinCount").ok_or(UNKNOWN)?, true);
    let from_password = |what: [u8; 8], name: &str| -> Result<Vec<u8>, String> {
        let mut v = b64(&by_password, name)?;
        cbc(false, &fitted(p.hash.of(&[&spun, &what]), p.key_len), &fitted(p.salt.clone(), p.block), &mut v).ok_or(UNKNOWN)?;
        Ok(v)
    };
    let size = |n: &Node, k: &str| n.num::<usize>(k).ok_or(DAMAGED);
    let mut input = from_password(VERIFIER_INPUT, "encryptedVerifierHashInput")?;
    input.truncate(size(&by_password, "saltSize")?);
    let mut value = from_password(VERIFIER_VALUE, "encryptedVerifierHashValue")?;
    value.truncate(size(&by_password, "hashSize")?);
    if !same(&p.hash.of(&[&input]), &value) {
        return Ok(None);
    }
    let mut key = from_password(KEY_VALUE, "encryptedKeyValue")?;
    key.truncate(d.key_len);
    if let Some(i) = read_node(xml, "dataIntegrity") {
        let n = size(&data, "hashSize")?;
        let part = |what: [u8; 8], name: &str| -> Result<Vec<u8>, String> {
            let mut v = b64(&i, name)?;
            cbc(false, &key, &d.iv(&what), &mut v).ok_or(UNKNOWN)?;
            v.truncate(n);
            Ok(v)
        };
        if !same(&d.hash.hmac(&part(HMAC_KEY, "encryptedHmacKey")?, &[package]), &part(HMAC_VALUE, "encryptedHmacValue")?) {
            return Err(DAMAGED.into());
        }
    }
    let len = u32a(package, 0).ok_or(DAMAGED)? as usize | (u32a(package, 4).ok_or(DAMAGED)? as usize) << 32;
    let mut out = package[8..].to_vec();
    for (i, s) in out.chunks_mut(SEGMENT).enumerate() {
        cbc(false, &key, &d.iv(&(i as u32).to_le_bytes()), s).ok_or(UNKNOWN)?;
    }
    out.truncate(len);
    Ok(Some(out))
}

/// The key of Excel 2007's encryption.
fn standard_key(salt: &[u8], password: &str, len: usize) -> Vec<u8> {
    let h = Hash::Sha1.spun(salt, password, 50_000, true);
    let h = Hash::Sha1.of(&[&h, &[0; 4]]);
    let half = |x: u8| {
        let mut b = [x; 64];
        b.iter_mut().zip(&h).for_each(|(b, h)| *b ^= h);
        Hash::Sha1.of(&[&b])
    };
    let mut k = [half(0x36), half(0x5C)].concat();
    k.truncate(len);
    k
}

fn standard_open(info: &[u8], package: &[u8], password: &str) -> Result<Option<Vec<u8>>, String> {
    let head = u32a(info, 8).ok_or(DAMAGED)? as usize;
    let (alg, bits) = (u32a(info, 12 + 8).ok_or(DAMAGED)?, u32a(info, 12 + 16).ok_or(DAMAGED)? as usize);
    if !matches!(alg, 0x660E..=0x6610) {
        return Err(UNKNOWN.into());
    }
    let v = info.get(12 + head..).ok_or(DAMAGED)?;
    let (salt, mut input, mut value) = (v.get(4..20).ok_or(DAMAGED)?, v.get(20..36).ok_or(DAMAGED)?.to_vec(), v.get(40..72).ok_or(DAMAGED)?.to_vec());
    let key = standard_key(salt, password, bits / 8);
    ecb(false, &key, &mut input).ok_or(UNKNOWN)?;
    ecb(false, &key, &mut value).ok_or(UNKNOWN)?;
    if !same(&Hash::Sha1.of(&[&input]), &value[..20]) {
        return Ok(None);
    }
    let len = u32a(package, 0).ok_or(DAMAGED)? as usize;
    let mut out = package.get(8..).ok_or(DAMAGED)?.to_vec();
    ecb(false, &key, &mut out).ok_or(UNKNOWN)?;
    out.truncate(len);
    Ok(Some(out))
}

/// Excel's string of the DataSpaces parts: its length in bytes, then UTF-16 padded to four bytes.
fn lp(s: &str) -> Vec<u8> {
    let u = utf16(s);
    let mut v = (u.len() as u32).to_le_bytes().to_vec();
    v.extend(&u);
    v.resize(v.len().div_ceil(4) * 4, 0);
    v
}

/// An .xlsx package protected with a password, as Excel 2013 and later write it.
pub fn lock_xlsx(plain: &[u8], password: &str) -> Result<Vec<u8>, String> {
    let hash = Hash::Sha512;
    let d = Agile { hash, key_len: 32, block: 16, salt: random::<16>().to_vec() };
    let key = random::<32>();
    let bad = || "The file couldn't be encrypted.".to_string();

    let mut package = (plain.len() as u64).to_le_bytes().to_vec();
    package.reserve(plain.len() + 16);
    package.extend(plain);
    package.resize(8 + plain.len().div_ceil(16) * 16, 0);
    for (i, s) in package[8..].chunks_mut(SEGMENT).enumerate() {
        cbc(true, &key, &d.iv(&(i as u32).to_le_bytes()), s).ok_or_else(bad)?;
    }
    let under_key = |what: [u8; 8], v: &[u8]| -> Result<String, String> {
        let mut v = v.to_vec();
        cbc(true, &key, &d.iv(&what), &mut v).ok_or_else(bad)?;
        Ok(B64.encode(v))
    };
    let mac_key = random::<64>();
    let (mk, mv) = (under_key(HMAC_KEY, &mac_key)?, under_key(HMAC_VALUE, &hash.hmac(&mac_key, &[&package]))?);

    let salt = random::<16>();
    let spun = hash.spun(&salt, password, SPIN, true);
    let under_password = |what: [u8; 8], v: &[u8]| -> Result<String, String> {
        let mut v = v.to_vec();
        cbc(true, &fitted(hash.of(&[&spun, &what]), 32), &salt, &mut v).ok_or_else(bad)?;
        Ok(B64.encode(v))
    };
    let input = random::<16>();
    let (vi, vv, kv) = (under_password(VERIFIER_INPUT, &input)?, under_password(VERIFIER_VALUE, &hash.of(&[&input]))?, under_password(KEY_VALUE, &key)?);
    let kind = "blockSize=\"16\" keyBits=\"256\" hashSize=\"64\" cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA512\"";
    let mut info = vec![4, 0, 4, 0, 0x40, 0, 0, 0];
    info.extend(
        format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<encryption xmlns=\"http://schemas.microsoft.com/office/2006/encryption\" xmlns:p=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\" xmlns:c=\"http://schemas.microsoft.com/office/2006/keyEncryptor/certificate\"><keyData saltSize=\"16\" {kind} saltValue=\"{}\"/><dataIntegrity encryptedHmacKey=\"{mk}\" encryptedHmacValue=\"{mv}\"/><keyEncryptors><keyEncryptor uri=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\"><p:encryptedKey spinCount=\"{SPIN}\" saltSize=\"16\" {kind} saltValue=\"{}\" encryptedVerifierHashInput=\"{vi}\" encryptedVerifierHashValue=\"{vv}\" encryptedKeyValue=\"{kv}\"/></keyEncryptor></keyEncryptors></encryption>",
            B64.encode(&d.salt),
            B64.encode(salt)
        )
        .bytes(),
    );

    // the parts that say how the package is wrapped up
    let version: Vec<u8> = [1u16, 0, 1, 0, 1, 0].iter().flat_map(|v| v.to_le_bytes()).collect();
    let spaces = [lp("Microsoft.Container.DataSpaces"), version.clone()].concat();
    let entry = [1u32.to_le_bytes().to_vec(), 0u32.to_le_bytes().to_vec(), lp("EncryptedPackage"), lp("StrongEncryptionDataSpace")].concat();
    let map = [8u32.to_le_bytes().to_vec(), 1u32.to_le_bytes().to_vec(), (entry.len() as u32 + 4).to_le_bytes().to_vec(), entry].concat();
    let space = [8u32.to_le_bytes().to_vec(), 1u32.to_le_bytes().to_vec(), lp("StrongEncryptionTransform")].concat();
    let id = lp("{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}");
    let transform = [(8 + id.len() as u32).to_le_bytes().to_vec(), 1u32.to_le_bytes().to_vec(), id, lp("Microsoft.Container.EncryptionTransform"), version, vec![0; 12], 4u32.to_le_bytes().to_vec()].concat();

    let e = |e: std::io::Error| e.to_string();
    let mut c = cfb::CompoundFile::create_with_version(cfb::Version::V3, std::io::Cursor::new(vec![])).map_err(e)?;
    c.create_storage_all("/\u{6}DataSpaces/DataSpaceInfo").map_err(e)?;
    c.create_storage_all("/\u{6}DataSpaces/TransformInfo/StrongEncryptionTransform").map_err(e)?;
    for (n, b) in [
        ("/\u{6}DataSpaces/Version", &spaces),
        ("/\u{6}DataSpaces/DataSpaceMap", &map),
        ("/\u{6}DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace", &space),
        ("/\u{6}DataSpaces/TransformInfo/StrongEncryptionTransform/\u{6}Primary", &transform),
        ("/EncryptionInfo", &info),
        ("/EncryptedPackage", &package),
    ] {
        c.create_stream(n).map_err(e)?.write_all(b).map_err(e)?;
    }
    c.flush().map_err(e)?;
    Ok(c.into_inner().into_inner())
}

// ---- .xls ----

/// The most characters a password for an .xls file can have, as Excel has it.
pub const XLS_LONGEST: usize = 15;
const FILEPASS: u16 = 0x2F;
/// Where the key changes.
const XLS_BLOCK: usize = 1024;

/// A workbook's FILEPASS record.
fn file_pass(s: &[u8]) -> Option<Vec<u8>> {
    let mut at = 0;
    loop {
        let (id, len) = (u16a(s, at)?, u16a(s, at + 2)? as usize);
        match id {
            FILEPASS => return s.get(at + 4..at + 4 + len).map(|b| b.to_vec()),
            0x0A => return None,
            _ => at += 4 + len,
        }
    }
}

enum XlsKey {
    Xor([u8; 16]),
    /// The five bytes the keys come from
    Rc4([u8; 5]),
    Crypto { hash: Vec<u8>, len: usize },
}

impl XlsKey {
    fn block(&self, n: u32) -> Rc4 {
        match self {
            XlsKey::Rc4(k) => Rc4::new(&Hash::Md5.of(&[k, &n.to_le_bytes()])),
            XlsKey::Crypto { hash, len } => {
                let mut k = Hash::Sha1.of(&[hash, &n.to_le_bytes()]);
                k.truncate(*len);
                if *len == 5 {
                    k.resize(16, 0);
                }
                Rc4::new(&k)
            }
            XlsKey::Xor(_) => unreachable!(),
        }
    }

    /// Encrypts or decrypts a workbook stream in place.
    fn run(&self, s: &mut [u8]) {
        let mut at = 0;
        let mut block = u32::MAX;
        let mut c = Rc4::new(&[0]);
        while let (Some(id), Some(len)) = (u16a(s, at), u16a(s, at + 2)) {
            let (start, end) = (at + 4, (at + 4 + len as usize).min(s.len()));
            // records that stay as they are: those needed before the password's known
            let skip = match id {
                0x0809 | FILEPASS | 0x0194 | 0x0195 | 0x00E1 | 0x0196 | 0x0138 => usize::MAX,
                0x0085 => 4,
                _ => 0,
            };
            match self {
                XlsKey::Xor(a) => {
                    let mut i = start + len as usize;
                    for (k, b) in s[start..end].iter_mut().enumerate() {
                        if k >= skip {
                            *b = (*b ^ a[i % 16]).rotate_right(5);
                        }
                        i += 1;
                    }
                }
                _ => {
                    // the keystream runs through everything, used or not
                    for p in at..end {
                        if (p / XLS_BLOCK) as u32 != block {
                            block = (p / XLS_BLOCK) as u32;
                            c = self.block(block);
                        }
                        let k = c.next();
                        if p >= start && p - start >= skip {
                            s[p] ^= k;
                        }
                    }
                }
            }
            at = end;
            if id == 0 && len == 0 {
                // (padding after the last sheet)
                break;
            }
        }
    }
}

/// Takes the protection off a workbook stream; false if the password isn't right.
fn xls_open(s: &mut [u8], pass: &[u8], password: &str) -> Result<bool, String> {
    let key = match (u16a(pass, 0), u16a(pass, 2), u16a(pass, 4)) {
        (Some(0), Some(key), Some(check)) => {
            let bytes: Vec<u8> = password.chars().map(|c| c as u32 as u8).collect();
            if bytes.is_empty() || bytes.len() > 15 || (xor_key(&bytes), xor_check(&bytes)) != (key, check) {
                return Ok(false);
            }
            XlsKey::Xor(xor_array(&bytes, key))
        }
        (Some(1), Some(1), Some(1)) => {
            let (salt, mut input, mut value) = (pass.get(6..22).ok_or(DAMAGED)?, pass.get(22..38).ok_or(DAMAGED)?.to_vec(), pass.get(38..54).ok_or(DAMAGED)?.to_vec());
            let h = Hash::Md5.of(&[&utf16(password)]);
            let h = Hash::Md5.of(&[&[&h[..5], salt].concat().repeat(16)]);
            let key = XlsKey::Rc4(h[..5].try_into().unwrap());
            let mut c = key.block(0);
            c.run(&mut input);
            c.run(&mut value);
            if !same(&Hash::Md5.of(&[&input]), &value) {
                return Ok(false);
            }
            key
        }
        (Some(1), Some(2..=4), Some(2)) => {
            let head = u32a(pass, 10).ok_or(DAMAGED)? as usize;
            let (alg, bits) = (u32a(pass, 14 + 8).ok_or(DAMAGED)?, u32a(pass, 14 + 16).ok_or(DAMAGED)? as usize);
            if !matches!(alg, 0 | 0x6801) {
                return Err(UNKNOWN.into());
            }
            let v = pass.get(14 + head..).ok_or(DAMAGED)?;
            let (salt, mut input, mut value) = (v.get(4..20).ok_or(DAMAGED)?, v.get(20..36).ok_or(DAMAGED)?.to_vec(), v.get(40..60).ok_or(DAMAGED)?.to_vec());
            let key = XlsKey::Crypto { hash: Hash::Sha1.of(&[salt, &utf16(password)]), len: if bits == 0 { 5 } else { bits / 8 } };
            let mut c = key.block(0);
            c.run(&mut input);
            c.run(&mut value);
            if !same(&Hash::Sha1.of(&[&input]), &value) {
                return Ok(false);
            }
            key
        }
        _ => return Err(UNKNOWN.into()),
    };
    key.run(s);
    // the record that says it's protected becomes one that says nothing
    let mut at = 0;
    while let (Some(id), Some(len)) = (u16a(s, at), u16a(s, at + 2)) {
        if id == FILEPASS {
            s[at..at + 2].copy_from_slice(&0x00EFu16.to_le_bytes());
            break;
        }
        at += 4 + len as usize;
    }
    Ok(true)
}

/// The FILEPASS record for a password, and what encrypts the stream it's in. `xls::write` puts the
/// record in and has the finished stream encrypted.
pub struct XlsLock {
    pub record: Vec<u8>,
    key: XlsKey,
}

impl XlsLock {
    pub fn new(password: &str) -> XlsLock {
        let salt = random::<16>();
        let key = XlsKey::Crypto { hash: Hash::Sha1.of(&[&salt, &utf16(password)]), len: 16 };
        let mut input = random::<16>().to_vec();
        let mut value = Hash::Sha1.of(&[&input]);
        let mut c = key.block(0);
        c.run(&mut input);
        c.run(&mut value);
        let mut head: Vec<u8> = [0x0Cu32, 0, 0x6801, 0x8004, 128, 1, 0, 0].iter().flat_map(|v| v.to_le_bytes()).collect();
        head.extend(utf16("Microsoft Enhanced Cryptographic Provider v1.0\0"));
        let mut r: Vec<u8> = [1u16, 4, 2].iter().flat_map(|v| v.to_le_bytes()).collect();
        r.extend(0x0Cu32.to_le_bytes());
        r.extend((head.len() as u32).to_le_bytes());
        r.extend(head);
        r.extend(16u32.to_le_bytes());
        r.extend(salt);
        r.extend(input);
        r.extend(20u32.to_le_bytes());
        r.extend(value);
        XlsLock { record: r, key }
    }

    pub fn encrypt(&self, stream: &mut [u8]) {
        self.key.run(stream);
    }
}

// the oldest kind, which only hides what's written ("XOR obfuscation")

const PAD: [u8; 15] = [
    0xBB, 0xFF, 0xFF, 0xBA, 0xFF, 0xFF, 0xB9, 0x80, 0x00, 0xBE, 0x0F, 0x00, 0xBF, 0x0F, 0x00,
];
const INITIAL: [u16; 15] = [
    0xE1F0, 0x1D0F, 0xCC9C, 0x84C0, 0x110C, 0x0E10, 0xF1CE, 0x313E, 0x1872, 0xE139, 0xD40F, 0x84F9, 0x280C,
    0xA96A, 0x4EC3,
];
const MATRIX: [u16; 105] = [
    0xAEFC, 0x4DD9, 0x9BB2, 0x2745, 0x4E8A, 0x9D14, 0x2A09, 0x7B61, 0xF6C2, 0xFDA5, 0xEB6B, 0xC6F7, 0x9DCF,
    0x2BBF, 0x4563, 0x8AC6, 0x05AD, 0x0B5A, 0x16B4, 0x2D68, 0x5AD0, 0x0375, 0x06EA, 0x0DD4, 0x1BA8, 0x3750,
    0x6EA0, 0xDD40, 0xD849, 0xA0B3, 0x5147, 0xA28E, 0x553D, 0xAA7A, 0x44D5, 0x6F45, 0xDE8A, 0xAD35, 0x4A4B,
    0x9496, 0x390D, 0x721A, 0xEB23, 0xC667, 0x9CEF, 0x29FF, 0x53FE, 0xA7FC, 0x5FD9, 0x47D3, 0x8FA6, 0x0F6D,
    0x1EDA, 0x3DB4, 0x7B68, 0xF6D0, 0xB861, 0x60E3, 0xC1C6, 0x93AD, 0x377B, 0x6EF6, 0xDDEC, 0x45A0, 0x8B40,
    0x06A1, 0x0D42, 0x1A84, 0x3508, 0x6A10, 0xAA51, 0x4483, 0x8906, 0x022D, 0x045A, 0x08B4, 0x1168, 0x76B4,
    0xED68, 0xCAF1, 0x85C3, 0x1BA7, 0x374E, 0x6E9C, 0x3730, 0x6E60, 0xDCC0, 0xA9A1, 0x4363, 0x86C6, 0x1DAD,
    0x3331, 0x6662, 0xCCC4, 0x89A9, 0x0373, 0x06E6, 0x0DCC, 0x1021, 0x2042, 0x4084, 0x8108, 0x1231, 0x2462,
    0x48C4,
];

/// The 16-bit check of a password, also used for protected sheets.
pub fn xor_check(password: &[u8]) -> u16 {
    let mut v = 0u16;
    for b in password.iter().rev().copied().chain([password.len() as u8]) {
        v = ((v >> 14) & 1 | (v << 1) & 0x7FFF) ^ b as u16;
    }
    v ^ 0xCE4B
}

fn xor_key(password: &[u8]) -> u16 {
    let mut key = INITIAL[password.len() - 1];
    let mut at = MATRIX.len();
    for b in password.iter().rev() {
        for i in 0..7 {
            at -= 1;
            if b << i & 0x40 != 0 {
                key ^= MATRIX[at];
            }
        }
    }
    key
}

fn xor_array(password: &[u8], key: u16) -> [u8; 16] {
    let k = key.to_le_bytes();
    let mut a = [0u8; 16];
    for (i, x) in a.iter_mut().enumerate() {
        let b = password.get(i).copied().unwrap_or_else(|| PAD[i - password.len()]);
        *x = (b ^ k[i % 2]).rotate_right(1);
    }
    a
}

// ---- .ods ----

type Zip = zip::ZipArchive<std::fs::File>;

/// One part's encryption, from the manifest.
struct OdsPart {
    path: String,
    size: usize,
    cipher: String,
    iv: Vec<u8>,
    key: Vec<u8>,
    check: Option<(String, Vec<u8>)>,
}

fn ods_parts(manifest: &str, password: &str) -> Result<Vec<OdsPart>, String> {
    let root = parse_xml(manifest.as_bytes()).ok_or(DAMAGED)?;
    let mut entries = vec![];
    root.find_all("file-entry", &mut entries);
    let mut keys: Vec<((Vec<u8>, String), Vec<u8>)> = vec![];
    let mut out = vec![];
    for e in entries {
        let Some(d) = e.kid("encryption-data") else { continue };
        let (a, k) = (d.kid("algorithm").ok_or(DAMAGED)?, d.kid("key-derivation").ok_or(DAMAGED)?);
        let bytes = |n: &Node, k: &str| n.get(k).and_then(|v| B64.decode(v.trim()).ok()).ok_or(DAMAGED);
        // the password is hashed once before it's worked into a key: SHA-1 unless it says otherwise
        let start = d.kid("start-key-generation");
        let hash = match start.and_then(|s| s.get("start-key-generation-name")) {
            None => Hash::Sha1,
            Some(n) if n.to_lowercase().ends_with("sha1") => Hash::Sha1,
            Some(n) if n.to_lowercase().ends_with("sha256") => Hash::Sha256,
            _ => return Err(UNKNOWN.into()),
        };
        let cipher = a.get("algorithm-name").unwrap_or("").to_lowercase();
        let len: usize = k.num("key-size").unwrap_or(16);
        let salt = bytes(k, "salt")?;
        let turns: u32 = k.num("iteration-count").unwrap_or(1024);
        let how = format!("{} {} {} {}", k.get("key-derivation-name").unwrap_or(""), len, turns, k.get("argon2-memory").unwrap_or(""));
        let key = match keys.iter().find(|x| x.0 == (salt.clone(), how.clone())) {
            Some(x) => x.1.clone(),
            None => {
                let first = hash.of(&[password.as_bytes()]);
                let mut key = vec![0; len.min(64)];
                let name = k.get("key-derivation-name").unwrap_or("").to_lowercase();
                if name.ends_with("argon2id") {
                    let p = argon2::Params::new(k.num("argon2-memory").ok_or(DAMAGED)?, k.num("argon2-iterations").ok_or(DAMAGED)?, k.num("argon2-lanes").ok_or(DAMAGED)?, Some(key.len())).map_err(|_| UNKNOWN)?;
                    argon2::Argon2::new(argon2::Algorithm::Argon2id, argon2::Version::V0x13, p).hash_password_into(&first, &salt, &mut key).map_err(|_| UNKNOWN)?;
                } else if name.ends_with("pbkdf2") {
                    pbkdf2::pbkdf2_hmac::<sha1::Sha1>(&first, &salt, turns.min(100_000_000), &mut key);
                } else {
                    return Err(UNKNOWN.into());
                }
                keys.push(((salt, how), key.clone()));
                key
            }
        };
        out.push(OdsPart {
            path: e.get("full-path").unwrap_or("").to_string(),
            size: e.num("size").unwrap_or(0),
            cipher,
            iv: bytes(a, "initialisation-vector")?,
            key,
            check: d.get("checksum-type").map(|t| t.to_lowercase()).zip(bytes(d, "checksum").ok()),
        });
    }
    Ok(out)
}

/// A part's bytes, still compressed. None if the password isn't right.
fn ods_part_open(p: &OdsPart, mut b: Vec<u8>) -> Result<Option<Vec<u8>>, String> {
    if p.cipher.ends_with("aes256-gcm") {
        use aes_gcm::aead::Aead;
        // (the vector stands before the data as well)
        let Some((iv, data)) = b.split_at_checked(12) else { return Err(DAMAGED.into()) };
        if iv != p.iv {
            return Err(DAMAGED.into());
        }
        let c = aes_gcm::Aes256Gcm::new_from_slice(&p.key).map_err(|_| UNKNOWN)?;
        return Ok(c.decrypt(GenericArray::from_slice(iv), data).ok());
    }
    if p.cipher.contains("blowfish") {
        // feeding back whole blocks of eight bytes
        let c: blowfish::Blowfish = blowfish::Blowfish::new_from_slice(&p.key).map_err(|_| UNKNOWN)?;
        let mut last: [u8; 8] = p.iv.get(..8).ok_or(DAMAGED)?.try_into().unwrap();
        for x in b.chunks_mut(8) {
            let mut k = GenericArray::from(last);
            c.encrypt_block(&mut k);
            for (i, v) in x.iter_mut().enumerate() {
                last[i] = *v;
                *v ^= k[i];
            }
        }
    } else if p.cipher.ends_with("-cbc") {
        if b.is_empty() || b.len() % 16 != 0 || p.iv.len() != 16 {
            return Err(DAMAGED.into());
        }
        cbc(false, &p.key, &p.iv, &mut b).ok_or(UNKNOWN)?;
        let pad = b[b.len() - 1] as usize;
        if pad == 0 || pad > 16 {
            return Ok(None);
        }
        b.truncate(b.len() - pad);
    } else {
        return Err(UNKNOWN.into());
    }
    if let Some((kind, sum)) = &p.check {
        let hash = if kind.contains("sha256") { Hash::Sha256 } else { Hash::Sha1 };
        let part = if kind.contains("1k") { &b[..b.len().min(1024)] } else { &b[..] };
        if !same(&hash.of(&[part]), sum) {
            return Ok(None);
        }
    }
    Ok(Some(b))
}

fn inflate(b: &[u8], size: usize) -> Result<Vec<u8>, String> {
    let mut out = Vec::with_capacity(size.min(1 << 28));
    flate2::read::DeflateDecoder::new(b).read_to_end(&mut out).map_err(|_| DAMAGED.to_string())?;
    Ok(out)
}

fn ods_open(mut z: Zip, manifest: &str, password: &str) -> Result<Vec<u8>, String> {
    let parts = ods_parts(manifest, password)?;
    let raw = |z: &mut Zip, n: &str| -> Result<Vec<u8>, String> {
        let mut b = vec![];
        z.by_name(n).map_err(|_| DAMAGED)?.read_to_end(&mut b).map_err(|e| e.to_string())?;
        Ok(b)
    };
    if let Some(p) = parts.iter().find(|p| p.path == "encrypted-package") {
        // everything in one
        let b = ods_part_open(p, raw(&mut z, "encrypted-package")?)?.ok_or(WRONG)?;
        return if b.starts_with(b"PK") { Ok(b) } else { inflate(&b, p.size) };
    }
    let mut out = zip::ZipWriter::new(std::io::Cursor::new(vec![]));
    let opt = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored).large_file(true);
    let names: Vec<String> = z.file_names().map(|n| n.to_string()).collect();
    for n in names.iter().filter(|n| !n.ends_with('/')) {
        let b = raw(&mut z, n)?;
        let b = match parts.iter().find(|p| p.path == *n) {
            Some(p) => inflate(&ods_part_open(p, b)?.ok_or(WRONG)?, p.size)?,
            None if n == "META-INF/manifest.xml" => {
                // what's said there about encryption no longer holds
                let mut m = manifest.to_string();
                while let (Some(a), Some(e)) = (m.find("<manifest:encryption-data"), m.find("</manifest:encryption-data>")) {
                    if e < a {
                        break;
                    }
                    m.replace_range(a..e + "</manifest:encryption-data>".len(), "");
                }
                m.into_bytes()
            }
            None => b,
        };
        out.start_file(n.as_str(), opt).map_err(|e| e.to_string())?;
        out.write_all(&b).map_err(|e| e.to_string())?;
    }
    Ok(out.finish().map_err(|e| e.to_string())?.into_inner())
}

/// An .ods package with each of its parts protected with a password.
pub fn lock_ods(plain: Vec<u8>, password: &str) -> Result<Vec<u8>, String> {
    let e = |e: zip::result::ZipError| e.to_string();
    let io = |e: std::io::Error| e.to_string();
    let mut z = zip::ZipArchive::new(std::io::Cursor::new(plain)).map_err(e)?;
    let mut manifest = String::new();
    z.by_name("META-INF/manifest.xml").map_err(e)?.read_to_string(&mut manifest).map_err(io)?;
    let salt = random::<16>();
    let mut key = [0; 32];
    pbkdf2::pbkdf2_hmac::<sha1::Sha1>(&Hash::Sha256.of(&[password.as_bytes()]), &salt, SPIN, &mut key);
    let mut out = zip::ZipWriter::new(std::io::Cursor::new(vec![]));
    let opt = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored).large_file(false);
    let names: Vec<String> = (0..z.len()).filter_map(|i| z.by_index(i).ok().map(|f| f.name().to_string())).collect();
    for n in names.iter().filter(|n| !n.ends_with('/') && *n != "META-INF/manifest.xml") {
        let mut b = vec![];
        z.by_name(n).map_err(e)?.read_to_end(&mut b).map_err(io)?;
        if n != "mimetype" {
            let size = b.len();
            let mut d = flate2::write::DeflateEncoder::new(vec![], flate2::Compression::default());
            d.write_all(&b).map_err(io)?;
            b = d.finish().map_err(io)?;
            let sum = Hash::Sha256.of(&[&b[..b.len().min(1024)]]);
            let pad = 16 - b.len() % 16;
            b.resize(b.len() + pad, 0);
            *b.last_mut().unwrap() = pad as u8;
            let iv = random::<16>();
            cbc(true, &key, &iv, &mut b).ok_or("The file couldn't be encrypted.")?;
            let data = format!(
                "<manifest:encryption-data manifest:checksum-type=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#sha256-1k\" manifest:checksum=\"{}\"><manifest:algorithm manifest:algorithm-name=\"http://www.w3.org/2001/04/xmlenc#aes256-cbc\" manifest:initialisation-vector=\"{}\"/><manifest:start-key-generation manifest:start-key-generation-name=\"http://www.w3.org/2000/09/xmldsig#sha256\" manifest:key-size=\"32\"/><manifest:key-derivation manifest:key-derivation-name=\"PBKDF2\" manifest:key-size=\"32\" manifest:iteration-count=\"{SPIN}\" manifest:salt=\"{}\"/></manifest:encryption-data>",
                B64.encode(sum),
                B64.encode(iv),
                B64.encode(salt)
            );
            // its entry in the manifest, or a new one
            let path = n.replace('&', "&amp;").replace('<', "&lt;").replace('"', "&quot;");
            let mark = format!("manifest:full-path=\"{}\"", path);
            let kind = match manifest.find(&mark) {
                Some(at) => {
                    let s = manifest[..at].rfind('<').unwrap_or(0);
                    let end = s + manifest[s..].find('>').map_or(0, |i| i + 1);
                    let tag = manifest[s..end].to_string();
                    let kind = tag.split_once("manifest:media-type=\"").and_then(|t| t.1.split_once('"')).map(|t| t.0.to_string()).unwrap_or_default();
                    let close = if tag.ends_with("/>") { end } else { end + manifest[end..].find("</manifest:file-entry>").map_or(0, |i| i + 22) };
                    manifest.replace_range(s..close, "");
                    kind
                }
                None => String::new(),
            };
            let entry = format!("<manifest:file-entry {} manifest:media-type=\"{}\" manifest:size=\"{}\">{}</manifest:file-entry>", mark, kind, size, data);
            let end = manifest.rfind("</manifest:manifest>").ok_or(DAMAGED)?;
            manifest.insert_str(end, &entry);
        }
        out.start_file(n.as_str(), opt).map_err(e)?;
        out.write_all(&b).map_err(io)?;
    }
    out.start_file("META-INF/manifest.xml", opt.compression_method(zip::CompressionMethod::Deflated)).map_err(e)?;
    out.write_all(manifest.as_bytes()).map_err(io)?;
    Ok(out.finish().map_err(e)?.into_inner())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn known_answers() {
        // (RC4's own test vector, and the check Excel gives "VelvetSweatshop")
        let mut d = *b"Plaintext";
        Rc4::new(b"Key").run(&mut d);
        assert_eq!(d, [0xBB, 0xF3, 0x16, 0xE8, 0xD9, 0x40, 0xAF, 0x0A, 0xD3]);
        assert_eq!(xor_check(b"VelvetSweatshop"), 0x9A0A);
        assert_eq!(Hash::Sha256.hmac(b"key", &[b"The quick brown fox ", b"jumps over the lazy dog"])[..4], [0xF7, 0xBC, 0x83, 0xF4]);
        assert!(same(b"ab", b"ab") && !same(b"ab", b"ac") && !same(b"ab", b"abc"));
    }

    #[test]
    fn xls_streams_there_and_back() {
        let rec = |id: u16, d: &[u8]| [&id.to_le_bytes()[..], &(d.len() as u16).to_le_bytes(), d].concat();
        let l = XlsLock::new("secret");
        let mut s = [rec(0x809, &[0; 16]), rec(FILEPASS, &l.record), rec(0x85, &[1, 2, 3, 4, 5, 6, 7, 8]), rec(0x204, &[7; 5000]), rec(0x0A, &[])].concat();
        let plain = s.clone();
        l.encrypt(&mut s);
        assert_eq!(s[..20], plain[..20]);
        assert_ne!(s, plain);
        let pass = file_pass(&s).unwrap();
        assert!(!xls_open(&mut s.clone(), &pass, "Secret").unwrap());
        assert!(xls_open(&mut s, &pass, "secret").unwrap());
        assert_eq!(s[24..], plain[24..]);
    }
}
