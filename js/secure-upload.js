/*
 * Шифрование документов в браузере клиента (паспорта, договоры, квитанции).
 *
 * Как это работает простыми словами:
 *  - У агентства есть пара ключей. Открытый ключ лежит на сайте
 *    (CFG.uploadKey в index.html), им можно только ЗАШИФРОВАТЬ.
 *  - Закрытый ключ хранится только у владельца (файл + пароль), им можно
 *    РАСШИФРОВАТЬ. На сайте, в GitHub и в Google его нет.
 *  - Браузер клиента шифрует каждый файл и анкету до отправки. На Google
 *    Диске лежат только зашифрованные файлы .otenc: даже по утёкшей
 *    ссылке никто не увидит паспорт.
 *  - Владелец открывает файлы у себя на компьютере страницей
 *    tools/decrypt.html (после загрузки она работает без интернета).
 *
 * Алгоритмы (стандарт Web Crypto, есть во всех современных браузерах):
 *  RSA-OAEP 3072 бит (SHA-256) шифрует случайный ключ AES-GCM 256 бит,
 *  AES-GCM шифрует сам файл вместе с его исходным именем и типом.
 *
 * Формат файла .otenc:
 *  "OTENC1" | uint16 длина зашифрованного ключа | зашифрованный ключ |
 *  12 байт IV | AES-GCM( uint32 длина метаданных | JSON метаданных | файл )
 *
 * Закрытый ключ хранится в файле, зашифрованном паролем
 * (PBKDF2-SHA-256, 600 000 итераций → AES-GCM).
 */
(function (root) {
  'use strict';

  var MAGIC = 'OTENC1';
  var KEY_FORMAT = 'onlinetour-private-key-v1';
  var PBKDF2_ITERATIONS = 600000;
  var enc = new TextEncoder();
  var dec = new TextDecoder();

  function subtle() {
    var c = root.crypto;
    if (!c || !c.subtle) throw new Error('no_webcrypto');
    return c.subtle;
  }
  function rand(n) { return root.crypto.getRandomValues(new Uint8Array(n)); }

  function b64(bytes) {
    bytes = new Uint8Array(bytes);
    var s = '';
    for (var i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(s);
  }
  function unb64(str) {
    var s = atob(String(str || '').replace(/\s+/g, ''));
    var out = new Uint8Array(s.length);
    for (var i = 0; i < s.length; i++) out[i] = s.charCodeAt(i);
    return out;
  }

  var RSA = { name: 'RSA-OAEP', hash: 'SHA-256' };

  /* Короткий отпечаток открытого ключа: чтобы сверить, что на сайте нужный ключ */
  function keyId(publicJwk) {
    var canon = JSON.stringify({ e: publicJwk.e, kty: publicJwk.kty, n: publicJwk.n });
    return subtle().digest('SHA-256', enc.encode(canon)).then(function (h) {
      return Array.prototype.map.call(new Uint8Array(h).slice(0, 6), function (b) {
        return ('0' + b.toString(16)).slice(-2);
      }).join('').toUpperCase().replace(/(.{4})(?!$)/g, '$1-');
    });
  }

  function parsePublicKey(value) {
    var jwk = typeof value === 'string' ? JSON.parse(value) : value;
    if (!jwk || jwk.kty !== 'RSA' || !jwk.n || !jwk.e || jwk.d) throw new Error('bad_public_key');
    var clean = { kty: 'RSA', n: jwk.n, e: jwk.e, alg: 'RSA-OAEP-256', ext: true };
    return subtle().importKey('jwk', clean, RSA, false, ['encrypt']);
  }

  /* Шифрует один File/Blob. Возвращает { blob, name } для отправки. */
  function encryptFile(publicKey, file, fieldName) {
    var meta = enc.encode(JSON.stringify({ name: file.name || 'file', type: file.type || '', size: file.size }));
    var aesKey, iv = rand(12);
    return subtle().generateKey({ name: 'AES-GCM', length: 256 }, true, ['encrypt'])
      .then(function (k) { aesKey = k; return file.arrayBuffer(); })
      .then(function (buf) {
        var plain = new Uint8Array(4 + meta.length + buf.byteLength);
        new DataView(plain.buffer).setUint32(0, meta.length);
        plain.set(meta, 4);
        plain.set(new Uint8Array(buf), 4 + meta.length);
        return Promise.all([
          subtle().encrypt({ name: 'AES-GCM', iv: iv }, aesKey, plain),
          subtle().exportKey('raw', aesKey).then(function (raw) { return subtle().encrypt(RSA, publicKey, raw); })
        ]);
      })
      .then(function (r) {
        var body = new Uint8Array(r[0]), wrapped = new Uint8Array(r[1]);
        var head = new Uint8Array(MAGIC.length + 2);
        head.set(enc.encode(MAGIC), 0);
        new DataView(head.buffer).setUint16(MAGIC.length, wrapped.length);
        var blob = new Blob([head, wrapped, iv, body], { type: 'application/octet-stream' });
        // Исходное имя файла (часто это ФИО) не раскрываем: оно внутри шифра
        return { blob: blob, name: (fieldName || 'document') + '.otenc' };
      });
  }

  function decryptBytes(privateKey, data) {
    data = new Uint8Array(data);
    if (dec.decode(data.subarray(0, MAGIC.length)) !== MAGIC) return Promise.reject(new Error('not_otenc'));
    var p = MAGIC.length;
    var wl = new DataView(data.buffer, data.byteOffset).getUint16(p); p += 2;
    var wrapped = data.slice(p, p + wl); p += wl;
    var iv = data.slice(p, p + 12); p += 12;
    var body = data.slice(p);
    return subtle().decrypt(RSA, privateKey, wrapped)
      .then(function (raw) { return subtle().importKey('raw', raw, { name: 'AES-GCM' }, false, ['decrypt']); })
      .then(function (k) { return subtle().decrypt({ name: 'AES-GCM', iv: iv }, k, body); })
      .then(function (plainBuf) {
        var plain = new Uint8Array(plainBuf);
        var ml = new DataView(plain.buffer).getUint32(0);
        var meta = JSON.parse(dec.decode(plain.subarray(4, 4 + ml)));
        return { meta: meta, bytes: plain.slice(4 + ml) };
      });
  }

  function passwordKey(password, salt, iterations) {
    return subtle().importKey('raw', enc.encode(password), 'PBKDF2', false, ['deriveKey']).then(function (base) {
      return subtle().deriveKey({ name: 'PBKDF2', salt: salt, iterations: iterations, hash: 'SHA-256' },
        base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
    });
  }

  /* Новая пара ключей. Закрытый ключ сразу шифруется паролем. */
  function generateKeyPair(password) {
    var pair, publicJwk, salt = rand(16), iv = rand(12);
    return subtle().generateKey({ name: 'RSA-OAEP', modulusLength: 3072, publicExponent: new Uint8Array([1, 0, 1]), hash: 'SHA-256' },
      true, ['encrypt', 'decrypt'])
      .then(function (p) { pair = p; return subtle().exportKey('jwk', p.publicKey); })
      .then(function (jwk) { publicJwk = { kty: 'RSA', n: jwk.n, e: jwk.e, alg: 'RSA-OAEP-256', ext: true }; return subtle().exportKey('pkcs8', pair.privateKey); })
      .then(function (pkcs8) {
        return passwordKey(password, salt, PBKDF2_ITERATIONS).then(function (k) {
          return subtle().encrypt({ name: 'AES-GCM', iv: iv }, k, pkcs8);
        });
      })
      .then(function (sealed) { return keyId(publicJwk).then(function (id) { return { id: id, sealed: sealed }; }); })
      .then(function (r) {
        return {
          keyId: r.id,
          publicJwk: publicJwk,
          privateFile: {
            format: KEY_FORMAT, key_id: r.id, created: new Date().toISOString().slice(0, 10),
            kdf: 'PBKDF2-SHA-256', iterations: PBKDF2_ITERATIONS,
            salt: b64(salt), iv: b64(iv), data: b64(r.sealed)
          }
        };
      });
  }

  function openPrivateKey(fileJson, password) {
    var f = typeof fileJson === 'string' ? JSON.parse(fileJson) : fileJson;
    if (!f || f.format !== KEY_FORMAT) return Promise.reject(new Error('bad_key_file'));
    return passwordKey(password, unb64(f.salt), f.iterations || PBKDF2_ITERATIONS)
      .then(function (k) { return subtle().decrypt({ name: 'AES-GCM', iv: unb64(f.iv) }, k, unb64(f.data)); })
      .catch(function () { throw new Error('bad_password'); })
      .then(function (pkcs8) { return subtle().importKey('pkcs8', pkcs8, RSA, false, ['decrypt']); });
  }

  root.OTCrypto = {
    parsePublicKey: parsePublicKey,
    encryptFile: encryptFile,
    decryptBytes: decryptBytes,
    generateKeyPair: generateKeyPair,
    openPrivateKey: openPrivateKey,
    keyId: keyId
  };
})(typeof window !== 'undefined' ? window : globalThis);
