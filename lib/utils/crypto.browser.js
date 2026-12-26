// Only what exceljs needs. Requiring 'crypto' in the browser build would pull
// crypto-browserify into the bundle, and with it a direct call to eval (asn1.js -> vm-browserify).
const createHash = require('create-hash');
const randomBytes = require('randombytes');

const getHashes = () => ['md5', 'rmd160', 'sha1', 'sha224', 'sha256', 'sha384', 'sha512'];

module.exports = {createHash, randomBytes, getHashes};
