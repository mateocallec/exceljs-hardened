'use strict';

const fs = require('fs');

// zip-stream is an ES module: require() returns its namespace, the class is the default export.
const {default: ZipStream} = require('zip-stream');

const win32 = process.platform === 'win32';

// Streaming zip writer for WorkbookWriter, over zip-stream (the zip engine of archiver).
//
// zip-stream writes one entry at a time, so entries wait in a queue until the previous one is
// written, as archiver did. archiver itself is not used: of its API only this queue and file() were
// needed, and it also depends on readdir-glob and minimatch for glob(), which exceljs never calls.
//
// Entries get the attributes archiver gave them: mode 0644 for appended sources, and the mode and
// modification time of the file for file(). zip-stream sanitizes the names (no leading slash).
// file() takes regular files only and does not follow symlinks, like archiver, but a file it cannot
// add is an error: archiver emitted a warning and left the entry out of the archive.
class ZipArchive {
  constructor(options) {
    // zip-stream modifies the options it is given
    this._zip = new ZipStream({...options});
    this._queue = [];
    this._busy = false;
    this._finalizing = false;
    this._finalized = false;
  }

  pipe(destination) {
    return this._zip.pipe(destination);
  }

  on(event, listener) {
    this._zip.on(event, listener);
    return this;
  }

  // source: Buffer, string or a Readable stream (compress-commons only accepts streams that
  // is-stream recognises)
  append(source, data) {
    this._push({source: typeof source === 'string' ? Buffer.from(source) : source, data});
    return this;
  }

  file(filepath, data) {
    this._push({filepath, data});
    return this;
  }

  finalize() {
    this._finalizing = true;
    this._next();
  }

  _push(task) {
    if (this._finalizing) {
      this._zip.emit('error', new Error(`Cannot add ${task.data.name}: the archive is being finalized`));
      return;
    }
    this._queue.push(task);
    this._next();
  }

  _next() {
    if (this._busy) {
      return;
    }
    const task = this._queue.shift();
    if (!task) {
      if (this._finalizing && !this._finalized) {
        this._finalized = true;
        this._zip.finalize();
      }
      return;
    }

    this._busy = true;
    const done = error => {
      this._busy = false;
      if (error) {
        this._zip.emit('error', error);
        return;
      }
      this._next();
    };

    if (task.filepath) {
      fs.lstat(task.filepath, (error, stats) => {
        if (error) {
          done(error);
          return;
        }
        if (!stats.isFile()) {
          done(new Error(`Cannot add ${task.filepath}: not a regular file`));
          return;
        }
        // eslint-disable-next-line no-bitwise
        const entry = {mode: stats.mode & (win32 ? 0o777 : 0o7777), date: stats.mtime, ...task.data};
        this._zip.entry(fs.createReadStream(task.filepath), entry, done);
      });
    } else {
      this._zip.entry(task.source, {mode: 0o644, ...task.data}, done);
    }
  }
}

module.exports = ZipArchive;
