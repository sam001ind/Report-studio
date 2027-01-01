/**
 * Reads database backups in the browser and returns the rows of every table.
 *
 * Understands plain SQL (PostgreSQL COPY, and INSERT from PostgreSQL, MySQL, MariaDB, SQLite and
 * SQL Server), the PostgreSQL custom format that pg_dump -Fc writes, and .gz / .zip copies of these.
 * The file is read in pieces, so a large backup does not have to fit in one string.
 */

const SPECIAL = /['"`;$#]|--|\/\*|\n[Gg][Oo][ \t]*\r?(?=\n)/g;
const INSERT_START = /(?:^|[\s;])(?:INSERT|REPLACE)\s+(?:(?:IGNORE|LOW_PRIORITY|DELAYED|HIGH_PRIORITY|OR\s+\w+)\s+)*(?:INTO\s+)?(?:ONLY\s+)?/iy;
const IDENT = '(?:"(?:[^"]|"")+"|`(?:[^`]|``)+`|\\[[^\\]]+\\]|[\\p{L}_][\\p{L}\\p{N}_$#@]*)';
const QUALIFIED = new RegExp(String.raw`\s*(${IDENT}(?:\s*\.\s*${IDENT})*)`, 'uy');
const CREATE_TABLE = new RegExp(
  String.raw`^CREATE\s+(?:(?:GLOBAL|LOCAL|TEMPORARY|TEMP|UNLOGGED|FOREIGN|EXTERNAL)\s+)*TABLE\s+(?:IF\s+NOT\s+EXISTS\s+)?(${IDENT}(?:\s*\.\s*${IDENT})*)\s*\(`,
  'iu'
);
const COPY_FROM = new RegExp(
  String.raw`^COPY\s+(?:ONLY\s+)?(${IDENT}(?:\s*\.\s*${IDENT})*)\s*(?:\(([\s\S]*?)\))?\s+FROM\s+stdin\b`,
  'iu'
);
const NOT_A_COLUMN = /^(?:CONSTRAINT|PRIMARY\s+KEY|FOREIGN\s+KEY|UNIQUE|CHECK|EXCLUDE|LIKE|FULLTEXT|SPATIAL|PERIOD\s+FOR)\b/i;
const MYSQL_INDEX = /^(?:KEY|INDEX)\b/i;
const MYSQL_HINT = /MySQL dump|MariaDB dump|phpMyAdmin|HeidiSQL|\bENGINE\s*=|`/;

const splitName = (qualified) =>
  (qualified.match(new RegExp(IDENT, 'gu')) || []).map((part) => {
    if (part[0] === '"') return part.slice(1, -1).replace(/""/g, '"');
    if (part[0] === '`') return part.slice(1, -1).replace(/``/g, '`');
    if (part[0] === '[') return part.slice(1, -1);
    return part;
  });

/** Where a quoted piece that opens at `start` ends (index after the closing quote), or -1. */
const endOfQuoted = (text, start, backslash) => {
  const quote = text[start];
  let i = start + 1;
  for (;;) {
    const close = text.indexOf(quote, i);
    if (close === -1) return -1;
    if (backslash) {
      let slashes = 0;
      for (let k = close - 1; k > start && text[k] === '\\'; k--) slashes++;
      if (slashes % 2 === 1) {
        i = close + 1;
        continue;
      }
    }
    if (text[close + 1] === quote) {
      i = close + 2;
      continue;
    }
    return close + 1;
  }
};

const isEscapeString = (text, at) => /[eE]/.test(text[at - 1] || '') && !/[\p{L}\p{N}_]/u.test(text[at - 2] || '');

const MYSQL_ESCAPES = { n: '\n', r: '\r', t: '\t', b: '\b', 0: '\0', Z: '\x1a' };
const decodeQuoted = (raw, backslash) => {
  const quote = raw[0];
  const inner = raw.slice(1, -1);
  if (!inner.includes('\\') || !backslash) return inner.split(quote + quote).join(quote);
  return inner.replace(/\\([\s\S])|''|""/g, (whole, ch) => {
    if (ch !== undefined) return MYSQL_ESCAPES[ch] ?? ch;
    return whole[0] === quote ? quote : whole;
  });
};

const COPY_ESCAPES = { n: '\n', r: '\r', t: '\t', b: '\b', f: '\f', v: '\v' };
const decodeCopyValue = (raw) => {
  if (raw === '\\N') return '';
  return raw.includes('\\') ? raw.replace(/\\([\s\S])/g, (_, ch) => COPY_ESCAPES[ch] ?? ch) : raw;
};

/** Reads a bracketed list that opens at `start`. Gives its top-level parts, or null if it never closes. */
const readList = (text, start, mysql) => {
  const parts = [];
  let depth = 0;
  let from = start + 1;
  const next = /['"`(),]|--[^\n]*|\/\*[\s\S]*?\*\//g;
  next.lastIndex = start;
  for (let m = next.exec(text); m; m = next.exec(text)) {
    const ch = m[0];
    if (ch === "'" || ch === '"' || ch === '`') {
      const end = endOfQuoted(text, m.index, ch !== '`' && (mysql || isEscapeString(text, m.index)));
      if (end === -1) return null;
      next.lastIndex = end;
    } else if (ch === '(') {
      depth++;
    } else if (ch === ')') {
      depth--;
      if (depth === 0) {
        parts.push(text.slice(from, m.index));
        return { parts, end: m.index + 1 };
      }
    } else if (ch === ',' && depth === 1) {
      parts.push(text.slice(from, m.index));
      from = m.index + 1;
    }
  }
  return null;
};

const readValue = (raw, mysql) => {
  let text = raw.trim();
  if (/^null(?:::.*)?$/i.test(text)) return '';
  const cast = text.match(/^(?:CAST|CONVERT)\s*\(([\s\S]*)\)$/i);
  if (cast) text = cast[1].trim();
  const open = text.match(/^(?:E|N|_\w+\s*)?(?=['"])/i);
  if (open) {
    const at = open[0].length;
    const backslash = mysql || /^e$/i.test(open[0]);
    const end = endOfQuoted(text, at, backslash);
    if (end !== -1 && (end === text.length || /^\s*(?:::|COLLATE\b|AS\b)/i.test(text.slice(end)))) {
      return decodeQuoted(text.slice(at, end), backslash);
    }
  }
  if (cast) return text.replace(/\s+AS\s+[\w\s(),]+$/i, '');
  return text;
};

export class SqlTextReader {
  /** `mysql` says how backslashes in quotes are read; left out, the start of the text decides. */
  constructor(mysql = null) {
    this.tables = new Map();
    this.schemas = new Map();
    this.buffer = '';
    this.scanned = 0;
    this.copy = null;
    this.copyHeader = false;
    this.mysql = mysql;
  }

  push(text) {
    this.buffer += text;
    if (this.mysql === null) {
      if (this.buffer.length < 65536) return;
      this.mysql = MYSQL_HINT.test(this.buffer);
    }
    this.run(false);
  }

  end() {
    this.mysql ??= MYSQL_HINT.test(this.buffer);
    this.run(true);
    if (!this.copy && this.buffer.trim()) this.statement(this.buffer);
    this.buffer = '';
    this.scanned = 0;
  }

  table(names, cols) {
    const key = names.join('\u0000').toLowerCase();
    let table = this.tables.get(key);
    if (!table) {
      table = { names, cols: [...(cols || this.schemas.get(key) || [])], rows: [] };
      this.tables.set(key, table);
    }
    return table;
  }

  run(last) {
    let from = 0;
    for (;;) {
      const next = this.copy ? this.copyRows(from, last) : this.findStatement(from, last);
      if (next === -1) break;
      from = next;
    }
    from = this.consumed;
    this.buffer = this.buffer.slice(from);
    this.scanned = Math.max(0, this.scanned - from);
  }

  copyRows(from, last) {
    const { buffer } = this;
    let at = from;
    for (;;) {
      let end = buffer.indexOf('\n', at);
      if (end === -1) {
        if (!last || at >= buffer.length) {
          this.consumed = at;
          this.scanned = at;
          return -1;
        }
        end = buffer.length;
      }
      const line = buffer.slice(at, buffer[end - 1] === '\r' ? end - 1 : end);
      at = Math.min(end + 1, buffer.length);
      if (this.copyHeader) {
        this.copyHeader = false; // the rest of the COPY line itself
        continue;
      }
      if (line === '\\.') {
        this.copy = null;
        this.scanned = at;
        this.consumed = at;
        return at;
      }
      this.copy.rows.push(line.split('\t').map(decodeCopyValue));
    }
  }

  /** Runs the next complete statement after `from`. Gives the position after it, or -1. */
  findStatement(from, last) {
    const { buffer } = this;
    this.consumed = from;
    // psql commands such as \connect and \restrict take one line and have no semicolon.
    const command = /\s*\\[^\n]*(\n)?/y;
    command.lastIndex = from;
    const psql = command.exec(buffer);
    if (psql) {
      if (!psql[1]) {
        if (last) this.consumed = buffer.length;
        return -1;
      }
      this.scanned = command.lastIndex;
      this.consumed = command.lastIndex;
      return command.lastIndex;
    }
    let passed = from;
    SPECIAL.lastIndex = Math.max(from, this.scanned);
    for (let m = SPECIAL.exec(buffer); m; m = SPECIAL.exec(buffer)) {
      const at = m.index;
      const ch = m[0];
      let end = at + ch.length;
      if (ch === ';' || /^\n/.test(ch)) {
        this.scanned = end;
        this.consumed = end;
        this.statement(buffer.slice(from, at));
        return end;
      }
      if (ch === "'" || ch === '"' || ch === '`') {
        end = endOfQuoted(buffer, at, ch !== '`' && (this.mysql || isEscapeString(buffer, at)));
        if (end === buffer.length && !last) end = -1; // a doubled quote may be split between two pieces
      } else if (ch === '--' || ch === '#') {
        if (ch === '#' && !this.mysql) continue;
        end = buffer.indexOf('\n', at);
      } else if (ch === '/*') {
        const close = buffer.indexOf('*/', at + 2);
        end = close === -1 ? -1 : close + 2;
      } else if (ch === '$') {
        if (this.mysql || /[\p{L}\p{N}_$]/u.test(buffer[at - 1] || '')) continue;
        const tag = /\$(?:[\p{L}_][\p{L}\p{N}_]*)?\$/uy;
        tag.lastIndex = at;
        const open = tag.exec(buffer);
        if (!open) {
          if (!last && buffer.length - at < 70) end = -1;
          else continue;
        } else {
          const close = buffer.indexOf(open[0], at + open[0].length);
          end = close === -1 ? -1 : close + open[0].length;
        }
      }
      if (end === -1) {
        this.scanned = at;
        return -1;
      }
      SPECIAL.lastIndex = end;
      passed = end;
    }
    // Keep a few characters back: a comment mark or GO line may be split between two pieces.
    this.scanned = Math.max(passed, this.scanned, buffer.length - 8);
    return -1;
  }

  statement(raw) {
    let text = raw;
    // Drop comments in front, but look inside MySQL's /*!40000 ... */ wrappers only to skip them.
    for (;;) {
      const lead = text.match(/^(?:\s+|--[^\n]*(?:\n|$)|#[^\n]*(?:\n|$)|\/\*[\s\S]*?\*\/)/);
      if (!lead) break;
      text = text.slice(lead[0].length);
    }
    if (!text) return;

    const copy = COPY_FROM.exec(text.slice(0, 200000));
    if (copy) {
      const cols = copy[2] ? splitName(copy[2]) : null;
      this.copy = this.table(splitName(copy[1]), cols);
      this.copyHeader = true;
      return;
    }

    const create = CREATE_TABLE.exec(text.slice(0, 2000));
    if (create) {
      const body = readList(text, create[0].length - 1, this.mysql);
      if (!body) return;
      const cols = [];
      for (const part of body.parts) {
        const line = part.replace(/^(?:\s+|--[^\n]*\n|\/\*[\s\S]*?\*\/)+/, '');
        if (NOT_A_COLUMN.test(line) || (this.mysql && MYSQL_INDEX.test(line))) continue;
        QUALIFIED.lastIndex = 0;
        const name = QUALIFIED.exec(line);
        if (name) cols.push(splitName(name[1])[0]);
      }
      this.schemas.set(splitName(create[1]).join('\u0000').toLowerCase(), cols);
      return;
    }

    this.inserts(text);
  }

  inserts(text) {
    let at = 0;
    const word = /(?:^|[\s;])(?=(?:INSERT|REPLACE)\s)/gi;
    while (at < text.length) {
      if (at === 0) {
        if (!/^(?:INSERT|REPLACE)\s/i.test(text)) {
          // SQL Server puts SET ... lines in front without a semicolon.
          if (!/^(?:SET|USE|PRINT|BEGIN)\b/i.test(text)) return;
          word.lastIndex = 0;
          const m = word.exec(text);
          if (!m) return;
          at = m.index;
        }
      } else {
        word.lastIndex = at;
        const m = word.exec(text);
        if (!m) return;
        at = m.index;
      }
      INSERT_START.lastIndex = at;
      if (!INSERT_START.exec(text)) return;
      QUALIFIED.lastIndex = INSERT_START.lastIndex;
      const name = QUALIFIED.exec(text);
      if (!name) return;
      at = QUALIFIED.lastIndex;
      let cols = null;
      if (/^\s*\(/.test(text.slice(at, at + 50))) {
        const list = readList(text, text.indexOf('(', at), this.mysql);
        if (!list) return;
        cols = list.parts.map((p) => splitName(p)[0] || p.trim());
        at = list.end;
      }
      const values = /\s*(?:OVERRIDING\s+\w+\s+VALUE\s+)?VALUES?\s*(?=\()/iy;
      values.lastIndex = at;
      if (!values.exec(text)) continue;
      at = values.lastIndex;
      const names = splitName(name[1]);
      const table = this.table(names, this.schemas.get(names.join('\u0000').toLowerCase()) || cols);
      let order = null;
      if (cols) {
        for (const c of cols) if (!table.cols.includes(c)) table.cols.push(c);
        order = cols.map((c) => table.cols.indexOf(c));
        if (order.every((to, i) => to === i) && cols.length === table.cols.length) order = null;
      }
      const comma = /\s*,\s*(?=\()/y;
      for (;;) {
        const tuple = readList(text, at, this.mysql);
        if (!tuple) return;
        let row = tuple.parts.map((p) => readValue(p, this.mysql));
        if (order) {
          const placed = new Array(table.cols.length).fill('');
          row.forEach((v, i) => { placed[order[i]] = v; });
          row = placed;
        }
        table.rows.push(row);
        at = tuple.end;
        comma.lastIndex = at;
        if (!comma.exec(text)) break;
        at = comma.lastIndex;
      }
    }
  }

  result() {
    const all = [...this.tables.values()];
    const count = new Map();
    all.forEach((t) => {
      const short = t.names[t.names.length - 1];
      count.set(short, (count.get(short) || 0) + 1);
    });
    const out = {};
    all.forEach((t) => {
      const short = t.names[t.names.length - 1];
      const width = t.rows.reduce((w, r) => Math.max(w, r.length), t.cols.length);
      const cols = [...t.cols];
      while (cols.length < width) cols.push(`Column_${cols.length + 1}`);
      out[count.get(short) > 1 ? t.names.join('.') : short] = { cols, rows: t.rows };
    });
    return out;
  }
}

const inflate = (stream, format) => stream.pipeThrough(new DecompressionStream(format));

/** Feeds the PostgreSQL custom format (pg_dump -Fc) to the text reader. */
const readPgCustom = async (bytes, reader) => {
  let at = 5;
  const u8 = () => bytes[at++];
  const major = u8();
  const minor = u8();
  u8();
  const version = major * 100 + minor;
  const intSize = u8();
  const offSize = u8();
  const format = u8();
  const int = () => {
    const negative = u8();
    let value = 0;
    for (let i = 0; i < intSize; i++) value += u8() * 2 ** (8 * i);
    return negative ? -value : value;
  };
  const utf8 = new TextDecoder();
  const str = () => {
    const length = int();
    if (length < 0) return null;
    at += length;
    return utf8.decode(bytes.subarray(at - length, at));
  };
  if (format !== 1 || version < 110 || version > 116) {
    throw new Error('This PostgreSQL backup is in a version this tool cannot read. Save it again with "pg_dump --format=plain".');
  }
  const compression = version >= 115 ? u8() : Math.min(1, Math.abs(int()));
  for (let i = 0; i < 7; i++) int();
  str(); str(); str();

  const copyById = new Map();
  for (let left = int(); left > 0; left--) {
    const id = int();
    int(); str(); str(); str();
    const kind = str();
    int();
    const definition = str();
    str();
    const copyStatement = str();
    str(); str();
    if (version >= 114) str();
    if (version >= 116) int();
    str(); str();
    while (str() !== null);
    at += 1 + offSize;
    if (kind === 'TABLE' && definition) reader.push(`${definition}\n`);
    if (kind === 'TABLE DATA') copyById.set(id, copyStatement || '');
  }

  const chunks = function* () {
    for (let length = int(); length > 0; length = int()) {
      at += length;
      yield bytes.subarray(at - length, at);
    }
  };
  // A backup written through a pipe can repeat its contents list after the data, so stop at the last table.
  while (at < bytes.length && copyById.size) {
    const type = u8();
    const id = int();
    if (type === 3) {
      while (int() !== 0) for (const chunk of chunks()) void chunk;
      continue;
    }
    if (type !== 1) throw new Error('The backup file is damaged or incomplete.');
    if (!copyById.has(id)) {
      for (const chunk of chunks()) void chunk;
      continue;
    }
    if (compression > 1) {
      throw new Error('This PostgreSQL backup uses lz4 or zstd compression. Save it again with "pg_dump --format=custom --compress=gzip".');
    }
    const statement = copyById.get(id);
    copyById.delete(id);
    if (statement) reader.push(`${statement.trim()}\n`);
    let stream = new Blob([...chunks()]).stream();
    if (compression === 1) stream = inflate(stream, 'deflate');
    await pipeText(stream, reader, 'utf-8');
    // The data ends with "\." and blank lines; close the block even if a version leaves it out.
    if (reader.copy) reader.push('\\.\n');
  }
};

const pipeText = async (stream, reader, encoding, onBytes) => {
  const decoder = new TextDecoder(encoding);
  const source = stream.getReader();
  let seen = 0;
  for (;;) {
    const { done, value } = await source.read();
    if (done) break;
    seen += value.length;
    reader.push(decoder.decode(value, { stream: true }));
    await onBytes?.(seen);
  }
  reader.push(decoder.decode());
};

const startsWith = (bytes, text, at = 0) => [...text].every((ch, i) => bytes[at + i] === ch.charCodeAt(0));

/**
 * @param {Blob} file
 * @param {(part: number) => void} [onProgress] called with 0..1
 * @returns {Promise<Record<string, { cols: string[], rows: string[][] }>>}
 */
export const readDatabaseDump = async (file, onProgress) => {
  const head = new Uint8Array(await file.slice(0, 1024).arrayBuffer());

  if (head[0] === 0x1f && head[1] === 0x8b) {
    return readDatabaseDump(await new Response(inflate(file.stream(), 'gzip')).blob(), onProgress);
  }
  if (startsWith(head, 'PK\u0003\u0004')) {
    const { default: JSZip } = await import('jszip');
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const entry = Object.values(zip.files).find(
      (f) => !f.dir && !f.name.startsWith('__MACOSX') && /\.(sql|dump|dmp|bak|txt|gz)$/i.test(f.name)
    );
    if (!entry) throw new Error('The ZIP file has no database backup in it.');
    return readDatabaseDump(await entry.async('blob'), onProgress);
  }
  if (startsWith(head, 'SQLite format 3')) {
    throw new Error('This is a SQLite database, not a dump. Export it first with "sqlite3 file.db .dump > file.sql".');
  }
  if (startsWith(head, 'TAPE') || startsWith(head, 'MSSQLBAK')) {
    throw new Error('This is a SQL Server .bak backup, which only SQL Server can open. In Management Studio use Tasks, Generate Scripts, "Data only" and upload the .sql file.');
  }
  if (startsWith(head, 'EXPORT:', 3) || (head[0] === 3 && head[1] <= 5 && head.includes(0))) {
    throw new Error('This is an Oracle export (.dmp), which only Oracle can open. Export the tables as SQL INSERT statements and upload that file.');
  }
  if (startsWith(head, 'ustar', 257)) {
    throw new Error('This is a .tar backup. Save it again with "pg_dump --format=custom" or "--format=plain".');
  }

  const isPgCustom = startsWith(head, 'PGDMP');
  const reader = new SqlTextReader(isPgCustom ? false : null);
  if (isPgCustom) {
    await readPgCustom(new Uint8Array(await file.arrayBuffer()), reader);
  } else {
    let encoding = 'utf-8';
    if (head[0] === 0xff && head[1] === 0xfe) encoding = 'utf-16le';
    else if (head[0] === 0xfe && head[1] === 0xff) encoding = 'utf-16be';
    else if (head.includes(0)) {
      throw new Error('This is a binary file, not a text dump. Export the database as a .sql file and upload that.');
    }
    let shown = 0;
    await pipeText(file.stream(), reader, encoding, async (seen) => {
      if (seen - shown < 4 * 1024 * 1024) return;
      shown = seen;
      onProgress?.(seen / file.size);
      await new Promise((resolve) => { setTimeout(resolve, 0); });
    });
  }
  reader.end();
  return reader.result();
};
