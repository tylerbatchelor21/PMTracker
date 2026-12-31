/* Turns the monthly PM Master export (.xlsx) into the app's book, and compares two books.
   Runs entirely in the browser: the spreadsheet itself is never uploaded. */
(function(root){
"use strict";

var COUNTY = "MILWAUKEE";
var COLS = ["CustomerNo","CustomerName","Street","City","Zipcode","County","EquipCustUnit","Frequency",
  "HourMeter","EquipMfg","EquipModel","SerialNumber","Technician","VanNo","PMPrice","PMSeries","PMStart",
  "EquipSeries","EquipGroup","Team"];

/* ---------- .xlsx reading ---------- */
async function unzip(buf){
  var dv = new DataView(buf), n = dv.byteLength, e = n - 22;
  if (n < 22 || dv.getUint32(0, true) !== 0x04034b50){
    if (n > 8 && dv.getUint32(0, false) === 0xD0CF11E0)
      throw new Error("This file is an older .xls or is locked by a password or company label. Open it in Excel, save it as a regular .xlsx, and try again.");
    throw new Error("This is not an Excel .xlsx file.");
  }
  while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error("The Excel file is incomplete. Download it again and retry.");
  var count = dv.getUint16(e + 10, true), p = dv.getUint32(e + 16, true), dir = {}, td = new TextDecoder();
  for (var i = 0; i < count; i++){
    var nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true);
    dir[td.decode(new Uint8Array(buf, p + 46, nl))] =
      { how:dv.getUint16(p + 10, true), size:dv.getUint32(p + 20, true), at:dv.getUint32(p + 42, true) };
    p += 46 + nl + xl + cl;
  }
  return async function(name){
    var f = dir[name]; if (!f) return null;
    var start = f.at + 30 + dv.getUint16(f.at + 26, true) + dv.getUint16(f.at + 28, true);
    var raw = new Uint8Array(buf, start, f.size);
    if (f.how === 0) return td.decode(raw);
    if (typeof DecompressionStream === "undefined") throw new Error("This browser is too old to read Excel files. Update it and try again.");
    return new Response(new Blob([raw]).stream().pipeThrough(new DecompressionStream("deflate-raw"))).text();
  };
}
function unxml(s){
  return s.indexOf("&") < 0 ? s : s.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, function(m, c){
    if (c[0] === "#") return String.fromCodePoint(/x/i.test(c[1]) ? parseInt(c.slice(2),16) : parseInt(c.slice(1),10));
    return {amp:"&",lt:"<",gt:">",quot:'"',apos:"'"}[c.toLowerCase()];
  });
}
function attr(s, k){ var m = new RegExp('(?:^|\\s)' + k + '="([^"]*)"').exec(s); return m ? unxml(m[1]) : null; }
function texts(s){
  var out = "", m, re = /<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g;
  s = s.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, "");
  while ((m = re.exec(s))) out += unxml(m[1]);
  return out;
}
function colNo(ref){ var n = 0; for (var i = 0; i < ref.length; i++){ var c = ref.charCodeAt(i); if (c < 65) break; n = n*26 + c - 64; } return n - 1; }

async function readSheets(buf){
  var get = await unzip(buf);
  var wb = await get("xl/workbook.xml"), rels = await get("xl/_rels/workbook.xml.rels");
  if (!wb || !rels) throw new Error("This is not an Excel workbook.");
  var target = {}, m, re = /<(?:\w+:)?Relationship\s([^>]*)>/g;
  while ((m = re.exec(rels))) target[attr(m[1],"Id")] = attr(m[1],"Target");
  var shared = [], ss = await get("xl/sharedStrings.xml");
  if (ss){ re = /<(?:\w+:)?si>([\s\S]*?)<\/(?:\w+:)?si>|<(?:\w+:)?si\/>/g; while ((m = re.exec(ss))) shared.push(m[1] ? texts(m[1]) : ""); }
  var core = await get("docProps/core.xml"), mod = core && /<dcterms:modified[^>]*>(\d{4}-\d\d-\d\d)/.exec(core);
  var list = [], sre = /<(?:\w+:)?sheet\s([^>]*)>/g;
  while ((m = sre.exec(wb))){
    var id = attr(m[1],"r:id") || (/\w+:id="([^"]*)"/.exec(m[1]) || [])[1], t = target[id];
    if (t) list.push({ name:attr(m[1],"name") || "", path:t[0] === "/" ? t.slice(1) : "xl/" + t });
  }
  return {
    sheets:list, modified:mod ? mod[1] : null, date1904:/date1904="(1|true)"/.test(wb),
    rows: async function(path){
      var xml = await get(path) || "", rows = [], r, c;
      var rowRe = /<(?:\w+:)?row\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g;
      while ((r = rowRe.exec(xml))){
        var row = [], next = 0, cellRe = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
        if (r[1]) while ((c = cellRe.exec(r[1]))){
          var ref = attr(c[1],"r"), at = ref ? colNo(ref) : next, type = attr(c[1],"t"), body = c[2] || "", val = null;
          next = at + 1;
          if (type === "inlineStr") val = texts(body);
          else {
            var v = /<(?:\w+:)?v(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?v>/.exec(body);
            if (v) val = type === "s" ? shared[+v[1]] : (type === "str" || type === "d" || type === "e") ? unxml(v[1]) : Number(v[1]);
          }
          row[at] = val === undefined ? null : val;
        }
        rows.push(row);
      }
      return rows;
    }
  };
}

/* ---------- export -> book ---------- */
function txt(x){ return x === null || x === undefined ? "" : String(x).trim(); }
function squash(x){ return txt(x).replace(/\s+/g, " "); }
function isNull(s){ return s === "" || s.toUpperCase() === "NULL"; }
function num(x){ if (typeof x === "number") return isFinite(x) ? x : null; var s = txt(x).replace(/[$,]/g,""); return s !== "" && isFinite(s) ? Number(s) : null; }
function p2(n){ return (n < 10 ? "0" : "") + n; }
function isoOf(x, d1904){
  if (typeof x === "number" && x > 0){
    var d = new Date(Date.UTC(1899, 11, 30) + Math.floor(x + (d1904 ? 1462 : 0)) * 86400000);
    return d.getUTCFullYear() + "-" + p2(d.getUTCMonth()+1) + "-" + p2(d.getUTCDate());
  }
  var s = txt(x), m = /^(\d{4})-(\d\d)-(\d\d)/.exec(s);
  if (m) return m[0];
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(s);
  return m && +m[1] <= 12 && +m[2] <= 31 ? m[3] + "-" + p2(+m[1]) + "-" + p2(+m[2]) : "";
}
function cityCase(s){
  return s === s.toUpperCase() ? s.toLowerCase().replace(/(^|[\s.\-'])([a-z])/g, function(m,a,b){ return a + b.toUpperCase(); }) : s;
}
function cmp(a, b){ return a < b ? -1 : a > b ? 1 : 0; }

async function parse(buf, fileName, todayIso){
  var wb = await readSheets(buf), rows = null, col = null, sheet = null, best = null;
  for (var s = 0; s < wb.sheets.length && !col; s++){
    var rr = await wb.rows(wb.sheets[s].path);
    for (var h = 0; h < Math.min(10, rr.length); h++){
      var at = {}; Array.from(rr[h]).forEach(function(x, i){ var k = txt(x).toLowerCase().replace(/[\s_]/g,""); if (k && !(k in at)) at[k] = i; });
      var miss = COLS.filter(function(c){ return !(c.toLowerCase() in at); });
      if (!best || miss.length < best.length) best = miss;
      if (!miss.length){
        col = {}; COLS.forEach(function(c){ col[c] = at[c.toLowerCase()]; });
        rows = rr.slice(h + 1).filter(function(r){ return r.some(function(x){ return txt(x) !== ""; }); }); sheet = wb.sheets[s].name; break;
      }
    }
  }
  if (!col) throw new Error(best && best.length < COLS.length / 2
    ? "The export layout changed. Missing column" + (best.length > 1 ? "s" : "") + ": " + best.join(", ") + "."
    : "This does not look like the PM Master export. None of its sheets have the expected columns.");

  var kept = rows.filter(function(r){ return squash(r[col.County]).toUpperCase() === COUNTY; });
  if (!kept.length) throw new Error("No " + COUNTY + " county lines were found in this file.");

  var warn = { price:0, start:0, serial:0, cust:0 };
  var lines = kept.map(function(r){
    var g = function(k){ return r[col[k]]; };
    var f = num(g("Frequency")), mode = txt(g("Frequency")).toUpperCase();
    var L = { no:txt(g("CustomerNo")), name:squash(g("CustomerName")), street:squash(g("Street")), city:cityCase(squash(g("City"))),
      zip:txt(g("Zipcode")), team:squash(g("Team")), unitNo:txt(g("EquipCustUnit")), mfg:txt(g("EquipMfg")), model:txt(g("EquipModel")),
      serial:txt(g("SerialNumber")), group:txt(g("EquipGroup")), series:txt(g("EquipSeries")), pmSeries:txt(g("PMSeries")),
      freq:f, mode:f !== null ? "M" : (mode === "H" || mode === "W") ? mode : "", price:num(g("PMPrice")),
      start:isoOf(g("PMStart"), wb.date1904), meter:num(g("HourMeter")) || 0, tech:txt(g("Technician")), van:txt(g("VanNo")) };
    if (L.price === null) warn.price++;
    if (!L.start) warn.start++;
    if (!L.serial) warn.serial++;
    if (!L.no || !L.name) warn.cust++;
    return L;
  });

  // an account's details come from its first line; a real team name beats a NULL one
  var byNo = {}, custs = [];
  lines.forEach(function(L){
    var c = byNo[L.no];
    if (!c){ c = byNo[L.no] = { no:L.no, name:L.name, street:L.street, city:L.city, zip:L.zip, team:"" }; custs.push(c); }
    if (!c.team && !isNull(L.team)) c.team = L.team;
  });
  custs.sort(function(a,b){ return cmp(a.name, b.name); });
  custs.forEach(function(c, i){ c.i = i; });

  var dict = {}, idx = {};
  ["mfg","model","group","series","pmSeries","tech","van"].forEach(function(k){
    dict[k] = Array.from(new Set(lines.map(function(L){ return L[k]; }))).sort(cmp);
    idx[k] = new Map(dict[k].map(function(v,i){ return [v,i]; }));
  });
  var ix = function(k, L){ return idx[k].get(L[k]); };
  var tag = /~(\d{4})(\d\d)(\d\d)(?:_|$)/.exec(sheet), asof = tag ? tag[1]+"-"+tag[2]+"-"+tag[3] : (wb.modified || todayIso);
  var book = {
    meta:{ source:fileName, export_tag:sheet, asof:asof, built:todayIso, filter:"County = MILWAUKEE (all cities within Milwaukee County)",
      rows_in_file:rows.length, rows_kept:lines.length, customers:custs.length, units:new Set(lines.map(function(L){ return L.serial; })).size,
      fields:["cust","unitNo","mfg","model","serial","group","series","pmSeries","freqMonths","freqMode","price","pmStart","meter","tech","van"] },
    dict:dict,
    customers:custs.map(function(c){ return [c.no,c.name,c.street,c.city,c.zip,c.team]; }),
    units:lines.map(function(L){ return [byNo[L.no].i,L.unitNo,ix("mfg",L),ix("model",L),L.serial,ix("group",L),ix("series",L),ix("pmSeries",L),
      L.freq,L.mode,L.price,L.start,L.meter,ix("tech",L),ix("van",L)]; })
  };
  var notes = [];
  var say = function(n, one, many){ if (n) notes.push(n + " " + (n === 1 ? one : many)); };
  say(warn.price,  "line has no usable price",  "lines have no usable price");
  say(warn.start,  "line has no usable PM start date, so it will not show on the Radar", "lines have no usable PM start date, so they will not show on the Radar");
  say(warn.serial, "line has no serial number", "lines have no serial number");
  say(warn.cust,   "line is missing its customer name or number", "lines are missing a customer name or number");
  if (!tag) notes.push("The export date was not in the file, so " + asof + " was used");
  return { book:book, notes:notes };
}

/* ---------- old book vs new book ---------- */
function flat(b){
  return b.units.map(function(r){
    var c = b.customers[r[0]], D = b.dict;
    return { no:c[0], cust:c[1], serial:r[4], what:[D.mfg[r[2]], D.model[r[3]]].join(" ").trim(), pm:D.pmSeries[r[7]],
      price:r[10], year:r[9] === "M" && r[8] > 0 ? (r[10] || 0) * 12 / r[8] : 0 };
  });
}
function group(list, key){ var m = new Map(); list.forEach(function(x){ var k = key(x); if (m.has(k)) m.get(k).push(x); else m.set(k,[x]); }); return m; }
function compare(a, b){
  var A = flat(a), B = flat(b), total = function(L){ return L.reduce(function(s,x){ return s + x.year; }, 0); };
  var ca = new Map(a.customers.map(function(c){ return [c[0],c]; })), cb = new Map(b.customers.map(function(c){ return [c[0],c]; }));
  var name = function(c){ return c[1] + " · " + c[3]; };
  var id = function(x){ return x.serial || "(no serial) " + x.no + " " + x.what; };
  var ua = group(A, id), ub = group(B, id);
  var out = { custAdded:[], custGone:[], unitAdded:[], unitGone:[], moved:[], price:[], yearA:total(A), yearB:total(B),
              linesA:A.length, linesB:B.length, custA:ca.size, custB:cb.size };
  cb.forEach(function(c,k){ if (!ca.has(k)) out.custAdded.push(name(c)); });
  ca.forEach(function(c,k){ if (!cb.has(k)) out.custGone.push(name(c)); });
  var show = function(x){ return x.cust + " — " + x.what + " (S/N " + (x.serial || "none") + ")"; };
  ub.forEach(function(x,k){
    var o = ua.get(k);
    if (!o){ out.unitAdded.push(show(x[0])); return; }
    if (!o.some(function(y){ return x.some(function(z){ return z.no === y.no; }); })) out.moved.push(x[0].what + " (S/N " + x[0].serial + "): " + o[0].cust + " → " + x[0].cust);
    var pa = group(o, function(y){ return y.pm; }), pb = group(x, function(y){ return y.pm; });
    pb.forEach(function(l,pm){
      var was = pa.get(pm); if (!was) return;
      var s = function(q){ return q.map(function(y){ return y.price === null ? "none" : "$" + (y.price % 1 ? y.price.toFixed(2) : y.price); }).sort().join(", "); };
      if (s(was) !== s(l)) out.price.push(show(l[0]) + ": " + s(was) + " → " + s(l));
    });
  });
  ua.forEach(function(x,k){ if (!ub.has(k)) out.unitGone.push(show(x[0])); });
  ["custAdded","custGone","unitAdded","unitGone","moved","price"].forEach(function(k){ out[k].sort(); });
  return out;
}

root.BookImport = { parse:parse, compare:compare, COLS:COLS };
})(typeof window !== "undefined" ? window : globalThis);
