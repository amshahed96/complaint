const SHEETS = {
  complaints: ["অভিযোগ", ["id","created","name","mobile","district","upazila","union","ward","place","date","time","title","details","status","photos"]],
  directors: ["পরিচালক", ["id","date","name","mobile","upazila","district"]],
  officers: ["দায়িত্বশীল", ["id","district","upazila","union","name","mobile","wards"]],
  branch: ["ব্যবস্থাপনা", ["id","name","address","m1","m2","m3"]]
};

// প্রথমবার এবং কোড বদলালে একবার Run করুন
function setup() {
  folder();
  Object.values(SHEETS).forEach(([name, cols]) => {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]);
  });
}

function folder() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty("FOLDER_ID");
  if (id) return DriveApp.getFolderById(id);
  const f = DriveApp.createFolder("অভিযোগ ছবি");
  p.setProperty("FOLDER_ID", f.getId());
  return f;
}

function savePhotos(list) {
  list = list || [];
  if (!Array.isArray(list) || list.length > 3 || list.some(d => typeof d !== "string" || d.length > 1500000 || d.indexOf("/9j/") !== 0))
    throw Error("ছবি সঠিক নয় বা অনেক বড়");
  return list.map(d => folder().createFile(Utilities.newBlob(Utilities.base64Decode(d), "image/jpeg", "photo.jpg")).getId()).join(",");
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const q = JSON.parse(e.postData.contents);
    return out(Object.assign({ ok: true }, handle(q)));
  } catch (err) {
    return out({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const sheet = k => SpreadsheetApp.getActive().getSheetByName(SHEETS[k][0]);

function rows(k) {
  const cols = SHEETS[k][1];
  return sheet(k).getDataRange().getDisplayValues().slice(1)
    .map(r => Object.fromEntries(cols.map((c, i) => [c, r[i]])));
}

// ' যোগ করলে মোবাইলের শূন্য থাকে এবং ফর্মুলা চলে না
const safe = v => "'" + String(v == null ? "" : v).slice(0, 3000);

function write(k, obj) {
  const sh = sheet(k), cols = SHEETS[k][1];
  const i = rows(k).findIndex(r => r.id === obj.id);
  const row = i < 0 ? sh.getLastRow() + 1 : i + 2;
  sh.getRange(row, 1, 1, cols.length).setValues([cols.map(c => safe(obj[c]))]);
}

function need(item, keys) {
  keys.forEach(k => { if (!String(item[k] || "").trim()) throw Error("সব ঘর পূরণ করুন"); });
  if (!/^01\d{9}$/.test(item.mobile)) throw Error("মোবাইল নম্বর সঠিক নয়");
}

function handle(q) {
  const cache = CacheService.getScriptCache();
  if (q.action === "stats") {
    const all = rows("complaints"), n = s => all.filter(c => c.status === s).length;
    return { stats: { total: all.length, done: n("নিষ্পত্তি"), pending: n("পেংডিং"), cancel: n("বাতিল") }, branch: rows("branch")[0] || null };
  }
  if (q.action === "addComplaint") {
    const item = q.item;
    need(item, ["name","mobile","district","upazila","union","ward","place","date","time","title","details"]);
    write("complaints", Object.assign({}, item, {
      id: Utilities.getUuid(),
      created: Utilities.formatDate(new Date(), "Asia/Dhaka", "yyyy-MM-dd hh:mm a"),
      status: "পেংডিং",
      photos: savePhotos(item.photos)
    }));
    return {};
  }
  if (q.action === "login") {
    const p = PropertiesService.getScriptProperties();
    const fails = Number(cache.get("fails") || 0);
    if (fails >= 10) throw Error("১০ মিনিট পরে চেষ্টা করুন");
    if (!p.getProperty("ADMIN_PASS") || q.user !== p.getProperty("ADMIN_USER") || q.pass !== p.getProperty("ADMIN_PASS")) {
      cache.put("fails", String(fails + 1), 600);
      throw Error("ইউজার নাম বা পাসওয়ার্ড ভুল");
    }
    const token = Utilities.getUuid();
    cache.put("t_" + token, "1", 21600);
    return { token };
  }

  // নিচের সব কাজে লগইন লাগবে
  if (!q.token || !cache.get("t_" + q.token)) throw Error("AUTH");

  if (q.action === "photo") {
    // শুধু অভিযোগে সংযুক্ত ছবিই দেখানো হবে
    if (!rows("complaints").some(c => c.photos.split(",").includes(q.id))) throw Error("ছবি পাওয়া যায়নি");
    return { data: Utilities.base64Encode(DriveApp.getFileById(q.id).getBlob().getBytes()) };
  }
  if (q.action === "unlock") {
    const pass = PropertiesService.getScriptProperties().getProperty("MANAGE_PASS");
    const fails = Number(cache.get("mfails") || 0);
    if (fails >= 5) throw Error("১০ মিনিট পরে চেষ্টা করুন");
    if (!pass || q.pass !== pass) {
      cache.put("mfails", String(fails + 1), 600);
      throw Error("ব্যবস্থাপনা পাসওয়ার্ড ভুল");
    }
    const mtoken = Utilities.getUuid();
    cache.put("m_" + mtoken, "1", 1800);
    return { mtoken };
  }
  if (q.action === "saveBranch") {
    if (!q.mtoken || !cache.get("m_" + q.mtoken)) throw Error("LOCKED");
    const b = q.item;
    if (!b.name || !b.address || !/^01\d{9}$/.test(b.m1) || [b.m2, b.m3].some(m => m && !/^01\d{9}$/.test(m))) throw Error("তথ্য সঠিক নয়");
    write("branch", Object.assign({}, b, { id: "main" }));
    return {};
  }
  if (q.action === "list") return { complaints: rows("complaints").reverse(), directors: rows("directors"), officers: rows("officers") };
  if (q.action === "setStatus") {
    if (!["নিষ্পত্তি","বাতিল"].includes(q.status)) throw Error("অবস্থা সঠিক নয়");
    const c = rows("complaints").find(r => r.id === q.id);
    if (!c) throw Error("অভিযোগ পাওয়া যায়নি");
    c.status = q.status;
    write("complaints", c);
    return {};
  }
  if (q.action === "saveDirector") {
    need(q.item, ["date","name","mobile","district","upazila"]);
    write("directors", Object.assign({}, q.item, { id: q.item.id || Utilities.getUuid() }));
    return {};
  }
  if (q.action === "deleteDirector") {
    const i = rows("directors").findIndex(r => r.id === q.id);
    if (i >= 0) sheet("directors").deleteRow(i + 2);
    return {};
  }
  if (q.action === "saveOfficer") {
    const o = q.item;
    need(o, ["district","upazila","union","name","mobile"]);
    const wards = JSON.stringify(o.wards || []);
    if (wards.length > 2900) throw Error("ওয়ার্ডের তথ্য অনেক বড়, নাম ছোট করুন");
    const old = rows("officers").find(r => r.district === o.district && r.upazila === o.upazila && r.union === o.union);
    write("officers", Object.assign({}, o, { id: old ? old.id : Utilities.getUuid(), wards }));
    return {};
  }
  if (q.action === "deleteOfficer") {
    const i = rows("officers").findIndex(r => r.id === q.id);
    if (i >= 0) sheet("officers").deleteRow(i + 2);
    return {};
  }
  throw Error("অজানা অনুরোধ");
}
