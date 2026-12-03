import { all, get, put, del, getSetting, setSetting, exportAll, importAll, saveSnap, loadSnap, wipeAll } from './db.js';
import { makeXlsx } from './xlsx.js';
import { toFa, toEn, num, fmt, rial, esc, words, showDate, longDate, isoToday, isoToJ, jToIso, parseJ, MONTHS, jMonthKey } from './util.js';

const $ = s => document.querySelector(s), view = $('#view');
const loaded = {};
const loadScript = (src, ready) => ready() || loaded[src] || (loaded[src] = new Promise((res, rej) => { const sc = document.createElement('script'); sc.src = src; sc.onload = res; sc.onerror = () => rej(new Error(src)); document.head.append(sc); }));
const toast = m => { const t = $('#toast'); t.textContent = m; t.classList.add('on'); setTimeout(() => t.classList.remove('on'), 2200); };
const sheet = html => new Promise(res => { const d = document.createElement('div'); d.className = 'dlg'; d.innerHTML = `<div>${html}</div>`; d.onclick = e => { if (e.target === d) { d.remove(); res(null); } }; document.body.append(d); d.close = v => { d.remove(); res(v); }; d.res = res; sheet.cur = d; });
const confirmBox = msg => { const p = sheet(`<h3>${msg}</h3><div class="btns"><button class="btn red" id="y">بله</button><button class="btn sec" id="n">انصراف</button></div>`); const d = sheet.cur; d.querySelector('#y').onclick = () => d.close(true); d.querySelector('#n').onclick = () => d.close(false); return p; };
const ask = confirmBox;
// فیلدهای عددی: با لمس، مقدار قبلی پاک می‌شود تا مستقیم عدد جدید تایپ شود؛ اگر خالی رها شد مقدار قبلی برمی‌گردد. تاریخ و شماره‌ی فاکتور فقط انتخاب‌همه می‌شوند.
document.addEventListener('focusin', e => {
  const t = e.target, m = t.tagName === 'INPUT' && t.getAttribute('inputmode');
  if (m !== 'numeric' && m !== 'decimal') return;
  if (t.id === 'no' || t.dataset.date !== undefined) return void setTimeout(() => t.select(), 0);
  t.dataset.old = t.value; t.value = '';
});
document.addEventListener('focusout', e => {
  const t = e.target;
  if (t.dataset && t.dataset.old !== undefined) { if (t.value === '') t.value = t.dataset.old; delete t.dataset.old; }
});

function chrome({ title, back, fab, act } = {}) {
  $('#title').textContent = title || 'فاکتورساز';
  $('#back').hidden = !back; $('#back').onclick = () => (typeof back === 'string' ? (location.hash = back) : history.back());
  $('#fab').hidden = !fab; $('#fab').onclick = fab || null;
  $('#topact').innerHTML = act ? `<button>${act.label}</button>` : ''; if (act) $('#topact button').onclick = act.fn;
}
// ---------- فروشگاه‌ها (چند کسب‌وکار) ----------
const shops = async () => {
  let l = await getSetting('shops');
  if (!l) { const old = await getSetting('biz', {}); l = [{ id: 's1', name: 'فروشگاه من', ...old }]; await setSetting('shops', l); await setSetting('activeShop', 's1'); }
  return l;
};
const activeShop = async () => { const l = await shops(); const id = await getSetting('activeShop', l[0].id); return l.find(x => x.id === id) || l[0]; };
const shopById = async id => { const l = await shops(); return l.find(x => x.id === id) || activeShop(); };
const inShop = (i, sh) => (i.shopId || 's1') === sh.id;
const toBW = (file, cb) => { const img = new Image(); img.onload = () => { const k = Math.min(1, 400 / img.width), c = document.createElement('canvas'); c.width = img.width * k; c.height = img.height * k; const x = c.getContext('2d'); x.drawImage(img, 0, 0, c.width, c.height); const d = x.getImageData(0, 0, c.width, c.height), a = d.data; for (let i = 0; i < a.length; i += 4) { const g = 0.3 * a[i] + 0.59 * a[i + 1] + 0.11 * a[i + 2]; const ink = g < 150 && a[i + 3] > 40; a[i] = a[i + 1] = a[i + 2] = 0; a[i + 3] = ink ? 255 : 0; } x.putImageData(d, 0, 0); cb(c.toDataURL('image/png')); }; img.src = URL.createObjectURL(file); };
const readLogo = (file, cb) => { const img = new Image(); img.onload = () => { const k = Math.min(1, 300 / img.width), c = document.createElement('canvas'); c.width = img.width * k; c.height = img.height * k; c.getContext('2d').drawImage(img, 0, 0, c.width, c.height); cb(c.toDataURL('image/png')); }; img.src = URL.createObjectURL(file); };
// مهر: رنگ حفظ می‌شود و پس‌زمینه‌ی سفید/روشن شفاف می‌شود
const readStamp = (file, cb) => { const img = new Image(); img.onload = () => { const k = Math.min(1, 360 / Math.max(img.width, img.height)), c = document.createElement('canvas'); c.width = Math.round(img.width * k); c.height = Math.round(img.height * k); const x = c.getContext('2d'); x.drawImage(img, 0, 0, c.width, c.height); const d = x.getImageData(0, 0, c.width, c.height), a = d.data; for (let i = 0; i < a.length; i += 4) { const m = Math.min(a[i], a[i + 1], a[i + 2]); a[i + 3] = a[i + 3] < 20 || m > 225 ? 0 : Math.min(255, (255 - m) * 2.2); } x.putImageData(d, 0, 0); cb(c.toDataURL('image/png')); }; img.src = URL.createObjectURL(file); };
const empty = (i, t) => `<div class="empty"><b>${i}</b>${t}</div>`;

/* ---------- مشتریان ---------- */
async function customers() {
  chrome({ title: 'مشتریان', fab: () => (location.hash = '#/customer/new') });
  const list = (await all('customers')).sort((a, b) => a.name.localeCompare(b.name, 'fa'));
  view.innerHTML = `<input class="search" id="q" placeholder="جستجوی نام یا تلفن…"><div id="l"></div>`;
  const draw = q => { const r = list.filter(c => (c.name + c.phone).includes(q)); $('#l').innerHTML = r.length ? r.map(c => `<a class="card item" href="#/customer/${c.id}"><div class="big">${esc(c.name)}</div><div class="sub">${toFa(esc(c.phone || ''))} ${c.address ? '· ' + esc(c.address) : ''}</div></a>`).join('') : empty('👥', 'مشتری‌ای ثبت نشده'); };
  draw(''); $('#q').oninput = e => draw(e.target.value);
}
const mapUrl = (lat, lng) => `https://www.google.com/maps?q=${lat},${lng}`;
const geoErr = e => e?.code === 1 ? 'دسترسی به موقعیت رد شد؛ در تنظیمات مرورگر اجازه بدهید' : e?.code === 3 ? 'دریافت موقعیت طول کشید؛ GPS را روشن کنید و جای بازتری امتحان کنید' : 'موقعیت در دسترس نیست';
// موقعیت فعلی را از GPS می‌گیرد؛ اگر آنلاین باشیم آدرس متنی را هم از OpenStreetMap (Nominatim) حدس می‌زند. مختصات همیشه آفلاین هم ذخیره می‌شود.
async function whereAmI() {
  if (!navigator.geolocation) throw { code: 2 };
  const pos = await new Promise((res, rej) => navigator.geolocation.getCurrentPosition(res, rej, { enableHighAccuracy: true, timeout: 20000, maximumAge: 0 }));
  const { latitude: lat, longitude: lng, accuracy } = pos.coords;
  let text = '';
  try {
    const ac = new AbortController(), tm = setTimeout(() => ac.abort(), 8000);
    const r = await fetch(`https://nominatim.openstreetmap.org/reverse?format=jsonv2&zoom=18&accept-language=fa&lat=${lat}&lon=${lng}`, { signal: ac.signal });
    clearTimeout(tm);
    const j = await r.json(), a = j.address || {};
    text = [a.state, a.city || a.town || a.village || a.county, a.suburb || a.neighbourhood || a.city_district, a.road, a.house_number && 'پلاک ' + toFa(a.house_number)].filter((x, i, arr) => x && x !== arr[i - 1]).join('، ') || j.display_name || '';
  } catch { /* آفلاین یا بلاک: فقط مختصات */ }
  return { lat: +lat.toFixed(6), lng: +lng.toFixed(6), acc: Math.round(accuracy), text };
}

async function customerForm(id) {
  const c = id === 'new' ? {} : await get('customers', +id);
  if (!c) return (location.hash = '#/customers');
  chrome({ title: id === 'new' ? 'مشتری جدید' : 'ویرایش مشتری', back: '#/customers' });
  view.innerHTML = `<div class="card"><label>نام مشتری *<input id="name" value="${esc(c.name || '')}"></label><label>تلفن<input id="phone" inputmode="tel" value="${esc(c.phone || '')}"></label><div><b style="font-size:.9rem">آدرس‌ها</b><div id="adrs"></div><button class="btn sec" id="addA" type="button" style="margin-top:6px">＋ آدرس جدید</button></div><label>کد ملی / شناسه اقتصادی<input id="nid" value="${esc(c.nid || '')}"></label></div><button class="btn" id="s">ذخیره</button>${c.id ? '<br><button class="btn red" id="d">حذف مشتری</button>' : ''}`;
  let addrs = c.addresses?.length ? c.addresses.map(a => ({ ...a })) : (c.address ? [{ label: '', text: c.address }] : [{ label: '', text: '' }]);
  const readA = () => { document.querySelectorAll('#adrs .adr').forEach((el, i) => { addrs[i].label = el.querySelector('.al').value; addrs[i].text = el.querySelector('.at').value; }); };
  const drawA = () => {
    $('#adrs').innerHTML = addrs.map((a, i) => `<div class="adr card" style="margin:8px 0;padding:10px"><div class="row" style="gap:6px"><input class="al" placeholder="برچسب مثل: مغازه، خانه" value="${esc(a.label)}" style="flex:1"><button class="btn red" type="button" data-rm="${i}" style="width:auto;padding:8px 12px;margin:0">✕</button></div><textarea class="at" rows="2" placeholder="متن آدرس">${esc(a.text)}</textarea><button class="btn sec" type="button" data-loc="${i}" style="margin:6px 0 0;padding:9px;font-size:14px">📍 ثبت موقعیت فعلی (GPS)</button>${a.lat != null ? `<div class="sub">📌 <bdi dir="ltr">${a.lat}, ${a.lng}</bdi> (دقت ±${toFa(a.acc || 0)} متر) · <a href="${mapUrl(a.lat, a.lng)}" target="_blank" rel="noopener">نقشه</a> · <a href="#" data-clr="${i}">حذف موقعیت</a></div>` : ''}</div>`).join('');
    document.querySelectorAll('#adrs [data-loc]').forEach(b => b.onclick = async () => {
      readA(); const i = +b.dataset.loc; b.disabled = true; b.textContent = 'در حال دریافت موقعیت…';
      try {
        const p = await whereAmI(); readA();
        Object.assign(addrs[i], { lat: p.lat, lng: p.lng, acc: p.acc });
        if (p.text && !addrs[i].text.trim()) addrs[i].text = p.text;
        toast(p.text ? 'موقعیت و آدرس ثبت شد؛ متن آدرس را بررسی کنید' : 'موقعیت ثبت شد (آدرس متنی را خودتان بنویسید)');
      } catch (e) { toast(geoErr(e)); }
      drawA();
    });
    document.querySelectorAll('#adrs [data-clr]').forEach(a => a.onclick = ev => { ev.preventDefault(); readA(); const x = addrs[+a.dataset.clr]; delete x.lat; delete x.lng; delete x.acc; drawA(); });
    document.querySelectorAll('#adrs [data-rm]').forEach(b => b.onclick = () => { readA(); addrs.splice(+b.dataset.rm, 1); if (!addrs.length) addrs.push({ label: '', text: '' }); drawA(); });
  };
  drawA();
  $('#addA').onclick = () => { readA(); addrs.push({ label: '', text: '' }); drawA(); };
  $('#s').onclick = async () => { const name = $('#name').value.trim(); if (!name) return toast('نام را وارد کنید'); readA(); const addresses = addrs.map(a => ({ label: a.label.trim(), text: a.text.trim(), ...(a.lat != null ? { lat: a.lat, lng: a.lng, acc: a.acc } : {}) })).filter(a => a.text || a.lat != null); await put('customers', { ...c, name, phone: $('#phone').value.trim(), addresses, address: addresses[0]?.text || '', nid: $('#nid').value.trim() }); toast('ذخیره شد'); location.hash = '#/customers'; };
  if (c.id) view.insertAdjacentHTML('beforeend', `<a class="btn sec" href="#/customer/${c.id}/report" style="margin-top:10px">📊 گزارش مشتری</a>`);
  if (c.id) $('#d').onclick = async () => { if (await ask('این مشتری حذف شود؟')) { await del('customers', c.id); location.hash = '#/customers'; } };
}

/* ---------- کالاها ---------- */
async function customerReport(id) {
  const c = await get('customers', +id);
  if (!c) return (location.hash = '#/customers');
  chrome({ title: 'گزارش مشتری', back: '#/customer/' + id });
  const addrs = c.addresses?.length ? c.addresses : (c.address ? [{ label: '', text: c.address }] : []);
  const list = (await all('invoices')).filter(i => String(i.customerId) === String(c.id) || (!i.customerId && i.customerName === c.name)).sort((x, y) => (y.date || '').localeCompare(x.date || ''));
  const t = list.filter(i => i.kind !== 'proforma').reduce((o, i) => { const k = calc(i), z = sg(i); o.total += z * k.total; o.paid += z * Math.min(k.paid, k.total); o.due += z * k.due; return o; }, { total: 0, paid: 0, due: 0 });
  const allInv = await all('invoices'), advC = (await getAdv()).filter(a => String(a.customerId) === String(c.id) || (!a.customerId && a.customerName === c.name)), advRem = advC.reduce((s, a) => s + Math.max(0, advRemain(a, allInv)), 0);
  view.innerHTML = `<div class="card"><b class="big">${esc(c.name)}</b>${c.phone ? `<div class="sub">${toFa(esc(c.phone))}</div>` : ''}
    <div class="sub" style="margin-top:8px"><b>آدرس‌ها</b></div>
    ${addrs.length ? addrs.map(a => `<div style="padding:4px 0">${a.label ? `<span class="badge">${esc(a.label)}</span> ` : ''}${esc(a.text)}${a.lat != null ? ` <a href="${mapUrl(a.lat, a.lng)}" target="_blank" rel="noopener">📍 نقشه</a>` : ''}</div>`).join('') : '<div class="sub">آدرسی ثبت نشده</div>'}
  </div>
  <div class="card"><div class="row" style="padding:3px 0"><span>تعداد فاکتور</span><b>${toFa(list.length)}</b></div>
    <div class="row" style="padding:3px 0"><span>جمع خرید</span><b>${rial(t.total)}</b></div>
    <div class="row" style="padding:3px 0"><span>دریافتی</span><b>${rial(t.paid)}</b></div>
    <div class="row" style="padding:3px 0"><span>مانده بدهی</span><b>${rial(t.due)}</b></div>${advRem ? `<div class="row" style="padding:3px 0"><span>پیش‌پرداخت مصرف‌نشده</span><b>${rial(advRem)}</b></div>` : ''}</div>
  <div class="btns"><a class="btn" href="#/customer/${c.id}/statement">📄 صورت‌حساب</a><button class="btn sec" id="cadv">➕ پیش‌پرداخت</button></div>
  <div class="sub" style="margin:8px 4px">فاکتورها</div>
  ${list.length ? list.map(i => `<a class="card item" href="#/invoice/${i.id}/view"><div class="big">${docOf(i)} ${toFa(i.number)} · ${showDate(i.date)}</div><div class="sub">${sg(i) < 0 ? '−' : ''}${rial(calc(i).total)} · ${i.kind === 'proforma' ? 'پیش‌فاکتور' : status(i)[1]}</div></a>`).join('') : empty('🧾', 'فاکتوری برای این مشتری نیست')}`;
  $('#cadv').onclick = () => addAdvance({ customerName: c.name });
}
async function products() {
  chrome({ title: 'کالاها و خدمات', fab: () => (location.hash = '#/product/new') });
  const list = (await all('products')).sort((a, b) => a.name.localeCompare(b.name, 'fa'));
  view.innerHTML = `<input class="search" id="q" placeholder="جستجوی کالا…"><div id="l"></div>`;
  const draw = q => { const r = list.filter(p => p.name.includes(q)); $('#l').innerHTML = r.length ? r.map(p => `<a class="card item" href="#/product/${p.id}"><div class="row"><div class="big">${esc(p.name)}</div><div>${rial(p.price)}</div></div><div class="sub">واحد: ${esc(p.unit || 'عدد')}</div></a>`).join('') : empty('📦', 'کالایی ثبت نشده'); };
  draw(''); $('#q').oninput = e => draw(e.target.value);
}
const TPLS = [['poster', 'پوستر (بلوک رنگی و مبلغ درشت)'], ['silver', 'مخملی (خاکستری)'], ['coupon', 'کوپن (برش‌خورده)'], ['brutal', 'نئو‌بروتال (خط ضخیم)'], ['aurora', 'ابر (شیشه‌ای روشن)'], ['manuscript', 'سرلوح (قاب ایرانی)']];
const tplId = t => (TPLS.some(([v]) => v === t) ? t : 'poster');
const BSM = [['bt', 'بسمه تعالی'], ['bs', 'بسم الله الرحمن الرحیم'], ['kr', 'و هو خیر الرازقین'], ['no', '']];
const bsmText = k => (BSM.find(([v]) => v === (k ?? 'bt')) || BSM[0])[1];
const tplHidden = async () => (await getSetting('hiddenTpls', [])) || [];
const tplVisible = async (cur) => { const h = await tplHidden(); return TPLS.filter(([v]) => !h.includes(v) || v === cur); };
const COLORS = [['#0f766e', 'سبز دریایی'], ['#1d4ed8', 'آبی'], ['#7c3aed', 'بنفش'], ['#b91c1c', 'قرمز'], ['#92400e', 'قهوه‌ای'], ['#111827', 'مشکی'], ['#0e7490', 'فیروزه‌ای'], ['#be185d', 'صورتی'], ['#c2410c', 'نارنجی'], ['#15803d', 'سبز'], ['#1e3a8a', 'سرمه‌ای'], ['#a16207', 'طلایی']];
const UNITS = ['عدد', 'متر', 'متر مربع', 'متر مکعب', 'کیلوگرم', 'گرم', 'لیتر', 'ساعت', 'روز', 'ماه', 'جلسه', 'بسته', 'کارتن', 'جفت', 'سرویس'];
const unitSel = (v, attrs = '') => { v = v || 'عدد'; const l = UNITS.includes(v) ? UNITS : [...UNITS, v]; return `<select ${attrs}>${l.map(u => `<option${u === v ? ' selected' : ''}>${esc(u)}</option>`).join('')}<option value="__new">+ واحد دیگر…</option></select>`; };
const unitPick = (el, cb) => { if (el.value !== '__new') return cb && cb(el.value); const u = (prompt('نام واحد را بنویسید') || '').trim(); if (u) { el.insertBefore(new Option(u, u), el.lastElementChild); el.value = u; } else el.value = 'عدد'; cb && cb(el.value); };

async function productForm(id) {
  const p = id === 'new' ? {} : await get('products', +id);
  if (!p) return (location.hash = '#/products');
  chrome({ title: id === 'new' ? 'کالای جدید' : 'ویرایش کالا', back: '#/products' });
  view.innerHTML = `<div class="card"><label>نام کالا / خدمت *<input id="name" value="${esc(p.name || '')}"></label><label>نوع<select id="ptype"><option value="service"${p.type !== 'purchase' ? ' selected' : ''}>خدمات</option><option value="purchase"${p.type === 'purchase' ? ' selected' : ''}>کالای خریداری‌شده برای پروژه (قیمت خرید)</option></select></label><div class="g2"><label>قیمت واحد (ریال)<input id="price" inputmode="numeric" value="${p.price ? fmt(p.price) : ''}"></label><label>واحد${unitSel(p.unit, 'id="unit"')}</label></div></div><button class="btn" id="s">ذخیره</button>${p.id ? '<br><button class="btn red" id="d">حذف</button>' : ''}`;
  $('#unit').onchange = e => unitPick(e.target);
  $('#price').oninput = e => { const n = num(e.target.value); e.target.value = n ? fmt(n) : ''; };
  $('#s').onclick = async () => { const name = $('#name').value.trim(); if (!name) return toast('نام را وارد کنید'); await put('products', { ...p, name, type: $('#ptype').value, price: num($('#price').value), unit: $('#unit').value }); toast('ذخیره شد'); location.hash = '#/products'; };
  if (p.id) $('#d').onclick = async () => { if (await ask('این کالا حذف شود؟')) { await del('products', p.id); location.hash = '#/products'; } };
}

/* ---------- فاکتورها ---------- */
const METHODS = [['cash', 'نقد'], ['card', 'کارت‌به‌کارت'], ['pos', 'کارتخوان'], ['transfer', 'حواله / پایا'], ['cheque', 'چک'], ['other', 'سایر']];
const methodName = k => (k === 'advance' ? 'کسر از پیش‌پرداخت' : (METHODS.find(([v]) => v === k) || METHODS[5])[1]);
const sg = inv => (inv.kind === 'return' ? -1 : 1);
const newId = () => 'p' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
const paymentsOf = inv => (Array.isArray(inv.payments) ? inv.payments : (inv.paid ? [{ id: 'p0', date: inv.date, amount: inv.paid, method: 'cash', note: 'ثبت‌شده قبلی' }] : []));
const paidSum = inv => paymentsOf(inv).reduce((s, p) => s + (p.amount || 0), 0);
// کالای خریداری‌شده: قیمت خرید ذخیره می‌شود و کارمزد (inv.fee٪) در قیمت واحدِ مشتری ادغام می‌شود
const unitOf = (inv, i) => (i.type === 'purchase' && inv.fee ? Math.round(i.price * (1 + inv.fee / 100)) : i.price);
const calc = inv => { const sub = inv.items.reduce((s, i) => s + Math.round(i.qty * unitOf(inv, i)), 0); const buy = inv.items.filter(i => i.type === 'purchase').reduce((s, i) => s + Math.round(i.qty * i.price), 0), pur = inv.items.filter(i => i.type === 'purchase').reduce((s, i) => s + Math.round(i.qty * unitOf(inv, i)), 0); const disc = Math.min(inv.discount || 0, sub); const tax = Math.round((sub - disc) * (inv.taxRate || 0) / 100); const total = sub - disc + tax; const paid = paidSum(inv); return { sub, disc, tax, total, paid, due: total - paid, buy, fee: pur - buy }; };
const itemRowsHtml = inv => {
  const pur = i => i.type === 'purchase', sv = inv.items.filter(i => !pur(i)), bu = inv.items.filter(pur), both = sv.length && bu.length; let n = 0;
  const row = i => `<tr><td>${toFa(++n)}</td><td>${esc(i.name)}</td><td>${toFa(i.qty)} ${esc(i.unit || '')}</td><td>${fmt(unitOf(inv, i))}</td><td>${fmt(i.qty * unitOf(inv, i))}</td></tr>`, grp = t => `<tr class="grp"><td colspan="5">${t}</td></tr>`;
  return (both ? grp('خدمات') : '') + sv.map(row).join('') + (both ? grp('اقلام خریداری‌شده برای پروژه') : '') + bu.map(row).join('');
};
const status = inv => { const t = calc(inv), L = inv.kind === 'return' ? ['تسویه‌شده', 'بخشی تسویه‌شده', 'تسویه‌نشده'] : ['پرداخت‌شده', 'پرداخت ناقص', 'پرداخت‌نشده']; return t.due <= 0 ? ['paid', L[0]] : t.paid > 0 ? ['part', L[1]] : ['unpaid', L[2]]; };
const isOverdue = inv => (inv.kind || 'invoice') === 'invoice' && !!inv.dueDate && inv.dueDate < isoToday() && calc(inv).due > 0;
const docOf = inv => (inv.kind === 'proforma' ? 'پیش‌فاکتور' : inv.kind === 'return' ? 'برگشت از فروش' : 'فاکتور فروش');

async function invoices() {
  chrome({ title: 'فاکتورها', fab: () => (location.hash = '#/invoice/new') });
  const sh = await activeShop(), sl = await shops();
  const list = (await all('invoices')).filter(i => inShop(i, sh)).sort((a, b) => b.number - a.number);
  const finl = list.filter(i => i.kind !== 'proforma'), recv = finl.reduce((s, i) => s + sg(i) * calc(i).due, 0), overL = finl.filter(isOverdue);
  const strip = recv > 0 ? `<a class="card item" href="#/debtors" style="border-inline-start:4px solid var(--red)"><div class="row"><div><b>مطالبات: ${rial(recv)}</b>${overL.length ? `<div class="sub" style="color:var(--red)">${toFa(overL.length)} فاکتور معوق</div>` : '<div class="sub">مشاهده‌ی بدهکاران و یادآوری</div>'}</div><span>›</span></div></a>` : '';
  const fd = await getSetting('formDraft', null), dcard = fd && Date.now() - fd.ts < 14 * 864e5 ? `<a class="card item" href="#/invoice/${fd.id}" style="border-inline-start:4px solid var(--warn)"><b>📝 پیش‌نویس ذخیره‌نشده</b><div class="sub">${esc(fd.inv.customerName || 'بدون نام')} · ادامه‌ی ویرایش ›</div></a>` : '';
  view.innerHTML = `${dcard}${await backupBanner()}${strip}<select id="sw">${sl.map(x => `<option value="${x.id}" ${x.id === sh.id ? 'selected' : ''}>${esc(x.name)}</option>`).join('')}</select><input class="search" id="q" placeholder="جستجوی مشتری، شماره یا مبلغ…"><div class="g2"><select id="fs"><option value="">همه وضعیت‌ها</option><option value="paid">پرداخت‌شده</option><option value="part">پرداخت ناقص</option><option value="unpaid">پرداخت‌نشده</option><option value="overdue">معوق (سررسید گذشته)</option></select><select id="fk"><option value="">همه‌ی اسناد</option><option value="invoice">فقط فاکتور</option><option value="proforma">فقط پیش‌فاکتور</option><option value="return">فقط برگشت از فروش</option></select></div><div class="sub" id="cnt" style="margin:8px 0"></div><div id="l"></div>`;
  $('#sw').onchange = async e => { await setSetting('activeShop', e.target.value); invoices(); };
  const draw = () => {
    const q = $('#q').value.trim().replace(/[۰-۹]/g, d => '۰۱۲۳۴۵۶۷۸۹'.indexOf(d)).replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[,٬،]/g, '');
    const fs = $('#fs').value, fk = $('#fk').value;
    const r = list.filter(i => {
      if (fk && (i.kind || 'invoice') !== fk) return false;
      if (fs === 'overdue') { if (!isOverdue(i)) return false; } else if (fs && status(i)[0] !== fs) return false;
      if (!q) return true;
      return (i.customerName || '').includes(q) || String(i.number).includes(q) || toFa(i.number).includes(q) || String(calc(i).total).includes(q) || (i.customerAddress || '').includes(q) || (i.project || '').includes(q);
    });
    $('#cnt').textContent = `${toFa(r.length)} مورد`;
    let last = '';
    $('#l').innerHTML = r.length ? r.map(i => {
      const k = jMonthKey(i.date), head = k !== last ? `<div class="sub" style="margin:14px 4px 6px;font-weight:700">${MONTHS[k % 100 - 1]} ${toFa(~~(k / 100))}</div>` : '';
      last = k;
      const [c, l] = status(i);
      return `${head}<a class="card item" href="#/invoice/${i.id}" style="padding:10px 12px;margin:6px 0"><div class="row"><b>${toFa(i.number)} · ${esc(i.customerName || 'بدون نام')}</b><b>${sg(i) < 0 ? '−' : ''}${rial(calc(i).total)}</b></div><div class="row sub" style="margin-top:4px"><span>${showDate(i.date)}${i.kind === 'proforma' ? ' · پیش‌فاکتور' : i.kind === 'return' ? ' · برگشت از فروش' : ''}${i.project ? ' · 📁 ' + esc(i.project) : ''}</span><span>${isOverdue(i) ? '<span class="badge unpaid">معوق</span> ' : ''}${c !== 'unpaid' && i.kind !== 'proforma' ? `<span class="badge ${c}">${l}</span>` : ''}</span></div></a>`;
    }).join('') : empty('🧾', 'هنوز فاکتوری نساخته‌اید<br>با دکمه + شروع کنید'); };
  draw(); $('#q').oninput = draw; $('#fs').onchange = draw; $('#fk').onchange = draw;
  if ($('#bkgo')) { $('#bkgo').onclick = async () => { if (await doBackup(true)) { toast('پشتیبان گرفته شد'); invoices(); } }; $('#bklater').onclick = async () => { await setSetting('bkSnooze', Date.now() + 2 * 864e5); invoices(); }; }
}

async function invoiceForm(id) {
  const settings = await activeShop();
  let inv; const fromCopy = id === 'new' && !!draft;
  if (id === 'new') { const nums = (await all('invoices')).filter(i => inShop(i, settings)).map(i => i.number); const nextNo = Math.max(settings.startNo ? settings.startNo - 1 : 0, ...nums, 0) + 1; inv = draft ? { ...draft, shopId: settings.id, number: nextNo } : { shopId: settings.id, number: nextNo, date: isoToday(), customerId: null, customerName: '', items: [{ name: '', qty: 1, price: 0, unit: 'عدد' }], discount: 0, taxRate: 0, fee: settings.defFee || 0, paid: 0, note: '', kind: 'invoice', template: 'classic', color: '#0f766e', payments: [] }; draft = null; }
  else inv = await get('invoices', +id);
  if (!inv) return (location.hash = '#/invoices');
  const projNames = [...new Set((await all('invoices')).map(projOf).filter(Boolean))];
  const fd = await getSetting('formDraft', null); let restored = false;
  if (fd && String(fd.id) === String(id) && !fromCopy && Date.now() - fd.ts < 14 * 864e5) { inv = fd.inv; restored = true; }
  if (!Array.isArray(inv.payments)) inv.payments = paymentsOf(inv).map(p => ({ ...p }));
  chrome({ title: id === 'new' ? 'فاکتور جدید' : 'ویرایش فاکتور ' + toFa(inv.number), back: true });
  const custs = await all('customers'), prods = await all('products');
  const tplList = await tplVisible(inv.template = tplId(inv.template));
  const [jy, jm, jd] = isoToJ(inv.date);
  view.innerHTML = `${restored ? '<div class="card" style="border:1px solid #fde68a;background:#fffbeb"><div class="row"><span>📝 پیش‌نویس ذخیره‌نشده‌ی شما بازیابی شد</span><button class="btn sec" id="dropdraft" type="button" style="width:auto;padding:6px 12px;margin:0">دور انداختن</button></div></div>' : ''}
  <div class="card"><div class="g2"><label>شماره<input id="no" inputmode="numeric" value="${toFa(inv.number)}"></label><label>تاریخ (شمسی)${dateField('date', inv.date)}</label></div><label>سررسید پرداخت (اختیاری)${dateField('due', inv.dueDate)}</label><label>پروژه (اختیاری)<input id="proj" list="projl" value="${esc(inv.project || '')}"><datalist id="projl">${projNames.map(n => `<option value="${esc(n)}">`).join('')}</datalist></label>
  <label>مشتری<div class="row" style="gap:6px"><input id="cn" placeholder="نام مشتری" value="${esc(inv.customerName)}"><button class="btn sec" id="pc" style="width:auto;padding:10px 14px;margin-top:4px">انتخاب</button></div></label><label>آدرس مشتری<textarea id="ca" rows="2" placeholder="اختیاری">${esc(inv.customerAddress || '')}</textarea></label><button class="btn sec" id="pa" type="button" style="margin-top:6px">📍 انتخاب از آدرس‌های مشتری</button><button class="btn sec" id="ph" type="button" style="margin-top:6px">📡 ثبت آدرس از موقعیت فعلی (GPS)</button></div>
  <div class="card"><div class="g3"><label>نوع سند<select id="kind"><option value="invoice"${(inv.kind || 'invoice') === 'invoice' ? ' selected' : ''}>فاکتور</option><option value="proforma"${inv.kind === 'proforma' ? ' selected' : ''}>پیش‌فاکتور</option><option value="return"${inv.kind === 'return' ? ' selected' : ''}>برگشت از فروش</option></select></label><label>قالب<select id="tpl">${tplList.map(([v, n]) => `<option value="${v}"${(inv.template || 'classic') === v ? ' selected' : ''}>${n}</option>`).join('')}</select></label><label>رنگ<select id="color">${COLORS.map(([v, n]) => `<option value="${v}"${(inv.color || '#0f766e') === v ? ' selected' : ''}>${n}</option>`).join('')}</select></label></div><button class="btn sec" id="gal" type="button" style="margin-top:4px">🎨 مرور قالب‌ها با پیش‌نمایش زنده</button></div>
  <h3>اقلام</h3><div id="items"></div>
  <button class="btn sec" id="add">+ افزودن ردیف</button><br><button class="btn sec" id="addp">📦 افزودن از لیست کالا</button><br>
  <div class="card"><div class="${/*tax*/ inv.taxRate ? 'g2' : ''}"><label>تخفیف (ریال)<input id="disc" inputmode="numeric" value="${inv.discount ? fmt(inv.discount) : ''}"></label>${inv.taxRate ? `<label>مالیات (٪)<input id="tax" inputmode="numeric" value="${toFa(inv.taxRate)}"></label>` : '<input id="tax" type="hidden" value="0">'}</div><div id="feeBox"${inv.items.some(i => i.type === 'purchase') ? '' : ' hidden'}><label>کارمزد خرید و حمل (٪)<span class="sub" style="display:block;margin:2px 0">در قیمت اقلام «خرید» ادغام می‌شود و روی فاکتور دیده نمی‌شود</span><input id="fee" inputmode="decimal" value="${toFa(inv.fee || 0)}"></label></div>
  <div class="row" style="margin:4px 0 6px"><b>پرداخت‌ها</b><button class="btn sec" id="addpay" type="button" style="width:auto;padding:7px 12px;margin:0">+ ثبت پرداخت</button></div><div id="pays" style="margin-bottom:10px"></div>
  <label>توضیحات<textarea id="note" rows="2">${esc(inv.note || '')}</textarea></label></div>
  <div class="card tot" id="tot"></div><button class="btn" id="save">ذخیره فاکتور</button>`;
  const itemsEl = $('#items');
  const drawItems = () => { itemsEl.innerHTML = inv.items.map((it, k) => `<div class="line"><div class="row"><input data-k="${k}" data-f="name" placeholder="شرح کالا / خدمت" value="${esc(it.name)}"><button class="x" data-del="${k}">✕</button></div><div class="seg" data-k="${k}"><button type="button" data-t="service" class="${it.type === 'purchase' ? '' : 'on'}">خدمات</button><button type="button" data-t="purchase" class="${it.type === 'purchase' ? 'on' : ''}">خرید برای پروژه</button></div><div class="g3" style="margin-top:6px"><label>تعداد<input data-k="${k}" data-f="qty" inputmode="decimal" value="${toFa(it.qty)}"></label><label>واحد${unitSel(it.unit, `data-k="${k}" data-f="unit"`)}</label><label>${it.type === 'purchase' ? 'قیمت خرید' : 'قیمت واحد'}<input data-k="${k}" data-f="price" inputmode="numeric" value="${it.price ? fmt(it.price) : ''}"></label></div><div class="sub" style="text-align:left">${lineSub(it)}</div></div>`).join(''); };
  function lineSub(it) { const u = unitOf(inv, it), tot = 'جمع: ' + rial(Math.round(it.qty * u)); return it.type === 'purchase' && inv.fee ? `قیمت برای مشتری: ${fmt(u)} · ${tot}` : tot; }
  function refreshSubs() { itemsEl.querySelectorAll('.line').forEach((ln, k) => { if (inv.items[k]) ln.querySelector('.sub').textContent = lineSub(inv.items[k]); }); }
  const readTop = () => { inv.customerName = $('#cn').value.trim(); inv.customerAddress = $('#ca').value.trim(); inv.discount = num($('#disc').value); inv.fee = num($('#fee').value); inv.project = $('#proj').value.trim(); inv.taxRate = num($('#tax').value); inv.note = $('#note').value; inv.kind = $('#kind').value; inv.template = $('#tpl').value; inv.color = $('#color').value; };
  const totals = () => { readTop(); $('#feeBox').hidden = !inv.items.some(i => i.type === 'purchase'); refreshSubs(); const t = calc(inv); $('#tot').innerHTML = `<div><span>جمع اقلام</span><span>${rial(t.sub)}</span></div><div><span>تخفیف</span><span>${rial(t.disc)}</span></div>${t.tax ? `<div><span>مالیات (${toFa(inv.taxRate)}٪)</span><span>${rial(t.tax)}</span></div>` : ''}<div class="gt"><span>مبلغ قابل پرداخت</span><span>${rial(t.total)}</span></div><div class="words">${inv.template === 'emerald' ? '<b>مبلغ کل به حروف:</b> ' : ''}${words(t.total)} ریال</div><div><span>مانده</span><span style="color:${t.due > 0 ? 'var(--red)' : 'var(--ok)'}">${rial(t.due)}</span></div>`; };
  drawItems(); totals();
  const drawPays = () => { $('#pays').innerHTML = inv.payments.length ? inv.payments.map(p => `<div class="pay" data-pid="${p.id}"><div><b>${rial(p.amount)}</b><div class="sub">${showDate(p.date)} · ${methodName(p.method)}${p.chequeNo ? ' · چک ' + toFa(esc(p.chequeNo)) : ''}${p.chequeDue ? ' · سررسید ' + showDate(p.chequeDue) : ''}</div></div><button class="x" data-dp="${p.id}" type="button" aria-label="حذف پرداخت">✕</button></div>`).join('') : '<div class="sub">پرداختی ثبت نشده</div>'; };
  drawPays();
  $('#pays').onclick = async e => {
    const dl = e.target.closest('[data-dp]'); if (dl) { inv.payments = inv.payments.filter(p => p.id !== dl.dataset.dp); drawPays(); return totals(); }
    const row = e.target.closest('[data-pid]'); if (!row) return;
    const p = await payDialog(inv.payments.find(x => x.id === row.dataset.pid)); if (p) { inv.payments = inv.payments.map(x => (x.id === p.id ? p : x)); drawPays(); totals(); }
  };
  $('#addpay').onclick = async () => { readTop(); const p = await payDialog({ amount: Math.max(0, calc(inv).due) }); if (p) { inv.payments.push(p); drawPays(); totals(); } };
  itemsEl.addEventListener('input', e => { const { k, f } = e.target.dataset; if (k === undefined) return; const it = inv.items[k]; if (f === 'unit') return; if (f === 'name') it.name = e.target.value; else { it[f] = num(e.target.value); if (f === 'price') { const v = it.price; e.target.value = v ? fmt(v) : ''; } e.target.closest('.line').querySelector('.sub').textContent = lineSub(it); } totals(); });
  itemsEl.addEventListener('click', e => { const b = e.target.closest('[data-t]'); if (!b) return; inv.items[+b.closest('.seg').dataset.k].type = b.dataset.t; drawItems(); totals(); });
  itemsEl.addEventListener('change', e => { const { k, f } = e.target.dataset; if (f === 'unit') unitPick(e.target, v => { inv.items[k].unit = v; }); });
  itemsEl.addEventListener('click', e => { const k = e.target.dataset.del; if (k === undefined) return; inv.items.splice(k, 1); if (!inv.items.length) inv.items.push({ name: '', qty: 1, price: 0, unit: 'عدد' }); drawItems(); totals(); });
  ['disc', 'fee'].forEach(i => $('#' + i).addEventListener('input', e => { const n = num(e.target.value); e.target.value = n ? fmt(n) : ''; totals(); }));
  ['tax', 'cn', 'ca', 'note'].forEach(i => $('#' + i).addEventListener('input', totals));
  $('#add').onclick = () => { inv.items.push({ name: '', qty: 1, price: 0, unit: 'عدد' }); drawItems(); itemsEl.lastElementChild.querySelector('input').focus(); totals(); };
  const addrList = c => c?.addresses?.length ? c.addresses : (c?.address ? [{ label: '', text: c.address }] : []);
  const pickAddr = c => {
    const l = addrList(c);
    if (l.length <= 1) { $('#ca').value = l[0]?.text || ''; return; }
    const d = sheet(`<h3>انتخاب آدرس</h3>${l.map((a, i) => `<div class="card" data-a="${i}"><b>${esc(a.label || 'آدرس ' + toFa(i + 1))}</b><div class="sub">${esc(a.text)}</div></div>`).join('')}`);
    setTimeout(() => { sheet.cur.onclick = e => { const el = e.target.closest('[data-a]'); if (el) { $('#ca').value = l[+el.dataset.a].text; sheet.cur.close(); } else if (e.target === sheet.cur) sheet.cur.close(); }; });
  };
  $('#pa').onclick = () => { const c = custs.find(x => x.id == inv.customerId) || custs.find(x => x.name === $('#cn').value.trim()); if (!c) return toast('ابتدا مشتری را انتخاب کنید'); pickAddr(c); };
  $('#ph').onclick = async () => {
    const b = $('#ph'); b.disabled = true; b.textContent = 'در حال دریافت موقعیت…';
    try {
      const p = await whereAmI();
      $('#ca').value = p.text || `موقعیت GPS: ${p.lat}, ${p.lng}`;
      toast(p.text ? 'آدرس از موقعیت فعلی پر شد؛ بررسی کنید' : 'آدرس متنی پیدا نشد؛ مختصات نوشته شد');
      const c = custs.find(x => x.id == inv.customerId) || custs.find(x => x.name === $('#cn').value.trim());
      if (c && await ask(`این موقعیت به آدرس‌های «${esc(c.name)}» هم اضافه شود؟`)) {
        const l = addrList(c).map(a => ({ ...a })); l.push({ label: 'ثبت با GPS', text: $('#ca').value.trim(), lat: p.lat, lng: p.lng, acc: p.acc });
        Object.assign(c, { addresses: l, address: l[0].text }); await put('customers', c); toast('به مشتری اضافه شد');
      }
    } catch (e) { toast(geoErr(e)); }
    b.disabled = false; b.textContent = '📡 ثبت آدرس از موقعیت فعلی (GPS)';
  };
  $('#pc').onclick = async () => { if (!custs.length) return toast('ابتدا مشتری ثبت کنید'); const d = sheet(`<h3>انتخاب مشتری</h3>${custs.map(c => `<div class="card" data-c="${c.id}"><b>${esc(c.name)}</b><div class="sub">${toFa(esc(c.phone || ''))}</div></div>`).join('')}`); setTimeout(() => { sheet.cur.onclick = e => { const el = e.target.closest('[data-c]'); if (el) { const c = custs.find(x => x.id == el.dataset.c); inv.customerId = c.id; $('#cn').value = c.name; sheet.cur.close(); pickAddr(c); totals(); } else if (e.target === sheet.cur) sheet.cur.close(); }; }); };
  $('#addp').onclick = () => { if (!prods.length) return toast('ابتدا کالا ثبت کنید'); sheet(`<h3>انتخاب کالا</h3>${prods.map(p => `<div class="card" data-p="${p.id}"><div class="row"><b>${esc(p.name)}</b><span>${rial(p.price)}</span></div></div>`).join('')}`); setTimeout(() => { sheet.cur.onclick = e => { const el = e.target.closest('[data-p]'); if (el) { const p = prods.find(x => x.id == el.dataset.p); const last = inv.items[inv.items.length - 1]; if (last && !last.name && !last.price) inv.items.pop(); inv.items.push({ name: p.name, qty: 1, price: p.price, unit: p.unit, type: p.type || 'service' }); sheet.cur.close(); drawItems(); totals(); } else if (e.target === sheet.cur) sheet.cur.close(); }; }); };
  $('#gal').onclick = () => {
    readTop();
    const real = inv.items.filter(i => i.name.trim() || i.price);
    const demo = real.length ? real : [{ name: 'نمونه کالا', qty: 2, price: 1500000, unit: 'عدد' }, { name: 'خدمات نصب', qty: 1, price: 800000, unit: 'عدد' }, { name: 'هزینه ارسال', qty: 1, price: 250000, unit: 'عدد' }];
    const base = { ...inv, items: demo, date: parseJ($('#date').value) || inv.date, number: num($('#no').value) || inv.number };
    const sws = COLORS.map(([v, n]) => `<button type="button" class="sw${(inv.color || '#0f766e') === v ? ' on' : ''}" data-col="${v}" style="background:${v}" aria-label="${n}"></button>`).join('');
    sheet(`<h3>انتخاب قالب و رنگ</h3><div class="sws">${sws}</div><div class="gal">${tplList.map(([v, n]) => `<div class="tile${tplId(inv.template) === v ? ' on' : ''}" data-t="${v}"><div class="pv"><div class="pvi">${sheetHtml({ ...base, template: v }, settings, null)}</div></div><div class="tn">${n}</div></div>`).join('')}</div>`);
    const d = sheet.cur;
    d.querySelectorAll('.pv').forEach(p => { p.style.height = Math.round(p.clientWidth * 1.3) + 'px'; p.firstElementChild.style.transform = `scale(${p.clientWidth / 380})`; });
    d.onclick = e => {
      const sw = e.target.closest('[data-col]'), tl = e.target.closest('[data-t]');
      if (sw) { inv.color = sw.dataset.col; $('#color').value = inv.color; d.querySelectorAll('.sheet').forEach(x => x.style.setProperty('--p', inv.color)); d.querySelectorAll('.sw').forEach(b => b.classList.toggle('on', b === sw)); }
      else if (tl) { $('#tpl').value = tl.dataset.t; inv.template = tl.dataset.t; d.close(); toast('قالب انتخاب شد'); }
      else if (e.target === d) d.close();
    };
  };
  // ذخیره‌ی خودکار پیش‌نویس: هر ۱٫۵ ثانیه، هنگام خروج از صفحه و هنگام رفتن برنامه به پس‌زمینه
  formAbort?.abort(); const ac = formAbort = new AbortController();
  const snap = () => { readTop(); const dr = $('#due').value.trim(); return { ...inv, number: num($('#no').value) || inv.number, date: parseJ($('#date').value) || inv.date, dueDate: dr ? (parseJ(dr) || inv.dueDate || null) : null }; };
  let lastSig = ''; try { lastSig = JSON.stringify(snap()); } catch { /* */ }
  const saveDraft = async () => { if (ac.signal.aborted) return; try { const o = snap(), sig = JSON.stringify(o); if (sig === lastSig) return; lastSig = sig; await setSetting('formDraft', { id, ts: Date.now(), inv: o }); } catch { /* */ } };
  const iv = setInterval(saveDraft, 1500); formFlush = saveDraft;
  document.addEventListener('visibilitychange', () => { if (document.hidden) saveDraft(); }, { signal: ac.signal });
  addEventListener('pagehide', saveDraft, { signal: ac.signal });
  ac.signal.addEventListener('abort', () => clearInterval(iv));
  if ($('#dropdraft')) $('#dropdraft').onclick = async () => { ac.abort(); formFlush = null; await del('settings', 'formDraft'); invoiceForm(id); };
  $('#save').onclick = async () => {
    readTop(); const date = parseJ($('#date').value); if (!date) return toast('تاریخ نامعتبر است (مثال ۱۴۰۴/۰۵/۱۲)');
    const items = inv.items.filter(i => i.name.trim() || i.price); if (!items.length) return toast('حداقل یک قلم وارد کنید');
    const number = num($('#no').value); const dup = (await all('invoices')).find(i => inShop(i, settings) && i.number === number && i.id !== inv.id); if (dup) return toast('این شماره قبلاً استفاده شده');
    const dueRaw = $('#due').value.trim(), dueDate = dueRaw ? parseJ(dueRaw) : null; if (dueRaw && !dueDate) return toast('سررسید نامعتبر است');
    const rec = { ...inv, items, number, date, dueDate, paid: paidSum(inv) }; const nid = await put('invoices', rec); ac.abort(); formFlush = null; await del('settings', 'formDraft'); toast('ذخیره شد'); location.hash = '#/invoice/' + (inv.id || nid) + '/view';
  };
}

const signHtml = biz => (biz.sig ? `<div class="sign"><div><div class="st">امضا خریدار</div><div class="sims"></div></div><div><div class="st">امضا و مهر فروشنده</div><div class="sims">${biz.stamp ? `<img class="stp" src="${biz.stamp}">` : ''}${biz.sigImg ? `<img class="si" src="${biz.sigImg}">` : ''}</div></div></div>` : '');
const sheetHtml = (inv, biz, cust, o = {}) => {
  const t = calc(inv), [c, l] = status(inv), docName = docOf(inv);
  return `<div class="sheet tpl-${tplId(inv.template)}${o.cls ? ' ' + o.cls : ''}"${o.id ? ` id="${o.id}"` : ''} style="--p:${esc(inv.color || '#0f766e')}"><div class="stamp ${c}" ${inv.kind === 'proforma' || c === 'unpaid' ? 'hidden' : ''}>${l}</div>${biz.wm && biz.logo ? `<img class="wm" src="${biz.logo}">` : ''}<div class="dc"><i></i><i></i><i></i><i></i><b class="bgno">${toFa(inv.number)}</b><div class="stub"><small>${inv.kind === 'return' ? 'مبلغ برگشتی' : 'مبلغ قابل پرداخت'}</small><b>${fmt(t.total)}</b></div></div>
   ${bsmText(biz.bsm) ? `<div class="bsm">${bsmText(biz.bsm)}</div>` : ''}<div class="hd"><div class="biz">${biz.logo ? `<img src="${biz.logo}">` : ''}<h2>${esc(biz.name || 'فاکتور فروش')}</h2><div>${toFa(esc(biz.phone || ''))}</div><div>${esc(biz.address || '')}</div></div>
   <div class="ttl">${docName}</div><div class="meta">شماره: ${toFa(inv.number)}<br>تاریخ: ${showDate(inv.date)}${inv.dueDate && inv.kind !== 'return' ? '<br>سررسید: ' + showDate(inv.dueDate) : ''}</div></div>
   <div class="parties"><b>خریدار:</b> ${esc(inv.customerName || '—')}${cust?.phone ? ' · ' + toFa(esc(cust.phone)) : ''}${(inv.customerAddress ?? cust?.address) ? '<br>' + esc(inv.customerAddress ?? cust.address) : ''}${projOf(inv) ? '<br><b>پروژه:</b> ' + esc(projOf(inv)) : ''}</div>
   <table><thead><tr><th>#</th><th>شرح</th><th>تعداد</th><th>قیمت واحد</th><th>جمع</th></tr></thead><tbody>${itemRowsHtml(inv)}</tbody></table>
   <div class="sum"><div><span>جمع کل</span><span>${rial(t.sub)}</span></div>${t.disc ? `<div><span>تخفیف</span><span>${rial(t.disc)}</span></div>` : ''}${t.tax ? `<div><span>مالیات (${toFa(inv.taxRate)}٪)</span><span>${rial(t.tax)}</span></div>` : ''}<div class="gt"><span>${inv.kind === 'return' ? 'مبلغ برگشتی' : 'مبلغ قابل پرداخت'}</span><span>${rial(t.total)}</span></div>${t.paid ? `<div><span>${inv.kind === 'return' ? 'تسویه‌شده' : 'پرداخت‌شده'}</span><span>${rial(t.paid)}</span></div><div><span>مانده</span><span>${rial(t.due)}</span></div>` : ''}</div>
   <div class="words">${words(t.total)} ریال</div>
   ${signHtml(biz)}
   <div class="ft">${inv.note ? 'توضیحات: ' + esc(inv.note) + '<br>' : ''}${esc(biz.footer || '')}</div></div>`;
};

const saveBlob = (blob, name) => { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 5000); };
// ساخت PDF: برگه با عرض ثابت A4 (۷۹۴px) در پس‌زمینه رندر می‌شود تا خروجی روی همه‌ی دستگاه‌ها یکسان باشد؛ شکست صفحه قبل از ردیف‌ها انجام می‌شود.
function makePdf(inv, biz, cust) { return makePdfHtml(sheetHtml(inv, biz, cust, { cls: 'pdfmode' })); }
async function makePdfHtml(html) {
  await loadScript('js/vendor/html2canvas.min.js', () => window.html2canvas);
  await loadScript('js/vendor/jspdf.umd.min.js', () => window.jspdf);
  const W = 794, H = 1123, PT = 30, PB = 22;
  const host = document.createElement('div');
  host.style.cssText = `position:absolute;left:-12000px;top:0;width:${W}px`;
  host.innerHTML = html;
  document.body.append(host);
  try {
    const el = host.firstElementChild;
    await document.fonts?.ready;
    const r0 = el.getBoundingClientRect(), total = Math.ceil(r0.height);
    const marks = [...el.querySelectorAll('tbody tr, .parties, .sum, .words, .sign, .ft')].map(n => Math.round(n.getBoundingClientRect().top - r0.top)).sort((x, y) => x - y);
    const pages = []; let st = 0;
    if (total <= H) pages.push([0, total]);
    else while (st < total) {
      const cap = H - PB - (st ? PT : 0);
      if (st + cap >= total) { pages.push([st, total]); break; }
      const e = marks.filter(m => m > st + 120 && m <= st + cap).pop() || st + cap;
      pages.push([st, e]); st = e;
    }
    const SC = total > 2600 ? 1.5 : 2;
    const canvas = await window.html2canvas(el, { scale: SC, backgroundColor: '#ffffff', useCORS: true, windowWidth: W, scrollX: 0, scrollY: 0 });
    const bgc = getComputedStyle(el).backgroundColor, bg = bgc && !/rgba\(0, 0, 0, 0\)|transparent/.test(bgc) ? bgc : '#ffffff';
    const { jsPDF } = window.jspdf, pdf = new jsPDF({ unit: 'mm', format: 'a4', compress: true });
    pages.forEach(([a, b], k) => {
      const pc = document.createElement('canvas'); pc.width = Math.round(W * SC); pc.height = Math.round(H * SC);
      const x = pc.getContext('2d'); x.fillStyle = bg; x.fillRect(0, 0, pc.width, pc.height);
      x.drawImage(canvas, 0, a * SC, canvas.width, (b - a) * SC, 0, (k ? PT : 0) * SC, pc.width, (b - a) * SC);
      if (k) pdf.addPage();
      pdf.addImage(pc.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, 210, 297);
    });
    return pdf.output('blob');
  } finally { host.remove(); }
}

async function invoiceView(id) {
  const inv = await get('invoices', +id); if (!inv) return (location.hash = '#/invoices');
  const biz = await shopById(inv.shopId || 's1'); const t = calc(inv); const cust = inv.customerId ? await get('customers', inv.customerId) : null;
  const [c, l] = status(inv), pf = inv.kind === 'proforma', ret = inv.kind === 'return';
  const docName = docOf(inv), pays = paymentsOf(inv), advAvail = pf || ret ? 0 : await advAvailFor(inv);
  chrome({ title: docName + ' ' + toFa(inv.number), back: '#/invoices' });
  const payBox = pf ? '' : `<div class="card" style="margin-top:10px"><div class="row"><b>${ret ? 'تسویه با مشتری' : 'پرداخت‌ها'}</b><span class="badge ${c}">${l}</span></div>${pays.map(p => `<div class="pay"><div><b>${rial(p.amount)}</b><div class="sub">${showDate(p.date)} · ${methodName(p.method)}${p.chequeNo ? ' · چک ' + toFa(esc(p.chequeNo)) : ''}${p.chequeDue ? ' · سررسید ' + showDate(p.chequeDue) : ''}${p.note ? ' · ' + esc(p.note) : ''}</div></div><span>${p.advId ? '' : `<button class="x" data-rc="${p.id}" aria-label="رسید" style="color:var(--p)">🧾</button>`}<button class="x" data-dp="${p.id}" aria-label="حذف پرداخت">✕</button></span></div>`).join('') || '<div class="sub" style="padding:6px 0">هنوز پرداختی ثبت نشده</div>'}<div class="row" style="padding-top:8px"><span>مانده</span><b style="color:${t.due > 0 ? 'var(--red)' : 'var(--ok)'}">${rial(t.due)}</b></div>${inv.dueDate && !ret ? `<div class="row sub" style="padding-top:4px"><span>سررسید</span><span style="${isOverdue(inv) ? 'color:var(--red);font-weight:700' : ''}">${showDate(inv.dueDate)}${isOverdue(inv) ? ' (معوق)' : ''}</span></div>` : ''}</div>${t.due > 0 ? '<button class="btn" id="addpay" style="margin-top:8px">💰 ثبت پرداخت</button>' : ''}${advAvail > 0 && t.due > 0 ? `<button class="btn sec" id="useadv" style="margin-top:8px">💳 کسر از پیش‌پرداخت (${rial(Math.min(advAvail, t.due))})</button>` : ''}`;
  const priv = t.buy > 0 && inv.fee ? `<div class="card" style="margin-top:10px;background:#f8fafc"><b>🔒 خلاصه‌ی داخلی</b><div class="sub" style="margin-bottom:6px">فقط برای شما؛ روی فاکتور و PDF دیده نمی‌شود</div><div class="row" style="padding:3px 0"><span>جمع قیمت خرید</span><b>${rial(t.buy)}</b></div><div class="row" style="padding:3px 0"><span>کارمزد خرید و حمل (${toFa(inv.fee)}٪)</span><b>${rial(t.fee)}</b></div></div>` : '';
  view.innerHTML = sheetHtml(inv, biz, cust, { id: 'sheet' }) + `
   <div class="noprint">${priv}${payBox}
   <div class="btns"><button class="btn" id="pdf">⬇️ دانلود PDF</button><button class="btn sec" id="prt">🖨 چاپ</button><button class="btn sec" id="share">📤 اشتراک‌گذاری</button><a class="btn sec" href="#/invoice/${inv.id}">✏️ ویرایش</a><button class="btn sec" id="cpy">📄 کپی فاکتور</button>${pf ? '<button class="btn sec" id="cvt">✅ تبدیل به فاکتور</button>' : ret ? '<span></span>' : '<button class="btn sec" id="rtn">↩️ برگشت از فروش</button>'}<button class="btn red" id="del">🗑 حذف</button></div></div>`;
  $('#prt').onclick = () => { document.title = 'فاکتور-' + inv.number; window.print(); };
  let pdfBlob = null;
  const pdfName = `فاکتور-${inv.number}.pdf`;
  const getPdf = async () => pdfBlob || (pdfBlob = await makePdf(inv, biz, cust));
  $('#pdf').onclick = async () => {
    const btn = $('#pdf'); btn.disabled = true; btn.textContent = 'در حال ساختن PDF…';
    try { saveBlob(await getPdf(), pdfName); } catch (e) { console.error(e); toast('ساخت PDF ناموفق بود؛ از گزینه چاپ استفاده کنید'); }
    finally { btn.disabled = false; btn.textContent = '⬇️ دانلود PDF'; }
  };
  $('#share').onclick = async () => {
    const btn = $('#share'), label = '📤 اشتراک‌گذاری';
    const txt = `${docName} شماره ${toFa(inv.number)} - ${biz.name || ''}\nمشتری: ${inv.customerName}\nتاریخ: ${showDate(inv.date)}\n${inv.items.map(i => `• ${i.name} × ${toFa(i.qty)} ${i.unit || ''} = ${fmt(i.qty * unitOf(inv, i))}`).join('\n')}\nمبلغ کل: ${rial(t.total)}\n(${words(t.total)} ریال)${t.due > 0 ? '\nمانده: ' + rial(t.due) : ''}`;
    let file = null;
    if (navigator.canShare) {
      btn.disabled = true; if (!pdfBlob) btn.textContent = 'در حال آماده‌سازی PDF…';
      try { file = new File([await getPdf()], pdfName, { type: 'application/pdf' }); } catch (e) { console.error(e); }
      btn.disabled = false; btn.textContent = label;
    }
    try {
      if (file && navigator.canShare({ files: [file] })) { await navigator.share({ files: [file], title: `${docName} ${toFa(inv.number)}` }); return; }
      if (navigator.share) { await navigator.share({ text: txt }); return; }
      await navigator.clipboard?.writeText(txt); toast('متن فاکتور کپی شد');
    } catch (e) {
      if (e?.name === 'AbortError') return;
      if (e?.name === 'NotAllowedError' && file) { btn.textContent = '📤 ارسال PDF (آماده)'; toast('PDF آماده شد؛ یک بار دیگر دکمه را بزنید'); return; }
      toast('اشتراک‌گذاری ممکن نشد');
    }
  };
  $('#del').onclick = async () => { if (await ask('این فاکتور حذف شود؟')) { await del('invoices', inv.id); location.hash = '#/invoices'; } };
  $('#cpy').onclick = () => (location.hash = '#/copy/' + inv.id);
  if ($('#rtn')) $('#rtn').onclick = () => (location.hash = '#/return/' + inv.id);
  if ($('#cvt')) $('#cvt').onclick = async () => { if (!await ask('این پیش‌فاکتور به فاکتور تبدیل شود؟')) return; inv.kind = 'invoice'; await put('invoices', inv); toast('تبدیل شد'); invoiceView(id); };
  if ($('#addpay')) $('#addpay').onclick = async () => { const p = await payDialog({ amount: Math.max(0, t.due) }); if (!p) return; inv.payments = [...pays, p]; inv.paid = paidSum(inv); await put('invoices', inv); toast('پرداخت ثبت شد'); invoiceView(id); };
  if ($('#useadv')) $('#useadv').onclick = async () => { const ps = await advPaymentsFor(inv); if (!ps.length) return toast('پیش‌پرداختی برای کسر نیست'); inv.payments = [...pays, ...ps]; inv.paid = paidSum(inv); await put('invoices', inv); toast('از پیش‌پرداخت کسر شد'); invoiceView(id); };
  document.querySelectorAll('[data-rc]').forEach(b => b.onclick = async () => {
    const p = pays.find(x => x.id === b.dataset.rc); if (!p) return; b.disabled = true;
    try {
      const before = pays.slice(0, pays.indexOf(p) + 1).reduce((s, x) => s + x.amount, 0);
      const o = { biz, color: inv.color, title: ret ? 'رسید پرداخت به مشتری' : 'رسید دریافت وجه', out: ret, name: inv.customerName, amount: p.amount, date: p.date, method: p.method, chequeNo: p.chequeNo, chequeDue: p.chequeDue, note: p.note, forText: `${docName} شماره ${toFa(inv.number)}${projOf(inv) ? ' — پروژه ' + projOf(inv) : ''}`, balLabel: ret ? 'مانده‌ی تسویه' : 'مانده‌ی این فاکتور پس از این پرداخت', bal: t.total - before };
      await sharePdf(await makePdfHtml(receiptHtml(o, 'pdfmode')), `رسید-${inv.number}.pdf`, o.title);
    } catch (e) { console.error(e); toast('ساخت رسید ناموفق بود'); }
    b.disabled = false;
  });
  document.querySelectorAll('[data-dp]').forEach(b => b.onclick = async () => { if (!await ask('این پرداخت حذف شود؟')) return; inv.payments = pays.filter(p => p.id !== b.dataset.dp); inv.paid = paidSum(inv); await put('invoices', inv); invoiceView(id); });
}

/* ---------- گزارش ---------- */
async function reports() {
  chrome({ title: 'گزارش فروش' });
  const sh = await activeShop(); const inv = (await all('invoices')).filter(i => inShop(i, sh) && i.kind !== 'proforma'); const tot = inv.reduce((s, i) => s + sg(i) * calc(i).total, 0), due = inv.reduce((s, i) => s + sg(i) * calc(i).due, 0);
  const by = {}; inv.forEach(i => { const k = jMonthKey(i.date); by[k] = (by[k] || 0) + sg(i) * calc(i).total; });
  const keys = Object.keys(by).sort((a, b) => b - a).slice(0, 6); const max = Math.max(...keys.map(k => by[k]), 1);
  const cu = {}; inv.forEach(i => { const n = i.customerName || 'بدون نام'; cu[n] = (cu[n] || 0) + sg(i) * calc(i).total; });
  const top = Object.entries(cu).sort((a, b) => b[1] - a[1]).slice(0, 5);
  const nowK = jMonthKey(isoToday());
  const allK = [...new Set(inv.map(i => jMonthKey(i.date)))].sort((x, y) => y - x);
  const selK = allK.includes(nowK) ? nowK : allK[0];
  const mBox = `<div class="card"><h3>گزارش یک ماه</h3>${allK.length ? `<select id="mk">${allK.map(k => `<option value="${k}"${k === selK ? ' selected' : ''}>${MONTHS[k % 100 - 1]} ${toFa(~~(k / 100))}</option>`).join('')}</select><div id="md" style="margin-top:10px"></div>` : empty('📊', 'داده‌ای نیست')}</div>`;
  const drawM = k => {
    const list = inv.filter(i => jMonthKey(i.date) === k).sort((x, y) => x.number - y.number);
    const t = list.reduce((o, i) => { const c = calc(i), z = sg(i); o.sub += z * c.sub; o.disc += z * c.disc; o.tax += z * c.tax; o.total += z * c.total; o.paid += z * Math.min(c.paid, c.total); o.due += z * c.due; return o; }, { sub: 0, disc: 0, tax: 0, total: 0, paid: 0, due: 0 });
    $('#md').innerHTML = `<div class="sub" style="margin-bottom:6px">${toFa(list.length)} فاکتور</div>
      <div class="row" style="padding:3px 0"><span>جمع اقلام</span><b>${rial(t.sub)}</b></div>
      <div class="row" style="padding:3px 0"><span>تخفیف</span><b>${rial(t.disc)}</b></div>
      ${t.tax ? `<div class="row" style="padding:3px 0"><span>مالیات</span><b>${rial(t.tax)}</b></div>` : ''}
      <div class="row" style="padding:3px 0"><span>جمع کل</span><b>${rial(t.total)}</b></div>
      <div class="row" style="padding:3px 0"><span>دریافتی</span><b style="color:var(--ok)">${rial(t.paid)}</b></div>
      <div class="row" style="padding:3px 0"><span>مانده</span><b style="color:var(--red)">${rial(t.due)}</b></div>
      <div class="btns"><button class="btn sec" id="ms">📤 اشتراک متن گزارش</button></div>
      <div style="margin-top:8px">${list.map(i => `<a class="row" href="#/invoice/${i.id}" style="padding:6px 0;border-bottom:1px solid var(--line);color:inherit;text-decoration:none"><span>${toFa(i.number)} · ${esc(i.customerName || 'بدون نام')}</span><b>${sg(i) < 0 ? '−' : ''}${rial(calc(i).total)}</b></a>`).join('') || '<div class="sub">فاکتوری در این ماه نیست</div>'}</div>`;
    $('#ms').onclick = async () => {
      const txt = `گزارش ${MONTHS[k % 100 - 1]} ${toFa(~~(k / 100))}\nتعداد: ${toFa(list.length)} فاکتور\nجمع کل: ${rial(t.total)}\nدریافتی: ${rial(t.paid)}\nمانده: ${rial(t.due)}`;
      if (navigator.share) navigator.share({ text: txt }).catch(() => { }); else { await navigator.clipboard?.writeText(txt); toast('کپی شد'); }
    };
  };
  view.innerHTML = `<div class="stats"><div class="stat hl"><small>کل فروش</small><div>${rial(tot)}</div></div><div class="stat"><small>مطالبات معوق</small><div style="color:var(--red)">${rial(due)}</div></div><div class="stat"><small>تعداد فاکتور</small><div>${toFa(inv.length)}</div></div><div class="stat"><small>فروش این ماه</small><div>${rial(by[nowK] || 0)}</div></div></div>
  <a class="card item" href="#/debtors"><div class="row"><b>👥 بدهکاران و مطالبات</b><span>›</span></div></a><a class="card item" href="#/projects"><div class="row"><b>📁 پروژه‌ها</b><span>›</span></div></a><a class="card item" href="#/advances"><div class="row"><b>💼 پیش‌پرداخت‌ها</b><span>›</span></div></a><div class="card"><button class="btn sec" id="xl">📊 خروجی اکسل (فاکتورها، پرداخت‌ها، بدهکاران، اقلام)</button></div>
  <div class="card"><h3>فروش ماهانه</h3>${keys.length ? keys.map(k => `<div style="margin-bottom:10px"><div class="row sub"><span>${MONTHS[k % 100 - 1]} ${toFa(~~(k / 100))}</span><b style="color:var(--tx)">${rial(by[k])}</b></div><div class="bar" style="width:${Math.max(3, by[k] / max * 100)}%"></div></div>`).join('') : empty('📊', 'داده‌ای نیست')}</div>
  <div class="card"><h3>مشتریان برتر</h3>${top.length ? top.map(([n, v], i) => `<div class="row" style="padding:5px 0"><span>${toFa(i + 1)}. ${esc(n)}</span><b>${rial(v)}</b></div>`).join('') : '<div class="sub">—</div>'}</div>
  ${mBox}`;
  if (allK.length) { drawM(selK); $('#mk').onchange = e => drawM(+e.target.value); }
  $('#xl').onclick = async () => { try { await exportXlsx(); } catch (e) { console.error(e); toast('ساخت فایل اکسل ناموفق بود'); } };
}

/* ---------- تنظیمات و فروشگاه‌ها ---------- */
async function tplSettingsHtml() {
  const h = await tplHidden();
  return TPLS.map(([v, n]) => `<div class="row" style="padding:8px 0;border-bottom:1px solid #e3ebe9"><span style="flex:1">${n}${h.includes(v) ? ' <small style="color:#b91c1c">(حذف‌شده)</small>' : ''}</span>${h.includes(v) ? `<button class="btn sec" data-trest="${v}" style="width:auto;padding:6px 12px;margin:0">بازگردانی</button>` : `<button class="btn sec" data-tdel="${v}" style="width:auto;padding:6px 12px;margin:0;color:#b91c1c">حذف</button>`}</div>`).join('');
}

async function settings() {
  chrome({ title: 'تنظیمات' });
  const l = await shops(), act = await activeShop();
  view.innerHTML = `<div class="card"><h3>فروشگاه‌ها</h3>
  ${l.map(s => `<div class="row" style="padding:8px 0;border-bottom:1px solid #e3ebe9"><label style="display:flex;gap:8px;align-items:center;margin:0;flex:1"><input type="radio" name="act" value="${s.id}" ${s.id === act.id ? 'checked' : ''} style="width:auto;margin:0"><span>${s.logo ? `<img src="${s.logo}" style="height:28px;vertical-align:middle">` : ''} ${esc(s.name)}</span></label><a href="#/shop/${s.id}" class="btn sec" style="width:auto;padding:6px 12px;margin:0">ویرایش</a></div>`).join('')}
  <a class="btn" href="#/shop/new" style="margin-top:12px">+ افزودن فروشگاه</a></div>
  <div class="card" style="margin-top:14px"><h3>قالب‌های فاکتور</h3><div class="sub" style="margin-bottom:8px">قالب‌هایی که حذف کنید از لیست انتخاب فاکتور پنهان می‌شوند.</div>${await tplSettingsHtml()}</div>
  ${await lockCardHtml()}
  <div class="card" style="margin-top:14px"><h3>پشتیبان‌گیری</h3><div class="sub" style="margin-bottom:10px">همه‌ی اطلاعات (همه‌ی فروشگاه‌ها) فقط روی همین گوشی ذخیره می‌شود. مرتب پشتیبان بگیرید.</div>${await backupWarn()}<div class="btns"><button class="btn sec" id="exp">⬇️ دریافت پشتیبان</button><button class="btn sec" id="imp">⬆️ بازیابی</button></div><button class="btn sec" id="expS" style="margin-top:8px">📤 ارسال پشتیبان (تلگرام، ایمیل، …)</button><input type="file" id="f" accept=".json" hidden>${await snapRowsHtml()}</div>`;
  document.querySelectorAll('[data-tdel]').forEach(b => b.onclick = async () => { if (!await ask('این قالب از لیست حذف شود؟')) return; const h = await tplHidden(); await setSetting('hiddenTpls', [...h, b.dataset.tdel]); toast('قالب حذف شد'); settings(); });
  document.querySelectorAll('[data-trest]').forEach(b => b.onclick = async () => { await setSetting('hiddenTpls', (await tplHidden()).filter(x => x !== b.dataset.trest)); toast('قالب بازگردانی شد'); settings(); });
  document.querySelectorAll('input[name=act]').forEach(r => r.onchange = async () => { await setSetting('activeShop', r.value); toast('فروشگاه فعال تغییر کرد'); });
  $('#exp').onclick = async () => { if (await doBackup(false)) settings(); };
  $('#expS').onclick = async () => { if (await doBackup(true)) settings(); };
  $('#imp').onclick = () => $('#f').click();
  $('#f').onchange = async e => { try { const o = JSON.parse(await e.target.files[0].text()); if (await ask('اطلاعات فعلی با پشتیبان جایگزین شود؟<div class="sub" style="font-weight:400">یک نسخه از وضعیت فعلی داخل برنامه نگه داشته می‌شود.</div>')) { await saveSnap('preimport', await exportAll()); await importAll(o); toast('بازیابی شد'); settings(); } } catch { toast('فایل نامعتبر است'); } e.target.value = ''; };
  document.querySelectorAll('[data-snap]').forEach(b => b.onclick = async () => { const sn = await loadSnap(b.dataset.snap); if (!sn || !await ask('اطلاعات فعلی با این نسخه جایگزین شود؟')) return; await saveSnap('preimport', await exportAll()); await importAll(sn.data); toast('بازیابی شد'); settings(); });
  wireLock();
}

async function backupWarn() {
  const t = await getSetting('lastBackup', 0), days = t ? Math.floor((Date.now() - t) / 864e5) : null;
  if (days === null) return '<div class="sub" style="color:var(--red);margin-bottom:10px">هنوز هیچ پشتیبانی گرفته نشده.</div>';
  return days >= 7 ? `<div class="sub" style="color:var(--red);margin-bottom:10px">آخرین پشتیبان ${toFa(days)} روز پیش بوده است.</div>` : `<div class="sub" style="margin-bottom:10px">آخرین پشتیبان: ${toFa(days)} روز پیش</div>`;
}

async function shopForm(id) {
  const l = await shops(), s = id === 'new' ? {} : (l.find(x => x.id === id) || {});
  let logo = s.logo || '', sigImg = s.sigImg || '', stamp = s.stamp || '';
  const stampPrev = u => (u ? `<img class="chk" src="${u}" style="max-height:72px"><button class="btn red" id="stx" type="button" style="width:auto;padding:4px 12px;margin:0 8px">حذف مهر</button>` : '');
  chrome({ title: s.id ? 'ویرایش فروشگاه' : 'فروشگاه جدید', back: '#/settings' });
  view.innerHTML = `<div class="card"><label>نام فروشگاه / شرکت *<input id="name" value="${esc(s.name || '')}"></label><label>تلفن<input id="phone" value="${esc(s.phone || '')}"></label><label>آدرس<textarea id="addr" rows="2">${esc(s.address || '')}</textarea></label>
  <div class="g2"><label>کارمزد پیش‌فرض خرید و حمل (٪)<input id="fee" inputmode="decimal" value="${toFa(s.defFee || 0)}"></label><label>شروع شماره فاکتور<input id="start" inputmode="numeric" value="${toFa(s.startNo || 1)}"></label></div>
  <label>عبارت بالای فاکتور<select id="bsm">${BSM.map(([v, n]) => `<option value="${v}"${(s.bsm ?? 'bt') === v ? ' selected' : ''}>${n || 'بدون عبارت'}</option>`).join('')}</select></label>
  <label>متن پایین فاکتور<input id="footer" value="${esc(s.footer || '')}" placeholder="مثلاً شماره کارت، قوانین…"></label>
  <label>لوگو<input type="file" id="logo" accept="image/*"></label><div id="lp">${logo ? `<img src="${logo}" style="max-height:60px">` : ''}</div>
  <label>تصویر امضا فروشنده (عکس یا اسکن امضا، خودکار سیاه‌وسفید می‌شود)<input type="file" id="sigf" accept="image/*"></label><div id="sp">${sigImg ? `<img src="${sigImg}" style="max-height:60px;background:#fff">` : ''}</div>
  <label>تصویر مهر فروشنده (عکس یا اسکن مهر؛ پس‌زمینه‌ی سفید خودکار حذف می‌شود و رنگ مهر می‌ماند)<input type="file" id="stampf" accept="image/*"></label><div id="stp">${stampPrev(stamp)}</div>
  <div class="card" style="margin:8px 0 0"><b>گزینه‌های ظاهر فاکتور</b>
  <label style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="wm" ${s.wm ? 'checked' : ''} style="width:auto"> واترمارک آرم سیاه‌وسفید وسط فاکتور</label>
  <label style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="sig" ${s.sig ? 'checked' : ''} style="width:auto"> کادر امضا خریدار و فروشنده پایین فاکتور</label></div></div>
  <button class="btn" id="s">ذخیره</button>${s.id && l.length > 1 ? '<br><button class="btn red" id="d">حذف فروشگاه</button>' : ''}`;
  $('#logo').onchange = e => { const f = e.target.files[0]; if (f) readLogo(f, u => { logo = u; $('#lp').innerHTML = `<img src="${u}" style="max-height:60px">`; }); };
  $('#sigf').onchange = e => { const f = e.target.files[0]; if (f) toBW(f, u => { sigImg = u; $('#sp').innerHTML = `<img src="${u}" style="max-height:60px;background:#fff">`; }); };
  const bindStamp = () => { if ($('#stx')) $('#stx').onclick = () => { stamp = ''; $('#stp').innerHTML = ''; }; };
  bindStamp();
  $('#stampf').onchange = e => { const f = e.target.files[0]; if (f) readStamp(f, u => { stamp = u; $('#stp').innerHTML = stampPrev(u); bindStamp(); }); };
  $('#s').onclick = async () => {
    const name = $('#name').value.trim(); if (!name) return toast('نام فروشگاه را وارد کنید');
    const rec = { ...s, id: s.id || 's' + Date.now().toString(36), name, phone: $('#phone').value.trim(), address: $('#addr').value.trim(), defFee: num($('#fee').value), startNo: num($('#start').value) || 1, footer: $('#footer').value.trim(), bsm: $('#bsm').value, logo, sigImg, stamp, wm: $('#wm').checked, sig: $('#sig').checked }; delete rec.sigLogo;
    const nl = s.id ? l.map(x => x.id === rec.id ? rec : x) : [...l, rec];
    await setSetting('shops', nl); if (!s.id) await setSetting('activeShop', rec.id);
    toast('ذخیره شد'); location.hash = '#/settings';
  };
  if (s.id && l.length > 1) $('#d').onclick = async () => {
    if (!await ask('این فروشگاه و همه‌ی فاکتورهایش حذف شود؟')) return;
    await setSetting('shops', l.filter(x => x.id !== s.id));
    if ((await getSetting('activeShop')) === s.id) await setSetting('activeShop', l.find(x => x.id !== s.id).id);
    for (const i of (await all('invoices')).filter(i => (i.shopId || 's1') === s.id)) await del('invoices', i.id);
    location.hash = '#/settings';
  };
}

/* ---------- تقویم شمسی و فیلد تاریخ ---------- */
const WD = ['ش', 'ی', 'د', 'س', 'چ', 'پ', 'ج'];
const jLen = (y, m) => (m <= 6 ? 31 : m <= 11 ? 30 : (isoToJ(jToIso(y, 12, 30)).join() === [y, 12, 30].join() ? 30 : 29));
function pickDate(iso) {
  let [jy, jm] = isoToJ(iso || isoToday()); const today = isoToday();
  const pr = sheet('<div id="cal"></div>'); const d = sheet.cur;
  const draw = () => {
    const first = (new Date(jToIso(jy, jm, 1) + 'T12:00:00').getDay() + 1) % 7, n = jLen(jy, jm);
    d.querySelector('#cal').innerHTML = `<div class="row" style="margin-bottom:8px"><button type="button" class="btn sec" data-nav="-1" style="width:46px;padding:8px;margin:0">›</button><b>${MONTHS[jm - 1]} ${toFa(jy)}</b><button type="button" class="btn sec" data-nav="1" style="width:46px;padding:8px;margin:0">‹</button></div>
    <div class="cgrid">${WD.map(w => `<small class="sub">${w}</small>`).join('')}${'<span></span>'.repeat(first)}${Array.from({ length: n }, (_, k) => { const di = jToIso(jy, jm, k + 1); return `<button type="button" data-d="${di}" class="${di === iso ? 'on' : ''}${di === today ? ' td' : ''}">${toFa(k + 1)}</button>`; }).join('')}</div>
    <div class="btns"><button type="button" class="btn sec" data-today="1">امروز</button><button type="button" class="btn sec" data-x="1">انصراف</button></div>`;
  };
  draw();
  d.onclick = e => {
    const b = e.target.closest('button'); if (!b) { if (e.target === d) d.close(null); return; }
    if (b.dataset.d) d.close(b.dataset.d); else if (b.dataset.today) d.close(today); else if (b.dataset.x) d.close(null);
    else if (b.dataset.nav) { jm += +b.dataset.nav; if (jm > 12) { jm = 1; jy++; } if (jm < 1) { jm = 12; jy--; } draw(); }
  };
  return pr;
}
const dateField = (id, iso) => `<div class="row" style="gap:6px"><input id="${id}" data-date inputmode="numeric" placeholder="مثلاً ۱۴۰۵/۰۸/۲۹" value="${iso ? showDate(iso) : ''}"><button type="button" class="cal-btn" data-for="${id}" aria-label="تقویم">📅</button></div>`;
document.addEventListener('click', async e => {
  const b = e.target.closest('.cal-btn'); if (!b) return;
  const inp = document.getElementById(b.dataset.for); if (!inp) return;
  const iso = await pickDate(parseJ(inp.value) || null);
  if (iso) { inp.value = showDate(iso); inp.dispatchEvent(new Event('input', { bubbles: true })); }
});

/* ---------- ثبت پرداخت ---------- */
function payDialog(init = {}, opts = {}) {
  const p0 = { amount: 0, date: isoToday(), method: 'cash', chequeNo: '', chequeDue: '', note: '', ...init };
  const pr = sheet(`<h3>${opts.title || (init.id ? 'ویرایش پرداخت' : 'ثبت پرداخت')}</h3>${opts.extraHtml || ''}
  <label>مبلغ (ریال)<input id="pa_amt" inputmode="numeric" value="${p0.amount ? fmt(p0.amount) : ''}"></label>
  <label>تاریخ پرداخت${dateField('pa_date', p0.date)}</label>
  <label>روش پرداخت<select id="pa_m">${METHODS.map(([v, n]) => `<option value="${v}"${p0.method === v ? ' selected' : ''}>${n}</option>`).join('')}</select></label>
  <div id="pa_ch"${p0.method === 'cheque' ? '' : ' hidden'}><div class="g2"><label>شماره چک / صیاد<input id="pa_no" value="${esc(p0.chequeNo)}"></label><label>سررسید چک${dateField('pa_cd', p0.chequeDue)}</label></div></div>
  <label>توضیح (اختیاری)<input id="pa_note" value="${esc(p0.note)}"></label>
  <div class="btns"><button class="btn" id="pa_ok">ذخیره</button><button class="btn sec" id="pa_x">انصراف</button></div>`);
  const d = sheet.cur, q = s => d.querySelector(s);
  q('#pa_amt').oninput = e => { const n = num(e.target.value); e.target.value = n ? fmt(n) : ''; };
  q('#pa_m').onchange = e => { q('#pa_ch').hidden = e.target.value !== 'cheque'; };
  q('#pa_x').onclick = () => d.close(null);
  q('#pa_ok').onclick = () => {
    const amount = num(q('#pa_amt').value); if (!(amount > 0)) return toast('مبلغ را وارد کنید');
    const date = parseJ(q('#pa_date').value); if (!date) return toast('تاریخ نامعتبر است');
    const method = q('#pa_m').value, cdRaw = q('#pa_cd').value.trim(), chequeDue = method === 'cheque' && cdRaw ? parseJ(cdRaw) : '';
    if (method === 'cheque' && cdRaw && !chequeDue) return toast('سررسید چک نامعتبر است');
    const ex = opts.extraRead ? opts.extraRead(q) : {}; if (ex === null) return;
    d.close({ id: init.id || newId(), amount, date, method, chequeNo: method === 'cheque' ? q('#pa_no').value.trim() : '', chequeDue, note: q('#pa_note').value.trim(), ...ex });
  };
  return pr;
}

/* ---------- بدهکاران و یادآوری ---------- */
const intlPhone = p => { p = toEn(p || '').replace(/\D/g, ''); if (p.startsWith('0098')) p = p.slice(2); if (p.startsWith('09')) p = '98' + p.slice(1); return p; };
function debtorGroups(inv, custs, advs = [], allInv = inv) {
  const g = {};
  inv.filter(i => i.kind !== 'proforma').forEach(i => {
    const c = i.customerId ? custs.find(x => x.id === i.customerId) : null, k = c ? 'c' + c.id : 'n' + (i.customerName || ''), t = calc(i);
    const o = g[k] ||= { name: c?.name || i.customerName || 'بدون نام', phone: c?.phone || '', cid: c?.id, bal: 0, over: 0, open: [] };
    o.bal += sg(i) * t.due;
    if (sg(i) > 0 && t.due > 0) { o.open.push(i); if (isOverdue(i)) o.over += t.due; }
  });
  advs.forEach(a => { const r = advRemain(a, allInv); if (r <= 0) return; const c = a.customerId ? custs.find(x => x.id === a.customerId) : null, k = c ? 'c' + c.id : 'n' + (a.customerName || ''); const o = g[k] ||= { name: c?.name || a.customerName || 'بدون نام', phone: c?.phone || '', cid: c?.id, bal: 0, over: 0, open: [] }; o.bal -= r; o.adv = (o.adv || 0) + r; });
  return Object.values(g);
}
async function debtors() {
  chrome({ title: 'بدهکاران و مطالبات', back: '#/invoices' });
  const sh = await activeShop(), custs = await all('customers'), today = isoToday();
  const inv = (await all('invoices')).filter(i => inShop(i, sh) && i.kind !== 'proforma');
  const shopInv = (await all('invoices')).filter(i => inShop(i, sh)), advs = await shopAdv(sh);
  const gs = debtorGroups(inv, custs, advs, shopInv), rows = gs.filter(o => o.bal > 0).sort((a, b) => b.bal - a.bal), cred = gs.filter(o => o.bal < 0);
  const tot = rows.reduce((s, o) => s + o.bal, 0), over = rows.reduce((s, o) => s + o.over, 0);
  const chq = inv.flatMap(i => paymentsOf(i).filter(p => p.method === 'cheque' && p.chequeDue && p.chequeDue >= today).map(p => ({ ...p, i }))).sort((a, b) => a.chequeDue.localeCompare(b.chequeDue)).slice(0, 10);
  view.innerHTML = `<div class="stats"><div class="stat hl"><small>کل مطالبات</small><div>${rial(tot)}</div></div><div class="stat"><small>سررسید گذشته</small><div style="color:var(--red)">${rial(over)}</div></div></div>
  ${rows.length ? rows.map((o, k) => `<div class="card"><div class="row"><b>${esc(o.name)}</b><b style="color:var(--red)">${rial(o.bal)}</b></div><div class="sub">${toFa(o.open.length)} فاکتور باز${o.over ? ` · <span style="color:var(--red)">${rial(o.over)} معوق</span>` : ''}${o.phone ? ' · ' + toFa(esc(o.phone)) : ''}${o.adv ? ` · پیش‌پرداخت ${rial(o.adv)}` : ''}</div><div class="btns"><button class="btn" data-rem="${k}">📣 یادآوری</button>${o.cid ? `<a class="btn sec" href="#/customer/${o.cid}/report">حساب مشتری</a>` : '<span></span>'}</div></div>`).join('') : empty('🎉', 'مطالبه‌ای باقی نمانده')}
  ${cred.length ? `<div class="card"><h3>بستانکار (پرداخت اضافه یا برگشت از فروش)</h3>${cred.map(o => `<div class="row" style="padding:4px 0"><span>${esc(o.name)}</span><b>${rial(-o.bal)}</b></div>`).join('')}</div>` : ''}
  ${chq.length ? `<div class="card"><h3>چک‌های سررسید نشده</h3>${chq.map(p => `<div class="row" style="padding:5px 0"><span>${esc(p.i.customerName || 'بدون نام')} <span class="sub">${p.chequeNo ? 'چک ' + toFa(esc(p.chequeNo)) : ''}</span></span><span><b>${rial(p.amount)}</b> <span class="sub">${showDate(p.chequeDue)}</span></span></div>`).join('')}</div>` : ''}`;
  document.querySelectorAll('[data-rem]').forEach(b => b.onclick = () => remind(rows[+b.dataset.rem], sh));
}
function remind(o, sh) {
  const lines = [...o.open].sort((a, b) => a.number - b.number).map(i => `• فاکتور ${toFa(i.number)} (${showDate(i.date)}): ${rial(calc(i).due)}${isOverdue(i) ? ' — سررسید ' + showDate(i.dueDate) : ''}`);
  const txt = `سلام ${o.name} عزیز\nمانده‌ی حساب شما نزد ${sh.name} مبلغ ${rial(o.bal)} است.\n${lines.join('\n')}\nلطفاً نسبت به پرداخت اقدام فرمایید. با تشکر`;
  const ph = intlPhone(o.phone);
  sheet(`<h3>یادآوری به ${esc(o.name)}</h3><textarea id="rt" rows="8">${esc(txt)}</textarea><div class="btns" style="grid-template-columns:1fr;margin-top:10px">${ph ? '<a class="btn" id="rw" target="_blank" rel="noopener">واتساپ</a><a class="btn sec" id="rsms">پیامک</a>' : ''}<button class="btn sec" id="rs">📤 اشتراک / کپی متن</button></div>`);
  const d = sheet.cur, ta = d.querySelector('#rt');
  const upd = () => { const e = encodeURIComponent(ta.value); if (d.querySelector('#rw')) { d.querySelector('#rw').href = `https://wa.me/${ph}?text=${e}`; d.querySelector('#rsms').href = `sms:${o.phone}?&body=${e}`; } };
  upd(); ta.oninput = upd;
  d.querySelector('#rs').onclick = async () => { if (navigator.share) { try { await navigator.share({ text: ta.value }); } catch { /* لغو */ } } else { await navigator.clipboard?.writeText(ta.value); toast('کپی شد'); } };
}

/* ---------- کپی فاکتور و برگشت از فروش ---------- */
let draft = null, formAbort = null, formFlush = null;
async function copyInv(id) {
  const o = await get('invoices', +id); if (!o) return (location.hash = '#/invoices');
  draft = { ...o, items: o.items.map(i => ({ ...i })), payments: [], paid: 0, dueDate: null, date: isoToday(), kind: o.kind === 'proforma' ? 'proforma' : 'invoice' }; delete draft.id; delete draft.retOf;
  location.replace('#/invoice/new');
}
async function returnInv(id) {
  const o = await get('invoices', +id); if (!o) return (location.hash = '#/invoices');
  draft = { ...o, items: o.items.map(i => ({ ...i })), payments: [], paid: 0, dueDate: null, date: isoToday(), kind: 'return', retOf: o.number, note: `برگشت از فاکتور شماره ${toFa(o.number)}` }; delete draft.id;
  location.replace('#/invoice/new');
}

/* ---------- پشتیبان‌گیری و نسخه‌های ایمنی ---------- */
async function doBackup(share) {
  const blob = new Blob([JSON.stringify(await exportAll())], { type: 'application/json' }), name = `factor-backup-${toEn(isoToday())}.json`;
  if (share && navigator.canShare) {
    const f = new File([blob], name, { type: 'application/json' });
    if (navigator.canShare({ files: [f] })) { try { await navigator.share({ files: [f], title: 'پشتیبان فاکتورساز' }); await setSetting('lastBackup', Date.now()); return true; } catch (e) { if (e?.name === 'AbortError') return false; } }
  }
  saveBlob(blob, name); await setSetting('lastBackup', Date.now()); return true;
}
async function backupBanner() {
  const t = await getSetting('lastBackup', 0), snooze = await getSetting('bkSnooze', 0), n = (await all('invoices')).length;
  if (n < 3 || Date.now() < snooze) return '';
  const days = t ? Math.floor((Date.now() - t) / 864e5) : null; if (days !== null && days < 7) return '';
  return `<div class="card" style="border:1px solid #fecaca;background:#fff7f7"><b>🛟 پشتیبان‌گیری</b><div class="sub" style="margin:4px 0 8px">${days === null ? 'هنوز پشتیبان نگرفته‌اید.' : `آخرین پشتیبان ${toFa(days)} روز پیش بوده.`} اطلاعات فقط روی همین گوشی ذخیره است.</div><div class="btns"><button class="btn" id="bkgo">📤 پشتیبان بگیر</button><button class="btn sec" id="bklater">بعداً</button></div></div>`;
}
async function autoSnap() {
  try {
    const sn = await loadSnap('auto'); if (sn && Date.now() - sn.ts < 864e5) return;
    const d = await exportAll(); if (!d.invoices.length && !d.customers.length) return;
    await saveSnap('auto', d);
  } catch { /* بی‌صدا */ }
}
const isoOfTs = ts => { const d = new Date(ts); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
async function snapRowsHtml() {
  const rows = [['auto', '↩️ نسخه‌ی خودکار داخلی'], ['preimport', '↩️ نسخه‌ی پیش از آخرین بازیابی']];
  const out = [];
  for (const [k, n] of rows) { const sn = await loadSnap(k).catch(() => null); if (sn) out.push(`<div class="row" style="padding:8px 0;border-top:1px solid var(--bd)"><span>${n}<div class="sub">${showDate(isoOfTs(sn.ts))}</div></span><button class="btn sec" data-snap="${k}" style="width:auto;padding:6px 12px;margin:0">بازگردانی</button></div>`); }
  return out.length ? `<div style="margin-top:12px"><div class="sub">نسخه‌های ایمنی داخل برنامه (برای اشتباه‌های حذف و بازیابی؛ جای پشتیبان بیرونی را نمی‌گیرد)</div>${out.join('')}</div>` : '';
}

/* ---------- قفل برنامه ---------- */
const LOCK_AUTO = [[0, 'بلافاصله پس از خروج از برنامه'], [60, 'بعد از ۱ دقیقه'], [300, 'بعد از ۵ دقیقه'], [-1, 'فقط هنگام باز کردن برنامه']];
const hashPin = async (pin, salt) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(salt + ':' + pin)))].map(b => b.toString(16).padStart(2, '0')).join('');
function pinPad(box, title, sub, onPin) {
  let pin = '';
  box.innerHTML = `<div class="pin"><h3>${title}</h3><div class="sub" id="pinsub">${sub || ''}</div><div class="dots">${'<i></i>'.repeat(4)}</div><div class="keys">${[1, 2, 3, 4, 5, 6, 7, 8, 9, '', 0, '⌫'].map(k => (k === '' ? '<span></span>' : `<button type="button" data-k="${k}">${k === '⌫' ? k : toFa(k)}</button>`)).join('')}</div></div>`;
  const dots = () => box.querySelectorAll('.dots i').forEach((x, i) => x.classList.toggle('on', i < pin.length));
  const push = k => { if (k === '⌫') pin = pin.slice(0, -1); else if (pin.length < 4) pin += k; dots(); if (pin.length === 4) { const p = pin; pin = ''; setTimeout(() => { dots(); onPin(p); }, 120); } };
  box.onclick = e => { const b = e.target.closest('[data-k]'); if (b) push(b.dataset.k); };
  const kd = e => { if (!box.isConnected) return document.removeEventListener('keydown', kd); if (/^[0-9]$/.test(e.key)) push(e.key); else if (e.key === 'Backspace') push('⌫'); };
  document.addEventListener('keydown', kd);
  return { shake: () => { const d = box.querySelector('.dots'); d.classList.add('bad'); setTimeout(() => d.classList.remove('bad'), 400); }, sub: t => { box.querySelector('#pinsub').textContent = t; } };
}
const askPin = (title, sub) => { const pr = sheet('<div id="pb"></div>'); const d = sheet.cur; pinPad(d.querySelector('#pb'), title, sub, pin => d.close(pin)); return pr; };
async function verifyPin(cfg, title = 'رمز فعلی') { const p = await askPin(title, ''); if (!p) return false; if (await hashPin(p, cfg.salt) === cfg.hash) return true; toast('رمز اشتباه است'); return false; }
let lockEl = null, hiddenAt = 0;
async function showLock() {
  const cfg = await getSetting('lock', null); if (!cfg || lockEl) return;
  document.querySelectorAll('.dlg').forEach(d => d.remove());
  document.body.classList.add('locked');
  lockEl = document.createElement('div'); lockEl.id = 'lock'; document.body.append(lockEl);
  let fails = 0;
  const pad = pinPad(lockEl, '🔒 فاکتورساز', 'رمز ۴ رقمی را وارد کنید', async p => {
    if (await hashPin(p, cfg.salt) === cfg.hash) { lockEl.remove(); lockEl = null; document.body.classList.remove('locked'); return; }
    fails++; pad.shake(); pad.sub('رمز اشتباه است' + (fails >= 3 ? ' — اگر فراموش کرده‌اید، گزینه‌ی پایین' : ''));
  });
  lockEl.querySelector('.pin').insertAdjacentHTML('beforeend', '<a href="#" class="forgot" id="forgot">رمز را فراموش کرده‌ام</a>');
  lockEl.querySelector('#forgot').onclick = async e => {
    e.preventDefault();
    if (!await ask('فراموشی رمز<div class="sub" style="font-weight:400;margin-top:6px">تنها راه، پاک کردن <b>همه‌ی اطلاعات</b> برنامه (فاکتورها، مشتریان، تنظیمات و نسخه‌های داخلی) است. فقط اگر فایل پشتیبان دارید ادامه دهید.</div>')) return;
    if (!await ask('مطمئن هستید؟ این کار قابل بازگشت نیست.')) return;
    await wipeAll(); location.hash = '#/invoices'; location.reload();
  };
}
document.addEventListener('visibilitychange', async () => {
  const cfg = await getSetting('lock', null); if (!cfg) return;
  if (document.hidden) { hiddenAt = Date.now(); if (cfg.auto === 0) showLock(); }
  else if (cfg.auto > 0 && hiddenAt && Date.now() - hiddenAt >= cfg.auto * 1000) showLock();
});
async function lockCardHtml() {
  const cfg = await getSetting('lock', null);
  if (!cfg) return `<div class="card" style="margin-top:14px"><h3>🔒 قفل برنامه</h3><div class="sub" style="margin-bottom:10px">با یک رمز ۴ رقمی از اطلاعات مشتریان و فاکتورها در برابر دیگران محافظت کنید.</div><button class="btn" id="lk_on">فعال‌سازی قفل</button></div>`;
  return `<div class="card" style="margin-top:14px"><h3>🔒 قفل برنامه (فعال)</h3><label>قفل خودکار<select id="lk_auto">${LOCK_AUTO.map(([v, n]) => `<option value="${v}"${cfg.auto === v ? ' selected' : ''}>${n}</option>`).join('')}</select></label><div class="btns"><button class="btn sec" id="lk_chg">تغییر رمز</button><button class="btn red" id="lk_off">غیرفعال‌سازی</button></div><div class="sub" style="margin-top:8px">اگر رمز را فراموش کنید تنها راه، پاک کردن اطلاعات از صفحه‌ی قفل است؛ پس پشتیبان بگیرید.</div></div>`;
}
async function newPin() {
  if (!crypto?.subtle) { toast('قفل فقط در اتصال امن (HTTPS) کار می‌کند'); return null; }
  const p1 = await askPin('رمز جدید', 'یک رمز ۴ رقمی انتخاب کنید'); if (!p1) return null;
  const p2 = await askPin('تکرار رمز', 'رمز را دوباره وارد کنید'); if (!p2) return null;
  if (p1 !== p2) { toast('دو رمز یکسان نبود'); return null; }
  return p1;
}
function wireLock() {
  const rec = async (pin, auto) => { const salt = crypto.randomUUID ? crypto.randomUUID() : String(Math.random()); await setSetting('lock', { salt, hash: await hashPin(pin, salt), auto }); };
  if ($('#lk_on')) $('#lk_on').onclick = async () => { const p = await newPin(); if (!p) return; await rec(p, 60); toast('قفل فعال شد'); settings(); };
  if ($('#lk_auto')) $('#lk_auto').onchange = async e => { const cfg = await getSetting('lock', null); await setSetting('lock', { ...cfg, auto: +e.target.value }); toast('ذخیره شد'); };
  if ($('#lk_chg')) $('#lk_chg').onclick = async () => { const cfg = await getSetting('lock', null); if (!await verifyPin(cfg)) return; const p = await newPin(); if (!p) return; await rec(p, cfg.auto); toast('رمز تغییر کرد'); };
  if ($('#lk_off')) $('#lk_off').onclick = async () => { const cfg = await getSetting('lock', null); if (!await verifyPin(cfg)) return; await del('settings', 'lock'); toast('قفل غیرفعال شد'); settings(); };
}

/* ---------- خروجی اکسل ---------- */
async function exportXlsx() {
  const sh = await activeShop(), custs = await all('customers');
  const inv = (await all('invoices')).filter(i => inShop(i, sh)).sort((a, b) => a.number - b.number), M = n => ({ n }), advs = await shopAdv(sh);
  const D = iso => (iso ? toEn(showDate(iso)) : ''), cname = i => (i.customerId && custs.find(c => c.id === i.customerId)?.name) || i.customerName || '';
  const kindName = i => (i.kind === 'proforma' ? 'پیش‌فاکتور' : i.kind === 'return' ? 'برگشت از فروش' : 'فاکتور');
  const hasTax = inv.some(i => calc(i).tax), s1 = [['شماره', 'نوع', 'تاریخ', 'مشتری', 'پروژه', 'جمع اقلام', 'تخفیف', 'مالیات', 'مبلغ کل', 'پرداخت‌شده', 'مانده', 'وضعیت', 'سررسید', 'جمع قیمت خرید (داخلی)', 'کارمزد خرید (داخلی)']];
  const s2 = [['تاریخ', 'شماره سند', 'نوع', 'مشتری', 'مبلغ', 'روش', 'شماره چک', 'سررسید چک', 'توضیح']];
  const s4 = [['شماره سند', 'تاریخ', 'مشتری', 'پروژه', 'نوع', 'شرح', 'تعداد', 'واحد', 'قیمت خرید (داخلی)', 'قیمت واحد برای مشتری', 'جمع ردیف']];
  inv.forEach(i => {
    const c = calc(i), z = sg(i);
    s1.push([i.number, kindName(i), D(i.date), cname(i), i.project || '', M(z * c.sub), M(z * c.disc), M(z * c.tax), M(z * c.total), M(z * c.paid), M(z * c.due), i.kind === 'proforma' ? '—' : status(i)[1], D(i.dueDate), M(z * c.buy), M(z * c.fee)]);
    paymentsOf(i).forEach(p => s2.push([D(p.date), i.number, kindName(i), cname(i), M(z * p.amount), methodName(p.method), p.chequeNo || '', D(p.chequeDue), p.note || '']));
    i.items.forEach(it => s4.push([i.number, D(i.date), cname(i), i.project || '', it.type === 'purchase' ? 'خرید' : 'خدمات', it.name, it.qty, it.unit || '', it.type === 'purchase' ? M(it.price) : '', M(unitOf(i, it)), M(z * Math.round(it.qty * unitOf(i, it)))]));
  });
  const s3 = [['مشتری', 'تلفن', 'مانده', 'معوق', 'تعداد فاکتور باز']];
  debtorGroups(inv.filter(i => i.kind !== 'proforma'), custs, advs, inv).filter(o => o.bal > 0).sort((a, b) => b.bal - a.bal).forEach(o => s3.push([o.name, toEn(o.phone), M(o.bal), M(o.over), o.open.length]));
  const hasBuy = inv.some(i => calc(i).buy); if (!hasBuy) s1.forEach(r => r.splice(-2, 2));
  if (!hasTax) s1.forEach(r => r.splice(7, 1));
  saveBlob(makeXlsx([
    { name: 'فاکتورها', rows: s1, widths: [9, 14, 12, 24, 18, 15, 13, 13, 15, 15, 15, 14, 12, 16, 16].filter((_, k) => (hasTax || k !== 7) && (hasBuy || k < 13)) },
    { name: 'پرداخت‌ها', rows: s2, widths: [12, 11, 14, 24, 15, 14, 14, 12, 24] },
    { name: 'بدهکاران', rows: s3, widths: [26, 15, 16, 16, 14] },
    { name: 'اقلام', rows: s4, widths: [11, 12, 24, 18, 10, 30, 9, 9, 16, 16, 15] },
    ...(advs.length ? [{ name: 'پیش‌پرداخت‌ها', rows: [['تاریخ', 'مشتری', 'پروژه', 'مبلغ', 'کسر‌شده', 'مانده', 'روش', 'توضیح'], ...advs.map(a => [D(a.date), a.customerName || '', a.project || '', M(a.amount), M(advUsed(a, inv)), M(advRemain(a, inv)), methodName(a.method), a.note || ''])], widths: [12, 24, 18, 15, 15, 15, 14, 24] }] : []),
  ]), `factor-report-${toEn(isoToday())}.xlsx`);
  toast('فایل اکسل ساخته شد');
}


/* ---------- پروژه، پیش‌پرداخت، صورت‌حساب و رسید ---------- */
const projOf = i => (i.project || '').trim();
const getAdv = async () => (await getSetting('advances', [])) || [];
const putAdv = list => setSetting('advances', list);
const advUsed = (a, invs) => invs.reduce((s, i) => s + paymentsOf(i).filter(p => p.advId === a.id).reduce((x, p) => x + p.amount, 0), 0);
const advRemain = (a, invs) => a.amount - advUsed(a, invs);
const advOk = (a, inv) => (a.shopId || 's1') === (inv.shopId || 's1') && (a.customerId ? String(a.customerId) === String(inv.customerId) : (!inv.customerId && a.customerName === inv.customerName)) && (!a.project || a.project === projOf(inv));
const shopAdv = async sh => (await getAdv()).filter(a => (a.shopId || 's1') === sh.id);
async function advAvailFor(inv) {
  const invs = (await all('invoices')).filter(i => (i.shopId || 's1') === (inv.shopId || 's1'));
  return (await getAdv()).filter(a => advOk(a, inv)).reduce((s, a) => s + Math.max(0, advRemain(a, invs)), 0);
}
async function advPaymentsFor(inv) {
  const invs = (await all('invoices')).filter(i => (i.shopId || 's1') === (inv.shopId || 's1'));
  let due = calc(inv).due; const out = [];
  for (const a of (await getAdv()).filter(x => advOk(x, inv)).sort((x, y) => (x.date || '').localeCompare(y.date || ''))) {
    const r = advRemain(a, invs); if (r <= 0 || due <= 0) continue;
    const x = Math.min(r, due); out.push({ id: newId(), date: isoToday(), amount: x, method: 'advance', advId: a.id, note: 'کسر از پیش‌پرداخت' + (a.project ? ' — ' + a.project : '') }); due -= x;
  }
  return out;
}
function advDialog(init, custs, projs) {
  const names = custs.map(c => `<option value="${esc(c.name)}">`).join(''), pj = projs.map(p => `<option value="${esc(p)}">`).join('');
  return payDialog(init, {
    title: init.id ? 'ویرایش پیش‌پرداخت' : 'ثبت پیش‌پرداخت',
    extraHtml: `<label>مشتری<input id="av_c" list="av_cl" value="${esc(init.customerName || '')}" placeholder="نام مشتری"><datalist id="av_cl">${names}</datalist></label><label>پروژه (اختیاری؛ اگر خالی باشد برای همه‌ی فاکتورهای مشتری قابل کسر است)<input id="av_p" list="av_pl" value="${esc(init.project || '')}"><datalist id="av_pl">${pj}</datalist></label>`,
    extraRead: q => { const name = q('#av_c').value.trim(); if (!name) { toast('نام مشتری را وارد کنید'); return null; } const c = custs.find(x => x.name === name); return { customerName: name, customerId: c ? c.id : null, project: q('#av_p').value.trim() }; },
  });
}
async function addAdvance(pre = {}) {
  const sh = await activeShop(), custs = await all('customers'), invs = (await all('invoices')).filter(i => inShop(i, sh)), projs = [...new Set(invs.map(projOf).filter(Boolean))];
  const a = await advDialog(pre, custs, projs); if (!a) return;
  const list = await getAdv(); list.push({ ...a, shopId: sh.id }); await putAdv(list); toast('پیش‌پرداخت ثبت شد'); route();
}
async function sharePdf(blob, name, title) {
  const f = new File([blob], name, { type: 'application/pdf' });
  if (navigator.canShare && navigator.canShare({ files: [f] })) { try { await navigator.share({ files: [f], title }); return; } catch (e) { if (e && e.name === 'AbortError') return; } }
  saveBlob(blob, name);
}
const docButtons = '<div class="noprint"><div class="btns"><button class="btn" id="d_pdf">⬇️ دانلود PDF</button><button class="btn sec" id="d_share">📤 اشتراک‌گذاری</button><button class="btn sec" id="d_prt">🖨 چاپ</button></div></div>';
function wireDoc(htmlFn, base, title) {
  let blob = null; const get = async () => blob || (blob = await makePdfHtml(htmlFn()));
  const run = async (id, txt, fn) => { const b = $(id), old = b.textContent; b.disabled = true; b.textContent = txt; try { await fn(); } catch (e) { console.error(e); toast('ساخت PDF ناموفق بود'); } b.disabled = false; b.textContent = old; };
  $('#d_pdf').onclick = () => run('#d_pdf', 'در حال ساختن PDF…', async () => saveBlob(await get(), base + '.pdf'));
  $('#d_share').onclick = () => run('#d_share', 'در حال آماده‌سازی…', async () => sharePdf(await get(), base + '.pdf', title));
  $('#d_prt').onclick = () => window.print();
}
function ledgerRows(invs, advs) {
  const rows = [];
  invs.filter(i => i.kind !== 'proforma').forEach(i => {
    const t = calc(i), z = sg(i), p = projOf(i);
    rows.push({ date: i.date, o: 0, text: `${docOf(i)} ${toFa(i.number)}${p ? ' (' + p + ')' : ''}`, debit: z > 0 ? t.total : 0, credit: z < 0 ? t.total : 0 });
    paymentsOf(i).filter(x => !x.advId).forEach(x => rows.push({ date: x.date, o: 1, text: `${z > 0 ? 'دریافت وجه' : 'پرداخت به مشتری'} — ${methodName(x.method)}${x.chequeNo ? ' ' + toFa(x.chequeNo) : ''} (فاکتور ${toFa(i.number)})`, debit: z < 0 ? x.amount : 0, credit: z > 0 ? x.amount : 0 }));
  });
  advs.forEach(a => rows.push({ date: a.date, o: 1, text: `پیش‌پرداخت${a.project ? ' (' + a.project + ')' : ''} — ${methodName(a.method)}`, debit: 0, credit: a.amount }));
  return rows.sort((a, b) => (a.date || '').localeCompare(b.date || '') || a.o - b.o);
}
const stmtHtml = (o, cls = '') => {
  const biz = o.biz, deb = o.rows.reduce((s, r) => s + r.debit, 0), cre = o.rows.reduce((s, r) => s + r.credit, 0), bal = deb - cre; let run = 0;
  return `<div class="sheet tpl-stmt${cls ? ' ' + cls : ''}" style="--p:${esc(o.color || '#0f766e')}">${bsmText(biz.bsm) ? `<div class="bsm">${bsmText(biz.bsm)}</div>` : ''}<div class="hd"><div class="biz">${biz.logo ? `<img src="${biz.logo}">` : ''}<h2>${esc(biz.name || '')}</h2>${biz.phone ? `<div>${toFa(esc(biz.phone))}</div>` : ''}${biz.address ? `<div>${esc(biz.address)}</div>` : ''}</div><div class="ttl">صورت‌حساب</div><div class="meta">تاریخ: ${showDate(isoToday())}</div></div>
   <div class="parties">${o.project ? `<b>پروژه:</b> ${esc(o.project)}<br>` : ''}<b>مشتری:</b> ${esc(o.name || '—')}${o.phone ? ' · ' + toFa(esc(o.phone)) : ''}</div>
   <table><thead><tr><th>#</th><th>تاریخ</th><th>شرح</th><th>بدهکار</th><th>بستانکار</th><th>مانده</th></tr></thead><tbody>${o.rows.map((r, k) => { run += r.debit - r.credit; return `<tr><td>${toFa(k + 1)}</td><td>${showDate(r.date)}</td><td>${esc(r.text)}</td><td>${r.debit ? fmt(r.debit) : '—'}</td><td>${r.credit ? fmt(r.credit) : '—'}</td><td>${fmt(run)}</td></tr>`; }).join('') || '<tr><td colspan="6">سندی ثبت نشده</td></tr>'}</tbody></table>
   <div class="sum"><div><span>جمع بدهکار</span><span>${rial(deb)}</span></div><div><span>جمع بستانکار</span><span>${rial(cre)}</span></div><div class="gt"><span>${bal >= 0 ? 'مانده‌ی بدهکار' : 'مانده‌ی بستانکار'}</span><span>${rial(Math.abs(bal))}</span></div></div>
   <div class="words">${words(Math.abs(bal))} ریال</div>
   ${signHtml(biz)}
   <div class="ft">${esc(biz.footer || '')}</div></div>`;
};
const receiptHtml = (o, cls = '') => {
  const biz = o.biz;
  return `<div class="sheet tpl-rcpt${cls ? ' ' + cls : ''}" style="--p:${esc(o.color || '#0f766e')}">${bsmText(biz.bsm) ? `<div class="bsm">${bsmText(biz.bsm)}</div>` : ''}<div class="hd"><div class="biz">${biz.logo ? `<img src="${biz.logo}">` : ''}<h2>${esc(biz.name || '')}</h2>${biz.phone ? `<div>${toFa(esc(biz.phone))}</div>` : ''}</div><div class="ttl">${esc(o.title)}</div><div class="meta">تاریخ: ${showDate(o.date)}</div></div>
   <div class="rbox"><div class="rl">مبلغ</div><div class="ra">${rial(o.amount)}</div><div class="rw">${words(o.amount)} ریال</div></div>
   <div class="parties"><b>${o.out ? 'دریافت‌کننده' : 'پرداخت‌کننده'}:</b> ${esc(o.name || '—')}<br><b>بابت:</b> ${esc(o.forText || '')}<br><b>روش پرداخت:</b> ${methodName(o.method)}${o.chequeNo ? ' — چک شماره ' + toFa(esc(o.chequeNo)) : ''}${o.chequeDue ? ' — سررسید ' + showDate(o.chequeDue) : ''}${o.note ? `<br><b>توضیح:</b> ${esc(o.note)}` : ''}</div>
   ${o.bal != null ? `<div class="sum"><div class="gt"><span>${esc(o.balLabel)}</span><span>${rial(Math.max(0, o.bal))}</span></div></div>` : ''}
   ${signHtml(biz)}
   <div class="ft">${esc(biz.footer || '')}</div></div>`;
};
function projFin(list) {
  const o = { n: list.length, total: 0, paid: 0, due: 0, svc: 0, pur: 0, disc: 0, buy: 0, fee: 0 };
  list.forEach(i => { const t = calc(i), z = sg(i), pur = i.items.filter(x => x.type === 'purchase').reduce((s, x) => s + Math.round(x.qty * unitOf(i, x)), 0); o.total += z * t.total; o.paid += z * t.paid; o.due += z * t.due; o.disc += z * t.disc; o.buy += z * t.buy; o.fee += z * t.fee; o.pur += z * pur; o.svc += z * (t.sub - pur); });
  return o;
}
async function projects() {
  chrome({ title: 'پروژه‌ها', back: '#/reports' });
  const sh = await activeShop(), invs = (await all('invoices')).filter(i => inShop(i, sh)), advs = await shopAdv(sh);
  const g = {}; invs.filter(i => i.kind !== 'proforma' && projOf(i)).forEach(i => (g[projOf(i)] ||= []).push(i));
  advs.filter(a => a.project).forEach(a => { g[a.project] ||= []; });
  const last = n => (g[n].map(i => i.date || '').sort().pop() || '');
  const names = Object.keys(g).sort((a, b) => last(b).localeCompare(last(a)));
  view.innerHTML = names.length ? names.map(n => {
    const f = projFin(g[n]), rem = advs.filter(a => a.project === n).reduce((s, a) => s + advRemain(a, invs), 0), net = f.due - rem, cs = [...new Set(g[n].map(i => i.customerName).filter(Boolean))].join('، ');
    return `<a class="card item" href="#/project/${encodeURIComponent(n)}"><div class="row"><b>📁 ${esc(n)}</b><b style="color:${net > 0 ? 'var(--red)' : 'var(--ok)'}">${rial(Math.abs(net))}${net < 0 ? ' (بستانکار)' : ''}</b></div><div class="sub">${esc(cs || '—')} · ${toFa(f.n)} فاکتور · جمع ${rial(f.total)}</div></a>`;
  }).join('') : empty('📁', 'هنوز پروژه‌ای ثبت نشده<br>در فرم فاکتور، فیلد «پروژه» را پر کنید');
}
async function projectPage(enc) {
  const name = decodeURIComponent(enc);
  chrome({ title: 'پروژه', back: '#/projects' });
  const sh = await activeShop(), invs = (await all('invoices')).filter(i => inShop(i, sh)), advsAll = await shopAdv(sh);
  const list = invs.filter(i => i.kind !== 'proforma' && projOf(i) === name).sort((a, b) => (b.date || '').localeCompare(a.date || '')), advs = advsAll.filter(a => a.project === name);
  const f = projFin(list), advTot = advs.reduce((s, a) => s + a.amount, 0), advRem = advs.reduce((s, a) => s + advRemain(a, invs), 0);
  const nonAdv = list.reduce((s, i) => s + sg(i) * paymentsOf(i).filter(p => !p.advId).reduce((x, p) => x + p.amount, 0), 0), received = nonAdv + advTot, net = f.total - received;
  const cs = [...new Set(list.map(i => i.customerName).filter(Boolean))];
  view.innerHTML = `<div class="card"><b class="big">📁 ${esc(name)}</b><div class="sub">${esc(cs.join('، ') || '—')}</div></div>
  <div class="stats"><div class="stat hl"><small>جمع فاکتورها</small><div>${rial(f.total)}</div></div><div class="stat"><small>دریافتی (با پیش‌پرداخت)</small><div>${rial(received)}</div></div></div>
  <div class="card"><div class="row"><span>${net >= 0 ? 'مانده‌ی حساب' : 'بستانکار'}</span><b style="color:${net > 0 ? 'var(--red)' : 'var(--ok)'}">${rial(Math.abs(net))}</b></div>${advRem > 0 ? `<div class="sub">پیش‌پرداخت مصرف‌نشده: ${rial(advRem)}</div>` : ''}</div>
  <div class="card"><div class="sub" style="margin-bottom:6px"><b>تفکیک (فقط برای شما، روی صورت‌حساب مشتری نمی‌آید)</b></div>
    <div class="row" style="padding:3px 0"><span>خدمات</span><b>${rial(f.svc)}</b></div><div class="row" style="padding:3px 0"><span>اقلام خریداری‌شده (قیمت به مشتری)</span><b>${rial(f.pur)}</b></div>${f.disc ? `<div class="row" style="padding:3px 0"><span>تخفیف</span><b>${rial(f.disc)}</b></div>` : ''}
    <div class="row" style="padding:3px 0"><span>قیمت خرید واقعی</span><b>${rial(f.buy)}</b></div><div class="row" style="padding:3px 0"><span>کارمزد خرید و حمل</span><b>${rial(f.fee)}</b></div></div>
  <div class="btns"><a class="btn" href="#/project/${enc}/statement">📄 صورت‌حساب</a><button class="btn sec" id="padv">➕ پیش‌پرداخت</button></div>
  ${advs.length ? `<div class="sub" style="margin:10px 4px">پیش‌پرداخت‌ها</div>${advs.map(a => `<div class="card"><div class="row"><b>${rial(a.amount)}</b><span class="sub">${showDate(a.date)} · ${methodName(a.method)}</span></div><div class="sub">مانده‌ی قابل کسر: ${rial(advRemain(a, invs))}</div></div>`).join('')}` : ''}
  <div class="sub" style="margin:10px 4px">فاکتورها</div>
  ${list.map(i => `<a class="card item" href="#/invoice/${i.id}/view"><div class="big">${docOf(i)} ${toFa(i.number)} · ${showDate(i.date)}</div><div class="sub">${sg(i) < 0 ? '−' : ''}${rial(calc(i).total)} · ${status(i)[1]}</div></a>`).join('') || empty('🧾', 'فاکتوری برای این پروژه نیست')}`;
  $('#padv').onclick = () => addAdvance({ project: name, customerName: cs[0] || '' });
}
async function showStatement({ c, name }) {
  chrome({ title: 'صورت‌حساب', back: c ? '#/customer/' + c.id + '/report' : '#/project/' + encodeURIComponent(name) });
  const sh = await activeShop(), invsAll = (await all('invoices')).filter(i => inShop(i, sh)), advsAll = await shopAdv(sh);
  const invs = c ? invsAll.filter(i => String(i.customerId) === String(c.id) || (!i.customerId && i.customerName === c.name)) : invsAll.filter(i => projOf(i) === name);
  const advs = c ? advsAll.filter(a => String(a.customerId) === String(c.id) || (!a.customerId && a.customerName === c.name)) : advsAll.filter(a => a.project === name);
  const names = [...new Set(invs.map(i => i.customerName).filter(Boolean))];
  const o = { biz: sh, name: c ? c.name : names.join('، '), phone: c ? c.phone : '', project: c ? '' : name, rows: ledgerRows(invs, advs), color: ([...invs].sort((a, b) => (b.date || '').localeCompare(a.date || ''))[0] || {}).color || '#0f766e' };
  view.innerHTML = stmtHtml(o) + docButtons;
  wireDoc(() => stmtHtml(o, 'pdfmode'), `صورت‌حساب-${(c ? c.name : name).replace(/\s+/g, '-')}`, 'صورت‌حساب');
}
async function customerStatement(id) { const c = await get('customers', +id); if (!c) return (location.hash = '#/customers'); return showStatement({ c }); }
async function projectStatement(enc) { return showStatement({ name: decodeURIComponent(enc) }); }
async function advancesPage() {
  chrome({ title: 'پیش‌پرداخت‌ها', back: '#/reports', fab: () => addAdvance() });
  const sh = await activeShop(), invs = (await all('invoices')).filter(i => inShop(i, sh)), advs = (await shopAdv(sh)).sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  const tot = advs.reduce((s, a) => s + Math.max(0, advRemain(a, invs)), 0);
  view.innerHTML = `<div class="stat hl" style="margin-bottom:10px"><small>پیش‌پرداخت مصرف‌نشده</small><div>${rial(tot)}</div></div>${advs.length ? advs.map(a => { const r = advRemain(a, invs); return `<div class="card"><div class="row"><b>${esc(a.customerName || '—')}</b><b>${rial(a.amount)}</b></div><div class="sub">${a.project ? '📁 ' + esc(a.project) + ' · ' : ''}${showDate(a.date)} · ${methodName(a.method)}${a.chequeNo ? ' · چک ' + toFa(esc(a.chequeNo)) : ''}</div><div class="sub">مانده‌ی قابل کسر: <b style="color:${r > 0 ? 'var(--ok)' : 'var(--mu)'}">${rial(r)}</b></div><div class="btns"><button class="btn sec" data-arc="${a.id}">🧾 رسید</button><button class="btn red" data-adel="${a.id}">حذف</button></div></div>`; }).join('') : empty('💼', 'پیش‌پرداختی ثبت نشده<br>با دکمه + ثبت کنید')}`;
  document.querySelectorAll('[data-arc]').forEach(b => b.onclick = async () => {
    const a = advs.find(x => x.id === b.dataset.arc); b.disabled = true;
    try { const o = { biz: sh, color: '#0f766e', title: 'رسید پیش‌پرداخت', name: a.customerName, amount: a.amount, date: a.date, method: a.method, chequeNo: a.chequeNo, chequeDue: a.chequeDue, note: a.note, forText: 'پیش‌پرداخت' + (a.project ? ' — پروژه ' + a.project : '') }; await sharePdf(await makePdfHtml(receiptHtml(o, 'pdfmode')), 'رسید-پیش‌پرداخت.pdf', o.title); } catch (e) { console.error(e); toast('ساخت رسید ناموفق بود'); }
    b.disabled = false;
  });
  document.querySelectorAll('[data-adel]').forEach(b => b.onclick = async () => {
    const a = advs.find(x => x.id === b.dataset.adel);
    if (advUsed(a, invs) > 0) return toast('این پیش‌پرداخت روی فاکتور کسر شده؛ ابتدا آن پرداخت را از فاکتور حذف کنید');
    if (!await ask('این پیش‌پرداخت حذف شود؟')) return;
    await putAdv((await getAdv()).filter(x => x.id !== a.id)); advancesPage();
  });
}


/* ---------- مسیریابی ---------- */
const routes = [
  [/^#\/customers$/, customers], [/^#\/customer\/(\w+)\/report$/, customerReport], [/^#\/customer\/(\w+)\/statement$/, customerStatement], [/^#\/customer\/(\w+)$/, customerForm], [/^#\/products$/, products], [/^#\/product\/(\w+)$/, productForm],
  [/^#\/invoices$/, invoices], [/^#\/invoice\/(\d+)\/view$/, invoiceView], [/^#\/invoice\/(\w+)$/, invoiceForm], [/^#\/reports$/, reports], [/^#\/debtors$/, debtors], [/^#\/copy\/(\d+)$/, copyInv], [/^#\/return\/(\d+)$/, returnInv], [/^#\/projects$/, projects], [/^#\/project\/([^/]+)\/statement$/, projectStatement], [/^#\/project\/([^/]+)$/, projectPage], [/^#\/advances$/, advancesPage], [/^#\/settings$/, settings], [/^#\/shop\/(\w+)$/, shopForm]];
async function doRoute() {
  if (formFlush) { formFlush(); formFlush = null; } if (formAbort) { formAbort.abort(); formAbort = null; }
  const h = location.hash || '#/invoices';
  document.querySelectorAll('#tabs a').forEach(a => a.classList.toggle('on', h.startsWith(a.getAttribute('href').replace(/s$/, ''))));
  for (const [re, fn] of routes) { const m = h.match(re); if (m) { await fn(m[1]); window.scrollTo(0, 0); return; } }
  location.hash = '#/invoices';
}
let chain = Promise.resolve();
const route = () => (chain = chain.then(doRoute).catch(err => { console.error(err); view.innerHTML = empty('⚠️', 'خطا در نمایش صفحه<br><a href="#/invoices">بازگشت به فاکتورها</a>'); }));
addEventListener('hashchange', route); showLock().catch(() => { }).finally(route); autoSnap();
navigator.storage?.persist?.();
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => { });
