/* MAMMA CLINIC - script.js
 * 1) CONFIG: edit contact details here.  2) MEDICINES: Sheet3 price list.  3) Logic below. */
'use strict';

/* ---------- 1. CONFIG: fill these in. Empty values show "To be added" and the link stays disabled ---------- */
const CONFIG = {
  phone: '+919839843876',      // e.g. '+919876543210'  (country code, no spaces)
  email: "",
  whatsapp: '+919839843876',   // e.g. '919876543210'   (country code, digits only)
  address: 'Dr. Shadan Fatma, Galaxy Compound, Station Kachehri road, near Anthony school, Preet Vihar Colony, Civil Lines, Barabanki, Uttar Pradesh 225001'
};

/* ---------- 2. MEDICINES: generated from Sheet3 of price_list_mamma_pharmacy.xlsx (42 entries, source spelling kept) ---------- */
const MEDICINES = [
  {"sr": 1, "mfr": "Mankind", "brand": "Dydroboon", "generic": "Dydrogesterone 10 mg", "ptr": 560.21, "ptc": 735.21, "mrp": 735.21},
  {"sr": 2, "mfr": "Lupin", "brand": "Doxcef 200", "generic": "Cepodoxime proxetil 200 mg", "ptr": 170.08, "ptc": 220.6, "mrp": 220.6},
  {"sr": 3, "mfr": "Mankind", "brand": "Argipreg Sachet", "generic": "L-Arginine I.P 3gm,Proanthocyanidin 75 mg", "ptr": 50.98, "ptc": 66.91, "mrp": 66.91},
  {"sr": 4, "mfr": "Intas", "brand": "Prelin NT", "generic": "Pregabalin ip 75 mg+Nortriptyline 10mg", "ptr": 283.93, "ptc": 372.66, "mrp": 372.66},
  {"sr": 5, "mfr": "Sun", "brand": "letoval", "generic": "Letrozole 2.5mg", "ptr": 120.4, "ptc": 157.55, "mrp": 157.55},
  {"sr": 6, "mfr": "Koye", "brand": "Esurance", "generic": "Estradiol Velerate 2mg", "ptr": 289.57, "ptc": 380, "mrp": 380},
  {"sr": 7, "mfr": "MacMillan", "brand": "Lutanin", "generic": "Allylestrenol 5mg", "ptr": 104.57, "ptc": 137.55, "mrp": 137.55},
  {"sr": 8, "mfr": "Alembic", "brand": "Gestofit-200", "generic": "Progestrone I.P 200", "ptr": 275.81, "ptc": 362, "mrp": 362},
  {"sr": 9, "mfr": "Lupin", "brand": "Lupifit Cap", "generic": "Amino Acid, vitamin and Minerals", "ptr": 130.29, "ptc": 171, "mrp": 171},
  {"sr": 10, "mfr": "LUPIN", "brand": "Lupiheme", "generic": "Elemental iron", "ptr": 210.29, "ptc": 276, "mrp": 276},
  {"sr": 11, "mfr": "Medsol", "brand": "Eios fe", "generic": "Ferrous aspartoglycinate100mg+l-methylfolate 1 mg+mecobalamin1500mcg+pyridoxal-5 phosphate .5mg+cholecalciferol 2000iu", "ptr": 138.28, "ptc": 181.5, "mrp": 181.5},
  {"sr": 12, "mfr": "Medsol", "brand": "D gain scht", "generic": "cholecalciferol 60000iu", "ptr": 291.25, "ptc": 382.28, "mrp": 382.28},
  {"sr": 13, "mfr": "Amazica", "brand": "Curmicet", "generic": "Nanocurcumine500mg+piperine5mg+lycopine10mg+bosewelic acid250mg+spirulina10mg", "ptr": 294.53, "ptc": 385, "mrp": 385},
  {"sr": 14, "mfr": "Lupin", "brand": "Faa 20", "generic": "iron30mg+zinc10mg+folic acid1.5mg+vitamin b12,15mcg", "ptr": 239.5, "ptc": 339.5, "mrp": 339.5},
  {"sr": 15, "mfr": "ADO Pharmaceuticals", "brand": "Quick Absorb Pad", "generic": "Maternity Pad Fixator", "ptr": 135, "ptc": 255, "mrp": 255},
  {"sr": 16, "mfr": "Nex Gen", "brand": "Purifica Gel", "generic": "Pueraria mirifica 1% vaginal gel", "ptr": 221.75, "ptc": 275, "mrp": 275},
  {"sr": 17, "mfr": "Ozone", "brand": "Wanish Lotion", "generic": "Rehydrates,Moisturies rejuvanate", "ptr": 312.68, "ptc": 410.39, "mrp": 410.39},
  {"sr": 18, "mfr": "Macmillon", "brand": "Caprogen Depot inj", "generic": "Hydroxyprogesterone 500", "ptr": 259.88, "ptc": 341.1, "mrp": 341.1},
  {"sr": 19, "mfr": "Mankind", "brand": "Nerokind gold sus. 200ml", "generic": "Multivitamin,Multiminerals, amino acid and lutein", "ptr": 136.38, "ptc": 179, "mrp": 179},
  {"sr": 20, "mfr": "Mankind", "brand": "Nerokind gold sus. 100ml", "generic": "Multivitamin,Multiminerals, amino acid and lutein", "ptr": 64.76, "ptc": 85, "mrp": 85},
  {"sr": 21, "mfr": "Mankind", "brand": "Health Ok Pro plus Powder 400gm", "generic": "Nutraceutical", "ptr": 494.98, "ptc": 649, "mrp": 649},
  {"sr": 22, "mfr": "Macleods", "brand": "Doxinamac tab", "generic": "Doxylamine Succinate10mg+Pyridoxine 10mg", "ptr": 94.29, "ptc": 123.75, "mrp": 123.75},
  {"sr": 23, "mfr": "LUPIN", "brand": "Clavidur 625", "generic": "Amoxycillin 500+potassium clavulanate 125", "ptr": 158.8, "ptc": 208.4, "mrp": 208.4},
  {"sr": 24, "mfr": "Macleods", "brand": "Oratil LZ", "generic": "linozolid 600 mg", "ptr": 292.18, "ptc": 383.48, "mrp": 383.48},
  {"sr": 25, "mfr": "Macleods", "brand": "Oratil 500", "generic": "cefuroxime axetil 500mg", "ptr": 389.52, "ptc": 511.24, "mrp": 511.24},
  {"sr": 26, "mfr": "Macleods", "brand": "Bio D3 magna tab", "generic": "Magnesium glycine complex250mg+Vitamin D3 1000iu", "ptr": 201.92, "ptc": 265.02, "mrp": 265.02},
  {"sr": 27, "mfr": "Sowilo", "brand": "Aseplex tab", "generic": "Pancreatin15000usp+sodium tauroglycocholate65 mg+dimethicone 80mg", "ptr": 118, "ptc": 149, "mrp": 149},
  {"sr": 28, "mfr": "Sun Pharma", "brand": "Fertisure FEM", "generic": "N Acetyl+cystenine+coengyme q10+folic acid +vit d3+vitamin b12,b6", "ptr": 335.24, "ptc": 440, "mrp": 440},
  {"sr": 29, "mfr": "Lenore Pharmaceuticals", "brand": "Cerviprotek", "generic": "GTE 95%(EPIGALLACATECHIN GALLATE)Hyaluronic acid,vitamin b12 and folic acid", "ptr": 210.29, "ptc": 276, "mrp": 276},
  {"sr": 30, "mfr": "Lupin", "brand": "Lupifit Cap", "generic": "Amino Acid, vitamin and Minerals", "ptr": 130.29, "ptc": 171, "mrp": 171},
  {"sr": 31, "mfr": "Lupin", "brand": "Signoflame tab", "generic": "Acelofenac 100mg+paracetamol 325mg+serratioprpitidase 15mg", "ptr": 120.82, "ptc": 158.55, "mrp": 158.55},
  {"sr": 32, "mfr": "Mankind", "brand": "Caldikind", "generic": "Calciaum citrate1000mg+magnecium hydroxide100mg+vitamin d3 200iu+zinc 4 mg", "ptr": 93.24, "ptc": 122.38, "mrp": 122.38},
  {"sr": 33, "mfr": "Alembic", "brand": "Gestofit-200", "generic": "Progestrone I.P 200", "ptr": 275.81, "ptc": 362, "mrp": 362},
  {"sr": 34, "mfr": "Macleods", "brand": "Rubired Syp", "generic": "Ferrous ascorbate 30mg+folic acid.5 mg +cyanocobalamin 2.5 mcg", "ptr": 212.91, "ptc": 279.45, "mrp": 279.45},
  {"sr": 35, "mfr": "East India Pharmaceticals", "brand": "Pyrigesic 650", "generic": "Paracetamol 650mg", "ptr": 25.98, "ptc": 32.13, "mrp": 32.13},
  {"sr": 36, "mfr": "East India Pharmaceticals", "brand": "Pyrigesic 500", "generic": "Paracetamol 500mg", "ptr": 11.94, "ptc": 14.49, "mrp": 14.49},
  {"sr": 37, "mfr": "Mankind", "brand": "Candiforce 200", "generic": "Itraconazole 200mg", "ptr": 181.17, "ptc": 237.78, "mrp": 237.78},
  {"sr": 38, "mfr": "Mankind", "brand": "Candiforce 100", "generic": "Itraconazole 100mg", "ptr": 105.74, "ptc": 138.79, "mrp": 138.79},
  {"sr": 39, "mfr": "Havex", "brand": "Termidox Lb", "generic": "Doxycycline 100mg+lactic acid bacilus 5 billion spores", "ptr": 73.34, "ptc": 110, "mrp": 110},
  {"sr": 40, "mfr": "Mankind", "brand": "GutOk HP", "generic": "Pre and Probiotic DS", "ptr": 165, "ptc": 216.56, "mrp": 216.56},
  {"sr": 41, "mfr": "Mankind", "brand": "Mahacef 200", "generic": "Cefixime 200mg", "ptr": 76.01, "ptc": 99.76, "mrp": 99.76},
  {"sr": 42, "mfr": "DVM Life Sciences", "brand": "Pricidin", "generic": "Proanthocyanidin,N acetylcysteine,Reversal and vitamin c", "ptr": 163.81, "ptc": 215, "mrp": 215}
];

/* ---------- 3. Logic ---------- */
(() => {
  const $ = (s, el = document) => el.querySelector(s);
  const $$ = (s, el = document) => [...el.querySelectorAll(s)];
  const PAGES = ['home', 'about', 'contact'];

  /* Contact links */
  function setupContacts() {
    const digits = v => String(v).replace(/[^\d]/g, '');
    const links = {
      tel: CONFIG.phone && `tel:${CONFIG.phone.replace(/\s/g, '')}`,
      wa: CONFIG.whatsapp && `https://wa.me/${digits(CONFIG.whatsapp)}`,
      mail: CONFIG.email && `mailto:${CONFIG.email}`,
      map: `https://www.google.com/maps/dir/?api=1&destination=${encodeURIComponent(CONFIG.address)}`
    };
    $$('[data-contact]').forEach(a => {
      const href = links[a.dataset.contact];
      if (href) { a.href = href; return; }
      a.removeAttribute('href');
      a.setAttribute('aria-disabled', 'true');
      a.title = 'Details to be added by the clinic';
      a.classList.add('is-pending');
    });
    const text = { phone: CONFIG.phone, whatsapp: CONFIG.whatsapp, email: CONFIG.email };
    $$('[data-contact-text]').forEach(el => {
      const v = text[el.dataset.contactText];
      el.textContent = v || 'To be added';
      if (!v) el.classList.add('is-pending-text');
    });
    $$('[data-address]').forEach(el => { el.textContent = CONFIG.address; });
    $('#year').textContent = new Date().getFullYear();
  }

  /* Page navigation (hash routing) */
  const menuBtn = $('#menuBtn'), nav = $('#nav');
  const setMenu = open => {
    nav.classList.toggle('open', open);
    menuBtn.setAttribute('aria-expanded', String(open));
    menuBtn.setAttribute('aria-label', open ? 'Close menu' : 'Open menu');
  };
  function route() {
    const hash = location.hash.replace('#', '') || 'home';
    const scrollTo = hash === 'prices' ? 'prices' : null;
    const page = scrollTo ? 'home' : (PAGES.includes(hash) ? hash : 'home');
    $$('.page').forEach(p => { p.hidden = p.dataset.page !== page; });
    $$('.nav a[data-nav]').forEach(a => {
      const on = a.dataset.nav === page && !a.classList.contains('btn');
      a.classList.toggle('active', on);
      on ? a.setAttribute('aria-current', 'page') : a.removeAttribute('aria-current');
    });
    document.title = {
      home: 'MAMMA CLINIC | Healthcare & Pharmacy Services in Barabanki',
      about: 'About | MAMMA CLINIC, Barabanki',
      contact: 'Contact | MAMMA CLINIC, Barabanki'
    }[page];
    setMenu(false);
    if (scrollTo) $('#prices').scrollIntoView();
    else { window.scrollTo(0, 0); $('#main').focus({ preventScroll: true }); }
  }
  menuBtn.addEventListener('click', () => setMenu(!nav.classList.contains('open')));
  document.addEventListener('keydown', e => { if (e.key === 'Escape') setMenu(false); });
  window.addEventListener('hashchange', route);

  /* Medicine list */
  const rows = $('#rows'), count = $('#count'), empty = $('#empty'), input = $('#q'), clear = $('#clear');
  const money = v => (v === null || v === undefined || v === '') ? '-'
    : '\u20B9' + Number(v).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const text = v => (v === null || v === undefined || String(v).trim() === '') ? '-' : v;

  function cell(label, value, cls) {
    const td = document.createElement('td');
    td.dataset.label = label;
    if (cls) td.className = cls;
    td.textContent = value;   // textContent: no HTML injection
    return td;
  }
  function render(list) {
    const frag = document.createDocumentFragment();
    list.forEach(m => {
      const tr = document.createElement('tr');
      tr.append(
        cell('Sr. No.', text(m.sr)), cell('Manufacturer', text(m.mfr)), cell('Brand', text(m.brand), 'brand-c'),
        cell('Generic', text(m.generic)), cell('PTR', money(m.ptr), 'num'), cell('PTC', money(m.ptc), 'num'), cell('MRP', money(m.mrp), 'num')
      );
      frag.append(tr);
    });
    rows.replaceChildren(frag);
    const q = input.value.trim();
    count.textContent = q
      ? `${list.length} of ${MEDICINES.length} medicines match "${q}"`
      : `Showing all ${MEDICINES.length} medicines`;
    empty.hidden = list.length > 0;
    clear.hidden = !q;
  }
  function filter() {
    const q = input.value.trim().toLowerCase();
    render(!q ? MEDICINES : MEDICINES.filter(m =>
      [m.brand, m.mfr, m.generic].some(f => String(f ?? '').toLowerCase().includes(q))));
  }
  const reset = () => { input.value = ''; filter(); input.focus(); };
  input.addEventListener('input', filter);
  clear.addEventListener('click', reset);
  $('#reset').addEventListener('click', reset);

  try { setupContacts(); filter(); route(); }
  catch (err) { console.error('MAMMA CLINIC init failed:', err); }
})();
