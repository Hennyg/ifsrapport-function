const { app } = require('@azure/functions');
const { PDFDocument, StandardFonts, rgb } = require('pdf-lib');
const pdfParse = require('pdf-parse');

// ==================================================
// stampIfsReport
// Slår kontrakt (pr. maskine) og aktive serviceaftaler (pr. kunde) op i
// Kundeliste-miljøet i Dataverse. Kun kontrakten skrives øverst til højre på
// hver besøgsside i PDF'en (serviceaftaler er slået fra – se MED_SERVICEAFTALER).
//
// Stemplet har to linjer:
//   Kontrakt: <kontrakt>      ("Ingen" hvis maskinen ikke har kontrakt)
//   Garanti: <dd-mm-åååå>     ("Garanti indtil" fra kundeprodukt – "Ingen" hvis tom)
//
// Body (opslag):
// {
//   "pdfBase64": "...",
//   "kundenr":   "0080001234",                       // fra parseIfsReport (kunde.kundenummer)
//   "pages": [ { "page": 1, "serienummer": "0003275775", "kundenr": "0080001234" }, ... ]
// }
//
// Valgfrit i begge: "offsetDownCm": 7, "offsetLeftCm": 1  (standard: 7 cm ned, 1 cm til venstre)
//
// Body (fast tekst – uden opslag):
// { "pdfBase64": "...", "stamps": [ { "page": 1, "text": "..." } ], "defaultText": "..." }
//
// Svar: { ok, pdfBase64, pageCount, stampedPages, tekster, farver, noter, opslag: { kundenr, kontrakter, serviceaftaler, farver, fejl } }
//
// Stemplet får kontraktens farve fra kundelistens farvetabel (baggrund + sort/hvid tekst).
// Er note-feltet ("Notes"/"Noter") udfyldt, tegnes en rød ramme om det. Slås fra med "markNotes": false.
//
// App settings (samme værdier som HerrupPortal):
//   KL_DV_URL, DV_TENANT_ID, DV_CLIENT_ID, DV_CLIENT_SECRET
// ==================================================

// Skal serviceaftaler med i stemplet? false = kun "Kontrakt: …" / "Ingen kontrakt".
// Når den er false, slås serviceaftaler heller ikke op i Dataverse.
const MED_SERVICEAFTALER = false;

const T = {
    produkt:     'cr1eb_lch_kundeprodukts',
    aftale:      'cr1eb_lch_serviceaftalers',
    aftaletekst: 'cr1eb_lch_serviceaftaler_aftalerteksts',
    aftaletekstId: 'cr1eb_lch_serviceaftaler_aftalertekstid',
    vareopslag:  '_cr1eb_lch_vareopslag_value',
    farve:       'cr1eb_lch_serviceaftaler_kontraktfarves'
};

// --------------------------------------------------
// Dataverse (Kundeliste-miljøet)
// --------------------------------------------------
let tokenCache = { token: null, exp: 0 };

function dvUrl() {
    return String(process.env.KL_DV_URL || '').replace(/\/+$/, '');
}

async function getToken() {
    if (tokenCache.token && Date.now() < tokenCache.exp) return tokenCache.token;

    const { DV_TENANT_ID, DV_CLIENT_ID, DV_CLIENT_SECRET } = process.env;
    if (!dvUrl() || !DV_TENANT_ID || !DV_CLIENT_ID || !DV_CLIENT_SECRET) {
        throw new Error('Manglende app settings: KL_DV_URL, DV_TENANT_ID, DV_CLIENT_ID eller DV_CLIENT_SECRET');
    }

    const r = await fetch(`https://login.microsoftonline.com/${DV_TENANT_ID}/oauth2/v2.0/token`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({
            grant_type: 'client_credentials',
            client_id: DV_CLIENT_ID,
            client_secret: DV_CLIENT_SECRET,
            scope: `${dvUrl()}/.default`
        })
    });
    const j = await r.json();
    if (!r.ok) throw new Error(`token_error ${r.status}: ${j.error_description || JSON.stringify(j)}`);

    tokenCache = { token: j.access_token, exp: Date.now() + (Number(j.expires_in || 3600) - 300) * 1000 };
    return tokenCache.token;
}

async function dvGet(path) {
    const token = await getToken();
    const r = await fetch(`${dvUrl()}/api/data/v9.2/${path}`, {
        headers: {
            Authorization: `Bearer ${token}`,
            Accept: 'application/json',
            'OData-MaxVersion': '4.0',
            'OData-Version': '4.0'
        }
    });
    const txt = await r.text();
    let data = null;
    try { data = txt ? JSON.parse(txt) : null; } catch { data = txt; }
    if (!r.ok) throw new Error(`dv_error ${r.status}: ${data?.error?.message || txt}`);
    return data?.value || [];
}

const q = v => String(v).replace(/'/g, "''");
const orFilter = (field, values) => values.map(v => `${field} eq '${q(v)}'`).join(' or ');

async function dvGetIn(set, select, field, values, extraFilter) {
    const rows = [];
    const uniq = [...new Set(values.filter(Boolean))];
    for (let i = 0; i < uniq.length; i += 15) {
        let f = `(${orFilter(field, uniq.slice(i, i + 15))})`;
        if (extraFilter) f += ` and ${extraFilter}`;
        rows.push(...await dvGet(`${set}?$select=${select}&$filter=${encodeURIComponent(f)}`));
    }
    return rows;
}

// --------------------------------------------------
// Normalisering
// --------------------------------------------------
const stripZeros = s => String(s || '').trim().replace(/^0+/, '');

function serialVariants(sn) {
    const raw = String(sn || '').trim();
    if (!raw) return [];
    const z = stripZeros(raw);
    const out = [raw, z];
    if (/^\d+$/.test(z)) out.push(z.padStart(10, '0'));
    return [...new Set(out.filter(Boolean))];
}

// 8000xxxx (Uniconta) → 008000xxxx (alle andre systemer)
function kundenrVariants(nr) {
    const d = String(nr || '').replace(/\D/g, '');
    if (!d) return [];
    const z = stripZeros(d);
    return [...new Set([d, z.padStart(10, '0'), z])];
}

const isoToday = () => new Date().toISOString().slice(0, 10);
const dk = iso => (iso && /^\d{4}-\d{2}-\d{2}/.test(iso)) ? `${iso.slice(8, 10)}-${iso.slice(5, 7)}-${iso.slice(0, 4)}` : '';

// Garantidato kan ligge i flere formater (dato-kolonne, tekst "dd-mm-åååå",
// "d/m/åååå", "dd.mm.åååå" eller et Excel-serienummer fra importen).
// Returnerer altid "dd-mm-åååå" – eller den rå værdi, hvis den ikke kan tolkes.
function fmtGaranti(v) {
    const s = String(v ?? '').trim();
    if (!s) return '';
    const p2 = n => String(n).padStart(2, '0');
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);                  // 2027-03-04[T…]
    if (m) return `${p2(m[3])}-${p2(m[2])}-${m[1]}`;
    m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/);              // 04-03-2027, 4/3/2027, 04.03.2027
    if (m) return `${p2(m[1])}-${p2(m[2])}-${m[3]}`;
    if (/^\d{5}(\.\d+)?$/.test(s)) {                                   // Excel-serienummer, fx 46450
        const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(Number(s)) * 86400000);
        return `${p2(d.getUTCDate())}-${p2(d.getUTCMonth() + 1)}-${d.getUTCFullYear()}`;
    }
    return s;
}

// --------------------------------------------------
// Kontraktfarver (samme tabel som kundelisten)
// { "master a5": "#1d4ed8", ... }  – caches 5 min
// --------------------------------------------------
let farveCache = { at: 0, map: null };
const HEX = /^#[0-9a-f]{6}$/i;

async function loadFarver() {
    if (farveCache.map && Date.now() - farveCache.at < 5 * 60 * 1000) return farveCache.map;
    const rows = await dvGet(`${T.farve}?$select=cr1eb_lch_name,cr1eb_lch_farve`);
    const map = {};
    for (const r of rows) {
        const k = String(r.cr1eb_lch_name || '').trim().toLowerCase();
        const f = String(r.cr1eb_lch_farve || '').trim();
        if (k && HEX.test(f)) map[k] = f.toLowerCase();
    }
    farveCache = { at: Date.now(), map };
    return map;
}

// --------------------------------------------------
// Opslag
// --------------------------------------------------
async function lookup(kundenr, pages) {
    const res = { kundenr: null, kontrakter: {}, garanti: {}, serviceaftaler: [], farver: {}, fejl: null };

    // 1. Maskinkontrakter ud fra serienumre
    const serials = pages.map(p => p.serienummer).filter(Boolean);
    const allVariants = serials.flatMap(serialVariants);
    let produkter = [];
    if (allVariants.length) {
        produkter = await dvGetIn(
            T.produkt,
            'cr1eb_lch_serienr,cr1eb_lch_kontrakt,cr1eb_lch_kundenr,cr1eb_lch_aktiv,cr1eb_lch_garantiudloeb',
            'cr1eb_lch_serienr',
            allVariants
        );
    }
    const byStripped = new Map();
    for (const p of produkter) {
        const key = stripZeros(p.cr1eb_lch_serienr);
        // Foretræk aktive produkter
        if (!byStripped.has(key) || (p.cr1eb_lch_aktiv && !byStripped.get(key).cr1eb_lch_aktiv)) {
            byStripped.set(key, p);
        }
    }
    for (const sn of serials) {
        const p = byStripped.get(stripZeros(sn));
        res.kontrakter[sn] = p ? String(p.cr1eb_lch_kontrakt || '').trim() : '';
        res.garanti[sn]    = p ? fmtGaranti(p.cr1eb_lch_garantiudloeb) : '';
    }

    // Farver til de fundne kontrakter (fejler stille – så bruges standardfarven)
    try {
        const alle = await loadFarver();
        for (const k of Object.values(res.kontrakter)) {
            if (k && alle[k.toLowerCase()]) res.farver[k] = alle[k.toLowerCase()];
        }
    } catch { /* ingen farver */ }

    // 2. Kundenummer: fra PDF'en, ellers fra produktet
    const candidates = [
        ...kundenrVariants(kundenr),
        ...pages.flatMap(p => kundenrVariants(p.kundenr)),
        ...produkter.map(p => String(p.cr1eb_lch_kundenr || '').trim())
    ].filter(Boolean);

    // 3. Aktive serviceaftaler (kun når de skal med i stemplet)
    if (!MED_SERVICEAFTALER) {
        res.kundenr = produkter.find(p => p.cr1eb_lch_kundenr)?.cr1eb_lch_kundenr
            || kundenrVariants(kundenr)[1]
            || null;
    } else if (candidates.length) {
        const aftaler = await dvGetIn(
            T.aftale,
            `cr1eb_lch_kundenr,cr1eb_lch_varenr,cr1eb_lch_startdato,cr1eb_lch_enddato,${T.vareopslag}`,
            'cr1eb_lch_kundenr',
            candidates
        );
        const today = isoToday();
        const aktive = aftaler.filter(a => {
            const s = String(a.cr1eb_lch_startdato || '').slice(0, 10);
            const e = String(a.cr1eb_lch_enddato || '').slice(0, 10);
            return (!s || s <= today) && (!e || e >= today);
        });

        const tekstIds = aktive.map(a => a[T.vareopslag]).filter(Boolean);
        const tekster = new Map();
        if (tekstIds.length) {
            const rows = await dvGetIn(
                T.aftaletekst,
                `${T.aftaletekstId},cr1eb_lch_servicetype,cr1eb_lch_varenr`,
                T.aftaletekstId,
                tekstIds
            ).catch(() => []);
            for (const r of rows) tekster.set(r[T.aftaletekstId], r);
        }

        res.serviceaftaler = aktive.map(a => {
            const t = tekster.get(a[T.vareopslag]);
            return {
                kundenr: a.cr1eb_lch_kundenr || '',
                servicetype: String(t?.cr1eb_lch_servicetype || '').trim(),
                varenr: String(a.cr1eb_lch_varenr || t?.cr1eb_lch_varenr || '').trim(),
                enddato: String(a.cr1eb_lch_enddato || '').slice(0, 10)
            };
        });
        res.kundenr = res.serviceaftaler[0]?.kundenr
            || produkter.find(p => p.cr1eb_lch_kundenr)?.cr1eb_lch_kundenr
            || kundenrVariants(kundenr)[1]
            || null;
    }

    return res;
}

function buildStamp(opslag, serienummer) {
    const k = serienummer ? (opslag.kontrakter[serienummer] || '') : '';
    const g = serienummer ? (opslag.garanti?.[serienummer] || '') : '';
    const farve = k ? (opslag.farver?.[k] || null) : null;

    const lines = [
        `Kontrakt: ${k || 'Ingen'}`,
        `Garanti: ${g || 'Ingen'}`
    ];

    if (MED_SERVICEAFTALER) {
        const sa = opslag.serviceaftaler
            .map(a => {
                const navn = a.servicetype || a.varenr;
                if (!navn) return '';
                return a.enddato ? `${navn} (til ${dk(a.enddato)})` : navn;
            })
            .filter(Boolean);
        if (sa.length) lines.push(`Serviceaftale: ${[...new Set(sa)].join(', ')}`);
    }

    // Linjer adskilles med \n – drawStamp tegner én linje pr. række
    return { text: lines.join('\n'), farve };
}

// --------------------------------------------------
// PDF
// --------------------------------------------------
const MARGIN = 18;
const PAD = 4;
const CM = 28.3465;               // 1 cm i PDF-punkter

// Placering: øverst til højre, flyttet ned og til venstre.
// Kan overstyres pr. kald med offsetDownCm / offsetLeftCm i body.
const DEFAULT_DOWN_CM = 7;
const DEFAULT_LEFT_CM = 1;

function safeText(font, text) {
    return Array.from(String(text || ''))
        .map(ch => { if (ch === '\n') return ch; try { font.encodeText(ch); return ch; } catch { return '?'; } })
        .join('')
        .replace(/\r/g, '')
        .replace(/\t/g, ' ')
        .split('\n').map(l => l.trim()).filter(Boolean).join('\n');
}

function hexToRgb(hex) {
    const n = parseInt(String(hex).slice(1), 16);
    return { r: ((n >> 16) & 255) / 255, g: ((n >> 8) & 255) / 255, b: (n & 255) / 255 };
}

// Sort eller hvid tekst afhængigt af baggrundens lysstyrke (som i kundelisten)
function textOn(c) {
    return (0.299 * c.r + 0.587 * c.g + 0.114 * c.b) > 0.6 ? rgb(0.067, 0.094, 0.153) : rgb(1, 1, 1);
}

function drawStamp(page, font, text, offset, farve) {
    const { width, height } = page.getSize();
    const maxW = width - MARGIN * 2 - PAD * 2;
    let lines = String(text).split('\n').filter(Boolean);
    const widest = s => Math.max(...lines.map(l => font.widthOfTextAtSize(l, s)));

    // Mindre skrift ved lang tekst (10 → 7 pt), derefter afkortning pr. linje
    let size = 10;
    while (size > 7 && widest(size) > maxW) size -= 0.5;
    lines = lines.map(l => {
        let t = l;
        while (t.length > 4 && font.widthOfTextAtSize(t, size) > maxW) t = t.slice(0, -2);
        if (t !== l) t = t.slice(0, -1) + '…';
        try { font.encodeText(t); } catch { t = t.replace('…', '...'); }
        return t;
    });

    const lineH = size * 1.25;
    const boxW = widest(size) + PAD * 2;
    const boxH = lineH * (lines.length - 1) + size + PAD * 2;
    const downPt = (offset?.downCm ?? DEFAULT_DOWN_CM) * CM;
    const leftPt = (offset?.leftCm ?? DEFAULT_LEFT_CM) * CM;
    const x = Math.max(MARGIN, width - MARGIN - boxW - leftPt);
    const y = Math.max(MARGIN, height - MARGIN - boxH - downPt);

    // Med kontraktfarve: farvet baggrund som i kundelisten. Ellers hvid med rød kant.
    let bg = rgb(1, 1, 1), border = rgb(0.75, 0, 0), fg = rgb(0.75, 0, 0);
    if (farve && HEX.test(farve)) {
        const c = hexToRgb(farve);
        bg = rgb(c.r, c.g, c.b);
        border = rgb(c.r * 0.7, c.g * 0.7, c.b * 0.7);
        fg = textOn(c);
    }

    page.drawRectangle({ x, y, width: boxW, height: boxH, color: bg, borderColor: border, borderWidth: 1 });
    // Øverste linje først
    lines.forEach((t, i) => {
        const ty = y + boxH - PAD - size + 1 - i * lineH;
        page.drawText(t, { x: x + PAD, y: ty, size, font, color: fg });
    });
}

// --------------------------------------------------
// Note-feltet: find "Notes"/"Noter" og teksten under det ud fra tekstens
// placering på siden, og tegn en rød ramme om det, hvis der står noget.
// --------------------------------------------------
const norm = s => String(s || '').replace(/\s+/g, ' ').trim().toLowerCase();

const NOTE_HEADINGS = ['notes', 'noter'];
const STOP_HEADINGS = [
    'customer', 'kunde', 'customer name', 'kundenavn', 'customer contact', 'kundekontakt',
    'product', 'produkt', 'parts used', 'brugte dele', 'parts returned', 'dele returneres',
    'labour and expenses', 'labour and expense', 'arbejdskraft og udgifter',
    'signature name', 'signature date', 'unable to sign', 'unwilling to sign'
];

function isStop(str) {
    const n = norm(str);
    return STOP_HEADINGS.includes(n)
        || /^service order:/.test(n)
        || /^\(utc/.test(n)
        || /^[a-zæøå.\- ]+a\/s$/.test(n);
}

// Tekststykker med placering pr. side: [{ str, x, y, w, h }]
async function textItemsPerPage(buffer) {
    const pages = [];
    let counter = 0;
    await pdfParse(buffer, {
        pagerender: async pageData => {
            const idx = Number.isInteger(pageData.pageIndex) ? pageData.pageIndex : counter;
            counter++;
            const tc = await pageData.getTextContent();
            pages[idx] = tc.items
                .filter(it => String(it.str || '').trim())
                .map(it => {
                    const t = it.transform || [1, 0, 0, 1, 0, 0];
                    const h = Math.abs(it.height || t[3] || 8) || 8;
                    return { str: it.str, x: t[4], y: t[5], w: it.width || 0, h };
                });
            return '';
        }
    });
    return pages;
}

function findNoteBox(items) {
    if (!items?.length) return null;
    const head = items.find(i => NOTE_HEADINGS.includes(norm(i.str)));
    if (!head) return null;

    // Alt under overskriften, øverst først
    const below = items
        .filter(i => i !== head && i.y < head.y - 1)
        .sort((a, b) => b.y - a.y);

    const content = [];
    let lastY = head.y;
    for (const it of below) {
        if (isStop(it.str)) break;
        // Stort lodret spring = feltet er slut
        if (lastY - it.y > Math.max(40, it.h * 3.5)) break;
        content.push(it);
        lastY = it.y;
    }
    if (!content.length) return null;

    const all = [head, ...content];
    const xMin = Math.min(...all.map(i => i.x));
    const xMax = Math.max(...all.map(i => i.x + i.w));
    const yTop = Math.max(...all.map(i => i.y + i.h));
    const yBot = Math.min(...content.map(i => i.y)) - 2;
    return { x: xMin, y: yBot, w: Math.max(20, xMax - xMin), h: yTop - yBot, linjer: content.length };
}

function drawNoteBox(page, box) {
    const P = 5;
    page.drawRectangle({
        x: box.x - P, y: box.y - P, width: box.w + P * 2, height: box.h + P * 2,
        borderColor: rgb(0.86, 0, 0), borderWidth: 2
    });
}

// --------------------------------------------------
// Azure Function
// --------------------------------------------------
app.http('stampIfsReport', {
    methods: ['POST'],
    authLevel: 'function',
    handler: async (req, context) => {
        try {
            const body = await req.json();
            if (!body?.pdfBase64) {
                return { status: 400, jsonBody: { ok: false, error: 'pdfBase64 mangler' } };
            }

            const pdfDoc = await PDFDocument.load(Buffer.from(body.pdfBase64, 'base64'), { ignoreEncryption: true });
            const font = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
            const pdfPages = pdfDoc.getPages();

            // Tekst pr. side
            const perPage = new Map();
            let opslag = null;

            if (Array.isArray(body.stamps)) {
                for (const s of body.stamps) {
                    const n = parseInt(s?.page, 10);
                    const t = String(s?.text || '').trim();
                    if (n >= 1 && n <= pdfPages.length && t) perPage.set(n, { text: t, farve: s?.farve || null });
                }
            } else {
                const pages = (Array.isArray(body.pages) ? body.pages : [])
                    .map(p => ({
                        page: parseInt(p?.page, 10),
                        serienummer: p?.serienummer ? String(p.serienummer).trim() : '',
                        kundenr: p?.kundenr ? String(p.kundenr).trim() : ''
                    }))
                    .filter(p => p.page >= 1 && p.page <= pdfPages.length);

                try {
                    opslag = await lookup(body.kundenr, pages);
                } catch (e) {
                    // Opslag fejlede – gem PDF'en ustemplet frem for at stoppe flowet
                    context.error('Opslag i Kundeliste fejlede:', e);
                    opslag = { kundenr: null, kontrakter: {}, serviceaftaler: [], fejl: e.message };
                }

                if (!opslag.fejl) {
                    for (const p of pages) perPage.set(p.page, buildStamp(opslag, p.serienummer));
                }
            }

            const defaultText = body.defaultText ? String(body.defaultText) : null;
            const num = v => (v === undefined || v === null || v === '' || !Number.isFinite(Number(v))) ? undefined : Number(v);
            const offset = { downCm: num(body.offsetDownCm), leftCm: num(body.offsetLeftCm) };
            const stampedPages = [];
            pdfPages.forEach((page, i) => {
                const n = i + 1;
                const st = perPage.get(n) || (defaultText ? { text: defaultText, farve: null } : null);
                const text = safeText(font, st?.text || '');
                if (!text) return;
                drawStamp(page, font, text, offset, st.farve);
                stampedPages.push(n);
            });

            // Rød ramme om udfyldte note-felter (slås fra med "markNotes": false)
            const noter = {};
            if (body.markNotes !== false) {
                try {
                    const itemsPerPage = await textItemsPerPage(Buffer.from(body.pdfBase64, 'base64'));
                    pdfPages.forEach((page, i) => {
                        const box = findNoteBox(itemsPerPage[i]);
                        if (box) {
                            drawNoteBox(page, box);
                            noter[i + 1] = box.linjer;
                        }
                    });
                } catch (e) {
                    context.error('Note-markering fejlede:', e);
                    noter.fejl = e.message;
                }
            }

            const changed = stampedPages.length || Object.keys(noter).some(k => k !== 'fejl');
            const out = changed ? await pdfDoc.save() : null;

            return {
                status: 200,
                jsonBody: {
                    ok: true,
                    pageCount: pdfPages.length,
                    stampedPages,
                    tekster: Object.fromEntries([...perPage].map(([k, v]) => [k, v.text])),
                    farver: Object.fromEntries([...perPage].map(([k, v]) => [k, v.farve])),
                    noter,
                    opslag,
                    pdfBase64: out ? Buffer.from(out).toString('base64') : body.pdfBase64
                }
            };
        } catch (err) {
            context.error('Fejl i stampIfsReport:', err);
            return { status: 500, jsonBody: { ok: false, error: err.message } };
        }
    }
});
