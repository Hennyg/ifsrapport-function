const { app } = require('@azure/functions');
const { PDFDocument, StandardFonts, rgb } = require('pdf-lib');

// ==================================================
// stampIfsReport
// Slår kontrakt (pr. maskine) og aktive serviceaftaler (pr. kunde) op i
// Kundeliste-miljøet i Dataverse og skriver dem øverst til højre på hver
// besøgsside i PDF'en.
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
// Svar: { ok, pdfBase64, pageCount, stampedPages, opslag: { kundenr, kontrakter, serviceaftaler, fejl } }
//
// App settings (samme værdier som HerrupPortal):
//   KL_DV_URL, DV_TENANT_ID, DV_CLIENT_ID, DV_CLIENT_SECRET
// ==================================================

const T = {
    produkt:     'cr1eb_lch_kundeprodukts',
    aftale:      'cr1eb_lch_serviceaftalers',
    aftaletekst: 'cr1eb_lch_serviceaftaler_aftalerteksts',
    aftaletekstId: 'cr1eb_lch_serviceaftaler_aftalertekstid',
    vareopslag:  '_cr1eb_lch_vareopslag_value'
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

// --------------------------------------------------
// Opslag
// --------------------------------------------------
async function lookup(kundenr, pages) {
    const res = { kundenr: null, kontrakter: {}, serviceaftaler: [], fejl: null };

    // 1. Maskinkontrakter ud fra serienumre
    const serials = pages.map(p => p.serienummer).filter(Boolean);
    const allVariants = serials.flatMap(serialVariants);
    let produkter = [];
    if (allVariants.length) {
        produkter = await dvGetIn(
            T.produkt,
            'cr1eb_lch_serienr,cr1eb_lch_kontrakt,cr1eb_lch_kundenr,cr1eb_lch_aktiv',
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
    }

    // 2. Kundenummer: fra PDF'en, ellers fra produktet
    const candidates = [
        ...kundenrVariants(kundenr),
        ...pages.flatMap(p => kundenrVariants(p.kundenr)),
        ...produkter.map(p => String(p.cr1eb_lch_kundenr || '').trim())
    ].filter(Boolean);

    // 3. Aktive serviceaftaler
    if (candidates.length) {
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

function buildText(opslag, serienummer) {
    const parts = [];
    const k = serienummer ? opslag.kontrakter[serienummer] : '';
    if (k) parts.push(`Kontrakt: ${k}`);

    const sa = opslag.serviceaftaler
        .map(a => {
            const navn = a.servicetype || a.varenr;
            if (!navn) return '';
            return a.enddato ? `${navn} (til ${dk(a.enddato)})` : navn;
        })
        .filter(Boolean);
    if (sa.length) parts.push(`Serviceaftale: ${[...new Set(sa)].join(', ')}`);

    return parts.length ? parts.join(' | ') : 'Ingen kontrakt / serviceaftale';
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
        .map(ch => { try { font.encodeText(ch); return ch; } catch { return '?'; } })
        .join('')
        .replace(/[\r\n\t]+/g, ' ')
        .trim();
}

function drawStamp(page, font, text, offset) {
    const { width, height } = page.getSize();
    const maxW = width - MARGIN * 2 - PAD * 2;

    // Mindre skrift ved lang tekst (10 → 7 pt), derefter afkortning
    let size = 10;
    while (size > 7 && font.widthOfTextAtSize(text, size) > maxW) size -= 0.5;
    let t = text;
    while (t.length > 4 && font.widthOfTextAtSize(t, size) > maxW) t = t.slice(0, -2);
    if (t !== text) t = t.slice(0, -1) + '…';
    try { font.encodeText(t); } catch { t = t.replace('…', '...'); }

    const boxW = font.widthOfTextAtSize(t, size) + PAD * 2;
    const boxH = size + PAD * 2;
    const downPt = (offset?.downCm ?? DEFAULT_DOWN_CM) * CM;
    const leftPt = (offset?.leftCm ?? DEFAULT_LEFT_CM) * CM;
    const x = Math.max(MARGIN, width - MARGIN - boxW - leftPt);
    const y = Math.max(MARGIN, height - MARGIN - boxH - downPt);

    page.drawRectangle({
        x, y, width: boxW, height: boxH,
        color: rgb(1, 1, 1), borderColor: rgb(0.75, 0, 0), borderWidth: 1, opacity: 0.9
    });
    page.drawText(t, { x: x + PAD, y: y + PAD + 1, size, font, color: rgb(0.75, 0, 0) });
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
                    if (n >= 1 && n <= pdfPages.length && t) perPage.set(n, t);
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
                    for (const p of pages) perPage.set(p.page, buildText(opslag, p.serienummer));
                }
            }

            const defaultText = body.defaultText ? String(body.defaultText) : null;
            const num = v => (v === undefined || v === null || v === '' || !Number.isFinite(Number(v))) ? undefined : Number(v);
            const offset = { downCm: num(body.offsetDownCm), leftCm: num(body.offsetLeftCm) };
            const stampedPages = [];
            pdfPages.forEach((page, i) => {
                const n = i + 1;
                const text = safeText(font, perPage.get(n) || defaultText || '');
                if (!text) return;
                drawStamp(page, font, text, offset);
                stampedPages.push(n);
            });

            const out = stampedPages.length ? await pdfDoc.save() : null;

            return {
                status: 200,
                jsonBody: {
                    ok: true,
                    pageCount: pdfPages.length,
                    stampedPages,
                    tekster: Object.fromEntries(perPage),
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
