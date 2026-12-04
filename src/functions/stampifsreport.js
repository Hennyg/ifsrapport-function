const { app } = require('@azure/functions');
const { PDFDocument, StandardFonts, rgb } = require('pdf-lib');

// --------------------------------------------------
// stampIfsReport
// Skriver en tekstlinje på udvalgte sider i en PDF.
//
// Body:
// {
//   "pdfBase64": "...",
//   "stamps": [ { "page": 1, "text": "Serviceaftale: Premium" }, ... ],
//   "defaultText": "Serviceaftale: ukendt"   // valgfri – bruges på sider uden eget stamp
// }
// page er 1-baseret (samme som pageNumber fra parseIfsReport).
//
// Svar: { ok: true, pdfBase64, stampedPages: [1,2] }
// --------------------------------------------------

const FONT_SIZE = 10;
const MARGIN = 18;
const PAD = 4;

// Standardfonten (WinAnsi) kan ikke tegne alle tegn – erstat dem der ikke kan kodes.
function safeText(font, text) {
    return Array.from(String(text || ''))
        .map(ch => {
            try { font.encodeText(ch); return ch; } catch { return '?'; }
        })
        .join('')
        .replace(/[\r\n\t]+/g, ' ')
        .trim();
}

function drawStamp(page, font, text) {
    const { width, height } = page.getSize();
    const textWidth = font.widthOfTextAtSize(text, FONT_SIZE);
    const boxW = textWidth + PAD * 2;
    const boxH = FONT_SIZE + PAD * 2;

    // Øverst til højre
    const x = Math.max(MARGIN, width - MARGIN - boxW);
    const y = height - MARGIN - boxH;

    page.drawRectangle({
        x, y, width: boxW, height: boxH,
        color: rgb(1, 1, 1),
        borderColor: rgb(0.75, 0, 0),
        borderWidth: 1,
        opacity: 0.9
    });
    page.drawText(text, {
        x: x + PAD,
        y: y + PAD + 1,
        size: FONT_SIZE,
        font,
        color: rgb(0.75, 0, 0)
    });
}

app.http('stampIfsReport', {
    methods: ['POST'],
    authLevel: 'function',
    handler: async (req, context) => {
        try {
            const body = await req.json();

            if (!body?.pdfBase64) {
                return { status: 400, jsonBody: { ok: false, error: 'pdfBase64 mangler' } };
            }

            const stamps = Array.isArray(body.stamps) ? body.stamps : [];
            const defaultText = body.defaultText ? String(body.defaultText) : null;

            const pdfDoc = await PDFDocument.load(Buffer.from(body.pdfBase64, 'base64'), {
                ignoreEncryption: true
            });
            const font = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
            const pages = pdfDoc.getPages();

            // Saml tekster pr. side (flere stamps på samme side samles med " | ")
            const perPage = new Map();
            for (const s of stamps) {
                const n = parseInt(s?.page, 10);
                const t = s?.text ? String(s.text).trim() : '';
                if (!n || n < 1 || n > pages.length || !t) continue;
                const list = perPage.get(n) || [];
                if (!list.includes(t)) list.push(t);
                perPage.set(n, list);
            }

            const stampedPages = [];
            pages.forEach((page, i) => {
                const n = i + 1;
                const raw = perPage.has(n) ? perPage.get(n).join(' | ') : defaultText;
                if (!raw) return;
                const text = safeText(font, raw);
                if (!text) return;
                drawStamp(page, font, text);
                stampedPages.push(n);
            });

            const out = await pdfDoc.save();

            return {
                status: 200,
                jsonBody: {
                    ok: true,
                    pageCount: pages.length,
                    stampedPages,
                    pdfBase64: Buffer.from(out).toString('base64')
                }
            };
        } catch (err) {
            context.error('Fejl i stampIfsReport:', err);
            return { status: 500, jsonBody: { ok: false, error: err.message } };
        }
    }
});
