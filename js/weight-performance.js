
'use strict';

const JSZip = window.JSZip;

const $ = id => document.getElementById('weight-' + id);

/* =========================================
   BRANCHES AND REGIONS
========================================= */

const groups = [
    'AMD,BRC,DEL,LUD,GDM,JAI,JOD,NORTH',
    'KOL I,VTZ,KOL II,EAST',
    'MUM,PNQ,HYD,WEST',
    'BLR,MAA,CJB,TUT,COK,SOUTH'
].map(s => s.split(','));

/* All rows retained for INDIA report */

const names = [...groups.flat(), 'INDIA'];

const totals = new Set([
    'NORTH',
    'EAST',
    'WEST',
    'SOUTH',
    'INDIA'
]);

/* Only individual branches and INDIA exported */

const exportNames = names.filter(
    n => !totals.has(n) || n === 'INDIA'
);

/* =========================================
   NUMBER FORMATTING
========================================= */

const norm = v => String(v ?? '')
    .toUpperCase()
    .replace(/[^A-Z0-9%]/g, '');

const money = v => v === 0
    ? '-'
    : new Intl.NumberFormat('en-IN', {
        maximumFractionDigits: 0
    }).format(v);

const pct = v => new Intl.NumberFormat('en-IN', {
    style: 'percent',
    maximumFractionDigits: 0
}).format(v);

/* Missing weight is optional */

const weightFmt = v => v == null
    ? '-'
    : new Intl.NumberFormat('en-IN', {
        maximumFractionDigits: 3
    }).format(v);

let outputs = [];
let data;

/* =========================================
   EXCEL WORKBOOK READER
========================================= */

const xml = s => new DOMParser()
    .parseFromString(s, 'application/xml');

const tags = (d, n) => Array.from(
    d.getElementsByTagNameNS('*', n)
);

const val = (d, n) =>
    tags(d, n)[0]?.textContent ?? '';

async function readWorkbook(file) {

    if (!JSZip) {
        throw Error('JSZip library could not be loaded.');
    }

    const z = await JSZip.loadAsync(
        await file.arrayBuffer()
    );

    const get = async p => {

        const entry = z.file(p);

        if (!entry) {
            throw Error(
                'Missing workbook component: ' + p
            );
        }

        return xml(await entry.async('string'));

    };

    const shared = z.file('xl/sharedStrings.xml')

        ? tags(
            await get('xl/sharedStrings.xml'),
            'si'
        ).map(x =>
            tags(x, 't')
                .map(t => t.textContent)
                .join('')
        )

        : [];

    const wb = await get('xl/workbook.xml');

    const rel = await get(
        'xl/_rels/workbook.xml.rels'
    );

    const paths = new Map(
        tags(rel, 'Relationship').map(x => [
            x.getAttribute('Id'),
            x.getAttribute('Target')
        ])
    );

    /* Dynamic Excel column identification */

    const aliases = [

        ['BRANCH', 'BRANCHNAME'],

        ['CATEGORY'],

        [
            'LAST3MONTHSAVG',
            'LAST3MONTHSAVERAGE',
            'TARGET',
            'TARGETININR'
        ],

        ['REV', 'REVENUE'],

        [
            '%ACH',
            '%ACHIEVEMENT',
            'ACHIEVEMENT'
        ],

        [
            'WGTKGS',
            'WGTKG',
            'WEIGHTKGS',
            'WEIGHTKG',
            'WGT',
            'WEIGHT',
            'KGS',
            'KG',
            'WEIGHTINKGS',
            'WGTINKGS',
            'WEIGHTINKG',
            'TOTALWEIGHT',
            'TOTALWGTKGS'
        ]

    ];

    for (const sh of tags(wb, 'sheet')) {

        let path = paths.get(
            sh.getAttribute('r:id')
        );

        if (!path) continue;

        path = path.startsWith('/')
            ? path.slice(1)
            : 'xl/' + path;

        const doc = await get(path);

        const rows = [];

        for (const row of tags(doc, 'row')) {

            const a = [];

            for (const c of tags(row, 'c')) {

                let col = 0;

                const address = c.getAttribute('r');

                const match = address?.match(/^[A-Z]+/);

                if (!match) continue;

                for (const ch of match[0]) {

                    col = col * 26 +
                        ch.charCodeAt(0) - 64;

                }

                let v = val(c, 'v');

                const t = c.getAttribute('t');

                if (t === 's') {

                    v = shared[Number(v)];

                } else if (t === 'inlineStr') {

                    v = tags(c, 't')
                        .map(x => x.textContent)
                        .join('');

                } else if (t === 'e') {

                    v = '#EXCEL_ERROR';

                } else if (
                    v !== '' &&
                    t !== 'str'
                ) {

                    v = Number(v);

                } else if (
                    tags(c, 'f').length &&
                    v === ''
                ) {

                    v = '#UNCACHED_FORMULA';

                }

                a[col - 1] = v;

            }

            rows[
                Number(row.getAttribute('r')) - 1
            ] = a;

        }

        /* Find required header row */

        for (
            let h = 0;
            h < Math.min(50, rows.length);
            h++
        ) {

            const a = rows[h] || [];

            const ix = aliases.map(list =>
                a.findIndex(v =>
                    list.includes(norm(v))
                )
            );

            if (ix.some(i => i < 0)) continue;

            let period = '';

            for (
                let i = h - 1;
                i >= 0 && !period;
                i--
            ) {

                period = String(
                    rows[i]?.[ix[0]] ??
                    rows[i]?.find(
                        v => typeof v === 'string'
                    ) ??
                    ''
                ).trim();

            }

            if (!period) {
                throw Error('Report period missing.');
            }

            if (!/^AIR MIS\s*-/i.test(period)) {

                period = 'AIR MIS - ' + period;

            }

            const map = new Map();

            /* Standard number reader */

            const num = (v, percent = false) => {

                if (
                    v == null ||
                    v === '' ||
                    v === '-'
                ) {

                    if (percent) {

                        throw Error(
                            'Missing achievement.'
                        );

                    }

                    return 0;

                }

                const s = String(v)
                    .trim()
                    .replace(/,/g, '');

                const n = s.endsWith('%')

                    ? Number(s.slice(0, -1)) / 100

                    : Number(s);

                if (!Number.isFinite(n)) {

                    throw Error(
                        'Invalid or uncached Excel value: ' + v
                    );

                }

                return n;

            };

            /* Optional weight reader */

            const readWeight = v => {

                if (v == null) {
                    return null;
                }

                const s = String(v).trim();

                if (
                    s === '' ||
                    s === '-' ||
                    s === '–' ||
                    s === '—'
                ) {

                    return null;

                }

                return num(v);

            };

            /* Read all branch and regional rows */

            for (const r of rows.slice(h + 1)) {

                if (!r) continue;

                const k = norm(r[ix[0]]);

                if (!k) continue;

                if (map.has(k)) {

                    throw Error(
                        'Duplicate branch: ' + r[ix[0]]
                    );

                }

                map.set(k, r);

            }

            /*
             * Regional rows are still required
             * because INDIA includes their summaries.
             */

            const missing = names.filter(
                n => !map.has(norm(n))
            );

            if (missing.length) {

                throw Error(
                    'Missing rows: ' +
                    missing.join(', ')
                );

            }

            return {

                period,

                rows: Object.fromEntries(

                    names.map(n => {

                        const r = map.get(norm(n));

                        return [

                            n,

                            {

                                name: n,

                                category: String(
                                    r[ix[1]] ?? ''
                                ),

                                target: num(r[ix[2]]),

                                revenue: num(r[ix[3]]),

                                ach: num(r[ix[4]], true),

                                weight: readWeight(
                                    r[ix[5]]
                                )

                            }

                        ];

                    })

                )

            };

        }

    }

    throw Error(
        'Required headers not found, including Wgt./Kgs. ' +
        'Check the workbook header names.'
    );

}

/* =========================================
   ORIGINAL IMAGE ASSETS
========================================= */

const load = src => new Promise((res, rej) => {

    const i = new Image();

    i.onload = () => res(i);

    i.onerror = () => rej(
        Error('Missing asset: ' + src)
    );

    i.src = src;

});

/* =========================================
   REPORT COLOURS
========================================= */

const navy = '#181d3d';

const lightGreen = '#C6EFCE';

const darkGreen = '#006100';

const regionYellow = '#FFE699';

const indiaBlue = '#B1C4E2';

/* =========================================
   HIGH RESOLUTION CANVAS
========================================= */

function canvas(w, h) {

    const c = document.createElement('canvas');

    c.width = w * 2;

    c.height = h * 2;

    const x = c.getContext('2d');

    x.scale(2, 2);

    return [c, x];

}

/* =========================================
   TEXT RENDERER
========================================= */

function text(
    x,
    t,
    l,
    y,
    w,
    h,
    size,
    bold,
    align = 'center',
    color = '#fff'
) {

    t = String(t ?? '');

    x.fillStyle = color;

    x.font =
        (bold ? 'bold ' : '') +
        size +
        'px Arial';

    while (
        x.measureText(t).width > w - 16 &&
        size > 12
    ) {

        x.font =
            (bold ? 'bold ' : '') +
            (--size) +
            'px Arial';

    }

    x.textAlign = align;

    x.textBaseline = 'middle';

    x.fillText(

        t,

        align === 'left'

            ? l + 10

            : align === 'right'

                ? l + w - 10

                : l + w / 2,

        y + h / 2

    );

}

/* =========================================
   TABLE CELL RENDERER
========================================= */

function cell(
    x,
    t,
    l,
    y,
    w,
    h,
    bg,
    fg,
    size,
    bold,
    align = 'center',
    border = '#fff'
) {

    x.fillStyle = bg;

    x.fillRect(l, y, w, h);

    x.strokeStyle = border;

    x.lineWidth = 1.4;

    x.strokeRect(

        l + .7,

        y + .7,

        w - 1.4,

        h - 1.4

    );

    text(

        x,

        t,

        l,

        y,

        w,

        h,

        size,

        bold,

        align,

        fg

    );

}

/* =========================================
   INDIVIDUAL BRANCH IMAGE
========================================= */

function branch(d, period, img) {

    const [c, x] = canvas(1536, 1600);

    x.drawImage(
        img,
        0,
        0,
        1536,
        1600
    );

    x.save();

    x.shadowColor = navy;

    x.shadowOffsetX = 4;

    x.shadowOffsetY = 4;

    text(

        x,

        d.name + ' - Performance',

        680,

        545,

        835,

        92,

        74,

        true,

        'right'

    );

    x.restore();

    cell(

        x,

        period,

        595,

        648,

        913,

        120,

        navy,

        '#fff',

        60,

        true

    );

    /* Weight immediately after revenue */

    const labels = [

        'Branch',

        'Target in INR',

        'Rev.',

        'Wgt./Kgs.',

        '% Achievement'

    ];

    const values = [

        d.name,

        money(d.target),

        money(d.revenue),

        weightFmt(d.weight),

        pct(d.ach)

    ];

    for (let i = 0; i < labels.length; i++) {

        const y = 770 + i * 92;

        cell(

            x,

            labels[i],

            595,

            y,

            444,

            92,

            navy,

            '#fff',

            54,

            true,

            'left'

        );

        cell(

            x,

            values[i],

            1039,

            y,

            469,

            92,

            navy,

            '#fff',

            54,

            false,

            'right'

        );

    }

    return c;

}

/* =========================================
   FINAL INDIA REPORT
========================================= */

function report(
    list,
    period,
    header,
    footer
) {

    const w = 1024;

    const h =
        294 +
        42 +
        42 +
        list.length * 45 +
        45 +
        135;

    const [c, x] = canvas(w, h);

    x.drawImage(
        header,
        0,
        0,
        w,
        294
    );

    cell(

        x,

        period,

        0,

        294,

        w,

        42,

        navy,

        '#fff',

        26,

        true

    );

    /* Six columns — total width 1024 */

    const widths = [

        110,

        105,

        245,

        185,

        180,

        199

    ];

    const heads = [

        'Branch',

        'Category',

        'Last 3 months Avg',

        'Rev.',

        'Wgt./Kgs.',

        '% Ach'

    ];

    let l = 0;

    heads.forEach((v, i) => {

        cell(

            x,

            v,

            l,

            336,

            widths[i],

            42,

            navy,

            '#fff',

            25,

            true

        );

        l += widths[i];

    });

    let y = 378;

    for (const d of list) {

        l = 0;

        const total = totals.has(d.name);

        /*
         * FINAL HIGHLIGHTING RULE
         *
         * Only individual branches
         * achieving 100% or above.
         *
         * NORTH, EAST, WEST, SOUTH
         * and INDIA are excluded.
         */

        const highlightGreen =

            !total && d.ach >= 1;

        let bg = '#FFFFFF';

        let fg = navy;

        if (d.name === 'INDIA') {

            bg = indiaBlue;

        } else if (total) {

            bg = regionYellow;

        } else if (highlightGreen) {

            bg = lightGreen;

            fg = darkGreen;

        }

        const values = [

            d.name,

            d.category,

            money(d.target),

            money(d.revenue),

            weightFmt(d.weight),

            pct(d.ach)

        ];

        values.forEach((v, i) => {

            cell(

                x,

                v,

                l,

                y,

                widths[i],

                45,

                bg,

                fg,

                25,

                total || highlightGreen,

                i >= 2 && i <= 4

                    ? 'right'

                    : 'center',

                navy

            );

            l += widths[i];

        });

        y += 45;

    }

    x.fillStyle = navy;

    x.fillRect(
        0,
        y,
        w,
        45
    );

    x.drawImage(

        footer,

        0,

        y + 45,

        w,

        135

    );

    return c;

}

/* =========================================
   PNG EXPORT
========================================= */

const blob = c => new Promise((res, rej) => {

    c.toBlob(

        b => b

            ? res(b)

            : rej(Error('PNG export failed')),

        'image/png'

    );

});

function download(b, n) {

    const a = document.createElement('a');

    const url = URL.createObjectURL(b);

    a.href = url;

    a.download = n;

    a.click();

    setTimeout(

        () => URL.revokeObjectURL(url),

        30000

    );

}

/* =========================================
   CLEAR PREVIOUS WEIGHT REPORTS
========================================= */

function clear() {

    outputs.forEach(o =>

        URL.revokeObjectURL(o.url)

    );

    outputs = [];

    $('gallery').replaceChildren();

    $('stats').replaceChildren();

    $('zip').disabled = true;

    $('empty').hidden = false;

    $('progress').value = 0;

}

/* =========================================
   WEIGHT REPORT PREVIEW GALLERY
========================================= */

function render() {

    $('empty').hidden = outputs.length > 0;

    const g = $('gallery');

    g.replaceChildren();

    const filtered = outputs.filter(o =>

        $('filter').value === 'all' ||

        o.type === $('filter').value

    );

    for (const o of filtered) {

        const a = document.createElement('article');

        a.className = 'report';

        const i = document.createElement('img');

        i.src = o.url;

        i.alt = o.name + ' weight report';

        i.loading = 'lazy';

        const h = document.createElement('h3');

        h.textContent = o.name;

        const b = document.createElement('button');

        b.textContent = 'Download PNG';

        b.onclick = () => download(

            o.blob,

            o.name + '_Weight.png'

        );

        a.append(i, h, b);

        g.append(a);

    }

}

/* =========================================
   INITIALIZE INDEPENDENT WORKSPACE
========================================= */

function initialize() {

    const required = [

        'file',

        'filename',

        'generate',

        'zip',

        'status',

        'progress',

        'stats',

        'filter',

        'empty',

        'gallery'

    ];

    const missing = required.filter(
        id => !$(id)
    );

    if (missing.length) {

        console.error(

            'Weight Performance elements missing:',

            missing

        );

        return;

    }

    /* Excel file selection */

    $('file').onchange = () => {

        clear();

        $('generate').disabled =

            !$('file').files.length;

        $('filename').textContent =

            $('file').files[0]?.name ||

            'Choose AIR MIS workbook';

        $('status').textContent =

            $('file').files.length

                ? 'Ready to generate weight reports.'

                : 'Select your AIR MIS workbook.';

    };

    $('filter').onchange = render;

    /* =====================================
       GENERATE ONLY 19 WEIGHT REPORTS
    ===================================== */

    $('generate').onclick = async () => {

        if (!$('file').files.length) return;

        clear();

        $('generate').disabled = true;

        $('file').disabled = true;

        $('progress').max = exportNames.length;

        try {

            $('status').textContent =

                'Reading Excel workbook...';

            data = await readWorkbook(

                $('file').files[0]

            );

            const [bg, head, foot] = await Promise.all(

                ['branch', 'header', 'footer'].map(

                    n => load('assets/' + n + '.png')

                )

            );

            /*
             * Generate individual branches
             * and INDIA only.
             */

            for (const n of exportNames) {

                $('status').textContent =

                    'Generating ' + n + '...';

                await new Promise(

                    r => setTimeout(r, 0)

                );

                const type = n === 'INDIA'

                    ? 'india'

                    : 'branch';

                let c;

                if (type === 'branch') {

                    c = branch(

                        data.rows[n],

                        data.period,

                        bg

                    );

                } else {

                    /*
                     * INDIA includes all branches
                     * and regional summary rows.
                     */

                    c = report(

                        names.map(k => data.rows[k]),

                        data.period,

                        head,

                        foot

                    );

                }

                const b = await blob(c);

                outputs.push({

                    name: n,

                    type,

                    blob: b,

                    url: URL.createObjectURL(b)

                });

                c.width = c.height = 1;

                $('progress').value = outputs.length;

            }

            render();

            /* Dynamic summary cards */

            const stats = [

                [

                    'Reports',

                    outputs.length

                ],

                [

                    'India target',

                    money(data.rows.INDIA.target)

                ],

                [

                    'India revenue',

                    money(data.rows.INDIA.revenue)

                ],

                [

                    'India weight (kg)',

                    weightFmt(data.rows.INDIA.weight)

                ],

                [

                    'Achievement',

                    pct(data.rows.INDIA.ach)

                ]

            ];

            for (const [label, value] of stats) {

                const d = document.createElement('div');

                d.className = 'stat';

                const s = document.createElement('strong');

                s.textContent = value;

                d.append(label, s);

                $('stats').append(d);

            }

            $('status').textContent =

                data.period +

                ' · ' +

                outputs.length +

                ' weight reports ready';

            $('zip').disabled = false;

        } catch (e) {

            clear();

            $('status').textContent = e.message;

            console.error(e);

        } finally {

            $('generate').disabled =

                !$('file').files.length;

            $('file').disabled = false;

        }

    };

    /* =====================================
       INDEPENDENT ZIP DOWNLOAD
    ===================================== */

    $('zip').onclick = async () => {

        const b = $('zip');

        b.disabled = true;

        try {

            const z = new JSZip();

            for (const o of outputs) {

                z.file(

                    o.name + '_Weight.png',

                    o.blob

                );

            }

            download(

                await z.generateAsync({

                    type: 'blob'

                }),

                'SwiftCargo_Weight_Performance.zip'

            );

        } catch (e) {

            $('status').textContent = e.message;

        } finally {

            b.disabled = false;

        }

    };

}

/* =========================================
   SAFE STARTUP
========================================= */

if (document.readyState === 'loading') {

    document.addEventListener(

        'DOMContentLoaded',

        initialize,

        { once: true }

    );

} else {

    initialize();

}
