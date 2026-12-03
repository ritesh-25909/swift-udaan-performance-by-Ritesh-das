
'use strict';

/* =========================================================
   SWIFT UDAAN PERFORMANCE IMAGE GENERATOR
   SHARED REPORT ENGINE
========================================================= */

const VERSION = '2026.12.03.4';

/* =========================================================
   01. BRANCH AND REGIONAL CONFIGURATION
========================================================= */

const GROUPS = [
    ['AMD', 'BRC', 'DEL', 'LUD', 'GDM', 'JAI', 'JOD', 'NORTH'],
    ['KOL I', 'VTZ', 'KOL II', 'EAST'],
    ['MUM', 'PNQ', 'HYD', 'WEST'],
    ['BLR', 'MAA', 'CJB', 'TUT', 'COK', 'SOUTH']
];

const REGIONS = new Set([
    'NORTH',
    'EAST',
    'WEST',
    'SOUTH'
]);

const TOTALS = new Set([
    ...REGIONS,
    'INDIA'
]);

/*
 * ALL_ROWS contains every row required inside INDIA.
 *
 * Regional rows are retained for reporting purposes.
 * They are not exported as separate PNG images.
 */

const ALL_ROWS = [
    ...GROUPS.flat(),
    'INDIA'
];

/*
 * STRICT EXPORT WHITELIST
 *
 * Only these 19 images may be generated.
 */

const EXPORT_NAMES = Object.freeze([
    'AMD',
    'BRC',
    'DEL',
    'LUD',
    'GDM',
    'JAI',
    'JOD',
    'KOL I',
    'VTZ',
    'KOL II',
    'MUM',
    'PNQ',
    'HYD',
    'BLR',
    'MAA',
    'CJB',
    'TUT',
    'COK',
    'INDIA'
]);

const EXPORT_SET = new Set(EXPORT_NAMES);

const REPORT_COUNT = EXPORT_NAMES.length;

/* =========================================================
   02. REPORT COLOUR CONFIGURATION
========================================================= */

const COLORS = Object.freeze({
    navy: '#181D3D',
    white: '#FFFFFF',
    regionYellow: '#FFE699',
    indiaBlue: '#B1C4E2',
    lightGreen: '#92D050',
    darkGreenText: '#000000'
});

/* =========================================================
   03. NUMBER FORMATTING
========================================================= */

const moneyFormatter = new Intl.NumberFormat('en-IN', {
    maximumFractionDigits: 0
});

const percentFormatter = new Intl.NumberFormat('en-IN', {
    style: 'percent',
    maximumFractionDigits: 0
});

const weightFormatter = new Intl.NumberFormat('en-IN', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 0
});
function norm(value) {

    return String(value ?? '')
        .trim()
        .toUpperCase()
        .replace(/[^A-Z0-9%]/g, '');

}

function money(value) {

    if (value == null || value === 0) {
        return '-';
    }

    return moneyFormatter.format(value);

}

function pct(value) {

    return percentFormatter.format(value);

}

function weightFmt(value) {

    if (value == null || value === 0) {
        return '-';
    }

    return new Intl.NumberFormat('en-IN', {
        minimumFractionDigits: 0,
        maximumFractionDigits: 0
    }).format(value);

}

function isBlank(value) {

    if (value == null) {
        return true;
    }

    const s = String(value).trim();

    return (
        s === '' ||
        s === '-' ||
        s === '–' ||
        s === '—'
    );

}

/* =========================================================
   04. SAFE NUMERIC VALUE READER
========================================================= */

function readNumber(
    value,
    label,
    options = {}
) {

    const {
        optional = false,
        percent = false
    } = options;

    if (isBlank(value)) {

        if (optional) {
            return null;
        }

        if (percent) {

            throw new Error(
                'Missing achievement: ' + label
            );

        }

        return 0;

    }

    const s = String(value)
        .trim()
        .replace(/,/g, '');

    const n = s.endsWith('%')

        ? Number(s.slice(0, -1)) / 100

        : Number(s);

    if (!Number.isFinite(n)) {

        throw new Error(

            'Invalid Excel value for ' +

            label +

            ': ' +

            value

        );

    }

    return n;

}

/* =========================================================
   05. EXCEL XML UTILITIES
========================================================= */

function parseXML(source) {

    const doc = new DOMParser()
        .parseFromString(
            source,
            'application/xml'
        );

    if (doc.getElementsByTagName('parsererror').length) {

        throw new Error(
            'Unable to read Excel XML.'
        );

    }

    return doc;

}

function tags(doc, name) {

    return Array.from(
        doc.getElementsByTagNameNS('*', name)
    );

}

function val(doc, name) {

    return tags(doc, name)[0]?.textContent ?? '';

}

function columnIndex(address) {

    const match = String(address ?? '')
        .match(/^[A-Z]+/i);

    if (!match) {
        return -1;
    }

    let index = 0;

    for (const ch of match[0].toUpperCase()) {

        index = index * 26 +
            ch.charCodeAt(0) - 64;

    }

    return index - 1;

}

function resolveWorkbookPath(target) {

    if (!target) {
        return '';
    }

    const source = target.startsWith('/')

        ? target.slice(1)

        : 'xl/' + target;

    const parts = [];

    for (const part of source.split('/')) {

        if (part === '.' || part === '') {
            continue;
        }

        if (part === '..') {

            parts.pop();

        } else {

            parts.push(part);

        }

    }

    return parts.join('/');

}

/* =========================================================
   06. EXCEL WORKBOOK READER
========================================================= */

async function readWorkbook(
    file,
    includeWeight
) {

    const JSZip = window.JSZip;

    if (!JSZip) {

        throw new Error(
            'JSZip library could not be loaded.'
        );

    }

    const zip = await JSZip.loadAsync(
        await file.arrayBuffer()
    );

    async function getXML(path) {

        const entry = zip.file(path);

        if (!entry) {

            throw new Error(
                'Missing Excel component: ' + path
            );

        }

        return parseXML(
            await entry.async('string')
        );

    }

    /* Shared Excel strings */

    const sharedStrings = zip.file(
        'xl/sharedStrings.xml'
    )

        ? tags(

            await getXML('xl/sharedStrings.xml'),

            'si'

        ).map(node =>

            tags(node, 't')
                .map(t => t.textContent)
                .join('')

        )

        : [];

    const workbook = await getXML(
        'xl/workbook.xml'
    );

    const relationships = await getXML(
        'xl/_rels/workbook.xml.rels'
    );

    const sheetPaths = new Map(

        tags(
            relationships,
            'Relationship'
        ).map(node => [

            node.getAttribute('Id'),

            node.getAttribute('Target')

        ])

    );

    /* Supported Excel headers */

    const aliases = {

        branch: [
            'BRANCH',
            'BRANCHNAME'
        ],

        category: [
            'CATEGORY'
        ],

        target: [
            'LAST3MONTHSAVG',
            'LAST3MONTHSAVERAGE',
            'TARGET',
            'TARGETININR'
        ],

        revenue: [
            'REV',
            'REVENUE'
        ],

        achievement: [
            '%ACH',
            '%ACHIEVEMENT',
            'ACHIEVEMENT',
            'ACHIEVEMENT%',
            'ACH%'
        ],

        weight: [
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

    };

    const knownRows = new Set(
        ALL_ROWS.map(norm)
    );

    for (const sheet of tags(workbook, 'sheet')) {

        const relationshipId =

            sheet.getAttribute('r:id') ||

            sheet.getAttributeNS(

                'http://schemas.openxmlformats.org/officeDocument/2006/relationships',

                'id'

            );

        const target = sheetPaths.get(
            relationshipId
        );

        if (!target) continue;

        const path = resolveWorkbookPath(
            target
        );

        const document = await getXML(path);

        const rows = [];

        /* Read worksheet rows and cells */

        for (const row of tags(document, 'row')) {

            const values = [];

            for (const cell of tags(row, 'c')) {

                const index = columnIndex(
                    cell.getAttribute('r')
                );

                if (index < 0) continue;

                let value = val(cell, 'v');

                const type = cell.getAttribute('t');

                if (type === 's') {

                    value = sharedStrings[
                        Number(value)
                    ];

                } else if (type === 'inlineStr') {

                    value = tags(cell, 't')

                        .map(t => t.textContent)

                        .join('');

                } else if (type === 'e') {

                    value = '#EXCEL_ERROR';

                } else if (

                    tags(cell, 'f').length &&

                    value === '' &&

                    type !== 'str'

                ) {

                    value = '#UNCACHED_FORMULA';

                } else if (

                    value !== '' &&

                    type !== 'str'

                ) {

                    value = Number(value);

                }

                values[index] = value;

            }

            const rowIndex = Number(
                row.getAttribute('r')
            ) - 1;

            if (rowIndex >= 0) {

                rows[rowIndex] = values;

            }

        }

        /* Locate Excel header row */

        for (

            let h = 0;

            h < Math.min(50, rows.length);

            h++

        ) {

            const header = rows[h] || [];

            const indexes = {};

            for (

                const [key, supportedNames]

                of Object.entries(aliases)

            ) {

                indexes[key] = header.findIndex(

                    value => supportedNames.includes(
                        norm(value)
                    )

                );

            }

            const required = [

                'branch',

                'category',

                'target',

                'revenue',

                'achievement'

            ];

            if (includeWeight) {

                required.push('weight');

            }

            if (

                required.some(

                    key => indexes[key] < 0

                )

            ) {

                continue;

            }

            /* Find report period */

            let period = '';

            for (

                let i = h - 1;

                i >= 0 && !period;

                i--

            ) {

                const previous = rows[i] || [];

                const candidate =

                    previous[indexes.branch];

                if (!isBlank(candidate)) {

                    period = String(candidate).trim();

                } else {

                    period = String(

                        previous.find(

                            v =>

                                typeof v === 'string' &&

                                !isBlank(v)

                        ) ?? ''

                    ).trim();

                }

            }

            if (!period) {

                throw new Error(
                    'Report period missing.'
                );

            }

            if (!/^AIR MIS\s*-/i.test(period)) {

                period = 'AIR MIS - ' + period;

            }

            /* Map only recognized report rows */

            const rowMap = new Map();

            for (const row of rows.slice(h + 1)) {

                if (!row) continue;

                const key = norm(
                    row[indexes.branch]
                );

                if (!knownRows.has(key)) {
                    continue;
                }

                if (rowMap.has(key)) {

                    throw new Error(

                        'Duplicate branch: ' +

                        row[indexes.branch]

                    );

                }

                rowMap.set(key, row);

            }

            /* Regional summaries remain inside INDIA */

            const missing = ALL_ROWS.filter(

                name => !rowMap.has(norm(name))

            );

            if (missing.length) {

                throw new Error(

                    'Missing rows: ' +

                    missing.join(', ')

                );

            }

            const result = {};

            for (const name of ALL_ROWS) {

                const row = rowMap.get(
                    norm(name)
                );

                result[name] = {

                    name,

                    category: String(

                        row[indexes.category] ?? ''

                    ),

                    target: readNumber(

                        row[indexes.target],

                        name + ' target'

                    ),

                    revenue: readNumber(

                        row[indexes.revenue],

                        name + ' revenue'

                    ),

                    ach: readNumber(

                        row[indexes.achievement],

                        name,

                        { percent: true }

                    ),

                    weight: includeWeight

                        ? readNumber(

                            row[indexes.weight],

                            name + ' weight',

                            { optional: true }

                        )

                        : null

                };

            }

            return {

                period,

                rows: result

            };

        }

    }

    throw new Error(

        includeWeight

            ? 'Required Excel headers not found, including Wgt./Kgs.'

            : 'Required five Excel headers not found.'

    );

}

/* =========================================================
   07. ORIGINAL IMAGE ASSETS
========================================================= */

function loadImage(src) {

    return new Promise((resolve, reject) => {

        const image = new Image();

        image.onload = () => resolve(image);

        image.onerror = () => reject(

            new Error('Missing asset: ' + src)

        );

        image.src = src;

    });

}

let assetPromise = null;

function getAssets() {

    if (!assetPromise) {

        assetPromise = Promise.all([

            loadImage('assets/branch.png'),

            loadImage('assets/header.png'),

            loadImage('assets/footer.png')

        ]).catch(error => {

            assetPromise = null;

            throw error;

        });

    }

    return assetPromise;

}

/* =========================================================
   08. HIGH-RESOLUTION CANVAS
========================================================= */

function createCanvas(width, height) {

    const canvas = document.createElement('canvas');

    canvas.width = width * 2;

    canvas.height = height * 2;

    const context = canvas.getContext('2d');

    if (!context) {

        throw new Error(
            'Canvas rendering is unavailable.'
        );

    }

    context.scale(2, 2);

    context.imageSmoothingEnabled = true;

    context.imageSmoothingQuality = 'high';

    return [canvas, context];

}

/* =========================================================
   09. TEXT RENDERING
========================================================= */

function drawText(

    ctx,

    value,

    left,

    top,

    width,

    height,

    fontSize,

    bold,

    align = 'center',

    color = COLORS.white

) {

    const text = String(value ?? '');

    ctx.save();

    ctx.fillStyle = color;

    ctx.font =

        (bold ? 'bold ' : '') +

        fontSize +

        'px Arial';

    while (

        ctx.measureText(text).width > width - 16 &&

        fontSize > 12

    ) {

        fontSize--;

        ctx.font =

            (bold ? 'bold ' : '') +

            fontSize +

            'px Arial';

    }

    ctx.textAlign = align;

    ctx.textBaseline = 'middle';

    const x =

        align === 'left'

            ? left + 10

            : align === 'right'

                ? left + width - 10

                : left + width / 2;

    ctx.fillText(

        text,

        x,

        top + height / 2,

        Math.max(1, width - 16)

    );

    ctx.restore();

}

/* =========================================================
   10. TABLE CELL RENDERING
========================================================= */

function drawCell(

    ctx,

    value,

    left,

    top,

    width,

    height,

    background,

    foreground,

    fontSize,

    bold,

    align = 'center',

    border = COLORS.white

) {

    ctx.fillStyle = background;

    ctx.fillRect(

        left,

        top,

        width,

        height

    );

    ctx.strokeStyle = border;

    ctx.lineWidth = 1.4;

    ctx.strokeRect(

        left + 0.7,

        top + 0.7,

        width - 1.4,

        height - 1.4

    );

    drawText(

        ctx,

        value,

        left,

        top,

        width,

        height,

        fontSize,

        bold,

        align,

        foreground

    );

}

/* =========================================================
   11. INDIVIDUAL BRANCH IMAGE
========================================================= */

function createBranchImage(

    data,

    period,

    background,

    includeWeight

) {

    /*
     * Regional and national rows cannot enter
     * the individual branch renderer.
     */

    if (

        TOTALS.has(data.name) ||

        !EXPORT_SET.has(data.name)

    ) {

        throw new Error(

            'Invalid individual branch: ' +

            data.name

        );

    }

    const [canvas, ctx] = createCanvas(

        1536,

        1600

    );

    ctx.drawImage(

        background,

        0,

        0,

        1536,

        1600

    );

    ctx.save();

    ctx.shadowColor = COLORS.navy;

    ctx.shadowOffsetX = 4;

    ctx.shadowOffsetY = 4;

    drawText(

        ctx,

        data.name + ' - Performance',

        680,

        545,

        835,

        92,

        74,

        true,

        'right'

    );

    ctx.restore();

    drawCell(

        ctx,

        period,

        595,

        648,

        913,

        120,

        COLORS.navy,

        COLORS.white,

        60,

        true

    );

    const labels = [

        'Branch',

        'Target in INR',

        'Rev.'

    ];

    const values = [

        data.name,

        money(data.target),

        money(data.revenue)

    ];

    if (includeWeight) {

        labels.push('Wgt./Kgs.');

        values.push(weightFmt(data.weight));

    }

    labels.push('% Achievement');

    values.push(pct(data.ach));

    const rowHeight = includeWeight

        ? 92

        : 115;

    for (

        let i = 0;

        i < labels.length;

        i++

    ) {

        const y = 770 + i * rowHeight;

        drawCell(

            ctx,

            labels[i],

            595,

            y,

            444,

            rowHeight,

            COLORS.navy,

            COLORS.white,

            54,

            true,

            'left'

        );

        drawCell(

            ctx,

            values[i],

            1039,

            y,

            469,

            rowHeight,

            COLORS.navy,

            COLORS.white,

            54,

            false,

            'right'

        );

    }

    return canvas;

}

/* =========================================================
   12. STRICT INDIA ROW COLOUR RULES
========================================================= */

function getIndiaRowStyle(

    row,

    enableHighlight

) {

    const name = String(row.name)

        .trim()

        .toUpperCase();

    /*
     * PRIORITY 1:
     * INDIA IS ALWAYS BLUE.
     */

    if (name === 'INDIA') {

        return {

            background: COLORS.indiaBlue,

            foreground: COLORS.navy,

            bold: true

        };

    }

    /*
     * PRIORITY 2:
     * ALL REGIONS ARE ALWAYS YELLOW.
     *
     * Achievement percentage does not matter.
     */

    if (REGIONS.has(name)) {

        return {

            background: COLORS.regionYellow,

            foreground: COLORS.navy,

            bold: true

        };

    }

    /*
     * PRIORITY 3:
     * ONLY INDIVIDUAL BRANCHES CAN BE GREEN.
     */

    const isBranch =

        EXPORT_SET.has(name) &&

        !TOTALS.has(name);

    if (

        enableHighlight &&

        isBranch &&

        row.ach >= 1

    ) {

        return {

            background: COLORS.lightGreen,

            foreground: COLORS.darkGreenText,

            bold: true

        };

    }

    /*
     * PRIORITY 4:
     * NORMAL BRANCH ROW.
     */

    return {

        background: COLORS.white,

        foreground: COLORS.navy,

        bold: false

    };

}

/* =========================================================
   13. FINAL INDIA IMAGE
========================================================= */

function createIndiaImage(

    rows,

    period,

    header,

    footer,

    options

) {

    const {

        includeWeight,

        enableHighlight

    } = options;

    const width = 1024;

    const height =

        294 +

        42 +

        42 +

        rows.length * 45 +

        45 +

        135;

    const [canvas, ctx] = createCanvas(

        width,

        height

    );

    ctx.drawImage(

        header,

        0,

        0,

        width,

        294

    );

    drawCell(

        ctx,

        period,

        0,

        294,

        width,

        42,

        COLORS.navy,

        COLORS.white,

        26,

        true

    );

    const headings = includeWeight

        ? [

            'Branch',

            'Category',

            'Last 3 months Avg',

            'Rev.',

            'Wgt./Kgs.',

            '% Ach'

        ]

        : [

            'Branch',

            'Category',

            'Last 3 months Avg',

            'Rev.',

            '% Ach'

        ];

    const widths = includeWeight

        ? [110, 105, 245, 185, 180, 199]

        : [151, 139, 343, 209, 182];

    let left = 0;

    headings.forEach((heading, index) => {

        drawCell(

            ctx,

            heading,

            left,

            336,

            widths[index],

            42,

            COLORS.navy,

            COLORS.white,

            25,

            true

        );

        left += widths[index];

    });

    let y = 378;

    /*
     * Every branch and regional summary
     * remains inside this INDIA image.
     */

    for (const row of rows) {

        left = 0;

        const style = getIndiaRowStyle(

            row,

            enableHighlight

        );

        const values = [

            row.name,

            row.category,

            money(row.target),

            money(row.revenue)

        ];

        if (includeWeight) {

            values.push(

                weightFmt(row.weight)

            );

        }

        values.push(pct(row.ach));

        values.forEach((value, index) => {

            const numeric =

                index >= 2 &&

                index < values.length - 1;

            drawCell(

                ctx,

                value,

                left,

                y,

                widths[index],

                45,

                style.background,

                style.foreground,

                includeWeight ? 25 : 27,

                style.bold,

                numeric ? 'right' : 'center',

                COLORS.navy

            );

            left += widths[index];

        });

        y += 45;

    }

    ctx.fillStyle = COLORS.navy;

    ctx.fillRect(

        0,

        y,

        width,

        45

    );

    ctx.drawImage(

        footer,

        0,

        y + 45,

        width,

        135

    );

    return canvas;

}

/* =========================================================
   14. PNG EXPORT
========================================================= */

function canvasToBlob(canvas) {

    return new Promise((resolve, reject) => {

        canvas.toBlob(

            blob => {

                if (blob) {

                    resolve(blob);

                } else {

                    reject(

                        new Error('PNG export failed.')

                    );

                }

            },

            'image/png'

        );

    });

}

function download(blob, filename) {

    const url = URL.createObjectURL(blob);

    const link = document.createElement('a');

    link.href = url;

    link.download = filename;

    document.body.appendChild(link);

    link.click();

    link.remove();

    setTimeout(

        () => URL.revokeObjectURL(url),

        30000

    );

}

/* =========================================================
   15. EXPORT VALIDATION
========================================================= */

function validateOutputs(outputs) {

    if (outputs.length !== REPORT_COUNT) {

        throw new Error(

            'Expected ' +

            REPORT_COUNT +

            ' images, received ' +

            outputs.length

        );

    }

    const unique = new Set();

    for (const output of outputs) {

        if (REGIONS.has(output.name)) {

            throw new Error(

                'Regional image export is prohibited: ' +

                output.name

            );

        }

        if (!EXPORT_SET.has(output.name)) {

            throw new Error(

                'Unexpected report: ' +

                output.name

            );

        }

        if (unique.has(output.name)) {

            throw new Error(

                'Duplicate report: ' +

                output.name

            );

        }

        unique.add(output.name);

    }

    for (const name of EXPORT_NAMES) {

        if (!unique.has(name)) {

            throw new Error(

                'Missing report: ' + name

            );

        }

    }

}

/* =========================================================
   16. INDEPENDENT WORKSPACE INITIALIZATION
========================================================= */

export function initializeGenerator(config) {

    const options = {

        prefix: '',

        includeWeight: false,

        enableHighlight: false,

        zipName: 'SwiftCargo_Udaan_Reports.zip',

        fileSuffix: '',

        ...config

    };

    const $ = id => document.getElementById(

        options.prefix + id

    );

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

            'Missing workspace elements:',

            options.prefix,

            missing

        );

        return;

    }

    /*
     * Each workspace maintains independent
     * output files and processing state.
     */

    let outputs = [];

    let data = null;

    let busy = false;

    $('progress').max = REPORT_COUNT;

    $('progress').value = 0;

    /*
     * Remove any obsolete regional filter
     * remaining in the HTML.
     */

    for (const option of Array.from(

        $('filter').options

    )) {

        if (

            option.value === 'region' ||

            option.value === 'regional'

        ) {

            option.remove();

        }

    }

    $('filter').value = 'all';

    function filename(name) {

        return name +

            options.fileSuffix +

            '.png';

    }

    /* Clear previously generated reports */

    function clear() {

        for (const output of outputs) {

            URL.revokeObjectURL(output.url);

        }

        outputs = [];

        data = null;

        $('gallery').replaceChildren();

        $('stats').replaceChildren();

        $('zip').disabled = true;

        $('empty').hidden = false;

        $('progress').value = 0;

    }

    /* Render report preview gallery */

    function render() {

        const gallery = $('gallery');

        gallery.replaceChildren();

        const selected = $('filter').value;

        const filtered = outputs.filter(

            output =>

                EXPORT_SET.has(output.name) &&

                !REGIONS.has(output.name) &&

                (

                    selected === 'all' ||

                    output.type === selected

                )

        );

        $('empty').hidden = filtered.length > 0;

        for (const output of filtered) {

            const article = document.createElement(
                'article'
            );

            article.className = 'report';

            const image = document.createElement(
                'img'
            );

            image.src = output.url;

            image.alt = output.name + ' report';

            image.loading = 'lazy';

            const heading = document.createElement(
                'h3'
            );

            heading.textContent = output.name;

            const button = document.createElement(
                'button'
            );

            button.textContent = 'Download PNG';

            button.onclick = () => {

                download(

                    output.blob,

                    filename(output.name)

                );

            };

            article.append(

                image,

                heading,

                button

            );

            gallery.append(article);

        }

    }

    /* Render dynamic summary cards */

    function renderStats() {

        const india = data.rows.INDIA;

        const stats = [

            ['Reports', outputs.length],

            ['India target', money(india.target)],

            ['India revenue', money(india.revenue)]

        ];

        if (options.includeWeight) {

            stats.push([

                'India weight (kg)',

                weightFmt(india.weight)

            ]);

        }

        stats.push([

            'Achievement',

            pct(india.ach)

        ]);

        $('stats').replaceChildren();

        for (const [label, value] of stats) {

            const card = document.createElement(
                'div'
            );

            card.className = 'stat';

            const strong = document.createElement(
                'strong'
            );

            strong.textContent = value;

            card.append(label, strong);

            $('stats').append(card);

        }

    }

    /* Excel file selection */

    $('file').onchange = () => {

        if (busy) return;

        clear();

        const file = $('file').files[0];

        $('generate').disabled = !file;

        $('filename').textContent =

            file?.name ||

            'Choose AIR MIS workbook';

        $('status').textContent = file

            ? 'Ready to generate 19 images.'

            : 'Select your AIR MIS workbook.';

    };

    $('filter').onchange = render;

    /* =====================================================
       17. GENERATE EXACTLY 19 IMAGES
    ===================================================== */

    $('generate').onclick = async () => {

        const file = $('file').files[0];

        if (!file || busy) return;

        busy = true;

        clear();

        $('generate').disabled = true;

        $('file').disabled = true;

        $('zip').disabled = true;

        try {

            $('status').textContent =

                'Reading Excel workbook...';

            data = await readWorkbook(

                file,

                options.includeWeight

            );

            const [

                background,

                header,

                footer

            ] = await getAssets();

            $('progress').max = REPORT_COUNT;

            /*
             * STRICTLY USE EXPORT_NAMES.
             *
             * NEVER LOOP THROUGH ALL_ROWS
             * WHEN GENERATING PNG FILES.
             */

            for (const name of EXPORT_NAMES) {

                if (REGIONS.has(name)) {

                    throw new Error(

                        'Regional export blocked: ' +

                        name

                    );

                }

                $('status').textContent =

                    'Generating ' +

                    name +

                    ' (' +

                    (outputs.length + 1) +

                    '/' +

                    REPORT_COUNT +

                    ')...';

                await new Promise(

                    resolve => setTimeout(resolve, 0)

                );

                const isIndia = name === 'INDIA';

                let canvas;

                if (isIndia) {

                    /*
                     * Only INDIA receives all 23 rows.
                     *
                     * This includes regional summaries.
                     */

                    canvas = createIndiaImage(

                        ALL_ROWS.map(

                            key => data.rows[key]

                        ),

                        data.period,

                        header,

                        footer,

                        options

                    );

                } else {

                    canvas = createBranchImage(

                        data.rows[name],

                        data.period,

                        background,

                        options.includeWeight

                    );

                }

                let blob;

                try {

                    blob = await canvasToBlob(

                        canvas

                    );

                } finally {

                    canvas.width = 1;

                    canvas.height = 1;

                }

                outputs.push({

                    name,

                    type: isIndia

                        ? 'india'

                        : 'branch',

                    blob,

                    url: URL.createObjectURL(blob)

                });

                $('progress').value = outputs.length;

            }

            /*
             * Validate the complete output list.
             * Regional files cannot pass validation.
             */

            validateOutputs(outputs);

            render();

            renderStats();

            $('status').textContent =

                data.period +

                ' · ' +

                outputs.length +

                ' images ready';

            $('zip').disabled = false;

            console.info(

                'Swift Udaan ' + VERSION,

                options.prefix || 'Original generator',

                outputs.map(output => output.name)

            );

        } catch (error) {

            clear();

            $('status').textContent =

                error.message ||

                'Unable to generate reports.';

            console.error(error);

        } finally {

            busy = false;

            $('file').disabled = false;

            $('generate').disabled =

                !$('file').files.length;

        }

    };

    /* =====================================================
       18. STRICT ZIP EXPORT
    ===================================================== */

    $('zip').onclick = async () => {

        if (busy || !outputs.length) return;

        busy = true;

        $('zip').disabled = true;

        $('generate').disabled = true;

        $('file').disabled = true;

        try {

            validateOutputs(outputs);

            const JSZip = window.JSZip;

            if (!JSZip) {

                throw new Error(

                    'JSZip library is unavailable.'

                );

            }

            const zip = new JSZip();

            for (const output of outputs) {

                /*
                 * Additional protection:
                 * no regional file can enter ZIP.
                 */

                if (

                    REGIONS.has(output.name) ||

                    !EXPORT_SET.has(output.name)

                ) {

                    throw new Error(

                        'Unexpected ZIP file: ' +

                        output.name

                    );

                }

                zip.file(

                    filename(output.name),

                    output.blob

                );

            }

            const blob = await zip.generateAsync({

                type: 'blob',

                compression: 'STORE'

            });

            download(

                blob,

                options.zipName

            );

        } catch (error) {

            $('status').textContent = error.message;

            console.error(error);

        } finally {

            busy = false;

            $('zip').disabled = !outputs.length;

            $('file').disabled = false;

            $('generate').disabled =

                !$('file').files.length;

        }

    };

}

/* =========================================================
   19. ORIGINAL IMAGE GENERATOR STARTUP
========================================================= */

function initializeOriginal() {

    initializeGenerator({

        prefix: '',

        includeWeight: false,

        enableHighlight: false,

        fileSuffix: '',

        zipName: 'SwiftCargo_Udaan_Reports.zip'

    });

}

if (document.readyState === 'loading') {

    document.addEventListener(

        'DOMContentLoaded',

        initializeOriginal,

        { once: true }

    );

} else {

    initializeOriginal();

}

console.info(

    'SWIFT UDAAN REPORT ENGINE VERSION:',

    VERSION

);
