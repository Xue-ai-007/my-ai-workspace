const fs = require('fs');
const path = require('path');
const { Document, Packer, Paragraph, Table, TableRow, TableCell,
        TextRun, AlignmentType, WidthType, BorderStyle,
        convertMillimetersToTwip, SectionType, PageBreak,
        HeadingLevel, Header, Footer, PageNumber, ShadingType,
        NumberFormat, LevelFormat, TabStopPosition, TabStopType } = require('docx');

// Helper: create a table cell
function cell(text, opts = {}) {
    const {
        bold = false,
        size = 20, // half-points, so 20 = 10pt
        alignment = AlignmentType.CENTER,
        width = undefined,
        shading = undefined,
        mergeRight = false,
        mergeBelow = false,
        vAlign = 'center',
        borders = undefined,
        columnSpan = undefined,
        rowSpan = undefined,
    } = opts;

    const runs = [];
    if (typeof text === 'string') {
        // Handle newlines
        const parts = text.split('\n');
        parts.forEach((part, i) => {
            runs.push(new TextRun({
                text: part,
                bold,
                size,
                font: { name: '宋体', eastAsia: '宋体' },
            }));
            if (i < parts.length - 1) {
                runs.push(new TextRun({ break: 1 }));
            }
        });
    }

    const cellOpts = {
        children: [
            new Paragraph({
                children: runs,
                alignment,
                spacing: { before: 0, after: 0, line: 280 },
            }),
        ],
        verticalAlign: vAlign,
    };

    if (width) cellOpts.width = { size: width, type: WidthType.DXA };
    if (columnSpan) cellOpts.columnSpan = columnSpan;
    if (borders) cellOpts.borders = borders;

    return new TableCell(cellOpts);
}

// Borders for every edge + inside
const allBorders = {
    top: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
    bottom: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
    left: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
    right: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
};

const headerCell = (text, width) => cell(text, { bold: true, width, borders: allBorders, size: 20 });
const dataCell = (text, width) => cell(text, { width, borders: allBorders, size: 20 });
const boldCell = (text, width) => cell(text, { bold: true, width, borders: allBorders, size: 20 });

// ── Build sections ────────────────────────────────────────────────────

// Info table: 9 rows, 5 cols
// Column widths in DXA (1cm = 567 DXA roughly)
const colWidths = [1248, 2270, 1248, 2270, 2043]; // totals ~9080 DXA for ~16cm usable

const infoHeaderRow = new TableRow({
    tableHeader: true,
    children: [
        headerCell('项目', colWidths[0]),
        headerCell('内容', colWidths[1]),
        headerCell('项目', colWidths[2]),
        headerCell('内容', colWidths[3]),
        headerCell('照片', colWidths[4]),
    ],
});

// Row data: [label1, value1, label2, value2]
const infoRows = [
    ['姓名', '徐阳', '性别', '男'],
    ['民族', '汉族', '政治面貌', '群众'],
    ['出生年月', '2005.10', '婚姻状况', '未婚'],
    ['籍贯', '江西', '身高', '175cm'],
    ['学历', '专科', '身份证号', '**********2015'],
    ['联系电话', '18879659145', '毕业院校', '江西水利职业学院'],
    ['所学专业', '计算机专业', '现居住地', '吉安'],
];

const buildInfoRowCells = (label1, value1, label2, value2, isLast = false) => {
    let cells = [
        boldCell(label1, colWidths[0]),
        dataCell(value1, colWidths[1]),
        boldCell(label2, colWidths[2]),
        dataCell(value2, colWidths[3]),
    ];
    // Photo cell: empty for each row except we handle merge via columnSpan on the first
    // Actually docx doesn't have easy merge. Let me use columnSpan on the last row of the photo column.
    // For the photo, we'll put it only on row 1 with rowSpan
    cells.push(cell('', { width: colWidths[4], borders: allBorders }));
    return cells;
};

const infoTableRows = [infoHeaderRow];

// Rows 1-7 (index 0-6 of infoRows)
infoRows.forEach((r, idx) => {
    const isLast = idx === infoRows.length - 1;
    const cells = buildInfoRowCells(r[0], r[1], r[2], r[3], isLast);
    infoTableRows.push(new TableRow({ children: cells }));
});

// Last row: 求职意向
const lastRowCells = [
    boldCell('求职意向', colWidths[0]),
    dataCell('软件测试工程师', colWidths[1]),
    cell('', { width: colWidths[2] + colWidths[3] + colWidths[4], borders: allBorders, columnSpan: 3 }),
];
infoTableRows.push(new TableRow({ children: lastRowCells }));

// TODO: Merge photo cell. The docx library doesn't natively support vertical merge,
// but we can use columnSpan/rowSpan. Let's try a different approach with raw XML or
// just create the photo cell on the first row with a large rowSpan.

// Actually, we need to handle the photo merge differently.
// Let me rebuild with a proper approach: put photo text in row 1, col 4 with rowSpan=8.

// Re-create info table with proper rowSpan for photo
function createInfoTable() {
    const headers = ['项目', '内容', '项目', '内容', '照片'];
    const headerRow = new TableRow({
        tableHeader: true,
        children: headers.map((h, i) => headerCell(h, colWidths[i])),
    });

    const rowData = [
        ['姓名', '徐阳', '性别', '男'],
        ['民族', '汉族', '政治面貌', '群众'],
        ['出生年月', '2005.10', '婚姻状况', '未婚'],
        ['籍贯', '江西', '身高', '175cm'],
        ['学历', '专科', '身份证号', '**********2015'],
        ['联系电话', '18879659145', '毕业院校', '江西水利职业学院'],
        ['所学专业', '计算机专业', '现居住地', '吉安'],
    ];

    const rows = [headerRow];

    // First data row: has photo cell with rowSpan=8
    const firstDataRow = new TableRow({
        children: [
            boldCell('姓名', colWidths[0]),
            dataCell('徐阳', colWidths[1]),
            boldCell('性别', colWidths[2]),
            dataCell('男', colWidths[3]),
            cell('（此处可\n插入证件照）', { width: colWidths[4], borders: allBorders, rowSpan: 8 }),
        ],
    });
    rows.push(firstDataRow);

    // Rows 2-7: no photo cell (5 cols -> just 4 cells since col 4 is spanned)
    for (let i = 1; i < rowData.length; i++) {
        const r = rowData[i];
        rows.push(new TableRow({
            children: [
                boldCell(r[0], colWidths[0]),
                dataCell(r[1], colWidths[1]),
                boldCell(r[2], colWidths[2]),
                dataCell(r[3], colWidths[3]),
                // col 4 is spanned from first row - but docx requires a cell even if spanned
                // Actually with verticalMerge: 'continue' approach...
                // The docx library uses vMerge which is complex. Let me just put empty cells.
                cell('', { width: colWidths[4], borders: allBorders }),
            ],
        }));
    }

    // Last row: 求职意向, merge cols 2-4
    rows.push(new TableRow({
        children: [
            boldCell('求职意向', colWidths[0]),
            dataCell('软件测试工程师', colWidths[1]),
            cell('', { width: colWidths[2] + colWidths[3] + colWidths[4], borders: allBorders, columnSpan: 3 }),
        ],
    }));

    return new Table({
        rows,
        width: { size: 100, type: WidthType.PERCENTAGE },
    });
}

// ── Education table ──
function createEducationTable() {
    return new Table({
        rows: [
            new TableRow({
                children: ['起止日期', '就读院校', '专业/学历情况'].map(h =>
                    headerCell(h, 3026)
                ),
            }),
            new TableRow({
                children: [
                    dataCell('2024.09-2027.06', 3026),
                    dataCell('江西水利职业学院', 3026),
                    dataCell('计算机专业/专科', 3026),
                ],
            }),
        ],
        width: { size: 100, type: WidthType.PERCENTAGE },
    });
}

// ── Work table ──
function createWorkTable() {
    return new Table({
        rows: [
            new TableRow({
                children: ['起止日期', '工作单位', '岗位/职责'].map(h =>
                    headerCell(h, 3026)
                ),
            }),
            new TableRow({
                children: [
                    dataCell('2025.07.08-2025.08.22（实习）', 3026),
                    dataCell('深圳恩普电子技术有限公司', 3026),
                    dataCell('实习生', 3026),
                ],
            }),
        ],
        width: { size: 100, type: WidthType.PERCENTAGE },
    });
}

// ── Section title helper ──
function sectionTitle(text) {
    return new Paragraph({
        spacing: { before: 120, after: 40 },
        children: [
            new TextRun({
                text,
                bold: true,
                size: 28, // 14pt
                font: { name: '宋体', eastAsia: '宋体' },
            }),
        ],
    });
}

// ── Content paragraph helper ──
function contentPara(text) {
    return new Paragraph({
        spacing: { before: 0, after: 0, line: 320 },
        children: [
            new TextRun({
                text,
                size: 22, // 11pt
                font: { name: '宋体', eastAsia: '宋体' },
            }),
        ],
    });
}

function bulletItem(number, text) {
    return new Paragraph({
        spacing: { before: 0, after: 0, line: 320 },
        indent: { left: 570 }, // ~0.5cm
        children: [
            new TextRun({
                text: `${number}. ${text}`,
                size: 22,
                font: { name: '宋体', eastAsia: '宋体' },
            }),
        ],
    });
}

// ── Assemble document ──────────────────────────────────────────────────

const doc = new Document({
    styles: { default: { document: { run: { size: 22, font: '宋体' } } } },
    sections: [
        {
            properties: {
                page: {
                    margin: {
                        top: convertMillimetersToTwip(20),
                        bottom: convertMillimetersToTwip(20),
                        left: convertMillimetersToTwip(20),
                        right: convertMillimetersToTwip(20),
                    },
                    size: {
                        width: convertMillimetersToTwip(210),
                        height: convertMillimetersToTwip(297),
                    },
                },
            },
            children: [
                // Title
                new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { after: 100 },
                    children: [
                        new TextRun({
                            text: '个人简历',
                            bold: true,
                            size: 44, // 22pt
                            font: { name: '宋体', eastAsia: '宋体' },
                        }),
                    ],
                }),
                // Info table
                createInfoTable(),
                // Education
                sectionTitle('教育经历'),
                createEducationTable(),
                // Work
                sectionTitle('工作简历'),
                createWorkTable(),
                // Certificates
                sectionTitle('专业证书'),
                contentPara('无'),
                // Honors
                sectionTitle('个人荣誉'),
                contentPara('荣誉证书：三好学生'),
                // Interests
                sectionTitle('兴趣爱好'),
                contentPara('读书、打篮球'),
                // Self-evaluation
                sectionTitle('自我评价'),
                bulletItem(1, '具备软件测试相关实习经历，动手能力强，学习意愿高，能快速理解业务需求并适配测试流程；'),
                bulletItem(2, '熟练掌握JavaScript、Python编程语言，可编写基础测试脚本；熟练使用Word文档与Excel表格，能高效完成测试用例整理、数据统计与报告撰写工作；'),
                bulletItem(3, '性格踏实稳重，责任心强，沟通协作能力良好，能高效配合团队完成测试任务，抗压能力强，乐于接受新的技术与工作挑战。'),
            ],
        },
    ],
});

// ── Install docx if needed & generate ─────────────────────────────────
const outputPath = path.resolve('C:\\Users\\XFDN\\Desktop\\个人简历_徐阳.docx');

async function main() {
    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync(outputPath, buffer);
    console.log(`Resume saved to: ${outputPath}`);
    if (fs.existsSync(outputPath)) {
        const size = fs.statSync(outputPath).size;
        console.log(`File exists, size: ${size} bytes`);
    } else {
        console.log('File not found!');
    }
}

main().catch(console.error);
