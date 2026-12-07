#!/usr/bin/env node
/**
 * 诉序 ClaimFlow 多文书 DOCX 生成脚本（双轨版式：传统叙述式 + 最高法要素式表格版）。
 * 基于 legal_style.json 固化样式，单一权威 JSON 同源产出全套诉讼文书。
 */

const fs = require("fs");
const path = require("path");
const {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  Packer,
  PageNumber,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType,
} = require("docx");

function parseArgs(argv) {
  const args = {
    input: "",
    outdir: "",
    compactEvidence: false,
    blankPages: false,
  };
  for (let i = 2; i < argv.length; i += 1) {
    const a = argv[i];
    if (a === "--input" && argv[i + 1]) {
      args.input = argv[++i];
    } else if (a === "--outdir" && argv[i + 1]) {
      args.outdir = argv[++i];
    } else if (a === "--compact-evidence") {
      args.compactEvidence = true;
    } else if (a === "--blank-pages") {
      args.blankPages = true;
    }
  }
  if (!args.input || !args.outdir) {
    console.error("用法: node create_filing_docx.js --input <case.json> --outdir <dir> [--compact-evidence] [--blank-pages]");
    process.exit(1);
  }
  return args;
}

function loadJson(filePath) {
  return JSON.parse(fs.readFileSync(filePath, "utf-8"));
}

function buildFontObj(style) {
  return {
    eastAsia: style.fonts.eastAsia,
    ascii: style.fonts.ascii,
    hAnsi: style.fonts.hAnsi,
    cs: style.fonts.cs,
  };
}

function makeRun(text, style, opts = {}) {
  return new TextRun({
    text: String(text ?? ""),
    font: buildFontObj(style),
    size: opts.size ?? style.narrative.body.size,
    bold: opts.bold ?? false,
    color: opts.color,
  });
}

function makeNarrativeParagraph(text, style, opts = {}) {
  const nb = style.narrative.body;
  return new Paragraph({
    alignment: opts.alignment ?? AlignmentType.BOTH,
    indent: opts.indent !== undefined ? opts.indent : { firstLine: nb.firstLineIndent },
    spacing: {
      before: opts.spacingBefore ?? 0,
      after: opts.spacingAfter ?? nb.spacingAfter,
      line: opts.lineSpacing ?? nb.lineSpacing,
    },
    keepNext: opts.keepNext ?? false,
    children: [makeRun(text, style, { size: opts.size ?? nb.size, bold: opts.bold ?? false })],
  });
}

function makePageFooter(style) {
  return new Footer({
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({
            children: [PageNumber.CURRENT],
            font: buildFontObj(style),
            size: style.narrative.footer.size,
            color: style.narrative.footer.color,
          }),
        ],
      }),
    ],
  });
}

function makeNarrativeSectionProps(style) {
  const m = style.narrative.margins;
  return {
    page: {
      size: {
        width: style.page.width,
        height: style.page.height,
      },
      margin: {
        top: m.top,
        right: m.right,
        bottom: m.bottom,
        left: m.left,
        header: m.header,
        footer: m.footer,
      },
    },
    grid: {
      linePitch: style.narrative.docGrid.linePitch,
      charSpace: Number(style.narrative.docGrid.charSpace),
    },
  };
}

function makeTabularSectionProps(style) {
  const m = style.tabular.margins;
  return {
    page: {
      size: {
        width: style.page.width,
        height: style.page.height,
      },
      margin: {
        top: m.top,
        right: m.right,
        bottom: m.bottom,
        left: m.left,
        header: m.header,
        footer: m.footer,
      },
    },
  };
}

function formatPartyLines(roleLabel, party) {
  const lines = [];
  if (party.party_type === "legal_entity") {
    lines.push(`${roleLabel}：${party.name}`);
    if (party.address || party.registered_address) {
      lines.push(`住所地：${party.address || party.registered_address}`);
    }
    if (party.uscc) {
      lines.push(`统一社会信用代码：${party.uscc}`);
    }
    if (party.legal_representative) {
      const title = party.legal_rep_title ? `，${party.legal_rep_title}` : "";
      const phone = party.legal_rep_phone ? `，联系电话：${party.legal_rep_phone}` : "";
      lines.push(`法定代表人：${party.legal_representative}${title}${phone}`);
    }
  } else {
    const basic = [
      party.name,
      party.gender,
      party.birth_date ? `${party.birth_date}出生` : "",
      party.ethnicity ? `${party.ethnicity}` : "",
    ]
      .filter(Boolean)
      .join("，");
    lines.push(`${roleLabel}：${basic}`);
    if (party.id_number) {
      lines.push(`公民身份号码：${party.id_number}`);
    }
    if (party.residence_address || party.address) {
      lines.push(`住址：${party.residence_address || party.address}`);
    }
    if (party.phone) {
      lines.push(`联系电话：${party.phone}`);
    }
  }
  return lines;
}

function formatAgentLines(agent) {
  const authLabel = agent.authority_type === "special" ? "特别授权" : "一般授权";
  const org = agent.org ? `，${agent.org}` : "";
  const title = agent.title ? `${agent.title}` : "";
  const phone = agent.phone ? `，联系电话：${agent.phone}` : "";
  return [`委托诉讼代理人：${agent.name}${org}${title}（${authLabel}）${phone}`];
}

function buildTraditionalPleading(data, style) {
  const mode = data.meta.document_mode;
  let mainTitle = "民事起诉状";
  let pRole = "原告";
  let dRole = "被告";
  let reqHeading = "诉讼请求";
  let addresseePrefix = "具状人";

  if (mode === "second_instance_appeal") {
    mainTitle = "民事上诉状";
    pRole = "上诉人（一审诉讼地位）";
    dRole = "被上诉人（一审诉讼地位）";
    reqHeading = "上诉请求";
    addresseePrefix = "上诉人";
  } else if (mode === "second_instance_defense") {
    mainTitle = "民事答辩状";
    pRole = "答辩人（被上诉人、一审被告）";
    dRole = "被答辩人（上诉人、一审原告）";
    reqHeading = "答辩请求";
    addresseePrefix = "答辩人";
  } else if (mode === "labor_arbitration") {
    mainTitle = "劳动人事争议仲裁申请书";
    pRole = "申请人";
    dRole = "被申请人";
    reqHeading = "仲裁请求";
    addresseePrefix = "申请人";
  }

  const children = [];
  const nt = style.narrative.title;
  const nsh = style.narrative.sectionHeading;
  const nsub = style.narrative.subsectionHeading;
  const nb = style.narrative.body;

  // 主标题
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: nt.spacingAfter },
      children: [makeRun(mainTitle, style, { size: nt.size, bold: nt.bold })],
    })
  );

  // 当事人信息
  for (const p of data.parties.plaintiffs) {
    for (const line of formatPartyLines(pRole, p)) {
      children.push(makeNarrativeParagraph(line, style, { spacingAfter: 40 }));
    }
  }
  for (const a of data.parties.agents || []) {
    for (const line of formatAgentLines(a)) {
      children.push(makeNarrativeParagraph(line, style, { spacingAfter: 40 }));
    }
  }
  for (const d of data.parties.defendants) {
    for (const line of formatPartyLines(dRole, d)) {
      children.push(makeNarrativeParagraph(line, style, { spacingAfter: 40 }));
    }
  }

  // 案由引导句
  children.push(makeNarrativeParagraph(data.facts_and_reasons.intro_paragraph, style));

  // 请求小标题
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: nsh.spacingBefore, after: nsh.spacingAfter },
      keepNext: nsh.keepNext,
      children: [makeRun(reqHeading, style, { size: nsh.size, bold: nsh.bold })],
    })
  );

  const cnNums = ["一", "二", "三", "四", "五", "六", "七", "八", "九", "十"];
  data.claims.items.forEach((item, idx) => {
    const prefix = idx < cnNums.length ? `${cnNums[idx]}、` : `${idx + 1}. `;
    children.push(makeNarrativeParagraph(`${prefix}${item.request_text}`, style));
  });

  // 事实与理由小标题
  const bodyHeading = mode === "second_instance_defense" ? "答辩意见与事实理由" : "事实与理由";
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: nsh.spacingBefore, after: nsh.spacingAfter },
      keepNext: nsh.keepNext,
      children: [makeRun(bodyHeading, style, { size: nsh.size, bold: nsh.bold })],
    })
  );

  for (const sec of data.facts_and_reasons.narrative_sections || []) {
    children.push(
      new Paragraph({
        alignment: AlignmentType.BOTH,
        indent: { firstLine: nb.firstLineIndent },
        spacing: { before: nsub.spacingBefore, after: nsub.spacingAfter, line: nb.lineSpacing },
        keepNext: true,
        children: [makeRun(sec.heading, style, { size: nb.size, bold: true })],
      })
    );
    for (const p of sec.paragraphs || []) {
      children.push(makeNarrativeParagraph(p, style));
    }
    for (const sub of sec.subsections || []) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.BOTH,
          indent: { firstLine: nb.firstLineIndent },
          spacing: { before: 60, after: 40, line: nb.lineSpacing },
          keepNext: true,
          children: [makeRun(sub.heading, style, { size: nb.size, bold: true })],
        })
      );
      for (const p of sub.paragraphs || []) {
        children.push(makeNarrativeParagraph(p, style));
      }
    }
  }

  if (data.facts_and_reasons.summary_paragraph) {
    children.push(makeNarrativeParagraph(data.facts_and_reasons.summary_paragraph, style));
  }

  // 此致 + 法院名称（顶格无标点）+ 落款
  children.push(makeNarrativeParagraph("此致", style, { spacingBefore: 160, spacingAfter: 40 }));
  children.push(
    makeNarrativeParagraph(data.precheck.court_name, style, {
      indent: { firstLine: 0 },
      spacingAfter: 240,
    })
  );

  const primaryPlaintiff = data.parties.plaintiffs[0]?.name || "";
  children.push(
    makeNarrativeParagraph(`${addresseePrefix}：${primaryPlaintiff}`, style, {
      alignment: AlignmentType.RIGHT,
      indent: { firstLine: 0 },
      spacingAfter: 60,
    })
  );
  children.push(
    makeNarrativeParagraph(data.meta.filing_date_cn || data.meta.filing_date || "", style, {
      alignment: AlignmentType.RIGHT,
      indent: { firstLine: 0 },
      spacingAfter: 60,
    })
  );

  return new Document({
    sections: [
      {
        properties: makeNarrativeSectionProps(style),
        footers: { default: makePageFooter(style) },
        children,
      },
    ],
  });
}

function cellBorders(style) {
  const c = style.tabular.cell;
  const b = {
    style: BorderStyle.SINGLE,
    size: c.borderSize,
    color: c.borderColor,
  };
  return { top: b, bottom: b, left: b, right: b };
}

function makeTableCell(paragraphs, width, style, opts = {}) {
  const pad = style.tabular.cell.padding;
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    columnSpan: opts.columnSpan ?? 1,
    verticalAlign: opts.verticalAlign ?? VerticalAlign.CENTER,
    margins: pad,
    borders: cellBorders(style),
    shading: opts.fill
      ? { type: ShadingType.CLEAR, color: "auto", fill: opts.fill }
      : undefined,
    children: Array.isArray(paragraphs) ? paragraphs : [paragraphs],
  });
}

function cellPara(text, style, opts = {}) {
  const c = style.tabular.cell;
  return new Paragraph({
    alignment: opts.alignment ?? AlignmentType.LEFT,
    spacing: {
      before: opts.spacingBefore ?? 20,
      after: opts.spacingAfter ?? 20,
      line: c.lineSpacing,
    },
    children: [
      makeRun(text, style, {
        size: opts.size ?? c.size,
        bold: opts.bold ?? false,
      }),
    ],
  });
}

function makeBannerRow(title, widths, style) {
  const totalW = widths.reduce((a, b) => a + b, 0);
  const ban = style.tabular.banner;
  return new TableRow({
    cantSplit: true,
    children: [
      makeTableCell(
        cellPara(title, style, {
          alignment: AlignmentType.CENTER,
          size: ban.size,
          bold: ban.bold,
        }),
        totalW,
        style,
        { columnSpan: widths.length, fill: ban.fill }
      ),
    ],
  });
}

function formatPartyCellLines(party, style) {
  const lines = [];
  if (party.party_type === "legal_entity") {
    lines.push(`名称：${party.name}`);
    lines.push(`住所地（主要办事机构所在地）：${party.address || ""}`);
    lines.push(`注册地 / 登记地：${party.registered_address || party.address || ""}`);
    lines.push(
      `法定代表人 / 主要负责人：${party.legal_representative || ""}   职务：${party.legal_rep_title || ""}   联系电话：${party.legal_rep_phone || party.phone || ""}`
    );
    lines.push(`统一社会信用代码：${party.uscc || ""}`);
    const subtype = party.entity_subtype || "有限责任公司";
    const owner = party.ownership_subtype || "民营";
    const chk = style.tabular.checkbox.checked;
    const un = style.tabular.checkbox.unchecked;
    lines.push(
      `类型：有限责任公司${subtype === "有限责任公司" ? chk : un} 股份有限公司${subtype === "股份有限公司" ? chk : un} 其他企业法人${subtype === "其他企业法人" ? chk : un}（${owner}）`
    );
  } else {
    lines.push(`姓名：${party.name}`);
    lines.push(
      `性别：${party.gender || ""}   出生日期：${party.birth_date || ""}   民族：${party.ethnicity || ""}`
    );
    if (party.id_number) lines.push(`公民身份号码：${party.id_number}`);
    lines.push(`住址（户籍所在地）：${party.address || ""}`);
    lines.push(`经常居住地：${party.residence_address || party.address || ""}`);
    lines.push(`联系电话：${party.phone || ""}`);
  }
  return lines.map((l) => cellPara(l, style));
}

function buildElementBasedPleading(data, style) {
  const widths = style.tabular.elementTableWidths;
  const chk = style.tabular.checkbox.checked;
  const un = style.tabular.checkbox.unchecked;
  const rows = [];

  // 说明 + 特别提示行
  const totalW = widths[0] + widths[1];
  rows.push(
    new TableRow({
      cantSplit: true,
      children: [
        makeTableCell(
          [
            cellPara("说明：", style, { bold: true }),
            cellPara("1. 起诉时需向人民法院提交证明您身份的材料（如身份证复印件、营业执照副本复印件等）。", style),
            cellPara("2. 本表所列内容是您提起诉讼以及人民法院查明案件事实所需，请务必如实填写。", style),
            cellPara(`3. 勾选选项在对应项标注“${chk}”，认为另有重要内容需要列明的，可在本表尾部或另附页填写。`, style),
            cellPara("★特别提示★", style, { bold: true }),
            cellPara(
              "《中华人民共和国民事诉讼法》第十三条第一款规定：“民事诉讼应当遵循诚信原则。”如违反规定进行虚假诉讼、恶意诉讼，人民法院将视违法情形依法追究责任。",
              style
            ),
          ],
          totalW,
          style,
          { columnSpan: 2 }
        ),
      ],
    })
  );

  // 一、当事人信息
  rows.push(makeBannerRow("当事人信息", widths, style));
  for (const p of data.parties.plaintiffs) {
    const label = p.party_type === "legal_entity" ? "原告\n（法人、非法人组织）" : "原告（自然人）";
    rows.push(
      new TableRow({
        cantSplit: true,
        children: [
          makeTableCell(cellPara(label, style, { bold: true }), widths[0], style),
          makeTableCell(formatPartyCellLines(p, style), widths[1], style),
        ],
      })
    );
  }

  // 委托诉讼代理人（严格互斥）
  const agents = data.parties.agents || [];
  if (agents.length > 0) {
    const agentParas = [cellPara(`有 ${chk}   无 ${un}`, style)];
    for (const a of agents) {
      const genMark = a.authority_type === "general" ? chk : un;
      const specMark = a.authority_type === "special" ? chk : un;
      const idMark = a.id_type === "id_card" ? chk : un;
      const lawMark = a.id_type === "lawyer_license" ? chk : un;
      agentParas.push(cellPara(`姓名：${a.name}   单位：${a.org}   职务：${a.title}`, style));
      agentParas.push(cellPara(`联系电话：${a.phone}`, style));
      agentParas.push(cellPara(`代理权限：一般授权 ${genMark}   特别授权 ${specMark}`, style));
      agentParas.push(cellPara(`证件类型：居民身份证 ${idMark}   律师执业证 ${lawMark}`, style));
    }
    rows.push(
      new TableRow({
        cantSplit: true,
        children: [
          makeTableCell(cellPara("委托诉讼代理人", style, { bold: true }), widths[0], style),
          makeTableCell(agentParas, widths[1], style),
        ],
      })
    );
  } else {
    rows.push(
      new TableRow({
        cantSplit: true,
        children: [
          makeTableCell(cellPara("委托诉讼代理人", style, { bold: true }), widths[0], style),
          makeTableCell(cellPara(`有 ${un}   无 ${chk}`, style), widths[1], style),
        ],
      })
    );
  }

  // 送达地址与电子送达
  const primaryP = data.parties.plaintiffs[0];
  rows.push(
    new TableRow({
      cantSplit: true,
      children: [
        makeTableCell(
          cellPara("送达地址（除书面特别声明外，适用于一审、二审、再审所有后续程序）", style, { bold: true }),
          widths[0],
          style
        ),
        makeTableCell(
          [
            cellPara(`地址：${primaryP.delivery_address || primaryP.address || ""}`, style),
            cellPara(`收件人：${primaryP.delivery_recipient || primaryP.name || ""}`, style),
            cellPara(`电话：${primaryP.delivery_phone || primaryP.phone || ""}`, style),
          ],
          widths[1],
          style
        ),
      ],
    })
  );
  const acc = Boolean(primaryP.accept_electronic_delivery);
  rows.push(
    new TableRow({
      cantSplit: true,
      children: [
        makeTableCell(cellPara("是否接受电子送达", style, { bold: true }), widths[0], style),
        makeTableCell(
          cellPara(
            `是 ${acc ? chk : un}（方式：${primaryP.electronic_delivery_method || "短信"} ${primaryP.electronic_delivery_contact || ""}）   否 ${acc ? un : chk}`,
            style
          ),
          widths[1],
          style
        ),
      ],
    })
  );

  for (const d of data.parties.defendants) {
    const label = d.party_type === "legal_entity" ? "被告\n（法人、非法人组织）" : "被告（自然人）";
    rows.push(
      new TableRow({
        cantSplit: true,
        children: [
          makeTableCell(cellPara(label, style, { bold: true }), widths[0], style),
          makeTableCell(formatPartyCellLines(d, style), widths[1], style),
        ],
      })
    );
  }

  // 二、诉讼请求和依据
  rows.push(makeBannerRow("诉讼请求和依据", widths, style));
  data.claims.items.forEach((item, idx) => {
    const extra =
      item.until_actual_payment !== undefined
        ? `\n是否请求支付至实际清偿之日止：是 ${item.until_actual_payment ? chk : un}   否 ${item.until_actual_payment ? un : chk}`
        : "";
    rows.push(
      new TableRow({
        cantSplit: true,
        children: [
          makeTableCell(cellPara(`${idx + 1}. ${item.label}`, style, { bold: true }), widths[0], style),
          makeTableCell(cellPara(`${item.request_text}${extra}`, style), widths[1], style),
        ],
      })
    );
  });
  rows.push(
    new TableRow({
      cantSplit: true,
      children: [
        makeTableCell(cellPara("标的总额", style, { bold: true }), widths[0], style),
        makeTableCell(cellPara(`${data.claims.claimed_total} 元`, style, { bold: true }), widths[1], style),
      ],
    })
  );
  rows.push(
    new TableRow({
      cantSplit: true,
      children: [
        makeTableCell(cellPara("请求依据", style, { bold: true }), widths[0], style),
        makeTableCell(
          [
            cellPara(`合同约定 / 事实依据：${data.claims.basis_contract || "详见事实与理由"}`, style),
            cellPara(`法律规定：${data.claims.basis_law || "详见相关现行法律规定"}`, style),
          ],
          widths[1],
          style
        ),
      ],
    })
  );

  // 三、约定管辖和诉讼保全
  rows.push(makeBannerRow("约定管辖和诉讼保全", widths, style));
  const jp = data.jurisdiction_and_preservation;
  const hasClause = Boolean(jp.has_arbitration_or_jurisdiction_clause);
  rows.push(
    new TableRow({
      cantSplit: true,
      children: [
        makeTableCell(cellPara("1. 有无仲裁、法院管辖约定", style, { bold: true }), widths[0], style),
        makeTableCell(
          [
            cellPara(`有 ${hasClause ? chk : un}   无 ${hasClause ? un : chk}`, style),
            cellPara(`条款及内容：${jp.clause_detail || "无"}`, style),
          ],
          widths[1],
          style
        ),
      ],
    })
  );
  const prePres = Boolean(jp.pre_litigation_preservation);
  const litPres = Boolean(jp.litigation_preservation);
  rows.push(
    new TableRow({
      cantSplit: true,
      children: [
        makeTableCell(cellPara("2. 是否申请财产保全措施", style, { bold: true }), widths[0], style),
        makeTableCell(
          [
            cellPara(`已经诉前保全：是 ${prePres ? chk : un}   否 ${prePres ? un : chk}`, style),
            cellPara(`申请诉讼保全：是 ${litPres ? chk : un}   否 ${litPres ? un : chk}`, style),
          ],
          widths[1],
          style
        ),
      ],
    })
  );

  // 四、事实和理由
  rows.push(makeBannerRow("事实和理由", widths, style));
  for (const row of data.facts_and_reasons.element_table_rows || []) {
    rows.push(
      new TableRow({
        cantSplit: true,
        children: [
          makeTableCell(cellPara(`${row.index}. ${row.label}`, style, { bold: true }), widths[0], style),
          makeTableCell(cellPara(row.value, style), widths[1], style),
        ],
      })
    );
  }

  const children = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: style.tabular.title.spacingAfter },
      children: [makeRun("民事起诉状", style, { size: style.tabular.title.size, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: style.tabular.subtitle.spacingAfter },
      children: [
        makeRun(`（${data.meta.cause_of_action}）`, style, {
          size: style.tabular.subtitle.size,
          bold: true,
        }),
      ],
    }),
    new Table({
      width: { size: style.tabular.usableWidth, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: widths,
      rows,
    }),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { before: 180, after: 40 },
      children: [
        makeRun(`具状人（签字、盖章）：${primaryP.name}`, style, {
          size: style.tabular.cell.size,
          bold: true,
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 40 },
      children: [
        makeRun(`日期：${data.meta.filing_date_cn || data.meta.filing_date || ""}`, style, {
          size: style.tabular.cell.size,
        }),
      ],
    }),
  ];

  return new Document({
    sections: [
      {
        properties: makeTabularSectionProps(style),
        footers: { default: makePageFooter(style) },
        children,
      },
    ],
  });
}

function buildEvidenceCatalog(data, style, opts) {
  const widths = opts.compactEvidence
    ? style.tabular.evidenceWidths4Col
    : style.tabular.evidenceWidths5Col;

  const headers = opts.compactEvidence
    ? ["编号", "证据名称", "证明目的", "页码"]
    : ["编号", "证据名称", "来源及形式", "证明目的", "页码"];

  const rows = [
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: headers.map((h, i) =>
        makeTableCell(
          cellPara(h, style, { alignment: AlignmentType.CENTER, bold: true }),
          widths[i],
          style,
          { fill: style.tabular.banner.fill }
        )
      ),
    }),
  ];

  for (const grp of data.evidence_groups || []) {
    grp.items.forEach((ev, idx) => {
      const groupCellText = idx === 0 ? grp.group_no : "";
      const pageText = opts.blankPages ? "" : ev.page_range || "";
      const cells = opts.compactEvidence
        ? [groupCellText, ev.name, ev.proof_purpose, pageText]
        : [groupCellText, ev.name, ev.source_form || "", ev.proof_purpose, pageText];

      rows.push(
        new TableRow({
          cantSplit: true,
          children: cells.map((val, cIdx) =>
            makeTableCell(
              cellPara(val, style, {
                alignment: cIdx === 0 || cIdx === cells.length - 1 ? AlignmentType.CENTER : AlignmentType.LEFT,
              }),
              widths[cIdx],
              style
            )
          ),
        })
      );
    });
  }

  let partyTitle = "原告证据目录";
  if (data.meta.document_mode === "labor_arbitration") {
    partyTitle = "申请人证据目录";
  } else if (data.meta.document_mode === "second_instance_defense") {
    partyTitle = "被上诉人（答辩人）证据目录";
  }
  const children = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 200 },
      children: [makeRun(partyTitle, style, { size: style.tabular.title.size, bold: true })],
    }),
    new Table({
      width: { size: style.tabular.usableWidth, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: widths,
      rows,
    }),
  ];

  return new Document({
    sections: [
      {
        properties: makeTabularSectionProps(style),
        footers: { default: makePageFooter(style) },
        children,
      },
    ],
  });
}

function buildTrialPrepDoc(data, style) {
  const children = [];
  const nt = style.narrative.title;
  const nsh = style.narrative.sectionHeading;
  const nb = style.narrative.body;

  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: nt.spacingAfter },
      children: [makeRun("庭审陈述词与抗辩预判提纲", style, { size: nt.size, bold: true })],
    })
  );

  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: nsh.spacingBefore, after: nsh.spacingAfter },
      keepNext: true,
      children: [makeRun("一、三至五分钟庭审口头陈述词", style, { size: nsh.size, bold: true })],
    })
  );

  for (const pt of data.trial_prep.oral_statement_points || []) {
    children.push(
      new Paragraph({
        alignment: AlignmentType.BOTH,
        indent: { firstLine: nb.firstLineIndent },
        spacing: { before: 80, after: 40, line: nb.lineSpacing },
        keepNext: true,
        children: [makeRun(pt.title, style, { size: nb.size, bold: true })],
      })
    );
    children.push(makeNarrativeParagraph(pt.content, style));
  }

  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: nsh.spacingBefore, after: nsh.spacingAfter },
      keepNext: true,
      children: [makeRun("二、诉讼请求与金额复算概要", style, { size: nsh.size, bold: true })],
    })
  );
  for (const item of data.claims.items || []) {
    children.push(
      makeNarrativeParagraph(
        `${item.label}：申报金额 ${item.declared_amount} 元（计算说明：${item.formula_note || "详见起诉状"}）`,
        style
      )
    );
  }
  children.push(makeNarrativeParagraph(`申报标的总额合计：${data.claims.claimed_total} 元。`, style));

  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: nsh.spacingBefore, after: nsh.spacingAfter },
      keepNext: true,
      children: [makeRun("三、对方常见抗辩预判与回应思路", style, { size: nsh.size, bold: true })],
    })
  );
  (data.trial_prep.anticipated_defenses || []).forEach((def, idx) => {
    children.push(makeNarrativeParagraph(`预判抗辩 ${idx + 1}：${def.defense}`, style, { bold: true }));
    children.push(makeNarrativeParagraph(`己方回应：${def.rebuttal}`, style));
    children.push(makeNarrativeParagraph(`对应支撑证据：${def.supporting_evidence}`, style));
  });

  return new Document({
    sections: [
      {
        properties: makeNarrativeSectionProps(style),
        footers: { default: makePageFooter(style) },
        children,
      },
    ],
  });
}

function buildFactsSupplementDoc(data, style) {
  const children = [];
  const nt = style.narrative.title;
  const nb = style.narrative.body;

  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: nt.spacingAfter },
      children: [makeRun("事实与理由补充说明", style, { size: nt.size, bold: true })],
    })
  );
  children.push(makeNarrativeParagraph(data.facts_and_reasons.intro_paragraph, style));
  for (const sec of data.facts_and_reasons.narrative_sections || []) {
    children.push(
      new Paragraph({
        alignment: AlignmentType.BOTH,
        indent: { firstLine: nb.firstLineIndent },
        spacing: { before: 120, after: 60, line: nb.lineSpacing },
        keepNext: true,
        children: [makeRun(sec.heading, style, { size: nb.size, bold: true })],
      })
    );
    for (const p of sec.paragraphs || []) {
      children.push(makeNarrativeParagraph(p, style));
    }
  }
  if (data.facts_and_reasons.summary_paragraph) {
    children.push(makeNarrativeParagraph(data.facts_and_reasons.summary_paragraph, style));
  }
  return new Document({
    sections: [
      {
        properties: makeNarrativeSectionProps(style),
        footers: { default: makePageFooter(style) },
        children,
      },
    ],
  });
}

function buildLegalComparisonDoc(data, style) {
  const lc = data.legal_comparison || {};
  const matrix = lc.statute_matrix || [];
  const widths = style.tabular.comparisonWidths5Col;
  const headers = ["对应诉求", "现行法条与核心要件", "上传材料对应事实", "比对结论", "风险判断与行动建议"];
  const statusLabels = {
    matched: "✅ 要件已满足",
    partial: "⚠️ 部分满足/存抗辩风险",
    missing: "❌ 要件缺失/关键断点",
    blocked: "🚫 触碰程序或实体红线",
  };

  const rows = [
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: headers.map((h, i) =>
        makeTableCell(
          cellPara(h, style, { alignment: AlignmentType.CENTER, bold: true }),
          widths[i],
          style,
          { fill: style.tabular.banner.fill }
        )
      ),
    }),
  ];

  for (const row of matrix) {
    const statusText = statusLabels[row.comparison_result] || row.comparison_result || "";
    const statuteText = `${row.statute_ref || ""}\n【核心要件】${row.legal_elements || ""}`;
    const cells = [
      row.claim_id || "",
      statuteText,
      row.uploaded_facts_summary || "",
      statusText,
      row.judgment_and_advice || "",
    ];
    rows.push(
      new TableRow({
        cantSplit: true,
        children: cells.map((val, cIdx) =>
          makeTableCell(
            cellPara(val, style, {
              alignment: cIdx === 3 ? AlignmentType.CENTER : AlignmentType.LEFT,
              bold: cIdx === 0 || cIdx === 3,
            }),
            widths[cIdx],
            style
          )
        ),
      })
    );
  }

  const modeLabel =
    lc.verification_mode === "local_anchor_and_online"
      ? "本地现行法条锚点库 + 宿主联网核验"
      : "本地现行法条锚点库离线核验（动态标准待人工复核）";

  const children = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: style.tabular.title.spacingAfter },
      children: [makeRun("法律适用与事实要件横向比对报告", style, { size: style.tabular.title.size, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { after: 80 },
      children: [makeRun(`案由：${data.meta.cause_of_action || ""}   |   核验模式：${modeLabel}`, style, { size: style.tabular.cell.size, bold: true })],
    }),
  ];

  for (const note of lc.dynamic_standards_checked || []) {
    children.push(
      new Paragraph({
        alignment: AlignmentType.LEFT,
        spacing: { after: 60 },
        children: [makeRun(`• ${note}`, style, { size: style.tabular.cell.size })],
      })
    );
  }

  children.push(
    new Table({
      width: { size: style.tabular.usableWidth, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: widths,
      rows,
    })
  );

  return new Document({
    sections: [
      {
        properties: makeTabularSectionProps(style),
        footers: { default: makePageFooter(style) },
        children,
      },
    ],
  });
}

function buildCrossExaminationDoc(data, style) {
  const ce = data.cross_examination || {};
  const audits = ce.opposing_evidence_audits || [];
  const precedents = ce.opposing_precedents || [];
  const auditWidths = style.tabular.comparisonWidths5Col;
  const auditHeaders = ["对方证据", "日期/一审已交/签收", "三性质证意见", "客观数据与逻辑异常点", "法律后果与法庭请求"];

  const auditRows = [
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: auditHeaders.map((h, i) =>
        makeTableCell(
          cellPara(h, style, { alignment: AlignmentType.CENTER, bold: true }),
          auditWidths[i],
          style,
          { fill: style.tabular.banner.fill }
        )
      ),
    }),
  ];

  for (const row of audits) {
    const metaLines = [
      `形成日期：${row.doc_date || "未载明"}`,
      `一审已交：${row.submitted_in_first_instance === true ? "是" : row.submitted_in_first_instance === false ? "否（逾期线索）" : "未明"}`,
      `本人签收：${row.has_signature === true ? "有" : row.has_signature === false ? "无" : "未明"}`,
    ];
    if (Array.isArray(row.missing_fields) && row.missing_fields.length > 0) {
      metaLines.push(`缺失栏位：${row.missing_fields.join("、")}`);
    }
    const anomalyLines = [];
    if (row.meter_prev !== undefined || row.meter_curr !== undefined) {
      anomalyLines.push(`表读数：${row.meter_prev || "-"} → ${row.meter_curr || "-"}`);
    }
    if (row.usage_qty && row.unit_price && row.stated_amount) {
      anomalyLines.push(`单据算式：${row.usage_qty} × ${row.unit_price} vs 载明 ${row.stated_amount}`);
    }
    anomalyLines.push(row.rebuttal_points || "");

    const cells = [
      `${row.evidence_id || ""}\n${row.evidence_name || ""}`,
      metaLines.join("\n"),
      row.trinity_stance || "",
      anomalyLines.filter(Boolean).join("\n"),
      "核验原件及原始电子载体；未核验前不予采信",
    ];
    auditRows.push(
      new TableRow({
        cantSplit: true,
        children: cells.map((val, cIdx) =>
          makeTableCell(
            cellPara(val, style, { bold: cIdx === 0 }),
            auditWidths[cIdx],
            style
          )
        ),
      })
    );
  }

  const children = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: style.tabular.title.spacingAfter },
      children: [makeRun("二审质证意见与另案反向检索报告", style, { size: style.tabular.title.size, bold: true })],
    }),
    new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { after: 120 },
      children: [makeRun(`案由：${data.meta.cause_of_action || ""}   |   文书模式：二审质证五维稽核`, style, { size: style.tabular.cell.size, bold: true })],
    }),
  ];

  if (audits.length > 0) {
    children.push(
      new Paragraph({
        alignment: AlignmentType.LEFT,
        spacing: { before: 80, after: 80 },
        children: [makeRun("一、对方二审证据逐项质证与客观数据稽核表", style, { size: style.tabular.banner.size, bold: true })],
      })
    );
    children.push(
      new Table({
        width: { size: style.tabular.usableWidth, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        columnWidths: auditWidths,
        rows: auditRows,
      })
    );
  }

  if (precedents.length > 0) {
    const pWidths = [1800, 3853, 3853];
    const pHeaders = ["另案案号及法院", "正向切割（核心证据差异）", "反向反噬（可借力否定对方诉请）"];
    const pRows = [
      new TableRow({
        tableHeader: true,
        cantSplit: true,
        children: pHeaders.map((h, i) =>
          makeTableCell(
            cellPara(h, style, { alignment: AlignmentType.CENTER, bold: true }),
            pWidths[i],
            style,
            { fill: style.tabular.banner.fill }
          )
        ),
      }),
    ];
    for (const pr of precedents) {
      const cells = [
        `${pr.case_no || ""}\n${pr.court_name || ""}`.trim(),
        pr.key_distinction || "",
        pr.reverse_leverage_point || "",
      ];
      pRows.push(
        new TableRow({
          cantSplit: true,
          children: cells.map((val, cIdx) =>
            makeTableCell(cellPara(val, style, { bold: cIdx === 0 }), pWidths[cIdx], style)
          ),
        })
      );
    }
    children.push(
      new Paragraph({
        alignment: AlignmentType.LEFT,
        spacing: { before: 200, after: 80 },
        children: [makeRun("二、另案生效判决双向检索对照表（正向切割 + 反向反噬）", style, { size: style.tabular.banner.size, bold: true })],
      })
    );
    children.push(
      new Table({
        width: { size: style.tabular.usableWidth, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        columnWidths: pWidths,
        rows: pRows,
      })
    );
  }

  return new Document({
    sections: [
      {
        properties: makeTabularSectionProps(style),
        footers: { default: makePageFooter(style) },
        children,
      },
    ],
  });
}

async function writeDoc(doc, outPath) {
  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(outPath, buffer);
}

async function main() {
  const args = parseArgs(process.argv);
  const stylePath = path.join(__dirname, "legal_style.json");
  const style = loadJson(stylePath);
  const data = loadJson(path.resolve(args.input));

  fs.mkdirSync(args.outdir, { recursive: true });
  const generated = [];
  const mode = data.meta.document_mode || "first_instance_filing";

  let tradName = "民事起诉状_传统叙述式.docx";
  if (mode === "second_instance_appeal") {
    tradName = "民事上诉状.docx";
  } else if (mode === "second_instance_defense") {
    tradName = "民事答辩状.docx";
  } else if (mode === "labor_arbitration") {
    tradName = "劳动人事争议仲裁申请书.docx";
  }
  const tradPath = path.join(args.outdir, tradName);
  await writeDoc(buildTraditionalPleading(data, style), tradPath);
  generated.push(tradPath);

  if (mode === "first_instance_filing") {
    const elemPath = path.join(args.outdir, "民事起诉状_要素式表格版.docx");
    await writeDoc(buildElementBasedPleading(data, style), elemPath);
    generated.push(elemPath);
  }

  let evName = "原告证据目录.docx";
  if (mode === "labor_arbitration") {
    evName = "申请人证据目录.docx";
  } else if (mode === "second_instance_defense") {
    evName = "被上诉人证据目录.docx";
  }
  const evPath = path.join(args.outdir, evName);
  await writeDoc(buildEvidenceCatalog(data, style, args), evPath);
  generated.push(evPath);

  const trialPath = path.join(args.outdir, "庭审陈述词与抗辩预判.docx");
  await writeDoc(buildTrialPrepDoc(data, style), trialPath);
  generated.push(trialPath);

  if (data.facts_and_reasons && data.facts_and_reasons.need_separate_facts_supplement) {
    const supPath = path.join(args.outdir, "事实与理由补充说明.docx");
    await writeDoc(buildFactsSupplementDoc(data, style), supPath);
    generated.push(supPath);
  }

  if (data.legal_comparison && Array.isArray(data.legal_comparison.statute_matrix) && data.legal_comparison.statute_matrix.length > 0) {
    const cmpPath = path.join(args.outdir, "法律适用与事实要件横向比对报告.docx");
    await writeDoc(buildLegalComparisonDoc(data, style), cmpPath);
    generated.push(cmpPath);
  }

  if (
    data.cross_examination &&
    ((Array.isArray(data.cross_examination.opposing_evidence_audits) &&
      data.cross_examination.opposing_evidence_audits.length > 0) ||
      (Array.isArray(data.cross_examination.opposing_precedents) &&
        data.cross_examination.opposing_precedents.length > 0))
  ) {
    const cePath = path.join(args.outdir, "二审质证意见与另案反向检索报告.docx");
    await writeDoc(buildCrossExaminationDoc(data, style), cePath);
    generated.push(cePath);
  }

  console.log(JSON.stringify({ ok: true, mode, generated }, null, 2));
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
