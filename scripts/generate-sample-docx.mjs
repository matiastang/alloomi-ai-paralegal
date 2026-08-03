// Generates a synthetic sample contract .docx for the docx-preview spike.
// The contract text embeds every evidence string from issueSeed (DesignScreens.jsx)
// verbatim into the matching clause, so annotation marking can hit all 11 issues.
//
// Run:  node scripts/generate-sample-docx.mjs
import { Document, Packer, Paragraph, TextRun, AlignmentType } from "docx";
import { writeFileSync, mkdirSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const here = dirname(fileURLToPath(import.meta.url));
const outDir = resolve(here, "..", "public", "samples");
mkdirSync(outDir, { recursive: true });

// ---- style helpers (sizes are half-points) ----
const SERIF = "宋体";
const SANS = "黑体";

const title = (text) =>
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 240 },
    children: [new TextRun({ text, bold: true, size: 40, font: SANS })],
  });

const lead = (text) =>
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 360 },
    children: [new TextRun({ text, size: 22, font: SERIF, color: "5F6D80" })],
  });

const section = (text) =>
  new Paragraph({
    spacing: { before: 280, after: 120 },
    children: [new TextRun({ text, bold: true, size: 28, font: SANS })],
  });

const clause = (text) =>
  new Paragraph({
    spacing: { after: 120 },
    indent: { firstLine: 480 }, // ~2 char indent, typical for CN contracts
    children: [new TextRun({ text, size: 24, font: SERIF })],
  });

// ---- evidence strings copied verbatim from issueSeed (DesignScreens.jsx) ----
// Three of them (ISS-001/002/003) already carry the clause number prefix; the
// clause text below equals them exactly. The others are embedded as a substring
// of "X.Y <evidence>" so mark.js substring matching still hits them.
const E = {
  iss001:
    "8.2 在适用法律允许的最大范围内，乙方不对因本协议引起或与本协议有关的任何间接、附带、特殊、惩罚性或后果性损害承担责任。",
  iss002:
    "9.2 如发生可能影响甲方数据安全的事件，乙方应在发现事件后十（10）个工作日内向甲方发出书面通知。",
  iss003: "3.2 乙方应尽商业上合理努力保障服务稳定运行，并及时处理影响服务使用的问题。",
  iss004: "定制成果及相关知识产权的归属由双方另行协商确定。",
  iss005: "除非任一方提前通知，本协议将自动续展一年。",
  iss006: "服务上线即视为验收完成，甲方应支付全部费用。",
  iss007: "乙方可在全球范围内处理履约所需数据。",
  iss008: "乙方可委托第三方提供部分服务。",
  iss009: "协议终止后，乙方可删除相关数据。",
  iss010: "乙方可自行决定是否提供合规材料。",
  iss011: "双方通知可通过电子方式发送。",
};

// ---- document body (template literals so CJK quotes are safe) ----
const children = [
  title(`软件即服务采购与使用协议`),
  lead(`SaaS 服务采购合同（示例样本文档）`),

  clause(
    `本协议由云途科技有限公司（以下简称“甲方”）与启明云服务有限公司（以下简称“乙方”）于 2026 年 7 月 25 日在中华人民共和国上海市签订。双方经友好协商，就甲方采购乙方 SaaS 服务事宜达成如下协议：`,
  ),

  section(`1. 定义与解释`),
  clause(`1.1 “服务”指乙方提供的云协同平台及相关功能模块。`),
  clause(`1.2 “甲方数据”指甲方在使用服务过程中上传、产生或委托乙方处理的各类数据。`),
  clause(`1.3 本协议条款标题仅为方便阅读，不影响对条款的解释。`),

  section(`2. 服务内容`),
  clause(`2.1 乙方应按照本协议及附件约定，向甲方提供 SaaS 云服务、系统部署及必要的技术支持。`),
  clause(`2.2 服务的具体功能、配置与计费口径以附件一《服务说明》为准。`),

  section(`3. 服务水平`),
  clause(`3.1 乙方应保障服务稳定运行，指定专人对接甲方运维需求，并定期提供运行报告。`),
  clause(E.iss003), // ISS-003
  clause(`3.3 乙方应建立故障应急预案，并在发生重大故障时及时响应与处置。`),

  section(`4. 期限与续约`),
  clause(`4.1 本协议自双方授权代表签署之日起生效，初始期限为一年。`),
  clause(`4.2 任何一方可在期限届满前三十日书面通知对方不再续约。`),
  clause(`4.3 ` + E.iss005), // ISS-005

  section(`5. 费用与付款`),
  clause(`5.1 甲方应按附件二《费用清单》约定的金额与周期向乙方支付服务费用。`),
  clause(`5.2 ` + E.iss006), // ISS-006
  clause(`5.3 发票应在甲方付款后十个工作日内由乙方开具并送达。`),

  section(`6. 保密义务`),
  clause(`6.1 双方对在履约过程中获知的对方保密信息承担保密义务。`),
  clause(`6.2 保密义务在本协议终止后继续有效，期限为三年。`),
  clause(`6.3 保密信息不包括已经公开或非因违约而合法获取的信息。`),
  clause(`6.4 ` + E.iss008), // ISS-008

  section(`7. 知识产权`),
  clause(`7.1 ` + E.iss004), // ISS-004
  clause(`7.2 乙方保留其背景技术、通用能力及服务底层架构的知识产权。`),

  section(`8. 责任限制`),
  clause(`8.1 双方应按本协议约定履行义务，并就其违约行为承担相应责任。`),
  clause(E.iss001), // ISS-001 (evidence already includes the "8.2 " prefix)
  clause(
    `8.3 本条款不限制或排除任何一方因其重大过失、故意不当行为或违反数据保护法律应承担的责任。`,
  ),

  section(`9. 数据安全与合规`),
  clause(`9.1 乙方应采取与行业标准相符的技术与组织措施，保护甲方数据免受未经授权的访问、使用或披露。`),
  clause(E.iss002), // ISS-002 (evidence already includes the "9.2 " prefix)
  clause(`9.3 乙方应配合甲方完成数据保护影响评估，并提供必要的合规证明材料。`),
  clause(`9.4 乙方应至少每季度向甲方提供安全运维报告。`),
  clause(`9.5 ` + E.iss007), // ISS-007
  clause(`9.6 ` + E.iss010), // ISS-010

  section(`10. 协议终止`),
  clause(`10.1 出现法定或约定解除事由时，守约方有权书面通知对方解除本协议。`),
  clause(`10.2 ` + E.iss009), // ISS-009
  clause(`10.3 因终止产生的善后事项，双方应在三十日内完成交接。`),

  section(`11. 争议解决`),
  clause(`11.1 本协议的订立、效力、解释及争议解决均适用中华人民共和国法律。`),
  clause(
    `11.2 因本协议引起的或与本协议有关的任何争议，双方应友好协商；协商不成的，提交上海国际经济贸易仲裁委员会按其届时有效的仲裁规则仲裁。`,
  ),

  section(`12. 其他`),
  clause(`12.1 ` + E.iss011), // ISS-011
  clause(`12.2 本协议一式两份，双方各执一份，具有同等法律效力。`),
  clause(`12.3 本协议未尽事宜，双方可另行签订补充协议。`),
];

const doc = new Document({
  creator: "Alloomi spike",
  title: "软件即服务采购与使用协议",
  styles: {
    default: {
      document: { run: { font: SERIF, size: 24 } },
    },
  },
  sections: [{ properties: {}, children }],
});

const buffer = await Packer.toBuffer(doc);
const outPath = resolve(outDir, "saas-contract.docx");
writeFileSync(outPath, buffer);
console.log(`✓ wrote ${outPath} (${buffer.length} bytes)`);
console.log(`  evidence clauses embedded: 11 (ISS-001 ~ ISS-011)`);
