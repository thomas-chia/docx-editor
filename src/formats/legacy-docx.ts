/* Builds a clean .docx package from the blocks read out of a legacy .doc. */
import JSZip from "jszip";
import { W } from "../engine";
import { LegacyBlock, LegacyPara, LegacyRun } from "./legacy-doc";

const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!)
	// characters XML 1.0 cannot carry
	.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/g, "");

function run(r: LegacyRun): string {
	let rPr = "";
	if (r.b) rPr += "<w:b/><w:bCs/>";
	if (r.i) rPr += "<w:i/><w:iCs/>";
	if (r.s) rPr += "<w:strike/>";
	if (r.u) rPr += '<w:u w:val="single"/>';
	const pr = rPr ? `<w:rPr>${rPr}</w:rPr>` : "";
	if (r.tab) return `<w:r>${pr}<w:tab/></w:r>`;
	if (r.br) return `<w:r>${pr}<w:br${r.br === "page" ? ' w:type="page"' : ""}/></w:r>`;
	if (!r.text) return "";
	return `<w:r>${pr}<w:t xml:space="preserve">${esc(r.text)}</w:t></w:r>`;
}

function para(p: LegacyPara): string {
	const ppr = p.heading ? `<w:pPr><w:pStyle w:val="Heading${p.heading}"/></w:pPr>` : "";
	return `<w:p>${ppr}${p.runs.map(run).join("")}</w:p>`;
}

const TEXT_WIDTH = 9360; // twips between 1 inch margins on Letter

function tableXml(rows: LegacyPara[][][]): string {
	const cols = Math.max(1, ...rows.map((r) => r.length));
	const w = Math.floor(TEXT_WIDTH / cols);
	const grid = Array.from({ length: cols }, () => `<w:gridCol w:w="${w}"/>`).join("");
	const border = ["top", "left", "bottom", "right", "insideH", "insideV"].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join("");
	const trs = rows.map((cells) => {
		const tcs = cells.map((ps, k) => {
			// a row with fewer cells than the grid spans its last cell so the table stays rectangular
			const span = k === cells.length - 1 && cells.length < cols ? cols - cells.length + 1 : 1;
			const tcPr = `<w:tcPr><w:tcW w:w="${w * span}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ""}</w:tcPr>`;
			return `<w:tc>${tcPr}${(ps.length ? ps : [{ type: "p", runs: [] } as LegacyPara]).map(para).join("")}</w:tc>`;
		});
		return `<w:tr>${tcs.join("")}</w:tr>`;
	});
	return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${border}</w:tblBorders><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${trs.join("")}</w:tbl>`;
}

export async function legacyBlocksToDocx(blocks: LegacyBlock[]): Promise<Uint8Array> {
	const body: string[] = [];
	for (let i = 0; i < blocks.length; i++) {
		const b = blocks[i];
		if (b.type === "p") body.push(para(b));
		else if (b.rows.length) {
			body.push(tableXml(b.rows));
			// Word needs a paragraph between two tables and before the section properties
			if (i === blocks.length - 1 || blocks[i + 1].type === "table") body.push("<w:p/>");
		}
	}
	if (!body.length) body.push("<w:p/>");
	const decl = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
	const zip = new JSZip();
	zip.file("[Content_Types].xml", decl + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
	zip.file("_rels/.rels", decl + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
	zip.file("word/_rels/document.xml.rels", decl + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
	const sizes = [32, 26, 24, 22, 22, 22, 22, 22, 22];
	const headings = sizes.map((sz, k) => `<w:style w:type="paragraph" w:styleId="Heading${k + 1}"><w:name w:val="heading ${k + 1}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="${k === 0 ? 360 : 240}" w:after="80"/><w:outlineLvl w:val="${k}"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr></w:style>`).join("");
	zip.file("word/styles.xml", decl + `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="SimSun" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>${headings}<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>`);
	zip.file("word/document.xml", decl + `<w:document xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${body.join("")}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`);
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
