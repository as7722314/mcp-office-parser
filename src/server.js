import {
	McpServer,
	ResourceTemplate,
} from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { z } from "zod";
import { stat, readFile, writeFile, readdir } from "fs/promises";
import { join, extname, basename } from "path";
import { homedir } from "os";

import { assertSafePath } from "./utils.js";
import { parseOdt, parseOds, parseOdp } from "./parsers/odf.js";
import {
	parseDocx,
	parseXlsx,
	parsePptx,
	parseDocxToMarkdown,
} from "./parsers/ooxml.js";
import { parseTxt, parseCsv, parseMd } from "./parsers/text.js";
import { parsePdf } from "./parsers/pdf.js";
import { createOdt, createOds, createOdp, insertTextOdt } from "./writers/odf.js";
import { createDocx, createXlsx, insertTextDocx, insertTableDocx } from "./writers/ooxml.js";
import { createPdf } from "./writers/pdf.js";
import {
	createMd,
	textToMarkdown,
	tableToMarkdown,
} from "./writers/markdown.js";

const SUPPORTED_EXTENSIONS = [
	".odt",
	".ods",
	".odp",
	".pdf",
	".docx",
	".xlsx",
	".pptx",
	".doc",
	".xls",
	".ppt",
	".txt",
	".csv",
	".md",
];

async function getFileInfo(filePath) {
	try {
		const s = await stat(filePath);
		return {
			path: filePath,
			filename: basename(filePath),
			format: extname(filePath).toLowerCase().slice(1),
			size_bytes: s.size,
			modified_time: s.mtime.toISOString(),
			exists: true,
		};
	} catch {
		return { path: filePath, exists: false };
	}
}

async function extractText(filePath) {
	const ext = extname(filePath).toLowerCase();
	if (ext === ".pdf") return (await parsePdf(filePath)).text;
	if (ext === ".odt") return (await parseOdt(filePath)).text;
	if (ext === ".odp") return (await parseOdp(filePath)).text;
	if (ext === ".docx" || ext === ".doc")
		return (await parseDocx(filePath)).text;
	if (ext === ".pptx") return (await parsePptx(filePath)).text;
	if (ext === ".md") return (await parseMd(filePath)).text;
	if (ext === ".csv") {
		const { data } = await parseCsv(filePath);
		return data.map((r) => r.join(",")).join("\n");
	}
	if (ext === ".ods") {
		const { data } = await parseOds(filePath);
		return data.map((r) => r.join("\t")).join("\n");
	}
	if (ext === ".xlsx") {
		const { data } = await parseXlsx(filePath);
		return data.map((r) => r.join("\t")).join("\n");
	}
	return (await parseTxt(filePath)).text;
}

async function findDocuments(searchPath) {
	const paths = searchPath
		? [searchPath]
		: [
				join(homedir(), "Documents"),
				join(homedir(), "Desktop"),
				process.cwd(),
			];

	const found = [];
	for (const dir of paths) {
		try {
			const files = await readdir(dir, { recursive: true });
			for (const f of files) {
				const ext = extname(f).toLowerCase();
				if (SUPPORTED_EXTENSIONS.includes(ext)) {
					found.push(join(dir, f));
				}
			}
		} catch (err) {
			console.error(`[mcp-office-parser] Cannot read directory ${dir}:`, err.message);
		}
	}
	return [...new Set(found)];
}

function countStats(text) {
	const words = text.trim() ? text.trim().split(/\s+/) : [];
	const lines = text.split("\n");
	const sentences = text.split(/[.!?]+/).filter((s) => s.trim());
	const paragraphs = text.split(/\n\s*\n/).filter((p) => p.trim());
	const wordCount = words.length;
	const charCount = text.length;
	const sentenceCount = sentences.length;
	const avgWordsPerSentence =
		sentenceCount > 0
			? Math.round((wordCount / sentenceCount) * 10) / 10
			: 0;
	const avgCharsPerWord =
		wordCount > 0 ? Math.round((charCount / wordCount) * 10) / 10 : 0;
	return {
		word_count: wordCount,
		character_count: charCount,
		line_count: lines.length,
		paragraph_count: paragraphs.length,
		sentence_count: sentenceCount,
		average_words_per_sentence: avgWordsPerSentence,
		average_chars_per_word: avgCharsPerWord,
	};
}

export async function startServer() {
	const server = new McpServer({
		name: "mcp-libre",
		version: "1.5.2",
	});

	server.tool(
		"get_document_info",
		{ path: z.string().describe("Path to the document") },
		async ({ path: filePath }) => {
			try {
				await assertSafePath(filePath);
				const info = await getFileInfo(filePath);
				return {
					content: [
						{ type: "text", text: JSON.stringify(info, null, 2) },
					],
				};
			} catch (err) {
				return {
					content: [{ type: "text", text: `Error: ${err.message}` }],
					isError: true,
				};
			}
		},
	);

	server.tool(
		"read_document_text",
		{ path: z.string().describe("Path to the document") },
		async ({ path: filePath }) => {
			try {
				await assertSafePath(filePath);
				const text = await extractText(filePath);
				const stats = countStats(text);
				return {
					content: [
						{
							type: "text",
							text: JSON.stringify(
								{
									content: text,
									word_count: stats.word_count,
									char_count: stats.character_count,
								},
								null,
								2,
							),
						},
					],
				};
			} catch (err) {
				return {
					content: [{ type: "text", text: `Error: ${err.message}` }],
					isError: true,
				};
			}
		},
	);

	server.tool(
		"read_spreadsheet_data",
		{
			path: z.string(),
			sheet_name: z.string().optional(),
			max_rows: z.number().optional().default(100),
		},
		async ({ path: filePath, sheet_name, max_rows }) => {
			try {
				await assertSafePath(filePath);
				const ext = extname(filePath).toLowerCase();
				let result;
				if (ext === ".ods")
					result = await parseOds(filePath, sheet_name, max_rows);
				else if (ext === ".xlsx")
					result = await parseXlsx(filePath, sheet_name, max_rows);
				else if (ext === ".csv") result = await parseCsv(filePath);
				else
					throw new Error(
						`Unsupported format for spreadsheet: ${ext}`,
					);
				return {
					content: [
						{ type: "text", text: JSON.stringify(result, null, 2) },
					],
				};
			} catch (err) {
				return {
					content: [{ type: "text", text: `Error: ${err.message}` }],
					isError: true,
				};
			}
		},
	);

	server.tool(
		"create_document",
		{
			path: z.string(),
			doc_type: z.enum([
				"writer",
				"calc",
				"impress",
				"docx",
				"xlsx",
				"md",
			]),
			content: z.string().optional().default(""),
		},
		async ({ path: filePath, doc_type, content }) => {
			try {
				await assertSafePath(filePath);
				if (doc_type === "writer")
					await createOdt(filePath, content);
				else if (doc_type === "impress")
					await createOdp(filePath, content);
				else if (doc_type === "calc") await createOds(filePath, []);
				else if (doc_type === "docx")
					await createDocx(filePath, content);
				else if (doc_type === "xlsx") await createXlsx(filePath, []);
				else if (doc_type === "md") await createMd(filePath, content);
				const info = await getFileInfo(filePath);
				return {
					content: [
						{ type: "text", text: JSON.stringify(info, null, 2) },
					],
				};
			} catch (err) {
				return {
					content: [{ type: "text", text: `Error: ${err.message}` }],
					isError: true,
				};
			}
		},
	);

	server.tool(
		"insert_text_at_position",
		{
			path: z.string(),
			text: z.string(),
			position: z
				.enum(["start", "end", "replace"])
				.optional()
				.default("end"),
		},
		async ({ path: filePath, text, position }) => {
			try {
				await assertSafePath(filePath);
				const ext = extname(filePath).toLowerCase();
				if (ext === ".odt")
					await insertTextOdt(filePath, text, position);
				else if (ext === ".docx")
					await insertTextDocx(filePath, text, position);
				else {
					let existing = "";
					try {
						existing = await readFile(filePath, "utf-8");
					} catch {}
					let combined;
					if (position === "start") combined = text + "\n" + existing;
					else if (position === "replace") combined = text;
					else combined = existing + "\n" + text;
					await writeFile(filePath, combined, "utf-8");
				}
				const info = await getFileInfo(filePath);
				return {
					content: [
						{ type: "text", text: JSON.stringify(info, null, 2) },
					],
				};
			} catch (err) {
				return {
					content: [{ type: "text", text: `Error: ${err.message}` }],
					isError: true,
				};
			}
		},
	);

	server.tool(
		"list_documents",
		{ search_path: z.string().optional() },
		async ({ search_path }) => {
			try {
				if (search_path) await assertSafePath(search_path);
				const docs = await findDocuments(search_path);
				return {
					content: [
						{ type: "text", text: JSON.stringify(docs, null, 2) },
					],
				};
			} catch (err) {
				return {
					content: [{ type: "text", text: `Error: ${err.message}` }],
					isError: true,
				};
			}
		},
	);

	server.tool(
		"search_documents",
		{
			query: z.string(),
			search_path: z.string().optional(),
		},
		async ({ query, search_path }) => {
			try {
				if (search_path) await assertSafePath(search_path);
				const docs = await findDocuments(search_path);
				const results = [];
				for (const docPath of docs) {
					try {
						const text = await extractText(docPath);
						const idx = text
							.toLowerCase()
							.indexOf(query.toLowerCase());
						if (idx >= 0) {
							const start = Math.max(0, idx - 100);
							const end = Math.min(text.length, idx + 100);
							results.push({
								path: docPath,
								filename: basename(docPath),
								format: extname(docPath).toLowerCase().slice(1),
								word_count: countStats(text).word_count,
								match_context: text.slice(start, end),
							});
						}
					} catch (err) {
						console.error(`[mcp-office-parser] Cannot parse ${docPath}:`, err.message);
					}
				}
				return {
					content: [
						{
							type: "text",
							text: JSON.stringify(results, null, 2),
						},
					],
				};
			} catch (err) {
				return {
					content: [{ type: "text", text: `Error: ${err.message}` }],
					isError: true,
				};
			}
		},
	);

	server.tool(
		"get_document_statistics",
		{ path: z.string() },
		async ({ path: filePath }) => {
			try {
				await assertSafePath(filePath);
				const [info, text] = await Promise.all([
					getFileInfo(filePath),
					extractText(filePath),
				]);
				const stats = countStats(text);
				return {
					content: [
						{
							type: "text",
							text: JSON.stringify(
								{ file_info: info, content_stats: stats },
								null,
								2,
							),
						},
					],
				};
			} catch (err) {
				return {
					content: [{ type: "text", text: `Error: ${err.message}` }],
					isError: true,
				};
			}
		},
	);

	server.tool(
		"convert_document",
		{
			source_path: z.string(),
			target_path: z.string(),
			target_format: z.string(),
		},
		async ({ source_path, target_path, target_format }) => {
			const source_format = extname(source_path).toLowerCase().slice(1);
			try {
				await assertSafePath(source_path);
				await assertSafePath(target_path);
				const text = await extractText(source_path);
				const fmt = target_format.toLowerCase().replace(/^\./, "");
				if (fmt === "txt") await writeFile(target_path, text, "utf-8");
				else if (fmt === "md") {
					const ext = extname(source_path).toLowerCase();
					const isSpreadsheet = [".ods", ".xlsx", ".csv"].includes(
						ext,
					);
					const isDocx = [".docx", ".doc"].includes(ext);
					let mdContent;
					if (isSpreadsheet) {
						let data;
						if (ext === ".ods")
							({ data } = await parseOds(source_path));
						else if (ext === ".xlsx")
							({ data } = await parseXlsx(source_path));
						else ({ data } = await parseCsv(source_path));
						mdContent = tableToMarkdown(data);
					} else if (isDocx) {
						mdContent = await parseDocxToMarkdown(source_path);
					} else {
						mdContent = textToMarkdown(text);
					}
					await createMd(target_path, mdContent);
				} else if (fmt === "html") {
					const escaped = text
						.replace(/&/g, "&amp;")
						.replace(/</g, "&lt;")
						.replace(/>/g, "&gt;");
					const paras = escaped
						.split("\n")
						.map((l) => `<p>${l}</p>`)
						.join("\n");
					await writeFile(
						target_path,
						`<!DOCTYPE html><html><head><meta charset="utf-8"><title>Document</title></head><body>\n${paras}\n</body></html>`,
						"utf-8",
					);
				} else if (fmt === "pdf") await createPdf(target_path, text);
				else if (fmt === "odt") await createOdt(target_path, text);
				else if (fmt === "docx") await createDocx(target_path, text);
				else if (fmt === "ods")
					await createOds(
						target_path,
						text.split("\n").map((l) => [l]),
					);
				else if (fmt === "xlsx")
					await createXlsx(
						target_path,
						text.split("\n").map((l) => [l]),
					);
				else if (fmt === "csv") {
					const rows = text
						.split("\n")
						.map((l) =>
							l.includes(",") ? `"${l.replace(/"/g, '""')}"` : l,
						);
					await writeFile(target_path, rows.join("\n"), "utf-8");
				} else throw new Error(`Unsupported target format: ${fmt}`);
				return {
					content: [
						{
							type: "text",
							text: JSON.stringify(
								{
									source_path,
									target_path,
									source_format,
									target_format: fmt,
									success: true,
								},
								null,
								2,
							),
						},
					],
				};
			} catch (err) {
				return {
					content: [
						{
							type: "text",
							text: JSON.stringify(
								{
									source_path,
									target_path,
									source_format,
									target_format,
									success: false,
									error_message: err.message,
								},
								null,
								2,
							),
						},
					],
					isError: true,
				};
			}
		},
	);

	server.tool(
		"insert_table_docx",
		{
			path: z.string().describe("Path to the .docx file (created if it does not exist)"),
			rows: z.array(z.array(z.string())).describe("Table data as a 2D array; the first row is typically the header"),
			position: z.enum(["start", "end"]).optional().default("end"),
		},
		async ({ path: filePath, rows, position }) => {
			try {
				await assertSafePath(filePath);
				await insertTableDocx(filePath, rows, position);
				const info = await getFileInfo(filePath);
				return {
					content: [
						{ type: "text", text: JSON.stringify(info, null, 2) },
					],
				};
			} catch (err) {
				return {
					content: [{ type: "text", text: `Error: ${err.message}` }],
					isError: true,
				};
			}
		},
	);

	server.tool(
		"merge_text_documents",
		{
			document_paths: z.array(z.string()),
			output_path: z.string(),
			separator: z.string().optional().default("\n\n---\n\n"),
		},
		async ({ document_paths, output_path, separator }) => {
			try {
				await Promise.all(document_paths.map((p) => assertSafePath(p)));
				await assertSafePath(output_path);
				const texts = await Promise.all(
					document_paths.map((p) =>
						extractText(p).catch((err) => {
							console.error(`[mcp-office-parser] Cannot read ${p}:`, err.message);
							return "";
						}),
					),
				);
				const merged = texts.join(separator);
				const ext = extname(output_path).toLowerCase();
				if (ext === ".odt") await createOdt(output_path, merged);
				else if (ext === ".docx") await createDocx(output_path, merged);
				else if (ext === ".pdf") await createPdf(output_path, merged);
				else if (ext === ".md") await createMd(output_path, merged);
				else await writeFile(output_path, merged, "utf-8");
				const info = await getFileInfo(output_path);
				return {
					content: [
						{ type: "text", text: JSON.stringify(info, null, 2) },
					],
				};
			} catch (err) {
				return {
					content: [{ type: "text", text: `Error: ${err.message}` }],
					isError: true,
				};
			}
		},
	);

	server.resource("documents", "documents://", async () => {
		const docs = await findDocuments().catch(() => []);
		return {
			contents: [
				{
					uri: "documents://",
					mimeType: "application/json",
					text: JSON.stringify(docs, null, 2),
				},
			],
		};
	});

	server.resource(
		"document",
		new ResourceTemplate("document://{path}", { list: undefined }),
		async (uri, { path: filePath }) => {
			try {
				await assertSafePath(filePath);
				const text = await extractText(filePath);
				return {
					contents: [{ uri: uri.href, mimeType: "text/plain", text }],
				};
			} catch (err) {
				return {
					contents: [
						{
							uri: uri.href,
							mimeType: "text/plain",
							text: `Error: ${err.message}`,
						},
					],
				};
			}
		},
	);

	const transport = new StdioServerTransport();
	await server.connect(transport);
}
