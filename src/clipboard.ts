// Cells on the clipboard, in the forms spreadsheet apps exchange: tab-separated text (Excel, Google Sheets, Numbers) and
// an HTML table (notes, documents; Obsidian turns it into a Markdown table).

/** Tab-separated rows, quoting a value that holds a tab, line break or quote, as Excel does. */
export function toTsv(rows: string[][]): string {
	return rows.map((r) => r.map((v) => (/[\t\n\r"]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v)).join("\t")).join("\n");
}

/** Reads tab-separated text back into rows, undoing Excel's quoting. A trailing line break doesn't add a row. */
export function parseTsv(text: string): string[][] {
	const s = text.replace(/\r\n?/g, "\n");
	const rows: string[][] = [];
	let row: string[] = [];
	let i = 0;
	while (i <= s.length) {
		let value = "";
		if (s[i] === '"') {
			// A quoted value runs to the next quote that isn't doubled, then must end the value.
			let j = i + 1;
			let buf = "";
			let closed = false;
			while (j < s.length) {
				if (s[j] === '"') {
					if (s[j + 1] === '"') { buf += '"'; j += 2; continue; }
					closed = true;
					j++;
					break;
				}
				buf += s[j++];
			}
			if (closed && (j >= s.length || s[j] === "\t" || s[j] === "\n")) {
				value = buf;
				i = j;
			} else {
				// Not a quoted value after all (a stray quote): take the text as written.
				const end = nextBreak(s, i);
				value = s.slice(i, end);
				i = end;
			}
		} else {
			const end = nextBreak(s, i);
			value = s.slice(i, end);
			i = end;
		}
		row.push(value);
		if (i >= s.length) {
			rows.push(row);
			break;
		}
		if (s[i] === "\n") {
			rows.push(row);
			row = [];
			if (i === s.length - 1) break;
		}
		i++;
	}
	return rows;
}

function nextBreak(s: string, from: number): number {
	for (let i = from; i < s.length; i++) if (s[i] === "\t" || s[i] === "\n") return i;
	return s.length;
}

const escape = (v: string) => v.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** An HTML table of the rows; the first row is the header, which is how a Markdown table reads. */
export function toHtml(rows: string[][]): string {
	const cell = (tag: string, v: string) => `<${tag}>${escape(v).replace(/\n/g, "<br>")}</${tag}>`;
	const [head, ...body] = rows;
	if (!head) return "";
	return `<meta charset="utf-8"><table><thead><tr>${head.map((v) => cell("th", v)).join("")}</tr></thead><tbody>${body.map((r) => `<tr>${r.map((v) => cell("td", v)).join("")}</tr>`).join("")}</tbody></table>`;
}
