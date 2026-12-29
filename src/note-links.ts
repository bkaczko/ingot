const decoded = (s: string) => {
	try {
		return decodeURIComponent(s);
	} catch {
		return s;
	}
};

/** What a line can start with before its own text: quote marks and list markers. */
const BEFORE = /^(?:[ \t]*(?:>|(?:[-*+]|\d{1,9}[.)])(?=[ \t])))*[ \t]*/;

/**
 * A note's text put through `change` one paragraph, list item, heading or table row at a time, since code in a line ends
 * with it. Fenced code blocks, also those in lists and quotes, go through `code`.
 */
function mapText(text: string, change: (block: string) => string, code: (block: string) => string = (s) => s): string {
	let out = "", block = "", quoted = false;
	let fence: { mark: string; quoted: boolean; listed: boolean } | null = null;
	const flush = () => { out += change(block); block = ""; };
	for (const line of text.match(/[^\n]*\n|[^\n]+$/g) ?? []) {
		const inQuote = /^[ \t]*>/.test(line);
		if (fence && !(fence.quoted && !inQuote) && !(fence.listed && /^[^ \t\r\n]/.test(line))) {
			out += code(line);
			const end = /^[ \t>]*(`{3,}|~{3,})\s*$/.exec(line)?.[1];
			if (end?.startsWith(fence.mark)) fence = null;
			continue;
		}
		fence = null;
		const before = BEFORE.exec(line)![0], rest = line.slice(before.length), mark = /^(?:(`{3,})[^`]*$|(~{3,}))/.exec(rest);
		if (mark) {
			flush();
			fence = { mark: (mark[1] ?? mark[2])!, quoted: inQuote, listed: !inQuote && !!before.trim() };
			out += code(line);
			continue;
		}
		const alone = !rest.trim() || /^#{1,6}\s/.test(rest) || rest.startsWith("|");
		if (alone || inQuote !== quoted || before.replace(/>/g, "").trim()) flush();
		quoted = inQuote;
		block += line;
		if (alone) flush();
	}
	flush();
	return out;
}

/** A note's text without its fenced code blocks, where `cell:` is just text. */
export const withoutFences = (text: string): string => mapText(text, (s) => s, () => "");

/** A note's text with each target in it (`Book.xlsx#Sheet!A1`) put through `fix`, after a sheet got the name `to`. Code that only shows a link is left, and with `cells`, everything but `cell:` values. */
export function relinked(text: string, to: string, fix: (spec: string) => string, cells = false): string {
	const markdown = (m: string, target: string) => {
		const angled = target.startsWith("<"), raw = angled ? target.slice(1, -1) : target, hash = raw.indexOf("#");
		if (hash < 0 || /^[a-z][\w+.-]*:/i.test(raw)) return m;
		const was = decoded(raw), now = fix(was);
		if (now === was) return m;
		const book = raw.slice(0, hash + 1), rest = now.slice(now.indexOf("#") + 1);
		if (angled) return `](<${book}${rest.replace(/%(?=[\da-f]{2})|[<>]/gi, encodeURIComponent)}>`;
		return `](${book}${encodeURI(rest).replace(/#/g, "%23").replace(/\(/g, "%28").replace(/\)/g, "%29")}`;
	};
	return mapText(text, (block) => {
		if (!block.includes("#")) return block;
		// An escaped character, a run of `, a link or embed, or the target of one of Markdown's own links.
		const token = /\\[\\`]|`+|(!?\[\[)([^\]|\n]+)|\]\((<[^<>\n]+>|(?![^\s()<>]*(?:\[\[|`))[^\s()<>]+)/g;
		const runs = Array.from(block.matchAll(/`+/g), (m) => ({ at: m.index, length: m[0].length }));
		const unclosed = new Set<number>();
		let out = "", last = 0, next = 0;
		for (let m = token.exec(block); m; m = token.exec(block)) {
			out += block.slice(last, m.index);
			last = token.lastIndex;
			if (cells && !m[0].startsWith("`")) out += m[0];
			else if (m[2] !== undefined) out += to.includes("|") ? m[0] : m[1]! + fix(m[2]); // a | would start the text to show
			else if (m[3] !== undefined) out += markdown(m[0], m[3]);
			else if (m[0].startsWith("`") && !unclosed.has(m[0].length)) {
				while (next < runs.length && runs[next]!.at < last) next++;
				const end = runs.slice(next).find((r) => r.length === m[0].length);
				if (!end) {
					unclosed.add(m[0].length);
					out += m[0];
					continue;
				}
				const code = block.slice(last, end.at), cell = /^(\s*cell:\s*)([\s\S]+)$/i.exec(code);
				// A name with a ` in it would end the code early.
				out += m[0] + (cell && !to.includes("`") ? cell[1]! + fix(cell[2]!) : code) + m[0];
				last = token.lastIndex = end.at + end.length;
			} else out += m[0];
		}
		return out + block.slice(last);
	});
}
