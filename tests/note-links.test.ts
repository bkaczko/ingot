import { test } from "node:test";
import assert from "node:assert/strict";
import { relinked, withoutFences } from "../src/note-links";

const rename = (text: string, to = "New") => relinked(text, to, (spec) => spec.replace("#Old!", `#${to}!`));

test("a renamed sheet's links, embeds and cell values follow, in Markdown's own links too", () => {
	assert.equal(rename("[[B.xlsx#Old!A1]] ![[B.xlsx#Old!A1:B2|x]] `cell: B.xlsx#Old!A1`"), "[[B.xlsx#New!A1]] ![[B.xlsx#New!A1:B2|x]] `cell: B.xlsx#New!A1`");
	assert.equal(rename("[Rent](B.xlsx#Old!A1) ![](<My B.xlsx#Old!A1>) [w](https://x.com/#Old!A1)", "New (1)"), "[Rent](B.xlsx#New%20%281%29!A1) ![](<My B.xlsx#New (1)!A1>) [w](https://x.com/#Old!A1)");
	assert.equal(rename("| [[B.xlsx#Old!A1\\|x]] |"), "| [[B.xlsx#New!A1\\|x]] |");
});

test("code that only shows a link is left as it is", () => {
	for (const s of ["```\n[[B.xlsx#Old!A1]]\n`cell: B.xlsx#Old!A1`\n```", "> ~~~\n> [[B.xlsx#Old!A1]]\n> ~~~", "Type `[[B.xlsx#Old!A1]]`", "```\n[[B.xlsx#Old!A1]]"]) assert.equal(rename(s), s);
	assert.equal(rename("```\nx\n```\n[[B.xlsx#Old!A1]]"), "```\nx\n```\n[[B.xlsx#New!A1]]");
	assert.equal(rename("```not a block``` [[B.xlsx#Old!A1]]"), "```not a block``` [[B.xlsx#New!A1]]");
});

test("a name that would break a link or the code round a value isn't put in it", () => {
	assert.equal(rename("[[B.xlsx#Old!A1]] `cell: B.xlsx#Old!A1`", "P|L"), "[[B.xlsx#Old!A1]] `cell: B.xlsx#P|L!A1`");
	assert.equal(rename("`cell: B.xlsx#Old!A1`", "a`b"), "`cell: B.xlsx#Old!A1`");
});

test("a fence or a stray ` ends where its list item, quote or paragraph does, so later links still follow", () => {
	const link = "[[B.xlsx#Old!A1]]", now = "[[B.xlsx#New!A1]]";
	for (const s of ["- ```\n  a\n\n  b\n  ```\n- LINK", "- press ` once\n- LINK\n- press ` again", "one `\r\n\r\nLINK\r\n\r\ntwo `", "\\`LINK\\`", "> ```\n> a\nLINK", "# a `\n| ` | LINK |\n| ` |", "1. ```js\n   x\nLINK"]) assert.equal(rename(s.replace("LINK", link)), s.replace("LINK", now), s);
	const nested = `\`\`\`\`\n\`\`\`\n${link}\n\`\`\`\n${link}\n\`\`\`\`\n`;
	assert.equal(rename(nested + link), nested + now);
	assert.equal(rename("``a ` [[B.xlsx#Old!A1]] ``"), "``a ` [[B.xlsx#Old!A1]] ``");
	assert.equal(rename("`` cell: B.xlsx#Old!A1 ``"), "`` cell: B.xlsx#New!A1 ``");
	assert.equal(rename("[see]([[B.xlsx#Old!A1]])"), "[see]([[B.xlsx#New!A1]])");
	assert.equal(rename("[1](Book[1].xlsx#Old!A1)"), "[1](Book[1].xlsx#New!A1)");
	assert.equal(rename("[x](<B.xlsx#Old!A1>)", "a>b"), "[x](<B.xlsx#a%3Eb!A1>)");
	const long = "` `` ".repeat(20000) + "\nx\n" + "word [ ( ".repeat(20000), t = Date.now();
	assert.equal(rename(long), long);
	assert.ok(Date.now() - t < 3000);
});

test("a note's text without its code blocks", () => {
	assert.equal(withoutFences("a\n```\n`cell: x`\n```\nb `cell: y`"), "a\nb `cell: y`");
});

test("a moved workbook changes only cell values, not links, which Obsidian updates itself", () => {
	const move = (text: string) => relinked(text, "Money/B.xlsx", (spec) => spec.replace(/^Old\/B/, "Money/B"), true);
	assert.equal(move("[[Old/B.xlsx#S!A1]] `cell: Old/B.xlsx#S!A1` [r](Old/B.xlsx#S!A1) `[[Old/B.xlsx#S!A1]]`"), "[[Old/B.xlsx#S!A1]] `cell: Money/B.xlsx#S!A1` [r](Old/B.xlsx#S!A1) `[[Old/B.xlsx#S!A1]]`");
	assert.equal(move("```\n`cell: Old/B.xlsx#S!A1`\n```"), "```\n`cell: Old/B.xlsx#S!A1`\n```");
});
