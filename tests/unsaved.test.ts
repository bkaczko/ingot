import { test } from "node:test";
import assert from "node:assert/strict";
import { dropUnsaved, keepUnsaved, leftUnsaved, renameUnsaved } from "../src/unsaved";

test("what was being typed when Obsidian closed is offered the next time, until it's saved or let go", () => {
	let held: unknown = null;
	const app = { loadLocalStorage: () => (held === null ? null : JSON.parse(held as string)), saveLocalStorage: (_: string, v: unknown) => { held = v === null ? null : JSON.stringify(v); } };
	const a = { sheet: "S", ref: "B2", text: "12" };
	keepUnsaved(app, "a.xlsx", a, "old");
	keepUnsaved(app, "b.xlsx", { ...a, text: "x" }, "old");
	assert.equal(leftUnsaved(app, "a.xlsx", "old"), null); // still being typed
	assert.deepEqual(leftUnsaved(app, "a.xlsx", "new"), a);
	dropUnsaved(app, "a.xlsx", { ...a, text: "1" });
	assert.deepEqual(leftUnsaved(app, "a.xlsx", "new"), a); // typed on since
	renameUnsaved(app, "a.xlsx", "c.xlsx");
	assert.deepEqual([leftUnsaved(app, "a.xlsx", "new"), leftUnsaved(app, "c.xlsx", "new")], [null, a]);
	dropUnsaved(app, "c.xlsx", a);
	dropUnsaved(app, "b.xlsx");
	assert.equal(held, null);
	held = JSON.stringify({ "a.xlsx": { ...a, run: "old", at: 1 }, "b.xlsx": 5 });
	keepUnsaved(app, "c.xlsx", a, "old");
	assert.equal(leftUnsaved(app, "a.xlsx", "new"), null); // a month old
});
