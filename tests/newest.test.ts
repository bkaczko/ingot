import { test } from "node:test";
import assert from "node:assert/strict";
import type { TFile, Vault } from "obsidian";
import { ChangedMeanwhile, fingerprint, guarded, onNewest, settle } from "../src/newest";

const file = {} as TFile;
const enc = (s: string) => new TextEncoder().encode(s).buffer as ArrayBuffer;

/** A vault of one file, its text, which `during` can change while a save is being worked out. */
function setup(text: string) {
	const state = { text };
	const vault = {
		readBinary: () => Promise.resolve(enc(state.text)),
		modifyBinary: (_: TFile, data: ArrayBuffer) => { state.text = new TextDecoder().decode(data); return Promise.resolve(); },
	} as unknown as Vault;
	let written = 0;
	const add = (what: string, during: () => void, again = () => {}) => onNewest(async () => {
		const before = state.text;
		const was = fingerprint(new Uint8Array(enc(before)));
		during();
		await guarded(vault, was, (now) => { written = now; }).modifyBinary(file, enc(`${before}+${what}`));
	}, again);
	return { state, add, written: () => written };
}

test("a change from outside while a save is worked out is kept, and the save made on top of it", async () => {
	const { state, add, written } = setup("a");
	let times = 0, again = 0;
	await add("mine", () => { if (!times++) state.text = "a+sync"; }, () => { again++; });
	assert.equal(state.text, "a+sync+mine");
	assert.deepEqual([times, again], [2, 1]);
	assert.equal(written(), fingerprint(new Uint8Array(enc("a+sync+mine"))));
});

test("a file that keeps changing is left as it is, with a reason", async () => {
	const { state, add } = setup("a");
	let times = 0;
	await assert.rejects(add("mine", () => { state.text = `sync ${++times}`; }), ChangedMeanwhile);
	assert.equal(state.text, "sync 4");
});

test("any other error stops a save at once", async () => {
	const { state, add } = setup("a");
	let times = 0;
	await assert.rejects(add("mine", () => { times++; throw new Error("no"); }), /no/);
	assert.deepEqual([times, state.text], [1, "a"]);
});

test("quitting or converting saves what's being typed, and waits for saves that lead to more", async () => {
	let left = 0;
	const log: string[] = [];
	const editor = { get busy() { return left > 0; }, idle: () => { left--; log.push("saved"); return Promise.resolve(); } };
	await settle([{ finishEdit: () => { left = 2; log.push("typed"); } }], editor);
	assert.deepEqual(log, ["typed", "saved", "saved"]);
});
