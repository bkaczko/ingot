// Runs IronCalc off the main thread. Heavy workbooks can take seconds or minutes to recalculate; in a worker that can't
// freeze Obsidian, and the plugin can stop it when it runs too long.
import { Calculator } from "./calc";
import type { CalcRequest, CalcResponse } from "./calc-client";
import type { Cell, Sheet, Workbook } from "./xlsx";

let calc: Calculator | null = null;

function revive(wb: CalcRequest & { type: "load" }): Workbook {
	return {
		names: wb.names,
		date1904: wb.date1904,
		...wb.links ? { links: wb.links } : {},
		...wb.pivots ? { pivots: wb.pivots } : {},
		...wb.tables ? { tables: wb.tables } : {},
		sheets: wb.sheets.map((s): Sheet => ({ name: s.name, rows: 0, cols: 0, ...s.hiddenRows?.length ? { hiddenRows: new Set(s.hiddenRows) } : {}, ...s.filters?.length ? { filters: s.filters } : {}, ...s.merges?.length ? { merges: s.merges } : {}, ...s.dataTables?.length ? { dataTables: s.dataTables } : {}, cells: new Map(s.cells.map(([ref, value, formula, spill, dynamic]): [string, Cell] => [ref, { value, text: "", formula: formula ?? undefined, ...(spill ? { spill } : {}), ...(dynamic ? { dynamic } : {}) }])) })),
	};
}

self.onmessage = (evt: MessageEvent<CalcRequest>) => {
	const req = evt.data;
	const reply = (r: Omit<CalcResponse, "id">) => self.postMessage({ id: req.id, ...r });
	try {
		if (req.type === "load") {
			calc?.free();
			calc = new Calculator(revive(req), req.frozen, req.timeZone);
			reply({ ok: true });
		} else if (req.type === "evaluate") {
			if (!calc) throw new Error("No workbook loaded.");
			reply({ ok: true, results: calc.evaluate(req.formulas, req.sheet) });
		} else if (req.type === "thaw") {
			if (!calc) throw new Error("No workbook loaded.");
			reply({ ok: true, changed: calc.thaw() });
		} else if (req.type === "results") {
			if (!calc) throw new Error("No workbook loaded.");
			reply({ ok: true, arrays: req.values ? calc.arrays() : undefined, changed: calc.results(req.values) });
		} else if (req.type === "set") {
			if (!calc) throw new Error("No workbook loaded.");
			calc.setMany(req.sheet, req.inputs);
			const values = req.inputs.map(({ ref }) => ({ value: calc!.value(req.sheet, ref), isError: calc!.isError(req.sheet, ref) }));
			const arrays = calc.arrays();
			reply({ ok: true, values, arrays, changed: calc.changedFormulaCells() });
		}
	} catch (e) {
		reply({ ok: false, error: (e as Error).message });
	}
};
