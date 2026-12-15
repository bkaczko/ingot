const PATTERN = new TextEncoder().encode("xl/charts/");

/** Whether a workbook has any charts, without unzipping it: zip files list their parts' names uncompressed. Quick enough
 *  to run on every save, so a workbook without charts never starts the chart worker. */
export function hasCharts(data: Uint8Array): boolean {
	const first = PATTERN[0]!;
	outer: for (let i = data.indexOf(first); i !== -1 && i <= data.length - PATTERN.length; i = data.indexOf(first, i + 1)) {
		for (let k = 1; k < PATTERN.length; k++) if (data[i + k] !== PATTERN[k]) continue outer;
		return true;
	}
	return false;
}
