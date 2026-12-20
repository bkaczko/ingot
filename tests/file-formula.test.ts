import { test } from "node:test";
import assert from "node:assert/strict";
import { fromFileFormula, toFileFormula } from "../src/file-formula";

/** [as stored in the file, as typed] */
const PAIRS: [string, string][] = [
	["SUM(A1:A3)", "SUM(A1:A3)"],
	["_xlfn.XLOOKUP(A1,B:B,C:C)", "XLOOKUP(A1,B:B,C:C)"],
	["_xlfn.NORM.S.DIST(0,TRUE)+_xlfn.GAMMA.DIST(1,2,3,TRUE)", "NORM.S.DIST(0,TRUE)+GAMMA.DIST(1,2,3,TRUE)"],
	["_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A1:A9,B1:B9>0))", "SORT(FILTER(A1:A9,B1:B9>0))"],
	["_xlfn.LET(_xlpm.rate,0.07,_xlpm.base,B2,_xlpm.base*(1+_xlpm.rate))", "LET(rate,0.07,base,B2,base*(1+rate))"],
	["_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))", "MAP(A1:A3,LAMBDA(v,v*2))"],
	["_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(2))", "LET(f,LAMBDA(x,x+1),f(2))"],
	["_xlfn.SINGLE(A1:A3)*2", "@A1:A3*2"],
	["_xlfn.SINGLE(Sheet2!A1:A3)", "@Sheet2!A1:A3"],
	["SUM(_xlfn.ANCHORARRAY(E1))", "SUM(E1#)"],
	["SUM(_xlfn.ANCHORARRAY('My sheet'!$E$1))", "SUM('My sheet'!$E$1#)"],
	["IF(A1=\"_xlfn.LET(\",#N/A,#REF!)", "IF(A1=\"_xlfn.LET(\",#N/A,#REF!)"],
	["SUM(Table1[[#This Row],[Qty]])", "SUM(Table1[[#This Row],[Qty]])"],
	["_xlfn.NEWFUNCTION(A1)+_xlfn.COPILOT(\"hi\")", "_xlfn.NEWFUNCTION(A1)+_xlfn.COPILOT(\"hi\")"],
	["CEILING(A1,1)+NETWORKDAYS.INTL(A1,B1)+ISO.CEILING(A1)", "CEILING(A1,1)+NETWORKDAYS.INTL(A1,B1)+ISO.CEILING(A1)"],
];

test("formulas convert between the file's form and the typed form, both ways", () => {
	for (const [file, typed] of PAIRS) {
		assert.equal(fromFileFormula(file), typed, file);
		assert.equal(toFileFormula(typed), file, typed);
	}
});

test("typed names are upper-cased when prefixed, and a LET's names don't leak to cells or other names", () => {
	assert.equal(toFileFormula("xlookup(1,A:A,B:B)"), "_xlfn.XLOOKUP(1,A:A,B:B)");
	assert.equal(toFileFormula("rate*LET(rate,2,rate)"), "rate*_xlfn.LET(_xlpm.rate,2,_xlpm.rate)");
	assert.equal(toFileFormula("LET(x,Sheet1!x,x)"), "_xlfn.LET(_xlpm.x,Sheet1!x,_xlpm.x)");
});

test("LibreOffice's names for Excel's add-in functions are worked out as Excel's", async () => {
	const { libreOfficeAddIns, engineFormula } = await import("../src/file-formula");
	assert.equal(libreOfficeAddIns("com.sun.star.sheet.addin.Analysis.getEomonth(A5,1)"), "EOMONTH(A5,1)");
	assert.equal(libreOfficeAddIns("1+COM.SUN.STAR.SHEET.ADDIN.ANALYSIS.GETNETWORKDAYS(A1,B1)*2"), "1+NETWORKDAYS(A1,B1)*2");
	// Text that only looks like one stays.
	assert.equal(libreOfficeAddIns('"com.sun.star.sheet.addin.Analysis.getEomonth(A5,1)"'), '"com.sun.star.sheet.addin.Analysis.getEomonth(A5,1)"');
	assert.equal(engineFormula("com.sun.star.sheet.addin.Analysis.getEomonth(A5,1)"), "EOMONTH(A5,1)");
});
