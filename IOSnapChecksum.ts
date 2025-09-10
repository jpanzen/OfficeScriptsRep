function main(workbook: ExcelScript.Workbook) {
	// Definice proměnných obsahující Sheety se snapy, io list a výsledný list
    let ioSheet = workbook.getWorksheet("SCMS IO LIST");
    let dinSnapSheet = workbook.getWorksheet("DINSnap");
    let doutSnapSheet = workbook.getWorksheet("DOUTSnap");
    let ainSnapSheet = workbook.getWorksheet("AINSnap");
    let aoutSnapSheet = workbook.getWorksheet("AOUTSnap");
    let resultSheet = workbook.getWorksheet("ComparationResult");

    // Raw data z sheetů
    let ioTagsRaw = ioSheet.getRange("M4:M18678").getValues();
    let dinSnapTagsRaw = dinSnapSheet.getRange("C3:C9533").getValues();
    let doutSnapTagsRaw = doutSnapSheet.getRange("C3:C1419").getValues();
    let ainSnapTagsRaw = ainSnapSheet.getRange("C3:C2530").getValues();
    let aoutSnapTagsRaw = aoutSnapSheet.getRange("C3:C91").getValues();

    // Normalizace tagů: Převod tagů na formát s podtržítky
    let ioTags = ioTagsRaw.map(row => normalizeTag(String(row[0]).trim())).filter(tag => tag !== "");
    let dinSnapTags = dinSnapTagsRaw.map(row => normalizeTag(String(row[0]).trim())).filter(tag => tag !== "");
    let doutSnapTags = doutSnapTagsRaw.map(row => normalizeTag(String(row[0]).trim())).filter(tag => tag !== "");
    let ainSnapTags = ainSnapTagsRaw.map(row => normalizeTag(String(row[0]).trim())).filter(tag => tag !== "");
    let aoutSnapTags = aoutSnapTagsRaw.map(row => normalizeTag(String(row[0]).trim())).filter(tag => tag !== "");
aaa
    // Sety pro porovnávání z raw dat
    let ioSet = new Set(ioTags);
    let dinSet = new Set(dinSnapTags);
    let doutSet = new Set(doutSnapTags);
    let ainSet = new Set(ainSnapTags);
    let aoutSet = new Set(aoutSnapTags);

    // Set unikátních tagů
    let allTags = new Set([
        ...ioTags,
        ...dinSnapTags,
        ...doutSnapTags,
        ...ainSnapTags,
        ...aoutSnapTags
    ]);

    // Hlavička výsledného listu
    resultSheet.getRange("A1:B1").setValues([["Tag", "Status"]]);

    // Výsledek + barvy
    let rowIndex = 1;
    allTags.forEach(tag => {
        // Zjisti, kde se tag nachází
        let inIO = ioSet.has(tag);
        let inDIN = dinSet.has(tag);
        let inDOUT = doutSet.has(tag);
        let inAIN = ainSet.has(tag);
        let inAOUT = aoutSet.has(tag);

        let status: string;
        let color: string;

        // Urči status a barvu
        if (inIO && (inDIN || inDOUT || inAIN || inAOUT)) {
            // a) Tag je v IO Listu a nějakém Snapu (DIN/DOUT/AIN/AOUT)
            status = `IO and ${inDIN ? 'DIN' : inDOUT ? 'DOUT' : inAIN ? 'AIN' : 'AOUT'}`;
            color = "#C6EFCE";  // Zelená
        } else if (inIO) {
            // b) Tag je pouze v IO Listu
            status = "IO List only";
            color = "#C9DAF8";  // Modrá
        } else if (inDIN || inDOUT || inAIN || inAOUT) {
            // c) Tag je pouze v Snapu
            status = `${inDIN ? 'DIN' : inDOUT ? 'DOUT' : inAIN ? 'AIN' : 'AOUT'} only`;
            color = "#F4CCCC";  // Červená
        } else {
            // Tento tag není v žádném seznamu, může to být i chybějící tag
            status = "Not found";
            color = "#FFFFFF";  // Bílá
        }

        // Zapiš hodnoty
        resultSheet.getCell(rowIndex, 0).setValue(tag);
        resultSheet.getCell(rowIndex, 1).setValue(status);

        // Nastav barvu pozadí podle statusu
        resultSheet.getRangeByIndexes(rowIndex, 0, 1, 2).getFormat().getFill().setColor(color);

        rowIndex++;
    });
}

// Pomocná funkce - REGEX pro normalizaci tagů
function normalizeTag(tag: string): string {
    return tag.replace(/[.\-]/g, "_").toUpperCase();
}