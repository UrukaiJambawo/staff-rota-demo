/* Complete Office Script for RA-Rota-Date-Controls.xlsx.
   Paste this whole file into Excel > Automate > New Script, replacing the
   starter code. Run after changing the yellow C4/C5 cells on Rota Settings.
   Staffing and event overrides are read from Shift requirements by date.
   Formula results and directly entered values on that sheet are both read.
   Rota View shows only the selected period; successful generation replaces
   the previous displayed period rather than appending to it.
   Allocation is planned before writing: if a week fails, existing rota and
   summary are retained and Rota Issues explains the failure.
*/
function main(workbook: ExcelScript.Workbook) {
    const VERSION = "STRICT 15 HOURS + MAX 4 DAYS + TRIPS - DATE CONTROLS V4";
    const settings = getRequiredSheet(workbook, "Rota Settings");
    const rota = getRequiredSheet(workbook, "Rota View");
    const weekly = getRequiredSheet(workbook, "Weekly Availability");
    const specific = getRequiredSheet(workbook, "Specific Unavailability");
    const inputs = getRequiredSheet(workbook, "Shift requirements");
    const start = controlDate(settings, "C4");
    const end = controlDate(settings, "C5");
    const oldDisplayStart = controlDate(settings, "C21");
    const displayStart = start;
    const days = Math.round((end.getTime() - start.getTime()) / 86400000) + 1;
    const viewDays = Math.round((end.getTime() - displayStart.getTime()) / 86400000) + 1;
    if (days < 1 || days > 730) {
        throw new Error("Check Rota Settings C4/C5: use an ordered period of at most 730 days.");
    }
    if (start.getUTCDay() !== 1 || end.getUTCDay() !== 0) {
        throw new Error("Generate from must be Monday and Generate until must be Sunday.");
    }
    const issues: string[][] = [["Week or date", "Issue"], ["Script version", VERSION],
    ["Requested period", formatWeekRange(start, end)]];
    const unavailable = normaliseColour(weekly.getRange("J1").getFormat().getFill().getColor());
    const cityOnly = normaliseColour(weekly.getRange("J3").getFormat().getFill().getColor());
    const villageOnly = normaliseColour(weekly.getRange("J4").getFormat().getFill().getColor());
    if (!unavailable || !cityOnly || !villageOnly || unavailable === cityOnly || unavailable === villageOnly || cityOnly === villageOnly) {
        throw new Error("Weekly Availability J1, J3 and J4 need distinct unavailable, City-only and Village-only fill colours.");
    }
    const ras = readRAs(weekly, unavailable, cityOnly, villageOnly);
    if (!ras.length) { throw new Error("No RAs were found in Weekly Availability."); }
    const indexByName: { [key: string]: number } = {};
    for (let i = 0; i < ras.length; i++) {
        if (indexByName[ras[i].normalisedName] !== undefined) { throw new Error("Duplicate RA name: " + ras[i].name); }
        indexByName[ras[i].normalisedName] = i;
    }
    const overrides = readSpecificOverrides(specific, indexByName, start, end, issues);
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);
    const requirements = readRequirements(inputs, start, end, issues);
    for (let d = 0; d < days; d++) {
        const date = addDays(start, d);
        if (!requirements[dateToIso(date)]) { issues.push([dateToDisplay(date), "No valid Shift requirements row exists for this date. Complete columns A:G on that sheet."]); }
    }
    const used = rota.getUsedRange(true);
    if (!used) { throw new Error("Rota View is empty."); }
    const oldValues = used.getValues();
    const lastRow = used.getRowIndex() + used.getRowCount();
    const oldEndColumn = used.getColumnIndex() + used.getColumnCount();
    const rowsByName: { [key: string]: number } = {};
    for (let row = 2; row < lastRow; row++) {
        const name = normaliseName(rota.getCell(row, 0).getText());
        if (!name) { continue; }
        if (rowsByName[name] !== undefined) { throw new Error("Duplicate RA in Rota View: " + name); }
        rowsByName[name] = row;
    }
    for (const ra of ras) {
        if (rowsByName[ra.normalisedName] === undefined) { issues.push(["Rota View", ra.name + " was not found in Rota View."]); }
    }
    if (issues.length > 3) {
        rebuildIssuesSheet(workbook, issues);
        settings.getRange("B17").setValue("Generation stopped: check Rota Issues. Existing shifts and summary were retained.");
        throw new Error("Input checks failed. See Rota Issues. Existing shifts have not been cleared.");
    }
    const totals: RunningTotal[] = ras.map(ra => emptyTotal());
    const previousStreak: number[] = ras.map(ra => 0);
    const startCol = 1;
    const oldStartCol = 1 + Math.round((start.getTime() - oldDisplayStart.getTime()) / 86400000);
    // Read the existing seven days immediately before the new generation start.
    for (let i = 0; i < ras.length; i++) {
        const row = rowsByName[ras[i].normalisedName];
        for (let offset = 1; offset <= 7; offset++) {
            const col = oldStartCol - offset;
            if (col < 1) { break; }
            const localRow = row - used.getRowIndex(), localCol = col - used.getColumnIndex();
            const raw = oldValues[localRow] ? oldValues[localRow][localCol] : "";
            const text = String(raw === undefined ? "" : raw).trim().toUpperCase();
            if (!text || text === "X") { break; }
            previousStreak[i]++;
        }
    }
    const planned: Assignment[] = [];
    const markers: Marker[] = [];
    let openDayNumber = 0;
    let failed = false;
    for (let week = 0; week < days / 7; week++) {
        const monday = addDays(start, week * 7);
        const req: Requirement[] = [];
        for (let d = 0; d < 7; d++) { req.push(requirements[dateToIso(addDays(monday, d))]); }
        const availability = buildEffectiveAvailability(ras, req, overrides);
        const closureDays: number[] = [], openDays: number[] = [], normalDays: number[] = [];
        for (let d = 0; d < 7; d++) {
            if (req[d].dayType === "CLOSED_DAY" || req[d].dayType === "BANK_HOLIDAY") { closureDays.push(d); }
            else if (req[d].dayType === "OPEN_DAY") { openDays.push(d); }
            else { normalDays.push(d); }
        }
        let problem = "";
        if (openDays.length > 3) { problem = "There are more than three Open Days this week."; }
        const openAssignments: Assignment[] = [];
        if (!problem) {
            for (const d of openDays) {
                const result = allocateOpenDay(ras, req[d], availability, d, totals, openAssignments, openDayNumber);
                if (!result.success) { problem = result.issue; break; }
                openAssignments.push(...result.assignments); openDayNumber++;
            }
        }
        const minimums = ras.map(ra => Math.max(0, 3 - openDays.length - closureDays.length));
        const maximums = ras.map(ra => Math.max(0, 3 - openDays.length));
        const allocationAvailability = availability.map(row => row.slice());
        for (let i = 0; i < ras.length; i++) {
            if (previousStreak[i] >= 2 && normalDays.indexOf(0) >= 0) { allocationAvailability[i][0] = "UNAVAILABLE"; }
            const availableDays = normalDays.filter(d => allocationAvailability[i][d] !== "UNAVAILABLE").length;
            if (availableDays < minimums[i] && !normalDays.some(d => req[d].dayType === "TRIP")) {
                problem = ras[i].name + " needs at least " + minimums[i] + " normal shifts but is available on only " + availableDays + " normal days.";
            }
        }
        let regular: NormalAllocationResult = failedAllocation("");
        if (!problem) {
            regular = allocateWeekWithTrips(ras, req, allocationAvailability, normalDays, minimums, maximums,
                totals, closureDays, openDays, openAssignments, previousStreak);
            if (!regular.success || !regular.minimumsMet || !regular.raMinimumsMet) {
                problem = regular.issue || "Only " + regular.flow + " of " + regular.targetFlow + " required shifts could be allocated. Check availability and site limits.";
            }
        }
        const creditsNeeded = ras.map((ra, i) => {
            let credits = 0;
            for (const a of regular.assignments) { if (a.raIndex === i) { credits += assignmentCredits(a); } }
            return 3 - openDays.length - credits;
        });
        let closure: ClosureResult = { success: false, issue: "", assignments: [], creditedByRADay: ras.map(ra => new Array(7).fill(false)) };
        if (!problem) {
            if (creditsNeeded.some(c => c < 0 || c > closureDays.length)) { problem = "Closure credits are outside the permitted range."; }
            else {
                closure = allocateClosureDays(ras, req, availability, closureDays, creditsNeeded, totals);
                if (!closure.success) { problem = closure.issue; }
            }
        }
        if (!problem) {
            problem = validateWeek(ras, req, availability, normalDays, closureDays, openDays,
                regular.assignments, closure.assignments, openAssignments, closure.creditedByRADay);
        }
        const worked = ras.map(ra => new Array(7).fill(false));
        for (const a of regular.assignments.concat(openAssignments)) { worked[a.raIndex][a.dayIndex] = true; }
        if (!problem) {
            for (let i = 0; i < ras.length; i++) {
                let streak = previousStreak[i];
                for (let d = 0; d < 7; d++) {
                    worked[i][d] = worked[i][d] || closure.creditedByRADay[i][d];
                    streak = worked[i][d] ? streak + 1 : 0;
                    if (streak > 4) { problem = ras[i].name + " would exceed four consecutive credited working days."; break; }
                }
                if (problem) { break; }
            }
        }
        if (problem) {
            issues.push([formatWeekRange(monday, addDays(monday, 6)), problem]);
            failed = true;
            // Later weeks depend on this week's totals and ending working-day streak.
            break;
        }
        for (const d of closureDays) {
            for (let i = 0; i < ras.length; i++) {
                const cover = closure.assignments.some(a => a.raIndex === i && a.dayIndex === d);
                if (!cover) {
                    markers.push({
                        raIndex: i, isoDate: req[d].isoDate,
                        text: closure.creditedByRADay[i][d] ? (req[d].dayType === "CLOSED_DAY" ? "CD" : "BH") : "X"
                    });
                }
            }
        }
        const assignments = regular.assignments.concat(openAssignments).concat(closure.assignments);
        for (const a of assignments) { planned.push(a); addToTotal(totals[a.raIndex], a); }
        for (let i = 0; i < ras.length; i++) {
            totals[i].closureCredits += creditsNeeded[i];
            let streak = 0;
            for (let d = 6; d >= 0 && worked[i][d]; d--) { streak++; }
            previousStreak[i] = streak;
        }
    }
    if (failed) {
        issues.push(["Not written", "No new shifts or summary were written. Existing results were retained."]);
        rebuildIssuesSheet(workbook, issues);
        settings.getRange("B17").setValue("Generation stopped: check Rota Issues. Existing shifts and summary were retained.");
        throw new Error("The requested period could not be fully allocated. See Rota Issues. Existing shifts were retained.");
    }
    // All planning and checks have passed. Replace the previous displayed period.
    // Capture any previous-week streak above before removing the old view.
    const oldDateArea = rota.getRangeByIndexes(0, 1, lastRow, Math.max(days, oldEndColumn - 1));
    oldDateArea.clear(ExcelScript.ClearApplyTo.contents);
    oldDateArea.getFormat().getFill().clear();
    // The original workbook hid B:X. Each new period starts at B, so unhide it.
    rota.getRangeByIndexes(0, 1, lastRow, days).setColumnHidden(false);
    const area = rota.getRangeByIndexes(2, startCol, Math.max(1, lastRow - 2), days);
    area.clear(ExcelScript.ClearApplyTo.contents); area.getFormat().getFill().clear();
    const values: (string | number | boolean)[][] = [];
    for (let row = 2; row < lastRow; row++) { values.push(new Array(days).fill("")); }
    for (const marker of markers) {
        const row = rowsByName[ras[marker.raIndex].normalisedName] - 2;
        const col = Math.round((isoToDate(marker.isoDate).getTime() - start.getTime()) / 86400000);
        values[row][col] = marker.text;
    }
    for (const a of planned) {
        const row = rowsByName[a.normalisedName], col = startCol + Math.round((a.date.getTime() - start.getTime()) / 86400000);
        values[row - 2][col - startCol] = a.shiftText;
        rota.getCell(row, col).getFormat().getFill().setColor(a.site === "CITY" ? "#FFC000" : "#00B0F0");
    }
    area.setValues(values);
    const dates: number[] = [], weekdays: string[] = [], initials = ["S", "M", "T", "W", "T", "F", "S"];
    for (let offset = 0; offset < viewDays; offset++) {
        const date = addDays(displayStart, offset); dates.push(dateToSerial(date)); weekdays.push(initials[date.getUTCDay()]);
    }
    rota.getRangeByIndexes(0, 1, 1, viewDays).setValues([dates]);
    rota.getRangeByIndexes(0, 1, 1, viewDays).setNumberFormat("dd mmm yy");
    rota.getRangeByIndexes(1, 1, 1, viewDays).setValues([weekdays]);
    if (oldEndColumn > viewDays + 1) {
        const obsolete = rota.getRangeByIndexes(0, viewDays + 1, lastRow, oldEndColumn - viewDays - 1);
        obsolete.getEntireColumn().delete(ExcelScript.DeleteShiftDirection.left);
    }
    // Extend only newly added date columns using an existing day's widths/styles.
    if (viewDays + 1 > oldEndColumn && oldEndColumn > 1) {
        const width = rota.getCell(0, oldEndColumn - 1).getFormat().getColumnWidth();
        rota.getRangeByIndexes(0, oldEndColumn, lastRow, viewDays + 1 - oldEndColumn).getFormat().setColumnWidth(width);
    }
    rota.getRangeByIndexes(0, 1, lastRow, days).getFormat().setColumnWidth(72);
    issues.push(["Complete", "The selected period was generated without detected issues."]);
    rebuildIssuesSheet(workbook, issues);
    rebuildSummarySheet(workbook, ras, totals, start, end);
    settings.getRange("B17").setValue("Last successful generation: " + formatWeekRange(start, end) + ". Change C4/C5 and run this script again to regenerate.");
    settings.getRange("C22").setValue(formatWeekRange(start, end));
    settings.getRange("C21").setValue(dateToSerial(displayStart));
    settings.getRange("C21").setNumberFormat("dd/mm/yyyy");
    settings.getRange("B14").setValue("Rota View shows only the last successfully generated period. Running the script replaces that view with the dates in C4/C5.");
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);
    rota.activate();
    rota.getRange("B1").select();
}

// INPUTS
function readRAs(sheet: ExcelScript.Worksheet, unavailable: string, city: string, village: string): RA[] {
    const used = sheet.getUsedRange(true); if (!used) { return []; }
    const ras: RA[] = [];
    for (let row = 1; row < used.getRowIndex() + used.getRowCount(); row++) {
        const name = sheet.getCell(row, 0).getText().trim(); if (!name) { continue; }
        const weeklyAvailability: AvailabilityType[] = [];
        for (let col = 1; col <= 7; col++) {
            const colour = normaliseColour(sheet.getCell(row, col).getFormat().getFill().getColor());
            weeklyAvailability.push(colour === unavailable ? "UNAVAILABLE" : colour === city ? "CITY" : colour === village ? "VILLAGE" : "BOTH");
        }
        ras.push({ name, normalisedName: normaliseName(name), weeklyAvailability });
    }
    return ras;
}
function readSpecificOverrides(sheet: ExcelScript.Worksheet, names: { [key: string]: number }, start: Date, end: Date, issues: string[][]): { [key: string]: AvailabilityType } {
    const output: { [key: string]: AvailabilityType } = {};
    const used = sheet.getUsedRange(true); if (!used) { return output; }
    const rows = sheet.getRangeByIndexes(0, 0, used.getRowIndex() + used.getRowCount(), 4).getValues();
    for (let row = 1; row < rows.length; row++) {
        const name = String(rows[row][0] || "").trim(), rawDate = rows[row][1], rawStatus = String(rows[row][2] || "").trim();
        if (!name && rawDate === "" && !rawStatus) { continue; }
        const date = excelValueToDate(rawDate);
        if (!date) { issues.push(["Specific Unavailability row " + (row + 1), "Missing or invalid date."]); continue; }
        if (date < start || date > end) { continue; }
        const normalisedName = normaliseName(name), status = parseSpecificStatus(rawStatus);
        if (names[normalisedName] === undefined || !status) {
            issues.push([dateToDisplay(date), "Check RA name and status for " + name + " in Specific Unavailability."]); continue;
        }
        const key = makeKey(normalisedName, dateToIso(date));
        if (output[key] !== undefined) { issues.push([dateToDisplay(date), "Duplicate specific availability entry for " + name + "."]); }
        output[key] = status;
    }
    return output;
}
function readRequirements(sheet: ExcelScript.Worksheet, start: Date, end: Date, issues: string[][]): { [key: string]: Requirement } {
    const output: { [key: string]: Requirement } = {}, seen: { [key: string]: boolean } = {};
    const used = sheet.getUsedRange(true); if (!used) { return output; }
    const rows = sheet.getRangeByIndexes(0, 0, used.getRowIndex() + used.getRowCount(), 7).getValues();
    for (let row = 1; row < rows.length; row++) {
        const v = rows[row]; if (v.every(value => value === "")) { continue; }
        const date = excelValueToDate(v[0]);
        if (!date) { issues.push(["Shift requirements row " + (row + 1), "Missing or invalid date."]); continue; }
        if (date < start || date > end) { continue; }
        const isoDate = dateToIso(date);
        if (seen[isoDate]) { issues.push([dateToDisplay(date), "Duplicate requirement date."]); continue; } seen[isoDate] = true;
        let invalid = false;
        for (let col = 1; col <= 4; col++) {
            const value = v[col];
            if (typeof value !== "number" || !Number.isFinite(value) || value < 0 || value !== Math.floor(value)) { invalid = true; }
        }
        const type = parseDayType(String(v[5] || ""));
        const coverShiftTime = String(v[6] === undefined ? "" : v[6]).trim();
        if (invalid || !type || !String(v[5]).trim()) {
            issues.push([dateToDisplay(date), "Complete the four staffing inputs with non-negative whole numbers and enter a valid Date Type."]); continue;
        }
        const cityMinimum = Number(v[1]), villageMinimum = Number(v[2]), cityMaximum = Number(v[3]), villageMaximum = Number(v[4]);
        if (cityMaximum < cityMinimum || villageMaximum < villageMinimum) {
            issues.push([dateToDisplay(date), "A site maximum is below its minimum."]); continue;
        }
        if ((type === "CLOSED_DAY" || type === "BANK_HOLIDAY") && !validFiveHourShift(coverShiftTime)) {
            issues.push([dateToDisplay(date), "Closure cover must be a five-hour shift in HHMM-HHMM format, for example 1000-1500."]); continue;
        }
        output[isoDate] = { date, isoDate, cityMinimum, villageMinimum, cityMaximum, villageMaximum, dayType: type, coverShiftTime };
    }
    return output;
}
function buildEffectiveAvailability(ras: RA[], req: Requirement[], overrides: { [key: string]: AvailabilityType }): AvailabilityType[][] {
    return ras.map(ra => req.map((r, day) => {
        const value = overrides[makeKey(ra.normalisedName, r.isoDate)];
        return value !== undefined ? value : ra.weeklyAvailability[day];
    }));
}

// OPEN DAYS: all RAs attend; unavailability is overridden, site-only restrictions remain.
function allocateOpenDay(ras: RA[], req: Requirement, availability: AvailabilityType[][], day: number, totals: RunningTotal[], earlier: Assignment[], number: number): OpenDayResult {
    const cityTarget = req.cityMinimum, villageTarget = req.villageMinimum;
    const failure = (issue: string): OpenDayResult => ({ success: false, issue, assignments: [] });
    if (cityTarget + villageTarget !== ras.length) { return failure("Open Day City minimum plus Village minimum must equal all " + ras.length + " RAs."); }
    if (cityTarget > req.cityMaximum || villageTarget > req.villageMaximum) { return failure("Open Day minimum exceeds maximum."); }
    const city: number[] = [], village: number[] = [], flexible: number[] = [];
    for (let i = 0; i < ras.length; i++) {
        const status = availability[i][day];
        if (status === "CITY") { city.push(i); } else if (status === "VILLAGE") { village.push(i); } else { flexible.push(i); }
    }
    if (city.length > cityTarget || village.length > villageTarget) { return failure("Open Day site-only RAs exceed places at a site."); }
    flexible.sort((a, b) => (totals[a].city - totals[a].village) - (totals[b].city - totals[b].village));
    for (const i of flexible) {
        if (city.length >= cityTarget) { village.push(i); }
        else if (village.length >= villageTarget) { city.push(i); }
        else if (Math.abs(totals[i].city + 1 - totals[i].village) <= Math.abs(totals[i].city - totals[i].village - 1)) { city.push(i); }
        else { village.push(i); }
    }
    const a = assignOpenTimes(ras, req, day, city, "CITY", Math.ceil(cityTarget / 2), totals, earlier);
    const b = assignOpenTimes(ras, req, day, village, "VILLAGE", number % 2 === 0 ? Math.ceil(villageTarget / 2) : Math.floor(villageTarget / 2), totals, earlier.concat(a));
    return { success: true, issue: "", assignments: a.concat(b) };
}
function assignOpenTimes(ras: RA[], req: Requirement, day: number, indexes: number[], site: Site, earlyTarget: number, totals: RunningTotal[], earlier: Assignment[]): Assignment[] {
    const sorted = indexes.slice().sort((a, b) => (totals[a].openEarly - totals[a].openLate) - (totals[b].openEarly - totals[b].openLate));
    const early: number[] = [], late: number[] = [], lateTarget = indexes.length - earlyTarget;
    for (const i of sorted) {
        let e = totals[i].openEarly, l = totals[i].openLate;
        for (const a of earlier) { if (a.raIndex === i) { if (a.assignmentType === "OPEN_EARLY") { e++; } if (a.assignmentType === "OPEN_LATE") { l++; } } }
        if (early.length >= earlyTarget) { late.push(i); }
        else if (late.length >= lateTarget || e <= l) { early.push(i); }
        else { late.push(i); }
    }
    return early.map(i => makeAssignment(ras[i], i, req, day, site, "0830-1330", "OPEN_EARLY"))
        .concat(late.map(i => makeAssignment(ras[i], i, req, day, site, "1200-1700", "OPEN_LATE")));
}

// TRIPS: two RAs per site, 0800-1800, two five-hour credits on one working day.
function assignmentCredits(a: Assignment): number { return a.assignmentType === "TRIP" ? 2 : 1; }
function allocateWeekWithTrips(ras: RA[], req: Requirement[], av: AvailabilityType[][], normalDays: number[], minimums: number[], maximums: number[], totals: RunningTotal[], closureDays: number[], openDays: number[], openAssignments: Assignment[], previousStreak: number[]): NormalAllocationResult {
    const tripDays = normalDays.filter(d => req[d].dayType === "TRIP");
    if (!tripDays.length) { return allocateNormalWeek(ras, req, av, normalDays, minimums, maximums, totals); }
    const slots: TripSlot[] = [];
    for (const d of tripDays) {
        if (req[d].cityMaximum < 2 || req[d].villageMaximum < 2) { return failedAllocation(dateToDisplay(req[d].date) + " needs capacity for two trip RAs per site."); }
        const sites: Site[] = ["CITY", "VILLAGE"];
        for (const site of sites) {
            const candidates: number[] = [];
            for (let i = 0; i < ras.length; i++) { if (maximums[i] >= 2 && canWorkSite(av[i][d], site)) { candidates.push(i); } }
            candidates.sort((a, b) => tripSelectionScore(a, d, site, av, normalDays, minimums, totals) - tripSelectionScore(b, d, site, av, normalDays, minimums, totals) || a - b);
            if (candidates.length < 2) { return failedAllocation(dateToDisplay(req[d].date) + " has fewer than two eligible " + site + " trip RAs."); }
            slots.push({ dayIndex: d, site, candidates }); slots.push({ dayIndex: d, site, candidates });
        }
    }
    const state: TripSearchState = { selected: [], used: ras.map(ra => false), attempts: 0, nodes: 0, result: undefined, lastIssue: "", limitReached: false };
    searchTripTeams(0, slots, state, ras, req, av, normalDays, minimums, maximums, totals, closureDays, openDays, openAssignments, previousStreak);
    return state.result || failedAllocation(state.limitReached ? "Trip allocation reached its search limit. No valid team was found in the combinations checked." : "No trip team met coverage, availability and exactly 15 credited hours per RA. " + state.lastIssue);
}
function tripSelectionScore(i: number, day: number, site: Site, av: AvailabilityType[][], normalDays: number[], minimums: number[], totals: RunningTotal[]): number {
    const available = normalDays.filter(d => av[i][d] !== "UNAVAILABLE").length, t = totals[i];
    return (available < minimums[i] ? -10000 : 0) + t.tripShifts * 100 + (site === "CITY" ? t.city - t.village : t.village - t.city) * 8 + (day >= 5 ? t.weekend * 5 : 0);
}
function searchTripTeams(slotIndex: number, slots: TripSlot[], state: TripSearchState, ras: RA[], req: Requirement[], av: AvailabilityType[][], normalDays: number[], minimums: number[], maximums: number[], totals: RunningTotal[], closureDays: number[], openDays: number[], openAssignments: Assignment[], previousStreak: number[]): void {
    if (state.result || state.limitReached) { return; }
    state.nodes++;
    if (state.attempts >= 400 || state.nodes > 100000) { state.limitReached = true; return; }
    if (slotIndex < slots.length) {
        const slot = slots[slotIndex];
        const first = slotIndex % 2 === 1 ? slot.candidates.indexOf(state.selected[slotIndex - 1].raIndex) + 1 : 0;
        for (let c = first; c < slot.candidates.length; c++) {
            const i = slot.candidates[c]; if (state.used[i]) { continue; }
            state.used[i] = true;
            state.selected.push(makeAssignment(ras[i], i, req[slot.dayIndex], slot.dayIndex, slot.site, "0800-1800", "TRIP"));
            searchTripTeams(slotIndex + 1, slots, state, ras, req, av, normalDays, minimums, maximums, totals, closureDays, openDays, openAssignments, previousStreak);
            state.selected.pop(); state.used[i] = false;
            if (state.result || state.limitReached) { return; }
        }
        return;
    }
    const remainingAv = av.map(row => row.slice()), remainingReq = req.map(r => ({ ...r }));
    const mins = minimums.slice(), maxs = maximums.slice(), planningTotals = totals.map(t => ({ ...t }));
    for (const a of state.selected) {
        const i = a.raIndex, r = remainingReq[a.dayIndex];
        mins[i] = Math.max(0, mins[i] - 2); maxs[i] -= 2; remainingAv[i][a.dayIndex] = "UNAVAILABLE";
        if (a.site === "CITY") { r.cityMinimum = Math.max(0, r.cityMinimum - 1); r.cityMaximum--; planningTotals[i].city++; }
        else { r.villageMinimum = Math.max(0, r.villageMinimum - 1); r.villageMaximum--; planningTotals[i].village++; }
        if (a.dayIndex >= 5) { planningTotals[i].weekend++; if (a.dayIndex === 5) { planningTotals[i].saturday++; } else { planningTotals[i].sunday++; } }
    }
    for (let i = 0; i < ras.length; i++) { if (maxs[i] < 0 || normalDays.filter(d => remainingAv[i][d] !== "UNAVAILABLE").length < mins[i]) { return; } }
    state.attempts++;
    const normal = allocateNormalWeek(ras, remainingReq, remainingAv, normalDays, mins, maxs, planningTotals);
    if (!normal.success || !normal.minimumsMet || !normal.raMinimumsMet) { state.lastIssue = "Remaining five-hour shifts could not meet minimums."; return; }
    const assignments = normal.assignments.concat(state.selected);
    const credits = ras.map((ra, i) => {
        let used = 0; for (const a of assignments) { if (a.raIndex === i) { used += assignmentCredits(a); } }
        return 3 - openDays.length - used;
    });
    if (credits.some(c => c < 0 || c > closureDays.length)) { return; }
    const closure = allocateClosureDays(ras, req, av, closureDays, credits, totals);
    if (!closure.success) { state.lastIssue = closure.issue; return; }
    const validation = validateWeek(ras, req, av, normalDays, closureDays, openDays, assignments, closure.assignments, openAssignments, closure.creditedByRADay);
    if (validation) { state.lastIssue = validation; return; }
    const worked = ras.map(ra => new Array(7).fill(false));
    for (const a of assignments.concat(openAssignments)) { worked[a.raIndex][a.dayIndex] = true; }
    for (let i = 0; i < ras.length; i++) {
        let streak = previousStreak[i];
        for (let d = 0; d < 7; d++) {
            streak = worked[i][d] || closure.creditedByRADay[i][d] ? streak + 1 : 0;
            if (streak > 4) { state.lastIssue = "A candidate team creates more than four consecutive working days."; return; }
        }
    }
    state.result = { ...normal, assignments };
}

// NORMAL SHIFTS: same minimum-cost-flow allocation and costs as the supplied script.
function allocateNormalWeek(ras: RA[], req: Requirement[], av: AvailabilityType[][], normalDays: number[], minimums: number[], maximums: number[], totals: RunningTotal[]): NormalAllocationResult {
    const source = 0, raStart = 1, raDayStart = raStart + ras.length, siteStart = raDayStart + ras.length * 7, sink = siteStart + 14;
    const graph: CostEdge[][] = []; for (let i = 0; i <= sink; i++) { graph.push([]); }
    const sourceLinks: MinimumLink[] = [], siteLinks: MinimumLink[] = [], links: AssignmentLink[] = [];
    let totalDailyMinimum = 0, totalRAMinimum = 0, totalRAMaximum = 0;
    for (let i = 0; i < ras.length; i++) {
        totalRAMinimum += minimums[i]; totalRAMaximum += maximums[i];
        const node = raStart + i;
        sourceLinks.push({ fromNode: source, edgeIndex: addCostEdge(graph, source, node, minimums[i], -1000), required: minimums[i] });
        addCostEdge(graph, source, node, Math.max(0, maximums[i] - minimums[i]), 0);
        for (const d of normalDays) {
            const status = av[i][d]; if (status === "UNAVAILABLE") { continue; }
            const dayNode = raDayStart + i * 7 + d; addCostEdge(graph, node, dayNode, 1, 0);
            const t = totals[i], weekendCost = d === 5 ? t.saturday * 20 + t.weekend * 5 : d === 6 ? t.sunday * 20 + t.weekend * 5 : 0;
            const sites: Site[] = ["CITY", "VILLAGE"];
            for (const site of sites) {
                if (!canWorkSite(status, site)) { continue; }
                const before = Math.abs(t.city - t.village), after = site === "CITY" ? Math.abs(t.city + 1 - t.village) : Math.abs(t.city - t.village - 1);
                const edgeIndex = addCostEdge(graph, dayNode, siteStart + d * 2 + (site === "CITY" ? 0 : 1), 1, weekendCost + (after - before) * 8);
                links.push({ fromNode: dayNode, edgeIndex, raIndex: i, dayIndex: d, site });
            }
        }
    }
    for (const d of normalDays) {
        const r = req[d], city = siteStart + d * 2, village = city + 1;
        totalDailyMinimum += r.cityMinimum + r.villageMinimum;
        siteLinks.push({ fromNode: city, edgeIndex: addCostEdge(graph, city, sink, r.cityMinimum, -1000), required: r.cityMinimum });
        siteLinks.push({ fromNode: village, edgeIndex: addCostEdge(graph, village, sink, r.villageMinimum, -1000), required: r.villageMinimum });
        addCostEdge(graph, city, sink, Math.max(0, r.cityMaximum - r.cityMinimum), 0);
        addCostEdge(graph, village, sink, Math.max(0, r.villageMaximum - r.villageMinimum), 0);
    }
    const targetFlow = Math.max(totalDailyMinimum, totalRAMinimum);
    if (targetFlow > totalRAMaximum) { return { ...failedAllocation("Required staffing exceeds available weekly credits."), targetFlow }; }
    const result = minCostMaxFlow(graph, source, sink, targetFlow);
    const minimumsMet = siteLinks.every(link => graph[link.fromNode][link.edgeIndex].originalCapacity - graph[link.fromNode][link.edgeIndex].capacity >= link.required);
    const raMinimumsMet = sourceLinks.every(link => graph[link.fromNode][link.edgeIndex].originalCapacity - graph[link.fromNode][link.edgeIndex].capacity >= link.required);
    const assignments: Assignment[] = [];
    if (result.flow === targetFlow && minimumsMet && raMinimumsMet) {
        for (const link of links) {
            const edge = graph[link.fromNode][link.edgeIndex];
            if (edge.originalCapacity - edge.capacity === 1) { assignments.push(makeAssignment(ras[link.raIndex], link.raIndex, req[link.dayIndex], link.dayIndex, link.site, link.dayIndex >= 5 ? "1000-1500" : "1700-2200", "NORMAL")); }
        }
    }
    return { success: result.flow === targetFlow, minimumsMet, raMinimumsMet, flow: result.flow, targetFlow, assignments };
}

// CLOSURE CREDITS AND COVER
function allocateClosureDays(ras: RA[], req: Requirement[], av: AvailabilityType[][], days: number[], needed: number[], totals: RunningTotal[]): ClosureResult {
    const credited = ras.map(ra => new Array(7).fill(false)), remaining = needed.slice();
    const assignments: Assignment[] = [];
    for (const d of days) {
        const selected = ras.map(ra => false), sites: Site[] = ["CITY", "VILLAGE"];
        for (const site of sites) {
            const target = site === "CITY" ? req[d].cityMinimum : req[d].villageMinimum;
            for (let n = 0; n < target; n++) {
                const i = chooseClosureCoverRA(ras, av, d, site, totals, remaining, assignments, selected);
                if (i < 0) { return { success: false, issue: dateToDisplay(req[d].date) + " has insufficient eligible " + site + " cover RAs still needing a closure credit.", assignments: [], creditedByRADay: credited }; }
                selected[i] = true; credited[i][d] = true; remaining[i]--;
                assignments.push(makeAssignment(ras[i], i, req[d], d, site, req[d].coverShiftTime, "COVER"));
            }
        }
    }
    for (let i = 0; i < ras.length; i++) {
        for (const d of days) { if (remaining[i] <= 0) { break; } if (!credited[i][d]) { credited[i][d] = true; remaining[i]--; } }
        if (remaining[i] !== 0) { return { success: false, issue: ras[i].name + " could not receive the exact closure credits required.", assignments: [], creditedByRADay: credited }; }
    }
    return { success: true, issue: "", assignments, creditedByRADay: credited };
}
function chooseClosureCoverRA(ras: RA[], av: AvailabilityType[][], day: number, site: Site, totals: RunningTotal[], remaining: number[], earlier: Assignment[], selected: boolean[]): number {
    let best = -1, bestScore = Infinity;
    for (let i = 0; i < ras.length; i++) {
        if (selected[i] || remaining[i] <= 0 || !canWorkSite(av[i][day], site)) { continue; }
        const t = totals[i], prior = earlier.filter(a => a.raIndex === i && a.assignmentType === "COVER").length;
        const weekend = day === 5 ? t.saturday * 10 + t.weekend * 4 : day === 6 ? t.sunday * 10 + t.weekend * 4 : 0;
        const score = (site === "CITY" ? t.cityCover : t.villageCover) * 100 + prior * 80 + weekend + Math.abs(t.city - t.village);
        if (score < bestScore) { best = i; bestScore = score; }
    }
    return best;
}

// VALIDATION
function validateWeek(ras: RA[], req: Requirement[], av: AvailabilityType[][], normalDays: number[], closureDays: number[], openDays: number[], normal: Assignment[], covers: Assignment[], open: Assignment[], credited: boolean[][]): string {
    const credits = ras.map(ra => 0), physical = ras.map(ra => new Array(7).fill(false));
    for (const a of normal.concat(covers).concat(open)) {
        if (physical[a.raIndex][a.dayIndex]) { return a.name + " has multiple physical assignments on " + dateToDisplay(a.date) + "."; }
        physical[a.raIndex][a.dayIndex] = true;
        if ((a.assignmentType === "NORMAL" || a.assignmentType === "TRIP" || a.assignmentType === "COVER") && !canWorkSite(av[a.raIndex][a.dayIndex], a.site)) { return a.name + " was assigned outside availability."; }
    }
    for (const a of normal.concat(open)) { credits[a.raIndex] += assignmentCredits(a); }
    for (let i = 0; i < ras.length; i++) {
        for (const d of closureDays) { if (credited[i][d]) { credits[i]++; } }
        if (credits[i] !== 3) { return ras[i].name + " has " + credits[i] + " five-hour credits instead of exactly three."; }
    }
    for (const d of normalDays) {
        const onDay = normal.filter(a => a.dayIndex === d), r = req[d];
        const city = onDay.filter(a => a.site === "CITY").length, village = onDay.length - city;
        if (city < r.cityMinimum || city > r.cityMaximum || village < r.villageMinimum || village > r.villageMaximum) { return dateToDisplay(r.date) + " is outside the site staffing limits."; }
        if (r.dayType === "TRIP") {
            const trips = onDay.filter(a => a.assignmentType === "TRIP");
            if (trips.filter(a => a.site === "CITY").length !== 2 || trips.filter(a => a.site === "VILLAGE").length !== 2 || trips.some(a => a.shiftText !== "0800-1800")) { return dateToDisplay(r.date) + " needs exactly two trip RAs per site working 0800-1800."; }
        }
    }
    for (const d of closureDays) {
        const onDay = covers.filter(a => a.dayIndex === d), r = req[d];
        const city = onDay.filter(a => a.site === "CITY").length, village = onDay.length - city;
        if (city < r.cityMinimum || city > r.cityMaximum || village < r.villageMinimum || village > r.villageMaximum) { return dateToDisplay(r.date) + " has closure cover outside the site limits."; }
    }
    for (const d of openDays) {
        const onDay = open.filter(a => a.dayIndex === d);
        if (onDay.length !== ras.length || onDay.filter(a => a.site === "CITY").length !== req[d].cityMinimum || onDay.filter(a => a.site === "VILLAGE").length !== req[d].villageMinimum) { return dateToDisplay(req[d].date) + " does not have the full Open Day team and site split."; }
    }
    return "";
}

// FLOW ENGINE
function addCostEdge(graph: CostEdge[][], from: number, to: number, capacity: number, cost: number): number {
    const forward = graph[from].length, reverse = graph[to].length;
    graph[from].push({ to, reverseIndex: reverse, capacity, originalCapacity: capacity, cost });
    graph[to].push({ to: from, reverseIndex: forward, capacity: 0, originalCapacity: 0, cost: -cost });
    return forward;
}
function minCostMaxFlow(graph: CostEdge[][], source: number, sink: number, target: number): FlowResult {
    let flow = 0, cost = 0;
    while (flow < target) {
        const distance: number[] = new Array(graph.length).fill(Infinity), previousNode: number[] = new Array(graph.length).fill(-1), previousEdge: number[] = new Array(graph.length).fill(-1);
        const inQueue: boolean[] = new Array(graph.length).fill(false), queue: number[] = [source]; distance[source] = 0; inQueue[source] = true;
        while (queue.length) {
            const node = queue.shift(); if (node === undefined) { break; } inQueue[node] = false;
            for (let i = 0; i < graph[node].length; i++) {
                const edge = graph[node][i]; if (edge.capacity <= 0) { continue; }
                const candidate = distance[node] + edge.cost;
                if (candidate < distance[edge.to]) {
                    distance[edge.to] = candidate; previousNode[edge.to] = node; previousEdge[edge.to] = i;
                    if (!inQueue[edge.to]) { queue.push(edge.to); inQueue[edge.to] = true; }
                }
            }
        }
        if (previousNode[sink] < 0) { break; }
        let additional = target - flow, current = sink;
        while (current !== source) { const from = previousNode[current], i = previousEdge[current]; additional = Math.min(additional, graph[from][i].capacity); current = from; }
        current = sink;
        while (current !== source) {
            const from = previousNode[current], i = previousEdge[current], edge = graph[from][i];
            edge.capacity -= additional; graph[current][edge.reverseIndex].capacity += additional; cost += additional * edge.cost; current = from;
        }
        flow += additional;
    }
    return { flow, cost };
}

// OUTPUTS
function rebuildIssuesSheet(workbook: ExcelScript.Workbook, issues: string[][]): void {
    const sheet = getOrAddSheet(workbook, "Rota Issues");
    sheet.getUsedRange()?.clear(ExcelScript.ClearApplyTo.contents);
    sheet.getRangeByIndexes(0, 0, issues.length, 2).setValues(issues);
    sheet.getRange("A:A").getFormat().setColumnWidth(180);
    sheet.getRange("B:B").getFormat().setColumnWidth(650);
    sheet.getUsedRange()?.getFormat().setWrapText(true);
    sheet.getUsedRange()?.getFormat().autofitRows();
}
function rebuildSummarySheet(workbook: ExcelScript.Workbook, ras: RA[], totals: RunningTotal[], start: Date, end: Date): void {
    const sheet = getOrAddSheet(workbook, "Rota Summary"); sheet.getUsedRange()?.clear(ExcelScript.ClearApplyTo.contents);
    const rows: (string | number)[][] = [["RA Name", "Physical shifts", "Physical hours", "City shifts", "Village shifts", "Site difference", "Saturday shifts", "Sunday shifts", "Weekend total", "City cover", "Village cover", "Open Day early", "Open Day late", "CD/BH shift credits", "Trip shifts", "Physical shift credits"]];
    for (let i = 0; i < ras.length; i++) {
        const t = totals[i]; rows.push([ras[i].name, t.physicalShifts, t.physicalHours, t.city, t.village, Math.abs(t.city - t.village), t.saturday, t.sunday, t.weekend, t.cityCover, t.villageCover, t.openEarly, t.openLate, t.closureCredits, t.tripShifts, t.physicalShifts + t.tripShifts]);
    }
    sheet.getRangeByIndexes(0, 0, rows.length, rows[0].length).setValues(rows);
    sheet.getRange("R1:S2").setValues([["Generated from", dateToSerial(start)], ["Generated until", dateToSerial(end)]]);
    sheet.getRange("S1:S2").setNumberFormat("dd/mm/yyyy"); sheet.getUsedRange()?.getFormat().autofitColumns();
}
function addToTotal(t: RunningTotal, a: Assignment): void {
    t.physicalShifts++; t.physicalHours += assignmentCredits(a) * 5;
    if (a.assignmentType === "TRIP") { t.tripShifts++; }
    if (a.site === "CITY") { t.city++; } else { t.village++; }
    if (a.dayIndex === 5) { t.saturday++; t.weekend++; } if (a.dayIndex === 6) { t.sunday++; t.weekend++; }
    if (a.assignmentType === "COVER") { if (a.site === "CITY") { t.cityCover++; } else { t.villageCover++; } }
    if (a.assignmentType === "OPEN_EARLY") { t.openEarly++; } if (a.assignmentType === "OPEN_LATE") { t.openLate++; }
}

// HELPERS
function emptyTotal(): RunningTotal { return { city: 0, village: 0, saturday: 0, sunday: 0, weekend: 0, cityCover: 0, villageCover: 0, openEarly: 0, openLate: 0, closureCredits: 0, physicalShifts: 0, physicalHours: 0, tripShifts: 0 }; }
function failedAllocation(issue: string): NormalAllocationResult { return { success: false, minimumsMet: false, raMinimumsMet: false, flow: 0, targetFlow: 0, assignments: [], issue }; }
function makeAssignment(ra: RA, raIndex: number, r: Requirement, dayIndex: number, site: Site, shiftText: string, assignmentType: AssignmentType): Assignment { return { raIndex, name: ra.name, normalisedName: ra.normalisedName, date: r.date, isoDate: r.isoDate, dayIndex, site, shiftText, assignmentType }; }
function canWorkSite(status: AvailabilityType, site: Site): boolean { return status === "BOTH" || status === site; }
function parseSpecificStatus(raw: string): AvailabilityType | undefined {
    const s = normaliseName(raw); if (s === "UNAVAILABLE" || s === "NOT AVAILABLE") { return "UNAVAILABLE"; }
    if (s === "AVAILABLE") { return "BOTH"; } if (s === "CITY" || s === "CITY ONLY") { return "CITY"; } if (s === "VILLAGE" || s === "VILLAGE ONLY") { return "VILLAGE"; } return undefined;
}
function parseDayType(raw: string): DayType | undefined {
    const s = normaliseName(raw).replace(/_/g, " ");
    if (s === "TRIP") { return "TRIP"; } if (s === "NORMAL") { return "NORMAL"; }
    if (s === "OPEN DAY" || s === "FULL TEAM") { return "OPEN_DAY"; } if (s === "CLOSED DAY" || s === "CD") { return "CLOSED_DAY"; }
    if (s === "BANK HOLIDAY" || s === "BH") { return "BANK_HOLIDAY"; } return undefined;
}
function getRequiredSheet(w: ExcelScript.Workbook, name: string): ExcelScript.Worksheet {
    const sheet = w.getWorksheets().find(s => s.getName().trim().toLowerCase() === name.trim().toLowerCase());
    if (!sheet) { throw new Error('Sheet "' + name + '" was not found. Use RA-Rota-Date-Controls.xlsx.'); } return sheet;
}
function getOrAddSheet(w: ExcelScript.Workbook, name: string): ExcelScript.Worksheet { return w.getWorksheets().find(s => s.getName().toLowerCase() === name.toLowerCase()) || w.addWorksheet(name); }
function normaliseName(name: string): string { return name.trim().toUpperCase().replace(/\s+/g, " "); }
function normaliseColour(colour: string): string { return colour ? colour.trim().toUpperCase() : ""; }
function makeKey(name: string, date: string): string { return name + "|" + date; }
function controlDate(sheet: ExcelScript.Worksheet, cell: string): Date {
    const v = sheet.getRange(cell).getValue();
    if (typeof v !== "number" || !Number.isFinite(v) || !Number.isInteger(v) || v < 1 || v > 2958465) { throw new Error("Rota Settings " + cell + " must contain a genuine Excel date with no time component."); }
    return new Date(Date.UTC(1899, 11, 30) + v * 86400000);
}
function excelValueToDate(v: string | number | boolean): Date | undefined {
    if (typeof v === "number") { return Number.isInteger(v) && v >= 1 && v <= 2958465 ? new Date(Date.UTC(1899, 11, 30) + v * 86400000) : undefined; }
    if (typeof v !== "string") { return undefined; }
    const match = v.trim().match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/); if (!match) { return undefined; }
    const day = Number(match[1]), month = Number(match[2]), year = Number(match[3]), d = new Date(Date.UTC(year, month - 1, day));
    return d.getUTCFullYear() === year && d.getUTCMonth() + 1 === month && d.getUTCDate() === day ? d : undefined;
}
function validFiveHourShift(text: string): boolean {
    const m = text.match(/^(\d{2})(\d{2})-(\d{2})(\d{2})$/); if (!m) { return false; }
    const h1 = Number(m[1]), m1 = Number(m[2]), h2 = Number(m[3]), m2 = Number(m[4]);
    return h1 < 24 && h2 < 24 && m1 < 60 && m2 < 60 && (h2 * 60 + m2 - h1 * 60 - m1 + 1440) % 1440 === 300;
}
function dateToSerial(d: Date): number { return Math.round((d.getTime() - Date.UTC(1899, 11, 30)) / 86400000); }
function dateToIso(d: Date): string { return [d.getUTCFullYear(), String(d.getUTCMonth() + 1).padStart(2, "0"), String(d.getUTCDate()).padStart(2, "0")].join("-"); }
function isoToDate(text: string): Date { const p = text.split("-"); return new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2]))); }
function dateToDisplay(d: Date): string { return [String(d.getUTCDate()).padStart(2, "0"), String(d.getUTCMonth() + 1).padStart(2, "0"), d.getUTCFullYear()].join("/"); }
function addDays(d: Date, days: number): Date { return new Date(d.getTime() + days * 86400000); }
function formatWeekRange(start: Date, end: Date): string { return dateToDisplay(start) + " to " + dateToDisplay(end); }

type AvailabilityType = "UNAVAILABLE" | "CITY" | "VILLAGE" | "BOTH";
type Site = "CITY" | "VILLAGE";
type DayType = "TRIP" | "NORMAL" | "OPEN_DAY" | "CLOSED_DAY" | "BANK_HOLIDAY";
type AssignmentType = "TRIP" | "NORMAL" | "COVER" | "OPEN_EARLY" | "OPEN_LATE";
interface RA { name: string; normalisedName: string; weeklyAvailability: AvailabilityType[]; }
interface Requirement { date: Date; isoDate: string; cityMinimum: number; villageMinimum: number; cityMaximum: number; villageMaximum: number; dayType: DayType; coverShiftTime: string; }
interface RunningTotal { city: number; village: number; saturday: number; sunday: number; weekend: number; cityCover: number; villageCover: number; openEarly: number; openLate: number; closureCredits: number; physicalShifts: number; physicalHours: number; tripShifts: number; }
interface Assignment { raIndex: number; name: string; normalisedName: string; date: Date; isoDate: string; dayIndex: number; site: Site; shiftText: string; assignmentType: AssignmentType; }
interface Marker { raIndex: number; isoDate: string; text: string; }
interface OpenDayResult { success: boolean; issue: string; assignments: Assignment[]; }
interface ClosureResult { success: boolean; issue: string; assignments: Assignment[]; creditedByRADay: boolean[][]; }
interface NormalAllocationResult { issue?: string; success: boolean; minimumsMet: boolean; raMinimumsMet: boolean; flow: number; targetFlow: number; assignments: Assignment[]; }
interface TripSlot { dayIndex: number; site: Site; candidates: number[]; }
interface TripSearchState { selected: Assignment[]; used: boolean[]; attempts: number; nodes: number; result: NormalAllocationResult | undefined; lastIssue: string; limitReached: boolean; }
interface CostEdge { to: number; reverseIndex: number; capacity: number; originalCapacity: number; cost: number; }
interface MinimumLink { fromNode: number; edgeIndex: number; required: number; }
interface AssignmentLink { fromNode: number; edgeIndex: number; raIndex: number; dayIndex: number; site: Site; }
interface FlowResult { flow: number; cost: number; }
