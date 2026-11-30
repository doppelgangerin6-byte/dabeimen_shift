/* 大北門班表：Excel → APP 資料（與 tools/excel_to_shift.py、shift_extras.py 規則一致）
 * 在瀏覽器執行，需要先載入 ExcelJS。
 */
(function (global) {
    "use strict";

    const SHIFT_ROWS = { "早": "早班", "午": "午班", "晚": "晚班" };
    const SHIFT_TYPES = ["早班", "午班", "晚班"];
    const UID_CODE = { "早班": "am", "午班": "mid", "晚班": "pm" };
    const FIRST_DAY_COL = 3; // C 欄

    function daysInMonth(y, m) { return new Date(y, m, 0).getDate(); }
    function weekdayMon0(y, m, d) { return (new Date(y, m - 1, d).getDay() + 6) % 7; } // 0=一 … 6=日
    function clean(n) { return Number.isInteger(n) ? n : n; }
    function pad2(n) { return String(n).padStart(2, "0"); }
    function clock(min) { return `${pad2(Math.floor(min / 60))}:${pad2(min % 60)}`; }

    function cellText(v) {
        if (v === null || v === undefined) return null;
        if (typeof v === "object") {
            if (Array.isArray(v.richText)) return v.richText.map(t => t.text).join("");
            if ("formula" in v || "sharedFormula" in v) return "=" + (v.formula || v.sharedFormula || "");
            if (v instanceof Date) return v.toISOString();
            if ("text" in v) return String(v.text);
            return String(v);
        }
        return v;
    }

    function toNum(v) {
        v = cellText(v);
        if (v === null || v === undefined || typeof v === "boolean") return null;
        if (typeof v === "number") return v;
        const s = String(v).trim();
        return /^\d+(\.\d+)?$/.test(s) ? parseFloat(s) : null;
    }

    function isRed(cell) {
        const c = cell.font && cell.font.color;
        return !!(c && c.argb && String(c.argb).toUpperCase().endsWith("FF0000"));
    }

    function isBlueFill(cell) {
        const f = cell.fill;
        if (!f || f.type !== "pattern" || f.pattern !== "solid" || !f.fgColor) return false;
        const c = f.fgColor;
        if (c.theme !== undefined) {
            return c.theme === 3 && Math.round((c.tint || 0) * 10) / 10 === 0.9;
        }
        if (c.argb) {
            const rgb = String(c.argb).toUpperCase().slice(-6);
            const r = parseInt(rgb.slice(0, 2), 16), g = parseInt(rgb.slice(2, 4), 16), b = parseInt(rgb.slice(4, 6), 16);
            return b > 200 && b - r > 30 && b - g > 10;
        }
        return false;
    }

    function parseSheetName(name) {
        const m = String(name).match(/^\s*(\d{3})(\d{2})\s*$/);
        return m ? [parseInt(m[1], 10) + 1911, parseInt(m[2], 10)] : null;
    }

    function pickSheet(wb) {
        const candidates = [];
        wb.eachSheet(ws => {
            const ym = parseSheetName(ws.name);
            if (ym) candidates.push({ ym, ws });
        });
        if (!candidates.length) throw new Error("找不到像「11512」這樣命名的工作表");
        candidates.sort((a, b) => (a.ym[0] - b.ym[0]) || (a.ym[1] - b.ym[1]));
        return candidates[candidates.length - 1];
    }

    function convert(ws, year, month) {
        const days = daysInMonth(year, month);
        const warnings = [];
        const cell = (r, c) => ws.getCell(r, c);

        for (let d = 1; d <= days; d++) {
            const v = cell(1, FIRST_DAY_COL + d - 1).value;
            if (toNum(v) !== d) {
                warnings.push(`第 1 列 ${d} 日的位置是「${cellText(v)}」，日期欄可能錯位`);
                break;
            }
        }

        const shifts = {};
        for (let d = 1; d <= days; d++) shifts[String(d)] = { "早班": [], "午班": [], "晚班": [] };
        const eveningMeta = {};
        const stats = [];
        const maxRow = ws.rowCount;
        const blank = r => cellText(cell(r, 1).value) === null && cellText(cell(r, 2).value) === null;

        let row = 3;
        while (row <= maxRow) {
            const nameRaw = cellText(cell(row, 1).value);
            const kindRaw = cellText(cell(row, 2).value);
            if (nameRaw === null && kindRaw === null) {
                if (blank(row + 1) && blank(row + 2) && blank(row + 3)) break;
                row++; continue;
            }
            if (!nameRaw || String(kindRaw).trim() !== "早") { row++; continue; }

            const name = String(nameRaw).trim();
            let total = 0;
            const worked = new Set();
            const holiday = new Set();
            ["早", "午", "晚"].forEach((key, offset) => {
                const r = row + offset;
                const got = String(cellText(cell(r, 2).value) || "").trim();
                if (got !== key) warnings.push(`${name} 第 ${r} 列應該是「${key}」，實際是「${got}」`);
                const shiftName = SHIFT_ROWS[key];
                for (let d = 1; d <= days; d++) {
                    const c = cell(r, FIRST_DAY_COL + d - 1);
                    const raw = cellText(c.value);
                    const hours = toNum(c.value);
                    const blue = isBlueFill(c);
                    if (hours === null) {
                        if (raw !== null && raw !== "") warnings.push(`${name} ${month}/${d} ${shiftName} 內容「${raw}」不是時數，已略過`);
                        if (blue) {
                            holiday.add(d);
                            warnings.push(`${name} ${month}/${d} ${shiftName} 是藍底但沒有時數`);
                        }
                        continue;
                    }
                    if (hours <= 0) continue;
                    total += hours;
                    worked.add(d);
                    const person = { name, hours: `${hours.toFixed(1)} 小時`, rawHours: hours };
                    if (blue) { person.holidayWork = true; holiday.add(d); }
                    shifts[String(d)][shiftName].push(person);
                    if (shiftName === "晚班") {
                        const red = isRed(c);
                        const start = red ? 14 * 60 + 30 : 15 * 60;
                        (eveningMeta[String(d)] = eveningMeta[String(d)] || {})[name] = {
                            hours: `${clock(start)} - ${clock(start + Math.round(hours * 60))}`,
                            tone: red ? "red" : "green"
                        };
                    }
                }
            });
            const fullLeaves = [];
            for (let d = 1; d <= days; d++) if (!worked.has(d)) fullLeaves.push(d);
            stats.push({
                name,
                totalHours: Math.round(total * 100) / 100,
                fullLeaves,
                morningLeaves: [], midLeaves: [], eveningLeaves: [],
                holidayWorkDays: [...holiday].sort((a, b) => a - b)
            });
            row += 3;
        }
        if (!stats.length) throw new Error("工作表裡沒讀到任何同仁");

        return {
            data: { year, month, days, startWeekday: weekdayMon0(year, month, 1), shifts, stats, eveningMeta },
            warnings
        };
    }

    async function loadWorkbook(arrayBuffer) {
        const wb = new global.ExcelJS.Workbook();
        await wb.xlsx.load(arrayBuffer);
        const { ym, ws } = pickSheet(wb);
        return convert(ws, ym[0], ym[1]);
    }

    // ---------- 變動比對 ----------
    function shiftTime(md, day, type, name) {
        if (type === "早班") return weekdayMon0(md.year, md.month, day) === 5 ? "08:30 - 12:30" : "08:30 - 12:00";
        if (type === "午班") return "13:30 - 17:00";
        const meta = ((md.eveningMeta || {})[String(day)] || {})[name];
        if (meta) return meta.hours;
        const p = ((md.shifts[String(day)] || {})["晚班"] || []).find(x => x.name === name);
        const end = 15 * 60 + Math.round((p ? Number(p.rawHours) : 5) * 60);
        return `15:00 - ${clock(end)}`;
    }

    function personDay(md, day) {
        const out = {};
        const s = md.shifts[String(day)] || {};
        SHIFT_TYPES.forEach(t => (s[t] || []).forEach(p => {
            (out[p.name] = out[p.name] || {})[t] = shiftTime(md, day, t, p.name);
        }));
        return out;
    }

    const fmt = times => SHIFT_TYPES.filter(t => t in times).map(t => `${t} ${times[t]}`).join("、");
    const sameTimes = (a, b) => JSON.stringify(a) === JSON.stringify(b);

    function diffMonth(oldM, newM) {
        const items = [];
        const order = [...newM.stats.map(s => s.name), ...oldM.stats.map(s => s.name)];
        const idx = n => { const i = order.indexOf(n); return i < 0 ? 999 : i; };
        for (let day = 1; day <= newM.days; day++) {
            const before = day <= oldM.days ? personDay(oldM, day) : {};
            const after = personDay(newM, day);
            const names = [...new Set([...Object.keys(before), ...Object.keys(after)])].sort((a, b) => idx(a) - idx(b));
            names.forEach(name => {
                const b = before[name] || {}, a = after[name] || {};
                const bk = SHIFT_TYPES.filter(t => t in b), ak = SHIFT_TYPES.filter(t => t in a);
                if (sameTimes(bk.map(t => [t, b[t]]), ak.map(t => [t, a[t]]))) return;
                let text;
                if (!bk.length) text = `休假 → 上班：${fmt(a)}`;
                else if (!ak.length) text = `${fmt(b)} → 改休假`;
                else {
                    const parts = [];
                    SHIFT_TYPES.forEach(t => {
                        if (t in b && !(t in a)) parts.push(`取消${t}`);
                        else if (t in a && !(t in b)) parts.push(`新增${t} ${a[t]}`);
                        else if (t in a && a[t] !== b[t]) parts.push(`${t} ${b[t]} → ${a[t]}`);
                    });
                    text = parts.join("，");
                }
                items.push({ day, name, text });
            });
        }
        return items;
    }

    // ---------- iPhone 行事曆 ----------
    async function calendarSlug(name) {
        const buf = await crypto.subtle.digest("SHA-1", new TextEncoder().encode(`dabeimen:${name}`));
        return [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, "0")).join("").slice(0, 10);
    }
    function utc(y, m, d, hhmm) {
        const [h, mi] = hhmm.trim().split(":").map(Number);
        const dt = new Date(Date.UTC(y, m - 1, d, h - 8, mi)); // 台北 UTC+8
        return dt.toISOString().replace(/[-:]/g, "").replace(/\.\d{3}Z$/, "Z");
    }
    const esc = t => t.replace(/\\/g, "\\\\").replace(/;/g, "\\;").replace(/,/g, "\\,").replace(/\n/g, "\\n");

    async function buildIcs(name, months) {
        const stamp = new Date().toISOString().replace(/[-:]/g, "").replace(/\.\d{3}Z$/, "Z");
        const slug = await calendarSlug(name);
        const lines = [
            "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Dabeimen SmartShift//ZH-TW", "CALSCALE:GREGORIAN",
            "METHOD:PUBLISH", `X-WR-CALNAME:${esc("大北門班表・" + name)}`, "X-WR-TIMEZONE:Asia/Taipei",
            "REFRESH-INTERVAL;VALUE=DURATION:PT4H", "X-PUBLISHED-TTL:PT4H"
        ];
        months.forEach(md => {
            const { year: y, month: m } = md;
            for (let day = 1; day <= md.days; day++) {
                const s = md.shifts[String(day)] || {};
                SHIFT_TYPES.forEach(t => {
                    const p = (s[t] || []).find(x => x.name === name);
                    if (!p) return;
                    const [start, end] = shiftTime(md, day, t, name).split("-");
                    lines.push(
                        "BEGIN:VEVENT",
                        `UID:${y}${pad2(m)}${pad2(day)}-${UID_CODE[t]}-${slug}@dabeimen-shift`,
                        `DTSTAMP:${stamp}`,
                        `DTSTART:${utc(y, m, day, start)}`,
                        `DTEND:${utc(y, m, day, end)}`,
                        `SUMMARY:${esc("大北門 " + t + (p.holidayWork ? "（休假日出勤）" : ""))}`,
                        "LOCATION:大北門",
                        "END:VEVENT"
                    );
                });
            }
        });
        lines.push("END:VCALENDAR");
        return { path: `calendar/${slug}.ics`, content: lines.join("\r\n") + "\r\n" };
    }

    // ---------- 合併進現有資料 ----------
    const KEEP_MONTHS = 3, KEEP_UPDATES = 10;

    function parseDataJs(text) {
        const key = "window.SHIFT_DATA = ";
        const start = text.indexOf(key) + key.length;
        const data = JSON.parse(text.slice(start, text.lastIndexOf(";")));
        data.updates = data.updates || [];
        return data;
    }

    function nowStamp() {
        const d = new Date();
        return {
            id: `${d.getFullYear()}${pad2(d.getMonth() + 1)}${pad2(d.getDate())}${pad2(d.getHours())}${pad2(d.getMinutes())}${pad2(d.getSeconds())}`,
            date: `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`,
            human: `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`
        };
    }

    /** 回傳 { changes, isNew, kept, dropped, data } ；不會修改傳入的 current */
    function mergeMonth(current, monthData) {
        const data = JSON.parse(JSON.stringify(current));
        const key = m => `${m.year}-${m.month}`;
        const old = data.months.find(m => key(m) === key(monthData));
        const changes = old ? diffMonth(old, monthData) : [];
        let update = null;
        if (!old) update = { kind: "new", items: [] };
        else if (changes.length) update = { kind: "changed", items: changes };
        if (update) {
            const s = nowStamp();
            Object.assign(update, { id: s.id, date: s.date, year: monthData.year, month: monthData.month });
        }
        let months = data.months.filter(m => key(m) !== key(monthData));
        months.push(monthData);
        months.sort((a, b) => (a.year - b.year) || (a.month - b.month));
        const dropped = months.slice(0, Math.max(0, months.length - KEEP_MONTHS));
        months = months.slice(-KEEP_MONTHS);
        data.months = months;
        if (update) data.updates = [...data.updates, update].slice(-KEEP_UPDATES);
        return { changes, isNew: !old, kept: months, dropped, data };
    }

    async function buildFiles(data, sourceName) {
        const names = [];
        data.months.forEach(md => md.stats.forEach(s => { if (!names.includes(s.name)) names.push(s.name); }));
        const calendars = {};
        const files = [];
        for (const name of names) {
            const f = await buildIcs(name, data.months);
            calendars[name] = f.path;
            files.push(f);
        }
        data.calendars = calendars;
        const header = `// 自動產生，請勿手動修改。來源：${sourceName}；產生時間：${nowStamp().human}\n// 更新方式：python3 tools/update_shift.py <Excel 檔>，或店長從 admin 網頁上傳\n`;
        files.unshift({ path: "shift-data.js", content: header + "window.SHIFT_DATA = " + JSON.stringify(data) + ";\n" });
        return files;
    }

    function bumpVersion(html) {
        const m = html.match(/<meta name="application-version" content="([^"]+)">/);
        if (!m) throw new Error("index.html 找不到版本號");
        const old = m[1];
        const vm = old.match(/-v(\d+)\.(\d+)$/);
        const s = nowStamp();
        const next = vm ? `${s.date}-v${vm[1]}.${parseInt(vm[2], 10) + 1}` : `${s.date}-v1.0`;
        const pats = [
            /(<meta name="application-version" content=")[^"]+(">)/,
            /(const APP_VERSION = ")[^"]+(";)/,
            /(<script src="shift-data\.js\?v=)[^"]+(">)/
        ];
        let out = html;
        pats.forEach(p => {
            if (!p.test(out)) throw new Error("index.html 找不到要更新版本號的位置");
            out = out.replace(p, `$1${next}$2`);
        });
        return { html: out, old, next };
    }

    global.ShiftCore = { loadWorkbook, convert, pickSheet, diffMonth, mergeMonth, buildFiles, bumpVersion, parseDataJs, buildIcs, weekdayMon0 };
})(window);
