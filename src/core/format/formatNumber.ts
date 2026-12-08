/** Common built-in Excel formats. Custom formats take precedence. */
const builtInFormats: Record<number, string> = {
    0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00',
    5: '"$"#,##0;("$"#,##0)', 6: '"$"#,##0;[Red]("$"#,##0)',
    7: '"$"#,##0.00;("$"#,##0.00)', 8: '"$"#,##0.00;[Red]("$"#,##0.00)',
    9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
    14: 'mm-dd-yy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy',
    18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss',
    22: 'm/d/yy h:mm',
    37: '#,##0;(#,##0)', 38: '#,##0;[Red](#,##0)',
    39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
    41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
    45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@',
};

export function getNumberFormat(id: number, custom?: Record<number, string>): string | undefined {
    return custom?.[id] ?? builtInFormats[id];
}

// Preserve quoted/escaped semicolons in literal text.
function sections(code: string): string[] {
    const result = [''];
    let quoted = false;
    for (let i = 0; i < code.length; i++) {
        const ch = code[i];
        if (ch === '\\' && i + 1 < code.length) { result[result.length - 1] += ch + code[++i]; continue; }
        if (ch === '"') quoted = !quoted;
        if (ch === ';' && !quoted) result.push('');
        else result[result.length - 1] += ch;
    }
    return result;
}

function conditionMatches(value: number, operator: string, limit: number): boolean {
    switch (operator) {
        case '<': return value < limit;
        case '>': return value > limit;
        case '<=': return value <= limit;
        case '>=': return value >= limit;
        case '=': return value === limit;
        default: return value !== limit;
    }
}

/** Format a numeric value for display without changing the underlying cell value.
 * Unsupported format patterns fall back to the original value.
 */
export function formatNumber(raw: string, code?: string, date1904 = false): string {
    const value = Number(raw);
    if (!code || /^general$/i.test(code) || raw.trim() === '' || !Number.isFinite(value)) return raw;
    const parts = sections(code);
    let selected: string | undefined;
    let explicitNegative = false;
    const conditional = parts.slice(0, 3).some(part => /\[(?:[<>]=?|=|<>)\-?[\d.]+\]/.test(part));
    if (conditional) {
        selected = parts.slice(0, 3).find(part => {
            const match = part.match(/\[([<>]=?|=|<>)(-?[\d.]+)\]/);
            return !match || conditionMatches(value, match[1], Number(match[2]));
        });
        if (selected === undefined) return raw;
    } else {
        const index = value < 0 && parts.length > 1 ? 1 : value === 0 && parts.length > 2 ? 2 : 0;
        selected = parts[index];
        explicitNegative = index === 1;
    }
    const literals: string[] = [];
    const protect = (text: string) => {
        literals.push(text);
        return String.fromCharCode(0xe000 + literals.length - 1);
    };
    let pattern = selected.replace(/"([^"]*)"|\\(.)/g, (_, quoted, escaped) => protect(quoted ?? escaped));
    pattern = pattern.replace(/\[\$([^\]-]*)[^\]]*\]/g, (_, currency) => protect(currency));
    pattern = pattern.replace(/\[(?![hms]+\])[^\]]*\]/gi, '').replace(/_.|\*./g, '');
    const restore = (text: string) => text.replace(/[\ue000-\uf8ff]/g, ch => literals[ch.charCodeAt(0) - 0xe000] ?? '');
    if (/[ymdhis]/i.test(pattern) && !/[Ee][+-]0/.test(pattern)) {
        return restore(formatDate(value, pattern, date1904) ?? raw);
    }
    if (pattern === '@') return raw;
    if (!/[0#?]/.test(pattern)) return restore(pattern);
    const magnitude = explicitNegative ? Math.abs(value) : value;
    // Fractions and unusual masks are left intact rather than misrepresenting data.
    if (/[?0#]\s*\//.test(pattern)) return raw;
    const match = pattern.match(/[0#?][0#?,]*(?:\.[0#?]+)?(?:[Ee][+-]0+)?/);
    if (!match || match.index === undefined) return raw;
    const trailingCommas = match[0].match(/,+$/)?.[0] ?? '';
    const mask = trailingCommas ? match[0].slice(0, -trailingCommas.length) : match[0];
    // Formats such as phone numbers have multiple placeholder groups.
    if (/[0#?]/.test(pattern.slice(match.index + match[0].length))) return raw;
    let scaled = magnitude * Math.pow(100, (pattern.match(/%/g) ?? []).length);
    let suffix = pattern.slice(match.index + mask.length);
    const scaling = suffix.match(/^,+/);
    if (scaling) {
        scaled /= Math.pow(1000, scaling[0].length);
        suffix = suffix.slice(scaling[0].length);
    }
    if (scaled === 0 && !/[0#]/.test(mask)) return restore(pattern.slice(0, match.index) + ' '.repeat(mask.length) + suffix);
    const decimals = (mask.split('.')[1] ?? '').split(/[Ee]/)[0];
    const minDecimals = (decimals.match(/0/g) ?? []).length;
    const maxDecimals = decimals.length;
    let number: string;
    if (/[Ee]/.test(mask)) {
        const exponentMask = mask.match(/[Ee]([+-])(0+)/)!;
        const [mantissa, exponent] = scaled.toExponential(maxDecimals).split('e');
        const exp = Number(exponent);
        number = mantissa + 'E' + (exp < 0 ? '-' : exponentMask[1] === '+' ? '+' : '') + String(Math.abs(exp)).padStart(exponentMask[2].length, '0');
    } else {
        const integerMask = mask.split('.')[0];
        const minInteger = Math.max(1, (integerMask.match(/0/g) ?? []).length);
        number = new Intl.NumberFormat('en-US', {
            useGrouping: integerMask.includes(','), minimumIntegerDigits: Math.min(21, minInteger),
            minimumFractionDigits: Math.min(20, minDecimals), maximumFractionDigits: Math.min(20, maxDecimals),
        }).format(scaled);
        if (!integerMask.includes('0') && Math.abs(scaled) < 1) number = number.replace(/^(-?)0/, '$1');
    }
    return restore(pattern.slice(0, match.index) + number + suffix);
}

function formatDate(serial: number, pattern: string, date1904: boolean): string | undefined {
    if (serial < 0) return undefined;
    const days = Math.floor(serial);
    const seconds = Math.round((serial - days) * 86400);
    const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31);
    const date = new Date(epoch + (days - (!date1904 && days >= 60 ? 1 : 0)) * 86400000 + seconds * 1000);
    if (!Number.isFinite(date.getTime())) return undefined;
    // Excel intentionally retains the fictitious leap day 1900-02-29.
    const day = !date1904 && days === 60 ? 29 : date.getUTCDate();
    const month = !date1904 && days === 60 ? 1 : date.getUTCMonth();
    const year = date.getUTCFullYear();
    const hour = date.getUTCHours();
    const minute = date.getUTCMinutes();
    const second = date.getUTCSeconds();
    const ampm = /AM\/PM|A\/P/i.test(pattern);
    const months = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
    const weekdays = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
    const tokens = /AM\/PM|A\/P|\[[hms]+\]|y+|m+|d+|h+|s+|\.0+/gi;
    return pattern.replace(tokens, (token, offset: number) => {
        const lower = token.toLowerCase();
        const padded = (n: number) => String(n).padStart(token.length, '0');
        if (lower === 'am/pm') return hour < 12 ? 'AM' : 'PM';
        if (lower === 'a/p') return hour < 12 ? 'A' : 'P';
        if (lower[0] === '[') {
            const unit = lower[1];
            const total = Math.floor(serial * (unit === 'h' ? 24 : unit === 'm' ? 1440 : 86400) + 1e-7);
            return String(total).padStart(token.length - 2, '0');
        }
        if (lower[0] === 'y') return token.length <= 2 ? String(year % 100).padStart(2, '0') : String(year);
        if (lower[0] === 'd') return token.length <= 2 ? padded(day) : token.length === 3 ? weekdays[date.getUTCDay()].slice(0, 3) : weekdays[date.getUTCDay()];
        if (lower[0] === 'h') return padded(ampm ? hour % 12 || 12 : hour);
        if (lower[0] === 's') return padded(second);
        if (lower[0] === '.') return '.' + String(Math.round((serial * 86400000) % 1000)).padStart(3, '0').slice(0, token.length - 1);
        // m is minutes after hours, or immediately before seconds; otherwise month.
        const before = pattern.slice(0, offset);
        const after = pattern.slice(offset + token.length);
        const isMinute = /(?:h+|\[h+\])[^ymdhs]*$/i.test(before) || /^[^ymdhs]*s/i.test(after);
        if (isMinute) return padded(minute);
        return token.length <= 2 ? padded(month + 1) : token.length === 3 ? months[month].slice(0, 3) : token.length === 5 ? months[month][0] : months[month];
    });
}
