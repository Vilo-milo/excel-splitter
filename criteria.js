(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.Criteria = api;
})(typeof self !== "undefined" ? self : this, function () {
  const GROUP_MARKERS = [
    "one file per",
    "one sheet per",
    "for each",
    "split by",
    "group by",
    "grouped by",
    "separate by",
    "separate into"
  ];

  const FILTER_MARKERS = [
    "only rows where",
    "include rows where",
    "include rows that",
    "keep rows where",
    "include only",
    "only include",
    "keep only",
    "exclude rows where",
    "not include",
    "exclude",
    "remove",
    "drop",
    "omit",
    "where",
    "filter",
    "having",
    "with"
  ];

  function normalize(value) {
    return String(value == null ? "" : value)
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, " ")
      .trim();
  }

  function compact(value) {
    return normalize(value).replace(/\s+/g, "");
  }

  function levenshtein(a, b) {
    if (a === b) return 0;
    if (!a.length) return b.length;
    if (!b.length) return a.length;
    let previous = Array.from({ length: b.length + 1 }, (_, i) => i);
    for (let i = 1; i <= a.length; i += 1) {
      const current = [i];
      for (let j = 1; j <= b.length; j += 1) {
        current[j] = Math.min(
          previous[j] + 1,
          current[j - 1] + 1,
          previous[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)
        );
      }
      previous = current;
    }
    return previous[b.length];
  }

  function resolveColumn(headers, raw) {
    const query = compact(raw);
    if (!query) return { column: null, ambiguous: false, candidates: [] };

    const exact = headers.find((header) => compact(header) === query);
    if (exact) return { column: exact, ambiguous: false, candidates: [exact] };

    const scored = headers
      .map((header) => {
        const target = compact(header);
        let score = 0;
        if (target.includes(query)) score += 0.75;
        if (query.includes(target) && target.length > 2) score += 0.6;
        const words = normalize(raw).split(" ").filter(Boolean);
        const hits = words.filter((word) => target.includes(word)).length;
        if (words.length) score += hits / words.length;
        const distance = levenshtein(query, target);
        const tolerance = Math.max(1, Math.floor(Math.max(query.length, target.length) / 4));
        if (distance <= tolerance) score += 0.8 - distance * 0.15;
        return { header, score: Math.min(score, 1) };
      })
      .filter((item) => item.score >= 0.65)
      .sort((a, b) => b.score - a.score);

    if (!scored.length) return { column: null, ambiguous: false, candidates: [] };
    if (scored.length > 1 && Math.abs(scored[0].score - scored[1].score) < 0.08) {
      return {
        column: null,
        ambiguous: true,
        candidates: scored.slice(0, 4).map((item) => item.header)
      };
    }
    return {
      column: scored[0].header,
      ambiguous: false,
      candidates: [scored[0].header]
    };
  }

  function splitTopLevel(text, splitter) {
    const re = new RegExp(splitter, "i");
    const parts = [];
    let current = "";
    let depth = 0;
    let quote = null;
    for (let i = 0; i < text.length; i += 1) {
      const char = text[i];
      if (quote) {
        current += char;
        if (char === quote && text[i - 1] !== "\\") quote = null;
        continue;
      }
      if (char === '"' || char === "'" || char === "`") {
        quote = char;
        current += char;
        continue;
      }
      if (char === "[" || char === "(" || char === "{") depth += 1;
      if (char === "]" || char === ")" || char === "}") depth = Math.max(0, depth - 1);
      const rest = text.slice(i);
      const match = depth === 0 ? rest.match(re) : null;
      if (match && match.index === 0) {
        parts.push(current.trim());
        current = "";
        i += match[0].length - 1;
        continue;
      }
      current += char;
    }
    parts.push(current.trim());
    return parts.filter(Boolean);
  }

  function protectBetween(text) {
    const placeholders = [];
    const pattern = /\bbetween\s+(.+?)\s+and\s+(.+?)(?=\s*(?:;|\n|\band\b|\balso\b|$))/gi;
    const masked = text.replace(pattern, (whole, lower, upper) => {
      const token = `__BETWEEN${placeholders.length}__`;
      placeholders.push(whole);
      return token;
    });
    return { masked, placeholders };
  }

  function stripQuotes(value) {
    let result = String(value == null ? "" : value).trim();
    const pairs = [["'", "'"], ['"', '"'], ["`", "`"], ["[", "]"], ["(", ")"]];
    for (const [open, close] of pairs) {
      if (result.length >= 2 && result.startsWith(open) && result.endsWith(close)) {
        result = result.slice(1, -1).trim();
        break;
      }
    }
    return result.replace(/\s+/g, " ").trim();
  }

  function parseValue(raw) {
    const text = stripQuotes(raw);
    if (/^(true|yes|y)$/i.test(text)) return true;
    if (/^(false|no|n)$/i.test(text)) return false;
    if (/^-?\d+(\.\d+)?$/i.test(text)) return Number(text);
    return text;
  }

  function parseList(raw) {
    return splitTopLevel(raw, "^[,;]|\\b(or|and)\\b")
      .map((item) => parseValue(item.replace(/^[-*]\s*/, "")))
      .filter((item) => item !== "");
  }

  function cleanGroupToken(raw) {
    return stripQuotes(raw)
      .replace(/^(?:the\s+)?(?:unique|distinct|different)\s+(?:values?\s+)?(?:of|in|for)?\s*/i, "")
      .replace(/^(?:every|each|all)\s+(?:unique\s+)?(?:value\s+)?(?:of|in|for)?\s*/i, "")
      .replace(/^(?:column|field)\s*/i, "")
      .trim();
  }

  function cleanFilterText(raw) {
    return stripQuotes(raw)
      .replace(/^(?:then|also|and|but)\s+/i, "")
      .replace(/\s+(?:then|also)$/i, "")
      .replace(/^(?:that|which|whose)\s+/i, "")
      .trim();
  }

  function describe(condition) {
    const label = condition.exclude ? "exclude" : "include";
    const ops = {
      eq: "=",
      neq: "!=",
      gt: ">",
      gte: ">=",
      lt: "<",
      lte: "<=",
      contains: "contains",
      notContains: "does not contain",
      startsWith: "starts with",
      endsWith: "ends with",
      between: "between",
      in: "in",
      empty: "is empty",
      notEmpty: "is not empty",
      after: "after",
      before: "before"
    };
    const value = Array.isArray(condition.value)
      ? condition.value.join(", ")
      : condition.value == null
        ? ""
        : String(condition.value);
    return `${label} ${condition.column} ${ops[condition.op] || condition.op}${value ? " " + value : ""}`;
  }

  function makeCondition(headers, columnText, op, value, exclude, text, extra) {
    const resolved = resolveColumn(headers, columnText);
    if (resolved.ambiguous) {
      return {
        error: `"${stripQuotes(columnText)}" could mean ${resolved.candidates.map((c) => `"${c}"`).join(" or ")}. Use the exact column name.`
      };
    }
    if (!resolved.column) {
      return { error: `No column matches "${stripQuotes(columnText)}". Available columns: ${headers.join(", ")}.` };
    }
    return Object.assign(
      { column: resolved.column, op, value, exclude: Boolean(exclude), text: text || describe({ column: resolved.column, op, value, exclude }) },
      extra || {}
    );
  }

  function parseSingleFilter(text, headers, exclude) {
    let expr = cleanFilterText(text);
    if (!expr) return null;
    let invert = Boolean(exclude);

    if (/^(?:not|never)\s+/i.test(expr)) {
      invert = !invert;
      expr = expr.replace(/^(?:not|never)\s+/i, "");
    }

    let match = expr.match(/^(.*?)\s+is\s+not\s+(?:empty|blank)$/i);
    if (match) return makeCondition(headers, match[1], "notEmpty", null, invert);

    match = expr.match(/^(.*?)\s+is\s+(?:empty|blank)$/i);
    if (match) return makeCondition(headers, match[1], "empty", null, invert);

    match = expr.match(/^(.*?)\s+(?:does\s+not\s+contain|doesn't\s+contain|not\s+contain)\s+(.+)$/i);
    if (match) return makeCondition(headers, match[1], "notContains", parseValue(match[2]), invert);

    match = expr.match(/^(.*?)\s+contains?\s+(.+)$/i);
    if (match) return makeCondition(headers, match[1], "contains", parseValue(match[2]), invert);

    match = expr.match(/^(.*?)\s+(?:starts\s+with|begins\s+with)\s+(.+)$/i);
    if (match) return makeCondition(headers, match[1], "startsWith", parseValue(match[2]), invert);

    match = expr.match(/^(.*?)\s+ends\s+with\s+(.+)$/i);
    if (match) return makeCondition(headers, match[1], "endsWith", parseValue(match[2]), invert);

    match = expr.match(/^(.*?)\s+between\s+(.+?)\s+and\s+(.+)$/i);
    if (match) {
      return makeCondition(headers, match[1], "between", [parseValue(match[2]), parseValue(match[3])], invert);
    }

    match = expr.match(/^(.*?)\s+(?:is\s+one\s+of|is\s+in|in)\s+(.+)$/i);
    if (match) return makeCondition(headers, match[1], "in", parseList(match[2]), invert);

    match = expr.match(/^(.*?)\s+(?:is\s+not\s+equal\s+to|is\s+not|not\s+equals?|!=|<>)\s*(.+)$/i);
    if (match) return makeCondition(headers, match[1], "neq", parseValue(match[2]), invert);

    match = expr.match(/^(.*?)\s+(?:is\s+equal\s+to|equals?|is|==|=)\s*(.+)$/i);
    if (match) return makeCondition(headers, match[1], "eq", parseValue(match[2]), invert);

    match = expr.match(/^(.*?)\s*(>=|<=|>|<)\s*(.+)$/i);
    if (match) {
      const op = { ">=": "gte", "<=": "lte", ">": "gt", "<": "lt" }[match[2]];
      return makeCondition(headers, match[1], op, parseValue(match[3]), invert);
    }

    match = expr.match(/^(.*?)\s+(after|before)\s+(.+)$/i);
    if (match) {
      return makeCondition(headers, match[1], match[2].toLowerCase(), parseValue(match[3]), invert);
    }

    const shortForm = expr.match(/^(?!(?:include|exclude|keep|filter)\b)(?:only\s+)?([\w\s-]+?)\s+rows?$/i);
    if (shortForm) {
      const word = stripQuotes(shortForm[1]);
      const statusColumn = headers.find((header) => /status|state|stage|category|type/i.test(header));
      if (statusColumn && !resolveColumn(headers, word).column) {
        return {
          column: statusColumn,
          op: "eq",
          value: parseValue(word),
          exclude: invert,
          text: `assumed ${statusColumn} = ${word}`
        };
      }
    }

    return { error: `I could not understand the rule "${expr}". Try "Region = West", "Amount > 100", or "Status contains paid".` };
  }

  function buildMarkerRegex() {
    const all = GROUP_MARKERS.concat(FILTER_MARKERS)
      .sort((a, b) => b.length - a.length)
      .map((marker) => marker.replace(/\s+/g, "\\s+"));
    return new RegExp("\\b(?:" + all.join("|") + ")\\b", "ig");
  }

  function classifyMarker(marker) {
    const normalized = normalize(marker);
    if (GROUP_MARKERS.some((item) => normalize(item) === normalized)) return "group";
    if (/exclude|drop|remove|omit|not include/.test(normalized)) return "exclude";
    return "filter";
  }

  function interpret(input, headers) {
    const plan = {
      groups: [],
      filters: [],
      errors: [],
      notes: [],
      summary: "",
      raw: String(input || "")
    };
    const text = plan.raw
      .replace(/\r/g, "\n")
      .replace(/[“”]/g, '"')
      .replace(/[‘’]/g, "'")
      .trim();

    if (!text) {
      plan.errors.push("Describe what to split by, for example: split by Region where Amount > 1000.");
      return plan;
    }
    if (!headers.length) {
      plan.errors.push("Load a spreadsheet first.");
      return plan;
    }

    const markerRegex = buildMarkerRegex();
    const markers = [];
    let found;
    while ((found = markerRegex.exec(text)) !== null) {
      const previousWord = text.slice(0, found.index).trim().split(/\s+/).pop().toLowerCase();
      if (normalize(found[0]) === "with" && /^(starts?|ends?|begins?|contains?|includes?)$/.test(previousWord)) {
        continue;
      }
      markers.push({ start: found.index, end: found.index + found[0].length, marker: found[0] });
    }

    if (!markers.length) {
      plan.errors.push('Start with "split by", "group by", or "one sheet per" followed by a column name.');
      return plan;
    }

    markers.forEach((item, index) => {
      const nextStart = index + 1 < markers.length ? markers[index + 1].start : text.length;
      let content = text.slice(item.end, nextStart).trim();
      content = content.replace(/^[\s,;:.]+/, "").replace(/[\s,;:.]+$/, "");
      const kind = classifyMarker(item.marker);

      if (kind === "group") {
        splitTopLevel(content, "\\band\\b|\\bplus\\b|,|;").forEach((token) => {
          const cleaned = cleanGroupToken(token);
          if (!cleaned) return;
          const resolved = resolveColumn(headers, cleaned);
          if (resolved.ambiguous) {
            plan.errors.push(`"${cleaned}" could mean ${resolved.candidates.map((c) => `"${c}"`).join(" or ")}. Use the exact column name.`);
            return;
          }
          if (!resolved.column) {
            plan.errors.push(`No column matches "${cleaned}". Available columns: ${headers.join(", ")}.`);
            return;
          }
          if (!plan.groups.includes(resolved.column)) plan.groups.push(resolved.column);
        });
        return;
      }

      const protectedText = protectBetween(content);
      splitTopLevel(protectedText.masked, ";|\n|\\band\\b|\\balso\\b").forEach((expression) => {
        const restored = expression.replace(/__BETWEEN(\d+)__/g, (_, index) => protectedText.placeholders[Number(index)]);
        const condition = parseSingleFilter(restored, headers, kind === "exclude");
        if (!condition) return;
        if (condition.error) plan.errors.push(condition.error);
        else plan.filters.push(condition);
      });
    });

    if (!plan.groups.length && !plan.errors.length) {
      plan.errors.push("No split column was recognized. Try: split by " + headers[0] + ".");
    }

    plan.summary = [
      plan.groups.length ? "Split by " + plan.groups.join(" + ") : "No split column",
      plan.filters.length ? plan.filters.length + " filter rule" + (plan.filters.length === 1 ? "" : "s") : "No filters"
    ].join(" | ");
    return plan;
  }

  function comparable(value) {
    if (value == null) return "";
    if (value instanceof Date) return { kind: "date", value: value.getTime() };
    if (typeof value === "number") return { kind: "number", value };
    if (typeof value === "boolean") return { kind: "number", value: value ? 1 : 0 };
    const text = String(value).trim();
    if (/^-?\d+(\.\d+)?$/.test(text)) return { kind: "number", value: Number(text) };
    const date = Date.parse(text);
    if (text.length >= 8 && /\d/.test(text) && !Number.isNaN(date)) return { kind: "date", value: date };
    return { kind: "text", value: text.toLowerCase() };
  }

  function equals(left, right) {
    const a = comparable(left);
    const b = comparable(right);
    if (typeof right === "string" && right.includes("*")) {
      const pattern = right
        .toLowerCase()
        .replace(/[.+?^${}()|[\]\\]/g, "\\$&")
        .replace(/\*/g, ".*");
      return new RegExp("^" + pattern + "$").test(String(left == null ? "" : left).toLowerCase());
    }
    if (a.kind === b.kind) return a.value === b.value;
    if ((a.kind === "number" || a.kind === "date") && b.kind === "text") {
      const other = comparable(String(right));
      return a.kind === other.kind && a.value === other.value;
    }
    return String(left == null ? "" : left).toLowerCase() === String(right == null ? "" : right).toLowerCase();
  }

  function order(left, right) {
    const a = comparable(left);
    const b = comparable(right);
    if (a.kind === b.kind) {
      if (a.value < b.value) return -1;
      if (a.value > b.value) return 1;
      return 0;
    }
    return String(left).localeCompare(String(right));
  }

  function evaluate(condition, row, headers) {
    const index = headers.indexOf(condition.column);
    const raw = index >= 0 ? row[index] : null;
    let result = false;
    const text = String(raw == null ? "" : raw).toLowerCase();

    switch (condition.op) {
      case "eq":
        result = equals(raw, condition.value);
        break;
      case "neq":
        result = !equals(raw, condition.value);
        break;
      case "contains":
        result = text.includes(String(condition.value).toLowerCase());
        break;
      case "notContains":
        result = !text.includes(String(condition.value).toLowerCase());
        break;
      case "startsWith":
        result = text.startsWith(String(condition.value).toLowerCase());
        break;
      case "endsWith":
        result = text.endsWith(String(condition.value).toLowerCase());
        break;
      case "gt":
        result = order(raw, condition.value) > 0;
        break;
      case "gte":
        result = order(raw, condition.value) >= 0;
        break;
      case "lt":
        result = order(raw, condition.value) < 0;
        break;
      case "lte":
        result = order(raw, condition.value) <= 0;
        break;
      case "between":
        result = order(raw, condition.value[0]) >= 0 && order(raw, condition.value[1]) <= 0;
        break;
      case "in":
        result = condition.value.some((item) => equals(raw, item));
        break;
      case "empty":
        result = raw == null || String(raw).trim() === "";
        break;
      case "notEmpty":
        result = !(raw == null || String(raw).trim() === "");
        break;
      case "after":
        result = order(raw, condition.value) > 0;
        break;
      case "before":
        result = order(raw, condition.value) < 0;
        break;
      default:
        result = false;
    }
    return condition.exclude ? !result : result;
  }

  function groupKey(row, columns, headers) {
    return columns.map((column) => {
      const index = headers.indexOf(column);
      const value = index >= 0 ? row[index] : null;
      if (value instanceof Date) return value.toISOString().slice(0, 10);
      if (value == null || String(value).trim() === "") return "(blank)";
      return String(value).trim();
    });
  }

  function groupLabel(parts) {
    return parts.join(" | ");
  }

  function safeName(value, maxLength) {
    const reserved = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i;
    let name = String(value || "")
      .replace(/[\\/:*?"<>|]+/g, "_")
      .replace(/[\r\n\t]+/g, "_")
      .replace(/\s+/g, "_")
      .replace(/^\.+|\.+$/g, "")
      .slice(0, maxLength || 80);
    if (!name || reserved.test(name)) name = "group_" + name;
    return name;
  }

  return {
    interpret,
    evaluate,
    groupKey,
    groupLabel,
    safeName,
    resolveColumn,
    describe
  };
});
