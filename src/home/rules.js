// Identical evaluator for the sandboxed trial panel and DOCX generation.
(function () {
  const binary = (f) => ["toggle", "checkbox"].includes(f.type);
  const gate = (f) => !!f.branches || f.kind === "q";
  const operators = (f) => ({
    equal: "等于",
    noEqual: "不等于",
    ...(["number", "date"].includes(f.type)
      ? {
          greater: "大于",
          greaterEqual: "大于等于",
          less: "小于",
          lessEqual: "小于等于",
        }
      : {}),
    ...(f.type === "text" ? { includes: "包含", noIncludes: "不包含" } : {}),
    ...(!binary(f) ? { empty: "为空", filled: "不为空" } : {}),
  });
  const blank = (v) => v == null || String(v).trim() === "";
  function decimal(value) {
    const s = String(value).trim();
    if (!/^-?\d{1,32}(?:\.\d{1,16})?$/.test(s))
      throw Error("请输入有效数字，最多 32 位整数和 16 位小数");
    const [a, b = ""] = s.split(".");
    return [BigInt(a + b), 10n ** BigInt(b.length)];
  }
  function calc(a, b, op) {
    if (!a || !b) return null;
    const [n, d] = a,
      [m, e] = b;
    if (op === "/" && !m) throw Error("除数不能为 0");
    if (op === "*") return [n * m, d * e];
    if (op === "/") return m < 0n ? [-n * e, -d * m] : [n * e, d * m];
    return [n * e + (op === "+" ? 1n : -1n) * m * d, d * e];
  }
  function format([n, d], places) {
    const scale = 10n ** BigInt(places);
    const amount = ((n < 0n ? -n : n) * scale * 2n + d) / (2n * d);
    const s = amount.toString().padStart(places + 1, "0");
    if (s.length > 32 + places) throw Error("计算结果过大");
    return (
      (n < 0n && amount ? "-" : "") +
      (places ? s.slice(0, -places) + "." + s.slice(-places) : s)
    );
  }
  function match(f, v, r) {
    const op = r.operator,
      b = r.compareValue;
    if (op === "empty") return blank(v);
    if (op === "filled") return !blank(v);
    if (blank(v)) return false;
    if (op === "includes" || op === "noIncludes")
      return String(v).includes(b) === (op === "includes");
    const delta =
      f.type === "number"
        ? calc(decimal(v), decimal(b), "-")[0]
        : String(v) === String(b)
          ? 0
          : String(v) > String(b)
            ? 1
            : -1;
    return {
      equal: delta == 0,
      noEqual: delta != 0,
      greater: delta > 0,
      less: delta < 0,
      greaterEqual: delta >= 0,
      lessEqual: delta <= 0,
    }[op];
  }
  const refName = (f, col) =>
    col.group && f.group !== col.group ? col.group + "." + col.name : col.name;
  function reference(f, col) {
    const ref = "[" + refName(f, col) + "]";
    return col.group && f.group !== col.group ? "SUM(" + ref + ")" : ref;
  }
  function bind(f, expression, fields) {
    const refs = {};
    for (const [, key] of expression.matchAll(/\[([^\]]+)\]/g)) {
      const list = fields.filter(
        (c) => c.type === "number" && c.id !== f.id && refName(f, c) === key,
      );
      if (list.length === 1)
        Object.defineProperty(refs, key, {
          value: list[0].id,
          enumerable: true,
        });
    }
    return { expression, refs, precision: f.formula?.precision ?? 2 };
  }
  function display(f, fields) {
    return f.formula.expression.replace(/\[([^\]]+)\]/g, (s, k) => {
      const ref = fields.find((c) => c.id === f.formula.refs[k]);
      return ref ? "[" + refName(f, ref) + "]" : s;
    });
  }
  // Grammar: decimal literals, field references, SUM(column), parentheses and arithmetic.
  function parse(f, map, deps) {
    const { expression, refs, precision } = f.formula;
    if (
      f.type !== "number" ||
      typeof expression !== "string" ||
      expression.length > 512 ||
      !refs ||
      !Number.isInteger(precision) ||
      precision < 0 ||
      precision > 8
    )
      throw Error("公式或精度无效");
    const input = expression
      .trim()
      .replace(/^=/, "")
      .replaceAll("×", "*")
      .replaceAll("÷", "/");
    const lex = /\s*(\[[^\]]+\]|SUM|\d+(?:\.\d+)?|[()+*/-])/iy,
      t = [];
    while (lex.lastIndex < input.length) {
      const m = lex.exec(input);
      if (!m || t.length >= 96) throw Error("请用 [字段名]、数字和四则运算符");
      t.push(m[1]);
    }
    let i = 0;
    function accept(v) {
      if (t[i] === v) {
        i++;
        return true;
      }
      return false;
    }
    function expect(v) {
      if (!accept(v)) throw Error("缺少 " + v);
    }
    function atom() {
      if (accept("(")) {
        const expr = sum();
        expect(")");
        return expr;
      }
      if (accept("-")) {
        const right = atom();
        return (d, row) => calc([0n, 1n], right(d, row), "-");
      }
      const total = t[i]?.toUpperCase() === "SUM";
      if (total) {
        i++;
        expect("(");
      }
      const token = t[i++];
      if (token?.startsWith("[")) {
        const id = refs[token.slice(1, -1)],
          col = map.get(id);
        if (!col || col.type !== "number")
          throw Error("找不到数字组件 " + token);
        if (total) {
          expect(")");
          if (!col.group) throw Error("SUM 需要明细列");
        } else if (col.group && col.group !== f.group)
          throw Error("跨表引用请用 SUM");
        deps.add(id);
        return (data, row) => {
          const v = data[id];
          if (total) {
            if (!Array.isArray(v) || !v.length || v.some(blank)) return null;
            return v.reduce((a, b) => calc(a, decimal(b), "+"), [0n, 1n]);
          }
          const x = col.group ? v?.[row] : v;
          return blank(x) ? null : decimal(x);
        };
      }
      if (total || !token || !/^\d/.test(token)) throw Error("请补全公式");
      const number = decimal(token);
      return () => number;
    }
    function chain(next, ops) {
      let left = next();
      while (ops.includes(t[i])) {
        const op = t[i++],
          a = left,
          b = next();
        left = (data, row) => calc(a(data, row), b(data, row), op);
      }
      return left;
    }
    function sum() {
      return chain(() => chain(atom, ["*", "/"]), ["+", "-"]);
    }
    const fn = sum();
    if (i !== t.length) throw Error("请检查运算符和括号");
    return (d, row) => {
      const v = fn(d, row);
      return v ? format(v, precision) : "";
    };
  }
  function formats(type) {
    const out = { raw: "原值" };
    if (type === "number")
      Object.assign(out, {
        number: "数值",
        money: "千分位金额",
        cny: "人民币大写",
        percent: "百分比",
      });
    if (type === "date")
      for (const pattern of [
        "YYYY年MM月DD日",
        "YYYY-MM-DD",
        "YYYY/MM/DD",
        "YYYYMMDD",
        "YYYY年MM月",
        "MM月DD日",
        "YYYY",
        "MM",
        "DD",
      ])
        out[pattern] = pattern;
    return out;
  }
  function uppercase(s) {
    const [whole, frac] = s.replace(/^-/, "").split(".");
    if (whole.length > 16) throw Error("人民币大写最多支持 16 位整数");
    const digits = "零壹贰叁肆伍陆柒捌玖";
    let result = s.startsWith("-") ? "负" : "",
      zero = false;
    const sections = whole.match(/\d{1,4}(?=(?:\d{4})*$)/g);
    sections.forEach((part, k) => {
      let chunk = "";
      for (const [i, c] of [...part].entries()) {
        if (c === "0") {
          zero = true;
          continue;
        }
        if (zero && (chunk || k)) chunk += "零";
        chunk += digits[c] + ["", "拾", "佰", "仟"][part.length - i - 1];
        zero = false;
      }
      if (chunk)
        result += chunk + ["", "万", "亿", "兆"][sections.length - 1 - k];
    });
    if (whole === "0") result += "零";
    result += "元";
    if (frac === "00") return result + "整";
    if (frac[0] !== "0") result += digits[frac[0]] + "角";
    else if (whole !== "0") result += "零";
    if (frac[1] !== "0") result += digits[frac[1]] + "分";
    return result;
  }
  function present(value, link) {
    if (blank(value)) return "";
    if (link.format === "raw")
      return typeof value === "boolean" ? (value ? "是" : "否") : String(value);
    if (
      link.format.includes("YYYY") ||
      link.format.includes("MM") ||
      link.format.includes("DD")
    ) {
      const [YYYY, MM, DD] = String(value).split("-");
      if (!DD) throw Error("请填写完整日期");
      return link.format.replace(/YYYY|MM|DD/g, (k) => ({ YYYY, MM, DD })[k]);
    }
    const [n, d] = decimal(value);
    if (link.format === "cny") return uppercase(format([n, d], 2));
    if (link.format === "percent")
      return format([n * 100n, d], link.precision) + "%";
    const s = format([n, d], link.precision);
    return link.format === "money"
      ? s.replace(/^(-?\d+)/, (v) => v.replace(/\B(?=(\d{3})+(?!\d))/g, ","))
      : s;
  }
  function prepare(fields) {
    const map = new Map(fields.map((f) => [f.id, f])),
      active = new Set(),
      done = new Set(),
      order = [];
    function visit(id) {
      const f = map.get(id);
      if (!f) throw Error("关联的组件已删除，请重新选择");
      if (active.has(id)) throw Error("循环依赖：" + f.name);
      if (done.has(id)) return;
      active.add(id);
      const deps = new Set([
        ...(f.when || []),
        ...(f.paths || []).flat().map((p) => p[0]),
      ]);
      let fn;
      if (f.link) {
        const src = map.get(f.link.field);
        if (
          !src ||
          src.group ||
          f.kind !== "f" ||
          f.type !== "text" ||
          f.formula ||
          !Object.hasOwn(formats(src.type), f.link.format) ||
          !Number.isInteger(f.link.precision) ||
          f.link.precision < 0 ||
          f.link.precision > 8
        )
          throw Error(f.name + "：请检查关联数据与格式");
        deps.add(src.id);
        fn = (data) => present(data[src.id], f.link);
      }
      if (f.formula) {
        try {
          fn = parse(f, map, deps);
        } catch (e) {
          throw Error(f.name + "：" + e.message);
        }
      }
      if (f.rules) {
        if (
          !gate(f) ||
          !Array.isArray(f.rules) ||
          f.rules.length !== Math.max(1, f.options.length - 1)
        )
          throw Error("判断配置不完整：" + f.name);
        for (const r of f.rules) {
          const src = map.get(r.field);
          if (!src || src.group || !Object.hasOwn(operators(src), r.operator))
            throw Error(f.name + "：请选择有效的关联控件与运算符");
          deps.add(src.id);
          if (["empty", "filled"].includes(r.operator)) continue;
          const b = r.compareValue;
          if (
            blank(b) ||
            (src.type === "select" && !src.options.includes(b)) ||
            (binary(src) && !["true", "false"].includes(String(b))) ||
            (src.type === "date" && !/^\d{4}-\d\d-\d\d$/.test(b))
          )
            throw Error(f.name + "：请填写有效比较值");
          if (src.type === "number") decimal(b);
        }
      }
      deps.forEach(visit);
      active.delete(id);
      done.add(id);
      order.push({ f, fn });
    }
    fields.forEach((f) => visit(f.id));
    const rowKeys = new Map();
    for (const f of fields)
      if (f.group && !f.formula) rowKeys.set(f.group, f.id);
    for (const f of fields)
      if (f.group && f.formula && !rowKeys.has(f.group))
        throw Error(f.group + " 请保留一个输入列");
    return (raw, live = false) => {
      const data = { ...raw },
        hidden = new Set(),
        errors = [];
      for (const { f, fn } of order) {
        const id = f.id;
        if (
          (f.when && !f.when.some((key) => data[key] === true)) ||
          (f.paths &&
            !f.paths.some((path) =>
              path.every(
                ([key, i]) =>
                  !hidden.has(key) &&
                  (binary(map.get(key))
                    ? data[key] === true
                    : data[key] === map.get(key).options[i]),
              ),
            ))
        ) {
          hidden.add(id);
          data[id] = "";
          continue;
        }
        if (fn) {
          const value = (row) => {
            try {
              return fn(data, row);
            } catch (e) {
              errors.push(f.name + "：" + e.message);
              return "";
            }
          };
          if (f.group) {
            const arr = data[rowKeys.get(f.group)];
            if (!Array.isArray(arr) || arr.length > 100)
              throw Error("明细数据无效");
            data[id] = arr.map((_, i) => value(i));
          } else data[id] = value();
        }
        if (f.rules) {
          const index = f.rules.findIndex((r) =>
            match(map.get(r.field), data[r.field], r),
          );
          data[id] = binary(f)
            ? index >= 0
            : f.options[index < 0 ? f.options.length - 1 : index];
        }
      }
      if (errors.length && !live) throw Error(errors[0]);
      return { data, hidden, error: errors[0] || "" };
    };
  }
  // Suggest only unambiguous price × quantity and a single matching grand total.
  function defaults(fields) {
    const unique = (list) => (list.length === 1 ? list[0] : null);
    const totals = [];
    for (const group of new Set(
      fields.filter((f) => f.kind === "t").map((f) => f.group),
    )) {
      const col = (name) =>
        unique(
          fields.filter(
            (f) => f.group === group && f.type === "number" && f.name === name,
          ),
        );
      const price = col("单价"),
        qty = col("数量"),
        total = col("总价");
      if (price && qty && total) {
        total.formula = bind(total, "[单价] * [数量]", fields);
        totals.push(total);
      }
    }
    const dest = unique(
      fields.filter(
        (f) => !f.group && f.type === "number" && f.name === "产品含税总价",
      ),
    );
    if (dest && totals.length === 1)
      dest.formula = bind(dest, reference(dest, totals[0]), fields);
  }
  const api = {
    prepare,
    formats,
    present,
    operators,
    reference,
    display,
    bind,
    gate,
    binary,
    defaults,
  };
  if (typeof module !== "undefined") module.exports = api;
  else window.contractRules = api;
})();
