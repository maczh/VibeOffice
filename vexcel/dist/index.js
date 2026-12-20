import { A as e, D as t, H as n, J as r, K as i, O as a, Q as o, X as s, _ as c, _t as l, a as u, at as d, b as f, bt as ee, c as te, ct as ne, d as re, dt as ie, et as p, f as ae, ft as oe, g as se, gt as ce, h as le, ht as ue, i as de, it as fe, j as pe, k as m, l as me, lt as he, m as ge, mt as _e, n as ve, nt as ye, o as be, ot as xe, pt as Se, r as Ce, rt as we, s as Te, st as Ee, t as De, tt as Oe, u as ke, ut as Ae, v as je, vt as Me, x as Ne, xt as Pe, y as h, yt as Fe } from "./dv-Doxhci2Y.js";
import { Fragment as g, computed as _, createBlock as v, createCommentVNode as y, createElementBlock as b, createElementVNode as x, createTextVNode as S, createVNode as Ie, defineComponent as Le, mergeProps as Re, nextTick as C, normalizeClass as ze, normalizeStyle as Be, onBeforeUnmount as Ve, onMounted as He, openBlock as w, ref as T, renderList as E, toDisplayString as D, unref as O, vModelCheckbox as Ue, vModelSelect as We, vModelText as k, watch as Ge, withCtx as A, withDirectives as j, withKeys as Ke, withModifiers as qe } from "vue";
// ../voffice-shared/src/i18n/index.ts
var M = null;
function N(e, ...t) {
	let n = e.includes("|") ? e.split("|")[0] : e, r = M?.[e] ?? M?.[n] ?? n;
	return t.length && (r = r.replace(/\{(\d+)\}/g, (e, n) => t[+n] == null ? e : String(t[+n]))), r;
}
// ../voffice-shared/src/ui/files.ts
function Je(e, t = !1) {
	return new Promise((n) => {
		let r = document.createElement("input");
		r.type = "file", r.accept = e, r.multiple = t, r.style.display = "none", document.body.appendChild(r), r.addEventListener("change", () => {
			let e = Array.from(r.files || []);
			r.remove(), n(e);
		}), window.addEventListener("focus", () => setTimeout(() => {
			r.isConnected && (r.remove(), n([]));
		}, 500), { once: !0 }), r.click();
	});
}
function Ye(e, t) {
	let n = URL.createObjectURL(e), r = document.createElement("a");
	r.href = n, r.download = t, document.body.appendChild(r), r.click(), r.remove(), setTimeout(() => URL.revokeObjectURL(n), 1e4);
}
// src/NameManager.vue?vue&type=script&setup=true&lang.ts
var Xe = { class: "names" }, P = ["aria-label", "value"], Ze = { value: -1 }, F = ["value"], I = ["disabled"], L = { value: -1 }, Qe = ["value"], R = {
	key: 0,
	role: "alert"
}, $e = /*@__PURE__*/ Le({
	__name: "NameManager",
	props: {
		workbook: {},
		selection: {}
	},
	emits: ["close", "change"],
	setup(e, { emit: t }) {
		let r = e, i = t, a = _(() => r.workbook.names.map((e, t) => ({
			item: e,
			index: t
		})).filter(({ item: e }) => !e.hidden && !/^_xl(?:nm|fn)\./i.test(e.name))), o = T(-1), s = T(""), c = T(""), l = T(""), u = T(""), d = T(-1);
		function f(e) {
			o.value = e;
			let t = r.workbook.names[e], n = h(r.selection), i = (e, t) => `$${p(t)}$${e + 1}`, a = i(n.r1, n.c1), f = i(n.r2, n.c2), ee = r.workbook.sheets[r.workbook.active].name.replace(/'/g, "''");
			s.value = t?.name ?? "", d.value = t?.scope ?? -1, c.value = "=" + (t?.ref ?? `'${ee}'!${a}${a === f ? "" : ":" + f}`), l.value = t?.comment ?? "", u.value = "";
		}
		f(-1);
		function ee() {
			let e = s.value.trim(), t = c.value.trim().replace(/^=/, ""), a = d.value < 0 ? void 0 : d.value, f = r.workbook.names[o.value];
			if (e !== f?.name) {
				if (!pe(e)) {
					u.value = N("Enter a valid name that is not a cell reference.");
					return;
				}
				if (f?.name.toLowerCase() !== e.toLowerCase() && r.workbook.names.some((t) => (f || t.scope === a) && t.name.toLowerCase() === e.toLowerCase())) {
					u.value = N("This name is already in use.");
					return;
				}
			}
			try {
				n(t);
			} catch {
				u.value = N("Check the formula in Refers to.");
				return;
			}
			i("change", o.value, {
				name: e,
				scope: a,
				ref: t,
				comment: l.value || void 0
			});
		}
		return (t, n) => (w(), v(O(ue), {
			title: O(N)("Name Manager"),
			width: 460,
			onClose: n[7] ||= (e) => i("close")
		}, {
			foot: A(() => [
				o.value >= 0 ? (w(), b("button", {
					key: 0,
					class: "btn",
					onClick: n[5] ||= (e) => i("change", o.value)
				}, D(O(N)("Delete")), 1)) : y("", !0),
				x("button", {
					class: "btn primary",
					onClick: ee
				}, D(O(N)("OK")), 1),
				x("button", {
					class: "btn",
					onClick: n[6] ||= (e) => i("close")
				}, D(O(N)("Cancel")), 1)
			]),
			default: A(() => [x("div", Xe, [
				x("select", {
					"aria-label": O(N)("Defined Names"),
					value: o.value,
					onChange: n[0] ||= (e) => f(+e.target.value)
				}, [x("option", Ze, D(O(N)("New Name")), 1), (w(!0), b(g, null, E(a.value, ({ item: t, index: n }) => (w(), b("option", {
					key: n,
					value: n
				}, D(t.name) + " — " + D(t.scope == null ? O(N)("Workbook") : e.workbook.sheets[t.scope]?.name), 9, F))), 128))], 40, P),
				x("label", null, [S(D(O(N)("Name")), 1), j(x("input", { "onUpdate:modelValue": n[1] ||= (e) => s.value = e }, null, 512), [[k, s.value]])]),
				x("label", null, [S(D(O(N)("Scope")), 1), j(x("select", {
					"onUpdate:modelValue": n[2] ||= (e) => d.value = e,
					disabled: o.value >= 0
				}, [x("option", L, D(O(N)("Workbook")), 1), (w(!0), b(g, null, E(e.workbook.sheets, (e, t) => (w(), b("option", {
					key: t,
					value: t
				}, D(e.name), 9, Qe))), 128))], 8, I), [[We, d.value]])]),
				x("label", null, [S(D(O(N)("Refers to")), 1), j(x("input", { "onUpdate:modelValue": n[3] ||= (e) => c.value = e }, null, 512), [[k, c.value]])]),
				x("label", null, [S(D(O(N)("Comment")), 1), j(x("input", { "onUpdate:modelValue": n[4] ||= (e) => l.value = e }, null, 512), [[k, l.value]])]),
				u.value ? (w(), b("span", R, D(u.value), 1)) : y("", !0)
			])]),
			_: 1
		}, 8, ["title"]));
	}
}), et = (e, t) => {
	let n = e.__vccOpts || e;
	for (let [e, r] of t) n[e] = r;
	return n;
}, tt = /*#__PURE__*/ et($e, [["__scopeId", "data-v-7ca8f2e3"]]), nt = { class: "filter-fields" }, rt = ["aria-label"], it = ["value"], at = ["aria-label"], ot = ["value"], st = ["aria-label"], ct = { key: 0 }, lt = ["aria-label"], ut = { value: !0 }, dt = { value: !1 }, ft = ["aria-label"], pt = ["value"], mt = ["aria-label"], ht = ["placeholder"], z = ["checked", "indeterminate"], gt = { class: "values" }, B = ["value"], V = ["disabled"], _t = /*#__PURE__*/ et(/* @__PURE__ */ Le({
	__name: "FilterDialog",
	props: {
		sheet: {},
		range: {},
		initial: {}
	},
	emits: [
		"close",
		"apply",
		"remove"
	],
	setup(e, { emit: t }) {
		let n = e, r = t, i = T(n.initial), a = T(""), o = T(/* @__PURE__ */ new Set()), s = T(200), c = new Intl.Collator(void 0, { numeric: !0 }), l = _(() => {
			let e = /* @__PURE__ */ new Map();
			for (let t = n.range.r1 + 1; t <= n.range.r2; t++) {
				let r = ge(n.sheet, t, i.value);
				e.has(r.toUpperCase()) || e.set(r.toUpperCase(), r);
			}
			return [...e.values()].sort(c.compare);
		}), u = _(() => {
			let e = a.value.toUpperCase();
			return e ? l.value.filter((t) => t.toUpperCase().includes(e)) : l.value;
		}), d = _(() => u.value.filter((e) => o.value.has(e)).length);
		function f(e) {
			for (let t of u.value) e ? o.value.add(t) : o.value.delete(t);
		}
		Ge([a, i], () => {
			s.value = 200;
		});
		let ee = _(() => n.sheet.autoFilter?.cols.find((e) => e.col === i.value - n.range.c1)), te = [
			"equal",
			"notEqual",
			"greaterThan",
			"greaterThanOrEqual",
			"lessThan",
			"lessThanOrEqual"
		], ne = [
			"=",
			"≠",
			">",
			"≥",
			"<",
			"≤"
		], re = T(!1), ie = T("equal"), ae = T(""), oe = T(!1), se = T(!0), ce = T("equal"), le = T("");
		Ge(i, () => {
			a.value = "";
			let e = ee.value, t = e?.custom?.list ?? [];
			re.value = !!t.length, ie.value = t[0]?.op ?? "equal", ae.value = t[0]?.val ?? "", oe.value = t.length > 1, se.value = !!e?.custom?.and, ce.value = t[1]?.op ?? "equal", le.value = t[1]?.val ?? "";
			let n = new Set(e?.values?.map((e) => e.toUpperCase()));
			o.value = new Set(l.value.filter((t) => !e?.values || (t ? n.has(t.toUpperCase()) : e.blank)));
		}, { immediate: !0 });
		function de() {
			let e = i.value - n.range.c1, t = ee.value?.hiddenButton;
			if (re.value) {
				let n = [{
					op: ie.value,
					val: ae.value
				}];
				oe.value && n.push({
					op: ce.value,
					val: le.value
				}), r("apply", e, {
					col: e,
					hiddenButton: t,
					custom: {
						and: oe.value && se.value,
						list: n
					}
				});
			} else o.value.size === l.value.length ? r("apply", e, t ? {
				col: e,
				hiddenButton: t
			} : void 0) : r("apply", e, {
				col: e,
				hiddenButton: t,
				values: [...o.value].filter(Boolean),
				blank: o.value.has("")
			});
		}
		return (t, n) => (w(), v(O(ue), {
			title: O(N)("Filter"),
			width: 390,
			onClose: n[14] ||= (e) => r("close")
		}, {
			foot: A(() => [
				e.sheet.autoFilter ? (w(), b("button", {
					key: 0,
					class: "btn",
					onClick: n[12] ||= (e) => r("remove")
				}, D(O(N)("Remove Filter")), 1)) : y("", !0),
				x("button", {
					class: "btn primary",
					disabled: !re.value && !o.value.size,
					onClick: de
				}, D(O(N)("OK")), 9, V),
				x("button", {
					class: "btn",
					onClick: n[13] ||= (e) => r("close")
				}, D(O(N)("Cancel")), 1)
			]),
			default: A(() => [x("div", nt, [
				j(x("select", {
					"onUpdate:modelValue": n[0] ||= (e) => i.value = e,
					"aria-label": O(N)("Column")
				}, [(w(!0), b(g, null, E(e.range.c2 - e.range.c1 + 1, (t) => (w(), b("option", {
					key: t,
					value: e.range.c1 + t - 1
				}, D(O(p)(e.range.c1 + t - 1)) + " — " + D(O(ge)(e.sheet, e.range.r1, e.range.c1 + t - 1)), 9, it))), 128))], 8, rt), [[We, i.value]]),
				x("label", null, [j(x("input", {
					type: "checkbox",
					"onUpdate:modelValue": n[1] ||= (e) => re.value = e
				}, null, 512), [[Ue, re.value]]), S(" " + D(O(N)("Custom Filter")), 1)]),
				re.value ? (w(), b(g, { key: 0 }, [
					x("div", null, [j(x("select", {
						"onUpdate:modelValue": n[2] ||= (e) => ie.value = e,
						"aria-label": O(N)("Operator")
					}, [(w(), b(g, null, E(te, (e, t) => x("option", {
						key: e,
						value: e
					}, D(ne[t]), 9, ot)), 64))], 8, at), [[We, ie.value]]), j(x("input", {
						"onUpdate:modelValue": n[3] ||= (e) => ae.value = e,
						"aria-label": O(N)("Value")
					}, null, 8, st), [[k, ae.value]])]),
					x("label", null, [j(x("input", {
						type: "checkbox",
						"onUpdate:modelValue": n[4] ||= (e) => oe.value = e
					}, null, 512), [[Ue, oe.value]]), S(" " + D(O(N)("Second condition")), 1)]),
					oe.value ? (w(), b("div", ct, [
						j(x("select", {
							"onUpdate:modelValue": n[5] ||= (e) => se.value = e,
							"aria-label": O(N)("Combine conditions")
						}, [x("option", ut, D(O(N)("And")), 1), x("option", dt, D(O(N)("Or")), 1)], 8, lt), [[We, se.value]]),
						j(x("select", {
							"onUpdate:modelValue": n[6] ||= (e) => ce.value = e,
							"aria-label": O(N)("Second operator")
						}, [(w(), b(g, null, E(te, (e, t) => x("option", {
							key: e,
							value: e
						}, D(ne[t]), 9, pt)), 64))], 8, ft), [[We, ce.value]]),
						j(x("input", {
							"onUpdate:modelValue": n[7] ||= (e) => le.value = e,
							"aria-label": O(N)("Second value")
						}, null, 8, mt), [[k, le.value]])
					])) : y("", !0)
				], 64)) : (w(), b(g, { key: 1 }, [
					j(x("input", {
						type: "search",
						"onUpdate:modelValue": n[8] ||= (e) => a.value = e,
						placeholder: O(N)("Search")
					}, null, 8, ht), [[k, a.value]]),
					x("label", null, [x("input", {
						type: "checkbox",
						checked: d.value > 0 && d.value === u.value.length,
						indeterminate: d.value > 0 && d.value < u.value.length,
						onChange: n[9] ||= (e) => f(e.target.checked)
					}, null, 40, z), S(" " + D(a.value ? O(N)("Select All Search Results") : O(N)("Select All")), 1)]),
					x("div", gt, [(w(!0), b(g, null, E(u.value.slice(0, s.value), (e) => (w(), b("label", { key: e }, [j(x("input", {
						type: "checkbox",
						"onUpdate:modelValue": n[10] ||= (e) => o.value = e,
						value: e
					}, null, 8, B), [[Ue, o.value]]), S(" " + D(e || O(N)("(Blanks)")), 1)]))), 128)), u.value.length > s.value ? (w(), b("button", {
						key: 0,
						class: "btn",
						onClick: n[11] ||= (e) => s.value += 200
					}, D(O(N)("Show More")), 1)) : y("", !0)])
				], 64))
			])]),
			_: 1
		}, 8, ["title"]));
	}
}), [["__scopeId", "data-v-e366b37b"]]), vt = { key: 0 }, H = {
	key: 1,
	role: "alert"
}, U = { key: 1 }, yt = { value: "bar" }, bt = { value: "line" }, xt = /* @__PURE__ */ Le({
	__name: "ChartDialog",
	props: {
		chart: {},
		index: {},
		sheet: {}
	},
	emits: [
		"close",
		"apply",
		"remove"
	],
	setup(e, { emit: n }) {
		let r = e, i = n, a = T(r.chart.title || ""), o = T(r.chart.type), s = T(""), c = T(!1);
		function l() {
			try {
				let e = s.value.trim() ? t(r.sheet, r.chart, s.value) : r.chart;
				i("apply", a.value, o.value, e);
			} catch (e) {
				if (!(e instanceof RangeError)) throw e;
				c.value = !0;
			}
		}
		return (t, n) => (w(), v(O(ue), {
			title: O(N)("Chart"),
			width: 360,
			onClose: n[5] ||= (e) => i("close")
		}, {
			foot: A(() => [
				!e.chart.part && e.index >= 0 ? (w(), b("button", {
					key: 0,
					class: "btn",
					onClick: n[3] ||= (e) => i("remove")
				}, D(O(N)("Delete")), 1)) : y("", !0),
				x("button", {
					class: "btn primary",
					onClick: l
				}, D(O(N)("OK")), 1),
				x("button", {
					class: "btn",
					onClick: n[4] ||= (e) => i("close")
				}, D(O(N)("Cancel")), 1)
			]),
			default: A(() => [
				x("label", null, [S(D(O(N)("Chart Title")) + " ", 1), j(x("input", {
					"onUpdate:modelValue": n[0] ||= (e) => a.value = e,
					onKeydown: Ke(l, ["enter"])
				}, null, 544), [[k, a.value]])]),
				!e.chart.part || e.chart.rangeEditable ? (w(), b(g, { key: 0 }, [
					x("p", null, [x("label", null, [S(D(O(N)("New data range")) + " ", 1), j(x("input", {
						"onUpdate:modelValue": n[1] ||= (e) => s.value = e,
						placeholder: "A1:B10",
						onKeydown: Ke(l, ["enter"])
					}, null, 544), [[k, s.value]])])]),
					x("p", null, D(O(N)("Include headers and categories on this sheet. Leave blank to keep the current data.")), 1),
					e.chart.part ? (w(), b("p", vt, D(O(N)("Required data columns")) + ": " + D(e.chart.series.length), 1)) : y("", !0),
					c.value ? (w(), b("p", H, D(O(N)("Check the range and number of columns.")), 1)) : y("", !0)
				], 64)) : y("", !0),
				e.chart.part ? y("", !0) : (w(), b("p", U, [x("label", null, [S(D(O(N)("Chart Type")) + " ", 1), j(x("select", { "onUpdate:modelValue": n[2] ||= (e) => o.value = e }, [x("option", yt, D(O(N)("Clustered Column")), 1), x("option", bt, D(O(N)("Line")), 1)], 512), [[We, o.value]])])]))
			]),
			_: 1
		}, 8, ["title"]));
	}
}), St = { key: 0 }, Ct = { key: 0 }, wt = ["value"], Tt = { key: 1 }, W = ["disabled"], G = {
	key: 0,
	role: "alert"
}, Et = /*#__PURE__*/ et(/* @__PURE__ */ Le({
	__name: "PivotSource",
	props: {
		report: {},
		workbook: {},
		readonly: { type: Boolean }
	},
	emits: ["change"],
	setup(e, { emit: t }) {
		let n = e, r = t, i = T(!1), a = T(n.report.source ?? ""), o = T(n.report.summary?.operation), s = {
			sum: N("Sum"),
			count: N("Count"),
			countNums: N("Count Numbers"),
			average: N("Average"),
			min: N("Minimum"),
			max: N("Maximum")
		}, c = T(), l = T(100), u = T(!1);
		function d() {
			let e = n.report.summary;
			e && o.value && (c.value = re(n.workbook, {
				...n.report,
				source: a.value.trim(),
				summary: {
					...e,
					operation: o.value
				}
			}), u.value = !c.value, l.value = 100);
		}
		return Ge([a, o], () => {
			c.value = void 0, u.value = !1;
		}), (t, n) => (w(), b(g, null, [
			e.report.refreshOnLoad ? (w(), b("p", St, D(O(N)("Refresh on open is enabled for this cache.")), 1)) : y("", !0),
			e.readonly ? y("", !0) : (w(), b("form", {
				key: 1,
				onSubmit: n[3] ||= qe((e) => r("change", a.value, o.value, i.value), ["prevent"])
			}, [
				x("label", null, [S(D(O(N)("Source range")) + " ", 1), j(x("input", { "onUpdate:modelValue": n[0] ||= (e) => a.value = e }, null, 512), [[k, a.value]])]),
				e.report.summary ? (w(), b("p", Ct, [x("label", null, [S(D(O(N)("Summarize values by")) + " ", 1), j(x("select", { "onUpdate:modelValue": n[1] ||= (e) => o.value = e }, [(w(), b(g, null, E(s, (e, t) => x("option", {
					key: t,
					value: t
				}, D(e), 9, wt)), 64))], 512), [[We, o.value]])])])) : y("", !0),
				e.report.cacheLabels ? (w(), b("p", Tt, [x("label", null, [j(x("input", {
					"onUpdate:modelValue": n[2] ||= (e) => i.value = e,
					type: "checkbox"
				}, null, 512), [[Ue, i.value]]), S(" " + D(O(N)("Save a snapshot of the source in the pivot cache")), 1)])])) : y("", !0),
				x("button", {
					class: "btn",
					disabled: !a.value.trim()
				}, D(O(N)("Apply and refresh on open")), 9, W),
				x("p", null, D(O(N)("The range applies to all PivotTables sharing this cache. Keep the same headers. The calculation applies only to this PivotTable.")), 1)
			], 32)),
			e.report.summary ? (w(), b(g, { key: 2 }, [
				x("button", {
					class: "btn",
					onClick: d
				}, D(O(N)("Recalculate source summary")), 1),
				u.value ? (w(), b("p", G, D(O(N)("Check the source headers, range and cell errors.")), 1)) : y("", !0),
				c.value ? (w(), b(g, { key: 1 }, [
					x("p", null, D(O(N)("Local preview only. Slicers and filters are ignored.")), 1),
					x("table", null, [x("thead", null, [x("tr", null, [x("th", null, D(e.report.fields?.[e.report.summary.row]), 1), x("th", null, D(o.value) + " · " + D(e.report.fields?.[e.report.summary.value]), 1)])]), x("tbody", null, [(w(!0), b(g, null, E(c.value.slice(0, l.value), (e, t) => (w(), b("tr", { key: t }, [x("td", null, D(e.label || O(N)("(Blanks)")), 1), x("td", null, D(e.value ?? "—"), 1)]))), 128))])]),
					c.value.length > l.value ? (w(), b("button", {
						key: 0,
						class: "btn",
						onClick: n[4] ||= (e) => l.value += 100
					}, D(O(N)("Show More")), 1)) : y("", !0)
				], 64)) : y("", !0)
			], 64)) : y("", !0)
		], 64));
	}
}), [["__scopeId", "data-v-7bcc961c"]]), Dt = { class: "choices" }, K = ["value"], q = ["disabled"], Ot = /*#__PURE__*/ et(/* @__PURE__ */ Le({
	__name: "SlicerItems",
	props: { state: {} },
	emits: ["apply"],
	setup(e, { emit: t }) {
		let n = e, r = t, i = T(n.state.selected.slice());
		return (t, n) => (w(), b("form", { onSubmit: n[2] ||= qe((e) => r("apply", i.value), ["prevent"]) }, [
			x("div", Dt, [(w(!0), b(g, null, E(e.state.labels, (e, t) => (w(), b("label", { key: t }, [j(x("input", {
				"onUpdate:modelValue": n[0] ||= (e) => i.value = e,
				type: "checkbox",
				value: t
			}, null, 8, K), [[Ue, i.value]]), S(" " + D(e), 1)]))), 128))]),
			x("button", {
				type: "button",
				class: "btn",
				onClick: n[1] ||= (t) => i.value = e.state.labels.map((e, t) => t)
			}, D(O(N)("Select All")), 1),
			x("button", {
				class: "btn",
				disabled: !i.value.length
			}, D(O(N)("Apply and refresh on open")), 9, q)
		], 32));
	}
}), [["__scopeId", "data-v-ead06dd2"]]), kt = ["data-look", "data-layout"], At = { class: "app" }, jt = { class: "cmdbars" }, Mt = { class: "menurow" }, Nt = { class: "toolbars" }, Pt = { class: "tb-row" }, Ft = { class: "tb-row" }, It = { class: "formulabar" }, Lt = ["value"], Rt = ["value"], zt = { class: "main" }, Bt = { class: "center" }, Vt = ["value"], Ht = ["onMousedown"], Ut = { class: "stabrow" }, Wt = [
	"onClick",
	"onDblclick",
	"onContextmenu"
], Gt = ["aria-label", "value"], Kt = { class: "about" }, qt = { class: "conversation" }, Jt = ["onClick"], Yt = { key: 1 }, Xt = { key: 2 }, Zt = { key: 3 }, Qt = ["value", "onChange"], $t = { class: "conversation" }, en = { key: 0 }, tn = ["aria-label"], nn = ["disabled"], rn = { class: "cf-form" }, an = { class: "cf-row" }, on = { class: "cf-row comment-text" }, sn = { class: "cf-form" }, cn = { class: "cf-row" }, ln = { value: "portrait" }, un = { value: "landscape" }, dn = { class: "cf-row" }, fn = { class: "cf-row" }, pn = { class: "check-row" }, mn = { class: "check-row" }, hn = { class: "check-row" }, gn = { class: "check-row" }, _n = { class: "cf-form" }, vn = { class: "cf-row" }, yn = ["value"], bn = {
	key: 0,
	class: "cf-row"
}, xn = ["value"], Sn = {
	key: 1,
	class: "cf-row"
}, Cn = {
	key: 2,
	class: "cf-row"
}, wn = {
	key: 3,
	class: "cf-row"
}, Tn = ["placeholder"], En = { class: "cf-form" }, Dn = { class: "cf-row" }, On = ["value"], kn = {
	key: 0,
	class: "cf-row"
}, An = {
	key: 1,
	class: "cf-row"
}, jn = { class: "cf-row" }, Mn = ["value"], Nn = /*#__PURE__*/ et(/* @__PURE__ */ Le({
	name: "VExcel",
	props: {
		src: {},
		fileName: {},
		look: {},
		readonly: { type: Boolean }
	},
	emits: [
		"ready",
		"change",
		"save",
		"error",
		"openRequest",
		"saveRequest"
	],
	setup(t, { expose: n, emit: re }) {
		let p = t, pe = re, { look: ge, layout: Le } = Fe(p.look);
		Ge(() => p.look, (e) => {
			e && (ge.value = e);
		});
		let M = T(null), Xe = T(null), P = T(null), Ze = T(null), F = T(fe()), I = T({
			r: 0,
			c: 0,
			r2: 0,
			c2: 0
		}), L = T({
			x: 0,
			y: 0
		}), Qe = T(""), R = T(null), $e = T(p.fileName || "Book1"), et = T(!1), nt = T(""), rt = T(""), it = T(0), at = T({
			w: 800,
			h: 500
		}), ot = null, st = [], ct = "xlsx", lt = null, ut = !1, dt = [], ft = [], pt = null, mt = !1, ht = T(""), z = null, gt = null, B = _(() => F.value.sheets[F.value.active]), V = _({
			get: () => B.value.zoom ?? 100,
			set: (e) => {
				B.value.zoom = e;
			}
		}), vt = _({
			get: () => B.value.showGrid !== !1,
			set: (e) => {
				B.value.showGrid = e;
			}
		}), H = _(() => V.value / 100), U = _(() => (it.value, c(B.value))), yt = _(() => U.value.xs[U.value.nw]), bt = _(() => U.value.ys[U.value.nh]), St = _(() => Oe(B.value, I.value.r, I.value.c)), Ct = _(() => St.value?.f == null ? St.value?.v == null ? "" : String(St.value.v) : "=" + St.value.f), wt = _(() => {
			it.value;
			let e = h(I.value), t = 0, n = 0, r = 0;
			for (let i = e.r1; i <= e.r2; i++) for (let a = e.c1; a <= e.c2; a++) {
				let e = Oe(B.value, i, a);
				e && typeof e.v == "number" && (t += e.v, r++), e && e.v != null && e.v !== "" && n++;
			}
			return {
				sum: t,
				count: n,
				avg: r ? t / r : 0,
				n: r
			};
		}), Tt = _(() => {
			if (!R.value) return {};
			let e = V.value / 100, t = se(U.value, B.value, R.value.r, R.value.c);
			return {
				left: (t.x - L.value.x) * e + "px",
				top: (t.y - L.value.y) * e + "px",
				width: Math.max(60, t.w * e) + "px",
				height: Math.max(20, t.h * e) + "px",
				fontSize: 11 * e + "px"
			};
		});
		function W(e) {
			rt.value = e, setTimeout(() => {
				rt.value === e && (rt.value = "");
			}, 5e3);
		}
		function G(e) {
			et.value !== e && (et.value = e, pe("change", e));
		}
		function Dt() {
			Xe.value && je(Xe.value, {
				sheet: B.value,
				wb: F.value,
				layout: U.value,
				sel: I.value,
				scrollX: L.value.x,
				scrollY: L.value.y,
				zoom: V.value / 100,
				showGrid: vt.value
			});
		}
		function K() {
			it.value++, C(Dt);
		}
		function q() {
			dt.push(o(F.value)), dt.length > 50 && dt.shift(), ft.length = 0;
		}
		function Nn() {
			let e = dt.pop();
			e && (ft.push(o(F.value)), F.value = e, m(F.value), K(), G(!0));
		}
		function Pn() {
			let e = ft.pop();
			e && (dt.push(o(F.value)), F.value = e, m(F.value), K(), G(!0));
		}
		function Fn(e = "down") {
			if (!R.value) return;
			let { r: t, c: n, value: r } = R.value;
			if (In(t, n, r)) {
				if (R.value = null, q(), !Ln(t, n, r)) dt.pop();
				else {
					if (e !== "none") {
						let r = Ne(U.value.ys, t, +(e === "down")), i = Ne(U.value.xs, n, +(e === "right"));
						I.value = {
							r,
							c: i,
							r2: r,
							c2: i
						}, wi(r, i);
					}
					K(), C(() => M.value?.focus());
				}
			}
		}
		function In(e, t, n) {
			if (n === "" || n.startsWith("=")) return !0;
			let r = Number(n), i = n.trim() !== "" && !isNaN(r) && /^[-+]?[\d.,]+(e[-+]?\d+)?%?$/i.test(n.trim()), a = ve(F.value, B.value, e, t, i ? r : n);
			return !a || a.showError === !1 || (W(de(a)), a.errorStyle === "information" || a.errorStyle === "warning");
		}
		function Ln(e, t, n) {
			let r = Oe(B.value, e, t), i;
			if (n === "") i = r?.s == null ? void 0 : { s: r.s };
			else if (n.startsWith("=")) i = {
				f: n.slice(1),
				s: r?.s
			};
			else {
				let e = Number(n);
				i = n.trim() !== "" && !isNaN(e) && /^[-+]?[\d.,]+(e[-+]?\d+)?%?$/i.test(n.trim()) ? {
					v: e,
					t: "n",
					s: r?.s
				} : {
					v: n,
					t: "s",
					s: r?.s
				};
			}
			if (ne(B.value, e, t, i), m(F.value), i?.f != null) {
				let n = Oe(B.value, e, t), i = ve(F.value, B.value, e, t, n?.v ?? "");
				if (i && i.errorStyle !== "information" && i.errorStyle !== "warning") return ne(B.value, e, t, r), m(F.value), W(de(i)), !1;
			}
			return G(!0), !0;
		}
		function Rn(e) {
			if (p.readonly) return;
			let { r: t, c: n } = I.value;
			R.value = {
				r: t,
				c: n,
				value: e ?? (St.value?.f == null ? String(St.value?.v ?? "") : "=" + St.value.f)
			}, C(() => {
				Ze.value?.focus(), e ?? Ze.value?.select();
			});
		}
		function zn() {
			q();
			let e = h(I.value);
			for (let t = e.r1; t <= e.r2; t++) for (let n = e.c1; n <= e.c2; n++) {
				let e = Oe(B.value, t, n);
				ne(B.value, t, n, e?.s == null ? void 0 : { s: e.s });
			}
			m(F.value), G(!0), K();
		}
		function J(e) {
			q();
			let t = h(I.value);
			for (let n = t.r1; n <= t.r2; n++) for (let r = t.c1; r <= t.c2; r++) {
				let t = Oe(B.value, n, r) || {}, i = { ...t.s == null ? {} : F.value.styles[t.s] };
				e(i), ne(B.value, n, r, {
					...t,
					s: he(F.value, i)
				});
			}
			G(!0), K();
		}
		let Bn = [
			{
				label: "Light Red Fill with Dark Red Text",
				fill: "#ffc7ce",
				color: "#9c0006"
			},
			{
				label: "Yellow Fill with Dark Yellow Text",
				fill: "#ffeb9c",
				color: "#9c6500"
			},
			{
				label: "Green Fill with Dark Green Text",
				fill: "#c6efce",
				color: "#006100"
			}
		], Vn = [
			{
				id: "greaterThan",
				label: N("Greater Than…")
			},
			{
				id: "lessThan",
				label: N("Less Than…")
			},
			{
				id: "between",
				label: N("Between…")
			},
			{
				id: "equal",
				label: N("Equal To…")
			},
			{
				id: "containsText",
				label: N("Text that Contains…")
			},
			{
				id: "duplicateValues",
				label: N("Duplicate Values…")
			}
		], Y = T(null);
		function Hn(e = "greaterThan") {
			p.readonly || (Y.value = {
				kind: e,
				v1: "",
				v2: "",
				preset: 0
			});
		}
		function Un() {
			let e = Y.value;
			if (!e) return;
			if (e.kind !== "duplicateValues" && e.v1.trim() === "") {
				W(N("Enter a value for the rule."));
				return;
			}
			if (e.kind === "between" && e.v2.trim() === "") {
				W(N("Enter both values for the rule."));
				return;
			}
			q();
			let t = h(I.value), n = Bn[e.preset] || Bn[0], r = {
				fill: n.fill,
				font: { color: n.color }
			}, i = JSON.stringify(r), a = F.value.dxfs.findIndex((e) => !e.raw && JSON.stringify(e.style) === i);
			a < 0 && (a = F.value.dxfs.length, F.value.dxfs.push({ style: r }));
			let o = {
				type: "cellIs",
				priority: B.value.cf.length ? Math.min(...B.value.cf.map((e) => e.priority)) - 1 : 1,
				dxfId: a,
				ranges: [t]
			}, c = (e) => {
				let t = e.trim();
				return t !== "" && !isNaN(Number(t)) ? t : JSON.stringify(e);
			};
			e.kind === "duplicateValues" ? o.type = "duplicateValues" : e.kind === "containsText" ? (o.type = "containsText", o.operator = "containsText", o.text = e.v1, o.formulas = [`NOT(ISERROR(SEARCH(${JSON.stringify(e.v1)},${s(t.r1, t.c1)})))`]) : (o.operator = e.kind, o.formulas = e.kind === "between" ? [c(e.v1), c(e.v2)] : [c(e.v1)]), B.value.cf.push(o), Y.value = null, G(!0), K();
		}
		function Wn() {
			if (p.readonly) return;
			let e = h(I.value), t = B.value.cf.filter((t) => !t.ranges.some((t) => t.r1 <= e.r2 && t.r2 >= e.r1 && t.c1 <= e.c2 && t.c2 >= e.c1));
			t.length !== B.value.cf.length && (q(), B.value.cf = t, G(!0), K());
		}
		let Gn = [
			...Vn.map((e) => ({
				label: e.label,
				run: () => Hn(e.id)
			})),
			{ sep: !0 },
			{
				label: N("Clear Rules from Selected Cells"),
				run: Wn
			}
		], Kn = [
			{
				id: "any",
				label: N("Any value")
			},
			{
				id: "whole",
				label: N("Whole number")
			},
			{
				id: "decimal",
				label: N("Decimal")
			},
			{
				id: "list",
				label: N("List")
			},
			{
				id: "date",
				label: N("Date")
			},
			{
				id: "textLength",
				label: N("Text length")
			},
			{
				id: "custom",
				label: N("Custom")
			}
		], qn = [
			{
				id: "between",
				label: N("between")
			},
			{
				id: "notBetween",
				label: N("not between")
			},
			{
				id: "equal",
				label: N("equal to")
			},
			{
				id: "notEqual",
				label: N("not equal to")
			},
			{
				id: "greaterThan",
				label: N("greater than")
			},
			{
				id: "lessThan",
				label: N("less than")
			},
			{
				id: "greaterThanOrEqual",
				label: N("greater than or equal to")
			},
			{
				id: "lessThanOrEqual",
				label: N("less than or equal to")
			}
		], X = T(null), Jn = T(!1), Yn = _(() => {
			it.value;
			let e = De(B.value, I.value.r, I.value.c);
			return !e || e.type !== "list" || e.showDrop === !1 ? [] : Ce(F.value, B.value, e, I.value.r, I.value.c);
		});
		function Xn() {
			if (p.readonly) return;
			let e = De(B.value, I.value.r, I.value.c);
			X.value = {
				type: e?.type && e.type !== "none" ? e.type : "whole",
				op: e?.operator || "between",
				v1: e?.f1 || "",
				v2: e?.f2 || "",
				error: e?.error || ""
			};
		}
		function Zn() {
			let e = X.value;
			if (!e) return;
			if (e.type !== "any" && e.type !== "list" && e.v1.trim() === "") {
				W(N("Enter a value for the rule."));
				return;
			}
			if (e.type === "list" && e.v1.trim() === "") {
				W(N("Enter the list, separated by commas."));
				return;
			}
			if ((e.op === "between" || e.op === "notBetween") && e.type !== "list" && e.type !== "custom" && e.v2.trim() === "") {
				W(N("Enter both values for the rule."));
				return;
			}
			q();
			let t = h(I.value);
			if (B.value.dv = B.value.dv.filter((e) => e.ranges.length !== 1 || e.ranges[0].r1 !== t.r1 || e.ranges[0].r2 !== t.r2 || e.ranges[0].c1 !== t.c1 || e.ranges[0].c2 !== t.c2), e.type !== "any") {
				let n = {
					type: e.type,
					ranges: [t],
					allowBlank: !0,
					showError: !0
				};
				e.error.trim() && (n.error = e.error), e.type === "list" ? n.f1 = "\"" + e.v1.split(",").map((e) => e.trim()).filter((e) => e !== "").join(",") + "\"" : (n.operator = e.type === "custom" ? void 0 : e.op, n.f1 = e.v1.trim().replace(/^=/, ""), (e.op === "between" || e.op === "notBetween") && (n.f2 = e.v2.trim().replace(/^=/, ""))), B.value.dv.push(n);
			}
			X.value = null, G(!0), K();
		}
		function Qn() {
			if (p.readonly) return;
			let e = h(I.value), t = B.value.dv.filter((t) => !t.ranges.some((t) => t.r1 <= e.r2 && t.r2 >= e.r1 && t.c1 <= e.c2 && t.c2 >= e.c1));
			t.length !== B.value.dv.length && (q(), B.value.dv = t, G(!0), K());
		}
		function $n() {
			let e = V.value / 100, t = se(U.value, B.value, I.value.r, I.value.c), n = (t.x - L.value.x) * e, r = (t.y - L.value.y) * e;
			return n + t.w * e < 0 || r + t.h * e < 0 ? null : {
				left: n + t.w * e - 16 + "px",
				top: r + "px",
				width: Math.max(80, t.w * e) + "px"
			};
		}
		let er = _(() => {
			let e = Yn.value.length ? $n() : null;
			return e ? {
				left: e.left,
				top: e.top
			} : {};
		}), tr = _(() => {
			let e = $n();
			return e ? {
				left: parseFloat(e.left) - Math.max(0, parseFloat(e.width) - 16) + "px",
				top: parseFloat(e.top) + 16 + "px",
				minWidth: e.width
			} : {};
		});
		function nr(e) {
			Jn.value = !1;
			let { r: t, c: n } = I.value;
			q(), Ln(t, n, String(e.v)), K();
		}
		function rr(e) {
			let t = P.value.getBoundingClientRect(), n = (e.clientX - t.left) / H.value, r = (e.clientY - t.top) / H.value;
			return {
				x: n < U.value.xs[0] ? n : n + L.value.x,
				y: r < U.value.ys[0] ? r : r + L.value.y
			};
		}
		function ir(e) {
			if (B.value.showHeaders === !1) return null;
			let { x: t, y: n } = rr(e), r = U.value, i = r.xs[0], a = r.ys[0], o = 4 / H.value;
			if (n >= 0 && n < a && t >= i) for (let e = 0; e < r.nw; e++) {
				let n = r.xs[e + 1];
				if (n > r.xs[e] && Math.abs(t - n) <= o) return {
					axis: "col",
					index: e,
					point: t
				};
			}
			if (t >= 0 && t < i && n >= a) for (let e = 0; e < r.nh; e++) {
				let t = r.ys[e + 1];
				if (t > r.ys[e] && Math.abs(n - t) <= o) return {
					axis: "row",
					index: e,
					point: n
				};
			}
			return null;
		}
		function ar(e, t) {
			let n = e === "row" ? U.value.ys : U.value.xs, r = n.length - 1;
			if (t < n[0]) return 0;
			for (let e = 0; e < r; e++) if (t < n[e + 1]) return e;
			return r - 1;
		}
		function or(e, t, n) {
			let r = Math.min(t, n), i = Math.max(t, n);
			I.value = e === "row" ? {
				r,
				c: 0,
				r2: i,
				c2: U.value.nw - 1
			} : {
				r: 0,
				c: r,
				r2: U.value.nh - 1,
				c2: i
			}, K();
		}
		function sr(e, t) {
			let n = P.value.getBoundingClientRect(), r = (t === "col" ? e.clientX - n.left : e.clientY - n.top) / H.value;
			return Math.max(t === "col" ? U.value.xs[0] : U.value.ys[0], r + (t === "col" ? L.value.x : L.value.y));
		}
		function cr(e) {
			if (R.value && Fn("none"), R.value || e.button !== 0) return;
			if (!p.readonly) {
				let t = ir(e);
				if (t) {
					let n = t.axis === "col" ? B.value.colWidths.get(t.index) ?? B.value.defaultColWidth : B.value.rowHeights.get(t.index) ?? B.value.defaultRowHeight;
					z = {
						axis: t.axis,
						index: t.index,
						start: t.point,
						size: n,
						changed: !1
					}, ht.value = t.axis, e.currentTarget instanceof HTMLElement && e.currentTarget.setPointerCapture(e.pointerId);
					return;
				}
			}
			let { x: t, y: n } = rr(e), r = U.value.xs[0], i = U.value.ys[0];
			if (t < r && n < i) {
				I.value = {
					r: 0,
					c: 0,
					r2: U.value.nh - 1,
					c2: U.value.nw - 1
				}, K();
				return;
			}
			if (n < i) {
				let n = ar("col", t);
				if (n == null) return;
				gt = {
					axis: "col",
					anchor: n
				}, or("col", n, n), e.currentTarget instanceof HTMLElement && e.currentTarget.setPointerCapture(e.pointerId);
				return;
			}
			if (t < r) {
				let t = ar("row", n);
				if (t == null) return;
				gt = {
					axis: "row",
					anchor: t
				}, or("row", t, t), e.currentTarget instanceof HTMLElement && e.currentTarget.setPointerCapture(e.pointerId);
				return;
			}
			let a = f(U.value, t, n);
			if (a) {
				if (!e.shiftKey) {
					let e = B.value.autoFilter;
					if (e && a.r === e.ref.r1 && a.c >= e.ref.c1 && a.c <= e.ref.c2 && t >= U.value.xs[a.c + 1] - 15 && !e.cols.some((t) => t.col === a.c - e.ref.c1 && t.hiddenButton)) {
						ri(a.c);
						return;
					}
					let n = B.value.links.find((e) => e.ref.r1 <= a.r && a.r <= e.ref.r2 && e.ref.c1 <= a.c && a.c <= e.ref.c2);
					if (n && lr(n)) return;
				}
				e.shiftKey ? I.value = {
					...I.value,
					r2: a.r,
					c2: a.c
				} : I.value = {
					r: a.r,
					c: a.c,
					r2: a.r,
					c2: a.c
				}, mt = !0, K();
			}
		}
		function lr(e) {
			if (e.target) return Qe.value = e.target + (e.location ? "#" + e.location : ""), !0;
			if (e.location) {
				let t = e.location.lastIndexOf("!"), n = t >= 0 ? e.location.slice(0, t).replace(/^'(.*)'$/, "$1").replace(/''/g, "'") : B.value.name, r = (t >= 0 ? e.location.slice(t + 1) : e.location).replace(/\$/g, ""), i = d(r), a = F.value.sheets.findIndex((e) => e.name.toLowerCase() === n.toLowerCase());
				if (i && a >= 0 && i.r >= 0 && i.r < U.value.nh && i.c >= 0 && i.c < U.value.nw) return F.value.active = a, I.value = {
					r: i.r,
					c: i.c,
					r2: i.r,
					c2: i.c
				}, C(() => wi(i.r, i.c)), K(), !0;
			}
			return !1;
		}
		function ur(e) {
			if (z) {
				let { x: t, y: n } = rr(e), r = z.axis === "col" ? t : n, i = Math.max(z.axis === "col" ? 12 : 5, z.size + r - z.start);
				i !== (z.axis === "col" ? B.value.colWidths.get(z.index) ?? B.value.defaultColWidth : B.value.rowHeights.get(z.index) ?? B.value.defaultRowHeight) && (z.changed || (q(), z.changed = !0), z.axis === "col" ? B.value.colWidths.set(z.index, i) : B.value.rowHeights.set(z.index, i), G(!0), K());
				return;
			}
			if (gt) {
				let t = ar(gt.axis, sr(e, gt.axis));
				t != null && or(gt.axis, gt.anchor, t);
				return;
			}
			if (ht.value = ir(e)?.axis || "", !mt) return;
			let { x: t, y: n } = rr(e), r = f(U.value, Math.max(U.value.xs[0], t), Math.max(U.value.ys[0], n));
			r && (I.value = {
				...I.value,
				r2: r.r,
				c2: r.c
			}, K());
		}
		function dr(e) {
			e?.currentTarget instanceof HTMLElement && e.currentTarget.hasPointerCapture(e.pointerId) && e.currentTarget.releasePointerCapture(e.pointerId), mt = !1, z = null, gt = null, ht.value = "";
		}
		function fr(e) {
			let { x: t, y: n } = rr(e), r = f(U.value, t, n);
			if (!r || Qe.value || p.readonly) return;
			let i = B.value.charts;
			for (let e = i.length - 1; e >= 0; e--) {
				let { r: t, c: n, r2: a, c2: o } = i[e].anchor;
				if (r.r >= t && r.r <= a && r.c >= n && r.c <= o) {
					Xr.value = {
						chart: i[e],
						index: e
					};
					return;
				}
			}
			Rn();
		}
		function pr() {
			P.value && (L.value = {
				x: P.value.scrollLeft / H.value,
				y: P.value.scrollTop / H.value
			}), Dt();
		}
		Ge(H, pr, { flush: "post" });
		function mr(e = !1) {
			let t = h(I.value), n = [];
			for (let e = t.r1; e <= t.r2; e++) {
				let r = [];
				for (let n = t.c1; n <= t.c2; n++) r.push(Oe(B.value, e, n));
				n.push(r);
			}
			pt = {
				cells: n,
				baseR: t.r1,
				baseC: t.c1
			};
			let r = n.map((e) => e.map((e) => e ? String(e.v ?? "") : "").join("	")).join("\n");
			navigator.clipboard?.writeText(r).catch(() => {}), e && zn();
		}
		function hr() {
			if (!pt) return;
			q();
			let e = I.value.r - pt.baseR, t = I.value.c - pt.baseC;
			pt.cells.forEach((n, r) => n.forEach((n, a) => {
				if (!n) return;
				let o = I.value.r + r, s = I.value.c + a, c = { ...n };
				c.f &&= i(c.f, e, t), ne(B.value, o, s, c);
			})), m(F.value), G(!0), K();
		}
		async function gr(e) {
			if (p.readonly || e.target.closest("input, textarea, .dlg")) return;
			let t = e.clipboardData?.getData("text/plain");
			t && !pt && (e.preventDefault(), q(), t.replace(/\r/g, "").split("\n").filter((e, t, n) => e !== "" || t !== n.length - 1).forEach((e, t) => e.split("	").forEach((e, n) => {
				e !== "" && Ln(I.value.r + t, I.value.c + n, e);
			})), K());
		}
		function _r() {
			if (p.readonly) return;
			let e = F.value.sheets.length + 1;
			for (; F.value.sheets.some((t) => t.name.toLowerCase() === "sheet" + e);) e++;
			q(), F.value.sheets.push(ye("Sheet" + e)), vr(F.value.sheets.length - 1), G(!0);
		}
		function vr(e) {
			F.value.active = e;
			let t = f(U.value, U.value.xs[0], U.value.ys[0]) ?? {
				r: 0,
				c: 0
			};
			I.value = {
				...t,
				r2: t.r,
				c2: t.c
			}, L.value = {
				x: 0,
				y: 0
			}, P.value?.scrollTo(0, 0), K();
		}
		function yr(e) {
			if (p.readonly) return;
			let t = window.prompt(N("Sheet name"), F.value.sheets[e].name);
			t && t !== F.value.sheets[e].name && (q(), Ee(F.value, e, t) ? (m(F.value), G(!0), K()) : (dt.pop(), W(N("Invalid or duplicate sheet name."))));
		}
		function br(e) {
			p.readonly || F.value.sheets.length <= 1 || (q(), xe(F.value, e), m(F.value), vr(F.value.active), G(!0));
		}
		async function xr(e, t) {
			if (/\.(csv|txt)$/i.test(t)) F.value = u(new TextDecoder().decode(e)), ot = null, st = [], ct = "csv";
			else {
				let t = await te(e);
				F.value = t.wb, ot = t.pkg, st = t.sheetParts, ct = ot.variant("xlsx");
			}
			m(F.value), $e.value = t.replace(/\.(xlsx|xlsm|xltx|xltm|csv|txt)$/i, ""), vr(F.value.active), dt.length = 0, ft.length = 0, G(!1), K(), pe("ready");
		}
		async function Sr(e, t) {
			nt.value = "Opening…";
			try {
				if (lt = null, ut = !1, typeof e == "string") {
					let n = await ee({
						kind: "http",
						url: e
					});
					await xr(new Uint8Array(await n.blob.arrayBuffer()), t || n.name);
				} else if (e instanceof Blob) await xr(new Uint8Array(await e.arrayBuffer()), t || (e instanceof File ? e.name : "Book1.xlsx"));
				else {
					let n = await ee(e);
					lt = e, ut = e.kind !== "http" && e.kind !== "presigned" || e.kind === "presigned" && !!e.putUrl, await xr(new Uint8Array(await n.blob.arrayBuffer()), t || n.name);
				}
			} catch (e) {
				pe("error", e), W(e.message);
			} finally {
				nt.value = "";
			}
		}
		function Cr() {
			F.value = fe(), ot = null, st = [], ct = "xlsx", $e.value = "Book1", lt = null, dt.length = 0, G(!1), K(), pe("ready");
		}
		async function wr() {
			return ct === "csv" ? new Blob([be(F.value, B.value)], { type: "text/csv" }) : Te(F.value, {
				pkg: ot || void 0,
				sheetParts: st,
				format: ct
			});
		}
		async function Tr() {
			nt.value = "Saving…";
			try {
				let e = await wr(), t = $e.value + "." + ct;
				lt && ut ? (await Pe(lt, e, t), G(!1), W("Saved.")) : (pe("save", e, t), G(!1));
			} catch (e) {
				pe("error", e), W(e.message);
			} finally {
				nt.value = "";
			}
		}
		async function Er(e) {
			let t = await wr();
			return Ye(t, (e || $e.value) + "." + ct), G(!1), t;
		}
		async function Dr(e, t) {
			nt.value = "Saving…";
			try {
				await Pe(e, await wr(), (t || $e.value) + "." + ct), G(!1), W("Saved.");
			} catch (e) {
				pe("error", e), W(e.message);
			} finally {
				nt.value = "";
			}
		}
		let Z = T("");
		function Or() {
			p.readonly || (Z.value = "names");
		}
		function kr(t, n) {
			if (!p.readonly) {
				if (q(), n && t < 0) F.value.names.push(n);
				else if (n) {
					let r = F.value.names[t];
					r.ref = n.ref, r.comment = n.comment, r.name !== n.name && e(F.value, t, n.name);
				} else F.value.names.splice(t, 1);
				Z.value = "", m(F.value), G(!0), K(), C(() => M.value?.focus());
			}
		}
		let Ar = T("");
		function jr() {
			if (p.readonly) return;
			let e = s(I.value.r, I.value.c);
			!B.value.threads.has(e) && B.value.comments.has(e) ? W(N("This cell already has a note.")) : (Nr.value = "", Ar.value = e);
		}
		function Mr() {
			Ar.value = "", C(() => M.value?.focus());
		}
		let Nr = T(""), Pr = T("VExcel");
		function Fr() {
			if (p.readonly || !Q.value) return;
			let e = Q.value.length ? Ae(Q.value, Pr.value, Nr.value) : we(Pr.value, Nr.value);
			e && (q(), B.value.threads.set(Ar.value, [...Q.value, e]), Nr.value = "", G(!0), K(), C(() => {
				let e = M.value?.querySelector(".conversation");
				e && (e.scrollTop = e.scrollHeight);
			}));
		}
		let Q = _(() => Ar.value ? B.value.threads.get(Ar.value) ?? [] : void 0), Ir = _(() => !p.readonly && Q.value && (!Q.value.length || Q.value[0].id && !Q.value[0].parent && !Q.value[0].resolved));
		function Lr() {
			let e = Q.value?.[0];
			e && !e.parent && e.id && !p.readonly && (q(), e.resolved = !e.resolved, e.changed = !0, Ar.value = "", G(!0), K(), C(() => M.value?.focus()));
		}
		let Rr = T(null);
		function zr() {
			let e = s(I.value.r, I.value.c);
			if (B.value.threads.has(e)) {
				Nr.value = "", Ar.value = e;
				return;
			}
			if (p.readonly) return;
			let t = B.value.comments.get(s(I.value.r, I.value.c));
			Rr.value = {
				r: I.value.r,
				c: I.value.c,
				text: t?.text || "",
				author: t?.author || "VExcel"
			}, Z.value = "comment";
		}
		function Br() {
			let e = B.value.print, t = F.value.names.find((e) => e.name === "_xlnm.Print_Area" && e.scope === F.value.active);
			$.value = {
				orientation: e.orientation || "portrait",
				gridLines: !!e.gridLines,
				headings: !!e.headings,
				horizontalCentered: !!e.horizontalCentered,
				verticalCentered: !!e.verticalCentered,
				scale: e.scale || 100,
				area: t?.ref.replace(/^.*?!/, "") || ""
			}, Z.value = "print";
		}
		function Vr() {
			let e = Rr.value;
			if (!e) return;
			q();
			let t = s(e.r, e.c);
			e.text.trim() ? B.value.comments.set(t, {
				r: e.r,
				c: e.c,
				text: e.text,
				author: e.author.trim() || "VExcel"
			}) : B.value.comments.delete(t), Rr.value = null, Z.value = "", G(!0), K();
		}
		function Hr() {
			let e = B.value.print;
			e.orientation = $.value.orientation, e.gridLines = $.value.gridLines, e.headings = $.value.headings, e.horizontalCentered = $.value.horizontalCentered, e.verticalCentered = $.value.verticalCentered, e.scale = Math.max(10, Math.min(400, +$.value.scale || 100));
			let t = F.value.names.find((e) => e.name === "_xlnm.Print_Area" && e.scope === F.value.active);
			if ($.value.area.trim()) {
				let e = $.value.area.trim().includes("!") ? $.value.area.trim() : `${B.value.name}!${$.value.area.trim()}`;
				t ? t.ref = e : F.value.names.push({
					name: "_xlnm.Print_Area",
					ref: e,
					scope: F.value.active
				});
			} else t && (F.value.names = F.value.names.filter((e) => e !== t));
			G(!0), Z.value = "", K();
		}
		let $ = T({
			orientation: "portrait",
			gridLines: !1,
			headings: !1,
			horizontalCentered: !1,
			verticalCentered: !1,
			scale: 100,
			area: ""
		});
		function Ur() {
			let { r: e, c: t } = I.value, n = e - 1;
			for (; n >= 0 && typeof Oe(B.value, n, t)?.v == "number";) n--;
			let r = n + 1;
			r <= e - 1 ? (Ln(e, t, `=SUM(${s(r, t)}:${s(e - 1, t)})`), K()) : (Ln(e, t, "=SUM(" + s(e, t) + ")"), K());
		}
		function Wr() {
			q();
			let e = h(I.value), t = e.r2 - e.r1 + 1;
			Kr(e.r1, t, 0), G(!0), K();
		}
		function Gr() {
			q();
			let e = h(I.value), t = e.c2 - e.c1 + 1;
			Kr(e.c1, 0, t), G(!0), K();
		}
		function Kr(e, t, n) {
			let r = [...B.value.cells.entries()];
			B.value.cells.clear();
			for (let [i, a] of r) {
				let r = d(i), o = r.r >= e && t ? r.r + t : r.r, c = r.c >= e && n ? r.c + n : r.c;
				B.value.cells.set(s(o, c), a);
			}
			m(F.value);
		}
		let qr = {
			label: N("File"),
			items: [
				{
					label: N("New"),
					icon: "new",
					key: "Ctrl+N",
					run: Cr
				},
				{
					label: N("Open…"),
					icon: "open",
					key: "Ctrl+O",
					run: async () => {
						let e = await Je(".xlsx,.xlsm,.xltx,.xltm,.csv,.txt");
						e[0] && Sr(e[0]);
					}
				},
				{
					label: N("Open from Online…"),
					icon: "open",
					run: () => {
						Z.value = "online-open";
					}
				},
				{ sep: !0 },
				{
					label: N("Save"),
					icon: "save",
					key: "Ctrl+S",
					run: Tr
				},
				{
					label: N("Save As…"),
					icon: "save",
					run: () => Er()
				},
				{
					label: N("Save to Online…"),
					icon: "save",
					run: () => {
						Z.value = "online-save";
					}
				},
				{ sep: !0 },
				{
					label: N("Print…"),
					icon: "print",
					key: "Ctrl+P",
					run: () => window.print()
				}
			]
		}, Jr = {
			label: N("Edit"),
			items: [
				{
					label: N("Undo"),
					icon: "undo",
					key: "Ctrl+Z",
					run: Nn
				},
				{
					label: N("Redo"),
					icon: "redo",
					key: "Ctrl+Y",
					run: Pn
				},
				{ sep: !0 },
				{
					label: N("Cut"),
					icon: "cut",
					key: "Ctrl+X",
					run: () => mr(!0)
				},
				{
					label: N("Copy"),
					icon: "copy",
					key: "Ctrl+C",
					run: () => mr()
				},
				{
					label: N("Paste"),
					icon: "paste",
					key: "Ctrl+V",
					run: hr
				},
				{ sep: !0 },
				{
					label: N("Clear Contents"),
					icon: "close",
					key: "Del",
					run: zn
				}
			]
		}, Yr = {
			label: N("View"),
			items: [
				{
					label: N("Gridlines"),
					icon: "grid",
					checked: vt.value,
					run: () => {
						vt.value = !vt.value, Dt();
					}
				},
				{
					label: N("Zoom In"),
					icon: "zoom",
					run: () => {
						V.value = Math.min(200, V.value + 10), Dt();
					}
				},
				{
					label: N("Zoom Out"),
					icon: "zoom",
					run: () => {
						V.value = Math.max(50, V.value - 10), Dt();
					}
				}
			]
		}, Xr = T(null);
		function Zr() {
			if (!p.readonly) try {
				let e = a(B.value, h(I.value), "bar", "");
				Xr.value = {
					chart: e,
					index: -1
				};
			} catch (e) {
				if (!(e instanceof RangeError)) throw e;
				W(N("Select a header row, category column and 1–255 data columns, up to 1,048,576 values."));
			}
		}
		function Qr(e, t, n) {
			if (p.readonly || !Xr.value) return;
			let { chart: r, index: i } = Xr.value, a = B.value.charts;
			if (q(), e == null) a.splice(i, 1);
			else {
				let o = {
					...n ?? r,
					type: t ?? r.type,
					title: e,
					titleEdited: r.titleEdited || e !== (r.title || "")
				};
				i < 0 ? a.push(o) : a[i] = o;
			}
			Xr.value = null, G(!0), K(), C(() => M.value?.focus());
		}
		let $r = {
			label: N("Insert"),
			items: [
				{
					label: N("Chart…"),
					run: Zr
				},
				{
					label: N("Name Manager"),
					key: "Ctrl+F3",
					run: Or
				},
				{
					label: N("Rows"),
					icon: "table",
					run: Wr
				},
				{
					label: N("Columns"),
					icon: "table",
					run: Gr
				},
				{
					label: N("Comment…"),
					icon: "comment",
					key: "Shift+F2",
					run: zr
				},
				{
					label: N("New Threaded Comment…"),
					icon: "comment",
					run: jr
				},
				{
					label: N("Sheet"),
					icon: "new",
					run: _r
				}
			]
		}, ei = {
			label: N("Page Layout"),
			items: [{
				label: N("Print Setup…"),
				icon: "print",
				run: Br
			}]
		}, ti = {
			label: N("Format"),
			items: [
				{
					label: N("Bold"),
					icon: "bold",
					run: () => J((e) => {
						e.font = {
							...e.font,
							bold: !e.font?.bold
						};
					})
				},
				{
					label: N("Italic"),
					icon: "italic",
					run: () => J((e) => {
						e.font = {
							...e.font,
							italic: !e.font?.italic
						};
					})
				},
				{
					label: N("Underline"),
					icon: "underline",
					run: () => J((e) => {
						e.font = {
							...e.font,
							underline: !e.font?.underline
						};
					})
				},
				{ sep: !0 },
				{
					label: N("Align Left"),
					icon: "alignLeft",
					run: () => J((e) => {
						e.align = {
							...e.align,
							h: "left"
						};
					})
				},
				{
					label: N("Center"),
					icon: "alignCenter",
					run: () => J((e) => {
						e.align = {
							...e.align,
							h: "center"
						};
					})
				},
				{
					label: N("Align Right"),
					icon: "alignRight",
					run: () => J((e) => {
						e.align = {
							...e.align,
							h: "right"
						};
					})
				},
				{ sep: !0 },
				{
					label: N("Number"),
					icon: "properties",
					run: () => J((e) => {
						e.numFmt = "0.00";
					})
				},
				{
					label: N("Percent"),
					icon: "properties",
					run: () => J((e) => {
						e.numFmt = "0%";
					})
				},
				{
					label: N("Currency"),
					icon: "properties",
					run: () => J((e) => {
						e.numFmt = "$#,##0.00";
					})
				},
				{ sep: !0 },
				{
					label: N("Conditional Formatting"),
					icon: "fillColor",
					sub: Gn
				}
			]
		}, ni = T(null);
		function ri(e = I.value.c) {
			if (p.readonly) return;
			let t = B.value.autoFilter;
			if (t?.unsupported) {
				W(N("This filter uses criteria that cannot be edited here."));
				return;
			}
			let n = t?.ref ?? h(I.value);
			n.r1 === n.r2 || n.r2 >= 1048576 || n.c2 >= 16384 ? W(N("Select a header and at least one row of data.")) : ni.value = {
				range: n,
				initial: Math.min(n.c2, Math.max(n.c1, e))
			};
		}
		function ii(e, t) {
			if (!ni.value || p.readonly) return;
			q(), e == null ? ae(B.value) : le(B.value, ni.value.range, e, t);
			let { r1: n, c1: r } = ni.value.range;
			B.value.hiddenRows.has(I.value.r) && (I.value = {
				r: n,
				c: r,
				r2: n,
				c2: r
			}), ni.value = null, G(!0), K(), C(() => {
				M.value?.focus(), wi(I.value.r, I.value.c);
			});
		}
		let ai = T(!1);
		function oi(e, t) {
			if (p.readonly) return;
			let n = o(F.value), r = n.sheets[n.active].reports?.[e];
			!r || !me(n, r, t) ? W(N("Check the slicer source and select at least one item.")) : (q(), F.value = n, G(!0), K(), ai.value = !1, C(() => M.value?.focus()));
		}
		function si(e, t) {
			let n = B.value.reports?.[e], r = t.target;
			if (p.readonly || !n?.source || n.kind === "pivot") return;
			let i = r.value.trim();
			!i || i === n.name ? r.value = n.name : (q(), n.name = i, n.captionEdited = !0, G(!0), K());
		}
		function ci(e, t, n, r = !1) {
			if (p.readonly) return;
			let i = o(F.value), a = i.sheets[i.active].reports?.[e];
			!a || !ke(i, a, t, n, r) ? W(N(r ? "Use matching headers and up to 100,000 text and number pairs without formulas or blanks." : "Use a range with matching headers that does not overlap a PivotTable.")) : (q(), F.value = i, G(!0), K(), ai.value = !1, C(() => M.value?.focus()));
		}
		function li(e) {
			let t = d(e.split(":")[0].replace(/\$/g, ""));
			!t || t.r < 0 || t.r >= U.value.nh || t.c >= U.value.nw ? W(N("Outside the visible grid.")) : (I.value = {
				...t,
				r2: t.r,
				c2: t.c
			}, ai.value = !1, wi(t.r, t.c), K(), C(() => M.value?.focus()));
		}
		let ui = {
			label: N("Data"),
			items: [
				{
					label: N("PivotTables and Slicers…"),
					run: () => {
						ai.value = !0;
					}
				},
				{
					label: N("Filter…"),
					key: "Ctrl+Shift+L",
					run: () => ri()
				},
				{
					label: N("Sort Ascending"),
					icon: "numbering",
					run: () => di(1)
				},
				{
					label: N("Sort Descending"),
					icon: "numbering",
					run: () => di(-1)
				},
				{ sep: !0 },
				{
					label: N("Validation…"),
					icon: "validation",
					run: Xn
				},
				{
					label: N("Clear Validation"),
					icon: "validation",
					run: Qn
				}
			]
		};
		function di(e) {
			q();
			let t = h(I.value), n = [];
			for (let e = t.r1; e <= t.r2; e++) {
				let r = [];
				for (let n = t.c1; n <= t.c2; n++) r.push(Oe(B.value, e, n));
				n.push(r);
			}
			n.sort((t, n) => {
				let r = t[0]?.v, i = n[0]?.v;
				return typeof r == "number" && typeof i == "number" ? (r - i) * e : String(r ?? "").localeCompare(String(i ?? "")) * e;
			}), n.forEach((e, n) => e.forEach((e, r) => ne(B.value, t.r1 + n, t.c1 + r, e))), m(F.value), G(!0), K();
		}
		let fi = {
			label: N("Tools"),
			items: [{
				label: N("About VExcel"),
				icon: "help",
				run: () => {
					Z.value = "about";
				}
			}]
		}, pi = {
			label: N("Help"),
			items: [{
				label: N("About VExcel"),
				icon: "help",
				run: () => {
					Z.value = "about";
				}
			}]
		}, mi = _(() => [
			qr,
			Jr,
			Yr,
			$r,
			ti,
			ui,
			ei,
			fi,
			pi
		]), hi = [
			"Calibri",
			"Arial",
			"Times New Roman",
			"Courier New",
			"Georgia",
			"Verdana"
		], gi = [
			8,
			9,
			10,
			11,
			12,
			14,
			16,
			18,
			20,
			24,
			28,
			36
		], _i = T("Calibri"), vi = T(11), yi = _(() => [
			{
				kind: "button",
				id: "new",
				icon: "new",
				tip: N("New"),
				run: Cr
			},
			{
				kind: "button",
				id: "open",
				icon: "open",
				tip: N("Open"),
				run: async () => {
					let e = await Je(".xlsx,.xlsm,.csv");
					e[0] && Sr(e[0]);
				}
			},
			{
				kind: "button",
				id: "save",
				icon: "save",
				tip: N("Save"),
				run: Tr
			},
			{
				kind: "button",
				id: "print",
				icon: "print",
				tip: N("Print"),
				run: () => window.print()
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "cut",
				icon: "cut",
				run: () => mr(!0)
			},
			{
				kind: "button",
				id: "copy",
				icon: "copy",
				run: () => mr()
			},
			{
				kind: "button",
				id: "paste",
				icon: "paste",
				run: hr
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "undo",
				icon: "undo",
				run: Nn
			},
			{
				kind: "button",
				id: "redo",
				icon: "redo",
				run: Pn
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "sum",
				icon: "numbering",
				tip: N("AutoSum"),
				run: Ur
			},
			{
				kind: "button",
				id: "sort",
				icon: "numbering",
				tip: N("Sort"),
				run: () => di(1)
			}
		]), bi = _(() => [
			{
				kind: "combo",
				id: "font",
				value: _i.value,
				width: 120,
				editable: !0,
				items: hi.map((e) => ({ label: e })),
				onChange: (e) => {
					_i.value = e, J((t) => {
						t.font = {
							...t.font,
							name: e
						};
					});
				}
			},
			{
				kind: "combo",
				id: "size",
				value: String(vi.value),
				width: 46,
				editable: !0,
				items: gi.map((e) => ({ label: String(e) })),
				onChange: (e) => {
					vi.value = +e, J((t) => {
						t.font = {
							...t.font,
							size: +e
						};
					});
				}
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "bold",
				icon: "bold",
				run: () => J((e) => {
					e.font = {
						...e.font,
						bold: !e.font?.bold
					};
				})
			},
			{
				kind: "button",
				id: "italic",
				icon: "italic",
				run: () => J((e) => {
					e.font = {
						...e.font,
						italic: !e.font?.italic
					};
				})
			},
			{
				kind: "button",
				id: "underline",
				icon: "underline",
				run: () => J((e) => {
					e.font = {
						...e.font,
						underline: !e.font?.underline
					};
				})
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "left",
				icon: "alignLeft",
				run: () => J((e) => {
					e.align = {
						...e.align,
						h: "left"
					};
				})
			},
			{
				kind: "button",
				id: "center",
				icon: "alignCenter",
				run: () => J((e) => {
					e.align = {
						...e.align,
						h: "center"
					};
				})
			},
			{
				kind: "button",
				id: "right",
				icon: "alignRight",
				run: () => J((e) => {
					e.align = {
						...e.align,
						h: "right"
					};
				})
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "fill",
				icon: "fillColor",
				tip: N("Fill Color"),
				run: () => J((e) => {
					e.fill = e.fill ? void 0 : "#ffff00";
				})
			},
			{
				kind: "button",
				id: "border",
				icon: "tablesBorders",
				tip: N("Borders"),
				run: () => J((e) => {
					e.border = e.border ? void 0 : {
						top: "#000",
						bottom: "#000",
						left: "#000",
						right: "#000"
					};
				})
			}
		]), xi = _(() => [
			{
				id: "home",
				label: N("Home"),
				groups: [
					{
						label: N("Clipboard"),
						items: yi.value.slice(5, 10)
					},
					{
						label: N("Font"),
						items: bi.value.slice(0, 7)
					},
					{
						label: N("Alignment"),
						items: bi.value.slice(8, 13)
					},
					{
						label: N("Styles"),
						items: [{
							kind: "button",
							id: "cf",
							icon: "fillColor",
							label: N("Conditional Formatting"),
							menu: Gn
						}]
					},
					{
						label: N("Cells"),
						items: [{
							kind: "button",
							id: "sum",
							icon: "numbering",
							label: N("AutoSum"),
							run: Ur
						}]
					}
				]
			},
			{
				id: "insert",
				label: N("Insert"),
				groups: [{
					label: N("Charts"),
					items: [{
						kind: "button",
						id: "chart",
						icon: "properties",
						label: N("Chart"),
						run: Zr
					}]
				}, {
					label: N("Cells"),
					items: [
						{
							kind: "button",
							id: "rows",
							icon: "table",
							label: N("Rows"),
							run: Wr
						},
						{
							kind: "button",
							id: "cols",
							icon: "table",
							label: N("Columns"),
							run: Gr
						},
						{
							kind: "button",
							id: "sheet",
							icon: "new",
							label: N("Sheet"),
							run: _r
						}
					]
				}]
			},
			{
				id: "data",
				label: N("Data"),
				groups: [{
					label: N("Sort & Filter"),
					items: [
						{
							kind: "button",
							id: "asc",
							icon: "numbering",
							label: N("A→Z"),
							run: () => di(1)
						},
						{
							kind: "button",
							id: "desc",
							icon: "numbering",
							label: N("Z→A"),
							run: () => di(-1)
						},
						{
							kind: "button",
							id: "filter",
							icon: "properties",
							label: N("Filter"),
							run: () => ri()
						}
					]
				}, {
					label: N("Data Tools"),
					items: [{
						kind: "button",
						id: "reports",
						icon: "table",
						label: N("PivotTables and Slicers"),
						run: () => {
							ai.value = !0;
						}
					}, {
						kind: "button",
						id: "validation",
						icon: "validation",
						label: N("Validation"),
						run: Xn
					}]
				}]
			},
			{
				id: "formulas",
				label: N("Formulas"),
				groups: [{
					label: N("Defined Names"),
					items: [{
						kind: "button",
						id: "names",
						icon: "properties",
						label: N("Name Manager"),
						run: Or
					}]
				}]
			},
			{
				id: "review",
				label: N("Review"),
				groups: [{
					label: N("Comments"),
					items: [{
						kind: "button",
						id: "thread",
						icon: "comment",
						label: N("New Threaded Comment"),
						run: jr
					}]
				}]
			}
		]), Si = _(() => {
			let e = wt.value;
			return [
				{
					text: N("Ready"),
					grow: !0
				},
				...e.n ? [
					{ text: `Sum: ${r(e.sum)}` },
					{ text: `Avg: ${r(e.avg)}` },
					{ text: `Count: ${e.count}` }
				] : [],
				{
					text: V.value + "%",
					act: !0,
					run: () => {
						V.value = V.value >= 200 ? 50 : V.value + 10, Dt();
					}
				}
			];
		});
		function Ci(e) {
			if (e.target.closest(".dlg")) return;
			if (R.value) {
				e.key === "Enter" ? (e.preventDefault(), Fn(e.shiftKey ? "none" : "down")) : e.key === "Tab" ? (e.preventDefault(), Fn("right")) : e.key === "Escape" && (R.value = null, K(), C(() => M.value?.focus()));
				return;
			}
			let t = e.ctrlKey || e.metaKey, n = e.key.toLowerCase();
			if (t) {
				if (e.shiftKey && n === "l") {
					e.preventDefault(), ri();
					return;
				}
				let t = {
					f3: Or,
					s: Tr,
					o: async () => {
						let e = await Je(".xlsx,.xlsm,.csv");
						e[0] && Sr(e[0]);
					},
					n: Cr,
					p: () => window.print(),
					z: () => e.shiftKey ? Pn() : Nn(),
					y: Pn,
					c: () => mr(),
					x: () => mr(!0),
					v: hr,
					b: () => J((e) => {
						e.font = {
							...e.font,
							bold: !e.font?.bold
						};
					}),
					i: () => J((e) => {
						e.font = {
							...e.font,
							italic: !e.font?.italic
						};
					}),
					home: () => {
						I.value = {
							r: 0,
							c: 0,
							r2: 0,
							c2: 0
						}, L.value = {
							x: 0,
							y: 0
						}, K();
					}
				};
				t[n] && (e.preventDefault(), t[n]());
				return;
			}
			if (e.key === "F2" && e.shiftKey) {
				e.preventDefault(), zr();
				return;
			}
			let r = (e, t, n = !1) => {
				if (n) {
					let n = Ne(U.value.ys, I.value.r2, e), r = Ne(U.value.xs, I.value.c2, t);
					I.value = {
						...I.value,
						r2: n,
						c2: r
					}, wi(n, r);
				} else {
					let n = Ne(U.value.ys, I.value.r, e), r = Ne(U.value.xs, I.value.c, t);
					I.value = {
						r: n,
						c: r,
						r2: n,
						c2: r
					}, wi(n, r);
				}
				K();
			};
			switch (e.key) {
				case "ArrowUp":
					e.preventDefault(), r(-1, 0, e.shiftKey);
					break;
				case "ArrowDown":
					e.preventDefault(), r(1, 0, e.shiftKey);
					break;
				case "ArrowLeft":
					e.preventDefault(), r(0, -1, e.shiftKey);
					break;
				case "ArrowRight":
					e.preventDefault(), r(0, 1, e.shiftKey);
					break;
				case "Tab":
					e.preventDefault(), r(0, e.shiftKey ? -1 : 1);
					break;
				case "Enter":
					e.preventDefault(), Rn();
					break;
				case "F2":
					e.preventDefault(), Rn();
					break;
				case "Delete":
				case "Backspace":
					e.preventDefault(), zn();
					break;
				case "PageDown":
					e.preventDefault(), r(20, 0, e.shiftKey);
					break;
				case "PageUp":
					e.preventDefault(), r(-20, 0, e.shiftKey);
					break;
				default: e.key.length === 1 && !e.altKey && (e.preventDefault(), Rn(e.key));
			}
		}
		function wi(e, t) {
			let n = se(U.value, B.value, e, t), r = at.value.w / H.value, i = at.value.h / H.value, a = U.value.xs[0], o = U.value.ys[0], { x: s, y: c } = L.value;
			n.x - s < a && (s = n.x - a), n.x + n.w - s > r && (s = n.x + n.w - r), n.y - c < o && (c = n.y - o), n.y + n.h - c > i && (c = n.y + n.h - i), L.value = {
				x: Math.max(0, s),
				y: Math.max(0, c)
			}, P.value && (P.value.scrollLeft = L.value.x * H.value, P.value.scrollTop = L.value.y * H.value);
		}
		function Ti(e) {
			Z.value === "online-open" ? (Z.value = "", Sr(e)) : (Z.value = "", Dr(e));
		}
		let Ei = null;
		return He(async () => {
			Ei = new ResizeObserver(() => {
				P.value && (at.value = {
					w: P.value.clientWidth,
					h: P.value.clientHeight
				}, Dt());
			}), P.value && Ei.observe(P.value), p.src ? await Sr(p.src, p.fileName) : Cr(), M.value?.focus(), K();
		}), Ve(() => Ei?.disconnect()), Ge(() => p.src, (e) => {
			e && Sr(e, p.fileName);
		}), n({
			open: Sr,
			newDocument: Cr,
			getBlob: wr,
			save: Tr,
			saveAs: Er,
			saveTo: Dr,
			get name() {
				return $e.value;
			},
			get dirty() {
				return et.value;
			}
		}), (e, n) => (w(), b("div", {
			ref_key: "root",
			ref: M,
			class: "vo-app",
			"data-look": O(ge),
			"data-layout": O(Le),
			tabindex: "0",
			onKeydown: Ci,
			onPaste: gr
		}, [
			x("div", At, [
				x("div", jt, [
					x("div", Mt, [Ie(O(Me), { menus: mi.value }, null, 8, ["menus"])]),
					x("div", Nt, [x("div", Pt, [Ie(O(l), { items: yi.value }, null, 8, ["items"])]), x("div", Ft, [Ie(O(l), { items: bi.value }, null, 8, ["items"])])]),
					Ie(O(oe), {
						tabs: xi.value,
						onFile: n[0] ||= (e) => Z.value = "online-open"
					}, null, 8, ["tabs"])
				]),
				x("div", It, [
					x("input", {
						class: "namebox",
						value: O(s)(I.value.r, I.value.c),
						readonly: "",
						onFocus: n[1] ||= (e) => e.target.select()
					}, null, 40, Lt),
					n[50] ||= x("span", { class: "fx" }, "fx", -1),
					x("input", {
						class: "finput",
						value: R.value ? R.value.value : Ct.value,
						onInput: n[2] ||= (e) => R.value ? R.value.value = e.target.value : R.value = {
							r: I.value.r,
							c: I.value.c,
							value: e.target.value
						},
						onKeydown: n[3] ||= Ke((e) => Fn("down"), ["enter"]),
						onFocus: n[4] ||= (e) => !R.value && (R.value = {
							r: I.value.r,
							c: I.value.c,
							value: Ct.value
						})
					}, null, 40, Rt)
				]),
				x("div", zt, [x("div", Bt, [x("div", { class: ze(["gridarea", {
					"cur-colres": ht.value === "col",
					"cur-rowres": ht.value === "row"
				}]) }, [
					x("canvas", {
						ref_key: "canvas",
						ref: Xe,
						class: "gridcanvas"
					}, null, 512),
					x("div", {
						ref_key: "wrap",
						ref: P,
						class: "gridscroll",
						onScroll: pr,
						onPointerdown: cr,
						onPointermove: ur,
						onPointerup: dr,
						onPointercancel: dr,
						onDblclick: fr
					}, [x("div", {
						class: "gridsizer",
						style: Be({
							width: yt.value * H.value + "px",
							height: bt.value * H.value + "px"
						})
					}, null, 4)], 544),
					R.value ? (w(), b("textarea", {
						key: 0,
						ref_key: "editor",
						ref: Ze,
						class: "celleditor",
						value: R.value.value,
						onInput: n[5] ||= (e) => R.value.value = e.target.value,
						style: Be(Tt.value)
					}, null, 44, Vt)) : y("", !0),
					!R.value && Yn.value.length ? (w(), b("button", {
						key: 1,
						class: "dv-drop",
						style: Be(er.value),
						onMousedown: n[6] ||= qe((e) => Jn.value = !Jn.value, ["stop"])
					}, "▾", 36)) : y("", !0),
					Jn.value && Yn.value.length ? (w(), b("ul", {
						key: 2,
						class: "dv-list",
						style: Be(tr.value)
					}, [(w(!0), b(g, null, E(Yn.value, (e, t) => (w(), b("li", {
						key: t,
						onMousedown: qe((t) => nr(e), ["prevent"])
					}, D(e.v), 41, Ht))), 128))], 4)) : y("", !0)
				], 2)])]),
				x("div", Ut, [x("button", {
					class: "stab add",
					title: "New sheet",
					onClick: _r
				}, "＋"), (w(!0), b(g, null, E(F.value.sheets, (e, t) => (w(), b("button", {
					key: t,
					class: ze(["stab", { on: t === F.value.active }]),
					onClick: (e) => vr(t),
					onDblclick: (e) => yr(t),
					onContextmenu: qe((e) => br(t), ["prevent"])
				}, D(e.name), 43, Wt))), 128))]),
				Ie(O(ce), { cells: Si.value }, null, 8, ["cells"])
			]),
			Xr.value ? (w(), v(xt, Re({ key: 0 }, Xr.value, {
				sheet: B.value,
				onClose: n[7] ||= (e) => Xr.value = null,
				onApply: Qr,
				onRemove: n[8] ||= (e) => Qr()
			}), null, 16, ["sheet"])) : y("", !0),
			ni.value ? (w(), v(_t, Re({
				key: 1,
				sheet: B.value
			}, ni.value, {
				onClose: n[9] ||= (e) => ni.value = null,
				onApply: ii,
				onRemove: n[10] ||= (e) => ii()
			}), null, 16, ["sheet"])) : y("", !0),
			Z.value === "names" ? (w(), v(tt, {
				key: 2,
				workbook: F.value,
				selection: I.value,
				onClose: n[11] ||= (e) => Z.value = "",
				onChange: kr
			}, null, 8, ["workbook", "selection"])) : y("", !0),
			Qe.value ? (w(), v(O(ue), {
				key: 3,
				title: O(N)("Hyperlink"),
				width: 440,
				onClose: n[14] ||= (e) => Qe.value = ""
			}, {
				foot: A(() => [x("button", {
					class: "btn",
					onClick: n[13] ||= (e) => Qe.value = ""
				}, D(O(N)("Close")), 1)]),
				default: A(() => [x("input", {
					readonly: "",
					"aria-label": O(N)("Address"),
					value: Qe.value,
					style: { width: "100%" },
					onFocus: n[12] ||= (e) => e.target.select()
				}, null, 40, Gt)]),
				_: 1
			}, 8, ["title"])) : y("", !0),
			Z.value === "about" ? (w(), v(O(ue), {
				key: 4,
				title: O(N)("About VExcel"),
				width: 360,
				onClose: n[16] ||= (e) => Z.value = ""
			}, {
				foot: A(() => [x("button", {
					class: "btn primary",
					onClick: n[15] ||= (e) => Z.value = ""
				}, D(O(N)("OK")), 1)]),
				default: A(() => [x("div", Kt, [n[51] ||= x("div", { class: "about-head" }, [x("span", { class: "about-name" }, "VExcel")], -1), x("p", null, D(O(N)("A Vue 3 spreadsheet with a formula engine that opens and saves Excel workbooks.")), 1)])]),
				_: 1
			}, 8, ["title"])) : y("", !0),
			ai.value ? (w(), v(O(ue), {
				key: 5,
				title: O(N)("PivotTables and Slicers"),
				width: 440,
				onClose: n[18] ||= (e) => ai.value = !1
			}, {
				foot: A(() => [x("button", {
					class: "btn primary",
					onClick: n[17] ||= (e) => ai.value = !1
				}, D(O(N)("Close")), 1)]),
				default: A(() => [x("p", null, D(B.value.reports?.length ? O(N)("Grid cells show saved results. Open the exported file in Excel to refresh the PivotTable.") : O(N)("No PivotTables or slicers on this sheet.")), 1), x("div", qt, [(w(!0), b(g, null, E(B.value.reports, (e, n) => (w(), b("article", { key: n }, [
					x("strong", null, D(e.kind === "pivot" ? O(N)("PivotTable") : e.kind === "timeline" ? O(N)("Timeline") : O(N)("Slicer")) + ": " + D(e.name), 1),
					e.location ? (w(), b("button", {
						key: 0,
						class: "btn",
						onClick: (t) => li(e.location)
					}, D(e.location), 9, Jt)) : y("", !0),
					e.source ? (w(), b("p", Yt, D(O(N)("Source")) + ": " + D(e.sourceSheet ? e.sourceSheet + "!" : "") + D(e.source), 1)) : y("", !0),
					e.fields?.length ? (w(), b("p", Xt, D(O(N)("Fields")) + ": " + D(e.fields.join(", ")), 1)) : y("", !0),
					e.kind !== "pivot" && e.source && !t.readonly ? (w(), b("label", Zt, [S(D(O(N)("Caption")) + " ", 1), x("input", {
						value: e.name,
						maxlength: "255",
						onChange: (e) => si(n, e)
					}, null, 40, Qt)])) : y("", !0),
					e.selection && !t.readonly ? (w(), v(Ot, {
						key: 4,
						state: e.selection,
						onApply: (e) => oi(n, e)
					}, null, 8, ["state", "onApply"])) : y("", !0),
					e.refreshOnLoad == null ? y("", !0) : (w(), v(Et, {
						key: 5,
						report: e,
						workbook: F.value,
						readonly: t.readonly,
						onChange: (e, t, r) => ci(n, e, t, r)
					}, null, 8, [
						"report",
						"workbook",
						"readonly",
						"onChange"
					]))
				]))), 128))])]),
				_: 1
			}, 8, ["title"])) : y("", !0),
			Q.value ? (w(), v(O(ue), {
				key: 6,
				title: O(N)("Comments") + " — " + Ar.value,
				width: 420,
				onClose: Mr
			}, {
				foot: A(() => [
					Ir.value ? (w(), b("button", {
						key: 0,
						class: "btn",
						disabled: !Nr.value.trim() || !Pr.value.trim(),
						onClick: Fr
					}, D(Q.value.length ? O(N)("Reply") : O(N)("Post")), 9, nn)) : y("", !0),
					!t.readonly && Q.value[0]?.id && !Q.value[0].parent ? (w(), b("button", {
						key: 1,
						class: "btn",
						onClick: Lr
					}, D(Q.value[0].resolved ? O(N)("Reopen") : O(N)("Resolve")), 1)) : y("", !0),
					x("button", {
						class: "btn primary",
						onClick: Mr
					}, D(O(N)("Close")), 1)
				]),
				default: A(() => [x("div", $t, [Q.value[0]?.resolved ? (w(), b("p", en, D(O(N)("Resolved")), 1)) : y("", !0), (w(!0), b(g, null, E(Q.value, (e) => (w(), b("article", { key: e.id }, [
					x("strong", null, D(e.author), 1),
					n[52] ||= S(),
					x("small", null, D(e.date), 1),
					x("p", null, D(e.text), 1)
				]))), 128))]), Ir.value ? (w(), b(g, { key: 0 }, [x("label", null, [S(D(O(N)("Author")) + " ", 1), j(x("input", {
					"onUpdate:modelValue": n[19] ||= (e) => Pr.value = e,
					maxlength: "255"
				}, null, 512), [[k, Pr.value]])]), j(x("textarea", {
					"onUpdate:modelValue": n[20] ||= (e) => Nr.value = e,
					rows: "3",
					style: { width: "100%" },
					maxlength: "32767",
					"aria-label": Q.value.length ? O(N)("Reply") : O(N)("Comment")
				}, null, 8, tn), [[k, Nr.value]])], 64)) : y("", !0)]),
				_: 1
			}, 8, ["title"])) : y("", !0),
			Z.value === "comment" && Rr.value ? (w(), v(O(ue), {
				key: 7,
				title: O(N)("Comment"),
				width: 420,
				onClose: n[24] ||= (e) => {
					Z.value = "", Rr.value = null;
				}
			}, {
				foot: A(() => [x("button", {
					class: "btn primary",
					onClick: Vr
				}, D(O(N)("OK")), 1), x("button", {
					class: "btn",
					onClick: n[23] ||= (e) => {
						Z.value = "", Rr.value = null;
					}
				}, D(O(N)("Cancel")), 1)]),
				default: A(() => [x("div", rn, [
					x("label", an, [x("span", null, D(O(N)("Author")), 1), j(x("input", { "onUpdate:modelValue": n[21] ||= (e) => Rr.value.author = e }, null, 512), [[k, Rr.value.author]])]),
					x("label", on, [x("span", null, D(O(N)("Text")), 1), j(x("textarea", {
						"onUpdate:modelValue": n[22] ||= (e) => Rr.value.text = e,
						rows: "5"
					}, null, 512), [[k, Rr.value.text]])]),
					x("small", null, D(O(N)("Leave the text empty to remove this comment.")), 1)
				])]),
				_: 1
			}, 8, ["title"])) : y("", !0),
			Z.value === "print" ? (w(), v(O(ue), {
				key: 8,
				title: O(N)("Print Setup"),
				width: 420,
				onClose: n[33] ||= (e) => Z.value = ""
			}, {
				foot: A(() => [x("button", {
					class: "btn primary",
					onClick: Hr
				}, D(O(N)("OK")), 1), x("button", {
					class: "btn",
					onClick: n[32] ||= (e) => Z.value = ""
				}, D(O(N)("Cancel")), 1)]),
				default: A(() => [x("div", sn, [
					x("label", cn, [x("span", null, D(O(N)("Orientation")), 1), j(x("select", { "onUpdate:modelValue": n[25] ||= (e) => $.value.orientation = e }, [x("option", ln, D(O(N)("Portrait")), 1), x("option", un, D(O(N)("Landscape")), 1)], 512), [[We, $.value.orientation]])]),
					x("label", dn, [x("span", null, D(O(N)("Scale (%)")), 1), j(x("input", {
						"onUpdate:modelValue": n[26] ||= (e) => $.value.scale = e,
						type: "number",
						min: "10",
						max: "400"
					}, null, 512), [[
						k,
						$.value.scale,
						void 0,
						{ number: !0 }
					]])]),
					x("label", fn, [x("span", null, D(O(N)("Print area")), 1), j(x("input", {
						"onUpdate:modelValue": n[27] ||= (e) => $.value.area = e,
						placeholder: "A1:D20"
					}, null, 512), [[k, $.value.area]])]),
					x("label", pn, [j(x("input", {
						"onUpdate:modelValue": n[28] ||= (e) => $.value.gridLines = e,
						type: "checkbox"
					}, null, 512), [[Ue, $.value.gridLines]]), S(" " + D(O(N)("Print gridlines")), 1)]),
					x("label", mn, [j(x("input", {
						"onUpdate:modelValue": n[29] ||= (e) => $.value.headings = e,
						type: "checkbox"
					}, null, 512), [[Ue, $.value.headings]]), S(" " + D(O(N)("Print row and column headings")), 1)]),
					x("label", hn, [j(x("input", {
						"onUpdate:modelValue": n[30] ||= (e) => $.value.horizontalCentered = e,
						type: "checkbox"
					}, null, 512), [[Ue, $.value.horizontalCentered]]), S(" " + D(O(N)("Center horizontally")), 1)]),
					x("label", gn, [j(x("input", {
						"onUpdate:modelValue": n[31] ||= (e) => $.value.verticalCentered = e,
						type: "checkbox"
					}, null, 512), [[Ue, $.value.verticalCentered]]), S(" " + D(O(N)("Center vertically")), 1)])
				])]),
				_: 1
			}, 8, ["title"])) : y("", !0),
			X.value ? (w(), v(O(ue), {
				key: 9,
				title: O(N)("Data Validation"),
				width: 420,
				onClose: n[40] ||= (e) => X.value = null
			}, {
				foot: A(() => [x("button", {
					class: "btn primary",
					onClick: Zn
				}, D(O(N)("OK")), 1), x("button", {
					class: "btn",
					onClick: n[39] ||= (e) => X.value = null
				}, D(O(N)("Cancel")), 1)]),
				default: A(() => [x("div", _n, [
					x("label", vn, [x("span", null, D(O(N)("Allow")), 1), j(x("select", { "onUpdate:modelValue": n[34] ||= (e) => X.value.type = e }, [(w(), b(g, null, E(Kn, (e) => x("option", {
						key: e.id,
						value: e.id
					}, D(e.label), 9, yn)), 64))], 512), [[We, X.value.type]])]),
					X.value.type !== "any" && X.value.type !== "list" && X.value.type !== "custom" ? (w(), b("label", bn, [x("span", null, D(O(N)("Data")), 1), j(x("select", { "onUpdate:modelValue": n[35] ||= (e) => X.value.op = e }, [(w(), b(g, null, E(qn, (e) => x("option", {
						key: e.id,
						value: e.id
					}, D(e.label), 9, xn)), 64))], 512), [[We, X.value.op]])])) : y("", !0),
					X.value.type === "any" ? y("", !0) : (w(), b("label", Sn, [x("span", null, D(X.value.type === "list" ? O(N)("Source") : X.value.type === "custom" ? O(N)("Formula") : O(N)("Value")), 1), j(x("input", {
						"onUpdate:modelValue": n[36] ||= (e) => X.value.v1 = e,
						onKeydown: Ke(Zn, ["enter"])
					}, null, 544), [[k, X.value.v1]])])),
					(X.value.op === "between" || X.value.op === "notBetween") && X.value.type !== "any" && X.value.type !== "list" && X.value.type !== "custom" ? (w(), b("label", Cn, [x("span", null, D(O(N)("and")), 1), j(x("input", {
						"onUpdate:modelValue": n[37] ||= (e) => X.value.v2 = e,
						onKeydown: Ke(Zn, ["enter"])
					}, null, 544), [[k, X.value.v2]])])) : y("", !0),
					X.value.type === "any" ? y("", !0) : (w(), b("label", wn, [x("span", null, D(O(N)("Error")), 1), j(x("input", {
						"onUpdate:modelValue": n[38] ||= (e) => X.value.error = e,
						placeholder: O(N)("Message when the entry is rejected")
					}, null, 8, Tn), [[k, X.value.error]])]))
				])]),
				_: 1
			}, 8, ["title"])) : y("", !0),
			Y.value ? (w(), v(O(ue), {
				key: 10,
				title: O(N)("Conditional Formatting"),
				width: 400,
				onClose: n[46] ||= (e) => Y.value = null
			}, {
				foot: A(() => [x("button", {
					class: "btn primary",
					onClick: Un
				}, D(O(N)("OK")), 1), x("button", {
					class: "btn",
					onClick: n[45] ||= (e) => Y.value = null
				}, D(O(N)("Cancel")), 1)]),
				default: A(() => [x("div", En, [
					x("label", Dn, [x("span", null, D(O(N)("Rule")), 1), j(x("select", { "onUpdate:modelValue": n[41] ||= (e) => Y.value.kind = e }, [(w(), b(g, null, E(Vn, (e) => x("option", {
						key: e.id,
						value: e.id
					}, D(e.label), 9, On)), 64))], 512), [[We, Y.value.kind]])]),
					Y.value.kind === "duplicateValues" ? y("", !0) : (w(), b("label", kn, [x("span", null, D(Y.value.kind === "containsText" ? O(N)("Text") : O(N)("Value")), 1), j(x("input", {
						"onUpdate:modelValue": n[42] ||= (e) => Y.value.v1 = e,
						onKeydown: Ke(Un, ["enter"])
					}, null, 544), [[k, Y.value.v1]])])),
					Y.value.kind === "between" ? (w(), b("label", An, [x("span", null, D(O(N)("and")), 1), j(x("input", {
						"onUpdate:modelValue": n[43] ||= (e) => Y.value.v2 = e,
						onKeydown: Ke(Un, ["enter"])
					}, null, 544), [[k, Y.value.v2]])])) : y("", !0),
					x("label", jn, [x("span", null, D(O(N)("Format")), 1), j(x("select", { "onUpdate:modelValue": n[44] ||= (e) => Y.value.preset = e }, [(w(), b(g, null, E(Bn, (e, t) => x("option", {
						key: t,
						value: t
					}, D(O(N)(e.label)), 9, Mn)), 64))], 512), [[We, Y.value.preset]])])
				])]),
				_: 1
			}, 8, ["title"])) : y("", !0),
			Z.value === "online-open" ? (w(), v(O(ie), {
				key: 11,
				mode: "open",
				onClose: n[47] ||= (e) => Z.value = "",
				onSubmit: Ti
			})) : y("", !0),
			Z.value === "online-save" ? (w(), v(O(ie), {
				key: 12,
				mode: "save",
				"file-name": $e.value + "." + O(ct),
				onClose: n[48] ||= (e) => Z.value = "",
				onSubmit: Ti
			}, null, 8, ["file-name"])) : y("", !0),
			nt.value ? (w(), v(O(Se), {
				key: 13,
				label: nt.value
			}, null, 8, ["label"])) : y("", !0),
			rt.value ? (w(), v(O(_e), {
				key: 14,
				message: rt.value,
				onDone: n[49] ||= (e) => rt.value = ""
			}, null, 8, ["message"])) : y("", !0)
		], 40, kt));
	}
}), [["__scopeId", "data-v-e6d77b02"]]), Pn = { install(e) {
	e.component("VExcel", Nn);
} };
export { Nn as VExcel, Pn as default };
