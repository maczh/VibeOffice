import { A as e, D as t, E as n, F as r, I as i, M as a, N as o, O as s, P as ee, S as te, T as ne, _ as re, b as c, c as ie, d as ae, g as l, h as oe, i as se, j as ce, k as le, l as ue, m as de, n as fe, o as pe, p as me, r as he, s as ge, t as _e, u as ve, v as ye, w as be, x as xe, y as Se } from "./pptx-write-BAQ0fd1O.js";
import { Fragment as u, computed as d, createBlock as f, createCommentVNode as p, createElementBlock as m, createElementVNode as h, createTextVNode as g, createVNode as Ce, defineComponent as we, nextTick as _, normalizeClass as Te, normalizeStyle as Ee, onBeforeUnmount as De, onMounted as Oe, openBlock as v, ref as y, renderList as b, toDisplayString as x, unref as S, vModelCheckbox as ke, vModelSelect as Ae, vModelText as je, watch as Me, withCtx as C, withDirectives as w, withKeys as Ne, withModifiers as Pe } from "vue";
// ../voffice-shared/src/i18n/index.ts
var Fe = null;
function T(e, ...t) {
	let n = e.includes("|") ? e.split("|")[0] : e, r = Fe?.[e] ?? Fe?.[n] ?? n;
	return t.length && (r = r.replace(/\{(\d+)\}/g, (e, n) => t[+n] == null ? e : String(t[+n]))), r;
}
// ../voffice-shared/src/ui/files.ts
function Ie(e, t = !1) {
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
function Le(e, t) {
	let n = URL.createObjectURL(e), r = document.createElement("a");
	r.href = n, r.download = t, document.body.appendChild(r), r.click(), r.remove(), setTimeout(() => URL.revokeObjectURL(n), 1e4);
}
// src/ChartData.vue?vue&type=script&setup=true&lang.ts
var E = { key: 0 }, D = { class: "values" }, Re = { key: 0 }, ze = [
	"disabled",
	"aria-label",
	"onClick"
], O = [
	"disabled",
	"aria-label",
	"onClick"
], Be = ["onUpdate:modelValue", "aria-label"], k = {
	key: 1,
	role: "alert"
}, A = ["disabled"], j = /*@__PURE__*/ we({
	__name: "ChartData",
	props: {
		chart: {},
		shared: { type: Boolean }
	},
	emits: ["close", "apply"],
	setup(t, { emit: n }) {
		let r = t, i = n, a = y(r.chart.series.map((e, t) => t));
		function o(e, t) {
			let [n] = a.value.splice(e, 1);
			a.value.splice(e + t, 0, n);
		}
		let s = y(r.chart.series.map((e) => e.values.map(String))), ee = Math.max(...s.value.map((e) => e.length)), te = d(() => s.value.every((e) => e.every((e) => e.trim() && Number.isFinite(Number(e)))));
		function ne() {
			te.value && i("apply", s.value.map((e) => e.map(Number)), a.value);
		}
		return (n, r) => (v(), f(S(e), {
			title: S(T)("Edit Chart Data"),
			width: 540,
			onClose: r[1] ||= (e) => i("close")
		}, {
			foot: C(() => [h("button", {
				class: "btn primary",
				disabled: !te.value,
				onClick: ne
			}, x(S(T)("OK")), 9, A), h("button", {
				class: "btn",
				onClick: r[0] ||= (e) => i("close")
			}, x(S(T)("Cancel")), 1)]),
			default: C(() => [
				t.shared ? (v(), m("p", E, x(S(T)("Changes apply to every slide sharing this chart.")), 1)) : p("", !0),
				h("div", D, [h("table", null, [h("thead", null, [h("tr", null, [h("th", null, x(S(T)("Category")), 1), (v(!0), m(u, null, b(a.value, (e, n) => (v(), m("th", { key: e }, [g(x(t.chart.series[e].name || e + 1) + " ", 1), t.chart.reorderable ? (v(), m("div", Re, [h("button", {
					class: "btn",
					disabled: !n,
					"aria-label": S(T)("Move series left"),
					onClick: (e) => o(n, -1)
				}, "←", 8, ze), h("button", {
					class: "btn",
					disabled: n === a.value.length - 1,
					"aria-label": S(T)("Move series right"),
					onClick: (e) => o(n, 1)
				}, "→", 8, O)])) : p("", !0)]))), 128))])]), h("tbody", null, [(v(!0), m(u, null, b(S(ee), (e) => (v(), m("tr", { key: e }, [h("th", null, x(t.chart.categories[e - 1] || e), 1), (v(!0), m(u, null, b(a.value, (n) => (v(), m("td", { key: n }, [e <= s.value[n].length ? w((v(), m("input", {
					key: 0,
					"onUpdate:modelValue": (t) => s.value[n][e - 1] = t,
					"aria-label": `${t.chart.series[n].name || n + 1}: ${t.chart.categories[e - 1] || e}`,
					onKeydown: Ne(ne, ["enter"])
				}, null, 40, Be)), [[je, s.value[n][e - 1]]]) : p("", !0)]))), 128))]))), 128))])])]),
				te.value ? p("", !0) : (v(), m("p", k, x(S(T)("Enter a number in each cell.")), 1))
			]),
			_: 1
		}, 8, ["title"]));
	}
}), M = (e, t) => {
	let n = e.__vccOpts || e;
	for (let [e, r] of t) n[e] = r;
	return n;
}, Ve = /*#__PURE__*/ M(j, [["__scopeId", "data-v-ff9fbd02"]]), He = ["data-look", "data-layout"], Ue = { class: "app" }, We = { class: "cmdbars" }, Ge = { class: "menurow" }, Ke = { class: "toolbars" }, qe = { class: "tb-row" }, Je = { class: "main" }, Ye = { class: "leftpane" }, Xe = { class: "thumbs" }, Ze = ["onClick"], Qe = ["innerHTML"], $e = { class: "thumb-n" }, et = { class: "center" }, tt = ["onMousedown", "onDblclick"], nt = ["innerHTML"], rt = ["innerHTML"], it = ["src"], at = [
	"width",
	"height",
	"viewBox",
	"innerHTML"
], ot = {
	key: 4,
	class: "shape-raw"
}, st = [
	"data-text",
	"contenteditable",
	"innerHTML"
], ct = ["onMousedown"], lt = { class: "notes" }, ut = ["readonly", "value"], dt = { class: "drawrow" }, ft = ["data-effect", "innerHTML"], pt = ["onUpdate:modelValue"], mt = ["aria-label"], ht = ["value"], gt = {
	class: "btn primary",
	form: "insert-table"
}, _t = ["aria-label"], vt = { value: "" }, yt = { value: "appear" }, bt = { value: "fade" }, xt = { key: 0 }, St = ["value"], Ct = { value: "" }, wt = { value: "fade" }, Tt = { value: "push" }, Et = { value: "wipe" }, Dt = { class: "field" }, Ot = { key: 0 }, kt = { key: 1 }, At = { class: "about" }, N = /*#__PURE__*/ M(/* @__PURE__ */ we({
	__name: "VPptx",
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
	setup(we, { expose: Ne, emit: Fe }) {
		let E = we, D = Fe, { look: Re, layout: ze } = ee(E.look);
		Me(() => E.look, (e) => {
			e && (Re.value = e);
		});
		let O = y(null), Be = y(null), k = y(re()), A = y(0), j = y(null), M = y(null), N = y(60), P = y("select"), jt = y(E.fileName || "Presentation"), Mt = y(!1), F = y(""), Nt = y(""), I = y(!1), L = y(0), R = y(0), z = y(""), Pt = y("#ffffff"), Ft = null, It = [], Lt = null, Rt = !1, B = [], zt = [], V = d(() => k.value.slides[A.value]), Bt = d(() => c(k.value.slideW)), Vt = d(() => c(k.value.slideH)), H = d(() => N.value / 100), U = d(() => V.value.shapes.find((e) => e.id === j.value) || null);
		function Ht() {
			let e = Be.value;
			if (!e) return;
			let t = e.clientWidth - 48, n = e.clientHeight - 48;
			t <= 0 || n <= 0 || (N.value = Math.max(20, Math.min(200, Math.floor(Math.min(t / Bt.value, n / Vt.value) * 100))));
		}
		let Ut = null;
		function W(e) {
			Nt.value = e, setTimeout(() => {
				Nt.value === e && (Nt.value = "");
			}, 5e3);
		}
		function G(e) {
			Mt.value !== e && (Mt.value = e, D("change", e));
		}
		function K() {
			B.push(de(k.value)), B.length > 50 && B.shift(), zt.length = 0;
		}
		function Wt(e) {
			let t = e.slides.findIndex((e) => e.id === V.value.id);
			A.value = t < 0 ? Math.min(A.value, e.slides.length - 1) : t, k.value = e, j.value = null, G(!0);
		}
		function Gt() {
			let e = B.pop();
			e && (zt.push(de(k.value)), Wt(e));
		}
		function Kt() {
			let e = zt.pop();
			e && (B.push(de(k.value)), Wt(e));
		}
		function qt(e) {
			return {
				left: c(e.x) * H.value + "px",
				top: c(e.y) * H.value + "px",
				width: c(e.w) * H.value + "px",
				height: c(e.h) * H.value + "px",
				transform: e.rot ? `rotate(${e.rot}deg)` : void 0
			};
		}
		function Jt(e) {
			return ae(e.preset || "rect", c(e.w), c(e.h), e.fill ? e.fill.color : null, e.line ? e.line.color : null, e.line?.width || 1);
		}
		function Yt(e) {
			return (e.text || []).map((e) => `<div style="text-align:${e.align || "left"};min-height:1em">${e.bullet ? "• " : ""}${e.runs.map((e) => `<span style="${e.rPr?.bold ? "font-weight:bold;" : ""}${e.rPr?.italic ? "font-style:italic;" : ""}${e.rPr?.size ? `font-size:${e.rPr.size}px;` : ""}${e.rPr?.color ? `color:${e.rPr.color};` : ""}">${e.text.replace(/&/g, "&amp;").replace(/</g, "&lt;")}</span>`).join("")}</div>`).join("");
		}
		let q = null;
		function Xt(e, t) {
			E.readonly || P.value === "select" && (j.value = e.id, M.value && M.value !== e.id && ln(), K(), q = {
				mode: "move",
				id: e.id,
				sx: t.clientX,
				sy: t.clientY,
				ox: e.x,
				oy: e.y,
				ow: e.w,
				oh: e.h
			}, t.stopPropagation());
		}
		function Zt(e, t, n) {
			K(), q = {
				mode: "resize",
				id: e.id,
				handle: t,
				sx: n.clientX,
				sy: n.clientY,
				ox: e.x,
				oy: e.y,
				ow: e.w,
				oh: e.h
			}, n.stopPropagation(), n.preventDefault();
		}
		function Qt(e) {
			if (E.readonly) return;
			if (P.value === "select") {
				j.value = null, ln();
				return;
			}
			let t = e.currentTarget.getBoundingClientRect(), n = (e.clientX - t.left) / H.value, r = (e.clientY - t.top) / H.value;
			K();
			let i = P.value === "textbox" ? "rect" : P.value, a = P.value === "textbox" ? Se(l(n), l(r), l(10), l(10), "") : {
				id: be("sh"),
				kind: "sp",
				x: l(n),
				y: l(r),
				w: l(10),
				h: l(10),
				preset: i,
				fill: P.value === "line" ? null : { color: "#4472c4" },
				line: {
					color: "#2f5597",
					width: 1
				},
				text: []
			};
			V.value.shapes.push(a), j.value = a.id, q = {
				mode: "create",
				id: a.id,
				sx: e.clientX,
				sy: e.clientY,
				ox: a.x,
				oy: a.y,
				ow: 0,
				oh: 0,
				preset: i
			}, P.value = "select", G(!0);
		}
		function $t(e) {
			if (!q) return;
			let t = V.value.shapes.find((e) => e.id === q.id);
			if (!t) return;
			let n = l((e.clientX - q.sx) / H.value), r = l((e.clientY - q.sy) / H.value);
			if (n || r || !t.placeholder || t.w || t.h) {
				if (t.placeholder && !t.w && !t.h && Object.assign(t, {
					x: q.ox,
					y: q.oy,
					w: q.ow,
					h: q.oh
				}), q.mode === "move") t.x = q.ox + n, t.y = q.oy + r;
				else if (q.mode === "create") t.w = Math.max(l(8), n), t.h = Math.max(l(8), r);
				else if (q.mode === "resize") {
					let e = q.handle, { ox: i, oy: a, ow: o, oh: s } = q;
					e.includes("e") && (t.w = Math.max(l(8), o + n)), e.includes("s") && (t.h = Math.max(l(8), s + r)), e.includes("w") && (t.x = i + n, t.w = Math.max(l(8), o - n)), e.includes("n") && (t.y = a + r, t.h = Math.max(l(8), s - r));
				}
				G(!0);
			}
		}
		function en() {
			q &&= null;
		}
		let J = y(null), Y = y(null);
		function tn() {
			E.readonly || (J.value = {
				rows: 3,
				cols: 3
			});
		}
		function nn() {
			if (E.readonly || !J.value) return;
			let { rows: e, cols: t } = J.value;
			if (![e, t].every((e) => Number.isInteger(e) && e >= 1 && e <= 50)) return;
			let n = se(e, t, k.value.slideW, k.value.slideH);
			K(), V.value.shapes.push(n), j.value = n.id, J.value = null, P.value = "select", G(!0), _(() => O.value?.focus());
		}
		function rn() {
			let e = U.value?.table;
			if (!Y.value || !e || e.locked || E.readonly) return;
			let { row: t, col: n, text: r } = Y.value;
			e.rows[t][n] !== r && (K(), e.rows[t][n] = r, G(!0)), Y.value = null, _(() => O.value?.focus());
		}
		let an = y(null), on = d(() => k.value.slides.flatMap((e) => e.shapes).filter((e) => e.chart && e.chart.part === an.value?.part));
		function sn(e, t) {
			let n = an.value;
			if (n && !E.readonly) {
				if (e.some((e, r) => t[r] !== r || e.some((e, t) => e !== n.series[r].values[t]))) {
					K();
					for (let n of on.value) {
						let r = n.chart;
						r.series = t.map((t) => ({
							...r.series[t],
							values: e[t].slice()
						})), r.edited = !0;
					}
					G(!0);
				}
				an.value = null, _(() => O.value?.focus());
			}
		}
		async function cn(e, t) {
			if (!E.readonly) {
				if (e.chart) {
					let t = Ft;
					if (!t || !await ie(t, e.chart)) {
						W(T("This chart has no editable embedded numeric range."));
						return;
					}
					t === Ft && V.value.shapes.includes(e) && (an.value = e.chart);
				} else if (e.table) {
					if (e.table.locked) {
						W(T("Tables with merged cells or fields are read-only."));
						return;
					}
					let n = t.target.closest("td");
					if (!n) return;
					let r = Number(n.dataset.row), i = Number(n.dataset.col);
					j.value = e.id, Y.value = {
						row: r,
						col: i,
						text: e.table.rows[r][i]
					};
				} else e.kind !== "pic" && e.raw == null && (j.value = e.id, M.value = e.id, e.text ||= [{ runs: [] }], _(() => {
					(O.value?.querySelector(`[data-text="${e.id}"]`))?.focus();
				}), t.stopPropagation());
			}
		}
		function ln() {
			if (!M.value) return;
			let e = V.value.shapes.find((e) => e.id === M.value), t = O.value?.querySelector(`[data-text="${M.value}"]`);
			if (e && t) {
				let n = t.innerText.replace(/\n$/, "").split("\n"), r = e.text?.[0]?.runs[0]?.rPr;
				e.text = n.map((t) => ({
					align: e.text?.[0]?.align,
					runs: t ? [{
						text: t,
						rPr: r
					}] : []
				})), G(!0);
			}
			M.value = null;
		}
		let X = y(""), un = y(0), dn = d(() => 1 + (V.value.entrances ?? []).filter((e) => e !== U.value?.sourceId).length);
		function fn() {
			if (E.readonly) return;
			if (!U.value) {
				W(T("Select an object first."));
				return;
			}
			if (V.value.timingLocked) {
				W(T("This animation sequence cannot be edited here."));
				return;
			}
			let e = U.value.sourceId;
			X.value = e && V.value.effects?.[e] || "", un.value = e && X.value ? V.value.entrances.indexOf(e) : dn.value - 1, z.value = "animation";
		}
		function pn() {
			let e = U.value;
			if (!e || E.readonly) return;
			let t = e.sourceId;
			((t && V.value.effects?.[t] || "") !== X.value || X.value && V.value.entrances?.[un.value] !== t) && (K(), he(V.value, e, X.value || void 0, un.value) && G(!0)), z.value = "", _(() => O.value?.focus());
		}
		function mn() {
			let e = U.value;
			e && !E.readonly && (V.value.timingLocked && e.sourceId && V.value.timingTargets?.includes(e.sourceId) ? W(T("This object is used by an imported animation.")) : (K(), he(V.value, e, void 0, 0), V.value.shapes = V.value.shapes.filter((t) => t.id !== e.id), j.value = null, G(!0)));
		}
		function hn() {
			K(), k.value.slides.splice(A.value + 1, 0, ye()), A.value++, j.value = null, G(!0);
		}
		function gn() {
			K();
			let e = de(k.value).slides[A.value];
			e.id = be("sl"), e.duplicateOf = e.part ?? e.duplicateOf, delete e.part, k.value.slides.splice(A.value + 1, 0, e), A.value++, G(!0);
		}
		function _n(e) {
			ln(), A.value = e, j.value = null;
		}
		async function vn() {
			let e = await Ie("image/*");
			if (!e[0]) return;
			let t = await new Promise((t) => {
				let n = new FileReader();
				n.onload = () => t(n.result), n.readAsDataURL(e[0]);
			}), n = new Image();
			await new Promise((e) => {
				n.onload = e, n.src = t;
			});
			let r = Math.min(c(k.value.slideW) * .5, n.width), i = n.height * (r / n.width);
			K(), V.value.shapes.push({
				id: be("sh"),
				kind: "pic",
				x: l(c(k.value.slideW) / 2 - r / 2),
				y: l(c(k.value.slideH) / 2 - i / 2),
				w: l(r),
				h: l(i),
				image: {
					part: "",
					rId: "",
					url: t
				}
			}), G(!0);
		}
		function yn(e) {
			U.value && (K(), U.value.fill = e ? { color: e } : null, G(!0));
		}
		function bn(e) {
			U.value && (K(), U.value.line = e ? {
				color: e,
				width: 1
			} : null, G(!0));
		}
		let xn = d(() => {
			let e = U.value?.placeholder;
			return e && k.value.layouts?.find((e) => e.part === V.value.layoutPart)?.boxes[e.index];
		}), Z = y(null), Sn = {
			x: T("Left"),
			y: T("Top"),
			w: T("Width"),
			h: T("Height")
		};
		function Cn() {
			if (E.readonly) return;
			let e = xn.value;
			if (!e?.owner) {
				W(T("Select a placeholder with master or layout dimensions."));
				return;
			}
			let { x: t, y: n, w: r, h: i } = e;
			Z.value = {
				x: c(t),
				y: c(n),
				w: c(r),
				h: c(i)
			};
		}
		function wn() {
			let e = xn.value, t = Z.value;
			if (E.readonly || !e || !t) return;
			let { x: n, y: r, w: i, h: a } = t, o = {
				x: l(n),
				y: l(r),
				w: l(i),
				h: l(a)
			};
			![
				n,
				r,
				i,
				a
			].every(Number.isFinite) || o.w <= 0 || o.h <= 0 || Object.values(o).some((e) => Math.abs(e) > 2147483647) ? W(T("Enter valid coordinates and positive dimensions.")) : (K(), xe(k.value, e, o), G(!0), Z.value = null, _(() => O.value?.focus()));
		}
		let Tn = d(() => {
			let e = k.value.layouts?.find((e) => e.part === V.value.layoutPart);
			return e && k.value.masters?.[e.master];
		}), En = y(!1);
		function Dn() {
			E.readonly || (En.value = !1, Pt.value = te(k.value, V.value), z.value = "bg");
		}
		function On() {
			E.readonly || (K(), En.value && Tn.value ? Object.assign(Tn.value, {
				background: Pt.value,
				edited: !0
			}) : V.value.background = Pt.value, G(!0), z.value = "", _(() => O.value?.focus()));
		}
		function kn(e) {
			if (U.value?.text) {
				K();
				for (let t of U.value.text) for (let n of t.runs) e(n.rPr ||= {});
				G(!0);
			}
		}
		let An = y(""), Q = y(0);
		function jn() {
			E.readonly || (V.value.transition === "other" ? W(T("This transition cannot be edited here.")) : (An.value = V.value.transition || "", Q.value = (V.value.advanceMs || 0) / 1e3, z.value = "transition"));
		}
		function Mn() {
			!Number.isFinite(Q.value) || Q.value < 0 || Q.value > 86400 || (K(), V.value.transition = An.value || void 0, V.value.advanceMs = Q.value ? Math.round(Q.value * 1e3) : void 0, V.value.advanceClick = !0, V.value.transitionEdited = !0, z.value = "", G(!0), _(() => O.value?.focus()));
		}
		function Nn() {
			E.readonly || (K(), V.value.hidden = !V.value.hidden, G(!0), _(() => O.value?.focus()));
		}
		function Pn(e) {
			let t = e ?? ne(k.value.slides, 0, 1);
			t < 0 ? W(T("All slides are hidden.")) : (R.value = 0, L.value = t, I.value = !0, _(() => O.value?.focus()));
		}
		Me([
			I,
			L,
			R
		], (e, t, n) => {
			if (!I.value || R.value < (k.value.slides[L.value]?.entrances?.length ?? 0)) return;
			let r = k.value.slides[L.value]?.advanceMs;
			if (r == null || r < 0 || r > 2147483647) return;
			let i = window.setTimeout(Fn, r);
			n(() => window.clearTimeout(i));
		});
		function Fn() {
			if (R.value < (k.value.slides[L.value].entrances?.length ?? 0)) {
				R.value++;
				return;
			}
			R.value = 0;
			let e = ne(k.value.slides, L.value + 1, 1);
			e < 0 ? I.value = !1 : L.value = e;
		}
		function In() {
			if (R.value) {
				R.value--;
				return;
			}
			let e = ne(k.value.slides, L.value - 1, -1);
			e >= 0 && (L.value = e, R.value = k.value.slides[e].entrances?.length ?? 0);
		}
		function Ln(e) {
			e.key === "Escape" ? I.value = !1 : [
				"ArrowRight",
				"ArrowDown",
				" ",
				"PageDown",
				"Enter"
			].includes(e.key) ? Fn() : [
				"ArrowLeft",
				"ArrowUp",
				"PageUp"
			].includes(e.key) && In();
		}
		let Rn = d(() => I.value ? pe(k.value.slides[L.value], k.value, Math.min(innerWidth, innerHeight * (k.value.slideW / k.value.slideH)), R.value) : "");
		async function zn(e, t) {
			let n = await fe(e);
			k.value = n.pres, Ft = n.pkg, It = n.slideParts, jt.value = t.replace(/\.(pptx|pptm|ppsx|ppsm|potx|potm)$/i, ""), A.value = 0, j.value = null, B.length = 0, zt.length = 0, I.value = !1, G(!1), D("ready");
		}
		async function Bn(e, t) {
			F.value = "Opening…";
			try {
				if (Lt = null, Rt = !1, typeof e == "string") {
					let n = await r({
						kind: "http",
						url: e
					});
					await zn(new Uint8Array(await n.blob.arrayBuffer()), t || n.name);
				} else if (e instanceof Blob) await zn(new Uint8Array(await e.arrayBuffer()), t || (e instanceof File ? e.name : "Presentation.pptx"));
				else {
					let n = await r(e);
					Lt = e, Rt = e.kind === "webdav" || e.kind === "s3" || e.kind === "presigned" && !!e.putUrl, await zn(new Uint8Array(await n.blob.arrayBuffer()), t || n.name);
				}
			} catch (e) {
				D("error", e), W(e.message);
			} finally {
				F.value = "";
			}
		}
		function Vn() {
			k.value = re(), Ft = null, It = [], jt.value = "Presentation", A.value = 0, j.value = null, B.length = 0, zt.length = 0, I.value = !1, G(!1), D("ready");
		}
		async function Hn() {
			return _e(k.value, {
				pkg: Ft || void 0,
				slideParts: It,
				format: k.value.format
			});
		}
		async function Un() {
			F.value = "Saving…";
			try {
				let e = await Hn(), t = jt.value + "." + k.value.format;
				Lt && Rt ? (await i(Lt, e, t), G(!1), W("Saved.")) : (D("save", e, t), G(!1));
			} catch (e) {
				D("error", e), W(e.message);
			} finally {
				F.value = "";
			}
		}
		async function Wn(e) {
			let t = await Hn();
			return Le(t, (e || jt.value) + "." + k.value.format), G(!1), t;
		}
		async function Gn(e, t) {
			F.value = "Saving…";
			try {
				await i(e, await Hn(), (t || jt.value) + "." + k.value.format), G(!1), W("Saved.");
			} catch (e) {
				D("error", e), W(e.message);
			} finally {
				F.value = "";
			}
		}
		let Kn = {
			label: T("File"),
			items: [
				{
					label: T("New"),
					icon: "new",
					key: "Ctrl+N",
					run: Vn
				},
				{
					label: T("Open…"),
					icon: "open",
					key: "Ctrl+O",
					run: async () => {
						let e = await Ie(".pptx,.pptm,.ppsx,.ppsm,.potx,.potm");
						e[0] && Bn(e[0]);
					}
				},
				{
					label: T("Open from Online…"),
					icon: "open",
					run: () => {
						z.value = "online-open";
					}
				},
				{ sep: !0 },
				{
					label: T("Save"),
					icon: "save",
					key: "Ctrl+S",
					run: Un
				},
				{
					label: T("Save As…"),
					icon: "save",
					run: () => Wn()
				},
				{
					label: T("Save to Online…"),
					icon: "save",
					run: () => {
						z.value = "online-save";
					}
				}
			]
		}, qn = {
			label: T("Edit"),
			items: [
				{
					label: T("Undo"),
					icon: "undo",
					key: "Ctrl+Z",
					run: Gt
				},
				{
					label: T("Redo"),
					icon: "redo",
					key: "Ctrl+Y",
					run: Kt
				},
				{ sep: !0 },
				{
					label: T("Delete Shape"),
					icon: "close",
					key: "Del",
					run: mn
				}
			]
		}, Jn = {
			label: T("View"),
			items: [
				{
					label: T("Fit to Window"),
					icon: "zoom",
					run: Ht
				},
				{
					label: T("Zoom In"),
					icon: "zoom",
					run: () => {
						N.value = Math.min(200, N.value + 10);
					}
				},
				{
					label: T("Zoom Out"),
					icon: "zoom",
					run: () => {
						N.value = Math.max(20, N.value - 10);
					}
				},
				{
					label: T("Slide Show"),
					icon: "slideshow",
					key: "F5",
					run: () => Pn(A.value)
				}
			]
		}, Yn = {
			label: T("Insert"),
			items: [
				{
					label: T("Table…"),
					icon: "table",
					run: tn
				},
				{
					label: T("New Slide"),
					icon: "newSlide",
					key: "Ctrl+M",
					run: hn
				},
				{
					label: T("Duplicate Slide"),
					icon: "copy",
					run: gn
				},
				{
					label: T("Text Box"),
					icon: "textbox",
					run: () => {
						P.value = "textbox";
					}
				},
				{
					label: T("Picture…"),
					icon: "picture",
					run: vn
				},
				{
					label: T("Shape"),
					icon: "rect",
					sub: ve.map((e) => ({
						label: e,
						run: () => {
							P.value = e;
						}
					}))
				}
			]
		}, $ = y(null), Xn = d(() => oe(k.value, V.value));
		function Zn() {
			if (E.readonly) return;
			let e = k.value.layouts;
			e?.length ? $.value = V.value.layoutPart ?? e[0].part : W(T("This presentation has no imported layouts."));
		}
		function Qn() {
			!E.readonly && $.value && (V.value.layoutPart !== $.value && (K(), me(k.value, V.value, $.value), G(!0)), $.value = null, _(() => O.value?.focus()));
		}
		let $n = {
			label: T("Format"),
			items: [
				{
					label: T("Slide Layout…"),
					icon: "design",
					run: Zn
				},
				{
					label: T("Placeholder Dimensions…"),
					icon: "design",
					run: Cn
				},
				{
					label: T("Bold"),
					icon: "bold",
					run: () => kn((e) => {
						e.bold = !e.bold;
					})
				},
				{
					label: T("Italic"),
					icon: "italic",
					run: () => kn((e) => {
						e.italic = !e.italic;
					})
				},
				{
					label: T("Shape Fill"),
					icon: "fillColor",
					run: () => yn("#4472c4")
				},
				{
					label: T("No Fill"),
					icon: "fillColor",
					run: () => yn(null)
				},
				{
					label: T("Shape Outline"),
					icon: "lineColor",
					run: () => bn("#2f5597")
				},
				{
					label: T("Slide Background…"),
					icon: "design",
					run: Dn
				}
			]
		}, er = {
			label: T("Slide Show"),
			items: [
				{
					label: T("Slide Transition…"),
					run: jn
				},
				{
					label: T("Object Animation…"),
					run: fn
				},
				{
					label: T("Hide Slide"),
					run: Nn
				},
				{
					label: T("From Beginning"),
					icon: "slideshow",
					key: "F5",
					run: () => Pn()
				},
				{
					label: T("From Current Slide"),
					icon: "slideshow",
					run: () => Pn(A.value)
				}
			]
		}, tr = {
			label: T("Tools"),
			items: [{
				label: T("About VPptx"),
				icon: "help",
				run: () => {
					z.value = "about";
				}
			}]
		}, nr = {
			label: T("Help"),
			items: [{
				label: T("About VPptx"),
				icon: "help",
				run: () => {
					z.value = "about";
				}
			}]
		}, rr = d(() => [
			Kn,
			qn,
			Jn,
			Yn,
			$n,
			er,
			tr,
			nr
		]), ir = d(() => [
			{
				kind: "button",
				id: "new",
				icon: "new",
				run: Vn
			},
			{
				kind: "button",
				id: "open",
				icon: "open",
				run: async () => {
					let e = await Ie(".pptx,.ppsx");
					e[0] && Bn(e[0]);
				}
			},
			{
				kind: "button",
				id: "save",
				icon: "save",
				run: Un
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "newslide",
				icon: "newSlide",
				tip: T("New Slide"),
				run: hn
			},
			{
				kind: "button",
				id: "undo",
				icon: "undo",
				run: Gt
			},
			{
				kind: "button",
				id: "redo",
				icon: "redo",
				run: Kt
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "show",
				icon: "slideshow",
				tip: T("Slide Show"),
				run: () => Pn(A.value)
			}
		]), ar = d(() => [
			{
				kind: "button",
				id: "select",
				icon: "select",
				tip: T("Select"),
				on: P.value === "select",
				run: () => {
					P.value = "select";
				}
			},
			{
				kind: "button",
				id: "textbox",
				icon: "textbox",
				tip: T("Text Box"),
				on: P.value === "textbox",
				run: () => {
					P.value = "textbox";
				}
			},
			{
				kind: "button",
				id: "line",
				icon: "line",
				tip: T("Line"),
				on: P.value === "line",
				run: () => {
					P.value = "line";
				}
			},
			{
				kind: "button",
				id: "rect",
				icon: "rect",
				tip: T("Rectangle"),
				on: P.value === "rect",
				run: () => {
					P.value = "rect";
				}
			},
			{
				kind: "button",
				id: "oval",
				icon: "oval",
				tip: T("Oval"),
				on: P.value === "ellipse",
				run: () => {
					P.value = "ellipse";
				}
			},
			{
				kind: "button",
				id: "arrow",
				icon: "arrowTool",
				tip: T("Arrow"),
				on: P.value === "rightArrow",
				run: () => {
					P.value = "rightArrow";
				}
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "fill",
				icon: "fillColor",
				tip: T("Fill"),
				run: () => yn("#4472c4")
			},
			{
				kind: "button",
				id: "linecolor",
				icon: "lineColor",
				tip: T("Line"),
				run: () => bn("#2f5597")
			},
			{
				kind: "button",
				id: "pic",
				icon: "picture",
				tip: T("Picture"),
				run: vn
			}
		]), or = d(() => [
			{
				id: "home",
				label: T("Home"),
				groups: [{
					label: T("Slides"),
					items: [
						{
							kind: "button",
							id: "ns",
							icon: "newSlide",
							label: T("New Slide"),
							run: hn
						},
						{
							kind: "button",
							id: "layout",
							icon: "design",
							label: T("Layout"),
							run: Zn
						},
						{
							kind: "button",
							id: "bounds",
							icon: "design",
							label: T("Placeholder Dimensions"),
							run: Cn
						}
					]
				}, {
					label: T("Clipboard"),
					items: ir.value.slice(4, 7)
				}]
			},
			{
				id: "insert",
				label: T("Insert"),
				groups: [{
					label: T("Tables"),
					items: [{
						kind: "button",
						id: "table",
						icon: "table",
						label: T("Table"),
						run: tn
					}]
				}, {
					label: T("Illustrations"),
					items: [
						{
							kind: "button",
							id: "pic",
							icon: "picture",
							label: T("Picture"),
							run: vn
						},
						{
							kind: "button",
							id: "shape",
							icon: "rect",
							label: T("Shapes"),
							menu: ve.map((e) => ({
								label: e,
								run: () => {
									P.value = e;
								}
							}))
						},
						{
							kind: "button",
							id: "tb",
							icon: "textbox",
							label: T("Text Box"),
							run: () => {
								P.value = "textbox";
							}
						}
					]
				}]
			},
			{
				id: "transitions",
				label: T("Transitions"),
				groups: [{
					label: T("Transition to This Slide"),
					items: [{
						kind: "button",
						id: "transition",
						icon: "slideshow",
						label: T("Slide Transition"),
						run: jn
					}]
				}]
			},
			{
				id: "animations",
				label: T("Animations"),
				groups: [{
					label: T("Entrance"),
					items: [{
						kind: "button",
						id: "animation",
						icon: "slideshow",
						label: T("Object Animation"),
						run: fn
					}]
				}]
			},
			{
				id: "show",
				label: T("Slide Show"),
				groups: [{
					label: T("Start"),
					items: [
						{
							kind: "button",
							id: "fs",
							icon: "slideshow",
							label: T("From Start"),
							run: () => Pn()
						},
						{
							kind: "button",
							id: "fc",
							icon: "slideshow",
							label: T("Current"),
							run: () => Pn(A.value)
						},
						{
							kind: "button",
							id: "hidden",
							icon: "properties",
							label: T("Hide Slide"),
							on: !!V.value.hidden,
							run: Nn
						}
					]
				}]
			}
		]), sr = d(() => [{
			text: `Slide ${A.value + 1} of ${k.value.slides.length}`,
			grow: !0
		}, {
			text: N.value + "%",
			act: !0,
			run: () => {
				N.value = N.value >= 200 ? 20 : N.value + 10;
			}
		}]);
		function cr(e) {
			return pe(e, k.value, 150);
		}
		function lr(e) {
			if (e.target.closest(".dlg,textarea,input")) return;
			if (I.value) {
				Ln(e);
				return;
			}
			if (M.value) {
				e.key === "Escape" && (ln(), _(() => O.value?.focus()));
				return;
			}
			let t = e.ctrlKey || e.metaKey, n = e.key.toLowerCase();
			if (t) {
				let t = {
					s: Un,
					o: async () => {
						let e = await Ie(".pptx");
						e[0] && Bn(e[0]);
					},
					n: Vn,
					z: () => e.shiftKey ? Kt() : Gt(),
					y: Kt,
					m: hn,
					d: gn
				};
				t[n] && (e.preventDefault(), t[n]());
			} else if (e.key === "Delete" || e.key === "Backspace") e.preventDefault(), mn();
			else if (e.key === "F5") e.preventDefault(), Pn();
			else if (e.key === "Escape") j.value = null;
			else if (j.value && [
				"ArrowUp",
				"ArrowDown",
				"ArrowLeft",
				"ArrowRight"
			].includes(e.key)) {
				e.preventDefault();
				let t = U.value, n = l(e.shiftKey ? 10 : 1);
				if (E.readonly || !t) return;
				K();
				let r = Xn.value.find((e) => e.id === t.id);
				r && r !== t && Object.assign(t, {
					x: r.x,
					y: r.y,
					w: r.w,
					h: r.h
				}), e.key === "ArrowUp" && (t.y -= n), e.key === "ArrowDown" && (t.y += n), e.key === "ArrowLeft" && (t.x -= n), e.key === "ArrowRight" && (t.x += n), G(!0);
			}
		}
		function ur(e) {
			z.value === "online-open" ? (z.value = "", Bn(e)) : (z.value = "", Gn(e));
		}
		return Oe(async () => {
			window.addEventListener("mousemove", $t), window.addEventListener("mouseup", en), Ut = new ResizeObserver(() => Ht()), Be.value && Ut.observe(Be.value), E.src ? await Bn(E.src, E.fileName) : Vn(), _(Ht), O.value?.focus();
		}), De(() => {
			window.removeEventListener("mousemove", $t), window.removeEventListener("mouseup", en), Ut?.disconnect();
		}), Me(() => E.src, (e) => {
			e && Bn(e, E.fileName);
		}), Ne({
			open: Bn,
			newDocument: Vn,
			getBlob: Hn,
			save: Un,
			saveAs: Wn,
			saveTo: Gn,
			get name() {
				return jt.value;
			},
			get dirty() {
				return Mt.value;
			}
		}), (r, i) => (v(), m("div", {
			ref_key: "root",
			ref: O,
			class: "vo-app",
			"data-look": S(Re),
			"data-layout": S(ze),
			tabindex: "0",
			onKeydown: lr
		}, [
			h("div", Ue, [
				h("div", We, [
					h("div", Ge, [Ce(S(o), { menus: rr.value }, null, 8, ["menus"])]),
					h("div", Ke, [h("div", qe, [Ce(S(a), { items: ir.value }, null, 8, ["items"])])]),
					Ce(S(t), {
						tabs: or.value,
						onFile: i[0] ||= (e) => z.value = "online-open"
					}, null, 8, ["tabs"])
				]),
				h("div", Je, [h("div", Ye, [h("div", Xe, [(v(!0), m(u, null, b(k.value.slides, (e, t) => (v(), m("div", {
					key: e.id,
					class: Te(["thumb", { on: t === A.value }]),
					onClick: (e) => _n(t)
				}, [h("div", {
					class: "thumb-in",
					innerHTML: cr(e)
				}, null, 8, Qe), h("div", $e, x(t + 1) + " " + x(e.hidden ? S(T)("Hidden") : ""), 1)], 10, Ze))), 128))])]), h("div", et, [h("div", {
					ref_key: "editorWrap",
					ref: Be,
					class: "editor-wrap"
				}, [h("div", {
					class: "slidecanvas",
					style: Ee({
						width: Bt.value * H.value + "px",
						height: Vt.value * H.value + "px",
						background: S(te)(k.value, V.value)
					}),
					onMousedown: Qt
				}, [(v(!0), m(u, null, b(Xn.value, (e) => (v(), m("div", {
					key: e.id,
					class: Te(["shape", { sel: j.value === e.id }]),
					style: Ee(qt(e)),
					onMousedown: (t) => Xt(e, t),
					onDblclick: (t) => cn(e, t)
				}, [
					e.table ? (v(), m("div", {
						key: 0,
						style: {
							height: "100%",
							overflow: "hidden"
						},
						innerHTML: S(ge)(e.table, H.value)
					}, null, 8, nt)) : e.chart ? (v(), m("div", {
						key: 1,
						style: { height: "100%" },
						innerHTML: S(ue)(e.chart)
					}, null, 8, rt)) : e.kind === "pic" && e.image ? (v(), m("img", {
						key: 2,
						src: e.image.url,
						class: "shape-img",
						draggable: "false"
					}, null, 8, it)) : e.raw == null ? (v(), m("svg", {
						key: 3,
						width: S(c)(e.w),
						height: S(c)(e.h),
						viewBox: `0 0 ${S(c)(e.w)} ${S(c)(e.h)}`,
						class: "shape-svg",
						innerHTML: Jt(e)
					}, null, 8, at)) : (v(), m("div", ot)),
					!e.table && e.kind !== "pic" && e.raw == null ? (v(), m("div", {
						key: 5,
						class: "shape-text",
						"data-text": e.id,
						contenteditable: M.value === e.id,
						onInput: i[1] ||= (e) => G(!0),
						onBlur: ln,
						innerHTML: Yt(e)
					}, null, 40, st)) : p("", !0),
					j.value === e.id && M.value !== e.id ? (v(), m(u, { key: 6 }, b([
						"nw",
						"n",
						"ne",
						"e",
						"se",
						"s",
						"sw",
						"w"
					], (t) => h("span", {
						key: t,
						class: Te(["oh", "oh-" + t]),
						onMousedown: (n) => Zt(e, t, n)
					}, null, 42, ct)), 64)) : p("", !0)
				], 46, tt))), 128))], 36)], 512), h("div", lt, [(v(), m("textarea", {
					key: V.value.id,
					readonly: we.readonly,
					value: V.value.notes || "",
					placeholder: "Click to add notes",
					onInput: i[2] ||= (e) => {
						V.value.notes = e.target.value, G(!0);
					}
				}, null, 40, ut))])])]),
				h("div", dt, [Ce(S(a), {
					items: ar.value,
					grip: !1
				}, null, 8, ["items"])]),
				Ce(S(ce), { cells: sr.value }, null, 8, ["cells"])
			]),
			I.value ? (v(), m("div", {
				key: 0,
				class: "slideshow",
				onClick: i[3] ||= (e) => (k.value.slides[L.value].advanceClick !== !1 || R.value < (k.value.slides[L.value].entrances?.length ?? 0)) && Fn(),
				tabindex: "0"
			}, [(v(), m("div", {
				key: L.value,
				class: "show-slide",
				"data-effect": k.value.slides[L.value].transition,
				innerHTML: Rn.value
			}, null, 8, ft))])) : p("", !0),
			Z.value ? (v(), f(S(e), {
				key: 1,
				title: S(T)("Placeholder Dimensions"),
				width: 390,
				onClose: i[5] ||= (e) => Z.value = null
			}, {
				foot: C(() => [h("button", {
					class: "btn primary",
					onClick: wn
				}, x(S(T)("Apply")), 1), h("button", {
					class: "btn",
					onClick: i[4] ||= (e) => Z.value = null
				}, x(S(T)("Cancel")), 1)]),
				default: C(() => [h("p", null, x(xn.value?.owner === V.value.layoutPart ? S(T)("Applies to all slides inheriting this layout placeholder.") : S(T)("Applies to all layouts and slides inheriting this master placeholder.")), 1), (v(), m(u, null, b(Sn, (e, t) => h("p", { key: t }, [h("label", null, [g(x(e) + " (px) ", 1), w(h("input", {
					"onUpdate:modelValue": (e) => Z.value[t] = e,
					type: "number",
					step: "any"
				}, null, 8, pt), [[
					je,
					Z.value[t],
					void 0,
					{ number: !0 }
				]])])])), 64))]),
				_: 1
			}, 8, ["title"])) : p("", !0),
			$.value == null ? p("", !0) : (v(), f(S(e), {
				key: 2,
				title: S(T)("Slide Layout"),
				width: 390,
				onClose: i[8] ||= (e) => $.value = null
			}, {
				foot: C(() => [h("button", {
					class: "btn primary",
					onClick: Qn
				}, x(S(T)("OK")), 1), h("button", {
					class: "btn",
					onClick: i[7] ||= (e) => $.value = null
				}, x(S(T)("Cancel")), 1)]),
				default: C(() => [w(h("select", {
					"onUpdate:modelValue": i[6] ||= (e) => $.value = e,
					size: "8",
					style: { width: "100%" },
					"aria-label": S(T)("Layout")
				}, [(v(!0), m(u, null, b(k.value.layouts, (e) => (v(), m("option", {
					key: e.part,
					value: e.part
				}, x(e.name) + " — " + x(e.master.split("/").pop()), 9, ht))), 128))], 8, mt), [[Ae, $.value]]), h("p", null, x(S(T)("Applies the layout to existing placeholders. No new placeholders are added.")), 1)]),
				_: 1
			}, 8, ["title"])),
			J.value ? (v(), f(S(e), {
				key: 3,
				title: S(T)("Insert Table"),
				width: 320,
				onClose: i[12] ||= (e) => J.value = null
			}, {
				foot: C(() => [h("button", gt, x(S(T)("OK")), 1), h("button", {
					class: "btn",
					onClick: i[11] ||= (e) => J.value = null
				}, x(S(T)("Cancel")), 1)]),
				default: C(() => [h("form", {
					id: "insert-table",
					onSubmit: Pe(nn, ["prevent"])
				}, [h("p", null, [h("label", null, [g(x(S(T)("Rows")) + " ", 1), w(h("input", {
					"onUpdate:modelValue": i[9] ||= (e) => J.value.rows = e,
					type: "number",
					min: "1",
					max: "50",
					required: ""
				}, null, 512), [[
					je,
					J.value.rows,
					void 0,
					{ number: !0 }
				]])])]), h("label", null, [g(x(S(T)("Columns")) + " ", 1), w(h("input", {
					"onUpdate:modelValue": i[10] ||= (e) => J.value.cols = e,
					type: "number",
					min: "1",
					max: "50",
					required: ""
				}, null, 512), [[
					je,
					J.value.cols,
					void 0,
					{ number: !0 }
				]])])], 32)]),
				_: 1
			}, 8, ["title"])) : p("", !0),
			an.value ? (v(), f(Ve, {
				key: 4,
				chart: an.value,
				shared: on.value.length > 1,
				onClose: i[13] ||= (e) => an.value = null,
				onApply: sn
			}, null, 8, ["chart", "shared"])) : p("", !0),
			Y.value ? (v(), f(S(e), {
				key: 5,
				title: S(T)("Edit Cell"),
				width: 360,
				onClose: i[16] ||= (e) => Y.value = null
			}, {
				foot: C(() => [h("button", {
					class: "btn primary",
					onClick: rn
				}, x(S(T)("OK")), 1), h("button", {
					class: "btn",
					onClick: i[15] ||= (e) => Y.value = null
				}, x(S(T)("Cancel")), 1)]),
				default: C(() => [w(h("textarea", {
					"onUpdate:modelValue": i[14] ||= (e) => Y.value.text = e,
					rows: "4",
					style: { width: "100%" },
					"aria-label": S(T)("Cell text")
				}, null, 8, _t), [[je, Y.value.text]])]),
				_: 1
			}, 8, ["title"])) : p("", !0),
			z.value === "animation" ? (v(), f(S(e), {
				key: 6,
				title: S(T)("Object Animation"),
				width: 340,
				onClose: i[20] ||= (e) => z.value = ""
			}, {
				foot: C(() => [h("button", {
					class: "btn primary",
					onClick: pn
				}, x(S(T)("Apply")), 1), h("button", {
					class: "btn",
					onClick: i[19] ||= (e) => z.value = ""
				}, x(S(T)("Cancel")), 1)]),
				default: C(() => [h("p", null, [h("label", null, [g(x(S(T)("Entrance")) + " ", 1), w(h("select", { "onUpdate:modelValue": i[17] ||= (e) => X.value = e }, [
					h("option", vt, x(S(T)("None")), 1),
					h("option", yt, x(S(T)("Appear")), 1),
					h("option", bt, x(S(T)("Fade")), 1)
				], 512), [[Ae, X.value]])])]), X.value ? (v(), m("p", xt, [h("label", null, [g(x(S(T)("Click order")) + " ", 1), w(h("select", { "onUpdate:modelValue": i[18] ||= (e) => un.value = e }, [(v(!0), m(u, null, b(dn.value, (e) => (v(), m("option", {
					key: e,
					value: e - 1
				}, x(e), 9, St))), 128))], 512), [[Ae, un.value]])])])) : p("", !0)]),
				_: 1
			}, 8, ["title"])) : p("", !0),
			z.value === "transition" ? (v(), f(S(e), {
				key: 7,
				title: S(T)("Slide Transition"),
				width: 340,
				onClose: i[24] ||= (e) => z.value = ""
			}, {
				foot: C(() => [h("button", {
					class: "btn primary",
					onClick: Mn
				}, x(S(T)("Apply")), 1), h("button", {
					class: "btn",
					onClick: i[23] ||= (e) => z.value = ""
				}, x(S(T)("Cancel")), 1)]),
				default: C(() => [h("label", null, [g(x(S(T)("Effect")) + " ", 1), w(h("select", { "onUpdate:modelValue": i[21] ||= (e) => An.value = e }, [
					h("option", Ct, x(S(T)("None")), 1),
					h("option", wt, x(S(T)("Fade")), 1),
					h("option", Tt, x(S(T)("Push")), 1),
					h("option", Et, x(S(T)("Wipe")), 1)
				], 512), [[Ae, An.value]])]), h("p", null, [h("label", null, [g(x(S(T)("Advance after (seconds, 0 for manual)")) + " ", 1), w(h("input", {
					"onUpdate:modelValue": i[22] ||= (e) => Q.value = e,
					type: "number",
					min: "0",
					max: "86400",
					step: "0.1"
				}, null, 512), [[
					je,
					Q.value,
					void 0,
					{ number: !0 }
				]])])])]),
				_: 1
			}, 8, ["title"])) : p("", !0),
			z.value === "bg" ? (v(), f(S(e), {
				key: 8,
				title: S(T)("Slide Background"),
				width: 300,
				onClose: i[28] ||= (e) => z.value = ""
			}, {
				foot: C(() => [h("button", {
					class: "btn primary",
					onClick: On
				}, x(S(T)("Apply")), 1), h("button", {
					class: "btn",
					onClick: i[27] ||= (e) => z.value = ""
				}, x(S(T)("Cancel")), 1)]),
				default: C(() => [
					h("div", Dt, [h("label", null, x(S(T)("Color")), 1), w(h("input", {
						"onUpdate:modelValue": i[25] ||= (e) => Pt.value = e,
						type: "color"
					}, null, 512), [[je, Pt.value]])]),
					Tn.value ? (v(), m("label", Ot, [w(h("input", {
						"onUpdate:modelValue": i[26] ||= (e) => En.value = e,
						type: "checkbox"
					}, null, 512), [[ke, En.value]]), g(" " + x(S(T)("Replace the slide master background")), 1)])) : p("", !0),
					En.value ? (v(), m("p", kt, x(S(T)("Applies to all slides inheriting this background. Slide and layout overrides take priority.")), 1)) : p("", !0)
				]),
				_: 1
			}, 8, ["title"])) : p("", !0),
			z.value === "about" ? (v(), f(S(e), {
				key: 9,
				title: S(T)("About VPptx"),
				width: 360,
				onClose: i[30] ||= (e) => z.value = ""
			}, {
				foot: C(() => [h("button", {
					class: "btn primary",
					onClick: i[29] ||= (e) => z.value = ""
				}, x(S(T)("OK")), 1)]),
				default: C(() => [h("div", At, [i[34] ||= h("div", { class: "about-head" }, [h("span", { class: "about-name" }, "VPptx")], -1), h("p", null, x(S(T)("A Vue 3 presentation editor that opens and saves PowerPoint files.")), 1)])]),
				_: 1
			}, 8, ["title"])) : p("", !0),
			z.value === "online-open" ? (v(), f(S(n), {
				key: 10,
				mode: "open",
				onClose: i[31] ||= (e) => z.value = "",
				onSubmit: ur
			})) : p("", !0),
			z.value === "online-save" ? (v(), f(S(n), {
				key: 11,
				mode: "save",
				"file-name": jt.value + ".pptx",
				onClose: i[32] ||= (e) => z.value = "",
				onSubmit: ur
			}, null, 8, ["file-name"])) : p("", !0),
			F.value ? (v(), f(S(s), {
				key: 12,
				label: F.value
			}, null, 8, ["label"])) : p("", !0),
			Nt.value ? (v(), f(S(le), {
				key: 13,
				message: Nt.value,
				onDone: i[33] ||= (e) => Nt.value = ""
			}, null, 8, ["message"])) : p("", !0)
		], 40, He));
	}
}), [["__scopeId", "data-v-57e76196"]]), P = { install(e) {
	e.component("VPptx", N);
} };
export { N as VPptx, P as default };
