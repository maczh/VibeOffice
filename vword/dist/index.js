import { A as e, B as t, D as n, E as r, F as i, I as a, L as o, M as s, N as ee, O as te, P as ne, R as re, S as c, T as l, V as ie, _ as ae, a as oe, c as se, d as ce, f as le, g as ue, i as de, j as fe, k as pe, l as me, n as he, o as ge, p as _e, r as ve, t as u, u as ye, v as be, w as xe, x as Se, z as Ce } from "./layout-D566ni2d.js";
import { Fragment as d, computed as f, createBlock as p, createCommentVNode as m, createElementBlock as h, createElementVNode as g, createTextVNode as we, createVNode as Te, defineComponent as _, nextTick as Ee, normalizeClass as De, normalizeStyle as v, onMounted as Oe, openBlock as y, ref as b, renderList as ke, toDisplayString as x, unref as S, vModelText as C, watch as Ae, withCtx as w, withDirectives as T, withKeys as je } from "vue";
// ../voffice-shared/src/i18n/index.ts
var Me = null;
function E(e, ...t) {
	let n = e.includes("|") ? e.split("|")[0] : e, r = Me?.[e] ?? Me?.[n] ?? n;
	return t.length && (r = r.replace(/\{(\d+)\}/g, (e, n) => t[+n] == null ? e : String(t[+n]))), r;
}
// ../voffice-shared/src/ui/files.ts
function Ne(e, t = !1) {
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
function Pe(e, t) {
	let n = URL.createObjectURL(e), r = document.createElement("a");
	r.href = n, r.download = t, document.body.appendChild(r), r.click(), r.remove(), setTimeout(() => URL.revokeObjectURL(n), 1e4);
}
// src/VWord.vue?vue&type=script&setup=true&lang.ts
var Fe = ["data-look", "data-layout"], Ie = { class: "menurow" }, Le = { class: "toolbars" }, Re = { class: "tb-row" }, ze = { class: "tb-row" }, Be = { class: "main" }, Ve = { class: "center" }, He = { class: "work" }, Ue = ["contenteditable", "innerHTML"], We = ["contenteditable", "innerHTML"], Ge = { class: "font-colors" }, Ke = [
	"title",
	"aria-label",
	"onClick"
], qe = { class: "custom-color" }, Je = ["aria-label"], Ye = { style: { "overflow-wrap": "anywhere" } }, Xe = ["aria-label"], Ze = ["disabled"], Qe = { style: {
	"max-height": "55vh",
	overflow: "auto",
	"overflow-wrap": "anywhere"
} }, $e = { key: 0 }, et = { style: { "white-space": "pre-wrap" } }, tt = ["onClick"], nt = ["onClick"], rt = ["readonly"], it = ["readonly"], at = { key: 0 }, ot = { class: "field wide" }, st = { class: "field wide" }, ct = { class: "field" }, lt = { class: "field" }, ut = { class: "field wide" }, dt = { class: "field wide" }, ft = { class: "sym-grid" }, pt = ["onClick"], mt = { class: "about" }, ht = { class: "about-marks" }, D = 96 / 1440, gt = /*#__PURE__*/ ((e, t) => {
	let n = e.__vccOpts || e;
	for (let [e, r] of t) n[e] = r;
	return n;
})(/* @__PURE__ */ _({
	__name: "VWord",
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
	setup(_, { expose: Me, emit: gt }) {
		let O = _, k = gt, { look: _t, layout: vt } = Ce(O.look);
		Ae(() => O.look, (e) => {
			e && (_t.value = e);
		});
		let A = b(null), yt = b(null), bt = b(null), j = b(xe()), xt = b([[]]), M = b("print"), N = b(100), P = b(O.fileName || "Document"), St = b(!1), F = b(""), I = b(""), L = b(0), Ct = null, wt = "word/document.xml", R = null, Tt = !1, z = [], Et = [], Dt = 0, Ot = f(() => Math.round(j.value.section.pageW * D)), kt = f(() => Math.round(j.value.section.pageH * D)), B = f(() => Ot.value - (j.value.section.margins.left + j.value.section.margins.right) * D), At = b(null), jt = b(0), Mt = f(() => j.value.section.differentFirst ? Math.max(1, kt.value - (j.value.section.margins.top + j.value.section.margins.bottom) * D) : Nt.value), Nt = f(() => {
			let e = j.value.section, t = e.footer ? (e.footerDistance ?? 720) * D + jt.value : 0;
			return Math.max(1, kt.value - e.margins.top * D - Math.max(e.margins.bottom * D, t));
		}), Pt = f(() => (L.value, e(j.value)));
		function V(e) {
			I.value = e, setTimeout(() => {
				I.value === e && (I.value = "");
			}, 5e3);
		}
		function H(e) {
			St.value !== e && (St.value = e, k("change", e));
		}
		async function U(e) {
			At.value && (At.value.style.width = B.value + "px", At.value.textContent = j.value.section.footer || "", jt.value = At.value.getBoundingClientRect().height), M.value === "print" && bt.value ? xt.value = he(j.value, B.value, Nt.value, bt.value, Mt.value) : xt.value = [j.value.blocks], await Ee();
			let t = A.value?.querySelectorAll(".pg-body, .flow-body") || [];
			if (t.forEach((e) => ve(e, j.value)), e) {
				let n = Array.from(t).find((t) => Array.from(t.children).some((t) => t.getAttribute("data-id") === e.id));
				n && de(n, e);
			}
		}
		function Ft(e) {
			return e.map((e) => oe(e, j.value)).join("");
		}
		function It() {
			let e = Array.from(A.value?.querySelectorAll(".pg-body, .flow-body") || []), t = [], n = new Map(j.value.blocks.map((e) => [e.id, e]));
			for (let r of e) for (let e of Array.from(r.children)) {
				let r = e;
				if (!r.hasAttribute?.("data-id") && r.tagName !== "TABLE" && !r.classList.contains("p")) continue;
				let i = r.getAttribute("data-id") || void 0, a = i ? n.get(i) : void 0;
				a && c(a) && a.runs.some((e) => e.review?.localId != null) ? t.push(a) : t.push(ge(r, j.value, a));
			}
			t.length && (j.value.blocks = t), H(!0), L.value++;
		}
		function W(e = !1) {
			let t = Date.now();
			!e && t - Dt < 600 || (Dt = t, z.push(ue(j.value)), z.length > 60 && z.shift(), Et.length = 0);
		}
		let G = b(!1);
		function Lt() {
			O.readonly || (G.value = !G.value, Dt = 0, V(G.value ? E("Tracking text changes in simple body paragraphs.") : E("Text tracking off.")));
		}
		function Rt(e) {
			let t = window.getSelection(), n = e.currentTarget;
			if (!t?.rangeCount) return;
			let r = t.getRangeAt(0);
			!$ || e.isComposing || r.collapsed && $.caret.isPointInRange(r.startContainer, r.startOffset) && e.inputType.startsWith("insert") || ($ = null);
			let i = (e) => (e instanceof Element ? e : e.parentElement)?.closest(".p"), a = i(r.startContainer), o = j.value.blocks.find((e) => e.id === a?.getAttribute("data-id"));
			if (!G.value) {
				if (!Q.value.some((e) => e.change.localId != null || e.index === -1)) return;
				if (o && c(o) && !o.runs.some((e) => e.review?.localId != null) && a === i(r.endContainer)) {
					let t = u(n)?.offset ?? 0;
					if (!r.collapsed || !e.inputType.startsWith("delete") || t > 0 && t < l(o).length) return;
				}
			}
			if (G.value && r.collapsed && a?.parentElement === n && o && c(o)) {
				let t = u(n)?.offset, r = j.value.blocks.indexOf(o), i = e.inputType === "deleteContentBackward" && t === 0, a = e.inputType === "insertParagraph";
				if (t != null && (a || i || e.inputType === "deleteContentForward" && t === l(o).length)) {
					e.preventDefault();
					let n = ue(j.value), o = n.blocks[i ? r - 1 : r], s = o && c(o) && ye(n, o, i ? l(o).length : t, a ? "ins" : "del", On.value.trim() || "VWord");
					if (!s) {
						V(E("This paragraph break cannot be tracked."));
						return;
					}
					W(!0), j.value = n, H(!0), L.value++, U(s);
					return;
				}
			}
			if (G.value && a?.parentElement === n && a === i(r.endContainer) && o && c(o) && le(o) && [
				"insertText",
				"insertCompositionText",
				"insertReplacementText",
				"deleteContentBackward",
				"deleteContentForward",
				"deleteByCut"
			].includes(e.inputType)) {
				let t = u(n)?.offset ?? 0;
				if (!r.collapsed || !(e.inputType === "deleteContentBackward" && !t || e.inputType === "deleteContentForward" && t === l(o).length)) return;
			}
			e.preventDefault(), V(G.value ? E("Track text and simple paragraph breaks in body paragraphs.") : E("Review pending changes or turn tracking on to edit this paragraph."));
		}
		function zt(e) {
			if (!G.value && e.type === "compositionend" && !$) return;
			if (G.value) {
				if (e.isComposing) return;
				let t = e.currentTarget, n = u(t), r = j.value.blocks.find((e) => e.id === n?.id), i = Array.from(t.children).find((e) => e.getAttribute("data-id") === n?.id);
				if (!r || !c(r) || !i || !le(r)) return;
				W(), ce(j.value, r, i.textContent ?? "", On.value.trim() || "VWord", n?.offset), H(!0), L.value++, U(n);
				return;
			}
			W();
			let t = e.currentTarget;
			if ($ && !e.isComposing) {
				let n = window.getSelection(), r = n?.focusNode, i = e.data;
				if (i && n?.isCollapsed && r instanceof Text && t.contains(r) && n.focusOffset >= i.length) {
					let e = document.createRange();
					if (e.setStart(r, n.focusOffset - i.length), e.setEnd(r, n.focusOffset), e.toString() === i) {
						let t = document.createElement("span");
						Object.assign(t.style, $.style), e.surroundContents(t), n.collapse(t.firstChild, i.length);
					}
				}
				$ = null;
			}
			It();
			let n = t.lastElementChild;
			M.value === "print" && n && n.getBoundingClientRect().bottom > t.getBoundingClientRect().bottom && U(u(t));
		}
		function Bt() {
			let e = z.pop();
			e && (Et.push(ue(j.value)), j.value = e, U(), H(!0));
		}
		function Vt() {
			let e = Et.pop();
			e && (z.push(ue(j.value)), j.value = e, U(), H(!0));
		}
		function Ht() {
			let e = window.getSelection()?.anchorNode || null;
			for (; e && e !== A.value;) {
				if (e.nodeType === 1 && (e.classList.contains("pg-body") || e.classList.contains("flow-body"))) return e;
				e = e.parentNode;
			}
			return A.value?.querySelector(".pg-body, .flow-body") || null;
		}
		function K(e, t) {
			O.readonly || (Ht()?.focus(), W(!0), document.execCommand(e, !1, t), It());
		}
		let Ut = [
			"#000000",
			"#444444",
			"#808080",
			"#AAAAAA",
			"#D9D9D9",
			"#FFFFFF",
			"#C00000",
			"#FF0000",
			"#FFC000",
			"#FFFF00",
			"#92D050",
			"#00B050",
			"#008080",
			"#00B0F0",
			"#0070C0",
			"#002060",
			"#7030A0",
			"#FF00FF"
		], Wt = b("#c00000"), q = b(null), Gt = b(), Kt = null;
		function qt() {
			let e = window.getSelection(), t = e?.rangeCount ? e.getRangeAt(0) : null, n = Ht();
			t && n && A.value?.contains(n) && n.contains(t.commonAncestorContainer) && (Kt = t.cloneRange());
		}
		function Jt() {
			let e = Kt;
			Kt = null;
			let t = window.getSelection();
			if (!t) return;
			let n = e?.startContainer, r = n ? (n instanceof Element ? n : n.parentElement)?.closest(".pg-body, .flow-body") : A.value?.querySelector(".pg-body, .flow-body");
			if (r && A.value?.contains(r) && (!e || r.contains(e.commonAncestorContainer))) return r.focus({ preventScroll: !0 }), e && (t.removeAllRanges(), t.addRange(e)), r;
		}
		function Yt() {
			O.readonly || (qt(), Gt.value = document.activeElement?.closest(".tb-btn")?.getBoundingClientRect(), q.value = Wt.value);
		}
		function Xt(e) {
			if (q.value = null, !Jt() || !e || O.readonly) return;
			Wt.value = e;
			let t = document.queryCommandState("styleWithCSS");
			t || document.execCommand("styleWithCSS", !1, "true");
			try {
				K("foreColor", e);
			} finally {
				t || document.execCommand("styleWithCSS", !1, "false");
			}
		}
		function Zt(e) {
			W(!0);
			let t = u(Ht() || A.value), n = t ? j.value.blocks.findIndex((e) => e.id === t.id) : j.value.blocks.length - 1;
			j.value.blocks.splice(n + 1, 0, e), H(!0), U({
				id: e.id,
				offset: 0
			});
		}
		function Qt(e) {
			K("insertText", e);
		}
		async function $t(e, t) {
			let n = await _e(e);
			j.value = n.doc, Ct = n.pkg, wt = n.part, G.value = !1, P.value = t.replace(/\.(docx|docm|dotx|dotm)$/i, ""), z.length = 0, Et.length = 0, H(!1), await U(), k("ready");
		}
		async function J(e, n) {
			F.value = "Opening…";
			try {
				if (R = null, Tt = !1, typeof e == "string") {
					let r = await t({
						kind: "http",
						url: e
					});
					await $t(new Uint8Array(await r.blob.arrayBuffer()), n || r.name);
				} else if (e instanceof Blob) {
					let t = n || (e instanceof File ? e.name : "Document.docx");
					await $t(new Uint8Array(await e.arrayBuffer()), t);
				} else {
					let r = await t(e);
					R = e, Tt = e.kind === "webdav" || e.kind === "s3" || e.kind === "presigned" && !!e.putUrl, await $t(new Uint8Array(await r.blob.arrayBuffer()), n || r.name);
				}
			} catch (e) {
				k("error", e), V(e.message);
			} finally {
				F.value = "";
			}
		}
		function en() {
			j.value = xe(), Ct = null, wt = "word/document.xml", G.value = !1, R = null, Tt = !1, P.value = "Document", z.length = 0, Et.length = 0, H(!1), U(), k("ready");
		}
		async function tn() {
			return se(j.value, {
				pkg: Ct || void 0,
				part: wt,
				format: j.value.format
			});
		}
		async function nn() {
			F.value = "Saving…";
			try {
				let e = await tn(), t = P.value + "." + (j.value.format || "docx");
				R && Tt ? (await ie(R, e, t), H(!1), V("Saved to " + (R.kind === "s3" ? R.bucket : "the online location") + ".")) : (k("save", e, t), H(!1));
			} catch (e) {
				k("error", e), V(e.message);
			} finally {
				F.value = "";
			}
		}
		async function rn(e) {
			let t = await tn();
			return Pe(t, (e || P.value) + "." + (j.value.format || "docx")), H(!1), t;
		}
		async function an(e, t) {
			F.value = "Saving…";
			try {
				let n = await tn();
				await ie(e, n, (t || P.value) + "." + (j.value.format || "docx")), H(!1), V("Saved.");
			} catch (e) {
				k("error", e), V(e.message);
			} finally {
				F.value = "";
			}
		}
		let Y = b(""), on = b(""), sn = b("");
		function cn() {
			on.value = j.value.section.header || "", sn.value = j.value.section.footer || "", Y.value = "margins";
		}
		function ln() {
			if (O.readonly) return;
			let e = j.value.section;
			W(!0), !e.headerLocked && on.value !== (e.header || "") && (e.header = on.value), !e.footerLocked && sn.value !== (e.footer || "") && (e.footer = sn.value), H(!0), Y.value = "", U();
		}
		let X = b(""), un = b(""), dn = b(3), fn = b(3), pn = b("https://"), mn = b(""), hn = "©®™°±×÷€£¥§¶†‡•…‰′″‹›«»←↑→↓↔∞≈≠≤≥√∑∏∫αβγδεπΩ∆".split("");
		function gn() {
			X.value && (window.find(X.value, !1, !1, !0, !1, !0, !1) || V("No more matches for “" + X.value + "”."));
		}
		function _n() {
			let e = window.getSelection();
			e && e.toString() === X.value && K("insertText", un.value), gn();
		}
		function vn() {
			if (!X.value) return;
			if (G.value || Q.value.some((e) => e.change.localId != null)) {
				V(E("Finish reviewing tracked edits before replacing all."));
				return;
			}
			W(!0);
			let e = 0;
			for (let t of j.value.blocks) if (c(t)) for (let n of t.runs) n.text && n.text.includes(X.value) && (n.text = n.text.split(X.value).join(un.value), e++);
			H(!0), U(), V(`Replaced ${e} occurrence(s).`);
		}
		function yn() {
			let e = Array.from({ length: fn.value }, () => Math.round(B.value / fn.value)), t = Array.from({ length: dn.value }, () => Array.from({ length: fn.value }, () => ({
				paras: [Se()],
				width: e[0]
			})));
			Zt({
				kind: "tbl",
				id: pe("t"),
				rows: t,
				widths: e
			}), Y.value = "";
		}
		function bn() {
			mn.value ? Zt({
				...Se(),
				runs: [{
					text: mn.value,
					hyperlink: {
						rId: "",
						url: pn.value
					},
					rPr: {
						color: "#0563c1",
						underline: !0
					}
				}]
			}) : K("createLink", pn.value), Y.value = "";
		}
		async function xn() {
			let e = await Ne("image/*");
			if (!e[0]) return;
			let t = await new Promise((t) => {
				let n = new FileReader();
				n.onload = () => t(n.result), n.readAsDataURL(e[0]);
			}), n = new Image();
			await new Promise((e) => {
				n.onload = e, n.src = t;
			});
			let r = Math.min(n.width, B.value), i = Math.round(n.height * (r / n.width));
			Zt({
				...Se(),
				runs: [{ image: {
					url: t,
					part: "",
					rId: "",
					w: r,
					h: i
				} }]
			});
		}
		function Sn() {
			Zt({
				...Se(),
				pPr: { pageBreakBefore: !0 }
			});
		}
		let Cn = {
			label: E("File"),
			items: [
				{
					label: E("New"),
					icon: "new",
					key: "Ctrl+N",
					run: () => en()
				},
				{
					label: E("Open…"),
					icon: "open",
					key: "Ctrl+O",
					run: async () => {
						let e = await Ne(".docx,.docm,.dotx,.dotm");
						e[0] && J(e[0]);
					}
				},
				{
					label: E("Open from Online…"),
					icon: "open",
					run: () => {
						Y.value = "online-open";
					}
				},
				{ sep: !0 },
				{
					label: E("Save"),
					icon: "save",
					key: "Ctrl+S",
					run: () => nn()
				},
				{
					label: E("Save As…"),
					icon: "save",
					run: () => rn()
				},
				{
					label: E("Save to Online…"),
					icon: "save",
					run: () => {
						Y.value = "online-save";
					}
				},
				{ sep: !0 },
				{
					label: E("Print…"),
					icon: "print",
					key: "Ctrl+P",
					run: () => window.print()
				}
			]
		}, wn = {
			label: E("Edit"),
			items: [
				{
					label: E("Undo"),
					icon: "undo",
					key: "Ctrl+Z",
					run: Bt
				},
				{
					label: E("Redo"),
					icon: "redo",
					key: "Ctrl+Y",
					run: Vt
				},
				{ sep: !0 },
				{
					label: E("Cut"),
					icon: "cut",
					key: "Ctrl+X",
					run: () => K("cut")
				},
				{
					label: E("Copy"),
					icon: "copy",
					key: "Ctrl+C",
					run: () => K("copy")
				},
				{
					label: E("Paste"),
					icon: "paste",
					key: "Ctrl+V",
					run: () => K("paste")
				},
				{ sep: !0 },
				{
					label: E("Find…"),
					icon: "find",
					key: "Ctrl+F",
					run: () => {
						Y.value = "find";
					}
				},
				{
					label: E("Replace…"),
					icon: "replace",
					run: () => {
						Y.value = "find";
					}
				},
				{
					label: E("Select All"),
					key: "Ctrl+A",
					run: () => K("selectAll")
				}
			]
		}, Tn = {
			label: E("View"),
			items: [
				{
					label: E("Print Layout"),
					icon: "preview",
					checked: M.value === "print",
					radio: !0,
					run: () => {
						M.value = "print", U();
					}
				},
				{
					label: E("Web Layout"),
					icon: "normalView",
					checked: M.value === "web",
					radio: !0,
					run: () => {
						M.value = "web", U();
					}
				},
				{ sep: !0 },
				{
					label: E("Zoom In"),
					icon: "zoom",
					run: () => {
						N.value = Math.min(200, N.value + 10);
					}
				},
				{
					label: E("Zoom Out"),
					icon: "zoom",
					run: () => {
						N.value = Math.max(50, N.value - 10);
					}
				}
			]
		}, En = {
			label: E("Insert"),
			items: [
				{
					label: E("Paragraph Comment…"),
					icon: "comment",
					run: kn
				},
				{
					label: E("Header and Footer…"),
					run: cn
				},
				{
					label: E("Page Break"),
					icon: "new",
					run: Sn
				},
				{
					label: E("Table…"),
					icon: "table",
					run: () => {
						Y.value = "table";
					}
				},
				{
					label: E("Picture…"),
					icon: "picture",
					run: xn
				},
				{
					label: E("Hyperlink…"),
					icon: "hyperlink",
					key: "Ctrl+K",
					run: () => {
						Y.value = "link";
					}
				},
				{
					label: E("Symbol…"),
					icon: "symbol",
					run: () => {
						Y.value = "symbol";
					}
				},
				{
					label: E("Date and Time"),
					icon: "date",
					run: () => Qt((/* @__PURE__ */ new Date()).toLocaleDateString())
				}
			]
		}, Dn = {
			label: E("Format"),
			items: [
				{
					label: E("Bold"),
					icon: "bold",
					key: "Ctrl+B",
					run: () => K("bold")
				},
				{
					label: E("Italic"),
					icon: "italic",
					key: "Ctrl+I",
					run: () => K("italic")
				},
				{
					label: E("Underline"),
					icon: "underline",
					key: "Ctrl+U",
					run: () => K("underline")
				},
				{ sep: !0 },
				{
					label: E("Align Left"),
					icon: "alignLeft",
					run: () => K("justifyLeft")
				},
				{
					label: E("Center"),
					icon: "alignCenter",
					run: () => K("justifyCenter")
				},
				{
					label: E("Align Right"),
					icon: "alignRight",
					run: () => K("justifyRight")
				},
				{
					label: E("Justify"),
					icon: "justify",
					run: () => K("justifyFull")
				},
				{ sep: !0 },
				{
					label: E("Bullets"),
					icon: "bullets",
					run: () => K("insertUnorderedList")
				},
				{
					label: E("Numbering"),
					icon: "numbering",
					run: () => K("insertOrderedList")
				},
				{
					label: E("Increase Indent"),
					icon: "incIndent",
					run: () => K("indent")
				},
				{
					label: E("Decrease Indent"),
					icon: "decIndent",
					run: () => K("outdent")
				}
			]
		}, Z = b(null), On = b("VWord");
		function kn() {
			if (O.readonly) return;
			let e = u(Ht() || A.value), t = j.value.blocks.find((t) => t.id === e?.id);
			if (!t || !c(t) || t.raw || !l(t).trim()) {
				V(E("Click in a body paragraph with text first."));
				return;
			}
			let n = window.getSelection(), r = n?.rangeCount ? n.getRangeAt(0) : null, i;
			if (r && !r.collapsed && e) {
				let n = r.endContainer, a = (n instanceof Element ? n : n.parentElement)?.closest(".p");
				if (!a?.dataset.id || !A.value?.contains(a)) {
					V(E("Select ordinary body text."));
					return;
				}
				let o = r.cloneRange();
				o.selectNodeContents(a), o.setEnd(n, r.endOffset), i = {
					start: e.offset,
					end: o.toString().length,
					endId: a.dataset.id
				};
				let s = be(j.value, t, i);
				if (!s || !r.toString().startsWith(l(t).slice(i.start, s === t ? i.end : void 0)) || !r.toString().endsWith(l(s).slice(s === t ? i.start : 0, i.end))) {
					V(E("Select ordinary body text."));
					return;
				}
			}
			Z.value = {
				id: t.id,
				text: "",
				selection: i,
				preview: (i ? r.toString() : l(t)).slice(0, 100)
			};
		}
		function An() {
			let e = Z.value;
			!O.readonly && e && (W(!0), ae(j.value, e.id, On.value, e.text, e.selection) ? (Z.value = null, H(!0), L.value++, U({
				id: e.id,
				offset: 0
			})) : z.pop());
		}
		let jn = b(!1), Q = f(() => te(j.value));
		function Mn(e, t) {
			!O.readonly && Q.value[e]?.change.replacement && (W(!0), r(j.value, e, t), H(!0), L.value++, U());
		}
		function Nn(e) {
			!O.readonly && Q.value.some((e) => e.change.replacement) && (W(!0), n(j.value, e), H(!0), L.value++, U());
		}
		function Pn() {
			if (O.readonly || !bt.value) return;
			let e = ue(j.value), t = he(e, B.value, Nt.value, bt.value, Mt.value), n = me(t, P.value + "." + (e.format || "docx"));
			n ? (W(!0), j.value = e, H(!0), L.value++, U(), V(E("Fields updated") + ": " + n)) : V(E("No supported fields needed updating."));
		}
		let Fn = {
			label: E("Tools"),
			items: [
				{
					label: E("Update Fields"),
					key: "F9",
					run: Pn
				},
				{
					label: E("Track Text Changes"),
					key: "Ctrl+Shift+E",
					run: Lt
				},
				{
					label: E("Comments and Changes…"),
					icon: "comment",
					run: () => {
						jn.value = !0;
					}
				},
				{
					label: E("Word Count"),
					icon: "properties",
					run: () => V(`${Pt.value} words`)
				},
				{
					label: E("About VWord"),
					icon: "help",
					run: () => {
						Y.value = "about";
					}
				}
			]
		}, In = {
			label: E("Help"),
			items: [{
				label: E("About VWord"),
				icon: "help",
				run: () => {
					Y.value = "about";
				}
			}]
		}, Ln = f(() => [
			Cn,
			wn,
			Tn,
			En,
			Dn,
			Fn,
			In
		]), Rn = [
			"Calibri",
			"Arial",
			"Times New Roman",
			"Courier New",
			"Georgia",
			"Verdana",
			"Tahoma",
			"Cambria",
			"Consolas"
		], zn = [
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
			32,
			36,
			48,
			72
		], Bn = b("Calibri"), Vn = b(11), Hn = f(() => [
			{
				kind: "button",
				id: "new",
				icon: "new",
				tip: E("New"),
				run: () => en()
			},
			{
				kind: "button",
				id: "open",
				icon: "open",
				tip: E("Open"),
				run: async () => {
					let e = await Ne(".docx,.docm,.dotx,.dotm");
					e[0] && J(e[0]);
				}
			},
			{
				kind: "button",
				id: "save",
				icon: "save",
				tip: E("Save"),
				run: () => nn()
			},
			{
				kind: "button",
				id: "print",
				icon: "print",
				tip: E("Print"),
				run: () => window.print()
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "cut",
				icon: "cut",
				tip: E("Cut"),
				run: () => K("cut")
			},
			{
				kind: "button",
				id: "copy",
				icon: "copy",
				tip: E("Copy"),
				run: () => K("copy")
			},
			{
				kind: "button",
				id: "paste",
				icon: "paste",
				tip: E("Paste"),
				run: () => K("paste")
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "undo",
				icon: "undo",
				tip: E("Undo"),
				run: Bt
			},
			{
				kind: "button",
				id: "redo",
				icon: "redo",
				tip: E("Redo"),
				run: Vt
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "find",
				icon: "find",
				tip: E("Find"),
				run: () => {
					Y.value = "find";
				}
			}
		]), Un = f(() => [
			{
				kind: "combo",
				id: "font",
				value: Bn.value,
				width: 130,
				editable: !0,
				disabled: O.readonly,
				fontList: !0,
				items: Rn.map((e) => ({ label: e })),
				onChange: (e) => Wn("fontFamily", e)
			},
			{
				kind: "combo",
				id: "size",
				value: String(Vn.value),
				width: 48,
				editable: !0,
				disabled: O.readonly,
				items: zn.map((e) => ({ label: String(e) })),
				onChange: (e) => Wn("fontSize", e)
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "bold",
				icon: "bold",
				tip: E("Bold"),
				run: () => K("bold")
			},
			{
				kind: "button",
				id: "italic",
				icon: "italic",
				tip: E("Italic"),
				run: () => K("italic")
			},
			{
				kind: "button",
				id: "underline",
				icon: "underline",
				tip: E("Underline"),
				run: () => K("underline")
			},
			{
				kind: "button",
				id: "color",
				icon: "fontColor",
				tip: E("Font Color"),
				disabled: O.readonly,
				run: Yt
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "left",
				icon: "alignLeft",
				tip: E("Align Left"),
				run: () => K("justifyLeft")
			},
			{
				kind: "button",
				id: "center",
				icon: "alignCenter",
				tip: E("Center"),
				run: () => K("justifyCenter")
			},
			{
				kind: "button",
				id: "right",
				icon: "alignRight",
				tip: E("Align Right"),
				run: () => K("justifyRight")
			},
			{
				kind: "button",
				id: "justify",
				icon: "justify",
				tip: E("Justify"),
				run: () => K("justifyFull")
			},
			{ kind: "sep" },
			{
				kind: "button",
				id: "bullets",
				icon: "bullets",
				tip: E("Bullets"),
				run: () => K("insertUnorderedList")
			},
			{
				kind: "button",
				id: "numbering",
				icon: "numbering",
				tip: E("Numbering"),
				run: () => K("insertOrderedList")
			},
			{
				kind: "button",
				id: "decindent",
				icon: "decIndent",
				tip: E("Decrease Indent"),
				run: () => K("outdent")
			},
			{
				kind: "button",
				id: "incindent",
				icon: "incIndent",
				tip: E("Increase Indent"),
				run: () => K("indent")
			}
		]), $ = null;
		function Wn(e, t) {
			if (O.readonly || G.value) return;
			let n = Jt(), r = window.getSelection();
			if (!n || !r?.rangeCount) return;
			let i = r.getRangeAt(0);
			if (!n.contains(i.commonAncestorContainer)) return;
			let a = {};
			if (e === "fontSize") {
				let e = Number(t);
				if (!(e >= 1 && e <= 1638 && Number.isInteger(e * 2))) return;
				Vn.value = e, a.fontSize = `${e}pt`;
			} else {
				let e = t.trim();
				if (!/^[\p{L}\p{N} ._-]+$/u.test(e)) return;
				Bn.value = e, a.fontFamily = e;
			}
			if (i.collapsed) {
				let e = $?.caret.isPointInRange(i.startContainer, i.startOffset) ? $.style : {};
				$ = {
					caret: i.cloneRange(),
					style: {
						...e,
						...a
					}
				};
				return;
			}
			$ = null;
			let o = i.commonAncestorContainer, s = document.createTreeWalker(o, NodeFilter.SHOW_TEXT), ee = [];
			for (let e = o.nodeType === Node.TEXT_NODE ? o : s.nextNode(); e; e = s.nextNode()) {
				if (!i.intersectsNode(e) || e.parentElement?.closest("[contenteditable=false]")) continue;
				let t = document.createRange();
				t.selectNodeContents(e), e === i.startContainer && t.setStart(e, i.startOffset), e === i.endContainer && t.setEnd(e, i.endOffset), t.collapsed || ee.push(t);
			}
			if (!ee.length) return;
			W(!0);
			let te = ee.map((e) => {
				let t = document.createElement("span");
				return Object.assign(t.style, a), e.surroundContents(t), t;
			});
			r.setBaseAndExtent(te[0].firstChild, 0, te[te.length - 1].firstChild, te[te.length - 1].textContent.length), It(), M.value === "print" && n.lastElementChild && n.lastElementChild.getBoundingClientRect().bottom > n.getBoundingClientRect().bottom && U(u(n));
		}
		let Gn = f(() => [
			{
				id: "home",
				label: E("Home"),
				groups: [
					{
						label: E("Clipboard"),
						items: Hn.value.slice(5, 11)
					},
					{
						label: E("Font"),
						items: Un.value.slice(0, 7)
					},
					{
						label: E("Paragraph"),
						items: Un.value.slice(8)
					}
				]
			},
			{
				id: "insert",
				label: E("Insert"),
				groups: [{
					label: E("Header & Footer"),
					items: [{
						kind: "button",
						id: "headerFooter",
						icon: "preview",
						label: E("Header and Footer"),
						run: cn
					}]
				}, {
					label: E("Insert"),
					items: [
						{
							kind: "button",
							id: "tbl",
							icon: "table",
							label: E("Table"),
							run: () => {
								Y.value = "table";
							}
						},
						{
							kind: "button",
							id: "pic",
							icon: "picture",
							label: E("Picture"),
							run: xn
						},
						{
							kind: "button",
							id: "lnk",
							icon: "hyperlink",
							label: E("Link"),
							run: () => {
								Y.value = "link";
							}
						},
						{
							kind: "button",
							id: "sym",
							icon: "symbol",
							label: E("Symbol"),
							run: () => {
								Y.value = "symbol";
							}
						},
						{
							kind: "button",
							id: "brk",
							icon: "new",
							label: E("Page Break"),
							run: Sn
						}
					]
				}]
			},
			{
				id: "review",
				label: E("Review"),
				groups: [{
					label: E("Review"),
					items: [
						{
							kind: "button",
							id: "fields",
							icon: "properties",
							label: E("Update Fields"),
							run: Pn
						},
						{
							kind: "button",
							id: "tracking",
							icon: "properties",
							label: E("Track Text Changes"),
							on: G.value,
							run: Lt
						},
						{
							kind: "button",
							id: "comment",
							icon: "comment",
							label: E("Paragraph Comment"),
							run: kn
						},
						{
							kind: "button",
							id: "reviewChanges",
							icon: "comment",
							label: E("Comments and Changes"),
							run: () => {
								jn.value = !0;
							}
						}
					]
				}]
			},
			{
				id: "view",
				label: E("View"),
				groups: [{
					label: E("Views"),
					items: [{
						kind: "button",
						id: "print",
						icon: "preview",
						label: E("Print Layout"),
						on: M.value === "print",
						run: () => {
							M.value = "print", U();
						}
					}, {
						kind: "button",
						id: "web",
						icon: "normalView",
						label: E("Web Layout"),
						on: M.value === "web",
						run: () => {
							M.value = "web", U();
						}
					}]
				}]
			}
		]), Kn = f(() => [
			...G.value ? [{
				text: E("Tracking"),
				act: !0,
				run: Lt
			}] : [],
			{
				text: `${Pt.value} words`,
				act: !0,
				run: () => V(`${Pt.value} words`)
			},
			{
				text: E(M.value === "print" ? "Print Layout" : "Web Layout"),
				grow: !0
			},
			{
				text: N.value + "%",
				act: !0,
				run: () => {
					N.value = N.value >= 200 ? 50 : N.value + 10;
				}
			}
		]);
		function qn(e) {
			if (e.target.closest(".dlg")) return;
			if (e.key === "F9" && !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey) {
				e.preventDefault(), Pn();
				return;
			}
			if (!(e.ctrlKey || e.metaKey)) return;
			let t = e.key.toLowerCase();
			if (t === "m" && e.altKey) {
				e.preventDefault(), kn();
				return;
			}
			if (t === "e" && e.shiftKey) {
				e.preventDefault(), Lt();
				return;
			}
			let n = {
				s: () => nn(),
				o: async () => {
					let e = await Ne(".docx,.docm,.dotx,.dotm");
					e[0] && J(e[0]);
				},
				n: () => en(),
				p: () => window.print(),
				z: () => e.shiftKey ? Vt() : Bt(),
				y: () => Vt(),
				b: () => K("bold"),
				i: () => K("italic"),
				u: () => K("underline"),
				f: () => {
					Y.value = "find";
				},
				k: () => {
					Y.value = "link";
				}
			};
			n[t] && (e.preventDefault(), n[t]());
		}
		function Jn(e) {
			Y.value === "online-open" ? (Y.value = "", J(e)) : (Y.value = "", an(e));
		}
		return Oe(async () => {
			O.src ? await J(O.src, O.fileName) : en(), A.value?.focus();
		}), Ae(() => O.src, (e) => {
			e && J(e, O.fileName);
		}), Me({
			open: J,
			newDocument: en,
			getBlob: tn,
			save: nn,
			saveAs: rn,
			saveTo: an,
			get name() {
				return P.value;
			},
			get dirty() {
				return St.value;
			}
		}), (e, t) => (y(), h("div", {
			ref_key: "root",
			ref: A,
			class: "vo-app",
			"data-look": S(_t),
			"data-layout": S(vt),
			tabindex: "0",
			onKeydown: qn
		}, [
			g("div", { class: De(["app", { readonly: _.readonly }]) }, [
				g("div", {
					class: "cmdbars",
					onMousedownCapture: qt
				}, [
					g("div", Ie, [Te(S(re), { menus: Ln.value }, null, 8, ["menus"])]),
					g("div", Le, [g("div", Re, [Te(S(o), { items: Hn.value }, null, 8, ["items"])]), g("div", ze, [Te(S(o), { items: Un.value }, null, 8, ["items"])])]),
					Te(S(s), {
						tabs: Gn.value,
						onFile: t[0] ||= (e) => Y.value = "online-open"
					}, null, 8, ["tabs"])
				], 32),
				g("div", Be, [g("div", Ve, [g("div", He, [g("div", {
					ref_key: "scroller",
					ref: yt,
					class: "scroller",
					tabindex: "-1"
				}, [g("div", {
					class: "sizer",
					style: v({ width: (M.value === "print" ? Ot.value * N.value / 100 + 48 : B.value + 48) + "px" })
				}, [M.value === "print" ? (y(), h("div", {
					key: 0,
					class: "pages",
					style: v({
						transform: `scale(${N.value / 100})`,
						transformOrigin: "top center"
					})
				}, [(y(!0), h(d, null, ke(xt.value, (e, t) => (y(), h("div", {
					key: t,
					class: "pg",
					style: v({
						width: Ot.value + "px",
						height: kt.value + "px"
					})
				}, [t || !j.value.section.differentFirst ? (y(), h(d, { key: 0 }, [g("div", {
					class: "page-margin page-header",
					style: v({
						left: j.value.section.margins.left * D + "px",
						right: j.value.section.margins.right * D + "px",
						top: (j.value.section.headerDistance ?? 720) * D + "px"
					}),
					onDblclick: cn
				}, x(j.value.section.header), 37), g("div", {
					class: "page-margin page-footer",
					style: v({
						left: j.value.section.margins.left * D + "px",
						right: j.value.section.margins.right * D + "px",
						bottom: (j.value.section.footerDistance ?? 720) * D + "px"
					}),
					onDblclick: cn
				}, x(j.value.section.footer), 37)], 64)) : m("", !0), g("div", {
					class: "pg-body",
					contenteditable: !_.readonly,
					spellcheck: "false",
					style: v({
						left: j.value.section.margins.left * D + "px",
						right: j.value.section.margins.right * D + "px",
						top: j.value.section.margins.top * D + "px",
						height: (t ? Nt.value : Mt.value) + "px"
					}),
					onBeforeinput: Rt,
					onCompositionend: zt,
					onInput: zt,
					innerHTML: Ft(e)
				}, null, 44, Ue)], 4))), 128))], 4)) : (y(), h("div", {
					key: 1,
					class: "flow",
					style: v({
						transform: `scale(${N.value / 100})`,
						transformOrigin: "top center"
					})
				}, [g("div", {
					class: "flow-body",
					contenteditable: !_.readonly,
					spellcheck: "false",
					style: v({ width: B.value + "px" }),
					onBeforeinput: Rt,
					onCompositionend: zt,
					onInput: zt,
					innerHTML: Ft(j.value.blocks)
				}, null, 44, We)], 4))], 4)], 512)])])]),
				Te(S(a), { cells: Kn.value }, null, 8, ["cells"])
			], 2),
			g("div", {
				ref_key: "measure",
				ref: bt,
				class: "measure",
				"aria-hidden": "true"
			}, null, 512),
			g("div", {
				ref_key: "footerProbe",
				ref: At,
				class: "measure page-margin",
				"aria-hidden": "true"
			}, null, 512),
			q.value === null ? m("", !0) : (y(), p(S(i), {
				key: 0,
				anchor: Gt.value,
				title: S(E)("Font Color"),
				width: 240,
				onClose: t[4] ||= (e) => Xt()
			}, {
				foot: w(() => [g("button", {
					class: "btn primary",
					onClick: t[2] ||= (e) => Xt(q.value)
				}, x(S(E)("OK")), 1), g("button", {
					class: "btn",
					onClick: t[3] ||= (e) => Xt()
				}, x(S(E)("Cancel")), 1)]),
				default: w(() => [g("div", Ge, [(y(), h(d, null, ke(Ut, (e) => g("button", {
					key: e,
					style: v({ backgroundColor: e }),
					title: e,
					"aria-label": e,
					onClick: (t) => Xt(e)
				}, null, 12, Ke)), 64))]), g("label", qe, [T(g("input", {
					type: "color",
					"onUpdate:modelValue": t[1] ||= (e) => q.value = e,
					"aria-label": S(E)("Font Color")
				}, null, 8, Je), [[C, q.value]]), we(x(q.value.toUpperCase()), 1)])]),
				_: 1
			}, 8, ["anchor", "title"])),
			Z.value ? (y(), p(S(i), {
				key: 1,
				title: Z.value.selection ? S(E)("Selection Comment") : S(E)("Paragraph Comment"),
				width: 420,
				onClose: t[8] ||= (e) => Z.value = null
			}, {
				foot: w(() => [g("button", {
					class: "btn primary",
					disabled: !Z.value.text.trim() || !On.value.trim(),
					onClick: An
				}, x(S(E)("OK")), 9, Ze), g("button", {
					class: "btn",
					onClick: t[7] ||= (e) => Z.value = null
				}, x(S(E)("Cancel")), 1)]),
				default: w(() => [
					g("p", Ye, x(Z.value.preview), 1),
					g("label", null, [we(x(S(E)("Author")) + " ", 1), T(g("input", {
						"onUpdate:modelValue": t[5] ||= (e) => On.value = e,
						maxlength: "255"
					}, null, 512), [[C, On.value]])]),
					T(g("textarea", {
						"onUpdate:modelValue": t[6] ||= (e) => Z.value.text = e,
						"aria-label": S(E)("Comment"),
						rows: "4",
						class: "margin-text"
					}, null, 8, Xe), [[C, Z.value.text]])
				]),
				_: 1
			}, 8, ["title"])) : m("", !0),
			jn.value ? (y(), p(S(i), {
				key: 2,
				title: S(E)("Comments and Changes"),
				width: 460,
				onClose: t[12] ||= (e) => jn.value = !1
			}, {
				foot: w(() => [!_.readonly && Q.value.some((e) => e.change.replacement) ? (y(), h(d, { key: 0 }, [g("button", {
					class: "btn",
					onClick: t[9] ||= (e) => Nn(!0)
				}, x(S(E)("Accept All Editable Changes")), 1), g("button", {
					class: "btn",
					onClick: t[10] ||= (e) => Nn(!1)
				}, x(S(E)("Reject All Editable Changes")), 1)], 64)) : m("", !0), g("button", {
					class: "btn primary",
					onClick: t[11] ||= (e) => jn.value = !1
				}, x(S(E)("Close")), 1)]),
				default: w(() => [g("div", Qe, [
					!j.value.comments?.length && !Q.value.length ? (y(), h("p", $e, x(S(E)("No comments or text changes.")), 1)) : m("", !0),
					(y(!0), h(d, null, ke(j.value.comments, (e) => (y(), h("article", { key: e.id }, [
						g("strong", null, "[" + x(e.id) + "] " + x(e.author), 1),
						we(" " + x(e.date), 1),
						g("p", et, x(e.text), 1)
					]))), 128)),
					(y(!0), h(d, null, ke(Q.value, ({ change: e }, t) => (y(), h("article", { key: t }, [
						g("strong", null, x(e.author), 1),
						we(" " + x(e.date) + " ", 1),
						g("p", null, x(e.kind === "ins" ? S(E)("Inserted") : S(E)("Deleted")) + ": " + x(e.text), 1),
						!_.readonly && e.replacement ? (y(), h(d, { key: 0 }, [g("button", {
							class: "btn",
							onClick: (e) => Mn(t, !0)
						}, x(S(E)("Accept")), 9, tt), g("button", {
							class: "btn",
							onClick: (e) => Mn(t, !1)
						}, x(S(E)("Reject")), 9, nt)], 64)) : m("", !0)
					]))), 128))
				])]),
				_: 1
			}, 8, ["title"])) : m("", !0),
			Y.value === "margins" ? (y(), p(S(i), {
				key: 3,
				title: S(E)("Header and Footer"),
				width: 440,
				onClose: t[16] ||= (e) => Y.value = ""
			}, {
				foot: w(() => [_.readonly ? m("", !0) : (y(), h("button", {
					key: 0,
					class: "btn primary",
					onClick: ln
				}, x(S(E)("OK")), 1)), g("button", {
					class: "btn",
					onClick: t[15] ||= (e) => Y.value = ""
				}, x(S(E)("Cancel")), 1)]),
				default: w(() => [
					g("label", null, [we(x(S(E)("Header")), 1), T(g("textarea", {
						class: "margin-text",
						rows: "2",
						"onUpdate:modelValue": t[13] ||= (e) => on.value = e,
						readonly: _.readonly || j.value.section.headerLocked
					}, null, 8, rt), [[C, on.value]])]),
					g("label", null, [we(x(S(E)("Footer")), 1), T(g("textarea", {
						class: "margin-text",
						rows: "2",
						"onUpdate:modelValue": t[14] ||= (e) => sn.value = e,
						readonly: _.readonly || j.value.section.footerLocked
					}, null, 8, it), [[C, sn.value]])]),
					j.value.section.headerLocked || j.value.section.footerLocked ? (y(), h("p", at, x(S(E)("Complex headers and footers are read-only.")), 1)) : m("", !0)
				]),
				_: 1
			}, 8, ["title"])) : m("", !0),
			Y.value === "find" ? (y(), p(S(i), {
				key: 4,
				title: S(E)("Find and Replace"),
				width: 420,
				onClose: t[20] ||= (e) => Y.value = ""
			}, {
				foot: w(() => [
					g("button", {
						class: "btn",
						onClick: gn
					}, x(S(E)("Find Next")), 1),
					g("button", {
						class: "btn",
						onClick: _n
					}, x(S(E)("Replace")), 1),
					g("button", {
						class: "btn",
						onClick: vn
					}, x(S(E)("Replace All")), 1),
					g("button", {
						class: "btn",
						onClick: t[19] ||= (e) => Y.value = ""
					}, x(S(E)("Close")), 1)
				]),
				default: w(() => [g("div", ot, [g("label", null, x(S(E)("Find what")), 1), T(g("input", {
					"onUpdate:modelValue": t[17] ||= (e) => X.value = e,
					type: "text",
					style: { flex: "1" },
					onKeydown: je(gn, ["enter"])
				}, null, 544), [[C, X.value]])]), g("div", st, [g("label", null, x(S(E)("Replace with")), 1), T(g("input", {
					"onUpdate:modelValue": t[18] ||= (e) => un.value = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[C, un.value]])])]),
				_: 1
			}, 8, ["title"])) : m("", !0),
			Y.value === "table" ? (y(), p(S(i), {
				key: 5,
				title: S(E)("Insert Table"),
				width: 300,
				onClose: t[24] ||= (e) => Y.value = ""
			}, {
				foot: w(() => [g("button", {
					class: "btn primary",
					onClick: yn
				}, x(S(E)("Insert")), 1), g("button", {
					class: "btn",
					onClick: t[23] ||= (e) => Y.value = ""
				}, x(S(E)("Cancel")), 1)]),
				default: w(() => [g("div", ct, [g("label", null, x(S(E)("Columns")), 1), T(g("input", {
					"onUpdate:modelValue": t[21] ||= (e) => fn.value = e,
					type: "number",
					min: "1",
					max: "12",
					style: { width: "70px" }
				}, null, 512), [[
					C,
					fn.value,
					void 0,
					{ number: !0 }
				]])]), g("div", lt, [g("label", null, x(S(E)("Rows")), 1), T(g("input", {
					"onUpdate:modelValue": t[22] ||= (e) => dn.value = e,
					type: "number",
					min: "1",
					max: "40",
					style: { width: "70px" }
				}, null, 512), [[
					C,
					dn.value,
					void 0,
					{ number: !0 }
				]])])]),
				_: 1
			}, 8, ["title"])) : m("", !0),
			Y.value === "link" ? (y(), p(S(i), {
				key: 6,
				title: S(E)("Insert Hyperlink"),
				width: 420,
				onClose: t[28] ||= (e) => Y.value = ""
			}, {
				foot: w(() => [g("button", {
					class: "btn primary",
					onClick: bn
				}, x(S(E)("Insert")), 1), g("button", {
					class: "btn",
					onClick: t[27] ||= (e) => Y.value = ""
				}, x(S(E)("Cancel")), 1)]),
				default: w(() => [g("div", ut, [g("label", null, x(S(E)("Address")), 1), T(g("input", {
					"onUpdate:modelValue": t[25] ||= (e) => pn.value = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[C, pn.value]])]), g("div", dt, [g("label", null, x(S(E)("Text (optional)")), 1), T(g("input", {
					"onUpdate:modelValue": t[26] ||= (e) => mn.value = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[C, mn.value]])])]),
				_: 1
			}, 8, ["title"])) : m("", !0),
			Y.value === "symbol" ? (y(), p(S(i), {
				key: 7,
				title: S(E)("Symbol"),
				width: 460,
				onClose: t[30] ||= (e) => Y.value = ""
			}, {
				foot: w(() => [g("button", {
					class: "btn",
					onClick: t[29] ||= (e) => Y.value = ""
				}, x(S(E)("Close")), 1)]),
				default: w(() => [g("div", ft, [(y(!0), h(d, null, ke(S(hn), (e) => (y(), h("button", {
					key: e,
					onClick: (t) => {
						Qt(e), Y.value = "";
					}
				}, x(e), 9, pt))), 128))])]),
				_: 1
			}, 8, ["title"])) : m("", !0),
			Y.value === "about" ? (y(), p(S(i), {
				key: 8,
				title: S(E)("About VWord"),
				width: 360,
				onClose: t[32] ||= (e) => Y.value = ""
			}, {
				foot: w(() => [g("button", {
					class: "btn primary",
					onClick: t[31] ||= (e) => Y.value = ""
				}, x(S(E)("OK")), 1)]),
				default: w(() => [g("div", mt, [
					t[36] ||= g("div", { class: "about-head" }, [g("span", { class: "about-name" }, "VWord")], -1),
					g("p", null, x(S(E)("A Vue 3 word processor that opens and saves Word documents.")), 1),
					g("p", ht, x(S(E)("Part of the VibeOffice Vue component suite.")), 1)
				])]),
				_: 1
			}, 8, ["title"])) : m("", !0),
			Y.value === "online-open" ? (y(), p(S(fe), {
				key: 9,
				mode: "open",
				onClose: t[33] ||= (e) => Y.value = "",
				onSubmit: Jn
			})) : m("", !0),
			Y.value === "online-save" ? (y(), p(S(fe), {
				key: 10,
				mode: "save",
				"file-name": P.value + ".docx",
				onClose: t[34] ||= (e) => Y.value = "",
				onSubmit: Jn
			}, null, 8, ["file-name"])) : m("", !0),
			F.value ? (y(), p(S(ee), {
				key: 11,
				label: F.value
			}, null, 8, ["label"])) : m("", !0),
			I.value ? (y(), p(S(ne), {
				key: 12,
				message: I.value,
				onDone: t[35] ||= (e) => I.value = ""
			}, null, 8, ["message"])) : m("", !0)
		], 40, Fe));
	}
}), [["__scopeId", "data-v-43584021"]]), O = { install(e) {
	e.component("VWord", gt);
} };
export { gt as VWord, O as default };
