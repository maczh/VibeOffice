import { Fragment as e, computed as t, createBlock as n, createCommentVNode as r, createElementBlock as i, createElementVNode as a, createTextVNode as o, defineComponent as s, nextTick as c, normalizeClass as l, normalizeStyle as u, onBeforeUnmount as d, onMounted as f, openBlock as p, ref as m, renderList as h, renderSlot as g, resolveComponent as _, toDisplayString as v, vModelCheckbox as y, vModelText as b, watch as x, withCtx as ee, withDirectives as S, withKeys as te, withModifiers as ne } from "vue";
// ../voffice-shared/src/core/zip.ts
var re = new TextEncoder(), ie = new TextDecoder("utf-8"), ae = (() => {
	let e = /* @__PURE__ */ new Uint32Array(256);
	for (let t = 0; t < 256; t++) {
		let n = t;
		for (let e = 0; e < 8; e++) n = n & 1 ? 3988292384 ^ n >>> 1 : n >>> 1;
		e[t] = n >>> 0;
	}
	return e;
})();
function oe(e) {
	let t = 4294967295;
	for (let n = 0; n < e.length; n++) t = ae[(t ^ e[n]) & 255] ^ t >>> 8;
	return (t ^ 4294967295) >>> 0;
}
var se = [
	3,
	4,
	5,
	6,
	7,
	8,
	9,
	10,
	11,
	13,
	15,
	17,
	19,
	23,
	27,
	31,
	35,
	43,
	51,
	59,
	67,
	83,
	99,
	115,
	131,
	163,
	195,
	227,
	258
], ce = [
	0,
	0,
	0,
	0,
	0,
	0,
	0,
	0,
	1,
	1,
	1,
	1,
	2,
	2,
	2,
	2,
	3,
	3,
	3,
	3,
	4,
	4,
	4,
	4,
	5,
	5,
	5,
	5,
	0
], le = [
	1,
	2,
	3,
	4,
	5,
	7,
	9,
	13,
	17,
	25,
	33,
	49,
	65,
	97,
	129,
	193,
	257,
	385,
	513,
	769,
	1025,
	1537,
	2049,
	3073,
	4097,
	6145,
	8193,
	12289,
	16385,
	24577
], ue = [
	0,
	0,
	0,
	0,
	1,
	1,
	2,
	2,
	3,
	3,
	4,
	4,
	5,
	5,
	6,
	6,
	7,
	7,
	8,
	8,
	9,
	9,
	10,
	10,
	11,
	11,
	12,
	12,
	13,
	13
], de = [
	16,
	17,
	18,
	0,
	8,
	7,
	9,
	6,
	10,
	5,
	11,
	4,
	12,
	3,
	13,
	2,
	14,
	1,
	15
];
function fe(e, t) {
	let n = /* @__PURE__ */ new Uint16Array(16), r = /* @__PURE__ */ new Uint16Array(16), i = new Uint16Array(t);
	for (let r = 0; r < t; r++) n[e[r]]++;
	n[0] = 0;
	for (let e = 1; e < 15; e++) r[e + 1] = r[e] + n[e];
	for (let n = 0; n < t; n++) e[n] && (i[r[e[n]]++] = n);
	return {
		counts: n,
		syms: i
	};
}
var pe = null, me = null;
function he() {
	if (pe) return;
	let e = /* @__PURE__ */ new Uint8Array(288);
	for (let t = 0; t < 144; t++) e[t] = 8;
	for (let t = 144; t < 256; t++) e[t] = 9;
	for (let t = 256; t < 280; t++) e[t] = 7;
	for (let t = 280; t < 288; t++) e[t] = 8;
	pe = fe(e, 288), me = fe((/* @__PURE__ */ new Uint8Array(30)).fill(5), 30);
}
function ge(e, t) {
	let n = 0, r = 0, i = 0, a = new Uint8Array(Math.max(1024, t || e.length * 4)), o = 0, s = (e) => {
		if (o + e <= a.length) return;
		let t = a.length * 2;
		for (; t < o + e;) t *= 2;
		let n = new Uint8Array(t);
		n.set(a.subarray(0, o)), a = n;
	}, c = (t) => {
		for (; i < t;) {
			if (n >= e.length) throw Error("inflate: unexpected end of data");
			r |= e[n++] << i, i += 8;
		}
		let a = r & (1 << t) - 1;
		return r >>>= t, i -= t, a;
	}, l = (e) => {
		let t = 0, n = 0, r = 0;
		for (let i = 1; i < 16; i++) {
			t |= c(1);
			let a = e.counts[i];
			if (t - a < n) return e.syms[r + (t - n)];
			r += a, n += a, n <<= 1, t <<= 1;
		}
		throw Error("inflate: bad code");
	}, u = (e, t) => {
		for (;;) {
			let n = l(e);
			if (n < 256) s(1), a[o++] = n;
			else if (n === 256) return;
			else {
				if (n -= 257, n >= 29) throw Error("inflate: bad length");
				let e = se[n] + c(ce[n]), r = l(t), i = le[r] + c(ue[r]);
				if (i > o) throw Error("inflate: distance too far");
				s(e);
				for (let t = 0; t < e; t++) a[o] = a[o - i], o++;
			}
		}
	}, d;
	do {
		d = c(1);
		let t = c(2);
		if (t === 0) {
			r = 0, i = 0;
			let t = e[n] | e[n + 1] << 8;
			n += 4, s(t), a.set(e.subarray(n, n + t), o), o += t, n += t;
		} else if (t === 1) he(), u(pe, me);
		else if (t === 2) {
			let e = c(5) + 257, t = c(5) + 1, n = c(4) + 4, r = /* @__PURE__ */ new Uint8Array(19);
			for (let e = 0; e < n; e++) r[de[e]] = c(3);
			let i = fe(r, 19), a = new Uint8Array(e + t), o = 0;
			for (; o < e + t;) {
				let e = l(i);
				if (e < 16) a[o++] = e;
				else {
					let t = 0, n = 0;
					if (e === 16) {
						if (!o) throw Error("inflate: repeat with no prior");
						n = a[o - 1], t = 3 + c(2);
					} else t = e === 17 ? 3 + c(3) : 11 + c(7);
					for (; t--;) a[o++] = n;
				}
			}
			u(fe(a.subarray(0, e), e), fe(a.subarray(e), t));
		} else throw Error("inflate: bad block type");
	} while (!d);
	return a.slice(0, o);
}
async function _e(e, t) {
	let n = new Response(new Blob([e]).stream().pipeThrough(t));
	return new Uint8Array(await n.arrayBuffer());
}
async function ve(e, t) {
	if (typeof DecompressionStream == "function") try {
		return await _e(e, new DecompressionStream("deflate-raw"));
	} catch {}
	return ge(e, t);
}
async function ye(e) {
	if (typeof CompressionStream == "function") try {
		return await _e(e, new CompressionStream("deflate-raw"));
	} catch {}
	return null;
}
function be(e, t, n, r, i, a, o, s, c) {
	let l = null;
	return {
		name: n,
		method: r,
		csize: i,
		usize: a,
		loff: o,
		crc: c,
		async bytes() {
			if (l) return l;
			let c = s;
			if (c == null) {
				let r = o;
				if (r + 30 > e.length || t.getUint32(r, !0) !== 67324752) throw Error("Damaged entry " + n);
				c = r + 30 + t.getUint16(r + 26, !0) + t.getUint16(r + 28, !0);
			}
			let u = e.subarray(c, Math.min(e.length, c + i)), d;
			if (r === 0) d = u.slice();
			else if (r === 8) d = await ve(u, a);
			else throw Error("Unsupported compression method " + r + " in " + n);
			return l = d, d;
		},
		async text() {
			return ie.decode(await this.bytes());
		}
	};
}
var xe = (e, t) => t & 2048 ? ie.decode(e) : Array.from(e, (e) => String.fromCharCode(e)).join("");
function Se(e, t) {
	if (t.name.endsWith("/")) return;
	e.set(t.name, t);
	let n = t.name.replace(/\\/g, "/");
	n !== t.name && !e.has(n) && e.set(n, t);
}
function Ce(e, t) {
	let n = -1;
	for (let r = e.length - 22; r >= Math.max(0, e.length - 65557); r--) if (t.getUint32(r, !0) === 101010256) {
		n = r;
		break;
	}
	if (n < 0) return null;
	let r = t.getUint16(n + 10, !0), i = t.getUint32(n + 16, !0);
	if (i === 4294967295 || r === 65535) {
		let e = n - 20;
		if (e >= 0 && t.getUint32(e, !0) === 117853008) {
			let n = Number(t.getBigUint64(e + 8, !0));
			r = Number(t.getBigUint64(n + 32, !0)), i = Number(t.getBigUint64(n + 48, !0));
		}
	}
	let a = /* @__PURE__ */ new Map(), o = i;
	for (let n = 0; n < r && !(o + 46 > e.length || t.getUint32(o, !0) !== 33639248); n++) {
		let n = t.getUint16(o + 8, !0), r = t.getUint16(o + 10, !0), i = t.getUint32(o + 16, !0), s = t.getUint32(o + 20, !0), c = t.getUint32(o + 24, !0), l = t.getUint16(o + 28, !0), u = t.getUint16(o + 30, !0), d = t.getUint16(o + 32, !0), f = t.getUint32(o + 42, !0), p = xe(e.subarray(o + 46, o + 46 + l), n), m = o + 46 + l, h = Math.min(e.length, m + u);
		for (; m + 4 <= h;) {
			let e = t.getUint16(m, !0), n = t.getUint16(m + 2, !0);
			if (e === 1) {
				let e = m + 4;
				c === 4294967295 && (c = Number(t.getBigUint64(e, !0)), e += 8), s === 4294967295 && (s = Number(t.getBigUint64(e, !0)), e += 8), f === 4294967295 && (f = Number(t.getBigUint64(e, !0)));
			}
			m += 4 + n;
		}
		o += 46 + l + u + d, Se(a, be(e, t, p, r, s, c, f, void 0, i));
	}
	return a.size ? a : null;
}
function we(e, t) {
	let n = /* @__PURE__ */ new Map(), r = 0;
	for (; r + 30 <= e.length;) {
		if (t.getUint32(r, !0) !== 67324752) {
			let t = r + 1;
			for (; t + 4 <= e.length && (e[t] !== 80 || e[t + 1] !== 75 || e[t + 2] !== 3 || e[t + 3] !== 4);) t++;
			if (t + 30 > e.length) break;
			r = t;
			continue;
		}
		let i = t.getUint16(r + 6, !0), a = t.getUint16(r + 8, !0), o = t.getUint32(r + 18, !0), s = t.getUint32(r + 22, !0), c = t.getUint16(r + 26, !0), l = t.getUint16(r + 28, !0), u = xe(e.subarray(r + 30, r + 30 + c), i), d = r + 30 + c + l, f = d + o;
		if (i & 8 || o === 4294967295 || o === 0 && a === 8) {
			let n = d, r = !1;
			for (; n + 16 <= e.length;) {
				if (e[n] === 80 && e[n + 1] === 75) {
					let e = t.getUint32(n, !0);
					if (e === 134695760 && t.getUint32(n + 8, !0) === n - d) {
						o = n - d, s = t.getUint32(n + 12, !0), f = n + 16, r = !0;
						break;
					}
					if (e === 67324752 || e === 33639248) {
						o = n - d, s = 0, f = n, r = !0;
						break;
					}
				}
				n++;
			}
			r || (o = e.length - d, s = 0, f = e.length);
		}
		if (d > e.length) break;
		Se(n, be(e, t, u, a, o, s, r, d)), r = Math.max(f, r + 30);
	}
	return n;
}
async function Te(e) {
	let t = e instanceof Uint8Array ? e : new Uint8Array(e), n = new DataView(t.buffer, t.byteOffset, t.byteLength);
	if (t.length < 22) throw Error("This file is not a valid Office Open XML (ZIP) package.");
	if (n.getUint32(0, !0) !== 67324752 && n.getUint32(0, !0) === 3759263696) {
		let e = new TextDecoder("utf-16le").decode(t.subarray(0, Math.min(t.length, 1 << 20))), n = /EncryptedPackage/.test(e), r = /* @__PURE__ */ Error(n ? "This file is password-protected." : "This is a binary Office 97–2003 file, not an Office Open XML package.");
		throw r.code = "ole", r.encrypted = n, r.bytes = t, r;
	}
	let r = null;
	try {
		r = Ce(t, n);
	} catch {
		r = null;
	}
	if (!r) {
		try {
			r = we(t, n);
		} catch {
			r = null;
		}
		if (!r || !r.size) throw Error(n.getUint32(0, !0) === 67324752 ? "This file is damaged and could not be repaired." : "This file is not a valid Office Open XML (ZIP) package.");
		r.repaired = !0;
	}
	return r;
}
function Ee(e) {
	return {
		time: e.getHours() << 11 | e.getMinutes() << 5 | Math.floor(e.getSeconds() / 2),
		date: e.getFullYear() - 1980 << 9 | e.getMonth() + 1 << 5 | e.getDate()
	};
}
async function De(e, t) {
	let n = [], r = [], i = 0, { time: a, date: o } = Ee(/* @__PURE__ */ new Date());
	for (let t of e) {
		let e = re.encode(t.name), s = typeof t.data == "string" ? re.encode(t.data) : t.data, c = oe(s), l = null;
		!t.store && s.length > 64 && (l = await ye(s));
		let u = l && l.length < s.length ? 8 : 0, d = u === 8 ? l : s, f = new Uint8Array(30 + e.length), p = new DataView(f.buffer);
		p.setUint32(0, 67324752, !0), p.setUint16(4, 20, !0), p.setUint16(6, 2048, !0), p.setUint16(8, u, !0), p.setUint16(10, a, !0), p.setUint16(12, o, !0), p.setUint32(14, c, !0), p.setUint32(18, d.length, !0), p.setUint32(22, s.length, !0), p.setUint16(26, e.length, !0), p.setUint16(28, 0, !0), f.set(e, 30), n.push(f, d);
		let m = new Uint8Array(46 + e.length), h = new DataView(m.buffer);
		h.setUint32(0, 33639248, !0), h.setUint16(4, 20, !0), h.setUint16(6, 20, !0), h.setUint16(8, 2048, !0), h.setUint16(10, u, !0), h.setUint16(12, a, !0), h.setUint16(14, o, !0), h.setUint32(16, c, !0), h.setUint32(20, d.length, !0), h.setUint32(24, s.length, !0), h.setUint16(28, e.length, !0), h.setUint32(42, i, !0), m.set(e, 46), r.push(m), i += f.length + d.length;
	}
	let s = r.reduce((e, t) => e + t.length, 0), c = /* @__PURE__ */ new Uint8Array(22), l = new DataView(c.buffer);
	return l.setUint32(0, 101010256, !0), l.setUint16(8, e.length, !0), l.setUint16(10, e.length, !0), l.setUint32(12, s, !0), l.setUint32(16, i, !0), new Blob([
		...n,
		...r,
		c
	], { type: t || "application/zip" });
}
// ../voffice-shared/src/core/xml.ts
var Oe = {
	lt: "<",
	gt: ">",
	amp: "&",
	quot: "\"",
	apos: "'"
};
function ke(e) {
	return e.indexOf("&") < 0 ? e : e.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (e, t) => {
		if (t[0] === "#") {
			let n = t[1] === "x" || t[1] === "X" ? parseInt(t.slice(2), 16) : parseInt(t.slice(1), 10);
			if (!(n >= 0 && n <= 1114111)) return e;
			try {
				return String.fromCodePoint(n);
			} catch {
				return e;
			}
		}
		return Oe[t] == null ? e : Oe[t];
	});
}
var C = (e) => (e = String(e).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"), /[\t\n\r]/.test(e) ? e.replace(/\t/g, "&#9;").replace(/\n/g, "&#10;").replace(/\r/g, "&#13;") : e), Ae = /* @__PURE__ */ RegExp("[\\x00-\\x08\\x0B\\x0C\\x0E-\\x1F\\uFFFE\\uFFFF]", "g"), je = /* @__PURE__ */ RegExp("[\\x00-\\x08\\x0B-\\x1F\\uFFFE\\uFFFF]", "g"), w = (e, t) => String(e).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/_x([0-9A-Fa-f]{4})_/g, "_x005F_x$1_").replace(t ? Ae : je, (e) => "_x" + e.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0") + "_"), Me = (e) => e.indexOf("_x") < 0 ? e : e.replace(/_x([0-9A-Fa-f]{4})_/g, (e, t) => String.fromCharCode(parseInt(t, 16))), Ne = class {
	data;
	parentNode;
	constructor(e, t) {
		this.data = e, this.parentNode = t;
	}
	get nodeType() {
		return 3;
	}
	get textContent() {
		return this.data;
	}
	get nodeValue() {
		return this.data;
	}
	get localName() {
		return null;
	}
	remove() {
		let e = this.parentNode;
		if (!e) return;
		let t = e.childNodes.indexOf(this);
		t >= 0 && e.childNodes.splice(t, 1), this.parentNode = null;
	}
}, Pe = class e {
	nodeName;
	prefix;
	localName;
	attrs = null;
	children = [];
	childNodes = [];
	parentNode;
	constructor(e, t) {
		this.nodeName = e;
		let n = e.indexOf(":");
		this.prefix = n < 0 ? null : e.slice(0, n), this.localName = n < 0 ? e : e.slice(n + 1), this.parentNode = t;
	}
	get nodeType() {
		return 1;
	}
	get tagName() {
		return this.nodeName;
	}
	getAttribute(e) {
		let t = this.attrs;
		if (!t) return null;
		let n = t[e];
		return n === void 0 ? null : n;
	}
	hasAttribute(e) {
		return this.getAttribute(e) != null;
	}
	setAttribute(e, t) {
		let n = this.attrs ??= Object.create(null);
		n[e] = String(t);
	}
	removeAttribute(e) {
		this.attrs && delete this.attrs[e];
	}
	get attributes() {
		let e = [];
		if (this.attrs) for (let t in this.attrs) {
			let n = t.indexOf(":");
			e.push({
				name: t,
				prefix: n < 0 ? null : t.slice(0, n),
				localName: n < 0 ? t : t.slice(n + 1),
				value: this.attrs[t]
			});
		}
		return e;
	}
	lookupNamespaceURI(e) {
		let t = e ? "xmlns:" + e : "xmlns";
		for (let e = this; e && e.nodeType === 1; e = e.parentNode) {
			let n = e.attrs;
			if (n && n[t] !== void 0) return n[t];
		}
		return e === "xml" ? "http://www.w3.org/XML/1998/namespace" : null;
	}
	get namespaceURI() {
		return this.lookupNamespaceURI(this.prefix);
	}
	getAttributeNS(e, t) {
		let n = this.attrs;
		if (!n) return null;
		if (!e) {
			let e = n[t];
			return e === void 0 ? null : e;
		}
		for (let r in n) {
			let i = r.indexOf(":");
			if (i < 0 || r.slice(i + 1) !== t) continue;
			let a = r.slice(0, i);
			if (a !== "xmlns" && this.lookupNamespaceURI(a) === e) return n[r];
		}
		return null;
	}
	get textContent() {
		if (this.childNodes.length === 1 && this.childNodes[0].nodeType === 3) return this.childNodes[0].data;
		let e = "", t = (n) => {
			for (let r of n.childNodes) e += r.nodeType === 3 ? r.data : (t(r), "");
		};
		return t(this), e;
	}
	set textContent(e) {
		this.children = [], this.childNodes = [new Ne(String(e), this)];
	}
	get firstElementChild() {
		return this.children[0] || null;
	}
	get firstChild() {
		return this.childNodes[0] || null;
	}
	get parentElement() {
		return this.parentNode && this.parentNode.nodeType === 1 ? this.parentNode : null;
	}
	getElementsByTagName(e) {
		let t = [], n = e === "*", r = (i) => {
			for (let a of i.children) (n || a.nodeName === e) && t.push(a), a.children.length && r(a);
		};
		return r(this), t;
	}
	getElementsByTagNameNS(e, t) {
		let n = [], r = (i) => {
			for (let a of i.children) t !== "*" && a.localName !== t || e !== "*" && a.namespaceURI !== e || n.push(a), a.children.length && r(a);
		};
		return r(this), n;
	}
	appendChild(e) {
		return e.parentNode && e.remove(), e.parentNode = this, this.childNodes.push(e), e.nodeType === 1 && this.children.push(e), e;
	}
	remove() {
		let e = this.parentNode;
		if (!e) return;
		let t = e.childNodes.indexOf(this);
		t >= 0 && e.childNodes.splice(t, 1), t = e.children.indexOf(this), t >= 0 && e.children.splice(t, 1), this.parentNode = null;
	}
	replaceWith(...e) {
		let t = this.parentNode;
		if (!t) return;
		for (let t of e) t.parentNode && t.remove();
		let n = t.childNodes.indexOf(this);
		t.childNodes.splice(n, 1, ...e);
		for (let n of e) n.parentNode = t;
		t.children = t.childNodes.filter((e) => e.nodeType === 1), this.parentNode = null;
	}
	cloneNode(t) {
		let n = new e(this.nodeName, null);
		if (this.attrs && (n.attrs = { ...this.attrs }), t) for (let e of this.childNodes) n.appendChild(e.nodeType === 3 ? new Ne(e.data, n) : e.cloneNode(!0));
		return n;
	}
}, Fe = /([^\s=\/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
function Ie(e, t) {
	Fe.lastIndex = 0;
	let n;
	for (; n = Fe.exec(e);) {
		let e = t.attrs ??= Object.create(null), r = n[2] === void 0 ? n[3] : n[2];
		e[n[1]] = r.indexOf("&") < 0 ? r : ke(r);
	}
}
var Le = /* @__PURE__ */ new Set([
	"t",
	"v",
	"f",
	"formula",
	"formula1",
	"formula2",
	"oddHeader",
	"oddFooter",
	"evenHeader",
	"evenFooter",
	"firstHeader",
	"firstFooter",
	"text",
	"Data",
	"Font",
	"B",
	"I",
	"U",
	"S",
	"Sup",
	"Sub"
]);
function T(e, t) {
	e && e.charCodeAt(0) === 65279 && (e = e.slice(1));
	let n = !!t?.keepWhitespace, r = !!t?.strict, i = new Pe("#document", null), a = i, o = 0, s = e.length, c = (e) => {
		a !== i && (n || !/^\s*$/.test(e) || Le.has(a.localName)) && a.childNodes.push(new Ne(ke(e), a));
	};
	for (; o < s;) {
		let t = e.indexOf("<", o);
		if (t < 0) {
			c(e.slice(o));
			break;
		}
		t > o && c(e.slice(o, t));
		let n = e.charCodeAt(t + 1);
		if (n === 47) {
			let n = e.indexOf(">", t);
			if (n < 0) throw Error("XML parse error: unterminated end tag");
			let s = e.slice(t + 2, n).trim(), c = a;
			if (r && (a === i || a.nodeName !== s)) throw Error("XML parse error: mismatched end tag " + s);
			for (; c && c !== i && c.nodeName !== s;) c = c.parentNode;
			c && c !== i && (a = c.parentNode), o = n + 1;
		} else if (n === 33) {
			if (e.startsWith("<!--", t)) {
				let n = e.indexOf("-->", t + 4);
				o = n < 0 ? s : n + 3;
			} else if (e.startsWith("<![CDATA[", t)) {
				let n = e.indexOf("]]>", t + 9), r = e.slice(t + 9, n < 0 ? s : n);
				a !== i && a.childNodes.push(new Ne(r, a)), o = n < 0 ? s : n + 3;
			} else {
				let n = 0, r = t + 2;
				for (; r < s; r++) {
					let t = e[r];
					if (t === "[") n++;
					else if (t === "]") n--;
					else if (t === ">" && n <= 0) break;
				}
				o = r + 1;
			}
		} else if (n === 63) {
			let n = e.indexOf("?>", t + 2);
			o = n < 0 ? s : n + 2;
		} else {
			let n = t + 1, r = 0;
			for (; n < s; n++) {
				let t = e.charCodeAt(n);
				if (r) t === r && (r = 0);
				else if (t === 34 || t === 39) r = t;
				else if (t === 62) break;
			}
			if (n >= s) throw Error("XML parse error: unterminated start tag");
			let i = t + 1;
			for (; i < n;) {
				let t = e.charCodeAt(i);
				if (t === 32 || t === 9 || t === 10 || t === 13 || t === 47 || t === 62) break;
				i++;
			}
			let c = e.slice(t + 1, i), l = e.charCodeAt(n - 1) === 47, u = new Pe(c, a), d = l ? n - 1 : n;
			i < d && Ie(e.slice(i, d), u), a.childNodes.push(u), a.children.push(u), l || (a = u), o = n + 1;
		}
	}
	let l = i.children[0];
	if (!l) throw Error("XML parse error: no root element");
	if (r && (a !== i || i.children.length !== 1)) throw Error("XML parse error: incomplete document");
	return l;
}
function Re(e) {
	return e.length >= 2 && e[0] === 255 && e[1] === 254 ? new TextDecoder("utf-16le").decode(e.subarray(2)) : e.length >= 2 && e[0] === 254 && e[1] === 255 ? new TextDecoder("utf-16be").decode(e.subarray(2)) : e.length >= 4 && e[0] === 0 && e[1] === 60 && e[2] === 0 && e[3] === 63 ? new TextDecoder("utf-16be").decode(e) : e.length >= 4 && e[0] === 60 && e[1] === 0 && e[2] === 63 && e[3] === 0 ? new TextDecoder("utf-16le").decode(e) : new TextDecoder("utf-8").decode(e);
}
function E(e) {
	if (!e) return "";
	let t = {};
	for (let n = e; n && n.nodeType === 1; n = n.parentNode) if (n.attrs) for (let e in n.attrs) (e === "xmlns" || e.startsWith("xmlns:")) && (t[e] = n.attrs[e]);
	let n = (e, r) => {
		if (e.nodeType === 3) return e.data.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
		let i = e, a = i.attrs ? { ...i.attrs } : {};
		if (r) for (let [e, n] of Object.entries(t)) e in a || (a[e] = n);
		let o = "<" + i.nodeName + Object.entries(a).map(([e, t]) => " " + e + "=\"" + C(t) + "\"").join("");
		return i.childNodes.length ? o + ">" + i.childNodes.map((e) => n(e, !1)).join("") + "</" + i.nodeName + ">" : o + "/>";
	};
	return n(e, !0);
}
// ../voffice-shared/src/core/opc.ts
var D = Object.freeze({
	rel: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
	strictRel: "http://purl.oclc.org/ooxml/officeDocument/relationships",
	pkg: "http://schemas.openxmlformats.org/package/2006/relationships",
	ct: "http://schemas.openxmlformats.org/package/2006/content-types",
	mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
	w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
	p: "http://schemas.openxmlformats.org/presentationml/2006/main",
	a: "http://schemas.openxmlformats.org/drawingml/2006/main",
	s: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
	r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
}), ze = Object.freeze(Object.fromEntries([
	[
		"docx",
		"wordprocessingml.document",
		"ms-word.document",
		!1,
		!1
	],
	[
		"docm",
		"wordprocessingml.document",
		"ms-word.document",
		!0,
		!1
	],
	[
		"dotx",
		"wordprocessingml.template",
		"ms-word.template",
		!1,
		!0
	],
	[
		"dotm",
		"wordprocessingml.template",
		"ms-word.template",
		!0,
		!0
	],
	[
		"xlsx",
		"spreadsheetml.sheet",
		"ms-excel.sheet",
		!1,
		!1
	],
	[
		"xlsm",
		"spreadsheetml.sheet",
		"ms-excel.sheet",
		!0,
		!1
	],
	[
		"xltx",
		"spreadsheetml.template",
		"ms-excel.template",
		!1,
		!0
	],
	[
		"xltm",
		"spreadsheetml.template",
		"ms-excel.template",
		!0,
		!0
	],
	[
		"pptx",
		"presentationml.presentation",
		"ms-powerpoint.presentation",
		!1,
		!1
	],
	[
		"pptm",
		"presentationml.presentation",
		"ms-powerpoint.presentation",
		!0,
		!1
	],
	[
		"ppsx",
		"presentationml.slideshow",
		"ms-powerpoint.slideshow",
		!1,
		!1
	],
	[
		"ppsm",
		"presentationml.slideshow",
		"ms-powerpoint.slideshow",
		!0,
		!1
	],
	[
		"potx",
		"presentationml.template",
		"ms-powerpoint.template",
		!1,
		!0
	],
	[
		"potm",
		"presentationml.template",
		"ms-powerpoint.template",
		!0,
		!0
	]
].map(([e, t, n, r, i]) => {
	let a = r ? "application/vnd." + n : "application/vnd.openxmlformats-officedocument." + t, o = e, s = r;
	return [o, Object.freeze({
		ext: o,
		macro: s,
		template: i,
		family: t.split(".")[0],
		contentType: a + (s ? o === "dotm" ? ".macroEnabledTemplate.main+xml" : ".macroEnabled.main+xml" : ".main+xml"),
		mime: a + (s ? ".macroEnabled.12" : "")
	})];
}))), Be = "[Content_Types].xml", Ve = (e) => {
	let t = e.lastIndexOf("/");
	return (t < 0 ? "" : e.slice(0, t + 1)) + "_rels/" + (t < 0 ? e : e.slice(t + 1)) + ".rels";
};
function He(e, t) {
	if (t.startsWith("/")) return t.slice(1);
	let n = ((e.includes("/") ? e.slice(0, e.lastIndexOf("/") + 1) : "") + t).split("/"), r = [];
	for (let e of n) e !== "." && e !== "" && (e === ".." ? r.pop() : r.push(e));
	return r.join("/");
}
var Ue = (e) => e.replace(D.strictRel + "/", D.rel + "/"), We = class e {
	parts = /* @__PURE__ */ new Map();
	edited = /* @__PURE__ */ new Set();
	textCache = /* @__PURE__ */ new Map();
	xmlCache = /* @__PURE__ */ new Map();
	relsCache = /* @__PURE__ */ new Map();
	defaults = /* @__PURE__ */ new Map();
	overrides = /* @__PURE__ */ new Map();
	ctDirty = !1;
	relsDirty = /* @__PURE__ */ new Set();
	main = "";
	repaired = !1;
	static async open(t) {
		let n = await Te(t), r = new e();
		r.repaired = !!n.repaired;
		for (let [e, t] of n) r.parts.set(e, await t.bytes());
		let i = r.parts.get(Be);
		if (!i) throw Error("This package has no [Content_Types].xml part.");
		let a = T(Re(i));
		for (let e of a.children) e.localName === "Default" ? r.defaults.set(e.getAttribute("Extension") || "", e.getAttribute("ContentType") || "") : e.localName === "Override" && r.overrides.set((e.getAttribute("PartName") || "").replace(/^\//, ""), e.getAttribute("ContentType") || "");
		let o = r.relsOf("").find((e) => Ue(e.type) === D.rel + "/officeDocument");
		return o && (r.main = He("", o.target)), r;
	}
	has(e) {
		return this.parts.has(e);
	}
	fork() {
		let t = new e();
		t.main = this.main, t.repaired = this.repaired, t.parts = new Map(this.parts), t.edited = new Set(this.edited), t.defaults = new Map(this.defaults), t.overrides = new Map(this.overrides), t.ctDirty = this.ctDirty, t.relsDirty = new Set(this.relsDirty);
		for (let e of this.relsDirty) t.relsCache.set(e, this.relsOf(e).map((e) => ({ ...e })));
		return t;
	}
	bytes(e) {
		return this.parts.get(e);
	}
	text(e) {
		let t = this.textCache.get(e);
		if (t === void 0) {
			let n = this.parts.get(e);
			if (!n) throw Error("No such part: " + e);
			t = Re(n), this.textCache.set(e, t);
		}
		return t;
	}
	xml(e) {
		let t = this.xmlCache.get(e);
		return t || (t = T(this.text(e)), this.xmlCache.set(e, t)), t;
	}
	type(e) {
		let t = this.overrides.get(e);
		if (t) return t;
		let n = e.lastIndexOf(".");
		return (n < 0 ? "" : this.defaults.get(e.slice(n + 1))) || "";
	}
	relsOf(e) {
		let t = e || "", n = this.relsCache.get(t);
		if (n) return n;
		n = [];
		let r = this.parts.get(Ve(e));
		if (r) {
			let e = T(Re(r));
			for (let t of e.children) t.localName === "Relationship" && n.push({
				id: t.getAttribute("Id") || "",
				type: Ue(t.getAttribute("Type") || ""),
				target: t.getAttribute("Target") || "",
				mode: t.getAttribute("TargetMode") || void 0
			});
		}
		return this.relsCache.set(t, n), n;
	}
	rel(e, t) {
		return this.relsOf(e).find((e) => e.id === t);
	}
	related(e, t) {
		return this.relsOf(e).filter((e) => e.type === t && e.mode !== "External").map((t) => He(e, t.target));
	}
	setPart(e, t) {
		this.parts.set(e, typeof t == "string" ? new TextEncoder().encode(t) : t), this.edited.add(e), this.textCache.delete(e), this.xmlCache.delete(e);
	}
	addPart(e, t, n) {
		if (this.setPart(e, t), n) this.overrides.set(e, n), this.ctDirty = !0;
		else {
			let t = e.includes(".") ? e.slice(e.lastIndexOf(".") + 1) : "";
			t && !this.defaults.has(t) && (this.defaults.set(t, Ge(t)), this.ctDirty = !0);
		}
	}
	removePart(e) {
		this.parts.delete(e), this.edited.delete(e), this.textCache.delete(e), this.xmlCache.delete(e), this.overrides.delete(e) && (this.ctDirty = !0);
		let t = Ve(e);
		this.parts.delete(t) && this.relsDirty.delete(t);
	}
	addRel(e, t, n, r) {
		let i = this.relsOf(e).slice(), a = 0;
		for (let e of i) {
			let t = /^rId(\d+)$/.exec(e.id);
			t && (a = Math.max(a, +t[1]));
		}
		let o = "rId" + (a + 1);
		i.push({
			id: o,
			type: t,
			target: n,
			mode: r
		});
		let s = e || "";
		return this.relsCache.set(s, i), this.relsDirty.add(s), o;
	}
	removeRel(e, t) {
		this.relsCache.set(e, this.relsOf(e).filter((e) => e.id !== t)), this.relsDirty.add(e);
	}
	copySiblingRels(e, t, n) {
		if (e.slice(0, e.lastIndexOf("/")) !== t.slice(0, t.lastIndexOf("/"))) throw Error("Expected sibling parts");
		this.relsCache.set(t, this.relsOf(e).filter((e) => !n.includes(e.type)).map((e) => ({ ...e }))), this.relsDirty.add(t);
	}
	nextMediaName(e, t = "image") {
		let n = 1;
		for (; this.parts.has(`word/media/${t}${n}.${e}`) || this.parts.has(`ppt/media/${t}${n}.${e}`) || this.parts.has(`xl/media/${t}${n}.${e}`);) n++;
		return `${t}${n}.${e}`;
	}
	variant(e) {
		let t = this.type(this.main);
		return Object.values(ze).find((e) => e.contentType === t)?.ext || e;
	}
	writeContentTypes() {
		if (!this.ctDirty) return;
		let e = ["<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>", "<Types xmlns=\"" + D.ct + "\">"];
		for (let [t, n] of [...this.defaults].sort()) e.push(`<Default Extension="${C(t)}" ContentType="${C(n)}"/>`);
		for (let [t, n] of [...this.overrides].sort()) e.push(`<Override PartName="/${C(t)}" ContentType="${C(n)}"/>`);
		e.push("</Types>"), this.parts.set(Be, new TextEncoder().encode(e.join("")));
	}
	writeRels() {
		for (let e of this.relsDirty) {
			let t = this.relsCache.get(e) || [], n = e, r = ["<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>", "<Relationships xmlns=\"" + D.pkg + "\">"];
			for (let e of t) r.push(`<Relationship Id="${C(e.id)}" Type="${C(e.type)}" Target="${C(e.target)}"${e.mode ? ` TargetMode="${C(e.mode)}"` : ""}/>`);
			r.push("</Relationships>");
			let i = Ve(n);
			this.parts.set(i, new TextEncoder().encode(r.join(""))), this.overrides.has(i) || (this.defaults.set("rels", "application/vnd.openxmlformats-package.relationships+xml"), this.ctDirty = !0);
		}
	}
	async save(e) {
		return this.writeRels(), this.writeContentTypes(), De([...this.parts].map(([e, t]) => ({
			name: e,
			data: t
		})), e || "application/zip");
	}
};
function Ge(e) {
	return {
		xml: "application/xml",
		rels: "application/vnd.openxmlformats-package.relationships+xml",
		png: "image/png",
		jpeg: "image/jpeg",
		jpg: "image/jpeg",
		gif: "image/gif",
		bmp: "image/bmp",
		tiff: "image/tiff",
		svg: "image/svg+xml",
		emf: "image/x-emf",
		wmf: "image/x-wmf",
		bin: "application/vnd.openxmlformats-officedocument.oleObject"
	}[e.toLowerCase()] || "application/octet-stream";
}
function Ke(e, t, n, r = {}) {
	let i = new We();
	i.main = e, i.defaults.set("rels", "application/vnd.openxmlformats-package.relationships+xml"), i.defaults.set("xml", "application/xml");
	for (let [e, t] of Object.entries(r)) i.defaults.set(e, t);
	return i.overrides.set(e, n.contentType), i.setPart(e, t), i.addRel("", D.rel + "/officeDocument", e), i;
}
// ../voffice-shared/src/online/types.ts
var qe = class extends Error {
	status;
	constructor(e, t) {
		super(e), this.status = t;
	}
};
function Je(e) {
	try {
		let t = new URL(e).pathname.split("/").filter(Boolean).pop() || "document";
		return decodeURIComponent(t);
	} catch {
		return "document";
	}
}
function Ye(e) {
	let t = {};
	return e.token ? t.Authorization = "Bearer " + e.token : e.username != null && (t.Authorization = "Basic " + btoa(unescape(encodeURIComponent(`${e.username}:${e.password ?? ""}`)))), t;
}
// ../voffice-shared/src/online/webdav.ts
async function Xe(e) {
	let t = await fetch(e.url, { headers: Ye(e) });
	if (!t.ok) throw new qe(`WebDAV GET failed: ${t.status} ${t.statusText}`, t.status);
	return {
		blob: await t.blob(),
		name: Je(e.url)
	};
}
async function Ze(e, t) {
	let n = await fetch(e.url, {
		method: "PUT",
		headers: {
			...Ye(e),
			"Content-Type": t.type || "application/octet-stream"
		},
		body: t
	});
	if (!n.ok) throw new qe(`WebDAV PUT failed: ${n.status} ${n.statusText}`, n.status);
}
// ../voffice-shared/src/online/s3.ts
var Qe = new TextEncoder(), $e = (e) => Array.from(new Uint8Array(e), (e) => e.toString(16).padStart(2, "0")).join(""), et = async (e) => $e(await crypto.subtle.digest("SHA-256", typeof e == "string" ? Qe.encode(e) : e)), tt = async (e, t) => {
	let n = await crypto.subtle.importKey("raw", e, {
		name: "HMAC",
		hash: "SHA-256"
	}, !1, ["sign"]);
	return crypto.subtle.sign("HMAC", n, Qe.encode(t));
}, nt = (e, t = !1) => encodeURIComponent(e).replace(/[!'()*]/g, (e) => "%" + e.charCodeAt(0).toString(16).toUpperCase()).replace(/%2F/g, t ? "/" : "%2F");
function rt(e) {
	let t = new URL(e.endpoint), n = e.key.replace(/^\/+/, "");
	return e.forcePathStyle ? t.pathname = "/" + e.bucket + "/" + n : (t.hostname = e.bucket + "." + t.hostname, t.pathname = "/" + n), t;
}
async function it(e, t, n, r, i = {}) {
	let a = e.region || "us-east-1", o = (/* @__PURE__ */ new Date()).toISOString().replace(/[:-]|\.\d{3}/g, ""), s = o.slice(0, 8);
	for (let [e, n] of Object.entries(i)) t.searchParams.set(e, n);
	let c = await et(r ?? ""), l = {
		host: t.host,
		"x-amz-content-sha256": c,
		"x-amz-date": o
	};
	e.sessionToken && (l["x-amz-security-token"] = e.sessionToken);
	let u = Object.keys(l).sort().join(";"), d = Object.keys(l).sort().map((e) => `${e}:${l[e].trim()}\n`).join(""), f = [...t.searchParams.entries()].sort(([e], [t]) => e < t ? -1 : +(e > t)).map(([e, t]) => `${nt(e)}=${nt(t)}`).join("&"), p = [
		n,
		nt(t.pathname, !0),
		f,
		d,
		u,
		c
	].join("\n"), m = `${s}/${a}/s3/aws4_request`, h = [
		"AWS4-HMAC-SHA256",
		o,
		m,
		await et(p)
	].join("\n"), g = $e(await tt(await tt(await tt(await tt(await tt(Qe.encode("AWS4" + e.secretAccessKey), s), a), "s3"), "aws4_request"), h)), _ = `AWS4-HMAC-SHA256 Credential=${e.accessKeyId}/${m}, SignedHeaders=${u}, Signature=${g}`, v = {
		...l,
		Authorization: _
	};
	return delete v.host, fetch(t.toString(), {
		method: n,
		headers: v,
		body: r
	});
}
async function at(e) {
	let t = await it(e, rt(e), "GET", null);
	if (!t.ok) throw new qe(`S3 GET failed: ${t.status} ${t.statusText}`, t.status);
	return {
		blob: await t.blob(),
		name: Je(rt(e).toString())
	};
}
async function ot(e, t) {
	let n = new Uint8Array(await t.arrayBuffer()), r = await it(e, rt(e), "PUT", n);
	if (!r.ok) throw new qe(`S3 PUT failed: ${r.status} ${r.statusText}`, r.status);
}
// ../voffice-shared/src/online/http.ts
async function st(e) {
	let t = await fetch(e.url, { headers: e.headers });
	if (!t.ok) throw new qe(`Download failed: ${t.status} ${t.statusText}`, t.status);
	let n = t.headers.get("Content-Disposition") || "", r = /filename\*?=(?:UTF-8''|")?([^";]+)/i.exec(n);
	return {
		blob: await t.blob(),
		name: r ? decodeURIComponent(r[1].replace(/"$/, "")) : Je(e.url)
	};
}
async function ct(e, t, n) {
	let r = new FormData();
	for (let [t, n] of Object.entries(e.fields || {})) r.append(t, n);
	r.append(e.field || "file", t, n);
	let i = await fetch(e.url, {
		method: "POST",
		headers: e.headers,
		body: r
	});
	if (!i.ok) throw new qe(`Upload failed: ${i.status} ${i.statusText}`, i.status);
}
// ../voffice-shared/src/online/index.ts
async function lt(e) {
	switch (e.kind) {
		case "webdav": return Xe(e);
		case "s3": return at(e);
		case "presigned": {
			let t = await fetch(e.url);
			if (!t.ok) throw new qe(`Download failed: ${t.status} ${t.statusText}`, t.status);
			return {
				blob: await t.blob(),
				name: new URL(e.url).pathname.split("/").filter(Boolean).pop() || "document"
			};
		}
		case "http": return st(e);
	}
}
async function ut(e, t, n) {
	switch (e.kind) {
		case "webdav": return Ze(e, t);
		case "s3": return ot(e, t);
		case "presigned": {
			if (!e.putUrl) throw new qe("This presigned source has no PUT url; it is read-only.");
			let n = await fetch(e.putUrl, {
				method: "PUT",
				headers: { "Content-Type": t.type || "application/octet-stream" },
				body: t
			});
			if (!n.ok) throw new qe(`Upload failed: ${n.status} ${n.statusText}`, n.status);
			return;
		}
		case "post": return ct(e, t, n);
	}
}
// ../voffice-shared/src/ui/icons.ts
var O = "#1d4f9e", k = "#3a74d6", A = "#cfe0fb", j = "#f5c842", M = "#9a7a12", N = "#d33a2c", P = "#2f9a3a", F = "#333", I = "#6b6b6b", L = (e, t, n, r, i) => `<path d="M${e + .5} ${t + .5}h${n - 3}l3 3v${r - 3}h-${n}z" fill="${i || "#fff"}" stroke="#5a6f8f"/><path d="M${e + n - 2.5} ${t + .5}v3h3" fill="#dfe8f5" stroke="#5a6f8f"/>`, R = (e, t, n, r, i, a, o) => `<text x="${e}" y="${t}" font-size="${r}" font-family="Arial,Helvetica,sans-serif" font-weight="${a || "bold"}" ${o ? `font-style="${o}"` : ""} fill="${i || F}">${n}</text>`, z = (e, t, n, r, i, a) => Array.from({ length: r }, (r, o) => `<path d="M${e} ${t + o * i + .5}h${typeof n == "function" ? n(o) : n}" stroke="${a || F}"/>`).join(""), dt = (e, t) => `<path d="${e}" fill="none" stroke="${t || O}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>`, B = {
	new: L(2, 1, 12, 14),
	open: `<path d="M1.5 13.5v-10h4l1 1h6v2.5" fill="${j}" stroke="${M}"/><path d="M1.5 13.5l2.4-6.2h11l-2.4 6.2z" fill="#fbe7a1" stroke="${M}"/>`,
	save: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" rx=\"1\" fill=\"#3a63b8\" stroke=\"#1d3a75\"/><rect x=\"4\" y=\"2\" width=\"8\" height=\"5\" fill=\"#fff\"/><rect x=\"4.5\" y=\"10\" width=\"7\" height=\"4.5\" fill=\"#c9d6ee\"/><rect x=\"9\" y=\"3\" width=\"2\" height=\"3\" fill=\"#3a63b8\"/>",
	print: `<rect x="3.5" y="1.5" width="9" height="5" fill="#fff" stroke="#666"/><rect x="1.5" y="6.5" width="13" height="6" rx="1" fill="#b9c3cf" stroke="#555"/><rect x="3.5" y="10.5" width="9" height="4" fill="#fff" stroke="#666"/><circle cx="12.4" cy="8.4" r=".9" fill="${P}"/>`,
	preview: `${L(1, 1, 10, 14)}<circle cx="9.5" cy="9" r="3" fill="${A}" stroke="${F}"/><path d="M11.6 11.1l3 3" stroke="${F}" stroke-width="2"/>`,
	spell: `${R(.5, 8, "ABC", 7, O)}<path d="M4 11.5l2.6 2.6 6-6.4" fill="none" stroke="${P}" stroke-width="2"/>`,
	cut: `<circle cx="4.5" cy="12" r="2.3" fill="none" stroke="${F}" stroke-width="1.3"/><circle cx="11.5" cy="12" r="2.3" fill="none" stroke="${F}" stroke-width="1.3"/><path d="M5.8 10.2L11.2 1.5M10.2 10.2L4.8 1.5" stroke="#555" stroke-width="1.3"/>`,
	copy: L(1, 1, 9, 10) + L(6, 5, 9, 10),
	paste: `<rect x="2.5" y="2.5" width="9" height="12" rx="1" fill="#c8964b" stroke="#7a5420"/><rect x="5" y="1.5" width="4" height="2.5" rx=".5" fill="#ddd" stroke="#666"/>${L(7, 6, 8, 9)}`,
	painter: `<rect x="2.5" y="1.5" width="10" height="4" rx="1" fill="${j}" stroke="${M}"/><path d="M12.5 3.5h1.5v4h-6.5v2" fill="none" stroke="#555"/><rect x="6.5" y="9.5" width="2" height="6" fill="#8b5a2b" stroke="#5a3a1a"/>`,
	undo: dt("M5 2.5L1.8 5.8 5 9") + dt("M2.2 5.8h7.3a4 4 0 010 8H6.5"),
	redo: dt("M11 2.5l3.2 3.3L11 9") + dt("M13.8 5.8H6.5a4 4 0 000 8h3"),
	chart: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#888\"/><rect x=\"3\" y=\"8\" width=\"2.6\" height=\"6\" fill=\"#9999ff\" stroke=\"#336\"/><rect x=\"6.6\" y=\"4\" width=\"2.6\" height=\"10\" fill=\"#993366\" stroke=\"#336\"/><rect x=\"10.2\" y=\"6\" width=\"2.6\" height=\"8\" fill=\"#ffffcc\" stroke=\"#336\"/>",
	table: "<rect x=\"1.5\" y=\"2.5\" width=\"13\" height=\"11\" fill=\"#fff\" stroke=\"#3a5a8c\"/><rect x=\"2\" y=\"3\" width=\"12\" height=\"2.4\" fill=\"#9cb7e3\"/><path d=\"M1.5 5.5h13M1.5 8.3h13M1.5 11h13M6 2.5v11M10 2.5v11\" stroke=\"#3a5a8c\"/>",
	tablesBorders: `<rect x="1.5" y="4.5" width="10" height="10" fill="#fff" stroke="#3a5a8c"/><path d="M1.5 9.5h10M6.5 4.5v10" stroke="#3a5a8c"/><path d="M9 7l5-5.5 1.5 1.5-5 5.5-2.2.7z" fill="${j}" stroke="${M}"/>`,
	hyperlink: "<circle cx=\"7\" cy=\"7\" r=\"5.5\" fill=\"#bfe3ff\" stroke=\"#2a5d9a\"/><path d=\"M1.5 7h11M7 1.5c-2.6 3-2.6 8 0 11M7 1.5c2.6 3 2.6 8 0 11\" fill=\"none\" stroke=\"#2a5d9a\"/><path d=\"M9.5 15h3.2a1.6 1.6 0 000-3.2h-1.2M14 11.8\" fill=\"none\" stroke=\"#555\" stroke-width=\"1.2\"/><path d=\"M12.8 11.8H9.6a1.6 1.6 0 000 3.2\" fill=\"none\" stroke=\"#555\" stroke-width=\"1.2\"/>",
	expandAll: `${z(2, 2, 12, 1, 0, F)}${z(5, 5, 9, 1, 0, I)}${z(5, 8, 9, 1, 0, I)}${z(2, 11, 12, 1, 0, F)}${z(5, 14, 9, 1, 0, I)}`,
	showFormatting: `${R(1, 12, "A", 12, F, "bold", "italic")}${R(8, 13, "A", 8, O, "normal")}`,
	grid: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#888\"/><path d=\"M1.5 5.5h13M1.5 9.5h13M5.5 1.5v13M9.5 1.5v13\" stroke=\"#99a\" stroke-dasharray=\"1 1\"/>",
	grayscale: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#666\"/><path d=\"M2 14L14 2v12z\" fill=\"#555\"/><circle cx=\"6\" cy=\"6\" r=\"2.5\" fill=\"#aaa\"/>",
	help: `<circle cx="8" cy="8" r="6.5" fill="${k}" stroke="${O}"/>${R(5.3, 12, "?", 10, "#fff")}`,
	bold: R(3, 13, "B", 13, F, "900"),
	italic: R(4.5, 13, "I", 13, F, "bold", "italic"),
	underline: `${R(3.5, 11, "U", 11, F, "bold")}<path d="M3 14.5h10" stroke="${F}" stroke-width="1.2"/>`,
	shadowText: `${R(4.3, 13.3, "S", 13, "#aaa", "bold")}${R(3, 12, "S", 13, F, "bold")}`,
	alignLeft: z(2, 2, (e) => e % 2 ? 8 : 12, 5, 3),
	alignCenter: z(2, 2, 12, 1, 0) + z(4, 5, 8, 1, 0) + z(2, 8, 12, 1, 0) + z(4, 11, 8, 1, 0) + z(2, 14, 12, 1, 0),
	alignRight: z(2, 2, 12, 1, 0) + z(6, 5, 8, 1, 0) + z(2, 8, 12, 1, 0) + z(6, 11, 8, 1, 0) + z(2, 14, 12, 1, 0),
	justify: z(2, 2, 12, 5, 3),
	numbering: `${R(1, 6, "1", 5.5, O, "bold")}${R(1, 10.5, "2", 5.5, O, "bold")}${R(1, 15, "3", 5.5, O, "bold")}${z(6, 4, 9, 1, 0)}${z(6, 8.5, 9, 1, 0)}${z(6, 13, 9, 1, 0)}`,
	bullets: `<circle cx="3" cy="3.5" r="1.5" fill="${O}"/><circle cx="3" cy="8" r="1.5" fill="${O}"/><circle cx="3" cy="12.5" r="1.5" fill="${O}"/>${z(6, 3, 9, 1, 0)}${z(6, 7.5, 9, 1, 0)}${z(6, 12, 9, 1, 0)}`,
	growFont: `${R(1, 14, "A", 13, F)}<path d="M12 7V1.5M9.5 4l2.5-2.5L14.5 4" fill="none" stroke="${O}" stroke-width="1.3"/>`,
	shrinkFont: `${R(1, 14, "A", 10, F)}<path d="M12 1.5V7M9.5 4.5L12 7l2.5-2.5" fill="none" stroke="${O}" stroke-width="1.3"/>`,
	decIndent: `${z(6, 2, 8, 1, 0)}${z(6, 5, 8, 1, 0)}${z(6, 8, 8, 1, 0)}${z(2, 13, 12, 1, 0)}<path d="M4.5 3L1.5 6l3 3" fill="${O}" stroke="${O}"/>`,
	incIndent: `${z(6, 2, 8, 1, 0)}${z(6, 5, 8, 1, 0)}${z(6, 8, 8, 1, 0)}${z(2, 13, 12, 1, 0)}<path d="M1.5 3l3 3-3 3" fill="${O}" stroke="${O}"/>`,
	fontColor: `${R(3, 11, "A", 11, F)}<rect x="1" y="12.5" width="14" height="3" fill="var(--icon-swatch,#f00)"/>`,
	design: `<rect x="1.5" y="2.5" width="13" height="10" fill="#fff" stroke="#556"/><rect x="2" y="3" width="12" height="3" fill="${k}"/><path d="M3 8.5h7M3 10.5h5" stroke="#888"/><path d="M10.5 15l4-6" stroke="${j}" stroke-width="2"/>`,
	newSlide: `<rect x="1.5" y="3.5" width="11" height="9" fill="#fff" stroke="#556"/><path d="M3 5.5h8M3 8h6" stroke="#88a"/><circle cx="12.5" cy="3.5" r="3" fill="${j}" stroke="${M}"/><path d="M12.5 1.8v3.4M10.8 3.5h3.4" stroke="${M}"/>`,
	select: `<path d="M4 1.5v12l3-3 2.2 4.8 1.8-.8-2.2-4.8H13z" fill="#fff" stroke="${F}"/>`,
	line: `<path d="M2 14L14 2" stroke="${F}" stroke-width="1.3"/>`,
	arrowTool: `<path d="M2 14L13 3" stroke="${F}" stroke-width="1.3"/><path d="M8.5 2.5h5v5z" fill="${F}"/>`,
	rect: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="${F}"/>`,
	oval: `<ellipse cx="8" cy="8" rx="6.5" ry="5" fill="#fff" stroke="${F}"/>`,
	textbox: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="${F}"/>${R(3.6, 12, "A", 10, O)}${z(10, 5, 3, 3, 3, I)}`,
	vtextbox: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="${F}"/><g transform="rotate(90 8 8)">${R(3.6, 12, "A", 10, O)}</g>`,
	wordart: `<path d="M2 13l3.5-10h2.5l3.5 10" fill="none" stroke="${O}" stroke-width="2.2"/><path d="M4 9.5h6" stroke="${O}" stroke-width="2"/><path d="M10 13c2-6 3.5-8 5-11" fill="none" stroke="${j}" stroke-width="2"/>`,
	diagram: `<circle cx="8" cy="3.5" r="2.5" fill="${k}" stroke="${O}"/><circle cx="3" cy="12" r="2.5" fill="${P}" stroke="#1d6b25"/><circle cx="13" cy="12" r="2.5" fill="${j}" stroke="${M}"/><path d="M7 5.5l-3 4.5M9 5.5l3 4.5M5.5 12h5" stroke="#555"/>`,
	clipart: `<rect x="1.5" y="1.5" width="13" height="13" fill="#e9f3e3" stroke="#6a8f5a"/><circle cx="10.5" cy="5" r="2" fill="${j}"/><path d="M2 14l4.5-6 3 4 2-2 3 4z" fill="#4f9a3a"/><circle cx="4.5" cy="4.5" r="1.4" fill="${N}"/>`,
	picture: `<rect x="1.5" y="2.5" width="13" height="11" fill="#bfe1ff" stroke="#3a6a9a"/><path d="M2 13l4-5 3 3 2-2 3 4z" fill="#5a8f3a"/><circle cx="11" cy="5.5" r="1.6" fill="${j}"/>`,
	fillColor: `<path d="M3 7l5-5 5 5-5 5z" fill="#fff" stroke="${F}"/><path d="M13 7c1 1.8 2 2.8 2 3.6a1 1 0 01-2 0c0-.8 0-1.8 0-3.6z" fill="${k}"/><rect x="1" y="12.5" width="14" height="3" fill="var(--icon-swatch,#ff0)"/>`,
	lineColor: `<path d="M3 11L11 3l2 2-8 8H3z" fill="#fff" stroke="${F}"/><path d="M10 4l2 2" stroke="${F}"/><rect x="1" y="12.5" width="14" height="3" fill="var(--icon-swatch,#000)"/>`,
	lineStyle: `<path d="M2 3h12" stroke="${F}"/><path d="M2 6.5h12" stroke="${F}" stroke-width="2"/><path d="M2 11h12" stroke="${F}" stroke-width="3"/>`,
	dashStyle: `<path d="M2 3h12" stroke="${F}" stroke-dasharray="1 1"/><path d="M2 7.5h12" stroke="${F}" stroke-dasharray="3 2"/><path d="M2 12h12" stroke="${F}" stroke-dasharray="5 2 1 2"/>`,
	arrowStyle: `<path d="M2 4h10" stroke="${F}"/><path d="M10 2l4 2-4 2z" fill="${F}"/><path d="M4 12h10" stroke="${F}"/><path d="M6 10l-4 2 4 2z" fill="${F}"/>`,
	shadowStyle: `<rect x="4.5" y="4.5" width="10" height="10" fill="#888"/><rect x="1.5" y="1.5" width="10" height="10" fill="#fff" stroke="${F}"/>`,
	style3d: `<path d="M1.5 5.5h9v9h-9z" fill="#fff" stroke="${F}"/><path d="M1.5 5.5l4-4h9l-4 4zM10.5 5.5l4-4v9l-4 4z" fill="#aac" stroke="${F}"/>`,
	find: `${L(1, 1, 10, 14)}<circle cx="10" cy="9.5" r="3" fill="${A}" stroke="${F}"/><path d="M12.2 11.7l2.6 2.6" stroke="${F}" stroke-width="2"/>`,
	replace: `${R(1, 7, "ab", 7, F)}<path d="M8 3.5h4.5v6" fill="none" stroke="${O}" stroke-width="1.3"/><path d="M10.5 8l2 2.3 2-2.3" fill="none" stroke="${O}" stroke-width="1.3"/>${R(6, 15, "ac", 7, N)}`,
	symbol: R(2, 13, "Ω", 13, O),
	date: `<rect x="1.5" y="2.5" width="13" height="12" fill="#fff" stroke="#556"/><rect x="2" y="3" width="12" height="3" fill="${N}"/>${R(4, 13.5, "15", 7, F)}`,
	slideNumber: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/>${R(5, 11.5, "#", 9, O)}`,
	comment: "<path d=\"M1.5 2.5h13v8h-7l-3 3v-3h-3z\" fill=\"#fff6b0\" stroke=\"#a08a20\"/>",
	close: `<path d="M4 4l8 8M12 4l-8 8" stroke="${F}" stroke-width="1.6"/>`,
	properties: `${L(2, 1, 12, 14)}${z(4, 6, 7, 3, 2.5, I)}`,
	slideshow: `<rect x="1.5" y="1.5" width="13" height="9" fill="#fff" stroke="#556"/><rect x="2" y="2" width="12" height="2.5" fill="${k}"/><path d="M8 10.5v3M5 15l3-1.5 3 1.5" stroke="#556" fill="none"/>`,
	normalView: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><path d="M5.5 2.5v11M5.5 10.5h9" stroke="#556"/><rect x="2.3" y="3.3" width="2.5" height="2" fill="${A}"/><rect x="2.3" y="6.3" width="2.5" height="2" fill="${A}"/>`,
	sorterView: "<rect x=\"1.5\" y=\"2.5\" width=\"5\" height=\"4\" fill=\"#fff\" stroke=\"#556\"/><rect x=\"9.5\" y=\"2.5\" width=\"5\" height=\"4\" fill=\"#fff\" stroke=\"#556\"/><rect x=\"1.5\" y=\"9.5\" width=\"5\" height=\"4\" fill=\"#fff\" stroke=\"#556\"/><rect x=\"9.5\" y=\"9.5\" width=\"5\" height=\"4\" fill=\"#fff\" stroke=\"#556\"/>",
	notesView: `<rect x="3.5" y="1.5" width="9" height="13" fill="#fff" stroke="#556"/><rect x="5" y="3" width="6" height="4.5" fill="${A}" stroke="#88a"/>${z(5, 9.5, 6, 3, 1.7, I)}`,
	master: `<rect x="3.5" y="3.5" width="11" height="9" fill="#fff" stroke="#556"/><rect x="1.5" y="1.5" width="11" height="9" fill="#fff" stroke="#556"/><rect x="2" y="2" width="10" height="2.5" fill="${j}"/>`,
	zoom: `<circle cx="6.5" cy="6.5" r="5" fill="${A}" stroke="${F}"/><path d="M10 10l4.5 4.5" stroke="${F}" stroke-width="2.2"/><path d="M4 6.5h5M6.5 4v5" stroke="${O}" stroke-width="1.4"/>`,
	taskpane: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="9" y="2" width="5" height="12" fill="${A}"/><path d="M8.5 1.5v13" stroke="#556"/>`,
	ruler: "<rect x=\"0.5\" y=\"5.5\" width=\"15\" height=\"5\" fill=\"#fffbe0\" stroke=\"#a0904a\"/><path d=\"M3.5 5.5v2M6.5 5.5v3M9.5 5.5v2M12.5 5.5v3\" stroke=\"#a0904a\"/>",
	transition: `<rect x="1.5" y="3.5" width="8" height="7" fill="#fff" stroke="#556"/><rect x="6.5" y="5.5" width="8" height="7" fill="${A}" stroke="#556"/><path d="M12 1.5l1 2 2 .5-1.5 1.3.3 2-1.8-1-1.8 1 .3-2L9 4l2-.5z" fill="${j}" stroke="${M}" stroke-width=".6"/>`,
	animation: `<path d="M2 14l6-6" stroke="${O}" stroke-width="2"/><path d="M10 1.5l1.2 2.6 2.8.4-2 2 .5 2.8-2.5-1.4-2.5 1.4.5-2.8-2-2 2.8-.4z" fill="${j}" stroke="${M}" stroke-width=".7"/>`,
	hideSlide: `<rect x="1.5" y="2.5" width="13" height="10" fill="#fff" stroke="#556"/><path d="M2 13L14 2" stroke="${N}" stroke-width="1.5"/>`,
	rehearse: `<circle cx="8" cy="9" r="5.8" fill="#fff" stroke="${F}"/><path d="M8 9V5.5M8 9l2.5 1.5" stroke="${N}" stroke-width="1.3"/><rect x="6.5" y="1" width="3" height="2" fill="${F}"/>`,
	actionSettings: `<rect x="1.5" y="3.5" width="13" height="9" rx="1.5" fill="${A}" stroke="${O}"/><path d="M6 5.5l5 2.5-5 2.5z" fill="${O}"/>`,
	background: `<rect x="1.5" y="1.5" width="13" height="13" fill="url(#bgicon)" stroke="#556"/><defs><linearGradient id="bgicon" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#fff"/><stop offset="1" stop-color="${k}"/></linearGradient></defs>`,
	layout: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="3" y="3" width="10" height="2.5" fill="#aab"/><rect x="3" y="7" width="4.5" height="6" fill="${A}"/><rect x="8.5" y="7" width="4.5" height="6" fill="${A}"/>`,
	font: R(2, 13, "A", 13, O, "bold"),
	lineSpacing: `${z(7, 3, 8, 4, 3)}<path d="M3 1.5v13M1.5 3.5L3 1.5l1.5 2M1.5 12.5L3 14.5l1.5-2" fill="none" stroke="${O}"/>`,
	changeCase: `${R(.5, 11, "A", 10, F)}${R(7.5, 12, "a", 10, O, "bold")}`,
	setupShow: `<rect x="1.5" y="1.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M8 10.5v3M5 15l3-1.5 3 1.5" stroke="#556" fill="none"/><circle cx="8" cy="6" r="2.2" fill="none" stroke="${O}" stroke-width="1.4" stroke-dasharray="1.4 1"/>`,
	options: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><rect x="3" y="5" width="3" height="3" fill="#fff" stroke="${F}"/><path d="M3.5 6.5l1 1 1.5-2" stroke="${P}" fill="none"/>${z(7.5, 6.5, 5, 1, 0, I)}${z(3, 10.5, 9.5, 1, 0, I)}`,
	about: `<circle cx="8" cy="8" r="6.5" fill="${k}" stroke="${O}"/>${R(6.3, 12.6, "i", 10, "#fff")}`,
	delete: `<path d="M3 3l10 10M13 3L3 13" stroke="${N}" stroke-width="2.2" stroke-linecap="round"/>`,
	duplicate: `<rect x="1.5" y="1.5" width="9" height="7" fill="#fff" stroke="#556"/><rect x="5.5" y="7.5" width="9" height="7" fill="${A}" stroke="#556"/>`,
	selectAll: `<rect x="1.5" y="1.5" width="13" height="13" fill="none" stroke="${F}" stroke-dasharray="2 1"/><rect x="4" y="4" width="8" height="8" fill="${A}"/>`,
	clipboard: `<rect x="2.5" y="2.5" width="11" height="12.5" rx="1" fill="#c8964b" stroke="#7a5420"/><rect x="5.5" y="1.5" width="5" height="2.5" rx=".5" fill="#ddd" stroke="#666"/><rect x="4" y="5" width="8" height="8.5" fill="#fff"/>${z(5, 7, 6, 3, 2, I)}`,
	photoAlbum: "<rect x=\"1.5\" y=\"2.5\" width=\"13\" height=\"11\" fill=\"#7a4a2a\" stroke=\"#4a2a1a\"/><rect x=\"3\" y=\"4\" width=\"4.5\" height=\"3.5\" fill=\"#bfe1ff\"/><rect x=\"8.5\" y=\"4\" width=\"4.5\" height=\"3.5\" fill=\"#ffd9a0\"/><rect x=\"3\" y=\"8.5\" width=\"4.5\" height=\"3.5\" fill=\"#c9f0c0\"/><rect x=\"8.5\" y=\"8.5\" width=\"4.5\" height=\"3.5\" fill=\"#f0c0d8\"/>",
	group: `<rect x="1.5" y="1.5" width="13" height="13" fill="none" stroke="${I}" stroke-dasharray="2 1"/><rect x="3.5" y="3.5" width="5" height="4" fill="${A}" stroke="${O}"/><ellipse cx="10" cy="10.5" rx="3" ry="2.5" fill="${j}" stroke="${M}"/>`,
	ungroup: `<rect x="1.5" y="1.5" width="6" height="5" fill="${A}" stroke="${O}"/><ellipse cx="11" cy="11" rx="3.5" ry="3" fill="${j}" stroke="${M}"/>`,
	addShape: `<rect x="1.5" y="4.5" width="6" height="5" rx="1" fill="${A}" stroke="${O}"/><path d="M7.5 7h2" stroke="${O}"/><rect x="9.5" y="4.5" width="5" height="5" rx="1" fill="#fff" stroke="${O}" stroke-dasharray="1.5 1"/><path d="M12 11.5v4M10 13.5h4" stroke="${P}" stroke-width="1.6"/>`,
	resetGraphic: `<rect x="5.5" y="1.5" width="9" height="6" rx="1" fill="${A}" stroke="${O}"/><path d="M3 12a4.5 4.5 0 1 0 1.3-3.2" fill="none" stroke="${P}" stroke-width="1.6"/><path d="M1.5 7.5l3 1.5-0.5-3.2z" fill="${P}"/>`,
	toShapes: `<rect x="1.5" y="1.5" width="6" height="5" rx="1" fill="${A}" stroke="${O}"/><rect x="8.5" y="9.5" width="6" height="5" rx="1" fill="${A}" stroke="${O}"/><path d="M8 4h4.5v3.5M11 6l1.5 1.5L14 6" fill="none" stroke="${P}" stroke-width="1.2"/>`,
	bringFront: `<rect x="1.5" y="1.5" width="8" height="7" fill="#ddd" stroke="#888"/><rect x="6.5" y="7.5" width="8" height="7" fill="#ddd" stroke="#888"/><rect x="4.5" y="4.5" width="7" height="7" fill="${k}" stroke="${O}"/>`,
	sendBack: `<rect x="4.5" y="4.5" width="7" height="7" fill="${k}" stroke="${O}"/><rect x="1.5" y="1.5" width="6" height="5" fill="#ddd" stroke="#888"/><rect x="8.5" y="9.5" width="6" height="5" fill="#ddd" stroke="#888"/>`,
	bringForward: `<rect x="1.5" y="1.5" width="8" height="8" fill="#ddd" stroke="#888"/><rect x="6.5" y="6.5" width="8" height="8" fill="${k}" stroke="${O}"/>`,
	sendBackward: `<rect x="6.5" y="6.5" width="8" height="8" fill="${k}" stroke="${O}"/><rect x="1.5" y="1.5" width="8" height="8" fill="#ddd" stroke="#888"/>`,
	alignL: `<path d="M1.5 1v14" stroke="${F}"/><rect x="2.5" y="3.5" width="10" height="3" fill="${A}" stroke="${O}"/><rect x="2.5" y="9.5" width="6" height="3" fill="${A}" stroke="${O}"/>`,
	alignC: `<path d="M8 1v14" stroke="${F}"/><rect x="2.5" y="3.5" width="11" height="3" fill="${A}" stroke="${O}"/><rect x="5" y="9.5" width="6" height="3" fill="${A}" stroke="${O}"/>`,
	alignR: `<path d="M14.5 1v14" stroke="${F}"/><rect x="3.5" y="3.5" width="10" height="3" fill="${A}" stroke="${O}"/><rect x="7.5" y="9.5" width="6" height="3" fill="${A}" stroke="${O}"/>`,
	alignT: `<path d="M1 1.5h14" stroke="${F}"/><rect x="3.5" y="2.5" width="3" height="10" fill="${A}" stroke="${O}"/><rect x="9.5" y="2.5" width="3" height="6" fill="${A}" stroke="${O}"/>`,
	alignM: `<path d="M1 8h14" stroke="${F}"/><rect x="3.5" y="2.5" width="3" height="11" fill="${A}" stroke="${O}"/><rect x="9.5" y="5" width="3" height="6" fill="${A}" stroke="${O}"/>`,
	alignB: `<path d="M1 14.5h14" stroke="${F}"/><rect x="3.5" y="3.5" width="3" height="10" fill="${A}" stroke="${O}"/><rect x="9.5" y="7.5" width="3" height="6" fill="${A}" stroke="${O}"/>`,
	distH: `<path d="M1.5 1v14M14.5 1v14" stroke="${F}"/><rect x="3.5" y="4.5" width="3" height="7" fill="${A}" stroke="${O}"/><rect x="9.5" y="4.5" width="3" height="7" fill="${A}" stroke="${O}"/>`,
	distV: `<path d="M1 1.5h14M1 14.5h14" stroke="${F}"/><rect x="4.5" y="3.5" width="7" height="3" fill="${A}" stroke="${O}"/><rect x="4.5" y="9.5" width="7" height="3" fill="${A}" stroke="${O}"/>`,
	rotateL: `<rect x="7.5" y="5.5" width="7" height="9" fill="${A}" stroke="${O}"/>${dt("M2.5 9.5V6a3.5 3.5 0 013.5-3.5H8")}<path d="M1 8l1.5 2.4L4 8" fill="none" stroke="${O}" stroke-width="1.4"/>`,
	rotateR: `<rect x="1.5" y="5.5" width="7" height="9" fill="${A}" stroke="${O}"/>${dt("M13.5 9.5V6A3.5 3.5 0 0010 2.5H8")}<path d="M12 8l1.5 2.4L15 8" fill="none" stroke="${O}" stroke-width="1.4"/>`,
	freeRotate: `<rect x="4.5" y="4.5" width="7" height="7" fill="${A}" stroke="${O}" transform="rotate(20 8 8)"/><circle cx="8" cy="1.8" r="1.5" fill="#3c3"/><circle cx="3" cy="13" r="1.3" fill="#3c3"/><circle cx="13" cy="13" r="1.3" fill="#3c3"/>`,
	flipH: `<path d="M8 1v14" stroke="${F}" stroke-dasharray="1.5 1"/><path d="M6.5 3v10L1.5 13z" fill="${A}" stroke="${O}"/><path d="M9.5 3v10l5 0z" fill="#fff" stroke="${O}"/>`,
	flipV: `<path d="M1 8h14" stroke="${F}" stroke-dasharray="1.5 1"/><path d="M3 6.5h10L13 1.5z" fill="${A}" stroke="${O}"/><path d="M3 9.5h10l0 5z" fill="#fff" stroke="${O}"/>`,
	crop: `<path d="M4 1v11h11" fill="none" stroke="${F}" stroke-width="1.8"/><path d="M1 4h11v11" fill="none" stroke="${F}" stroke-width="1.8"/>`,
	moreContrast: `<circle cx="8" cy="8" r="6.5" fill="#fff" stroke="${F}"/><path d="M8 1.5a6.5 6.5 0 010 13z" fill="${F}"/><path d="M12 2v4M10 4h4" stroke="${N}" stroke-width="1.4"/>`,
	lessContrast: `<circle cx="8" cy="8" r="6.5" fill="#ddd" stroke="#777"/><path d="M8 1.5a6.5 6.5 0 010 13z" fill="#999"/><path d="M10 4h4" stroke="${N}" stroke-width="1.4"/>`,
	moreBright: `<circle cx="8" cy="8" r="3.5" fill="${j}" stroke="${M}"/><path d="M8 1v2M8 13v2M1 8h2M13 8h2M3 3l1.4 1.4M11.6 11.6L13 13M3 13l1.4-1.4M11.6 4.4L13 3" stroke="${M}"/><path d="M12.5 .5v3M11 2h3" stroke="${N}"/>`,
	lessBright: `<circle cx="8" cy="8" r="3.5" fill="#d8c070" stroke="#8a7a40"/><path d="M8 2v1.5M8 12.5V14M2 8h1.5M12.5 8H14" stroke="#8a7a40"/><path d="M11 2h3" stroke="${N}"/>`,
	colorPic: `<rect x="1.5" y="1.5" width="6" height="6" fill="${N}"/><rect x="8.5" y="1.5" width="6" height="6" fill="${P}"/><rect x="1.5" y="8.5" width="6" height="6" fill="${k}"/><rect x="8.5" y="8.5" width="6" height="6" fill="#999"/>`,
	resetPicture: "",
	formatPicture: `<rect x="1.5" y="2.5" width="10" height="9" fill="#bfe1ff" stroke="#3a6a9a"/><path d="M2 11l3-3.5 2 2 2-1.5 2 3z" fill="#5a8f3a"/><path d="M9 13l5-6 1.5 1.3-5 6-2 .5z" fill="${j}" stroke="${M}"/>`,
	transparentColor: `<path d="M2 14l6-6" stroke="${F}" stroke-width="2"/><path d="M8 8l3-3 2 2-3 3z" fill="#fff" stroke="${F}"/><rect x="9.5" y="1.5" width="5" height="5" fill="none" stroke="${F}" stroke-dasharray="1 1"/>`,
	bordersAll: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="${F}"/><path d="M8 1.5v13M1.5 8h13" stroke="${F}"/>`,
	bordersOut: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="${F}"/><path d="M8 2v12M2 8h12" stroke="#bbb" stroke-dasharray="1 1"/>`,
	bordersIn: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M8 1.5v13M1.5 8h13" stroke="${F}"/>`,
	bordersNone: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#bbb\" stroke-dasharray=\"1 1\"/><path d=\"M8 2v12M2 8h12\" stroke=\"#bbb\" stroke-dasharray=\"1 1\"/>",
	bordersTop: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M1.5 1.5h13" stroke="${F}" stroke-width="1.5"/>`,
	bordersBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M1.5 14.5h13" stroke="${F}" stroke-width="1.5"/>`,
	bordersLeft: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M1.5 1.5v13" stroke="${F}" stroke-width="1.5"/>`,
	bordersRight: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M14.5 1.5v13" stroke="${F}" stroke-width="1.5"/>`,
	rowAbove: `<rect x="1.5" y="7.5" width="13" height="7" fill="#fff" stroke="#556"/><path d="M1.5 11h13M6 7.5v7M10 7.5v7" stroke="#556"/><path d="M8 1v5M5.5 3.5h5" stroke="${P}" stroke-width="1.6"/>`,
	rowBelow: `<rect x="1.5" y="1.5" width="13" height="7" fill="#fff" stroke="#556"/><path d="M1.5 5h13M6 1.5v7M10 1.5v7" stroke="#556"/><path d="M8 10v5M5.5 12.5h5" stroke="${P}" stroke-width="1.6"/>`,
	colLeft: `<rect x="7.5" y="1.5" width="7" height="13" fill="#fff" stroke="#556"/><path d="M11 1.5v13M7.5 6h7M7.5 10h7" stroke="#556"/><path d="M1 8h5M3.5 5.5v5" stroke="${P}" stroke-width="1.6"/>`,
	colRight: `<rect x="1.5" y="1.5" width="7" height="13" fill="#fff" stroke="#556"/><path d="M5 1.5v13M1.5 6h7M1.5 10h7" stroke="#556"/><path d="M10 8h5M12.5 5.5v5" stroke="${P}" stroke-width="1.6"/>`,
	deleteRow: `<rect x="1.5" y="4.5" width="13" height="7" fill="#fff" stroke="#556"/><path d="M1.5 8h13" stroke="#556"/><path d="M4 2l8 12M12 2L4 14" stroke="${N}" stroke-width="1.6"/>`,
	deleteCol: `<rect x="4.5" y="1.5" width="7" height="13" fill="#fff" stroke="#556"/><path d="M8 1.5v13" stroke="#556"/><path d="M2 4l12 8M14 4L2 12" stroke="${N}" stroke-width="1.6"/>`,
	mergeCells: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M8 3.5v2M8 10.5v2" stroke="#556"/><path d="M3 8h3M10 8h3M5 6.5L6.5 8 5 9.5M11 6.5L9.5 8l1.5 1.5" fill="none" stroke="${O}" stroke-width="1.2"/>`,
	splitCells: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M8 3.5v9" stroke="#556"/><path d="M2.5 8h3M10.5 8h3M4.5 6.5L6 8 4.5 9.5M11.5 6.5L10 8l1.5 1.5" fill="none" stroke="${O}" stroke-width="1.2"/>`,
	alignTop: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${z(4, 4, 8, 2, 2.5, F)}`,
	alignMiddle: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${z(4, 6.5, 8, 2, 2.5, F)}`,
	alignBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${z(4, 9.5, 8, 2, 2.5, F)}`,
	distRows: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><path d="M1.5 6h13M1.5 10.5h13" stroke="#556"/><path d="M8 2.5v11M6.5 4L8 2.5 9.5 4M6.5 12L8 13.5 9.5 12" fill="none" stroke="${O}"/>`,
	distCols: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><path d="M6 1.5v13M10.5 1.5v13" stroke="#556"/><path d="M2.5 8h11M4 6.5L2.5 8 4 9.5M12 6.5L13.5 8 12 9.5" fill="none" stroke="${O}"/>`,
	editText: `${R(1, 12, "Abc", 8, O)}<path d="M9 14l5-6 1.5 1.3-5 6-2 .5z" fill="${j}" stroke="${M}"/>`,
	waGallery: `<rect x="1.5" y="1.5" width="6" height="6" fill="#fff" stroke="#556"/><rect x="8.5" y="1.5" width="6" height="6" fill="#fff" stroke="#556"/><rect x="1.5" y="8.5" width="6" height="6" fill="#fff" stroke="#556"/><rect x="8.5" y="8.5" width="6" height="6" fill="#fff" stroke="#556"/>${R(2.6, 6.6, "A", 6, O)}${R(9.6, 6.6, "A", 6, N)}${R(2.6, 13.6, "A", 6, P)}${R(9.6, 13.6, "A", 6, M)}`,
	waShape: `<path d="M1.5 12c2-8 11-8 13 0" fill="none" stroke="${O}" stroke-width="1.6"/>${R(4, 12, "abc", 6, F)}`,
	sameHeight: R(.5, 12, "Aa", 11, O),
	vertText: `${R(5, 6, "A", 6, O)}${R(5, 11, "b", 6, O)}${R(5, 16, "c", 6, O)}`,
	charSpacing: `${R(.5, 10, "AV", 9, F)}<path d="M1.5 13.5h13M3 12l-1.5 1.5L3 15M13 12l1.5 1.5L13 15" fill="none" stroke="${O}"/>`,
	promote: `<path d="M9 3L4 8l5 5" fill="none" stroke="${P}" stroke-width="2.2"/>`,
	demote: `<path d="M6 3l5 5-5 5" fill="none" stroke="${P}" stroke-width="2.2"/>`,
	moveUp: `<path d="M3 10l5-5 5 5" fill="none" stroke="${O}" stroke-width="2.2"/>`,
	moveDown: `<path d="M3 6l5 5 5-5" fill="none" stroke="${O}" stroke-width="2.2"/>`,
	collapse: `<path d="M3 7.5h10" stroke="${F}" stroke-width="2.2"/>`,
	expand: `<path d="M3 8h10M8 3v10" stroke="${F}" stroke-width="2.2"/>`,
	collapseAll: `${z(2, 4, 12, 1, 0)}${z(2, 11, 12, 1, 0)}<path d="M3 7.5h6" stroke="${F}" stroke-width="1.6"/>`,
	summary: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="2" y="2" width="12" height="2.5" fill="#aab"/><circle cx="4" cy="7.5" r="1" fill="${F}"/><circle cx="4" cy="10.5" r="1" fill="${F}"/>${z(6, 7.5, 6, 2, 3)}`,
	back: `<circle cx="8" cy="8" r="6.5" fill="${P}" stroke="#1d6b25"/><path d="M9.5 4.5L6 8l3.5 3.5" fill="none" stroke="#fff" stroke-width="2"/>`,
	forward: `<circle cx="8" cy="8" r="6.5" fill="${P}" stroke="#1d6b25"/><path d="M6.5 4.5L10 8l-3.5 3.5" fill="none" stroke="#fff" stroke-width="2"/>`,
	home: `<path d="M8 2L1.5 8H3.5v6h3.5v-4h2v4h3.5V8H14.5z" fill="${j}" stroke="${M}"/>`,
	ddArrow: `<path d="M4 6h8l-4 4.5z" fill="${F}"/>`,
	pen: `<path d="M2 14l1-4 8-8 3 3-8 8z" fill="#fff" stroke="${F}"/><path d="M2 14l1-4 3 3z" fill="${N}"/>`,
	menu: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/>${z(4, 6, 8, 3, 2.5, F)}`,
	showPrev: "<path d=\"M10.5 3L5 8l5.5 5\" fill=\"none\" stroke=\"#fff\" stroke-width=\"2.4\"/>",
	showNext: "<path d=\"M5.5 3l5.5 5-5.5 5\" fill=\"none\" stroke=\"#fff\" stroke-width=\"2.4\"/>",
	showPen: "<path d=\"M2 14l1-4 8-8 3 3-8 8z\" fill=\"none\" stroke=\"#fff\" stroke-width=\"1.4\"/>",
	showMenu: "<rect x=\"2\" y=\"3\" width=\"12\" height=\"10\" fill=\"none\" stroke=\"#fff\" stroke-width=\"1.4\"/><path d=\"M5 10l3-3 3 3\" fill=\"none\" stroke=\"#fff\" stroke-width=\"1.4\"/>",
	autoshapes: `<rect x="1.5" y="4.5" width="7" height="7" fill="${j}" stroke="${M}"/><circle cx="10.5" cy="9.5" r="4" fill="${A}" stroke="${O}"/>`,
	draw: `<path d="M3 13l8-8 2 2-8 8H3z" fill="#fff" stroke="${F}"/>`,
	freeform: `<path d="M2 12l3-8 4 6 2-5 3 7" fill="none" stroke="${F}" stroke-width="1.3" stroke-linejoin="round"/>`,
	scribble: `<path d="M1.5 10c2-6 3-6 4-2s2 4 3 0 2-6 3-2 2 4 3 2" fill="none" stroke="${F}" stroke-width="1.3"/>`,
	curve: `<path d="M2 13C3 2 10 2 14 6" fill="none" stroke="${F}" stroke-width="1.3"/>`,
	doubleArrow: `<path d="M3 13L13 3" stroke="${F}" stroke-width="1.3"/><path d="M8.5 2.5h5v5zM7.5 13.5h-5v-5z" fill="${F}"/>`,
	elbow: `<path d="M2 13h6V3h6" fill="none" stroke="${F}" stroke-width="1.3"/>`,
	insertSlides: `<rect x="1.5" y="1.5" width="10" height="8" fill="#fff" stroke="#556"/><rect x="4.5" y="6.5" width="10" height="8" fill="${A}" stroke="#556"/><path d="M9.5 9v4M7.5 11h4" stroke="${P}" stroke-width="1.5"/>`,
	outlineTxt: `${z(2, 3, 12, 1, 0)}${z(5, 6, 9, 1, 0, I)}${z(5, 9, 9, 1, 0, I)}${z(2, 12, 12, 1, 0)}`,
	movie: `<rect x="1.5" y="3.5" width="9" height="9" fill="#556" stroke="${F}"/><path d="M10.5 6.5l4-2v7l-4-2z" fill="#556" stroke="${F}"/>`,
	sound: `<path d="M2 6h3l4-3.5v11L5 10H2z" fill="${A}" stroke="${O}"/><path d="M11 5c1.5 1.5 1.5 4.5 0 6M12.8 3.5c2.5 2.5 2.5 6.5 0 9" fill="none" stroke="${O}"/>`,
	exit: `<rect x="1.5" y="1.5" width="8" height="13" fill="#fff" stroke="#556"/><path d="M7 8h7.5M12 5.5L14.5 8 12 10.5" fill="none" stroke="${N}" stroke-width="1.5"/>`,
	webPage: "<circle cx=\"8\" cy=\"8\" r=\"6.5\" fill=\"#bfe3ff\" stroke=\"#2a5d9a\"/><path d=\"M1.5 8h13M8 1.5c-2.6 3-2.6 10 0 13M8 1.5c2.6 3 2.6 10 0 13\" fill=\"none\" stroke=\"#2a5d9a\"/>",
	ct_table: "",
	ct_chart: "",
	ct_clipart: "",
	ct_picture: "",
	ct_diagram: "",
	ct_media: ""
}, V = (e) => L(2, 1, 12, 14) + (e || ""), ft = (e, t, n, r, i) => z(e, t, n, r, i, "#7a8aa6");
Object.assign(B, {
	strike: `${R(3, 12, "abc", 8, F, "normal")}<path d="M1.5 8.5h13" stroke="${N}" stroke-width="1.2"/>`,
	superscript: `${R(1, 14, "x", 11, F, "normal")}${R(9, 7, "2", 7, O)}`,
	subscript: `${R(1, 11, "x", 11, F, "normal")}${R(9, 15, "2", 7, O)}`,
	highlight: `<path d="M4 9.5l5.5-7 3 2.4-5.5 7H4z" fill="#fff" stroke="${F}"/><path d="M4 9.5h3l-1.5 2z" fill="${F}"/>`,
	paragraph: `<path d="M9.5 2v12M12 2v12M12.5 2.5H7.5a3 3 0 000 6h2" fill="none" stroke="${F}" stroke-width="1.4"/><path d="M7.5 2.5a3 3 0 000 6h2V2.5z" fill="${F}"/>`,
	showMarks: `<path d="M9.5 2v12M12 2v12M12.5 2.5H7.5a3 3 0 000 6h2" fill="none" stroke="${O}" stroke-width="1.4"/><path d="M7.5 2.5a3 3 0 000 6h2V2.5z" fill="${O}"/>`,
	docMap: `${L(1, 1, 14, 14)}<rect x="2" y="4" width="5" height="10" fill="${A}"/>${z(3, 6, 3, 3, 2.5, O)}${z(8, 5, 5, 4, 2.4, I)}`,
	columns: `${L(1, 1, 14, 14)}${z(3, 5, 4.5, 4, 2.4, "#556")}${z(9, 5, 4.5, 4, 2.4, "#556")}`,
	dropCap: `${R(1, 10, "A", 11, O)}${z(9, 3, 6, 2, 3, I)}${z(1, 13, 14, 1, 0, I)}${z(9, 9.5, 6, 1, 0, I)}`,
	headerFooter: `${L(2, 1, 12, 14)}<rect x="3.5" y="3" width="8" height="2" fill="${j}"/>${ft(4, 7, 7, 2, 2)}<rect x="3.5" y="12" width="8" height="1.6" fill="${j}"/>`,
	hfSwitch: `${L(2, 1, 12, 14)}<rect x="3.5" y="3" width="8" height="2" fill="${j}"/><path d="M7.5 6.5v5M5.5 9.5l2 2.2 2-2.2" fill="none" stroke="${O}" stroke-width="1.3"/><rect x="3.5" y="12" width="8" height="1.6" fill="${j}"/>`,
	linkPrev: `<rect x="1.5" y="5.5" width="7" height="5" rx="2.5" fill="none" stroke="${O}" stroke-width="1.5"/><rect x="7.5" y="5.5" width="7" height="5" rx="2.5" fill="none" stroke="${I}" stroke-width="1.5"/>`,
	pageNum: `${V(R(4.5, 12, "#", 9, O))}`,
	numPages: `${L(1, 1, 10, 12)}${L(5, 3, 10, 12)}${R(7.5, 13, "#", 8, O)}`,
	formatPageNum: `${V(R(3.5, 12, "#", 8, O))}<path d="M10 9l3.5-3.5 1.4 1.4L11.4 10.4l-1.8.4z" fill="${j}" stroke="${M}"/>`,
	time: `<circle cx="8" cy="8" r="6.5" fill="#fff" stroke="#556"/><path d="M8 4v4l3 2" fill="none" stroke="${F}" stroke-width="1.3"/>`,
	pageSetup: `${V()}<path d="M4.5 4.5h7v8h-7z" fill="none" stroke="${O}" stroke-dasharray="1.2 1"/>`,
	showDocText: `${V()}${ft(4, 6, 8, 4, 2)}<rect x="3" y="2.5" width="10" height="2" fill="${A}"/>`,
	footnote: `${V()}${ft(4, 4, 8, 3, 2)}<path d="M4 10.5h4" stroke="${F}"/>${R(4, 14.2, "1", 5, O)}${z(6.5, 13, 5, 1, 0, I)}`,
	trackChanges: `${V()}${z(4, 5, 8, 1, 0, I)}<path d="M4 8.5h8" stroke="${N}" stroke-width="1.3"/><path d="M4 11.5h6" stroke="${P}" stroke-width="1.3"/><path d="M10 14l4.5-4.5 1 1L11 15h-1z" fill="${j}" stroke="${M}"/>`,
	accept: `${V()}${ft(4, 5, 8, 3, 2)}<path d="M5 11l2.4 2.4 5.6-6" fill="none" stroke="${P}" stroke-width="2"/>`,
	reject: `${V()}${ft(4, 5, 8, 3, 2)}<path d="M5.5 8.5l6 6M11.5 8.5l-6 6" stroke="${N}" stroke-width="2"/>`,
	prevChange: `${V()}<path d="M5 9.5l3-3.5 3 3.5" fill="none" stroke="${O}" stroke-width="1.8"/>${z(4, 12, 8, 1, 0, N)}`,
	nextChange: `${V()}<path d="M5 6.5l3 3.5 3-3.5" fill="none" stroke="${O}" stroke-width="1.8"/>${z(4, 12, 8, 1, 0, N)}`,
	reviewingPane: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="2" y="9" width="12" height="5" fill="${A}"/>${z(3, 4, 10, 2, 2, I)}${z(3, 11, 9, 2, 1.6, O)}`,
	browseUp: `<path d="M3.5 7.5L8 3l4.5 4.5M3.5 12.5L8 8l4.5 4.5" fill="none" stroke="${F}" stroke-width="1.5"/>`,
	browseDown: `<path d="M3.5 3.5L8 8l4.5-4.5M3.5 8.5L8 13l4.5-4.5" fill="none" stroke="${F}" stroke-width="1.5"/>`,
	first: `<path d="M3.5 3v10" stroke="${O}" stroke-width="1.6"/><path d="M12.5 3L6 8l6.5 5z" fill="${O}"/>`,
	last: `<path d="M12.5 3v10" stroke="${O}" stroke-width="1.6"/><path d="M3.5 3L10 8l-6.5 5z" fill="${O}"/>`,
	printView: `${L(2, 1, 12, 14)}${ft(4, 4, 8, 5, 2)}`,
	webView: "<circle cx=\"8\" cy=\"8\" r=\"6.5\" fill=\"#bfe3ff\" stroke=\"#2a5d9a\"/><path d=\"M1.5 8h13M8 1.5c-2.6 3-2.6 10 0 13M8 1.5c2.6 3 2.6 10 0 13\" fill=\"none\" stroke=\"#2a5d9a\"/>",
	outlineView: `${z(2, 3, 12, 1, 0, F)}<rect x="1.5" y="2" width="1.5" height="1.5" fill="${O}"/>${z(5, 6.5, 9, 1, 0, I)}${z(5, 9.5, 9, 1, 0, I)}${z(2, 13, 12, 1, 0, F)}<rect x="1.5" y="12" width="1.5" height="1.5" fill="${O}"/>`,
	read: `<path d="M1.5 3.5c2-1 4.5-1 6.5.5v10c-2-1.5-4.5-1.5-6.5-.5zM14.5 3.5c-2-1-4.5-1-6.5.5v10c2-1.5 4.5-1.5 6.5-.5z" fill="#fff" stroke="${O}"/>${z(3, 6, 3.5, 3, 2, I)}${z(9.5, 6, 3.5, 3, 2, I)}`,
	thumbnails: `<rect x="1.5" y="1.5" width="5" height="6" fill="#fff" stroke="#556"/><rect x="1.5" y="8.5" width="5" height="6" fill="#fff" stroke="#556"/>${ft(9, 3, 6, 6, 2)}`,
	fullScreen: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><path d="M3.5 7V4.5H6M10 4.5h2.5V7M12.5 9v2.5H10M6 11.5H3.5V9" fill="none" stroke="${O}" stroke-width="1.3"/>`,
	stylesPane: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${R(2.5, 9, "A", 8, O)}${R(8, 9, "a", 8, N, "normal")}${z(3, 12, 10, 1, 0, I)}`,
	reveal: `${R(1, 11, "A", 11, F)}<circle cx="11" cy="9" r="3" fill="${A}" stroke="${F}"/><path d="M13 11.2l2 2.3" stroke="${F}" stroke-width="1.8"/>`,
	research: `<path d="M2 3c1.8-.8 3.8-.8 5.5.4V14c-1.7-1.2-3.7-1.2-5.5-.4z" fill="#fff" stroke="${O}"/><circle cx="11" cy="7" r="3" fill="${A}" stroke="${F}"/><path d="M13 9.2l2 2.5" stroke="${F}" stroke-width="1.8"/>`,
	wordCount: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/>${R(3, 11, "123", 7, O)}`,
	sortAsc: `${R(1, 7, "A", 6.5, O)}${R(1, 15, "Z", 6.5, O)}<path d="M12 2.5v11M9.5 11l2.5 2.6 2.5-2.6" fill="none" stroke="${F}" stroke-width="1.3"/>`,
	sortDesc: `${R(1, 7, "Z", 6.5, O)}${R(1, 15, "A", 6.5, O)}<path d="M12 2.5v11M9.5 11l2.5 2.6 2.5-2.6" fill="none" stroke="${F}" stroke-width="1.3"/>`,
	autoSum: `<path d="M12.5 3.5v-1h-9L8 8l-4.5 5.5h9v-1" fill="none" stroke="${F}" stroke-width="1.6"/>`,
	tableAutoFormat: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#3a5a8c"/><rect x="2" y="3" width="12" height="2.5" fill="#3a5a8c"/><rect x="2" y="8.3" width="12" height="2.5" fill="${A}"/><path d="M1.5 5.5h13M1.5 8.3h13M1.5 11h13M6 2.5v11M10 2.5v11" stroke="#3a5a8c"/>`,
	tableProps: `<rect x="1.5" y="2.5" width="11" height="10" fill="#fff" stroke="#3a5a8c"/><path d="M1.5 5.5h11M1.5 9h11M6 2.5v10" stroke="#3a5a8c"/><circle cx="12" cy="12" r="3" fill="${j}" stroke="${M}"/>`,
	deleteTable: `<rect x="1.5" y="2.5" width="11" height="10" fill="#fff" stroke="#3a5a8c"/><path d="M1.5 6h11M1.5 9.5h11M6 2.5v10" stroke="#3a5a8c"/><path d="M9.5 9.5l5 5M14.5 9.5l-5 5" stroke="${N}" stroke-width="1.8"/>`,
	textDir: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${R(3, 11, "A", 9, O)}<path d="M12 3.5v9M10 10.5l2 2.2 2-2.2" fill="none" stroke="${F}" stroke-width="1.2"/>`,
	eraser: "<path d=\"M2 11l6.5-7.5 5 4.3L9 13.5H5z\" fill=\"#f4b6c8\" stroke=\"#a03a5a\"/><path d=\"M5 13.5L2 11l3-3.4 5 4.3-1 1.6\" fill=\"#fff\" stroke=\"#a03a5a\"/>",
	demoteBody: `<path d="M2 3.5h5M2 7.5h5" stroke="${F}"/><path d="M9 5.5h5.5M12 3l2.5 2.5L12 8" fill="none" stroke="${P}" stroke-width="1.6"/>${z(2, 12, 12, 1, 0, I)}`,
	promoteH1: `<path d="M8 3h6M8 6.5h6" stroke="${F}"/><path d="M6.5 4.7H1.5M4 2.2L1.5 4.7 4 7.2" fill="none" stroke="${P}" stroke-width="1.6"/>${R(1, 15, "H1", 6.5, O)}`,
	updateTOC: `${V()}${ft(4, 4, 8, 4, 2)}<path d="M11.5 9.5a3 3 0 11-3-.2M8.5 7.5v2h2" fill="none" stroke="${P}" stroke-width="1.3"/>`,
	gotoTOC: `${V()}${z(4, 4, 8, 1, 0, O)}${ft(5, 7, 7, 3, 2)}<path d="M4 7l-1.5 1.5L4 10" fill="none" stroke="${N}"/>`,
	envelope: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M1.5 3.5L8 9l6.5-5.5" fill="none" stroke="#556"/><rect x="11" y="4.5" width="2.5" height="2.5" fill="${N}"/>`,
	mail: `<rect x="1.5" y="3.5" width="13" height="9" fill="#ffefb3" stroke="${M}"/><path d="M1.5 3.5L8 9l6.5-5.5" fill="none" stroke="${M}"/>`,
	labels: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="3" y="3" width="4.5" height="3" rx="1" fill="${A}" stroke="${O}"/><rect x="8.5" y="3" width="4.5" height="3" rx="1" fill="${A}" stroke="${O}"/><rect x="3" y="7.5" width="4.5" height="3" rx="1" fill="${A}" stroke="${O}"/><rect x="8.5" y="7.5" width="4.5" height="3" rx="1" fill="${A}" stroke="${O}"/>`,
	mailMerge: `${L(1, 1, 10, 12)}<rect x="6.5" y="7.5" width="8" height="6" fill="#ffefb3" stroke="${M}"/><path d="M6.5 7.5l4 3.2 4-3.2" fill="none" stroke="${M}"/>`,
	mmMain: `${V()}${ft(4, 5, 8, 4, 2)}<rect x="9" y="11" width="5" height="4" fill="${j}" stroke="${M}"/>`,
	mmRecipients: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><path d="M1.5 5.5h13M1.5 8.5h13M1.5 11h13M6 2.5v11" stroke="#99a"/><circle cx="3.6" cy="4" r=".9" fill="${O}"/>`,
	mmAddress: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/>${z(5, 7, 7, 3, 1.8, O)}`,
	mmGreeting: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/>${R(3, 11, "Dear", 5.5, O)}`,
	mmField: `<rect x="1.5" y="4.5" width="13" height="7" fill="${A}" stroke="${O}"/>${R(2.5, 10.2, "«»", 7, O, "normal")}`,
	mmView: `<rect x="1.5" y="4.5" width="13" height="7" fill="#fff" stroke="#556"/>${R(2.5, 10.4, "ABC", 6, O)}`,
	mmMergeNew: `${L(1, 1, 10, 12)}${L(5, 3, 10, 12)}<path d="M7 9h5M9.5 6.5v5" stroke="${P}" stroke-width="1.5"/>`,
	mmMergePrint: `<rect x="3.5" y="1.5" width="9" height="5" fill="#fff" stroke="#666"/><rect x="1.5" y="6.5" width="13" height="6" rx="1" fill="#b9c3cf" stroke="#555"/><rect x="3.5" y="10.5" width="9" height="4" fill="#ffefb3" stroke="${M}"/>`,
	templates: `${L(1, 1, 10, 12)}${L(5, 3, 10, 12)}<rect x="7" y="6" width="6" height="2" fill="${O}"/>${z(7, 10, 6, 2, 2, I)}`,
	sample: `${V()}${z(4, 4, 8, 1, 0, O)}${ft(4, 7, 8, 3, 2)}`,
	excel: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#1e7145\"/><path d=\"M1.5 5.5h13M1.5 9.5h13M5.5 1.5v13M10 1.5v13\" stroke=\"#7cb68f\"/><rect x=\"2\" y=\"2\" width=\"3.5\" height=\"3.5\" fill=\"#1e7145\"/>",
	drawing: `<rect x="1.5" y="6.5" width="7" height="7" fill="${A}" stroke="${O}"/><circle cx="10.5" cy="5.5" r="4" fill="${j}" stroke="${M}"/>`,
	permission: `<rect x="3.5" y="7.5" width="9" height="7" rx="1" fill="${j}" stroke="${M}"/><path d="M5.5 7.5V5a2.5 2.5 0 015 0v2.5" fill="none" stroke="#555" stroke-width="1.4"/>`,
	question: `<circle cx="8" cy="8" r="6.5" fill="#2a64c9" stroke="#163f86"/>${R(5.2, 12, "?", 10, "#fff")}`,
	info: `<circle cx="8" cy="8" r="6.5" fill="#2a64c9" stroke="#163f86"/>${R(6.5, 12.5, "i", 10, "#fff", "bold", "italic")}`,
	warn: `<path d="M8 1.5l7 12.5H1z" fill="${j}" stroke="${M}"/>${R(6.6, 12.5, "!", 9, F)}`,
	error: `<circle cx="8" cy="8" r="6.5" fill="${N}" stroke="#8a1b12"/><path d="M5.3 5.3l5.4 5.4M10.7 5.3l-5.4 5.4" stroke="#fff" stroke-width="1.8"/>`,
	firstLine: "<path d=\"M3 2h10L8 7z\" fill=\"#e8eef9\" stroke=\"#556\"/>",
	textWrap: `<path d="M1 2.5h14M1 5.5h4M1 8.5h4M1 11.5h4M1 14.5h14M11 5.5h4M11 8.5h4M11 11.5h4" stroke="#7a8aa6"/><rect x="6" y="4.5" width="4" height="8" fill="${j}" stroke="${M}"/>`,
	onePage: `${L(3, 1, 10, 14)}${ft(5, 5, 6, 5, 2)}`,
	multiPage: "<rect x=\"1.5\" y=\"1.5\" width=\"6\" height=\"6\" fill=\"#fff\" stroke=\"#5a6f8f\"/><rect x=\"8.5\" y=\"1.5\" width=\"6\" height=\"6\" fill=\"#fff\" stroke=\"#5a6f8f\"/><rect x=\"1.5\" y=\"8.5\" width=\"6\" height=\"6\" fill=\"#fff\" stroke=\"#5a6f8f\"/><rect x=\"8.5\" y=\"8.5\" width=\"6\" height=\"6\" fill=\"#fff\" stroke=\"#5a6f8f\"/>",
	shrink: `${L(1, 1, 10, 12)}<path d="M9 9.5l5 5M14 11.5v3h-3" fill="none" stroke="${O}" stroke-width="1.4"/><path d="M3 4.5h5M3 6.5h5M3 8.5h3" stroke="#7a8aa6"/>`
});
var H = (e, t, n, r, i, a, o) => {
	let s = `<rect x="${e + .5}" y="${t + .5}" width="${n}" height="${r}" fill="#fff" stroke="${o || "#5a6f8f"}"/>`;
	for (let a = 1; a < i; a++) s += `<path d="M${e + .5} ${t + .5 + r * a / i}h${n}" stroke="#9fb0cc"/>`;
	for (let i = 1; i < a; i++) s += `<path d="M${e + .5 + n * i / a} ${t + .5}v${r}" stroke="#9fb0cc"/>`;
	return s;
};
Object.assign(B, {
	mergeCenter: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/>${R(5.2, 11, "a", 8, F, "bold")}<path d="M1.5 8h2.5M12 8h2.5M3 6.5L4.5 8 3 9.5M13 6.5L11.5 8 13 9.5" fill="none" stroke="${O}"/>`,
	currency: `${R(3.5, 13, "$", 13, "#2a6a2a", "bold")}`,
	percent: `${R(1.5, 12.5, "%", 12, F, "bold")}`,
	comma: `${R(5.5, 10, ",", 16, F, "bold")}`,
	incDecimal: `${R(0, 7, ".0", 6.5, F, "bold")}${R(5, 15, ".00", 6.5, F, "bold")}<path d="M10 3.5h5M13 2l2 1.5-2 1.5" fill="none" stroke="${O}" stroke-width="1.2"/>`,
	decDecimal: `${R(0, 7, ".00", 6.5, F, "bold")}${R(7, 15, ".0", 6.5, F, "bold")}<path d="M1 12h5M4 10.5L6 12l-2 1.5" fill="none" stroke="${O}" stroke-width="1.2"/>`,
	fx: "<text x=\"1\" y=\"12.5\" font-size=\"13\" font-family=\"Times New Roman,Tinos,serif\" font-style=\"italic\" fill=\"#1a3f8a\">f</text><text x=\"6.5\" y=\"12.5\" font-size=\"10.5\" font-family=\"Times New Roman,Tinos,serif\" font-style=\"italic\" fill=\"#1a3f8a\">x</text>",
	filter: `<path d="M1.5 2.5h13l-5 6v5l-3 1.5v-6.5z" fill="${A}" stroke="${O}"/>`,
	filterOn: "<path d=\"M1.5 2.5h13l-5 6v5l-3 1.5v-6.5z\" fill=\"#ffd36b\" stroke=\"#a07c08\"/>",
	freeze: `${H(1, 1, 13, 13, 4, 4)}<path d="M1.5 5.5h13M5.5 1.5v13" stroke="#000" stroke-width="1.6"/>`,
	split: `${H(1, 1, 13, 13, 4, 4)}<path d="M1.5 8h13M8 1.5v13" stroke="#6a6a6a" stroke-width="2"/>`,
	insertRows: `${H(1, 1, 13, 13, 3, 3)}<rect x="2" y="6" width="12" height="4" fill="#ffd36b" stroke="#a07c08"/>`,
	insertCols: `${H(1, 1, 13, 13, 3, 3)}<rect x="6" y="2" width="4" height="12" fill="#ffd36b" stroke="#a07c08"/>`,
	insertCells: `${H(1, 1, 13, 13, 3, 3)}<rect x="5.8" y="5.8" width="4.6" height="4.6" fill="#ffd36b" stroke="#a07c08"/>`,
	insertSheet: `<path d="M2.5 1.5h8l3 3v10h-11z" fill="#fff" stroke="#3a7a3a"/>${H(4, 6, 8, 6, 2, 2, "#3a7a3a")}<path d="M12 0.5v4M10 2.5h4" stroke="#d33" stroke-width="1.4"/>`,
	deleteSheet: `<path d="M2.5 1.5h8l3 3v10h-11z" fill="#fff" stroke="#3a7a3a"/>${H(4, 6, 8, 6, 2, 2, "#3a7a3a")}<path d="M9 9l5 5M14 9l-5 5" stroke="#d33" stroke-width="1.6"/>`,
	formatCells: `${H(1, 1, 13, 13, 3, 3)}<rect x="5.8" y="5.8" width="4.6" height="4.6" fill="${k}"/>`,
	protect: "<rect x=\"3.5\" y=\"7.5\" width=\"9\" height=\"7\" rx=\"1\" fill=\"#e8c048\" stroke=\"#8a6a10\"/><path d=\"M5.5 7.5v-2a2.5 2.5 0 015 0v2\" fill=\"none\" stroke=\"#555\" stroke-width=\"1.5\"/>",
	tracePrec: `<circle cx="3.5" cy="4" r="2" fill="${k}"/><path d="M5 5.2l7 6" stroke="${O}" stroke-width="1.3"/><path d="M12.5 12.5l-3.4-.6 1.5-2.2z" fill="${O}"/>${H(10, 10, 5, 5, 1, 1)}`,
	traceDep: `${H(1, 1, 5, 5, 1, 1)}<path d="M5.5 5.5l6 6" stroke="${O}" stroke-width="1.3"/><circle cx="12.5" cy="12.5" r="2" fill="${k}"/><path d="M11.8 11.8l-3.2-.8 1-2.1z" fill="${O}"/>`,
	removeArrows: `<path d="M2 4l9 9" stroke="${O}" stroke-width="1.3"/><path d="M11.5 13.5l-3.2-.6 1.5-2.2z" fill="${O}"/><path d="M8 2l6 6M14 2L8 8" stroke="#d33" stroke-width="1.5"/>`,
	circleInvalid: "<rect x=\"4\" y=\"5.5\" width=\"8\" height=\"5\" fill=\"#fff\" stroke=\"#889\"/><ellipse cx=\"8\" cy=\"8\" rx=\"7\" ry=\"4.5\" fill=\"none\" stroke=\"#e00\" stroke-width=\"1.3\"/>",
	clearCircles: `<ellipse cx="7" cy="8" rx="6" ry="4" fill="none" stroke="#e00" stroke-width="1.2"/><path d="M10 10l5 5M15 10l-5 5" stroke="${O}" stroke-width="1.6"/>`,
	traceError: `<circle cx="8" cy="8" r="6" fill="#ffe1df" stroke="#d33"/>${R(6.3, 12, "!", 10, "#d33", "bold")}`,
	evaluate: `${R(.5, 11, "(fx)", 7, "#1a3f8a", "bold")}<path d="M3 13.5h10" stroke="${O}"/>`,
	watch: "<circle cx=\"8\" cy=\"8\" r=\"6\" fill=\"#fff\" stroke=\"#555\"/><path d=\"M8 8V4M8 8h3\" stroke=\"#000\" stroke-width=\"1.3\"/><circle cx=\"8\" cy=\"8\" r=\".9\" fill=\"#000\"/>",
	textToCols: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#5a6f8f"/><path d="M8 2.5v11" stroke="${O}" stroke-dasharray="1.5 1"/>${R(2.5, 10, "ab", 6.5, F, "normal")}${R(9.5, 10, "cd", 6.5, F, "normal")}`,
	subtotal: `${H(1, 1, 13, 13, 4, 2)}${R(7.6, 14, "Σ", 6.5, "#d33", "bold")}`,
	validation: `${H(1, 3, 10, 9, 2, 1)}<path d="M9 9.5l2 2.5 4-6" fill="none" stroke="${P}" stroke-width="1.8"/>`,
	goalSeek: "<circle cx=\"8\" cy=\"8\" r=\"6\" fill=\"#fff\" stroke=\"#d33\"/><circle cx=\"8\" cy=\"8\" r=\"3.5\" fill=\"#fff\" stroke=\"#d33\"/><circle cx=\"8\" cy=\"8\" r=\"1.3\" fill=\"#d33\"/>",
	chartWizard: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#888\"/><rect x=\"3\" y=\"8\" width=\"2.6\" height=\"6\" fill=\"#9999ff\" stroke=\"#336\"/><rect x=\"6.6\" y=\"4\" width=\"2.6\" height=\"10\" fill=\"#993366\" stroke=\"#336\"/><rect x=\"10.2\" y=\"6\" width=\"2.6\" height=\"8\" fill=\"#ffffcc\" stroke=\"#336\"/><path d=\"M12 0.8l.8 1.6 1.7.2-1.2 1.2.3 1.7-1.6-.8-1.6.8.3-1.7-1.2-1.2 1.7-.2z\" fill=\"#f5c842\" stroke=\"#9a7a12\" stroke-width=\".5\"/>",
	calcNow: "<rect x=\"2.5\" y=\"1.5\" width=\"11\" height=\"13\" rx=\"1\" fill=\"#dfe6f1\" stroke=\"#5a6f8f\"/><rect x=\"4\" y=\"3\" width=\"8\" height=\"3\" fill=\"#fff\" stroke=\"#5a6f8f\"/><path d=\"M4.5 8.5h2M8.5 8.5h3M4.5 11h2M8.5 11h3\" stroke=\"#555\" stroke-width=\"1.4\"/>",
	nameBox: `<rect x="1.5" y="4.5" width="13" height="7" fill="#fff" stroke="#5a6f8f"/>${R(3, 10.5, "A1", 6, F, "bold")}`,
	autoFilter: `<path d="M1.5 2.5h13l-5 6v5l-3 1.5v-6.5z" fill="${A}" stroke="${O}"/>`,
	sortDlg: `${R(.5, 7, "A", 6.5, O)}${R(.5, 15, "Z", 6.5, O)}<rect x="8" y="2" width="7" height="12" fill="#fff" stroke="#5a6f8f"/><path d="M9 5h5M9 8h5M9 11h5" stroke="#9fb0cc"/>`,
	pivot: `${H(1, 1, 13, 13, 3, 3)}<rect x="1.5" y="1.5" width="13" height="4" fill="${A}"/><rect x="1.5" y="1.5" width="4" height="13" fill="${A}"/>`,
	dataForm: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#ECE9D8\" stroke=\"#5a6f8f\"/><rect x=\"6\" y=\"3.5\" width=\"7\" height=\"2.5\" fill=\"#fff\" stroke=\"#7f9db9\"/><rect x=\"6\" y=\"7\" width=\"7\" height=\"2.5\" fill=\"#fff\" stroke=\"#7f9db9\"/><rect x=\"6\" y=\"10.5\" width=\"7\" height=\"2.5\" fill=\"#fff\" stroke=\"#7f9db9\"/><path d=\"M3 4.8h2M3 8.3h2M3 11.8h2\" stroke=\"#555\"/>",
	pageBreak: `${L(2, 0, 12, 7)}${L(2, 9, 12, 7)}<path d="M0.5 8h15" stroke="${O}" stroke-dasharray="2 1"/>`,
	pageBreakView: `${L(1, 1, 14, 14)}<path d="M1.5 8h13M8 1.5v13" stroke="${O}" stroke-width="1.5" stroke-dasharray="3 1.5"/>`,
	normalGrid: `${H(1, 1, 13, 13, 4, 3)}`,
	showFormulas: `${H(1, 1, 13, 13, 2, 2)}${R(2.2, 7, "=", 6, O, "bold")}`,
	tabColor: "<path d=\"M1.5 4.5h9l3 4-3 4h-9z\" fill=\"#fff\" stroke=\"#555\"/><rect x=\"1\" y=\"13\" width=\"14\" height=\"2.5\" fill=\"var(--icon-swatch,#3a6ad6)\"/>",
	bordersBottomDouble: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 12.5h14M1 14.5h14" stroke="${F}"/>`,
	bordersThickBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 14h14" stroke="${F}" stroke-width="2"/>`,
	bordersTopBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 1.5h14M1 14.5h14" stroke="${F}"/>`,
	bordersTopThickBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 1.5h14" stroke="${F}"/><path d="M1 14h14" stroke="${F}" stroke-width="2"/>`,
	bordersTopDoubleBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 1.5h14M1 12.5h14M1 14.5h14" stroke="${F}"/>`,
	bordersThickBox: `<rect x="2" y="2" width="12" height="12" fill="#fff" stroke="${F}" stroke-width="2"/>`,
	drawBorder: `<path d="M3 13l8-8 2 2-8 8H3z" fill="#fff" stroke="${F}"/><rect x="1.5" y="1.5" width="6" height="6" fill="none" stroke="${F}"/>`,
	sheetIcon: `<path d="M2.5 1.5h8l3 3v10h-11z" fill="#fff" stroke="#3a7a3a"/>${H(4, 5, 8, 8, 3, 2, "#3a7a3a")}`,
	rowHeight: `${H(3, 1, 11, 13, 3, 1)}<path d="M1.5 3v10M0.5 4.5L1.5 3l1 1.5M0.5 11.5l1 1.5 1-1.5" fill="none" stroke="${O}"/>`,
	colWidth: `${H(1, 3, 13, 11, 1, 3)}<path d="M3 1.5h10M4.5 0.5L3 1.5l1.5 1M11.5 0.5l1.5 1-1.5 1" fill="none" stroke="${O}"/>`,
	hyperlinkCell: `<path d="M6 10l4-4" stroke="${O}" stroke-width="1.6"/><path d="M7 5l1.5-1.5a2.5 2.5 0 013.5 3.5L10.5 8.5M9 11l-1.5 1.5a2.5 2.5 0 01-3.5-3.5L5.5 7.5" fill="none" stroke="#555" stroke-width="1.4"/>`,
	wrapText: `${z(2, 3, 12, 1, 0)}<path d="M2 7.5h9a2 2 0 010 4H8" fill="none" stroke="${F}"/><path d="M9 10l-1.5 1.5L9 13" fill="none" stroke="${F}"/>${z(2, 13, 5, 1, 0)}`,
	orientation: `${R(2, 14, "ab", 7, F, "normal")}<path d="M6 12L13 3" stroke="${O}" stroke-width="1.3"/><path d="M13.5 2.3l-.3 3-2.4-1.6z" fill="${O}"/>`
}), Object.assign(B, {
	bookmark: `${V()}<path d="M8.5 1.5v6.5l1.6-1.5 1.6 1.5V1.5z" fill="${k}" stroke="${O}" stroke-linejoin="round"/>`,
	crossRef: `${V()}${ft(4, 4.5, 7, 2, 2.5)}${dt("M4.5 11.5h6M8.5 9.5l2 2-2 2")}`,
	field: `<rect x="1.5" y="4.5" width="13" height="7" fill="#e4e4e4" stroke="${I}"/>${R(3.4, 10.4, "{ }", 6.5, F)}`,
	object: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><rect x="4.5" y="5.5" width="7" height="5" fill="${A}" stroke="${O}"/><path d="M4.5 10.5l2.5-3 1.5 1.5 1-1 2 2.5" fill="none" stroke="${P}"/>`,
	insertFile: `${L(4, 1, 11, 14)}${ft(6, 5, 6, 3, 2.5)}${dt("M0.8 10h5M4 8l2 2-2 2")}`,
	themes: `<rect x="1.5" y="1.5" width="13" height="13" rx="1.5" fill="#fff" stroke="#556"/><rect x="3" y="3" width="4.5" height="4.5" fill="${k}"/><rect x="8.5" y="3" width="4.5" height="4.5" fill="${P}"/><rect x="3" y="8.5" width="4.5" height="4.5" fill="${j}"/><rect x="8.5" y="8.5" width="4.5" height="4.5" fill="${N}"/>`,
	watermark: `${V()}<path d="M4.5 12l7-8" stroke="#b9c7df" stroke-width="2.4" stroke-linecap="round"/>`,
	hyphenation: `${R(.8, 11, "ab", 7, F, "normal")}<path d="M9.5 8.5h2.5" stroke="${O}" stroke-width="1.6"/>${R(12.4, 11, "c", 7, F, "normal")}`,
	tabStops: `<rect x="1.5" y="4.5" width="13" height="7" fill="#fff" stroke="#556"/><path d="M4 6v3.5h2.5M10 6v3.5h2.5" fill="none" stroke="${F}" stroke-width="1.2"/>`,
	toc: `${V()}<path d="M4 4.5h4M4 7.5h5M5 10.5h4" stroke="${F}"/><path d="M9 4.5h2.5M10 7.5h1.5M9.5 10.5h2" stroke="${I}" stroke-dasharray="0.7 0.8"/>`,
	endnote: `${V()}${ft(4, 4, 8, 3, 2)}<path d="M4 10.5h4" stroke="${F}"/>${R(4, 14.2, "i", 5, O)}${z(6.5, 13, 5, 1, 0, I)}`,
	caption: `<rect x="2.5" y="1.5" width="11" height="8" fill="${A}" stroke="${O}"/><path d="M4 8l2.5-3 2 2 1.5-1.5 2 2.5" fill="none" stroke="${P}"/><path d="M3 12.5h10M3 14.5h6" stroke="${F}"/>`,
	thesaurus: `<path d="M2.5 1.5h9.5v11H4a1.5 1.5 0 0 0-1.5 1.5z" fill="${A}" stroke="${O}"/><path d="M2.5 14a1.5 1.5 0 0 1 1.5-1.5h8v2H4a1.5 1.5 0 0 1-1.5-.5" fill="#fff" stroke="${O}"/>${R(5, 9.5, "A", 6.5, O)}`,
	language: `<circle cx="8" cy="8" r="6.2" fill="${A}" stroke="${O}"/><path d="M1.8 8h12.4M8 1.8c-2.6 3.2-2.6 9.2 0 12.4M8 1.8c2.6 3.2 2.6 9.2 0 12.4M3 4.8h10M3 11.2h10" fill="none" stroke="${O}" stroke-width=".8"/>`,
	compare: `${L(1, 1, 9, 11)}${L(6, 4, 9, 11)}${ft(8, 8, 4.5, 3, 2)}`,
	newWindow: `<rect x="1.5" y="2.5" width="11" height="9" fill="#fff" stroke="#556"/><path d="M1.5 4h11" stroke="${k}" stroke-width="2"/><circle cx="12" cy="12" r="3.3" fill="${P}"/><path d="M12 10v4M10 12h4" stroke="#fff" stroke-width="1.3"/>`,
	arrangeAll: `<rect x="1.5" y="1.5" width="13" height="6" fill="#fff" stroke="#556"/><path d="M1.5 2.8h13" stroke="${k}" stroke-width="1.6"/><rect x="1.5" y="8.5" width="13" height="6" fill="#fff" stroke="#556"/><path d="M1.5 9.8h13" stroke="${k}" stroke-width="1.6"/>`,
	macros: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><path d="M6 5.2v5.6L11 8z" fill="${P}" stroke="#1f6f28" stroke-linejoin="round"/>`,
	headingRows: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><rect x="2" y="3" width="12" height="3" fill="${k}"/><path d="M1.5 9.5h13M6 6v7.5M10 6v7.5" stroke="#556" stroke-width=".8"/>`,
	selectTable: `<rect x="2.5" y="3.5" width="11" height="9" fill="#fff" stroke="#556"/><path d="M2.5 6.5h11M2.5 9.5h11M6.5 3.5v9M10 3.5v9" stroke="#556" stroke-width=".7"/><rect x="0.5" y="1.5" width="15" height="13" fill="none" stroke="${O}" stroke-dasharray="1.5 1"/>`,
	splitTable: `<rect x="1.5" y="1.5" width="13" height="5" fill="#fff" stroke="#556"/><rect x="1.5" y="9.5" width="13" height="5" fill="#fff" stroke="#556"/><path d="M6 1.5v5M10 1.5v5M6 9.5v5M10 9.5v5" stroke="#556" stroke-width=".7"/><path d="M0.5 8h15" stroke="${N}" stroke-dasharray="1.5 1"/>`,
	autofit: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M6 3.5v9M10 3.5v9" stroke="#556" stroke-width=".7"/>${dt("M3 8h10M4.5 6.5L3 8l1.5 1.5M11.5 6.5L13 8l-1.5 1.5")}`,
	condFormat: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><path d="M1.5 5.5h13M1.5 10h13M6 1.5v13" stroke="#556" stroke-width=".7"/><rect x="7" y="2.5" width="6.5" height="2.2" fill="${P}"/><rect x="7" y="6.8" width="3.5" height="2.2" fill="${j}"/><rect x="7" y="11.2" width="5" height="2.2" fill="${N}"/>`,
	tableToText: `<rect x="1.5" y="1.5" width="6" height="6" fill="#fff" stroke="#556"/><path d="M4.5 1.5v6M1.5 4.5h6" stroke="#556" stroke-width=".7"/>${dt("M8.5 4.5h3M10.5 3l1.5 1.5-1.5 1.5")}${z(3, 10.5, 11, 3, 2)}`
}), B.ct_table = B.table, B.ct_chart = B.chart, B.ct_clipart = B.clipart, B.ct_picture = B.picture, B.ct_diagram = B.diagram, B.ct_media = B.movie, B.resetPicture = `${B.picture}<path d="M11.5 1.5a3.5 3.5 0 103.5 3.5" fill="none" stroke="${N}" stroke-width="1.3"/>`;
var pt = {
	raw: B,
	get(e, t) {
		let n = B[e];
		if (n == null) return "";
		let r = t || 16;
		return `<svg class="ico" width="${r}" height="${r}" viewBox="0 0 16 16" aria-hidden="true" focusable="false">${n}</svg>`;
	},
	app(e) {
		let t = e || 16;
		return `<svg class="appico" width="${t}" height="${t}" viewBox="0 0 16 16" aria-hidden="true">${L(2, 1, 12, 14)}${z(4.5, 5, 7, 4, 2, k)}</svg>`;
	},
	add(e) {
		Object.assign(B, e);
	},
	kit: {
		page: L,
		txt: R,
		lines: z,
		arrow: dt,
		pg: V,
		tl: ft,
		cellGrid: H,
		B: O,
		B2: k,
		LB: A,
		Y: j,
		YD: M,
		R: N,
		G: P,
		K: F,
		GR: I
	}
}, mt = (e, t) => pt.get(e, t), ht = "vibeoffice.look";
function gt() {
	try {
		let e = localStorage.getItem(ht);
		if (e === "paper" || e === "paper2016") return e;
	} catch {}
	return "classic";
}
function _t(e) {
	try {
		localStorage.setItem(ht, e);
	} catch {}
}
function vt(e) {
	let t = m(e || gt()), n = m(t.value === "paper2016" ? "ribbon" : "bars");
	return x(t, (e) => {
		n.value = e === "paper2016" ? "ribbon" : "bars", _t(e);
	}), {
		look: t,
		layout: n
	};
}
// ../voffice-shared/src/ui/VoMenu.vue?vue&type=script&setup=true&lang.ts
var yt = {
	key: 0,
	class: "m-sep"
}, bt = {
	key: 1,
	class: "m-head"
}, xt = ["onMouseenter", "onClick"], St = ["innerHTML"], Ct = { class: "m-lbl" }, wt = { class: "m-key" }, Tt = { class: "m-sub" }, Et = /* @__PURE__ */ s({
	__name: "VoMenu",
	props: {
		items: {},
		x: {},
		y: {},
		overDlg: { type: Boolean }
	},
	emits: ["close"],
	setup(o, { emit: s }) {
		let g = o, y = s, b = m(null), x = m(-1), ee = m(-1), S = m({
			x: 0,
			y: 0
		}), te = m({
			x: g.x,
			y: g.y
		}), re = (e) => !e.disabled && !e.sep && !e.head;
		function ie(e) {
			let t = g.items[e];
			t && re(t) && (t.sub?.length ? ae(e) : (y("close"), t.run?.()));
		}
		function ae(e) {
			let t = g.items[e];
			if (!t?.sub?.length || t.disabled) {
				ee.value = -1;
				return;
			}
			let n = b.value?.children[e];
			if (!n) return;
			let r = n.getBoundingClientRect();
			ee.value = e, S.value = {
				x: r.right - 2,
				y: r.top - 3
			};
		}
		function oe(e) {
			x.value = e;
			let t = g.items[e];
			t?.sub?.length && !t.disabled ? ae(e) : ee.value = -1;
		}
		function se(e) {
			let t = g.items.length;
			if (e.key === "Escape") y("close"), e.stopPropagation();
			else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
				let n = e.key === "ArrowDown" ? 1 : -1, r = x.value;
				for (let e = 0; e < t && (r = (r + n + t) % t, !re(g.items[r])); e++);
				x.value = r, ee.value = -1, e.preventDefault();
			} else e.key === "Enter" || e.key === " " ? (ie(x.value), e.preventDefault()) : e.key === "ArrowRight" ? (g.items[x.value]?.sub?.length && ae(x.value), e.preventDefault()) : e.key === "ArrowLeft" && (y("close"), e.preventDefault());
		}
		function ce(e) {
			b.value && !b.value.contains(e.target) && y("close");
		}
		f(async () => {
			await c();
			let e = b.value.getBoundingClientRect(), t = g.x, n = g.y;
			t + e.width > innerWidth - 4 && (t = Math.max(4, innerWidth - 4 - e.width)), n + e.height > innerHeight - 4 && (n = Math.max(4, g.y - e.height)), te.value = {
				x: t,
				y: n
			}, b.value.focus(), document.addEventListener("mousedown", ce, !0);
		}), d(() => document.removeEventListener("mousedown", ce, !0));
		let le = (e) => e.checked ? e.radio ? "●" : "✓" : "", ue = t(() => (e) => e ? mt(e) : "");
		return (t, s) => {
			let c = _("VoMenu", !0);
			return p(), i("div", {
				ref_key: "el",
				ref: b,
				class: l(["menu", { "over-dlg": o.overDlg }]),
				tabindex: "-1",
				role: "menu",
				style: u({
					left: te.value.x + "px",
					top: te.value.y + "px"
				}),
				onKeydown: se
			}, [(p(!0), i(e, null, h(o.items, (t, n) => (p(), i(e, { key: n }, [t.sep ? (p(), i("div", yt)) : t.head ? (p(), i("div", bt, v(t.head), 1)) : (p(), i("div", {
				key: 2,
				class: l(["m-item", {
					act: x.value === n,
					dis: t.disabled,
					bold: t.bold
				}]),
				role: "menuitem",
				onMouseenter: (e) => oe(n),
				onClick: ne((e) => ie(n), ["stop"])
			}, [
				a("span", { class: l(["m-ico", { on: t.checked && !t.icon }]) }, [t.icon ? (p(), i("span", {
					key: 0,
					innerHTML: ue.value(t.icon)
				}, null, 8, St)) : t.checked ? (p(), i("span", {
					key: 1,
					class: l(["m-check", { "m-radio": t.radio }])
				}, v(le(t)), 3)) : r("", !0)], 2),
				a("span", Ct, v(t.label), 1),
				a("span", wt, v(t.key || ""), 1),
				a("span", Tt, v(t.sub?.length ? "▶" : ""), 1)
			], 42, xt))], 64))), 128)), ee.value >= 0 && o.items[ee.value]?.sub ? (p(), n(c, {
				key: 0,
				items: o.items[ee.value].sub,
				x: S.value.x,
				y: S.value.y,
				"over-dlg": o.overDlg,
				onClose: s[0] ||= (e) => ee.value = -1
			}, null, 8, [
				"items",
				"x",
				"y",
				"over-dlg"
			])) : r("", !0)], 38);
		};
	}
}), Dt = [
	"onClick",
	"onMouseenter",
	"onKeydown"
], Ot = /* @__PURE__ */ s({
	__name: "VoMenuBar",
	props: { menus: {} },
	setup(t) {
		let a = t, o = m(-1), s = m({
			x: 0,
			y: 0
		}), c = m(null);
		function u(e, t) {
			if (o.value === e) {
				o.value = -1;
				return;
			}
			let n = t.currentTarget.getBoundingClientRect();
			s.value = {
				x: n.left,
				y: n.bottom
			}, o.value = e;
		}
		function d(e) {
			if (o.value >= 0 && o.value !== e) {
				let t = c.value?.children[e];
				if (t) {
					let e = t.getBoundingClientRect();
					s.value = {
						x: e.left,
						y: e.bottom
					};
				}
				o.value = e;
			}
		}
		return (t, f) => (p(), i("div", {
			ref_key: "bar",
			ref: c,
			class: "menubar",
			role: "menubar"
		}, [(p(!0), i(e, null, h(a.menus, (e, t) => (p(), i("div", {
			key: e.label,
			class: l(["mb-item", { open: o.value === t }]),
			role: "menuitem",
			tabindex: "0",
			onClick: (e) => u(t, e),
			onMouseenter: (e) => d(t),
			onKeydown: te((e) => u(t, e), ["enter"])
		}, v(e.label), 43, Dt))), 128)), o.value >= 0 ? (p(), n(Et, {
			key: 0,
			items: a.menus[o.value].items,
			x: s.value.x,
			y: s.value.y,
			onClose: f[0] ||= (e) => o.value = -1
		}, null, 8, [
			"items",
			"x",
			"y"
		])) : r("", !0)], 512));
	}
}), kt = { class: "toolbar" }, At = {
	key: 0,
	class: "tb-grip"
}, jt = {
	key: 0,
	class: "tb-sep"
}, Mt = [
	"value",
	"disabled",
	"readonly",
	"onFocus",
	"onKeydown",
	"onChange"
], Nt = ["onClick"], Pt = {
	key: 0,
	class: "tb-split"
}, Ft = ["title", "onClick"], It = ["innerHTML"], Lt = {
	key: 1,
	class: "tb-lbl"
}, Rt = ["onClick"], zt = ["title", "onClick"], Bt = ["innerHTML"], Vt = {
	key: 1,
	class: "tb-lbl"
}, Ht = /* @__PURE__ */ s({
	__name: "VoToolbar",
	props: {
		items: {},
		grip: { type: Boolean }
	},
	setup(t) {
		let o = m(null), s = m({
			x: 0,
			y: 0
		}), c = m([]), d = m(null);
		function f(e, t) {
			if (!e.menu?.length || e.disabled) return;
			let n = t.currentTarget.getBoundingClientRect();
			c.value = e.menu, s.value = {
				x: n.left,
				y: n.bottom
			}, o.value = e.id, t.stopPropagation();
		}
		function g(e) {
			e.disabled || e.run?.();
		}
		function _(e, t) {
			if (e.disabled || !e.items?.length) return;
			let n = t.currentTarget.closest(".combo").getBoundingClientRect();
			c.value = e.items, s.value = {
				x: n.left,
				y: n.bottom
			}, o.value = e.id;
		}
		function y(e, t) {
			t.key === "Enter" && (e.onChange?.(t.target.value), t.target.blur());
		}
		let b = (e) => e ? mt(e) : "";
		return (m, x) => (p(), i("div", kt, [
			t.grip === !1 ? r("", !0) : (p(), i("span", At)),
			(p(!0), i(e, null, h(t.items, (t, n) => (p(), i(e, { key: n }, [t.kind === "sep" ? (p(), i("span", jt)) : t.kind === "combo" ? (p(), i("div", {
				key: 1,
				class: l(["combo", {
					focus: d.value === t.id,
					dis: t.disabled
				}]),
				style: u({ width: (t.width || 120) + "px" })
			}, [a("input", {
				class: "combo-in",
				value: t.value,
				disabled: t.disabled,
				readonly: !t.editable,
				onFocus: (e) => d.value = t.id,
				onBlur: x[0] ||= (e) => d.value = null,
				onKeydown: (e) => y(t, e),
				onChange: (e) => t.onChange?.(e.target.value)
			}, null, 40, Mt), a("button", {
				class: "combo-btn",
				tabindex: "-1",
				onClick: (e) => _(t, e)
			}, [...x[2] ||= [a("span", { class: "dd-arrow" }, null, -1)]], 8, Nt)], 6)) : (p(), i(e, { key: 2 }, [t.menu?.length ? (p(), i("span", Pt, [a("button", {
				class: l(["tb-btn", {
					on: t.on,
					dis: t.disabled,
					"with-label": t.label
				}]),
				title: t.tip || t.label,
				onClick: (e) => g(t)
			}, [t.icon ? (p(), i("span", {
				key: 0,
				innerHTML: b(t.icon)
			}, null, 8, It)) : r("", !0), t.label ? (p(), i("span", Lt, v(t.label), 1)) : r("", !0)], 10, Ft), a("button", {
				class: "tb-dd",
				tabindex: "-1",
				onClick: (e) => f(t, e)
			}, [...x[3] ||= [a("span", { class: "dd-arrow" }, null, -1)]], 8, Rt)])) : (p(), i("button", {
				key: 1,
				class: l(["tb-btn", {
					on: t.on,
					dis: t.disabled,
					"with-label": t.label
				}]),
				title: t.tip || t.label,
				onClick: (e) => g(t)
			}, [t.icon ? (p(), i("span", {
				key: 0,
				innerHTML: b(t.icon)
			}, null, 8, Bt)) : r("", !0), t.label ? (p(), i("span", Vt, v(t.label), 1)) : r("", !0)], 10, zt))], 64))], 64))), 128)),
			o.value ? (p(), n(Et, {
				key: 1,
				items: c.value,
				x: s.value.x,
				y: s.value.y,
				onClose: x[1] ||= (e) => o.value = null
			}, null, 8, [
				"items",
				"x",
				"y"
			])) : r("", !0)
		]));
	}
}), Ut = { class: "statusbar" }, Wt = ["title", "onClick"], Gt = /* @__PURE__ */ s({
	__name: "VoStatusBar",
	props: { cells: {} },
	setup(t) {
		return (n, r) => (p(), i("div", Ut, [(p(!0), i(e, null, h(t.cells, (e, t) => (p(), i("div", {
			key: t,
			class: l(["sb-cell", {
				grow: e.grow,
				flag: e.flag,
				on: e.on,
				act: e.act
			}]),
			title: e.tip,
			onClick: (t) => e.run?.()
		}, v(e.text), 11, Wt))), 128)), g(n.$slots, "default")]));
	}
}), Kt = ["aria-label"], qt = { class: "dlg-ttl" }, Jt = { class: "dlg-body" }, Yt = {
	key: 0,
	class: "dlg-foot"
}, Xt = /* @__PURE__ */ s({
	__name: "VoDialog",
	props: {
		title: {},
		width: { default: 0 },
		modeless: {
			type: Boolean,
			default: !1
		},
		primary: {}
	},
	emits: ["close", "ok"],
	setup(e, { emit: t }) {
		let n = t, o = m(null), s = m(null), c = null;
		function h(e) {
			let t = o.value.getBoundingClientRect();
			c = {
				dx: e.clientX - t.left,
				dy: e.clientY - t.top
			}, s.value = {
				x: t.left,
				y: t.top
			}, window.addEventListener("mousemove", _), window.addEventListener("mouseup", y), e.preventDefault();
		}
		function _(e) {
			c && (s.value = {
				x: Math.max(0, Math.min(innerWidth - 60, e.clientX - c.dx)),
				y: Math.max(0, Math.min(innerHeight - 30, e.clientY - c.dy))
			});
		}
		function y() {
			c = null, window.removeEventListener("mousemove", _), window.removeEventListener("mouseup", y);
		}
		function b(e) {
			e.key === "Escape" && (n("close"), e.stopPropagation());
		}
		return f(() => {
			document.addEventListener("keydown", b, !0), (o.value?.querySelector(".dlg-body input, .dlg-body select, .dlg-body textarea, .dlg-body button"))?.focus();
		}), d(() => {
			document.removeEventListener("keydown", b, !0), y();
		}), (t, c) => (p(), i("div", { class: l(["dlg-overlay", { modeless: e.modeless }]) }, [a("div", {
			ref_key: "dlg",
			ref: o,
			class: "dlg",
			role: "dialog",
			"aria-label": e.title,
			style: u({
				width: e.width ? e.width + "px" : void 0,
				left: s.value ? s.value.x + "px" : "50%",
				top: s.value ? s.value.y + "px" : "50%",
				transform: s.value ? "none" : "translate(-50%, -50%)"
			})
		}, [
			a("div", {
				class: "dlg-title",
				onMousedown: h
			}, [a("span", qt, v(e.title), 1), a("button", {
				class: "dlg-x",
				"aria-label": "Close",
				onClick: c[0] ||= (e) => n("close")
			}, "✕")], 32),
			a("div", Jt, [g(t.$slots, "default")]),
			t.$slots.foot ? (p(), i("div", Yt, [g(t.$slots, "foot")])) : r("", !0)
		], 12, Kt)], 2));
	}
}), Zt = {
	class: "toast",
	role: "status"
}, Qt = /* @__PURE__ */ s({
	__name: "VoToast",
	props: {
		message: {},
		ms: { default: 4e3 }
	},
	emits: ["done"],
	setup(e, { emit: t }) {
		let n = e, r = t, a;
		return f(() => {
			a = setTimeout(() => r("done"), n.ms);
		}), d(() => clearTimeout(a)), (t, n) => (p(), i("div", Zt, [o(v(e.message), 1), g(t.$slots, "default")]));
	}
}), $t = { class: "busy" }, en = { class: "busy-box" }, tn = /* @__PURE__ */ s({
	__name: "VoBusy",
	props: { label: {} },
	setup(e) {
		return (t, n) => (p(), i("div", $t, [a("div", en, [n[0] ||= a("span", { class: "busy-spin" }, null, -1), a("span", null, v(e.label || "Working…"), 1)])]));
	}
}), nn = { class: "rb-bar" }, rn = { class: "rb-tabs" }, an = ["onClick"], on = { class: "rb-panelwrap" }, sn = { class: "rb-groups" }, cn = {
	key: 0,
	class: "tb-sep"
}, ln = {
	key: 1,
	class: "tb-split rb-large"
}, un = ["title", "onClick"], dn = ["innerHTML"], fn = {
	key: 1,
	class: "tb-lbl"
}, pn = ["onClick"], mn = ["title", "onClick"], hn = ["innerHTML"], gn = {
	key: 1,
	class: "tb-lbl"
}, _n = {
	key: 2,
	class: "dd-arrow"
}, vn = { class: "rb-label" }, yn = ["onClick"], bn = /* @__PURE__ */ s({
	__name: "VoRibbon",
	props: {
		tabs: {},
		modelValue: {}
	},
	emits: ["update:modelValue", "file"],
	setup(s, { emit: c }) {
		let u = s, d = c, f = m(u.modelValue || u.tabs[0]?.id || ""), g = m(!1), _ = m(!1), y = m([]), b = m({
			x: 0,
			y: 0
		}), x = m(!1), ee = t(() => u.tabs.find((e) => e.id === f.value) || u.tabs[0]);
		function S(e) {
			e === "file" ? d("file") : (f.value = e, d("update:modelValue", e), g.value && (_.value = !0));
		}
		function te(e) {
			e.disabled || e.run?.();
		}
		function ne(e, t) {
			if (!e.menu?.length || e.disabled) return;
			let n = t.currentTarget.getBoundingClientRect();
			y.value = e.menu, b.value = {
				x: n.left,
				y: n.bottom
			}, x.value = !0, t.stopPropagation();
		}
		let re = (e) => e ? mt(e, 24) : "", ie = (e) => e.kind === "button";
		return (t, c) => (p(), i("div", { class: l(["ribbon", {
			collapsed: g.value,
			peek: _.value
		}]) }, [
			a("div", nn, [a("div", rn, [a("button", {
				class: "rb-tab file",
				onClick: c[0] ||= (e) => S("file")
			}, "File"), (p(!0), i(e, null, h(s.tabs, (e) => (p(), i("button", {
				key: e.id,
				class: l(["rb-tab", {
					on: f.value === e.id,
					ctx: e.ctx
				}]),
				onClick: (t) => S(e.id)
			}, v(e.label), 11, an))), 128))]), a("button", {
				class: "rb-pin",
				title: "Collapse the ribbon",
				onClick: c[1] ||= (e) => {
					g.value = !g.value, _.value = !1;
				}
			}, "▴")]),
			a("div", on, [ee.value ? (p(), i("div", {
				key: 0,
				class: "rb-panel",
				onMouseleave: c[2] ||= (e) => _.value = !1
			}, [a("div", sn, [(p(!0), i(e, null, h(ee.value.groups, (t) => (p(), i("div", {
				key: t.label,
				class: "rb-group"
			}, [a("div", { class: l(["rb-body", { "rb-col": t.rows }]) }, [(p(!0), i(e, null, h(t.items, (t, n) => (p(), i(e, { key: n }, [t.kind === "sep" ? (p(), i("span", cn)) : ie(t) && t.menu?.length ? (p(), i("span", ln, [a("button", {
				class: l(["tb-btn", {
					on: t.on,
					dis: t.disabled
				}]),
				title: t.tip || t.label,
				onClick: (e) => te(t)
			}, [t.icon ? (p(), i("span", {
				key: 0,
				innerHTML: re(t.icon)
			}, null, 8, dn)) : r("", !0), t.label ? (p(), i("span", fn, v(t.label), 1)) : r("", !0)], 10, un), a("button", {
				class: "tb-dd",
				onClick: (e) => ne(t, e)
			}, [...c[4] ||= [a("span", { class: "dd-arrow" }, null, -1)]], 8, pn)])) : ie(t) ? (p(), i("button", {
				key: 2,
				class: l(["tb-btn rb-large", {
					on: t.on,
					dis: t.disabled,
					"tb-drop": t.menu
				}]),
				title: t.tip || t.label,
				onClick: (e) => t.menu?.length ? ne(t, e) : te(t)
			}, [
				t.icon ? (p(), i("span", {
					key: 0,
					innerHTML: re(t.icon)
				}, null, 8, hn)) : r("", !0),
				t.label ? (p(), i("span", gn, v(t.label), 1)) : r("", !0),
				t.menu?.length ? (p(), i("span", _n)) : r("", !0)
			], 10, mn)) : r("", !0)], 64))), 128))], 2), a("div", vn, [o(v(t.label) + " ", 1), t.launch ? (p(), i("button", {
				key: 0,
				class: "rb-launch",
				onClick: (e) => t.launch()
			}, "⌄", 8, yn)) : r("", !0)])]))), 128))])], 32)) : r("", !0)]),
			x.value ? (p(), n(Et, {
				key: 0,
				items: y.value,
				x: b.value.x,
				y: b.value.y,
				onClose: c[3] ||= (e) => x.value = !1
			}, null, 8, [
				"items",
				"x",
				"y"
			])) : r("", !0)
		], 2));
	}
}), xn = { class: "tabs-head" }, Sn = ["onClick"], Cn = { class: "tabs-body" }, wn = { class: "field wide" }, Tn = { class: "field wide" }, En = { class: "field wide" }, Dn = { class: "field wide" }, On = { class: "field wide" }, kn = { class: "field wide" }, An = { class: "field wide" }, jn = ["placeholder"], Mn = { class: "field wide" }, Nn = { class: "field wide" }, Pn = { class: "field wide" }, Fn = { class: "field wide" }, In = { class: "ck" }, Ln = { class: "field wide" }, Rn = {
	key: 0,
	class: "field wide"
}, zn = {
	key: 3,
	class: "field wide"
}, Bn = { class: "field wide" }, Vn = { class: "field wide" }, Hn = ["disabled"], Un = /* @__PURE__ */ s({
	__name: "VoOnlineDialog",
	props: {
		mode: { default: "open" },
		fileName: {}
	},
	emits: ["close", "submit"],
	setup(s, { emit: c }) {
		let u = s, d = c, f = m("webdav"), g = m({
			url: "",
			username: "",
			password: "",
			token: "",
			endpoint: "",
			bucket: "",
			key: "",
			region: "us-east-1",
			accessKeyId: "",
			secretAccessKey: "",
			sessionToken: "",
			forcePathStyle: !0,
			putUrl: "",
			postUrl: "",
			field: "file"
		}), _ = t(() => u.mode === "open" ? [
			["webdav", "WebDAV"],
			["s3", "S3"],
			["presigned", "Presigned URL"],
			["http", "HTTP URL"]
		] : [
			["webdav", "WebDAV"],
			["s3", "S3"],
			["presigned", "Presigned URL"],
			["post", "HTTP POST"]
		]), x = t(() => {
			let e = g.value;
			switch (f.value) {
				case "webdav": return !!e.url;
				case "s3": return !!(e.endpoint && e.bucket && e.key && e.accessKeyId && e.secretAccessKey);
				case "presigned": return !!e.url && (u.mode === "open" || !!e.putUrl);
				case "http": return !!e.url;
				case "post": return !!e.postUrl;
			}
		});
		function te() {
			let e = g.value, t;
			switch (f.value) {
				case "webdav":
					t = {
						kind: "webdav",
						url: e.url,
						username: e.username || void 0,
						password: e.password || void 0,
						token: e.token || void 0
					};
					break;
				case "s3":
					t = {
						kind: "s3",
						endpoint: e.endpoint,
						bucket: e.bucket,
						key: e.key,
						region: e.region || void 0,
						accessKeyId: e.accessKeyId,
						secretAccessKey: e.secretAccessKey,
						sessionToken: e.sessionToken || void 0,
						forcePathStyle: e.forcePathStyle
					};
					break;
				case "presigned":
					t = u.mode === "open" ? {
						kind: "presigned",
						url: e.url
					} : {
						kind: "presigned",
						url: e.url,
						putUrl: e.putUrl
					};
					break;
				case "http":
					t = {
						kind: "http",
						url: e.url
					};
					break;
				case "post": t = {
					kind: "post",
					url: e.postUrl,
					field: e.field || "file"
				};
			}
			d("submit", t);
		}
		return (t, c) => (p(), n(Xt, {
			title: s.mode === "open" ? "Open from Online Location" : "Save to Online Location",
			width: 460,
			onClose: c[18] ||= (e) => d("close")
		}, {
			foot: ee(() => [a("button", {
				class: "btn primary",
				disabled: !x.value,
				onClick: te
			}, v(s.mode === "open" ? "Open" : "Save"), 9, Hn), a("button", {
				class: "btn",
				onClick: c[17] ||= (e) => d("close")
			}, "Cancel")]),
			default: ee(() => [a("div", xn, [(p(!0), i(e, null, h(_.value, ([e, t]) => (p(), i("button", {
				key: e,
				class: l(["tab", { on: f.value === e }]),
				onClick: (t) => f.value = e
			}, v(t), 11, Sn))), 128))]), a("div", Cn, [f.value === "webdav" ? (p(), i(e, { key: 0 }, [
				a("div", wn, [c[19] ||= a("label", null, "URL", -1), S(a("input", {
					"onUpdate:modelValue": c[0] ||= (e) => g.value.url = e,
					type: "text",
					placeholder: "https://dav.example.com/files/report.docx",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.url]])]),
				a("div", Tn, [c[20] ||= a("label", null, "Username", -1), S(a("input", {
					"onUpdate:modelValue": c[1] ||= (e) => g.value.username = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.username]])]),
				a("div", En, [c[21] ||= a("label", null, "Password", -1), S(a("input", {
					"onUpdate:modelValue": c[2] ||= (e) => g.value.password = e,
					type: "password",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.password]])]),
				a("div", Dn, [c[22] ||= a("label", null, "Bearer token", -1), S(a("input", {
					"onUpdate:modelValue": c[3] ||= (e) => g.value.token = e,
					type: "text",
					placeholder: "(instead of username/password)",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.token]])])
			], 64)) : f.value === "s3" ? (p(), i(e, { key: 1 }, [
				a("div", On, [c[23] ||= a("label", null, "Endpoint", -1), S(a("input", {
					"onUpdate:modelValue": c[4] ||= (e) => g.value.endpoint = e,
					type: "text",
					placeholder: "https://s3.amazonaws.com",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.endpoint]])]),
				a("div", kn, [c[24] ||= a("label", null, "Bucket", -1), S(a("input", {
					"onUpdate:modelValue": c[5] ||= (e) => g.value.bucket = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.bucket]])]),
				a("div", An, [c[25] ||= a("label", null, "Object key", -1), S(a("input", {
					"onUpdate:modelValue": c[6] ||= (e) => g.value.key = e,
					type: "text",
					placeholder: s.fileName || "documents/report.docx",
					style: { flex: "1" }
				}, null, 8, jn), [[b, g.value.key]])]),
				a("div", Mn, [c[26] ||= a("label", null, "Region", -1), S(a("input", {
					"onUpdate:modelValue": c[7] ||= (e) => g.value.region = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.region]])]),
				a("div", Nn, [c[27] ||= a("label", null, "Access key ID", -1), S(a("input", {
					"onUpdate:modelValue": c[8] ||= (e) => g.value.accessKeyId = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.accessKeyId]])]),
				a("div", Pn, [c[28] ||= a("label", null, "Secret key", -1), S(a("input", {
					"onUpdate:modelValue": c[9] ||= (e) => g.value.secretAccessKey = e,
					type: "password",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.secretAccessKey]])]),
				a("div", Fn, [c[29] ||= a("label", null, "Session token", -1), S(a("input", {
					"onUpdate:modelValue": c[10] ||= (e) => g.value.sessionToken = e,
					type: "text",
					placeholder: "(optional)",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.sessionToken]])]),
				a("label", In, [S(a("input", {
					"onUpdate:modelValue": c[11] ||= (e) => g.value.forcePathStyle = e,
					type: "checkbox"
				}, null, 512), [[y, g.value.forcePathStyle]]), c[30] ||= o(" Path-style addressing (MinIO)", -1)])
			], 64)) : f.value === "presigned" ? (p(), i(e, { key: 2 }, [a("div", Ln, [c[31] ||= a("label", null, "GET URL", -1), S(a("input", {
				"onUpdate:modelValue": c[12] ||= (e) => g.value.url = e,
				type: "text",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.url]])]), s.mode === "save" ? (p(), i("div", Rn, [c[32] ||= a("label", null, "PUT URL", -1), S(a("input", {
				"onUpdate:modelValue": c[13] ||= (e) => g.value.putUrl = e,
				type: "text",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.putUrl]])])) : r("", !0)], 64)) : f.value === "http" ? (p(), i("div", zn, [c[33] ||= a("label", null, "URL", -1), S(a("input", {
				"onUpdate:modelValue": c[14] ||= (e) => g.value.url = e,
				type: "text",
				placeholder: "https://example.com/report.docx",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.url]])])) : (p(), i(e, { key: 4 }, [a("div", Bn, [c[34] ||= a("label", null, "POST URL", -1), S(a("input", {
				"onUpdate:modelValue": c[15] ||= (e) => g.value.postUrl = e,
				type: "text",
				placeholder: "https://example.com/upload",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.postUrl]])]), a("div", Vn, [c[35] ||= a("label", null, "Form field", -1), S(a("input", {
				"onUpdate:modelValue": c[16] ||= (e) => g.value.field = e,
				type: "text",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.field]])])], 64)), c[36] ||= a("p", { class: "tp-note" }, "The server must allow this page's origin (CORS). Credentials stay in this page; nothing is sent anywhere else.", -1)])]),
			_: 1
		}, 8, ["title"]));
	}
});
// src/engine/model.ts
function Wn(e, t) {
	if (!e.trim() || e.trim().length > 255 || !t.trim() || t.length > 32767) return;
	let n = () => `{${crypto.randomUUID().toUpperCase()}}`;
	return {
		id: n(),
		newPersonId: n(),
		author: e.trim(),
		text: t,
		date: (/* @__PURE__ */ new Date()).toISOString(),
		resolved: !1
	};
}
function Gn(e, t, n) {
	let r = e[0];
	if (!r?.id || r.parent || r.resolved) return;
	let i = Wn(t, n);
	if (i) return {
		...i,
		parent: r.id
	};
}
var Kn = (e) => {
	let t = "";
	for (e++; e > 0;) {
		let n = (e - 1) % 26;
		t = String.fromCharCode(65 + n) + t, e = Math.floor((e - 1) / 26);
	}
	return t;
}, qn = (e) => {
	let t = 0;
	for (let n of e.toUpperCase()) t = t * 26 + (n.charCodeAt(0) - 64);
	return t - 1;
}, U = (e, t) => Kn(t) + (e + 1);
function W(e) {
	let t = /^([A-Za-z]+)(\d+)$/.exec(e);
	return t ? {
		r: t[2] - 1,
		c: qn(t[1])
	} : null;
}
var Jn = (e) => ({
	threads: /* @__PURE__ */ new Map(),
	filteredRows: /* @__PURE__ */ new Set(),
	name: e,
	cells: /* @__PURE__ */ new Map(),
	merges: [],
	colWidths: /* @__PURE__ */ new Map(),
	rowHeights: /* @__PURE__ */ new Map(),
	defaultColWidth: 64,
	defaultRowHeight: 17,
	cf: [],
	dv: [],
	comments: /* @__PURE__ */ new Map(),
	print: { margins: {
		left: .75,
		right: .75,
		top: 1,
		bottom: 1,
		header: .5,
		footer: .5
	} },
	charts: [],
	links: [],
	hiddenRows: /* @__PURE__ */ new Set(),
	hiddenCols: /* @__PURE__ */ new Set()
}), Yn = () => ({
	sheets: [Jn("Sheet1")],
	styles: [{}],
	dxfs: [],
	names: [],
	active: 0
});
function Xn(e, t, n) {
	let r = n ? `'${n.replace(/'/g, "''")}'!` : "#REF!", i = (e) => e.replace(/"(?:[^"]|"")*"|'(?:[^']|'')+'!|(?<![\p{L}\p{N}_.\]])[\p{L}\p{N}_.]+!/gu, (e) => e.startsWith("\"") ? e : e.slice(0, -1).replace(/^'(.*)'$/, "$1").replace(/''/g, "'").toLowerCase() === t.toLowerCase() ? r : e);
	for (let t of e.names) t.ref = i(t.ref);
	for (let t of e.sheets) {
		for (let [e, n] of t.cells) n.f && t.cells.set(e, {
			...n,
			f: i(n.f)
		});
		for (let e of t.cf) e.formulas &&= e.formulas.map(i);
		for (let e of t.dv) e.f1 &&= i(e.f1), e.f2 &&= i(e.f2);
		for (let e of t.links) !e.target && e.location && (e.location = i(e.location));
		for (let e of t.charts) {
			let t = { ...e.formulaEdits };
			for (let n of e.series) for (let e of [
				"nameRef",
				"categories",
				"values"
			]) {
				let r = n[e];
				if (!r) continue;
				let a = i(r);
				a !== r && (t[r] = n[e] = a);
			}
			if (e.part && Object.keys(t).length) {
				for (let n of Object.keys(e.formulaEdits ?? {})) t[n] = i(e.formulaEdits[n]);
				e.formulaEdits = t;
			}
		}
	}
}
function Zn(e, t, n) {
	if (!e.sheets[t] || !n.trim() || n.length > 31 || /[\\/?*\[\]:]|^'|'$/.test(n) || e.sheets.some((e, r) => r !== t && e.name.toLowerCase() === n.toLowerCase())) return !1;
	Xn(e, e.sheets[t].name, n);
	for (let r of e.sheets) for (let i of r.reports ?? []) !i.external && i.sourceSheet?.toLowerCase() === e.sheets[t].name.toLowerCase() && (i.sourceSheet = n);
	return e.sheets[t].name = n, !0;
}
function Qn(e, t) {
	if (!e.sheets[t] || e.sheets.length < 2) return;
	let [n] = e.sheets.splice(t, 1);
	e.names = e.names.filter((e) => e.scope !== t);
	for (let n of e.names) n.scope != null && n.scope > t && n.scope--;
	Xn(e, n.name), e.active = Math.min(e.active > t ? e.active - 1 : e.active, e.sheets.length - 1);
}
function $n(e, t) {
	let n = JSON.stringify(t), r = e.styles.findIndex((e) => JSON.stringify(e) === n);
	return r >= 0 ? r : (e.styles.push(t), e.styles.length - 1);
}
function er(e, t, n) {
	return e.cells.get(U(t, n));
}
function tr(e, t, n, r) {
	let i = U(t, n);
	!r || r.v == null && !r.f && r.s == null ? e.cells.delete(i) : e.cells.set(i, r);
}
function nr(e, t, n) {
	if (!e) return "";
	if (e.t === "e") return String(e.v);
	let r = e.s == null ? void 0 : t.styles[e.s];
	return n(e.v, r?.numFmt);
}
var rr = (e) => ({
	externalSheets: e.externalSheets,
	sourceStyles: e.sourceStyles,
	sheets: e.sheets.map((e) => ({
		...e,
		reports: e.reports?.map((e) => ({ ...e })),
		cells: new Map([...e.cells].map(([e, t]) => [e, t.f ? { ...t } : t])),
		merges: e.merges.map((e) => ({ ...e })),
		colWidths: new Map(e.colWidths),
		rowHeights: new Map(e.rowHeights),
		cf: e.cf.map((e) => ({
			...e,
			formulas: e.formulas ? [...e.formulas] : void 0,
			ranges: e.ranges.map((e) => ({ ...e }))
		})),
		dv: e.dv.map((e) => ({
			...e,
			ranges: e.ranges.map((e) => ({ ...e }))
		})),
		comments: new Map([...e.comments].map(([e, t]) => [e, { ...t }])),
		threads: new Map([...e.threads].map(([e, t]) => [e, t.map((e) => ({ ...e }))])),
		links: e.links.map((e) => ({
			...e,
			ref: { ...e.ref }
		})),
		autoFilter: e.autoFilter ? {
			...e.autoFilter,
			ref: { ...e.autoFilter.ref },
			cols: e.autoFilter.cols.map((e) => ({
				...e,
				values: e.values ? [...e.values] : void 0,
				custom: e.custom ? {
					...e.custom,
					list: e.custom.list.map((e) => ({ ...e }))
				} : void 0
			}))
		} : void 0,
		hiddenRows: new Set(e.hiddenRows),
		filteredRows: new Set(e.filteredRows),
		hiddenCols: new Set(e.hiddenCols),
		frozen: e.frozen && { ...e.frozen },
		print: {
			...e.print,
			margins: { ...e.print.margins }
		},
		charts: e.charts.map((e) => ({
			...e,
			anchor: { ...e.anchor },
			series: e.series.map((e) => ({ ...e }))
		}))
	})),
	styles: e.styles.map((e) => ({ ...e })),
	dxfs: e.dxfs.map((e) => ({ ...e })),
	names: e.names.map((e) => ({ ...e })),
	active: e.active
});
// src/engine/wildcard.ts
function ir(e) {
	let t = [], n = Array.from(e.toUpperCase());
	for (let e = 0; e < n.length; e++) {
		let r = n[e];
		r === "~" && [
			"*",
			"?",
			"~"
		].includes(n[e + 1]) ? t.push(n[++e]) : r === "*" ? t.at(-1) !== null && t.push(null) : t.push(r === "?" ? void 0 : r);
	}
	return (e) => {
		let n = Array.from(e.toUpperCase()), r = 0, i = 0, a = -1, o = 0;
		for (; r < n.length;) if (t[i] === null) a = i++, o = r;
		else if (i < t.length && (t[i] === void 0 || t[i] === n[r])) r++, i++;
		else if (a >= 0) i = a + 1, r = ++o;
		else return !1;
		return i === t.length || i === t.length - 1 && t[i] === null;
	};
}
// src/engine/numfmt.ts
var ar = Date.UTC(1899, 11, 31);
function or(e) {
	let t = Math.floor(e);
	return new Date(ar + (t >= 60 ? t - 1 : t) * 864e5);
}
function sr(e) {
	let t = (Date.UTC(e.getFullYear(), e.getMonth(), e.getDate()) - ar) / 864e5;
	return t >= 60 ? t + 1 : t;
}
var cr = [
	"Jan",
	"Feb",
	"Mar",
	"Apr",
	"May",
	"Jun",
	"Jul",
	"Aug",
	"Sep",
	"Oct",
	"Nov",
	"Dec"
], lr = [
	"January",
	"February",
	"March",
	"April",
	"May",
	"June",
	"July",
	"August",
	"September",
	"October",
	"November",
	"December"
], ur = [
	"Sun",
	"Mon",
	"Tue",
	"Wed",
	"Thu",
	"Fri",
	"Sat"
];
function dr(e, t) {
	if (e == null) return "";
	if (typeof e == "boolean") return e ? "TRUE" : "FALSE";
	if (typeof e == "string") return e;
	let n = t || "General";
	return n === "General" ? fr(e) : n === "@" ? String(e) : pr(n) ? hr(e, n) : gr(e, n);
}
function fr(e) {
	if (!isFinite(e) || Number.isInteger(e) && Math.abs(e) < 1e11) return String(e);
	let t = e.toPrecision(11);
	return String(parseFloat(t));
}
function pr(e) {
	return !/[#0]/.test(e) && /[ymdhs]/i.test(e);
}
function mr(e, t) {
	return String(e).padStart(t, "0");
}
function hr(e, t) {
	let n = or(e), r = e - Math.floor(e), i = Math.round(r * 86400), a = Math.floor(i / 3600), o = Math.floor(i % 3600 / 60), s = i % 60, c = n.getUTCFullYear(), l = n.getUTCMonth(), u = Math.floor(e) === 60 ? 29 : n.getUTCDate(), d = n.getUTCDay(), f = "", p = 0, m = t;
	for (; p < m.length;) {
		let e = m[p], n = (e) => {
			let t = 0;
			for (; m[p + t] === e;) t++;
			return t;
		};
		if (e === "y" || e === "Y") {
			let t = n(e);
			p += t, f += t >= 3 ? String(c) : mr(c % 100, 2);
		} else if (e === "m" || e === "M") {
			let t = n(e);
			p += t, f.slice(-1), /h:?$/i.test(m.slice(0, p - t)) || /^:?s/i.test(m.slice(p)) ? f += t >= 2 ? mr(o, 2) : String(o) : f += t >= 4 ? lr[l] : t === 3 ? cr[l] : t === 2 ? mr(l + 1, 2) : String(l + 1);
		} else if (e === "d" || e === "D") {
			let t = n(e);
			p += t, f += t >= 4 || t === 3 ? ur[d] : t === 2 ? mr(u, 2) : String(u);
		} else if (e === "h" || e === "H") {
			let r = n(e);
			p += r;
			let i = /AM\/PM/i.test(t) ? a % 12 || 12 : a;
			f += r >= 2 ? mr(i, 2) : String(i);
		} else if (e === "s" || e === "S") {
			let t = n(e);
			p += t, f += t >= 2 ? mr(s, 2) : String(s);
		} else e === "A" && /^AM\/PM/i.test(m.slice(p)) ? (f += a < 12 ? "AM" : "PM", p += 5) : e === "a" && /^am\/pm/i.test(m.slice(p)) ? (f += a < 12 ? "am" : "pm", p += 5) : (f += e, p++);
	}
	return f;
}
function gr(e, t) {
	let n = t, r = !1;
	n.includes("%") && (r = !0, e *= 100, n = n.replace(/%/g, "")), n = n.replace(/\[[^\]]*\]/g, ""), n = n.split(";")[0];
	let i = n.indexOf("."), a = i >= 0 ? n.slice(i + 1) : "", o = (a.match(/[0#]/g) || []).length, s = /,/.test(i >= 0 ? n.slice(0, i) : n), c = ((i >= 0 ? n.slice(0, i) : n).match(/^[^0#,]*/) || [""])[0].replace(/"/g, ""), l = (a.match(/[^0#]*$/) || [""])[0].replace(/"/g, "") + (r ? "%" : ""), u = Math.abs(e).toFixed(o);
	if (s) {
		let [e, t] = u.split(".");
		u = e.replace(/\B(?=(\d{3})+(?!\d))/g, ",") + (t ? "." + t : "");
	}
	return (e < 0 ? "-" : "") + c + u + l;
}
// src/engine/formula.ts
function _r(e, t, n) {
	return e.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|(?<![\p{L}\p{N}_.])([$]?)([a-zA-Z]{1,3})([$]?)([1-9]\d*)(?![\p{L}\p{N}_.!(])/gu, (e, r, i, a, o) => {
		if (!i) return e;
		let s = qn(i), c = Number(o) - 1;
		if (s >= 16384 || c >= 1048576) return e;
		let l = r ? s : s + n, u = a ? c : c + t;
		return l < 0 || l >= 16384 || u < 0 || u >= 1048576 ? "#REF!" : `${r}${Kn(l)}${a}${u + 1}`;
	});
}
var G = class {
	code;
	constructor(e) {
		this.code = e;
	}
	toString() {
		return this.code;
	}
}, vr = () => new G("#DIV/0!"), K = () => new G("#VALUE!"), yr = () => new G("#REF!"), br = () => new G("#NAME?"), xr = () => new G("#N/A"), Sr = () => new G("#NUM!");
function Cr(e) {
	let t = [], n = 0, r = e.length;
	for (; n < r;) {
		let i = e[n];
		if (i === " " || i === "	" || i === "\n") n++;
		else if (i === "#") {
			let r = /^#(?:REF!(?:\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)?|VALUE!|DIV\/0!|NAME\?|N\/A|NUM!|NULL!)/i.exec(e.slice(n));
			if (!r) throw K();
			t.push({
				t: "ident",
				v: r[0].toUpperCase().startsWith("#REF!") ? "#REF!" : r[0]
			}), n += r[0].length;
		} else if (i === "\"") {
			let i = "";
			for (n++; n < r;) if (e[n] === "\"") {
				if (e[n + 1] === "\"") i += "\"", n += 2;
				else {
					n++;
					break;
				}
			} else i += e[n++];
			t.push({
				t: "str",
				v: i
			});
		} else if (/[0-9.]/.test(i)) {
			let i = "";
			for (; n < r && /[0-9.]/.test(e[n]);) i += e[n++];
			if (e[n] === "e" || e[n] === "E") for (i += e[n++], (e[n] === "+" || e[n] === "-") && (i += e[n++]); n < r && /[0-9]/.test(e[n]);) i += e[n++];
			t.push({
				t: "num",
				v: i
			});
		} else if (i === "[") {
			let r = /^\[\d+\][\p{L}\p{N}_.]+![\p{L}\p{N}_.$]+/u.exec(e.slice(n));
			if (!r) throw K();
			t.push({
				t: "ident",
				v: r[0]
			}), n += r[0].length;
		} else if (i === "'") {
			let r = /^'(?:[^']|'')+'![\p{L}\p{N}_.$]+/u.exec(e.slice(n));
			if (!r) throw K();
			t.push({
				t: "ident",
				v: r[0]
			}), n += r[0].length;
		} else if (/[\p{L}_$]/u.test(i)) {
			let i = "";
			for (; n < r && /[\p{L}\p{N}_.$!]/u.test(e[n]);) i += e[n++];
			t.push({
				t: "ident",
				v: i
			});
		} else if (i === "<" && e[n + 1] === ">") t.push({
			t: "op",
			v: "<>"
		}), n += 2;
		else if (i === "<" && e[n + 1] === "=") t.push({
			t: "op",
			v: "<="
		}), n += 2;
		else if (i === ">" && e[n + 1] === "=") t.push({
			t: "op",
			v: ">="
		}), n += 2;
		else if ("+-*/^&=<>%,():".includes(i)) t.push({
			t: i === "(" ? "lp" : i === ")" ? "rp" : i === "," ? "comma" : i === ":" ? "colon" : "op",
			v: i
		}), n++;
		else throw K();
	}
	return t;
}
function wr(e) {
	let t = e.toUpperCase();
	if (t === "TRUE") return {
		k: "bool",
		v: !0
	};
	if (t === "FALSE") return {
		k: "bool",
		v: !1
	};
	if (/^#(DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|NULL!)$/.test(t)) return {
		k: "err",
		v: t
	};
	let n, r = e, i = e.lastIndexOf("!");
	i >= 0 && (n = e.slice(0, i).replace(/^'(.*)'$/, "$1").replace(/''/g, "'"), r = e.slice(i + 1));
	let a = r.replace(/\$/g, ""), o = /^([A-Za-z]+)(\d+)$/.exec(a);
	if (o && qn(o[1]) < 16384 && +o[2] >= 1 && +o[2] <= 1048576) {
		let e = /^(\$?)([A-Za-z]+)(\$?)(\d+)$/.exec(r);
		return {
			k: "ref",
			ref: {
				r: o[2] - 1,
				c: qn(o[1]),
				sheet: n,
				absR: e?.[3] === "$",
				absC: e?.[1] === "$"
			}
		};
	}
	return null;
}
var Tr = {
	"=": 1,
	"<>": 1,
	"<": 1,
	">": 1,
	"<=": 1,
	">=": 1,
	"&": 2,
	"+": 3,
	"-": 3,
	"*": 4,
	"/": 4,
	"^": 5
};
function Er(e) {
	let t = Cr(e), n = 0, r = () => t[n], i = () => t[n++];
	function a(e) {
		let t = o();
		for (;;) {
			let n = r();
			if (!n || n.t !== "op" || !(n.v in Tr) || Tr[n.v] < e) break;
			let o = i().v, s = a(Tr[o] + (o === "^" ? 0 : 1));
			t = {
				k: "bin",
				op: o,
				a: t,
				b: s
			};
		}
		return t;
	}
	function o() {
		let e = r();
		return e && e.t === "op" && (e.v === "-" || e.v === "+") ? (i(), {
			k: "un",
			op: e.v,
			a: o()
		}) : s();
	}
	function s() {
		let e = c();
		for (; r() && r().t === "op" && r().v === "%";) i(), e = {
			k: "pct",
			a: e
		};
		return e;
	}
	function c() {
		let e = i();
		if (!e) throw K();
		if (e.t === "num") return {
			k: "num",
			v: parseFloat(e.v)
		};
		if (e.t === "str") return {
			k: "str",
			v: e.v
		};
		if (e.t === "lp") {
			let e = a(1);
			if (i()?.t !== "rp") throw K();
			return e;
		}
		if (e.t === "ident") {
			if (r() && r().t === "lp") {
				i();
				let t = [];
				if (r() && r().t !== "rp") for (;;) {
					if (r()?.t === "comma" || r()?.t === "rp") {
						let n = e.v.toUpperCase().replace(/^_XLFN\./, "");
						if (n !== "XLOOKUP" && n !== "XMATCH") throw K();
						let r = n === "XLOOKUP" ? 4 : 2;
						if (t.length < r - 1 || t.length < 2) throw K();
						t.push(t.length === r - 1 ? {
							k: "err",
							v: "#N/A"
						} : {
							k: "num",
							v: t.length === r ? 0 : 1
						});
					} else t.push(a(1));
					if (r()?.t !== "comma") break;
					i();
				}
				if (i()?.t !== "rp") throw K();
				return {
					k: "call",
					name: e.v.toUpperCase(),
					args: t
				};
			}
			if (r() && r().t === "colon") {
				i();
				let t = i(), n = wr(e.v), r = t && t.t === "ident" ? wr(t.v) : null;
				if (n && n.k === "ref" && r && r.k === "ref") {
					let e = n.ref, t = r.ref;
					return {
						k: "range",
						range: {
							r1: Math.min(e.r, t.r),
							c1: Math.min(e.c, t.c),
							r2: Math.max(e.r, t.r),
							c2: Math.max(e.c, t.c),
							sheet: e.sheet,
							absR1: e.r <= t.r ? e.absR : t.absR,
							absC1: e.c <= t.c ? e.absC : t.absC,
							absR2: e.r >= t.r ? e.absR : t.absR,
							absC2: e.c >= t.c ? e.absC : t.absC
						}
					};
				}
				throw yr();
			}
			let t = wr(e.v);
			if (t) return t;
			let n = e.v.lastIndexOf("!"), o = n >= 0 ? e.v.slice(0, n).replace(/^'(.*)'$/, "$1").replace(/''/g, "'") : void 0, s = n >= 0 ? e.v.slice(n + 1) : e.v;
			if (s && !/^[0-9]/.test(s)) return {
				k: "name",
				name: s,
				sheet: o
			};
			throw br();
		}
		throw K();
	}
	let l = a(1);
	if (n < t.length) throw K();
	return l;
}
function q(e) {
	if (e instanceof G) return e;
	if (Array.isArray(e)) return e.length ? q(e[0]) : K();
	if (typeof e == "number") return e;
	if (typeof e == "boolean") return +!!e;
	if (e === "") return 0;
	let t = Number(e);
	return isNaN(t) ? K() : t;
}
function J(e) {
	return e instanceof G ? e : Array.isArray(e) ? e.length ? J(e[0]) : K() : typeof e == "boolean" ? e ? "TRUE" : "FALSE" : String(e);
}
function Dr(e) {
	if (e instanceof G) return e;
	if (Array.isArray(e)) return e.length ? Dr(e[0]) : K();
	if (typeof e == "boolean") return e;
	if (typeof e == "number") return e !== 0;
	if (e === "TRUE") return !0;
	if (e === "FALSE") return !1;
	let t = Number(e);
	return isNaN(t) ? K() : t !== 0;
}
var Y = (e) => e instanceof G;
function X(e) {
	return Array.isArray(e) ? e.flatMap(X) : [e];
}
function Or(e) {
	let t = [];
	for (let n of X(e)) typeof n == "number" ? t.push(n) : typeof n == "string" && n !== "" && !isNaN(Number(n)) ? t.push(Number(n)) : typeof n == "boolean" && t.push(+!!n);
	return t;
}
function kr(e, t) {
	if (e.k === "range") return e.range;
	if (e.k === "ref") {
		let { r: t, c: n, sheet: r } = e.ref;
		return {
			r1: t,
			r2: t,
			c1: n,
			c2: n,
			sheet: r
		};
	}
	if (e.k !== "call") return K();
	let n = e.args;
	if (e.name === "INDIRECT" && n.length && n.length <= 2) {
		let e = J(Ar(n[0], t));
		if (Y(e)) return e;
		let r = !n[1] || Dr(Ar(n[1], t));
		if (Y(r)) return r;
		let i = e;
		if (!r) {
			let n = e.lastIndexOf("!") + 1, r = e.slice(n).split(":");
			if (r.length > 2) return yr();
			let a = (e, t) => e ? e.startsWith("[") ? t + Number(e.slice(1, -1)) : Number(e) - 1 : t, o = [];
			for (let e of r) {
				let n = /^R(\[[+-]?\d+\]|\d+)?C(\[[+-]?\d+\]|\d+)?$/i.exec(e);
				if (!n) return yr();
				let r = a(n[1], t.current?.r ?? 0), i = a(n[2], t.current?.c ?? 0);
				if (r < 0 || r >= 1048576 || i < 0 || i >= 16384) return yr();
				o.push(Kn(i) + (r + 1));
			}
			i = e.slice(0, n) + o.join(":");
		}
		try {
			let e = Er(i);
			return e.k === "ref" || e.k === "range" ? kr(e, t) : yr();
		} catch {
			return yr();
		}
	}
	if (e.name !== "OFFSET" || n.length < 3 || n.length > 5) return K();
	let r = kr(n[0], t);
	if (Y(r)) return r;
	let i = [];
	for (let e of n.slice(1)) {
		let n = q(Ar(e, t));
		if (Y(n)) return n;
		if (!Number.isFinite(n)) return K();
		i.push(Math.trunc(n));
	}
	let [a, o, s = r.r2 - r.r1 + 1, c = r.c2 - r.c1 + 1] = i, l = r.r1 + a, u = r.c1 + o, d = l + s - 1, f = u + c - 1;
	return s <= 0 || c <= 0 || l < 0 || u < 0 || d >= 1048576 || f >= 16384 ? yr() : {
		r1: l,
		c1: u,
		r2: d,
		c2: f,
		sheet: r.sheet
	};
}
function Ar(e, t) {
	switch (e.k) {
		case "num": return e.v;
		case "str": return e.v;
		case "bool": return e.v;
		case "err": return new G(e.v);
		case "ref": return t.get(e.ref);
		case "range": return t.range(e.range);
		case "pct": {
			let n = q(Ar(e.a, t));
			return Y(n) ? n : n / 100;
		}
		case "un": {
			let n = q(Ar(e.a, t));
			return Y(n) ? n : e.op === "-" ? -n : n;
		}
		case "bin": {
			let n = Ar(e.a, t), r = Ar(e.b, t);
			if (Y(n)) return n;
			if (Y(r)) return r;
			if (e.op === "&") {
				let e = J(n), t = J(r);
				return Y(e) ? e : Y(t) ? t : e + t;
			}
			if ([
				"=",
				"<>",
				"<",
				">",
				"<=",
				">="
			].includes(e.op)) return jr(n, r, e.op);
			let i = q(n), a = q(r);
			if (Y(i)) return i;
			if (Y(a)) return a;
			switch (e.op) {
				case "+": return i + a;
				case "-": return i - a;
				case "*": return i * a;
				case "/": return a === 0 ? vr() : i / a;
				case "^": {
					let e = i ** +a;
					return isNaN(e) ? Sr() : e;
				}
			}
			return K();
		}
		case "call":
			if (e.name === "ROW" || e.name === "COLUMN") {
				if (e.args.length > 1) return K();
				if (!e.args.length) return 1 + (e.name === "ROW" ? t.current?.r ?? 0 : t.current?.c ?? 0);
				let n = kr(e.args[0], t);
				return Y(n) ? n : 1 + (e.name === "ROW" ? n.r1 : n.c1);
			}
			if (e.name === "OFFSET" || e.name === "INDIRECT") {
				let n = kr(e, t);
				return Y(n) ? n : n.r1 === n.r2 && n.c1 === n.c2 ? t.get({
					r: n.r1,
					c: n.c1,
					sheet: n.sheet
				}) : t.range(n);
			}
			return zr(e.name, e.args.map((e) => Ar(e, t)), t);
		case "name": {
			let n = t.name?.(e.name, e.sheet);
			return n ? Ar(n, t) : br();
		}
	}
}
function jr(e, t, n) {
	(e === "" || e == null) && (e = typeof t == "string" ? "" : typeof t != "boolean" && 0), (t === "" || t == null) && (t = typeof e == "string" ? "" : typeof e != "boolean" && 0);
	let r = typeof e == "number", i = typeof t == "number", a = typeof e == "string", o = typeof t == "string", s = typeof e == "boolean", c = typeof t == "boolean", l;
	if (r && i) l = e - t;
	else if (a && o) l = e.toLowerCase() === t.toLowerCase() ? 0 : e.localeCompare(t);
	else if (s && c) l = e === t ? 0 : e ? 1 : -1;
	else {
		let n = (e) => typeof e == "number" ? 0 : typeof e == "string" ? 1 : 2;
		l = n(e) - n(t);
	}
	switch (n) {
		case "=": return l === 0;
		case "<>": return l !== 0;
		case "<": return l < 0;
		case ">": return l > 0;
		case "<=": return l <= 0;
		case ">=": return l >= 0;
	}
	return K();
}
var Mr = (e) => {
	for (let t of X(e)) if (Y(t)) return t;
	return null;
}, Nr = {
	SUM: (e) => Mr(e) || Or(e).reduce((e, t) => e + t, 0),
	AVERAGE: (e) => {
		let t = Mr(e);
		if (t) return t;
		let n = Or(e);
		return n.length ? n.reduce((e, t) => e + t, 0) / n.length : vr();
	},
	MIN: (e) => {
		let t = Or(e);
		return t.length ? Math.min(...t) : 0;
	},
	MAX: (e) => {
		let t = Or(e);
		return t.length ? Math.max(...t) : 0;
	},
	COUNT: (e) => Or(e).length,
	COUNTA: (e) => X(e).filter((e) => e !== "" && e != null).length,
	COUNTBLANK: (e) => X(e).filter((e) => e === "" || e == null).length,
	PRODUCT: (e) => {
		let t = Or(e);
		return t.length ? t.reduce((e, t) => e * t, 1) : 0;
	},
	SUMPRODUCT: (e) => {
		let t = e.map((e) => X(e)), n = Math.max(...t.map((e) => e.length), 0), r = 0;
		for (let e = 0; e < n; e++) {
			let n = 1;
			for (let r of t) {
				let t = q(r[e] ?? 0);
				if (Y(t)) return t;
				n *= t;
			}
			r += n;
		}
		return r;
	},
	ROUND: (e) => {
		let t = q(e[0]), n = q(e[1] ?? 0);
		if (Y(t) || Y(n)) return K();
		let r = 10 ** n;
		return Math.round(t * r) / r;
	},
	ROUNDUP: (e) => {
		let t = q(e[0]), n = q(e[1] ?? 0);
		if (Y(t) || Y(n)) return K();
		let r = 10 ** n;
		return (t < 0 ? -1 : 1) * Math.ceil(Math.abs(t) * r) / r;
	},
	ROUNDDOWN: (e) => {
		let t = q(e[0]), n = q(e[1] ?? 0);
		if (Y(t) || Y(n)) return K();
		let r = 10 ** n;
		return (t < 0 ? -1 : 1) * Math.floor(Math.abs(t) * r) / r;
	},
	INT: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : Math.floor(t);
	},
	MOD: (e) => {
		let t = q(e[0]), n = q(e[1]);
		return Y(t) || Y(n) ? K() : n === 0 ? vr() : t - n * Math.floor(t / n);
	},
	ABS: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : Math.abs(t);
	},
	SIGN: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : Math.sign(t);
	},
	POWER: (e) => {
		let t = q(e[0]), n = q(e[1]);
		if (Y(t) || Y(n)) return K();
		let r = t ** +n;
		return isNaN(r) ? Sr() : r;
	},
	SQRT: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : t < 0 ? Sr() : Math.sqrt(t);
	},
	EXP: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : Math.exp(t);
	},
	LN: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : t <= 0 ? Sr() : Math.log(t);
	},
	LOG: (e) => {
		let t = q(e[0]), n = q(e[1] ?? 10);
		return Y(t) || Y(n) ? K() : t <= 0 ? Sr() : Math.log(t) / Math.log(n);
	},
	LOG10: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : t <= 0 ? Sr() : Math.log10(t);
	},
	SIN: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : Math.sin(t);
	},
	COS: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : Math.cos(t);
	},
	TAN: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : Math.tan(t);
	},
	PI: () => Math.PI,
	RAND: () => Math.random(),
	RANDBETWEEN: (e) => {
		let t = q(e[0]), n = q(e[1]);
		return Y(t) || Y(n) ? K() : Math.floor(t + Math.random() * (n - t + 1));
	},
	TODAY: () => sr(/* @__PURE__ */ new Date()),
	NOW: () => sr(/* @__PURE__ */ new Date()) + Rr(/* @__PURE__ */ new Date()),
	DATE: (e) => {
		let t = q(e[0]), n = q(e[1]), r = q(e[2]);
		if (Y(t) || Y(n) || Y(r)) return K();
		if (t < 0 || t >= 1e4) return Sr();
		let i = Math.trunc(t) + (t < 1900 ? 1900 : 0), a = sr(new Date(i, Math.trunc(n) - 1, 1)) + Math.trunc(r) - 1;
		return a >= 0 && a <= 2958465 ? a : Sr();
	},
	YEAR: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : or(t).getUTCFullYear();
	},
	MONTH: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : or(t).getUTCMonth() + 1;
	},
	DAY: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : Math.floor(t) === 60 ? 29 : or(t).getUTCDate();
	},
	HOUR: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : Math.floor(t % 1 * 24);
	},
	MINUTE: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : Math.floor(t % 1 * 24 % 1 * 60);
	},
	SECOND: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : Math.round(t % 1 * 24 % 1 * 60 % 1 * 60);
	},
	WEEKDAY: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : (Math.floor(t) + 6) % 7 + 1;
	},
	LEFT: (e) => {
		let t = J(e[0]), n = q(e[1] ?? 1);
		return Y(t) || Y(n) ? K() : t.slice(0, n);
	},
	RIGHT: (e) => {
		let t = J(e[0]), n = q(e[1] ?? 1);
		return Y(t) || Y(n) ? K() : n === 0 ? "" : t.slice(-n);
	},
	MID: (e) => {
		let t = J(e[0]), n = q(e[1]), r = q(e[2]);
		return Y(t) || Y(n) || Y(r) ? K() : t.substr(n - 1, r);
	},
	LEN: (e) => {
		let t = J(e[0]);
		return Y(t) ? t : t.length;
	},
	TRIM: (e) => {
		let t = J(e[0]);
		return Y(t) ? t : t.replace(/\s+/g, " ").trim();
	},
	UPPER: (e) => {
		let t = J(e[0]);
		return Y(t) ? t : t.toUpperCase();
	},
	LOWER: (e) => {
		let t = J(e[0]);
		return Y(t) ? t : t.toLowerCase();
	},
	PROPER: (e) => {
		let t = J(e[0]);
		return Y(t) ? t : t.replace(/\w\S*/g, (e) => e[0].toUpperCase() + e.slice(1).toLowerCase());
	},
	SUBSTITUTE: (e) => {
		let t = J(e[0]), n = J(e[1]), r = J(e[2]);
		return Y(t) || Y(n) || Y(r) ? K() : t.split(n).join(r);
	},
	REPLACE: (e) => {
		let t = J(e[0]), n = q(e[1]), r = q(e[2]), i = J(e[3]);
		return Y(t) || Y(n) || Y(r) || Y(i) ? K() : t.slice(0, n - 1) + i + t.slice(n - 1 + r);
	},
	FIND: (e) => {
		let t = J(e[0]), n = J(e[1]), r = q(e[2] ?? 1);
		if (Y(t) || Y(n) || Y(r)) return K();
		let i = n.indexOf(t, r - 1);
		return i < 0 ? K() : i + 1;
	},
	SEARCH: (e) => {
		let t = J(e[0]), n = J(e[1]), r = q(e[2] ?? 1);
		if (Y(t) || Y(n) || Y(r)) return K();
		let i = n.toLowerCase().indexOf(t.toLowerCase(), r - 1);
		return i < 0 ? K() : i + 1;
	},
	VALUE: (e) => {
		let t = J(e[0]);
		if (Y(t)) return t;
		let n = Number(t);
		return isNaN(n) ? K() : n;
	},
	CONCATENATE: (e) => Mr(e) || X(e).map((e) => J(e)).filter((e) => !Y(e)).join(""),
	CONCAT: (e) => Nr.CONCATENATE(e, null),
	EXACT: (e) => {
		let t = J(e[0]), n = J(e[1]);
		return Y(t) || Y(n) ? K() : t === n;
	},
	REPT: (e) => {
		let t = J(e[0]), n = q(e[1]);
		return Y(t) || Y(n) ? K() : t.repeat(Math.max(0, Math.floor(n)));
	},
	AND: (e) => Mr(e) || X(e).every((e) => Dr(e) === !0),
	OR: (e) => Mr(e) || X(e).some((e) => Dr(e) === !0),
	NOT: (e) => {
		let t = Dr(e[0]);
		return Y(t) ? t : !t;
	},
	XOR: (e) => Mr(e) || X(e).filter((e) => Dr(e) === !0).length % 2 == 1,
	IF: (e) => {
		let t = Dr(e[0]);
		return Y(t) ? t : t ? e[1] ?? !0 : e[2] ?? !1;
	},
	IFERROR: (e) => Y(e[0]) ? e[1] ?? "" : e[0],
	ISBLANK: (e) => e[0] === "" || e[0] == null,
	ISNUMBER: (e) => typeof e[0] == "number",
	ISTEXT: (e) => typeof e[0] == "string",
	ISERROR: (e) => Y(e[0]),
	ISNA: (e) => Y(e[0]) && e[0].code === "#N/A",
	ISLOGICAL: (e) => typeof e[0] == "boolean",
	CHOOSE: (e) => {
		let t = q(e[0]);
		return Y(t) ? t : e[t] ?? K();
	},
	VLOOKUP: (e, t) => Lr(e, t, !0),
	HLOOKUP: (e, t) => Lr(e, t, !1),
	XMATCH: (e) => Ir(e, !1),
	XLOOKUP: (e) => Ir(e, !0),
	INDEX: (e) => {
		let t = X(e[0]), n = q(e[1] ?? 1), r = q(e[2] ?? 1);
		if (Y(n) || Y(r)) return K();
		let i = e[0].__dims, a = i ? i[1] : 1;
		return n < 1 || r < 1 || r > a || n > (i?.[0] ?? t.length) ? yr() : t[(n - 1) * a + (r - 1)] ?? yr();
	},
	MATCH: (e) => {
		let t = e[0], n = X(e[1]);
		q(e[2] ?? 1);
		for (let e = 0; e < n.length; e++) if (jr(n[e], t, "=") === !0) return e + 1;
		return xr();
	},
	SUMIF: (e) => Fr([
		e[2] ?? e[0],
		e[0],
		e[1]
	], "sum"),
	COUNTIF: (e) => Fr(e, "count"),
	AVERAGEIF: (e) => Fr([
		e[2] ?? e[0],
		e[0],
		e[1]
	], "average"),
	SUMIFS: (e) => Fr(e, "sum"),
	COUNTIFS: (e) => Fr(e, "count"),
	AVERAGEIFS: (e) => Fr(e, "average"),
	MINIFS: (e) => Fr(e, "min"),
	MAXIFS: (e) => Fr(e, "max"),
	ROW: (e, t) => e.length ? K() : (t.current?.r ?? 0) + 1,
	COLUMN: (e, t) => e.length ? K() : (t.current?.c ?? 0) + 1,
	ROWS: (e) => {
		let t = e[0].__dims;
		return t ? t[0] : Array.isArray(e[0]) ? e[0].length : 1;
	},
	COLUMNS: (e) => {
		let t = e[0].__dims;
		return t ? t[1] : 1;
	},
	OFFSET: (e) => yr(),
	INDIRECT: (e) => yr(),
	TRANSPOSE: (e) => X(e[0]),
	TEXT: (e) => {
		let t = X(e[0])[0], n = J(e[1]);
		return Y(n) ? n : Y(t) || Array.isArray(t) ? t : dr(t, n);
	}
};
function Pr(e) {
	if (typeof e != "string") return (t) => jr(t, e, "=") === !0;
	let t = /^(<=|>=|<>|<|>|=)/.exec(e)?.[0] || "", n = e.slice(t.length);
	if (!t || t === "=" || t === "<>") {
		if (!n) return (e) => (e === "" || e == null) != (t === "<>");
		if (/[?*~]/.test(n)) {
			let e = ir(n);
			return (n) => (typeof n == "string" && n !== "" && e(n)) !== (t === "<>");
		}
	}
	let r = n && Number.isFinite(+n) ? +n : n;
	return (e) => typeof r == "number" && typeof e != "number" ? t === "<>" : jr(e, r, t || "=") === !0;
}
function Fr(e, t) {
	let n = t === "count" ? 0 : 1;
	if (e.length < n + 2 || (e.length - n) % 2) return K();
	let r = X(e[0]), i = e[0].__dims, a = [];
	for (let t = n; t < e.length; t += 2) {
		let n = X(e[t]), o = e[t].__dims, s = e[t + 1];
		if (Y(s)) return s;
		if (n.length !== r.length || i && o && i[0] !== o[0]) return K();
		let c = Pr(s);
		a.push((e) => c(n[e]));
	}
	let o = 0, s = 0;
	for (let e = 0; e < r.length; e++) {
		if (!a.every((t) => t(e))) continue;
		if (t === "count") {
			s++;
			continue;
		}
		let n = r[e];
		if (Y(n)) return n;
		typeof n == "number" && (t === "min" ? o = s ? Math.min(o, n) : n : t === "max" ? o = s ? Math.max(o, n) : n : o += n, s++);
	}
	return t === "average" ? s ? o / s : vr() : t === "count" ? s : o;
}
function Ir(e, t) {
	let n = t ? 4 : 2, r = e[0];
	if (e.length < (t ? 3 : 2) || e.length > n + 2 || Array.isArray(r)) return K();
	if (Y(r)) return r;
	let i = q(e[n] ?? 0), a = q(e[n + 1] ?? 1);
	if (Y(i) || Y(a) || ![
		-1,
		0,
		1,
		2
	].includes(i) || ![-1, 1].includes(a)) return K();
	let o = X(e[1]), s = e[1].__dims ?? [o.length, 1];
	if (s[0] > 1 && s[1] > 1) return K();
	let c = t ? X(e[2]) : [], l = t && e[2].__dims;
	if (t && (c.length !== o.length || l && (l[0] !== s[0] || l[1] !== s[1]))) return K();
	let u = i === 2 && typeof r == "string" ? ir(r) : void 0, d = -1;
	for (let e = a === 1 ? 0 : o.length - 1; e >= 0 && e < o.length; e += a) {
		let t = o[e];
		if (Y(t)) return t;
		if (u ? typeof t == "string" && u(t) : jr(t, r, "=") === !0) {
			d = e;
			break;
		}
		(i === -1 || i === 1) && jr(t, r, i === -1 ? "<" : ">") === !0 && (d < 0 || jr(t, o[d], i === -1 ? ">" : "<") === !0) && (d = e);
	}
	return d < 0 ? t ? e[3] ?? xr() : xr() : t ? c[d] : d + 1;
}
function Lr(e, t, n) {
	let r = e[0], i = e[1], a = q(e[2]), o = e[3] == null || Dr(e[3]);
	if (Y(a)) return K();
	let s = X(i), c = i.__dims, l = c ? c[0] : s.length, u = c ? c[1] : 1;
	if (a < 1) return K();
	if (a > (n ? u : l)) return yr();
	if (n) {
		let e = -1;
		for (let t = 0; t < l; t++) {
			let n = s[t * u];
			if (jr(n, r, "=") === !0) {
				e = t;
				break;
			}
			o === !0 && jr(n, r, "<") === !0 && (e = t);
		}
		return e < 0 ? xr() : s[e * u + (a - 1)] ?? yr();
	}
	{
		let e = -1;
		for (let t = 0; t < u; t++) {
			let n = s[t];
			if (jr(n, r, "=") === !0) {
				e = t;
				break;
			}
			o === !0 && jr(n, r, "<") === !0 && (e = t);
		}
		return e < 0 ? xr() : s[(a - 1) * u + e] ?? yr();
	}
}
function Rr(e) {
	return (e.getHours() * 3600 + e.getMinutes() * 60 + e.getSeconds()) / 86400;
}
function zr(e, t, n) {
	let r = Nr[e.replace(/^_XLFN\./, "")];
	if (!r) return br();
	try {
		return r(t, n);
	} catch (e) {
		return e instanceof G ? e : K();
	}
}
function Br(e, t) {
	switch (e.k) {
		case "ref":
			t.refs.push(e.ref);
			break;
		case "range":
			t.ranges.push(e.range);
			break;
		case "un":
		case "pct":
			Br(e.a, t);
			break;
		case "bin":
			Br(e.a, t), Br(e.b, t);
			break;
		case "call": e.name !== "ROW" && e.name !== "COLUMN" && e.name !== "OFFSET" ? e.args.forEach((e) => Br(e, t)) : e.args.slice(1).forEach((e) => Br(e, t));
	}
}
// src/engine/calc.ts
var Vr = 1048576, Hr = 16384, Ur = (e, t) => (e % t + t) % t;
function Wr(e, t, n) {
	switch (e.k) {
		case "ref": {
			let r = e.ref;
			return {
				k: "ref",
				ref: {
					...r,
					r: r.absR ? r.r : Ur(r.r + t, Vr),
					c: r.absC ? r.c : Ur(r.c + n, Hr)
				}
			};
		}
		case "range": {
			let r = e.range;
			return {
				k: "range",
				range: {
					...r,
					r1: r.absR1 ? r.r1 : Ur(r.r1 + t, Vr),
					c1: r.absC1 ? r.c1 : Ur(r.c1 + n, Hr),
					r2: r.absR2 ? r.r2 : Ur(r.r2 + t, Vr),
					c2: r.absC2 ? r.c2 : Ur(r.c2 + n, Hr)
				}
			};
		}
		case "un": return {
			k: "un",
			op: e.op,
			a: Wr(e.a, t, n)
		};
		case "pct": return {
			k: "pct",
			a: Wr(e.a, t, n)
		};
		case "bin": return {
			k: "bin",
			op: e.op,
			a: Wr(e.a, t, n),
			b: Wr(e.b, t, n)
		};
		case "call": return {
			k: "call",
			name: e.name,
			args: e.args.map((e) => Wr(e, t, n))
		};
		default: return e;
	}
}
function Gr(e) {
	switch (e.k) {
		case "ref": return !e.ref.absR || !e.ref.absC;
		case "range": return !e.range.absR1 || !e.range.absC1 || !e.range.absR2 || !e.range.absC2;
		case "un":
		case "pct": return Gr(e.a);
		case "bin": return Gr(e.a) || Gr(e.b);
		case "call": return e.args.some(Gr);
		default: return !1;
	}
}
function Kr(e, t, n, r) {
	let i = n;
	if (r != null) {
		let t = e.sheets.findIndex((e) => e.name.toLowerCase() === r.toLowerCase());
		if (t < 0) return;
		i = t;
	}
	let a = t.toLowerCase(), o = e.names.find((e) => e.scope === i && e.name.toLowerCase() === a);
	if (o) return o;
	if (r == null) return e.names.find((e) => e.scope == null && e.name.toLowerCase() === a);
}
function qr(e) {
	if (!/^[\p{L}_][\p{L}\p{N}_.]{0,254}$/u.test(e) || /^(?:[rc]|r\d+c\d+|_xl(?:nm|fn)\..*)$/i.test(e)) return !1;
	try {
		return Er(e).k === "name";
	} catch {
		return !1;
	}
}
function Jr(e, t, n) {
	let r = e.names[t];
	if (!r || r.hidden || !qr(n) || /^_xl(?:nm|fn)\./i.test(r.name)) return !1;
	let i = r.name.toLowerCase();
	if (i !== n.toLowerCase() && e.names.some((e) => e.name.toLowerCase() === n.toLowerCase())) return !1;
	let a = /"(?:[^"]|"")*"|\[[^\]]*\]|((?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!)?([\p{L}\p{N}_.$]+)/gu;
	function o(t, o) {
		return t.replace(a, (a, s, c, l) => {
			if (!c || c.toLowerCase() !== i || t[l - 1] === "]" || /^[!(\[]/.test(t[l + a.length])) return a;
			let u = s?.slice(0, -1).replace(/^'(.*)'$/, "$1").replace(/''/g, "'");
			return Kr(e, c, o, u) === r ? (s || "") + n : a;
		});
	}
	for (let t of e.names) t.ref = o(t.ref, t.scope ?? -1);
	return e.sheets.forEach((e, t) => {
		for (let n of e.cells.values()) n.f &&= o(n.f, t);
		for (let n of e.cf) n.formulas &&= n.formulas.map((e) => o(e, t));
		for (let n of e.dv) n.f1 &&= o(n.f1, t), n.f2 &&= o(n.f2, t);
		for (let n of e.links) !n.target && n.location && (n.location = o(n.location, t));
	}), r.name = n, !0;
}
function Yr(e, t, n) {
	let r;
	try {
		r = Er(e.ref.replace(/^=/, ""));
	} catch {
		return null;
	}
	return Gr(r) && (t || n) && (r = Wr(r, t, n)), r;
}
function Xr(e, t, n = 0) {
	if (!t) return n;
	if (t.startsWith("[")) {
		let n = e.externalSheets?.findIndex((e) => e.name.toLowerCase() === t.toLowerCase()) ?? -1;
		return n < 0 ? -1 : e.sheets.length + n;
	}
	return e.sheets.findIndex((e) => e.name.toLowerCase() === t.toLowerCase());
}
function Zr(e) {
	let t = [], n = /* @__PURE__ */ new Map();
	e.sheets.forEach((r, i) => {
		for (let [a, o] of r.cells) {
			if (!o.f) continue;
			let r = W(a);
			try {
				let s = Qr(e, Er(o.f), i, r.r, r.c), c = {
					refs: [],
					ranges: []
				};
				if (Br(s, c), o.v != null && [...c.refs, ...c.ranges].some((t) => t.sheet?.startsWith("[") && Xr(e, t.sheet) < 0)) continue;
				let l = [];
				for (let t of c.refs) l.push(Xr(e, t.sheet, i) + "!" + U(t.r, t.c));
				for (let t of c.ranges) {
					let n = Xr(e, t.sheet, i);
					if (!((t.r2 - t.r1 + 1) * (t.c2 - t.c1 + 1) > 1e4)) for (let e = t.r1; e <= t.r2; e++) for (let r = t.c1; r <= t.c2; r++) l.push(n + "!" + U(e, r));
				}
				let u = {
					key: i + "!" + a,
					sheet: i,
					r: r.r,
					c: r.c,
					ast: s,
					deps: l
				};
				t.push(u), n.set(u.key, u);
			} catch {
				o.v = "#VALUE!", o.t = "e";
			}
		}
	});
	let r = /* @__PURE__ */ new Map(), i = /* @__PURE__ */ new Map();
	for (let e of t) {
		let t = 0;
		for (let r of e.deps) n.has(r) && (t++, i.set(r, [...i.get(r) || [], e.key]));
		r.set(e.key, t);
	}
	let a = t.filter((e) => (r.get(e.key) || 0) === 0).map((e) => e.key), o = [];
	for (; a.length;) {
		let e = a.shift();
		o.push(e);
		for (let t of i.get(e) || []) {
			let e = (r.get(t) || 0) - 1;
			r.set(t, e), e === 0 && a.push(t);
		}
	}
	let s = new Set(t.filter((e) => r.get(e.key)).map((e) => e.key)), c = /* @__PURE__ */ new Set(), l = /* @__PURE__ */ new Set(), u = (t, r, i) => {
		if (t < 0) return new G("#REF!");
		let a = (e.sheets[t] ?? e.externalSheets?.[t - e.sheets.length])?.cells.get(U(r, i));
		if (!a) return "";
		if (a.f) {
			let e = t + "!" + U(r, i);
			if (s.has(e) || l.has(e)) return new G("#REF!");
			!c.has(e) && n.has(e) && d(e);
		}
		return a.t === "e" ? new G(String(a.v)) : a.v ?? "";
	};
	function d(t) {
		if (c.has(t)) return;
		l.add(t);
		let r = n.get(t), i = e.sheets[r.sheet].cells.get(U(r.r, r.c)), a = {
			current: {
				r: r.r,
				c: r.c
			},
			get: (t) => u(Xr(e, t.sheet, r.sheet), t.r, t.c),
			range: (t) => {
				let n = Xr(e, t.sheet, r.sheet);
				if (n < 0) return [new G("#REF!")];
				if ((t.r2 - t.r1 + 1) * (t.c2 - t.c1 + 1) > 1048576) return [new G("#NUM!")];
				let i = [];
				for (let e = t.r1; e <= t.r2; e++) for (let r = t.c1; r <= t.c2; r++) i.push(u(n, e, r));
				return i.__dims = [t.r2 - t.r1 + 1, t.c2 - t.c1 + 1], i;
			}
		}, o;
		try {
			o = Ar(r.ast, a);
		} catch (e) {
			o = e instanceof G ? e : new G("#VALUE!");
		}
		Array.isArray(o) && (o = o.length ? o[0] : ""), o instanceof G ? (i.v = o.code, i.t = "e") : typeof o == "number" ? (i.v = o, i.t = "n") : typeof o == "boolean" ? (i.v = o, i.t = "b") : (i.v = typeof o == "string" ? o : String(o), i.t = "s"), l.delete(t), c.add(t);
	}
	for (let e of o) d(e);
	for (let t of s) {
		let r = n.get(t), i = e.sheets[r.sheet].cells.get(U(r.r, r.c));
		i.v = "#REF!", i.t = "e";
	}
}
function Qr(e, t, n, r, i, a = /* @__PURE__ */ new Set()) {
	if (t.k === "name") {
		let o = Kr(e, t.name, n, t.sheet);
		if (!o) return t;
		let s = (o.scope ?? -1) + "!" + o.name.toLowerCase();
		if (a.has(s)) return {
			k: "err",
			v: "#REF!"
		};
		let c = Yr(o, r, i);
		return c ? Qr(e, c, n, r, i, new Set(a).add(s)) : t;
	}
	return t.k === "un" || t.k === "pct" ? {
		...t,
		a: Qr(e, t.a, n, r, i, a)
	} : t.k === "bin" ? {
		...t,
		a: Qr(e, t.a, n, r, i, a),
		b: Qr(e, t.b, n, r, i, a)
	} : t.k === "call" ? {
		...t,
		args: t.args.map((t) => Qr(e, t, n, r, i, a))
	} : t;
}
// src/engine/charts.ts
var $r = "http://schemas.openxmlformats.org/drawingml/2006/chart", ei = `xmlns:c="${$r}" xmlns:a="${D.a}"`, ti = `xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:r="${D.rel}" ${ei}`;
function ni(e, t, n, r) {
	let { r1: i, r2: a, c1: o, c2: s } = t;
	if (a <= i || s <= o || s - o > 255 || (a - i) * (s - o) > 1048576) throw RangeError("Invalid chart range");
	let c = `'${e.name.replace(/'/g, "''")}'!`, l = (e, t) => `$${Kn(e)}$${t + 1}`, u = (e) => c + l(e, i + 1) + ":" + l(e, a), d = [];
	for (let t = o + 1; t <= s; t++) d.push({
		name: String(e.cells.get(U(i, t))?.v ?? Kn(t)),
		nameRef: c + l(t, i),
		categories: u(o),
		values: u(t)
	});
	let f = Math.min(16376, s + 2), p = Math.min(1048560, i);
	return {
		type: n,
		title: r,
		series: d,
		anchor: {
			r: p,
			c: f,
			r2: p + 14,
			c2: f + 6
		}
	};
}
function ri(e, t, n) {
	let r = (n || "").replace(/^=/, ""), i = r.lastIndexOf("!"), a = r.slice(0, i).replace(/^'(.*)'$/, "$1").replace(/''/g, "'"), o = i < 0 ? t : e.sheets.find((e) => e.name.toLowerCase() === a.toLowerCase()), [s, c] = r.slice(i + 1).replace(/\$/g, "").split(":"), l = W(s), u = W(c || s);
	if (!o || !l || !u || l.c !== u.c && l.r !== u.r) return [];
	let d = Math.max(Math.abs(u.r - l.r), Math.abs(u.c - l.c)) + 1;
	return d > 1048576 ? [] : Array.from({ length: d }, (e, t) => o.cells.get(U(Math.min(l.r, u.r) + (l.r === u.r ? 0 : t), Math.min(l.c, u.c) + (l.c === u.c ? 0 : t)))?.v);
}
function ii(e) {
	return e ? `<c:title ${ei}><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${w(e)}</a:t></a:r></a:p></c:rich></c:tx></c:title>` : "";
}
function ai(e, t, n) {
	function r(n, r) {
		let i = ri(e, t, n), a = i.map((e, t) => e == null || r === "num" && typeof e != "number" ? "" : `<c:pt idx="${t}"><c:v>${w(String(e))}</c:v></c:pt>`).join("");
		return `<c:${r}Ref><c:f>${w(n)}</c:f><c:${r}Cache>${r === "num" ? "<c:formatCode>General</c:formatCode>" : ""}<c:ptCount val="${i.length}"/>${a}</c:${r}Cache></c:${r}Ref>`;
	}
	let i = n.series.map((e, t) => `<c:ser><c:idx val="${t}"/><c:order val="${t}"/><c:tx>${e.nameRef ? r(e.nameRef, "str") : `<c:v>${w(e.name || "")}</c:v>`}</c:tx><c:cat>${r(e.categories, "str")}</c:cat><c:val>${r(e.values, "num")}</c:val></c:ser>`).join(""), a = n.type === "bar" ? "<c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>" : "<c:grouping val=\"standard\"/>", o = (e, t, n, r) => `<c:${e}><c:axId val="${t}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="${r}"/><c:crossAx val="${n}"/><c:crosses val="autoZero"/></c:${e}>`;
	return `<c:chartSpace ${ei}><c:chart>${ii(n.title)}<c:autoTitleDeleted val="${+!n.title}"/><c:plotArea><c:layout/><c:${n.type}Chart>${a}${i}<c:axId val="10"/><c:axId val="100"/></c:${n.type}Chart>` + o("catAx", 10, 100, "b") + o("valAx", 100, 10, "l") + "</c:plotArea><c:legend><c:legendPos val=\"r\"/></c:legend><c:plotVisOnly val=\"1\"/></c:chart></c:chartSpace>";
}
function oi(e, t, n) {
	let r = /^\$?([a-z]{1,3})\$?([1-9]\d{0,6}):\$?([a-z]{1,3})\$?([1-9]\d{0,6})$/i.exec(n.trim());
	if (!r || t.type === "other" || t.part && !t.rangeEditable) throw RangeError("Unsupported chart range");
	let i = W(r[1] + r[2]), a = W(r[3] + r[4]);
	if (a.r >= 1048576 || a.c >= 16384 || t.part && a.c - i.c !== t.series.length) throw RangeError("Invalid chart bounds");
	let o = ni(e, {
		r1: i.r,
		c1: i.c,
		r2: a.r,
		c2: a.c
	}, t.type, t.title ?? "").series.map((e, n) => ({
		...e,
		color: t.series[n]?.color
	}));
	return {
		...t,
		series: o,
		rangeEdited: !0
	};
}
function si(e, t, n, r, i) {
	if (!t.titleEdited && !t.formulaEdits && !t.rangeEdited) return;
	let a = e.xml(n), o = a.children.find((e) => e.localName === "chart");
	if (o) {
		if (t.titleEdited) {
			let e = o.children.find((e) => e.localName === "title"), n = o.children.find((e) => e.localName === "autoTitleDeleted");
			e?.remove(), n?.remove();
			let r = o.children[0];
			if (r) {
				let e = T(`<root ${ei}>${ii(t.title)}<c:autoTitleDeleted xmlns:c="${$r}" val="${+!t.title}"/></root>`).children;
				r.replaceWith(...e, r.cloneNode(!0));
			}
		}
		for (let e of a.getElementsByTagNameNS($r, "f")) {
			let n = t.formulaEdits;
			n && Object.hasOwn(n, e.textContent) && (e.textContent = n[e.textContent]);
		}
		if (t.rangeEdited) {
			let e = T(ai(r, i, t)).getElementsByTagNameNS($r, "ser"), n = o.getElementsByTagNameNS($r, "ser");
			if (!t.rangeEditable || n.length !== e.length) throw RangeError("Unsupported series layout");
			n.forEach((t, n) => {
				for (let r of [
					"tx",
					"cat",
					"val"
				]) {
					let i = t.children.find((e) => e.localName === r), a = e[n].children.find((e) => e.localName === r).children[0].cloneNode(!0);
					a.setAttribute("xmlns:c", $r), i.children[0].replaceWith(a);
				}
			});
		}
		e.setPart(n, E(a));
	}
}
function ci(e, t, n, r) {
	let i = D.rel + "/drawing", a = e.relsOf(t).find((e) => e.type === i)?.id, o = r.charts.filter((e) => !e.part);
	for (let t of r.charts) t.part && e.has(t.part) && si(e, t, t.part, n, r);
	if (!o.length) return a;
	let s = (t) => {
		let n = 1;
		for (; e.has(`xl/${t}${n}.xml`);) n++;
		return `xl/${t}${n}.xml`;
	}, c = e.related(t, i)[0] || s("drawings/drawing");
	a ||= e.addRel(t, i, "../" + c.slice(3));
	let l = e.has(c) ? e.xml(c) : T(`<xdr:wsDr ${ti}/>`), u = new Set(l.getElementsByTagNameNS("*", "cNvPr").map((e) => Number(e.getAttribute("id")))), d = 1;
	for (let t of o) {
		for (; u.has(d);) d++;
		let i = s("charts/chart");
		e.addPart(i, ai(n, r, t), "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
		let a = e.addRel(c, D.rel + "/chart", "../" + i.slice(3)), { r: o, c: f, r2: p, c2: m } = t.anchor, h = (e, t, n) => `<xdr:${e}><xdr:col>${n}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${t}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${e}>`;
		l.appendChild(T(`<xdr:twoCellAnchor ${ti}>${h("from", o, f)}${h("to", p + 1, m + 1)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${d}" name="Chart ${d}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${$r}"><c:chart r:id="${a}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`)), d++;
	}
	return e.addPart(c, E(l), "application/vnd.openxmlformats-officedocument.drawing+xml"), a;
}
// src/engine/condfmt.ts
var li = 1048575, ui = 16383;
function di(e) {
	let t = [];
	for (let n of e.split(/\s+/)) {
		if (!n) continue;
		let [e, r] = n.split(":"), i = W(e), a = r ? W(r) : i;
		if (i && a) {
			t.push({
				r1: Math.min(i.r, a.r),
				c1: Math.min(i.c, a.c),
				r2: Math.max(i.r, a.r),
				c2: Math.max(i.c, a.c)
			});
			continue;
		}
		let o = /^([A-Za-z]+)(?::([A-Za-z]+))?$/.exec(n);
		if (o) {
			t.push({
				r1: 0,
				c1: qn(o[1]),
				r2: li,
				c2: qn(o[2] || o[1])
			});
			continue;
		}
		let s = /^(\d+)(?::(\d+))?$/.exec(n);
		s && t.push({
			r1: s[1] - 1,
			c1: 0,
			r2: (s[2] || s[1]) - 1,
			c2: ui
		});
	}
	return t;
}
var fi = (e) => e.map((e) => e.r1 === e.r2 && e.c1 === e.c2 ? U(e.r1, e.c1) : `${U(e.r1, e.c1)}:${U(e.r2, e.c2)}`).join(" "), pi = (e, t, n) => t >= e.r1 && t <= e.r2 && n >= e.c1 && n <= e.c2;
function mi(e, t, n) {
	switch (e.k) {
		case "ref": {
			let r = e.ref;
			return {
				k: "ref",
				ref: {
					...r,
					r: r.absR ? r.r : r.r + t,
					c: r.absC ? r.c : r.c + n
				}
			};
		}
		case "range": {
			let r = e.range;
			return {
				k: "range",
				range: {
					...r,
					r1: r.absR1 ? r.r1 : r.r1 + t,
					c1: r.absC1 ? r.c1 : r.c1 + n,
					r2: r.absR2 ? r.r2 : r.r2 + t,
					c2: r.absC2 ? r.c2 : r.c2 + n
				}
			};
		}
		case "un": return {
			k: "un",
			op: e.op,
			a: mi(e.a, t, n)
		};
		case "pct": return {
			k: "pct",
			a: mi(e.a, t, n)
		};
		case "bin": return {
			k: "bin",
			op: e.op,
			a: mi(e.a, t, n),
			b: mi(e.b, t, n)
		};
		case "call": return {
			k: "call",
			name: e.name,
			args: e.args.map((e) => mi(e, t, n))
		};
		case "name": return e;
		default: return e;
	}
}
var hi = (e) => e == null || e === "" ? null : typeof e == "number" ? "n" + e : typeof e == "boolean" ? "b" + e : "s" + String(e).toLowerCase();
function gi(e) {
	let t = 0, n = 0;
	for (let r of e.cells.keys()) {
		let e = W(r);
		e.r > t && (t = e.r), e.c > n && (n = e.c);
	}
	return {
		maxR: t,
		maxC: n
	};
}
function _i(e, t, n, r, i) {
	for (let a of t) {
		let t = Math.min(a.r2, n), o = Math.min(a.c2, r);
		for (let n = a.r1; n <= t; n++) for (let t = a.c1; t <= o; t++) {
			let r = e.cells.get(U(n, t));
			i(r?.t === "e" ? new G(String(r.v)) : r?.v ?? "", n, t);
		}
	}
}
function vi(e, t) {
	let { maxR: n, maxC: r } = gi(e), i = [];
	for (let t of [...e.cf].sort((e, t) => e.priority - t.priority)) {
		if (t.raw) continue;
		let a = {
			rule: t,
			anchor: t.ranges.length ? {
				r: t.ranges[0].r1,
				c: t.ranges[0].c1
			} : {
				r: 0,
				c: 0
			},
			asts: (t.formulas || []).map((e) => {
				try {
					return Er(e);
				} catch {
					return null;
				}
			})
		};
		if (t.type === "duplicateValues" || t.type === "uniqueValues") a.counts = /* @__PURE__ */ new Map(), _i(e, t.ranges, n, r, (e) => {
			let t = hi(e);
			t != null && a.counts.set(t, (a.counts.get(t) || 0) + 1);
		});
		else if (t.type === "top10") {
			let i = [];
			_i(e, t.ranges, n, r, (e) => {
				typeof e == "number" && i.push(e);
			}), i.sort((e, n) => t.bottom ? e - n : n - e);
			let o = t.rank || 10, s = t.percent ? Math.max(1, Math.round(i.length * o / 100)) : Math.min(o, i.length);
			s > 0 && (a.threshold = i[s - 1]);
		} else if (t.type === "aboveAverage") {
			let i = [];
			_i(e, t.ranges, n, r, (e) => {
				typeof e == "number" && i.push(e);
			}), i.length && (a.mean = i.reduce((e, t) => e + t, 0) / i.length, a.sd = Math.sqrt(i.reduce((e, t) => e + (t - a.mean) ** 2, 0) / i.length));
		} else if (t.type === "colorScale" || t.colorScale || t.type === "dataBar" || t.dataBar || t.type === "iconSet" || t.iconSet) {
			let i = [];
			_i(e, t.ranges, n, r, (e) => {
				typeof e == "number" && isFinite(e) && i.push(e);
			}), a.nums = i;
		} else (t.type === "containsText" || t.type === "notContains" || t.type === "beginsWith" || t.type === "endsWith") && (a.text = (t.text ?? yi(t.formulas?.[0]) ?? "").toLowerCase());
		i.push(a);
	}
	return {
		sheet: e,
		wb: t,
		rules: i
	};
}
function yi(e) {
	if (!e) return null;
	let t = /"((?:[^"]|"")*)"/.exec(e);
	return t ? t[1].replace(/""/g, "\"") : null;
}
function bi(e, t, n, r, i) {
	let a = (n ? e.sheets.find((e) => e.name === n) : t)?.cells.get(U(r, i));
	return a ? a.t === "e" ? new G(String(a.v)) : a.v ?? "" : "";
}
function xi(e, t, n, r, i) {
	let a = n - i.r, o = r - i.c, s = a || o ? mi(e, a, o) : e, c = {
		current: {
			r: n,
			c: r
		},
		get: (e) => bi(t.wb, t.sheet, e.sheet, e.r, e.c),
		range: (e) => {
			let n = [];
			for (let r = e.r1; r <= e.r2; r++) for (let i = e.c1; i <= e.c2; i++) n.push(bi(t.wb, t.sheet, e.sheet, r, i));
			return n;
		}
	};
	try {
		return Ar(s, c);
	} catch (e) {
		return e instanceof G ? e : new G("#VALUE!");
	}
}
var Si = (e) => typeof e == "number" || typeof e == "string" && e.trim() !== "" && !isNaN(Number(e)), Ci = (e) => {
	let t = J(e);
	return t instanceof G ? "" : t;
};
function wi(e, t, n, r) {
	let i;
	if (Si(e) && Si(n) && (r == null || Si(r))) {
		let a = q(e), o = q(n);
		if (i = a < o ? -1 : +(a > o), t === "between" || t === "notBetween") {
			let e = q(r), n = a >= Math.min(o, e) && a <= Math.max(o, e);
			return t === "between" ? n : !n;
		}
	} else {
		let a = Ci(e).toLowerCase(), o = Ci(n).toLowerCase();
		if (i = a < o ? -1 : +(a > o), t === "between" || t === "notBetween") {
			let e = Ci(r).toLowerCase(), n = a >= (o < e ? o : e) && a <= (o > e ? o : e);
			return t === "between" ? n : !n;
		}
	}
	switch (t) {
		case "greaterThan": return i > 0;
		case "lessThan": return i < 0;
		case "greaterThanOrEqual": return i >= 0;
		case "lessThanOrEqual": return i <= 0;
		case "equal": return i === 0;
		case "notEqual": return i !== 0;
		default: return !1;
	}
}
function Ti(e, t, n, r) {
	let i = e.rule, a = t.sheet.cells.get(U(n, r)), o = a?.t === "e" ? new G(String(a.v)) : a?.v ?? "";
	switch (i.type) {
		case "cellIs": {
			if (!i.operator || !e.asts.length || !e.asts[0]) return !1;
			let a = xi(e.asts[0], t, n, r, e.anchor);
			if (a instanceof G) return !1;
			let s = e.asts[1] ? xi(e.asts[1], t, n, r, e.anchor) : void 0;
			return s instanceof G ? !1 : wi(o, i.operator, a, s);
		}
		case "expression": {
			if (!e.asts[0]) return !1;
			let i = xi(e.asts[0], t, n, r, e.anchor);
			return !(i instanceof G) && Dr(i) === !0;
		}
		case "containsText": return Ci(o).toLowerCase().includes(e.text || "");
		case "notContains": return !Ci(o).toLowerCase().includes(e.text || "");
		case "beginsWith": return Ci(o).toLowerCase().startsWith(e.text || "");
		case "endsWith": return Ci(o).toLowerCase().endsWith(e.text || "");
		case "duplicateValues": return (e.counts?.get(hi(o) ?? "") || 0) > 1;
		case "uniqueValues": return (e.counts?.get(hi(o) ?? "") || 0) === 1;
		case "top10": return typeof o == "number" && e.threshold != null && (i.bottom ? o <= e.threshold : o >= e.threshold);
		case "aboveAverage": {
			if (typeof o != "number" || e.mean == null) return !1;
			let t = (i.stdDev || 0) * (e.sd || 0), n = i.aboveAverage === !1, r = n ? e.mean - t : e.mean + t;
			return n ? i.equalAverage ? o <= r : o < r : i.equalAverage ? o >= r : o > r;
		}
		case "containsBlanks": return o === "";
		case "notContainsBlanks": return o !== "";
		case "containsErrors": return o instanceof G;
		case "noErrors": return !(o instanceof G);
		default: return !1;
	}
}
function Ei(e, t, n) {
	let r;
	for (let i of e.rules) {
		if (!i.rule.ranges.some((e) => pi(e, t, n))) continue;
		let a = e.sheet.cells.get(U(t, n))?.v;
		if (typeof a == "number" && i.nums?.length) {
			let e = i.rule;
			if (e.colorScale) {
				let t = e.colorScale.cfvo.map((e) => ki(e, i.nums)), n = e.colorScale.colors.map(Di), o = t.length < 2 || t[t.length - 1] === t[0] ? .5 : Math.max(0, Math.min(1, (a - t[0]) / (t[t.length - 1] - t[0]))), s = n.length >= 3 && o > .5 ? Oi(n[1], n[2], (o - .5) * 2) : Oi(n[0] || "#FFFFFF", n[1] || n[0] || "#FFFFFF", Math.min(1, o * 2));
				if (r ||= {}, r.fill || (r.fill = s), e.stopIfTrue) break;
				continue;
			}
			if (e.dataBar) {
				let t = e.dataBar.cfvo.map((e) => ki(e, i.nums)), n = t[0] ?? Math.min(...i.nums), o = t[1] ?? Math.max(...i.nums), s = o === n ? 1 : Math.max(0, Math.min(1, (a - n) / (o - n)));
				if (r ||= {}, r.bar || (r.bar = {
					fraction: s,
					color: Di(e.dataBar.color),
					showValue: e.dataBar.showValue !== !1
				}), e.stopIfTrue) break;
				continue;
			}
			if (e.iconSet) {
				let t = e.iconSet.cfvo.map((e) => ki(e, i.nums)), n = 0;
				for (let e = t.length - 1; e >= 1; e--) if (a >= t[e]) {
					n = e;
					break;
				}
				if (e.iconSet.reverse && (n = t.length - 1 - n), r ||= {}, r.icon || (r.icon = {
					set: e.iconSet.set,
					index: n,
					count: t.length,
					showValue: e.iconSet.showValue !== !1
				}), e.stopIfTrue) break;
				continue;
			}
		}
		if (!Ti(i, e, t, n)) continue;
		let o = (i.rule.dxfId == null ? void 0 : e.wb.dxfs[i.rule.dxfId])?.style;
		if (o && (r ||= {}, r.fill == null && o.fill && (r.fill = o.fill), r.color == null && o.font?.color && (r.color = o.font.color), r.bold == null && o.font?.bold != null && (r.bold = o.font.bold), r.italic == null && o.font?.italic != null && (r.italic = o.font.italic), r.underline == null && o.font?.underline != null && (r.underline = o.font.underline)), i.rule.stopIfTrue) break;
	}
	return r;
}
function Di(e) {
	let t = String(e || "").replace(/^#/, "");
	return "#" + (t.length === 8 ? t.slice(2) : t).padStart(6, "0").slice(-6);
}
function Oi(e, t, n) {
	let r = Di(e), i = Di(t), a = (e) => parseInt(e, 16), o = (e, t) => Math.round(e + (t - e) * n).toString(16).padStart(2, "0");
	return "#" + o(a(r.slice(1, 3)), a(i.slice(1, 3))) + o(a(r.slice(3, 5)), a(i.slice(3, 5))) + o(a(r.slice(5, 7)), a(i.slice(5, 7)));
}
function ki(e, t) {
	let n = Math.min(...t), r = Math.max(...t);
	if (e.type === "min") return n;
	if (e.type === "max") return r;
	let i = Number(e.value);
	return isFinite(i) ? e.type === "percent" || e.type === "percentile" ? n + (r - n) * i / 100 : i : n;
}
function Ai(e, t = 200, n = 2e3) {
	let r = [e.showHeaders === !1 ? 0 : 46];
	for (let n = 0; n < t; n++) r.push(r[n] + (e.hiddenCols.has(n) ? 0 : e.colWidths.get(n) ?? e.defaultColWidth));
	let i = [e.showHeaders === !1 ? 0 : 22];
	for (let t = 0; t < n; t++) i.push(i[t] + (e.hiddenRows.has(t) ? 0 : e.rowHeights.get(t) ?? e.defaultRowHeight));
	return {
		xs: r,
		ys: i,
		nw: t,
		nh: n
	};
}
function ji(e, t, n, r) {
	let i = t.merges.find((e) => n >= e.r1 && n <= e.r2 && r >= e.c1 && r <= e.c2);
	return i ? {
		x: e.xs[i.c1],
		y: e.ys[i.r1],
		w: e.xs[i.c2 + 1] - e.xs[i.c1],
		h: e.ys[i.r2 + 1] - e.ys[i.r1]
	} : {
		x: e.xs[r],
		y: e.ys[n],
		w: e.xs[r + 1] - e.xs[r],
		h: e.ys[n + 1] - e.ys[n]
	};
}
function Mi(e, t, n) {
	if (t < e.xs[0] || n < e.ys[0] || t >= e.xs[e.nw] || n >= e.ys[e.nh]) return null;
	let r = 0;
	for (; r < e.nw && e.xs[r + 1] <= t;) r++;
	let i = 0;
	for (; i < e.nh && e.ys[i + 1] <= n;) i++;
	return {
		r: i,
		c: r
	};
}
function Ni(e, t, n) {
	if (!n) return t;
	for (let r = t + n; r >= 0 && r + 1 < e.length; r += Math.sign(n)) if (e[r + 1] > e[r]) return r;
	return t;
}
var Pi = (e, t) => getComputedStyle(document.documentElement).getPropertyValue(e).trim() || t;
function Fi(e, t, n) {
	return e.links.find((e) => e.ref.r1 <= t && t <= e.ref.r2 && e.ref.c1 <= n && n <= e.ref.c2);
}
function Ii(e, t) {
	let n = window.devicePixelRatio || 1, r = e.clientWidth, i = e.clientHeight;
	(e.width !== r * n || e.height !== i * n) && (e.width = r * n, e.height = i * n);
	let a = e.getContext("2d");
	a.setTransform(n * t.zoom, 0, 0, n * t.zoom, 0, 0), a.clearRect(0, 0, r / t.zoom, i / t.zoom);
	let { layout: o, sheet: s, wb: c, sel: l } = t, u = -t.scrollX, d = -t.scrollY, f = o.xs[0], p = o.ys[0], m = r / t.zoom, h = i / t.zoom, g = Pi("--sheet-grid", "#c0c0c0"), _ = Pi("--hdr-a", "#fff"), v = Pi("--hdr-b", "#E4ECF7"), y = Pi("--hdr-line", "#9EB6CE"), b = Pi("--hdr-ink", "#000"), x = Pi("--cell-sel", "rgba(49,74,160,0.2)"), ee = Pi("--cell-sel-border", "#000"), S = Math.max(0, Bi(o.xs, t.scrollX + f) - 1), te = Math.min(o.nw - 1, Bi(o.xs, t.scrollX + m) + 1), ne = Math.max(0, Bi(o.ys, t.scrollY + p) - 1), re = Math.min(o.nh - 1, Bi(o.ys, t.scrollY + h) + 1);
	a.save(), a.beginPath(), a.rect(f, p, m - f, h - p), a.clip(), a.translate(u, d);
	let ie = s.cf.length ? vi(s, c) : null;
	a.textBaseline = "middle";
	for (let e = ne; e <= re; e++) for (let n = S; n <= te; n++) {
		let r = ji(o, s, e, n);
		if (!r.w || !r.h || r.x !== o.xs[n] || r.y !== o.ys[e]) continue;
		let i = s.cells.get(U(e, n)), l = i?.s == null ? void 0 : c.styles[i.s], u = ie ? Ei(ie, e, n) : void 0, d = Fi(s, e, n), f = u?.fill || l?.fill;
		if (f && (a.fillStyle = f, a.fillRect(r.x, r.y, r.w, r.h)), (s.comments.has(U(e, n)) || s.threads.has(U(e, n))) && (a.fillStyle = "#c00000", a.beginPath(), a.moveTo(r.x + r.w - 7, r.y), a.lineTo(r.x + r.w, r.y), a.lineTo(r.x + r.w, r.y + 7), a.closePath(), a.fill()), u?.bar && (a.save(), a.globalAlpha = .65, a.fillStyle = u.bar.color, a.fillRect(r.x + 1, r.y + 2, Math.max(1, (r.w - 2) * u.bar.fraction), Math.max(1, r.h - 4)), a.restore()), t.showGrid && (a.strokeStyle = g, a.lineWidth = 1 / t.zoom, a.strokeRect(r.x + .5, r.y + .5, r.w, r.h)), l?.border) {
			a.strokeStyle = "#000", a.lineWidth = 1 / t.zoom;
			let e = l.border;
			a.beginPath(), e.top && (a.moveTo(r.x, r.y + .5), a.lineTo(r.x + r.w, r.y + .5)), e.bottom && (a.moveTo(r.x, r.y + r.h - .5), a.lineTo(r.x + r.w, r.y + r.h - .5)), e.left && (a.moveTo(r.x + .5, r.y), a.lineTo(r.x + .5, r.y + r.h)), e.right && (a.moveTo(r.x + r.w - .5, r.y), a.lineTo(r.x + r.w - .5, r.y + r.h)), a.stroke();
		}
		if (i && i.v != null && i.v !== "") {
			let e = l?.font, t = e?.size || 11, n = u?.bold ?? e?.bold;
			a.font = `${u?.italic ?? e?.italic ? "italic " : ""}${n ? "bold " : ""}${t}px ${e?.name || "Calibri"}, Carlito, sans-serif`, a.fillStyle = u?.color || (d ? "#0563C1" : e?.color) || Pi("--ink", "#000");
			let o = i.t === "e" ? String(i.v) : dr(i.v, l?.numFmt);
			u?.icon && u.icon.showValue && (a.save(), a.font = `${Math.max(9, t - 1)}px sans-serif`, a.textAlign = "left", a.fillStyle = zi(u.icon.index, u.icon.count), a.fillText(Ri(u.icon.set, u.icon.index), r.x + 2, r.y + r.h / 2), a.restore());
			let s = l?.align?.h || (typeof i.v == "number" ? "right" : "left"), c = r.x + 3 + (u?.icon?.showValue ? 13 : 0);
			if (a.textAlign = "left", s === "right" ? (c = r.x + r.w - 3, a.textAlign = "right") : s === "center" && (c = r.x + r.w / 2, a.textAlign = "center"), a.save(), a.beginPath(), a.rect(r.x, r.y, r.w, r.h), a.clip(), a.fillText(o, c, r.y + r.h / 2), d) {
				let e = a.measureText(o).width, n = s === "right" ? c - e : s === "center" ? c - e / 2 : c;
				a.strokeStyle = "#0563C1", a.lineWidth = 1, a.beginPath(), a.moveTo(n, r.y + r.h / 2 + t / 2 + 1), a.lineTo(n + e, r.y + r.h / 2 + t / 2 + 1), a.stroke();
			}
			a.restore();
		}
	}
	let ae = s.autoFilter;
	if (ae && ae.ref.r1 >= ne && ae.ref.r1 <= re) {
		let e = o.ys[ae.ref.r1 + 1] - 14;
		a.save(), a.font = "11px sans-serif", a.textAlign = "center";
		for (let t = Math.max(S, ae.ref.c1); t <= Math.min(te, ae.ref.c2); t++) {
			let n = ae.cols.find((e) => e.col === t - ae.ref.c1);
			if (n?.hiddenButton || o.xs[t + 1] - o.xs[t] < 15) continue;
			let r = o.xs[t + 1] - 15;
			a.fillStyle = v, a.fillRect(r, e, 14, 13), a.fillStyle = b, a.fillText(n?.values || n?.custom || n?.blank ? "◆" : "▼", r + 7, e + 7);
		}
		a.restore();
	}
	for (let e of s.charts) Li(a, e, s, c, o);
	let oe = Vi(l), se = o.xs[oe.c1], ce = o.ys[oe.r1], le = o.xs[oe.c2 + 1] - se, ue = o.ys[oe.r2 + 1] - ce;
	a.fillStyle = x, a.fillRect(se, ce, le, ue), a.strokeStyle = ee, a.lineWidth = 2 / t.zoom, a.strokeRect(se + 1, ce + 1, le - 2, ue - 2);
	let de = ji(o, s, l.r, l.c);
	if (a.strokeStyle = ee, a.lineWidth = 2 / t.zoom, a.strokeRect(de.x + 1, de.y + 1, de.w - 2, de.h - 2), a.restore(), s.showHeaders === !1) return;
	a.save();
	let fe = a.createLinearGradient(0, 0, 0, 22);
	fe.addColorStop(0, _), fe.addColorStop(1, v), a.fillStyle = fe, a.fillRect(0, 0, m, 22), a.fillRect(0, 0, 46, h), a.strokeStyle = y, a.lineWidth = 1 / t.zoom, a.font = `11px ${Pi("--ui-font", "Tahoma")}`, a.fillStyle = b, a.textAlign = "center", a.textBaseline = "middle";
	for (let e = S; e <= te; e++) {
		let t = o.xs[e] + u, n = o.xs[e + 1] - o.xs[e];
		n && (e >= oe.c1 && e <= oe.c2 && (a.fillStyle = Pi("--hdr-sel-b", "#F8C55E"), a.fillRect(t, 0, n, 22), a.fillStyle = b), a.strokeRect(t + .5, .5, n, 22), a.fillText(Kn(e), t + n / 2, 11));
	}
	a.textAlign = "center";
	for (let e = ne; e <= re; e++) {
		let t = o.ys[e] + d, n = o.ys[e + 1] - o.ys[e];
		n && (e >= oe.r1 && e <= oe.r2 && (a.fillStyle = Pi("--hdr-sel-b", "#F8C55E"), a.fillRect(0, t, 46, n), a.fillStyle = b), a.strokeRect(.5, t + .5, 46, n), a.fillText(String(e + 1), 23, t + n / 2));
	}
	a.fillStyle = fe, a.fillRect(0, 0, 46, 22), a.strokeRect(.5, .5, 46, 22), a.restore();
}
function Li(e, t, n, r, i) {
	if (t.anchor.c >= i.nw || t.anchor.r >= i.nh) return;
	let a = i.xs[t.anchor.c] ?? 46, o = i.ys[t.anchor.r] ?? 22, s = i.xs[Math.min(i.nw, t.anchor.c2 + 1)] ?? a + 400, c = i.ys[Math.min(i.nh, t.anchor.r2 + 1)] ?? o + 260, l = Math.max(180, s - a), u = Math.max(120, c - o);
	e.save(), e.fillStyle = "#ffffff", e.strokeStyle = "#7f7f7f", e.lineWidth = 1, e.fillRect(a + 2, o + 2, l - 4, u - 4), e.strokeRect(a + 2.5, o + 2.5, l - 5, u - 5), e.fillStyle = "#222", e.font = "bold 12px Calibri, Carlito, sans-serif", e.textAlign = "center", e.textBaseline = "top", t.title && e.fillText(t.title, a + l / 2, o + 8);
	let d = a + 34, f = o + (t.title ? 28 : 14), p = l - 48, m = u - (t.title ? 48 : 34);
	e.strokeStyle = "#d9d9d9", e.beginPath(), e.moveTo(d, f), e.lineTo(d, f + m), e.lineTo(d + p, f + m), e.stroke();
	let h = 0, g = 1, _ = t.series.map((e) => ({
		s: e,
		values: ri(r, n, e.values).map((e) => typeof e == "number" ? (h = Math.min(h, e), g = Math.max(g, e), e) : NaN)
	})), v = g - h || 1;
	if (t.type === "line") {
		let t = Math.max(1, ..._.map((e) => e.values.length));
		_.forEach(({ s: n, values: r }, i) => {
			e.strokeStyle = n.color || [
				"#5B9BD5",
				"#ED7D31",
				"#70AD47",
				"#A5A5A5"
			][i % 4], e.lineWidth = 2, e.beginPath(), r.forEach((n, i) => {
				if (!Number.isFinite(n)) return;
				let a = d + (t === 1 ? p / 2 : i * p / (t - 1)), o = f + m - (n - h) / v * m;
				Number.isFinite(r[i - 1]) ? e.lineTo(a, o) : e.moveTo(a, o);
			}), e.stroke();
		});
	} else {
		let t = p / Math.max(1, ..._.map((e) => e.values.length)), n = Math.max(2, t / Math.max(1, _.length) * .72);
		_.forEach(({ s: r, values: i }, a) => i.forEach((i, o) => {
			if (!Number.isFinite(i)) return;
			let s = i / v * m, c = d + o * t + a * n + (t - n * _.length) / 2;
			e.fillStyle = r.color || [
				"#5B9BD5",
				"#ED7D31",
				"#70AD47",
				"#A5A5A5"
			][a % 4], e.fillRect(c, f + m * g / v - s, n - 1, s);
		}));
	}
	e.restore();
}
function Ri(e, t) {
	return /3TrafficLights|4TrafficLights|3Symbols|4Symbols/i.test(e) ? "●" : /Arrows/i.test(e) ? [
		"↓",
		"↘",
		"→",
		"↗",
		"↑"
	][Math.min(t, 4)] : /Stars/i.test(e) ? "★" : /Flags/i.test(e) ? "⚑" : /Ratings/i.test(e) ? t >= 2 ? "★" : "☆" : t === 0 ? "●" : t === 1 ? "◆" : "▲";
}
function zi(e, t) {
	return t >= 3 ? [
		"#C00000",
		"#FFC000",
		"#70AD47",
		"#5B9BD5",
		"#4472C4"
	][Math.min(e, 4)] : e === 0 ? "#C00000" : "#70AD47";
}
function Bi(e, t) {
	let n = 0, r = e.length - 1;
	for (; n < r;) {
		let i = n + r >> 1;
		e[i] < t ? n = i + 1 : r = i;
	}
	return n;
}
function Vi(e) {
	return {
		r1: Math.min(e.r, e.r2),
		c1: Math.min(e.c, e.c2),
		r2: Math.max(e.r, e.r2),
		c2: Math.max(e.c, e.c2)
	};
}
// src/engine/filter.ts
function Hi(e, t, n) {
	let r = e.cells.get(U(t, n))?.v;
	return typeof r == "boolean" ? r ? "TRUE" : "FALSE" : String(r ?? "");
}
function Ui(e) {
	let t = new Set(e.values?.map((e) => e.toUpperCase())), n = e.custom?.list.map(({ op: e, val: t }) => {
		let n = ir(t);
		return (r) => {
			let i = r !== "" && t !== "" && Number.isFinite(+r) && Number.isFinite(+t), a = i ? +r - t : r.toUpperCase().localeCompare(t.toUpperCase());
			switch (e) {
				case "greaterThan": return r !== "" && a > 0;
				case "greaterThanOrEqual": return r !== "" && a >= 0;
				case "lessThan": return r !== "" && a < 0;
				case "lessThanOrEqual": return r !== "" && a <= 0;
				case "notEqual": return i ? a !== 0 : !n(r);
				default: return i ? a === 0 : n(r);
			}
		};
	});
	return (r) => n?.length ? e.custom?.and ? n.every((e) => e(r)) : n.some((e) => e(r)) : !e.values && !e.blank ? !0 : r === "" ? !!e.blank : t.has(r.toUpperCase());
}
function Wi(e, t) {
	let n = t.cols.map((e) => ({
		c: t.ref.c1 + e.col,
		test: Ui(e)
	}));
	return (t) => n.every(({ c: n, test: r }) => r(Hi(e, t, n)));
}
function Gi(e) {
	let t = e.autoFilter;
	if (!t || t.unsupported || !t.cols.length) return;
	let n = Wi(e, t);
	for (let r of e.hiddenRows) r > t.ref.r1 && r <= t.ref.r2 && !n(r) && e.filteredRows.add(r);
}
function Ki(e, t) {
	if (t?.unsupported || e.autoFilter?.unsupported) return;
	let n = t?.cols.some((e) => e.values || e.blank || e.custom);
	if (n || e.sheetPrRaw) {
		let t = T(e.sheetPrRaw || "<sheetPr/>");
		n ? t.setAttribute("filterMode", 1) : t.removeAttribute("filterMode"), e.sheetPrRaw = E(t);
	}
	for (let t of e.filteredRows) e.hiddenRows.delete(t);
	if (e.filteredRows.clear(), e.autoFilter = t, !t || !n) return;
	let r = Wi(e, t);
	for (let n = t.ref.r1 + 1; n <= t.ref.r2; n++) !e.hiddenRows.has(n) && !r(n) && (e.filteredRows.add(n), e.hiddenRows.add(n));
}
function qi(e, t, n, r) {
	let i = (e.autoFilter?.cols ?? []).filter((e) => e.col !== n);
	r && i.push(r), Ki(e, {
		ref: t,
		cols: i.sort((e, t) => e.col - t.col),
		sortRaw: e.autoFilter?.sortRaw
	});
}
// src/engine/pivots.ts
function Ji(e, t, n) {
	if (t.external || !t.cachePart || t.refreshOnLoad == null || !t.fields?.length) return;
	let r = e.sheets.find((e) => e.name.toLowerCase() === t.sourceSheet?.toLowerCase()), i = /^([a-z]{1,3}[1-9]\d{0,6}):([a-z]{1,3}[1-9]\d{0,6})$/i.exec(n.replace(/\$/g, ""));
	if (!r || !i) return;
	let a = W(i[1]), o = W(i[2]);
	if (!(o.c >= 16384 || o.r >= 1048576 || o.r <= a.r || o.c - a.c + 1 !== t.fields.length) && !t.fields.some((e, t) => !e || r.cells.get(U(a.r, a.c + t))?.v !== e)) return {
		sheet: r,
		a,
		b: o
	};
}
function Yi(e, t, n, r, i = !1) {
	if (r && (!t.summary || !t.part || ![
		"sum",
		"count",
		"countNums",
		"average",
		"min",
		"max"
	].includes(r))) return !1;
	let a = Ji(e, t, n.trim());
	if (!a) return !1;
	let { a: o, b: s, sheet: c } = a, l = e.sheets.flatMap((e) => e.reports ?? []).filter((e) => e.cachePart === t.cachePart);
	if (!l.length || l.some((e) => e.external || e.refreshOnLoad == null)) return !1;
	for (let e of c.reports ?? []) {
		if (!e.location) continue;
		let [t, n] = e.location.replace(/\$/g, "").split(":"), r = W(t), i = W(n ?? t);
		if (r && i && r.r <= s.r && i.r >= o.r && r.c <= s.c && i.c >= o.c) return !1;
	}
	let u;
	if (i) {
		if (!t.cacheLabels || l.some((e) => !e.cacheLabels) || s.r - o.r > 1e5) return !1;
		let e = t.cacheLabels.slice(), n = new Map(e.map((e, t) => [e, t])), r = [];
		for (let t = o.r + 1; t <= s.r; t++) {
			let i = c.cells.get(U(t, o.c)), a = c.cells.get(U(t, o.c + 1));
			if (!i || i.f || i.t === "e" || typeof i.v != "string" || !i.v.trim() || /[\r\n\t]|_x[\da-f]{4}_/i.test(i.v) || !a || a.f || typeof a.v != "number" || !Number.isFinite(a.v) || a.t === "e") return !1;
			n.has(i.v) || (n.set(i.v, e.length), e.push(i.v)), r.push([n.get(i.v), a.v]);
		}
		u = {
			labels: e,
			records: r
		};
	}
	r && t.summary && t.summary.operation !== r && (t.summary = {
		...t.summary,
		operation: r
	}, t.operationEdited = !0);
	for (let e of l) e.cacheSnapshot = u, e.source = `${U(o.r, o.c)}:${U(s.r, s.c)}`, e.refreshOnLoad = e.sourceEdited = !0;
	return !0;
}
function Xi(e, t) {
	let n = Ji(e, t, t.source || "");
	if (!n || !t.summary) return;
	let { sheet: r, a: i, b: a } = n, { row: o, value: s, operation: c } = t.summary, l = /* @__PURE__ */ new Map();
	for (let e = i.r + 1; e <= a.r; e++) {
		let t = r.cells.get(U(e, i.c + o)), n = r.cells.get(U(e, i.c + s));
		if (t?.t === "e" || n?.t === "e") return;
		let a = String(t?.v ?? ""), u = `${typeof t?.v}:${a.toUpperCase()}`, d = l.get(u);
		d || (d = {
			label: a,
			total: 0,
			n: 0
		}, l.set(u, d));
		let f = n?.v;
		c === "count" ? f != null && d.total++ : typeof f == "number" && (c === "min" ? d.total = d.n ? Math.min(d.total, f) : f : c === "max" ? d.total = d.n ? Math.max(d.total, f) : f : d.total += c === "countNums" ? 1 : f, d.n++);
	}
	return Array.from(l.values(), (e) => ({
		label: e.label,
		value: c === "average" ? e.n ? e.total / e.n : null : e.total
	}));
}
// src/engine/slicers.ts
var Zi = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", Qi = (e, t) => e?.children.filter((e) => e.localName === t) ?? [], $i = (e, t) => Qi(Qi(Qi(e, "pivotFields")[0], "pivotField")[t], "items")[0]?.children.filter((e) => e.hasAttribute("x")) ?? [], ea = (e) => e === "1" || e === "true";
function ta(e, t) {
	let n = e.map((e) => Number(e.getAttribute("x") ?? -1));
	return n.length === t && new Set(n).size === t && n.every((e) => Number.isInteger(e) && e >= 0 && e < t);
}
function na(e, t, n) {
	let r = t.sheets.flatMap((e) => e.reports ?? []);
	for (let i of e.relsOf("xl/workbook.xml")) {
		if (i.mode === "External" || !i.type.endsWith("/slicerCache")) continue;
		let a = He("xl/workbook.xml", i.target);
		if (!e.has(a)) continue;
		let o = e.xml(a), s = o.getAttribute("name"), c = r.filter((e) => e.kind === "slicer" && e.source === s);
		if (!c.length || o.namespaceURI !== Zi) continue;
		let l = o.getElementsByTagNameNS(Zi, "pivotTable"), u = o.getElementsByTagNameNS(Zi, "tabular")[0];
		if (l.length !== 1 || !u) continue;
		let d = t.sheets[n.findIndex((e) => e.getAttribute("sheetId") === l[0].getAttribute("tabId"))]?.reports?.find((e) => e.kind === "pivot" && e.name === l[0].getAttribute("name"));
		if (!d?.cachePart || !d.part || d.refreshOnLoad == null) continue;
		let f = e.xml(d.cachePart), p = e.xml(d.part), m = d.fields?.indexOf(o.getAttribute("sourceName") ?? "") ?? -1, h = Qi(p, "rowFields")[0]?.children;
		if (m < 0 || h?.length !== 1 || h[0].getAttribute("x") !== String(m) || Qi(p, "filters").length) continue;
		let g = f.getElementsByTagNameNS(Zi, "pivotCacheDefinition")[0]?.getAttribute("pivotCacheId");
		if (!g || g !== u.getAttribute("pivotCacheId")) continue;
		let _ = Qi(Qi(f, "cacheFields")[0], "cacheField")[m], v = Qi(_, "sharedItems")[0]?.children ?? [];
		if (!v.length || v.length > 500 || v.some((e) => e.localName !== "s" || !e.getAttribute("v")) || Qi(_, "fieldGroup").length) continue;
		let y = Qi(u, "items")[0]?.children ?? [], b = $i(p, m);
		if (!ta(y, v.length) || !ta(b, v.length) || y.some((e) => e.localName !== "i" || ea(e.getAttribute("nd")))) continue;
		let x = y.filter((e) => ea(e.getAttribute("s"))).map((e) => Number(e.getAttribute("x")));
		if (x.length && !b.some((e) => ea(e.getAttribute("h")) === x.includes(Number(e.getAttribute("x"))))) {
			for (let e of c) e.selection = {
				part: a,
				pivot: d.part,
				cache: d.cachePart,
				field: m,
				labels: v.map((e) => e.getAttribute("v")),
				selected: x
			};
			for (let e of r) e.cachePart === d.cachePart && delete e.cacheLabels;
		}
	}
}
function ra(e, t, n) {
	let r = t.selection, i = e.sheets.flatMap((e) => e.reports ?? []);
	if (!r || !i.includes(t) || !n.length || n.some((e) => !Number.isInteger(e) || e < 0 || e >= r.labels.length)) return !1;
	let a = i.find((e) => e.part === r.pivot && e.cachePart === r.cache);
	if (!a) return !1;
	for (let e of i) e.selection?.part === r.part && (e.selection = {
		...e.selection,
		selected: [...new Set(n)],
		edited: !0
	});
	return a.refreshOnLoad = !0, !0;
}
function ia(e, t) {
	let n = /* @__PURE__ */ new Set();
	for (let r of t.sheets.flatMap((e) => e.reports ?? [])) {
		let t = r.selection;
		if (!t?.edited || n.has(t.part)) continue;
		n.add(t.part);
		let i = e.xml(t.part), a = e.xml(t.pivot), o = e.xml(t.cache), s = i.getElementsByTagNameNS(Zi, "tabular")[0]?.getElementsByTagNameNS(Zi, "i") ?? [], c = $i(a, t.field), l = new Set(t.selected);
		if (i.getAttribute("name") !== r.source || !ta(s, t.labels.length) || !ta(c, t.labels.length) || !l.size) throw Error("Slicer source changed");
		for (let e of s) e.setAttribute("s", +!!l.has(Number(e.getAttribute("x"))));
		for (let e of c) e.setAttribute("h", +!l.has(Number(e.getAttribute("x"))));
		o.setAttribute("refreshOnLoad", 1), e.setPart(t.part, E(i)), e.setPart(t.pivot, E(a)), e.setPart(t.cache, E(o));
	}
}
// src/engine/xlsx-read.ts
D.s;
var aa = D.r, Z = (e, t) => e.children.filter((e) => e.localName === t), Q = (e, t) => e.children.find((e) => e.localName === t), $ = (e, t) => e ? e.getAttribute(t) : null, oa = {
	0: "General",
	1: "0",
	2: "0.00",
	3: "#,##0",
	4: "#,##0.00",
	5: "#,##0;[Red]-#,##0",
	9: "0%",
	10: "0.00%",
	11: "0.00E+00",
	12: "# ?/?",
	13: "# ??/??",
	14: "m/d/yy",
	15: "d-mmm-yy",
	16: "d-mmm",
	17: "mmm-yy",
	18: "h:mm AM/PM",
	19: "h:mm:ss AM/PM",
	20: "h:mm",
	21: "h:mm:ss",
	22: "m/d/yy h:mm",
	37: "#,##0;(#,##0)",
	38: "#,##0;[Red](#,##0)",
	39: "#,##0.00;(#,##0.00)",
	40: "#,##0.00;[Red](#,##0.00)",
	44: "_(\"$\"* #,##0.00_)",
	45: "mm:ss",
	46: "[h]:mm:ss",
	47: "mmss.0",
	48: "##0.0E+0",
	49: "@"
};
function sa(e) {
	let t = (e) => Me(e.replace(/\r\n?/g, "\n")), n = Q(e, "t");
	return n ? t(n.textContent) : Z(e, "r").map((e) => t(Q(e, "t")?.textContent || "")).join("");
}
function ca(e) {
	let t = {
		fonts: [],
		fills: [],
		borders: [],
		xfs: [],
		numFmts: /* @__PURE__ */ new Map(),
		dxfs: []
	};
	if (!e.has("xl/styles.xml")) return t;
	let n = e.xml("xl/styles.xml"), r = Q(n, "numFmts");
	if (r) for (let e of Z(r, "numFmt")) t.numFmts.set(+($(e, "numFmtId") || 0), $(e, "formatCode") || "General");
	let i = Q(n, "fonts");
	i && (t.fonts = Z(i, "font"));
	let a = Q(n, "fills");
	a && (t.fills = Z(a, "fill"));
	let o = Q(n, "borders");
	o && (t.borders = Z(o, "border"));
	let s = Q(n, "cellXfs");
	s && (t.xfs = Z(s, "xf"));
	let c = Q(n, "dxfs");
	return c && (t.dxfs = Z(c, "dxf").map((e) => ({
		style: la(e),
		raw: E(e)
	}))), t;
}
function la(e) {
	let t = {}, n = Q(e, "font");
	if (n) {
		let e = {}, r = Q(n, "sz");
		r && (e.size = +($(r, "val") || 11));
		let i = Q(n, "name");
		i && (e.name = $(i, "val") || void 0), Q(n, "b") && (e.bold = !0), Q(n, "i") && (e.italic = !0), Q(n, "u") && (e.underline = !0);
		let a = ua(Q(n, "color"));
		a && (e.color = a), Object.keys(e).length && (t.font = e);
	}
	let r = Q(e, "fill");
	if (r) {
		let e = Q(r, "patternFill"), n = ua(Q(e || r, "bgColor")) || ua(Q(e || r, "fgColor"));
		n && $(e, "patternType") !== "none" && (t.fill = n);
	}
	let i = Q(e, "border");
	if (i) {
		let e = {};
		for (let t of [
			"left",
			"right",
			"top",
			"bottom"
		]) {
			let n = Q(i, t);
			n && $(n, "style") && (e[t] = ua(Q(n, "color")) || "#000000");
		}
		Object.keys(e).length && (t.border = e);
	}
	return t;
}
function ua(e) {
	if (!e) return;
	let t = $(e, "rgb");
	if (t && t.length === 8) return ("#" + t.slice(2)).toLowerCase();
	if (t && t.length === 6) return ("#" + t).toLowerCase();
}
function da(e, t) {
	let n = {};
	if (!e) return n;
	let r = t.fonts[+($(e, "fontId") || 0)];
	if (r) {
		let e = {}, t = Q(r, "sz");
		t && (e.size = +($(t, "val") || 11));
		let i = Q(r, "name");
		i && (e.name = $(i, "val") || void 0), Q(r, "b") && (e.bold = !0), Q(r, "i") && (e.italic = !0), Q(r, "u") && (e.underline = !0);
		let a = ua(Q(r, "color"));
		a && (e.color = a), Object.keys(e).length && (n.font = e);
	}
	let i = t.fills[+($(e, "fillId") || 0)];
	if (i) {
		let e = Q(i, "patternFill"), t = ua(Q(e || i, "fgColor"));
		t && $(e, "patternType") !== "none" && (n.fill = t);
	}
	let a = t.borders[+($(e, "borderId") || 0)];
	if (a) {
		let e = {};
		for (let t of [
			"left",
			"right",
			"top",
			"bottom"
		]) {
			let n = Q(a, t);
			n && $(n, "style") && (e[t] = ua(Q(n, "color")) || "#000000");
		}
		Object.keys(e).length && (n.border = e);
	}
	let o = Q(e, "alignment");
	if (o) {
		let e = {}, t = $(o, "horizontal");
		t && (e.h = t === "general" ? void 0 : t);
		let r = $(o, "vertical");
		r && (e.v = r === "center" ? "middle" : r), $(o, "wrapText") === "1" && (e.wrap = !0), Object.keys(e).length && (n.align = e);
	}
	let s = +($(e, "numFmtId") || 0), c = t.numFmts.get(s) || oa[s];
	return c && c !== "General" && (n.numFmt = c), n;
}
function fa(e, t) {
	let n = [];
	return Z(t, "externalReference").forEach((t, r) => {
		let i = e.rel("xl/workbook.xml", t.getAttributeNS(aa, "id") || "");
		if (!i || i.mode === "External" || i.type !== D.rel + "/externalLink") return;
		let a = He("xl/workbook.xml", i.target);
		if (!e.has(a)) return;
		let o = Q(e.xml(a), "externalBook");
		if (!o) return;
		let s = Z(Q(o, "sheetNames") || o, "sheetName").map((e) => $(e, "val"));
		for (let e of Z(Q(o, "sheetDataSet") || o, "sheetData")) {
			let t = s[Number($(e, "sheetId"))];
			if (!t || Ca($(e, "refreshError"))) continue;
			let i = /* @__PURE__ */ new Map();
			for (let t of Z(e, "row")) for (let e of Z(t, "cell")) {
				let t = $(e, "r"), n = Q(e, "v")?.textContent, r = $(e, "t");
				t && n != null && (r === "b" ? i.set(t, {
					t: "b",
					v: Ca(n)
				}) : r === "e" ? i.set(t, {
					t: "e",
					v: n
				}) : r === "str" || r === "s" ? i.set(t, {
					t: "s",
					v: Me(n)
				}) : n && Number.isFinite(+n) && i.set(t, {
					t: "n",
					v: +n
				}));
			}
			n.push({
				name: `[${r + 1}]${t}`,
				cells: i
			});
		}
	}), n;
}
async function pa(e) {
	let t = await We.open(e), n = t.xml("xl/workbook.xml"), r = t.relsOf("xl/workbook.xml"), i = [];
	if (t.has("xl/sharedStrings.xml")) {
		let e = t.xml("xl/sharedStrings.xml");
		for (let t of Z(e, "si")) i.push(sa(t));
	}
	let a = ca(t), o = {
		sheets: [],
		styles: [{}],
		dxfs: a.dxfs,
		names: [],
		active: 0
	}, s = Q(n, "externalReferences");
	s && (o.externalSheets = fa(t, s)), a.xfs.length && (o.styles = a.xfs.map((e) => da(e, a)), o.sourceStyles = o.styles.map((e) => JSON.stringify(e)));
	let c = [], l = Q(n, "sheets"), u = l ? Z(l, "sheet") : [];
	for (let e of u) {
		let n = $(e, "name") || "Sheet", s = e.getAttributeNS(aa, "id") || $(e, "r:id") || "", l = r.find((e) => e.id === s), u = l ? He("xl/workbook.xml", l.target) : "";
		c.push(u);
		let d = Jn(n);
		d.sourcePart = u, u && t.has(u) && Ta(t, u, d, i, a, o), u && ba(t, u, d), u && ya(t, u, d), u && _a(t, u, d), u && va(t, u, d), o.sheets.push(d);
	}
	o.sheets.length || (o.sheets.push(Jn("Sheet1")), c.push("xl/worksheets/sheet1.xml"));
	let d = $(Q(n, "bookViews") && Q(Q(n, "bookViews"), "workbookView"), "activeTab");
	d && (o.active = Math.min(+d, o.sheets.length - 1));
	let f = Q(n, "definedNames");
	if (f) for (let e of Z(f, "definedName")) {
		let t = $(e, "name"), n = e.textContent.trim();
		if (!t || n === "") continue;
		let r = {
			name: t,
			ref: n.replace(/^=/, "")
		}, i = $(e, "localSheetId");
		i != null && +i >= 0 && +i < o.sheets.length && (r.scope = +i), $(e, "hidden") === "1" && (r.hidden = !0);
		let a = $(e, "comment");
		a && (r.comment = Me(a)), o.names.push(r);
	}
	return na(t, o, u), {
		wb: o,
		pkg: t,
		sheetParts: c
	};
}
function ma(e, t) {
	let n = [], r = (e) => {
		e.localName === t && n.push(e), e.children.forEach(r);
	};
	return r(e), n;
}
function ha(e, t) {
	return ma(e, t)[0];
}
function ga(e, t, n) {
	let r = e.xml(t), i = ha(r, "plotArea") || r, a = ha(i, "barChart"), o = ha(i, "lineChart"), s = {
		part: t,
		type: a ? "bar" : o ? "line" : "other",
		series: [],
		anchor: n
	}, c = Q(Q(r, "chart") || r, "title");
	c && (s.title = ma(c, "t").map((e) => e.textContent).join(""));
	let l = a || o;
	if (s.rangeEditable = !!l && !ha(r, "pivotSource") && i.children.filter((e) => e.localName.endsWith("Chart")).length === 1 && Z(l, "ser").every((e) => [
		"tx",
		"cat",
		"val"
	].every((t) => {
		let n = Q(e, t)?.children[0];
		return n?.localName === (t === "val" ? "numRef" : "strRef") && !!Q(n, "f") && !ha(n, "extLst");
	})), l) for (let e of Z(l, "ser")) {
		let t = {}, n = ha(e, "tx");
		n && (t.name = ma(n, "v").map((e) => e.textContent).join("")), n && (t.nameRef = ha(n, "f")?.textContent);
		let r = ha(e, "cat");
		r && (t.categories = ha(r, "f")?.textContent || void 0);
		let i = ha(e, "val");
		i && (t.values = ha(i, "f")?.textContent || void 0);
		let a = ha(e, "srgbClr");
		a && (t.color = "#" + ($(a, "val") || "5B9BD5")), s.series.push(t);
	}
	return s;
}
function _a(e, t, n) {
	let r = e.related(t, D.rel + "/drawing")[0];
	if (!r || !e.has(r)) return;
	let i = e.xml(r), a = e.relsOf(r);
	for (let t of i.children.filter((e) => e.localName === "twoCellAnchor" || e.localName === "oneCellAnchor")) {
		let i = Q(t, "from"), o = Q(t, "to"), s = i ? Q(i, "col") : void 0, c = i ? Q(i, "row") : void 0, l = +($(s, "value") || s?.textContent || 0), u = +($(c, "value") || c?.textContent || 0), d = o ? +(Q(o, "col")?.textContent || l + 8) : l + 8, f = o ? +(Q(o, "row")?.textContent || u + 15) : u + 15, p = ha(t, "chart"), m = p?.getAttributeNS(aa, "id") || $(p, "r:id"), h = m ? a.find((e) => e.id === m && e.type === D.rel + "/chart") : void 0;
		if (!h) continue;
		let g = He(r, h.target);
		e.has(g) && n.charts.push(ga(e, g, {
			r: u,
			c: l,
			r2: f,
			c2: d
		}));
	}
}
function va(e, t, n) {
	for (let r of e.relsOf(t)) {
		if (r.mode === "External" || !/\/(pivotTable|slicer|timeline)$/.test(r.type)) continue;
		let i = He(t, r.target);
		if (!e.has(i)) continue;
		let a = e.xml(i), o = n.reports ??= [];
		if (r.type === D.rel + "/pivotTable") {
			let t = e.related(i, D.rel + "/pivotCacheDefinition")[0], n = t && e.has(t) ? e.xml(t) : void 0, r = n && ha(n, "worksheetSource"), s = n ? Z(Q(n, "cacheFields") ?? n, "cacheField").map((e) => $(e, "name") || "") : [], c = !!r?.getAttributeNS(aa, "id"), l = n && r && !c && $(r, "ref") && $(r, "sheet") && !$(r, "name") && !["0", "false"].includes($(n, "enableRefresh") || "") && $(Q(n, "cacheSource"), "type") === "worksheet", u = Q(a, "rowFields")?.children, d = Q(a, "dataFields")?.children, f = l && u?.length === 1 && d?.length === 1 && !Q(a, "colFields") && !Q(a, "pageFields") && !Q(a, "filters") && !ha(a, "autoSortScope") && !ha(n, "fieldGroup") && !ma(a, "item").some((e) => ["1", "true"].includes($(e, "h") || "")) && !$(d[0], "showDataAs"), p = Number($(u?.[0], "x") ?? -1), m = Number($(d?.[0], "fld") ?? -1), h = $(d?.[0], "subtotal") || "sum", g = Q(n ?? a, "cacheFields")?.children ?? [], _ = Q(g[0] ?? a, "sharedItems")?.children ?? [], v = t && e.related(t, D.rel + "/pivotCacheRecords")[0], y = f && p === 0 && m === 1 && g.length === 2 && g.every((e) => e.children.length === 1 && e.children[0].localName === "sharedItems" && !$(e, "formula") && !Number($(e, "numFmtId"))) && _.every((e) => e.localName === "s" && !e.children.length && $(e, "v") != null) && !g[1].children[0].children.length && (v ? e.has(v) && e.xml(v).children.every((e) => e.localName === "r" && e.children.length === 2 && e.children[0].localName === "x" && e.children[1].localName === "n") : !n.getAttributeNS(aa, "id"));
			o.push({
				kind: "pivot",
				part: i,
				name: $(a, "name") || "",
				location: $(Q(a, "location"), "ref") || void 0,
				cacheLabels: y ? _.map((e) => $(e, "v")) : void 0,
				external: c,
				refreshOnLoad: l ? ["1", "true"].includes($(n, "refreshOnLoad") || "") : void 0,
				summary: f && s[p] && s[m] && [
					"sum",
					"count",
					"countNums",
					"average",
					"min",
					"max"
				].includes(h) ? {
					row: p,
					value: m,
					operation: h
				} : void 0,
				cachePart: t,
				fields: s,
				source: $(r, "ref") || $(r, "name") || void 0,
				sourceSheet: $(r, "sheet") || void 0
			});
		} else {
			let e = r.type.endsWith("/timeline") ? "timeline" : "slicer";
			for (let [t, n] of Z(a, e).entries()) o.push({
				kind: e,
				part: i,
				viewIndex: t,
				name: $(n, "caption") || $(n, "name") || "",
				source: $(n, "cache") || void 0
			});
		}
	}
}
function ya(e, t, n) {
	let r = "http://schemas.microsoft.com/office/2017/10/relationships/", i = e.related(t, r + "threadedComment")[0];
	if (!i || !e.has(i)) return;
	let a = e.related("xl/workbook.xml", r + "person")[0], o = /* @__PURE__ */ new Map();
	if (a && e.has(a)) for (let t of Z(e.xml(a), "person")) o.set($(t, "id") || "", $(t, "displayName") || "");
	let s = Z(e.xml(i), "threadedComment"), c = new Map(s.map((e) => [$(e, "id"), e]));
	for (let e of s) {
		let t = e, r = /* @__PURE__ */ new Set();
		for (; t && !$(t, "ref") && !r.has(t);) r.add(t), t = c.get($(t, "parentId"));
		let i = W($(t, "ref") || "");
		if (!i) continue;
		let a = U(i.r, i.c), s = n.threads.get(a) ?? [], l = {
			id: $(e, "id") || "",
			parent: $(e, "parentId") || void 0,
			author: o.get($(e, "personId") || "") || "",
			date: $(e, "dT") || "",
			text: Q(e, "text")?.textContent || "",
			resolved: Ca($(e, "done"))
		};
		l.parent ? s.push(l) : s.unshift(l), n.threads.set(a, s);
	}
}
function ba(e, t, n) {
	let r = e.related(t, D.rel + "/comments")[0];
	if (!r || !e.has(r)) return;
	let i = e.xml(r), a = Z(Q(i, "authors") || i, "author").map((e) => Me(e.textContent)), o = Q(i, "commentList");
	if (o) {
		for (let e of Z(o, "comment")) {
			let t = W($(e, "ref") || "");
			if (!t) continue;
			let r = sa(Q(e, "text") || e), i = +($(e, "authorId") || 0), o = {
				r: t.r,
				c: t.c,
				text: r,
				author: a[i] || ""
			};
			n.comments.set(U(t.r, t.c), o);
		}
		n.sourceNotes = new Map([...n.comments].map(([e, t]) => [e, { ...t }]));
	}
}
function xa(e, t, n) {
	let r = Q(e.xml(t), "hyperlinks");
	if (!r) return;
	let i = e.relsOf(t);
	for (let e of Z(r, "hyperlink")) {
		let [t, r] = ($(e, "ref") || "").split(":"), a = W(t), o = W(r || t);
		if (!a || !o) continue;
		let s = { ref: {
			r1: a.r,
			c1: a.c,
			r2: o.r,
			c2: o.c
		} }, c = e.getAttributeNS(aa, "id") || $(e, "r:id") || void 0, l = c ? i.find((e) => e.id === c && e.type === D.rel + "/hyperlink") : void 0;
		l && (s.target = l.target, s.relId = c);
		let u = $(e, "location");
		u != null && (s.location = u);
		let d = $(e, "display");
		d != null && (s.display = d);
		let f = $(e, "tooltip");
		f != null && (s.tooltip = f), n.links.push(s);
	}
}
function Sa(e, t) {
	let n = Q(e, "autoFilter");
	if (!n) return;
	let [r, i] = ($(n, "ref") || "").split(":"), a = W(r), o = W(i || r);
	if (!a || !o) return;
	let s = {
		ref: {
			r1: a.r,
			c1: a.c,
			r2: o.r,
			c2: o.c
		},
		cols: []
	};
	for (let e of Z(n, "filterColumn")) {
		let t = {
			col: +($(e, "colId") || 0),
			hiddenButton: Ca($(e, "hiddenButton")) || wa($(e, "showButton"))
		}, n = Q(e, "filters");
		n && (t.values = Z(n, "filter").map((e) => $(e, "val") || ""), t.blank = Ca($(n, "blank")));
		let r = Q(e, "customFilters");
		r && (t.custom = {
			and: Ca($(r, "and")),
			list: Z(r, "customFilter").map((e) => ({
				op: $(e, "operator") || void 0,
				val: $(e, "val") || ""
			}))
		}), (e.children.some((e) => e !== n && e !== r) || n?.children.some((e) => e.localName !== "filter")) && (s.unsupported = !0), s.cols.push(t);
	}
	s.source = {
		xml: E(n),
		criteria: JSON.stringify({
			ref: s.ref,
			cols: s.cols
		})
	}, s.sortRaw = E(Q(n, "sortState") ?? null), t.autoFilter = s, Gi(t);
}
var Ca = (e) => e === "1" || e === "true", wa = (e) => e === "0" || e === "false";
function Ta(e, t, n, r, i, a) {
	let o = e.xml(t), s = Q(o, "sheetPr");
	s && (n.sheetPrRaw = E(s));
	let c = Q(o, "sheetFormatPr");
	if (c) {
		n.sheetFormatRaw = E(c);
		let e = Number($(c, "defaultRowHeight")), t = Number($(c, "defaultColWidth"));
		e > 0 && (n.defaultRowHeight = e), t > 0 && (n.defaultColWidth = Math.round(t * 7 + 5));
	}
	n.rowBreaksRaw = E(Q(o, "rowBreaks") ?? null), n.colBreaksRaw = E(Q(o, "colBreaks") ?? null), n.legacyDrawingRaw = E(Q(o, "legacyDrawing") ?? null);
	let l = Q(o, "cols");
	if (l) for (let e of Z(l, "col")) {
		let t = +($(e, "min") || 1), r = +($(e, "max") || t), i = +($(e, "width") || 8.43);
		for (let a = Math.max(1, t); a <= r && a <= 16384; a++) $(e, "width") != null && n.colWidths.set(a - 1, Math.round(i * 7 + 5)), Ca($(e, "hidden")) && n.hiddenCols.add(a - 1);
	}
	let u = Q(o, "sheetData"), d = /* @__PURE__ */ new Map(), f = [];
	if (u) for (let e of Z(u, "row")) {
		let t = ($(e, "r") || 1) - 1, a = $(e, "ht");
		a && n.rowHeights.set(t, +a), Ca($(e, "hidden")) && n.hiddenRows.add(t);
		for (let t of Z(e, "c")) {
			let e = W($(t, "r") || "");
			if (!e) continue;
			let a = $(t, "t") || "n", o = $(t, "s"), s = Q(t, "v"), c = Q(t, "f"), l = {};
			if (c) {
				l.f = Me(c.textContent);
				let t = $(c, "si");
				$(c, "t") === "shared" && t != null && (l.f ? d.set(t, {
					...e,
					formula: l.f
				}) : f.push({
					...e,
					id: t,
					cell: l
				}));
			}
			if (a === "s") l.v = r[+(s?.textContent || 0)] ?? "", l.t = "s";
			else if (a === "inlineStr") {
				let e = Q(t, "is");
				l.v = e ? sa(e) : "", l.t = "s";
			} else if (a === "str") l.v = s?.textContent || "", l.t = "s";
			else if (a === "b") l.v = s?.textContent === "1", l.t = "b";
			else if (a === "e") l.v = s?.textContent || "#VALUE!", l.t = "e";
			else {
				let e = s?.textContent;
				l.v = e != null && e !== "" ? +e : null, l.t = "n";
			}
			o != null && i.xfs[+o] && (l.s = +o), (l.v != null || l.f != null || l.s != null) && n.cells.set(U(e.r, e.c), l);
		}
	}
	for (let { r: e, c: t, id: n, cell: r } of f) {
		let i = d.get(n);
		i ? r.f = _r(i.formula, e - i.r, t - i.c) : delete r.f;
	}
	let p = Q(o, "mergeCells");
	if (p) for (let e of Z(p, "mergeCell")) {
		let [t, r] = ($(e, "ref") || "").split(":"), i = W(t), a = W(r || t);
		i && a && n.merges.push({
			r1: i.r,
			c1: i.c,
			r2: a.r,
			c2: a.c
		});
	}
	let m = Q(o, "sheetViews"), h = m && Q(m, "sheetView");
	if (h && m) {
		n.sheetViewRaw = E(m);
		let e = Number($(h, "zoomScale"));
		e >= 10 && e <= 400 && (n.zoom = e), n.showGrid = !wa($(h, "showGridLines")), n.showHeaders = !wa($(h, "showRowColHeaders"));
	}
	let g = h && Q(h, "pane");
	if (g && ["frozen", "frozenSplit"].includes($(g, "state") || "")) {
		let e = +($(g, "xSplit") || 0), t = +($(g, "ySplit") || 0);
		(e || t) && (n.frozen = {
			rows: t,
			cols: e
		});
	}
	let _ = Q(o, "printOptions");
	_ && (n.print.gridLines = $(_, "gridLines") === "1", n.print.headings = $(_, "headings") === "1", n.print.horizontalCentered = $(_, "horizontalCentered") === "1", n.print.verticalCentered = $(_, "verticalCentered") === "1");
	let v = Q(o, "pageMargins");
	v && (n.print.margins = {
		left: +($(v, "left") || .75),
		right: +($(v, "right") || .75),
		top: +($(v, "top") || 1),
		bottom: +($(v, "bottom") || 1),
		header: +($(v, "header") || .5),
		footer: +($(v, "footer") || .5)
	});
	let y = Q(o, "pageSetup");
	if (y) {
		let e = $(y, "orientation");
		(e === "portrait" || e === "landscape") && (n.print.orientation = e);
		let t = $(y, "paperSize");
		t && (n.print.paperSize = +t);
		let r = $(y, "scale");
		r && (n.print.scale = +r);
		let i = $(y, "fitToWidth");
		i && (n.print.fitToWidth = +i);
		let a = $(y, "fitToHeight");
		a && (n.print.fitToHeight = +a);
	}
	for (let e of Z(o, "conditionalFormatting")) {
		let t = di($(e, "sqref") || "");
		if (t.length) for (let r of Z(e, "cfRule")) n.cf.push(Da(r, t));
	}
	let b = Q(o, "dataValidations");
	if (b) for (let e of Z(b, "dataValidation")) {
		let t = ka(e);
		t && n.dv.push(t);
	}
	let x = Q(o, "extLst");
	if (x) for (let e of Z(x, "ext")) {
		let t = e.children.find((e) => e.localName === "dataValidations" && e.namespaceURI === "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
		if (!t) n.extensionsRaw = (n.extensionsRaw || "") + E(e);
		else for (let e of Z(t, "dataValidation")) {
			let t = ka(e, !0);
			t && n.dv.push(t);
		}
	}
	Sa(o, n);
	let ee = Q(o, "tableParts");
	ee && (n.tablePartsRaw = E(ee));
	let S = Q(o, "sheetProtection");
	S && (n.sheetProtectionRaw = E(S));
	let te = Q(o, "headerFooter");
	te && (n.headerFooterRaw = E(te)), xa(e, t, n);
}
var Ea = /* @__PURE__ */ new Set([
	"cellIs",
	"containsText",
	"notContains",
	"beginsWith",
	"endsWith",
	"duplicateValues",
	"uniqueValues",
	"top10",
	"aboveAverage",
	"expression",
	"containsBlanks",
	"notContainsBlanks",
	"containsErrors",
	"noErrors"
]);
function Da(e, t) {
	let n = $(e, "type") || "";
	if (!Ea.has(n) && ![
		"colorScale",
		"dataBar",
		"iconSet"
	].includes(n)) return {
		type: n,
		priority: +($(e, "priority") || 1),
		ranges: t,
		raw: E(e)
	};
	let r = {
		type: n,
		priority: +($(e, "priority") || 1),
		ranges: t
	}, i = $(e, "operator");
	i && (r.operator = i);
	let a = $(e, "dxfId");
	a != null && (r.dxfId = +a), $(e, "stopIfTrue") === "1" && (r.stopIfTrue = !0);
	let o = $(e, "text");
	o != null && (r.text = o);
	let s = $(e, "rank");
	s != null && (r.rank = +s), $(e, "percent") === "1" && (r.percent = !0), $(e, "bottom") === "1" && (r.bottom = !0), $(e, "aboveAverage") === "0" && (r.aboveAverage = !1), $(e, "equalAverage") === "1" && (r.equalAverage = !0);
	let c = $(e, "stdDev");
	c != null && (r.stdDev = +c);
	let l = Z(e, "formula").map((e) => e.textContent);
	l.length && (r.formulas = l);
	let u = Q(e, "colorScale");
	u && (r.colorScale = {
		cfvo: Z(u, "cfvo").map(Oa),
		colors: Z(u, "color").map((e) => ua(e) || "#FFFFFF")
	});
	let d = Q(e, "dataBar");
	d && (r.dataBar = {
		cfvo: Z(d, "cfvo").map(Oa),
		color: ua(Q(d, "color")) || "#638EC6",
		showValue: $(d, "showValue") !== "0",
		minLength: +($(d, "minLength") || 10),
		maxLength: +($(d, "maxLength") || 90),
		gradient: $(d, "gradient") !== "0"
	});
	let f = Q(e, "iconSet");
	return f && (r.iconSet = {
		set: $(f, "iconSet") || "3TrafficLights1",
		cfvo: Z(f, "cfvo").map(Oa),
		reverse: $(f, "reverse") === "1",
		showValue: $(f, "showValue") !== "0",
		percent: $(f, "percent") !== "0"
	}), r;
}
function Oa(e) {
	let t = { type: $(e, "type") || "num" }, n = $(e, "val");
	return n != null && (t.value = n), $(e, "gte") != null && (t.gte = $(e, "gte") !== "0"), t;
}
function ka(e, t = !1) {
	let n = di(t ? Q(e, "sqref")?.textContent || "" : $(e, "sqref") || "");
	if (!n.length) return null;
	let r = {
		type: $(e, "type") || "none",
		ranges: n
	}, i = $(e, "operator");
	i && (r.operator = i), $(e, "allowBlank") === "1" && (r.allowBlank = !0), $(e, "showDropDown") === "1" && (r.showDrop = !1), $(e, "showInputMessage") === "1" && (r.showInput = !0), $(e, "showErrorMessage") === "1" && (r.showError = !0);
	let a = $(e, "errorStyle");
	a && (r.errorStyle = a);
	for (let t of [
		"promptTitle",
		"prompt",
		"errorTitle",
		"error"
	]) {
		let n = $(e, t);
		n != null && (r[t] = Me(n));
	}
	let o = t ? Aa(e, "formula1") : Q(e, "formula1")?.textContent, s = t ? Aa(e, "formula2") : Q(e, "formula2")?.textContent;
	return o != null && o !== "" && (r.f1 = o), s != null && s !== "" && (r.f2 = s), t && (r.x14 = !0), r;
}
function Aa(e, t) {
	let n = Q(e, t);
	if (n) return (n.children.find((e) => e.localName === "f" && (e.namespaceURI === "http://schemas.microsoft.com/office/excel/2006/main" || e.prefix === "xm")) || Q(n, "f"))?.textContent.trim();
}
// src/engine/xlsx-write.ts
var ja = D.s, Ma = D.r, Na = `xmlns="${ja}" xmlns:r="${Ma}"`;
function Pa(e) {
	return Math.max(0, Math.round((e - 5) / 7 * 100) / 100);
}
function Fa(e, t) {
	let n = e.strings.get(t);
	return n ?? (n = e.strList.length, e.strList.push(t), e.strings.set(t, n)), n;
}
function Ia(e, t, n, r) {
	let i = U(t, n), a = r.s ? ` s="${r.s}"` : "";
	if (r.f != null) {
		let e = r.t === "s" ? "str" : r.t, t = e && e !== "n" ? ` t="${e}"` : "", n = typeof r.v == "boolean" ? Number(r.v) : r.v, o = n == null || typeof n == "number" && !Number.isFinite(n) ? "" : `<v>${w(String(n), !0)}</v>`;
		return `<c r="${i}"${a}${t}><f>${w(r.f.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\p{L}\p{N}_.])(XLOOKUP|XMATCH)(?=\()/giu, (e, t) => t ? "_xlfn." + t.toUpperCase() : e))}</f>${o}</c>`;
	}
	return r.t === "e" ? `<c r="${i}"${a} t="e"><v>${w(String(r.v))}</v></c>` : r.t === "b" ? `<c r="${i}"${a} t="b"><v>${+!!r.v}</v></c>` : typeof r.v == "string" ? `<c r="${i}"${a} t="s"><v>${Fa(e, r.v)}</v></c>` : typeof r.v == "number" ? `<c r="${i}"${a}><v>${r.v}</v></c>` : a ? `<c r="${i}"${a}/>` : "";
}
function La(e) {
	let t = U(e.ref.r1, e.ref.c1), n = U(e.ref.r2, e.ref.c2);
	return t === n ? t : `${t}:${n}`;
}
function Ra(e) {
	return e.links.length ? `<hyperlinks>${e.links.map((e) => {
		let t = `ref="${C(La(e))}"`;
		return e.relId && e.target && (t += ` r:id="${C(e.relId)}"`), e.location && (t += ` location="${C(e.location)}"`), e.display && (t += ` display="${C(e.display)}"`), e.tooltip && (t += ` tooltip="${C(e.tooltip)}"`), `<hyperlink ${t}/>`;
	}).join("")}</hyperlinks>` : "";
}
function za(e) {
	if (!e) return "";
	if (e.source?.criteria === JSON.stringify({
		ref: e.ref,
		cols: e.cols
	})) return io(e.source.xml);
	let t = `<autoFilter ref="${C(U(e.ref.r1, e.ref.c1))}:${C(U(e.ref.r2, e.ref.c2))}"`;
	if (!e.cols.length && !e.sortRaw) return t + "/>";
	t += ">";
	for (let n of e.cols) t += `<filterColumn colId="${n.col}"${n.hiddenButton ? " hiddenButton=\"1\"" : ""}>`, (n.values || n.blank) && (t += `<filters${n.blank ? " blank=\"1\"" : ""}>${(n.values || []).map((e) => `<filter val="${C(e)}"/>`).join("")}</filters>`), n.custom && (t += `<customFilters${n.custom.and ? " and=\"1\"" : ""}>${n.custom.list.map((e) => `<customFilter${e.op ? ` operator="${C(e.op)}"` : ""} val="${C(e.val)}"/>`).join("")}</customFilters>`), t += "</filterColumn>";
	return t + io(e.sortRaw) + "</autoFilter>";
}
function Ba(e) {
	let t = T(e.sheetViewRaw || `<sheetViews xmlns="${ja}"><sheetView workbookViewId="0"/></sheetViews>`), n = t.children.find((e) => e.localName === "sheetView");
	e.zoom != null && n.setAttribute("zoomScale", e.zoom);
	for (let [t, r] of [["showGridLines", e.showGrid], ["showRowColHeaders", e.showHeaders]]) r != null && (r === !1 || n.getAttribute(t) != null) && n.setAttribute(t, +!!r);
	let r = n.children.find((e) => e.localName === "pane"), i = r && ["frozen", "frozenSplit"].includes(r.getAttribute("state") || ""), { rows: a, cols: o } = e.frozen ?? {
		rows: 0,
		cols: 0
	};
	if (!a && !o) i && r.remove();
	else if (!i || Number(r.getAttribute("xSplit")) !== o || Number(r.getAttribute("ySplit")) !== a) {
		let e = a ? o ? "bottomRight" : "bottomLeft" : "topRight", t = T(`<pane xmlns="${ja}" xSplit="${o}" ySplit="${a}" topLeftCell="${U(a, o)}" activePane="${e}" state="frozen"/>`);
		r ? r.replaceWith(t) : n.firstElementChild ? n.firstElementChild.replaceWith(t, n.firstElementChild.cloneNode(!0)) : n.appendChild(t);
	}
	return io(E(t));
}
function Va(e, t, n) {
	let r = /* @__PURE__ */ new Map(), i = Infinity, a = Infinity, o = 0, s = 0;
	for (let [e, n] of t.cells) {
		let t = W(e);
		i = Math.min(i, t.r), a = Math.min(a, t.c), o = Math.max(o, t.r), s = Math.max(s, t.c);
		let c = r.get(t.r) || [];
		c.push({
			r: t.r,
			c: t.c,
			cell: n
		}), r.set(t.r, c);
	}
	for (let e of t.merges) i = Math.min(i, e.r1), a = Math.min(a, e.c1), o = Math.max(o, e.r2), s = Math.max(s, e.c2);
	let c = i === Infinity ? "A1" : U(i, a), l = U(o, s), u = c === l ? c : `${c}:${l}`;
	for (let e of t.rowHeights.keys()) r.has(e) || r.set(e, []);
	for (let e of t.hiddenRows) r.has(e) || r.set(e, []);
	let d = "";
	(t.colWidths.size || t.hiddenCols.size) && (d = "<cols>" + [.../* @__PURE__ */ new Set([...t.colWidths.keys(), ...t.hiddenCols])].sort((e, t) => e - t).map((e) => [e, t.colWidths.get(e) ?? t.defaultColWidth]).map(([e, n]) => `<col min="${e + 1}" max="${e + 1}" width="${Pa(n)}" customWidth="1"${t.hiddenCols.has(e) ? " hidden=\"1\"" : ""}/>`).join("") + "</cols>");
	let f = [];
	for (let [n, i] of [...r.entries()].sort((e, t) => e[0] - t[0])) {
		i.sort((e, t) => e.c - t.c);
		let r = t.rowHeights.get(n), a = `${r == null ? "" : ` ht="${r}" customHeight="1"`}${t.hiddenRows.has(n) ? " hidden=\"1\"" : ""}`;
		f.push(`<row r="${n + 1}"${a}>` + i.map((t) => Ia(e, t.r, t.c, t.cell)).join("") + "</row>");
	}
	let p = "";
	t.merges.length && (p = `<mergeCells count="${t.merges.length}">` + t.merges.map((e) => `<mergeCell ref="${U(e.r1, e.c1)}:${U(e.r2, e.c2)}"/>`).join("") + "</mergeCells>");
	let m = Ga(t), { classic: h, extensions: g } = Ya(t), _ = Ha(t), v = n ? `<drawing r:id="${C(n)}"/>` : "", y = Ra(t), b = za(t.autoFilter), x = io(t.sheetFormatRaw) || `<sheetFormatPr defaultRowHeight="${t.defaultRowHeight}" defaultColWidth="${Pa(t.defaultColWidth)}"/>`;
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<worksheet ${Na}>${io(t.sheetPrRaw)}<dimension ref="${u}"/>${Ba(t)}${x}${d}<sheetData>${f.join("")}</sheetData>${io(t.sheetProtectionRaw)}${b}${p}${m}${h}${y}${_}${io(t.headerFooterRaw)}${io(t.rowBreaksRaw)}${io(t.colBreaksRaw)}${v}${io(t.legacyDrawingRaw)}${io(t.tablePartsRaw)}${g}</worksheet>`;
}
function Ha(e) {
	let t = e.print, n = t.margins, r = "";
	(t.gridLines || t.headings || t.horizontalCentered || t.verticalCentered) && (r += `<printOptions${t.horizontalCentered ? " horizontalCentered=\"1\"" : ""}${t.verticalCentered ? " verticalCentered=\"1\"" : ""}${t.headings ? " headings=\"1\"" : ""}${t.gridLines ? " gridLines=\"1\"" : ""}/>`), r += `<pageMargins left="${n.left}" right="${n.right}" top="${n.top}" bottom="${n.bottom}" header="${n.header}" footer="${n.footer}"/>`;
	let i = [];
	return t.orientation && i.push(`orientation="${t.orientation}"`), t.paperSize != null && i.push(`paperSize="${t.paperSize}"`), t.scale != null && i.push(`scale="${t.scale}"`), t.fitToWidth != null && i.push(`fitToWidth="${t.fitToWidth}"`), t.fitToHeight != null && i.push(`fitToHeight="${t.fitToHeight}"`), i.length && (r += `<pageSetup ${i.join(" ")}/>`), r;
}
function Ua(e) {
	if (e.raw) return io(e.raw);
	let t = `type="${e.type}"`;
	e.dxfId != null && (t += ` dxfId="${e.dxfId}"`), t += ` priority="${e.priority}"`, e.operator && (t += ` operator="${e.operator}"`), e.text != null && (t += ` text="${C(e.text)}"`), e.rank != null && (t += ` rank="${e.rank}"`), e.percent && (t += " percent=\"1\""), e.bottom && (t += " bottom=\"1\""), e.aboveAverage === !1 && (t += " aboveAverage=\"0\""), e.equalAverage && (t += " equalAverage=\"1\""), e.stdDev != null && (t += ` stdDev="${e.stdDev}"`), e.stopIfTrue && (t += " stopIfTrue=\"1\"");
	let n = (e.formulas || []).map((e) => `<formula>${w(e)}</formula>`).join("");
	return e.colorScale && (n += `<colorScale>${e.colorScale.cfvo.map(Wa).join("")}${e.colorScale.colors.map((e) => `<color rgb="FF${e.replace("#", "").replace(/^FF/, "")}"/>`).join("")}</colorScale>`), e.dataBar && (n += `<dataBar${e.dataBar.showValue === !1 ? " showValue=\"0\"" : ""}${e.dataBar.minLength == null ? "" : ` minLength="${e.dataBar.minLength}"`}${e.dataBar.maxLength == null ? "" : ` maxLength="${e.dataBar.maxLength}"`}${e.dataBar.gradient === !1 ? " gradient=\"0\"" : ""}>${e.dataBar.cfvo.map(Wa).join("")}<color rgb="FF${e.dataBar.color.replace("#", "").replace(/^FF/, "")}"/></dataBar>`), e.iconSet && (n += `<iconSet iconSet="${C(e.iconSet.set)}"${e.iconSet.reverse ? " reverse=\"1\"" : ""}${e.iconSet.showValue === !1 ? " showValue=\"0\"" : ""}${e.iconSet.percent === !1 ? " percent=\"0\"" : ""}>${e.iconSet.cfvo.map(Wa).join("")}</iconSet>`), `<cfRule ${t}>${n}</cfRule>`;
}
function Wa(e) {
	return `<cfvo type="${C(e.type)}"${e.value == null ? "" : ` val="${C(e.value)}"`}${e.gte == null ? "" : ` gte="${e.gte ? "1" : "0"}"`}/>`;
}
function Ga(e) {
	if (!e.cf.length) return "";
	let t = /* @__PURE__ */ new Map();
	for (let n of [...e.cf].sort((e, t) => e.priority - t.priority)) {
		let e = fi(n.ranges), r = t.get(e) || [];
		r.push(n), t.set(e, r);
	}
	let n = "";
	for (let [e, r] of t) n += `<conditionalFormatting sqref="${e}">${r.map(Ua).join("")}</conditionalFormatting>`;
	return n;
}
var Ka = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", qa = "http://schemas.microsoft.com/office/excel/2006/main";
function Ja(e, t) {
	let n = "";
	return e.type && e.type !== "none" && (n += ` type="${e.type}"`), e.errorStyle && e.errorStyle !== "stop" && (n += ` errorStyle="${e.errorStyle}"`), e.operator && e.operator !== "between" && (n += ` operator="${e.operator}"`), e.allowBlank && (n += " allowBlank=\"1\""), e.showDrop === !1 && (n += " showDropDown=\"1\""), e.showInput && (n += " showInputMessage=\"1\""), e.showError && (n += " showErrorMessage=\"1\""), e.errorTitle && (n += ` errorTitle="${C(e.errorTitle)}"`), e.error && (n += ` error="${C(e.error)}"`), e.promptTitle && (n += ` promptTitle="${C(e.promptTitle)}"`), e.prompt && (n += ` prompt="${C(e.prompt)}"`), t && (n += ` sqref="${fi(e.ranges)}"`), n;
}
function Ya(e) {
	let t = e.extensionsRaw || "", n = e.dv.filter((e) => !e.x14 && e.ranges.length), r = e.dv.filter((e) => e.x14 && e.ranges.length), i = "";
	if (n.length && (i += `<dataValidations count="${n.length}">` + n.map((e) => `<dataValidation${Ja(e, !0)}>` + (e.f1 == null ? "" : `<formula1>${w(e.f1)}</formula1>`) + (e.f2 == null ? "" : `<formula2>${w(e.f2)}</formula2>`) + "</dataValidation>").join("") + "</dataValidations>"), r.length) {
		let e = r.map((e) => `<x14:dataValidation${Ja(e, !1)}>` + (e.f1 == null ? "" : `<x14:formula1><xm:f>${w(e.f1)}</xm:f></x14:formula1>`) + (e.f2 == null ? "" : `<x14:formula2><xm:f>${w(e.f2)}</xm:f></x14:formula2>`) + `<xm:sqref>${fi(e.ranges)}</xm:sqref></x14:dataValidation>`).join("");
		t += `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${Ka}"><x14:dataValidations xmlns:xm="${qa}" count="${r.length}">${e}</x14:dataValidations></ext>`;
	}
	return {
		classic: i,
		extensions: t ? `<extLst>${t}</extLst>` : ""
	};
}
function Xa(e) {
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<sst ${Na} count="${e.strList.length}" uniqueCount="${e.strList.length}">` + e.strList.map((e) => `<si><t xml:space="preserve">${w(e)}</t></si>`).join("") + "</sst>";
}
function Za(e, t) {
	let n = "xl/styles.xml", r = t.sourceStyles;
	if (!r || !e.has(n)) {
		e.addPart(n, Qa(t), to);
		return;
	}
	let i = e.xml(n), a = (e) => i.children.find((t) => t.localName === e), o = a("cellXfs");
	if (!o || o.children.length !== r.length) {
		e.addPart(n, Qa(t), to);
		return;
	}
	let s = t.styles.map((e, t) => ({
		s: e,
		i: t
	})).filter(({ s: e, i: t }) => JSON.stringify(e) !== r[t]), c = a("dxfs")?.children.length ?? 0;
	if (!s.length && t.dxfs.length === c) return;
	let l = T(Qa({
		...t,
		styles: s.map((e) => e.s),
		dxfs: t.dxfs.slice(c)
	})), u = [
		"numFmts",
		"fonts",
		"fills",
		"borders",
		"cellStyleXfs",
		"cellXfs",
		"cellStyles",
		"dxfs",
		"tableStyles",
		"colors",
		"extLst"
	], d = (e, t) => {
		let n = a(e);
		if (!n) {
			n = T(`<${e} xmlns="${ja}"/>`);
			let t = i.children.find((t) => u.indexOf(t.localName) > u.indexOf(e));
			t ? t.replaceWith(n, t.cloneNode(!0)) : i.appendChild(n);
		}
		let r = n.children.length;
		return n.appendChild(t), n.setAttribute("count", r + 1), r;
	}, f = (e) => l.children.find((t) => t.localName === e)?.children ?? [], p = /* @__PURE__ */ new Map(), m = Math.max(163, ...a("numFmts")?.children.map((e) => Number(e.getAttribute("numFmtId"))) ?? []) + 1;
	for (let e of [...f("numFmts")]) p.set("numFmtId:" + e.getAttribute("numFmtId"), m), e.setAttribute("numFmtId", m++), d("numFmts", e);
	s.forEach(({ i: e }, t) => {
		let n = f("cellXfs")[t].cloneNode(!0);
		for (let [e, t] of [
			["fontId", "fonts"],
			["fillId", "fills"],
			["borderId", "borders"],
			["numFmtId", "numFmts"]
		]) {
			let r = Number(n.getAttribute(e));
			if (!r) continue;
			let i = e + ":" + r;
			p.has(i) || p.set(i, d(t, f(t)[r].cloneNode(!0))), n.setAttribute(e, p.get(i));
		}
		let r = a("cellXfs")?.children[e];
		r ? r.replaceWith(n) : d("cellXfs", n);
	});
	for (let e of [...f("dxfs")]) d("dxfs", e);
	e.setPart(n, E(i));
}
function Qa(e) {
	let t = ["<font><sz val=\"11\"/><name val=\"Calibri\"/></font>"], n = ["<fill><patternFill patternType=\"none\"/></fill>", "<fill><patternFill patternType=\"gray125\"/></fill>"], r = ["<border><left/><right/><top/><bottom/><diagonal/></border>"], i = [], a = /* @__PURE__ */ new Map(), o = [], s = /* @__PURE__ */ new Map(), c = /* @__PURE__ */ new Map(), l = /* @__PURE__ */ new Map(), u = 164;
	for (let d of e.styles) {
		let e = 0;
		if (d.font) {
			let n = JSON.stringify(d.font);
			if (!s.has(n)) {
				let e = d.font, r = "";
				e.bold && (r += "<b/>"), e.italic && (r += "<i/>"), e.underline && (r += "<u/>"), r += `<sz val="${e.size || 11}"/>`, e.color && (r += `<color rgb="FF${e.color.replace("#", "").toUpperCase()}"/>`), r += `<name val="${C(e.name || "Calibri")}"/>`, s.set(n, t.length), t.push(`<font>${r}</font>`);
			}
			e = s.get(n);
		}
		let f = 0;
		if (d.fill) {
			let e = d.fill;
			c.has(e) || (c.set(e, n.length), n.push(`<fill><patternFill patternType="solid"><fgColor rgb="FF${e.replace("#", "").toUpperCase()}"/><bgColor indexed="64"/></patternFill></fill>`)), f = c.get(e);
		}
		let p = 0;
		if (d.border) {
			let e = JSON.stringify(d.border);
			if (!l.has(e)) {
				let t = d.border, n = "";
				for (let e of [
					"left",
					"right",
					"top",
					"bottom"
				]) n += t[e] ? `<${e} style="thin"><color rgb="FF${t[e].replace("#", "").toUpperCase()}"/></${e}>` : `<${e}/>`;
				l.set(e, r.length), r.push(`<border>${n}<diagonal/></border>`);
			}
			p = l.get(e);
		}
		let m = 0;
		d.numFmt && d.numFmt !== "General" && (a.has(d.numFmt) || (a.set(d.numFmt, u), i.push(`<numFmt numFmtId="${u}" formatCode="${C(d.numFmt)}"/>`), u++), m = a.get(d.numFmt));
		let h = "";
		if (d.align) {
			let e = d.align;
			h = `<alignment${e.h ? ` horizontal="${e.h}"` : ""}${e.v ? ` vertical="${e.v === "middle" ? "center" : e.v}"` : ""}${e.wrap ? " wrapText=\"1\"" : ""}/>`;
		}
		o.push(`<xf numFmtId="${m}" fontId="${e}" fillId="${f}" borderId="${p}" xfId="0"${m ? " applyNumberFormat=\"1\"" : ""}${e ? " applyFont=\"1\"" : ""}${f ? " applyFill=\"1\"" : ""}${p ? " applyBorder=\"1\"" : ""}${h ? " applyAlignment=\"1\"" : ""}>${h}</xf>`);
	}
	let d = e.dxfs.map((e) => e.raw ? io(e.raw) : $a(e.style || {})).join("");
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<styleSheet ${Na}>` + (i.length ? `<numFmts count="${i.length}">${i.join("")}</numFmts>` : "") + `<fonts count="${t.length || 1}">${t.join("") || "<font><sz val=\"11\"/><name val=\"Calibri\"/></font>"}</fonts><fills count="${n.length}">${n.join("")}</fills><borders count="${r.length}">${r.join("")}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${o.length}">${o.join("")}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` + (d ? `<dxfs count="${e.dxfs.length}">${d}</dxfs>` : "") + "</styleSheet>";
}
function $a(e) {
	let t = "<dxf>";
	if (e.font) {
		let n = e.font, r = "";
		n.bold && (r += "<b/>"), n.italic && (r += "<i/>"), n.underline && (r += "<u/>"), n.size && (r += `<sz val="${n.size}"/>`), n.color && (r += `<color rgb="FF${n.color.replace("#", "").toUpperCase()}"/>`), n.name && (r += `<name val="${C(n.name)}"/>`), r && (t += `<font>${r}</font>`);
	}
	if (e.fill && (t += `<fill><patternFill><bgColor rgb="FF${e.fill.replace("#", "").toUpperCase()}"/></patternFill></fill>`), e.border) {
		let n = "";
		for (let t of [
			"left",
			"right",
			"top",
			"bottom"
		]) n += e.border[t] ? `<${t} style="thin"><color rgb="FF${e.border[t].replace("#", "").toUpperCase()}"/></${t}>` : "";
		n && (t += `<border>${n}</border>`);
	}
	return t + "</dxf>";
}
var eo = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml", to = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml", no = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml", ro = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
function io(e = "") {
	return e.replace(/^<[^>]*>/, (e) => e.replace(` xmlns="${ja}"`, "").replace(` xmlns:r="${Ma}"`, ""));
}
function ao(e, t, n) {
	let r = e.xml(t), i = r.children.find((e) => e.localName === "authors"), a = r.children.find((e) => e.localName === "commentList");
	if (!i || !a) return;
	let o = new Map(n.comments), s = !1;
	for (let e of [...a.children]) {
		if (e.localName !== "comment") continue;
		let t = e.getAttribute("ref") || "", r = o.get(t), i = n.sourceNotes?.get(t);
		r && i && i.text === r.text && i.author === r.author ? o.delete(t) : (e.remove(), s = !0);
	}
	for (let [e, t] of o) {
		let n = t.author || "", r = i.children.findIndex((e) => e.textContent === n);
		r < 0 && (r = i.children.length, i.appendChild(T(`<author xmlns="${ja}">${w(n)}</author>`))), a.appendChild(T(`<comment xmlns="${ja}" ref="${C(e)}" authorId="${r}"><text><t xml:space="preserve">${w(t.text, !0)}</t></text></comment>`)), s = !0;
	}
	s && e.setPart(t, E(r));
}
function oo(e) {
	let t = [...e.comments.values()].filter((e) => e.text != null).sort((e, t) => e.r - t.r || e.c - t.c), n = [], r = (e) => {
		let t = e || "", r = n.indexOf(t);
		return r < 0 && (r = n.length, n.push(t)), r;
	}, i = t.map((e) => `<comment ref="${U(e.r, e.c)}" authorId="${r(e.author || "")}"><text><t>${w(e.text, !0)}</t></text></comment>`).join("");
	return n.length || n.push(""), `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<comments xmlns="${ja}"><authors>${n.map((e) => `<author>${w(e, !0)}</author>`).join("")}</authors><commentList>${i}</commentList></comments>`;
}
function so(e) {
	let t = 1;
	for (; e.has(`xl/comments${t}.xml`);) t++;
	return `xl/comments${t}.xml`;
}
async function co(e, t = {}) {
	let n = ze[t.format || "xlsx"] || ze.xlsx, r = {
		wb: e,
		strings: /* @__PURE__ */ new Map(),
		strList: []
	}, i = t.pkg?.fork() || Ke("xl/workbook.xml", "", n), a = e.sheets.some((e) => e.sourcePart), o = 1, s = e.sheets.map((n, r) => {
		let s = n.sourcePart || (!a && t.sheetParts?.length === e.sheets.length ? t.sheetParts[r] : void 0);
		if (t.pkg && s && i.has(s)) return s;
		for (; i.has(`xl/worksheets/sheet${o}.xml`);) o++;
		return `xl/worksheets/sheet${o++}.xml`;
	});
	if (e.sheets.map((n, a) => {
		let o = ci(i, s[a], e, n), c = D.rel + "/hyperlink", l = n.links.map((e) => {
			if (!e.target) return e;
			let t = i.relsOf(s[a]).find((t) => t.type === c && t.target === e.target && t.mode === "External");
			return {
				...e,
				relId: t?.id ?? i.addRel(s[a], c, e.target, "External")
			};
		});
		return Va(r, {
			...n,
			links: l,
			tablePartsRaw: t.pkg ? n.tablePartsRaw : void 0,
			legacyDrawingRaw: t.pkg ? n.legacyDrawingRaw : void 0
		}, o);
	}).forEach((e, t) => i.addPart(s[t], e, no)), !t.pkg) {
		let e = "xl/workbook.xml";
		for (let t of s) i.addRel(e, D.rel + "/worksheet", t.slice(3));
		for (let t of ["styles", "sharedStrings"]) i.addRel(e, D.rel + "/" + t, t + ".xml");
	}
	if (e.sheets.forEach((e, t) => {
		let n = s[t], r = new Map([...e.threads.values()].flat().filter((e) => e.changed && e.id).map((e) => [e.id, e.resolved])), a = [...e.threads].flatMap(([e, t]) => t.filter((e) => e.newPersonId).map((t) => ({
			ref: e,
			message: t
		})));
		if (r.size || a.length) {
			let e = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment", t = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments", o = i.related(n, e)[0];
			if (!o && a.some((e) => !e.message.parent)) {
				let r = 1;
				for (; i.has(`xl/threadedComments/threadedComment${r}.xml`);) r++;
				o = `xl/threadedComments/threadedComment${r}.xml`, i.addPart(o, `<ThreadedComments xmlns="${t}"/>`, "application/vnd.ms-excel.threadedcomments+xml"), i.addRel(n, e, "../" + o.slice(3));
			}
			if (o && i.has(o)) {
				let e = i.xml(o);
				for (let t of e.children) {
					let e = r.get(t.getAttribute("id") || "");
					e != null && t.setAttribute("done", +!!e);
				}
				if (a.length) {
					let n = "http://schemas.microsoft.com/office/2017/10/relationships/person", r = "xl/workbook.xml", o = i.related(r, n)[0];
					if (!o) {
						let e = 1;
						for (; i.has(`xl/persons/person${e}.xml`);) e++;
						o = `xl/persons/person${e}.xml`, i.addRel(r, n, o.slice(3)), i.addPart(o, `<personList xmlns="${t}"/>`, "application/vnd.ms-excel.person+xml");
					}
					let s = i.xml(o), c = (e, t) => {
						let n = e.children.find((e) => e.localName === "extLst");
						n ? n.replaceWith(T(t), n.cloneNode(!0)) : e.appendChild(T(t));
					}, l = new Set(e.children.map((e) => e.getAttribute("id")));
					for (let { ref: n, message: r } of a) {
						if (l.has(r.id)) continue;
						let i = s.children.find((e) => e.getAttribute("providerId") === "None" && e.getAttribute("displayName") === r.author), a = i?.getAttribute("id") || r.newPersonId;
						i || c(s, `<person xmlns="${t}" displayName="${C(r.author)}" id="${C(a)}" userId="${C(r.author)}" providerId="None"/>`);
						let o = r.parent ? ` parentId="${C(r.parent)}"` : r.resolved ? " done=\"1\"" : "";
						c(e, `<threadedComment xmlns="${t}" ref="${C(n)}" dT="${C(r.date)}" personId="${C(a)}" id="${C(r.id)}"${o}><text>${w(r.text, !0)}</text></threadedComment>`), l.add(r.id);
					}
					i.setPart(o, E(s));
				}
				i.setPart(o, E(e));
			}
		}
		let o = i.related(n, D.rel + "/comments")[0];
		if (o && i.has(o)) {
			ao(i, o, e);
			return;
		}
		if (!e.comments.size && !o) return;
		let c = o || so(i);
		if (i.addPart(c, oo(e), ro), !o) {
			let e = "../" + c.slice(3);
			i.addRel(n, D.rel + "/comments", e);
		}
	}), i.addPart("xl/sharedStrings.xml", Xa(r), eo), Za(i, e), !t.pkg) {
		let t = e.sheets.map((e, t) => `<sheet name="${C(e.name)}" sheetId="${t + 1}" r:id="rId${t + 1}"/>`).join("");
		i.setPart("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<workbook ${Na}><bookViews><workbookView activeTab="${e.active}"/></bookViews><sheets>${t}</sheets>${lo(e)}<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`);
	} else if (t.pkg) {
		let t = "xl/workbook.xml";
		for (let e of ["sharedStrings", "styles"]) i.related(t, D.rel + "/" + e).length || i.addRel(t, D.rel + "/" + e, e + ".xml");
		let n = i.xml(t).cloneNode(!0), r = n.children.find((e) => e.localName === "sheets"), a = new Map(r.children.map((e) => {
			let n = e.getAttributeNS(Ma, "id") || e.getAttribute("r:id") || "", r = i.rel(t, n);
			return [r ? He(t, r.target) : "", {
				el: e,
				id: n
			}];
		})), o = r.children.length !== s.length || s.some((t, n) => a.get(t)?.el !== r.children[n] || r.children[n]?.getAttribute("name") !== e.sheets[n].name);
		if (o) {
			let n = Math.max(0, ...r.children.map((e) => Number(e.getAttribute("sheetId")))) + 1;
			for (let [e, { el: n, id: r }] of a) n.remove(), e && !s.includes(e) && (i.removeRel(t, r), i.removePart(e));
			s.forEach((o, s) => {
				let c = a.get(o)?.el;
				if (!c) {
					let e = i.addRel(t, D.rel + "/worksheet", o.slice(3));
					c = T(`<sheet ${Na} sheetId="${n++}" r:id="${e}"/>`);
				}
				c.setAttribute("name", e.sheets[s].name), r.appendChild(c);
			});
		}
		let c = n.children.find((e) => e.localName === "definedNames"), l = lo(e);
		if (l) {
			let e = T(`<workbook xmlns="${ja}">${l}</workbook>`).children[0];
			for (let t of e.children) {
				let e = c?.children.find((e) => e.getAttribute("name") === t.getAttribute("name") && e.getAttribute("localSheetId") === t.getAttribute("localSheetId"));
				for (let [n, r] of Object.entries(e?.attrs ?? {})) [
					"name",
					"localSheetId",
					"comment",
					"hidden"
				].includes(n) || t.setAttribute(n, r);
			}
			if (e.setAttribute("xmlns", ja), c) c.replaceWith(e);
			else {
				let t = n.children.find((e) => [
					"calcPr",
					"oleSize",
					"customWorkbookViews",
					"pivotCaches",
					"smartTagPr",
					"smartTagTypes",
					"webPublishing",
					"fileRecoveryPr",
					"webPublishObjects",
					"extLst"
				].includes(e.localName));
				t ? t.replaceWith(e, t.cloneNode(!0)) : n.appendChild(e);
			}
		} else c?.remove();
		let u = n.children.find((e) => e.localName === "bookViews")?.children[0], d = u && Number(u.getAttribute("activeTab")) !== e.active;
		d && u.setAttribute("activeTab", e.active), (o || d || c || l) && i.setPart(t, E(n));
	}
	ia(i, e);
	let c = /* @__PURE__ */ new Set();
	for (let t of e.sheets) for (let e of t.reports ?? []) {
		if (e.captionEdited && e.kind !== "pivot" && e.part && e.viewIndex != null) {
			let t = i.xml(e.part), n = t.children.filter((t) => t.localName === e.kind)[e.viewIndex];
			if (!n || n.getAttribute("cache") !== e.source) throw Error("Report identity changed");
			n.setAttribute("caption", e.name), i.setPart(e.part, E(t));
		}
		if (e.operationEdited && e.part && e.summary) {
			let t = i.xml(e.part), n = t.getElementsByTagNameNS(ja, "dataField")[0];
			if (!n || Number(n.getAttribute("fld")) !== e.summary.value) throw Error("Pivot field changed");
			let r = {
				sum: "Sum",
				count: "Count",
				countNums: "Count Numbers",
				average: "Average",
				min: "Min",
				max: "Max"
			}, a = e.fields?.[e.summary.value], o = n.getAttribute("name");
			a && o && Object.values(r).some((e) => o === e + " of " + a) && n.setAttribute("name", r[e.summary.operation] + " of " + a), n.setAttribute("subtotal", e.summary.operation), i.setPart(e.part, E(t));
		}
		if (!e.cachePart || !e.sourceSheet || !i.has(e.cachePart) || c.has(e.cachePart)) continue;
		c.add(e.cachePart);
		let t = i.xml(e.cachePart), n = t.getElementsByTagNameNS(ja, "worksheetSource")[0];
		if (n && !n.getAttributeNS(Ma, "id") && (n.getAttribute("sheet") !== e.sourceSheet || e.sourceEdited)) {
			if (n.setAttribute("sheet", e.sourceSheet), e.sourceEdited && e.source && (n.setAttribute("ref", e.source), t.setAttribute("refreshOnLoad", 1), e.cacheSnapshot)) {
				let { labels: n, records: r } = e.cacheSnapshot, a = D.rel + "/pivotCacheRecords", o = i.related(e.cachePart, a)[0];
				if (!o) {
					let n = 1;
					for (; i.has(`xl/pivotCache/pivotCacheRecords${n}.xml`);) n++;
					o = `xl/pivotCache/pivotCacheRecords${n}.xml`, t.setAttribute("xmlns:r", Ma), t.setAttribute("r:id", i.addRel(e.cachePart, a, "/" + o));
				}
				let [s, c] = t.getElementsByTagNameNS(ja, "sharedItems");
				s.replaceWith(T(`<sharedItems xmlns="${ja}" count="${n.length}">${n.map((e) => `<s v="${C(e)}"/>`).join("")}</sharedItems>`));
				let l = Infinity, u = -Infinity, d = !0, f = r.map(([e, t]) => (l = Math.min(l, t), u = Math.max(u, t), d &&= Number.isInteger(t), `<r><x v="${e}"/><n v="${t}"/></r>`));
				c.replaceWith(T(`<sharedItems xmlns="${ja}" containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="${+!!d}" minValue="${l}" maxValue="${u}"/>`)), t.setAttribute("saveData", 1), t.setAttribute("recordCount", r.length), i.addPart(o, `<pivotCacheRecords xmlns="${ja}" count="${r.length}">${f.join("")}</pivotCacheRecords>`, "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml");
			}
			i.setPart(e.cachePart, E(t));
		}
	}
	return i.save(n.mime);
}
function lo(e) {
	let t = e.names.filter((t) => t.name && t.ref != null && t.ref !== "" && (t.scope == null || t.scope >= 0 && t.scope < e.sheets.length));
	return t.length ? "<definedNames>" + t.map(uo).join("") + "</definedNames>" : "";
}
function uo(e) {
	let t = ` name="${C(e.name)}"`;
	return e.comment && (t += ` comment="${C(e.comment)}"`), e.scope != null && (t += ` localSheetId="${e.scope}"`), e.hidden && (t += " hidden=\"1\""), `<definedName${t}>${w(e.ref.replace(/^=/, ""), !0)}</definedName>`;
}
// src/engine/csv.ts
function fo(e, t = ",") {
	let n = Yn(), r = n.sheets[0];
	return r.name = "Sheet1", po(e, t).forEach((e, t) => {
		e.forEach((e, n) => {
			if (e === "") return;
			let i = Number(e), a = e.trim() !== "" && !isNaN(i) && /^[-+]?[\d.]+(e[-+]?\d+)?$/i.test(e.trim());
			r.cells.set(U(t, n), a ? {
				v: i,
				t: "n"
			} : {
				v: e,
				t: "s"
			});
		});
	}), n;
}
function po(e, t) {
	let n = [], r = [], i = "", a = !1;
	for (let o = 0; o < e.length; o++) {
		let s = e[o];
		a ? s === "\"" ? e[o + 1] === "\"" ? (i += "\"", o++) : a = !1 : i += s : s === "\"" ? a = !0 : s === t ? (r.push(i), i = "") : s === "\n" ? (r.push(i), n.push(r), r = [], i = "") : s === "\r" || (i += s);
	}
	return (i !== "" || r.length) && (r.push(i), n.push(r)), n;
}
function mo(e, t, n = ",") {
	let r = 0, i = 0;
	for (let e of t.cells.keys()) {
		let t = /^([A-Z]+)(\d+)$/.exec(e), n = 0;
		for (let e of t[1]) n = n * 26 + (e.charCodeAt(0) - 64);
		i = Math.max(i, n - 1), r = Math.max(r, t[2] - 1);
	}
	let a = [];
	for (let e = 0; e <= r; e++) {
		let r = [];
		for (let a = 0; a <= i; a++) {
			let i = t.cells.get(U(e, a)), o = i ? String(i.v ?? "") : "";
			(o.includes(n) || o.includes("\"") || o.includes("\n")) && (o = "\"" + o.replace(/"/g, "\"\"") + "\""), r.push(o);
		}
		a.push(r.join(n));
	}
	return a.join("\r\n");
}
// src/engine/dv.ts
function ho(e, t, n, r, i) {
	let a = (n ? e.sheets.find((e) => e.name === n) : t)?.cells.get(U(r, i));
	return a ? a.t === "e" ? new G(String(a.v)) : a.v ?? "" : "";
}
function go(e, t, n, r, i, a, o) {
	let s = r - a.r, c = i - a.c, l = o && (s || c) ? mi(n, s, c) : n, u = {
		current: {
			r,
			c: i
		},
		get: (n) => ho(e, t, n.sheet, n.r, n.c),
		range: (n) => {
			let r = [];
			for (let i = n.r1; i <= n.r2; i++) for (let a = n.c1; a <= n.c2; a++) r.push(ho(e, t, n.sheet, i, a));
			return r;
		}
	};
	try {
		return Ar(l, u);
	} catch (e) {
		return e instanceof G ? e : new G("#VALUE!");
	}
}
function _o(e, t, n) {
	for (let r = e.dv.length - 1; r >= 0; r--) {
		let i = e.dv[r];
		if (i.ranges.some((e) => t >= e.r1 && t <= e.r2 && n >= e.c1 && n <= e.c2)) return i;
	}
}
function vo(e) {
	if (e == null || e === "") return null;
	try {
		return Er(String(e).replace(/^=/, ""));
	} catch {
		return null;
	}
}
function yo(e) {
	return e.ranges.length ? {
		r: e.ranges[0].r1,
		c: e.ranges[0].c1
	} : {
		r: 0,
		c: 0
	};
}
function bo(e, t, n, r, i) {
	let a = (n.f1 || "").trim();
	if (/^".*"$/.test(a)) return a.slice(1, -1).split(",").map((e) => e.trim()).filter((e) => e !== "").map((e) => ({ v: e }));
	let o = vo(a);
	if (!o) return [];
	let s = go(e, t, o, r, i, yo(n), !0);
	if (s instanceof G) return [];
	if (Array.isArray(s)) {
		let e = [];
		for (let t of s) t == null || t === "" || t instanceof G || Array.isArray(t) || e.push({ v: typeof t == "number" ? t : typeof t == "boolean" ? t ? "TRUE" : "FALSE" : String(t) });
		return e;
	}
	return typeof s == "boolean" ? [{ v: s ? "TRUE" : "FALSE" }] : typeof s == "number" ? [{ v: s }] : String(s).split(",").map((e) => e.trim()).filter((e) => e !== "").map((e) => ({ v: e }));
}
function xo(e) {
	if (typeof e == "number") return e;
	if (e instanceof G || e == null || e === "" || Array.isArray(e)) return null;
	let t = typeof e == "boolean" ? +!!e : Number(e);
	return isNaN(t) ? null : t;
}
function So(e, t, n, r) {
	switch (t) {
		case "between": return e >= Math.min(n, r) && e <= Math.max(n, r);
		case "notBetween": return !(e >= Math.min(n, r) && e <= Math.max(n, r));
		case "equal": return e === n;
		case "notEqual": return e !== n;
		case "greaterThan": return e > n;
		case "lessThan": return e < n;
		case "greaterThanOrEqual": return e >= n;
		case "lessThanOrEqual": return e <= n;
		default: return !0;
	}
}
function Co(e, t, n, r, i) {
	let a = _o(t, n, r);
	if (!a || a.type === "none" || a.type === "any" || i == null || i === "") return null;
	let o = yo(a), s = (i, a) => {
		let s = vo(i);
		return s ? go(e, t, s, n, r, o, a) : new G("#VALUE!");
	};
	if (a.type === "list") return bo(e, t, a, n, r).some((e) => typeof e.v == "number" && typeof i == "number" ? e.v === i : String(e.v).toLowerCase() === String(i).toLowerCase()) ? null : a;
	if (a.type === "custom") {
		let e = s(a.f1, !0);
		return e instanceof G ? a : e === !0 || typeof e == "number" && e !== 0 ? null : a;
	}
	let c;
	if (a.type === "textLength") c = String(i).length;
	else if (typeof i == "number") c = i;
	else if (typeof i == "boolean") c = +!!i;
	else {
		let e = Number(i);
		if (i.trim() === "" || isNaN(e)) return a;
		c = e;
	}
	if (a.type === "whole" && Math.floor(c) !== c || (a.type === "date" || a.type === "time") && typeof i == "string" && isNaN(Number(i))) return a;
	let l = xo(q(s(a.f1, !1))), u = a.f2 == null ? null : xo(q(s(a.f2, !1)));
	if (l == null) return null;
	let d = a.operator || "between";
	return (d === "between" || d === "notBetween") && u == null || So(c, d, l, u ?? l) ? null : a;
}
function wo(e) {
	if (e.error) return e.errorTitle ? e.errorTitle + ": " + e.error : e.error;
	switch (e.type) {
		case "list": return "The value does not match the items in the list.";
		case "whole": return "The value is not a whole number in the allowed range.";
		case "decimal": return "The value is not a number in the allowed range.";
		case "date": return "The value is not a date in the allowed range.";
		case "time": return "The value is not a time in the allowed range.";
		case "textLength": return "The text is not the allowed length.";
		case "custom": return "The value does not meet the validation rule.";
		default: return "The value is not allowed.";
	}
}
export { qn as $, Jr as A, Br as B, di as C, oi as D, fi as E, br as F, J as G, Er as H, Sr as I, dr as J, _r as K, yr as L, vr as M, G as N, ni as O, xr as P, rr as Q, K as R, Ei as S, mi as T, Dr as U, Ar as V, q as W, U as X, or as Y, nr as Z, Ai as _, Ht as _t, fo as a, W as at, Mi as b, lt as bt, pa as c, tr as ct, Xi as d, Un as dt, Kn as et, Ki as f, bn as ft, ji as g, Gt as gt, qi as h, Xt as ht, wo as i, Yn as it, qr as j, Zr as k, ra as l, $n as lt, Hi as m, Qt as mt, Co as n, Jn as nt, mo as o, Qn as ot, Gi as p, tn as pt, sr as q, bo as r, Wn as rt, co as s, Zn as st, _o as t, er as tt, Yi as u, Gn as ut, Ii as v, Ot as vt, vi as w, Ni as x, ut as xt, Vi as y, vt as yt, zr as z };
