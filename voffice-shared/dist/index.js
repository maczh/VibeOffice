import { Fragment as e, computed as t, createBlock as n, createCommentVNode as r, createElementBlock as i, createElementVNode as a, createTextVNode as o, defineComponent as s, nextTick as c, normalizeClass as l, normalizeStyle as u, onBeforeUnmount as d, onMounted as f, openBlock as p, ref as m, renderList as h, renderSlot as g, resolveComponent as _, toDisplayString as v, unref as y, vModelCheckbox as b, vModelText as x, watch as S, withCtx as C, withDirectives as w, withKeys as T, withModifiers as ee } from "vue";
// \0rolldown/runtime.js
var E = Object.defineProperty, D = (e, t) => {
	let n = {};
	for (var r in e) E(n, r, {
		get: e[r],
		enumerable: !0
	});
	return t || E(n, Symbol.toStringTag, { value: "Module" }), n;
}, te = /* @__PURE__ */ D({
	crc32: () => ie,
	decode: () => De,
	encode: () => Ee,
	inflateRaw: () => ge,
	inflateRawJS: () => me,
	readZip: () => Ce,
	writeZip: () => Te
}), ne = new TextEncoder(), O = new TextDecoder("utf-8"), re = (() => {
	let e = /* @__PURE__ */ new Uint32Array(256);
	for (let t = 0; t < 256; t++) {
		let n = t;
		for (let e = 0; e < 8; e++) n = n & 1 ? 3988292384 ^ n >>> 1 : n >>> 1;
		e[t] = n >>> 0;
	}
	return e;
})();
function ie(e) {
	let t = 4294967295;
	for (let n = 0; n < e.length; n++) t = re[(t ^ e[n]) & 255] ^ t >>> 8;
	return (t ^ 4294967295) >>> 0;
}
var ae = [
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
], oe = [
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
], se = [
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
], ce = [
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
], le = [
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
function ue(e, t) {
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
var de = null, fe = null;
function pe() {
	if (de) return;
	let e = /* @__PURE__ */ new Uint8Array(288);
	for (let t = 0; t < 144; t++) e[t] = 8;
	for (let t = 144; t < 256; t++) e[t] = 9;
	for (let t = 256; t < 280; t++) e[t] = 7;
	for (let t = 280; t < 288; t++) e[t] = 8;
	de = ue(e, 288), fe = ue((/* @__PURE__ */ new Uint8Array(30)).fill(5), 30);
}
function me(e, t) {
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
				let e = ae[n] + c(oe[n]), r = l(t), i = se[r] + c(ce[r]);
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
		} else if (t === 1) pe(), u(de, fe);
		else if (t === 2) {
			let e = c(5) + 257, t = c(5) + 1, n = c(4) + 4, r = /* @__PURE__ */ new Uint8Array(19);
			for (let e = 0; e < n; e++) r[le[e]] = c(3);
			let i = ue(r, 19), a = new Uint8Array(e + t), o = 0;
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
			u(ue(a.subarray(0, e), e), ue(a.subarray(e), t));
		} else throw Error("inflate: bad block type");
	} while (!d);
	return a.slice(0, o);
}
async function he(e, t) {
	let n = new Response(new Blob([e]).stream().pipeThrough(t));
	return new Uint8Array(await n.arrayBuffer());
}
async function ge(e, t) {
	if (typeof DecompressionStream == "function") try {
		return await he(e, new DecompressionStream("deflate-raw"));
	} catch {}
	return me(e, t);
}
async function _e(e) {
	if (typeof CompressionStream == "function") try {
		return await he(e, new CompressionStream("deflate-raw"));
	} catch {}
	return null;
}
function ve(e, t, n, r, i, a, o, s, c) {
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
			else if (r === 8) d = await ge(u, a);
			else throw Error("Unsupported compression method " + r + " in " + n);
			return l = d, d;
		},
		async text() {
			return O.decode(await this.bytes());
		}
	};
}
var ye = (e, t) => t & 2048 ? O.decode(e) : Array.from(e, (e) => String.fromCharCode(e)).join("");
function be(e, t) {
	if (t.name.endsWith("/")) return;
	e.set(t.name, t);
	let n = t.name.replace(/\\/g, "/");
	n !== t.name && !e.has(n) && e.set(n, t);
}
function xe(e, t) {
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
		let n = t.getUint16(o + 8, !0), r = t.getUint16(o + 10, !0), i = t.getUint32(o + 16, !0), s = t.getUint32(o + 20, !0), c = t.getUint32(o + 24, !0), l = t.getUint16(o + 28, !0), u = t.getUint16(o + 30, !0), d = t.getUint16(o + 32, !0), f = t.getUint32(o + 42, !0), p = ye(e.subarray(o + 46, o + 46 + l), n), m = o + 46 + l, h = Math.min(e.length, m + u);
		for (; m + 4 <= h;) {
			let e = t.getUint16(m, !0), n = t.getUint16(m + 2, !0);
			if (e === 1) {
				let e = m + 4;
				c === 4294967295 && (c = Number(t.getBigUint64(e, !0)), e += 8), s === 4294967295 && (s = Number(t.getBigUint64(e, !0)), e += 8), f === 4294967295 && (f = Number(t.getBigUint64(e, !0)));
			}
			m += 4 + n;
		}
		o += 46 + l + u + d, be(a, ve(e, t, p, r, s, c, f, void 0, i));
	}
	return a.size ? a : null;
}
function Se(e, t) {
	let n = /* @__PURE__ */ new Map(), r = 0;
	for (; r + 30 <= e.length;) {
		if (t.getUint32(r, !0) !== 67324752) {
			let t = r + 1;
			for (; t + 4 <= e.length && (e[t] !== 80 || e[t + 1] !== 75 || e[t + 2] !== 3 || e[t + 3] !== 4);) t++;
			if (t + 30 > e.length) break;
			r = t;
			continue;
		}
		let i = t.getUint16(r + 6, !0), a = t.getUint16(r + 8, !0), o = t.getUint32(r + 18, !0), s = t.getUint32(r + 22, !0), c = t.getUint16(r + 26, !0), l = t.getUint16(r + 28, !0), u = ye(e.subarray(r + 30, r + 30 + c), i), d = r + 30 + c + l, f = d + o;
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
		be(n, ve(e, t, u, a, o, s, r, d)), r = Math.max(f, r + 30);
	}
	return n;
}
async function Ce(e) {
	let t = e instanceof Uint8Array ? e : new Uint8Array(e), n = new DataView(t.buffer, t.byteOffset, t.byteLength);
	if (t.length < 22) throw Error("This file is not a valid Office Open XML (ZIP) package.");
	if (n.getUint32(0, !0) !== 67324752 && n.getUint32(0, !0) === 3759263696) {
		let e = new TextDecoder("utf-16le").decode(t.subarray(0, Math.min(t.length, 1 << 20))), n = /EncryptedPackage/.test(e), r = /* @__PURE__ */ Error(n ? "This file is password-protected." : "This is a binary Office 97–2003 file, not an Office Open XML package.");
		throw r.code = "ole", r.encrypted = n, r.bytes = t, r;
	}
	let r = null;
	try {
		r = xe(t, n);
	} catch {
		r = null;
	}
	if (!r) {
		try {
			r = Se(t, n);
		} catch {
			r = null;
		}
		if (!r || !r.size) throw Error(n.getUint32(0, !0) === 67324752 ? "This file is damaged and could not be repaired." : "This file is not a valid Office Open XML (ZIP) package.");
		r.repaired = !0;
	}
	return r;
}
function we(e) {
	return {
		time: e.getHours() << 11 | e.getMinutes() << 5 | Math.floor(e.getSeconds() / 2),
		date: e.getFullYear() - 1980 << 9 | e.getMonth() + 1 << 5 | e.getDate()
	};
}
async function Te(e, t) {
	let n = [], r = [], i = 0, { time: a, date: o } = we(/* @__PURE__ */ new Date());
	for (let t of e) {
		let e = ne.encode(t.name), s = typeof t.data == "string" ? ne.encode(t.data) : t.data, c = ie(s), l = null;
		!t.store && s.length > 64 && (l = await _e(s));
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
var Ee = (e) => ne.encode(e), De = (e) => O.decode(e), Oe = /* @__PURE__ */ D({
	El: () => Pe,
	Txt: () => j,
	attrs: () => Le,
	chars: () => ze,
	decodeBytes: () => Ve,
	esc: () => A,
	escText: () => Me,
	mkEl: () => Ue,
	parseXml: () => M,
	scanXml: () => Be,
	serializeXml: () => He,
	unescape: () => k,
	unx: () => Ne
}), ke = {
	lt: "<",
	gt: ">",
	amp: "&",
	quot: "\"",
	apos: "'"
};
function k(e) {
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
		return ke[t] == null ? e : ke[t];
	});
}
var A = (e) => (e = String(e).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"), /[\t\n\r]/.test(e) ? e.replace(/\t/g, "&#9;").replace(/\n/g, "&#10;").replace(/\r/g, "&#13;") : e), Ae = /* @__PURE__ */ RegExp("[\\x00-\\x08\\x0B\\x0C\\x0E-\\x1F\\uFFFE\\uFFFF]", "g"), je = /* @__PURE__ */ RegExp("[\\x00-\\x08\\x0B-\\x1F\\uFFFE\\uFFFF]", "g"), Me = (e, t) => String(e).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/_x([0-9A-Fa-f]{4})_/g, "_x005F_x$1_").replace(t ? Ae : je, (e) => "_x" + e.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0") + "_"), Ne = (e) => e.indexOf("_x") < 0 ? e : e.replace(/_x([0-9A-Fa-f]{4})_/g, (e, t) => String.fromCharCode(parseInt(t, 16))), j = class {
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
		this.children = [], this.childNodes = [new j(String(e), this)];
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
		if (this.attrs && (n.attrs = { ...this.attrs }), t) for (let e of this.childNodes) n.appendChild(e.nodeType === 3 ? new j(e.data, n) : e.cloneNode(!0));
		return n;
	}
}, Fe = /([^\s=\/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
function Ie(e, t) {
	Fe.lastIndex = 0;
	let n;
	for (; n = Fe.exec(e);) {
		let e = t.attrs ??= Object.create(null), r = n[2] === void 0 ? n[3] : n[2];
		e[n[1]] = r.indexOf("&") < 0 ? r : k(r);
	}
}
function Le(e) {
	let t = Object.create(null);
	Fe.lastIndex = 0;
	let n;
	for (; n = Fe.exec(e);) {
		let e = n[2] === void 0 ? n[3] : n[2];
		t[n[1]] = e.indexOf("&") < 0 ? e : k(e);
	}
	return t;
}
var Re = /* @__PURE__ */ new Set([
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
function M(e, t) {
	e && e.charCodeAt(0) === 65279 && (e = e.slice(1));
	let n = !!t?.keepWhitespace, r = !!t?.strict, i = new Pe("#document", null), a = i, o = 0, s = e.length, c = (e) => {
		a !== i && (n || !/^\s*$/.test(e) || Re.has(a.localName)) && a.childNodes.push(new j(k(e), a));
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
				a !== i && a.childNodes.push(new j(r, a)), o = n < 0 ? s : n + 3;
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
function ze(e) {
	return e.indexOf("\r") >= 0 && (e = e.replace(/\r\n?/g, "\n")), e.indexOf("<![CDATA[") < 0 ? k(e) : e.split(/(<!\[CDATA\[[\s\S]*?\]\]>)/).map((e) => e.startsWith("<![CDATA[") ? e.slice(9, -3) : k(e)).join("");
}
function Be(e, t, n, r) {
	let i = /<(\/?)(?:[A-Za-z_][\w.-]*:)?([A-Za-z_][\w.-]*)([^>]*?)(\/?)>/g;
	i.lastIndex = t;
	let a = t, o;
	for (; (o = i.exec(e)) && o.index < n;) {
		let t = o.index > a ? e.slice(a, o.index) : "";
		r(o[2], o[1] ? 2 : o[4] ? 3 : 1, o[3], t), a = i.lastIndex;
	}
}
function Ve(e) {
	return e.length >= 2 && e[0] === 255 && e[1] === 254 ? new TextDecoder("utf-16le").decode(e.subarray(2)) : e.length >= 2 && e[0] === 254 && e[1] === 255 ? new TextDecoder("utf-16be").decode(e.subarray(2)) : e.length >= 4 && e[0] === 0 && e[1] === 60 && e[2] === 0 && e[3] === 63 ? new TextDecoder("utf-16be").decode(e) : e.length >= 4 && e[0] === 60 && e[1] === 0 && e[2] === 63 && e[3] === 0 ? new TextDecoder("utf-16le").decode(e) : new TextDecoder("utf-8").decode(e);
}
function He(e) {
	if (!e) return "";
	let t = {};
	for (let n = e; n && n.nodeType === 1; n = n.parentNode) if (n.attrs) for (let e in n.attrs) (e === "xmlns" || e.startsWith("xmlns:")) && (t[e] = n.attrs[e]);
	let n = (e, r) => {
		if (e.nodeType === 3) return e.data.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
		let i = e, a = i.attrs ? { ...i.attrs } : {};
		if (r) for (let [e, n] of Object.entries(t)) e in a || (a[e] = n);
		let o = "<" + i.nodeName + Object.entries(a).map(([e, t]) => " " + e + "=\"" + A(t) + "\"").join("");
		return i.childNodes.length ? o + ">" + i.childNodes.map((e) => n(e, !1)).join("") + "</" + i.nodeName + ">" : o + "/>";
	};
	return n(e, !0);
}
function Ue(e, t, n) {
	let r = new Pe(e, null);
	if (t) for (let [e, n] of Object.entries(t)) r.setAttribute(e, n);
	return n != null && (r.textContent = n), r;
}
// src/core/opc.ts
var N = Object.freeze({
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
}), We = Object.freeze(Object.fromEntries([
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
}))), Ge = () => {
	if (crypto.randomUUID) return crypto.randomUUID();
	let e = crypto.getRandomValues(/* @__PURE__ */ new Uint8Array(16));
	e[6] = e[6] & 15 | 64, e[8] = e[8] & 63 | 128;
	let t = Array.from(e, (e) => e.toString(16).padStart(2, "0")).join("");
	return `${t.slice(0, 8)}-${t.slice(8, 12)}-${t.slice(12, 16)}-${t.slice(16, 20)}-${t.slice(20)}`;
}, Ke = "[Content_Types].xml", qe = (e) => {
	let t = e.lastIndexOf("/");
	return (t < 0 ? "" : e.slice(0, t + 1)) + "_rels/" + (t < 0 ? e : e.slice(t + 1)) + ".rels";
};
function Je(e, t) {
	if (t.startsWith("/")) return t.slice(1);
	let n = ((e.includes("/") ? e.slice(0, e.lastIndexOf("/") + 1) : "") + t).split("/"), r = [];
	for (let e of n) e !== "." && e !== "" && (e === ".." ? r.pop() : r.push(e));
	return r.join("/");
}
var Ye = (e) => e.replace(N.strictRel + "/", N.rel + "/"), Xe = class e {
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
		let n = await Ce(t), r = new e();
		r.repaired = !!n.repaired;
		for (let [e, t] of n) r.parts.set(e, await t.bytes());
		let i = r.parts.get(Ke);
		if (!i) throw Error("This package has no [Content_Types].xml part.");
		let a = M(Ve(i));
		for (let e of a.children) e.localName === "Default" ? r.defaults.set(e.getAttribute("Extension") || "", e.getAttribute("ContentType") || "") : e.localName === "Override" && r.overrides.set((e.getAttribute("PartName") || "").replace(/^\//, ""), e.getAttribute("ContentType") || "");
		let o = r.relsOf("").find((e) => Ye(e.type) === N.rel + "/officeDocument");
		return o && (r.main = Je("", o.target)), r;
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
			t = Ve(n), this.textCache.set(e, t);
		}
		return t;
	}
	xml(e) {
		let t = this.xmlCache.get(e);
		return t || (t = M(this.text(e)), this.xmlCache.set(e, t)), t;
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
		let r = this.parts.get(qe(e));
		if (r) {
			let e = M(Ve(r));
			for (let t of e.children) t.localName === "Relationship" && n.push({
				id: t.getAttribute("Id") || "",
				type: Ye(t.getAttribute("Type") || ""),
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
		return this.relsOf(e).filter((e) => e.type === t && e.mode !== "External").map((t) => Je(e, t.target));
	}
	setPart(e, t) {
		this.parts.set(e, typeof t == "string" ? new TextEncoder().encode(t) : t), this.edited.add(e), this.textCache.delete(e), this.xmlCache.delete(e);
	}
	addPart(e, t, n) {
		if (this.setPart(e, t), n) this.overrides.set(e, n), this.ctDirty = !0;
		else {
			let t = e.includes(".") ? e.slice(e.lastIndexOf(".") + 1) : "";
			t && !this.defaults.has(t) && (this.defaults.set(t, Ze(t)), this.ctDirty = !0);
		}
	}
	removePart(e) {
		this.parts.delete(e), this.edited.delete(e), this.textCache.delete(e), this.xmlCache.delete(e), this.overrides.delete(e) && (this.ctDirty = !0);
		let t = qe(e);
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
		return Object.values(We).find((e) => e.contentType === t)?.ext || e;
	}
	writeContentTypes() {
		if (!this.ctDirty) return;
		let e = ["<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>", "<Types xmlns=\"" + N.ct + "\">"];
		for (let [t, n] of [...this.defaults].sort()) e.push(`<Default Extension="${A(t)}" ContentType="${A(n)}"/>`);
		for (let [t, n] of [...this.overrides].sort()) e.push(`<Override PartName="/${A(t)}" ContentType="${A(n)}"/>`);
		e.push("</Types>"), this.parts.set(Ke, new TextEncoder().encode(e.join("")));
	}
	writeRels() {
		for (let e of this.relsDirty) {
			let t = this.relsCache.get(e) || [], n = e, r = ["<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>", "<Relationships xmlns=\"" + N.pkg + "\">"];
			for (let e of t) r.push(`<Relationship Id="${A(e.id)}" Type="${A(e.type)}" Target="${A(e.target)}"${e.mode ? ` TargetMode="${A(e.mode)}"` : ""}/>`);
			r.push("</Relationships>");
			let i = qe(n);
			this.parts.set(i, new TextEncoder().encode(r.join(""))), this.overrides.has(i) || (this.defaults.set("rels", "application/vnd.openxmlformats-package.relationships+xml"), this.ctDirty = !0);
		}
	}
	async save(e) {
		return this.writeRels(), this.writeContentTypes(), Te([...this.parts].map(([e, t]) => ({
			name: e,
			data: t
		})), e || "application/zip");
	}
};
function Ze(e) {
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
function Qe(e, t, n, r = {}) {
	let i = new Xe();
	i.main = e, i.defaults.set("rels", "application/vnd.openxmlformats-package.relationships+xml"), i.defaults.set("xml", "application/xml");
	for (let [e, t] of Object.entries(r)) i.defaults.set(e, t);
	return i.overrides.set(e, n.contentType), i.setPart(e, t), i.addRel("", N.rel + "/officeDocument", e), i;
}
function $e(e) {
	return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + He(e);
}
// src/online/types.ts
var P = class extends Error {
	status;
	constructor(e, t) {
		super(e), this.status = t;
	}
};
function et(e) {
	try {
		let t = new URL(e).pathname.split("/").filter(Boolean).pop() || "document";
		return decodeURIComponent(t);
	} catch {
		return "document";
	}
}
function tt(e) {
	let t = {};
	return e.token ? t.Authorization = "Bearer " + e.token : e.username != null && (t.Authorization = "Basic " + btoa(unescape(encodeURIComponent(`${e.username}:${e.password ?? ""}`)))), t;
}
// src/online/webdav.ts
async function nt(e) {
	let t = await fetch(e.url, { headers: tt(e) });
	if (!t.ok) throw new P(`WebDAV GET failed: ${t.status} ${t.statusText}`, t.status);
	return {
		blob: await t.blob(),
		name: et(e.url)
	};
}
async function rt(e, t) {
	let n = await fetch(e.url, {
		method: "PUT",
		headers: {
			...tt(e),
			"Content-Type": t.type || "application/octet-stream"
		},
		body: t
	});
	if (!n.ok) throw new P(`WebDAV PUT failed: ${n.status} ${n.statusText}`, n.status);
}
var it = "<?xml version=\"1.0\" encoding=\"utf-8\"?><propfind xmlns=\"DAV:\"><prop><displayname/><getcontentlength/><getlastmodified/><resourcetype/></prop></propfind>";
async function at(e) {
	let t = await fetch(e.url, {
		method: "PROPFIND",
		headers: {
			...tt(e),
			Depth: "1",
			"Content-Type": "application/xml"
		},
		body: it
	});
	if (!t.ok && t.status !== 207) throw new P(`WebDAV PROPFIND failed: ${t.status} ${t.statusText}`, t.status);
	let n = M(await t.text()), r = new URL(e.url), i = r.pathname.replace(/\/$/, ""), a = [];
	for (let e of n.getElementsByTagName("response")) {
		let t = e.getElementsByTagName("href")[0]?.textContent || "", n;
		try {
			n = new URL(t, r).pathname;
		} catch {
			n = t;
		}
		let o = n.replace(/\/$/, "");
		if (o === i || o === r.pathname) continue;
		let s = e.getElementsByTagName("propstat")[0]?.getElementsByTagName("prop")[0], c = !!s?.getElementsByTagName("resourcetype")[0]?.getElementsByTagName("collection").length, l = s?.getElementsByTagName("displayname")[0]?.textContent || decodeURIComponent(o.split("/").pop() || o);
		a.push({
			name: l,
			href: n,
			isDir: c,
			size: +(s?.getElementsByTagName("getcontentlength")[0]?.textContent || 0) || void 0,
			modified: s?.getElementsByTagName("getlastmodified")[0]?.textContent
		});
	}
	return a;
}
// src/online/s3.ts
var ot = new TextEncoder(), st = (e) => Array.from(new Uint8Array(e), (e) => e.toString(16).padStart(2, "0")).join(""), ct = async (e) => st(await crypto.subtle.digest("SHA-256", typeof e == "string" ? ot.encode(e) : e)), F = async (e, t) => {
	let n = await crypto.subtle.importKey("raw", e, {
		name: "HMAC",
		hash: "SHA-256"
	}, !1, ["sign"]);
	return crypto.subtle.sign("HMAC", n, ot.encode(t));
}, lt = (e, t = !1) => encodeURIComponent(e).replace(/[!'()*]/g, (e) => "%" + e.charCodeAt(0).toString(16).toUpperCase()).replace(/%2F/g, t ? "/" : "%2F");
function ut(e) {
	let t = new URL(e.endpoint), n = e.key.replace(/^\/+/, "");
	return e.forcePathStyle ? t.pathname = "/" + e.bucket + "/" + n : (t.hostname = e.bucket + "." + t.hostname, t.pathname = "/" + n), t;
}
function dt(e) {
	let t = new URL(e.endpoint);
	return e.forcePathStyle ? t.pathname = "/" + e.bucket : t.hostname = e.bucket + "." + t.hostname, t;
}
async function ft(e, t, n, r, i = {}) {
	let a = e.region || "us-east-1", o = (/* @__PURE__ */ new Date()).toISOString().replace(/[:-]|\.\d{3}/g, ""), s = o.slice(0, 8);
	for (let [e, n] of Object.entries(i)) t.searchParams.set(e, n);
	let c = await ct(r ?? ""), l = {
		host: t.host,
		"x-amz-content-sha256": c,
		"x-amz-date": o
	};
	e.sessionToken && (l["x-amz-security-token"] = e.sessionToken);
	let u = Object.keys(l).sort().join(";"), d = Object.keys(l).sort().map((e) => `${e}:${l[e].trim()}\n`).join(""), f = [...t.searchParams.entries()].sort(([e], [t]) => e < t ? -1 : +(e > t)).map(([e, t]) => `${lt(e)}=${lt(t)}`).join("&"), p = [
		n,
		lt(t.pathname, !0),
		f,
		d,
		u,
		c
	].join("\n"), m = `${s}/${a}/s3/aws4_request`, h = [
		"AWS4-HMAC-SHA256",
		o,
		m,
		await ct(p)
	].join("\n"), g = st(await F(await F(await F(await F(await F(ot.encode("AWS4" + e.secretAccessKey), s), a), "s3"), "aws4_request"), h)), _ = `AWS4-HMAC-SHA256 Credential=${e.accessKeyId}/${m}, SignedHeaders=${u}, Signature=${g}`, v = {
		...l,
		Authorization: _
	};
	return delete v.host, fetch(t.toString(), {
		method: n,
		headers: v,
		body: r
	});
}
async function pt(e) {
	let t = await ft(e, ut(e), "GET", null);
	if (!t.ok) throw new P(`S3 GET failed: ${t.status} ${t.statusText}`, t.status);
	return {
		blob: await t.blob(),
		name: et(ut(e).toString())
	};
}
async function mt(e, t) {
	let n = new Uint8Array(await t.arrayBuffer()), r = await ft(e, ut(e), "PUT", n);
	if (!r.ok) throw new P(`S3 PUT failed: ${r.status} ${r.statusText}`, r.status);
}
async function ht(e, t = "") {
	let n = await ft(e, dt(e), "GET", null, {
		"list-type": "2",
		prefix: t,
		"max-keys": "1000"
	});
	if (!n.ok) throw new P(`S3 list failed: ${n.status} ${n.statusText}`, n.status);
	let r = M(await n.text()), i = [];
	for (let e of r.getElementsByTagName("Contents")) {
		let t = e.getElementsByTagName("Key")[0]?.textContent || "";
		i.push({
			name: t.split("/").pop() || t,
			href: t,
			isDir: !1,
			size: +(e.getElementsByTagName("Size")[0]?.textContent || 0),
			modified: e.getElementsByTagName("LastModified")[0]?.textContent
		});
	}
	for (let e of r.getElementsByTagName("CommonPrefixes")) {
		let t = e.getElementsByTagName("Prefix")[0]?.textContent || "";
		i.push({
			name: t.replace(/\/$/, "").split("/").pop() || t,
			href: t,
			isDir: !0
		});
	}
	return i;
}
// src/online/http.ts
async function gt(e) {
	let t = await fetch(e.url, { headers: e.headers });
	if (!t.ok) throw new P(`Download failed: ${t.status} ${t.statusText}`, t.status);
	let n = t.headers.get("Content-Disposition") || "", r = /filename\*?=(?:UTF-8''|")?([^";]+)/i.exec(n);
	return {
		blob: await t.blob(),
		name: r ? decodeURIComponent(r[1].replace(/"$/, "")) : et(e.url)
	};
}
async function _t(e, t, n) {
	let r = new FormData();
	for (let [t, n] of Object.entries(e.fields || {})) r.append(t, n);
	r.append(e.field || "file", t, n);
	let i = await fetch(e.url, {
		method: "POST",
		headers: e.headers,
		body: r
	});
	if (!i.ok) throw new P(`Upload failed: ${i.status} ${i.statusText}`, i.status);
}
// src/online/index.ts
async function vt(e) {
	switch (e.kind) {
		case "webdav": return nt(e);
		case "s3": return pt(e);
		case "presigned": {
			let t = await fetch(e.url);
			if (!t.ok) throw new P(`Download failed: ${t.status} ${t.statusText}`, t.status);
			return {
				blob: await t.blob(),
				name: new URL(e.url).pathname.split("/").filter(Boolean).pop() || "document"
			};
		}
		case "http": return gt(e);
	}
}
async function yt(e, t, n) {
	switch (e.kind) {
		case "webdav": return rt(e, t);
		case "s3": return mt(e, t);
		case "presigned": {
			if (!e.putUrl) throw new P("This presigned source has no PUT url; it is read-only.");
			let n = await fetch(e.putUrl, {
				method: "PUT",
				headers: { "Content-Type": t.type || "application/octet-stream" },
				body: t
			});
			if (!n.ok) throw new P(`Upload failed: ${n.status} ${n.statusText}`, n.status);
			return;
		}
		case "post": return _t(e, t, n);
	}
}
async function bt(e, t = "") {
	if (e.kind === "webdav") {
		let n = t ? new URL(t, e.url).toString() : e.url;
		return at({
			...e,
			url: n
		});
	}
	return ht(e, t);
}
// src/i18n/index.ts
var xt = null;
function St(e) {
	xt = e;
}
function Ct(e, ...t) {
	let n = e.includes("|") ? e.split("|")[0] : e, r = xt?.[e] ?? xt?.[n] ?? n;
	return t.length && (r = r.replace(/\{(\d+)\}/g, (e, n) => t[+n] == null ? e : String(t[+n]))), r;
}
// src/ui/icons.ts
var I = "#1d4f9e", L = "#3a74d6", R = "#cfe0fb", z = "#f5c842", B = "#9a7a12", V = "#d33a2c", H = "#2f9a3a", U = "#333", W = "#6b6b6b", G = (e, t, n, r, i) => `<path d="M${e + .5} ${t + .5}h${n - 3}l3 3v${r - 3}h-${n}z" fill="${i || "#fff"}" stroke="#5a6f8f"/><path d="M${e + n - 2.5} ${t + .5}v3h3" fill="#dfe8f5" stroke="#5a6f8f"/>`, K = (e, t, n, r, i, a, o) => `<text x="${e}" y="${t}" font-size="${r}" font-family="Arial,Helvetica,sans-serif" font-weight="${a || "bold"}" ${o ? `font-style="${o}"` : ""} fill="${i || U}">${n}</text>`, q = (e, t, n, r, i, a) => Array.from({ length: r }, (r, o) => `<path d="M${e} ${t + o * i + .5}h${typeof n == "function" ? n(o) : n}" stroke="${a || U}"/>`).join(""), J = (e, t) => `<path d="${e}" fill="none" stroke="${t || I}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>`, Y = {
	new: G(2, 1, 12, 14),
	open: `<path d="M1.5 13.5v-10h4l1 1h6v2.5" fill="${z}" stroke="${B}"/><path d="M1.5 13.5l2.4-6.2h11l-2.4 6.2z" fill="#fbe7a1" stroke="${B}"/>`,
	save: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" rx=\"1\" fill=\"#3a63b8\" stroke=\"#1d3a75\"/><rect x=\"4\" y=\"2\" width=\"8\" height=\"5\" fill=\"#fff\"/><rect x=\"4.5\" y=\"10\" width=\"7\" height=\"4.5\" fill=\"#c9d6ee\"/><rect x=\"9\" y=\"3\" width=\"2\" height=\"3\" fill=\"#3a63b8\"/>",
	print: `<rect x="3.5" y="1.5" width="9" height="5" fill="#fff" stroke="#666"/><rect x="1.5" y="6.5" width="13" height="6" rx="1" fill="#b9c3cf" stroke="#555"/><rect x="3.5" y="10.5" width="9" height="4" fill="#fff" stroke="#666"/><circle cx="12.4" cy="8.4" r=".9" fill="${H}"/>`,
	preview: `${G(1, 1, 10, 14)}<circle cx="9.5" cy="9" r="3" fill="${R}" stroke="${U}"/><path d="M11.6 11.1l3 3" stroke="${U}" stroke-width="2"/>`,
	spell: `${K(.5, 8, "ABC", 7, I)}<path d="M4 11.5l2.6 2.6 6-6.4" fill="none" stroke="${H}" stroke-width="2"/>`,
	cut: `<circle cx="4.5" cy="12" r="2.3" fill="none" stroke="${U}" stroke-width="1.3"/><circle cx="11.5" cy="12" r="2.3" fill="none" stroke="${U}" stroke-width="1.3"/><path d="M5.8 10.2L11.2 1.5M10.2 10.2L4.8 1.5" stroke="#555" stroke-width="1.3"/>`,
	copy: G(1, 1, 9, 10) + G(6, 5, 9, 10),
	paste: `<rect x="2.5" y="2.5" width="9" height="12" rx="1" fill="#c8964b" stroke="#7a5420"/><rect x="5" y="1.5" width="4" height="2.5" rx=".5" fill="#ddd" stroke="#666"/>${G(7, 6, 8, 9)}`,
	painter: `<rect x="2.5" y="1.5" width="10" height="4" rx="1" fill="${z}" stroke="${B}"/><path d="M12.5 3.5h1.5v4h-6.5v2" fill="none" stroke="#555"/><rect x="6.5" y="9.5" width="2" height="6" fill="#8b5a2b" stroke="#5a3a1a"/>`,
	undo: J("M5 2.5L1.8 5.8 5 9") + J("M2.2 5.8h7.3a4 4 0 010 8H6.5"),
	redo: J("M11 2.5l3.2 3.3L11 9") + J("M13.8 5.8H6.5a4 4 0 000 8h3"),
	chart: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#888\"/><rect x=\"3\" y=\"8\" width=\"2.6\" height=\"6\" fill=\"#9999ff\" stroke=\"#336\"/><rect x=\"6.6\" y=\"4\" width=\"2.6\" height=\"10\" fill=\"#993366\" stroke=\"#336\"/><rect x=\"10.2\" y=\"6\" width=\"2.6\" height=\"8\" fill=\"#ffffcc\" stroke=\"#336\"/>",
	table: "<rect x=\"1.5\" y=\"2.5\" width=\"13\" height=\"11\" fill=\"#fff\" stroke=\"#3a5a8c\"/><rect x=\"2\" y=\"3\" width=\"12\" height=\"2.4\" fill=\"#9cb7e3\"/><path d=\"M1.5 5.5h13M1.5 8.3h13M1.5 11h13M6 2.5v11M10 2.5v11\" stroke=\"#3a5a8c\"/>",
	tablesBorders: `<rect x="1.5" y="4.5" width="10" height="10" fill="#fff" stroke="#3a5a8c"/><path d="M1.5 9.5h10M6.5 4.5v10" stroke="#3a5a8c"/><path d="M9 7l5-5.5 1.5 1.5-5 5.5-2.2.7z" fill="${z}" stroke="${B}"/>`,
	hyperlink: "<circle cx=\"7\" cy=\"7\" r=\"5.5\" fill=\"#bfe3ff\" stroke=\"#2a5d9a\"/><path d=\"M1.5 7h11M7 1.5c-2.6 3-2.6 8 0 11M7 1.5c2.6 3 2.6 8 0 11\" fill=\"none\" stroke=\"#2a5d9a\"/><path d=\"M9.5 15h3.2a1.6 1.6 0 000-3.2h-1.2M14 11.8\" fill=\"none\" stroke=\"#555\" stroke-width=\"1.2\"/><path d=\"M12.8 11.8H9.6a1.6 1.6 0 000 3.2\" fill=\"none\" stroke=\"#555\" stroke-width=\"1.2\"/>",
	expandAll: `${q(2, 2, 12, 1, 0, U)}${q(5, 5, 9, 1, 0, W)}${q(5, 8, 9, 1, 0, W)}${q(2, 11, 12, 1, 0, U)}${q(5, 14, 9, 1, 0, W)}`,
	showFormatting: `${K(1, 12, "A", 12, U, "bold", "italic")}${K(8, 13, "A", 8, I, "normal")}`,
	grid: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#888\"/><path d=\"M1.5 5.5h13M1.5 9.5h13M5.5 1.5v13M9.5 1.5v13\" stroke=\"#99a\" stroke-dasharray=\"1 1\"/>",
	grayscale: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#666\"/><path d=\"M2 14L14 2v12z\" fill=\"#555\"/><circle cx=\"6\" cy=\"6\" r=\"2.5\" fill=\"#aaa\"/>",
	help: `<circle cx="8" cy="8" r="6.5" fill="${L}" stroke="${I}"/>${K(5.3, 12, "?", 10, "#fff")}`,
	bold: K(3, 13, "B", 13, U, "900"),
	italic: K(4.5, 13, "I", 13, U, "bold", "italic"),
	underline: `${K(3.5, 11, "U", 11, U, "bold")}<path d="M3 14.5h10" stroke="${U}" stroke-width="1.2"/>`,
	shadowText: `${K(4.3, 13.3, "S", 13, "#aaa", "bold")}${K(3, 12, "S", 13, U, "bold")}`,
	alignLeft: q(2, 2, (e) => e % 2 ? 8 : 12, 5, 3),
	alignCenter: q(2, 2, 12, 1, 0) + q(4, 5, 8, 1, 0) + q(2, 8, 12, 1, 0) + q(4, 11, 8, 1, 0) + q(2, 14, 12, 1, 0),
	alignRight: q(2, 2, 12, 1, 0) + q(6, 5, 8, 1, 0) + q(2, 8, 12, 1, 0) + q(6, 11, 8, 1, 0) + q(2, 14, 12, 1, 0),
	justify: q(2, 2, 12, 5, 3),
	numbering: `${K(1, 6, "1", 5.5, I, "bold")}${K(1, 10.5, "2", 5.5, I, "bold")}${K(1, 15, "3", 5.5, I, "bold")}${q(6, 4, 9, 1, 0)}${q(6, 8.5, 9, 1, 0)}${q(6, 13, 9, 1, 0)}`,
	bullets: `<circle cx="3" cy="3.5" r="1.5" fill="${I}"/><circle cx="3" cy="8" r="1.5" fill="${I}"/><circle cx="3" cy="12.5" r="1.5" fill="${I}"/>${q(6, 3, 9, 1, 0)}${q(6, 7.5, 9, 1, 0)}${q(6, 12, 9, 1, 0)}`,
	growFont: `${K(1, 14, "A", 13, U)}<path d="M12 7V1.5M9.5 4l2.5-2.5L14.5 4" fill="none" stroke="${I}" stroke-width="1.3"/>`,
	shrinkFont: `${K(1, 14, "A", 10, U)}<path d="M12 1.5V7M9.5 4.5L12 7l2.5-2.5" fill="none" stroke="${I}" stroke-width="1.3"/>`,
	decIndent: `${q(6, 2, 8, 1, 0)}${q(6, 5, 8, 1, 0)}${q(6, 8, 8, 1, 0)}${q(2, 13, 12, 1, 0)}<path d="M4.5 3L1.5 6l3 3" fill="${I}" stroke="${I}"/>`,
	incIndent: `${q(6, 2, 8, 1, 0)}${q(6, 5, 8, 1, 0)}${q(6, 8, 8, 1, 0)}${q(2, 13, 12, 1, 0)}<path d="M1.5 3l3 3-3 3" fill="${I}" stroke="${I}"/>`,
	fontColor: `${K(3, 11, "A", 11, U)}<rect x="1" y="12.5" width="14" height="3" fill="var(--icon-swatch,#f00)"/>`,
	design: `<rect x="1.5" y="2.5" width="13" height="10" fill="#fff" stroke="#556"/><rect x="2" y="3" width="12" height="3" fill="${L}"/><path d="M3 8.5h7M3 10.5h5" stroke="#888"/><path d="M10.5 15l4-6" stroke="${z}" stroke-width="2"/>`,
	newSlide: `<rect x="1.5" y="3.5" width="11" height="9" fill="#fff" stroke="#556"/><path d="M3 5.5h8M3 8h6" stroke="#88a"/><circle cx="12.5" cy="3.5" r="3" fill="${z}" stroke="${B}"/><path d="M12.5 1.8v3.4M10.8 3.5h3.4" stroke="${B}"/>`,
	select: `<path d="M4 1.5v12l3-3 2.2 4.8 1.8-.8-2.2-4.8H13z" fill="#fff" stroke="${U}"/>`,
	line: `<path d="M2 14L14 2" stroke="${U}" stroke-width="1.3"/>`,
	arrowTool: `<path d="M2 14L13 3" stroke="${U}" stroke-width="1.3"/><path d="M8.5 2.5h5v5z" fill="${U}"/>`,
	rect: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="${U}"/>`,
	oval: `<ellipse cx="8" cy="8" rx="6.5" ry="5" fill="#fff" stroke="${U}"/>`,
	textbox: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="${U}"/>${K(3.6, 12, "A", 10, I)}${q(10, 5, 3, 3, 3, W)}`,
	vtextbox: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="${U}"/><g transform="rotate(90 8 8)">${K(3.6, 12, "A", 10, I)}</g>`,
	wordart: `<path d="M2 13l3.5-10h2.5l3.5 10" fill="none" stroke="${I}" stroke-width="2.2"/><path d="M4 9.5h6" stroke="${I}" stroke-width="2"/><path d="M10 13c2-6 3.5-8 5-11" fill="none" stroke="${z}" stroke-width="2"/>`,
	diagram: `<circle cx="8" cy="3.5" r="2.5" fill="${L}" stroke="${I}"/><circle cx="3" cy="12" r="2.5" fill="${H}" stroke="#1d6b25"/><circle cx="13" cy="12" r="2.5" fill="${z}" stroke="${B}"/><path d="M7 5.5l-3 4.5M9 5.5l3 4.5M5.5 12h5" stroke="#555"/>`,
	clipart: `<rect x="1.5" y="1.5" width="13" height="13" fill="#e9f3e3" stroke="#6a8f5a"/><circle cx="10.5" cy="5" r="2" fill="${z}"/><path d="M2 14l4.5-6 3 4 2-2 3 4z" fill="#4f9a3a"/><circle cx="4.5" cy="4.5" r="1.4" fill="${V}"/>`,
	picture: `<rect x="1.5" y="2.5" width="13" height="11" fill="#bfe1ff" stroke="#3a6a9a"/><path d="M2 13l4-5 3 3 2-2 3 4z" fill="#5a8f3a"/><circle cx="11" cy="5.5" r="1.6" fill="${z}"/>`,
	fillColor: `<path d="M3 7l5-5 5 5-5 5z" fill="#fff" stroke="${U}"/><path d="M13 7c1 1.8 2 2.8 2 3.6a1 1 0 01-2 0c0-.8 0-1.8 0-3.6z" fill="${L}"/><rect x="1" y="12.5" width="14" height="3" fill="var(--icon-swatch,#ff0)"/>`,
	lineColor: `<path d="M3 11L11 3l2 2-8 8H3z" fill="#fff" stroke="${U}"/><path d="M10 4l2 2" stroke="${U}"/><rect x="1" y="12.5" width="14" height="3" fill="var(--icon-swatch,#000)"/>`,
	lineStyle: `<path d="M2 3h12" stroke="${U}"/><path d="M2 6.5h12" stroke="${U}" stroke-width="2"/><path d="M2 11h12" stroke="${U}" stroke-width="3"/>`,
	dashStyle: `<path d="M2 3h12" stroke="${U}" stroke-dasharray="1 1"/><path d="M2 7.5h12" stroke="${U}" stroke-dasharray="3 2"/><path d="M2 12h12" stroke="${U}" stroke-dasharray="5 2 1 2"/>`,
	arrowStyle: `<path d="M2 4h10" stroke="${U}"/><path d="M10 2l4 2-4 2z" fill="${U}"/><path d="M4 12h10" stroke="${U}"/><path d="M6 10l-4 2 4 2z" fill="${U}"/>`,
	shadowStyle: `<rect x="4.5" y="4.5" width="10" height="10" fill="#888"/><rect x="1.5" y="1.5" width="10" height="10" fill="#fff" stroke="${U}"/>`,
	style3d: `<path d="M1.5 5.5h9v9h-9z" fill="#fff" stroke="${U}"/><path d="M1.5 5.5l4-4h9l-4 4zM10.5 5.5l4-4v9l-4 4z" fill="#aac" stroke="${U}"/>`,
	find: `${G(1, 1, 10, 14)}<circle cx="10" cy="9.5" r="3" fill="${R}" stroke="${U}"/><path d="M12.2 11.7l2.6 2.6" stroke="${U}" stroke-width="2"/>`,
	replace: `${K(1, 7, "ab", 7, U)}<path d="M8 3.5h4.5v6" fill="none" stroke="${I}" stroke-width="1.3"/><path d="M10.5 8l2 2.3 2-2.3" fill="none" stroke="${I}" stroke-width="1.3"/>${K(6, 15, "ac", 7, V)}`,
	symbol: K(2, 13, "Ω", 13, I),
	date: `<rect x="1.5" y="2.5" width="13" height="12" fill="#fff" stroke="#556"/><rect x="2" y="3" width="12" height="3" fill="${V}"/>${K(4, 13.5, "15", 7, U)}`,
	slideNumber: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/>${K(5, 11.5, "#", 9, I)}`,
	comment: "<path d=\"M1.5 2.5h13v8h-7l-3 3v-3h-3z\" fill=\"#fff6b0\" stroke=\"#a08a20\"/>",
	close: `<path d="M4 4l8 8M12 4l-8 8" stroke="${U}" stroke-width="1.6"/>`,
	properties: `${G(2, 1, 12, 14)}${q(4, 6, 7, 3, 2.5, W)}`,
	slideshow: `<rect x="1.5" y="1.5" width="13" height="9" fill="#fff" stroke="#556"/><rect x="2" y="2" width="12" height="2.5" fill="${L}"/><path d="M8 10.5v3M5 15l3-1.5 3 1.5" stroke="#556" fill="none"/>`,
	normalView: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><path d="M5.5 2.5v11M5.5 10.5h9" stroke="#556"/><rect x="2.3" y="3.3" width="2.5" height="2" fill="${R}"/><rect x="2.3" y="6.3" width="2.5" height="2" fill="${R}"/>`,
	sorterView: "<rect x=\"1.5\" y=\"2.5\" width=\"5\" height=\"4\" fill=\"#fff\" stroke=\"#556\"/><rect x=\"9.5\" y=\"2.5\" width=\"5\" height=\"4\" fill=\"#fff\" stroke=\"#556\"/><rect x=\"1.5\" y=\"9.5\" width=\"5\" height=\"4\" fill=\"#fff\" stroke=\"#556\"/><rect x=\"9.5\" y=\"9.5\" width=\"5\" height=\"4\" fill=\"#fff\" stroke=\"#556\"/>",
	notesView: `<rect x="3.5" y="1.5" width="9" height="13" fill="#fff" stroke="#556"/><rect x="5" y="3" width="6" height="4.5" fill="${R}" stroke="#88a"/>${q(5, 9.5, 6, 3, 1.7, W)}`,
	master: `<rect x="3.5" y="3.5" width="11" height="9" fill="#fff" stroke="#556"/><rect x="1.5" y="1.5" width="11" height="9" fill="#fff" stroke="#556"/><rect x="2" y="2" width="10" height="2.5" fill="${z}"/>`,
	zoom: `<circle cx="6.5" cy="6.5" r="5" fill="${R}" stroke="${U}"/><path d="M10 10l4.5 4.5" stroke="${U}" stroke-width="2.2"/><path d="M4 6.5h5M6.5 4v5" stroke="${I}" stroke-width="1.4"/>`,
	taskpane: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="9" y="2" width="5" height="12" fill="${R}"/><path d="M8.5 1.5v13" stroke="#556"/>`,
	ruler: "<rect x=\"0.5\" y=\"5.5\" width=\"15\" height=\"5\" fill=\"#fffbe0\" stroke=\"#a0904a\"/><path d=\"M3.5 5.5v2M6.5 5.5v3M9.5 5.5v2M12.5 5.5v3\" stroke=\"#a0904a\"/>",
	transition: `<rect x="1.5" y="3.5" width="8" height="7" fill="#fff" stroke="#556"/><rect x="6.5" y="5.5" width="8" height="7" fill="${R}" stroke="#556"/><path d="M12 1.5l1 2 2 .5-1.5 1.3.3 2-1.8-1-1.8 1 .3-2L9 4l2-.5z" fill="${z}" stroke="${B}" stroke-width=".6"/>`,
	animation: `<path d="M2 14l6-6" stroke="${I}" stroke-width="2"/><path d="M10 1.5l1.2 2.6 2.8.4-2 2 .5 2.8-2.5-1.4-2.5 1.4.5-2.8-2-2 2.8-.4z" fill="${z}" stroke="${B}" stroke-width=".7"/>`,
	hideSlide: `<rect x="1.5" y="2.5" width="13" height="10" fill="#fff" stroke="#556"/><path d="M2 13L14 2" stroke="${V}" stroke-width="1.5"/>`,
	rehearse: `<circle cx="8" cy="9" r="5.8" fill="#fff" stroke="${U}"/><path d="M8 9V5.5M8 9l2.5 1.5" stroke="${V}" stroke-width="1.3"/><rect x="6.5" y="1" width="3" height="2" fill="${U}"/>`,
	actionSettings: `<rect x="1.5" y="3.5" width="13" height="9" rx="1.5" fill="${R}" stroke="${I}"/><path d="M6 5.5l5 2.5-5 2.5z" fill="${I}"/>`,
	background: `<rect x="1.5" y="1.5" width="13" height="13" fill="url(#bgicon)" stroke="#556"/><defs><linearGradient id="bgicon" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#fff"/><stop offset="1" stop-color="${L}"/></linearGradient></defs>`,
	layout: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="3" y="3" width="10" height="2.5" fill="#aab"/><rect x="3" y="7" width="4.5" height="6" fill="${R}"/><rect x="8.5" y="7" width="4.5" height="6" fill="${R}"/>`,
	font: K(2, 13, "A", 13, I, "bold"),
	lineSpacing: `${q(7, 3, 8, 4, 3)}<path d="M3 1.5v13M1.5 3.5L3 1.5l1.5 2M1.5 12.5L3 14.5l1.5-2" fill="none" stroke="${I}"/>`,
	changeCase: `${K(.5, 11, "A", 10, U)}${K(7.5, 12, "a", 10, I, "bold")}`,
	setupShow: `<rect x="1.5" y="1.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M8 10.5v3M5 15l3-1.5 3 1.5" stroke="#556" fill="none"/><circle cx="8" cy="6" r="2.2" fill="none" stroke="${I}" stroke-width="1.4" stroke-dasharray="1.4 1"/>`,
	options: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><rect x="3" y="5" width="3" height="3" fill="#fff" stroke="${U}"/><path d="M3.5 6.5l1 1 1.5-2" stroke="${H}" fill="none"/>${q(7.5, 6.5, 5, 1, 0, W)}${q(3, 10.5, 9.5, 1, 0, W)}`,
	about: `<circle cx="8" cy="8" r="6.5" fill="${L}" stroke="${I}"/>${K(6.3, 12.6, "i", 10, "#fff")}`,
	delete: `<path d="M3 3l10 10M13 3L3 13" stroke="${V}" stroke-width="2.2" stroke-linecap="round"/>`,
	duplicate: `<rect x="1.5" y="1.5" width="9" height="7" fill="#fff" stroke="#556"/><rect x="5.5" y="7.5" width="9" height="7" fill="${R}" stroke="#556"/>`,
	selectAll: `<rect x="1.5" y="1.5" width="13" height="13" fill="none" stroke="${U}" stroke-dasharray="2 1"/><rect x="4" y="4" width="8" height="8" fill="${R}"/>`,
	clipboard: `<rect x="2.5" y="2.5" width="11" height="12.5" rx="1" fill="#c8964b" stroke="#7a5420"/><rect x="5.5" y="1.5" width="5" height="2.5" rx=".5" fill="#ddd" stroke="#666"/><rect x="4" y="5" width="8" height="8.5" fill="#fff"/>${q(5, 7, 6, 3, 2, W)}`,
	photoAlbum: "<rect x=\"1.5\" y=\"2.5\" width=\"13\" height=\"11\" fill=\"#7a4a2a\" stroke=\"#4a2a1a\"/><rect x=\"3\" y=\"4\" width=\"4.5\" height=\"3.5\" fill=\"#bfe1ff\"/><rect x=\"8.5\" y=\"4\" width=\"4.5\" height=\"3.5\" fill=\"#ffd9a0\"/><rect x=\"3\" y=\"8.5\" width=\"4.5\" height=\"3.5\" fill=\"#c9f0c0\"/><rect x=\"8.5\" y=\"8.5\" width=\"4.5\" height=\"3.5\" fill=\"#f0c0d8\"/>",
	group: `<rect x="1.5" y="1.5" width="13" height="13" fill="none" stroke="${W}" stroke-dasharray="2 1"/><rect x="3.5" y="3.5" width="5" height="4" fill="${R}" stroke="${I}"/><ellipse cx="10" cy="10.5" rx="3" ry="2.5" fill="${z}" stroke="${B}"/>`,
	ungroup: `<rect x="1.5" y="1.5" width="6" height="5" fill="${R}" stroke="${I}"/><ellipse cx="11" cy="11" rx="3.5" ry="3" fill="${z}" stroke="${B}"/>`,
	addShape: `<rect x="1.5" y="4.5" width="6" height="5" rx="1" fill="${R}" stroke="${I}"/><path d="M7.5 7h2" stroke="${I}"/><rect x="9.5" y="4.5" width="5" height="5" rx="1" fill="#fff" stroke="${I}" stroke-dasharray="1.5 1"/><path d="M12 11.5v4M10 13.5h4" stroke="${H}" stroke-width="1.6"/>`,
	resetGraphic: `<rect x="5.5" y="1.5" width="9" height="6" rx="1" fill="${R}" stroke="${I}"/><path d="M3 12a4.5 4.5 0 1 0 1.3-3.2" fill="none" stroke="${H}" stroke-width="1.6"/><path d="M1.5 7.5l3 1.5-0.5-3.2z" fill="${H}"/>`,
	toShapes: `<rect x="1.5" y="1.5" width="6" height="5" rx="1" fill="${R}" stroke="${I}"/><rect x="8.5" y="9.5" width="6" height="5" rx="1" fill="${R}" stroke="${I}"/><path d="M8 4h4.5v3.5M11 6l1.5 1.5L14 6" fill="none" stroke="${H}" stroke-width="1.2"/>`,
	bringFront: `<rect x="1.5" y="1.5" width="8" height="7" fill="#ddd" stroke="#888"/><rect x="6.5" y="7.5" width="8" height="7" fill="#ddd" stroke="#888"/><rect x="4.5" y="4.5" width="7" height="7" fill="${L}" stroke="${I}"/>`,
	sendBack: `<rect x="4.5" y="4.5" width="7" height="7" fill="${L}" stroke="${I}"/><rect x="1.5" y="1.5" width="6" height="5" fill="#ddd" stroke="#888"/><rect x="8.5" y="9.5" width="6" height="5" fill="#ddd" stroke="#888"/>`,
	bringForward: `<rect x="1.5" y="1.5" width="8" height="8" fill="#ddd" stroke="#888"/><rect x="6.5" y="6.5" width="8" height="8" fill="${L}" stroke="${I}"/>`,
	sendBackward: `<rect x="6.5" y="6.5" width="8" height="8" fill="${L}" stroke="${I}"/><rect x="1.5" y="1.5" width="8" height="8" fill="#ddd" stroke="#888"/>`,
	alignL: `<path d="M1.5 1v14" stroke="${U}"/><rect x="2.5" y="3.5" width="10" height="3" fill="${R}" stroke="${I}"/><rect x="2.5" y="9.5" width="6" height="3" fill="${R}" stroke="${I}"/>`,
	alignC: `<path d="M8 1v14" stroke="${U}"/><rect x="2.5" y="3.5" width="11" height="3" fill="${R}" stroke="${I}"/><rect x="5" y="9.5" width="6" height="3" fill="${R}" stroke="${I}"/>`,
	alignR: `<path d="M14.5 1v14" stroke="${U}"/><rect x="3.5" y="3.5" width="10" height="3" fill="${R}" stroke="${I}"/><rect x="7.5" y="9.5" width="6" height="3" fill="${R}" stroke="${I}"/>`,
	alignT: `<path d="M1 1.5h14" stroke="${U}"/><rect x="3.5" y="2.5" width="3" height="10" fill="${R}" stroke="${I}"/><rect x="9.5" y="2.5" width="3" height="6" fill="${R}" stroke="${I}"/>`,
	alignM: `<path d="M1 8h14" stroke="${U}"/><rect x="3.5" y="2.5" width="3" height="11" fill="${R}" stroke="${I}"/><rect x="9.5" y="5" width="3" height="6" fill="${R}" stroke="${I}"/>`,
	alignB: `<path d="M1 14.5h14" stroke="${U}"/><rect x="3.5" y="3.5" width="3" height="10" fill="${R}" stroke="${I}"/><rect x="9.5" y="7.5" width="3" height="6" fill="${R}" stroke="${I}"/>`,
	distH: `<path d="M1.5 1v14M14.5 1v14" stroke="${U}"/><rect x="3.5" y="4.5" width="3" height="7" fill="${R}" stroke="${I}"/><rect x="9.5" y="4.5" width="3" height="7" fill="${R}" stroke="${I}"/>`,
	distV: `<path d="M1 1.5h14M1 14.5h14" stroke="${U}"/><rect x="4.5" y="3.5" width="7" height="3" fill="${R}" stroke="${I}"/><rect x="4.5" y="9.5" width="7" height="3" fill="${R}" stroke="${I}"/>`,
	rotateL: `<rect x="7.5" y="5.5" width="7" height="9" fill="${R}" stroke="${I}"/>${J("M2.5 9.5V6a3.5 3.5 0 013.5-3.5H8")}<path d="M1 8l1.5 2.4L4 8" fill="none" stroke="${I}" stroke-width="1.4"/>`,
	rotateR: `<rect x="1.5" y="5.5" width="7" height="9" fill="${R}" stroke="${I}"/>${J("M13.5 9.5V6A3.5 3.5 0 0010 2.5H8")}<path d="M12 8l1.5 2.4L15 8" fill="none" stroke="${I}" stroke-width="1.4"/>`,
	freeRotate: `<rect x="4.5" y="4.5" width="7" height="7" fill="${R}" stroke="${I}" transform="rotate(20 8 8)"/><circle cx="8" cy="1.8" r="1.5" fill="#3c3"/><circle cx="3" cy="13" r="1.3" fill="#3c3"/><circle cx="13" cy="13" r="1.3" fill="#3c3"/>`,
	flipH: `<path d="M8 1v14" stroke="${U}" stroke-dasharray="1.5 1"/><path d="M6.5 3v10L1.5 13z" fill="${R}" stroke="${I}"/><path d="M9.5 3v10l5 0z" fill="#fff" stroke="${I}"/>`,
	flipV: `<path d="M1 8h14" stroke="${U}" stroke-dasharray="1.5 1"/><path d="M3 6.5h10L13 1.5z" fill="${R}" stroke="${I}"/><path d="M3 9.5h10l0 5z" fill="#fff" stroke="${I}"/>`,
	crop: `<path d="M4 1v11h11" fill="none" stroke="${U}" stroke-width="1.8"/><path d="M1 4h11v11" fill="none" stroke="${U}" stroke-width="1.8"/>`,
	moreContrast: `<circle cx="8" cy="8" r="6.5" fill="#fff" stroke="${U}"/><path d="M8 1.5a6.5 6.5 0 010 13z" fill="${U}"/><path d="M12 2v4M10 4h4" stroke="${V}" stroke-width="1.4"/>`,
	lessContrast: `<circle cx="8" cy="8" r="6.5" fill="#ddd" stroke="#777"/><path d="M8 1.5a6.5 6.5 0 010 13z" fill="#999"/><path d="M10 4h4" stroke="${V}" stroke-width="1.4"/>`,
	moreBright: `<circle cx="8" cy="8" r="3.5" fill="${z}" stroke="${B}"/><path d="M8 1v2M8 13v2M1 8h2M13 8h2M3 3l1.4 1.4M11.6 11.6L13 13M3 13l1.4-1.4M11.6 4.4L13 3" stroke="${B}"/><path d="M12.5 .5v3M11 2h3" stroke="${V}"/>`,
	lessBright: `<circle cx="8" cy="8" r="3.5" fill="#d8c070" stroke="#8a7a40"/><path d="M8 2v1.5M8 12.5V14M2 8h1.5M12.5 8H14" stroke="#8a7a40"/><path d="M11 2h3" stroke="${V}"/>`,
	colorPic: `<rect x="1.5" y="1.5" width="6" height="6" fill="${V}"/><rect x="8.5" y="1.5" width="6" height="6" fill="${H}"/><rect x="1.5" y="8.5" width="6" height="6" fill="${L}"/><rect x="8.5" y="8.5" width="6" height="6" fill="#999"/>`,
	resetPicture: "",
	formatPicture: `<rect x="1.5" y="2.5" width="10" height="9" fill="#bfe1ff" stroke="#3a6a9a"/><path d="M2 11l3-3.5 2 2 2-1.5 2 3z" fill="#5a8f3a"/><path d="M9 13l5-6 1.5 1.3-5 6-2 .5z" fill="${z}" stroke="${B}"/>`,
	transparentColor: `<path d="M2 14l6-6" stroke="${U}" stroke-width="2"/><path d="M8 8l3-3 2 2-3 3z" fill="#fff" stroke="${U}"/><rect x="9.5" y="1.5" width="5" height="5" fill="none" stroke="${U}" stroke-dasharray="1 1"/>`,
	bordersAll: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="${U}"/><path d="M8 1.5v13M1.5 8h13" stroke="${U}"/>`,
	bordersOut: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="${U}"/><path d="M8 2v12M2 8h12" stroke="#bbb" stroke-dasharray="1 1"/>`,
	bordersIn: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M8 1.5v13M1.5 8h13" stroke="${U}"/>`,
	bordersNone: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#bbb\" stroke-dasharray=\"1 1\"/><path d=\"M8 2v12M2 8h12\" stroke=\"#bbb\" stroke-dasharray=\"1 1\"/>",
	bordersTop: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M1.5 1.5h13" stroke="${U}" stroke-width="1.5"/>`,
	bordersBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M1.5 14.5h13" stroke="${U}" stroke-width="1.5"/>`,
	bordersLeft: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M1.5 1.5v13" stroke="${U}" stroke-width="1.5"/>`,
	bordersRight: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M14.5 1.5v13" stroke="${U}" stroke-width="1.5"/>`,
	rowAbove: `<rect x="1.5" y="7.5" width="13" height="7" fill="#fff" stroke="#556"/><path d="M1.5 11h13M6 7.5v7M10 7.5v7" stroke="#556"/><path d="M8 1v5M5.5 3.5h5" stroke="${H}" stroke-width="1.6"/>`,
	rowBelow: `<rect x="1.5" y="1.5" width="13" height="7" fill="#fff" stroke="#556"/><path d="M1.5 5h13M6 1.5v7M10 1.5v7" stroke="#556"/><path d="M8 10v5M5.5 12.5h5" stroke="${H}" stroke-width="1.6"/>`,
	colLeft: `<rect x="7.5" y="1.5" width="7" height="13" fill="#fff" stroke="#556"/><path d="M11 1.5v13M7.5 6h7M7.5 10h7" stroke="#556"/><path d="M1 8h5M3.5 5.5v5" stroke="${H}" stroke-width="1.6"/>`,
	colRight: `<rect x="1.5" y="1.5" width="7" height="13" fill="#fff" stroke="#556"/><path d="M5 1.5v13M1.5 6h7M1.5 10h7" stroke="#556"/><path d="M10 8h5M12.5 5.5v5" stroke="${H}" stroke-width="1.6"/>`,
	deleteRow: `<rect x="1.5" y="4.5" width="13" height="7" fill="#fff" stroke="#556"/><path d="M1.5 8h13" stroke="#556"/><path d="M4 2l8 12M12 2L4 14" stroke="${V}" stroke-width="1.6"/>`,
	deleteCol: `<rect x="4.5" y="1.5" width="7" height="13" fill="#fff" stroke="#556"/><path d="M8 1.5v13" stroke="#556"/><path d="M2 4l12 8M14 4L2 12" stroke="${V}" stroke-width="1.6"/>`,
	mergeCells: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M8 3.5v2M8 10.5v2" stroke="#556"/><path d="M3 8h3M10 8h3M5 6.5L6.5 8 5 9.5M11 6.5L9.5 8l1.5 1.5" fill="none" stroke="${I}" stroke-width="1.2"/>`,
	splitCells: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M8 3.5v9" stroke="#556"/><path d="M2.5 8h3M10.5 8h3M4.5 6.5L6 8 4.5 9.5M11.5 6.5L10 8l1.5 1.5" fill="none" stroke="${I}" stroke-width="1.2"/>`,
	alignTop: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${q(4, 4, 8, 2, 2.5, U)}`,
	alignMiddle: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${q(4, 6.5, 8, 2, 2.5, U)}`,
	alignBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${q(4, 9.5, 8, 2, 2.5, U)}`,
	distRows: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><path d="M1.5 6h13M1.5 10.5h13" stroke="#556"/><path d="M8 2.5v11M6.5 4L8 2.5 9.5 4M6.5 12L8 13.5 9.5 12" fill="none" stroke="${I}"/>`,
	distCols: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><path d="M6 1.5v13M10.5 1.5v13" stroke="#556"/><path d="M2.5 8h11M4 6.5L2.5 8 4 9.5M12 6.5L13.5 8 12 9.5" fill="none" stroke="${I}"/>`,
	editText: `${K(1, 12, "Abc", 8, I)}<path d="M9 14l5-6 1.5 1.3-5 6-2 .5z" fill="${z}" stroke="${B}"/>`,
	waGallery: `<rect x="1.5" y="1.5" width="6" height="6" fill="#fff" stroke="#556"/><rect x="8.5" y="1.5" width="6" height="6" fill="#fff" stroke="#556"/><rect x="1.5" y="8.5" width="6" height="6" fill="#fff" stroke="#556"/><rect x="8.5" y="8.5" width="6" height="6" fill="#fff" stroke="#556"/>${K(2.6, 6.6, "A", 6, I)}${K(9.6, 6.6, "A", 6, V)}${K(2.6, 13.6, "A", 6, H)}${K(9.6, 13.6, "A", 6, B)}`,
	waShape: `<path d="M1.5 12c2-8 11-8 13 0" fill="none" stroke="${I}" stroke-width="1.6"/>${K(4, 12, "abc", 6, U)}`,
	sameHeight: K(.5, 12, "Aa", 11, I),
	vertText: `${K(5, 6, "A", 6, I)}${K(5, 11, "b", 6, I)}${K(5, 16, "c", 6, I)}`,
	charSpacing: `${K(.5, 10, "AV", 9, U)}<path d="M1.5 13.5h13M3 12l-1.5 1.5L3 15M13 12l1.5 1.5L13 15" fill="none" stroke="${I}"/>`,
	promote: `<path d="M9 3L4 8l5 5" fill="none" stroke="${H}" stroke-width="2.2"/>`,
	demote: `<path d="M6 3l5 5-5 5" fill="none" stroke="${H}" stroke-width="2.2"/>`,
	moveUp: `<path d="M3 10l5-5 5 5" fill="none" stroke="${I}" stroke-width="2.2"/>`,
	moveDown: `<path d="M3 6l5 5 5-5" fill="none" stroke="${I}" stroke-width="2.2"/>`,
	collapse: `<path d="M3 7.5h10" stroke="${U}" stroke-width="2.2"/>`,
	expand: `<path d="M3 8h10M8 3v10" stroke="${U}" stroke-width="2.2"/>`,
	collapseAll: `${q(2, 4, 12, 1, 0)}${q(2, 11, 12, 1, 0)}<path d="M3 7.5h6" stroke="${U}" stroke-width="1.6"/>`,
	summary: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="2" y="2" width="12" height="2.5" fill="#aab"/><circle cx="4" cy="7.5" r="1" fill="${U}"/><circle cx="4" cy="10.5" r="1" fill="${U}"/>${q(6, 7.5, 6, 2, 3)}`,
	back: `<circle cx="8" cy="8" r="6.5" fill="${H}" stroke="#1d6b25"/><path d="M9.5 4.5L6 8l3.5 3.5" fill="none" stroke="#fff" stroke-width="2"/>`,
	forward: `<circle cx="8" cy="8" r="6.5" fill="${H}" stroke="#1d6b25"/><path d="M6.5 4.5L10 8l-3.5 3.5" fill="none" stroke="#fff" stroke-width="2"/>`,
	home: `<path d="M8 2L1.5 8H3.5v6h3.5v-4h2v4h3.5V8H14.5z" fill="${z}" stroke="${B}"/>`,
	ddArrow: `<path d="M4 6h8l-4 4.5z" fill="${U}"/>`,
	pen: `<path d="M2 14l1-4 8-8 3 3-8 8z" fill="#fff" stroke="${U}"/><path d="M2 14l1-4 3 3z" fill="${V}"/>`,
	menu: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/>${q(4, 6, 8, 3, 2.5, U)}`,
	showPrev: "<path d=\"M10.5 3L5 8l5.5 5\" fill=\"none\" stroke=\"#fff\" stroke-width=\"2.4\"/>",
	showNext: "<path d=\"M5.5 3l5.5 5-5.5 5\" fill=\"none\" stroke=\"#fff\" stroke-width=\"2.4\"/>",
	showPen: "<path d=\"M2 14l1-4 8-8 3 3-8 8z\" fill=\"none\" stroke=\"#fff\" stroke-width=\"1.4\"/>",
	showMenu: "<rect x=\"2\" y=\"3\" width=\"12\" height=\"10\" fill=\"none\" stroke=\"#fff\" stroke-width=\"1.4\"/><path d=\"M5 10l3-3 3 3\" fill=\"none\" stroke=\"#fff\" stroke-width=\"1.4\"/>",
	autoshapes: `<rect x="1.5" y="4.5" width="7" height="7" fill="${z}" stroke="${B}"/><circle cx="10.5" cy="9.5" r="4" fill="${R}" stroke="${I}"/>`,
	draw: `<path d="M3 13l8-8 2 2-8 8H3z" fill="#fff" stroke="${U}"/>`,
	freeform: `<path d="M2 12l3-8 4 6 2-5 3 7" fill="none" stroke="${U}" stroke-width="1.3" stroke-linejoin="round"/>`,
	scribble: `<path d="M1.5 10c2-6 3-6 4-2s2 4 3 0 2-6 3-2 2 4 3 2" fill="none" stroke="${U}" stroke-width="1.3"/>`,
	curve: `<path d="M2 13C3 2 10 2 14 6" fill="none" stroke="${U}" stroke-width="1.3"/>`,
	doubleArrow: `<path d="M3 13L13 3" stroke="${U}" stroke-width="1.3"/><path d="M8.5 2.5h5v5zM7.5 13.5h-5v-5z" fill="${U}"/>`,
	elbow: `<path d="M2 13h6V3h6" fill="none" stroke="${U}" stroke-width="1.3"/>`,
	insertSlides: `<rect x="1.5" y="1.5" width="10" height="8" fill="#fff" stroke="#556"/><rect x="4.5" y="6.5" width="10" height="8" fill="${R}" stroke="#556"/><path d="M9.5 9v4M7.5 11h4" stroke="${H}" stroke-width="1.5"/>`,
	outlineTxt: `${q(2, 3, 12, 1, 0)}${q(5, 6, 9, 1, 0, W)}${q(5, 9, 9, 1, 0, W)}${q(2, 12, 12, 1, 0)}`,
	movie: `<rect x="1.5" y="3.5" width="9" height="9" fill="#556" stroke="${U}"/><path d="M10.5 6.5l4-2v7l-4-2z" fill="#556" stroke="${U}"/>`,
	sound: `<path d="M2 6h3l4-3.5v11L5 10H2z" fill="${R}" stroke="${I}"/><path d="M11 5c1.5 1.5 1.5 4.5 0 6M12.8 3.5c2.5 2.5 2.5 6.5 0 9" fill="none" stroke="${I}"/>`,
	exit: `<rect x="1.5" y="1.5" width="8" height="13" fill="#fff" stroke="#556"/><path d="M7 8h7.5M12 5.5L14.5 8 12 10.5" fill="none" stroke="${V}" stroke-width="1.5"/>`,
	webPage: "<circle cx=\"8\" cy=\"8\" r=\"6.5\" fill=\"#bfe3ff\" stroke=\"#2a5d9a\"/><path d=\"M1.5 8h13M8 1.5c-2.6 3-2.6 10 0 13M8 1.5c2.6 3 2.6 10 0 13\" fill=\"none\" stroke=\"#2a5d9a\"/>",
	ct_table: "",
	ct_chart: "",
	ct_clipart: "",
	ct_picture: "",
	ct_diagram: "",
	ct_media: ""
}, X = (e) => G(2, 1, 12, 14) + (e || ""), Z = (e, t, n, r, i) => q(e, t, n, r, i, "#7a8aa6");
Object.assign(Y, {
	strike: `${K(3, 12, "abc", 8, U, "normal")}<path d="M1.5 8.5h13" stroke="${V}" stroke-width="1.2"/>`,
	superscript: `${K(1, 14, "x", 11, U, "normal")}${K(9, 7, "2", 7, I)}`,
	subscript: `${K(1, 11, "x", 11, U, "normal")}${K(9, 15, "2", 7, I)}`,
	highlight: `<path d="M4 9.5l5.5-7 3 2.4-5.5 7H4z" fill="#fff" stroke="${U}"/><path d="M4 9.5h3l-1.5 2z" fill="${U}"/>`,
	paragraph: `<path d="M9.5 2v12M12 2v12M12.5 2.5H7.5a3 3 0 000 6h2" fill="none" stroke="${U}" stroke-width="1.4"/><path d="M7.5 2.5a3 3 0 000 6h2V2.5z" fill="${U}"/>`,
	showMarks: `<path d="M9.5 2v12M12 2v12M12.5 2.5H7.5a3 3 0 000 6h2" fill="none" stroke="${I}" stroke-width="1.4"/><path d="M7.5 2.5a3 3 0 000 6h2V2.5z" fill="${I}"/>`,
	docMap: `${G(1, 1, 14, 14)}<rect x="2" y="4" width="5" height="10" fill="${R}"/>${q(3, 6, 3, 3, 2.5, I)}${q(8, 5, 5, 4, 2.4, W)}`,
	columns: `${G(1, 1, 14, 14)}${q(3, 5, 4.5, 4, 2.4, "#556")}${q(9, 5, 4.5, 4, 2.4, "#556")}`,
	dropCap: `${K(1, 10, "A", 11, I)}${q(9, 3, 6, 2, 3, W)}${q(1, 13, 14, 1, 0, W)}${q(9, 9.5, 6, 1, 0, W)}`,
	headerFooter: `${G(2, 1, 12, 14)}<rect x="3.5" y="3" width="8" height="2" fill="${z}"/>${Z(4, 7, 7, 2, 2)}<rect x="3.5" y="12" width="8" height="1.6" fill="${z}"/>`,
	hfSwitch: `${G(2, 1, 12, 14)}<rect x="3.5" y="3" width="8" height="2" fill="${z}"/><path d="M7.5 6.5v5M5.5 9.5l2 2.2 2-2.2" fill="none" stroke="${I}" stroke-width="1.3"/><rect x="3.5" y="12" width="8" height="1.6" fill="${z}"/>`,
	linkPrev: `<rect x="1.5" y="5.5" width="7" height="5" rx="2.5" fill="none" stroke="${I}" stroke-width="1.5"/><rect x="7.5" y="5.5" width="7" height="5" rx="2.5" fill="none" stroke="${W}" stroke-width="1.5"/>`,
	pageNum: `${X(K(4.5, 12, "#", 9, I))}`,
	numPages: `${G(1, 1, 10, 12)}${G(5, 3, 10, 12)}${K(7.5, 13, "#", 8, I)}`,
	formatPageNum: `${X(K(3.5, 12, "#", 8, I))}<path d="M10 9l3.5-3.5 1.4 1.4L11.4 10.4l-1.8.4z" fill="${z}" stroke="${B}"/>`,
	time: `<circle cx="8" cy="8" r="6.5" fill="#fff" stroke="#556"/><path d="M8 4v4l3 2" fill="none" stroke="${U}" stroke-width="1.3"/>`,
	pageSetup: `${X()}<path d="M4.5 4.5h7v8h-7z" fill="none" stroke="${I}" stroke-dasharray="1.2 1"/>`,
	showDocText: `${X()}${Z(4, 6, 8, 4, 2)}<rect x="3" y="2.5" width="10" height="2" fill="${R}"/>`,
	footnote: `${X()}${Z(4, 4, 8, 3, 2)}<path d="M4 10.5h4" stroke="${U}"/>${K(4, 14.2, "1", 5, I)}${q(6.5, 13, 5, 1, 0, W)}`,
	trackChanges: `${X()}${q(4, 5, 8, 1, 0, W)}<path d="M4 8.5h8" stroke="${V}" stroke-width="1.3"/><path d="M4 11.5h6" stroke="${H}" stroke-width="1.3"/><path d="M10 14l4.5-4.5 1 1L11 15h-1z" fill="${z}" stroke="${B}"/>`,
	accept: `${X()}${Z(4, 5, 8, 3, 2)}<path d="M5 11l2.4 2.4 5.6-6" fill="none" stroke="${H}" stroke-width="2"/>`,
	reject: `${X()}${Z(4, 5, 8, 3, 2)}<path d="M5.5 8.5l6 6M11.5 8.5l-6 6" stroke="${V}" stroke-width="2"/>`,
	prevChange: `${X()}<path d="M5 9.5l3-3.5 3 3.5" fill="none" stroke="${I}" stroke-width="1.8"/>${q(4, 12, 8, 1, 0, V)}`,
	nextChange: `${X()}<path d="M5 6.5l3 3.5 3-3.5" fill="none" stroke="${I}" stroke-width="1.8"/>${q(4, 12, 8, 1, 0, V)}`,
	reviewingPane: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="2" y="9" width="12" height="5" fill="${R}"/>${q(3, 4, 10, 2, 2, W)}${q(3, 11, 9, 2, 1.6, I)}`,
	browseUp: `<path d="M3.5 7.5L8 3l4.5 4.5M3.5 12.5L8 8l4.5 4.5" fill="none" stroke="${U}" stroke-width="1.5"/>`,
	browseDown: `<path d="M3.5 3.5L8 8l4.5-4.5M3.5 8.5L8 13l4.5-4.5" fill="none" stroke="${U}" stroke-width="1.5"/>`,
	first: `<path d="M3.5 3v10" stroke="${I}" stroke-width="1.6"/><path d="M12.5 3L6 8l6.5 5z" fill="${I}"/>`,
	last: `<path d="M12.5 3v10" stroke="${I}" stroke-width="1.6"/><path d="M3.5 3L10 8l-6.5 5z" fill="${I}"/>`,
	printView: `${G(2, 1, 12, 14)}${Z(4, 4, 8, 5, 2)}`,
	webView: "<circle cx=\"8\" cy=\"8\" r=\"6.5\" fill=\"#bfe3ff\" stroke=\"#2a5d9a\"/><path d=\"M1.5 8h13M8 1.5c-2.6 3-2.6 10 0 13M8 1.5c2.6 3 2.6 10 0 13\" fill=\"none\" stroke=\"#2a5d9a\"/>",
	outlineView: `${q(2, 3, 12, 1, 0, U)}<rect x="1.5" y="2" width="1.5" height="1.5" fill="${I}"/>${q(5, 6.5, 9, 1, 0, W)}${q(5, 9.5, 9, 1, 0, W)}${q(2, 13, 12, 1, 0, U)}<rect x="1.5" y="12" width="1.5" height="1.5" fill="${I}"/>`,
	read: `<path d="M1.5 3.5c2-1 4.5-1 6.5.5v10c-2-1.5-4.5-1.5-6.5-.5zM14.5 3.5c-2-1-4.5-1-6.5.5v10c2-1.5 4.5-1.5 6.5-.5z" fill="#fff" stroke="${I}"/>${q(3, 6, 3.5, 3, 2, W)}${q(9.5, 6, 3.5, 3, 2, W)}`,
	thumbnails: `<rect x="1.5" y="1.5" width="5" height="6" fill="#fff" stroke="#556"/><rect x="1.5" y="8.5" width="5" height="6" fill="#fff" stroke="#556"/>${Z(9, 3, 6, 6, 2)}`,
	fullScreen: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><path d="M3.5 7V4.5H6M10 4.5h2.5V7M12.5 9v2.5H10M6 11.5H3.5V9" fill="none" stroke="${I}" stroke-width="1.3"/>`,
	stylesPane: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${K(2.5, 9, "A", 8, I)}${K(8, 9, "a", 8, V, "normal")}${q(3, 12, 10, 1, 0, W)}`,
	reveal: `${K(1, 11, "A", 11, U)}<circle cx="11" cy="9" r="3" fill="${R}" stroke="${U}"/><path d="M13 11.2l2 2.3" stroke="${U}" stroke-width="1.8"/>`,
	research: `<path d="M2 3c1.8-.8 3.8-.8 5.5.4V14c-1.7-1.2-3.7-1.2-5.5-.4z" fill="#fff" stroke="${I}"/><circle cx="11" cy="7" r="3" fill="${R}" stroke="${U}"/><path d="M13 9.2l2 2.5" stroke="${U}" stroke-width="1.8"/>`,
	wordCount: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/>${K(3, 11, "123", 7, I)}`,
	sortAsc: `${K(1, 7, "A", 6.5, I)}${K(1, 15, "Z", 6.5, I)}<path d="M12 2.5v11M9.5 11l2.5 2.6 2.5-2.6" fill="none" stroke="${U}" stroke-width="1.3"/>`,
	sortDesc: `${K(1, 7, "Z", 6.5, I)}${K(1, 15, "A", 6.5, I)}<path d="M12 2.5v11M9.5 11l2.5 2.6 2.5-2.6" fill="none" stroke="${U}" stroke-width="1.3"/>`,
	autoSum: `<path d="M12.5 3.5v-1h-9L8 8l-4.5 5.5h9v-1" fill="none" stroke="${U}" stroke-width="1.6"/>`,
	tableAutoFormat: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#3a5a8c"/><rect x="2" y="3" width="12" height="2.5" fill="#3a5a8c"/><rect x="2" y="8.3" width="12" height="2.5" fill="${R}"/><path d="M1.5 5.5h13M1.5 8.3h13M1.5 11h13M6 2.5v11M10 2.5v11" stroke="#3a5a8c"/>`,
	tableProps: `<rect x="1.5" y="2.5" width="11" height="10" fill="#fff" stroke="#3a5a8c"/><path d="M1.5 5.5h11M1.5 9h11M6 2.5v10" stroke="#3a5a8c"/><circle cx="12" cy="12" r="3" fill="${z}" stroke="${B}"/>`,
	deleteTable: `<rect x="1.5" y="2.5" width="11" height="10" fill="#fff" stroke="#3a5a8c"/><path d="M1.5 6h11M1.5 9.5h11M6 2.5v10" stroke="#3a5a8c"/><path d="M9.5 9.5l5 5M14.5 9.5l-5 5" stroke="${V}" stroke-width="1.8"/>`,
	textDir: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${K(3, 11, "A", 9, I)}<path d="M12 3.5v9M10 10.5l2 2.2 2-2.2" fill="none" stroke="${U}" stroke-width="1.2"/>`,
	eraser: "<path d=\"M2 11l6.5-7.5 5 4.3L9 13.5H5z\" fill=\"#f4b6c8\" stroke=\"#a03a5a\"/><path d=\"M5 13.5L2 11l3-3.4 5 4.3-1 1.6\" fill=\"#fff\" stroke=\"#a03a5a\"/>",
	demoteBody: `<path d="M2 3.5h5M2 7.5h5" stroke="${U}"/><path d="M9 5.5h5.5M12 3l2.5 2.5L12 8" fill="none" stroke="${H}" stroke-width="1.6"/>${q(2, 12, 12, 1, 0, W)}`,
	promoteH1: `<path d="M8 3h6M8 6.5h6" stroke="${U}"/><path d="M6.5 4.7H1.5M4 2.2L1.5 4.7 4 7.2" fill="none" stroke="${H}" stroke-width="1.6"/>${K(1, 15, "H1", 6.5, I)}`,
	updateTOC: `${X()}${Z(4, 4, 8, 4, 2)}<path d="M11.5 9.5a3 3 0 11-3-.2M8.5 7.5v2h2" fill="none" stroke="${H}" stroke-width="1.3"/>`,
	gotoTOC: `${X()}${q(4, 4, 8, 1, 0, I)}${Z(5, 7, 7, 3, 2)}<path d="M4 7l-1.5 1.5L4 10" fill="none" stroke="${V}"/>`,
	envelope: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M1.5 3.5L8 9l6.5-5.5" fill="none" stroke="#556"/><rect x="11" y="4.5" width="2.5" height="2.5" fill="${V}"/>`,
	mail: `<rect x="1.5" y="3.5" width="13" height="9" fill="#ffefb3" stroke="${B}"/><path d="M1.5 3.5L8 9l6.5-5.5" fill="none" stroke="${B}"/>`,
	labels: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="3" y="3" width="4.5" height="3" rx="1" fill="${R}" stroke="${I}"/><rect x="8.5" y="3" width="4.5" height="3" rx="1" fill="${R}" stroke="${I}"/><rect x="3" y="7.5" width="4.5" height="3" rx="1" fill="${R}" stroke="${I}"/><rect x="8.5" y="7.5" width="4.5" height="3" rx="1" fill="${R}" stroke="${I}"/>`,
	mailMerge: `${G(1, 1, 10, 12)}<rect x="6.5" y="7.5" width="8" height="6" fill="#ffefb3" stroke="${B}"/><path d="M6.5 7.5l4 3.2 4-3.2" fill="none" stroke="${B}"/>`,
	mmMain: `${X()}${Z(4, 5, 8, 4, 2)}<rect x="9" y="11" width="5" height="4" fill="${z}" stroke="${B}"/>`,
	mmRecipients: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><path d="M1.5 5.5h13M1.5 8.5h13M1.5 11h13M6 2.5v11" stroke="#99a"/><circle cx="3.6" cy="4" r=".9" fill="${I}"/>`,
	mmAddress: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/>${q(5, 7, 7, 3, 1.8, I)}`,
	mmGreeting: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/>${K(3, 11, "Dear", 5.5, I)}`,
	mmField: `<rect x="1.5" y="4.5" width="13" height="7" fill="${R}" stroke="${I}"/>${K(2.5, 10.2, "«»", 7, I, "normal")}`,
	mmView: `<rect x="1.5" y="4.5" width="13" height="7" fill="#fff" stroke="#556"/>${K(2.5, 10.4, "ABC", 6, I)}`,
	mmMergeNew: `${G(1, 1, 10, 12)}${G(5, 3, 10, 12)}<path d="M7 9h5M9.5 6.5v5" stroke="${H}" stroke-width="1.5"/>`,
	mmMergePrint: `<rect x="3.5" y="1.5" width="9" height="5" fill="#fff" stroke="#666"/><rect x="1.5" y="6.5" width="13" height="6" rx="1" fill="#b9c3cf" stroke="#555"/><rect x="3.5" y="10.5" width="9" height="4" fill="#ffefb3" stroke="${B}"/>`,
	templates: `${G(1, 1, 10, 12)}${G(5, 3, 10, 12)}<rect x="7" y="6" width="6" height="2" fill="${I}"/>${q(7, 10, 6, 2, 2, W)}`,
	sample: `${X()}${q(4, 4, 8, 1, 0, I)}${Z(4, 7, 8, 3, 2)}`,
	excel: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#1e7145\"/><path d=\"M1.5 5.5h13M1.5 9.5h13M5.5 1.5v13M10 1.5v13\" stroke=\"#7cb68f\"/><rect x=\"2\" y=\"2\" width=\"3.5\" height=\"3.5\" fill=\"#1e7145\"/>",
	drawing: `<rect x="1.5" y="6.5" width="7" height="7" fill="${R}" stroke="${I}"/><circle cx="10.5" cy="5.5" r="4" fill="${z}" stroke="${B}"/>`,
	permission: `<rect x="3.5" y="7.5" width="9" height="7" rx="1" fill="${z}" stroke="${B}"/><path d="M5.5 7.5V5a2.5 2.5 0 015 0v2.5" fill="none" stroke="#555" stroke-width="1.4"/>`,
	question: `<circle cx="8" cy="8" r="6.5" fill="#2a64c9" stroke="#163f86"/>${K(5.2, 12, "?", 10, "#fff")}`,
	info: `<circle cx="8" cy="8" r="6.5" fill="#2a64c9" stroke="#163f86"/>${K(6.5, 12.5, "i", 10, "#fff", "bold", "italic")}`,
	warn: `<path d="M8 1.5l7 12.5H1z" fill="${z}" stroke="${B}"/>${K(6.6, 12.5, "!", 9, U)}`,
	error: `<circle cx="8" cy="8" r="6.5" fill="${V}" stroke="#8a1b12"/><path d="M5.3 5.3l5.4 5.4M10.7 5.3l-5.4 5.4" stroke="#fff" stroke-width="1.8"/>`,
	firstLine: "<path d=\"M3 2h10L8 7z\" fill=\"#e8eef9\" stroke=\"#556\"/>",
	textWrap: `<path d="M1 2.5h14M1 5.5h4M1 8.5h4M1 11.5h4M1 14.5h14M11 5.5h4M11 8.5h4M11 11.5h4" stroke="#7a8aa6"/><rect x="6" y="4.5" width="4" height="8" fill="${z}" stroke="${B}"/>`,
	onePage: `${G(3, 1, 10, 14)}${Z(5, 5, 6, 5, 2)}`,
	multiPage: "<rect x=\"1.5\" y=\"1.5\" width=\"6\" height=\"6\" fill=\"#fff\" stroke=\"#5a6f8f\"/><rect x=\"8.5\" y=\"1.5\" width=\"6\" height=\"6\" fill=\"#fff\" stroke=\"#5a6f8f\"/><rect x=\"1.5\" y=\"8.5\" width=\"6\" height=\"6\" fill=\"#fff\" stroke=\"#5a6f8f\"/><rect x=\"8.5\" y=\"8.5\" width=\"6\" height=\"6\" fill=\"#fff\" stroke=\"#5a6f8f\"/>",
	shrink: `${G(1, 1, 10, 12)}<path d="M9 9.5l5 5M14 11.5v3h-3" fill="none" stroke="${I}" stroke-width="1.4"/><path d="M3 4.5h5M3 6.5h5M3 8.5h3" stroke="#7a8aa6"/>`
});
var Q = (e, t, n, r, i, a, o) => {
	let s = `<rect x="${e + .5}" y="${t + .5}" width="${n}" height="${r}" fill="#fff" stroke="${o || "#5a6f8f"}"/>`;
	for (let a = 1; a < i; a++) s += `<path d="M${e + .5} ${t + .5 + r * a / i}h${n}" stroke="#9fb0cc"/>`;
	for (let i = 1; i < a; i++) s += `<path d="M${e + .5 + n * i / a} ${t + .5}v${r}" stroke="#9fb0cc"/>`;
	return s;
};
Object.assign(Y, {
	mergeCenter: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/>${K(5.2, 11, "a", 8, U, "bold")}<path d="M1.5 8h2.5M12 8h2.5M3 6.5L4.5 8 3 9.5M13 6.5L11.5 8 13 9.5" fill="none" stroke="${I}"/>`,
	currency: `${K(3.5, 13, "$", 13, "#2a6a2a", "bold")}`,
	percent: `${K(1.5, 12.5, "%", 12, U, "bold")}`,
	comma: `${K(5.5, 10, ",", 16, U, "bold")}`,
	incDecimal: `${K(0, 7, ".0", 6.5, U, "bold")}${K(5, 15, ".00", 6.5, U, "bold")}<path d="M10 3.5h5M13 2l2 1.5-2 1.5" fill="none" stroke="${I}" stroke-width="1.2"/>`,
	decDecimal: `${K(0, 7, ".00", 6.5, U, "bold")}${K(7, 15, ".0", 6.5, U, "bold")}<path d="M1 12h5M4 10.5L6 12l-2 1.5" fill="none" stroke="${I}" stroke-width="1.2"/>`,
	fx: "<text x=\"1\" y=\"12.5\" font-size=\"13\" font-family=\"Times New Roman,Tinos,serif\" font-style=\"italic\" fill=\"#1a3f8a\">f</text><text x=\"6.5\" y=\"12.5\" font-size=\"10.5\" font-family=\"Times New Roman,Tinos,serif\" font-style=\"italic\" fill=\"#1a3f8a\">x</text>",
	filter: `<path d="M1.5 2.5h13l-5 6v5l-3 1.5v-6.5z" fill="${R}" stroke="${I}"/>`,
	filterOn: "<path d=\"M1.5 2.5h13l-5 6v5l-3 1.5v-6.5z\" fill=\"#ffd36b\" stroke=\"#a07c08\"/>",
	freeze: `${Q(1, 1, 13, 13, 4, 4)}<path d="M1.5 5.5h13M5.5 1.5v13" stroke="#000" stroke-width="1.6"/>`,
	split: `${Q(1, 1, 13, 13, 4, 4)}<path d="M1.5 8h13M8 1.5v13" stroke="#6a6a6a" stroke-width="2"/>`,
	insertRows: `${Q(1, 1, 13, 13, 3, 3)}<rect x="2" y="6" width="12" height="4" fill="#ffd36b" stroke="#a07c08"/>`,
	insertCols: `${Q(1, 1, 13, 13, 3, 3)}<rect x="6" y="2" width="4" height="12" fill="#ffd36b" stroke="#a07c08"/>`,
	insertCells: `${Q(1, 1, 13, 13, 3, 3)}<rect x="5.8" y="5.8" width="4.6" height="4.6" fill="#ffd36b" stroke="#a07c08"/>`,
	insertSheet: `<path d="M2.5 1.5h8l3 3v10h-11z" fill="#fff" stroke="#3a7a3a"/>${Q(4, 6, 8, 6, 2, 2, "#3a7a3a")}<path d="M12 0.5v4M10 2.5h4" stroke="#d33" stroke-width="1.4"/>`,
	deleteSheet: `<path d="M2.5 1.5h8l3 3v10h-11z" fill="#fff" stroke="#3a7a3a"/>${Q(4, 6, 8, 6, 2, 2, "#3a7a3a")}<path d="M9 9l5 5M14 9l-5 5" stroke="#d33" stroke-width="1.6"/>`,
	formatCells: `${Q(1, 1, 13, 13, 3, 3)}<rect x="5.8" y="5.8" width="4.6" height="4.6" fill="${L}"/>`,
	protect: "<rect x=\"3.5\" y=\"7.5\" width=\"9\" height=\"7\" rx=\"1\" fill=\"#e8c048\" stroke=\"#8a6a10\"/><path d=\"M5.5 7.5v-2a2.5 2.5 0 015 0v2\" fill=\"none\" stroke=\"#555\" stroke-width=\"1.5\"/>",
	tracePrec: `<circle cx="3.5" cy="4" r="2" fill="${L}"/><path d="M5 5.2l7 6" stroke="${I}" stroke-width="1.3"/><path d="M12.5 12.5l-3.4-.6 1.5-2.2z" fill="${I}"/>${Q(10, 10, 5, 5, 1, 1)}`,
	traceDep: `${Q(1, 1, 5, 5, 1, 1)}<path d="M5.5 5.5l6 6" stroke="${I}" stroke-width="1.3"/><circle cx="12.5" cy="12.5" r="2" fill="${L}"/><path d="M11.8 11.8l-3.2-.8 1-2.1z" fill="${I}"/>`,
	removeArrows: `<path d="M2 4l9 9" stroke="${I}" stroke-width="1.3"/><path d="M11.5 13.5l-3.2-.6 1.5-2.2z" fill="${I}"/><path d="M8 2l6 6M14 2L8 8" stroke="#d33" stroke-width="1.5"/>`,
	circleInvalid: "<rect x=\"4\" y=\"5.5\" width=\"8\" height=\"5\" fill=\"#fff\" stroke=\"#889\"/><ellipse cx=\"8\" cy=\"8\" rx=\"7\" ry=\"4.5\" fill=\"none\" stroke=\"#e00\" stroke-width=\"1.3\"/>",
	clearCircles: `<ellipse cx="7" cy="8" rx="6" ry="4" fill="none" stroke="#e00" stroke-width="1.2"/><path d="M10 10l5 5M15 10l-5 5" stroke="${I}" stroke-width="1.6"/>`,
	traceError: `<circle cx="8" cy="8" r="6" fill="#ffe1df" stroke="#d33"/>${K(6.3, 12, "!", 10, "#d33", "bold")}`,
	evaluate: `${K(.5, 11, "(fx)", 7, "#1a3f8a", "bold")}<path d="M3 13.5h10" stroke="${I}"/>`,
	watch: "<circle cx=\"8\" cy=\"8\" r=\"6\" fill=\"#fff\" stroke=\"#555\"/><path d=\"M8 8V4M8 8h3\" stroke=\"#000\" stroke-width=\"1.3\"/><circle cx=\"8\" cy=\"8\" r=\".9\" fill=\"#000\"/>",
	textToCols: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#5a6f8f"/><path d="M8 2.5v11" stroke="${I}" stroke-dasharray="1.5 1"/>${K(2.5, 10, "ab", 6.5, U, "normal")}${K(9.5, 10, "cd", 6.5, U, "normal")}`,
	subtotal: `${Q(1, 1, 13, 13, 4, 2)}${K(7.6, 14, "Σ", 6.5, "#d33", "bold")}`,
	validation: `${Q(1, 3, 10, 9, 2, 1)}<path d="M9 9.5l2 2.5 4-6" fill="none" stroke="${H}" stroke-width="1.8"/>`,
	goalSeek: "<circle cx=\"8\" cy=\"8\" r=\"6\" fill=\"#fff\" stroke=\"#d33\"/><circle cx=\"8\" cy=\"8\" r=\"3.5\" fill=\"#fff\" stroke=\"#d33\"/><circle cx=\"8\" cy=\"8\" r=\"1.3\" fill=\"#d33\"/>",
	chartWizard: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#888\"/><rect x=\"3\" y=\"8\" width=\"2.6\" height=\"6\" fill=\"#9999ff\" stroke=\"#336\"/><rect x=\"6.6\" y=\"4\" width=\"2.6\" height=\"10\" fill=\"#993366\" stroke=\"#336\"/><rect x=\"10.2\" y=\"6\" width=\"2.6\" height=\"8\" fill=\"#ffffcc\" stroke=\"#336\"/><path d=\"M12 0.8l.8 1.6 1.7.2-1.2 1.2.3 1.7-1.6-.8-1.6.8.3-1.7-1.2-1.2 1.7-.2z\" fill=\"#f5c842\" stroke=\"#9a7a12\" stroke-width=\".5\"/>",
	calcNow: "<rect x=\"2.5\" y=\"1.5\" width=\"11\" height=\"13\" rx=\"1\" fill=\"#dfe6f1\" stroke=\"#5a6f8f\"/><rect x=\"4\" y=\"3\" width=\"8\" height=\"3\" fill=\"#fff\" stroke=\"#5a6f8f\"/><path d=\"M4.5 8.5h2M8.5 8.5h3M4.5 11h2M8.5 11h3\" stroke=\"#555\" stroke-width=\"1.4\"/>",
	nameBox: `<rect x="1.5" y="4.5" width="13" height="7" fill="#fff" stroke="#5a6f8f"/>${K(3, 10.5, "A1", 6, U, "bold")}`,
	autoFilter: `<path d="M1.5 2.5h13l-5 6v5l-3 1.5v-6.5z" fill="${R}" stroke="${I}"/>`,
	sortDlg: `${K(.5, 7, "A", 6.5, I)}${K(.5, 15, "Z", 6.5, I)}<rect x="8" y="2" width="7" height="12" fill="#fff" stroke="#5a6f8f"/><path d="M9 5h5M9 8h5M9 11h5" stroke="#9fb0cc"/>`,
	pivot: `${Q(1, 1, 13, 13, 3, 3)}<rect x="1.5" y="1.5" width="13" height="4" fill="${R}"/><rect x="1.5" y="1.5" width="4" height="13" fill="${R}"/>`,
	dataForm: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#ECE9D8\" stroke=\"#5a6f8f\"/><rect x=\"6\" y=\"3.5\" width=\"7\" height=\"2.5\" fill=\"#fff\" stroke=\"#7f9db9\"/><rect x=\"6\" y=\"7\" width=\"7\" height=\"2.5\" fill=\"#fff\" stroke=\"#7f9db9\"/><rect x=\"6\" y=\"10.5\" width=\"7\" height=\"2.5\" fill=\"#fff\" stroke=\"#7f9db9\"/><path d=\"M3 4.8h2M3 8.3h2M3 11.8h2\" stroke=\"#555\"/>",
	pageBreak: `${G(2, 0, 12, 7)}${G(2, 9, 12, 7)}<path d="M0.5 8h15" stroke="${I}" stroke-dasharray="2 1"/>`,
	pageBreakView: `${G(1, 1, 14, 14)}<path d="M1.5 8h13M8 1.5v13" stroke="${I}" stroke-width="1.5" stroke-dasharray="3 1.5"/>`,
	normalGrid: `${Q(1, 1, 13, 13, 4, 3)}`,
	showFormulas: `${Q(1, 1, 13, 13, 2, 2)}${K(2.2, 7, "=", 6, I, "bold")}`,
	tabColor: "<path d=\"M1.5 4.5h9l3 4-3 4h-9z\" fill=\"#fff\" stroke=\"#555\"/><rect x=\"1\" y=\"13\" width=\"14\" height=\"2.5\" fill=\"var(--icon-swatch,#3a6ad6)\"/>",
	bordersBottomDouble: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 12.5h14M1 14.5h14" stroke="${U}"/>`,
	bordersThickBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 14h14" stroke="${U}" stroke-width="2"/>`,
	bordersTopBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 1.5h14M1 14.5h14" stroke="${U}"/>`,
	bordersTopThickBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 1.5h14" stroke="${U}"/><path d="M1 14h14" stroke="${U}" stroke-width="2"/>`,
	bordersTopDoubleBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 1.5h14M1 12.5h14M1 14.5h14" stroke="${U}"/>`,
	bordersThickBox: `<rect x="2" y="2" width="12" height="12" fill="#fff" stroke="${U}" stroke-width="2"/>`,
	drawBorder: `<path d="M3 13l8-8 2 2-8 8H3z" fill="#fff" stroke="${U}"/><rect x="1.5" y="1.5" width="6" height="6" fill="none" stroke="${U}"/>`,
	sheetIcon: `<path d="M2.5 1.5h8l3 3v10h-11z" fill="#fff" stroke="#3a7a3a"/>${Q(4, 5, 8, 8, 3, 2, "#3a7a3a")}`,
	rowHeight: `${Q(3, 1, 11, 13, 3, 1)}<path d="M1.5 3v10M0.5 4.5L1.5 3l1 1.5M0.5 11.5l1 1.5 1-1.5" fill="none" stroke="${I}"/>`,
	colWidth: `${Q(1, 3, 13, 11, 1, 3)}<path d="M3 1.5h10M4.5 0.5L3 1.5l1.5 1M11.5 0.5l1.5 1-1.5 1" fill="none" stroke="${I}"/>`,
	hyperlinkCell: `<path d="M6 10l4-4" stroke="${I}" stroke-width="1.6"/><path d="M7 5l1.5-1.5a2.5 2.5 0 013.5 3.5L10.5 8.5M9 11l-1.5 1.5a2.5 2.5 0 01-3.5-3.5L5.5 7.5" fill="none" stroke="#555" stroke-width="1.4"/>`,
	wrapText: `${q(2, 3, 12, 1, 0)}<path d="M2 7.5h9a2 2 0 010 4H8" fill="none" stroke="${U}"/><path d="M9 10l-1.5 1.5L9 13" fill="none" stroke="${U}"/>${q(2, 13, 5, 1, 0)}`,
	orientation: `${K(2, 14, "ab", 7, U, "normal")}<path d="M6 12L13 3" stroke="${I}" stroke-width="1.3"/><path d="M13.5 2.3l-.3 3-2.4-1.6z" fill="${I}"/>`
}), Object.assign(Y, {
	bookmark: `${X()}<path d="M8.5 1.5v6.5l1.6-1.5 1.6 1.5V1.5z" fill="${L}" stroke="${I}" stroke-linejoin="round"/>`,
	crossRef: `${X()}${Z(4, 4.5, 7, 2, 2.5)}${J("M4.5 11.5h6M8.5 9.5l2 2-2 2")}`,
	field: `<rect x="1.5" y="4.5" width="13" height="7" fill="#e4e4e4" stroke="${W}"/>${K(3.4, 10.4, "{ }", 6.5, U)}`,
	object: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><rect x="4.5" y="5.5" width="7" height="5" fill="${R}" stroke="${I}"/><path d="M4.5 10.5l2.5-3 1.5 1.5 1-1 2 2.5" fill="none" stroke="${H}"/>`,
	insertFile: `${G(4, 1, 11, 14)}${Z(6, 5, 6, 3, 2.5)}${J("M0.8 10h5M4 8l2 2-2 2")}`,
	themes: `<rect x="1.5" y="1.5" width="13" height="13" rx="1.5" fill="#fff" stroke="#556"/><rect x="3" y="3" width="4.5" height="4.5" fill="${L}"/><rect x="8.5" y="3" width="4.5" height="4.5" fill="${H}"/><rect x="3" y="8.5" width="4.5" height="4.5" fill="${z}"/><rect x="8.5" y="8.5" width="4.5" height="4.5" fill="${V}"/>`,
	watermark: `${X()}<path d="M4.5 12l7-8" stroke="#b9c7df" stroke-width="2.4" stroke-linecap="round"/>`,
	hyphenation: `${K(.8, 11, "ab", 7, U, "normal")}<path d="M9.5 8.5h2.5" stroke="${I}" stroke-width="1.6"/>${K(12.4, 11, "c", 7, U, "normal")}`,
	tabStops: `<rect x="1.5" y="4.5" width="13" height="7" fill="#fff" stroke="#556"/><path d="M4 6v3.5h2.5M10 6v3.5h2.5" fill="none" stroke="${U}" stroke-width="1.2"/>`,
	toc: `${X()}<path d="M4 4.5h4M4 7.5h5M5 10.5h4" stroke="${U}"/><path d="M9 4.5h2.5M10 7.5h1.5M9.5 10.5h2" stroke="${W}" stroke-dasharray="0.7 0.8"/>`,
	endnote: `${X()}${Z(4, 4, 8, 3, 2)}<path d="M4 10.5h4" stroke="${U}"/>${K(4, 14.2, "i", 5, I)}${q(6.5, 13, 5, 1, 0, W)}`,
	caption: `<rect x="2.5" y="1.5" width="11" height="8" fill="${R}" stroke="${I}"/><path d="M4 8l2.5-3 2 2 1.5-1.5 2 2.5" fill="none" stroke="${H}"/><path d="M3 12.5h10M3 14.5h6" stroke="${U}"/>`,
	thesaurus: `<path d="M2.5 1.5h9.5v11H4a1.5 1.5 0 0 0-1.5 1.5z" fill="${R}" stroke="${I}"/><path d="M2.5 14a1.5 1.5 0 0 1 1.5-1.5h8v2H4a1.5 1.5 0 0 1-1.5-.5" fill="#fff" stroke="${I}"/>${K(5, 9.5, "A", 6.5, I)}`,
	language: `<circle cx="8" cy="8" r="6.2" fill="${R}" stroke="${I}"/><path d="M1.8 8h12.4M8 1.8c-2.6 3.2-2.6 9.2 0 12.4M8 1.8c2.6 3.2 2.6 9.2 0 12.4M3 4.8h10M3 11.2h10" fill="none" stroke="${I}" stroke-width=".8"/>`,
	compare: `${G(1, 1, 9, 11)}${G(6, 4, 9, 11)}${Z(8, 8, 4.5, 3, 2)}`,
	newWindow: `<rect x="1.5" y="2.5" width="11" height="9" fill="#fff" stroke="#556"/><path d="M1.5 4h11" stroke="${L}" stroke-width="2"/><circle cx="12" cy="12" r="3.3" fill="${H}"/><path d="M12 10v4M10 12h4" stroke="#fff" stroke-width="1.3"/>`,
	arrangeAll: `<rect x="1.5" y="1.5" width="13" height="6" fill="#fff" stroke="#556"/><path d="M1.5 2.8h13" stroke="${L}" stroke-width="1.6"/><rect x="1.5" y="8.5" width="13" height="6" fill="#fff" stroke="#556"/><path d="M1.5 9.8h13" stroke="${L}" stroke-width="1.6"/>`,
	macros: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><path d="M6 5.2v5.6L11 8z" fill="${H}" stroke="#1f6f28" stroke-linejoin="round"/>`,
	headingRows: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><rect x="2" y="3" width="12" height="3" fill="${L}"/><path d="M1.5 9.5h13M6 6v7.5M10 6v7.5" stroke="#556" stroke-width=".8"/>`,
	selectTable: `<rect x="2.5" y="3.5" width="11" height="9" fill="#fff" stroke="#556"/><path d="M2.5 6.5h11M2.5 9.5h11M6.5 3.5v9M10 3.5v9" stroke="#556" stroke-width=".7"/><rect x="0.5" y="1.5" width="15" height="13" fill="none" stroke="${I}" stroke-dasharray="1.5 1"/>`,
	splitTable: `<rect x="1.5" y="1.5" width="13" height="5" fill="#fff" stroke="#556"/><rect x="1.5" y="9.5" width="13" height="5" fill="#fff" stroke="#556"/><path d="M6 1.5v5M10 1.5v5M6 9.5v5M10 9.5v5" stroke="#556" stroke-width=".7"/><path d="M0.5 8h15" stroke="${V}" stroke-dasharray="1.5 1"/>`,
	autofit: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M6 3.5v9M10 3.5v9" stroke="#556" stroke-width=".7"/>${J("M3 8h10M4.5 6.5L3 8l1.5 1.5M11.5 6.5L13 8l-1.5 1.5")}`,
	condFormat: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><path d="M1.5 5.5h13M1.5 10h13M6 1.5v13" stroke="#556" stroke-width=".7"/><rect x="7" y="2.5" width="6.5" height="2.2" fill="${H}"/><rect x="7" y="6.8" width="3.5" height="2.2" fill="${z}"/><rect x="7" y="11.2" width="5" height="2.2" fill="${V}"/>`,
	tableToText: `<rect x="1.5" y="1.5" width="6" height="6" fill="#fff" stroke="#556"/><path d="M4.5 1.5v6M1.5 4.5h6" stroke="#556" stroke-width=".7"/>${J("M8.5 4.5h3M10.5 3l1.5 1.5-1.5 1.5")}${q(3, 10.5, 11, 3, 2)}`
}), Y.ct_table = Y.table, Y.ct_chart = Y.chart, Y.ct_clipart = Y.clipart, Y.ct_picture = Y.picture, Y.ct_diagram = Y.diagram, Y.ct_media = Y.movie, Y.resetPicture = `${Y.picture}<path d="M11.5 1.5a3.5 3.5 0 103.5 3.5" fill="none" stroke="${V}" stroke-width="1.3"/>`;
var wt = {
	raw: Y,
	get(e, t) {
		let n = Y[e];
		if (n == null) return "";
		let r = t || 16;
		return `<svg class="ico" width="${r}" height="${r}" viewBox="0 0 16 16" aria-hidden="true" focusable="false">${n}</svg>`;
	},
	app(e) {
		let t = e || 16;
		return `<svg class="appico" width="${t}" height="${t}" viewBox="0 0 16 16" aria-hidden="true">${G(2, 1, 12, 14)}${q(4.5, 5, 7, 4, 2, L)}</svg>`;
	},
	add(e) {
		Object.assign(Y, e);
	},
	kit: {
		page: G,
		txt: K,
		lines: q,
		arrow: J,
		pg: X,
		tl: Z,
		cellGrid: Q,
		B: I,
		B2: L,
		LB: R,
		Y: z,
		YD: B,
		R: V,
		G: H,
		K: U,
		GR: W
	}
}, Tt = wt, $ = (e, t) => wt.get(e, t), Et = "vibeoffice.look";
function Dt() {
	try {
		let e = localStorage.getItem(Et);
		if (e === "paper" || e === "paper2016") return e;
	} catch {}
	return "classic";
}
function Ot(e) {
	try {
		localStorage.setItem(Et, e);
	} catch {}
}
function kt(e) {
	let t = m(e || Dt()), n = m(t.value === "paper2016" ? "ribbon" : "bars");
	return S(t, (e) => {
		n.value = e === "paper2016" ? "ribbon" : "bars", Ot(e);
	}), {
		look: t,
		layout: n
	};
}
// src/ui/files.ts
function At(e, t = !1) {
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
function jt(e, t) {
	let n = URL.createObjectURL(e), r = document.createElement("a");
	r.href = n, r.download = t, document.body.appendChild(r), r.click(), r.remove(), setTimeout(() => URL.revokeObjectURL(n), 1e4);
}
// src/ui/VoMenu.vue?vue&type=script&setup=true&lang.ts
var Mt = {
	key: 0,
	class: "m-sep"
}, Nt = {
	key: 1,
	class: "m-head"
}, Pt = ["onMouseenter", "onClick"], Ft = ["innerHTML"], It = { class: "m-lbl" }, Lt = { class: "m-key" }, Rt = { class: "m-sub" }, zt = /* @__PURE__ */ s({
	__name: "VoMenu",
	props: {
		items: {},
		x: {},
		y: {},
		overDlg: { type: Boolean }
	},
	emits: ["close"],
	setup(o, { emit: s }) {
		let g = o, y = s, b = m(null), x = m(-1), S = m(-1), C = m({
			x: 0,
			y: 0
		}), w = m({
			x: g.x,
			y: g.y
		}), T = (e) => !e.disabled && !e.sep && !e.head;
		function E(e) {
			let t = g.items[e];
			t && T(t) && (t.sub?.length ? D(e) : (y("close"), t.run?.()));
		}
		function D(e) {
			let t = g.items[e];
			if (!t?.sub?.length || t.disabled) {
				S.value = -1;
				return;
			}
			let n = b.value?.children[e];
			if (!n) return;
			let r = n.getBoundingClientRect();
			S.value = e, C.value = {
				x: r.right - 2,
				y: r.top - 3
			};
		}
		function te(e) {
			x.value = e;
			let t = g.items[e];
			t?.sub?.length && !t.disabled ? D(e) : S.value = -1;
		}
		function ne(e) {
			let t = g.items.length;
			if (e.key === "Escape") y("close"), e.stopPropagation();
			else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
				let n = e.key === "ArrowDown" ? 1 : -1, r = x.value;
				for (let e = 0; e < t && (r = (r + n + t) % t, !T(g.items[r])); e++);
				x.value = r, S.value = -1, e.preventDefault();
			} else e.key === "Enter" || e.key === " " ? (E(x.value), e.preventDefault()) : e.key === "ArrowRight" ? (g.items[x.value]?.sub?.length && D(x.value), e.preventDefault()) : e.key === "ArrowLeft" && (y("close"), e.preventDefault());
		}
		function O(e) {
			b.value && !b.value.contains(e.target) && y("close");
		}
		f(async () => {
			await c();
			let e = b.value.getBoundingClientRect(), t = g.x, n = g.y;
			t + e.width > innerWidth - 4 && (t = Math.max(4, innerWidth - 4 - e.width)), n + e.height > innerHeight - 4 && (n = Math.max(4, g.y - e.height)), w.value = {
				x: t,
				y: n
			}, b.value.focus(), document.addEventListener("mousedown", O, !0);
		}), d(() => document.removeEventListener("mousedown", O, !0));
		let re = (e) => e.checked ? e.radio ? "●" : "✓" : "", ie = t(() => (e) => e ? $(e) : "");
		return (t, s) => {
			let c = _("VoMenu", !0);
			return p(), i("div", {
				ref_key: "el",
				ref: b,
				class: l(["menu", { "over-dlg": o.overDlg }]),
				tabindex: "-1",
				role: "menu",
				style: u({
					left: w.value.x + "px",
					top: w.value.y + "px"
				}),
				onKeydown: ne
			}, [(p(!0), i(e, null, h(o.items, (t, n) => (p(), i(e, { key: n }, [t.sep ? (p(), i("div", Mt)) : t.head ? (p(), i("div", Nt, v(t.head), 1)) : (p(), i("div", {
				key: 2,
				class: l(["m-item", {
					act: x.value === n,
					dis: t.disabled,
					bold: t.bold
				}]),
				role: "menuitem",
				onMouseenter: (e) => te(n),
				onClick: ee((e) => E(n), ["stop"])
			}, [
				a("span", { class: l(["m-ico", { on: t.checked && !t.icon }]) }, [t.icon ? (p(), i("span", {
					key: 0,
					innerHTML: ie.value(t.icon)
				}, null, 8, Ft)) : t.checked ? (p(), i("span", {
					key: 1,
					class: l(["m-check", { "m-radio": t.radio }])
				}, v(re(t)), 3)) : r("", !0)], 2),
				a("span", It, v(t.label), 1),
				a("span", Lt, v(t.key || ""), 1),
				a("span", Rt, v(t.sub?.length ? "▶" : ""), 1)
			], 42, Pt))], 64))), 128)), S.value >= 0 && o.items[S.value]?.sub ? (p(), n(c, {
				key: 0,
				items: o.items[S.value].sub,
				x: C.value.x,
				y: C.value.y,
				"over-dlg": o.overDlg,
				onClose: s[0] ||= (e) => S.value = -1
			}, null, 8, [
				"items",
				"x",
				"y",
				"over-dlg"
			])) : r("", !0)], 38);
		};
	}
}), Bt = [
	"onClick",
	"onMouseenter",
	"onKeydown"
], Vt = /* @__PURE__ */ s({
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
			onKeydown: T((e) => u(t, e), ["enter"])
		}, v(e.label), 43, Bt))), 128)), o.value >= 0 ? (p(), n(zt, {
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
}), Ht = { class: "toolbar" }, Ut = {
	key: 0,
	class: "tb-grip"
}, Wt = {
	key: 0,
	class: "tb-sep"
}, Gt = [
	"value",
	"disabled",
	"readonly",
	"onFocus",
	"onChange"
], Kt = ["onClick"], qt = {
	key: 0,
	class: "tb-split"
}, Jt = ["title", "onClick"], Yt = ["innerHTML"], Xt = {
	key: 1,
	class: "tb-lbl"
}, Zt = ["onClick"], Qt = ["title", "onClick"], $t = ["innerHTML"], en = {
	key: 1,
	class: "tb-lbl"
}, tn = /* @__PURE__ */ s({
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
			o.value = null, t.label != null && e.onChange?.(t.label);
		}
		function y(e, t) {
			if (e.disabled || !e.items?.length) return;
			let n = t.currentTarget.closest(".combo").getBoundingClientRect();
			c.value = e.items.map((t) => ({
				...t,
				run: t.run ?? (() => _(e, t))
			})), s.value = {
				x: n.left,
				y: n.bottom
			}, o.value = e.id;
		}
		function b(e) {
			e.key === "Enter" && !e.isComposing && (e.preventDefault(), e.target.blur());
		}
		let x = (e) => e ? $(e) : "";
		return (m, _) => (p(), i("div", Ht, [
			t.grip === !1 ? r("", !0) : (p(), i("span", Ut)),
			(p(!0), i(e, null, h(t.items, (t, n) => (p(), i(e, { key: n }, [t.kind === "sep" ? (p(), i("span", Wt)) : t.kind === "combo" ? (p(), i("div", {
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
				onBlur: _[0] ||= (e) => d.value = null,
				onKeydown: b,
				onChange: (e) => t.onChange?.(e.target.value)
			}, null, 40, Gt), a("button", {
				class: "combo-btn",
				tabindex: "-1",
				onClick: (e) => y(t, e)
			}, [..._[2] ||= [a("span", { class: "dd-arrow" }, null, -1)]], 8, Kt)], 6)) : (p(), i(e, { key: 2 }, [t.menu?.length ? (p(), i("span", qt, [a("button", {
				class: l(["tb-btn", {
					on: t.on,
					dis: t.disabled,
					"with-label": t.label
				}]),
				title: t.tip || t.label,
				onClick: (e) => g(t)
			}, [t.icon ? (p(), i("span", {
				key: 0,
				innerHTML: x(t.icon)
			}, null, 8, Yt)) : r("", !0), t.label ? (p(), i("span", Xt, v(t.label), 1)) : r("", !0)], 10, Jt), a("button", {
				class: "tb-dd",
				tabindex: "-1",
				onClick: (e) => f(t, e)
			}, [..._[3] ||= [a("span", { class: "dd-arrow" }, null, -1)]], 8, Zt)])) : (p(), i("button", {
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
				innerHTML: x(t.icon)
			}, null, 8, $t)) : r("", !0), t.label ? (p(), i("span", en, v(t.label), 1)) : r("", !0)], 10, Qt))], 64))], 64))), 128)),
			o.value ? (p(), n(zt, {
				key: 1,
				items: c.value,
				x: s.value.x,
				y: s.value.y,
				onClose: _[1] ||= (e) => o.value = null
			}, null, 8, [
				"items",
				"x",
				"y"
			])) : r("", !0)
		]));
	}
}), nn = { class: "statusbar" }, rn = ["title", "onClick"], an = /* @__PURE__ */ s({
	__name: "VoStatusBar",
	props: { cells: {} },
	setup(t) {
		return (n, r) => (p(), i("div", nn, [(p(!0), i(e, null, h(t.cells, (e, t) => (p(), i("div", {
			key: t,
			class: l(["sb-cell", {
				grow: e.grow,
				flag: e.flag,
				on: e.on,
				act: e.act
			}]),
			title: e.tip,
			onClick: (t) => e.run?.()
		}, v(e.text), 11, rn))), 128)), g(n.$slots, "default")]));
	}
}), on = ["aria-label"], sn = { class: "dlg-ttl" }, cn = { class: "dlg-body" }, ln = {
	key: 0,
	class: "dlg-foot"
}, un = /* @__PURE__ */ s({
	__name: "VoDialog",
	props: {
		title: {},
		width: { default: 0 },
		modeless: {
			type: Boolean,
			default: !1
		},
		primary: {},
		anchor: {}
	},
	emits: ["close", "ok"],
	setup(e, { emit: t }) {
		let n = e, o = t, s = m(null), c = m(null), h = null;
		function _(e) {
			let t = s.value.getBoundingClientRect();
			h = {
				dx: e.clientX - t.left,
				dy: e.clientY - t.top
			}, c.value = {
				x: t.left,
				y: t.top
			}, window.addEventListener("mousemove", y), window.addEventListener("mouseup", b), e.preventDefault();
		}
		function y(e) {
			h && (c.value = {
				x: Math.max(0, Math.min(innerWidth - 60, e.clientX - h.dx)),
				y: Math.max(0, Math.min(innerHeight - 30, e.clientY - h.dy))
			});
		}
		function b() {
			h = null, window.removeEventListener("mousemove", y), window.removeEventListener("mouseup", b);
		}
		function x(e) {
			e.key === "Escape" && (o("close"), e.stopPropagation());
		}
		function S() {
			if (!n.anchor || !s.value || h) return;
			let { left: e, top: t, bottom: r } = n.anchor, { width: i, height: a } = s.value.getBoundingClientRect(), o = r + 4;
			c.value = {
				x: Math.max(4, Math.min(e, innerWidth - i - 4)),
				y: Math.max(4, o + a <= innerHeight - 4 ? o : t - a - 4)
			};
		}
		return f(() => {
			S(), document.addEventListener("keydown", x, !0), (s.value?.querySelector(".dlg-body input, .dlg-body select, .dlg-body textarea, .dlg-body button"))?.focus();
		}), d(() => {
			document.removeEventListener("keydown", x, !0), b();
		}), (t, n) => (p(), i("div", { class: l(["dlg-overlay", { modeless: e.modeless }]) }, [a("div", {
			ref_key: "dlg",
			ref: s,
			class: "dlg",
			role: "dialog",
			"aria-label": e.title,
			style: u({
				width: e.width ? e.width + "px" : void 0,
				left: c.value ? c.value.x + "px" : "50%",
				top: c.value ? c.value.y + "px" : "50%",
				transform: c.value ? "none" : "translate(-50%, -50%)"
			})
		}, [
			a("div", {
				class: "dlg-title",
				onMousedown: _
			}, [a("span", sn, v(e.title), 1), a("button", {
				class: "dlg-x",
				"aria-label": "Close",
				onClick: n[0] ||= (e) => o("close")
			}, "✕")], 32),
			a("div", cn, [g(t.$slots, "default")]),
			t.$slots.foot ? (p(), i("div", ln, [g(t.$slots, "foot")])) : r("", !0)
		], 12, on)], 2));
	}
}), dn = { class: "taskpane" }, fn = { class: "tp-head" }, pn = { class: "tp-title" }, mn = ["innerHTML"], hn = { class: "tp-body" }, gn = /* @__PURE__ */ s({
	__name: "VoTaskPane",
	props: { title: {} },
	emits: ["close"],
	setup(e, { emit: t }) {
		let n = t, r = $("close", 10);
		return (t, o) => (p(), i("div", dn, [a("div", fn, [a("div", pn, [a("span", null, v(e.title), 1)]), a("button", {
			class: "tp-nav",
			"aria-label": "Close",
			onClick: o[0] ||= (e) => n("close")
		}, [a("span", { innerHTML: y(r) }, null, 8, mn)])]), a("div", hn, [g(t.$slots, "default")])]));
	}
}), _n = {
	class: "toast",
	role: "status"
}, vn = /* @__PURE__ */ s({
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
		}), d(() => clearTimeout(a)), (t, n) => (p(), i("div", _n, [o(v(e.message), 1), g(t.$slots, "default")]));
	}
}), yn = { class: "busy" }, bn = { class: "busy-box" }, xn = /* @__PURE__ */ s({
	__name: "VoBusy",
	props: { label: {} },
	setup(e) {
		return (t, n) => (p(), i("div", yn, [a("div", bn, [n[0] ||= a("span", { class: "busy-spin" }, null, -1), a("span", null, v(e.label || "Working…"), 1)])]));
	}
}), Sn = { class: "rb-bar" }, Cn = { class: "rb-tabs" }, wn = ["onClick"], Tn = { class: "rb-panelwrap" }, En = { class: "rb-groups" }, Dn = {
	key: 0,
	class: "tb-sep"
}, On = {
	key: 1,
	class: "tb-split rb-large"
}, kn = ["title", "onClick"], An = ["innerHTML"], jn = {
	key: 1,
	class: "tb-lbl"
}, Mn = ["onClick"], Nn = ["title", "onClick"], Pn = ["innerHTML"], Fn = {
	key: 1,
	class: "tb-lbl"
}, In = {
	key: 2,
	class: "dd-arrow"
}, Ln = { class: "rb-label" }, Rn = ["onClick"], zn = /* @__PURE__ */ s({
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
		}), x = m(!1), S = t(() => u.tabs.find((e) => e.id === f.value) || u.tabs[0]);
		function C(e) {
			e === "file" ? d("file") : (f.value = e, d("update:modelValue", e), g.value && (_.value = !0));
		}
		function w(e) {
			e.disabled || e.run?.();
		}
		function T(e, t) {
			if (!e.menu?.length || e.disabled) return;
			let n = t.currentTarget.getBoundingClientRect();
			y.value = e.menu, b.value = {
				x: n.left,
				y: n.bottom
			}, x.value = !0, t.stopPropagation();
		}
		let ee = (e) => e ? $(e, 24) : "", E = (e) => e.kind === "button";
		return (t, c) => (p(), i("div", { class: l(["ribbon", {
			collapsed: g.value,
			peek: _.value
		}]) }, [
			a("div", Sn, [a("div", Cn, [a("button", {
				class: "rb-tab file",
				onClick: c[0] ||= (e) => C("file")
			}, "File"), (p(!0), i(e, null, h(s.tabs, (e) => (p(), i("button", {
				key: e.id,
				class: l(["rb-tab", {
					on: f.value === e.id,
					ctx: e.ctx
				}]),
				onClick: (t) => C(e.id)
			}, v(e.label), 11, wn))), 128))]), a("button", {
				class: "rb-pin",
				title: "Collapse the ribbon",
				onClick: c[1] ||= (e) => {
					g.value = !g.value, _.value = !1;
				}
			}, "▴")]),
			a("div", Tn, [S.value ? (p(), i("div", {
				key: 0,
				class: "rb-panel",
				onMouseleave: c[2] ||= (e) => _.value = !1
			}, [a("div", En, [(p(!0), i(e, null, h(S.value.groups, (t) => (p(), i("div", {
				key: t.label,
				class: "rb-group"
			}, [a("div", { class: l(["rb-body", { "rb-col": t.rows }]) }, [(p(!0), i(e, null, h(t.items, (t, n) => (p(), i(e, { key: n }, [t.kind === "sep" ? (p(), i("span", Dn)) : E(t) && t.menu?.length ? (p(), i("span", On, [a("button", {
				class: l(["tb-btn", {
					on: t.on,
					dis: t.disabled
				}]),
				title: t.tip || t.label,
				onClick: (e) => w(t)
			}, [t.icon ? (p(), i("span", {
				key: 0,
				innerHTML: ee(t.icon)
			}, null, 8, An)) : r("", !0), t.label ? (p(), i("span", jn, v(t.label), 1)) : r("", !0)], 10, kn), a("button", {
				class: "tb-dd",
				onClick: (e) => T(t, e)
			}, [...c[4] ||= [a("span", { class: "dd-arrow" }, null, -1)]], 8, Mn)])) : E(t) ? (p(), i("button", {
				key: 2,
				class: l(["tb-btn rb-large", {
					on: t.on,
					dis: t.disabled,
					"tb-drop": t.menu
				}]),
				title: t.tip || t.label,
				onClick: (e) => t.menu?.length ? T(t, e) : w(t)
			}, [
				t.icon ? (p(), i("span", {
					key: 0,
					innerHTML: ee(t.icon)
				}, null, 8, Pn)) : r("", !0),
				t.label ? (p(), i("span", Fn, v(t.label), 1)) : r("", !0),
				t.menu?.length ? (p(), i("span", In)) : r("", !0)
			], 10, Nn)) : r("", !0)], 64))), 128))], 2), a("div", Ln, [o(v(t.label) + " ", 1), t.launch ? (p(), i("button", {
				key: 0,
				class: "rb-launch",
				onClick: (e) => t.launch()
			}, "⌄", 8, Rn)) : r("", !0)])]))), 128))])], 32)) : r("", !0)]),
			x.value ? (p(), n(zt, {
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
}), Bn = { class: "tabs-head" }, Vn = ["onClick"], Hn = { class: "tabs-body" }, Un = { class: "field wide" }, Wn = { class: "field wide" }, Gn = { class: "field wide" }, Kn = { class: "field wide" }, qn = { class: "field wide" }, Jn = { class: "field wide" }, Yn = { class: "field wide" }, Xn = ["placeholder"], Zn = { class: "field wide" }, Qn = { class: "field wide" }, $n = { class: "field wide" }, er = { class: "field wide" }, tr = { class: "ck" }, nr = { class: "field wide" }, rr = {
	key: 0,
	class: "field wide"
}, ir = {
	key: 3,
	class: "field wide"
}, ar = { class: "field wide" }, or = { class: "field wide" }, sr = ["disabled"], cr = /* @__PURE__ */ s({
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
		]), y = t(() => {
			let e = g.value;
			switch (f.value) {
				case "webdav": return !!e.url;
				case "s3": return !!(e.endpoint && e.bucket && e.key && e.accessKeyId && e.secretAccessKey);
				case "presigned": return !!e.url && (u.mode === "open" || !!e.putUrl);
				case "http": return !!e.url;
				case "post": return !!e.postUrl;
			}
		});
		function S() {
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
		return (t, c) => (p(), n(un, {
			title: s.mode === "open" ? "Open from Online Location" : "Save to Online Location",
			width: 460,
			onClose: c[18] ||= (e) => d("close")
		}, {
			foot: C(() => [a("button", {
				class: "btn primary",
				disabled: !y.value,
				onClick: S
			}, v(s.mode === "open" ? "Open" : "Save"), 9, sr), a("button", {
				class: "btn",
				onClick: c[17] ||= (e) => d("close")
			}, "Cancel")]),
			default: C(() => [a("div", Bn, [(p(!0), i(e, null, h(_.value, ([e, t]) => (p(), i("button", {
				key: e,
				class: l(["tab", { on: f.value === e }]),
				onClick: (t) => f.value = e
			}, v(t), 11, Vn))), 128))]), a("div", Hn, [f.value === "webdav" ? (p(), i(e, { key: 0 }, [
				a("div", Un, [c[19] ||= a("label", null, "URL", -1), w(a("input", {
					"onUpdate:modelValue": c[0] ||= (e) => g.value.url = e,
					type: "text",
					placeholder: "https://dav.example.com/files/report.docx",
					style: { flex: "1" }
				}, null, 512), [[x, g.value.url]])]),
				a("div", Wn, [c[20] ||= a("label", null, "Username", -1), w(a("input", {
					"onUpdate:modelValue": c[1] ||= (e) => g.value.username = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[x, g.value.username]])]),
				a("div", Gn, [c[21] ||= a("label", null, "Password", -1), w(a("input", {
					"onUpdate:modelValue": c[2] ||= (e) => g.value.password = e,
					type: "password",
					style: { flex: "1" }
				}, null, 512), [[x, g.value.password]])]),
				a("div", Kn, [c[22] ||= a("label", null, "Bearer token", -1), w(a("input", {
					"onUpdate:modelValue": c[3] ||= (e) => g.value.token = e,
					type: "text",
					placeholder: "(instead of username/password)",
					style: { flex: "1" }
				}, null, 512), [[x, g.value.token]])])
			], 64)) : f.value === "s3" ? (p(), i(e, { key: 1 }, [
				a("div", qn, [c[23] ||= a("label", null, "Endpoint", -1), w(a("input", {
					"onUpdate:modelValue": c[4] ||= (e) => g.value.endpoint = e,
					type: "text",
					placeholder: "https://s3.amazonaws.com",
					style: { flex: "1" }
				}, null, 512), [[x, g.value.endpoint]])]),
				a("div", Jn, [c[24] ||= a("label", null, "Bucket", -1), w(a("input", {
					"onUpdate:modelValue": c[5] ||= (e) => g.value.bucket = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[x, g.value.bucket]])]),
				a("div", Yn, [c[25] ||= a("label", null, "Object key", -1), w(a("input", {
					"onUpdate:modelValue": c[6] ||= (e) => g.value.key = e,
					type: "text",
					placeholder: s.fileName || "documents/report.docx",
					style: { flex: "1" }
				}, null, 8, Xn), [[x, g.value.key]])]),
				a("div", Zn, [c[26] ||= a("label", null, "Region", -1), w(a("input", {
					"onUpdate:modelValue": c[7] ||= (e) => g.value.region = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[x, g.value.region]])]),
				a("div", Qn, [c[27] ||= a("label", null, "Access key ID", -1), w(a("input", {
					"onUpdate:modelValue": c[8] ||= (e) => g.value.accessKeyId = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[x, g.value.accessKeyId]])]),
				a("div", $n, [c[28] ||= a("label", null, "Secret key", -1), w(a("input", {
					"onUpdate:modelValue": c[9] ||= (e) => g.value.secretAccessKey = e,
					type: "password",
					style: { flex: "1" }
				}, null, 512), [[x, g.value.secretAccessKey]])]),
				a("div", er, [c[29] ||= a("label", null, "Session token", -1), w(a("input", {
					"onUpdate:modelValue": c[10] ||= (e) => g.value.sessionToken = e,
					type: "text",
					placeholder: "(optional)",
					style: { flex: "1" }
				}, null, 512), [[x, g.value.sessionToken]])]),
				a("label", tr, [w(a("input", {
					"onUpdate:modelValue": c[11] ||= (e) => g.value.forcePathStyle = e,
					type: "checkbox"
				}, null, 512), [[b, g.value.forcePathStyle]]), c[30] ||= o(" Path-style addressing (MinIO)", -1)])
			], 64)) : f.value === "presigned" ? (p(), i(e, { key: 2 }, [a("div", nr, [c[31] ||= a("label", null, "GET URL", -1), w(a("input", {
				"onUpdate:modelValue": c[12] ||= (e) => g.value.url = e,
				type: "text",
				style: { flex: "1" }
			}, null, 512), [[x, g.value.url]])]), s.mode === "save" ? (p(), i("div", rr, [c[32] ||= a("label", null, "PUT URL", -1), w(a("input", {
				"onUpdate:modelValue": c[13] ||= (e) => g.value.putUrl = e,
				type: "text",
				style: { flex: "1" }
			}, null, 512), [[x, g.value.putUrl]])])) : r("", !0)], 64)) : f.value === "http" ? (p(), i("div", ir, [c[33] ||= a("label", null, "URL", -1), w(a("input", {
				"onUpdate:modelValue": c[14] ||= (e) => g.value.url = e,
				type: "text",
				placeholder: "https://example.com/report.docx",
				style: { flex: "1" }
			}, null, 512), [[x, g.value.url]])])) : (p(), i(e, { key: 4 }, [a("div", ar, [c[34] ||= a("label", null, "POST URL", -1), w(a("input", {
				"onUpdate:modelValue": c[15] ||= (e) => g.value.postUrl = e,
				type: "text",
				placeholder: "https://example.com/upload",
				style: { flex: "1" }
			}, null, 512), [[x, g.value.postUrl]])]), a("div", or, [c[35] ||= a("label", null, "Form field", -1), w(a("input", {
				"onUpdate:modelValue": c[16] ||= (e) => g.value.field = e,
				type: "text",
				style: { flex: "1" }
			}, null, 512), [[x, g.value.field]])])], 64)), c[36] ||= a("p", { class: "tp-note" }, "The server must allow this page's origin (CORS). Credentials stay in this page; nothing is sent anywhere else.", -1)])]),
			_: 1
		}, 8, ["title"]));
	}
});
export { N as NS, P as OnlineError, Xe as Package, xn as VoBusy, un as VoDialog, zt as VoMenu, Vt as VoMenuBar, cr as VoOnlineDialog, zn as VoRibbon, an as VoStatusBar, gn as VoTaskPane, vn as VoToast, tn as VoToolbar, tt as authHeaders, Ze as contentTypeForExt, jt as downloadBlob, A as esc, Me as escText, vt as fetchOnline, We as formats, Dt as getLook, $ as icon, Tt as icons, bt as listOnline, ht as listS3, at as listWebDav, Ue as mkEl, et as nameFromUrl, Qe as newPackage, M as parseXml, At as pickFile, Je as resolveTarget, yt as saveOnline, He as serializeXml, St as setCatalog, Ot as setLook, Ct as t, Ne as unx, kt as useLook, Ge as uuid, Oe as xml, $e as xmlPart, te as zip };
