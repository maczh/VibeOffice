import { Fragment as e, computed as t, createBlock as n, createCommentVNode as r, createElementBlock as i, createElementVNode as a, createTextVNode as o, defineComponent as s, nextTick as c, normalizeClass as l, normalizeStyle as u, onBeforeUnmount as d, onMounted as f, openBlock as p, ref as m, renderList as h, renderSlot as g, resolveComponent as _, toDisplayString as v, vModelCheckbox as y, vModelText as b, watch as x, withCtx as S, withDirectives as C, withKeys as ee, withModifiers as te } from "vue";
// ../voffice-shared/src/core/zip.ts
var ne = new TextEncoder(), re = new TextDecoder("utf-8"), ie = (() => {
	let e = /* @__PURE__ */ new Uint32Array(256);
	for (let t = 0; t < 256; t++) {
		let n = t;
		for (let e = 0; e < 8; e++) n = n & 1 ? 3988292384 ^ n >>> 1 : n >>> 1;
		e[t] = n >>> 0;
	}
	return e;
})();
function ae(e) {
	let t = 4294967295;
	for (let n = 0; n < e.length; n++) t = ie[(t ^ e[n]) & 255] ^ t >>> 8;
	return (t ^ 4294967295) >>> 0;
}
var oe = [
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
], se = [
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
], ce = [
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
], le = [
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
], ue = [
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
function de(e, t) {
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
var fe = null, pe = null;
function me() {
	if (fe) return;
	let e = /* @__PURE__ */ new Uint8Array(288);
	for (let t = 0; t < 144; t++) e[t] = 8;
	for (let t = 144; t < 256; t++) e[t] = 9;
	for (let t = 256; t < 280; t++) e[t] = 7;
	for (let t = 280; t < 288; t++) e[t] = 8;
	fe = de(e, 288), pe = de((/* @__PURE__ */ new Uint8Array(30)).fill(5), 30);
}
function he(e, t) {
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
				let e = oe[n] + c(se[n]), r = l(t), i = ce[r] + c(le[r]);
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
		} else if (t === 1) me(), u(fe, pe);
		else if (t === 2) {
			let e = c(5) + 257, t = c(5) + 1, n = c(4) + 4, r = /* @__PURE__ */ new Uint8Array(19);
			for (let e = 0; e < n; e++) r[ue[e]] = c(3);
			let i = de(r, 19), a = new Uint8Array(e + t), o = 0;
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
			u(de(a.subarray(0, e), e), de(a.subarray(e), t));
		} else throw Error("inflate: bad block type");
	} while (!d);
	return a.slice(0, o);
}
async function ge(e, t) {
	let n = new Response(new Blob([e]).stream().pipeThrough(t));
	return new Uint8Array(await n.arrayBuffer());
}
async function _e(e, t) {
	if (typeof DecompressionStream == "function") try {
		return await ge(e, new DecompressionStream("deflate-raw"));
	} catch {}
	return he(e, t);
}
async function ve(e) {
	if (typeof CompressionStream == "function") try {
		return await ge(e, new CompressionStream("deflate-raw"));
	} catch {}
	return null;
}
function ye(e, t, n, r, i, a, o, s, c) {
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
			else if (r === 8) d = await _e(u, a);
			else throw Error("Unsupported compression method " + r + " in " + n);
			return l = d, d;
		},
		async text() {
			return re.decode(await this.bytes());
		}
	};
}
var be = (e, t) => t & 2048 ? re.decode(e) : Array.from(e, (e) => String.fromCharCode(e)).join("");
function xe(e, t) {
	if (t.name.endsWith("/")) return;
	e.set(t.name, t);
	let n = t.name.replace(/\\/g, "/");
	n !== t.name && !e.has(n) && e.set(n, t);
}
function Se(e, t) {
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
		let n = t.getUint16(o + 8, !0), r = t.getUint16(o + 10, !0), i = t.getUint32(o + 16, !0), s = t.getUint32(o + 20, !0), c = t.getUint32(o + 24, !0), l = t.getUint16(o + 28, !0), u = t.getUint16(o + 30, !0), d = t.getUint16(o + 32, !0), f = t.getUint32(o + 42, !0), p = be(e.subarray(o + 46, o + 46 + l), n), m = o + 46 + l, h = Math.min(e.length, m + u);
		for (; m + 4 <= h;) {
			let e = t.getUint16(m, !0), n = t.getUint16(m + 2, !0);
			if (e === 1) {
				let e = m + 4;
				c === 4294967295 && (c = Number(t.getBigUint64(e, !0)), e += 8), s === 4294967295 && (s = Number(t.getBigUint64(e, !0)), e += 8), f === 4294967295 && (f = Number(t.getBigUint64(e, !0)));
			}
			m += 4 + n;
		}
		o += 46 + l + u + d, xe(a, ye(e, t, p, r, s, c, f, void 0, i));
	}
	return a.size ? a : null;
}
function Ce(e, t) {
	let n = /* @__PURE__ */ new Map(), r = 0;
	for (; r + 30 <= e.length;) {
		if (t.getUint32(r, !0) !== 67324752) {
			let t = r + 1;
			for (; t + 4 <= e.length && (e[t] !== 80 || e[t + 1] !== 75 || e[t + 2] !== 3 || e[t + 3] !== 4);) t++;
			if (t + 30 > e.length) break;
			r = t;
			continue;
		}
		let i = t.getUint16(r + 6, !0), a = t.getUint16(r + 8, !0), o = t.getUint32(r + 18, !0), s = t.getUint32(r + 22, !0), c = t.getUint16(r + 26, !0), l = t.getUint16(r + 28, !0), u = be(e.subarray(r + 30, r + 30 + c), i), d = r + 30 + c + l, f = d + o;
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
		xe(n, ye(e, t, u, a, o, s, r, d)), r = Math.max(f, r + 30);
	}
	return n;
}
async function we(e) {
	let t = e instanceof Uint8Array ? e : new Uint8Array(e), n = new DataView(t.buffer, t.byteOffset, t.byteLength);
	if (t.length < 22) throw Error("This file is not a valid Office Open XML (ZIP) package.");
	if (n.getUint32(0, !0) !== 67324752 && n.getUint32(0, !0) === 3759263696) {
		let e = new TextDecoder("utf-16le").decode(t.subarray(0, Math.min(t.length, 1 << 20))), n = /EncryptedPackage/.test(e), r = /* @__PURE__ */ Error(n ? "This file is password-protected." : "This is a binary Office 97–2003 file, not an Office Open XML package.");
		throw r.code = "ole", r.encrypted = n, r.bytes = t, r;
	}
	let r = null;
	try {
		r = Se(t, n);
	} catch {
		r = null;
	}
	if (!r) {
		try {
			r = Ce(t, n);
		} catch {
			r = null;
		}
		if (!r || !r.size) throw Error(n.getUint32(0, !0) === 67324752 ? "This file is damaged and could not be repaired." : "This file is not a valid Office Open XML (ZIP) package.");
		r.repaired = !0;
	}
	return r;
}
function Te(e) {
	return {
		time: e.getHours() << 11 | e.getMinutes() << 5 | Math.floor(e.getSeconds() / 2),
		date: e.getFullYear() - 1980 << 9 | e.getMonth() + 1 << 5 | e.getDate()
	};
}
async function Ee(e, t) {
	let n = [], r = [], i = 0, { time: a, date: o } = Te(/* @__PURE__ */ new Date());
	for (let t of e) {
		let e = ne.encode(t.name), s = typeof t.data == "string" ? ne.encode(t.data) : t.data, c = ae(s), l = null;
		!t.store && s.length > 64 && (l = await ve(s));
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
var De = {
	lt: "<",
	gt: ">",
	amp: "&",
	quot: "\"",
	apos: "'"
};
function Oe(e) {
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
		return De[t] == null ? e : De[t];
	});
}
var w = (e) => (e = String(e).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"), /[\t\n\r]/.test(e) ? e.replace(/\t/g, "&#9;").replace(/\n/g, "&#10;").replace(/\r/g, "&#13;") : e), ke = /* @__PURE__ */ RegExp("[\\x00-\\x08\\x0B\\x0C\\x0E-\\x1F\\uFFFE\\uFFFF]", "g"), Ae = /* @__PURE__ */ RegExp("[\\x00-\\x08\\x0B-\\x1F\\uFFFE\\uFFFF]", "g"), je = (e, t) => String(e).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/_x([0-9A-Fa-f]{4})_/g, "_x005F_x$1_").replace(t ? ke : Ae, (e) => "_x" + e.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0") + "_"), Me = class {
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
}, Ne = class e {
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
		this.children = [], this.childNodes = [new Me(String(e), this)];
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
		if (this.attrs && (n.attrs = { ...this.attrs }), t) for (let e of this.childNodes) n.appendChild(e.nodeType === 3 ? new Me(e.data, n) : e.cloneNode(!0));
		return n;
	}
}, Pe = /([^\s=\/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
function Fe(e, t) {
	Pe.lastIndex = 0;
	let n;
	for (; n = Pe.exec(e);) {
		let e = t.attrs ??= Object.create(null), r = n[2] === void 0 ? n[3] : n[2];
		e[n[1]] = r.indexOf("&") < 0 ? r : Oe(r);
	}
}
var Ie = /* @__PURE__ */ new Set([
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
	let n = !!t?.keepWhitespace, r = !!t?.strict, i = new Ne("#document", null), a = i, o = 0, s = e.length, c = (e) => {
		a !== i && (n || !/^\s*$/.test(e) || Ie.has(a.localName)) && a.childNodes.push(new Me(Oe(e), a));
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
				a !== i && a.childNodes.push(new Me(r, a)), o = n < 0 ? s : n + 3;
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
			let c = e.slice(t + 1, i), l = e.charCodeAt(n - 1) === 47, u = new Ne(c, a), d = l ? n - 1 : n;
			i < d && Fe(e.slice(i, d), u), a.childNodes.push(u), a.children.push(u), l || (a = u), o = n + 1;
		}
	}
	let l = i.children[0];
	if (!l) throw Error("XML parse error: no root element");
	if (r && (a !== i || i.children.length !== 1)) throw Error("XML parse error: incomplete document");
	return l;
}
function Le(e) {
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
		let o = "<" + i.nodeName + Object.entries(a).map(([e, t]) => " " + e + "=\"" + w(t) + "\"").join("");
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
}), Re = Object.freeze(Object.fromEntries([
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
}))), ze = "[Content_Types].xml", Be = (e) => {
	let t = e.lastIndexOf("/");
	return (t < 0 ? "" : e.slice(0, t + 1)) + "_rels/" + (t < 0 ? e : e.slice(t + 1)) + ".rels";
};
function Ve(e, t) {
	if (t.startsWith("/")) return t.slice(1);
	let n = ((e.includes("/") ? e.slice(0, e.lastIndexOf("/") + 1) : "") + t).split("/"), r = [];
	for (let e of n) e !== "." && e !== "" && (e === ".." ? r.pop() : r.push(e));
	return r.join("/");
}
var He = (e) => e.replace(D.strictRel + "/", D.rel + "/"), Ue = class e {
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
		let n = await we(t), r = new e();
		r.repaired = !!n.repaired;
		for (let [e, t] of n) r.parts.set(e, await t.bytes());
		let i = r.parts.get(ze);
		if (!i) throw Error("This package has no [Content_Types].xml part.");
		let a = T(Le(i));
		for (let e of a.children) e.localName === "Default" ? r.defaults.set(e.getAttribute("Extension") || "", e.getAttribute("ContentType") || "") : e.localName === "Override" && r.overrides.set((e.getAttribute("PartName") || "").replace(/^\//, ""), e.getAttribute("ContentType") || "");
		let o = r.relsOf("").find((e) => He(e.type) === D.rel + "/officeDocument");
		return o && (r.main = Ve("", o.target)), r;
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
			t = Le(n), this.textCache.set(e, t);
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
		let r = this.parts.get(Be(e));
		if (r) {
			let e = T(Le(r));
			for (let t of e.children) t.localName === "Relationship" && n.push({
				id: t.getAttribute("Id") || "",
				type: He(t.getAttribute("Type") || ""),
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
		return this.relsOf(e).filter((e) => e.type === t && e.mode !== "External").map((t) => Ve(e, t.target));
	}
	setPart(e, t) {
		this.parts.set(e, typeof t == "string" ? new TextEncoder().encode(t) : t), this.edited.add(e), this.textCache.delete(e), this.xmlCache.delete(e);
	}
	addPart(e, t, n) {
		if (this.setPart(e, t), n) this.overrides.set(e, n), this.ctDirty = !0;
		else {
			let t = e.includes(".") ? e.slice(e.lastIndexOf(".") + 1) : "";
			t && !this.defaults.has(t) && (this.defaults.set(t, We(t)), this.ctDirty = !0);
		}
	}
	removePart(e) {
		this.parts.delete(e), this.edited.delete(e), this.textCache.delete(e), this.xmlCache.delete(e), this.overrides.delete(e) && (this.ctDirty = !0);
		let t = Be(e);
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
		return Object.values(Re).find((e) => e.contentType === t)?.ext || e;
	}
	writeContentTypes() {
		if (!this.ctDirty) return;
		let e = ["<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>", "<Types xmlns=\"" + D.ct + "\">"];
		for (let [t, n] of [...this.defaults].sort()) e.push(`<Default Extension="${w(t)}" ContentType="${w(n)}"/>`);
		for (let [t, n] of [...this.overrides].sort()) e.push(`<Override PartName="/${w(t)}" ContentType="${w(n)}"/>`);
		e.push("</Types>"), this.parts.set(ze, new TextEncoder().encode(e.join("")));
	}
	writeRels() {
		for (let e of this.relsDirty) {
			let t = this.relsCache.get(e) || [], n = e, r = ["<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>", "<Relationships xmlns=\"" + D.pkg + "\">"];
			for (let e of t) r.push(`<Relationship Id="${w(e.id)}" Type="${w(e.type)}" Target="${w(e.target)}"${e.mode ? ` TargetMode="${w(e.mode)}"` : ""}/>`);
			r.push("</Relationships>");
			let i = Be(n);
			this.parts.set(i, new TextEncoder().encode(r.join(""))), this.overrides.has(i) || (this.defaults.set("rels", "application/vnd.openxmlformats-package.relationships+xml"), this.ctDirty = !0);
		}
	}
	async save(e) {
		return this.writeRels(), this.writeContentTypes(), Ee([...this.parts].map(([e, t]) => ({
			name: e,
			data: t
		})), e || "application/zip");
	}
};
function We(e) {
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
function Ge(e, t, n, r = {}) {
	let i = new Ue();
	i.main = e, i.defaults.set("rels", "application/vnd.openxmlformats-package.relationships+xml"), i.defaults.set("xml", "application/xml");
	for (let [e, t] of Object.entries(r)) i.defaults.set(e, t);
	return i.overrides.set(e, n.contentType), i.setPart(e, t), i.addRel("", D.rel + "/officeDocument", e), i;
}
// ../voffice-shared/src/online/types.ts
var O = class extends Error {
	status;
	constructor(e, t) {
		super(e), this.status = t;
	}
};
function Ke(e) {
	try {
		let t = new URL(e).pathname.split("/").filter(Boolean).pop() || "document";
		return decodeURIComponent(t);
	} catch {
		return "document";
	}
}
function qe(e) {
	let t = {};
	return e.token ? t.Authorization = "Bearer " + e.token : e.username != null && (t.Authorization = "Basic " + btoa(unescape(encodeURIComponent(`${e.username}:${e.password ?? ""}`)))), t;
}
// ../voffice-shared/src/online/webdav.ts
async function Je(e) {
	let t = await fetch(e.url, { headers: qe(e) });
	if (!t.ok) throw new O(`WebDAV GET failed: ${t.status} ${t.statusText}`, t.status);
	return {
		blob: await t.blob(),
		name: Ke(e.url)
	};
}
async function Ye(e, t) {
	let n = await fetch(e.url, {
		method: "PUT",
		headers: {
			...qe(e),
			"Content-Type": t.type || "application/octet-stream"
		},
		body: t
	});
	if (!n.ok) throw new O(`WebDAV PUT failed: ${n.status} ${n.statusText}`, n.status);
}
// ../voffice-shared/src/online/s3.ts
var Xe = new TextEncoder(), Ze = (e) => Array.from(new Uint8Array(e), (e) => e.toString(16).padStart(2, "0")).join(""), Qe = async (e) => Ze(await crypto.subtle.digest("SHA-256", typeof e == "string" ? Xe.encode(e) : e)), $e = async (e, t) => {
	let n = await crypto.subtle.importKey("raw", e, {
		name: "HMAC",
		hash: "SHA-256"
	}, !1, ["sign"]);
	return crypto.subtle.sign("HMAC", n, Xe.encode(t));
}, et = (e, t = !1) => encodeURIComponent(e).replace(/[!'()*]/g, (e) => "%" + e.charCodeAt(0).toString(16).toUpperCase()).replace(/%2F/g, t ? "/" : "%2F");
function tt(e) {
	let t = new URL(e.endpoint), n = e.key.replace(/^\/+/, "");
	return e.forcePathStyle ? t.pathname = "/" + e.bucket + "/" + n : (t.hostname = e.bucket + "." + t.hostname, t.pathname = "/" + n), t;
}
async function nt(e, t, n, r, i = {}) {
	let a = e.region || "us-east-1", o = (/* @__PURE__ */ new Date()).toISOString().replace(/[:-]|\.\d{3}/g, ""), s = o.slice(0, 8);
	for (let [e, n] of Object.entries(i)) t.searchParams.set(e, n);
	let c = await Qe(r ?? ""), l = {
		host: t.host,
		"x-amz-content-sha256": c,
		"x-amz-date": o
	};
	e.sessionToken && (l["x-amz-security-token"] = e.sessionToken);
	let u = Object.keys(l).sort().join(";"), d = Object.keys(l).sort().map((e) => `${e}:${l[e].trim()}\n`).join(""), f = [...t.searchParams.entries()].sort(([e], [t]) => e < t ? -1 : +(e > t)).map(([e, t]) => `${et(e)}=${et(t)}`).join("&"), p = [
		n,
		et(t.pathname, !0),
		f,
		d,
		u,
		c
	].join("\n"), m = `${s}/${a}/s3/aws4_request`, h = [
		"AWS4-HMAC-SHA256",
		o,
		m,
		await Qe(p)
	].join("\n"), g = Ze(await $e(await $e(await $e(await $e(await $e(Xe.encode("AWS4" + e.secretAccessKey), s), a), "s3"), "aws4_request"), h)), _ = `AWS4-HMAC-SHA256 Credential=${e.accessKeyId}/${m}, SignedHeaders=${u}, Signature=${g}`, v = {
		...l,
		Authorization: _
	};
	return delete v.host, fetch(t.toString(), {
		method: n,
		headers: v,
		body: r
	});
}
async function rt(e) {
	let t = await nt(e, tt(e), "GET", null);
	if (!t.ok) throw new O(`S3 GET failed: ${t.status} ${t.statusText}`, t.status);
	return {
		blob: await t.blob(),
		name: Ke(tt(e).toString())
	};
}
async function it(e, t) {
	let n = new Uint8Array(await t.arrayBuffer()), r = await nt(e, tt(e), "PUT", n);
	if (!r.ok) throw new O(`S3 PUT failed: ${r.status} ${r.statusText}`, r.status);
}
// ../voffice-shared/src/online/http.ts
async function at(e) {
	let t = await fetch(e.url, { headers: e.headers });
	if (!t.ok) throw new O(`Download failed: ${t.status} ${t.statusText}`, t.status);
	let n = t.headers.get("Content-Disposition") || "", r = /filename\*?=(?:UTF-8''|")?([^";]+)/i.exec(n);
	return {
		blob: await t.blob(),
		name: r ? decodeURIComponent(r[1].replace(/"$/, "")) : Ke(e.url)
	};
}
async function ot(e, t, n) {
	let r = new FormData();
	for (let [t, n] of Object.entries(e.fields || {})) r.append(t, n);
	r.append(e.field || "file", t, n);
	let i = await fetch(e.url, {
		method: "POST",
		headers: e.headers,
		body: r
	});
	if (!i.ok) throw new O(`Upload failed: ${i.status} ${i.statusText}`, i.status);
}
// ../voffice-shared/src/online/index.ts
async function st(e) {
	switch (e.kind) {
		case "webdav": return Je(e);
		case "s3": return rt(e);
		case "presigned": {
			let t = await fetch(e.url);
			if (!t.ok) throw new O(`Download failed: ${t.status} ${t.statusText}`, t.status);
			return {
				blob: await t.blob(),
				name: new URL(e.url).pathname.split("/").filter(Boolean).pop() || "document"
			};
		}
		case "http": return at(e);
	}
}
async function ct(e, t, n) {
	switch (e.kind) {
		case "webdav": return Ye(e, t);
		case "s3": return it(e, t);
		case "presigned": {
			if (!e.putUrl) throw new O("This presigned source has no PUT url; it is read-only.");
			let n = await fetch(e.putUrl, {
				method: "PUT",
				headers: { "Content-Type": t.type || "application/octet-stream" },
				body: t
			});
			if (!n.ok) throw new O(`Upload failed: ${n.status} ${n.statusText}`, n.status);
			return;
		}
		case "post": return ot(e, t, n);
	}
}
// ../voffice-shared/src/ui/icons.ts
var k = "#1d4f9e", A = "#3a74d6", j = "#cfe0fb", M = "#f5c842", N = "#9a7a12", P = "#d33a2c", F = "#2f9a3a", I = "#333", L = "#6b6b6b", R = (e, t, n, r, i) => `<path d="M${e + .5} ${t + .5}h${n - 3}l3 3v${r - 3}h-${n}z" fill="${i || "#fff"}" stroke="#5a6f8f"/><path d="M${e + n - 2.5} ${t + .5}v3h3" fill="#dfe8f5" stroke="#5a6f8f"/>`, z = (e, t, n, r, i, a, o) => `<text x="${e}" y="${t}" font-size="${r}" font-family="Arial,Helvetica,sans-serif" font-weight="${a || "bold"}" ${o ? `font-style="${o}"` : ""} fill="${i || I}">${n}</text>`, B = (e, t, n, r, i, a) => Array.from({ length: r }, (r, o) => `<path d="M${e} ${t + o * i + .5}h${typeof n == "function" ? n(o) : n}" stroke="${a || I}"/>`).join(""), V = (e, t) => `<path d="${e}" fill="none" stroke="${t || k}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>`, H = {
	new: R(2, 1, 12, 14),
	open: `<path d="M1.5 13.5v-10h4l1 1h6v2.5" fill="${M}" stroke="${N}"/><path d="M1.5 13.5l2.4-6.2h11l-2.4 6.2z" fill="#fbe7a1" stroke="${N}"/>`,
	save: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" rx=\"1\" fill=\"#3a63b8\" stroke=\"#1d3a75\"/><rect x=\"4\" y=\"2\" width=\"8\" height=\"5\" fill=\"#fff\"/><rect x=\"4.5\" y=\"10\" width=\"7\" height=\"4.5\" fill=\"#c9d6ee\"/><rect x=\"9\" y=\"3\" width=\"2\" height=\"3\" fill=\"#3a63b8\"/>",
	print: `<rect x="3.5" y="1.5" width="9" height="5" fill="#fff" stroke="#666"/><rect x="1.5" y="6.5" width="13" height="6" rx="1" fill="#b9c3cf" stroke="#555"/><rect x="3.5" y="10.5" width="9" height="4" fill="#fff" stroke="#666"/><circle cx="12.4" cy="8.4" r=".9" fill="${F}"/>`,
	preview: `${R(1, 1, 10, 14)}<circle cx="9.5" cy="9" r="3" fill="${j}" stroke="${I}"/><path d="M11.6 11.1l3 3" stroke="${I}" stroke-width="2"/>`,
	spell: `${z(.5, 8, "ABC", 7, k)}<path d="M4 11.5l2.6 2.6 6-6.4" fill="none" stroke="${F}" stroke-width="2"/>`,
	cut: `<circle cx="4.5" cy="12" r="2.3" fill="none" stroke="${I}" stroke-width="1.3"/><circle cx="11.5" cy="12" r="2.3" fill="none" stroke="${I}" stroke-width="1.3"/><path d="M5.8 10.2L11.2 1.5M10.2 10.2L4.8 1.5" stroke="#555" stroke-width="1.3"/>`,
	copy: R(1, 1, 9, 10) + R(6, 5, 9, 10),
	paste: `<rect x="2.5" y="2.5" width="9" height="12" rx="1" fill="#c8964b" stroke="#7a5420"/><rect x="5" y="1.5" width="4" height="2.5" rx=".5" fill="#ddd" stroke="#666"/>${R(7, 6, 8, 9)}`,
	painter: `<rect x="2.5" y="1.5" width="10" height="4" rx="1" fill="${M}" stroke="${N}"/><path d="M12.5 3.5h1.5v4h-6.5v2" fill="none" stroke="#555"/><rect x="6.5" y="9.5" width="2" height="6" fill="#8b5a2b" stroke="#5a3a1a"/>`,
	undo: V("M5 2.5L1.8 5.8 5 9") + V("M2.2 5.8h7.3a4 4 0 010 8H6.5"),
	redo: V("M11 2.5l3.2 3.3L11 9") + V("M13.8 5.8H6.5a4 4 0 000 8h3"),
	chart: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#888\"/><rect x=\"3\" y=\"8\" width=\"2.6\" height=\"6\" fill=\"#9999ff\" stroke=\"#336\"/><rect x=\"6.6\" y=\"4\" width=\"2.6\" height=\"10\" fill=\"#993366\" stroke=\"#336\"/><rect x=\"10.2\" y=\"6\" width=\"2.6\" height=\"8\" fill=\"#ffffcc\" stroke=\"#336\"/>",
	table: "<rect x=\"1.5\" y=\"2.5\" width=\"13\" height=\"11\" fill=\"#fff\" stroke=\"#3a5a8c\"/><rect x=\"2\" y=\"3\" width=\"12\" height=\"2.4\" fill=\"#9cb7e3\"/><path d=\"M1.5 5.5h13M1.5 8.3h13M1.5 11h13M6 2.5v11M10 2.5v11\" stroke=\"#3a5a8c\"/>",
	tablesBorders: `<rect x="1.5" y="4.5" width="10" height="10" fill="#fff" stroke="#3a5a8c"/><path d="M1.5 9.5h10M6.5 4.5v10" stroke="#3a5a8c"/><path d="M9 7l5-5.5 1.5 1.5-5 5.5-2.2.7z" fill="${M}" stroke="${N}"/>`,
	hyperlink: "<circle cx=\"7\" cy=\"7\" r=\"5.5\" fill=\"#bfe3ff\" stroke=\"#2a5d9a\"/><path d=\"M1.5 7h11M7 1.5c-2.6 3-2.6 8 0 11M7 1.5c2.6 3 2.6 8 0 11\" fill=\"none\" stroke=\"#2a5d9a\"/><path d=\"M9.5 15h3.2a1.6 1.6 0 000-3.2h-1.2M14 11.8\" fill=\"none\" stroke=\"#555\" stroke-width=\"1.2\"/><path d=\"M12.8 11.8H9.6a1.6 1.6 0 000 3.2\" fill=\"none\" stroke=\"#555\" stroke-width=\"1.2\"/>",
	expandAll: `${B(2, 2, 12, 1, 0, I)}${B(5, 5, 9, 1, 0, L)}${B(5, 8, 9, 1, 0, L)}${B(2, 11, 12, 1, 0, I)}${B(5, 14, 9, 1, 0, L)}`,
	showFormatting: `${z(1, 12, "A", 12, I, "bold", "italic")}${z(8, 13, "A", 8, k, "normal")}`,
	grid: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#888\"/><path d=\"M1.5 5.5h13M1.5 9.5h13M5.5 1.5v13M9.5 1.5v13\" stroke=\"#99a\" stroke-dasharray=\"1 1\"/>",
	grayscale: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#666\"/><path d=\"M2 14L14 2v12z\" fill=\"#555\"/><circle cx=\"6\" cy=\"6\" r=\"2.5\" fill=\"#aaa\"/>",
	help: `<circle cx="8" cy="8" r="6.5" fill="${A}" stroke="${k}"/>${z(5.3, 12, "?", 10, "#fff")}`,
	bold: z(3, 13, "B", 13, I, "900"),
	italic: z(4.5, 13, "I", 13, I, "bold", "italic"),
	underline: `${z(3.5, 11, "U", 11, I, "bold")}<path d="M3 14.5h10" stroke="${I}" stroke-width="1.2"/>`,
	shadowText: `${z(4.3, 13.3, "S", 13, "#aaa", "bold")}${z(3, 12, "S", 13, I, "bold")}`,
	alignLeft: B(2, 2, (e) => e % 2 ? 8 : 12, 5, 3),
	alignCenter: B(2, 2, 12, 1, 0) + B(4, 5, 8, 1, 0) + B(2, 8, 12, 1, 0) + B(4, 11, 8, 1, 0) + B(2, 14, 12, 1, 0),
	alignRight: B(2, 2, 12, 1, 0) + B(6, 5, 8, 1, 0) + B(2, 8, 12, 1, 0) + B(6, 11, 8, 1, 0) + B(2, 14, 12, 1, 0),
	justify: B(2, 2, 12, 5, 3),
	numbering: `${z(1, 6, "1", 5.5, k, "bold")}${z(1, 10.5, "2", 5.5, k, "bold")}${z(1, 15, "3", 5.5, k, "bold")}${B(6, 4, 9, 1, 0)}${B(6, 8.5, 9, 1, 0)}${B(6, 13, 9, 1, 0)}`,
	bullets: `<circle cx="3" cy="3.5" r="1.5" fill="${k}"/><circle cx="3" cy="8" r="1.5" fill="${k}"/><circle cx="3" cy="12.5" r="1.5" fill="${k}"/>${B(6, 3, 9, 1, 0)}${B(6, 7.5, 9, 1, 0)}${B(6, 12, 9, 1, 0)}`,
	growFont: `${z(1, 14, "A", 13, I)}<path d="M12 7V1.5M9.5 4l2.5-2.5L14.5 4" fill="none" stroke="${k}" stroke-width="1.3"/>`,
	shrinkFont: `${z(1, 14, "A", 10, I)}<path d="M12 1.5V7M9.5 4.5L12 7l2.5-2.5" fill="none" stroke="${k}" stroke-width="1.3"/>`,
	decIndent: `${B(6, 2, 8, 1, 0)}${B(6, 5, 8, 1, 0)}${B(6, 8, 8, 1, 0)}${B(2, 13, 12, 1, 0)}<path d="M4.5 3L1.5 6l3 3" fill="${k}" stroke="${k}"/>`,
	incIndent: `${B(6, 2, 8, 1, 0)}${B(6, 5, 8, 1, 0)}${B(6, 8, 8, 1, 0)}${B(2, 13, 12, 1, 0)}<path d="M1.5 3l3 3-3 3" fill="${k}" stroke="${k}"/>`,
	fontColor: `${z(3, 11, "A", 11, I)}<rect x="1" y="12.5" width="14" height="3" fill="var(--icon-swatch,#f00)"/>`,
	design: `<rect x="1.5" y="2.5" width="13" height="10" fill="#fff" stroke="#556"/><rect x="2" y="3" width="12" height="3" fill="${A}"/><path d="M3 8.5h7M3 10.5h5" stroke="#888"/><path d="M10.5 15l4-6" stroke="${M}" stroke-width="2"/>`,
	newSlide: `<rect x="1.5" y="3.5" width="11" height="9" fill="#fff" stroke="#556"/><path d="M3 5.5h8M3 8h6" stroke="#88a"/><circle cx="12.5" cy="3.5" r="3" fill="${M}" stroke="${N}"/><path d="M12.5 1.8v3.4M10.8 3.5h3.4" stroke="${N}"/>`,
	select: `<path d="M4 1.5v12l3-3 2.2 4.8 1.8-.8-2.2-4.8H13z" fill="#fff" stroke="${I}"/>`,
	line: `<path d="M2 14L14 2" stroke="${I}" stroke-width="1.3"/>`,
	arrowTool: `<path d="M2 14L13 3" stroke="${I}" stroke-width="1.3"/><path d="M8.5 2.5h5v5z" fill="${I}"/>`,
	rect: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="${I}"/>`,
	oval: `<ellipse cx="8" cy="8" rx="6.5" ry="5" fill="#fff" stroke="${I}"/>`,
	textbox: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="${I}"/>${z(3.6, 12, "A", 10, k)}${B(10, 5, 3, 3, 3, L)}`,
	vtextbox: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="${I}"/><g transform="rotate(90 8 8)">${z(3.6, 12, "A", 10, k)}</g>`,
	wordart: `<path d="M2 13l3.5-10h2.5l3.5 10" fill="none" stroke="${k}" stroke-width="2.2"/><path d="M4 9.5h6" stroke="${k}" stroke-width="2"/><path d="M10 13c2-6 3.5-8 5-11" fill="none" stroke="${M}" stroke-width="2"/>`,
	diagram: `<circle cx="8" cy="3.5" r="2.5" fill="${A}" stroke="${k}"/><circle cx="3" cy="12" r="2.5" fill="${F}" stroke="#1d6b25"/><circle cx="13" cy="12" r="2.5" fill="${M}" stroke="${N}"/><path d="M7 5.5l-3 4.5M9 5.5l3 4.5M5.5 12h5" stroke="#555"/>`,
	clipart: `<rect x="1.5" y="1.5" width="13" height="13" fill="#e9f3e3" stroke="#6a8f5a"/><circle cx="10.5" cy="5" r="2" fill="${M}"/><path d="M2 14l4.5-6 3 4 2-2 3 4z" fill="#4f9a3a"/><circle cx="4.5" cy="4.5" r="1.4" fill="${P}"/>`,
	picture: `<rect x="1.5" y="2.5" width="13" height="11" fill="#bfe1ff" stroke="#3a6a9a"/><path d="M2 13l4-5 3 3 2-2 3 4z" fill="#5a8f3a"/><circle cx="11" cy="5.5" r="1.6" fill="${M}"/>`,
	fillColor: `<path d="M3 7l5-5 5 5-5 5z" fill="#fff" stroke="${I}"/><path d="M13 7c1 1.8 2 2.8 2 3.6a1 1 0 01-2 0c0-.8 0-1.8 0-3.6z" fill="${A}"/><rect x="1" y="12.5" width="14" height="3" fill="var(--icon-swatch,#ff0)"/>`,
	lineColor: `<path d="M3 11L11 3l2 2-8 8H3z" fill="#fff" stroke="${I}"/><path d="M10 4l2 2" stroke="${I}"/><rect x="1" y="12.5" width="14" height="3" fill="var(--icon-swatch,#000)"/>`,
	lineStyle: `<path d="M2 3h12" stroke="${I}"/><path d="M2 6.5h12" stroke="${I}" stroke-width="2"/><path d="M2 11h12" stroke="${I}" stroke-width="3"/>`,
	dashStyle: `<path d="M2 3h12" stroke="${I}" stroke-dasharray="1 1"/><path d="M2 7.5h12" stroke="${I}" stroke-dasharray="3 2"/><path d="M2 12h12" stroke="${I}" stroke-dasharray="5 2 1 2"/>`,
	arrowStyle: `<path d="M2 4h10" stroke="${I}"/><path d="M10 2l4 2-4 2z" fill="${I}"/><path d="M4 12h10" stroke="${I}"/><path d="M6 10l-4 2 4 2z" fill="${I}"/>`,
	shadowStyle: `<rect x="4.5" y="4.5" width="10" height="10" fill="#888"/><rect x="1.5" y="1.5" width="10" height="10" fill="#fff" stroke="${I}"/>`,
	style3d: `<path d="M1.5 5.5h9v9h-9z" fill="#fff" stroke="${I}"/><path d="M1.5 5.5l4-4h9l-4 4zM10.5 5.5l4-4v9l-4 4z" fill="#aac" stroke="${I}"/>`,
	find: `${R(1, 1, 10, 14)}<circle cx="10" cy="9.5" r="3" fill="${j}" stroke="${I}"/><path d="M12.2 11.7l2.6 2.6" stroke="${I}" stroke-width="2"/>`,
	replace: `${z(1, 7, "ab", 7, I)}<path d="M8 3.5h4.5v6" fill="none" stroke="${k}" stroke-width="1.3"/><path d="M10.5 8l2 2.3 2-2.3" fill="none" stroke="${k}" stroke-width="1.3"/>${z(6, 15, "ac", 7, P)}`,
	symbol: z(2, 13, "Ω", 13, k),
	date: `<rect x="1.5" y="2.5" width="13" height="12" fill="#fff" stroke="#556"/><rect x="2" y="3" width="12" height="3" fill="${P}"/>${z(4, 13.5, "15", 7, I)}`,
	slideNumber: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/>${z(5, 11.5, "#", 9, k)}`,
	comment: "<path d=\"M1.5 2.5h13v8h-7l-3 3v-3h-3z\" fill=\"#fff6b0\" stroke=\"#a08a20\"/>",
	close: `<path d="M4 4l8 8M12 4l-8 8" stroke="${I}" stroke-width="1.6"/>`,
	properties: `${R(2, 1, 12, 14)}${B(4, 6, 7, 3, 2.5, L)}`,
	slideshow: `<rect x="1.5" y="1.5" width="13" height="9" fill="#fff" stroke="#556"/><rect x="2" y="2" width="12" height="2.5" fill="${A}"/><path d="M8 10.5v3M5 15l3-1.5 3 1.5" stroke="#556" fill="none"/>`,
	normalView: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><path d="M5.5 2.5v11M5.5 10.5h9" stroke="#556"/><rect x="2.3" y="3.3" width="2.5" height="2" fill="${j}"/><rect x="2.3" y="6.3" width="2.5" height="2" fill="${j}"/>`,
	sorterView: "<rect x=\"1.5\" y=\"2.5\" width=\"5\" height=\"4\" fill=\"#fff\" stroke=\"#556\"/><rect x=\"9.5\" y=\"2.5\" width=\"5\" height=\"4\" fill=\"#fff\" stroke=\"#556\"/><rect x=\"1.5\" y=\"9.5\" width=\"5\" height=\"4\" fill=\"#fff\" stroke=\"#556\"/><rect x=\"9.5\" y=\"9.5\" width=\"5\" height=\"4\" fill=\"#fff\" stroke=\"#556\"/>",
	notesView: `<rect x="3.5" y="1.5" width="9" height="13" fill="#fff" stroke="#556"/><rect x="5" y="3" width="6" height="4.5" fill="${j}" stroke="#88a"/>${B(5, 9.5, 6, 3, 1.7, L)}`,
	master: `<rect x="3.5" y="3.5" width="11" height="9" fill="#fff" stroke="#556"/><rect x="1.5" y="1.5" width="11" height="9" fill="#fff" stroke="#556"/><rect x="2" y="2" width="10" height="2.5" fill="${M}"/>`,
	zoom: `<circle cx="6.5" cy="6.5" r="5" fill="${j}" stroke="${I}"/><path d="M10 10l4.5 4.5" stroke="${I}" stroke-width="2.2"/><path d="M4 6.5h5M6.5 4v5" stroke="${k}" stroke-width="1.4"/>`,
	taskpane: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="9" y="2" width="5" height="12" fill="${j}"/><path d="M8.5 1.5v13" stroke="#556"/>`,
	ruler: "<rect x=\"0.5\" y=\"5.5\" width=\"15\" height=\"5\" fill=\"#fffbe0\" stroke=\"#a0904a\"/><path d=\"M3.5 5.5v2M6.5 5.5v3M9.5 5.5v2M12.5 5.5v3\" stroke=\"#a0904a\"/>",
	transition: `<rect x="1.5" y="3.5" width="8" height="7" fill="#fff" stroke="#556"/><rect x="6.5" y="5.5" width="8" height="7" fill="${j}" stroke="#556"/><path d="M12 1.5l1 2 2 .5-1.5 1.3.3 2-1.8-1-1.8 1 .3-2L9 4l2-.5z" fill="${M}" stroke="${N}" stroke-width=".6"/>`,
	animation: `<path d="M2 14l6-6" stroke="${k}" stroke-width="2"/><path d="M10 1.5l1.2 2.6 2.8.4-2 2 .5 2.8-2.5-1.4-2.5 1.4.5-2.8-2-2 2.8-.4z" fill="${M}" stroke="${N}" stroke-width=".7"/>`,
	hideSlide: `<rect x="1.5" y="2.5" width="13" height="10" fill="#fff" stroke="#556"/><path d="M2 13L14 2" stroke="${P}" stroke-width="1.5"/>`,
	rehearse: `<circle cx="8" cy="9" r="5.8" fill="#fff" stroke="${I}"/><path d="M8 9V5.5M8 9l2.5 1.5" stroke="${P}" stroke-width="1.3"/><rect x="6.5" y="1" width="3" height="2" fill="${I}"/>`,
	actionSettings: `<rect x="1.5" y="3.5" width="13" height="9" rx="1.5" fill="${j}" stroke="${k}"/><path d="M6 5.5l5 2.5-5 2.5z" fill="${k}"/>`,
	background: `<rect x="1.5" y="1.5" width="13" height="13" fill="url(#bgicon)" stroke="#556"/><defs><linearGradient id="bgicon" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#fff"/><stop offset="1" stop-color="${A}"/></linearGradient></defs>`,
	layout: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="3" y="3" width="10" height="2.5" fill="#aab"/><rect x="3" y="7" width="4.5" height="6" fill="${j}"/><rect x="8.5" y="7" width="4.5" height="6" fill="${j}"/>`,
	font: z(2, 13, "A", 13, k, "bold"),
	lineSpacing: `${B(7, 3, 8, 4, 3)}<path d="M3 1.5v13M1.5 3.5L3 1.5l1.5 2M1.5 12.5L3 14.5l1.5-2" fill="none" stroke="${k}"/>`,
	changeCase: `${z(.5, 11, "A", 10, I)}${z(7.5, 12, "a", 10, k, "bold")}`,
	setupShow: `<rect x="1.5" y="1.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M8 10.5v3M5 15l3-1.5 3 1.5" stroke="#556" fill="none"/><circle cx="8" cy="6" r="2.2" fill="none" stroke="${k}" stroke-width="1.4" stroke-dasharray="1.4 1"/>`,
	options: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><rect x="3" y="5" width="3" height="3" fill="#fff" stroke="${I}"/><path d="M3.5 6.5l1 1 1.5-2" stroke="${F}" fill="none"/>${B(7.5, 6.5, 5, 1, 0, L)}${B(3, 10.5, 9.5, 1, 0, L)}`,
	about: `<circle cx="8" cy="8" r="6.5" fill="${A}" stroke="${k}"/>${z(6.3, 12.6, "i", 10, "#fff")}`,
	delete: `<path d="M3 3l10 10M13 3L3 13" stroke="${P}" stroke-width="2.2" stroke-linecap="round"/>`,
	duplicate: `<rect x="1.5" y="1.5" width="9" height="7" fill="#fff" stroke="#556"/><rect x="5.5" y="7.5" width="9" height="7" fill="${j}" stroke="#556"/>`,
	selectAll: `<rect x="1.5" y="1.5" width="13" height="13" fill="none" stroke="${I}" stroke-dasharray="2 1"/><rect x="4" y="4" width="8" height="8" fill="${j}"/>`,
	clipboard: `<rect x="2.5" y="2.5" width="11" height="12.5" rx="1" fill="#c8964b" stroke="#7a5420"/><rect x="5.5" y="1.5" width="5" height="2.5" rx=".5" fill="#ddd" stroke="#666"/><rect x="4" y="5" width="8" height="8.5" fill="#fff"/>${B(5, 7, 6, 3, 2, L)}`,
	photoAlbum: "<rect x=\"1.5\" y=\"2.5\" width=\"13\" height=\"11\" fill=\"#7a4a2a\" stroke=\"#4a2a1a\"/><rect x=\"3\" y=\"4\" width=\"4.5\" height=\"3.5\" fill=\"#bfe1ff\"/><rect x=\"8.5\" y=\"4\" width=\"4.5\" height=\"3.5\" fill=\"#ffd9a0\"/><rect x=\"3\" y=\"8.5\" width=\"4.5\" height=\"3.5\" fill=\"#c9f0c0\"/><rect x=\"8.5\" y=\"8.5\" width=\"4.5\" height=\"3.5\" fill=\"#f0c0d8\"/>",
	group: `<rect x="1.5" y="1.5" width="13" height="13" fill="none" stroke="${L}" stroke-dasharray="2 1"/><rect x="3.5" y="3.5" width="5" height="4" fill="${j}" stroke="${k}"/><ellipse cx="10" cy="10.5" rx="3" ry="2.5" fill="${M}" stroke="${N}"/>`,
	ungroup: `<rect x="1.5" y="1.5" width="6" height="5" fill="${j}" stroke="${k}"/><ellipse cx="11" cy="11" rx="3.5" ry="3" fill="${M}" stroke="${N}"/>`,
	addShape: `<rect x="1.5" y="4.5" width="6" height="5" rx="1" fill="${j}" stroke="${k}"/><path d="M7.5 7h2" stroke="${k}"/><rect x="9.5" y="4.5" width="5" height="5" rx="1" fill="#fff" stroke="${k}" stroke-dasharray="1.5 1"/><path d="M12 11.5v4M10 13.5h4" stroke="${F}" stroke-width="1.6"/>`,
	resetGraphic: `<rect x="5.5" y="1.5" width="9" height="6" rx="1" fill="${j}" stroke="${k}"/><path d="M3 12a4.5 4.5 0 1 0 1.3-3.2" fill="none" stroke="${F}" stroke-width="1.6"/><path d="M1.5 7.5l3 1.5-0.5-3.2z" fill="${F}"/>`,
	toShapes: `<rect x="1.5" y="1.5" width="6" height="5" rx="1" fill="${j}" stroke="${k}"/><rect x="8.5" y="9.5" width="6" height="5" rx="1" fill="${j}" stroke="${k}"/><path d="M8 4h4.5v3.5M11 6l1.5 1.5L14 6" fill="none" stroke="${F}" stroke-width="1.2"/>`,
	bringFront: `<rect x="1.5" y="1.5" width="8" height="7" fill="#ddd" stroke="#888"/><rect x="6.5" y="7.5" width="8" height="7" fill="#ddd" stroke="#888"/><rect x="4.5" y="4.5" width="7" height="7" fill="${A}" stroke="${k}"/>`,
	sendBack: `<rect x="4.5" y="4.5" width="7" height="7" fill="${A}" stroke="${k}"/><rect x="1.5" y="1.5" width="6" height="5" fill="#ddd" stroke="#888"/><rect x="8.5" y="9.5" width="6" height="5" fill="#ddd" stroke="#888"/>`,
	bringForward: `<rect x="1.5" y="1.5" width="8" height="8" fill="#ddd" stroke="#888"/><rect x="6.5" y="6.5" width="8" height="8" fill="${A}" stroke="${k}"/>`,
	sendBackward: `<rect x="6.5" y="6.5" width="8" height="8" fill="${A}" stroke="${k}"/><rect x="1.5" y="1.5" width="8" height="8" fill="#ddd" stroke="#888"/>`,
	alignL: `<path d="M1.5 1v14" stroke="${I}"/><rect x="2.5" y="3.5" width="10" height="3" fill="${j}" stroke="${k}"/><rect x="2.5" y="9.5" width="6" height="3" fill="${j}" stroke="${k}"/>`,
	alignC: `<path d="M8 1v14" stroke="${I}"/><rect x="2.5" y="3.5" width="11" height="3" fill="${j}" stroke="${k}"/><rect x="5" y="9.5" width="6" height="3" fill="${j}" stroke="${k}"/>`,
	alignR: `<path d="M14.5 1v14" stroke="${I}"/><rect x="3.5" y="3.5" width="10" height="3" fill="${j}" stroke="${k}"/><rect x="7.5" y="9.5" width="6" height="3" fill="${j}" stroke="${k}"/>`,
	alignT: `<path d="M1 1.5h14" stroke="${I}"/><rect x="3.5" y="2.5" width="3" height="10" fill="${j}" stroke="${k}"/><rect x="9.5" y="2.5" width="3" height="6" fill="${j}" stroke="${k}"/>`,
	alignM: `<path d="M1 8h14" stroke="${I}"/><rect x="3.5" y="2.5" width="3" height="11" fill="${j}" stroke="${k}"/><rect x="9.5" y="5" width="3" height="6" fill="${j}" stroke="${k}"/>`,
	alignB: `<path d="M1 14.5h14" stroke="${I}"/><rect x="3.5" y="3.5" width="3" height="10" fill="${j}" stroke="${k}"/><rect x="9.5" y="7.5" width="3" height="6" fill="${j}" stroke="${k}"/>`,
	distH: `<path d="M1.5 1v14M14.5 1v14" stroke="${I}"/><rect x="3.5" y="4.5" width="3" height="7" fill="${j}" stroke="${k}"/><rect x="9.5" y="4.5" width="3" height="7" fill="${j}" stroke="${k}"/>`,
	distV: `<path d="M1 1.5h14M1 14.5h14" stroke="${I}"/><rect x="4.5" y="3.5" width="7" height="3" fill="${j}" stroke="${k}"/><rect x="4.5" y="9.5" width="7" height="3" fill="${j}" stroke="${k}"/>`,
	rotateL: `<rect x="7.5" y="5.5" width="7" height="9" fill="${j}" stroke="${k}"/>${V("M2.5 9.5V6a3.5 3.5 0 013.5-3.5H8")}<path d="M1 8l1.5 2.4L4 8" fill="none" stroke="${k}" stroke-width="1.4"/>`,
	rotateR: `<rect x="1.5" y="5.5" width="7" height="9" fill="${j}" stroke="${k}"/>${V("M13.5 9.5V6A3.5 3.5 0 0010 2.5H8")}<path d="M12 8l1.5 2.4L15 8" fill="none" stroke="${k}" stroke-width="1.4"/>`,
	freeRotate: `<rect x="4.5" y="4.5" width="7" height="7" fill="${j}" stroke="${k}" transform="rotate(20 8 8)"/><circle cx="8" cy="1.8" r="1.5" fill="#3c3"/><circle cx="3" cy="13" r="1.3" fill="#3c3"/><circle cx="13" cy="13" r="1.3" fill="#3c3"/>`,
	flipH: `<path d="M8 1v14" stroke="${I}" stroke-dasharray="1.5 1"/><path d="M6.5 3v10L1.5 13z" fill="${j}" stroke="${k}"/><path d="M9.5 3v10l5 0z" fill="#fff" stroke="${k}"/>`,
	flipV: `<path d="M1 8h14" stroke="${I}" stroke-dasharray="1.5 1"/><path d="M3 6.5h10L13 1.5z" fill="${j}" stroke="${k}"/><path d="M3 9.5h10l0 5z" fill="#fff" stroke="${k}"/>`,
	crop: `<path d="M4 1v11h11" fill="none" stroke="${I}" stroke-width="1.8"/><path d="M1 4h11v11" fill="none" stroke="${I}" stroke-width="1.8"/>`,
	moreContrast: `<circle cx="8" cy="8" r="6.5" fill="#fff" stroke="${I}"/><path d="M8 1.5a6.5 6.5 0 010 13z" fill="${I}"/><path d="M12 2v4M10 4h4" stroke="${P}" stroke-width="1.4"/>`,
	lessContrast: `<circle cx="8" cy="8" r="6.5" fill="#ddd" stroke="#777"/><path d="M8 1.5a6.5 6.5 0 010 13z" fill="#999"/><path d="M10 4h4" stroke="${P}" stroke-width="1.4"/>`,
	moreBright: `<circle cx="8" cy="8" r="3.5" fill="${M}" stroke="${N}"/><path d="M8 1v2M8 13v2M1 8h2M13 8h2M3 3l1.4 1.4M11.6 11.6L13 13M3 13l1.4-1.4M11.6 4.4L13 3" stroke="${N}"/><path d="M12.5 .5v3M11 2h3" stroke="${P}"/>`,
	lessBright: `<circle cx="8" cy="8" r="3.5" fill="#d8c070" stroke="#8a7a40"/><path d="M8 2v1.5M8 12.5V14M2 8h1.5M12.5 8H14" stroke="#8a7a40"/><path d="M11 2h3" stroke="${P}"/>`,
	colorPic: `<rect x="1.5" y="1.5" width="6" height="6" fill="${P}"/><rect x="8.5" y="1.5" width="6" height="6" fill="${F}"/><rect x="1.5" y="8.5" width="6" height="6" fill="${A}"/><rect x="8.5" y="8.5" width="6" height="6" fill="#999"/>`,
	resetPicture: "",
	formatPicture: `<rect x="1.5" y="2.5" width="10" height="9" fill="#bfe1ff" stroke="#3a6a9a"/><path d="M2 11l3-3.5 2 2 2-1.5 2 3z" fill="#5a8f3a"/><path d="M9 13l5-6 1.5 1.3-5 6-2 .5z" fill="${M}" stroke="${N}"/>`,
	transparentColor: `<path d="M2 14l6-6" stroke="${I}" stroke-width="2"/><path d="M8 8l3-3 2 2-3 3z" fill="#fff" stroke="${I}"/><rect x="9.5" y="1.5" width="5" height="5" fill="none" stroke="${I}" stroke-dasharray="1 1"/>`,
	bordersAll: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="${I}"/><path d="M8 1.5v13M1.5 8h13" stroke="${I}"/>`,
	bordersOut: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="${I}"/><path d="M8 2v12M2 8h12" stroke="#bbb" stroke-dasharray="1 1"/>`,
	bordersIn: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M8 1.5v13M1.5 8h13" stroke="${I}"/>`,
	bordersNone: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#bbb\" stroke-dasharray=\"1 1\"/><path d=\"M8 2v12M2 8h12\" stroke=\"#bbb\" stroke-dasharray=\"1 1\"/>",
	bordersTop: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M1.5 1.5h13" stroke="${I}" stroke-width="1.5"/>`,
	bordersBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M1.5 14.5h13" stroke="${I}" stroke-width="1.5"/>`,
	bordersLeft: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M1.5 1.5v13" stroke="${I}" stroke-width="1.5"/>`,
	bordersRight: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#bbb" stroke-dasharray="1 1"/><path d="M14.5 1.5v13" stroke="${I}" stroke-width="1.5"/>`,
	rowAbove: `<rect x="1.5" y="7.5" width="13" height="7" fill="#fff" stroke="#556"/><path d="M1.5 11h13M6 7.5v7M10 7.5v7" stroke="#556"/><path d="M8 1v5M5.5 3.5h5" stroke="${F}" stroke-width="1.6"/>`,
	rowBelow: `<rect x="1.5" y="1.5" width="13" height="7" fill="#fff" stroke="#556"/><path d="M1.5 5h13M6 1.5v7M10 1.5v7" stroke="#556"/><path d="M8 10v5M5.5 12.5h5" stroke="${F}" stroke-width="1.6"/>`,
	colLeft: `<rect x="7.5" y="1.5" width="7" height="13" fill="#fff" stroke="#556"/><path d="M11 1.5v13M7.5 6h7M7.5 10h7" stroke="#556"/><path d="M1 8h5M3.5 5.5v5" stroke="${F}" stroke-width="1.6"/>`,
	colRight: `<rect x="1.5" y="1.5" width="7" height="13" fill="#fff" stroke="#556"/><path d="M5 1.5v13M1.5 6h7M1.5 10h7" stroke="#556"/><path d="M10 8h5M12.5 5.5v5" stroke="${F}" stroke-width="1.6"/>`,
	deleteRow: `<rect x="1.5" y="4.5" width="13" height="7" fill="#fff" stroke="#556"/><path d="M1.5 8h13" stroke="#556"/><path d="M4 2l8 12M12 2L4 14" stroke="${P}" stroke-width="1.6"/>`,
	deleteCol: `<rect x="4.5" y="1.5" width="7" height="13" fill="#fff" stroke="#556"/><path d="M8 1.5v13" stroke="#556"/><path d="M2 4l12 8M14 4L2 12" stroke="${P}" stroke-width="1.6"/>`,
	mergeCells: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M8 3.5v2M8 10.5v2" stroke="#556"/><path d="M3 8h3M10 8h3M5 6.5L6.5 8 5 9.5M11 6.5L9.5 8l1.5 1.5" fill="none" stroke="${k}" stroke-width="1.2"/>`,
	splitCells: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M8 3.5v9" stroke="#556"/><path d="M2.5 8h3M10.5 8h3M4.5 6.5L6 8 4.5 9.5M11.5 6.5L10 8l1.5 1.5" fill="none" stroke="${k}" stroke-width="1.2"/>`,
	alignTop: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${B(4, 4, 8, 2, 2.5, I)}`,
	alignMiddle: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${B(4, 6.5, 8, 2, 2.5, I)}`,
	alignBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${B(4, 9.5, 8, 2, 2.5, I)}`,
	distRows: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><path d="M1.5 6h13M1.5 10.5h13" stroke="#556"/><path d="M8 2.5v11M6.5 4L8 2.5 9.5 4M6.5 12L8 13.5 9.5 12" fill="none" stroke="${k}"/>`,
	distCols: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><path d="M6 1.5v13M10.5 1.5v13" stroke="#556"/><path d="M2.5 8h11M4 6.5L2.5 8 4 9.5M12 6.5L13.5 8 12 9.5" fill="none" stroke="${k}"/>`,
	editText: `${z(1, 12, "Abc", 8, k)}<path d="M9 14l5-6 1.5 1.3-5 6-2 .5z" fill="${M}" stroke="${N}"/>`,
	waGallery: `<rect x="1.5" y="1.5" width="6" height="6" fill="#fff" stroke="#556"/><rect x="8.5" y="1.5" width="6" height="6" fill="#fff" stroke="#556"/><rect x="1.5" y="8.5" width="6" height="6" fill="#fff" stroke="#556"/><rect x="8.5" y="8.5" width="6" height="6" fill="#fff" stroke="#556"/>${z(2.6, 6.6, "A", 6, k)}${z(9.6, 6.6, "A", 6, P)}${z(2.6, 13.6, "A", 6, F)}${z(9.6, 13.6, "A", 6, N)}`,
	waShape: `<path d="M1.5 12c2-8 11-8 13 0" fill="none" stroke="${k}" stroke-width="1.6"/>${z(4, 12, "abc", 6, I)}`,
	sameHeight: z(.5, 12, "Aa", 11, k),
	vertText: `${z(5, 6, "A", 6, k)}${z(5, 11, "b", 6, k)}${z(5, 16, "c", 6, k)}`,
	charSpacing: `${z(.5, 10, "AV", 9, I)}<path d="M1.5 13.5h13M3 12l-1.5 1.5L3 15M13 12l1.5 1.5L13 15" fill="none" stroke="${k}"/>`,
	promote: `<path d="M9 3L4 8l5 5" fill="none" stroke="${F}" stroke-width="2.2"/>`,
	demote: `<path d="M6 3l5 5-5 5" fill="none" stroke="${F}" stroke-width="2.2"/>`,
	moveUp: `<path d="M3 10l5-5 5 5" fill="none" stroke="${k}" stroke-width="2.2"/>`,
	moveDown: `<path d="M3 6l5 5 5-5" fill="none" stroke="${k}" stroke-width="2.2"/>`,
	collapse: `<path d="M3 7.5h10" stroke="${I}" stroke-width="2.2"/>`,
	expand: `<path d="M3 8h10M8 3v10" stroke="${I}" stroke-width="2.2"/>`,
	collapseAll: `${B(2, 4, 12, 1, 0)}${B(2, 11, 12, 1, 0)}<path d="M3 7.5h6" stroke="${I}" stroke-width="1.6"/>`,
	summary: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="2" y="2" width="12" height="2.5" fill="#aab"/><circle cx="4" cy="7.5" r="1" fill="${I}"/><circle cx="4" cy="10.5" r="1" fill="${I}"/>${B(6, 7.5, 6, 2, 3)}`,
	back: `<circle cx="8" cy="8" r="6.5" fill="${F}" stroke="#1d6b25"/><path d="M9.5 4.5L6 8l3.5 3.5" fill="none" stroke="#fff" stroke-width="2"/>`,
	forward: `<circle cx="8" cy="8" r="6.5" fill="${F}" stroke="#1d6b25"/><path d="M6.5 4.5L10 8l-3.5 3.5" fill="none" stroke="#fff" stroke-width="2"/>`,
	home: `<path d="M8 2L1.5 8H3.5v6h3.5v-4h2v4h3.5V8H14.5z" fill="${M}" stroke="${N}"/>`,
	ddArrow: `<path d="M4 6h8l-4 4.5z" fill="${I}"/>`,
	pen: `<path d="M2 14l1-4 8-8 3 3-8 8z" fill="#fff" stroke="${I}"/><path d="M2 14l1-4 3 3z" fill="${P}"/>`,
	menu: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/>${B(4, 6, 8, 3, 2.5, I)}`,
	showPrev: "<path d=\"M10.5 3L5 8l5.5 5\" fill=\"none\" stroke=\"#fff\" stroke-width=\"2.4\"/>",
	showNext: "<path d=\"M5.5 3l5.5 5-5.5 5\" fill=\"none\" stroke=\"#fff\" stroke-width=\"2.4\"/>",
	showPen: "<path d=\"M2 14l1-4 8-8 3 3-8 8z\" fill=\"none\" stroke=\"#fff\" stroke-width=\"1.4\"/>",
	showMenu: "<rect x=\"2\" y=\"3\" width=\"12\" height=\"10\" fill=\"none\" stroke=\"#fff\" stroke-width=\"1.4\"/><path d=\"M5 10l3-3 3 3\" fill=\"none\" stroke=\"#fff\" stroke-width=\"1.4\"/>",
	autoshapes: `<rect x="1.5" y="4.5" width="7" height="7" fill="${M}" stroke="${N}"/><circle cx="10.5" cy="9.5" r="4" fill="${j}" stroke="${k}"/>`,
	draw: `<path d="M3 13l8-8 2 2-8 8H3z" fill="#fff" stroke="${I}"/>`,
	freeform: `<path d="M2 12l3-8 4 6 2-5 3 7" fill="none" stroke="${I}" stroke-width="1.3" stroke-linejoin="round"/>`,
	scribble: `<path d="M1.5 10c2-6 3-6 4-2s2 4 3 0 2-6 3-2 2 4 3 2" fill="none" stroke="${I}" stroke-width="1.3"/>`,
	curve: `<path d="M2 13C3 2 10 2 14 6" fill="none" stroke="${I}" stroke-width="1.3"/>`,
	doubleArrow: `<path d="M3 13L13 3" stroke="${I}" stroke-width="1.3"/><path d="M8.5 2.5h5v5zM7.5 13.5h-5v-5z" fill="${I}"/>`,
	elbow: `<path d="M2 13h6V3h6" fill="none" stroke="${I}" stroke-width="1.3"/>`,
	insertSlides: `<rect x="1.5" y="1.5" width="10" height="8" fill="#fff" stroke="#556"/><rect x="4.5" y="6.5" width="10" height="8" fill="${j}" stroke="#556"/><path d="M9.5 9v4M7.5 11h4" stroke="${F}" stroke-width="1.5"/>`,
	outlineTxt: `${B(2, 3, 12, 1, 0)}${B(5, 6, 9, 1, 0, L)}${B(5, 9, 9, 1, 0, L)}${B(2, 12, 12, 1, 0)}`,
	movie: `<rect x="1.5" y="3.5" width="9" height="9" fill="#556" stroke="${I}"/><path d="M10.5 6.5l4-2v7l-4-2z" fill="#556" stroke="${I}"/>`,
	sound: `<path d="M2 6h3l4-3.5v11L5 10H2z" fill="${j}" stroke="${k}"/><path d="M11 5c1.5 1.5 1.5 4.5 0 6M12.8 3.5c2.5 2.5 2.5 6.5 0 9" fill="none" stroke="${k}"/>`,
	exit: `<rect x="1.5" y="1.5" width="8" height="13" fill="#fff" stroke="#556"/><path d="M7 8h7.5M12 5.5L14.5 8 12 10.5" fill="none" stroke="${P}" stroke-width="1.5"/>`,
	webPage: "<circle cx=\"8\" cy=\"8\" r=\"6.5\" fill=\"#bfe3ff\" stroke=\"#2a5d9a\"/><path d=\"M1.5 8h13M8 1.5c-2.6 3-2.6 10 0 13M8 1.5c2.6 3 2.6 10 0 13\" fill=\"none\" stroke=\"#2a5d9a\"/>",
	ct_table: "",
	ct_chart: "",
	ct_clipart: "",
	ct_picture: "",
	ct_diagram: "",
	ct_media: ""
}, U = (e) => R(2, 1, 12, 14) + (e || ""), W = (e, t, n, r, i) => B(e, t, n, r, i, "#7a8aa6");
Object.assign(H, {
	strike: `${z(3, 12, "abc", 8, I, "normal")}<path d="M1.5 8.5h13" stroke="${P}" stroke-width="1.2"/>`,
	superscript: `${z(1, 14, "x", 11, I, "normal")}${z(9, 7, "2", 7, k)}`,
	subscript: `${z(1, 11, "x", 11, I, "normal")}${z(9, 15, "2", 7, k)}`,
	highlight: `<path d="M4 9.5l5.5-7 3 2.4-5.5 7H4z" fill="#fff" stroke="${I}"/><path d="M4 9.5h3l-1.5 2z" fill="${I}"/>`,
	paragraph: `<path d="M9.5 2v12M12 2v12M12.5 2.5H7.5a3 3 0 000 6h2" fill="none" stroke="${I}" stroke-width="1.4"/><path d="M7.5 2.5a3 3 0 000 6h2V2.5z" fill="${I}"/>`,
	showMarks: `<path d="M9.5 2v12M12 2v12M12.5 2.5H7.5a3 3 0 000 6h2" fill="none" stroke="${k}" stroke-width="1.4"/><path d="M7.5 2.5a3 3 0 000 6h2V2.5z" fill="${k}"/>`,
	docMap: `${R(1, 1, 14, 14)}<rect x="2" y="4" width="5" height="10" fill="${j}"/>${B(3, 6, 3, 3, 2.5, k)}${B(8, 5, 5, 4, 2.4, L)}`,
	columns: `${R(1, 1, 14, 14)}${B(3, 5, 4.5, 4, 2.4, "#556")}${B(9, 5, 4.5, 4, 2.4, "#556")}`,
	dropCap: `${z(1, 10, "A", 11, k)}${B(9, 3, 6, 2, 3, L)}${B(1, 13, 14, 1, 0, L)}${B(9, 9.5, 6, 1, 0, L)}`,
	headerFooter: `${R(2, 1, 12, 14)}<rect x="3.5" y="3" width="8" height="2" fill="${M}"/>${W(4, 7, 7, 2, 2)}<rect x="3.5" y="12" width="8" height="1.6" fill="${M}"/>`,
	hfSwitch: `${R(2, 1, 12, 14)}<rect x="3.5" y="3" width="8" height="2" fill="${M}"/><path d="M7.5 6.5v5M5.5 9.5l2 2.2 2-2.2" fill="none" stroke="${k}" stroke-width="1.3"/><rect x="3.5" y="12" width="8" height="1.6" fill="${M}"/>`,
	linkPrev: `<rect x="1.5" y="5.5" width="7" height="5" rx="2.5" fill="none" stroke="${k}" stroke-width="1.5"/><rect x="7.5" y="5.5" width="7" height="5" rx="2.5" fill="none" stroke="${L}" stroke-width="1.5"/>`,
	pageNum: `${U(z(4.5, 12, "#", 9, k))}`,
	numPages: `${R(1, 1, 10, 12)}${R(5, 3, 10, 12)}${z(7.5, 13, "#", 8, k)}`,
	formatPageNum: `${U(z(3.5, 12, "#", 8, k))}<path d="M10 9l3.5-3.5 1.4 1.4L11.4 10.4l-1.8.4z" fill="${M}" stroke="${N}"/>`,
	time: `<circle cx="8" cy="8" r="6.5" fill="#fff" stroke="#556"/><path d="M8 4v4l3 2" fill="none" stroke="${I}" stroke-width="1.3"/>`,
	pageSetup: `${U()}<path d="M4.5 4.5h7v8h-7z" fill="none" stroke="${k}" stroke-dasharray="1.2 1"/>`,
	showDocText: `${U()}${W(4, 6, 8, 4, 2)}<rect x="3" y="2.5" width="10" height="2" fill="${j}"/>`,
	footnote: `${U()}${W(4, 4, 8, 3, 2)}<path d="M4 10.5h4" stroke="${I}"/>${z(4, 14.2, "1", 5, k)}${B(6.5, 13, 5, 1, 0, L)}`,
	trackChanges: `${U()}${B(4, 5, 8, 1, 0, L)}<path d="M4 8.5h8" stroke="${P}" stroke-width="1.3"/><path d="M4 11.5h6" stroke="${F}" stroke-width="1.3"/><path d="M10 14l4.5-4.5 1 1L11 15h-1z" fill="${M}" stroke="${N}"/>`,
	accept: `${U()}${W(4, 5, 8, 3, 2)}<path d="M5 11l2.4 2.4 5.6-6" fill="none" stroke="${F}" stroke-width="2"/>`,
	reject: `${U()}${W(4, 5, 8, 3, 2)}<path d="M5.5 8.5l6 6M11.5 8.5l-6 6" stroke="${P}" stroke-width="2"/>`,
	prevChange: `${U()}<path d="M5 9.5l3-3.5 3 3.5" fill="none" stroke="${k}" stroke-width="1.8"/>${B(4, 12, 8, 1, 0, P)}`,
	nextChange: `${U()}<path d="M5 6.5l3 3.5 3-3.5" fill="none" stroke="${k}" stroke-width="1.8"/>${B(4, 12, 8, 1, 0, P)}`,
	reviewingPane: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="2" y="9" width="12" height="5" fill="${j}"/>${B(3, 4, 10, 2, 2, L)}${B(3, 11, 9, 2, 1.6, k)}`,
	browseUp: `<path d="M3.5 7.5L8 3l4.5 4.5M3.5 12.5L8 8l4.5 4.5" fill="none" stroke="${I}" stroke-width="1.5"/>`,
	browseDown: `<path d="M3.5 3.5L8 8l4.5-4.5M3.5 8.5L8 13l4.5-4.5" fill="none" stroke="${I}" stroke-width="1.5"/>`,
	first: `<path d="M3.5 3v10" stroke="${k}" stroke-width="1.6"/><path d="M12.5 3L6 8l6.5 5z" fill="${k}"/>`,
	last: `<path d="M12.5 3v10" stroke="${k}" stroke-width="1.6"/><path d="M3.5 3L10 8l-6.5 5z" fill="${k}"/>`,
	printView: `${R(2, 1, 12, 14)}${W(4, 4, 8, 5, 2)}`,
	webView: "<circle cx=\"8\" cy=\"8\" r=\"6.5\" fill=\"#bfe3ff\" stroke=\"#2a5d9a\"/><path d=\"M1.5 8h13M8 1.5c-2.6 3-2.6 10 0 13M8 1.5c2.6 3 2.6 10 0 13\" fill=\"none\" stroke=\"#2a5d9a\"/>",
	outlineView: `${B(2, 3, 12, 1, 0, I)}<rect x="1.5" y="2" width="1.5" height="1.5" fill="${k}"/>${B(5, 6.5, 9, 1, 0, L)}${B(5, 9.5, 9, 1, 0, L)}${B(2, 13, 12, 1, 0, I)}<rect x="1.5" y="12" width="1.5" height="1.5" fill="${k}"/>`,
	read: `<path d="M1.5 3.5c2-1 4.5-1 6.5.5v10c-2-1.5-4.5-1.5-6.5-.5zM14.5 3.5c-2-1-4.5-1-6.5.5v10c2-1.5 4.5-1.5 6.5-.5z" fill="#fff" stroke="${k}"/>${B(3, 6, 3.5, 3, 2, L)}${B(9.5, 6, 3.5, 3, 2, L)}`,
	thumbnails: `<rect x="1.5" y="1.5" width="5" height="6" fill="#fff" stroke="#556"/><rect x="1.5" y="8.5" width="5" height="6" fill="#fff" stroke="#556"/>${W(9, 3, 6, 6, 2)}`,
	fullScreen: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><path d="M3.5 7V4.5H6M10 4.5h2.5V7M12.5 9v2.5H10M6 11.5H3.5V9" fill="none" stroke="${k}" stroke-width="1.3"/>`,
	stylesPane: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${z(2.5, 9, "A", 8, k)}${z(8, 9, "a", 8, P, "normal")}${B(3, 12, 10, 1, 0, L)}`,
	reveal: `${z(1, 11, "A", 11, I)}<circle cx="11" cy="9" r="3" fill="${j}" stroke="${I}"/><path d="M13 11.2l2 2.3" stroke="${I}" stroke-width="1.8"/>`,
	research: `<path d="M2 3c1.8-.8 3.8-.8 5.5.4V14c-1.7-1.2-3.7-1.2-5.5-.4z" fill="#fff" stroke="${k}"/><circle cx="11" cy="7" r="3" fill="${j}" stroke="${I}"/><path d="M13 9.2l2 2.5" stroke="${I}" stroke-width="1.8"/>`,
	wordCount: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/>${z(3, 11, "123", 7, k)}`,
	sortAsc: `${z(1, 7, "A", 6.5, k)}${z(1, 15, "Z", 6.5, k)}<path d="M12 2.5v11M9.5 11l2.5 2.6 2.5-2.6" fill="none" stroke="${I}" stroke-width="1.3"/>`,
	sortDesc: `${z(1, 7, "Z", 6.5, k)}${z(1, 15, "A", 6.5, k)}<path d="M12 2.5v11M9.5 11l2.5 2.6 2.5-2.6" fill="none" stroke="${I}" stroke-width="1.3"/>`,
	autoSum: `<path d="M12.5 3.5v-1h-9L8 8l-4.5 5.5h9v-1" fill="none" stroke="${I}" stroke-width="1.6"/>`,
	tableAutoFormat: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#3a5a8c"/><rect x="2" y="3" width="12" height="2.5" fill="#3a5a8c"/><rect x="2" y="8.3" width="12" height="2.5" fill="${j}"/><path d="M1.5 5.5h13M1.5 8.3h13M1.5 11h13M6 2.5v11M10 2.5v11" stroke="#3a5a8c"/>`,
	tableProps: `<rect x="1.5" y="2.5" width="11" height="10" fill="#fff" stroke="#3a5a8c"/><path d="M1.5 5.5h11M1.5 9h11M6 2.5v10" stroke="#3a5a8c"/><circle cx="12" cy="12" r="3" fill="${M}" stroke="${N}"/>`,
	deleteTable: `<rect x="1.5" y="2.5" width="11" height="10" fill="#fff" stroke="#3a5a8c"/><path d="M1.5 6h11M1.5 9.5h11M6 2.5v10" stroke="#3a5a8c"/><path d="M9.5 9.5l5 5M14.5 9.5l-5 5" stroke="${P}" stroke-width="1.8"/>`,
	textDir: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/>${z(3, 11, "A", 9, k)}<path d="M12 3.5v9M10 10.5l2 2.2 2-2.2" fill="none" stroke="${I}" stroke-width="1.2"/>`,
	eraser: "<path d=\"M2 11l6.5-7.5 5 4.3L9 13.5H5z\" fill=\"#f4b6c8\" stroke=\"#a03a5a\"/><path d=\"M5 13.5L2 11l3-3.4 5 4.3-1 1.6\" fill=\"#fff\" stroke=\"#a03a5a\"/>",
	demoteBody: `<path d="M2 3.5h5M2 7.5h5" stroke="${I}"/><path d="M9 5.5h5.5M12 3l2.5 2.5L12 8" fill="none" stroke="${F}" stroke-width="1.6"/>${B(2, 12, 12, 1, 0, L)}`,
	promoteH1: `<path d="M8 3h6M8 6.5h6" stroke="${I}"/><path d="M6.5 4.7H1.5M4 2.2L1.5 4.7 4 7.2" fill="none" stroke="${F}" stroke-width="1.6"/>${z(1, 15, "H1", 6.5, k)}`,
	updateTOC: `${U()}${W(4, 4, 8, 4, 2)}<path d="M11.5 9.5a3 3 0 11-3-.2M8.5 7.5v2h2" fill="none" stroke="${F}" stroke-width="1.3"/>`,
	gotoTOC: `${U()}${B(4, 4, 8, 1, 0, k)}${W(5, 7, 7, 3, 2)}<path d="M4 7l-1.5 1.5L4 10" fill="none" stroke="${P}"/>`,
	envelope: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M1.5 3.5L8 9l6.5-5.5" fill="none" stroke="#556"/><rect x="11" y="4.5" width="2.5" height="2.5" fill="${P}"/>`,
	mail: `<rect x="1.5" y="3.5" width="13" height="9" fill="#ffefb3" stroke="${N}"/><path d="M1.5 3.5L8 9l6.5-5.5" fill="none" stroke="${N}"/>`,
	labels: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><rect x="3" y="3" width="4.5" height="3" rx="1" fill="${j}" stroke="${k}"/><rect x="8.5" y="3" width="4.5" height="3" rx="1" fill="${j}" stroke="${k}"/><rect x="3" y="7.5" width="4.5" height="3" rx="1" fill="${j}" stroke="${k}"/><rect x="8.5" y="7.5" width="4.5" height="3" rx="1" fill="${j}" stroke="${k}"/>`,
	mailMerge: `${R(1, 1, 10, 12)}<rect x="6.5" y="7.5" width="8" height="6" fill="#ffefb3" stroke="${N}"/><path d="M6.5 7.5l4 3.2 4-3.2" fill="none" stroke="${N}"/>`,
	mmMain: `${U()}${W(4, 5, 8, 4, 2)}<rect x="9" y="11" width="5" height="4" fill="${M}" stroke="${N}"/>`,
	mmRecipients: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><path d="M1.5 5.5h13M1.5 8.5h13M1.5 11h13M6 2.5v11" stroke="#99a"/><circle cx="3.6" cy="4" r=".9" fill="${k}"/>`,
	mmAddress: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/>${B(5, 7, 7, 3, 1.8, k)}`,
	mmGreeting: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/>${z(3, 11, "Dear", 5.5, k)}`,
	mmField: `<rect x="1.5" y="4.5" width="13" height="7" fill="${j}" stroke="${k}"/>${z(2.5, 10.2, "«»", 7, k, "normal")}`,
	mmView: `<rect x="1.5" y="4.5" width="13" height="7" fill="#fff" stroke="#556"/>${z(2.5, 10.4, "ABC", 6, k)}`,
	mmMergeNew: `${R(1, 1, 10, 12)}${R(5, 3, 10, 12)}<path d="M7 9h5M9.5 6.5v5" stroke="${F}" stroke-width="1.5"/>`,
	mmMergePrint: `<rect x="3.5" y="1.5" width="9" height="5" fill="#fff" stroke="#666"/><rect x="1.5" y="6.5" width="13" height="6" rx="1" fill="#b9c3cf" stroke="#555"/><rect x="3.5" y="10.5" width="9" height="4" fill="#ffefb3" stroke="${N}"/>`,
	templates: `${R(1, 1, 10, 12)}${R(5, 3, 10, 12)}<rect x="7" y="6" width="6" height="2" fill="${k}"/>${B(7, 10, 6, 2, 2, L)}`,
	sample: `${U()}${B(4, 4, 8, 1, 0, k)}${W(4, 7, 8, 3, 2)}`,
	excel: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#1e7145\"/><path d=\"M1.5 5.5h13M1.5 9.5h13M5.5 1.5v13M10 1.5v13\" stroke=\"#7cb68f\"/><rect x=\"2\" y=\"2\" width=\"3.5\" height=\"3.5\" fill=\"#1e7145\"/>",
	drawing: `<rect x="1.5" y="6.5" width="7" height="7" fill="${j}" stroke="${k}"/><circle cx="10.5" cy="5.5" r="4" fill="${M}" stroke="${N}"/>`,
	permission: `<rect x="3.5" y="7.5" width="9" height="7" rx="1" fill="${M}" stroke="${N}"/><path d="M5.5 7.5V5a2.5 2.5 0 015 0v2.5" fill="none" stroke="#555" stroke-width="1.4"/>`,
	question: `<circle cx="8" cy="8" r="6.5" fill="#2a64c9" stroke="#163f86"/>${z(5.2, 12, "?", 10, "#fff")}`,
	info: `<circle cx="8" cy="8" r="6.5" fill="#2a64c9" stroke="#163f86"/>${z(6.5, 12.5, "i", 10, "#fff", "bold", "italic")}`,
	warn: `<path d="M8 1.5l7 12.5H1z" fill="${M}" stroke="${N}"/>${z(6.6, 12.5, "!", 9, I)}`,
	error: `<circle cx="8" cy="8" r="6.5" fill="${P}" stroke="#8a1b12"/><path d="M5.3 5.3l5.4 5.4M10.7 5.3l-5.4 5.4" stroke="#fff" stroke-width="1.8"/>`,
	firstLine: "<path d=\"M3 2h10L8 7z\" fill=\"#e8eef9\" stroke=\"#556\"/>",
	textWrap: `<path d="M1 2.5h14M1 5.5h4M1 8.5h4M1 11.5h4M1 14.5h14M11 5.5h4M11 8.5h4M11 11.5h4" stroke="#7a8aa6"/><rect x="6" y="4.5" width="4" height="8" fill="${M}" stroke="${N}"/>`,
	onePage: `${R(3, 1, 10, 14)}${W(5, 5, 6, 5, 2)}`,
	multiPage: "<rect x=\"1.5\" y=\"1.5\" width=\"6\" height=\"6\" fill=\"#fff\" stroke=\"#5a6f8f\"/><rect x=\"8.5\" y=\"1.5\" width=\"6\" height=\"6\" fill=\"#fff\" stroke=\"#5a6f8f\"/><rect x=\"1.5\" y=\"8.5\" width=\"6\" height=\"6\" fill=\"#fff\" stroke=\"#5a6f8f\"/><rect x=\"8.5\" y=\"8.5\" width=\"6\" height=\"6\" fill=\"#fff\" stroke=\"#5a6f8f\"/>",
	shrink: `${R(1, 1, 10, 12)}<path d="M9 9.5l5 5M14 11.5v3h-3" fill="none" stroke="${k}" stroke-width="1.4"/><path d="M3 4.5h5M3 6.5h5M3 8.5h3" stroke="#7a8aa6"/>`
});
var G = (e, t, n, r, i, a, o) => {
	let s = `<rect x="${e + .5}" y="${t + .5}" width="${n}" height="${r}" fill="#fff" stroke="${o || "#5a6f8f"}"/>`;
	for (let a = 1; a < i; a++) s += `<path d="M${e + .5} ${t + .5 + r * a / i}h${n}" stroke="#9fb0cc"/>`;
	for (let i = 1; i < a; i++) s += `<path d="M${e + .5 + n * i / a} ${t + .5}v${r}" stroke="#9fb0cc"/>`;
	return s;
};
Object.assign(H, {
	mergeCenter: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/>${z(5.2, 11, "a", 8, I, "bold")}<path d="M1.5 8h2.5M12 8h2.5M3 6.5L4.5 8 3 9.5M13 6.5L11.5 8 13 9.5" fill="none" stroke="${k}"/>`,
	currency: `${z(3.5, 13, "$", 13, "#2a6a2a", "bold")}`,
	percent: `${z(1.5, 12.5, "%", 12, I, "bold")}`,
	comma: `${z(5.5, 10, ",", 16, I, "bold")}`,
	incDecimal: `${z(0, 7, ".0", 6.5, I, "bold")}${z(5, 15, ".00", 6.5, I, "bold")}<path d="M10 3.5h5M13 2l2 1.5-2 1.5" fill="none" stroke="${k}" stroke-width="1.2"/>`,
	decDecimal: `${z(0, 7, ".00", 6.5, I, "bold")}${z(7, 15, ".0", 6.5, I, "bold")}<path d="M1 12h5M4 10.5L6 12l-2 1.5" fill="none" stroke="${k}" stroke-width="1.2"/>`,
	fx: "<text x=\"1\" y=\"12.5\" font-size=\"13\" font-family=\"Times New Roman,Tinos,serif\" font-style=\"italic\" fill=\"#1a3f8a\">f</text><text x=\"6.5\" y=\"12.5\" font-size=\"10.5\" font-family=\"Times New Roman,Tinos,serif\" font-style=\"italic\" fill=\"#1a3f8a\">x</text>",
	filter: `<path d="M1.5 2.5h13l-5 6v5l-3 1.5v-6.5z" fill="${j}" stroke="${k}"/>`,
	filterOn: "<path d=\"M1.5 2.5h13l-5 6v5l-3 1.5v-6.5z\" fill=\"#ffd36b\" stroke=\"#a07c08\"/>",
	freeze: `${G(1, 1, 13, 13, 4, 4)}<path d="M1.5 5.5h13M5.5 1.5v13" stroke="#000" stroke-width="1.6"/>`,
	split: `${G(1, 1, 13, 13, 4, 4)}<path d="M1.5 8h13M8 1.5v13" stroke="#6a6a6a" stroke-width="2"/>`,
	insertRows: `${G(1, 1, 13, 13, 3, 3)}<rect x="2" y="6" width="12" height="4" fill="#ffd36b" stroke="#a07c08"/>`,
	insertCols: `${G(1, 1, 13, 13, 3, 3)}<rect x="6" y="2" width="4" height="12" fill="#ffd36b" stroke="#a07c08"/>`,
	insertCells: `${G(1, 1, 13, 13, 3, 3)}<rect x="5.8" y="5.8" width="4.6" height="4.6" fill="#ffd36b" stroke="#a07c08"/>`,
	insertSheet: `<path d="M2.5 1.5h8l3 3v10h-11z" fill="#fff" stroke="#3a7a3a"/>${G(4, 6, 8, 6, 2, 2, "#3a7a3a")}<path d="M12 0.5v4M10 2.5h4" stroke="#d33" stroke-width="1.4"/>`,
	deleteSheet: `<path d="M2.5 1.5h8l3 3v10h-11z" fill="#fff" stroke="#3a7a3a"/>${G(4, 6, 8, 6, 2, 2, "#3a7a3a")}<path d="M9 9l5 5M14 9l-5 5" stroke="#d33" stroke-width="1.6"/>`,
	formatCells: `${G(1, 1, 13, 13, 3, 3)}<rect x="5.8" y="5.8" width="4.6" height="4.6" fill="${A}"/>`,
	protect: "<rect x=\"3.5\" y=\"7.5\" width=\"9\" height=\"7\" rx=\"1\" fill=\"#e8c048\" stroke=\"#8a6a10\"/><path d=\"M5.5 7.5v-2a2.5 2.5 0 015 0v2\" fill=\"none\" stroke=\"#555\" stroke-width=\"1.5\"/>",
	tracePrec: `<circle cx="3.5" cy="4" r="2" fill="${A}"/><path d="M5 5.2l7 6" stroke="${k}" stroke-width="1.3"/><path d="M12.5 12.5l-3.4-.6 1.5-2.2z" fill="${k}"/>${G(10, 10, 5, 5, 1, 1)}`,
	traceDep: `${G(1, 1, 5, 5, 1, 1)}<path d="M5.5 5.5l6 6" stroke="${k}" stroke-width="1.3"/><circle cx="12.5" cy="12.5" r="2" fill="${A}"/><path d="M11.8 11.8l-3.2-.8 1-2.1z" fill="${k}"/>`,
	removeArrows: `<path d="M2 4l9 9" stroke="${k}" stroke-width="1.3"/><path d="M11.5 13.5l-3.2-.6 1.5-2.2z" fill="${k}"/><path d="M8 2l6 6M14 2L8 8" stroke="#d33" stroke-width="1.5"/>`,
	circleInvalid: "<rect x=\"4\" y=\"5.5\" width=\"8\" height=\"5\" fill=\"#fff\" stroke=\"#889\"/><ellipse cx=\"8\" cy=\"8\" rx=\"7\" ry=\"4.5\" fill=\"none\" stroke=\"#e00\" stroke-width=\"1.3\"/>",
	clearCircles: `<ellipse cx="7" cy="8" rx="6" ry="4" fill="none" stroke="#e00" stroke-width="1.2"/><path d="M10 10l5 5M15 10l-5 5" stroke="${k}" stroke-width="1.6"/>`,
	traceError: `<circle cx="8" cy="8" r="6" fill="#ffe1df" stroke="#d33"/>${z(6.3, 12, "!", 10, "#d33", "bold")}`,
	evaluate: `${z(.5, 11, "(fx)", 7, "#1a3f8a", "bold")}<path d="M3 13.5h10" stroke="${k}"/>`,
	watch: "<circle cx=\"8\" cy=\"8\" r=\"6\" fill=\"#fff\" stroke=\"#555\"/><path d=\"M8 8V4M8 8h3\" stroke=\"#000\" stroke-width=\"1.3\"/><circle cx=\"8\" cy=\"8\" r=\".9\" fill=\"#000\"/>",
	textToCols: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#5a6f8f"/><path d="M8 2.5v11" stroke="${k}" stroke-dasharray="1.5 1"/>${z(2.5, 10, "ab", 6.5, I, "normal")}${z(9.5, 10, "cd", 6.5, I, "normal")}`,
	subtotal: `${G(1, 1, 13, 13, 4, 2)}${z(7.6, 14, "Σ", 6.5, "#d33", "bold")}`,
	validation: `${G(1, 3, 10, 9, 2, 1)}<path d="M9 9.5l2 2.5 4-6" fill="none" stroke="${F}" stroke-width="1.8"/>`,
	goalSeek: "<circle cx=\"8\" cy=\"8\" r=\"6\" fill=\"#fff\" stroke=\"#d33\"/><circle cx=\"8\" cy=\"8\" r=\"3.5\" fill=\"#fff\" stroke=\"#d33\"/><circle cx=\"8\" cy=\"8\" r=\"1.3\" fill=\"#d33\"/>",
	chartWizard: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#fff\" stroke=\"#888\"/><rect x=\"3\" y=\"8\" width=\"2.6\" height=\"6\" fill=\"#9999ff\" stroke=\"#336\"/><rect x=\"6.6\" y=\"4\" width=\"2.6\" height=\"10\" fill=\"#993366\" stroke=\"#336\"/><rect x=\"10.2\" y=\"6\" width=\"2.6\" height=\"8\" fill=\"#ffffcc\" stroke=\"#336\"/><path d=\"M12 0.8l.8 1.6 1.7.2-1.2 1.2.3 1.7-1.6-.8-1.6.8.3-1.7-1.2-1.2 1.7-.2z\" fill=\"#f5c842\" stroke=\"#9a7a12\" stroke-width=\".5\"/>",
	calcNow: "<rect x=\"2.5\" y=\"1.5\" width=\"11\" height=\"13\" rx=\"1\" fill=\"#dfe6f1\" stroke=\"#5a6f8f\"/><rect x=\"4\" y=\"3\" width=\"8\" height=\"3\" fill=\"#fff\" stroke=\"#5a6f8f\"/><path d=\"M4.5 8.5h2M8.5 8.5h3M4.5 11h2M8.5 11h3\" stroke=\"#555\" stroke-width=\"1.4\"/>",
	nameBox: `<rect x="1.5" y="4.5" width="13" height="7" fill="#fff" stroke="#5a6f8f"/>${z(3, 10.5, "A1", 6, I, "bold")}`,
	autoFilter: `<path d="M1.5 2.5h13l-5 6v5l-3 1.5v-6.5z" fill="${j}" stroke="${k}"/>`,
	sortDlg: `${z(.5, 7, "A", 6.5, k)}${z(.5, 15, "Z", 6.5, k)}<rect x="8" y="2" width="7" height="12" fill="#fff" stroke="#5a6f8f"/><path d="M9 5h5M9 8h5M9 11h5" stroke="#9fb0cc"/>`,
	pivot: `${G(1, 1, 13, 13, 3, 3)}<rect x="1.5" y="1.5" width="13" height="4" fill="${j}"/><rect x="1.5" y="1.5" width="4" height="13" fill="${j}"/>`,
	dataForm: "<rect x=\"1.5\" y=\"1.5\" width=\"13\" height=\"13\" fill=\"#ECE9D8\" stroke=\"#5a6f8f\"/><rect x=\"6\" y=\"3.5\" width=\"7\" height=\"2.5\" fill=\"#fff\" stroke=\"#7f9db9\"/><rect x=\"6\" y=\"7\" width=\"7\" height=\"2.5\" fill=\"#fff\" stroke=\"#7f9db9\"/><rect x=\"6\" y=\"10.5\" width=\"7\" height=\"2.5\" fill=\"#fff\" stroke=\"#7f9db9\"/><path d=\"M3 4.8h2M3 8.3h2M3 11.8h2\" stroke=\"#555\"/>",
	pageBreak: `${R(2, 0, 12, 7)}${R(2, 9, 12, 7)}<path d="M0.5 8h15" stroke="${k}" stroke-dasharray="2 1"/>`,
	pageBreakView: `${R(1, 1, 14, 14)}<path d="M1.5 8h13M8 1.5v13" stroke="${k}" stroke-width="1.5" stroke-dasharray="3 1.5"/>`,
	normalGrid: `${G(1, 1, 13, 13, 4, 3)}`,
	showFormulas: `${G(1, 1, 13, 13, 2, 2)}${z(2.2, 7, "=", 6, k, "bold")}`,
	tabColor: "<path d=\"M1.5 4.5h9l3 4-3 4h-9z\" fill=\"#fff\" stroke=\"#555\"/><rect x=\"1\" y=\"13\" width=\"14\" height=\"2.5\" fill=\"var(--icon-swatch,#3a6ad6)\"/>",
	bordersBottomDouble: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 12.5h14M1 14.5h14" stroke="${I}"/>`,
	bordersThickBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 14h14" stroke="${I}" stroke-width="2"/>`,
	bordersTopBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 1.5h14M1 14.5h14" stroke="${I}"/>`,
	bordersTopThickBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 1.5h14" stroke="${I}"/><path d="M1 14h14" stroke="${I}" stroke-width="2"/>`,
	bordersTopDoubleBottom: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#b5b5b5" stroke-dasharray="1 1"/><path d="M1 1.5h14M1 12.5h14M1 14.5h14" stroke="${I}"/>`,
	bordersThickBox: `<rect x="2" y="2" width="12" height="12" fill="#fff" stroke="${I}" stroke-width="2"/>`,
	drawBorder: `<path d="M3 13l8-8 2 2-8 8H3z" fill="#fff" stroke="${I}"/><rect x="1.5" y="1.5" width="6" height="6" fill="none" stroke="${I}"/>`,
	sheetIcon: `<path d="M2.5 1.5h8l3 3v10h-11z" fill="#fff" stroke="#3a7a3a"/>${G(4, 5, 8, 8, 3, 2, "#3a7a3a")}`,
	rowHeight: `${G(3, 1, 11, 13, 3, 1)}<path d="M1.5 3v10M0.5 4.5L1.5 3l1 1.5M0.5 11.5l1 1.5 1-1.5" fill="none" stroke="${k}"/>`,
	colWidth: `${G(1, 3, 13, 11, 1, 3)}<path d="M3 1.5h10M4.5 0.5L3 1.5l1.5 1M11.5 0.5l1.5 1-1.5 1" fill="none" stroke="${k}"/>`,
	hyperlinkCell: `<path d="M6 10l4-4" stroke="${k}" stroke-width="1.6"/><path d="M7 5l1.5-1.5a2.5 2.5 0 013.5 3.5L10.5 8.5M9 11l-1.5 1.5a2.5 2.5 0 01-3.5-3.5L5.5 7.5" fill="none" stroke="#555" stroke-width="1.4"/>`,
	wrapText: `${B(2, 3, 12, 1, 0)}<path d="M2 7.5h9a2 2 0 010 4H8" fill="none" stroke="${I}"/><path d="M9 10l-1.5 1.5L9 13" fill="none" stroke="${I}"/>${B(2, 13, 5, 1, 0)}`,
	orientation: `${z(2, 14, "ab", 7, I, "normal")}<path d="M6 12L13 3" stroke="${k}" stroke-width="1.3"/><path d="M13.5 2.3l-.3 3-2.4-1.6z" fill="${k}"/>`
}), Object.assign(H, {
	bookmark: `${U()}<path d="M8.5 1.5v6.5l1.6-1.5 1.6 1.5V1.5z" fill="${A}" stroke="${k}" stroke-linejoin="round"/>`,
	crossRef: `${U()}${W(4, 4.5, 7, 2, 2.5)}${V("M4.5 11.5h6M8.5 9.5l2 2-2 2")}`,
	field: `<rect x="1.5" y="4.5" width="13" height="7" fill="#e4e4e4" stroke="${L}"/>${z(3.4, 10.4, "{ }", 6.5, I)}`,
	object: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><rect x="4.5" y="5.5" width="7" height="5" fill="${j}" stroke="${k}"/><path d="M4.5 10.5l2.5-3 1.5 1.5 1-1 2 2.5" fill="none" stroke="${F}"/>`,
	insertFile: `${R(4, 1, 11, 14)}${W(6, 5, 6, 3, 2.5)}${V("M0.8 10h5M4 8l2 2-2 2")}`,
	themes: `<rect x="1.5" y="1.5" width="13" height="13" rx="1.5" fill="#fff" stroke="#556"/><rect x="3" y="3" width="4.5" height="4.5" fill="${A}"/><rect x="8.5" y="3" width="4.5" height="4.5" fill="${F}"/><rect x="3" y="8.5" width="4.5" height="4.5" fill="${M}"/><rect x="8.5" y="8.5" width="4.5" height="4.5" fill="${P}"/>`,
	watermark: `${U()}<path d="M4.5 12l7-8" stroke="#b9c7df" stroke-width="2.4" stroke-linecap="round"/>`,
	hyphenation: `${z(.8, 11, "ab", 7, I, "normal")}<path d="M9.5 8.5h2.5" stroke="${k}" stroke-width="1.6"/>${z(12.4, 11, "c", 7, I, "normal")}`,
	tabStops: `<rect x="1.5" y="4.5" width="13" height="7" fill="#fff" stroke="#556"/><path d="M4 6v3.5h2.5M10 6v3.5h2.5" fill="none" stroke="${I}" stroke-width="1.2"/>`,
	toc: `${U()}<path d="M4 4.5h4M4 7.5h5M5 10.5h4" stroke="${I}"/><path d="M9 4.5h2.5M10 7.5h1.5M9.5 10.5h2" stroke="${L}" stroke-dasharray="0.7 0.8"/>`,
	endnote: `${U()}${W(4, 4, 8, 3, 2)}<path d="M4 10.5h4" stroke="${I}"/>${z(4, 14.2, "i", 5, k)}${B(6.5, 13, 5, 1, 0, L)}`,
	caption: `<rect x="2.5" y="1.5" width="11" height="8" fill="${j}" stroke="${k}"/><path d="M4 8l2.5-3 2 2 1.5-1.5 2 2.5" fill="none" stroke="${F}"/><path d="M3 12.5h10M3 14.5h6" stroke="${I}"/>`,
	thesaurus: `<path d="M2.5 1.5h9.5v11H4a1.5 1.5 0 0 0-1.5 1.5z" fill="${j}" stroke="${k}"/><path d="M2.5 14a1.5 1.5 0 0 1 1.5-1.5h8v2H4a1.5 1.5 0 0 1-1.5-.5" fill="#fff" stroke="${k}"/>${z(5, 9.5, "A", 6.5, k)}`,
	language: `<circle cx="8" cy="8" r="6.2" fill="${j}" stroke="${k}"/><path d="M1.8 8h12.4M8 1.8c-2.6 3.2-2.6 9.2 0 12.4M8 1.8c2.6 3.2 2.6 9.2 0 12.4M3 4.8h10M3 11.2h10" fill="none" stroke="${k}" stroke-width=".8"/>`,
	compare: `${R(1, 1, 9, 11)}${R(6, 4, 9, 11)}${W(8, 8, 4.5, 3, 2)}`,
	newWindow: `<rect x="1.5" y="2.5" width="11" height="9" fill="#fff" stroke="#556"/><path d="M1.5 4h11" stroke="${A}" stroke-width="2"/><circle cx="12" cy="12" r="3.3" fill="${F}"/><path d="M12 10v4M10 12h4" stroke="#fff" stroke-width="1.3"/>`,
	arrangeAll: `<rect x="1.5" y="1.5" width="13" height="6" fill="#fff" stroke="#556"/><path d="M1.5 2.8h13" stroke="${A}" stroke-width="1.6"/><rect x="1.5" y="8.5" width="13" height="6" fill="#fff" stroke="#556"/><path d="M1.5 9.8h13" stroke="${A}" stroke-width="1.6"/>`,
	macros: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><path d="M6 5.2v5.6L11 8z" fill="${F}" stroke="#1f6f28" stroke-linejoin="round"/>`,
	headingRows: `<rect x="1.5" y="2.5" width="13" height="11" fill="#fff" stroke="#556"/><rect x="2" y="3" width="12" height="3" fill="${A}"/><path d="M1.5 9.5h13M6 6v7.5M10 6v7.5" stroke="#556" stroke-width=".8"/>`,
	selectTable: `<rect x="2.5" y="3.5" width="11" height="9" fill="#fff" stroke="#556"/><path d="M2.5 6.5h11M2.5 9.5h11M6.5 3.5v9M10 3.5v9" stroke="#556" stroke-width=".7"/><rect x="0.5" y="1.5" width="15" height="13" fill="none" stroke="${k}" stroke-dasharray="1.5 1"/>`,
	splitTable: `<rect x="1.5" y="1.5" width="13" height="5" fill="#fff" stroke="#556"/><rect x="1.5" y="9.5" width="13" height="5" fill="#fff" stroke="#556"/><path d="M6 1.5v5M10 1.5v5M6 9.5v5M10 9.5v5" stroke="#556" stroke-width=".7"/><path d="M0.5 8h15" stroke="${P}" stroke-dasharray="1.5 1"/>`,
	autofit: `<rect x="1.5" y="3.5" width="13" height="9" fill="#fff" stroke="#556"/><path d="M6 3.5v9M10 3.5v9" stroke="#556" stroke-width=".7"/>${V("M3 8h10M4.5 6.5L3 8l1.5 1.5M11.5 6.5L13 8l-1.5 1.5")}`,
	condFormat: `<rect x="1.5" y="1.5" width="13" height="13" fill="#fff" stroke="#556"/><path d="M1.5 5.5h13M1.5 10h13M6 1.5v13" stroke="#556" stroke-width=".7"/><rect x="7" y="2.5" width="6.5" height="2.2" fill="${F}"/><rect x="7" y="6.8" width="3.5" height="2.2" fill="${M}"/><rect x="7" y="11.2" width="5" height="2.2" fill="${P}"/>`,
	tableToText: `<rect x="1.5" y="1.5" width="6" height="6" fill="#fff" stroke="#556"/><path d="M4.5 1.5v6M1.5 4.5h6" stroke="#556" stroke-width=".7"/>${V("M8.5 4.5h3M10.5 3l1.5 1.5-1.5 1.5")}${B(3, 10.5, 11, 3, 2)}`
}), H.ct_table = H.table, H.ct_chart = H.chart, H.ct_clipart = H.clipart, H.ct_picture = H.picture, H.ct_diagram = H.diagram, H.ct_media = H.movie, H.resetPicture = `${H.picture}<path d="M11.5 1.5a3.5 3.5 0 103.5 3.5" fill="none" stroke="${P}" stroke-width="1.3"/>`;
var lt = {
	raw: H,
	get(e, t) {
		let n = H[e];
		if (n == null) return "";
		let r = t || 16;
		return `<svg class="ico" width="${r}" height="${r}" viewBox="0 0 16 16" aria-hidden="true" focusable="false">${n}</svg>`;
	},
	app(e) {
		let t = e || 16;
		return `<svg class="appico" width="${t}" height="${t}" viewBox="0 0 16 16" aria-hidden="true">${R(2, 1, 12, 14)}${B(4.5, 5, 7, 4, 2, A)}</svg>`;
	},
	add(e) {
		Object.assign(H, e);
	},
	kit: {
		page: R,
		txt: z,
		lines: B,
		arrow: V,
		pg: U,
		tl: W,
		cellGrid: G,
		B: k,
		B2: A,
		LB: j,
		Y: M,
		YD: N,
		R: P,
		G: F,
		K: I,
		GR: L
	}
}, ut = (e, t) => lt.get(e, t), dt = "vibeoffice.look";
function ft() {
	try {
		let e = localStorage.getItem(dt);
		if (e === "paper" || e === "paper2016") return e;
	} catch {}
	return "classic";
}
function pt(e) {
	try {
		localStorage.setItem(dt, e);
	} catch {}
}
function mt(e) {
	let t = m(e || ft()), n = m(t.value === "paper2016" ? "ribbon" : "bars");
	return x(t, (e) => {
		n.value = e === "paper2016" ? "ribbon" : "bars", pt(e);
	}), {
		look: t,
		layout: n
	};
}
// ../voffice-shared/src/ui/VoMenu.vue?vue&type=script&setup=true&lang.ts
var ht = {
	key: 0,
	class: "m-sep"
}, gt = {
	key: 1,
	class: "m-head"
}, _t = ["onMouseenter", "onClick"], vt = ["innerHTML"], yt = { class: "m-lbl" }, bt = { class: "m-key" }, xt = { class: "m-sub" }, St = /* @__PURE__ */ s({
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
		}), ee = m({
			x: g.x,
			y: g.y
		}), ne = (e) => !e.disabled && !e.sep && !e.head;
		function re(e) {
			let t = g.items[e];
			t && ne(t) && (t.sub?.length ? ie(e) : (y("close"), t.run?.()));
		}
		function ie(e) {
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
		function ae(e) {
			x.value = e;
			let t = g.items[e];
			t?.sub?.length && !t.disabled ? ie(e) : S.value = -1;
		}
		function oe(e) {
			let t = g.items.length;
			if (e.key === "Escape") y("close"), e.stopPropagation();
			else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
				let n = e.key === "ArrowDown" ? 1 : -1, r = x.value;
				for (let e = 0; e < t && (r = (r + n + t) % t, !ne(g.items[r])); e++);
				x.value = r, S.value = -1, e.preventDefault();
			} else e.key === "Enter" || e.key === " " ? (re(x.value), e.preventDefault()) : e.key === "ArrowRight" ? (g.items[x.value]?.sub?.length && ie(x.value), e.preventDefault()) : e.key === "ArrowLeft" && (y("close"), e.preventDefault());
		}
		function se(e) {
			b.value && !b.value.contains(e.target) && y("close");
		}
		f(async () => {
			await c();
			let e = b.value.getBoundingClientRect(), t = g.x, n = g.y;
			t + e.width > innerWidth - 4 && (t = Math.max(4, innerWidth - 4 - e.width)), n + e.height > innerHeight - 4 && (n = Math.max(4, g.y - e.height)), ee.value = {
				x: t,
				y: n
			}, b.value.focus(), document.addEventListener("mousedown", se, !0);
		}), d(() => document.removeEventListener("mousedown", se, !0));
		let ce = (e) => e.checked ? e.radio ? "●" : "✓" : "", le = t(() => (e) => e ? ut(e) : "");
		return (t, s) => {
			let c = _("VoMenu", !0);
			return p(), i("div", {
				ref_key: "el",
				ref: b,
				class: l(["menu", { "over-dlg": o.overDlg }]),
				tabindex: "-1",
				role: "menu",
				style: u({
					left: ee.value.x + "px",
					top: ee.value.y + "px"
				}),
				onKeydown: oe
			}, [(p(!0), i(e, null, h(o.items, (t, n) => (p(), i(e, { key: n }, [t.sep ? (p(), i("div", ht)) : t.head ? (p(), i("div", gt, v(t.head), 1)) : (p(), i("div", {
				key: 2,
				class: l(["m-item", {
					act: x.value === n,
					dis: t.disabled,
					bold: t.bold
				}]),
				role: "menuitem",
				onMouseenter: (e) => ae(n),
				onClick: te((e) => re(n), ["stop"])
			}, [
				a("span", { class: l(["m-ico", { on: t.checked && !t.icon }]) }, [t.icon ? (p(), i("span", {
					key: 0,
					innerHTML: le.value(t.icon)
				}, null, 8, vt)) : t.checked ? (p(), i("span", {
					key: 1,
					class: l(["m-check", { "m-radio": t.radio }])
				}, v(ce(t)), 3)) : r("", !0)], 2),
				a("span", yt, v(t.label), 1),
				a("span", bt, v(t.key || ""), 1),
				a("span", xt, v(t.sub?.length ? "▶" : ""), 1)
			], 42, _t))], 64))), 128)), S.value >= 0 && o.items[S.value]?.sub ? (p(), n(c, {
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
}), Ct = [
	"onClick",
	"onMouseenter",
	"onKeydown"
], wt = /* @__PURE__ */ s({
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
			onKeydown: ee((e) => u(t, e), ["enter"])
		}, v(e.label), 43, Ct))), 128)), o.value >= 0 ? (p(), n(St, {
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
}), Tt = { class: "toolbar" }, Et = {
	key: 0,
	class: "tb-grip"
}, Dt = {
	key: 0,
	class: "tb-sep"
}, Ot = [
	"value",
	"disabled",
	"readonly",
	"onFocus",
	"onKeydown",
	"onChange"
], kt = ["onClick"], At = {
	key: 0,
	class: "tb-split"
}, jt = ["title", "onClick"], Mt = ["innerHTML"], Nt = {
	key: 1,
	class: "tb-lbl"
}, Pt = ["onClick"], Ft = ["title", "onClick"], It = ["innerHTML"], Lt = {
	key: 1,
	class: "tb-lbl"
}, Rt = /* @__PURE__ */ s({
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
		let b = (e) => e ? ut(e) : "";
		return (m, x) => (p(), i("div", Tt, [
			t.grip === !1 ? r("", !0) : (p(), i("span", Et)),
			(p(!0), i(e, null, h(t.items, (t, n) => (p(), i(e, { key: n }, [t.kind === "sep" ? (p(), i("span", Dt)) : t.kind === "combo" ? (p(), i("div", {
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
			}, null, 40, Ot), a("button", {
				class: "combo-btn",
				tabindex: "-1",
				onClick: (e) => _(t, e)
			}, [...x[2] ||= [a("span", { class: "dd-arrow" }, null, -1)]], 8, kt)], 6)) : (p(), i(e, { key: 2 }, [t.menu?.length ? (p(), i("span", At, [a("button", {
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
			}, null, 8, Mt)) : r("", !0), t.label ? (p(), i("span", Nt, v(t.label), 1)) : r("", !0)], 10, jt), a("button", {
				class: "tb-dd",
				tabindex: "-1",
				onClick: (e) => f(t, e)
			}, [...x[3] ||= [a("span", { class: "dd-arrow" }, null, -1)]], 8, Pt)])) : (p(), i("button", {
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
			}, null, 8, It)) : r("", !0), t.label ? (p(), i("span", Lt, v(t.label), 1)) : r("", !0)], 10, Ft))], 64))], 64))), 128)),
			o.value ? (p(), n(St, {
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
}), zt = { class: "statusbar" }, Bt = ["title", "onClick"], Vt = /* @__PURE__ */ s({
	__name: "VoStatusBar",
	props: { cells: {} },
	setup(t) {
		return (n, r) => (p(), i("div", zt, [(p(!0), i(e, null, h(t.cells, (e, t) => (p(), i("div", {
			key: t,
			class: l(["sb-cell", {
				grow: e.grow,
				flag: e.flag,
				on: e.on,
				act: e.act
			}]),
			title: e.tip,
			onClick: (t) => e.run?.()
		}, v(e.text), 11, Bt))), 128)), g(n.$slots, "default")]));
	}
}), Ht = ["aria-label"], Ut = { class: "dlg-ttl" }, Wt = { class: "dlg-body" }, Gt = {
	key: 0,
	class: "dlg-foot"
}, Kt = /* @__PURE__ */ s({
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
			}, [a("span", Ut, v(e.title), 1), a("button", {
				class: "dlg-x",
				"aria-label": "Close",
				onClick: c[0] ||= (e) => n("close")
			}, "✕")], 32),
			a("div", Wt, [g(t.$slots, "default")]),
			t.$slots.foot ? (p(), i("div", Gt, [g(t.$slots, "foot")])) : r("", !0)
		], 12, Ht)], 2));
	}
}), qt = {
	class: "toast",
	role: "status"
}, Jt = /* @__PURE__ */ s({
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
		}), d(() => clearTimeout(a)), (t, n) => (p(), i("div", qt, [o(v(e.message), 1), g(t.$slots, "default")]));
	}
}), Yt = { class: "busy" }, Xt = { class: "busy-box" }, Zt = /* @__PURE__ */ s({
	__name: "VoBusy",
	props: { label: {} },
	setup(e) {
		return (t, n) => (p(), i("div", Yt, [a("div", Xt, [n[0] ||= a("span", { class: "busy-spin" }, null, -1), a("span", null, v(e.label || "Working…"), 1)])]));
	}
}), Qt = { class: "rb-bar" }, $t = { class: "rb-tabs" }, en = ["onClick"], tn = { class: "rb-panelwrap" }, nn = { class: "rb-groups" }, rn = {
	key: 0,
	class: "tb-sep"
}, an = {
	key: 1,
	class: "tb-split rb-large"
}, on = ["title", "onClick"], sn = ["innerHTML"], cn = {
	key: 1,
	class: "tb-lbl"
}, ln = ["onClick"], un = ["title", "onClick"], dn = ["innerHTML"], fn = {
	key: 1,
	class: "tb-lbl"
}, pn = {
	key: 2,
	class: "dd-arrow"
}, mn = { class: "rb-label" }, hn = ["onClick"], gn = /* @__PURE__ */ s({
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
		function ee(e) {
			e.disabled || e.run?.();
		}
		function te(e, t) {
			if (!e.menu?.length || e.disabled) return;
			let n = t.currentTarget.getBoundingClientRect();
			y.value = e.menu, b.value = {
				x: n.left,
				y: n.bottom
			}, x.value = !0, t.stopPropagation();
		}
		let ne = (e) => e ? ut(e, 24) : "", re = (e) => e.kind === "button";
		return (t, c) => (p(), i("div", { class: l(["ribbon", {
			collapsed: g.value,
			peek: _.value
		}]) }, [
			a("div", Qt, [a("div", $t, [a("button", {
				class: "rb-tab file",
				onClick: c[0] ||= (e) => C("file")
			}, "File"), (p(!0), i(e, null, h(s.tabs, (e) => (p(), i("button", {
				key: e.id,
				class: l(["rb-tab", {
					on: f.value === e.id,
					ctx: e.ctx
				}]),
				onClick: (t) => C(e.id)
			}, v(e.label), 11, en))), 128))]), a("button", {
				class: "rb-pin",
				title: "Collapse the ribbon",
				onClick: c[1] ||= (e) => {
					g.value = !g.value, _.value = !1;
				}
			}, "▴")]),
			a("div", tn, [S.value ? (p(), i("div", {
				key: 0,
				class: "rb-panel",
				onMouseleave: c[2] ||= (e) => _.value = !1
			}, [a("div", nn, [(p(!0), i(e, null, h(S.value.groups, (t) => (p(), i("div", {
				key: t.label,
				class: "rb-group"
			}, [a("div", { class: l(["rb-body", { "rb-col": t.rows }]) }, [(p(!0), i(e, null, h(t.items, (t, n) => (p(), i(e, { key: n }, [t.kind === "sep" ? (p(), i("span", rn)) : re(t) && t.menu?.length ? (p(), i("span", an, [a("button", {
				class: l(["tb-btn", {
					on: t.on,
					dis: t.disabled
				}]),
				title: t.tip || t.label,
				onClick: (e) => ee(t)
			}, [t.icon ? (p(), i("span", {
				key: 0,
				innerHTML: ne(t.icon)
			}, null, 8, sn)) : r("", !0), t.label ? (p(), i("span", cn, v(t.label), 1)) : r("", !0)], 10, on), a("button", {
				class: "tb-dd",
				onClick: (e) => te(t, e)
			}, [...c[4] ||= [a("span", { class: "dd-arrow" }, null, -1)]], 8, ln)])) : re(t) ? (p(), i("button", {
				key: 2,
				class: l(["tb-btn rb-large", {
					on: t.on,
					dis: t.disabled,
					"tb-drop": t.menu
				}]),
				title: t.tip || t.label,
				onClick: (e) => t.menu?.length ? te(t, e) : ee(t)
			}, [
				t.icon ? (p(), i("span", {
					key: 0,
					innerHTML: ne(t.icon)
				}, null, 8, dn)) : r("", !0),
				t.label ? (p(), i("span", fn, v(t.label), 1)) : r("", !0),
				t.menu?.length ? (p(), i("span", pn)) : r("", !0)
			], 10, un)) : r("", !0)], 64))), 128))], 2), a("div", mn, [o(v(t.label) + " ", 1), t.launch ? (p(), i("button", {
				key: 0,
				class: "rb-launch",
				onClick: (e) => t.launch()
			}, "⌄", 8, hn)) : r("", !0)])]))), 128))])], 32)) : r("", !0)]),
			x.value ? (p(), n(St, {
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
}), _n = { class: "tabs-head" }, vn = ["onClick"], yn = { class: "tabs-body" }, bn = { class: "field wide" }, xn = { class: "field wide" }, Sn = { class: "field wide" }, Cn = { class: "field wide" }, wn = { class: "field wide" }, Tn = { class: "field wide" }, En = { class: "field wide" }, Dn = ["placeholder"], On = { class: "field wide" }, kn = { class: "field wide" }, An = { class: "field wide" }, jn = { class: "field wide" }, Mn = { class: "ck" }, Nn = { class: "field wide" }, Pn = {
	key: 0,
	class: "field wide"
}, Fn = {
	key: 3,
	class: "field wide"
}, In = { class: "field wide" }, Ln = { class: "field wide" }, Rn = ["disabled"], zn = /* @__PURE__ */ s({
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
		function ee() {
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
		return (t, c) => (p(), n(Kt, {
			title: s.mode === "open" ? "Open from Online Location" : "Save to Online Location",
			width: 460,
			onClose: c[18] ||= (e) => d("close")
		}, {
			foot: S(() => [a("button", {
				class: "btn primary",
				disabled: !x.value,
				onClick: ee
			}, v(s.mode === "open" ? "Open" : "Save"), 9, Rn), a("button", {
				class: "btn",
				onClick: c[17] ||= (e) => d("close")
			}, "Cancel")]),
			default: S(() => [a("div", _n, [(p(!0), i(e, null, h(_.value, ([e, t]) => (p(), i("button", {
				key: e,
				class: l(["tab", { on: f.value === e }]),
				onClick: (t) => f.value = e
			}, v(t), 11, vn))), 128))]), a("div", yn, [f.value === "webdav" ? (p(), i(e, { key: 0 }, [
				a("div", bn, [c[19] ||= a("label", null, "URL", -1), C(a("input", {
					"onUpdate:modelValue": c[0] ||= (e) => g.value.url = e,
					type: "text",
					placeholder: "https://dav.example.com/files/report.docx",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.url]])]),
				a("div", xn, [c[20] ||= a("label", null, "Username", -1), C(a("input", {
					"onUpdate:modelValue": c[1] ||= (e) => g.value.username = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.username]])]),
				a("div", Sn, [c[21] ||= a("label", null, "Password", -1), C(a("input", {
					"onUpdate:modelValue": c[2] ||= (e) => g.value.password = e,
					type: "password",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.password]])]),
				a("div", Cn, [c[22] ||= a("label", null, "Bearer token", -1), C(a("input", {
					"onUpdate:modelValue": c[3] ||= (e) => g.value.token = e,
					type: "text",
					placeholder: "(instead of username/password)",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.token]])])
			], 64)) : f.value === "s3" ? (p(), i(e, { key: 1 }, [
				a("div", wn, [c[23] ||= a("label", null, "Endpoint", -1), C(a("input", {
					"onUpdate:modelValue": c[4] ||= (e) => g.value.endpoint = e,
					type: "text",
					placeholder: "https://s3.amazonaws.com",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.endpoint]])]),
				a("div", Tn, [c[24] ||= a("label", null, "Bucket", -1), C(a("input", {
					"onUpdate:modelValue": c[5] ||= (e) => g.value.bucket = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.bucket]])]),
				a("div", En, [c[25] ||= a("label", null, "Object key", -1), C(a("input", {
					"onUpdate:modelValue": c[6] ||= (e) => g.value.key = e,
					type: "text",
					placeholder: s.fileName || "documents/report.docx",
					style: { flex: "1" }
				}, null, 8, Dn), [[b, g.value.key]])]),
				a("div", On, [c[26] ||= a("label", null, "Region", -1), C(a("input", {
					"onUpdate:modelValue": c[7] ||= (e) => g.value.region = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.region]])]),
				a("div", kn, [c[27] ||= a("label", null, "Access key ID", -1), C(a("input", {
					"onUpdate:modelValue": c[8] ||= (e) => g.value.accessKeyId = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.accessKeyId]])]),
				a("div", An, [c[28] ||= a("label", null, "Secret key", -1), C(a("input", {
					"onUpdate:modelValue": c[9] ||= (e) => g.value.secretAccessKey = e,
					type: "password",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.secretAccessKey]])]),
				a("div", jn, [c[29] ||= a("label", null, "Session token", -1), C(a("input", {
					"onUpdate:modelValue": c[10] ||= (e) => g.value.sessionToken = e,
					type: "text",
					placeholder: "(optional)",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.sessionToken]])]),
				a("label", Mn, [C(a("input", {
					"onUpdate:modelValue": c[11] ||= (e) => g.value.forcePathStyle = e,
					type: "checkbox"
				}, null, 512), [[y, g.value.forcePathStyle]]), c[30] ||= o(" Path-style addressing (MinIO)", -1)])
			], 64)) : f.value === "presigned" ? (p(), i(e, { key: 2 }, [a("div", Nn, [c[31] ||= a("label", null, "GET URL", -1), C(a("input", {
				"onUpdate:modelValue": c[12] ||= (e) => g.value.url = e,
				type: "text",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.url]])]), s.mode === "save" ? (p(), i("div", Pn, [c[32] ||= a("label", null, "PUT URL", -1), C(a("input", {
				"onUpdate:modelValue": c[13] ||= (e) => g.value.putUrl = e,
				type: "text",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.putUrl]])])) : r("", !0)], 64)) : f.value === "http" ? (p(), i("div", Fn, [c[33] ||= a("label", null, "URL", -1), C(a("input", {
				"onUpdate:modelValue": c[14] ||= (e) => g.value.url = e,
				type: "text",
				placeholder: "https://example.com/report.docx",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.url]])])) : (p(), i(e, { key: 4 }, [a("div", In, [c[34] ||= a("label", null, "POST URL", -1), C(a("input", {
				"onUpdate:modelValue": c[15] ||= (e) => g.value.postUrl = e,
				type: "text",
				placeholder: "https://example.com/upload",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.postUrl]])]), a("div", Ln, [c[35] ||= a("label", null, "Form field", -1), C(a("input", {
				"onUpdate:modelValue": c[16] ||= (e) => g.value.field = e,
				type: "text",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.field]])])], 64)), c[36] ||= a("p", { class: "tp-note" }, "The server must allow this page's origin (CORS). Credentials stay in this page; nothing is sent anywhere else.", -1)])]),
			_: 1
		}, 8, ["title"]));
	}
});
// src/engine/model.ts
function Bn(e, t, n) {
	let { x: r, y: i, w: a, h: o } = n;
	if (!t.owner || !t.shapeId || ![
		r,
		i,
		a,
		o
	].every((e) => Number.isInteger(e) && Math.abs(e) <= 2147483647) || a <= 0 || o <= 0) return !1;
	let s = !1;
	for (let n of e.layouts ?? []) for (let e of Object.values(n.boxes)) e.owner === t.owner && e.shapeId === t.shapeId && (Object.assign(e, {
		x: r,
		y: i,
		w: a,
		h: o,
		edited: !0
	}), s = !0);
	return s;
}
function Vn(e, t) {
	if (t.background || t.hasBackground) return t.background || "#ffffff";
	let n = e.layouts?.find((e) => e.part === t.layoutPart);
	return !n || n.hasBackground ? n?.background || "#ffffff" : e.masters?.[n.master]?.background || "#ffffff";
}
function Hn(e, t) {
	let n = e.layouts?.find((e) => e.part === t.layoutPart);
	return n ? t.shapes.map((e) => {
		let t = e.placeholder && !e.w && !e.h && n.boxes[e.placeholder.index];
		return t ? {
			...e,
			...t
		} : e;
	}) : t.shapes;
}
function Un(e, t, n) {
	let r = e.layouts?.find((e) => e.part === n);
	if (!r || n === t.layoutPart) return !1;
	let i = Hn(e, t);
	return t.shapes.forEach((e, t) => {
		if (e.placeholder && !r.boxes[e.placeholder.index] && i[t] !== e) {
			let { x: n, y: r, w: a, h: o } = i[t];
			Object.assign(e, {
				x: n,
				y: r,
				w: a,
				h: o
			});
		}
	}), t.layoutPart = n, !0;
}
function Wn(e, t, n) {
	for (let r = t; r >= 0 && r < e.length; r += n) if (!e[r].hidden) return r;
	return -1;
}
var Gn = 0, Kn = (e = "s") => `${e}${++Gn}_${Math.random().toString(36).slice(2, 7)}`, qn = 9525, K = (e) => e / qn, Jn = (e) => Math.round(e * qn), Yn = () => ({
	id: Kn("sl"),
	shapes: []
});
function Xn(e) {
	return JSON.stringify([e.background, e.shapes], (e, t) => e === "chart" ? void 0 : t);
}
var Zn = () => ({
	slideW: 12192e3,
	slideH: 6858e3,
	slides: [Yn()],
	format: "pptx"
});
function Qn(e, t, n, r, i = "") {
	return {
		id: Kn("sh"),
		kind: "sp",
		x: e,
		y: t,
		w: n,
		h: r,
		preset: "rect",
		fill: null,
		line: null,
		text: [{
			align: "left",
			runs: i ? [{ text: i }] : []
		}]
	};
}
var $n = (e) => JSON.parse(JSON.stringify(e));
// src/engine/shapes.ts
function er(e, t, n, r, i, a) {
	let o = r || "none", s = i || "none", c = i ? a : 0, l = `fill="${o}" stroke="${s}" stroke-width="${c}"`, u = (e) => `<path d="${e}" ${l}/>`, d = (e, t, n, r) => `<rect x="${e}" y="${t}" width="${n}" height="${r}" ${l}/>`, f = (e, t, n, r) => `<ellipse cx="${e}" cy="${t}" rx="${n}" ry="${r}" ${l}/>`, p = (e) => `<polygon points="${e.map((e) => e.join(",")).join(" ")}" ${l}/>`, m = c / 2;
	switch (e) {
		case "ellipse":
		case "oval": return f(t / 2, n / 2, t / 2 - m, n / 2 - m);
		case "triangle": return p([
			[t / 2, m],
			[t - m, n - m],
			[m, n - m]
		]);
		case "rtTriangle": return p([
			[m, m],
			[m, n - m],
			[t - m, n - m]
		]);
		case "diamond": return p([
			[t / 2, m],
			[t - m, n / 2],
			[t / 2, n - m],
			[m, n / 2]
		]);
		case "parallelogram": return p([
			[t * .25, m],
			[t - m, m],
			[t * .75, n - m],
			[m, n - m]
		]);
		case "trapezoid": return p([
			[t * .25, m],
			[t * .75, m],
			[t - m, n - m],
			[m, n - m]
		]);
		case "pentagon": return p([
			[t / 2, m],
			[t - m, n * .4],
			[t * .8, n - m],
			[t * .2, n - m],
			[m, n * .4]
		]);
		case "hexagon": return p([
			[t * .25, m],
			[t * .75, m],
			[t - m, n / 2],
			[t * .75, n - m],
			[t * .25, n - m],
			[m, n / 2]
		]);
		case "octagon": return p([
			[t * .3, m],
			[t * .7, m],
			[t - m, n * .3],
			[t - m, n * .7],
			[t * .7, n - m],
			[t * .3, n - m],
			[m, n * .7],
			[m, n * .3]
		]);
		case "star5": {
			let e = [];
			for (let r = 0; r < 10; r++) {
				let i = r % 2 == 0 ? Math.min(t, n) / 2 - m : Math.min(t, n) / 4.5, a = Math.PI / 5 * r - Math.PI / 2;
				e.push([t / 2 + i * Math.cos(a) * (t / Math.min(t, n)), n / 2 + i * Math.sin(a) * (n / Math.min(t, n))]);
			}
			return p(e);
		}
		case "heart": return u(`M ${t / 2} ${n * .9} C ${t * .1} ${n * .55} ${t * .05} ${n * .2} ${t * .3} ${n * .15} C ${t * .45} ${n * .12} ${t / 2} ${n * .3} ${t / 2} ${n * .35} C ${t / 2} ${n * .3} ${t * .55} ${n * .12} ${t * .7} ${n * .15} C ${t * .95} ${n * .2} ${t * .9} ${n * .55} ${t / 2} ${n * .9} Z`);
		case "rightArrow": return p([
			[m, n * .3],
			[t * .6, n * .3],
			[t * .6, m],
			[t - m, n / 2],
			[t * .6, n - m],
			[t * .6, n * .7],
			[m, n * .7]
		]);
		case "leftArrow": return p([
			[t - m, n * .3],
			[t * .4, n * .3],
			[t * .4, m],
			[m, n / 2],
			[t * .4, n - m],
			[t * .4, n * .7],
			[t - m, n * .7]
		]);
		case "upArrow": return p([
			[t * .3, n - m],
			[t * .3, n * .4],
			[m, n * .4],
			[t / 2, m],
			[t - m, n * .4],
			[t * .7, n * .4],
			[t * .7, n - m]
		]);
		case "downArrow": return p([
			[t * .3, m],
			[t * .3, n * .6],
			[m, n * .6],
			[t / 2, n - m],
			[t - m, n * .6],
			[t * .7, n * .6],
			[t * .7, m]
		]);
		case "chevron": return p([
			[m, m],
			[t * .7, m],
			[t - m, n / 2],
			[t * .7, n - m],
			[m, n - m],
			[t * .3, n / 2]
		]);
		case "homePlate": return p([
			[m, m],
			[t * .7, m],
			[t - m, n / 2],
			[t * .7, n - m],
			[m, n - m]
		]);
		case "roundRect": return `<rect x="${m}" y="${m}" width="${t - c}" height="${n - c}" rx="${Math.min(t, n) * .12}" ${l}/>`;
		case "line":
		case "straightConnector1": return `<line x1="${m}" y1="${n - m}" x2="${t - m}" y2="${m}" stroke="${i || "#000"}" stroke-width="${Math.max(1, c)}"/>`;
		case "bentConnector3": return u(`M ${m} ${n - m} L ${t / 2} ${n - m} L ${t / 2} ${m} L ${t - m} ${m}`);
		case "cloud": return u(`M ${t * .25} ${n * .7} a ${t * .15} ${n * .18} 0 0 1 ${t * .05} ${-n * .35} a ${t * .18} ${n * .2} 0 0 1 ${t * .3} ${-n * .15} a ${t * .18} ${n * .2} 0 0 1 ${t * .3} ${n * .15} a ${t * .15} ${n * .18} 0 0 1 ${t * .05} ${n * .35} Z`);
		default: return d(m, m, t - c, n - c);
	}
}
var tr = [
	"rect",
	"roundRect",
	"ellipse",
	"triangle",
	"rtTriangle",
	"diamond",
	"parallelogram",
	"trapezoid",
	"pentagon",
	"hexagon",
	"octagon",
	"star5",
	"heart",
	"rightArrow",
	"leftArrow",
	"upArrow",
	"downArrow",
	"chevron",
	"homePlate",
	"line",
	"cloud"
], nr = "http://schemas.openxmlformats.org/drawingml/2006/chart", q = (e, t) => e?.children.find((e) => e.localName === t);
function rr(e) {
	let t = [];
	for (let n of e?.getElementsByTagNameNS(nr, "pt") ?? []) {
		let e = Number(n.getAttribute("idx"));
		if (!Number.isInteger(e) || e < 0 || e >= 200) return;
		t[e] = q(n, "v")?.textContent ?? "";
	}
	return t;
}
function ir(e, t, n) {
	let r = e.getElementsByTagNameNS(nr, "chart")[0]?.getAttributeNS(D.r, "id"), i = r && t.rel(n, r);
	if (!i || i.mode === "External" || i.type !== D.rel + "/chart") return;
	let a = Ve(n, i.target);
	if (!t.has(a)) return;
	let o = q(t.xml(a), "chart"), s = q(o, "plotArea")?.children.filter((e) => e.localName.endsWith("Chart"));
	if (s?.length !== 1) return;
	let c = s[0], l = c.localName === "lineChart";
	if (!l && (c.localName !== "barChart" || q(c, "barDir")?.getAttribute("val") !== "col") || q(c, "grouping")?.getAttribute("val") !== (l ? "standard" : "clustered")) return;
	let u = q(o, "title")?.getElementsByTagNameNS(D.a, "t").map((e) => e.textContent).join("") ?? "", d = [], f = [], p = c.children.filter((e) => e.localName === "ser"), m = p.length > 1 && !o?.getElementsByTagNameNS(nr, "legendEntry").length, h = /* @__PURE__ */ new Set();
	for (let [e, t] of p.entries()) {
		let n = rr(q(t, "val")), r = rr(q(t, "cat")), i = q(t, "tx");
		if (!n?.length || !r || d.length >= 12) return;
		d.length || (f = r);
		let a = q(t, "idx")?.getAttribute("val");
		(!a || h.has(a) || q(t, "order")?.getAttribute("val") !== String(e) || JSON.stringify(r) !== JSON.stringify(f)) && (m = !1), a && h.add(a);
		let o = Array.from(n, (e) => e?.trim() && Number.isFinite(Number(e)) ? Number(e) : null);
		d.push({
			source: e,
			name: q(i, "v")?.textContent || rr(i)?.[0] || "",
			values: o
		});
	}
	if (d.length) return {
		part: a,
		kind: l ? "line" : "column",
		title: u,
		categories: f,
		series: d,
		reorderable: m
	};
}
async function ar(e, t) {
	let n = t.part, r = e.xml(n).cloneNode(!0), i = q(r, "externalData")?.getAttributeNS(D.r, "id"), a = i && e.rel(n, i);
	if (!a || a.mode === "External" || a.type !== D.rel + "/package" || q(r, "pivotSource")) return;
	let o = Ve(n, a.target), s = e.bytes(o);
	if (!s || !o.endsWith(".xlsx")) return;
	for (let t of e.parts.keys()) if (t !== n && t.startsWith("ppt/charts/") && t.endsWith(".xml") && e.related(t, D.rel + "/package").includes(o)) return;
	let c = await Ue.open(s), l = "xl/workbook.xml";
	if (!c.has(l)) return;
	let u = q(c.xml(l), "sheets")?.children;
	if (u?.length !== 1) return;
	let d = c.rel(l, u[0].getAttributeNS(D.r, "id") || "");
	if (!d || d.mode === "External" || d.type !== D.rel + "/worksheet") return;
	let f = Ve(l, d.target), p = c.xml(f);
	if (q(p, "sheetProtection") || p.getElementsByTagNameNS(D.s, "f").length) return;
	let m = new Map(p.getElementsByTagNameNS(D.s, "c").map((e) => [e.getAttribute("r"), e])), h = r.getElementsByTagNameNS(nr, "ser");
	if (h.length !== t.series.length) return;
	let g = /* @__PURE__ */ new Set(), _ = [];
	if (new Set(t.series.map((e) => e.source)).size === h.length) {
		for (let [e, { source: n }] of t.series.entries()) {
			let r = h[n];
			if (!r || n !== e && !t.reorderable) return;
			let i = q(q(r, "val"), "numRef"), a = q(i, "numCache"), o = /^('(?:[^']|'')+'|[^!']+)!\$?([A-Z]{1,3})\$?([1-9]\d{0,6})(?::\$?\2\$?([1-9]\d{0,6}))?$/.exec(q(i, "f")?.textContent ?? "");
			if (!a || !o || o[1].replace(/^'|'$/g, "").replace(/''/g, "'") !== u[0].getAttribute("name")) return;
			let s = Number(o[4] ?? o[3]) - Number(o[3]) + 1, c = a.children.filter((e) => e.localName === "pt");
			if (s !== t.series[e].values.length || c.length !== s || Number(q(a, "ptCount")?.getAttribute("val")) !== s) return;
			for (let t of c) {
				let n = Number(t.getAttribute("idx")), r = o[2] + (Number(o[3]) + n), i = m.get(r), a = q(i, "v"), c = q(t, "v");
				if (g.has(r) || !Number.isInteger(n) || n < 0 || n >= s || !i || (i.getAttribute("t") ?? "n") !== "n" || !a?.textContent.trim() || !c?.textContent.trim() || !Number.isFinite(Number(a.textContent)) || Number(a.textContent) !== Number(c.textContent)) return;
				g.add(r), _.push({
					cell: a,
					point: c,
					i: n,
					j: e
				});
			}
		}
		return {
			bindings: _,
			book: c,
			sheet: p,
			sheetPart: f,
			embedded: o,
			root: r,
			series: h
		};
	}
}
async function or(e, t) {
	try {
		return !!await ar(e, t);
	} catch {
		return !1;
	}
}
async function sr(e, t) {
	let n = await ar(e, t);
	if (!n) throw Error("Chart data source changed");
	let { bindings: r, book: i, sheet: a, sheetPart: o, embedded: s, root: c, series: l } = n, u = !1;
	for (let { cell: e, point: n, i, j: a } of r) {
		let r = t.series[a].values[i];
		if (r == null || !Number.isFinite(r)) throw RangeError("Invalid chart value");
		Number(e.textContent) !== r && (u = !0, e.textContent = n.textContent = String(r));
	}
	if (u && (i.setPart(o, E(a)), e.setPart(s, new Uint8Array(await (await i.save()).arrayBuffer()))), t.series.some((e, t) => e.source !== t)) {
		let e = t.series.map(({ source: e }, t) => {
			let n = l[e].cloneNode(!0);
			return q(n, "order").setAttribute("val", t), n;
		});
		l.forEach((t, n) => t.replaceWith(e[n]));
	}
	e.setPart(t.part, E(c));
}
function cr(e) {
	let { series: t, categories: n } = e, r = t.flatMap((e) => e.values).filter((e) => e !== null), i = Math.max(n.length, ...t.map((e) => e.values.length)), a = Math.min(...r, 0), o = Math.max(...r, 0), s = (e) => 310 - (e - a) / (o - a || 1) * 250, c = 550 / i, l = c * .75 / t.length, u = [
		"#4472c4",
		"#ed7d31",
		"#a5a5a5",
		"#ffc000",
		"#5b9bd5",
		"#70ad47"
	], d = (e, t, n) => `<text x="${e}" y="${t}" text-anchor="middle">${je(n)}</text>`, f = `<svg xmlns="http://www.w3.org/2000/svg" width="100%" height="100%" viewBox="0 0 640 380" style="background:white;font:14px sans-serif;fill:#333">${d(320, 25, e.title)}`;
	for (let e of /* @__PURE__ */ new Set([
		a,
		0,
		o
	])) f += `<path stroke="#ccc" d="M70 ${s(e)}h550"/>` + d(35, s(e) + 4, String(+e.toPrecision(4)));
	for (let e = 0; e < i; e += Math.ceil(i / 8)) f += d(70 + c * (e + .5), 334, n[e] || String(e + 1));
	return t.forEach((n, r) => {
		let i = u[r % u.length], a = "";
		n.values.forEach((t, n) => {
			if (t === null) {
				a = "";
				return;
			}
			let o = 70 + c * (n + .5);
			e.kind === "column" ? f += `<rect fill="${i}" x="${o - c * .375 + r * l}" y="${Math.min(s(0), s(t))}" width="${l}" height="${Math.abs(s(0) - s(t))}"/>` : (a && (f += `<path stroke="${i}" stroke-width="3" d="M${a}L${o} ${s(t)}"/>`), f += `<circle fill="${i}" cx="${o}" cy="${s(t)}" r="3"/>`, a = `${o} ${s(t)}`);
		}), f += `<g fill="${i}">${d((r + .5) * 640 / t.length, 365, n.name)}</g>`;
	}), f + "</svg>";
}
// src/engine/render.ts
var lr = (e) => e.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
function ur(e, t = 1) {
	let n = e.widths.reduce((e, t) => e + t, 0), r = e.heights.reduce((e, t) => e + t, 0), i = e.widths.map((e) => `<col style="width:${100 * e / n}%">`).join(""), a = e.rows.map((t, n) => `<tr style="height:${100 * e.heights[n] / r}%;background:${n ? n % 2 ? "#e6eef7" : "#fff" : "#4472c4"};color:${n ? "#222" : "#fff"}">` + t.map((e, t) => `<td data-row="${n}" data-col="${t}" style="border:1px solid #bbc9dc;padding:0 4px;overflow-wrap:anywhere;white-space:pre-wrap">${lr(e)}</td>`).join("") + "</tr>").join("");
	return `<table style="width:100%;height:100%;table-layout:fixed;border-collapse:collapse;font-size:${18 * t}px"><colgroup>${i}</colgroup><tbody>${a}</tbody></table>`;
}
function dr(e) {
	let t = K(e.x), n = K(e.y), r = K(e.w), i = K(e.h), a = `position:absolute;left:${t}px;top:${n}px;width:${r}px;height:${i}px;${e.rot ? `transform:rotate(${e.rot}deg);` : ""}`;
	if (e.table) return `<div style="${a}overflow:hidden">${ur(e.table)}</div>`;
	if (e.chart) return `<div style="${a}">${cr(e.chart)}</div>`;
	if (e.raw != null) return `<div style="${a}border:1px dashed #999;background:#eee"></div>`;
	if (e.kind === "pic" && e.image) return `<div style="${a}"><img src="${e.image.url}" style="width:100%;height:100%;object-fit:fill" draggable="false"></div>`;
	let o = er(e.preset || "rect", r, i, e.fill ? e.fill.color : null, e.line ? e.line.color : null, e.line?.width || 1), s = (e.text || []).map((e) => {
		let t = e.align || "left", n = e.runs.map((e) => {
			let t = [];
			return e.rPr?.bold && t.push("font-weight:bold"), e.rPr?.italic && t.push("font-style:italic"), e.rPr?.underline && t.push("text-decoration:underline"), e.rPr?.size && t.push(`font-size:${e.rPr.size}px`), e.rPr?.color && t.push(`color:${e.rPr.color}`), e.rPr?.font && t.push(`font-family:${e.rPr.font},sans-serif`), `<span style="${t.join(";")}">${lr(e.text)}</span>`;
		}).join("");
		return `<div style="text-align:${t};min-height:1em">${e.bullet ? "• " : ""}${n}</div>`;
	}).join(""), c = (e.text || []).some((e) => e.runs.some((e) => e.text));
	return `<div style="${a}"><svg width="${r}" height="${i}" viewBox="0 0 ${r} ${i}" style="position:absolute;inset:0;overflow:visible">${o}</svg>` + (c || e.kind === "sp" ? `<div style="position:absolute;inset:4px;overflow:hidden;color:#000;font-size:18px">${s}</div>` : "") + "</div>";
}
function fr(e, t, n, r) {
	let i = n / K(t.slideW), a = new Set(r == null ? [] : e.entrances?.slice(r)), o = Hn(t, e).filter((e) => !e.sourceId || !a.has(e.sourceId)).map(dr).join("");
	return `<div style="position:relative;width:${K(t.slideW)}px;height:${K(t.slideH)}px;background:${Vn(t, e)};transform:scale(${i});transform-origin:top left">${o}</div>`;
}
// src/engine/tables.ts
var pr = `xmlns:a="${D.a}" xmlns:p="${D.p}"`, J = (e, t) => e.children.filter((e) => e.localName === t), mr = (e, t) => Math.max(1, Number(e.getAttribute(t)) || 1);
function hr(e) {
	let t = J(e, "txBody")[0];
	return t ? J(t, "p").map((e) => e.children.map((e) => e.localName === "br" ? "\n" : J(e, "t")[0]?.textContent || "").join("")).join("\n") : "";
}
function gr(e) {
	let t = e.getElementsByTagNameNS(D.a, "tbl")[0], n = t && J(t, "tblGrid")[0];
	if (!n) return;
	let r = J(n, "gridCol").map((e) => mr(e, "w")), i = J(t, "tr"), a = !1;
	return {
		rows: i.map((e) => {
			let t = J(e, "tc");
			return (t.length !== r.length || t.some((e) => [
				"gridSpan",
				"rowSpan",
				"vMerge",
				"hMerge"
			].some((t) => e.getAttribute(t) != null) || e.getElementsByTagNameNS(D.a, "fld").length)) && (a = !0), t.map(hr);
		}),
		widths: r,
		heights: i.map((e) => mr(e, "h")),
		locked: a
	};
}
function _r(e, t, n, r) {
	if (![e, t].every((e) => Number.isInteger(e) && e >= 1 && e <= 50)) throw RangeError("Invalid table size");
	let i = Math.round(n * .8 / t), a = Math.min(457200, Math.round(r * .8 / e));
	return {
		id: Kn("sh"),
		kind: "graphicFrame",
		name: "Table",
		x: Math.round(n / 10),
		y: Math.round(r / 10),
		w: i * t,
		h: a * e,
		table: {
			rows: Array.from({ length: e }, () => Array(t).fill("")),
			widths: Array(t).fill(i),
			heights: Array(e).fill(a),
			locked: !1
		}
	};
}
function vr(e) {
	return `<a:txBody ${pr}><a:bodyPr/><a:lstStyle/>${e.split(/\r\n?|\n/).map((e) => `<a:p><a:r><a:t>${je(e)}</a:t></a:r></a:p>`).join("")}</a:txBody>`;
}
function yr(e, t) {
	let { rows: n, widths: r, heights: i, locked: a } = e.table, o = (e, t) => {
		let n = e.reduce((e, t) => e + t, 0);
		return e.map((e) => Math.round(t * e / n));
	}, s = o(r, e.w), c = o(i, e.h);
	if (!e.raw) {
		let r = s.map((e) => `<a:gridCol w="${e}"/>`).join(""), i = n.map((e, t) => `<a:tr h="${c[t]}">${e.map((e) => `<a:tc>${vr(e)}<a:tcPr/></a:tc>`).join("")}</a:tr>`).join("");
		return `<p:graphicFrame ${pr}><p:nvGraphicFramePr><p:cNvPr id="${t}" name="Table ${t}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${e.x}" y="${e.y}"/><a:ext cx="${e.w}" cy="${e.h}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid>${r}</a:tblGrid>${i}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
	}
	let l = T(e.raw), u = J(l, "xfrm")[0];
	if (u) {
		let t = J(u, "off")[0], n = J(u, "ext")[0];
		t?.setAttribute("x", e.x), t?.setAttribute("y", e.y), n && Number(n.getAttribute("cx")) !== e.w && l.getElementsByTagNameNS(D.a, "gridCol").forEach((e, t) => e.setAttribute("w", s[t])), n && Number(n.getAttribute("cy")) !== e.h && l.getElementsByTagNameNS(D.a, "tr").forEach((e, t) => e.setAttribute("h", c[t])), n?.setAttribute("cx", e.w), n?.setAttribute("cy", e.h);
	}
	return a || l.getElementsByTagNameNS(D.a, "tr").forEach((e, t) => J(e, "tc").forEach((e, r) => {
		let i = n[t]?.[r];
		if (i == null || i === hr(e)) return;
		let a = J(e, "txBody")[0], o = T(vr(i));
		a ? a.replaceWith(o) : e.children.length ? e.children[0].replaceWith(o, e.children[0].cloneNode(!0)) : e.appendChild(o);
	})), E(l);
}
// src/engine/animations.ts
function br(e, t, n, r) {
	if (e.timingLocked || !e.shapes.includes(t)) return !1;
	let i = (e.entrances ?? []).filter((e) => e !== t.sourceId);
	if (!n && i.length === (e.entrances?.length ?? 0) || n && (!Number.isInteger(r) || r < 0 || r > i.length)) return !1;
	if (!t.sourceId) {
		let n = new Set(e.shapes.map((e) => e.sourceId)), r = 2;
		for (; n.has(r);) r++;
		t.sourceId = r;
	}
	let a = t.sourceId, o = e.effects ??= {};
	return n ? (i.splice(r, 0, a), o[a] = n) : delete o[a], e.entrances = i, e.timingEdited = !0, !0;
}
function xr(e) {
	let t = 2, n = (e) => `<p:stCondLst><p:cond delay="${e}"/></p:stCondLst>`, r = e.entrances.map((r) => {
		if (!Number.isSafeInteger(r) || r < 1 || e.shapes.filter((e) => e.sourceId === r).length !== 1) throw Error("Invalid animation target");
		let i = e.effects?.[r] === "fade", a = `<p:tgtEl><p:spTgt spid="${r}"/></p:tgtEl>`, o = (e, r = "") => `<p:par><p:cTn id="${++t}" fill="hold"${r}>${n(e)}<p:childTnLst>`;
		return o("indefinite") + o("0") + o("0", ` presetID="${i ? 10 : 1}" presetClass="entr" presetSubtype="0" nodeType="clickEffect"`) + `<p:set><p:cBhvr><p:cTn id="${++t}" dur="1" fill="hold">${n("0")}</p:cTn>${a}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>` + (i ? `<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="${++t}" dur="500"/>${a}</p:cBhvr></p:animEffect>` : "") + "</p:childTnLst></p:cTn></p:par>".repeat(3);
	}).join(""), i = (e, t) => `<p:${e}CondLst><p:cond evt="${t}" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:${e}CondLst>`;
	return T(`<p:timing xmlns:p="${D.p}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${r}</p:childTnLst></p:cTn>${i("prev", "onPrev")}${i("next", "onNext")}</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`);
}
function Sr(e, t) {
	let n = e.children.find((e) => e.localName === "timing");
	if (!n || (t.timingLocked = !0, t.timingTargets = n.getElementsByTagNameNS("*", "*").map((e) => Number(e.getAttribute("spid"))).filter(Boolean), !t.entrances?.length)) return;
	let r = n.getElementsByTagNameNS(D.p, "cTn").filter((e) => e.getAttribute("presetClass"));
	t.effects = Object.fromEntries(t.entrances.map((e, t) => [e, r[t].getAttribute("presetID") === "10" ? "fade" : "appear"])), t.entrances.every((e) => t.shapes.filter((t) => t.sourceId === e).length === 1) && (t.timingLocked = E(n.cloneNode(!0)) !== E(xr(t)));
}
function Cr(e, t) {
	if (t.timingLocked) throw Error("Unsupported animation sequence");
	if (e.children.find((e) => e.localName === "timing")?.remove(), !t.entrances?.length) return;
	let n = e.children.find((e) => e.localName === "extLst"), r = xr(t);
	n ? n.replaceWith(r, n.cloneNode(!0)) : e.appendChild(r);
}
// src/engine/pptx-read.ts
var wr = D.p;
D.a;
var Tr = D.r, Er = (e, t) => e.children.filter((e) => e.localName === t), Y = (e, t) => e.children.find((e) => e.localName === t), X = (e, t) => e ? e.getAttribute(t) : null, Z = (e, t) => e.getElementsByTagNameNS("*", t)[0];
function Dr(e, t) {
	let n = Y(e, "timing");
	if (!n || Z(n, "txEl") || Z(n, "subSp")) return;
	let r = n.getElementsByTagNameNS(wr, "cTn");
	if (r.some((e) => X(e, "nodeType") === "interactiveSeq")) return;
	let i = /* @__PURE__ */ new Set();
	for (let e of r.filter((e) => X(e, "presetClass"))) {
		if (X(e, "nodeType") !== "clickEffect" || X(e, "presetClass") !== "entr" || !["1", "10"].includes(X(e, "presetID") ?? "")) return;
		let n = new Set(e.getElementsByTagNameNS(wr, "spTgt").map((e) => Number(X(e, "spid")))), [r] = n;
		if (n.size !== 1 || !r || i.has(r) || !t.shapes.some((e) => e.sourceId === r)) return;
		i.add(r);
	}
	if (i.size) return [...i];
}
function Or(e) {
	let t = Y(e, "cSld"), n = t && Y(t, "bg"), r = n && Y(n, "bgPr"), i = r && Y(r, "solidFill"), a = X(i && Y(i, "srgbClr"), "val");
	return {
		hasBackground: !!n,
		background: a && /^[a-f\d]{6}$/i.test(a) ? "#" + a.toLowerCase() : void 0
	};
}
function kr(e) {
	if (!e) return;
	let t = {}, n = X(e, "sz");
	n && (t.size = n / 100), X(e, "b") === "1" && (t.bold = !0), X(e, "i") === "1" && (t.italic = !0), X(e, "u") && X(e, "u") !== "none" && (t.underline = !0);
	let r = Y(e, "solidFill"), i = r && (Y(r, "srgbClr") || Y(r, "schemeClr"));
	i && Y(r, "srgbClr") && (t.color = ("#" + X(i, "val")).toLowerCase());
	let a = Y(e, "latin");
	return a && (t.font = X(a, "typeface") || void 0), Object.keys(t).length ? t : void 0;
}
function Ar(e) {
	if (!e) return [];
	let t = [];
	for (let n of Er(e, "p")) {
		let e = { runs: [] }, r = Y(n, "pPr"), i = X(r, "algn");
		i && (e.align = i === "ctr" ? "center" : i === "r" ? "right" : "left"), r && (Y(r, "buChar") || Y(r, "buAutoNum")) && (e.bullet = !0);
		for (let t of Er(n, "r")) {
			let n = Y(t, "t");
			e.runs.push({
				text: n?.textContent || "",
				rPr: kr(Y(t, "rPr"))
			});
		}
		let a = Y(n, "endParaRPr");
		!e.runs.length && a && e.runs.push({
			text: "",
			rPr: kr(a)
		}), t.push(e);
	}
	return t;
}
function jr(e) {
	let t = e && Y(e, "xfrm"), n = t && Y(t, "off"), r = t && Y(t, "ext");
	return {
		x: +(X(n, "x") || 0),
		y: +(X(n, "y") || 0),
		w: +(X(r, "cx") || 0),
		h: +(X(r, "cy") || 0),
		rot: t && X(t, "rot") ? X(t, "rot") / 6e4 : void 0
	};
}
function Mr(e) {
	let t, n;
	if (!e) return {
		fill: t,
		line: n
	};
	Y(e, "noFill") && (t = null);
	let r = Y(e, "solidFill");
	if (r) {
		let e = Y(r, "srgbClr");
		e && (t = { color: ("#" + X(e, "val")).toLowerCase() });
	}
	let i = Y(e, "ln");
	if (i) {
		if (Y(i, "noFill")) n = null;
		else {
			let e = Y(i, "solidFill"), t = e && Y(e, "srgbClr");
			n = {
				color: t ? ("#" + X(t, "val")).toLowerCase() : "#000000",
				width: (X(i, "w") || 12700) / 12700
			};
			let r = Y(i, "prstDash");
			r && (n.dash = X(r, "val") || void 0);
		}
	}
	return {
		fill: t,
		line: n
	};
}
function Nr(e, t, n) {
	let r = e.localName, i = Y(e, "nvSpPr") || Y(e, "nvPicPr") || Y(e, "nvCxnSpPr") || Y(e, "nvGraphicFramePr"), a = X(i && Y(i, "cNvPr"), "name") || "", o = Y(e, "spPr"), s = jr(r === "graphicFrame" ? e : o);
	if (r === "pic") {
		let r = Z(e, "blip"), i = r && (r.getAttributeNS(Tr, "embed") || X(r, "r:embed")) || "", o = i ? t.rel(n, i) : void 0, c;
		if (o) {
			let e = o.target.startsWith("/") ? o.target.slice(1) : Pr(n, o.target), r = t.bytes(e);
			if (r) {
				let t = e.split(".").pop() || "png", n = t === "jpg" || t === "jpeg" ? "image/jpeg" : "image/" + t;
				c = {
					part: e,
					rId: i,
					url: URL.createObjectURL(new Blob([r], { type: n }))
				};
			}
		}
		return {
			id: Kn("sh"),
			kind: "pic",
			...s,
			image: c,
			name: a
		};
	}
	if (r === "sp" || r === "cxnSp") {
		let t = o && Y(o, "prstGeom"), { fill: n, line: i } = Mr(o);
		return {
			id: Kn("sh"),
			kind: r === "cxnSp" ? "cxnSp" : "sp",
			...s,
			preset: X(t, "prst") || (r === "cxnSp" ? "line" : "rect"),
			fill: n,
			line: i,
			name: a,
			text: Ar(Y(e, "txBody"))
		};
	}
	return {
		id: Kn("sh"),
		kind: "graphicFrame",
		...s,
		raw: E(e),
		name: a,
		table: r === "graphicFrame" ? gr(e) : void 0,
		chart: r === "graphicFrame" ? ir(e, t, n) : void 0
	};
}
function Pr(e, t) {
	let n = e.includes("/") ? e.slice(0, e.lastIndexOf("/") + 1) : "", r = [];
	for (let e of (n + t).split("/")) e !== "." && e !== "" && (e === ".." ? r.pop() : r.push(e));
	return r.join("/");
}
async function Fr(e) {
	let t = await Ue.open(e), n = t.xml("ppt/presentation.xml"), r = Y(n, "sldSz"), i = {
		slideW: +(X(r, "cx") || 12192e3),
		slideH: +(X(r, "cy") || 6858e3),
		slides: [],
		format: t.variant("pptx")
	}, a = t.relsOf("ppt/presentation.xml");
	i.layouts = [], i.masters = {};
	for (let e of t.related("ppt/presentation.xml", Tr + "/slideMaster")) {
		if (!t.has(e)) continue;
		let n = t.xml(e);
		i.masters[e] = { background: Or(n).background };
		let r = (e, t) => {
			let n = jr(Y(e, "spPr")), r = Number(X(Z(e, "cNvPr"), "id"));
			return e.parentNode?.localName === "spTree" && r && n.w && n.h ? {
				...n,
				owner: t,
				shapeId: r
			} : n;
		}, a = /* @__PURE__ */ new Map();
		for (let t of n.getElementsByTagNameNS(wr, "sp")) {
			let n = Z(t, "ph");
			n && a.set(X(n, "type") || "obj", r(t, e));
		}
		for (let n of t.related(e, Tr + "/slideLayout")) {
			if (!t.has(n)) continue;
			let o = t.xml(n), s = X(Y(o, "cSld"), "name") || X(o, "type") || n, c = {};
			for (let e of o.getElementsByTagNameNS(wr, "sp")) {
				let t = Z(e, "ph");
				if (!t) continue;
				let i = X(t, "type") || "obj", o = Number(X(t, "idx") || 0), s = r(e, n), l = s.w && s.h ? s : a.get(i === "ctrTitle" ? "title" : ["obj", "subTitle"].includes(i) ? "body" : i);
				l && (c[o] = l);
			}
			i.layouts.push({
				part: n,
				master: e,
				name: s,
				boxes: c,
				...Or(o)
			});
		}
	}
	let o = Y(n, "sldIdLst"), s = [], c = o ? Er(o, "sldId") : [];
	for (let e of c) {
		let n = e.getAttributeNS(Tr, "id") || X(e, "r:id") || "", r = a.find((e) => e.id === n);
		if (!r) continue;
		let o = r.target.startsWith("/") ? r.target.slice(1) : Pr("ppt/presentation.xml", r.target);
		s.push(o);
		let c = Yn();
		if (c.part = o, c.layoutPart = t.related(o, Tr + "/slideLayout")[0], t.has(o)) {
			let e = t.xml(o);
			c.sourceHidden = c.hidden = [
				"0",
				"false",
				"off"
			].includes(X(e, "show") || "");
			let n = Y(e, "transition");
			if (n) {
				let e = n.children[0]?.localName;
				e && (c.transition = e === "fade" || e === "push" || e === "wipe" ? e : "other");
				let t = X(n, "advTm");
				t != null && Number.isFinite(+t) && (c.advanceMs = +t), c.advanceClick = !["0", "false"].includes(X(n, "advClick") || "");
			}
			let r = Y(e, "cSld");
			Object.assign(c, Or(e));
			let i = r && Y(r, "spTree");
			if (i) {
				for (let e of i.children) if ([
					"sp",
					"pic",
					"cxnSp",
					"graphicFrame",
					"grpSp",
					"AlternateContent"
				].includes(e.localName)) {
					let n = Nr(e, t, o);
					if (n) {
						n.sourceId = Number(X(Z(e, "cNvPr"), "id")) || void 0;
						let t = e.localName === "sp" && Z(e, "ph");
						t && (n.placeholder = {
							index: Number(X(t, "idx") || 0),
							type: X(t, "type") || "obj"
						}), c.shapes.push(n);
					}
				}
			}
			c.entrances = Dr(e, c), Sr(e, c), c.sourceContent = Xn(c);
			let a = t.relsOf(o).find((e) => e.type.endsWith("/notesSlide"));
			if (a) {
				let e = Ve(o, a.target);
				if (t.has(e)) {
					let n = t.xml(e).getElementsByTagNameNS(wr, "sp").find((e) => X(Z(e, "ph"), "type") === "body"), r = n && Y(n, "txBody");
					r && (c.sourceNotes = c.notes = Er(r, "p").map((e) => e.children.map((e) => e.localName === "br" ? "\n" : Y(e, "t")?.textContent || "").join("")).join("\n"));
				}
			}
		}
		i.slides.push(c);
	}
	return i.slides.length || (i.slides.push(Yn()), s.push("ppt/slides/slide1.xml")), {
		pres: i,
		pkg: t,
		slideParts: s
	};
}
// src/engine/notes.ts
var Ir = `xmlns:a="${D.a}" xmlns:r="${D.rel}" xmlns:p="${D.p}"`, Lr = "ppt/presentation.xml", Rr = "<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>", zr = "</p:spTree></p:cSld>", Br = "application/vnd.openxmlformats-officedocument.presentationml.";
function Vr(e, t, n) {
	let r = t === "body" ? 4572e3 : 457200;
	return `<p:sp><p:nvSpPr><p:cNvPr id="${e}" name="${t} ${e}"/><p:cNvSpPr/><p:nvPr><p:ph type="${t}" idx="${e - 1}"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="${r}"/><a:ext cx="5943600" cy="3657600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>${n}</p:sp>`;
}
function Hr(e) {
	let t = e.related(Lr, D.rel + "/notesMaster")[0];
	if (t) return t;
	let n = "ppt/notesMasters/notesMaster1.xml", r = e.related(Lr, D.rel + "/slideMaster")[0], i = r && e.related(r, D.rel + "/theme")[0], a = r && e.has(r) && e.xml(r).children.find((e) => e.localName === "clrMap");
	if (!a || !i) throw Error("Missing slide master or theme for speaker notes");
	e.addPart(n, `<p:notesMaster ${Ir}>${Rr}${Vr(2, "sldImg", "")}${Vr(3, "body", "<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>")}${zr}${E(a)}</p:notesMaster>`, Br + "notesMaster+xml"), e.addRel(n, D.rel + "/theme", "../" + i.slice(4));
	let o = e.addRel(Lr, D.rel + "/notesMaster", "notesMasters/notesMaster1.xml"), s = e.xml(Lr), c = s.children.find((e) => e.localName === "sldMasterIdLst"), l = T(`<p:notesMasterIdLst ${Ir}><p:notesMasterId r:id="${o}"/></p:notesMasterIdLst>`);
	return c.replaceWith(c.cloneNode(!0), l), e.setPart(Lr, E(s)), n;
}
function Ur(e, t, n) {
	let r = e.related(t, D.rel + "/notesSlide")[0];
	if (r ? n.notes === n.sourceNotes : !n.notes) return;
	let i = `<p:txBody ${Ir}><a:bodyPr/><a:lstStyle/>${(n.notes || "").split(/\r\n?|\n/).map((e) => `<a:p><a:r><a:t>${je(e)}</a:t></a:r></a:p>`).join("")}</p:txBody>`;
	if (r && e.has(r)) {
		let t = e.xml(r), n = t.getElementsByTagNameNS(D.p, "sp").find((e) => e.getElementsByTagNameNS(D.p, "ph")[0]?.getAttribute("type") === "body");
		if (n) {
			let e = n.children.find((e) => e.localName === "txBody");
			e ? e.replaceWith(T(i)) : n.appendChild(T(i));
		} else {
			let e = new Set(t.getElementsByTagNameNS(D.p, "cNvPr").map((e) => Number(e.getAttribute("id")))), n = 3;
			for (; e.has(n);) n++;
			t.getElementsByTagNameNS(D.p, "spTree")[0].appendChild(T(`<root ${Ir}>${Vr(n, "body", i)}</root>`).children[0]);
		}
		e.setPart(r, E(t));
		return;
	}
	let a = Hr(e), o = 1;
	for (; e.has(`ppt/notesSlides/notesSlide${o}.xml`);) o++;
	let s = `ppt/notesSlides/notesSlide${o}.xml`;
	e.addPart(s, `<p:notes ${Ir}>${Rr}${Vr(2, "sldImg", "")}${Vr(3, "body", i)}${zr}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`, Br + "notesSlide+xml"), e.addRel(t, D.rel + "/notesSlide", "../" + s.slice(4)), e.addRel(s, D.rel + "/notesMaster", "../" + a.slice(4)), e.addRel(s, D.rel + "/slide", "../" + t.slice(4));
}
// src/engine/pptx-write.ts
var Q = D.p, Wr = D.a, Gr = D.r, $ = `xmlns:a="${Wr}" xmlns:r="${Gr}" xmlns:p="${Q}"`, Kr = (e) => e.replace("#", "").toUpperCase();
function qr(e) {
	return e === null ? "<a:noFill/>" : e && e.color ? `<a:solidFill><a:srgbClr val="${Kr(e.color)}"/></a:solidFill>` : "";
}
function Jr(e) {
	return e === null ? "<a:ln><a:noFill/></a:ln>" : e && e.color ? `<a:ln w="${Math.round((e.width || 1) * 12700)}"><a:solidFill><a:srgbClr val="${Kr(e.color)}"/></a:solidFill>${e.dash ? `<a:prstDash val="${e.dash}"/>` : ""}</a:ln>` : "";
}
function Yr(e) {
	if (!e) return "";
	let t = ["lang=\"en-US\""];
	e.size && t.push(`sz="${Math.round(e.size * 100)}"`), e.bold && t.push("b=\"1\""), e.italic && t.push("i=\"1\""), e.underline && t.push("u=\"sng\"");
	let n = "";
	return e.color && (n += `<a:solidFill><a:srgbClr val="${Kr(e.color)}"/></a:solidFill>`), e.font && (n += `<a:latin typeface="${w(e.font)}"/>`), `<a:rPr ${t.join(" ")} dirty="0">${n}</a:rPr>`;
}
function Xr(e) {
	return `<a:p>${e.align || e.bullet ? `<a:pPr${e.align ? ` algn="${e.align === "center" ? "ctr" : e.align === "right" ? "r" : "l"}"` : ""}>${e.bullet ? "<a:buChar char=\"•\"/>" : "<a:buNone/>"}</a:pPr>` : ""}${e.runs.map((e) => `<a:r>${Yr(e.rPr)}<a:t>${je(e.text)}</a:t></a:r>`).join("") || "<a:endParaRPr lang=\"en-US\"/>"}</a:p>`;
}
function Zr(e) {
	return `<p:txBody><a:bodyPr wrap="square"><a:normAutofit/></a:bodyPr><a:lstStyle/>${(e && e.length ? e : [{ runs: [] }]).map(Xr).join("")}</p:txBody>`;
}
function Qr(e) {
	return `<a:xfrm${e.rot ? ` rot="${Math.round(e.rot * 6e4)}"` : ""}><a:off x="${Math.round(e.x)}" y="${Math.round(e.y)}"/><a:ext cx="${Math.round(e.w)}" cy="${Math.round(e.h)}"/></a:xfrm>`;
}
function $r(e, t) {
	if (e.table) return yr(e, t);
	if (e.raw && e.chart) {
		let t = T(e.raw), n = t.children.find((e) => e.localName === "xfrm"), r = n?.children.find((e) => e.localName === "off"), i = n?.children.find((e) => e.localName === "ext");
		return r?.setAttribute("x", Math.round(e.x)), r?.setAttribute("y", Math.round(e.y)), i?.setAttribute("cx", Math.round(e.w)), i?.setAttribute("cy", Math.round(e.h)), E(t);
	}
	if (e.raw != null) return e.raw;
	if (e.kind === "pic" && e.image) {
		let n = e.image.rId;
		return `<p:pic><p:nvPicPr><p:cNvPr id="${t}" name="${w(e.name || "Picture")}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${n}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${Qr(e)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
	}
	let n = e.kind === "cxnSp" ? "p:cxnSp" : "p:sp", r = e.kind === "cxnSp" ? "p:nvCxnSpPr" : "p:nvSpPr", i = e.kind === "cxnSp" ? "p:cNvCxnSpPr" : "p:cNvSpPr", a = `<a:prstGeom prst="${w(e.preset || "rect")}"><a:avLst/></a:prstGeom>`, o = e.kind === "cxnSp" ? "" : Zr(e.text), s = e.placeholder ? `<p:nvPr><p:ph type="${w(e.placeholder.type)}" idx="${e.placeholder.index}"/></p:nvPr>` : "<p:nvPr/>", c = e.placeholder && !e.w && !e.h ? "" : Qr(e);
	return `<${n}><${r}><p:cNvPr id="${t}" name="${w(e.name || "Shape")}"/><${i}/>${s}</${r}><p:spPr>${c}${a}${qr(e.fill)}${Jr(e.line)}</p:spPr>${o}</${n}>`;
}
function ei(e, t, n) {
	let r = new Set(e.shapes.map((e) => e.sourceId)), i = 2, a = e.background ? `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${Kr(e.background)}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>` : "", o = /* @__PURE__ */ new Map();
	if (e.sourceContent && t.has(n)) {
		let [, r] = JSON.parse(e.sourceContent), i = t.xml(n).getElementsByTagNameNS(Q, "spTree")[0], a = new Map(r.map((e) => [e.sourceId, e]));
		for (let e of i?.children || []) {
			let t = Number(e.getElementsByTagNameNS(Q, "cNvPr")[0]?.getAttribute("id")), n = a.get(t);
			n && o.set(JSON.stringify(n), E(e));
		}
	}
	let s = e.shapes.map((e) => {
		let t = o.get(JSON.stringify(e.chart ? {
			...e,
			chart: void 0
		} : e));
		if (t) return t;
		for (; r.has(i);) i++;
		return $r(e, e.sourceId ?? i++);
	}).join(""), c = n;
	if (c && t.has(c)) {
		let e = t.xml(c).cloneNode(!0), n = e.getElementsByTagNameNS(Q, "spTree")[0], r = n?.parentElement;
		if (n && r) {
			for (let e of [...n.children]) [
				"sp",
				"pic",
				"cxnSp",
				"graphicFrame",
				"grpSp",
				"AlternateContent"
			].includes(e.localName) && e.remove();
			let t = n.children.find((e) => e.localName === "extLst");
			t?.remove();
			for (let e of [...T(`<root ${$}>${s}</root>`).children]) n.appendChild(e);
			return t && n.appendChild(t), a && (r.children.find((e) => e.localName === "bg")?.remove(), n.replaceWith(T(`<root ${$}>${a}</root>`).children[0], n.cloneNode(!0))), e.setAttribute("xmlns:p", Q), e.setAttribute("xmlns:a", Wr), e.setAttribute("xmlns:r", Gr), E(e);
		}
	}
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:sld ${$}><p:cSld>${a}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` + s + "</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>";
}
var ti = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<a:theme xmlns:a="${Wr}" name="Office Theme"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`, ni = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:sldMaster ${$}><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`, ri = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:sldLayout ${$} type="blank" preserve="1"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`, ii = {
	pres: "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
	master: "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
	layout: "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
	slide: "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
	theme: "application/vnd.openxmlformats-officedocument.theme+xml"
};
async function ai(e, t = {}) {
	let n = Re[t.format || e.format || "pptx"] || Re.pptx, r = t.pkg?.fork() || Ge("ppt/presentation.xml", "", n);
	e = $n(e);
	let i = /* @__PURE__ */ new Set();
	for (let t of e.slides) for (let { chart: e } of t.shapes) e?.edited && !i.has(e.part) && (await sr(r, e), i.add(e.part));
	for (let [t, n] of Object.entries(e.masters ?? {})) {
		if (!n.edited || !n.background || !/^#[a-f\d]{6}$/i.test(n.background) || !r.has(t)) continue;
		let e = r.xml(t), i = e.children.find((e) => e.localName === "cSld"), a = i?.children.find((e) => e.localName === "spTree");
		if (!a || !i || e.localName !== "sldMaster") continue;
		let o = T(`<p:bg ${$}><p:bgPr><a:solidFill><a:srgbClr val="${Kr(n.background)}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`), s = i.children.find((e) => e.localName === "bg");
		s ? s.replaceWith(o) : a.replaceWith(o, a.cloneNode(!0)), r.setPart(t, E(e));
	}
	let a = /* @__PURE__ */ new Set();
	for (let t of e.layouts ?? []) for (let e of Object.values(t.boxes)) {
		if (!e.edited || !e.owner || !e.shapeId) continue;
		let n = e.owner + "#" + e.shapeId;
		if (a.has(n)) continue;
		if (a.add(n), e.owner !== t.master && e.owner !== t.part) throw Error("Invalid placeholder owner");
		let i = r.xml(e.owner), o = i.getElementsByTagNameNS(Q, "spTree")[0]?.children.filter((t) => t.localName === "sp" && Number(t.getElementsByTagNameNS(Q, "cNvPr")[0]?.getAttribute("id")) === e.shapeId), s = o?.[0]?.children.find((e) => e.localName === "spPr")?.children.find((e) => e.localName === "xfrm"), c = s?.children.find((e) => e.localName === "off"), l = s?.children.find((e) => e.localName === "ext");
		if (o?.length !== 1 || !c || !l || !o[0].getElementsByTagNameNS(Q, "ph").length) throw Error("Placeholder changed");
		c.setAttribute("x", e.x), c.setAttribute("y", e.y), l.setAttribute("cx", e.w), l.setAttribute("cy", e.h), r.setPart(e.owner, E(i));
	}
	let o = 1, s = e.slides.map((e) => {
		if (e.part && r.has(e.part)) return e.part;
		for (; r.has(`ppt/slides/slide${o}.xml`);) o++;
		let t = `ppt/slides/slide${o++}.xml`;
		return e.duplicateOf && r.has(e.duplicateOf) && (r.copySiblingRels(e.duplicateOf, t, [D.rel + "/notesSlide", D.rel + "/comments"]), r.addPart(t, r.bytes(e.duplicateOf), ii.slide)), t;
	});
	for (let t = 0; t < e.slides.length; t++) {
		let n = s[t];
		for (let i of e.slides[t].shapes) if (i.kind === "pic" && i.image && i.image.url && (!i.image.part || !r.has(i.image.part))) {
			let e = await fetch(i.image.url), t = new Uint8Array(await e.arrayBuffer()), a = (i.image.part.split(".").pop() || "png").toLowerCase(), o = r.nextMediaName(a === "jpg" ? "jpeg" : a), s = "ppt/media/" + o;
			r.addPart(s, t), i.image.rId = r.addRel(n, D.rel + "/image", "../media/" + o), i.image.part = s;
		}
	}
	if (e.slides.forEach((n, i) => {
		let a = s[i], o = !r.has(a);
		if ((o || n.sourceContent !== Xn(n)) && r.addPart(a, ei(n, r, a), ii.slide), !!n.hidden != (!o && !!n.sourceHidden)) {
			let e = r.xml(a);
			e.setAttribute("show", n.hidden ? "0" : "1"), r.setPart(a, E(e));
		}
		if (n.transitionEdited || o && (n.transition || n.advanceMs != null)) {
			let e = r.xml(a);
			if (e.children.find((e) => e.localName === "transition")?.remove(), n.transition || n.advanceMs != null) {
				let t = n.advanceMs == null ? "" : ` advTm="${Math.max(0, Math.round(n.advanceMs))}"`, r = n.transition === "fade" ? "<p:fade/>" : n.transition === "push" || n.transition === "wipe" ? `<p:${n.transition} dir="l"/>` : "", i = T(`<p:transition ${$} advClick="${n.advanceClick === !1 ? 0 : 1}"${t}>${r}</p:transition>`), a = e.children.find((e) => e.localName === "timing" || e.localName === "extLst");
				a ? a.replaceWith(i, a.cloneNode(!0)) : e.appendChild(i);
			}
			r.setPart(a, E(e));
		}
		if (n.timingEdited) {
			let e = r.xml(a);
			Cr(e, n), r.setPart(a, E(e));
		}
		let c = D.rel + "/slideLayout";
		if (n.layoutPart && r.has(n.layoutPart) && e.layouts?.some((e) => e.part === n.layoutPart) && r.related(a, c)[0] !== n.layoutPart) {
			for (let e of r.relsOf(a)) e.type === c && r.removeRel(a, e.id);
			r.addRel(a, c, "/" + n.layoutPart);
		} else if (!r.related(a, c).length) {
			let e = t.slideParts?.flatMap((e) => r.related(e, D.rel + "/slideLayout"))[0] || "ppt/slideLayouts/slideLayout1.xml";
			r.addRel(a, D.rel + "/slideLayout", "../" + e.slice(4));
		}
	}), t.pkg) oi(r, s);
	else {
		r.addPart("ppt/theme/theme1.xml", ti, ii.theme), r.addPart("ppt/slideMasters/slideMaster1.xml", ni, ii.master), r.addPart("ppt/slideLayouts/slideLayout1.xml", ri, ii.layout), r.addRel("ppt/slideMasters/slideMaster1.xml", D.rel + "/slideLayout", "../slideLayouts/slideLayout1.xml"), r.addRel("ppt/slideMasters/slideMaster1.xml", D.rel + "/theme", "../theme/theme1.xml"), r.addRel("ppt/slideLayouts/slideLayout1.xml", D.rel + "/slideMaster", "../slideMasters/slideMaster1.xml");
		let t = e.slides.map((e, t) => `<p:sldId id="${256 + t}" r:id="rId${t + 2}"/>`).join("");
		r.setPart("ppt/presentation.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:presentation ${$}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${t}</p:sldIdLst><p:sldSz cx="${e.slideW}" cy="${e.slideH}"/><p:notesSz cx="${e.slideH}" cy="${e.slideW}"/></p:presentation>`);
		let n = ["<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"];
		n.push(`<Relationship Id="rId1" Type="${D.rel}/slideMaster" Target="slideMasters/slideMaster1.xml"/>`), e.slides.forEach((e, t) => n.push(`<Relationship Id="rId${t + 2}" Type="${D.rel}/slide" Target="slides/slide${t + 1}.xml"/>`)), n.push("</Relationships>"), r.setPart("ppt/_rels/presentation.xml.rels", n.join(""));
	}
	return e.slides.forEach((e, t) => Ur(r, s[t], e)), r.save(n.mime);
}
function oi(e, t) {
	let n = "ppt/presentation.xml", r = e.xml(n), i = r.children.find((e) => e.localName === "sldIdLst");
	if (!i) {
		i = T(`<p:sldIdLst ${$}/>`);
		let e = r.children.find((e) => e.localName === "sldSz" || e.localName === "notesSz");
		e ? e.replaceWith(i, e.cloneNode(!0)) : r.appendChild(i);
	}
	let a = /* @__PURE__ */ new Map(), o = /* @__PURE__ */ new Set();
	for (let r of i.children) {
		let i = e.rel(n, r.getAttributeNS(Gr, "id") || "");
		if (!i) continue;
		let s = Ve(n, i.target);
		a.set(s, r), o.add(Number(r.getAttribute("id"))), t.includes(s) || e.removeRel(n, i.id);
	}
	if (t.length === a.size && t.every((e, t) => a.get(e) === i.children[t])) return;
	for (let e of [...i.children]) e.remove();
	let s = 256;
	for (let r of t) {
		let t = a.get(r);
		if (t) {
			i.appendChild(t);
			continue;
		}
		for (; o.has(s);) s++;
		let c = e.addRel(n, D.rel + "/slide", r.slice(4));
		i.appendChild(T(`<p:sldId ${$} id="${s++}" r:id="${c}"/>`));
	}
	e.setPart(n, E(r));
}
export { Kt as A, Xn as C, gn as D, zn as E, st as F, ct as I, Rt as M, wt as N, Zt as O, mt as P, Vn as S, Wn as T, Zn as _, dr as a, K as b, or as c, er as d, qn as f, Jn as g, Hn as h, _r as i, Vt as j, Jt as k, cr as l, $n as m, Fr as n, fr as o, Un as p, br as r, ur as s, ai as t, tr as u, Yn as v, Kn as w, Bn as x, Qn as y };
