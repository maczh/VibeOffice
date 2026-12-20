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
function Ke(e) {
	return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + E(e);
}
// ../voffice-shared/src/online/types.ts
var O = class extends Error {
	status;
	constructor(e, t) {
		super(e), this.status = t;
	}
};
function qe(e) {
	try {
		let t = new URL(e).pathname.split("/").filter(Boolean).pop() || "document";
		return decodeURIComponent(t);
	} catch {
		return "document";
	}
}
function Je(e) {
	let t = {};
	return e.token ? t.Authorization = "Bearer " + e.token : e.username != null && (t.Authorization = "Basic " + btoa(unescape(encodeURIComponent(`${e.username}:${e.password ?? ""}`)))), t;
}
// ../voffice-shared/src/online/webdav.ts
async function Ye(e) {
	let t = await fetch(e.url, { headers: Je(e) });
	if (!t.ok) throw new O(`WebDAV GET failed: ${t.status} ${t.statusText}`, t.status);
	return {
		blob: await t.blob(),
		name: qe(e.url)
	};
}
async function Xe(e, t) {
	let n = await fetch(e.url, {
		method: "PUT",
		headers: {
			...Je(e),
			"Content-Type": t.type || "application/octet-stream"
		},
		body: t
	});
	if (!n.ok) throw new O(`WebDAV PUT failed: ${n.status} ${n.statusText}`, n.status);
}
// ../voffice-shared/src/online/s3.ts
var Ze = new TextEncoder(), Qe = (e) => Array.from(new Uint8Array(e), (e) => e.toString(16).padStart(2, "0")).join(""), $e = async (e) => Qe(await crypto.subtle.digest("SHA-256", typeof e == "string" ? Ze.encode(e) : e)), et = async (e, t) => {
	let n = await crypto.subtle.importKey("raw", e, {
		name: "HMAC",
		hash: "SHA-256"
	}, !1, ["sign"]);
	return crypto.subtle.sign("HMAC", n, Ze.encode(t));
}, tt = (e, t = !1) => encodeURIComponent(e).replace(/[!'()*]/g, (e) => "%" + e.charCodeAt(0).toString(16).toUpperCase()).replace(/%2F/g, t ? "/" : "%2F");
function nt(e) {
	let t = new URL(e.endpoint), n = e.key.replace(/^\/+/, "");
	return e.forcePathStyle ? t.pathname = "/" + e.bucket + "/" + n : (t.hostname = e.bucket + "." + t.hostname, t.pathname = "/" + n), t;
}
async function rt(e, t, n, r, i = {}) {
	let a = e.region || "us-east-1", o = (/* @__PURE__ */ new Date()).toISOString().replace(/[:-]|\.\d{3}/g, ""), s = o.slice(0, 8);
	for (let [e, n] of Object.entries(i)) t.searchParams.set(e, n);
	let c = await $e(r ?? ""), l = {
		host: t.host,
		"x-amz-content-sha256": c,
		"x-amz-date": o
	};
	e.sessionToken && (l["x-amz-security-token"] = e.sessionToken);
	let u = Object.keys(l).sort().join(";"), d = Object.keys(l).sort().map((e) => `${e}:${l[e].trim()}\n`).join(""), f = [...t.searchParams.entries()].sort(([e], [t]) => e < t ? -1 : +(e > t)).map(([e, t]) => `${tt(e)}=${tt(t)}`).join("&"), p = [
		n,
		tt(t.pathname, !0),
		f,
		d,
		u,
		c
	].join("\n"), m = `${s}/${a}/s3/aws4_request`, h = [
		"AWS4-HMAC-SHA256",
		o,
		m,
		await $e(p)
	].join("\n"), g = Qe(await et(await et(await et(await et(await et(Ze.encode("AWS4" + e.secretAccessKey), s), a), "s3"), "aws4_request"), h)), _ = `AWS4-HMAC-SHA256 Credential=${e.accessKeyId}/${m}, SignedHeaders=${u}, Signature=${g}`, v = {
		...l,
		Authorization: _
	};
	return delete v.host, fetch(t.toString(), {
		method: n,
		headers: v,
		body: r
	});
}
async function it(e) {
	let t = await rt(e, nt(e), "GET", null);
	if (!t.ok) throw new O(`S3 GET failed: ${t.status} ${t.statusText}`, t.status);
	return {
		blob: await t.blob(),
		name: qe(nt(e).toString())
	};
}
async function at(e, t) {
	let n = new Uint8Array(await t.arrayBuffer()), r = await rt(e, nt(e), "PUT", n);
	if (!r.ok) throw new O(`S3 PUT failed: ${r.status} ${r.statusText}`, r.status);
}
// ../voffice-shared/src/online/http.ts
async function ot(e) {
	let t = await fetch(e.url, { headers: e.headers });
	if (!t.ok) throw new O(`Download failed: ${t.status} ${t.statusText}`, t.status);
	let n = t.headers.get("Content-Disposition") || "", r = /filename\*?=(?:UTF-8''|")?([^";]+)/i.exec(n);
	return {
		blob: await t.blob(),
		name: r ? decodeURIComponent(r[1].replace(/"$/, "")) : qe(e.url)
	};
}
async function st(e, t, n) {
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
async function ct(e) {
	switch (e.kind) {
		case "webdav": return Ye(e);
		case "s3": return it(e);
		case "presigned": {
			let t = await fetch(e.url);
			if (!t.ok) throw new O(`Download failed: ${t.status} ${t.statusText}`, t.status);
			return {
				blob: await t.blob(),
				name: new URL(e.url).pathname.split("/").filter(Boolean).pop() || "document"
			};
		}
		case "http": return ot(e);
	}
}
async function lt(e, t, n) {
	switch (e.kind) {
		case "webdav": return Xe(e, t);
		case "s3": return at(e, t);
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
		case "post": return st(e, t, n);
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
var ut = {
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
}, dt = (e, t) => ut.get(e, t), ft = "vibeoffice.look";
function pt() {
	try {
		let e = localStorage.getItem(ft);
		if (e === "paper" || e === "paper2016") return e;
	} catch {}
	return "classic";
}
function mt(e) {
	try {
		localStorage.setItem(ft, e);
	} catch {}
}
function ht(e) {
	let t = m(e || pt()), n = m(t.value === "paper2016" ? "ribbon" : "bars");
	return x(t, (e) => {
		n.value = e === "paper2016" ? "ribbon" : "bars", mt(e);
	}), {
		look: t,
		layout: n
	};
}
// ../voffice-shared/src/ui/VoMenu.vue?vue&type=script&setup=true&lang.ts
var gt = {
	key: 0,
	class: "m-sep"
}, _t = {
	key: 1,
	class: "m-head"
}, vt = ["onMouseenter", "onClick"], yt = ["innerHTML"], bt = { class: "m-lbl" }, xt = { class: "m-key" }, St = { class: "m-sub" }, Ct = /* @__PURE__ */ s({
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
		let ce = (e) => e.checked ? e.radio ? "●" : "✓" : "", le = t(() => (e) => e ? dt(e) : "");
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
			}, [(p(!0), i(e, null, h(o.items, (t, n) => (p(), i(e, { key: n }, [t.sep ? (p(), i("div", gt)) : t.head ? (p(), i("div", _t, v(t.head), 1)) : (p(), i("div", {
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
				}, null, 8, yt)) : t.checked ? (p(), i("span", {
					key: 1,
					class: l(["m-check", { "m-radio": t.radio }])
				}, v(ce(t)), 3)) : r("", !0)], 2),
				a("span", bt, v(t.label), 1),
				a("span", xt, v(t.key || ""), 1),
				a("span", St, v(t.sub?.length ? "▶" : ""), 1)
			], 42, vt))], 64))), 128)), S.value >= 0 && o.items[S.value]?.sub ? (p(), n(c, {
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
}), wt = [
	"onClick",
	"onMouseenter",
	"onKeydown"
], Tt = /* @__PURE__ */ s({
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
		}, v(e.label), 43, wt))), 128)), o.value >= 0 ? (p(), n(Ct, {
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
}), Et = { class: "toolbar" }, Dt = {
	key: 0,
	class: "tb-grip"
}, Ot = {
	key: 0,
	class: "tb-sep"
}, kt = [
	"value",
	"disabled",
	"readonly",
	"onFocus",
	"onChange"
], At = ["onClick"], jt = {
	key: 0,
	class: "tb-split"
}, Mt = ["title", "onClick"], Nt = ["innerHTML"], Pt = {
	key: 1,
	class: "tb-lbl"
}, Ft = ["onClick"], It = ["title", "onClick"], Lt = ["innerHTML"], Rt = {
	key: 1,
	class: "tb-lbl"
}, zt = /* @__PURE__ */ s({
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
		let x = (e) => e ? dt(e) : "";
		return (m, _) => (p(), i("div", Et, [
			t.grip === !1 ? r("", !0) : (p(), i("span", Dt)),
			(p(!0), i(e, null, h(t.items, (t, n) => (p(), i(e, { key: n }, [t.kind === "sep" ? (p(), i("span", Ot)) : t.kind === "combo" ? (p(), i("div", {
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
			}, null, 40, kt), a("button", {
				class: "combo-btn",
				tabindex: "-1",
				onClick: (e) => y(t, e)
			}, [..._[2] ||= [a("span", { class: "dd-arrow" }, null, -1)]], 8, At)], 6)) : (p(), i(e, { key: 2 }, [t.menu?.length ? (p(), i("span", jt, [a("button", {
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
			}, null, 8, Nt)) : r("", !0), t.label ? (p(), i("span", Pt, v(t.label), 1)) : r("", !0)], 10, Mt), a("button", {
				class: "tb-dd",
				tabindex: "-1",
				onClick: (e) => f(t, e)
			}, [..._[3] ||= [a("span", { class: "dd-arrow" }, null, -1)]], 8, Ft)])) : (p(), i("button", {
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
			}, null, 8, Lt)) : r("", !0), t.label ? (p(), i("span", Rt, v(t.label), 1)) : r("", !0)], 10, It))], 64))], 64))), 128)),
			o.value ? (p(), n(Ct, {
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
}), Bt = { class: "statusbar" }, Vt = ["title", "onClick"], Ht = /* @__PURE__ */ s({
	__name: "VoStatusBar",
	props: { cells: {} },
	setup(t) {
		return (n, r) => (p(), i("div", Bt, [(p(!0), i(e, null, h(t.cells, (e, t) => (p(), i("div", {
			key: t,
			class: l(["sb-cell", {
				grow: e.grow,
				flag: e.flag,
				on: e.on,
				act: e.act
			}]),
			title: e.tip,
			onClick: (t) => e.run?.()
		}, v(e.text), 11, Vt))), 128)), g(n.$slots, "default")]));
	}
}), Ut = ["aria-label"], Wt = { class: "dlg-ttl" }, Gt = { class: "dlg-body" }, Kt = {
	key: 0,
	class: "dlg-foot"
}, qt = /* @__PURE__ */ s({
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
			}, [a("span", Wt, v(e.title), 1), a("button", {
				class: "dlg-x",
				"aria-label": "Close",
				onClick: n[0] ||= (e) => o("close")
			}, "✕")], 32),
			a("div", Gt, [g(t.$slots, "default")]),
			t.$slots.foot ? (p(), i("div", Kt, [g(t.$slots, "foot")])) : r("", !0)
		], 12, Ut)], 2));
	}
}), Jt = {
	class: "toast",
	role: "status"
}, Yt = /* @__PURE__ */ s({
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
		}), d(() => clearTimeout(a)), (t, n) => (p(), i("div", Jt, [o(v(e.message), 1), g(t.$slots, "default")]));
	}
}), Xt = { class: "busy" }, Zt = { class: "busy-box" }, Qt = /* @__PURE__ */ s({
	__name: "VoBusy",
	props: { label: {} },
	setup(e) {
		return (t, n) => (p(), i("div", Xt, [a("div", Zt, [n[0] ||= a("span", { class: "busy-spin" }, null, -1), a("span", null, v(e.label || "Working…"), 1)])]));
	}
}), $t = { class: "rb-bar" }, en = { class: "rb-tabs" }, tn = ["onClick"], nn = { class: "rb-panelwrap" }, rn = { class: "rb-groups" }, an = {
	key: 0,
	class: "tb-sep"
}, on = {
	key: 1,
	class: "tb-split rb-large"
}, sn = ["title", "onClick"], cn = ["innerHTML"], ln = {
	key: 1,
	class: "tb-lbl"
}, un = ["onClick"], dn = ["title", "onClick"], fn = ["innerHTML"], pn = {
	key: 1,
	class: "tb-lbl"
}, mn = {
	key: 2,
	class: "dd-arrow"
}, hn = { class: "rb-label" }, gn = ["onClick"], _n = /* @__PURE__ */ s({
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
		let ne = (e) => e ? dt(e, 24) : "", re = (e) => e.kind === "button";
		return (t, c) => (p(), i("div", { class: l(["ribbon", {
			collapsed: g.value,
			peek: _.value
		}]) }, [
			a("div", $t, [a("div", en, [a("button", {
				class: "rb-tab file",
				onClick: c[0] ||= (e) => C("file")
			}, "File"), (p(!0), i(e, null, h(s.tabs, (e) => (p(), i("button", {
				key: e.id,
				class: l(["rb-tab", {
					on: f.value === e.id,
					ctx: e.ctx
				}]),
				onClick: (t) => C(e.id)
			}, v(e.label), 11, tn))), 128))]), a("button", {
				class: "rb-pin",
				title: "Collapse the ribbon",
				onClick: c[1] ||= (e) => {
					g.value = !g.value, _.value = !1;
				}
			}, "▴")]),
			a("div", nn, [S.value ? (p(), i("div", {
				key: 0,
				class: "rb-panel",
				onMouseleave: c[2] ||= (e) => _.value = !1
			}, [a("div", rn, [(p(!0), i(e, null, h(S.value.groups, (t) => (p(), i("div", {
				key: t.label,
				class: "rb-group"
			}, [a("div", { class: l(["rb-body", { "rb-col": t.rows }]) }, [(p(!0), i(e, null, h(t.items, (t, n) => (p(), i(e, { key: n }, [t.kind === "sep" ? (p(), i("span", an)) : re(t) && t.menu?.length ? (p(), i("span", on, [a("button", {
				class: l(["tb-btn", {
					on: t.on,
					dis: t.disabled
				}]),
				title: t.tip || t.label,
				onClick: (e) => ee(t)
			}, [t.icon ? (p(), i("span", {
				key: 0,
				innerHTML: ne(t.icon)
			}, null, 8, cn)) : r("", !0), t.label ? (p(), i("span", ln, v(t.label), 1)) : r("", !0)], 10, sn), a("button", {
				class: "tb-dd",
				onClick: (e) => te(t, e)
			}, [...c[4] ||= [a("span", { class: "dd-arrow" }, null, -1)]], 8, un)])) : re(t) ? (p(), i("button", {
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
				}, null, 8, fn)) : r("", !0),
				t.label ? (p(), i("span", pn, v(t.label), 1)) : r("", !0),
				t.menu?.length ? (p(), i("span", mn)) : r("", !0)
			], 10, dn)) : r("", !0)], 64))), 128))], 2), a("div", hn, [o(v(t.label) + " ", 1), t.launch ? (p(), i("button", {
				key: 0,
				class: "rb-launch",
				onClick: (e) => t.launch()
			}, "⌄", 8, gn)) : r("", !0)])]))), 128))])], 32)) : r("", !0)]),
			x.value ? (p(), n(Ct, {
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
}), vn = { class: "tabs-head" }, yn = ["onClick"], bn = { class: "tabs-body" }, xn = { class: "field wide" }, Sn = { class: "field wide" }, Cn = { class: "field wide" }, wn = { class: "field wide" }, Tn = { class: "field wide" }, En = { class: "field wide" }, Dn = { class: "field wide" }, On = ["placeholder"], kn = { class: "field wide" }, An = { class: "field wide" }, jn = { class: "field wide" }, Mn = { class: "field wide" }, Nn = { class: "ck" }, Pn = { class: "field wide" }, Fn = {
	key: 0,
	class: "field wide"
}, In = {
	key: 3,
	class: "field wide"
}, Ln = { class: "field wide" }, Rn = { class: "field wide" }, zn = ["disabled"], Bn = /* @__PURE__ */ s({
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
		return (t, c) => (p(), n(qt, {
			title: s.mode === "open" ? "Open from Online Location" : "Save to Online Location",
			width: 460,
			onClose: c[18] ||= (e) => d("close")
		}, {
			foot: S(() => [a("button", {
				class: "btn primary",
				disabled: !x.value,
				onClick: ee
			}, v(s.mode === "open" ? "Open" : "Save"), 9, zn), a("button", {
				class: "btn",
				onClick: c[17] ||= (e) => d("close")
			}, "Cancel")]),
			default: S(() => [a("div", vn, [(p(!0), i(e, null, h(_.value, ([e, t]) => (p(), i("button", {
				key: e,
				class: l(["tab", { on: f.value === e }]),
				onClick: (t) => f.value = e
			}, v(t), 11, yn))), 128))]), a("div", bn, [f.value === "webdav" ? (p(), i(e, { key: 0 }, [
				a("div", xn, [c[19] ||= a("label", null, "URL", -1), C(a("input", {
					"onUpdate:modelValue": c[0] ||= (e) => g.value.url = e,
					type: "text",
					placeholder: "https://dav.example.com/files/report.docx",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.url]])]),
				a("div", Sn, [c[20] ||= a("label", null, "Username", -1), C(a("input", {
					"onUpdate:modelValue": c[1] ||= (e) => g.value.username = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.username]])]),
				a("div", Cn, [c[21] ||= a("label", null, "Password", -1), C(a("input", {
					"onUpdate:modelValue": c[2] ||= (e) => g.value.password = e,
					type: "password",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.password]])]),
				a("div", wn, [c[22] ||= a("label", null, "Bearer token", -1), C(a("input", {
					"onUpdate:modelValue": c[3] ||= (e) => g.value.token = e,
					type: "text",
					placeholder: "(instead of username/password)",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.token]])])
			], 64)) : f.value === "s3" ? (p(), i(e, { key: 1 }, [
				a("div", Tn, [c[23] ||= a("label", null, "Endpoint", -1), C(a("input", {
					"onUpdate:modelValue": c[4] ||= (e) => g.value.endpoint = e,
					type: "text",
					placeholder: "https://s3.amazonaws.com",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.endpoint]])]),
				a("div", En, [c[24] ||= a("label", null, "Bucket", -1), C(a("input", {
					"onUpdate:modelValue": c[5] ||= (e) => g.value.bucket = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.bucket]])]),
				a("div", Dn, [c[25] ||= a("label", null, "Object key", -1), C(a("input", {
					"onUpdate:modelValue": c[6] ||= (e) => g.value.key = e,
					type: "text",
					placeholder: s.fileName || "documents/report.docx",
					style: { flex: "1" }
				}, null, 8, On), [[b, g.value.key]])]),
				a("div", kn, [c[26] ||= a("label", null, "Region", -1), C(a("input", {
					"onUpdate:modelValue": c[7] ||= (e) => g.value.region = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.region]])]),
				a("div", An, [c[27] ||= a("label", null, "Access key ID", -1), C(a("input", {
					"onUpdate:modelValue": c[8] ||= (e) => g.value.accessKeyId = e,
					type: "text",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.accessKeyId]])]),
				a("div", jn, [c[28] ||= a("label", null, "Secret key", -1), C(a("input", {
					"onUpdate:modelValue": c[9] ||= (e) => g.value.secretAccessKey = e,
					type: "password",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.secretAccessKey]])]),
				a("div", Mn, [c[29] ||= a("label", null, "Session token", -1), C(a("input", {
					"onUpdate:modelValue": c[10] ||= (e) => g.value.sessionToken = e,
					type: "text",
					placeholder: "(optional)",
					style: { flex: "1" }
				}, null, 512), [[b, g.value.sessionToken]])]),
				a("label", Nn, [C(a("input", {
					"onUpdate:modelValue": c[11] ||= (e) => g.value.forcePathStyle = e,
					type: "checkbox"
				}, null, 512), [[y, g.value.forcePathStyle]]), c[30] ||= o(" Path-style addressing (MinIO)", -1)])
			], 64)) : f.value === "presigned" ? (p(), i(e, { key: 2 }, [a("div", Pn, [c[31] ||= a("label", null, "GET URL", -1), C(a("input", {
				"onUpdate:modelValue": c[12] ||= (e) => g.value.url = e,
				type: "text",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.url]])]), s.mode === "save" ? (p(), i("div", Fn, [c[32] ||= a("label", null, "PUT URL", -1), C(a("input", {
				"onUpdate:modelValue": c[13] ||= (e) => g.value.putUrl = e,
				type: "text",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.putUrl]])])) : r("", !0)], 64)) : f.value === "http" ? (p(), i("div", In, [c[33] ||= a("label", null, "URL", -1), C(a("input", {
				"onUpdate:modelValue": c[14] ||= (e) => g.value.url = e,
				type: "text",
				placeholder: "https://example.com/report.docx",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.url]])])) : (p(), i(e, { key: 4 }, [a("div", Ln, [c[34] ||= a("label", null, "POST URL", -1), C(a("input", {
				"onUpdate:modelValue": c[15] ||= (e) => g.value.postUrl = e,
				type: "text",
				placeholder: "https://example.com/upload",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.postUrl]])]), a("div", Rn, [c[35] ||= a("label", null, "Form field", -1), C(a("input", {
				"onUpdate:modelValue": c[16] ||= (e) => g.value.field = e,
				type: "text",
				style: { flex: "1" }
			}, null, 512), [[b, g.value.field]])])], 64)), c[36] ||= a("p", { class: "tp-note" }, "The server must allow this page's origin (CORS). Credentials stay in this page; nothing is sent anywhere else.", -1)])]),
			_: 1
		}, 8, ["title"]));
	}
}), Vn = 0, Hn = (e = "b") => `${e}${++Vn}_${Math.random().toString(36).slice(2, 7)}`, K = (e) => ({
	kind: "p",
	id: Hn("p"),
	runs: [],
	pPr: e
}), Un = () => ({
	pageW: 12240,
	pageH: 15840,
	margins: {
		top: 1440,
		right: 1440,
		bottom: 1440,
		left: 1440
	}
}), Wn = () => ({
	blocks: [K()],
	section: Un(),
	styles: [
		{
			id: "Normal",
			name: "Normal"
		},
		{
			id: "Heading1",
			name: "Heading 1",
			rPr: {
				bold: !0,
				size: 16
			},
			pPr: {
				spaceBefore: 12,
				spaceAfter: 6
			}
		},
		{
			id: "Heading2",
			name: "Heading 2",
			rPr: {
				bold: !0,
				size: 13
			},
			pPr: {
				spaceBefore: 10,
				spaceAfter: 4
			}
		},
		{
			id: "Heading3",
			name: "Heading 3",
			rPr: {
				bold: !0,
				size: 12
			},
			pPr: {
				spaceBefore: 8,
				spaceAfter: 4
			}
		}
	],
	defaultFont: "Calibri",
	defaultSize: 11,
	format: "docx"
}), q = (e) => e.kind === "p", Gn = (e) => e.kind === "tbl";
function Kn(e) {
	return Gn(e) ? e.rows.map((e) => e.map((e) => e.paras.map(J).join(" ")).join("	")).join("\n") : J(e);
}
function J(e) {
	return e.runs.map((e) => e.text ?? (e.review?.kind === "ins" ? e.review.text : e.tab ? "	" : e.br ? "\n" : "")).join("");
}
function qn(e, { start: t, end: n }) {
	let r = J(e);
	return !e.raw && e.pPr?.numId == null && e.runs.every((e) => e.text != null && !e.raw && !e.review && !e.hyperlink && !e.image && !e.br && !e.tab) && Number.isInteger(t) && Number.isInteger(n) && t >= 0 && n <= r.length && t < n && !/[\uDC00-\uDFFF]/.test(r.charAt(t) + r.charAt(n));
}
function Jn(e, t, n) {
	let r = e.blocks.indexOf(t), i = n.endId ? e.blocks.findIndex((e) => e.id === n.endId) : r;
	if (r < 0 || i < r) return;
	let a = e.blocks[i];
	if (q(a)) {
		if (r === i) return qn(t, n) ? a : void 0;
		if (qn(t, {
			start: n.start,
			end: J(t).length
		}) && qn(a, {
			start: 0,
			end: n.end
		}) && !e.blocks.slice(r + 1, i).some((e) => !q(e) || e.raw || e.runs.some((e) => e.review || e.raw))) return a;
	}
}
function Yn(e, t, n) {
	for (let r = 0; r < e.runs.length; r++) {
		let i = e.runs[r], a = i.text;
		if (t > a.length) {
			t -= a.length;
			continue;
		}
		let o = t ? [{
			...i,
			text: a.slice(0, t)
		}] : [], s = t < a.length ? [{
			...i,
			text: a.slice(t)
		}] : [];
		e.runs.splice(r, 1, ...o, ...n, ...s);
		return;
	}
}
function Xn(e, t, n, r, i) {
	let a = e.blocks.find((e) => e.id === t);
	if (!a || !q(a) || a.raw || !J(a).trim() || !n.trim() || !r.trim()) return !1;
	let o = i ? Jn(e, a, i) : a;
	if (!o) return !1;
	let s = e.comments ??= [], c = new Set(s.map((e) => Number(e.id))), l = 0;
	for (; c.has(l);) l++;
	s.push({
		id: String(l),
		author: n.trim(),
		text: r,
		date: (/* @__PURE__ */ new Date()).toISOString(),
		added: !0
	});
	let u = {
		raw: `<w:commentRangeStart w:id="${l}"/>`,
		display: ""
	}, d = [{
		raw: `<w:commentRangeEnd w:id="${l}"/>`,
		display: ""
	}, {
		raw: `<w:r><w:commentReference w:id="${l}"/></w:r>`,
		display: `[${l}]`
	}];
	return i ? (Yn(o, i.end, d), Yn(a, i.start, [u])) : a.runs = [
		u,
		...a.runs,
		...d
	], !0;
}
function Zn(e) {
	return e.blocks.flatMap((e) => q(e) ? [e] : e.rows.flatMap((e) => e.flatMap((e) => e.paras))).flatMap((e) => {
		let t = e.runs.flatMap((t, n) => t.review ? [{
			p: e,
			index: n,
			change: t.review
		}] : []);
		return e.pPr?.mark && t.push({
			p: e,
			index: -1,
			change: e.pPr.mark
		}), t;
	});
}
function Qn(e, t, n) {
	if (!t?.change.replacement) return !1;
	let r = t.change.kind === "ins" === n;
	if (t.index === -1) {
		let n = e.blocks.indexOf(t.p), i = e.blocks[n + 1];
		return n < 0 || !i || !q(i) || !t.p.pPr ? !1 : (r ? (delete t.p.pPr.mark, delete t.p.pPr.markRaw) : (t.p.runs.push(...i.runs), t.p.pPr = i.pPr, e.blocks.splice(n + 1, 1)), !0);
	}
	return t.p.runs.splice(t.index, 1, ...r ? t.change.replacement : []), !0;
}
function $n(e, t, n) {
	return Qn(e, Zn(e)[t], n);
}
function er(e, t) {
	let n = 0;
	for (let r of Zn(e).reverse()) Qn(e, r, t) && n++;
	return n;
}
function tr(e) {
	return e.blocks.map(Kn).join("\n");
}
function nr(e) {
	let t = tr(e).trim();
	return t ? t.split(/\s+/).length : 0;
}
var rr = (e) => JSON.parse(JSON.stringify(e)), Y = D.w, ir = D.r, ar = 9525, X = 15, Z = (e, t) => e.children.filter((e) => e.localName === t), Q = (e, t) => e.children.find((e) => e.localName === t), $ = (e, t) => {
	if (!e) return null;
	let n = e.getAttribute(t);
	if (n != null) return n;
	let r = e.attributes.find((e) => e.localName === t);
	return r ? r.value : null;
}, or = (e) => e != null && e !== "0" && e !== "false" && e !== "none";
function sr(e) {
	if (!e) return;
	let t = {};
	Q(e, "b") && (t.bold = or($(Q(e, "b"), "val") || "1")), Q(e, "i") && (t.italic = or($(Q(e, "i"), "val") || "1")), Q(e, "u") && (t.underline = !0), Q(e, "strike") && (t.strike = or($(Q(e, "strike"), "val") || "1"));
	let n = Q(e, "rFonts");
	n && (t.font = $(n, "ascii") || $(n, "hAnsi") || void 0);
	let r = Q(e, "sz");
	r && (t.size = ($(r, "val") || 22) / 2);
	let i = Q(e, "color");
	i && $(i, "val") && $(i, "val") !== "auto" && (t.color = ("#" + $(i, "val")).toLowerCase());
	let a = Q(e, "highlight");
	a && (t.highlight = $(a, "val") || void 0);
	let o = Q(e, "vertAlign");
	return o && (t.vertAlign = $(o, "val") || void 0), Object.keys(t).length ? t : void 0;
}
function cr(e) {
	if (!e) return;
	let t = {}, n = Q(e, "rPr");
	n && (t.markRaw = E(n));
	let r = Q(e, "sectPr");
	r && (t.sectionRaw = E(r)), Q(e, "pageBreakBefore") && (t.pageBreakBefore = !0);
	let i = Q(e, "jc");
	if (i) {
		let e = $(i, "val") || "left";
		t.align = e === "both" ? "justify" : e === "start" ? "left" : e === "end" ? "right" : e;
	}
	let a = Q(e, "pStyle");
	a && (t.style = $(a, "val") || void 0);
	let o = Q(e, "numPr");
	if (o) {
		let e = Q(o, "ilvl"), n = Q(o, "numId");
		n && (t.numId = +($(n, "val") || 0)), e && (t.ilvl = +($(e, "val") || 0));
	}
	let s = Q(e, "ind");
	if (s) {
		let e = $(s, "left") || $(s, "start");
		e && (t.indent = Math.round(+e / X));
		let n = $(s, "hanging");
		n && (t.hanging = Math.round(+n / X));
	}
	let c = Q(e, "spacing");
	if (c) {
		let e = $(c, "before"), n = $(c, "after"), r = $(c, "line");
		e && (t.spaceBefore = Math.round(+e / X)), n && (t.spaceAfter = Math.round(+n / X)), r && $(c, "lineRule") !== "auto" ? t.line = Math.round(+r / X) : r && (t.line = r / 240);
	}
	return Object.keys(t).length ? t : void 0;
}
function lr(e, t, n) {
	let r = sr(Q(e, "rPr")), i = Q(e, "commentReference");
	if (i) return {
		raw: E(e),
		display: `[${$(i, "id")}]`
	};
	if (Q(e, "fldChar") || Q(e, "instrText")) return {
		raw: E(e),
		display: Q(e, "t")?.textContent || ""
	};
	if (Q(e, "br")) return {
		br: !0,
		rPr: r
	};
	if (Q(e, "tab")) return {
		tab: !0,
		rPr: r
	};
	let a = Q(e, "drawing");
	if (a) {
		let i = ur(a, t, n);
		return i ? {
			image: i,
			rPr: r
		} : {
			raw: E(e),
			rPr: r
		};
	}
	let o = Q(e, "t");
	if (o) return {
		text: o.textContent,
		rPr: r
	};
	let s = e.textContent;
	return s ? {
		text: s,
		rPr: r
	} : {
		raw: E(e),
		rPr: r
	};
}
function ur(e, t, n) {
	let r = e.getElementsByTagNameNS("*", "extent")[0], i = e.getElementsByTagNameNS(D.a, "blip")[0];
	if (!i) return null;
	let a = i.getAttributeNS(ir, "embed") || i.getAttribute("r:embed");
	if (!a) return null;
	let o = t.rel(n, a);
	if (!o) return null;
	let s = o.target.startsWith("/") ? o.target.slice(1) : dr(n, o.target), c = t.bytes(s);
	if (!c) return null;
	let l = s.split(".").pop() || "png", u = l === "jpg" || l === "jpeg" ? "image/jpeg" : l === "gif" ? "image/gif" : l === "svg" ? "image/svg+xml" : "image/" + l, d = URL.createObjectURL(new Blob([c], { type: u })), f = +($(r, "cx") || 0), p = +($(r, "cy") || 0);
	return {
		rId: a,
		part: s,
		url: d,
		w: Math.round(f / ar) || 100,
		h: Math.round(p / ar) || 100
	};
}
function dr(e, t) {
	let n = e.includes("/") ? e.slice(0, e.lastIndexOf("/") + 1) : "", r = [];
	for (let e of (n + t).split("/")) e !== "." && e !== "" && (e === ".." ? r.pop() : r.push(e));
	return r.join("/");
}
function fr(e, t, n) {
	let r = K(cr(Q(e, "pPr"))), i = -1, a = 0, o = -1, s = /* @__PURE__ */ new Map();
	for (let [t, n] of e.children.entries()) if (n.localName === "r") for (let e of Z(n, "fldChar")) {
		let n = $(e, "fldCharType");
		n === "begin" && a++ === 0 && (i = t, o = -1), n === "separate" && a === 1 && (o = t), n === "end" && a && --a === 0 && o > i && t > o && s.set(i, {
			end: t,
			separator: o
		});
	}
	for (let i = 0; i < e.children.length; i++) {
		let a = e.children[i], o = s.get(i);
		if (o) {
			let t = e.children.slice(i, o.end + 1);
			if (t.every((e) => e.localName === "r" && e.children.every((e) => [
				"rPr",
				"fldChar",
				"instrText",
				"t"
			].includes(e.localName)))) {
				let e = t.slice(o.separator - i + 1).flatMap((e) => Z(e, "t").map((e) => e.textContent)).join("");
				r.runs.push({
					raw: t.map((e) => E(e)).join(""),
					text: e,
					display: e
				}), i = o.end;
				continue;
			}
		}
		if (a.localName === "r") r.runs.push(lr(a, t, n));
		else if (a.localName === "hyperlink") {
			let e = a.getAttributeNS(ir, "id") || a.getAttribute("r:id") || "", i = (e ? t.rel(n, e) : void 0)?.target || "";
			for (let o of Z(a, "r")) {
				let a = lr(o, t, n);
				a.hyperlink = {
					rId: e,
					url: i
				}, r.runs.push(a);
			}
		} else if (a.localName !== "pPr") {
			if ([
				"bookmarkStart",
				"bookmarkEnd",
				"proofErr",
				"commentRangeStart",
				"commentRangeEnd"
			].includes(a.localName)) r.runs.push({
				raw: E(a),
				display: ""
			});
			else if (a.localName === "fldSimple") {
				let e = a.getElementsByTagNameNS(Y, "t").map((e) => e.textContent).join("");
				r.runs.push({
					raw: E(a),
					display: e,
					text: e
				});
			} else if (a.localName === "ins" || a.localName === "del") {
				let e = a.localName, t = e === "ins" ? "t" : "delText", n = a.getElementsByTagNameNS(Y, t).map((e) => e.textContent).join(""), i = a.children.every((e) => e.localName === "r" && Z(e, t).length === 1 && e.children.every((e) => e.localName === t || e.localName === "rPr")) ? a.children.map((e) => ({
					text: Q(e, t).textContent,
					rPr: sr(Q(e, "rPr"))
				})) : void 0;
				r.runs.push({
					raw: E(a),
					review: {
						kind: e,
						text: n,
						author: $(a, "author") || "",
						date: $(a, "date") || "",
						replacement: i
					}
				});
			} else r.runs.push({ raw: E(a) });
		}
	}
	return r;
}
function pr(e, t, n) {
	let r = Q(e, "tblGrid"), i = r ? Z(r, "gridCol").map((e) => Math.round(+($(e, "w") || 1e3) / X)) : [], a = [];
	for (let r of Z(e, "tr")) {
		let e = [];
		for (let i of Z(r, "tc")) {
			let r = Q(i, "tcPr"), a = { paras: [] }, o = r ? Q(r, "gridSpan") : void 0;
			o && (a.gridSpan = +($(o, "val") || 1));
			let s = r ? Q(r, "vMerge") : void 0;
			s && (a.vMerge = $(s, "val") === "restart" ? "restart" : "continue");
			let c = r ? Q(r, "shd") : void 0;
			c && $(c, "fill") && $(c, "fill") !== "auto" && (a.fill = "#" + $(c, "fill"));
			let l = r ? Q(r, "tcW") : void 0;
			l && (a.width = Math.round(+($(l, "w") || 0) / X));
			for (let e of Z(i, "p")) a.paras.push(fr(e, t, n));
			a.paras.length || a.paras.push(K()), e.push(a);
		}
		a.push(e);
	}
	return {
		kind: "tbl",
		id: Hn("t"),
		rows: a,
		widths: i
	};
}
function mr(e) {
	let t = [], n = "Calibri", r = 11;
	if (!e.has("word/styles.xml")) return {
		styles: t,
		defaultFont: n,
		defaultSize: r
	};
	let i = e.xml("word/styles.xml"), a = Q(i, "docDefaults"), o = sr(a ? Q(Q(a, "rPrDefault") || a, "rPr") : void 0);
	o?.font && (n = o.font), o?.size && (r = o.size);
	for (let e of Z(i, "style")) {
		let n = $(e, "styleId") || "", r = {
			id: n,
			name: $(Q(e, "name"), "val") || n
		}, i = Q(e, "basedOn");
		i && (r.basedOn = $(i, "val") || void 0), r.rPr = sr(Q(e, "rPr")), r.pPr = cr(Q(e, "pPr")), t.push(r);
	}
	return {
		styles: t,
		defaultFont: n,
		defaultSize: r
	};
}
function hr(e) {
	let t = {};
	if (!e.has("word/numbering.xml")) return t;
	let n = e.xml("word/numbering.xml"), r = {};
	for (let e of Z(n, "abstractNum")) {
		let t = $(e, "abstractNumId") || "", n = Z(e, "lvl").find((e) => $(e, "ilvl") === "0") || Z(e, "lvl")[0];
		r[t] = n && $(Q(n, "numFmt"), "val") || "bullet";
	}
	for (let e of Z(n, "num")) {
		let n = +($(e, "numId") || 0);
		t[n] = r[$(Q(e, "abstractNumId"), "val") || ""] || "bullet";
	}
	return t;
}
function gr(e, t, n) {
	let r = Q(e, "sectPr"), i = Un();
	if (!r) return i;
	let a = Q(r, "titlePg");
	i.differentFirst = !!a && ![
		"0",
		"false",
		"off"
	].includes($(a, "val") || "");
	let o = e.getElementsByTagNameNS(Y, "sectPr").length > 1;
	for (let e of ["header", "footer"]) {
		let a = Z(r, e + "Reference").find((e) => $(e, "type") === "default"), s = e === "header" ? "headerLocked" : "footerLocked";
		if (o && (i[s] = !0), !a) continue;
		let c = t.rel(n, a.getAttributeNS(ir, "id") || "");
		if (!c || c.mode === "External") {
			i[s] = !0;
			continue;
		}
		let l = Ve(n, c.target);
		if (!t.has(l)) {
			i[s] = !0;
			continue;
		}
		let u = t.xml(l), d = Z(u, "p"), f = d.map((e) => e.getElementsByTagNameNS(Y, "t").map((e) => e.textContent).join("")).join("\n");
		i[e] = i[e === "header" ? "sourceHeader" : "sourceFooter"] = f, (d.length !== u.children.length || d.some((e) => e.children.some((e) => e.localName !== "pPr" && (e.localName !== "r" || e.children.some((e) => e.localName !== "t" && e.localName !== "rPr"))))) && (i[s] = !0);
	}
	let s = Q(r, "pgSz");
	s && (i.pageW = +($(s, "w") || i.pageW), i.pageH = +($(s, "h") || i.pageH));
	let c = Q(r, "pgMar");
	return c && (i.headerDistance = Number($(c, "header") ?? 720), i.footerDistance = Number($(c, "footer") ?? 720), i.margins = {
		top: +($(c, "top") || 1440),
		right: +($(c, "right") || 1440),
		bottom: +($(c, "bottom") || 1440),
		left: +($(c, "left") || 1440)
	}), i;
}
async function _r(e) {
	let t = await Ue.open(e), n = t.main || "word/document.xml", r = t.xml(n), i = Q(r, "body") || r, a = [];
	for (let e of i.children) e.localName === "p" ? a.push(fr(e, t, n)) : e.localName === "tbl" ? a.push(pr(e, t, n)) : e.localName === "sectPr" || a.push({
		...K(),
		raw: E(e)
	});
	a.length || a.push(K());
	for (let [e, t] of a.entries()) {
		let n = a[e + 1];
		if (t.kind !== "p" || !t.pPr?.markRaw || n?.kind !== "p" || n.raw || t.raw) continue;
		let r = T(t.pPr.markRaw), i = r.children[0], o = i?.localName;
		if (r.children.length !== 1 || i.namespaceURI !== Y || !["ins", "del"].includes(o) || i.children.length) continue;
		let s = { ...t.pPr };
		delete s.markRaw;
		let c = { ...n.pPr };
		delete c.markRaw, s.sectionRaw || s.numId != null || s.pageBreakBefore || JSON.stringify(s) !== JSON.stringify(c) || (t.pPr.mark = {
			kind: o === "ins" ? "ins" : "del",
			author: $(i, "author") ?? "",
			date: $(i, "date") ?? "",
			text: "¶",
			replacement: []
		});
	}
	let { styles: o, defaultFont: s, defaultSize: c } = mr(t), l = {
		blocks: a,
		sourceBlocks: JSON.stringify(a),
		section: gr(i, t, n),
		styles: o,
		defaultFont: s,
		defaultSize: c,
		numbering: hr(t),
		format: t.variant("docx")
	}, u = new Set(r.getElementsByTagNameNS(Y, "*").map((e) => $(e, "id")).filter((e) => e != null).map(Number)), d = 0;
	for (let e of u) Number.isSafeInteger(e) && e >= d && e < 2147483647 && (d = e + 1);
	l.nextRevision = d;
	let f = t.related(n, ir + "/comments")[0];
	return f && t.has(f) && (l.comments = Z(t.xml(f), "comment").map((e) => ({
		id: $(e, "id") || "",
		author: $(e, "author") || "",
		date: $(e, "date") || "",
		text: e.getElementsByTagNameNS(Y, "p").map((e) => e.getElementsByTagNameNS(Y, "t").map((e) => e.textContent).join("")).join("\n")
	}))), {
		doc: l,
		pkg: t,
		part: n
	};
}
// src/engine/tracking.ts
function vr(e, t, n, r, i) {
	let a = e.blocks.indexOf(t), o = J(t);
	if (a < 0 || !yr(t) || !i.trim() || t.pPr?.sectionRaw || t.pPr?.pageBreakBefore || t.pPr?.markRaw || !Number.isInteger(n) || n < 0 || n > o.length || /[\uDC00-\uDFFF]/.test(o.charAt(n))) return;
	let s = e.blocks[a + 1];
	if (r === "ins") {
		if (t.pPr?.mark) return;
		s = K({ ...t.pPr });
		let r = [], i = 0;
		for (let a of t.runs) {
			if (a.review?.kind === "del") {
				(i <= n ? r : s.runs).push(a);
				continue;
			}
			let t = a.review?.text ?? a.text ?? "", o = Math.max(0, n - i);
			if (o >= t.length) r.push(a);
			else if (!o) s.runs.push(a);
			else if (a.review) {
				let n = (e, t) => ({
					rPr: a.rPr,
					review: {
						...a.review,
						localId: t,
						text: e,
						replacement: [{
							text: e,
							rPr: a.rPr
						}]
					}
				});
				r.push(n(t.slice(0, o), a.review.localId)), s.runs.push(n(t.slice(o), e.nextRevision++));
			} else r.push({
				...a,
				text: t.slice(0, o)
			}), s.runs.push({
				...a,
				text: t.slice(o)
			});
			i += t.length;
		}
		t.runs = r, e.blocks.splice(a + 1, 0, s);
	} else {
		if (n !== o.length || !s || !q(s) || !yr(s) || s.pPr?.sectionRaw || s.pPr?.pageBreakBefore || s.pPr?.markRaw) return;
		if (t.pPr?.mark?.kind === "ins") return t.runs.push(...s.runs), t.pPr = s.pPr, e.blocks.splice(a + 1, 1), {
			id: t.id,
			offset: n
		};
		if (t.pPr?.mark || JSON.stringify(t.pPr ?? {}) !== JSON.stringify(s.pPr ?? {})) return;
	}
	let c = e.nextRevision ?? 0;
	return e.nextRevision = c + 1, t.pPr = {
		...t.pPr,
		mark: {
			kind: r,
			localId: c,
			author: i,
			date: (/* @__PURE__ */ new Date()).toISOString(),
			text: "¶",
			replacement: []
		}
	}, {
		id: s.id,
		offset: 0
	};
}
function yr(e) {
	return !e.raw && e.pPr?.numId == null && e.runs.every((e) => !e.raw && !e.image && !e.hyperlink && !e.br && !e.tab && (!e.review || e.review.localId != null));
}
function br(e, t, n, r, i) {
	if (!yr(t) || !r.trim() || /[\r\n]/.test(n)) return !1;
	let a = J(t);
	if (n === a) return !0;
	let o = 0, s = 0, c = i ?? n.length;
	for (; o < c && o < a.length && a[o] === n[o];) o++;
	for (; s < Math.min(a.length, n.length) - o && a[a.length - 1 - s] === n[n.length - 1 - s];) s++;
	o && /[\uD800-\uDBFF]/.test(a[o - 1]) && o--, s && /[\uDC00-\uDFFF]/.test(a[a.length - s]) && s--;
	let l = a.length - s, u = n.slice(o, n.length - s), d = [], f = (/* @__PURE__ */ new Date()).toISOString(), p = 0, m, h = /* @__PURE__ */ new Set();
	function g(t, n, i) {
		if (!t) return;
		let a = n.rPr;
		if (!i) {
			d.push({
				text: t,
				rPr: a
			});
			return;
		}
		let o = d.at(-1);
		if (o?.review?.kind === i && o.review.author === r && JSON.stringify(o.rPr) === JSON.stringify(a)) {
			o.review.text += t, o.review.replacement = [{
				text: o.review.text,
				rPr: a
			}];
			return;
		}
		let s = n.review?.localId, c = s != null && !h.has(s), l = c ? s : e.nextRevision ?? 0;
		c || (e.nextRevision = l + 1), h.add(l), d.push({
			rPr: a,
			review: {
				kind: i,
				text: t,
				author: n.review?.author ?? r,
				date: n.review?.date ?? f,
				localId: l,
				replacement: [{
					text: t,
					rPr: a
				}]
			}
		});
	}
	let _ = !0;
	function v() {
		_ && g(u, { rPr: m }, "ins"), _ = !1;
	}
	for (let e of t.runs) {
		if (e.review?.kind === "del") {
			d.push({
				...e,
				review: { ...e.review }
			});
			continue;
		}
		let t = e.review?.text ?? e.text ?? "", n = Math.max(0, o - p), r = Math.max(0, l - p);
		p <= o && (m = e.rPr), p + t.length <= o || p >= l ? (p >= l && v(), g(t, e, e.review?.kind)) : (g(t.slice(0, n), e, e.review?.kind), e.review || g(t.slice(n, r), e, "del"), p + t.length >= l && v(), g(t.slice(r), e, e.review?.kind)), p += t.length;
	}
	return v(), t.runs = d, !0;
}
// src/engine/fields.ts
function xr(e) {
	let t = e.children, n = t[0];
	if (!n || n.namespaceURI !== D.w) return;
	if (t.length === 1 && n.localName === "fldSimple" && n.children.length === 1) return {
		field: n,
		instruction: n.getAttributeNS(D.w, "instr"),
		result: n.children[0]
	};
	if (t.length < 5 || t.some((e) => e.localName !== "r" || e.namespaceURI !== D.w)) return;
	let r = t.map((e) => e.children.filter((e) => e.localName !== "rPr"));
	if (r.some((e) => e.length !== 1 || e[0].namespaceURI !== D.w)) return;
	let i = r.map((e) => e[0]), a = (e, t) => i[e].localName === "fldChar" && i[e].getAttributeNS(D.w, "fldCharType") === t;
	if (!a(0, "begin") || !a(i.length - 3, "separate") || !a(i.length - 1, "end")) return;
	let o = i.slice(1, -3);
	if (!o.some((e) => e.localName !== "instrText")) return {
		field: i[0],
		instruction: o.map((e) => e.textContent).join(""),
		result: t[t.length - 2]
	};
}
function Sr(e, t) {
	let n = 0;
	return e.forEach((r, i) => {
		for (let a of r) if (!(a.kind !== "p" || a.raw)) for (let r of a.runs) {
			if (!r.raw || !/fldSimple|fldChar/.test(r.raw) || r.review) continue;
			let a = T(`<root xmlns:w="${D.w}">${r.raw}</root>`), o = xr(a);
			if (!o) continue;
			let { field: s, instruction: c, result: l } = o, u = s.getAttributeNS(D.w, "fldLock");
			if (u != null && ![
				"0",
				"false",
				"off"
			].includes(u)) continue;
			let d = c?.trim().match(/^(PAGE|NUMPAGES|FILENAME)(?:\s+\\\*\s+MERGEFORMAT)?$/i);
			if (!d || l.localName !== "r" || l.namespaceURI !== D.w || l.children.some((e) => e.namespaceURI !== D.w || !["t", "rPr"].includes(e.localName))) continue;
			let f = l.children.filter((e) => e.localName === "t");
			if (f.length !== 1) continue;
			let p = d[1].toUpperCase(), m = p === "FILENAME" ? t : String(p === "PAGE" ? i + 1 : e.length);
			f[0].textContent !== m && (f[0].textContent = m, s.removeAttribute("w:dirty"), r.raw = a.children.map((e) => E(e)).join(""), r.display = r.text = m, n++);
		}
	}), n;
}
// src/engine/docx-write.ts
var Cr = 15, wr = 9525, Tr = (e) => Math.round(e * Cr), Er = "xmlns:w=\"" + D.w + "\" xmlns:r=\"" + D.r + "\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"" + D.a + "\" xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"";
function Dr(e) {
	if (!e) return "";
	let t = "";
	return e.font && (t += `<w:rFonts w:ascii="${w(e.font)}" w:hAnsi="${w(e.font)}" w:cs="${w(e.font)}"/>`), e.bold && (t += "<w:b/>"), e.italic && (t += "<w:i/>"), e.strike && (t += "<w:strike/>"), e.underline && (t += "<w:u w:val=\"single\"/>"), e.color && (t += `<w:color w:val="${e.color.replace("#", "").toUpperCase()}"/>`), e.size && (t += `<w:sz w:val="${Math.round(e.size * 2)}"/><w:szCs w:val="${Math.round(e.size * 2)}"/>`), e.highlight && (t += `<w:highlight w:val="${w(e.highlight)}"/>`), e.vertAlign && (t += `<w:vertAlign w:val="${e.vertAlign}"/>`), t ? `<w:rPr>${t}</w:rPr>` : "";
}
function Or(e) {
	if (!e) return "";
	let t = "";
	if (e.style && (t += `<w:pStyle w:val="${w(e.style)}"/>`), e.pageBreakBefore && (t += "<w:pageBreakBefore/>"), e.numId != null && (t += `<w:numPr><w:ilvl w:val="${e.ilvl || 0}"/><w:numId w:val="${e.numId}"/></w:numPr>`), e.spaceBefore != null || e.spaceAfter != null || e.line != null) {
		let n = e.spaceBefore == null ? "" : ` w:before="${Tr(e.spaceBefore)}"`, r = e.spaceAfter == null ? "" : ` w:after="${Tr(e.spaceAfter)}"`, i = "";
		e.line != null && (i = e.line > 4 ? ` w:line="${Tr(e.line)}" w:lineRule="exact"` : ` w:line="${Math.round(e.line * 240)}" w:lineRule="auto"`), t += `<w:spacing${n}${r}${i}/>`;
	}
	if (e.indent != null || e.hanging != null) {
		let n = e.indent == null ? "" : ` w:left="${Tr(e.indent)}"`, r = e.hanging == null ? "" : ` w:hanging="${Tr(e.hanging)}"`;
		t += `<w:ind${n}${r}/>`;
	}
	if (e.align && (t += `<w:jc w:val="${e.align === "justify" ? "both" : e.align}"/>`), e.markRaw) t += e.markRaw;
	else if (e.mark?.localId != null) {
		let { kind: n, localId: r, author: i, date: a } = e.mark;
		t += `<w:rPr><w:${n} w:id="${r}" w:author="${w(i)}" w:date="${w(a)}"/></w:rPr>`;
	}
	return e.sectionRaw && (t += e.sectionRaw), t ? `<w:pPr>${t}</w:pPr>` : "";
}
function kr(e, t, n) {
	if (n && e.pkg.rel(e.part, n)) return n;
	let r = e.pkg.relsOf(e.part).find((e) => e.target === t && e.mode === "External");
	if (r) return r.id;
	let i = t;
	if (e.linkIds.has(i)) return e.linkIds.get(i);
	let a = e.pkg.addRel(e.part, D.rel + "/hyperlink", t, "External");
	return e.linkIds.set(i, a), a;
}
async function Ar(e, t) {
	if (t.part && e.pkg.has(t.part) && t.rId && e.pkg.rel(e.part, t.rId)) return t.rId;
	let n = await fetch(t.url), r = new Uint8Array(await n.arrayBuffer()), i = (t.part.split(".").pop() || "png").toLowerCase(), a = e.pkg.nextMediaName(i === "jpg" ? "jpeg" : i), o = (e.part.startsWith("word/") ? "word/media/" : "media/") + a;
	return e.pkg.addPart(o, r), e.pkg.addRel(e.part, D.rel + "/image", "media/" + a);
}
async function jr(e, t) {
	if (t.raw != null) return t.raw;
	let n = Dr(t.rPr);
	if (t.review?.localId != null) {
		let { kind: e, localId: r, text: i, author: a, date: o } = t.review, s = e === "del" ? "delText" : "t";
		return `<w:${e} w:id="${r}" w:author="${w(a)}" w:date="${w(o)}"><w:r>${n}<w:${s} xml:space="preserve">${je(i)}</w:${s}></w:r></w:${e}>`;
	}
	if (t.image) {
		let r = await Ar(e, t.image), i = Math.round(t.image.w * wr), a = Math.round(t.image.h * wr), o = ++e.picId;
		return `<w:r>${n}<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${i}" cy="${a}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${o}" name="Picture ${o}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${o}" name="Picture ${o}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${r}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${i}" cy="${a}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
	}
	let r = "";
	if (t.br && (r += "<w:br/>"), t.tab && (r += "<w:tab/>"), t.text != null) {
		let e = /^\s|\s$/.test(t.text) ? " xml:space=\"preserve\"" : "";
		r += `<w:t${e}>${je(t.text)}</w:t>`;
	}
	r ||= "<w:t xml:space=\"preserve\"></w:t>";
	let i = `<w:r>${n}${r}</w:r>`;
	return t.hyperlink ? `<w:hyperlink r:id="${kr(e, t.hyperlink.url, t.hyperlink.rId)}">${i}</w:hyperlink>` : i;
}
async function Mr(e, t) {
	if (t.raw != null && !t.runs.length) return t.raw;
	let n = [];
	for (let r of t.runs) n.push(await jr(e, r));
	return `<w:p>${Or(t.pPr)}${n.join("")}</w:p>`;
}
async function Nr(e, t) {
	let n = t.widths.map((e) => `<w:gridCol w:w="${Tr(e)}"/>`).join(""), r = "<w:tblBorders>" + [
		"top",
		"left",
		"bottom",
		"right",
		"insideH",
		"insideV"
	].map((e) => `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join("") + "</w:tblBorders>", i = [];
	for (let n of t.rows) {
		let t = [];
		for (let r of n) {
			let n = `<w:tcW w:w="${Tr(r.width || 100)}" w:type="dxa"/>`;
			r.gridSpan && r.gridSpan > 1 && (n += `<w:gridSpan w:val="${r.gridSpan}"/>`), r.vMerge && (n += r.vMerge === "restart" ? "<w:vMerge w:val=\"restart\"/>" : "<w:vMerge/>"), r.fill && (n += `<w:shd w:val="clear" w:color="auto" w:fill="${r.fill.replace("#", "").toUpperCase()}"/>`);
			let i = [];
			for (let t of r.paras) i.push(await Mr(e, t));
			t.push(`<w:tc><w:tcPr>${n}</w:tcPr>${i.join("")}</w:tc>`);
		}
		i.push(`<w:tr>${t.join("")}</w:tr>`);
	}
	return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${r}</w:tblPr><w:tblGrid>${n}</w:tblGrid>${i.join("")}</w:tbl>`;
}
function Pr(e) {
	let t = e.section || Un(), n = t.margins;
	return `<w:sectPr><w:pgSz w:w="${t.pageW}" w:h="${t.pageH}"/><w:pgMar w:top="${n.top}" w:right="${n.right}" w:bottom="${n.bottom}" w:left="${n.left}" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/><w:docGrid w:linePitch="360"/></w:sectPr>`;
}
function Fr(e, t, n) {
	let r = T(n ? E(n) : Pr(t).replace("<w:sectPr>", `<w:sectPr ${Er}>`)), i = t.section;
	for (let t of ["header", "footer"]) {
		let a = i[t], o = t === "header" ? i.sourceHeader : i.sourceFooter;
		if (a == null || n && (o === a || i[t === "header" ? "headerLocked" : "footerLocked"])) continue;
		let s = e.part.slice(0, e.part.lastIndexOf("/") + 1), c = 1;
		for (; e.pkg.has(`${s}${t}${c}.xml`);) c++;
		let l = `${t}${c}.xml`, u = t === "header" ? "hdr" : "ftr", d = `<w:${u} ${Er}>${a.split(/\r\n?|\n/).map((e) => `<w:p><w:r><w:t xml:space="preserve">${je(e)}</w:t></w:r></w:p>`).join("")}</w:${u}>`, f = r.children.find((e) => e.localName === t + "Reference" && e.getAttributeNS(D.w, "type") === "default"), p = f?.getAttributeNS(D.r, "id"), m = p && e.pkg.rel(e.part, p);
		if (m && m.type === D.rel + "/" + t && m.mode !== "External" && r.children.filter((e) => e.getAttributeNS(D.r, "id") === p).length === 1) {
			e.pkg.setPart(Ve(e.part, m.target), d);
			continue;
		}
		e.pkg.addPart(s + l, d, `application/vnd.openxmlformats-officedocument.wordprocessingml.${t}+xml`);
		let h = T(`<w:${t}Reference ${Er} w:type="default" r:id="${e.pkg.addRel(e.part, D.rel + "/" + t, l)}"/>`), g = r.children.find((e) => !["headerReference", "footerReference"].includes(e.localName));
		f ? f.replaceWith(h) : g ? g.replaceWith(h, g.cloneNode(!0)) : r.appendChild(h);
	}
	for (let e of r.children) if (e.localName === "pgSz" && (e.setAttribute("w:w", i.pageW), e.setAttribute("w:h", i.pageH)), e.localName === "pgMar") for (let [t, n] of Object.entries(i.margins)) e.setAttribute("w:" + t, n);
	return r.setAttribute("xmlns:w", D.w), E(r);
}
async function Ir(e, t) {
	let n = [];
	for (let r of t.blocks) q(r) ? n.push(await Mr(e, r)) : Gn(r) && n.push(await Nr(e, r));
	return n.join("");
}
var Lr = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml", Rr = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
function zr(e) {
	let t = e.styles.map((e) => {
		let t = `<w:name w:val="${w(e.name)}"/>`;
		return e.basedOn && (t += `<w:basedOn w:val="${w(e.basedOn)}"/>`), t += "<w:qFormat/>", e.pPr && (t += Or(e.pPr).replace("<w:pPr>", "<w:pPr>").replace("</w:pPr>", "</w:pPr>")), e.rPr && (t += Dr(e.rPr)), `<w:style w:type="paragraph" w:styleId="${w(e.id)}">${t}</w:style>`;
	}).join("");
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:styles ${Er}><w:docDefaults><w:rPrDefault>${`<w:rPr><w:rFonts w:ascii="${w(e.defaultFont)}" w:hAnsi="${w(e.defaultFont)}"/><w:sz w:val="${Math.round(e.defaultSize * 2)}"/></w:rPr>`}</w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>` + t + "</w:styles>";
}
var Br = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r
<w:settings ${Er}><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/></w:settings>`;
function Vr({ pkg: e, part: t }, n) {
	let r = n.comments?.filter((e) => e.added);
	if (!r?.length) return;
	let i = D.rel + "/comments", a = e.related(t, i)[0];
	if (!a) {
		let n = "comments.xml", r = 1;
		for (; e.has(Ve(t, n));) n = `comments${r++}.xml`;
		a = Ve(t, n), e.addRel(t, i, n);
	}
	let o = e.has(a) ? e.xml(a) : T(`<w:comments ${Er}/>`), s = new Set(o.children.map((e) => e.getAttributeNS(D.w, "id")));
	for (let e of r) {
		if (s.has(e.id)) continue;
		let t = e.text.split(/\r\n?|\n/).map((e) => `<w:p><w:r><w:t xml:space="preserve">${je(e)}</w:t></w:r></w:p>`).join("");
		o.appendChild(T(`<w:comment xmlns:w="${D.w}" w:id="${w(e.id)}" w:author="${w(e.author)}" w:date="${w(e.date)}">${t}</w:comment>`));
	}
	e.addPart(a, Ke(o), "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml");
}
async function Hr(e, t = {}) {
	let n = Re[t.format || e.format || "docx"] || Re.docx, r = t.part || t.pkg?.main || "word/document.xml", i = t.pkg?.fork() || Ge(r, "", n), a = {
		pkg: i,
		part: r,
		picId: 100,
		linkIds: /* @__PURE__ */ new Map(),
		newImages: []
	}, o = t.pkg && i.has(r) ? i.xml(r) : void 0, s = o?.children.find((e) => e.localName === "body"), c = s?.children.find((e) => e.localName === "sectPr"), l = Fr(a, e, c);
	if (Vr(a, e), o && s && e.sourceBlocks === JSON.stringify(e.blocks)) c ? c.replaceWith(T(l)) : s.appendChild(T(l)), i.setPart(r, Ke(o));
	else {
		let t = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:document ${Er}><w:body>${await Ir(a, e)}${l}</w:body></w:document>`;
		i.setPart(r, t);
	}
	return t.pkg ? i.has("word/styles.xml") || (i.addPart("word/styles.xml", zr(e), Lr), i.addRel(r, D.rel + "/styles", "styles.xml")) : (i.addPart("word/styles.xml", zr(e), Lr), i.addRel(r, D.rel + "/styles", "styles.xml"), i.addPart("word/settings.xml", Br, Rr), i.addRel(r, D.rel + "/settings", "settings.xml")), i.save(n.mime);
}
// src/engine/render.ts
var Ur = {
	"#ffff00": "yellow",
	"#00ff00": "green",
	"#00ffff": "cyan",
	"#ff00ff": "magenta",
	"#0000ff": "blue",
	"#ff0000": "red",
	"#000080": "darkBlue",
	"#008080": "darkCyan",
	"#008000": "darkGreen",
	"#800080": "darkMagenta",
	"#800000": "darkRed",
	"#808000": "darkYellow",
	"#808080": "darkGray",
	"#c0c0c0": "lightGray",
	"#000000": "black",
	"#ffffff": "white"
}, Wr = (e) => e.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
function Gr(e, t) {
	let n = [], r = e?.font || t.defaultFont, i = e?.size || t.defaultSize;
	n.push(`font-family:${r},Carlito,Calibri,sans-serif`), n.push(`font-size:${i}pt`), e?.bold && n.push("font-weight:bold"), e?.italic && n.push("font-style:italic");
	let a = [];
	return e?.underline && a.push("underline"), e?.strike && a.push("line-through"), a.length && n.push("text-decoration:" + a.join(" ")), e?.color && n.push("color:" + e.color), e?.highlight && n.push("background:" + e.highlight), e?.vertAlign === "superscript" && n.push("vertical-align:super;font-size:smaller"), e?.vertAlign === "subscript" && n.push("vertical-align:sub;font-size:smaller"), n.join(";");
}
function Kr(e, t) {
	let n = [], r = e.pPr?.style ? t.styles.find((t) => t.id === e.pPr.style) : void 0, i = e.pPr?.align || r?.pPr?.align;
	i && n.push("text-align:" + i);
	let a = e.pPr?.spaceBefore ?? r?.pPr?.spaceBefore, o = e.pPr?.spaceAfter ?? r?.pPr?.spaceAfter;
	a != null && n.push("margin-top:" + a + "px"), o != null && n.push("margin-bottom:" + o + "px");
	let s = e.pPr?.indent ?? 0;
	s && n.push("padding-left:" + s + "px"), e.pPr?.line && n.push(e.pPr.line > 4 ? "line-height:" + e.pPr.line + "px" : "line-height:" + e.pPr.line);
	let c = r?.rPr;
	return c && n.push(Gr(c, t)), n.join(";");
}
function qr(e, t) {
	if (e.raw != null) {
		let t = e.review ? `<${e.review.kind}>${Wr(e.review.text)}</${e.review.kind}>` : Wr(e.display ?? "[object]");
		return `<span class="raw" contenteditable="false" data-raw="${encodeURIComponent(e.raw)}">${t}</span>`;
	}
	let n = Gr(e.rPr, t);
	if (e.review?.localId != null) return e.review.kind === "del" ? "" : `<ins style="${n}">${Wr(e.review.text)}</ins>`;
	if (e.image) return `<img class="img" src="${e.image.url}" width="${e.image.w}" height="${e.image.h}" data-part="${e.image.part}" data-rid="${e.image.rId}" data-w="${e.image.w}" data-h="${e.image.h}" style="${n}">`;
	if (e.br) return "<br>";
	if (e.tab) return `<span class="tb" style="${n}">\t</span>`;
	let r = `<span style="${n}">${Wr(e.text ?? "") || ""}</span>`;
	return e.hyperlink ? `<a href="${Wr(e.hyperlink.url)}" data-rid="${e.hyperlink.rId}" class="lnk">${r}</a>` : r;
}
function Jr(e, t) {
	if (q(e)) {
		let n = e.runs.map((e) => qr(e, t)).join(""), r = Yr(e, t), i = e.pPr?.mark ? ` data-break="${e.pPr.mark.kind}"` : "";
		return `<div class="p" data-id="${e.id}"${i} style="${Kr(e, t)}">${r}${n || "<br>"}</div>`;
	}
	let n = e, r = n.widths.map((e) => `<col style="width:${e}px">`).join(""), i = n.rows.map((e) => `<tr>${e.map((e) => {
		let n = e.gridSpan && e.gridSpan > 1 ? ` colspan="${e.gridSpan}"` : "", r = e.vMerge === "continue" ? " data-vmerge=\"continue\"" : e.vMerge === "restart" ? " data-vmerge=\"restart\"" : "", i = e.fill ? `background:${e.fill};` : "", a = e.paras.map((e) => Jr(e, t)).join("");
		return `<td${n}${r} data-w="${e.width || 0}" style="${i}border:1px solid #888;padding:2px 4px;vertical-align:top">${a}</td>`;
	}).join("")}</tr>`).join("");
	return `<table class="tbl" data-id="${n.id}" style="border-collapse:collapse;table-layout:fixed"><colgroup>${r}</colgroup>${i}</table>`;
}
function Yr(e, t) {
	return e.pPr?.numId == null ? "" : `<span class="lm" contenteditable="false" data-num="${e.pPr.numId}" data-ilvl="${e.pPr.ilvl || 0}"></span>`;
}
function Xr(e) {
	if (!e) return;
	if (e.startsWith("#")) return e.length === 7 ? e : void 0;
	let t = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(e);
	if (!t) return;
	let n = (e) => (+e).toString(16).padStart(2, "0");
	return "#" + n(t[1]) + n(t[2]) + n(t[3]);
}
function Zr(e, t) {
	let n = { ...e }, r = t.tagName.toLowerCase();
	(r === "b" || r === "strong") && (n.bold = !0), (r === "i" || r === "em") && (n.italic = !0), r === "u" && (n.underline = !0), (r === "s" || r === "strike" || r === "del") && (n.strike = !0);
	let i = t.style;
	i.fontWeight && (i.fontWeight === "bold" || +i.fontWeight >= 600) && (n.bold = !0), i.fontWeight && (i.fontWeight === "normal" || +i.fontWeight < 600) && (n.bold = !1), i.fontStyle === "italic" && (n.italic = !0), i.fontStyle === "normal" && (n.italic = !1);
	let a = i.textDecorationLine || i.textDecoration || "";
	if (a.includes("underline") && (n.underline = !0), a.includes("line-through") && (n.strike = !0), i.fontFamily && (n.font = i.fontFamily.split(",")[0].replace(/["']/g, "").trim()), i.fontSize) {
		let e = parseFloat(i.fontSize);
		i.fontSize.endsWith("pt") ? n.size = e : isNaN(e) || (n.size = Math.round(e * .75 * 2) / 2);
	}
	let o = Xr(i.color);
	o && (n.color = o);
	let s = Xr(i.backgroundColor);
	return s && s !== "#ffffff" && (n.highlight = Ur[s.toLowerCase()] || s), i.verticalAlign === "super" && (n.vertAlign = "superscript"), i.verticalAlign === "sub" && (n.vertAlign = "subscript"), n;
}
function Qr(e, t, n, r) {
	if (e.nodeType === 3) {
		let i = e.nodeValue || "";
		i && r.push({
			text: i,
			rPr: $r(t),
			hyperlink: n
		});
		return;
	}
	if (e.nodeType !== 1) return;
	let i = e, a = i.tagName.toLowerCase();
	if (a === "br") {
		r.push({
			br: !0,
			rPr: $r(t)
		});
		return;
	}
	if (a === "img") {
		r.push({
			image: {
				url: i.getAttribute("src") || "",
				part: i.getAttribute("data-part") || "",
				rId: i.getAttribute("data-rid") || "",
				w: +(i.getAttribute("data-w") || i.getAttribute("width") || 100),
				h: +(i.getAttribute("data-h") || i.getAttribute("height") || 100)
			},
			rPr: $r(t)
		});
		return;
	}
	if (i.classList.contains("lm")) return;
	if (i.classList.contains("raw")) {
		r.push({ raw: decodeURIComponent(i.getAttribute("data-raw") || "") });
		return;
	}
	if (a === "span" && i.classList.contains("tb")) {
		r.push({
			tab: !0,
			rPr: $r(t)
		});
		return;
	}
	let o = t, s = n;
	a === "a" ? (s = {
		rId: i.getAttribute("data-rid") || "",
		url: i.getAttribute("href") || ""
	}, o = {
		...t,
		color: t.color || "#0563c1",
		underline: !0
	}) : o = Zr(t, i);
	for (let e of Array.from(i.childNodes)) Qr(e, o, s, r);
}
function $r(e) {
	let t = {};
	return e.bold && (t.bold = !0), e.italic && (t.italic = !0), e.underline && (t.underline = !0), e.strike && (t.strike = !0), e.font && (t.font = e.font), e.size && (t.size = e.size), e.color && (t.color = e.color), e.highlight && (t.highlight = e.highlight), e.vertAlign && (t.vertAlign = e.vertAlign), Object.keys(t).length ? t : void 0;
}
function ei(e, t) {
	let n = [];
	for (let t of Array.from(e.childNodes)) Qr(t, {}, void 0, n);
	if (t) {
		let e = new Map(t.runs.filter((e) => e.raw).map((e) => [e.raw, e]));
		for (let [t, r] of n.entries()) r.raw && (n[t] = e.get(r.raw) ?? r);
	}
	let r = t ? {
		...t,
		runs: n
	} : K();
	r.id = e.getAttribute("data-id") || r.id;
	let i = e.style.textAlign;
	return i && (r.pPr = {
		...r.pPr,
		align: i
	}), r;
}
function ti(e, t, n) {
	let r = e.getAttribute("data-id") || void 0;
	if (e.tagName.toLowerCase() === "table") {
		let t = n && n.kind === "tbl" ? n : void 0, i = Array.from(e.querySelectorAll("col")).map((e) => parseInt(e.style.width) || 100), a = Array.from(e.querySelectorAll(":scope > tbody > tr, :scope > tr")).map((e, n) => Array.from(e.querySelectorAll(":scope > td, :scope > th")).map((e, r) => {
			let i = e, a = Array.from(i.querySelectorAll(":scope > .p")).map((e, i) => ei(e, t?.rows[n]?.[r]?.paras[i]));
			a.length || a.push(K());
			let o = { paras: a }, s = i.getAttribute("colspan");
			s && +s > 1 && (o.gridSpan = +s);
			let c = i.getAttribute("data-vmerge");
			(c === "restart" || c === "continue") && (o.vMerge = c);
			let l = Xr(i.style.backgroundColor);
			l && (o.fill = l);
			let u = +(i.getAttribute("data-w") || 0);
			return u && (o.width = u), o;
		}));
		return {
			kind: "tbl",
			id: r || Hn("t"),
			rows: a,
			widths: i.length ? i : t?.widths || [100]
		};
	}
	return ei(e, n && n.kind === "p" ? n : void 0);
}
// src/engine/layout.ts
function ni(e, t, n, r, i = n) {
	r.style.width = t + "px", r.innerHTML = "";
	let a = document.createElement("div");
	a.style.display = "flow-root", r.appendChild(a);
	let o = [], s = [], c = /* @__PURE__ */ new Map();
	for (let t of e.blocks) {
		let r = document.createElement("div");
		r.innerHTML = Jr(t, e);
		let l = r.firstElementChild, u = t.kind === "p" && t.pPr?.pageBreakBefore;
		ri(l, e, c), a.appendChild(l), (a.getBoundingClientRect().height > (o.length ? n : i) || u) && s.length ? (o.push(s), s = [t], c.clear(), ri(l, e, c), a.replaceChildren(l)) : s.push(t);
	}
	return s.length && o.push(s), r.innerHTML = "", o;
}
function ri(e, t, n = /* @__PURE__ */ new Map()) {
	for (let r of Array.from(e.querySelectorAll(".lm"))) {
		let e = r.getAttribute("data-num") || "0", i = r.getAttribute("data-ilvl") || "0", a = t.numbering?.[+e] || "bullet", o = e + ":" + i;
		if (a === "bullet") r.textContent = [
			"•",
			"◦",
			"▪"
		][i % 3] + " ";
		else {
			let e = (n.get(o) || 0) + 1;
			n.set(o, e), r.textContent = (a === "lowerLetter" ? String.fromCharCode(96 + e) : a === "upperLetter" ? String.fromCharCode(64 + e) : a === "lowerRoman" ? ii(e) : String(e)) + ". ";
		}
	}
}
function ii(e) {
	let t = [
		[10, "x"],
		[9, "ix"],
		[5, "v"],
		[4, "iv"],
		[1, "i"]
	], n = "";
	for (let [r, i] of t) for (; e >= r;) n += i, e -= r;
	return n;
}
function ai(e) {
	let t = window.getSelection();
	if (!t || !t.rangeCount) return null;
	let n = t.getRangeAt(0), r = n.startContainer, i = null;
	for (; r && r !== e;) {
		if (r.nodeType === 1 && r.hasAttribute?.("data-id")) {
			i = r;
			break;
		}
		r = r.parentNode;
	}
	if (!i) return null;
	let a = n.cloneRange();
	a.selectNodeContents(i), a.setEnd(n.startContainer, n.startOffset);
	let o = a.toString().length;
	return {
		id: i.getAttribute("data-id"),
		offset: o
	};
}
function oi(e, t) {
	if (!t) return;
	let n = e.querySelector(`[data-id="${t.id}"]`);
	if (!n) return;
	let r = document.createTreeWalker(n, NodeFilter.SHOW_TEXT), i = t.offset, a = r.nextNode(), o = null;
	for (; a;) {
		let e = (a.nodeValue || "").length;
		if (i <= e) {
			let e = window.getSelection(), t = document.createRange();
			t.setStart(a, i), t.collapse(!0), e.removeAllRanges(), e.addRange(t);
			return;
		}
		i -= e, o = a, a = r.nextNode();
	}
	let s = window.getSelection(), c = document.createRange();
	o ? c.setStart(o, (o.nodeValue || "").length) : c.selectNodeContents(n), c.collapse(!1), s.removeAllRanges(), s.addRange(c);
}
export { nr as A, ct as B, Gn as C, er as D, $n as E, qt as F, Ht as I, zt as L, _n as M, Qt as N, Zn as O, Yt as P, Tt as R, q as S, J as T, lt as V, Xn as _, Jr as a, tr as b, Hr as c, br as d, yr as f, rr as g, qn as h, oi as i, Bn as j, Hn as k, Sr as l, Kn as m, ni as n, ti as o, _r as p, ri as r, ei as s, ai as t, vr as u, Jn as v, Wn as w, K as x, Un as y, ht as z };
