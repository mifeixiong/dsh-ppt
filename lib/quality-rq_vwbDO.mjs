import { homedir } from "node:os";
import { basename, delimiter, dirname, extname, isAbsolute, join, posix, relative, resolve, sep, win32 } from "node:path";
import { access, copyFile, link, lstat, mkdir, open, opendir, readFile, readdir, readlink, realpath, rename, rm, stat, unlink } from "node:fs/promises";
import { constants, realpathSync } from "node:fs";
import { createHash, randomUUID } from "node:crypto";
import * as fontkit from "fontkit";
import { execFile } from "node:child_process";
import { fileURLToPath, pathToFileURL } from "node:url";
import { lookup } from "node:dns/promises";
import { isIP } from "node:net";
import sharp from "sharp";
import { decompressSync, deflateSync, strFromU8, strToU8, unzipSync } from "fflate";
import { z } from "zod";
import PptxGenJS from "pptxgenjs";
//#region src/errors.ts
const PPT_ERROR_CODES = [
	"PPT_ABORTED",
	"PPT_PLATFORM_UNSUPPORTED",
	"PPT_RESOURCE_LIMIT",
	"PPT_PATH_OUTSIDE_WORKSPACE",
	"PPT_PATH_INVALID",
	"PPT_OUTPUT_EXISTS",
	"PPT_DEPENDENCY_MISSING",
	"PPT_CAPABILITY_UNAVAILABLE",
	"BROWSER_URL_BLOCKED",
	"BROWSER_REF_STALE",
	"BROWSER_NOT_READY",
	"BROWSER_LIMIT_EXCEEDED",
	"PYTHON_DEPENDENCY_MISSING",
	"PYTHON_EXECUTION_FAILED",
	"IMAGE_SEARCH_FAILED",
	"IMAGE_ASSET_INVALID",
	"PPT_OUTLINE_INVALID",
	"PPT_ART_DIRECTION_INVALID",
	"PPT_THEME_INVALID",
	"PPT_THEME_UNKNOWN",
	"HTML_CREATE_INPUT_INVALID",
	"HTML_CREATE_UNSUPPORTED_CSS",
	"HTML_CREATE_VALIDATION_FAILED",
	"PPT_CREATE_INPUT_INVALID",
	"PPT_CREATE_UNSUPPORTED_ELEMENT",
	"SVG_DECK_INVALID",
	"SVG_GEOMETRY_INVALID",
	"PPT_CREATE_ASSET_MISSING",
	"PPT_CREATE_WRITE_FAILED",
	"PPT_CREATE_INVALID_PACKAGE",
	"PPT_CREATE_ABORTED",
	"PPT_UPDATE_INPUT_INVALID",
	"PPT_UPDATE_ELEMENT_NOT_FOUND",
	"PPT_UPDATE_PATCH_UNAVAILABLE",
	"PPT_RENDER_NOT_AVAILABLE",
	"PPT_RENDER_FAILED",
	"PPT_QUALITY_FAILED"
];
var PptError = class extends Error {
	code;
	details;
	constructor(code, message, options = {}) {
		super(message, { cause: options.cause });
		this.name = "PptError";
		this.code = code;
		this.details = options.details;
	}
	toJSON() {
		return {
			name: this.name,
			code: this.code,
			message: this.message,
			...this.details === void 0 ? {} : { details: this.details }
		};
	}
};
function asPptError(error, code, prefix) {
	if (error instanceof PptError) return error;
	const message = error instanceof Error ? error.message : String(error);
	return new PptError(code, prefix === void 0 ? message : `${prefix}: ${message}`, { cause: error });
}
function throwIfAborted(signal, code = "PPT_ABORTED") {
	if (!signal?.aborted) return;
	throw new PptError(code, `operation aborted: ${signal.reason instanceof Error ? signal.reason.message : String(signal.reason ?? "aborted")}`);
}
/**
* Compress validation issues into one line a caller can act on. The hosting
* surface renders `PptError.message` but not its `details`, so the offending
* paths must reach the message itself — a constant message such as
* `PPT art direction validation failed` forces the caller to guess the schema.
*/
function describeIssues(issues, limit = 20) {
	const rendered = issues.map((issue) => {
		const line = typeof issue === "string" ? issue : `${issue.path.length === 0 ? "<root>" : issue.path.join(".")}: ${issue.message}`;
		return line.length > 200 ? `${line.slice(0, 197)}...` : line;
	});
	const shown = rendered.slice(0, limit);
	return rendered.length > shown.length ? `${shown.join("; ")}; +${rendered.length - shown.length} more` : shown.join("; ");
}
//#endregion
//#region src/platform.ts
function isSupportedPlatform(platform = process.platform) {
	return platform === "darwin" || platform === "linux" || platform === "win32";
}
function systemFontDirectories(platform = process.platform, home = homedir(), env = process.env) {
	if (platform === "darwin") return [
		"/System/Library/Fonts",
		"/System/Library/Fonts/Supplemental",
		"/System/Library/AssetsV2/com_apple_MobileAsset_Font7",
		"/System/Library/AssetsV2/com_apple_MobileAsset_Font8",
		"/Library/Fonts",
		posix.join(home, "Library/Fonts")
	];
	if (platform === "win32") {
		const windows = env.SystemRoot ?? env.WINDIR ?? "C:\\Windows";
		const local = env.LOCALAPPDATA;
		return [win32.join(windows, "Fonts"), ...local === void 0 ? [] : [win32.join(local, "Microsoft", "Windows", "Fonts")]];
	}
	return [
		"/usr/share/fonts",
		"/usr/local/share/fonts",
		posix.join(home, ".local/share/fonts"),
		posix.join(home, ".fonts")
	];
}
function libreOfficeCandidates(platform = process.platform, env = process.env) {
	if (platform === "darwin") return [
		"soffice",
		"/Applications/LibreOffice.app/Contents/MacOS/soffice",
		"/Applications/LibreOfficeDev.app/Contents/MacOS/soffice"
	];
	if (platform === "win32") return [
		"soffice.exe",
		"soffice",
		...[
			env.ProgramFiles,
			env["ProgramFiles(x86)"],
			env.LOCALAPPDATA
		].filter((value) => typeof value === "string" && value.length > 0).map((root) => win32.join(root, "LibreOffice", "program", "soffice.exe"))
	];
	return [
		"soffice",
		"libreoffice",
		"/usr/bin/soffice",
		"/usr/bin/libreoffice"
	];
}
function pdfToPpmCandidates(platform = process.platform) {
	return platform === "win32" ? ["pdftoppm.exe", "pdftoppm"] : ["pdftoppm"];
}
function appleScriptCandidates(platform = process.platform) {
	return platform === "darwin" ? ["/usr/bin/osascript", "osascript"] : [];
}
function screenCaptureCandidates(platform = process.platform) {
	return platform === "darwin" ? ["/usr/sbin/screencapture", "screencapture"] : [];
}
function keynoteCandidates(platform = process.platform, home = homedir()) {
	return platform === "darwin" ? ["/Applications/Keynote.app", posix.join(home, "Applications/Keynote.app")] : [];
}
function powerShellCandidates(platform = process.platform) {
	return platform === "win32" ? [
		"powershell.exe",
		"powershell",
		"pwsh.exe",
		"pwsh"
	] : [];
}
function powerPointCandidates(platform = process.platform, env = process.env, home = homedir()) {
	if (platform === "darwin") return ["/Applications/Microsoft PowerPoint.app", posix.join(home, "Applications/Microsoft PowerPoint.app")];
	if (platform !== "win32") return [];
	return [
		env.ProgramFiles,
		env["ProgramFiles(x86)"],
		env.LOCALAPPDATA
	].filter((value) => typeof value === "string" && value.length > 0).flatMap((root) => [win32.join(root, "Microsoft Office", "root", "Office16", "POWERPNT.EXE"), win32.join(root, "Microsoft Office", "Office16", "POWERPNT.EXE")]);
}
function pptImageBackendOrder(platform = process.platform, requested = "auto") {
	if (requested !== "auto") return [requested];
	if (platform === "darwin") return [
		"keynote",
		"libreoffice",
		"powerpoint"
	];
	if (platform === "win32") return ["powerpoint", "libreoffice"];
	return platform === "linux" ? ["libreoffice"] : [];
}
function browserSystemCandidates(platform = process.platform, home = homedir(), env = process.env) {
	if (platform === "darwin") return [
		"/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
		"/Applications/Chromium.app/Contents/MacOS/Chromium",
		posix.join(home, "Applications/Google Chrome.app/Contents/MacOS/Google Chrome")
	];
	if (platform === "win32") return [
		env.ProgramFiles,
		env["ProgramFiles(x86)"],
		env.LOCALAPPDATA
	].filter((value) => typeof value === "string" && value.length > 0).flatMap((root) => [
		win32.join(root, "Google", "Chrome", "Application", "chrome.exe"),
		win32.join(root, "Chromium", "Application", "chrome.exe"),
		win32.join(root, "Microsoft", "Edge", "Application", "msedge.exe")
	]);
	return [
		"/usr/bin/google-chrome",
		"/usr/bin/google-chrome-stable",
		"/usr/bin/chromium",
		"/usr/bin/chromium-browser",
		"/snap/bin/chromium"
	];
}
//#endregion
//#region src/font-files.ts
/**
* Physical font inventory, text-subset extraction, and per-user font installation.
*
* This module stays on plain Node built-ins plus fontkit and deliberately does
* NOT take the DSH `subprocess` service: the three installation commands are
* short-lived, fire-and-forget helpers, and keeping them on `node:child_process`
* means the whole module is testable as a unit without a Cordis host.
*
* Every error below reuses a code that already exists in `src/errors.ts`.
* There is no dedicated `PPT_FONT_UNAVAILABLE` code in that frozen set, so
* "the font file cannot be parsed or addressed" is reported as
* `PPT_DEPENDENCY_MISSING` (the same choice `src/fonts.ts` makes for
* "no usable font") and `PPT_CAPABILITY_UNAVAILABLE` for a fontkit entry point
* that is missing at runtime.
*/
/** Mirrors the `maxFiles` budget used by the registry scanner in `src/fonts.ts`. */
const MAX_FONT_FILES = 1e4;
Object.freeze([
	".ttf",
	".otf",
	".ttc",
	".otc"
]);
const FONT_FILE_PATTERN = /\.(?:ttf|otf|ttc|otc)$/iu;
const SFNT_CFF = 1330926671;
const SFNT_COLLECTION = 1953784678;
const SFNT_HEADER_BYTES = 12;
const SFNT_RECORD_BYTES = 16;
/** OS/2 header layout: version, xAvgCharWidth, usWeightClass, usWidthClass, fsType, ... */
const OS2_WEIGHT_CLASS_OFFSET = 4;
const OS2_FS_TYPE_OFFSET = 8;
/** version + xAvgCharWidth + usWeightClass + usWidthClass + fsType + 8 int16 metrics + sFamilyClass. */
const OS2_PANOSE_OFFSET = 32;
const OS2_PANOSE_BYTES = 10;
/** PANOSE-1 `proportion` byte value for a monospaced design. */
const PANOSE_MONOSPACED_PROPORTION = 9;
/** `post` table layout: version, italicAngle, underlinePosition, underlineThickness, isFixedPitch. */
const POST_IS_FIXED_PITCH_OFFSET = 12;
const POST_MIN_BYTES = 16;
const DEFAULT_WEIGHT_CLASS = 400;
/** `fsType` bits, per the OpenType OS/2 specification. */
const FS_TYPE_RESTRICTED = 2;
const FS_TYPE_BITMAP_ONLY = 512;
const FS_TYPE_EMBEDDING_MASK = 14;
const LATIN_FIRST = 32;
const LATIN_LAST = 126;
/**
* Unified CJK span shared with the coverage shim in `src/fonts.ts`: CJK
* Extension A (U+3400) through the end of CJK Unified Ideographs (U+9FFF).
*/
const CJK_FIRST = 13312;
const CJK_LAST = 40959;
/** A face counts as CJK-capable once it covers this many of the common Han range. */
const MIN_CJK_CODEPOINTS = 200;
/**
* `lfCharSet` values, as signed bytes: GB2312_CHARSET (134), SHIFTJIS_CHARSET
* (128), HANGUL_CHARSET (129). They are reported as hints only; a face that
* cannot be attributed to one writing system gets ANSI_CHARSET (0).
*/
const CHARSET_ANSI = 0;
const CHARSET_GB2312 = -122;
const CHARSET_SHIFT_JIS = -128;
const CHARSET_HANGUL = -127;
const PITCH_FIXED = 1;
const PITCH_VARIABLE = 2;
const FAMILY_DONT_CARE = 0;
const FAMILY_ROMAN = 1;
const FAMILY_SWISS = 2;
const FAMILY_SCRIPT = 4;
const FAMILY_DECORATIVE = 5;
const WINDOWS_FONTS_KEY = "HKCU\\Software\\Microsoft\\Windows NT\\CurrentVersion\\Fonts";
const COMMAND_TIMEOUT_MS = 15e3;
/**
* Family names that identify the writing system a face was designed for. The
* comparison key drops case, spaces, underscores, and hyphens, so the macOS and
* Windows spellings of the same family collapse onto one entry.
*/
const CHINESE_FAMILY_ROOTS = Object.freeze([
	"simsun",
	"nsimsun",
	"simhei",
	"microsoftyahei",
	"dengxian",
	"fangsong",
	"kaiti",
	"microsoftjianhei"
]);
const JAPANESE_FAMILY_ROOTS = Object.freeze([
	"msgothic",
	"msmincho",
	"mspgothic",
	"mspmincho",
	"msuigothic",
	"yugothic",
	"yumincho",
	"meiryo"
]);
const KOREAN_FAMILY_ROOTS = Object.freeze([
	"malgungothic",
	"batang",
	"gulim",
	"dotum",
	"gungsuh",
	"nanumgothic"
]);
/**
* Maps a PANOSE-1 `familyType` byte onto the Windows LOGFONT family nibble, then
* packs it above the pitch nibble: `(family << 4) | pitch`, where pitch is
* FF_FIXED_PITCH (1) when the face is monospaced and FF_VARIABLE_PITCH (2)
* otherwise. Only `isFixedPitch` decides the pitch nibble, matching the PANOSE
* mapping documented for `pitchFamily`. Values outside 0..11 are treated as
* don't care (0) rather than guessed, so a face with a corrupt PANOSE header
* never claims a serif/sans/script family it may not have.
*/
function pitchFamilyFromPanose(panose, isFixedPitch) {
	return panoseFamilyNibble(panose === null ? FAMILY_DONT_CARE : panose[0] ?? FAMILY_DONT_CARE) << 4 | (isFixedPitch ? PITCH_FIXED : PITCH_VARIABLE);
}
function panoseFamilyNibble(familyType) {
	if (!Number.isInteger(familyType) || familyType < 0 || familyType > 11) return FAMILY_DONT_CARE;
	if (familyType === 0) return FAMILY_DONT_CARE;
	if (familyType === 1) return FAMILY_ROMAN;
	if (familyType <= 8) return FAMILY_SWISS;
	if (familyType <= 10) return FAMILY_SCRIPT;
	return FAMILY_DECORATIVE;
}
/**
* Normalises a family name for comparison. This is a deliberate copy of the
* `fontKey` helper exported by `src/fonts.ts`: the rule (lowercase, drop
* spaces/underscores/hyphens) is restated locally to avoid a circular import,
* because `src/fonts.ts` imports the CJK range from this module, and to keep
* both call sites byte-for-byte compatible.
*/
function fontKey$1(value) {
	return value.toLocaleLowerCase().replace(/[\s_-]+/gu, "");
}
function nonEmptyString(value) {
	return typeof value === "string" && value.length > 0 ? value : null;
}
function uint16(buffer, offset) {
	return buffer[offset] << 8 | buffer[offset + 1];
}
function uint32(buffer, offset) {
	return (buffer[offset] << 24 | buffer[offset + 1] << 16 | buffer[offset + 2] << 8 | buffer[offset + 3]) >>> 0;
}
function sfntTag(buffer, offset) {
	return String.fromCharCode(buffer[offset], buffer[offset + 1], buffer[offset + 2], buffer[offset + 3]);
}
/**
* Reads one sfnt table directory. Offsets inside a collection are absolute file
* offsets, so the same reader works for a bare .ttf/.otf (offset 0) and for each
* face of a .ttc/.otc.
*/
function sfntDirectory(buffer, offset) {
	if (offset < 0 || offset + SFNT_HEADER_BYTES > buffer.length) return void 0;
	const version = uint32(buffer, offset);
	const tableCount = uint16(buffer, offset + 4);
	const tables = /* @__PURE__ */ new Map();
	for (let index = 0; index < tableCount; index++) {
		const record = offset + SFNT_HEADER_BYTES + index * SFNT_RECORD_BYTES;
		if (record + SFNT_RECORD_BYTES > buffer.length) break;
		tables.set(sfntTag(buffer, record), {
			offset: uint32(buffer, record + 8),
			length: uint32(buffer, record + 12)
		});
	}
	return {
		version,
		tables
	};
}
function collectionFaceOffsets(buffer) {
	if (buffer.length < SFNT_HEADER_BYTES || uint32(buffer, 0) !== SFNT_COLLECTION) return [];
	const count = uint32(buffer, 8);
	const offsets = [];
	for (let index = 0; index < count; index++) {
		const at = SFNT_HEADER_BYTES + index * 4;
		if (at + 4 > buffer.length) break;
		offsets.push(uint32(buffer, at));
	}
	return offsets;
}
/** Table directories of every face in the file, in on-disk face order. */
function faceDirectories(buffer) {
	const offsets = collectionFaceOffsets(buffer);
	return (offsets.length > 0 ? offsets : [0]).map((offset) => sfntDirectory(buffer, offset)).filter((directory) => directory !== void 0);
}
/**
* PANOSE bytes are read straight out of the file at the fixed OS/2 offset
* instead of through fontkit. fontkit 2.0.4 exposes tables only as minified
* prototype getters (`font['OS/2']`, `font.post`, ...) and its bundled type
* declaration in `src/types/fontkit.d.ts` declares none of them, so the byte
* path is both more reliable across fontkit builds and type-safe without
* touching a file this module does not own.
*/
function panoseBytes(buffer, directory) {
	const table = directory?.tables.get("OS/2");
	if (table === void 0) return null;
	const end = table.offset + OS2_PANOSE_OFFSET + OS2_PANOSE_BYTES;
	if (table.offset + OS2_PANOSE_OFFSET < 0 || end > buffer.length) return null;
	return [...buffer.subarray(table.offset + OS2_PANOSE_OFFSET, end)];
}
function panoseHex(panose) {
	return panose === null ? null : panose.map((byte) => byte.toString(16).padStart(2, "0").toUpperCase()).join("");
}
function fsTypeOf(buffer, directory) {
	const table = directory?.tables.get("OS/2");
	if (table === void 0 || table.offset + OS2_FS_TYPE_OFFSET + 2 > buffer.length) return 0;
	return uint16(buffer, table.offset + OS2_FS_TYPE_OFFSET);
}
/**
* Installable embedding is `fsType` bits 1..3 all clear; the restricted-license
* bit (0x0002) forbids document embedding outright, while preview/print
* (0x0004) and editable (0x0008) both permit it. Bitmap-only embedding (0x0200)
* forbids embedding the outline glyphs, which is what this flag reports on.
*/
function isEmbeddable(fsType) {
	if ((fsType & FS_TYPE_BITMAP_ONLY) !== 0) return false;
	if ((fsType & FS_TYPE_EMBEDDING_MASK) === 0) return true;
	return (fsType & FS_TYPE_RESTRICTED) === 0 && (fsType & 12) !== 0;
}
function isFixedPitchOf(buffer, directory, panose) {
	const post = directory?.tables.get("post");
	return post !== void 0 && post.length >= POST_MIN_BYTES && uint32(buffer, post.offset + POST_IS_FIXED_PITCH_OFFSET) !== 0 || panose?.[3] === PANOSE_MONOSPACED_PROPORTION;
}
function weightClassOf(buffer, directory) {
	const table = directory?.tables.get("OS/2");
	if (table === void 0 || table.offset + OS2_WEIGHT_CLASS_OFFSET + 2 > buffer.length) return DEFAULT_WEIGHT_CLASS;
	const value = uint16(buffer, table.offset + OS2_WEIGHT_CLASS_OFFSET);
	return value === 0 || value > 1e3 ? DEFAULT_WEIGHT_CLASS : value;
}
function formatOf(buffer, directory) {
	if (collectionFaceOffsets(buffer).length > 0) return "collection";
	return directory?.version === SFNT_CFF ? "cff" : "truetype";
}
/**
* Glyph coverage probe. `hasGlyphForCodePoint` is preferred because it resolves
* through the cmap without materialising the full character set, which matters
* for CJK faces carrying 30k+ code points; the documented `characterSet` array
* is the fallback for any fontkit face that does not expose the method.
*/
function coverageProbe(face) {
	const hasGlyph = face.hasGlyphForCodePoint;
	if (typeof hasGlyph === "function") {
		const probe = hasGlyph;
		return (codePoint) => probe.call(face, codePoint) === true;
	}
	const points = new Set(Array.isArray(face.characterSet) ? face.characterSet.filter((value) => Number.isInteger(value)) : []);
	return (codePoint) => points.has(codePoint);
}
function coversRange(probe, first, last, minimum) {
	let found = 0;
	for (let codePoint = first; codePoint <= last; codePoint++) {
		if (!probe(codePoint)) continue;
		found++;
		if (found >= minimum) return true;
	}
	return false;
}
function charsetOf(names, supportsCjk) {
	if (!supportsCjk) return CHARSET_ANSI;
	const keys = names.filter((name) => name !== null).map(fontKey$1);
	const hits = (roots) => keys.some((key) => roots.some((root) => key.startsWith(root)));
	if (hits(CHINESE_FAMILY_ROOTS)) return CHARSET_GB2312;
	if (hits(JAPANESE_FAMILY_ROOTS)) return CHARSET_SHIFT_JIS;
	if (hits(KOREAN_FAMILY_ROOTS)) return CHARSET_HANGUL;
	return CHARSET_ANSI;
}
/** Recursive font-file scan, same shape and budget as the scanner in `src/fonts.ts`. */
async function fontFiles(roots, maxFiles = MAX_FONT_FILES) {
	const files = [];
	const queue = [...new Set(roots.map((root) => resolve(root)))];
	while (queue.length > 0 && files.length < maxFiles) {
		const directory = queue.shift();
		let handle;
		try {
			handle = await opendir(directory);
		} catch {
			continue;
		}
		for await (const entry of handle) {
			const path = join(directory, entry.name);
			if (entry.isDirectory()) queue.push(path);
			else if (entry.isFile() && FONT_FILE_PATTERN.test(extname(entry.name))) files.push(path);
			if (files.length >= maxFiles) break;
		}
	}
	return files.sort();
}
function faceEntry(file, faceIndex, face, directory, buffer, sha256) {
	const postscriptName = nonEmptyString(face.postscriptName);
	const family = nonEmptyString(face.familyName) ?? postscriptName ?? basename(file);
	const subfamily = nonEmptyString(face.subfamilyName) ?? "Regular";
	const probe = coverageProbe(face);
	const panose = panoseBytes(buffer, directory);
	const isFixedPitch = isFixedPitchOf(buffer, directory, panose);
	const supportsLatin = coversRange(probe, LATIN_FIRST, LATIN_LAST, 95);
	const supportsCjk = coversRange(probe, CJK_FIRST, CJK_LAST, MIN_CJK_CODEPOINTS);
	const fsType = fsTypeOf(buffer, directory);
	return {
		family,
		subfamily,
		postscriptName,
		fullName: nonEmptyString(face.fullName) ?? `${family} ${subfamily}`,
		file,
		faceIndex,
		format: formatOf(buffer, directory),
		weightClass: weightClassOf(buffer, directory),
		isFixedPitch,
		fsType,
		embeddable: isEmbeddable(fsType),
		panose: panoseHex(panose),
		pitchFamily: pitchFamilyFromPanose(panose, isFixedPitch),
		charset: charsetOf([family, postscriptName], supportsCjk),
		glyphCount: Number.isInteger(face.numGlyphs) ? face.numGlyphs : 0,
		supportsLatin,
		supportsCjk,
		sha256
	};
}
/**
* Enumerates every face installed for the requested platform plus `extraDirs`.
*
* A file that cannot be read, cannot be parsed as sfnt, or that fontkit refuses
* is skipped: one damaged file in a font directory must not fail the whole scan.
* File contents are read exactly once per file, so all faces of a collection
* share one buffer read and one sha256.
*/
async function listInstalledFonts(extraDirs = [], platform = process.platform) {
	const faces = [];
	for (const file of await fontFiles([...systemFontDirectories(platform), ...extraDirs])) {
		let buffer;
		try {
			buffer = await readFile(file);
		} catch {
			continue;
		}
		const directories = faceDirectories(buffer);
		if (directories.length === 0) continue;
		let opened;
		try {
			opened = await fontkit.open(file);
		} catch {
			continue;
		}
		const declared = Array.isArray(opened.fonts) ? opened.fonts : [opened];
		const sha256 = createHash("sha256").update(buffer).digest("hex");
		declared.forEach((face, faceIndex) => {
			const entry = faceEntry(file, faceIndex, face, directories[faceIndex], buffer, sha256);
			if (entry !== void 0) faces.push(entry);
		});
	}
	return faces.sort((a, b) => a.family.localeCompare(b.family) || a.weightClass - b.weightClass || a.file.localeCompare(b.file) || a.faceIndex - b.faceIndex);
}
/**
* Enumerates the family names installed on this machine without reading, hashing,
* or probing glyph coverage of every font file. HTML validation only needs to
* know which families a deck may legally declare; the full `listInstalledFonts`
* inventory is far more expensive on a host with hundreds of fonts.
*/
async function listInstalledFontFamilies(extraDirs = [], platform = process.platform) {
	const seen = /* @__PURE__ */ new Map();
	for (const file of await fontFiles([...systemFontDirectories(platform), ...extraDirs])) {
		let opened;
		try {
			opened = await fontkit.open(file);
		} catch {
			continue;
		}
		for (const face of Array.isArray(opened.fonts) ? opened.fonts : [opened]) {
			const postscriptName = nonEmptyString(face.postscriptName);
			const family = nonEmptyString(face.familyName) ?? postscriptName ?? basename(file);
			const key = `${fontKey$1(family)}\u0000${postscriptName ?? ""}`;
			if (!seen.has(key)) seen.set(key, {
				family,
				postscriptName
			});
		}
	}
	return [...seen.values()].sort((a, b) => a.family.localeCompare(b.family) || (a.postscriptName ?? "").localeCompare(b.postscriptName ?? ""));
}
/** `execFile` only — never a shell string — so a font family name can never be interpreted as a command. */
async function runCommand(file, args) {
	return new Promise((settle) => {
		execFile(file, [...args], {
			timeout: COMMAND_TIMEOUT_MS,
			windowsHide: true
		}, (error, _stdout, stderr) => {
			settle({
				ok: error === null,
				missing: error !== null && error.code === "ENOENT",
				stderr: String(stderr ?? "").trim()
			});
		});
	});
}
async function sha256OfFile(path) {
	try {
		return createHash("sha256").update(await readFile(path)).digest("hex");
	} catch {
		return;
	}
}
function userFontDirectory(platform, home, env) {
	if (platform === "win32") {
		const local = env.LOCALAPPDATA ?? win32.join(home, "AppData", "Local");
		return win32.join(local, "Microsoft", "Windows", "Fonts");
	}
	if (platform === "darwin") return posix.join(home, "Library", "Fonts");
	if (platform === "linux") return posix.join(home, ".local", "share", "fonts");
	throw new PptError("PPT_PLATFORM_UNSUPPORTED", `font installation is not supported on ${platform}`, { details: { platform } });
}
function installPath(platform, directory, fileName) {
	return platform === "win32" ? win32.join(directory, fileName) : posix.join(directory, fileName);
}
async function familyOfInstalledSource(source) {
	let opened;
	try {
		opened = await fontkit.open(source);
	} catch (error) {
		const code = error?.code;
		if (typeof code === "string") throw new PptError("PPT_PATH_INVALID", `font source is not readable: ${source}`, {
			cause: error,
			details: { code }
		});
		throw new PptError("PPT_DEPENDENCY_MISSING", `font source is not a parseable font: ${source}`, { cause: error });
	}
	const first = (Array.isArray(opened.fonts) ? opened.fonts[0] : opened) ?? {};
	const family = nonEmptyString(first.familyName) ?? nonEmptyString(first.postscriptName);
	if (family === null) throw new PptError("PPT_DEPENDENCY_MISSING", `font source exposes no family name: ${source}`);
	return family;
}
function summarizeCommand(command, result) {
	return `${command} exited with an error${result.stderr.length === 0 ? "" : `: ${result.stderr.split(/\r?\n/u)[0]}`}`;
}
/**
* Installs a font for the current user only, with no elevation on any platform:
* `%LOCALAPPDATA%\Microsoft\Windows\Fonts` plus an `HKCU` registry value on
* Windows, `~/Library/Fonts` on macOS, `~/.local/share/fonts` plus a best-effort
* `fc-cache -f` on Linux. Registry writes go through `reg.exe` so no new
* dependency (winreg, PowerShell COM) is introduced.
*
* The call is idempotent: when the destination already holds the same bytes it
* is left untouched. `dryRun` resolves the family and the paths only.
*/
async function installFontFile(sourcePath, options = {}) {
	const platform = options.platform ?? process.platform;
	const directory = userFontDirectory(platform, options.home ?? homedir(), options.env ?? process.env);
	const source = resolve(sourcePath);
	const family = nonEmptyString(options.family) ?? await familyOfInstalledSource(source);
	const fileName = basename(source);
	const destination = installPath(platform, directory, fileName);
	if (options.dryRun === true) return {
		family,
		installedPath: destination,
		platform,
		scope: "user",
		registered: false,
		uninstallHint: null
	};
	await mkdir(directory, { recursive: true });
	const existing = await sha256OfFile(destination);
	if (existing === void 0 || existing !== await sha256OfFile(source)) try {
		await copyFile(source, destination);
	} catch (error) {
		throw new PptError("PPT_CREATE_WRITE_FAILED", `failed to copy the font to ${destination}`, {
			cause: error,
			details: {
				source,
				destination
			}
		});
	}
	if (platform === "win32") {
		const value = `${family} (TrueType)`;
		const result = await runCommand("reg.exe", [
			"add",
			WINDOWS_FONTS_KEY,
			"/v",
			value,
			"/t",
			"REG_SZ",
			"/d",
			fileName,
			"/f"
		]);
		if (!result.ok) throw new PptError("PPT_CREATE_WRITE_FAILED", summarizeCommand("reg.exe add", result), { details: {
			key: WINDOWS_FONTS_KEY,
			value,
			file: destination,
			missing: result.missing
		} });
		return {
			family,
			installedPath: destination,
			platform,
			scope: "user",
			registered: true,
			uninstallHint: `reg delete "${WINDOWS_FONTS_KEY}" /v "${value}" /f && del "${destination}"`
		};
	}
	if (platform === "linux") {
		await runCommand("fc-cache", ["-f"]);
		return {
			family,
			installedPath: destination,
			platform,
			scope: "user",
			registered: false,
			uninstallHint: `rm "${destination}" && fc-cache -f`
		};
	}
	return {
		family,
		installedPath: destination,
		platform,
		scope: "user",
		registered: false,
		uninstallHint: `rm "${destination}"`
	};
}
//#endregion
//#region src/fonts.ts
const FONT_LAYERS = [
	"portable",
	"system",
	"custom"
];
const FONT_ROLES = [
	"latin-sans",
	"latin-serif",
	"cjk-sans",
	"cjk-serif",
	"display",
	"code"
];
const ALL_PLATFORMS = [
	"darwin",
	"win32",
	"linux"
];
const FONT_REGISTRY = Object.freeze([
	{
		name: "Arial",
		aliases: ["ArialMT"],
		language: "Multi-language",
		style: "Sans-serif",
		characteristics: "Portable Office-safe sans-serif",
		layer: "portable",
		platforms: ALL_PLATFORMS,
		roles: ["latin-sans"]
	},
	{
		name: "Times New Roman",
		aliases: ["TimesNewRomanPSMT"],
		language: "Multi-language",
		style: "Serif",
		characteristics: "Portable Office-safe serif",
		layer: "portable",
		platforms: ALL_PLATFORMS,
		roles: ["latin-serif"]
	},
	{
		name: "Segoe UI",
		aliases: ["SegoeUI"],
		language: "Western",
		style: "Sans-serif",
		characteristics: "Windows interface sans-serif",
		layer: "system",
		platforms: ["win32"],
		roles: ["latin-sans"]
	},
	{
		name: "Microsoft YaHei",
		aliases: [
			"Microsoft YaHei UI",
			"MicrosoftYaHei",
			"MicrosoftYaHeiUI"
		],
		language: "Chinese + Western",
		style: "Sans-serif",
		characteristics: "Windows ClearType Chinese sans-serif",
		layer: "system",
		platforms: ["win32"],
		roles: ["cjk-sans", "latin-sans"]
	},
	{
		name: "DengXian",
		aliases: ["Deng"],
		language: "Chinese + Western",
		style: "Sans-serif",
		characteristics: "Windows modern Chinese sans-serif",
		layer: "system",
		platforms: ["win32"],
		roles: ["cjk-sans", "latin-sans"]
	},
	{
		name: "SimSun",
		aliases: ["NSimSun"],
		language: "Chinese + Western",
		style: "Serif",
		characteristics: "Windows Song-style Chinese serif",
		layer: "system",
		platforms: ["win32"],
		roles: ["cjk-serif", "latin-serif"]
	},
	{
		name: "Helvetica Neue",
		aliases: ["HelveticaNeue"],
		language: "Western",
		style: "Sans-serif",
		characteristics: "macOS system sans-serif",
		layer: "system",
		platforms: ["darwin"],
		roles: ["latin-sans"]
	},
	{
		name: "PingFang SC",
		aliases: ["PingFangSC"],
		language: "Chinese + Western",
		style: "Sans-serif",
		characteristics: "macOS Simplified Chinese system sans-serif",
		layer: "system",
		platforms: ["darwin"],
		roles: ["cjk-sans", "latin-sans"]
	},
	{
		name: "Hiragino Sans GB",
		aliases: ["HiraginoSansGB"],
		language: "Chinese + Western",
		style: "Sans-serif",
		characteristics: "macOS Simplified Chinese humanist sans-serif",
		layer: "system",
		platforms: ["darwin"],
		roles: ["cjk-sans", "latin-sans"]
	},
	{
		name: "Songti SC",
		aliases: ["SongtiSC"],
		language: "Chinese + Western",
		style: "Serif",
		characteristics: "macOS Simplified Chinese Song serif",
		layer: "system",
		platforms: ["darwin"],
		roles: ["cjk-serif", "latin-serif"]
	},
	{
		name: "Liberation Sans",
		aliases: ["LiberationSans"],
		language: "Western",
		style: "Sans-serif",
		characteristics: "Linux metric-compatible Arial alternative",
		layer: "system",
		platforms: ["linux"],
		roles: ["latin-sans"]
	},
	{
		name: "Liberation Serif",
		aliases: ["LiberationSerif"],
		language: "Western",
		style: "Serif",
		characteristics: "Linux metric-compatible Times alternative",
		layer: "system",
		platforms: ["linux"],
		roles: ["latin-serif"]
	},
	{
		name: "DejaVu Sans",
		aliases: ["DejaVuSans"],
		language: "Multi-language",
		style: "Sans-serif",
		characteristics: "Widely available Linux sans-serif with broad glyph coverage",
		layer: "system",
		platforms: ["linux"],
		roles: ["latin-sans", "code"]
	},
	{
		name: "DejaVu Serif",
		aliases: ["DejaVuSerif"],
		language: "Multi-language",
		style: "Serif",
		characteristics: "Widely available Linux serif",
		layer: "system",
		platforms: ["linux"],
		roles: ["latin-serif"]
	},
	{
		name: "Noto Sans CJK SC",
		aliases: ["NotoSansCJKsc"],
		language: "Chinese + Multi-language",
		style: "Sans-serif",
		characteristics: "Linux-oriented open CJK sans-serif",
		layer: "system",
		platforms: ["linux"],
		roles: ["cjk-sans", "latin-sans"]
	},
	{
		name: "Noto Serif CJK SC",
		aliases: ["NotoSerifCJKsc"],
		language: "Chinese + Multi-language",
		style: "Serif",
		characteristics: "Linux-oriented open CJK serif",
		layer: "system",
		platforms: ["linux"],
		roles: ["cjk-serif", "latin-serif"]
	},
	{
		name: "Liter",
		language: "English",
		style: "Sans-serif",
		characteristics: "Modern geometric, low contrast, balanced and rational",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["latin-sans", "display"]
	},
	{
		name: "HedvigLettersSans",
		aliases: ["Hedvig Letters Sans"],
		language: "English",
		style: "Sans-serif",
		characteristics: "Slightly irregular with a distinctive brand character",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["latin-sans", "display"]
	},
	{
		name: "Oranienbaum",
		language: "English",
		style: "High-contrast serif",
		characteristics: "Geometric, elegant and classical",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["latin-serif", "display"]
	},
	{
		name: "QuattrocentoSans",
		aliases: ["Quattrocento Sans"],
		language: "English",
		style: "Classical sans-serif",
		characteristics: "Gentle, readable and sharp at small sizes",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["latin-sans"]
	},
	{
		name: "SortsMillGoudy",
		aliases: ["Sorts Mill Goudy"],
		language: "English",
		style: "Serif",
		characteristics: "Goudy Old Style revival with soft, legible serifs",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["latin-serif"]
	},
	{
		name: "Unna",
		language: "English",
		style: "Neoclassical serif",
		characteristics: "Pronounced vertical rhythm and elegant power",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["latin-serif", "display"]
	},
	{
		name: "Coda",
		language: "English",
		style: "Sans-serif",
		characteristics: "Round, friendly and open",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["latin-sans", "display"]
	},
	{
		name: "Jersey15",
		aliases: ["Jersey 15"],
		language: "English + Numbers",
		style: "Pixel",
		characteristics: "Sports jersey geometry with a strong grid",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["display"]
	},
	{
		name: "Jersey20Charted",
		aliases: ["Jersey 20 Charted"],
		language: "English + Numbers",
		style: "Pixel",
		characteristics: "Grid-textured sports number style",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["display"]
	},
	{
		name: "MiSans",
		aliases: ["Mi Sans"],
		language: "Chinese + Multi-language",
		style: "Sans-serif",
		characteristics: "Clean modern variable system font",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: [
			"cjk-sans",
			"latin-sans",
			"display"
		]
	},
	{
		name: "Noto Sans SC",
		aliases: ["NotoSansSC"],
		language: "Chinese + Multi-language",
		style: "Sans-serif",
		characteristics: "Neutral standardized Source Han Sans structure",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["cjk-sans", "latin-sans"]
	},
	{
		name: "siyuanSongti",
		aliases: ["Source Han Serif SC", "Source Han Serif CN"],
		language: "Chinese + Multi-language",
		style: "Serif",
		characteristics: "Refined Song structure with contrasting strokes",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["cjk-serif", "latin-serif"]
	},
	{
		name: "alimamadaoliti",
		language: "Chinese",
		style: "Clerical",
		characteristics: "Knife-edge strokes with power and antiquity",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["cjk-serif", "display"]
	},
	{
		name: "alimamashuheiti",
		language: "Chinese",
		style: "Geometric sans-serif",
		characteristics: "Orderly commercial geometry",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["cjk-sans", "display"]
	},
	{
		name: "zhankuwenyiti",
		language: "Chinese",
		style: "Handwritten",
		characteristics: "Simple, fresh and lightly artistic",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["cjk-sans", "display"]
	},
	{
		name: "feibozhengdianti",
		language: "Chinese",
		style: "Brush",
		characteristics: "Thick and powerful brush strokes",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["cjk-serif", "display"]
	},
	{
		name: "deyihei",
		language: "Chinese",
		style: "Sans-serif",
		characteristics: "Thin slanted humanist geometry",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["cjk-sans", "display"]
	},
	{
		name: "jingpindianzhenTi",
		language: "Chinese + Western",
		style: "Pixel",
		characteristics: "9x9 retro-electronic bitmap style",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["display", "code"]
	},
	{
		name: "LXGW Bright",
		language: "Chinese + Western",
		style: "Song/Kai",
		characteristics: "Gentle, clear and legible",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: [
			"cjk-serif",
			"latin-serif",
			"display"
		]
	},
	{
		name: "ZCOOL KuaiLe",
		language: "Chinese + Western",
		style: "Display",
		characteristics: "Lively, playful and youthful",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["display"]
	},
	{
		name: "xiawuxinzhisong",
		language: "Chinese",
		style: "Serif",
		characteristics: "Bright and elegant Mincho-derived structure",
		layer: "custom",
		platforms: ALL_PLATFORMS,
		roles: ["cjk-serif", "display"]
	}
]);
const REGISTERED_BY_KEY = /* @__PURE__ */ new Map();
for (const font of FONT_REGISTRY) for (const name of [font.name, ...font.aliases ?? []]) REGISTERED_BY_KEY.set(fontKey(name), font);
const REGISTERED_ALIASES = [...REGISTERED_BY_KEY.entries()].sort((a, b) => b[0].length - a[0].length);
/** Normalises a family or PostScript name for comparison: case, spaces, underscores, and hyphens are ignored. */
function fontKey(value) {
	return value.toLocaleLowerCase().replace(/[\s_-]+/g, "");
}
function registeredFace(value) {
	const key = fontKey(value);
	const exact = REGISTERED_BY_KEY.get(key);
	if (exact !== void 0) return exact;
	for (const [alias, font] of REGISTERED_ALIASES) {
		if (!key.startsWith(alias)) continue;
		const suffix = key.slice(alias.length);
		if (/^(?:(?:extra|ultra|semi|demi)?(?:light|bold)|thin|regular|book|medium|heavy|black|italic|oblique|w\d+)+$/u.test(suffix)) return font;
	}
}
/** Weight/style suffix that may follow a family name, e.g. the "Heavy" in "思源黑体 CN Heavy". */
const FACE_SUFFIX = /^(?:(?:extra|ultra|semi|demi)?(?:light|bold)|thin|regular|book|medium|heavy|black|italic|oblique|w\d+)+$/u;
/**
* Normalised keys a family or face answers to: every raw name (family,
* PostScript name, registry alias) plus the canonical registry name it maps to.
*/
function fontNameKeys(...names) {
	const keys = /* @__PURE__ */ new Set();
	for (const name of names) {
		if (name === null || name === void 0 || name.length === 0) continue;
		keys.add(fontKey(name));
		const registered = registeredFace(name);
		if (registered !== void 0) keys.add(fontKey(registered.name));
	}
	return [...keys];
}
/**
* Resolves a raw font name against a pool of accepted name keys. Exact matches
* win over a match that only adds a trailing weight/style suffix; `undefined`
* means nothing in the pool names it. This is the single matcher shared by
* outline resolution and the HTML font whitelist.
*/
function matchFontName(keys, name) {
	const pool = [...keys];
	const requestedKeys = fontNameKeys(name);
	for (const requestedKey of requestedKeys) if (pool.includes(requestedKey)) return requestedKey;
	let best;
	for (const requestedKey of requestedKeys) for (const key of pool) {
		if (requestedKey.length <= key.length || !requestedKey.startsWith(key)) continue;
		const tail = requestedKey.slice(key.length);
		if (!FACE_SUFFIX.test(tail)) continue;
		if (best === void 0 || tail.length < best.suffixLength) best = {
			key,
			suffixLength: tail.length
		};
	}
	return best?.key;
}
/** True when any key in `keys` names `name` directly, by alias, or by weight/style suffix. */
function fontNameMatches(keys, name) {
	return matchFontName(keys, name) !== void 0;
}
async function scanFontDirectories(roots, maxFiles = 1e4) {
	const files = [];
	const directories = [];
	const queue = [...new Set(roots)];
	const visited = /* @__PURE__ */ new Set();
	while (queue.length > 0 && files.length < maxFiles) {
		const directory = queue.shift();
		if (visited.has(directory)) continue;
		visited.add(directory);
		let info;
		try {
			info = await stat(directory);
		} catch {
			directories.push(`${directory}\tmissing`);
			continue;
		}
		if (!info.isDirectory()) {
			directories.push(`${directory}\tnot-a-directory`);
			continue;
		}
		directories.push(`${directory}\t${info.mtimeMs}`);
		let handle;
		try {
			handle = await opendir(directory);
		} catch {
			continue;
		}
		for await (const entry of handle) {
			const path = join(directory, entry.name);
			if (entry.isDirectory()) queue.push(path);
			else if (entry.isFile() && /^\.(?:ttf|otf|ttc)$/i.test(extname(entry.name))) files.push(path);
			if (files.length >= maxFiles) break;
		}
	}
	directories.sort();
	return {
		files: files.sort(),
		signature: directories.join("\n")
	};
}
function faces(value) {
	return Array.isArray(value.fonts) ? value.fonts : [value];
}
/**
* Directory mtimes change when a font is added to or removed from a folder, so
* the scan signature is cheap to recompute and still notices a font change.
* The cache keeps the expensive part — opening every file with fontkit and
* hashing the registered faces — off repeated ppt_outline calls.
*/
const FONT_DISCOVERY_CACHE = /* @__PURE__ */ new Map();
const FONT_DISCOVERY_CACHE_LIMIT = 8;
let fontDiscoveryHits = 0;
let fontDiscoveryMisses = 0;
async function readRegisteredFonts(files) {
	const discovered = [];
	for (const file of files) {
		let opened;
		try {
			opened = await fontkit.open(file);
		} catch {
			continue;
		}
		let hash;
		for (const face of faces(opened)) {
			const familyName = typeof face.familyName === "string" ? face.familyName : "";
			const postscriptName = typeof face.postscriptName === "string" ? face.postscriptName : null;
			const registered = registeredFace(familyName) ?? (postscriptName === null ? void 0 : registeredFace(postscriptName));
			if (registered === void 0) continue;
			hash ??= createHash("sha256").update(await readFile(file)).digest("hex");
			const points = new Set(Array.isArray(face.characterSet) ? face.characterSet.filter((value) => Number.isInteger(value)) : []);
			discovered.push({
				name: registered.name,
				file,
				sha256: hash,
				familyName,
				postscriptName,
				weight: typeof face.subfamilyName === "string" ? face.subfamilyName : "Regular",
				glyphCount: points.size,
				supportsLatin: [..."AaZz09"].every((character) => points.has(character.codePointAt(0))),
				supportsCjk: points.has("中".codePointAt(0)) && points.has("文".codePointAt(0)),
				codePoints: points
			});
		}
	}
	return discovered.sort((a, b) => a.name.localeCompare(b.name) || a.weight.localeCompare(b.weight) || a.file.localeCompare(b.file));
}
async function discoverRegisteredFonts(extraDirs = [], platform = process.platform, options = {}) {
	const roots = [.../* @__PURE__ */ new Set([...options.systemDirs ?? systemFontDirectories(platform), ...extraDirs])];
	const scan = await scanFontDirectories(roots);
	const cacheKey = `${platform}\u0000${roots.join("\0")}`;
	const cached = FONT_DISCOVERY_CACHE.get(cacheKey);
	if (cached !== void 0 && cached.signature === scan.signature) {
		fontDiscoveryHits += 1;
		return cached.fonts;
	}
	fontDiscoveryMisses += 1;
	const fonts = await readRegisteredFonts(scan.files);
	FONT_DISCOVERY_CACHE.set(cacheKey, {
		signature: scan.signature,
		fonts
	});
	if (FONT_DISCOVERY_CACHE.size > FONT_DISCOVERY_CACHE_LIMIT) {
		const oldest = FONT_DISCOVERY_CACHE.keys().next().value;
		if (oldest !== void 0) FONT_DISCOVERY_CACHE.delete(oldest);
	}
	return fonts;
}
const FONT_FALLBACKS = Object.freeze({
	Liter: [
		"HedvigLettersSans",
		"QuattrocentoSans",
		"Arial"
	],
	HedvigLettersSans: [
		"Liter",
		"QuattrocentoSans",
		"Arial"
	],
	MiSans: ["alimamashuheiti", "Noto Sans SC"],
	"Noto Sans SC": ["MiSans", "alimamashuheiti"],
	siyuanSongti: ["xiawuxinzhisong", "LXGW Bright"],
	xiawuxinzhisong: ["siyuanSongti", "LXGW Bright"]
});
const PLATFORM_ROLE_FALLBACKS = Object.freeze({
	darwin: Object.freeze({
		"latin-sans": [
			"Arial",
			"Helvetica Neue",
			"PingFang SC",
			"Liter",
			"Noto Sans SC"
		],
		"latin-serif": [
			"Times New Roman",
			"Songti SC",
			"siyuanSongti"
		],
		"cjk-sans": [
			"PingFang SC",
			"Hiragino Sans GB",
			"Noto Sans SC",
			"MiSans"
		],
		"cjk-serif": [
			"Songti SC",
			"siyuanSongti",
			"LXGW Bright"
		],
		display: [
			"Liter",
			"PingFang SC",
			"Arial",
			"Noto Sans SC"
		],
		code: [
			"Arial",
			"Helvetica Neue",
			"PingFang SC",
			"Noto Sans SC"
		]
	}),
	win32: Object.freeze({
		"latin-sans": [
			"Arial",
			"Segoe UI",
			"Microsoft YaHei",
			"Liter",
			"Noto Sans SC"
		],
		"latin-serif": [
			"Times New Roman",
			"SimSun",
			"siyuanSongti"
		],
		"cjk-sans": [
			"Microsoft YaHei",
			"DengXian",
			"Noto Sans SC",
			"MiSans"
		],
		"cjk-serif": [
			"SimSun",
			"siyuanSongti",
			"LXGW Bright"
		],
		display: [
			"Liter",
			"Microsoft YaHei",
			"Arial",
			"Noto Sans SC"
		],
		code: [
			"Arial",
			"Segoe UI",
			"Microsoft YaHei",
			"Noto Sans SC"
		]
	}),
	linux: Object.freeze({
		"latin-sans": [
			"Liberation Sans",
			"DejaVu Sans",
			"Arial",
			"Liter",
			"Noto Sans SC"
		],
		"latin-serif": [
			"Liberation Serif",
			"DejaVu Serif",
			"Times New Roman",
			"Noto Serif CJK SC"
		],
		"cjk-sans": [
			"Noto Sans CJK SC",
			"Noto Sans SC",
			"MiSans"
		],
		"cjk-serif": [
			"Noto Serif CJK SC",
			"siyuanSongti",
			"LXGW Bright"
		],
		display: [
			"Liberation Sans",
			"DejaVu Sans",
			"Noto Sans CJK SC",
			"Noto Sans SC"
		],
		code: [
			"DejaVu Sans",
			"Liberation Sans",
			"Noto Sans CJK SC"
		]
	})
});
function supportedPlatform(platform) {
	return platform === "win32" || platform === "linux" ? platform : "darwin";
}
function containsCjk(text) {
	for (const character of text) {
		const point = character.codePointAt(0);
		if (point >= 13312 && point <= 40959 || point >= 63744 && point <= 64255) return true;
	}
	return false;
}
function semanticRole(font, text) {
	const serif = font.roles.includes("latin-serif") || font.roles.includes("cjk-serif");
	if (containsCjk(text)) return serif ? "cjk-serif" : "cjk-sans";
	if (font.roles.includes("code")) return "code";
	if (font.roles.includes("display") && !font.roles.includes("latin-sans") && !font.roles.includes("latin-serif")) return "display";
	return serif ? "latin-serif" : "latin-sans";
}
/**
* Adapts the machine-wide font inventory onto the shape the outline resolver
* already understands, so a deck may name any font that is actually installed
* instead of only the families in the built-in registry. Coverage is rebuilt
* from the face flags: a code point enters the set only when the face claims the
* script covering it, which keeps `supportsText` meaningful without re-reading
* every glyph table of every installed font. Pass `wanted` to restrict the
* conversion to the families a deck actually names; the wanted names are raw
* family names as authored, so both sides go through `fontKey` before they are
* compared (the family, PostScript name, and registered alias of each face).
*/
function installedFontsAsDiscovered(faces, wanted) {
	const wantedNames = wanted === void 0 ? void 0 : [...wanted];
	const discovered = [];
	for (const face of faces) {
		if (wantedNames !== void 0) {
			const faceKeys = fontNameKeys(face.family, face.postscriptName);
			if (!wantedNames.some((name) => fontNameMatches(faceKeys, name))) continue;
		}
		const codePoints = /* @__PURE__ */ new Set();
		if (face.supportsLatin) for (let point = 32; point <= 126; point += 1) codePoints.add(point);
		if (face.supportsCjk) for (let point = CJK_FIRST; point <= CJK_LAST; point += 1) codePoints.add(point);
		discovered.push({
			name: face.family,
			file: face.file,
			sha256: face.sha256,
			familyName: face.family,
			postscriptName: face.postscriptName,
			weight: face.subfamily,
			glyphCount: face.glyphCount,
			supportsLatin: face.supportsLatin,
			supportsCjk: face.supportsCjk,
			codePoints
		});
	}
	return discovered;
}
function registeredFont(name) {
	return REGISTERED_BY_KEY.get(fontKey(name));
}
function fontFallbackCandidates(name, text, platform = process.platform) {
	const requested = registeredFont(name);
	if (requested === void 0) throw new PptError("PPT_OUTLINE_INVALID", `font is not registered: ${name}`);
	const role = semanticRole(requested, text);
	return [.../* @__PURE__ */ new Set([
		requested.name,
		...FONT_FALLBACKS[requested.name] ?? [],
		...PLATFORM_ROLE_FALLBACKS[supportedPlatform(platform)][role]
	])];
}
function supportsText(font, text) {
	for (const character of text) {
		const point = character.codePointAt(0);
		if (!/\s/u.test(character) && !font.codePoints.has(point)) return false;
	}
	return true;
}
const WEIGHT_LABELS = [
	["extralight", 200],
	["ultralight", 200],
	["semibold", 600],
	["demibold", 600],
	["extrabold", 800],
	["ultrabold", 800],
	["hairline", 100],
	["regular", 400],
	["normal", 400],
	["medium", 500],
	["roman", 400],
	["black", 900],
	["heavy", 900],
	["light", 300],
	["book", 400],
	["thin", 100],
	["bold", 700]
];
/**
* Approximates the OS/2 weight of a subfamily label such as "SemiBold Italic" so
* faces of one installed family can be ranked without re-reading their files.
* Unknown labels are treated as Regular, matching the font-file default.
*/
function subfamilyWeight(weight) {
	const compact = weight.toLocaleLowerCase().replace(/[\s_-]+/gu, "");
	const italic = /italic|oblique/u.test(compact);
	const upright = compact.replace(/italic|oblique/gu, "");
	const found = WEIGHT_LABELS.find(([label]) => upright.includes(label));
	const numeric = /w(\d{3})/u.exec(upright)?.[1];
	return {
		weight: found?.[1] ?? (numeric === void 0 ? 400 : Number(numeric)),
		italic
	};
}
/**
* Picks the face that covers the text and sits closest to the requested weight.
* A plain family request prefers Regular (400); a request such as "Acme Heavy"
* prefers the Heavy face. Italic mismatches lose to upright faces.
*/
function selectDiscoveredFont(matches, text) {
	const wanted = (suffix) => suffix === "" ? {
		weight: 400,
		italic: false
	} : subfamilyWeight(suffix);
	const distance = (font, target) => {
		const parsed = subfamilyWeight(font.weight);
		return Math.abs(parsed.weight - target.weight) + (parsed.italic === target.italic ? 0 : 500);
	};
	return [...matches].filter((match) => supportsText(match.font, text)).sort((a, b) => distance(a.font, wanted(a.suffix)) - distance(b.font, wanted(b.suffix)) || (a.suffix === "" ? 0 : 1) - (b.suffix === "" ? 0 : 1) || subfamilyWeight(a.font.weight).weight - subfamilyWeight(b.font.weight).weight || a.font.weight.localeCompare(b.font.weight) || a.font.file.localeCompare(b.font.file))[0]?.font;
}
/** Normalised names a discovered face answers to, including its registered alias. */
function discoveredFontKeys(font) {
	return fontNameKeys(font.name, font.familyName, font.postscriptName);
}
function discoveredFontsNamed(discovered, name) {
	const requestedKeys = new Set(fontNameKeys(name));
	const exact = [];
	const suffixed = [];
	for (const font of discovered) {
		const fontKeys = discoveredFontKeys(font);
		if ([...requestedKeys].some((key) => fontKeys.includes(key))) {
			exact.push({
				font,
				suffix: ""
			});
			continue;
		}
		let suffix;
		for (const key of requestedKeys) for (const fontName of fontKeys) {
			if (key.length <= fontName.length || !key.startsWith(fontName)) continue;
			const tail = key.slice(fontName.length);
			if (FACE_SUFFIX.test(tail) && (suffix === void 0 || tail.length < suffix.length)) suffix = tail;
		}
		if (suffix !== void 0) suffixed.push({
			font,
			suffix
		});
	}
	return exact.length > 0 ? exact : suffixed;
}
/**
* A font name this build does not know about — for example a deck authored
* against a newer registry than the one the running host has loaded — must not
* abort the whole pipeline. Fall back in registry order so the outcome stays
* deterministic, and leave a warning the caller can surface.
*/
function resolveUnregisteredFont(name, text, discovered, platform) {
	const installed = selectDiscoveredFont(discoveredFontsNamed(discovered, name), text);
	if (installed !== void 0) return {
		requested: name,
		resolved: installed,
		fallback: false
	};
	const supported = supportedPlatform(platform);
	for (const candidate of FONT_REGISTRY) {
		if (!candidate.platforms.includes(supported)) continue;
		const font = selectDiscoveredFont(discoveredFontsNamed(discovered, candidate.name), text);
		if (font !== void 0) return {
			requested: name,
			resolved: font,
			fallback: true,
			warning: `font ${name} is not registered in this build; replaced with ${supported} fallback ${candidate.name}`
		};
	}
	throw new PptError("PPT_DEPENDENCY_MISSING", `no installed approved font covers the requested text for ${name}`, { details: {
		requested: name,
		platform: supported
	} });
}
function resolveRegisteredFont(name, text, discovered, platform = process.platform) {
	const requested = registeredFont(name);
	if (requested === void 0) return resolveUnregisteredFont(name, text, discovered, platform);
	const candidates = fontFallbackCandidates(requested.name, text, platform);
	for (const candidate of candidates) {
		const font = selectDiscoveredFont(discoveredFontsNamed(discovered, candidate), text);
		if (font !== void 0) return {
			requested: name,
			resolved: font,
			fallback: candidate !== requested.name,
			...candidate === requested.name ? {} : { warning: `font ${requested.name} was replaced with installed ${supportedPlatform(platform)} fallback ${candidate}` }
		};
	}
	throw new PptError("PPT_DEPENDENCY_MISSING", `no installed approved font covers the requested text for ${requested.name}`, { details: {
		requested: requested.name,
		platform: supportedPlatform(platform),
		candidates
	} });
}
function summarizeFontAvailability(discovered, platform = process.platform) {
	const currentPlatform = supportedPlatform(platform);
	const availableNames = new Set(discovered.map((font) => font.name));
	const layers = Object.fromEntries(FONT_LAYERS.map((layer) => {
		const registered = FONT_REGISTRY.filter((font) => font.layer === layer);
		const families = registered.filter((font) => availableNames.has(font.name)).map((font) => font.name).sort();
		return [layer, {
			registered: registered.length,
			available: families.length,
			families
		}];
	}));
	const roles = Object.fromEntries(FONT_ROLES.map((role) => {
		const families = [.../* @__PURE__ */ new Set([...PLATFORM_ROLE_FALLBACKS[currentPlatform][role], ...FONT_REGISTRY.filter((font) => font.roles.includes(role)).map((font) => font.name)])].filter((name) => availableNames.has(name)).sort();
		return [role, {
			available: families.length > 0,
			families
		}];
	}));
	return {
		scope: "approved_registry",
		platform: currentPlatform,
		registryFamilies: FONT_REGISTRY.length,
		availableFamilies: availableNames.size,
		availableFaces: discovered.length,
		layers,
		roles
	};
}
function fontRecommendations(discovered, platform = process.platform, text) {
	const currentPlatform = supportedPlatform(platform);
	const available = new Set(discovered.map((font) => font.name));
	return Object.fromEntries(FONT_ROLES.map((role) => {
		return [role, [.../* @__PURE__ */ new Set([...PLATFORM_ROLE_FALLBACKS[currentPlatform][role], ...FONT_REGISTRY.filter((font) => font.roles.includes(role)).map((font) => font.name)])].filter((name) => available.has(name) && (text === void 0 || discovered.some((font) => font.name === name && supportsText(font, text))))];
	}));
}
function buildFontCatalog(discovered, options = {}) {
	const platform = supportedPlatform(options.platform ?? process.platform);
	const role = options.role ?? "all";
	const layer = options.layer ?? "all";
	const includeUnavailable = options.includeUnavailable ?? false;
	const text = options.text;
	const availability = summarizeFontAvailability(discovered, platform);
	const recommendations = fontRecommendations(discovered, platform, text);
	const entries = FONT_REGISTRY.map((descriptor) => {
		const faces = discovered.filter((font) => font.name === descriptor.name);
		const installed = faces.length > 0;
		const coversText = text === void 0 ? void 0 : faces.some((font) => supportsText(font, text));
		const recommendedFor = FONT_ROLES.filter((candidate) => recommendations[candidate].includes(descriptor.name));
		return {
			name: descriptor.name,
			layer: descriptor.layer,
			platforms: [...descriptor.platforms],
			roles: [...descriptor.roles],
			recommended_for: recommendedFor,
			language: descriptor.language,
			style: descriptor.style,
			characteristics: descriptor.characteristics,
			installed,
			weights: [...new Set(faces.map((font) => font.weight))].sort(),
			supports_latin: faces.some((font) => font.supportsLatin),
			supports_cjk: faces.some((font) => font.supportsCjk),
			...coversText === void 0 ? {} : { covers_text: coversText }
		};
	}).filter((font) => {
		if (!includeUnavailable && !font.installed) return false;
		if (!includeUnavailable && text !== void 0 && font.covers_text !== true) return false;
		if (layer !== "all" && font.layer !== layer) return false;
		if (role !== "all" && !font.roles.includes(role) && !font.recommended_for.includes(role)) return false;
		return true;
	});
	const warnings = [];
	if (entries.length === 0) warnings.push("No approved font matches the requested filters on this host.");
	if (role !== "all" && recommendations[role].length === 0) warnings.push(`No installed approved ${role} font covers the requested text.`);
	return {
		scope: "approved_registry",
		scope_note: "This is the installed subset of the plugin approved registry, not the host-wide font inventory.",
		platform,
		registry_families: availability.registryFamilies,
		available_families: availability.availableFamilies,
		available_faces: availability.availableFaces,
		returned_families: entries.length,
		filters: {
			role,
			layer,
			include_unavailable: includeUnavailable,
			...text === void 0 ? {} : { text }
		},
		recommendations,
		fonts: entries,
		warnings
	};
}
//#endregion
//#region src/security.ts
const PRIVATE_KEY_BLOCK = /-----BEGIN [A-Z0-9 ]*PRIVATE KEY-----[\s\S]*?-----END [A-Z0-9 ]*PRIVATE KEY-----/g;
const URL_CREDENTIALS = /(\b[a-z][a-z0-9+.-]*:\/\/)([^/\s:@]+):([^/\s@]+)@/gi;
const AUTH_HEADER = /\b(proxy-authorization|authorization)\s*[:=]\s*(?:[A-Za-z]+\s+)?[^\s,;]+/gi;
const HEADER_SECRET = /\b(x-api-key|api-key|apikey|x-auth-token|cookie|set-cookie)\s*[:=]\s*[^\s,;]+/gi;
const AUTH_SCHEME = /\b(Bearer|Basic|Token|ApiKey)\s+[A-Za-z0-9._~+\/=-]+/gi;
const JWT = /\beyJ[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{8,}\b/g;
const KEY_PREFIXES = /\b(?:sk|pk|rk)-(?:live-|test-|proj-|ant-)?[A-Za-z0-9_-]{16,}\b/g;
const GITHUB_TOKEN = /\b(?:gh[pousr]_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,})\b/g;
const SLACK_TOKEN = /\bxox[abprs]-[A-Za-z0-9-]{10,}\b/g;
const AWS_KEY = /\b(?:AKIA|ASIA|AGPA|AIDA|AROA|AIPA|ANPA|ANVA)[0-9A-Z]{16}\b/g;
const QUERY_SECRET = /([?&](?:api[_-]?key|access[_-]?token|refresh[_-]?token|id[_-]?token|token|key|secret|password|passwd|signature|sig|auth|client[_-]?secret|session[_-]?token|x-amz-signature|x-amz-credential|x-amz-security-token)=)[^&#\s]+/gi;
const ASSIGNED_SECRET = /\b(api[_-]?key|access[_-]?token|refresh[_-]?token|id[_-]?token|token|secret|password|passwd|client[_-]?secret|private[_-]?key)\b["']?\s*[:=]\s*["']?[^\s,;"'&]+["']?/gi;
function redactText(value) {
	return value.replace(PRIVATE_KEY_BLOCK, "[REDACTED]").replace(URL_CREDENTIALS, "$1[REDACTED]@").replace(AUTH_HEADER, "$1: [REDACTED]").replace(HEADER_SECRET, "$1: [REDACTED]").replace(AUTH_SCHEME, "$1 [REDACTED]").replace(JWT, "[REDACTED]").replace(KEY_PREFIXES, "[REDACTED]").replace(GITHUB_TOKEN, "[REDACTED]").replace(SLACK_TOKEN, "[REDACTED]").replace(AWS_KEY, "[REDACTED]").replace(QUERY_SECRET, "$1[REDACTED]").replace(ASSIGNED_SECRET, "$1=[REDACTED]");
}
function safeErrorMessage(error, maxChars = 2e3) {
	const redacted = redactText(error instanceof Error ? error.message : String(error));
	return redacted.length <= maxChars ? redacted : `${redacted.slice(0, maxChars)}…`;
}
//#endregion
//#region src/subprocess.ts
async function runCollected(subprocess, argv, options) {
	throwIfAborted(options.signal);
	const timeout = new AbortController();
	const timer = setTimeout(() => timeout.abort(new PptError("PPT_RESOURCE_LIMIT", `process timed out after ${options.timeoutMs}ms`)), options.timeoutMs);
	const combined = options.signal === void 0 ? timeout.signal : AbortSignal.any([options.signal, timeout.signal]);
	try {
		const handle = subprocess.spawn({
			argv,
			cwd: options.cwd,
			stdio: {
				stdin: options.stdin === void 0 ? "ignore" : { data: options.stdin },
				stdout: { maxBytes: options.maxOutputBytes },
				stderr: { maxBytes: options.maxOutputBytes }
			},
			graceMs: options.graceMs ?? 2e3,
			signal: combined,
			...options.env === void 0 ? {} : { env: options.env }
		});
		let outcome;
		try {
			outcome = await handle.done;
		} catch (error) {
			if (timeout.signal.aborted) throw timeout.signal.reason;
			if (options.signal?.aborted) throwIfAborted(options.signal);
			throw error;
		}
		if (timeout.signal.aborted) throw timeout.signal.reason;
		if (options.signal?.aborted) throwIfAborted(options.signal);
		const stdout = handle.collected.stdout?.readFrom(0);
		const stderr = handle.collected.stderr?.readFrom(0);
		return {
			exitCode: outcome.exitCode,
			signal: outcome.signal,
			stdout: stdout?.text ?? "",
			stderr: stderr?.text ?? "",
			stdoutTruncated: stdout?.lossy ?? false,
			stderrTruncated: stderr?.lossy ?? false
		};
	} finally {
		clearTimeout(timer);
	}
}
//#endregion
//#region src/browser-security.ts
function ipv4Parts(address) {
	const parts = address.split(".").map(Number);
	return parts.length === 4 && parts.every((part) => Number.isInteger(part) && part >= 0 && part <= 255) ? parts : void 0;
}
function ipv6Hextets(address) {
	const zoneIndex = address.indexOf("%");
	const bare = zoneIndex === -1 ? address : address.slice(0, zoneIndex);
	let normalized = bare;
	const lastColon = bare.lastIndexOf(":");
	if (lastColon !== -1 && bare.includes(".", lastColon)) {
		const v4 = ipv4Parts(bare.slice(lastColon + 1));
		if (v4 === void 0) return void 0;
		normalized = `${bare.slice(0, lastColon + 1)}${(v4[0] << 8 | v4[1]).toString(16)}:${(v4[2] << 8 | v4[3]).toString(16)}`;
	}
	const halves = normalized.split("::");
	if (halves.length > 2) return void 0;
	const parseGroups = (part) => {
		if (part === "") return [];
		const groups = part.split(":");
		if (groups.some((group) => !/^[0-9a-f]{1,4}$/iu.test(group))) return void 0;
		return groups.map((group) => Number.parseInt(group, 16));
	};
	const left = parseGroups(halves[0]);
	if (left === void 0) return void 0;
	if (halves.length === 1) return left.length === 8 ? left : void 0;
	const right = parseGroups(halves[1]);
	if (right === void 0 || left.length + right.length > 7) return void 0;
	return [
		...left,
		...Array.from({ length: 8 - left.length - right.length }, () => 0),
		...right
	];
}
function embeddedIpv4(high, low) {
	return `${high >> 8}.${high & 255}.${low >> 8}.${low & 255}`;
}
function isBlockedIpv4(v4) {
	const [a, b, c] = v4;
	return a === 0 || a === 10 || a === 100 && b >= 64 && b <= 127 || a === 127 || a === 169 && b === 254 || a === 172 && b >= 16 && b <= 31 || a === 192 && b === 0 && (c === 0 || c === 2) || a === 192 && b === 88 && c === 99 || a === 192 && b === 168 || a === 198 && (b === 18 || b === 19) || a === 198 && b === 51 && c === 100 || a === 203 && b === 0 && c === 113 || a >= 224;
}
function isBlockedIp(address) {
	let normalized = address.trim().toLowerCase();
	if (normalized.startsWith("[") && normalized.endsWith("]")) normalized = normalized.slice(1, -1);
	normalized = normalized.split("%")[0];
	const v4 = ipv4Parts(normalized);
	if (v4 !== void 0) return isBlockedIpv4(v4);
	if (isIP(normalized) !== 6) return true;
	const hextets = ipv6Hextets(normalized);
	if (hextets === void 0) return true;
	if (hextets.slice(0, 5).every((part) => part === 0) && (hextets[5] === 65535 || hextets[5] === 0 && hextets.slice(6).some((part) => part !== 0))) return isBlockedIp(embeddedIpv4(hextets[6], hextets[7]));
	if (hextets.every((part) => part === 0)) return true;
	if (hextets.slice(0, 7).every((part) => part === 0) && hextets[7] === 1) return true;
	const first = hextets[0];
	if ((first & 65024) === 64512) return true;
	if ((first & 65472) === 65152) return true;
	if ((first & 65280) === 65280) return true;
	if (hextets[0] === 100 && hextets[1] === 65435 && hextets.slice(2, 6).every((part) => part === 0)) return isBlockedIp(embeddedIpv4(hextets[6], hextets[7]));
	if (hextets[0] === 8194) return isBlockedIp(embeddedIpv4(hextets[1], hextets[2]));
	if (hextets[0] === 8193 && hextets[1] === 3512) return true;
	if (hextets[0] === 8193 && hextets[1] === 0) return true;
	if (hextets[0] === 8193 && (hextets[1] & 65520) === 16) return true;
	if (hextets[0] === 8193 && (hextets[1] & 65520) === 32) return true;
	return false;
}
async function validatePublicHttpUrl(input) {
	if (input.length > 2048) throw new PptError("BROWSER_URL_BLOCKED", "URL exceeds 2048 characters");
	let url;
	try {
		url = new URL(input);
	} catch (error) {
		throw new PptError("BROWSER_URL_BLOCKED", `invalid URL: ${input}`, { cause: error });
	}
	if (url.protocol !== "http:" && url.protocol !== "https:") throw new PptError("BROWSER_URL_BLOCKED", `only public HTTP(S) URLs are allowed: ${url.protocol}`);
	if (url.username !== "" || url.password !== "") throw new PptError("BROWSER_URL_BLOCKED", "URLs containing credentials are blocked");
	if (url.port !== "" && url.port !== "80" && url.port !== "443") throw new PptError("BROWSER_URL_BLOCKED", `non-standard port is blocked: ${url.port}`);
	const hostname = url.hostname.toLowerCase().replace(/\.$/, "");
	const host = hostname.startsWith("[") && hostname.endsWith("]") ? hostname.slice(1, -1) : hostname;
	if (host === "localhost" || host.endsWith(".localhost") || host.endsWith(".local") || host.endsWith(".internal")) throw new PptError("BROWSER_URL_BLOCKED", `local hostname is blocked: ${host}`);
	const literal = isIP(host);
	let addresses;
	if (literal !== 0) addresses = [{ address: host }];
	else try {
		addresses = await lookup(host, {
			all: true,
			verbatim: true
		});
	} catch (error) {
		throw new PptError("BROWSER_URL_BLOCKED", `cannot resolve host: ${host}`, { cause: error });
	}
	if (addresses.length === 0 || addresses.some((entry) => isBlockedIp(entry.address))) throw new PptError("BROWSER_URL_BLOCKED", `URL resolves to a blocked or non-public address: ${host}`);
	return url;
}
//#endregion
//#region src/limits.ts
const DEFAULT_LIMITS = Object.freeze({
	maxSlides: 60,
	maxElementsPerSlide: 200,
	maxRedirects: 5,
	maxResponseBytes: 16777216,
	maxImageBytes: 20971520,
	maxImagePixels: 4e7,
	maxPythonMs: 12e4,
	maxPythonOutputChars: 2e4,
	maxBrowserTextChars: 2e4,
	maxGeneratedFiles: 100,
	maxGeneratedFileBytes: 52428800,
	maxToolResultChars: 3e4,
	maxImageSearchResults: 20
});
function boundedInteger(value, name, min, max) {
	if (!Number.isInteger(value) || value < min || value > max) throw new PptError("PPT_RESOURCE_LIMIT", `${name} must be an integer between ${min} and ${max}`);
	return value;
}
//#endregion
//#region src/paths.ts
const DRIVE_ROOTED_PATH = /^[A-Za-z]:[\\/]/;
const ROOTED_PATH = /^[\\/]/;
function isLocalFilesystemPath(input) {
	return DRIVE_ROOTED_PATH.test(input) || ROOTED_PATH.test(input);
}
/**
* Resolve the canonical form of a path even when its leaf does not exist yet: the
* longest existing prefix goes through `realpath`, and the missing suffix is appended.
* This is what makes a symlinked workspace root (for example a temp directory reached
* through a junction) compare equal to the real paths `resolveWorkspacePath` returns.
*/
function canonicalizeExistingPrefix(input) {
	let cursor = resolve(input);
	const suffix = [];
	for (;;) try {
		const real = realpathSync.native(cursor);
		return suffix.length === 0 ? real : join(real, ...suffix.reverse());
	} catch {
		const parent = dirname(cursor);
		if (parent === cursor) return resolve(input);
		suffix.push(basename(cursor));
		cursor = parent;
	}
}
function isContainedRelative(rel) {
	return rel === "" || !rel.startsWith(`..${sep}`) && rel !== ".." && !isAbsolute(rel);
}
/** Pure check for already-canonical paths: does `target` live under `root`? */
function isResolvedPathInside(root, target) {
	return isContainedRelative(relative(root, target));
}
function isPathInside(root, target) {
	return isResolvedPathInside(canonicalizeExistingPrefix(root), canonicalizeExistingPrefix(target));
}
function workspaceRelative(root, target) {
	const canonicalRoot = canonicalizeExistingPrefix(root);
	const rel = relative(canonicalRoot, canonicalizeExistingPrefix(target));
	if (!isContainedRelative(rel)) throw new PptError("PPT_PATH_OUTSIDE_WORKSPACE", `path is outside workspace: ${target}`);
	return rel.split(sep).join("/") || ".";
}
async function nearestExistingParent(path) {
	let cursor = resolve(path);
	for (;;) try {
		return await realpath(cursor);
	} catch {
		const parent = dirname(cursor);
		if (parent === cursor) throw new PptError("PPT_PATH_INVALID", `cannot resolve path parent: ${path}`);
		cursor = parent;
	}
}
/**
* Walk every component of `candidate` below the canonical `root` and reject symbolic
* links that cannot be resolved (dangling links, loops) or that resolve outside the
* workspace. `realpath` alone is not enough: it fails on a dangling link, and a
* nearest-existing-parent fallback would silently step over the link, letting a later
* write follow it and create files outside the workspace. `lstat` sees the link itself,
* and `readlink`/`realpath` decide whether it is safe to traverse.
*/
async function assertSafeSymlinks(root, candidate, input) {
	const rel = relative(root, candidate);
	if (rel === "") return;
	const segments = rel.split(sep);
	let cursor = root;
	for (let index = 0; index < segments.length; index += 1) {
		cursor = join(cursor, segments[index]);
		let info;
		try {
			info = await lstat(cursor);
		} catch (error) {
			const code = error.code;
			if (code === "ENOENT" || code === "ENOTDIR") return;
			throw new PptError("PPT_PATH_INVALID", `cannot inspect path component: ${input}`, { cause: error });
		}
		if (!info.isSymbolicLink()) continue;
		try {
			await readlink(cursor);
		} catch (error) {
			throw new PptError("PPT_PATH_INVALID", `cannot read symbolic link: ${input}`, { cause: error });
		}
		let real;
		try {
			real = await realpath(cursor);
		} catch (error) {
			throw new PptError("PPT_PATH_OUTSIDE_WORKSPACE", `path traverses a dangling symbolic link: ${input}`, { cause: error });
		}
		if (!isResolvedPathInside(root, real)) throw new PptError("PPT_PATH_OUTSIDE_WORKSPACE", `path resolves outside workspace through a symlink: ${input}`);
		const remaining = segments.slice(index + 1);
		if (remaining.length === 0) return;
		await assertSafeSymlinks(root, join(real, ...remaining), input);
		return;
	}
}
async function resolveWorkspacePath(workspaceRoot, input, options = {}) {
	if (typeof input !== "string" || input.trim().length === 0 || input.includes("\0")) throw new PptError("PPT_PATH_INVALID", "path must be a non-empty string without NUL bytes");
	let root;
	try {
		root = await realpath(resolve(workspaceRoot));
	} catch (error) {
		throw new PptError("PPT_PATH_INVALID", `cannot resolve workspace root: ${workspaceRoot}`, { cause: error });
	}
	const candidate = resolve(root, input);
	if (!isResolvedPathInside(root, candidate)) throw new PptError("PPT_PATH_OUTSIDE_WORKSPACE", `path is outside workspace: ${input}`);
	await assertSafeSymlinks(root, candidate, input);
	const existingParent = await nearestExistingParent(candidate);
	if (!isPathInside(root, existingParent)) throw new PptError("PPT_PATH_OUTSIDE_WORKSPACE", `path resolves outside workspace through a symlink: ${input}`);
	if (options.createParent) {
		await mkdir(dirname(candidate), { recursive: true });
		await assertSafeSymlinks(root, candidate, input);
		const verifiedParent = await nearestExistingParent(candidate);
		if (!isPathInside(root, verifiedParent)) throw new PptError("PPT_PATH_OUTSIDE_WORKSPACE", `path resolves outside workspace after directory creation: ${input}`);
	}
	if (options.mustExist) {
		let stat;
		try {
			stat = await lstat(candidate);
		} catch (error) {
			throw new PptError("PPT_PATH_INVALID", `path does not exist: ${input}`, { cause: error });
		}
		const kind = options.kind ?? "either";
		if (kind === "file" && !stat.isFile()) throw new PptError("PPT_PATH_INVALID", `path is not a regular file: ${input}`);
		if (kind === "directory" && !stat.isDirectory()) throw new PptError("PPT_PATH_INVALID", `path is not a directory: ${input}`);
		const resolvedExisting = await realpath(candidate);
		if (!isResolvedPathInside(root, resolvedExisting)) throw new PptError("PPT_PATH_OUTSIDE_WORKSPACE", `path resolves outside workspace: ${input}`);
		return resolvedExisting;
	}
	return canonicalizeExistingPrefix(candidate);
}
//#endregion
//#region src/atomic.ts
async function atomicWriteFile(target, data, options = {}) {
	throwIfAborted(options.signal);
	const directory = dirname(target);
	await mkdir(directory, { recursive: true });
	const temporary = join(directory, `.${basename(target)}.${process.pid}.${randomUUID()}.tmp`);
	let committed = false;
	try {
		const handle = await open(temporary, constants.O_CREAT | constants.O_EXCL | constants.O_WRONLY, options.mode ?? 384);
		try {
			await handle.writeFile(data);
			await handle.sync();
		} finally {
			await handle.close();
		}
		throwIfAborted(options.signal);
		if (options.overwrite) await rename(temporary, target);
		else {
			try {
				await link(temporary, target);
			} catch (error) {
				if (error.code === "EEXIST") throw new PptError("PPT_OUTPUT_EXISTS", `output already exists: ${target}`);
				throw error;
			}
			await unlink(temporary);
		}
		committed = true;
	} finally {
		if (!committed) await unlink(temporary).catch(() => void 0);
	}
}
function atomicWriteText(target, text, options) {
	return atomicWriteFile(target, text, options);
}
function atomicWriteJson(target, value, options) {
	return atomicWriteText(target, `${JSON.stringify(value, null, 2)}\n`, options);
}
//#endregion
//#region src/artifacts.ts
function slugify(value) {
	return value.normalize("NFKC").toLowerCase().replace(/[^\p{Letter}\p{Number}]+/gu, "-").replace(/^-+|-+$/g, "").slice(0, 80) || "presentation";
}
/** Fixed file layout inside one artifact directory, independent of how it was allocated. */
function artifactPathsForRoot(root) {
	const assets = join(root, "assets");
	const images = join(assets, "images");
	const preview = join(root, "preview");
	return {
		root,
		outline: join(root, "outline.json"),
		designPlan: join(root, "design-plan.json"),
		html: join(root, "deck.html"),
		pptx: join(root, "deck.pptx"),
		assets,
		images,
		sourceManifest: join(assets, "source-manifest.json"),
		preview,
		report: join(root, "report.json"),
		visualReview: join(root, "visual-review.json")
	};
}
async function allocateArtifactDirectory(workspace, title, outputRoot = "ppt-output") {
	const resolvedOutputRoot = await resolveWorkspacePath(workspace, outputRoot, { createParent: true });
	await mkdir(resolvedOutputRoot, { recursive: true });
	const base = slugify(title);
	let root;
	for (let suffix = 1; suffix <= 1e4; suffix += 1) {
		const candidate = join(resolvedOutputRoot, suffix === 1 ? base : `${base}-${suffix}`);
		try {
			await mkdir(candidate, { recursive: false });
			root = candidate;
			break;
		} catch (error) {
			if (error.code !== "EEXIST") throw error;
		}
	}
	if (root === void 0) throw new PptError("PPT_OUTPUT_EXISTS", `could not allocate artifact directory for ${base}`);
	const paths = artifactPathsForRoot(root);
	await Promise.all([mkdir(paths.images, { recursive: true }), mkdir(paths.preview, { recursive: true })]);
	await atomicWriteJson(paths.sourceManifest, {
		version: 1,
		assets: []
	});
	return paths;
}
/**
* Resolve one fixed path inside an existing artifact directory through the
* workspace path guard, then require the result to stay under the artifact
* root. `resolveWorkspacePath` alone only proves workspace containment; a
* symlink could still point at a sibling directory (or an unrelated file)
* inside the workspace and redirect writes or deletions there.
*/
async function resolveArtifactSubpath(workspace, root, candidate, options = {}) {
	const resolved = await resolveWorkspacePath(workspace, workspaceRelative(workspace, candidate), options);
	if (!isPathInside(root, resolved)) throw new PptError("PPT_PATH_OUTSIDE_WORKSPACE", `artifact path resolves outside the artifact directory: ${basename(candidate)}`);
	return resolved;
}
async function artifactFilePresent(workspace, root, candidate) {
	try {
		await resolveArtifactSubpath(workspace, root, candidate, {
			mustExist: true,
			kind: "file"
		});
		return true;
	} catch (error) {
		if (error instanceof PptError && error.code === "PPT_PATH_OUTSIDE_WORKSPACE") throw error;
		return false;
	}
}
/**
* Reopen an artifact directory a previous call already allocated, so a retried
* `ppt_outline` updates the same outline.json / design-plan.json instead of
* leaving `-2`, `-3` orphan directories behind. The existing source manifest is
* kept; the directory layout is repaired when a subdirectory is missing.
*
* Reuse is deliberately narrow: the directory must live strictly below the
* configured output root, must already carry an artifact marker (outline.json
* or assets/source-manifest.json), and every fixed subpath must resolve back
* inside that directory so symlinks cannot redirect writes or the stale-plan
* cleanup outside it.
*/
async function prepareExistingArtifactDirectory(workspace, artifactDir, outputRoot = "ppt-output") {
	const root = await resolveWorkspacePath(workspace, artifactDir, {
		mustExist: true,
		kind: "directory"
	});
	const resolvedOutputRoot = await resolveWorkspacePath(workspace, outputRoot, {
		mustExist: true,
		kind: "directory"
	});
	if (root === resolvedOutputRoot || !isPathInside(resolvedOutputRoot, root)) throw new PptError("PPT_PATH_INVALID", `artifact_dir must be a subdirectory of the configured output root (${outputRoot}): ${artifactDir}`);
	const paths = artifactPathsForRoot(root);
	const [outline, , assets, images, sourceManifest, preview] = await Promise.all([
		resolveArtifactSubpath(workspace, root, paths.outline),
		resolveArtifactSubpath(workspace, root, paths.designPlan),
		resolveArtifactSubpath(workspace, root, paths.assets),
		resolveArtifactSubpath(workspace, root, paths.images),
		resolveArtifactSubpath(workspace, root, paths.sourceManifest),
		resolveArtifactSubpath(workspace, root, paths.preview)
	]);
	await Promise.all([
		resolveArtifactSubpath(workspace, root, paths.html),
		resolveArtifactSubpath(workspace, root, paths.pptx),
		resolveArtifactSubpath(workspace, root, paths.report),
		resolveArtifactSubpath(workspace, root, paths.visualReview)
	]);
	const [hasOutline, hasManifest] = await Promise.all([artifactFilePresent(workspace, root, outline), artifactFilePresent(workspace, root, sourceManifest)]);
	if (!hasOutline && !hasManifest) throw new PptError("PPT_PATH_INVALID", `artifact_dir does not look like a PPT artifact directory (missing outline.json and assets/source-manifest.json): ${artifactDir}`);
	await Promise.all([mkdir(images, { recursive: true }), mkdir(preview, { recursive: true })]);
	await Promise.all([
		resolveArtifactSubpath(workspace, root, assets, {
			mustExist: true,
			kind: "directory"
		}),
		resolveArtifactSubpath(workspace, root, images, {
			mustExist: true,
			kind: "directory"
		}),
		resolveArtifactSubpath(workspace, root, preview, {
			mustExist: true,
			kind: "directory"
		})
	]);
	if (!hasManifest) await atomicWriteJson(sourceManifest, {
		version: 1,
		assets: []
	});
	return paths;
}
//#endregion
//#region src/image-search.ts
/** Actionable alternatives carried by a degraded result when the free providers deliver nothing. */
const IMAGE_SEARCH_FALLBACKS = [
	{
		id: "local-assets",
		tool: "read_image",
		summary: "reuse a raster already frozen under assets/images or listed in assets/source-manifest.json"
	},
	{
		id: "browser-capture",
		tool: "browser_visit",
		summary: "capture the visual anchor from a public page through the browser instead of the image providers"
	},
	{
		id: "custom-provider",
		tool: "image_search",
		summary: "inject an extra zero-configuration backend through the ImageSearchRuntime providers option"
	}
];
const FAILURE_KINDS = /* @__PURE__ */ new Set([
	"cancelled",
	"timeout",
	"rate_limited",
	"server_error",
	"invalid_response",
	"network_error"
]);
const DEGRADED_UNAVAILABLE = "degraded:unavailable";
const DEGRADED_EMPTY = "degraded:no_results";
const DEGRADED_PARTIAL = "degraded:partial";
const PROVIDER_NAME_PATTERN = /^[a-z0-9][a-z0-9-]{0,31}$/;
function fallbackWarnings() {
	return IMAGE_SEARCH_FALLBACKS.map((item) => `fallback:${item.id}`);
}
/**
* Rebuilds the structured story behind the machine-readable warnings of one search result.
* It takes the structural subset it actually reads, so a payload derived from the tool
* output schema (where `license_verified` widens to `boolean`) stays assignable.
*/
function describeImageSearchDegradation(result) {
	const failures = result.warnings.flatMap((warning) => {
		const separator = warning.indexOf(":");
		if (separator <= 0) return [];
		const provider = warning.slice(0, separator);
		const kind = warning.slice(separator + 1);
		if (!result.providers_used.includes(provider) || !FAILURE_KINDS.has(kind)) return [];
		return [{
			provider,
			kind
		}];
	});
	return {
		status: result.warnings.includes(DEGRADED_UNAVAILABLE) || result.results.length === 0 ? "unavailable" : failures.length > 0 || result.results.length < result.count ? "partial" : "ok",
		requested: result.count,
		returned: result.results.length,
		failures,
		fallbacks: IMAGE_SEARCH_FALLBACKS.filter((item) => result.warnings.includes(`fallback:${item.id}`))
	};
}
const OPENVERSE_ENDPOINT = "https://api.openverse.org/v1/images/";
const COMMONS_ENDPOINT = "https://commons.wikimedia.org/w/api.php";
const MAX_PROVIDER_BYTES = 2097152;
const IMAGE_SEARCH_CACHE_TTL_MS = 6e5;
const ADULT_PATTERN = /(?:\bporn\b|\bnsfw\b|\bsexually explicit\b|\bnude\b|色情|成人内容|裸体)/iu;
function text$1(value, max = 500) {
	if (typeof value !== "string") return void 0;
	const normalized = value.replace(/<[^>]*>/g, " ").replace(/\s+/g, " ").trim();
	return normalized.length === 0 ? void 0 : normalized.slice(0, max);
}
function positiveInteger(value) {
	return typeof value === "number" && Number.isInteger(value) && value > 0 ? value : void 0;
}
function matchesOrientation(width, height, orientation) {
	if (orientation === "any" || width === void 0 || height === void 0) return true;
	const ratio = width / height;
	if (orientation === "square") return ratio >= .9 && ratio <= 1.1;
	return orientation === "landscape" ? ratio > 1.1 : ratio < .9;
}
async function readBoundedBytes(response, limit) {
	const declared = Number(response.headers.get("content-length") ?? 0);
	if (Number.isFinite(declared) && declared > limit) throw new PptError("PPT_RESOURCE_LIMIT", `response exceeds ${limit} bytes`);
	if (response.body === null) {
		const bytes = new Uint8Array(await response.arrayBuffer());
		if (bytes.byteLength > limit) throw new PptError("PPT_RESOURCE_LIMIT", `response exceeds ${limit} bytes`);
		return bytes;
	}
	const reader = response.body.getReader();
	const chunks = [];
	let total = 0;
	try {
		while (true) {
			const chunk = await reader.read();
			if (chunk.done) break;
			total += chunk.value.byteLength;
			if (total > limit) {
				await reader.cancel("response size limit exceeded").catch(() => void 0);
				throw new PptError("PPT_RESOURCE_LIMIT", `response exceeds ${limit} bytes`);
			}
			chunks.push(chunk.value);
		}
	} finally {
		reader.releaseLock();
	}
	const bytes = new Uint8Array(total);
	let offset = 0;
	for (const chunk of chunks) {
		bytes.set(chunk, offset);
		offset += chunk.byteLength;
	}
	return bytes;
}
async function readJson(response) {
	const bytes = await readBoundedBytes(response, MAX_PROVIDER_BYTES);
	return JSON.parse(new TextDecoder().decode(bytes));
}
async function safeCandidate(candidate, orientation, validateUrl) {
	if (ADULT_PATTERN.test(`${candidate.title} ${candidate.attribution ?? ""}`)) return void 0;
	if (!matchesOrientation(candidate.width, candidate.height, orientation)) return void 0;
	try {
		const [image, source] = await Promise.all([validateUrl(candidate.image_url), validateUrl(candidate.source_page)]);
		let thumbnail;
		if (candidate.thumbnail_url !== void 0) thumbnail = (await validateUrl(candidate.thumbnail_url)).href;
		return {
			...candidate,
			image_url: image.href,
			source_page: source.href,
			...thumbnail === void 0 ? {} : { thumbnail_url: thumbnail }
		};
	} catch {
		return;
	}
}
function upstreamCategory(error) {
	if (error instanceof PptError && error.code === "PPT_ABORTED") return "cancelled";
	if (error instanceof DOMException && ["AbortError", "TimeoutError"].includes(error.name)) return "timeout";
	const message = error instanceof Error ? error.message : String(error);
	if (/HTTP 429/.test(message)) return "rate_limited";
	if (/HTTP 5\d\d/.test(message)) return "server_error";
	if (/JSON|parse/i.test(message)) return "invalid_response";
	return "network_error";
}
var ImageSearchRuntime = class {
	fetcher;
	validateUrl;
	cache = /* @__PURE__ */ new Map();
	backends;
	strictOnUnavailable;
	constructor(fetcher = fetch, validateUrl = validatePublicHttpUrl, options = {}) {
		this.fetcher = fetcher;
		this.validateUrl = validateUrl;
		const injected = options.providers ?? [];
		for (const backend of injected) if (!PROVIDER_NAME_PATTERN.test(backend.name) || backend.name === "openverse" || backend.name === "wikimedia-commons") throw new PptError("IMAGE_SEARCH_FAILED", `invalid extra image provider name: ${backend.name}`);
		this.backends = [
			{
				name: "openverse",
				search: (query, amount, orientation, signal) => this.openverse(query, amount, orientation, signal)
			},
			{
				name: "wikimedia-commons",
				search: (query, amount, orientation, signal) => this.commons(query, amount, orientation, signal)
			},
			...injected
		];
		this.strictOnUnavailable = options.strictOnUnavailable === true;
	}
	async search(queryInput, countInput = 8, orientation = "any", signal) {
		throwIfAborted(signal);
		const query = queryInput.normalize("NFKC").replace(/\s+/g, " ").trim();
		if ([...query].length < 1 || [...query].length > 160) throw new PptError("IMAGE_SEARCH_FAILED", "query must contain 1..160 Unicode code points");
		const count = boundedInteger(countInput, "count", 1, 12);
		if (![
			"landscape",
			"portrait",
			"square",
			"any"
		].includes(orientation)) throw new PptError("IMAGE_SEARCH_FAILED", `unsupported orientation: ${orientation}`);
		if (ADULT_PATTERN.test(query)) throw new PptError("IMAGE_SEARCH_FAILED", "adult-content queries are blocked");
		const key = JSON.stringify([
			query.toLocaleLowerCase(),
			count,
			orientation
		]);
		const cached = this.cache.get(key);
		if (cached !== void 0) {
			if (cached.expires > Date.now()) return {
				...structuredClone(cached.result),
				cache_hit: true
			};
			this.cache.delete(key);
		}
		const providersUsed = [];
		const warnings = [];
		const failures = [];
		const candidates = [];
		const seen = /* @__PURE__ */ new Set();
		for (const backend of this.backends) {
			if (seen.size >= count) break;
			providersUsed.push(backend.name);
			try {
				for (const item of await backend.search(query, Math.min(40, count * 3), orientation, signal)) {
					if (seen.has(item.image_url)) continue;
					seen.add(item.image_url);
					candidates.push(item);
				}
			} catch (error) {
				if (signal?.aborted) throwIfAborted(signal);
				const kind = upstreamCategory(error);
				failures.push({
					provider: backend.name,
					kind
				});
				warnings.push(`${backend.name}:${kind}`);
			}
		}
		const results = candidates.slice(0, count);
		if (results.length === 0) {
			const unreachable = providersUsed.length > 0 && failures.length >= providersUsed.length;
			warnings.push(unreachable ? DEGRADED_UNAVAILABLE : DEGRADED_EMPTY);
			warnings.push(...fallbackWarnings());
			warnings.push(`insufficient_results:0/${count}`);
			if (this.strictOnUnavailable && unreachable) throw new PptError("IMAGE_SEARCH_FAILED", "no zero-configuration image provider is reachable", { details: {
				status: "unavailable",
				failures,
				fallbacks: IMAGE_SEARCH_FALLBACKS
			} });
			return {
				query,
				count,
				orientation,
				cache_hit: false,
				providers_used: providersUsed,
				warnings,
				results
			};
		}
		if (failures.length > 0) warnings.push(DEGRADED_PARTIAL);
		if (results.length < count) warnings.push(`insufficient_results:${results.length}/${count}`);
		const stored = {
			query,
			count,
			orientation,
			providers_used: providersUsed,
			warnings,
			results
		};
		this.storeCache(key, stored);
		return {
			...stored,
			cache_hit: false
		};
	}
	storeCache(key, result) {
		const now = Date.now();
		for (const [entryKey, entry] of this.cache) if (entry.expires <= now) this.cache.delete(entryKey);
		this.cache.delete(key);
		while (this.cache.size >= 100) {
			const oldest = this.cache.keys().next().value;
			if (oldest === void 0) break;
			this.cache.delete(oldest);
		}
		this.cache.set(key, {
			expires: now + IMAGE_SEARCH_CACHE_TTL_MS,
			result: structuredClone(result)
		});
	}
	async request(url, signal) {
		const timeout = AbortSignal.timeout(15e3);
		const combined = signal === void 0 ? timeout : AbortSignal.any([signal, timeout]);
		const response = await this.fetcher(url, {
			signal: combined,
			redirect: "error",
			headers: { accept: "application/json" }
		});
		if (!response.ok) throw new Error(`HTTP ${response.status}`);
		return readJson(response);
	}
	async openverse(query, amount, orientation, signal) {
		const url = new URL(OPENVERSE_ENDPOINT);
		url.searchParams.set("q", query);
		url.searchParams.set("page_size", String(amount));
		url.searchParams.set("mature", "false");
		const body = await this.request(url, signal);
		const raw = Array.isArray(body.results) ? body.results : [];
		return (await Promise.all(raw.map(async (item) => {
			const row = item;
			if (row.mature === true) return void 0;
			const image = text$1(row.url, 2048);
			const source = text$1(row.foreign_landing_url, 2048);
			if (image === void 0 || source === void 0) return void 0;
			return safeCandidate({
				image_url: image,
				source_page: source,
				provider: "openverse",
				title: text$1(row.title) ?? "Untitled image",
				license: text$1(row.license) ?? "unknown",
				license_verified: false,
				...text$1(row.thumbnail, 2048) === void 0 ? {} : { thumbnail_url: text$1(row.thumbnail, 2048) },
				...positiveInteger(row.width) === void 0 ? {} : { width: positiveInteger(row.width) },
				...positiveInteger(row.height) === void 0 ? {} : { height: positiveInteger(row.height) },
				...text$1(row.mime_type, 100) === void 0 ? {} : { mime_type: text$1(row.mime_type, 100) },
				...text$1(row.creator) === void 0 ? {} : { author: text$1(row.creator) },
				...text$1(row.license_url, 2048) === void 0 ? {} : { license_url: text$1(row.license_url, 2048) },
				...text$1(row.attribution) === void 0 ? {} : { attribution: text$1(row.attribution) }
			}, orientation, this.validateUrl);
		}))).filter((item) => item !== void 0);
	}
	async commons(query, amount, orientation, signal) {
		const url = new URL(COMMONS_ENDPOINT);
		for (const [key, value] of Object.entries({
			action: "query",
			format: "json",
			origin: "*",
			generator: "search",
			gsrnamespace: "6",
			gsrsearch: `file:${query}`,
			gsrlimit: String(amount),
			prop: "imageinfo|info",
			inprop: "url",
			iiprop: "url|size|mime|extmetadata",
			iiurlwidth: "1280"
		})) url.searchParams.set(key, value);
		const body = await this.request(url, signal);
		const pages = Object.values(body.query?.pages ?? {});
		return (await Promise.all(pages.map(async (item) => {
			const page = item;
			const info = Array.isArray(page.imageinfo) ? page.imageinfo[0] : void 0;
			if (info === void 0) return void 0;
			const meta = info.extmetadata ?? {};
			const image = text$1(info.url, 2048);
			const source = text$1(page.fullurl, 2048);
			if (image === void 0 || source === void 0) return void 0;
			return safeCandidate({
				image_url: image,
				source_page: source,
				provider: "wikimedia-commons",
				title: text$1(meta.ObjectName?.value) ?? text$1(page.title) ?? "Wikimedia Commons image",
				license: text$1(meta.LicenseShortName?.value) ?? "unknown",
				license_verified: false,
				...text$1(info.thumburl, 2048) === void 0 ? {} : { thumbnail_url: text$1(info.thumburl, 2048) },
				...positiveInteger(info.width) === void 0 ? {} : { width: positiveInteger(info.width) },
				...positiveInteger(info.height) === void 0 ? {} : { height: positiveInteger(info.height) },
				...text$1(info.mime, 100) === void 0 ? {} : { mime_type: text$1(info.mime, 100) },
				...text$1(meta.Artist?.value) === void 0 ? {} : { author: text$1(meta.Artist?.value) },
				...text$1(meta.LicenseUrl?.value, 2048) === void 0 ? {} : { license_url: text$1(meta.LicenseUrl?.value, 2048) },
				...text$1(meta.Attribution?.value) === void 0 ? {} : { attribution: text$1(meta.Attribution?.value) }
			}, orientation, this.validateUrl);
		}))).filter((item) => item !== void 0);
	}
};
//#endregion
//#region src/art-direction.ts
const ART_COMPOSITIONS = [
	"hero",
	"editorial-split",
	"asymmetric-split",
	"process",
	"layered",
	"data-focus",
	"quote",
	"full-bleed",
	"closing"
];
const ART_DENSITIES = [
	"low",
	"medium",
	"high"
];
const ART_BACKGROUNDS = [
	"base",
	"inverse",
	"accent",
	"image"
];
const ART_TITLE_TREATMENTS = [
	"statement",
	"question",
	"label",
	"number-led"
];
const ART_ANCHOR_KINDS = [
	"none",
	"typography",
	"image",
	"data",
	"code",
	"diagram"
];
const ART_FRAME_POLICIES = [
	"none",
	"single",
	"grouped"
];
const ART_ROLES = [
	"title",
	"subtitle",
	"body",
	"metric",
	"code",
	"diagram",
	"visual-anchor",
	"supporting",
	"frame"
];
const text = (max) => z.string().transform((value) => value.normalize("NFC").trim()).pipe(z.string().refine((value) => [...value].length >= 1 && [...value].length <= max, `must contain 1..${max} Unicode code points`).refine((value) => !/[\r\n]/u.test(value) && !/<\/?[a-z][^>]*>/iu.test(value), "must not contain newlines or HTML"));
const color$1 = z.string().regex(/^#[0-9A-Fa-f]{6}$/u).transform((value) => value.toUpperCase());
const fontRole = z.strictObject({
	family: text(120),
	weight: z.number().int().min(100).max(900)
});
const visualAnchor = z.strictObject({
	kind: z.enum(ART_ANCHOR_KINDS),
	role: text(80),
	min_area_ratio: z.number().finite().min(.05).max(.9).optional()
}).superRefine((value, context) => {
	if (value.kind === "none" && value.min_area_ratio !== void 0) context.addIssue({
		code: "custom",
		path: ["min_area_ratio"],
		message: "none anchor cannot define min_area_ratio"
	});
	if (value.kind !== "none" && value.min_area_ratio === void 0) context.addIssue({
		code: "custom",
		path: ["min_area_ratio"],
		message: "visual anchor requires min_area_ratio"
	});
});
const artSlide = z.strictObject({
	page: z.number().int().min(1).max(60),
	job: text(160),
	takeaway: text(180),
	composition: z.enum(ART_COMPOSITIONS),
	density: z.enum(ART_DENSITIES),
	background_role: z.enum(ART_BACKGROUNDS),
	title_treatment: z.enum(ART_TITLE_TREATMENTS),
	visual_anchor: visualAnchor,
	frame_policy: z.enum(ART_FRAME_POLICIES),
	allow_intentional_repeat: z.boolean().default(false)
});
const ArtDirectionSchema = z.strictObject({
	version: z.literal(1).default(1),
	concept: text(100),
	audience_effect: text(180),
	palette: z.strictObject({
		background: z.array(color$1).min(1).max(4),
		surface: z.array(color$1).min(1).max(4),
		accent: color$1,
		text: z.array(color$1).min(1).max(4)
	}),
	typography: z.strictObject({
		display: fontRole,
		body: fontRole,
		latin: fontRole,
		code: fontRole
	}),
	rhythm: z.strictObject({
		background_sequence: z.array(z.enum(ART_BACKGROUNDS)).min(1).max(60),
		max_grouped_frame_slides: z.number().int().min(0).max(60).default(2),
		max_same_composition_run: z.number().int().min(1).max(6).default(1)
	}),
	slides: z.array(artSlide).min(1).max(60)
}).superRefine((plan, context) => {
	if (plan.rhythm.background_sequence.length !== plan.slides.length) context.addIssue({
		code: "custom",
		path: ["rhythm", "background_sequence"],
		message: "background_sequence must contain one entry per slide"
	});
	plan.slides.forEach((slide, index) => {
		if (slide.page !== index + 1) context.addIssue({
			code: "custom",
			path: [
				"slides",
				index,
				"page"
			],
			message: `page must be ${index + 1}`
		});
		if (plan.rhythm.background_sequence[index] !== slide.background_role) context.addIssue({
			code: "custom",
			path: [
				"slides",
				index,
				"background_role"
			],
			message: "background_role must match rhythm.background_sequence"
		});
	});
});
function validateArtDirection(value, expectedPages) {
	const result = ArtDirectionSchema.safeParse(value);
	if (!result.success) {
		const issues = result.error.issues.map((issue) => ({
			path: issue.path,
			message: issue.message
		}));
		throw new PptError("PPT_ART_DIRECTION_INVALID", `PPT art direction validation failed: ${describeIssues(issues)}`, { details: { issues: issues.map((issue) => ({
			path: issue.path.join("."),
			message: issue.message
		})) } });
	}
	if (expectedPages !== void 0 && result.data.slides.length !== expectedPages) {
		const issues = [{
			path: ["slides"],
			message: `expected ${expectedPages} pages, received ${result.data.slides.length}`
		}];
		throw new PptError("PPT_ART_DIRECTION_INVALID", `PPT art direction page count does not match outline: ${describeIssues(issues)}`, { details: { issues: issues.map((issue) => ({
			path: issue.path.join("."),
			message: issue.message
		})) } });
	}
	return result.data;
}
function artDirectionFindings(plan) {
	const findings = [];
	const grouped = plan.slides.filter((slide) => slide.frame_policy === "grouped");
	if (grouped.length > plan.rhythm.max_grouped_frame_slides) findings.push({
		code: "ART_GROUPED_FRAMES_OVER_BUDGET",
		severity: "warning",
		message: `${grouped.length} grouped-frame slides exceed the planned maximum of ${plan.rhythm.max_grouped_frame_slides}`,
		page: grouped[plan.rhythm.max_grouped_frame_slides]?.page
	});
	let run = 1;
	for (let index = 1; index < plan.slides.length; index += 1) {
		const current = plan.slides[index];
		const previous = plan.slides[index - 1];
		run = current.composition === previous.composition ? run + 1 : 1;
		if (run > plan.rhythm.max_same_composition_run && !current.allow_intentional_repeat) findings.push({
			code: "ART_COMPOSITION_REPEATED",
			severity: "warning",
			message: `composition ${current.composition} repeats beyond the planned run length`,
			page: current.page
		});
	}
	if (plan.slides.length >= 6 && new Set(plan.slides.map((slide) => slide.composition)).size < 3) findings.push({
		code: "ART_COMPOSITION_VARIETY_LOW",
		severity: "warning",
		message: "decks with six or more slides should use at least three composition families"
	});
	return findings;
}
function artDirectionReviewChecklist(plan) {
	const checklist = [`Confirm the deck expresses the art direction concept “${plan.concept}” and intended audience effect “${plan.audience_effect}”.`, "Compare adjacent slides for deliberate rhythm rather than accidental repetition of silhouette, density, background, or card structure."];
	for (const slide of plan.slides) {
		const anchor = slide.visual_anchor.kind === "none" ? "no visual anchor" : `${slide.visual_anchor.kind} visual anchor`;
		checklist.push(`Page ${slide.page}: verify ${slide.composition}, ${slide.density} density, ${slide.background_role} background, ${anchor}, and ${slide.frame_policy} frame policy deliver “${slide.takeaway}”.`);
	}
	return checklist.slice(0, 30);
}
//#endregion
//#region src/design-rules.ts
/** Model-review items for the laws no measurement can settle. */
const DESIGN_REVIEW_PROBES = [
	"Rank each page: one element should be visibly primary; secondary and tertiary content must be de-emphasised by size, weight or colour rather than competing for attention.",
	"Check group spacing: the space around a content group must exceed the space inside it, and the space between a heading and its body must be smaller than the space that separates it from the next group.",
	"Check colour-only signalling: status, increase/decrease, sequence and category must also be carried by text, icon, position or shape, never by colour alone."
];
/**
* Decorative ghost layers are allowed to be illegible on purpose. Two forms are
* excluded from every rule: element opacity below 0.2, and the themes' poster
* device of a very large near-field text (a 200px numeral at 4–10% ink) that is
* rendered as a pale opaque colour rather than lowered opacity.
*/
const GHOST_OPACITY = .2;
const GHOST_MIN_FONT_PX = 48;
const GHOST_MAX_CONTRAST = 1.5;
const MAX_TEXT_COLORS = 3;
const MAX_TYPE_SIZES = 6;
const MAX_FONT_FAMILIES = 2;
const MIN_BODY_WEIGHT = 400;
const MIN_BODY_LINE_HEIGHT = 1.3;
const MAX_LATIN_MEASURE = 90;
const MAX_CJK_MEASURE = 50;
const MIN_LABEL_TRACKING_EM = .02;
/** Saturation at or below this reads as grey to the eye. */
const GREY_SATURATION = .2;
/**
* A mid-tone grey is the anti-pattern; near-white and near-black are not. White
* text on a dark coloured field is legitimate, and the book's own complaint is
* about mid-grey de-emphasis (§2.3) and white-at-reduced-opacity (§2.3.a), whose
* composite keeps the field's hue rather than becoming grey.
*/
const GREY_MIN_LIGHTNESS = .25;
const GREY_MAX_LIGHTNESS = .88;
/** Saturation at or above this reads as a coloured field. */
const COLOURED_FIELD_SATURATION = .25;
/**
* A coloured field is a mid-tone panel. HSL saturation explodes near white
* (#FFFDFC is 100% saturated, 99% light) and near black, so paper tints and
* near-black grounds must not be read as coloured panels — grey text on tinted
* paper is just grey text on a light page.
*/
const COLOURED_FIELD_MIN_LIGHTNESS = .15;
const COLOURED_FIELD_MAX_LIGHTNESS = .85;
/** Role-less text at or below this size is body copy; the documented display tiers start at 32px. */
const ROLELESS_BODY_MAX_PX = 26;
/** WCAG "large text" thresholds, in CSS px. */
const LARGE_TEXT_PX = 24;
const LARGE_BOLD_TEXT_PX = 18.66;
const CJK = /[\u3400-\u9FFF\uF900-\uFAFF\u3040-\u30FF\uAC00-\uD7AF]/gu;
function channel(value) {
	const normalized = Math.max(0, Math.min(255, value)) / 255;
	return normalized <= .03928 ? normalized / 12.92 : ((normalized + .055) / 1.055) ** 2.4;
}
/** WCAG 2.1 relative luminance of a composited colour. */
function relativeLuminanceRgb(color) {
	return .2126 * channel(color.r) + .7152 * channel(color.g) + .0722 * channel(color.b);
}
/** WCAG 2.1 contrast ratio between two composited colours, from 1 to 21. */
function contrastRatioRgb(a, b) {
	const first = relativeLuminanceRgb(a);
	const second = relativeLuminanceRgb(b);
	return (Math.max(first, second) + .05) / (Math.min(first, second) + .05);
}
/** HSL of a colour, with saturation and lightness in 0..1. */
function rgbToHsl(color) {
	const r = Math.max(0, Math.min(255, color.r)) / 255;
	const g = Math.max(0, Math.min(255, color.g)) / 255;
	const b = Math.max(0, Math.min(255, color.b)) / 255;
	const maximum = Math.max(r, g, b);
	const minimum = Math.min(r, g, b);
	const lightness = (maximum + minimum) / 2;
	if (maximum === minimum) return {
		h: 0,
		s: 0,
		l: lightness
	};
	const delta = maximum - minimum;
	const saturation = lightness > .5 ? delta / (2 - maximum - minimum) : delta / (maximum + minimum);
	let hue;
	if (maximum === r) hue = (g - b) / delta + (g < b ? 6 : 0);
	else if (maximum === g) hue = (b - r) / delta + 2;
	else hue = (r - g) / delta + 4;
	return {
		h: hue * 60,
		s: saturation,
		l: lightness
	};
}
function hex$1(color) {
	return `#${[
		color.r,
		color.g,
		color.b
	].map((value) => Math.round(value).toString(16).padStart(2, "0")).join("").toUpperCase()}`;
}
function characters(value) {
	return [...value].length;
}
function cjkShare(value) {
	const total = characters(value);
	if (total === 0) return 0;
	return (value.match(CJK)?.length ?? 0) / total;
}
/** Body copy: prose that has to be read line after line, not a label or a headline. */
function isBodyCopy(sample) {
	if (sample.rotated) return false;
	if (sample.role === "body" || sample.role === "supporting") return true;
	if (sample.role !== void 0) return false;
	return sample.fontSize <= ROLELESS_BODY_MAX_PX;
}
/** Decorative text: excluded from every rule because it is illegible on purpose. */
function isDecorative(sample) {
	if (sample.opacity < GHOST_OPACITY) return true;
	if (sample.background === void 0 || sample.fontSize < GHOST_MIN_FONT_PX) return false;
	return contrastRatioRgb(sample.color, sample.background) < GHOST_MAX_CONTRAST;
}
/** Uppercase via `text-transform` or typed capitals; CJK and digits alone are not labels. */
function isUppercaseText(sample) {
	if (sample.textTransform === "uppercase") return true;
	const letters = sample.text.replace(/[^A-Za-z]/gu, "");
	return letters.length > 1 && letters === letters.toUpperCase();
}
function designRuleFindings(pages) {
	const findings = [];
	for (const page of pages) {
		if (page.texts.length === 0) continue;
		const readable = page.texts.filter((sample) => sample.text.trim().length > 0 && !isDecorative(sample));
		const lowContrast = readable.flatMap((sample) => {
			const background = sample.background;
			if (background === void 0) return [];
			const ratio = contrastRatioRgb(sample.color, background);
			const large = sample.fontSize >= LARGE_TEXT_PX || sample.fontSize >= LARGE_BOLD_TEXT_PX && sample.fontWeight >= 700;
			const minimum = large ? 3 : 4.5;
			const rounded = Math.round(ratio * 100) / 100;
			if (rounded >= minimum) return [];
			return [{
				page: page.page,
				message: `${sample.id} contrast ${rounded.toFixed(2)}:1 is below ${minimum}:1 for ${large ? "large" : "normal"} text (${hex$1(sample.color)} on ${hex$1(background)})`,
				label: sample.id
			}];
		});
		if (lowContrast.length > 0) findings.push({
			code: "RUI_CONTRAST_LOW",
			severity: "warning",
			page: page.page,
			message: `${lowContrast.length} text element${lowContrast.length === 1 ? "" : "s"} fail WCAG AA: ${lowContrast.map((item) => item.message).join("; ")}`
		});
		const greyOnColour = readable.flatMap((sample) => {
			const background = sample.background;
			if (background === void 0) return [];
			const foreground = rgbToHsl(sample.color);
			const field = rgbToHsl(background);
			if (foreground.s > GREY_SATURATION || field.s < COLOURED_FIELD_SATURATION) return [];
			if (field.l < COLOURED_FIELD_MIN_LIGHTNESS || field.l > COLOURED_FIELD_MAX_LIGHTNESS) return [];
			if (foreground.l < GREY_MIN_LIGHTNESS || foreground.l > GREY_MAX_LIGHTNESS) return [];
			return [{
				page: page.page,
				message: `${sample.id} is grey text on a coloured field (text ${(foreground.s * 100).toFixed(0)}% saturation, field ${(field.s * 100).toFixed(0)}%); pick a colour at the field hue instead`,
				label: sample.id
			}];
		});
		if (greyOnColour.length > 0) findings.push({
			code: "RUI_GREY_ON_COLOR",
			severity: "warning",
			page: page.page,
			message: `${greyOnColour.length} grey-on-colour element${greyOnColour.length === 1 ? "" : "s"}: ${greyOnColour.map((item) => item.message).join("; ")}`
		});
		const colors = [...new Set(readable.map((sample) => hex$1(sample.color)))];
		if (colors.length > MAX_TEXT_COLORS) findings.push({
			code: "RUI_TEXT_COLOR_EXCESS",
			severity: "warning",
			page: page.page,
			message: `${colors.length} text colours on one page (${colors.join(", ")}); pick three and de-emphasise with weight instead`
		});
		const wideMeasure = readable.filter((sample) => sample.lines >= 2 && isBodyCopy(sample)).flatMap((sample) => {
			const perLine = characters(sample.text) / sample.lines;
			const maximum = cjkShare(sample.text) >= .3 ? MAX_CJK_MEASURE : MAX_LATIN_MEASURE;
			if (perLine <= maximum) return [];
			return [{
				page: page.page,
				message: `${sample.id} runs about ${perLine.toFixed(0)} characters per line over ${sample.lines} lines, above the ${maximum}-character measure for its script`,
				label: sample.id
			}];
		});
		if (wideMeasure.length > 0) findings.push({
			code: "RUI_MEASURE_TOO_WIDE",
			severity: "warning",
			page: page.page,
			message: `${wideMeasure.length} body block${wideMeasure.length === 1 ? "" : "s"} exceed the reading measure: ${wideMeasure.map((item) => item.message).join("; ")}`
		});
		const tightLeading = readable.filter((sample) => sample.lines >= 2 && isBodyCopy(sample) && sample.lineHeightPx !== void 0).flatMap((sample) => {
			const ratio = sample.lineHeightPx / sample.fontSize;
			if (ratio >= MIN_BODY_LINE_HEIGHT) return [];
			return [{
				page: page.page,
				message: `${sample.id} sets line-height to ${ratio.toFixed(2)}× its ${sample.fontSize}px type`,
				label: sample.id
			}];
		});
		if (tightLeading.length > 0) findings.push({
			code: "RUI_LINE_HEIGHT_TIGHT",
			severity: "warning",
			page: page.page,
			message: `${tightLeading.length} body block${tightLeading.length === 1 ? "" : "s"} below the 1.3× line-height floor: ${tightLeading.map((item) => item.message).join("; ")}`
		});
		const lightWeight = readable.filter((sample) => sample.fontSize <= 26 && sample.fontWeight < MIN_BODY_WEIGHT);
		if (lightWeight.length > 0) findings.push({
			code: "RUI_WEIGHT_TOO_LIGHT",
			severity: "warning",
			page: page.page,
			message: `${lightWeight.length} text element${lightWeight.length === 1 ? "" : "s"} below weight ${MIN_BODY_WEIGHT}: ${lightWeight.map((sample) => `${sample.id} uses ${sample.fontWeight}`).join("; ")}`
		});
		const sizes = [...new Set(readable.map((sample) => Math.round(sample.fontSize * 10) / 10))].sort((a, b) => a - b);
		if (sizes.length > MAX_TYPE_SIZES) findings.push({
			code: "RUI_TYPE_SIZE_SCATTER",
			severity: "warning",
			page: page.page,
			message: `${sizes.length} distinct font sizes on one page (${sizes.join("/")}px); draw every size from one type scale of at most ${MAX_TYPE_SIZES} steps`
		});
		const families = [...new Set(readable.map((sample) => sample.fontFamily).filter((family) => family.length > 0))];
		if (families.length > MAX_FONT_FAMILIES) findings.push({
			code: "RUI_FONT_FAMILY_EXCESS",
			severity: "warning",
			page: page.page,
			message: `${families.length} font families on one page (${families.join(", ")}); two is the ceiling`
		});
		const untrackedCaps = readable.filter((sample) => isUppercaseText(sample) && sample.fontSize <= 20 && sample.letterSpacingPx < sample.fontSize * MIN_LABEL_TRACKING_EM);
		if (untrackedCaps.length > 0) findings.push({
			code: "RUI_LABEL_TRACKING_MISSING",
			severity: "warning",
			page: page.page,
			message: `${untrackedCaps.length} uppercase label${untrackedCaps.length === 1 ? "" : "s"} at or below 20px lack letter-spacing: ${untrackedCaps.map((sample) => `${sample.id} (${sample.letterSpacingPx.toFixed(1)}px)`).join("; ")}; all-caps needs at least ${MIN_LABEL_TRACKING_EM}em`
		});
	}
	return findings;
}
//#endregion
//#region src/ir.ts
const SLIDE_WIDTH_IN = 13.333333;
const SLIDE_HEIGHT_IN = 7.5;
function roundFixed(value, digits = 6) {
	const factor = 10 ** digits;
	return Math.round((value + Number.EPSILON) * factor) / factor;
}
function pxToInches(value) {
	return roundFixed(value / 96);
}
function pxToPoints(value) {
	return roundFixed(value * .75, 2);
}
const DEFAULTS = {
	step: 6,
	scaleX: 52,
	scaleY: 48,
	octaves: 3,
	levels: 10,
	epsilon: 1.2,
	minLength: 14,
	maxLines: 200
};
function mulberry32(seed) {
	let state = seed >>> 0;
	return () => {
		state = state + 1831565813 >>> 0;
		let value = state;
		value = Math.imul(value ^ value >>> 15, value | 1);
		value ^= value + Math.imul(value ^ value >>> 7, value | 61);
		return ((value ^ value >>> 14) >>> 0) / 4294967296;
	};
}
function permutation(seed) {
	const random = mulberry32(seed);
	const order = [...Array(256).keys()];
	for (let index = 255; index > 0; index -= 1) {
		const swap = Math.floor(random() * (index + 1));
		const held = order[index];
		order[index] = order[swap];
		order[swap] = held;
	}
	const table = /* @__PURE__ */ new Uint8Array(512);
	for (let index = 0; index < 512; index += 1) table[index] = order[index & 255];
	return table;
}
const fade = (value) => value * value * value * (value * (value * 6 - 15) + 10);
const lerp = (from, to, ratio) => from + (to - from) * ratio;
function gradient(hash, x, y) {
	switch (hash & 7) {
		case 0: return x + y;
		case 1: return -x + y;
		case 2: return x - y;
		case 3: return -x - y;
		case 4: return x;
		case 5: return -x;
		case 6: return y;
		default: return -y;
	}
}
/** Improved Perlin noise, range roughly −1..1. */
function perlin2(table, x, y) {
	const cellX = Math.floor(x) & 255;
	const cellY = Math.floor(y) & 255;
	const localX = x - Math.floor(x);
	const localY = y - Math.floor(y);
	const smoothX = fade(localX);
	const smoothY = fade(localY);
	const topLeft = table[table[cellX] + cellY];
	const topRight = table[table[cellX + 1] + cellY];
	const bottomLeft = table[table[cellX] + cellY + 1];
	const bottomRight = table[table[cellX + 1] + cellY + 1];
	const upper = lerp(gradient(topLeft, localX, localY), gradient(topRight, localX - 1, localY), smoothX);
	const lower = lerp(gradient(bottomLeft, localX, localY - 1), gradient(bottomRight, localX - 1, localY - 1), smoothX);
	return lerp(upper, lower, smoothY);
}
/** Fractal Brownian motion: three octaves is enough terrain without gridding. */
function fbm(table, x, y, octaves) {
	let amplitude = 1;
	let frequency = 1;
	let sum = 0;
	let norm = 0;
	for (let octave = 0; octave < octaves; octave += 1) {
		sum += amplitude * perlin2(table, x * frequency, y * frequency);
		norm += amplitude;
		amplitude *= .5;
		frequency *= 2;
	}
	return sum / norm;
}
/**
* One iso-level through the sampled grid. Cases 5 and 10 are the ambiguous
* saddles: the cell average decides which pair of corners is connected, which
* keeps neighbouring cells consistent instead of leaving crossing segments.
*/
function contourSegments(field, columns, rows, width, height, level) {
	const segments = [];
	const cellX = width / (columns - 1);
	const cellY = height / (rows - 1);
	const at = (column, row) => field[row * columns + column];
	for (let row = 0; row < rows - 1; row += 1) for (let column = 0; column < columns - 1; column += 1) {
		const topLeft = at(column, row);
		const topRight = at(column + 1, row);
		const bottomRight = at(column + 1, row + 1);
		const bottomLeft = at(column, row + 1);
		const index = (topLeft > level ? 8 : 0) | (topRight > level ? 4 : 0) | (bottomRight > level ? 2 : 0) | (bottomLeft > level ? 1 : 0);
		if (index === 0 || index === 15) continue;
		const originX = column * cellX;
		const originY = row * cellY;
		const top = () => ({
			x: originX + cellX * (level - topLeft) / (topRight - topLeft),
			y: originY
		});
		const right = () => ({
			x: originX + cellX,
			y: originY + cellY * (level - topRight) / (bottomRight - topRight)
		});
		const bottom = () => ({
			x: originX + cellX * (level - bottomLeft) / (bottomRight - bottomLeft),
			y: originY + cellY
		});
		const left = () => ({
			x: originX,
			y: originY + cellY * (level - topLeft) / (bottomLeft - topLeft)
		});
		const push = (a, b) => {
			segments.push({
				a,
				b
			});
		};
		switch (index) {
			case 1:
				push(left(), bottom());
				break;
			case 2:
				push(bottom(), right());
				break;
			case 3:
				push(left(), right());
				break;
			case 4:
				push(top(), right());
				break;
			case 5:
				if ((topLeft + topRight + bottomRight + bottomLeft) / 4 > level) {
					push(left(), top());
					push(bottom(), right());
				} else {
					push(left(), bottom());
					push(top(), right());
				}
				break;
			case 6:
				push(top(), bottom());
				break;
			case 7:
				push(left(), top());
				break;
			case 8:
				push(left(), top());
				break;
			case 9:
				push(top(), bottom());
				break;
			case 10:
				if ((topLeft + topRight + bottomRight + bottomLeft) / 4 > level) {
					push(left(), bottom());
					push(top(), right());
				} else {
					push(left(), top());
					push(bottom(), right());
				}
				break;
			case 11:
				push(top(), right());
				break;
			case 12:
				push(left(), right());
				break;
			case 13:
				push(bottom(), right());
				break;
			case 14: push(left(), bottom());
		}
	}
	return segments;
}
/** Two segments meet when their endpoints quantise to the same half pixel. */
function endpointKey(point) {
	return `${Math.round(point.x * 2)},${Math.round(point.y * 2)}`;
}
/**
* Stitch segments into polylines. Without this every cell edge becomes its own
* `M…L…` pair and the SVG grows by an order of magnitude; a stitched line also
* draws as one continuous hairline in PowerPoint.
*/
function chainSegments(segments) {
	const byEndpoint = /* @__PURE__ */ new Map();
	for (const segment of segments) for (const end of ["a", "b"]) {
		const key = endpointKey(segment[end]);
		const bucket = byEndpoint.get(key);
		if (bucket === void 0) byEndpoint.set(key, [segment]);
		else bucket.push(segment);
	}
	const used = /* @__PURE__ */ new Set();
	const lines = [];
	for (const first of segments) {
		if (used.has(first)) continue;
		used.add(first);
		const points = [first.a, first.b];
		let length = Math.hypot(first.b.x - first.a.x, first.b.y - first.a.y);
		for (const direction of ["forward", "backward"]) for (;;) {
			const end = direction === "forward" ? points[points.length - 1] : points[0];
			const next = (byEndpoint.get(endpointKey(end)) ?? []).find((candidate) => !used.has(candidate));
			if (next === void 0) break;
			used.add(next);
			const other = endpointKey(next.a) === endpointKey(end) ? next.b : next.a;
			length += Math.hypot(other.x - end.x, other.y - end.y);
			if (direction === "forward") points.push(other);
			else points.unshift(other);
		}
		lines.push({
			points,
			length
		});
	}
	return lines;
}
/** Douglas–Peucker; keeps the shape and drops the per-cell staircase points. */
function simplifyPolyline(points, epsilon) {
	if (points.length <= 2) return [...points];
	const squaredDistance = (left, right) => (left.x - right.x) ** 2 + (left.y - right.y) ** 2;
	const squaredSegmentDistance = (point, start, end) => {
		let x = start.x;
		let y = start.y;
		const dx = end.x - x;
		const dy = end.y - y;
		if (dx !== 0 || dy !== 0) {
			const ratio = ((point.x - x) * dx + (point.y - y) * dy) / (dx * dx + dy * dy);
			if (ratio > 1) {
				x = end.x;
				y = end.y;
			} else if (ratio > 0) {
				x += dx * ratio;
				y += dy * ratio;
			}
		}
		return squaredDistance(point, {
			x,
			y
		});
	};
	const reduce = (slice) => {
		let worst = 0;
		let pivot = 0;
		for (let index = 1; index < slice.length - 1; index += 1) {
			const distance = squaredSegmentDistance(slice[index], slice[0], slice[slice.length - 1]);
			if (distance > worst) {
				worst = distance;
				pivot = index;
			}
		}
		if (worst <= epsilon * epsilon) return [slice[0], slice[slice.length - 1]];
		const head = reduce(slice.slice(0, pivot + 1));
		const tail = reduce(slice.slice(pivot));
		return head.slice(0, -1).concat(tail);
	};
	return reduce(points);
}
/**
* Sample the field, extract every level, stitch and simplify. Lines are ordered
* by level so the caller can style index contours; within a level the order is
* the deterministic scan order.
*/
function terrainLines(options) {
	const step = options.step ?? DEFAULTS.step;
	const octaves = options.octaves ?? DEFAULTS.octaves;
	const levels = options.levels ?? DEFAULTS.levels;
	const epsilon = options.epsilon ?? DEFAULTS.epsilon;
	const minLength = options.minLength ?? DEFAULTS.minLength;
	const maxLines = options.maxLines ?? DEFAULTS.maxLines;
	const scaleX = options.scaleX ?? DEFAULTS.scaleX;
	const scaleY = options.scaleY ?? DEFAULTS.scaleY;
	const width = options.width;
	const height = options.height;
	if (width <= 0 || height <= 0) throw new Error(`terrain needs a positive canvas, got ${width}x${height}`);
	if (!Number.isFinite(step) || step <= 0) throw new Error(`terrain step must be positive, got ${step}`);
	if (levels < 1) throw new Error(`terrain needs at least one level, got ${levels}`);
	const columns = Math.max(2, Math.round(width / step) + 1);
	const rows = Math.max(2, Math.round(height / step) + 1);
	const table = permutation(options.seed ?? 7368820);
	const field = new Float32Array(columns * rows);
	let min = Number.POSITIVE_INFINITY;
	let max = Number.NEGATIVE_INFINITY;
	for (let row = 0; row < rows; row += 1) for (let column = 0; column < columns; column += 1) {
		const value = fbm(table, column / scaleX, row / scaleY, octaves);
		field[row * columns + column] = value;
		if (value < min) min = value;
		if (value > max) max = value;
	}
	const lines = [];
	for (let level = 0; level < levels; level += 1) {
		const iso = min + (max - min) * ((level + .5) / levels);
		for (const line of chainSegments(contourSegments(field, columns, rows, width, height, iso))) {
			if (line.length < minLength) continue;
			const points = simplifyPolyline(line.points, epsilon);
			if (points.length < 2) continue;
			lines.push({
				level,
				points,
				length: line.length
			});
		}
	}
	if (lines.length <= maxLines) return lines;
	return [...lines].sort((left, right) => right.length - left.length).slice(0, maxLines).sort((left, right) => left.level - right.level);
}
//#endregion
//#region src/motifs.ts
/**
* Generative decoration motifs. A theme may name two or three of these; the
* catalogue renders them into ready-to-paste SVG with the theme's own ink and
* accent colours. The patterns are deterministic geometry (no random assets, no
* external files), which is the same generation principle the reference pattern
* tools use: one seed recipe, many scales, the palette supplied by the deck.
*
* Every builder returns SVG primitives only — circle, line, rect, path, polygon.
* Filters, masks, patterns, foreignObject and script are deliberately absent:
* the HTML whitelist rejects them and PowerPoint cannot round-trip them.
*/
function hex(value) {
	return value.toUpperCase();
}
/** Deterministic pseudo-random in 0..1; same seed always gives the same pattern. */
function noise(seed) {
	const value = Math.sin(seed * 12.9898 + 78.233) * 43758.5453;
	return value - Math.floor(value);
}
function round(value, digits = 2) {
	const factor = 10 ** digits;
	return Math.round(value * factor) / factor;
}
function document(width, height, body) {
	return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">${body}</svg>`;
}
function concentric(palette) {
	const parts = [];
	for (let index = 0; index < 16; index += 1) {
		const radius = 24 + index * 13;
		const accent = index === 11;
		parts.push(`<circle cx="240" cy="240" r="${radius}" fill="none" stroke="${accent ? hex(palette.accent) : hex(palette.ink)}" stroke-width="${accent ? 2 : 1}" stroke-opacity="${accent ? .5 : round(.08 + index * .012, 3)}"/>`);
	}
	parts.push(`<circle cx="240" cy="240" r="3" fill="${hex(palette.accent)}" fill-opacity="0.6"/>`);
	return document(480, 480, parts.join(""));
}
function halftone(palette) {
	const parts = [];
	const columns = 24;
	const rows = 14;
	const cell = 24;
	const maxDistance = Math.hypot(576, 336);
	for (let row = 0; row < rows; row += 1) for (let column = 0; column < columns; column += 1) {
		const x = 12 + column * cell;
		const y = 12 + row * cell;
		const radius = round(1 + 4.2 * (1 - Math.hypot(x, y) / maxDistance), 2);
		const accent = noise(row * 31 + column) > .86;
		parts.push(`<circle cx="${x}" cy="${y}" r="${radius}" fill="${accent ? hex(palette.accent) : hex(palette.ink)}" fill-opacity="${accent ? .42 : .2}"/>`);
	}
	return document(576, 336, parts.join(""));
}
function hudLines(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const parts = [];
	[
		30,
		66,
		102,
		138,
		174,
		210
	].forEach((y, index) => {
		const inset = 24 + index * 18;
		parts.push(`<line x1="${inset}" y1="${y}" x2="${900 - inset}" y2="${y}" stroke="${ink}" stroke-width="1" stroke-opacity="0.18"/>`);
		for (let x = inset + 24; x < 900 - inset - 12; x += 72) {
			const height = index === 2 ? 10 : 5;
			parts.push(`<line x1="${x}" y1="${y - height}" x2="${x}" y2="${y + height}" stroke="${ink}" stroke-width="1" stroke-opacity="0.3"/>`);
		}
	});
	parts.push(`<line x1="24" y1="120" x2="72" y2="120" stroke="${accent}" stroke-width="2" stroke-opacity="0.72"/>`);
	parts.push(`<circle cx="876" cy="120" r="5" fill="none" stroke="${accent}" stroke-width="1.5" stroke-opacity="0.6"/>`);
	parts.push(`<line x1="876" y1="104" x2="876" y2="136" stroke="${accent}" stroke-width="1" stroke-opacity="0.5"/>`);
	parts.push(`<line x1="860" y1="120" x2="892" y2="120" stroke="${accent}" stroke-width="1" stroke-opacity="0.5"/>`);
	return document(900, 240, parts.join(""));
}
function tickCircle(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const parts = [`<circle cx="220" cy="220" r="180" fill="none" stroke="${ink}" stroke-width="1" stroke-opacity="0.22"/>`];
	for (let index = 0; index < 72; index += 1) {
		const angle = index / 72 * Math.PI * 2;
		const major = index % 6 === 0;
		const inner = 180 - (major ? 18 : 9);
		const x1 = 220 + Math.cos(angle) * inner;
		const y1 = 220 + Math.sin(angle) * inner;
		const x2 = 220 + Math.cos(angle) * 180;
		const y2 = 220 + Math.sin(angle) * 180;
		parts.push(`<line x1="${round(x1)}" y1="${round(y1)}" x2="${round(x2)}" y2="${round(y2)}" stroke="${major ? accent : ink}" stroke-width="${major ? 1.5 : 1}" stroke-opacity="${major ? .55 : .22}"/>`);
	}
	parts.push(`<circle cx="220" cy="220" r="126" fill="none" stroke="${ink}" stroke-width="1" stroke-opacity="0.12"/>`);
	parts.push(`<line x1="220" y1="40" x2="220" y2="400" stroke="${ink}" stroke-width="1" stroke-opacity="0.12"/>`);
	parts.push(`<line x1="40" y1="220" x2="400" y2="220" stroke="${ink}" stroke-width="1" stroke-opacity="0.12"/>`);
	return document(440, 440, parts.join(""));
}
/**
* Code 39, the one ornament in this catalogue that is also a real symbology:
* nine elements per character (five bars, four spaces), exactly three of them
* wide, framed by the start/stop character `*`. The table below is the public
* standard, so the motif needs no barcode font installed and no rasteriser: the
* bars are drawn on an integer module grid. Typesetting a barcode font instead
* lands the narrow bars on fractional pixels (at 44 px the narrow module is
* 2.92 px), and the wide/narrow rhythm stops being exact.
*/
const CODE39_PATTERNS = Object.freeze({
	"0": "000110100",
	"1": "100100001",
	"2": "001100001",
	"3": "101100000",
	"4": "000110001",
	"5": "100110000",
	"6": "001110000",
	"7": "000100101",
	"8": "100100100",
	"9": "001100100",
	A: "100001001",
	B: "001001001",
	C: "101001000",
	D: "000011001",
	E: "100011000",
	F: "001011000",
	G: "000001101",
	H: "100001100",
	I: "001001100",
	J: "000011100",
	K: "100000011",
	L: "001000011",
	M: "101000010",
	N: "000010011",
	O: "100010010",
	P: "001010010",
	Q: "000000111",
	R: "100000110",
	S: "001000110",
	T: "000010110",
	U: "110000001",
	V: "011000001",
	W: "111000000",
	X: "010010001",
	Y: "110010000",
	Z: "011010000",
	"-": "010000101",
	".": "110000100",
	" ": "011000100",
	"$": "010101000",
	"/": "010100010",
	"+": "010001010",
	"%": "000101010",
	"*": "010010100"
});
/** Decorative payload; Code 39 is uppercase, digits, space and `- . $ / + %`. */
const BARCODE_PAYLOAD = "DSH 2026";
/** Narrow module in canvas px; three keeps the ten-character payload inside 520 px. */
const BARCODE_MODULE = 3;
/** Code 39 wants ten narrow modules of quiet zone on both sides. */
const BARCODE_QUIET_MODULES = 10;
const BARCODE_BAR_HEIGHT = 110;
const BARCODE_WIDTH = 520;
const BARCODE_HEIGHT = 180;
/** Wide:narrow ratio. The spec allows 2.0–3.0; 2.25 matches common barcode fonts. */
const BARCODE_RATIO = 2.25;
/**
* Encode a payload into bar rectangles on an integer module grid. Bars only:
* the spaces between them are the gaps, so the geometry can be rasterised or
* drawn as SVG without changing the pattern.
*/
function code39Bars(payload, options) {
	if (!Number.isInteger(options.module) || options.module <= 0) throw new Error(`Code 39 needs a positive integer module, got ${options.module}`);
	const module = options.module;
	const quietModules = options.quietModules ?? BARCODE_QUIET_MODULES;
	const wide = Math.max(module + 1, Math.round(module * BARCODE_RATIO));
	const characters = `*${payload}*`;
	const bars = [];
	let x = quietModules * module;
	for (const [index, character] of [...characters].entries()) {
		const pattern = CODE39_PATTERNS[character.toUpperCase()];
		if (pattern === void 0) throw new Error(`Code 39 cannot encode ${JSON.stringify(character)}`);
		for (const [element, bit] of [...pattern].entries()) {
			const width = bit === "1" ? wide : module;
			if (element % 2 === 0) bars.push({
				x,
				width
			});
			x += width;
		}
		if (index < characters.length - 1) x += module;
	}
	return {
		bars,
		width: x + quietModules * module
	};
}
function barcode(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const { bars, width } = code39Bars(BARCODE_PAYLOAD, { module: BARCODE_MODULE });
	const originX = Math.round((BARCODE_WIDTH - width) / 2);
	const top = Math.round(35) - 8;
	const parts = bars.map((bar) => `<rect x="${originX + bar.x}" y="${top}" width="${bar.width}" height="${BARCODE_BAR_HEIGHT}" fill="${ink}"/>`);
	const baseline = 145;
	parts.push(`<line x1="${originX + 30}" y1="${baseline}" x2="${originX + width - 30}" y2="${baseline}" stroke="${accent}" stroke-width="2" stroke-opacity="0.55"/>`);
	return document(BARCODE_WIDTH, BARCODE_HEIGHT, parts.join(""));
}
function waves(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const parts = [];
	for (let line = 0; line < 9; line += 1) {
		const baseline = 40 + line * 20;
		const amplitude = 8 + line * 2.4;
		const phase = line * .55;
		const points = [];
		for (let x = 0; x <= 1280; x += 16) {
			const y = baseline + Math.sin(x / 92 + phase) * amplitude;
			points.push(`${x === 0 ? "M" : "L"}${x} ${round(y)}`);
		}
		parts.push(`<path d="${points.join(" ")}" fill="none" stroke="${line === 6 ? accent : ink}" stroke-width="${line === 6 ? 1.6 : 1}" stroke-opacity="${line === 6 ? .5 : round(.08 + line * .008, 3)}"/>`);
	}
	return document(1280, 240, parts.join(""));
}
function repeatLines(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const parts = [];
	for (let x = 12; x < 640; x += 12) {
		const accentLine = x === 276 || x === 372;
		parts.push(`<line x1="${x}" y1="0" x2="${x}" y2="360" stroke="${accentLine ? accent : ink}" stroke-width="1" stroke-opacity="${accentLine ? .45 : .11}"/>`);
	}
	parts.push(`<line x1="0" y1="120" x2="640" y2="120" stroke="${ink}" stroke-width="1" stroke-opacity="0.16"/>`);
	parts.push(`<line x1="0" y1="240" x2="640" y2="240" stroke="${ink}" stroke-width="1" stroke-opacity="0.16"/>`);
	return document(640, 360, parts.join(""));
}
function dotMatrix(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const parts = [];
	for (let row = 0; row < 9; row += 1) for (let column = 0; column < 16; column += 1) {
		const accentDot = noise(row * 19 + column * 7) > .9;
		parts.push(`<circle cx="${20 + column * 40}" cy="${20 + row * 40}" r="${accentDot ? 3 : 2}" fill="${accentDot ? accent : ink}" fill-opacity="${accentDot ? .5 : .22}"/>`);
	}
	return document(640, 360, parts.join(""));
}
function polygonMesh(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const columns = 7;
	const rows = 5;
	const points = [];
	for (let row = 0; row < rows; row += 1) for (let column = 0; column < columns; column += 1) {
		const x = 30 + column * 96 + (noise(row * 13 + column) - .5) * 34;
		const y = 40 + row * 84 + (noise(row * 29 + column * 3) - .5) * 30;
		points.push([round(x), round(y)]);
	}
	const at = (row, column) => points[row * columns + column];
	const parts = [];
	for (let row = 0; row < 4; row += 1) for (let column = 0; column < 6; column += 1) {
		const a = at(row, column);
		const b = at(row, column + 1);
		const c = at(row + 1, column);
		const d = at(row + 1, column + 1);
		parts.push(`<path d="M${a[0]} ${a[1]} L${b[0]} ${b[1]} L${c[0]} ${c[1]} Z" fill="none" stroke="${ink}" stroke-width="1" stroke-opacity="0.2"/>`);
		parts.push(`<path d="M${b[0]} ${b[1]} L${d[0]} ${d[1]} L${c[0]} ${c[1]} Z" fill="none" stroke="${ink}" stroke-width="1" stroke-opacity="0.2"/>`);
	}
	for (const [index, point] of points.entries()) {
		const accentPoint = index % 11 === 4;
		parts.push(`<circle cx="${point[0]}" cy="${point[1]}" r="${accentPoint ? 2.6 : 1.4}" fill="${accentPoint ? accent : ink}" fill-opacity="${accentPoint ? .6 : .3}"/>`);
	}
	return document(640, 420, parts.join(""));
}
function contours(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const width = 760;
	const height = 380;
	return document(width, height, terrainLines({
		width,
		height
	}).map((line) => {
		const accentLine = line.level === 7;
		const indexLine = line.level % 5 === 0;
		const opacity = accentLine ? .34 : round(.045 + line.level * .007 + (indexLine ? .03 : 0), 3);
		return `<path d="${line.points.map((point, index) => `${index === 0 ? "M" : "L"}${Math.round(point.x)} ${Math.round(point.y)}`).join(" ")}" fill="none" stroke="${accentLine ? accent : ink}" stroke-width="${accentLine ? 1.4 : indexLine ? 1.1 : 1}" stroke-opacity="${opacity}"/>`;
	}).join(""));
}
function commonShapes(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	return document(520, 360, [
		`<circle cx="150" cy="130" r="92" fill="none" stroke="${ink}" stroke-width="1.2" stroke-opacity="0.24"/>`,
		`<circle cx="150" cy="130" r="54" fill="${accent}" fill-opacity="0.1"/>`,
		`<rect x="300" y="70" width="140" height="140" fill="none" stroke="${ink}" stroke-width="1.2" stroke-opacity="0.2"/>`,
		`<path d="M300 300 L440 300 L370 170 Z" fill="none" stroke="${accent}" stroke-width="1.4" stroke-opacity="0.4"/>`,
		`<path d="M60 300 Q150 210 240 300" fill="none" stroke="${ink}" stroke-width="1.2" stroke-opacity="0.2"/>`,
		`<line x1="300" y1="40" x2="470" y2="40" stroke="${ink}" stroke-width="1" stroke-opacity="0.2"/>`
	].join(""));
}
function nestedPolygons(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const parts = [];
	for (let layer = 0; layer < 9; layer += 1) {
		const sides = layer % 2 === 0 ? 3 : 4;
		const radius = 210 - layer * 22;
		const rotation = layer * 7 * Math.PI / 180;
		const points = [];
		for (let side = 0; side < sides; side += 1) {
			const angle = rotation + side / sides * Math.PI * 2;
			points.push(`${round(240 + Math.cos(angle) * radius)},${round(240 + Math.sin(angle) * radius)}`);
		}
		parts.push(`<polygon points="${points.join(" ")}" fill="none" stroke="${layer === 4 ? accent : ink}" stroke-width="${layer === 4 ? 1.6 : 1}" stroke-opacity="${layer === 4 ? .5 : round(.08 + layer * .014, 3)}"/>`);
	}
	return document(480, 480, parts.join(""));
}
function wireframeGlobe(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const parts = [`<circle cx="240" cy="240" r="196" fill="none" stroke="${ink}" stroke-width="1.2" stroke-opacity="0.24"/>`];
	for (let index = 1; index < 8; index += 1) {
		const rx = 196 * Math.sin(index / 8 * Math.PI);
		parts.push(`<ellipse cx="240" cy="240" rx="${round(rx)}" ry="196" fill="none" stroke="${index === 4 ? accent : ink}" stroke-width="1" stroke-opacity="${index === 4 ? .4 : .15}"/>`);
	}
	for (let index = 1; index < 6; index += 1) {
		const ry = 196 * Math.sin(index / 6 * Math.PI);
		parts.push(`<ellipse cx="240" cy="240" rx="196" ry="${round(ry)}" fill="none" stroke="${ink}" stroke-width="1" stroke-opacity="0.15"/>`);
	}
	return document(480, 480, parts.join(""));
}
function squareGrid(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const parts = [];
	for (let x = 0; x <= 640; x += 24) parts.push(`<line x1="${x}" y1="0" x2="${x}" y2="360" stroke="${ink}" stroke-width="1" stroke-opacity="0.08"/>`);
	for (let y = 0; y <= 360; y += 24) parts.push(`<line x1="0" y1="${y}" x2="640" y2="${y}" stroke="${ink}" stroke-width="1" stroke-opacity="0.08"/>`);
	parts.push(`<rect x="264" y="120" width="96" height="72" fill="${accent}" fill-opacity="0.12"/>`);
	parts.push(`<rect x="264" y="120" width="96" height="72" fill="none" stroke="${accent}" stroke-width="1.2" stroke-opacity="0.45"/>`);
	return document(640, 360, parts.join(""));
}
function radialRays(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const parts = [];
	for (let index = 0; index < 60; index += 1) {
		const angle = index / 60 * Math.PI * 2;
		const major = index % 5 === 0;
		const inner = major ? 52 : 64;
		const outer = major ? 236 : 196;
		const accentRay = index === 15;
		parts.push(`<line x1="${round(260 + Math.cos(angle) * inner)}" y1="${round(260 + Math.sin(angle) * inner)}" x2="${round(260 + Math.cos(angle) * outer)}" y2="${round(260 + Math.sin(angle) * outer)}" stroke="${accentRay ? accent : ink}" stroke-width="${major ? 1.4 : 1}" stroke-opacity="${accentRay ? .6 : major ? .26 : .12}"/>`);
	}
	parts.push(`<circle cx="260" cy="260" r="30" fill="none" stroke="${accent}" stroke-width="1.4" stroke-opacity="0.5"/>`);
	return document(520, 520, parts.join(""));
}
function checkerboard(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const cell = 40;
	const columns = 16;
	const rows = 9;
	const parts = [];
	for (let row = 0; row < rows; row += 1) for (let column = 0; column < columns; column += 1) {
		if ((row + column) % 2 !== 0) continue;
		const accentCell = (row * columns + column) % 29 === 12;
		parts.push(`<rect x="${column * cell}" y="${row * cell}" width="${cell}" height="${cell}" fill="${accentCell ? accent : ink}" fill-opacity="${accentCell ? .4 : .16}"/>`);
	}
	return document(640, 360, parts.join(""));
}
function hazardStripe(palette) {
	const ink = hex(palette.ink);
	const accent = hex(palette.accent);
	const width = 640;
	const height = 360;
	const pitch = 56;
	const stripe = 28;
	const parts = [];
	const first = -Math.ceil(height / pitch);
	const last = Math.ceil(width / pitch);
	for (let index = first; index <= last; index += 1) {
		const accentStripe = (index - first) % 5 === 2;
		const x = index * pitch;
		parts.push(`<line x1="${x}" y1="${height}" x2="${x + height}" y2="0" stroke="${accentStripe ? accent : ink}" stroke-width="${stripe}" stroke-opacity="${accentStripe ? .55 : .82}"/>`);
	}
	return document(width, height, parts.join(""));
}
const MOTIFS = [
	{
		id: "concentric-circles",
		name: "同心圆 / concentric circles",
		placement: "A 360–520px corner device; one accent ring, the rest hairlines.",
		description: "Nested rings with a single accent ring, like a technical target.",
		width: 480,
		height: 480,
		build: concentric
	},
	{
		id: "halftone-dots",
		name: "半调波点 / halftone dots",
		placement: "A 480–720px corner field behind cards; never behind body copy.",
		description: "Dot grid whose radius falls off from one corner, the print halftone recipe.",
		width: 576,
		height: 336,
		build: halftone
	},
	{
		id: "hud-lines",
		name: "HUD 线条 / HUD lines",
		placement: "A full-content-width horizontal strip, top or bottom edge.",
		description: "Instrument-panel ticks and crosshairs, drawn as hairlines.",
		width: 900,
		height: 240,
		build: hudLines
	},
	{
		id: "tick-circle",
		name: "刻度圆 / tick circle",
		placement: "A 240–420px corner dial; pair with a metric page.",
		description: "A graduated dial: 72 ticks, every sixth one accented.",
		width: 440,
		height: 440,
		build: tickCircle
	},
	{
		id: "barcode",
		name: "条形码 / barcode",
		placement: "A footer strip or a 160–220px side rail.",
		description: "A true Code 39 pattern (nine elements per character) on an integer module grid, with a quiet zone and one accent rule beneath it.",
		width: 520,
		height: 180,
		build: barcode
	},
	{
		id: "wave-texture",
		name: "波浪纹理 / wave texture",
		placement: "A full-width lower band, 220–260px tall.",
		description: "Nine offset sine lines; one accent line carries the motion.",
		width: 1280,
		height: 240,
		build: waves
	},
	{
		id: "repeat-lines",
		name: "重复线条 / repeating lines",
		placement: "An edge band, one third of the page wide.",
		description: "Even vertical hairlines with two accent rules marking a field.",
		width: 640,
		height: 360,
		build: repeatLines
	},
	{
		id: "dot-matrix",
		name: "点阵 / dot matrix",
		placement: "A 320–640px corner field; low contrast only.",
		description: "A 16×9 dot grid with a deterministic accent dot.",
		width: 640,
		height: 360,
		build: dotMatrix
	},
	{
		id: "polygon-mesh",
		name: "多边形网格 / polygon mesh",
		placement: "Right half or full-bleed at 0.1–0.2 opacity.",
		description: "Jittered triangulation with node dots, like a surface mesh.",
		width: 640,
		height: 420,
		build: polygonMesh
	},
	{
		id: "contour-lines",
		name: "等高线 / contour lines",
		placement: "A full-width deep background field behind a quote or metric; keep it below the text layer.",
		description: "Fractal Perlin terrain cut into ten iso-lines, with index contours every fifth level and one accent line.",
		width: 760,
		height: 380,
		build: contours
	},
	{
		id: "common-shapes",
		name: "常见图形 / common shapes",
		placement: "A 320–520px corner cluster; three shapes maximum.",
		description: "Circle, square, triangle and arc in one restrained cluster.",
		width: 520,
		height: 360,
		build: commonShapes
	},
	{
		id: "nested-polygons",
		name: "嵌套多边形 / nested polygons",
		placement: "A 320–480px poster mark; one per deck.",
		description: "Nested triangles and squares, rotated a few degrees each layer.",
		width: 480,
		height: 480,
		build: nestedPolygons
	},
	{
		id: "wireframe-globe",
		name: "经纬球 / wireframe globe",
		placement: "A 320–480px device at the right edge of a hero page.",
		description: "A latitude/longitude wireframe with one accented meridian.",
		width: 480,
		height: 480,
		build: wireframeGlobe
	},
	{
		id: "square-grid",
		name: "方形网格 / square grid",
		placement: "A background field across two thirds of the page.",
		description: "A modular grid with one accented cell.",
		width: 640,
		height: 360,
		build: squareGrid
	},
	{
		id: "radial-rays",
		name: "射线 / radial rays",
		placement: "A 320–520px corner burst; never centred behind a title.",
		description: "Sixty rays from a centre, every fifth ray longer.",
		width: 520,
		height: 520,
		build: radialRays
	},
	{
		id: "checkerboard",
		name: "棋盘格 / checkerboard",
		placement: "A 320–640px edge band or photo border; never behind body copy.",
		description: "A 40px checker grid with one deterministic accent cell every 29 filled squares.",
		width: 640,
		height: 360,
		build: checkerboard
	},
	{
		id: "hazard-stripe",
		name: "警示条纹 / hazard stripe",
		placement: "A 48–120px band along a page edge or slab; never behind text.",
		description: "45-degree warning stripes on a 56px pitch, one accent stripe in every five.",
		width: 640,
		height: 360,
		build: hazardStripe
	}
];
const MOTIF_IDS = MOTIFS.map((motif) => motif.id);
const BY_ID = new Map(MOTIFS.map((motif) => [motif.id, motif]));
function findMotif(id) {
	return BY_ID.get(id);
}
/** Render one motif for a tonal group; the SVG is self-contained and whitelist-safe. */
function renderMotif(id, palette) {
	const motif = BY_ID.get(id);
	if (motif === void 0) throw new Error(`unknown motif: ${id}`);
	return motif.build({
		ink: hex(palette.ink),
		accent: hex(palette.accent)
	});
}
//#endregion
//#region src/themes.ts
const HEX = /^#[0-9A-F]{6}$/u;
const GRADIENT_GROUP = [
	"base",
	"inverse",
	"accent"
];
/** Poster compositions are the only pages allowed to carry a gradient field. */
const POSTER_COMPOSITIONS = [
	"hero",
	"full-bleed",
	"closing",
	"quote"
];
/** WCAG 2.1 relative luminance of an #RRGGBB colour. */
function relativeLuminance(color) {
	const hex = color.replace("#", "");
	const channel = (offset) => {
		const value = Number.parseInt(hex.slice(offset, offset + 2), 16) / 255;
		return value <= .03928 ? value / 12.92 : ((value + .055) / 1.055) ** 2.4;
	};
	return .2126 * channel(0) + .7152 * channel(2) + .0722 * channel(4);
}
/** WCAG 2.1 contrast ratio between two #RRGGBB colours, from 1 to 21. */
function contrastRatio(a, b) {
	const first = relativeLuminance(a);
	const second = relativeLuminance(b);
	const lighter = Math.max(first, second);
	const darker = Math.min(first, second);
	return (lighter + .05) / (darker + .05);
}
/** The CSS form of a theme gradient, so the model never has to assemble it. */
function gradientCss(gradient) {
	return `linear-gradient(${gradient.angle}deg, ${gradient.stops.join(", ")})`;
}
/** Text colour a gradient page must use, picked from the gradient's tonal group. */
function gradientText(theme, gradient) {
	if (gradient.group === "base") return theme.palette.text[0];
	if (gradient.group === "inverse") return theme.palette.text[1 % theme.palette.text.length];
	const candidates = theme.palette.text;
	let best = candidates[0];
	let bestRatio = -1;
	for (const candidate of candidates) {
		const ratio = Math.min(...gradient.stops.map((stop) => contrastRatio(candidate, stop)));
		if (ratio > bestRatio) {
			best = candidate;
			bestRatio = ratio;
		}
	}
	return best;
}
/**
* Contrast is the one part of "looks good" that can be checked by machine, so
* every theme is held to it at load time rather than discovered in review.
*
* A palette is a set of tonal groups, not a cross product: `background[i]`,
* `surface[i]` and `text[i]` belong together, so text is paired by index. The
* accent is a single value that must stay readable on the primary group; on an
* inverted group it is expected to be swapped for the theme's inverted accent,
* which is reported as a warning rather than a failure. Gradients are checked
* against the same text rule as the field they replace.
*/
function themeFindings(theme) {
	const findings = [];
	const check = (label, foreground, background, minimum) => {
		const ratio = contrastRatio(foreground, background);
		if (ratio < minimum) findings.push({
			code: "THEME_CONTRAST_LOW",
			severity: "error",
			message: `${theme.id}: ${label} contrast ${ratio.toFixed(2)}:1 is below ${minimum}:1 (${foreground} on ${background})`
		});
	};
	const groups = Math.max(theme.palette.background.length, theme.palette.surface.length, theme.palette.text.length);
	for (let index = 0; index < groups; index += 1) {
		const background = theme.palette.background[index % theme.palette.background.length];
		const surface = theme.palette.surface[index % theme.palette.surface.length];
		const text = theme.palette.text[index % theme.palette.text.length];
		check(`body text ${text} on background ${background}`, text, background, 4.5);
		check(`body text ${text} on surface ${surface}`, text, surface, 4.5);
		if (index === 0) {
			check(`accent on background ${background}`, theme.palette.accent, background, 4.5);
			check(`accent on surface ${surface}`, theme.palette.accent, surface, 4.5);
			continue;
		}
		check(`inverted accent on background ${background}`, theme.palette.accent_inverted, background, 4.5);
		check(`inverted accent on surface ${surface}`, theme.palette.accent_inverted, surface, 4.5);
	}
	for (const gradient of theme.gradients) {
		const text = gradientText(theme, gradient);
		for (const stop of gradient.stops) check(`gradient "${gradient.name}" text ${text} on ${stop}`, text, stop, 4.5);
	}
	return findings;
}
function requireColor(theme, label, value) {
	if (!HEX.test(value)) throw new PptError("PPT_THEME_INVALID", `theme ${theme} ${label} must be #RRGGBB: ${value}`);
}
function requireFont(theme, role, family) {
	if (registeredFont(family) === void 0) throw new PptError("PPT_THEME_INVALID", `theme ${theme} ${role} font is not in the approved registry: ${family}`);
}
function requireText(theme, label, value, max) {
	if (value.trim().length === 0 || [...value].length > max) throw new PptError("PPT_THEME_INVALID", `theme ${theme} ${label} must contain 1..${max} characters`);
}
function validateTheme(theme) {
	if (!/^[a-z0-9][a-z0-9-]{1,40}$/u.test(theme.id)) throw new PptError("PPT_THEME_INVALID", `theme id must be lower-kebab-case: ${theme.id}`);
	if (theme.palette.background.length === 0 || theme.palette.background.length > 4) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} needs 1..4 background colours`);
	if (theme.palette.surface.length === 0 || theme.palette.surface.length > 4) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} needs 1..4 surface colours`);
	if (theme.palette.text.length === 0 || theme.palette.text.length > 4) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} needs 1..4 text colours`);
	theme.palette.background.forEach((value, index) => requireColor(theme.id, `background[${index}]`, value));
	theme.palette.surface.forEach((value, index) => requireColor(theme.id, `surface[${index}]`, value));
	theme.palette.text.forEach((value, index) => requireColor(theme.id, `text[${index}]`, value));
	requireColor(theme.id, "accent", theme.palette.accent);
	requireColor(theme.id, "accent_inverted", theme.palette.accent_inverted);
	for (const role of [
		"display",
		"body",
		"latin",
		"code"
	]) {
		const entry = theme.typography[role];
		requireFont(theme.id, role, entry.family);
		if (!Number.isInteger(entry.weight) || entry.weight < 100 || entry.weight > 900 || entry.weight % 100 !== 0) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} ${role} weight must be a 100..900 multiple of 100: ${entry.weight}`);
	}
	requireText(theme.id, "signature", theme.signature, 140);
	requireText(theme.id, "image_treatment", theme.image_treatment, 240);
	if (theme.poster_moves.length < 2 || theme.poster_moves.length > 5) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} needs 2..5 poster moves`);
	for (const [index, move] of theme.poster_moves.entries()) requireText(theme.id, `poster_moves[${index}]`, move, 180);
	for (const role of [
		"display_tracking",
		"label_tracking",
		"body_tracking",
		"measure"
	]) requireText(theme.id, `type_treatment.${role}`, theme.type_treatment[role], 80);
	if (!["sentence", "upper"].includes(theme.type_treatment.label_case)) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} type_treatment.label_case is invalid`);
	if (!["tabular", "proportional"].includes(theme.type_treatment.numerals)) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} type_treatment.numerals is invalid`);
	if (theme.avoid.length === 0 || theme.avoid.length > 6) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} needs 1..6 avoid rules`);
	for (const [index, rule] of theme.avoid.entries()) requireText(theme.id, `avoid[${index}]`, rule, 160);
	if (theme.gradients.length > 2) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} may carry at most two gradients`);
	const groups = /* @__PURE__ */ new Set();
	for (const gradient of theme.gradients) {
		if (!GRADIENT_GROUP.includes(gradient.group)) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} gradient "${gradient.name}" has an invalid group`);
		if (groups.has(gradient.group)) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} has more than one ${gradient.group} gradient`);
		groups.add(gradient.group);
		requireText(theme.id, `gradient "${gradient.name}" name`, gradient.name, 80);
		requireText(theme.id, `gradient "${gradient.name}" note`, gradient.note, 240);
		if (gradient.stops.length < 2 || gradient.stops.length > 4) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} gradient "${gradient.name}" needs 2..4 stops`);
		gradient.stops.forEach((stop, index) => requireColor(theme.id, `gradient "${gradient.name}" stop[${index}]`, stop));
		if (!Number.isInteger(gradient.angle) || gradient.angle < 0 || gradient.angle > 359) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} gradient "${gradient.name}" angle must be 0..359`);
		if (!Number.isInteger(gradient.max_pages) || gradient.max_pages < 1 || gradient.max_pages > 3) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} gradient "${gradient.name}" max_pages must be 1..3`);
	}
	if (theme.motifs.length < 1 || theme.motifs.length > 4) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} needs 1..4 motifs`);
	for (const [index, motif] of theme.motifs.entries()) if (!MOTIF_IDS.includes(motif)) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} motif[${index}] is unknown: ${motif}`);
	if (theme.composition_cycle.length === 0) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} needs at least one composition`);
	if (theme.background_cycle.length === 0) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} needs at least one background role`);
	for (const composition of theme.composition_cycle) if (!ART_COMPOSITIONS.includes(composition)) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} has unknown composition: ${composition}`);
	for (const background of theme.background_cycle) if (!ART_BACKGROUNDS.includes(background)) throw new PptError("PPT_THEME_INVALID", `theme ${theme.id} has unknown background role: ${background}`);
	return theme;
}
const USAGE = [
	"ppt_themes returns reusable design recipes. Call it with no arguments to choose one, then pass the chosen theme_id to ppt_outline.",
	"A theme is a starting point for the Art Direction pass, not a substitute for it: keep concept and audience_effect specific to this deck, and write each page job and takeaway from the actual content.",
	"Call ppt_themes with theme_id and page_types to get the visual half of the plan for every page: composition, density, background role, title treatment, frame policy, the exact colours that page should use, and the one page-local gradient when the theme permits it.",
	"layout_notes, poster_moves, decoration, avoid, type_treatment and signature say how each composition is built, which bold display move a poster page may use, which ornament this theme permits and which habits would break it, so the HTML follows the recipe instead of inventing one.",
	"When a page carries a poster_move, that move governs the display layer and wins over the layout note; the layout note still describes the content structure beneath it.",
	"The catalogue also renders each theme motif into self-contained SVG for the base and inverse tonal groups; embed one as an <svg data-ppt-id data-ppt-kind=\"svg\"> leaf at the suggested size, and never place a motif behind body copy.",
	"Every palette traces to a published design system or a public palette source, named in palette_source. When the deck must follow a client brand instead, read the brand palette from its public style guide with browser_visit, then build the plan on those values and keep the same contrast discipline: body text and accent at 4.5:1 or better against every background, surface and gradient stop, and a separate accent for the inverted tonal group."
].join(" ");
function themeSummary(theme) {
	return {
		id: theme.id,
		name: theme.name,
		concept: theme.concept,
		scenes: [...theme.scenes],
		palette_source: theme.palette_source,
		accent: theme.palette.accent,
		accent_inverted: theme.palette.accent_inverted,
		display_font: theme.typography.display.family,
		body_font: theme.typography.body.family,
		signature: theme.signature,
		poster_move: theme.poster_moves[0],
		motif: theme.motifs[0],
		gradient: theme.gradients[0]?.name ?? ""
	};
}
function listThemes(themes = PPT_THEMES, scene) {
	const selected = scene === void 0 || scene.trim() === "" ? themes : themes.filter((theme) => theme.scenes.some((entry) => entry.toLowerCase().includes(scene.trim().toLowerCase())));
	return {
		themes: selected.map(themeSummary),
		usage: USAGE,
		warnings: selected.length === 0 ? [`no theme matches scene "${scene ?? ""}"; call ppt_themes without a scene to list every theme`] : []
	};
}
function findTheme(id, themes = PPT_THEMES) {
	const theme = themes.find((candidate) => candidate.id === id);
	if (theme === void 0) throw new PptError("PPT_THEME_UNKNOWN", `unknown theme: ${id}`, { details: { available: themes.map((candidate) => candidate.id) } });
	return theme;
}
function backgroundGroup(role) {
	if (role === "inverse") return "inverse";
	if (role === "accent") return "accent";
	return "base";
}
/**
* Gradients are a scarce resource: only poster pages may use them, and the
* theme's own max_pages budget caps the deck. Spending the budget here keeps the
* plan honest instead of leaving the model to sprinkle gradients on data pages.
*/
function gradientFor(theme, background, composition, budget) {
	if (!POSTER_COMPOSITIONS.includes(composition)) return void 0;
	const group = backgroundGroup(background);
	for (const gradient of theme.gradients) {
		if (gradient.group !== group) continue;
		const remaining = budget.get(gradient) ?? 0;
		if (remaining <= 0) continue;
		budget.set(gradient, remaining - 1);
		return {
			name: gradient.name,
			css: gradientCss(gradient),
			fallback: gradient.stops[0],
			note: gradient.note
		};
	}
}
/**
* Expand the theme's cycles into one visual plan per page. The caller keeps the
* content decisions (job, takeaway, visual anchor), so this returns only the
* structural half of an Art Direction plan.
*/
function planThemePages(theme, types) {
	const covers = /* @__PURE__ */ new Set(["cover", "section"]);
	let groupedBudget = theme.rhythm_limits.max_grouped_frame_slides;
	const gradientBudget = new Map(theme.gradients.map((gradient) => [gradient, gradient.max_pages]));
	let previous;
	let posterIndex = 0;
	return types.map((type, index) => {
		const composition = compositionFor(theme, type, index, previous);
		previous = composition;
		const background = theme.background_cycle[index % theme.background_cycle.length];
		const poster_move = POSTER_COMPOSITIONS.includes(composition) ? theme.poster_moves[posterIndex++ % theme.poster_moves.length] : void 0;
		const frame_policy = (composition === "layered" || composition === "data-focus") && groupedBudget > 0 ? "grouped" : "none";
		if (frame_policy === "grouped") groupedBudget -= 1;
		const gradient = gradientFor(theme, background, composition, gradientBudget);
		return {
			page: index + 1,
			type,
			composition,
			density: densityFor(composition),
			background_role: background,
			title_treatment: covers.has(type) ? "statement" : "label",
			frame_policy,
			...gradient === void 0 ? {} : { gradient },
			...poster_move === void 0 ? {} : { poster_move }
		};
	});
}
/**
* Which compositions can carry which slide roles. Derived from the outline
* compatibility table in src/outline.ts, so a theme can never hand the outline
* a composition the page type cannot express.
*/
const COMPOSITION_TYPES = {
	hero: ["cover", "section"],
	"editorial-split": [
		"agenda",
		"content",
		"summary"
	],
	"asymmetric-split": [
		"content",
		"comparison",
		"data"
	],
	process: ["process", "timeline"],
	layered: [
		"agenda",
		"content",
		"summary",
		"data"
	],
	"data-focus": ["data"],
	quote: ["quote"],
	"full-bleed": [
		"cover",
		"section",
		"quote",
		"ending"
	],
	closing: ["ending"]
};
/** Used when a theme's cycle carries nothing the page type can express. */
const COMPOSITION_DEFAULTS = {
	cover: "hero",
	agenda: "layered",
	section: "hero",
	content: "editorial-split",
	comparison: "asymmetric-split",
	timeline: "process",
	process: "process",
	data: "data-focus",
	quote: "quote",
	summary: "layered",
	ending: "closing"
};
/**
* Walk the theme's own composition cycle from the current page onwards and take
* the first entry that fits this slide role *and* differs from the previous
* page's composition, so a deck keeps its theme's character instead of being
* forced onto one generic composition per role, and does not repeat a shape
* unless the role leaves the theme no alternative.
*/
function compositionFor(theme, type, index, previous) {
	const cycle = theme.composition_cycle;
	const candidates = [];
	for (let offset = 0; offset < cycle.length; offset += 1) {
		const candidate = cycle[(index + offset) % cycle.length];
		if (COMPOSITION_TYPES[candidate].includes(type) && !candidates.includes(candidate)) candidates.push(candidate);
	}
	if (candidates.length === 0) return COMPOSITION_DEFAULTS[type];
	return candidates.find((candidate) => candidate !== previous) ?? candidates[0];
}
function densityFor(composition) {
	if (composition === "hero" || composition === "quote" || composition === "full-bleed" || composition === "closing") return "low";
	if (composition === "layered" || composition === "data-focus") return "high";
	return "medium";
}
/**
* Confirm an authored plan still belongs to the theme it claims. Palette drift
* is the failure this catches: a deck that names a theme and then uses unrelated
* colours reads as neither.
*/
function themeFindingsForPlan(theme, plan) {
	const findings = [];
	const allowed = /* @__PURE__ */ new Set([
		...theme.palette.background,
		...theme.palette.surface,
		...theme.palette.text,
		theme.palette.accent,
		theme.palette.accent_inverted
	]);
	const declared = [
		plan.palette.accent,
		...plan.palette.background,
		...plan.palette.surface,
		...plan.palette.text
	];
	const foreign = [...new Set(declared.filter((value) => !allowed.has(value)))].sort();
	if (foreign.length > 0) findings.push({
		code: "THEME_PALETTE_DRIFT",
		severity: "warning",
		message: `theme ${theme.id} does not define ${foreign.join(", ")}; keep extra colours out or pick a theme that already carries them`
	});
	if (plan.palette.accent !== theme.palette.accent) findings.push({
		code: "THEME_ACCENT_REPLACED",
		severity: "warning",
		message: `theme ${theme.id} accent is ${theme.palette.accent} but the plan uses ${plan.palette.accent}`
	});
	for (const role of [
		"display",
		"body",
		"latin",
		"code"
	]) if (plan.typography[role].family !== theme.typography[role].family) findings.push({
		code: "THEME_TYPOGRAPHY_REPLACED",
		severity: "warning",
		message: `theme ${theme.id} ${role} font is ${theme.typography[role].family} but the plan uses ${plan.typography[role].family}`
	});
	return findings;
}
/**
* Thirteen built-in themes. Every palette clears WCAG AA (4.5:1) for body text
* against every background and surface it defines, and for the accent as well,
* because the accent carries emphasis text and not only rules. Every permitted
* gradient stop clears the same bar against the text of its tonal group. The
* palettes come from Carbon, Fluent 2, Radix, Tailwind, Color Hunt sets and
* uiGradients; the typography is restricted to families this build can render
* (see FONT_REGISTRY).
*
* The recipes were art-directed as a collection rather than thirteen one-off
* skins: one type voice, one signature move and one colour story per theme, with
* the decoration vocabulary written as executable CSS moves so the HTML pass can
* follow it instead of inventing a new look.
*/
const PPT_THEMES = [
	{
		id: "carbon-blueprint",
		name: "碳素蓝图",
		concept: "Precision blueprint",
		audience_effect: "Engineering leadership reads a system diagram, not a slide",
		scenes: [
			"技术方案",
			"架构评审",
			"RFC 评审"
		],
		palette_source: "IBM Carbon blue60 with a re-toned gray10/90 field; type scale after the Swiss grid posters in the layout reference set",
		palette: {
			background: ["#FFFFFF", "#08131F"],
			surface: ["#F1F5FA", "#12233A"],
			accent: "#0B57D0",
			accent_inverted: "#8AB4FF",
			text: ["#0A1B2A", "#EAF2FC"]
		},
		typography: {
			display: {
				family: "DengXian",
				weight: 700
			},
			body: {
				family: "DengXian",
				weight: 400
			},
			latin: {
				family: "Segoe UI",
				weight: 600
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "-0.02em",
			label_tracking: "0.16em",
			body_tracking: "0.01em",
			label_case: "upper",
			numerals: "tabular",
			measure: "34-42 CJK characters per line, left-aligned, never justified"
		},
		poster_moves: [
			"Poster A — split headline: 72px two-line title with the second line indented 96px, plus a 200px index numeral at 6% ink in the outer margin.",
			"Poster B — vertical margin: one keyword set one character per line in a 1em-wide box against the 1px margin rule; rotate the coordinate label 5°.",
			"Poster C — metric poster: a 240px number in the latin face with a 32px caption; the title drops to 44px."
		],
		motifs: [
			"square-grid",
			"hud-lines",
			"tick-circle"
		],
		signature: "A 1px blueprint margin that only appears in the outer 72px of the page.",
		composition_cycle: [
			"hero",
			"editorial-split",
			"process",
			"data-focus",
			"asymmetric-split",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"inverse",
			"base",
			"base",
			"accent"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 2,
			max_same_composition_run: 1
		},
		decoration: [
			"Blueprint margin: two 1px #D6E4F5 rules at x=72 and x=1208 running the full page height; they never cross the content.",
			"Eyebrow: 16px, letter-spacing 0.16em, uppercase, #0B57D0, preceded by a 24x1px accent dash.",
			"Nodes: 32px circles with a 1px accent border and a 16px numeral; connector lines are 1px #D6E4F5 only.",
			"Cards: surface fill, no border, 8px radius, 28px padding; separate cards with 24px gaps, never with shadows.",
			"Page index bottom-right at 14px #606E7E; the deck title sits bottom-left at 14px."
		],
		avoid: [
			"No isometric illustrations, gradient meshes or 3D icons.",
			"No more than one accent-filled element per page.",
			"No body copy on the inverse page inside a card; the ink field is the card."
		],
		image_treatment: "Screenshots and diagrams only: 1px frame, 8px radius, no shadow. Generative art is off-brand for this theme; a diagram is the only decoration that earns its space.",
		gradients: [],
		layout_notes: {
			hero: "72px title on the left seven columns; eyebrow above it, one 26px line below. The rest is blueprint margin and negative space.",
			"editorial-split": "7fr/5fr: claim left, one evidence card right; align the card top to the title baseline, not the page top.",
			"asymmetric-split": "5fr/7fr with the heavier column right; a 1px vertical rule is the only divider, and comparison rows share one baseline grid.",
			process: "Four numbered nodes on repeat(4,1fr); the spine is 1px and sits 16px above the node centres.",
			layered: "Two offset surface cards, 24px apart on both axes; the back card is 8% smaller and carries the secondary data.",
			"data-focus": "Metric at 88px in the latin face left, a supporting 3-row table right; one accent rule under the metric only.",
			quote: "A 44px claim in the display face, a 24x1px accent dash above it, attribution at 16px in wide tracking.",
			"full-bleed": "Full-page inverse field #08131F with the section number at 240px and 8% white; title at 44px bottom-left.",
			closing: "Accent field #0B57D0 with a white 56px ask, one 16px tracked footer, and no cards."
		}
	},
	{
		id: "slate-review",
		name: "板岩复盘",
		concept: "Quarterly ledger",
		audience_effect: "Every claim lands on a number the room already trusts",
		scenes: [
			"季度复盘",
			"经营分析",
			"OKR 回顾"
		],
		palette_source: "Tailwind slate neutrals with a Color Hunt muted brass accent; the page reads as a printed ledger, deliberately flat",
		palette: {
			background: ["#F7F8FA", "#0D1524"],
			surface: ["#E7EBF1", "#1A2436"],
			accent: "#8A5A17",
			accent_inverted: "#E0B45C",
			text: ["#111827", "#F1F5F9"]
		},
		typography: {
			display: {
				family: "Microsoft YaHei",
				weight: 700
			},
			body: {
				family: "Microsoft YaHei",
				weight: 400
			},
			latin: {
				family: "Segoe UI",
				weight: 600
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "-0.01em",
			label_tracking: "0.14em",
			body_tracking: "0.01em",
			label_case: "upper",
			numerals: "tabular",
			measure: "30-38 CJK characters per line; table cells wrap only at punctuation"
		},
		poster_moves: [
			"Poster A — ledger cover: 72px title left, the quarter number at 160px right, and the 2px brass rule at least 32px below the lowest text, never across it.",
			"Poster B — stacked figures: three 96px numbers in a vertical column, each with a 16px label; the title at 44px.",
			"Poster C — ghost verdict: “LEDGER / 账本” at 120px and 10% ink behind a 72px title, with the Q3 label rotated −5°."
		],
		motifs: [
			"barcode",
			"repeat-lines",
			"square-grid"
		],
		signature: "A brass rule under the deck title and nowhere else.",
		composition_cycle: [
			"hero",
			"data-focus",
			"editorial-split",
			"process",
			"layered",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"base",
			"inverse",
			"base",
			"base"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 2,
			max_same_composition_run: 1
		},
		decoration: [
			"Ledger rule: 1px #C9B48A under section titles, and the 2px brass rule under the deck title only. Every rule keeps 32px clear of a text line.",
			"Table: header weight 600 at 16px, 1px #DCE2EA row rules, no vertical lines, figures right-aligned and tabular.",
			"Metrics: one 88px figure in the latin face; a 16px tracked label above it and a 16px note below.",
			"Cards: surface fill, 1px #DCE2EA border, 4px radius; a card carries numbers, never prose.",
			"Page number bottom-right at 14px, deck name bottom-left at 12px in uppercase."
		],
		avoid: [
			"No gradients in this theme; it is deliberately printed and flat.",
			"No rounded-pill chips, emoji or playful icons.",
			"No colour outside the palette; brass is the only warm note."
		],
		image_treatment: "Only evidence-like imagery (product shots, screenshots, charts). Crop to a 4:3 frame with a 1px border and a 16px caption; do not use atmosphere or stock photography.",
		gradients: [],
		layout_notes: {
			hero: "Title at 72px left; the quarter number at 160px right. The 2px brass rule sits at least 32px below the lowest text and never crosses the subtitle.",
			"editorial-split": "Claim left at 44px, the quarter-over-quarter numbers right as a 3-row table; no card around the table.",
			"asymmetric-split": "4fr/8fr; the narrow column holds labels, the wide column holds evidence, and every row shares a baseline.",
			process: "Three or four steps as a horizontal ledger: number, action, owner, date, one row per step, no cards.",
			layered: "Three stacked surface rows rather than cards; each row is 88px tall, separated by 1px rules.",
			"data-focus": "One 88px metric top-left with a 3-row trend table below and a 24px gap; accent only on the metric label rule.",
			quote: "One 44px sentence left on the seventh column, attribution at 16px in wide tracking below a 1px rule.",
			"full-bleed": "Inverse field #0D1524 with a 240px quarter numeral at 10% white and the takeaway at 44px.",
			closing: "Light field with the 56px ask left and the deadline as one brass number right; no imagery."
		}
	},
	{
		id: "midnight-raise",
		name: "午夜融资",
		concept: "Midnight conviction",
		audience_effect: "The room feels the market window closing and the ask as inevitable",
		scenes: [
			"融资路演",
			"战略汇报",
			"董事会"
		],
		palette_source: "Color Hunt midnight-navy set; cover and closing gradient adapted from uiGradients “Moonlit Asteroid”",
		palette: {
			background: ["#07111F", "#F6F8FC"],
			surface: ["#0F1F36", "#E6EDF8"],
			accent: "#7FB0FF",
			accent_inverted: "#1550C4",
			text: ["#EAF2FF", "#07111F"]
		},
		typography: {
			display: {
				family: "DengXian",
				weight: 700
			},
			body: {
				family: "DengXian",
				weight: 400
			},
			latin: {
				family: "Segoe UI",
				weight: 600
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "-0.015em",
			label_tracking: "0.2em",
			body_tracking: "0.015em",
			label_case: "upper",
			numerals: "tabular",
			measure: "28-36 CJK characters per line; one idea per paragraph"
		},
		poster_moves: [
			"Poster A — aurora word: one 200px word over the gradient, with the 72px ask below and no other ornament.",
			"Poster B — valuation poster: a 240px figure on the right, a 44px title on the left, one hairline between.",
			"Poster C — ghost conviction: “RAISE / 融资” at 120px and 10% white behind the 72px title; rotate the eyebrow 6°."
		],
		motifs: [
			"wireframe-globe",
			"radial-rays",
			"contour-lines"
		],
		signature: "A single aurora gradient field on the cover and closing only.",
		composition_cycle: [
			"hero",
			"quote",
			"full-bleed",
			"editorial-split",
			"data-focus",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"accent",
			"inverse",
			"base",
			"base"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 2,
			max_same_composition_run: 1
		},
		decoration: [
			"Aurora gradient: only the theme gradient, only on poster pages, always with a solid #07111F fallback underneath.",
			"Hairline: 1px rgba(234,242,255,0.14) rules; never a box around text.",
			"Emphasis: one word in accent #7FB0FF plus a 2px accent underline; never a filled block behind copy.",
			"Metrics: 96px latin tabular with a 24px unit and a 14px tracked label above.",
			"Eyebrow at 14px with 0.2em tracking, at most one per page."
		],
		avoid: [
			"No neon glow, glassmorphism or star fields.",
			"No more than two gradient pages in the deck.",
			"No body copy on the gradient; gradient pages carry one short statement."
		],
		image_treatment: "Dark, high-contrast photography only, with a 12% navy multiply wash so product UI sits inside the field. Generated light streaks are allowed at 8% opacity, never as a scene illustration.",
		gradients: [{
			name: "Moonlit Asteroid",
			angle: 160,
			stops: [
				"#07111F",
				"#10294D",
				"#0B3A6B"
			],
			group: "base",
			max_pages: 2,
			note: "Cover and closing only. Pair with a solid #07111F fallback and white text; never put this gradient behind body copy on a data page."
		}],
		layout_notes: {
			hero: "Aurora gradient field; 72px title in the lower-left third, eyebrow above it and one promise line below. Nothing else.",
			"editorial-split": "Dark page: claim left at 44px, one surface card right with three proof points; the card is #0F1F36 with a 1px border.",
			"asymmetric-split": "7fr/5fr; the right column is a single 88px number with a 14px tracked label, no card.",
			process: "A vertical rail of three stages on the right third; the left two-thirds explain the market window in one 26px paragraph.",
			layered: "Two surface cards stacked with a 40px offset; the front card carries the ask and the back card the valuation range.",
			"data-focus": "One 96px metric top-left and a 3-row table below; accent only the row label. Solid dark field, no gradient.",
			quote: "One 56px line centred on the dark field with a 1px rule above; attribution at 16px in wide tracking, no image.",
			"full-bleed": "Light inverse page #F6F8FC with a 240px section numeral at 6% ink and a 44px section title.",
			closing: "Aurora gradient field again; 56px ask, one deadline line at 16px, a 1px white rule, no logo lockup."
		}
	},
	{
		id: "paper-ink",
		name: "纸墨",
		concept: "Paper and ink",
		audience_effect: "The deck reads like a considered essay rather than a sales pitch",
		scenes: [
			"学术报告",
			"白皮书",
			"深度长文"
		],
		palette_source: "Color Hunt warm paper/ink set with IBM Carbon magenta70 accent; the paper wash follows the uiGradients “Coffee Gold” idea",
		palette: {
			background: ["#FAF7F0", "#14110F"],
			surface: ["#F1EBDF", "#221D19"],
			accent: "#A3164B",
			accent_inverted: "#FF9DBB",
			text: ["#1C1714", "#F7F2E8"]
		},
		typography: {
			display: {
				family: "SimSun",
				weight: 700
			},
			body: {
				family: "SimSun",
				weight: 400
			},
			latin: {
				family: "Times New Roman",
				weight: 700
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "0.01em",
			label_tracking: "0.18em",
			body_tracking: "0.02em",
			label_case: "upper",
			numerals: "tabular",
			measure: "28-36 CJK characters per line at 24px/1.65; never wider than 34em"
		},
		poster_moves: [
			"Poster A — vertical Song: the title set one character per line down the left margin at 96px, the crimson bar beside it.",
			"Poster B — opening quote: a 320px serif quotation mark at 10% ink behind a 64px title, plus a vertical ghost “PAPER” at 8%.",
			"Poster C — paper block: a 72px title overlapping a 40%-width surface block, with the block lower half visible."
		],
		motifs: [
			"wave-texture",
			"contour-lines",
			"nested-polygons"
		],
		signature: "A warm paper gradient that reads as uncoated stock, never as a tech gradient.",
		composition_cycle: [
			"hero",
			"editorial-split",
			"quote",
			"process",
			"full-bleed",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"base",
			"base",
			"inverse",
			"base"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 2,
			max_same_composition_run: 1
		},
		decoration: [
			"Crimson bar: a 6x96px vertical accent rule left of the title block, nowhere else.",
			"Dividers: 1px #E3D9C8 hairlines with 24px margins; never boxed sections.",
			"Serif display and body: SimSun 700/400; Latin and figures in Times New Roman.",
			"Section numbers: 64px serif numerals in #A3164B at 30% opacity in the top-right.",
			"Footnotes: 14px Times New Roman in #756654 with a 1px rule above."
		],
		avoid: [
			"No sans-serif display; this theme must stay serif.",
			"No card shadows, icon rows or gradients on inner pages.",
			"No accent fill larger than a 6px bar or a numeral."
		],
		image_treatment: "Duotone photographs in warm ink (#1C1714 / #A3164B), full-bleed or 8:5 crops with a 1px hairline frame. Text never sits on a busy photograph; use a 72% paper scrim instead.",
		gradients: [{
			name: "Warm Paper",
			angle: 170,
			stops: ["#FBF8F1", "#F3EBDD"],
			group: "base",
			max_pages: 1,
			note: "Cover only; solid #FBF8F1 fallback; text stays #1C1714. Inner pages use the flat paper field."
		}],
		layout_notes: {
			hero: "Paper gradient field; a 72px serif title with the crimson bar left, one 26px line below, page number bottom-right.",
			"editorial-split": "8fr/4fr: the argument column left at 24px/1.65, one pull quote right at 32px serif between two hairlines.",
			"asymmetric-split": "6fr/6fr divided by a 1px vertical hairline; the right side is a single 88px serif numeral and a 16px note.",
			process: "A vertical numbered list with 32px serif numerals and 1px rules between items; no circles, no icons.",
			layered: "Two paper cards (#F1EBDF) offset by 24px; the top card is a quotation, the back card a citation.",
			"data-focus": "A small serif table leads, with one 72px numeral above it in crimson; no chart chrome.",
			quote: "A 32px serif paragraph centred between two hairlines with a 16px Times attribution and 96px side margins.",
			"full-bleed": "Inverse ink page #14110F with paper-white serif at 44px and a 1px warm rule; one page only.",
			closing: "Flat paper field, 56px serif ask, one crimson 6px bar; no gradient."
		}
	},
	{
		id: "editorial-serif",
		name: "学刊",
		concept: "Scholarly editorial",
		audience_effect: "Reviewers read the argument as a paper with typed evidence",
		scenes: [
			"学术答辩",
			"研究报告",
			"政策解读"
		],
		palette_source: "Color Hunt ivory/nutmeg palette with IBM Carbon orange70; the layout follows a journal spread",
		palette: {
			background: ["#F7F2EC", "#191310"],
			surface: ["#EADFD3", "#2A211B"],
			accent: "#8A3B12",
			accent_inverted: "#E8A06A",
			text: ["#241A12", "#F7F2EC"]
		},
		typography: {
			display: {
				family: "SimSun",
				weight: 700
			},
			body: {
				family: "SimSun",
				weight: 400
			},
			latin: {
				family: "Times New Roman",
				weight: 700
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "0.02em",
			label_tracking: "0.16em",
			body_tracking: "0.02em",
			label_case: "upper",
			numerals: "tabular",
			measure: "30-38 CJK characters per line at 24px/1.7; a marginal note may run at 16px"
		},
		poster_moves: [
			"Poster A — journal poster: a 240px section numeral at 6% ink, a 72px serif title with a 96px hanging indent.",
			"Poster B — micro/macro: a 16px tracked abstract in a 300px column on the left, a 160px serif keyword on the right.",
			"Poster C — rule and numeral: a 96px section number above a 2px rule, the title below the rule."
		],
		motifs: [
			"square-grid",
			"barcode",
			"contour-lines"
		],
		signature: "A 240px serif section numeral as a watermark behind every section page.",
		composition_cycle: [
			"hero",
			"editorial-split",
			"data-focus",
			"quote",
			"process",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"base",
			"base",
			"inverse",
			"base"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 2,
			max_same_composition_run: 1
		},
		decoration: [
			"Serif throughout: SimSun for display and body, Times New Roman for Latin and figures.",
			"Section numeral: a 240px SimSun numeral at 5% ink in the top-right of section pages.",
			"Table: a 3px currentColor header underline and 1px row rules, no fills.",
			"Rules: 1px #D8C9BB; the 2px accent rule appears only under the paper title.",
			"Footnote apparatus: 14px Times with hanging numerals and a 1px rule above."
		],
		avoid: [
			"No sans-serif anywhere, including page numbers.",
			"No card grids or filled panels.",
			"No gradients; the paper field is flat."
		],
		image_treatment: "Figures, not decoration: one chart or archival image per page, 1px frame, 16px Times caption with a source line. Generated imagery is not allowed in this theme.",
		gradients: [],
		layout_notes: {
			hero: "A serif 72px title left, a 44px subtitle in Times, the section numeral watermark behind, and a flat paper field.",
			"editorial-split": "Equal halves with a 1px gutter rule; serif body at 24px/1.7 and a marginal note at 16px in the outer margin.",
			"asymmetric-split": "8fr/4fr; the narrow column is caption apparatus at 14px Times, the wide column the argument.",
			process: "Numbered steps with 32px serif numerals and 1px rules between; step titles at 26px, no chips.",
			layered: "Not cards: three text blocks at different indents separated by 1px rules, anchored by one 64px numeral.",
			"data-focus": "A table leads with a 3px header rule and Times tabular figures; one 72px numeral above it as the takeaway.",
			quote: "A centred 32px/1.7 serif paragraph between two 1px rules, attributed in 14px small caps.",
			"full-bleed": "Ink page #191310 with ivory serif at 44px and a 240px numeral watermark at 8% white; one page only.",
			closing: "Flat paper, 56px serif ask, a 1px rule, and the citation set in the footnote apparatus."
		}
	},
	{
		id: "telemetry-teal",
		name: "遥测青",
		concept: "Instrument panel",
		audience_effect: "Operators see live signals and the one threshold that moved",
		scenes: [
			"运维复盘",
			"数据看板汇报",
			"性能评审"
		],
		palette_source: "IBM Carbon teal10/60/70/100; section fields adapted from uiGradients “Deep Sea Space”",
		palette: {
			background: ["#F7FAFA", "#04191B"],
			surface: ["#E3F0EF", "#0B2B2E"],
			accent: "#0B6B66",
			accent_inverted: "#4FE0D8",
			text: ["#0A1E1E", "#E4F7F5"]
		},
		typography: {
			display: {
				family: "DengXian",
				weight: 700
			},
			body: {
				family: "DengXian",
				weight: 400
			},
			latin: {
				family: "Segoe UI",
				weight: 600
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "-0.01em",
			label_tracking: "0.18em",
			body_tracking: "0.01em",
			label_case: "upper",
			numerals: "tabular",
			measure: "30-40 CJK characters per line; labels stay one line"
		},
		poster_moves: [
			"Poster A — instrument poster: a 240px metric centred, a 32px label above, a 44px title on the left.",
			"Poster B — threshold cross: a 200px number sitting on the 2px threshold rule, its label at 14px above.",
			"Poster C — status rail: 14px labels stacked in a 1.5em column down the left edge, a 72px title on the right."
		],
		motifs: [
			"hud-lines",
			"tick-circle",
			"dot-matrix"
		],
		signature: "A 2px threshold rule that marks the one reading that moved.",
		composition_cycle: [
			"hero",
			"data-focus",
			"process",
			"editorial-split",
			"layered",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"inverse",
			"base",
			"inverse",
			"accent"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 2,
			max_same_composition_run: 1
		},
		decoration: [
			"Threshold rule: a 2px accent line across the content width with a 14px tracked label; one per data page.",
			"Metric cards: #E3F0EF fill, 8px radius, 24px padding, no border; the highlighted card uses accent text only.",
			"Grid: 1px #CBE3E0 rules only inside tables and charts, never as a page background.",
			"Status chips: 1px border, 4px radius, 14px uppercase, never filled except the single active state.",
			"Page index bottom-right at 12px with the system name bottom-left at 12px in tracking."
		],
		avoid: [
			"No radar or oscilloscope clichés, no glow, no neon.",
			"No more than one highlighted metric per page.",
			"No green outside the teal family."
		],
		image_treatment: "Screenshots at 16:10 with a 1px #CBE3E0 frame and a 14px label; dark product photos are allowed with a 10% teal multiply. Signals are charts, not textures.",
		gradients: [{
			name: "Deep Sea Space",
			angle: 155,
			stops: [
				"#04191B",
				"#0A3A3E",
				"#0E5C5C"
			],
			group: "inverse",
			max_pages: 2,
			note: "Section and closing fields only; re-toned from uiGradients Deep Sea Space. White text; solid #04191B fallback; data pages stay flat."
		}],
		layout_notes: {
			hero: "Light field, 72px title left, the threshold rule under it, one 88px signal number right; no card.",
			"editorial-split": "7fr/5fr: claim left, a 2x2 metric card grid right; only one card carries accent text.",
			"asymmetric-split": "8fr/4fr; the right rail is a vertical status list with 14px labels and 1px rules.",
			process: "A horizontal rail of four stages with 32px numbers; the current stage is marked by the 2px threshold rule.",
			layered: "Two card rows on the dark section field with 1px borders visible against the ink and 24px gaps.",
			"data-focus": "Four metric cards on repeat(4,1fr) with one highlighted, and a 3-row table below under 1px rules.",
			quote: "A 44px operator quote left with the threshold rule above it, attribution in 14px tracked caps.",
			"full-bleed": "Deep Sea gradient section field with a 240px page numeral at 8% white and a 44px section title bottom-left.",
			closing: "Inverse gradient field with a 56px ask, one threshold rule and a 14px timestamp."
		}
	},
	{
		id: "graphite-minimal",
		name: "石墨极简",
		concept: "Graphite minimal",
		audience_effect: "Nothing decorative competes with the specification",
		scenes: [
			"产品规格",
			"内部对齐",
			"工程文档"
		],
		palette_source: "Radix gray with a Color Hunt graphite set; one vermilion signal accent",
		palette: {
			background: ["#FAFAF9", "#1C1B1A"],
			surface: ["#EEEDEB", "#2C2B29"],
			accent: "#A83A10",
			accent_inverted: "#FFB59B",
			text: ["#1A1918", "#F5F4F2"]
		},
		typography: {
			display: {
				family: "Noto Sans SC",
				weight: 700
			},
			body: {
				family: "Noto Sans SC",
				weight: 400
			},
			latin: {
				family: "Arial",
				weight: 700
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "-0.03em",
			label_tracking: "0.2em",
			body_tracking: "0.005em",
			label_case: "upper",
			numerals: "tabular",
			measure: "36-44 CJK characters per line; the page should read as one column"
		},
		poster_moves: [
			"Poster A — graphite numeral: a 280px numeral at 6% ink behind a 72px title, with bilingual ghost “GRAPHITE / 石墨” at 8%.",
			"Poster B — single word: a 160px display word with 0.2em tracking and one 2px vermilion rule below it.",
			"Poster C — hanging indent: a 72px title across two lines with the second line indented 160px."
		],
		motifs: [
			"square-grid",
			"concentric-circles",
			"barcode"
		],
		signature: "A single vermilion element per deck: one rule, one numeral, or one word.",
		composition_cycle: [
			"hero",
			"editorial-split",
			"data-focus",
			"layered",
			"process",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"base",
			"base",
			"base",
			"inverse"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 2,
			max_same_composition_run: 1
		},
		decoration: [
			"Zero ornament: 1px #DCDAD6 borders, 4px radii, type scale only.",
			"Vermilion signal: exactly one #A83A10 rule or numeral per page, never both.",
			"Watermark: a 240px grey numeral at 4% behind the top-right corner of hero pages.",
			"Grid: 1px #E6E4E0 column guides on hero and layered pages only.",
			"Page number at 12px #6C6A67 bottom-right; section label at 12px in tracking bottom-left."
		],
		avoid: [
			"No shadows, gradients or coloured icons.",
			"No more than one vermilion element on a page.",
			"No filled cards; use rules and spacing."
		],
		image_treatment: "Black-and-white photography with a 1px frame. If a screenshot must be coloured, desaturate it to 10% so vermilion stays the only hue.",
		gradients: [],
		layout_notes: {
			hero: "One 72px line, a 1px rule, a grey 240px numeral watermark and 72px margins; nothing else.",
			"editorial-split": "Strict 1fr/1fr halves divided by a 1px vertical rule; body at 24px/1.65 and one 16px label.",
			"asymmetric-split": "5fr/7fr; the wide side is a single 88px numeral with a 16px note, no card.",
			process: "Three steps on one baseline with 32px numbers separated by 1px vertical rules; no chips.",
			layered: "Three text blocks on the same baseline separated by 1px borders only; no radii on the blocks.",
			"data-focus": "A single table or 88px metric with no chart chrome, 1px rules, and vermilion on one row label.",
			quote: "One 56px line at the left margin with a 1px rule above and a 16px attribution; 60% of the page is empty.",
			"full-bleed": "Inverse #1C1B1A field with a 44px section title and a 240px numeral at 4% white; no ornament.",
			closing: "Light field, 56px ask, a single 2px vermilion rule; no imagery."
		}
	},
	{
		id: "indigo-launch",
		name: "靛蓝发布",
		concept: "Launch night",
		audience_effect: "The feature set arrives as a staged reveal with a single colour of momentum",
		scenes: [
			"产品发布",
			"新版本宣讲",
			"大会 Keynote"
		],
		palette_source: "Tailwind indigo with a launch gradient adapted from uiGradients “Purple Bliss” / “Deep Purple”",
		palette: {
			background: ["#171334", "#F3F1FF"],
			surface: ["#272052", "#E3DFFF"],
			accent: "#B6C2FF",
			accent_inverted: "#4338CA",
			text: ["#F0EFFF", "#171334"]
		},
		typography: {
			display: {
				family: "Microsoft YaHei",
				weight: 700
			},
			body: {
				family: "DengXian",
				weight: 400
			},
			latin: {
				family: "Segoe UI",
				weight: 700
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "-0.02em",
			label_tracking: "0.22em",
			body_tracking: "0.01em",
			label_case: "upper",
			numerals: "tabular",
			measure: "26-34 CJK characters per line; launch copy is short by design"
		},
		poster_moves: [
			"Poster A — launch poster: a 200px version word or numeral with the 72px title below and a tonal block behind the lower half.",
			"Poster B — ghost version: a 180px V2 in #4B3FA0 offset 24px behind the 72px title.",
			"Poster C — full-bleed statement: a 44px centred statement with a 96px numeral at the edge of the gradient."
		],
		motifs: [
			"radial-rays",
			"nested-polygons",
			"polygon-mesh"
		],
		signature: "A launch gradient with a 96px version numeral as the only ornament.",
		composition_cycle: [
			"hero",
			"full-bleed",
			"quote",
			"layered",
			"editorial-split",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"accent",
			"inverse",
			"base",
			"base"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 2,
			max_same_composition_run: 1
		},
		decoration: [
			"Version numeral: 96px latin face in accent at 30% opacity, top-right of feature pages only.",
			"Feature cards: #272052 fill, 1px rgba(240,239,255,0.18) border, 8px radius, 28px padding.",
			"Eyebrow: 14px uppercase with 0.22em tracking in accent #B6C2FF.",
			"Divider: 1px rgba(240,239,255,0.2) on dark, #E3DFFF on light.",
			"Page number bottom-right at 12px; the release label bottom-left at 12px in tracking."
		],
		avoid: [
			"No neon, glow or confetti.",
			"No more than two gradient pages.",
			"No body copy on the gradient field."
		],
		image_treatment: "Product UI on dark with 12px radius frames, 1px light borders and no reflections. Generative art is allowed only as an 8% accent light streak, never a scene illustration.",
		gradients: [{
			name: "Indigo Bliss",
			angle: 150,
			stops: [
				"#171334",
				"#2B2470",
				"#4338CA"
			],
			group: "base",
			max_pages: 2,
			note: "Cover and closing only; a re-toned uiGradients Purple Bliss. White text; solid #171334 fallback; body copy never sits on the gradient."
		}],
		layout_notes: {
			hero: "Launch gradient; 72px title lower-left, 96px version numeral top-right, one 26px date line; no cards.",
			"editorial-split": "Dark field: claim left, one feature card right with three 18px bullet rows; accent only on the card title.",
			"asymmetric-split": "8fr/4fr; the right rail is a version timeline of three 1px rules with 14px labels.",
			process: "A horizontal four-step rail with 32px numbers and 1px connectors; the live step uses accent text and a 2px underline.",
			layered: "Three feature cards on repeat(3,1fr) with 24px gaps on the dark surface; one card raised by z-index only.",
			"data-focus": "One 96px adoption number left and a 3-row release table right; solid dark field, no gradient.",
			quote: "One 56px promise centred with an accent version chip above and a 16px tracked attribution below.",
			"full-bleed": "Light inverse page #F3F1FF with a 240px version letter at 6% and a 44px section title.",
			closing: "Launch gradient; 56px ask, a small version numeral, one 1px white rule; no logo lockup."
		}
	},
	{
		id: "amber-academy",
		name: "琥珀课堂",
		concept: "Workshop chalk",
		audience_effect: "Learners follow one numbered step at a time without losing the thread",
		scenes: [
			"培训",
			"工作坊",
			"新人上手"
		],
		palette_source: "Color Hunt honey/amber set; cover wash adapted from uiGradients “Sun on the Horizon”",
		palette: {
			background: ["#FDF9EE", "#221505"],
			surface: ["#F7EDD4", "#3A2609"],
			accent: "#9C5209",
			accent_inverted: "#F5C45E",
			text: ["#2B1B08", "#FDF9EE"]
		},
		typography: {
			display: {
				family: "DengXian",
				weight: 700
			},
			body: {
				family: "DengXian",
				weight: 400
			},
			latin: {
				family: "Arial",
				weight: 700
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "0em",
			label_tracking: "0.14em",
			body_tracking: "0.01em",
			label_case: "upper",
			numerals: "tabular",
			measure: "32-40 CJK characters per line at 24px/1.65; steps stay under three lines"
		},
		poster_moves: [
			"Poster A — workshop poster: a 200px session number with a 32px step chip, the title at 44px.",
			"Poster B — vertical steps: three 32px chips down the left margin, a 72px title on the right.",
			"Poster C — ghost chalk: a 160px word in the surface colour behind a 64px title."
		],
		motifs: [
			"halftone-dots",
			"common-shapes",
			"dot-matrix"
		],
		signature: "Numbered chips made from a single honey gradient, never rainbow colours.",
		composition_cycle: [
			"hero",
			"process",
			"process",
			"editorial-split",
			"data-focus",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"base",
			"base",
			"base",
			"inverse"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 3,
			max_same_composition_run: 2
		},
		decoration: [
			"Step chips: 32px rounded squares (8px radius) filled with the honey gradient and a 16px numeral in #2B1B08.",
			"Step cards: #F7EDD4 fill, 1px #E7D3A6 border, 12px radius, 24px padding; at most three per page.",
			"Progress: a 1px rail with a 2px amber segment marking the current step.",
			"Page number bottom-right at 12px; the workshop title bottom-left at 12px in tracking.",
			"Section labels at 16px in accent, never inside a pill."
		],
		avoid: [
			"No clip-art icons, emoji or rainbow palettes.",
			"No more than three step cards per page.",
			"No gradient on step cards; the gradient belongs to the cover only."
		],
		image_treatment: "Hands, tools and whiteboards as 4:3 crops with a 12px radius, warmed with a 6% amber overlay. Generated illustrations must be line-only in a single ink colour.",
		gradients: [{
			name: "Sun on the Horizon",
			angle: 160,
			stops: ["#FDF9EE", "#FAE8BE"],
			group: "base",
			max_pages: 1,
			note: "Cover only; a pale re-tone of uiGradients Sun on the Horizon. Solid #FDF9EE fallback; dark text stays #2B1B08."
		}],
		layout_notes: {
			hero: "Honey paper gradient cover; 72px title, one 26px promise, and a 32px step chip showing the session number.",
			"editorial-split": "Instruction left at 24px/1.65, worked example right in a 12px-radius card; one chip labels the step.",
			"asymmetric-split": "7fr/5fr; the right column is a 3-step checklist with 32px chips and no card around the list.",
			process: "Two consecutive step pages are expected: three to four chips per page on a 1px rail, cards only for the worked example.",
			layered: "Two step cards offset by 24px; the front card is the exercise and the back card the answer key.",
			"data-focus": "A before/after table at 20px with one 72px improvement number above it; no chart chrome.",
			quote: "A 44px learner takeaway left with a 16px attribution and one chip as the only ornament.",
			"full-bleed": "Inverse #221505 field with honey numerals at 8% and a 44px section title.",
			closing: "Flat #FDF9EE field, 56px ask, one chip with the next session date; no gradient."
		}
	},
	{
		id: "crimson-brief",
		name: "绯红简报",
		concept: "Crimson brief",
		audience_effect: "One proposition, one number, one deadline, stated with heat",
		scenes: [
			"营销提案",
			"立项申请",
			"一页纸决策"
		],
		palette_source: "Tailwind rose with a closing gradient adapted from uiGradients “Crimson Tide”",
		palette: {
			background: ["#FFFDFC", "#35060F"],
			surface: ["#FCEDEF", "#52101F"],
			accent: "#B3163F",
			accent_inverted: "#FFA3B8",
			text: ["#33101B", "#FFF1F3"]
		},
		typography: {
			display: {
				family: "Microsoft YaHei",
				weight: 700
			},
			body: {
				family: "Microsoft YaHei",
				weight: 400
			},
			latin: {
				family: "Arial",
				weight: 700
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "-0.015em",
			label_tracking: "0.18em",
			body_tracking: "0.01em",
			label_case: "upper",
			numerals: "tabular",
			measure: "28-36 CJK characters per line; one proposition per page"
		},
		poster_moves: [
			"Poster A — one word: the proposition at 200px with the 6px crimson bar, no body copy, and the deadline label rotated −5°.",
			"Poster B — huge number: a 240px figure with the 44px ask below and the 16px deadline at the bottom.",
			"Poster C — type over block: a 72px title overlapping a 45%-width rose block, text above the block."
		],
		motifs: [
			"radial-rays",
			"concentric-circles",
			"wave-texture"
		],
		signature: "One proposition, one number, one deadline, stated in crimson.",
		composition_cycle: [
			"hero",
			"quote",
			"data-focus",
			"editorial-split",
			"asymmetric-split",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"inverse",
			"base",
			"base",
			"inverse"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 2,
			max_same_composition_run: 1
		},
		decoration: [
			"Proposition bar: a 6x120px crimson rule left of the proposition, one per deck.",
			"One number: 96px latin tabular in accent, with only a 24px unit beside it.",
			"Deadline: 14px uppercase with 0.18em tracking bottom-left; the only red text on light pages.",
			"Cards: #FCEDEF fill with a 1px #F3D3D8 border and a 12px radius; at most two per page.",
			"Page number bottom-right at 12px in #8A5A63."
		],
		avoid: [
			"No multiple reds; one crimson and one rose tint only.",
			"No more than one 96px number per page.",
			"No gradient behind body copy."
		],
		image_treatment: "One full-bleed duotone photograph per deck maximum, toned to crimson and near-black. Otherwise no imagery; in this theme the type is the image, so generated textures are not allowed.",
		gradients: [{
			name: "Crimson Dusk",
			angle: 145,
			stops: [
				"#35060F",
				"#7A0F26",
				"#B3163F"
			],
			group: "inverse",
			max_pages: 2,
			note: "Closing and one quote page only; a re-toned uiGradients Crimson Tide. White text; solid #35060F fallback."
		}],
		layout_notes: {
			hero: "White field with a 72px title and the deadline as one 16px tracked line below; a single 6px crimson bar.",
			"editorial-split": "Claim left at 44px with the proposition bar, evidence right as three 1px-ruled rows; no cards.",
			"asymmetric-split": "7fr/5fr; the right column is a 96px number with a 24px unit, and everything else is text.",
			process: "Three decisive moves as a numbered vertical list with 32px numerals and 1px rules; no chips, no cards.",
			layered: "Two surface cards (#FCEDEF) stacked with a 24px offset; the front card carries the ask.",
			"data-focus": "Exactly one 96px figure with a 16px label above and a 14px source below; no chart, no table.",
			quote: "The core proposition at 56px beside the 6px bar, attribution at 16px, and 60% negative space.",
			"full-bleed": "Crimson gradient field at the midpoint; 44px section title in white with one hairline.",
			closing: "Crimson gradient field with a 56px ask, a 16px tracked deadline and one 1px white rule; no logo lockup."
		}
	},
	{
		id: "fluent-azure",
		name: "流蓝企业",
		concept: "Fluent azure",
		audience_effect: "An enterprise audience recognizes a governed, reviewable proposal",
		scenes: [
			"企业汇报",
			"客户方案",
			"招标应答"
		],
		palette_source: "Microsoft Fluent 2 brandWeb 10/30/80/160; section field adapted from uiGradients “Royal Blue”",
		palette: {
			background: ["#FFFFFF", "#04223A"],
			surface: ["#EDF4FC", "#0B3F63"],
			accent: "#0F6CBD",
			accent_inverted: "#9FD0F5",
			text: ["#071A2E", "#EAF4FF"]
		},
		typography: {
			display: {
				family: "Microsoft YaHei",
				weight: 700
			},
			body: {
				family: "Microsoft YaHei",
				weight: 400
			},
			latin: {
				family: "Segoe UI",
				weight: 700
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "-0.01em",
			label_tracking: "0.12em",
			body_tracking: "0.01em",
			label_case: "upper",
			numerals: "tabular",
			measure: "32-40 CJK characters per line; headings at weight 600 rather than 700"
		},
		poster_moves: [
			"Poster A — azure poster: 72px title, a 240px scope number, and the 8px band along the bottom.",
			"Poster B — indented title: a two-line 72px title with a 96px indent and a 1px rule; band below.",
			"Poster C — ghost band: a 160px word in #D3E4F5 behind a 64px title, band along the bottom."
		],
		motifs: [
			"square-grid",
			"hud-lines",
			"polygon-mesh"
		],
		signature: "An 8px azure section band along the bottom edge of every section page.",
		composition_cycle: [
			"hero",
			"editorial-split",
			"layered",
			"process",
			"data-focus",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"inverse",
			"base",
			"inverse",
			"base"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 2,
			max_same_composition_run: 1
		},
		decoration: [
			"Section band: an 8px accent strip along the bottom edge on section pages only.",
			"Cards: #EDF4FC fill, 1px #D3E4F5 border, 8px radius, 24px padding, 24px gaps.",
			"Radii only 4, 8 and 12px; spacing on a 4px base.",
			"Links and labels at 16px in accent #0F6CBD; no underlines except links.",
			"Page number bottom-right at 12px in #5C7188."
		],
		avoid: [
			"No heavy shadows or glossy gradients; Fluent is flat and governed.",
			"No more than three cards per row.",
			"No gradient outside section and closing pages."
		],
		image_treatment: "Enterprise photography in cool daylight at 16:9; product UI at 16:10 with a 1px #D3E4F5 frame. Generative imagery is not part of the Fluent language.",
		gradients: [{
			name: "Royal Azure",
			angle: 155,
			stops: [
				"#04223A",
				"#0A4A78",
				"#0F6CBD"
			],
			group: "inverse",
			max_pages: 2,
			note: "Section and closing fields only; a re-toned uiGradients Royal Blue. White text; solid #04223A fallback."
		}],
		layout_notes: {
			hero: "Title left at 72px with the section band along the bottom and one 26px scope line; no imagery.",
			"editorial-split": "Proposal claim left, a scope card right with three 18px rows, a 24px gap and a 1px border.",
			"asymmetric-split": "8fr/4fr; the right rail is a milestone list with 1px rules and 14px dates.",
			process: "A four-step horizontal rail with 32px numbers and 1px connectors; the current step uses accent text.",
			layered: "Three scope cards on repeat(3,1fr) with 24px gaps; one is a number, one a risk, one a date.",
			"data-focus": "A milestone table with a 1px header rule and one 88px number above it in the latin face.",
			quote: "A 44px stakeholder line left, a 16px attribution, and the section band as the only ornament.",
			"full-bleed": "Royal Blue gradient section field with a 44px section title bottom-left and an 8px band at the bottom.",
			closing: "Royal Blue gradient field with a 56px ask, one 16px contact line and the 8px band."
		}
	},
	{
		id: "moss-annual",
		name: "苔绿年报",
		concept: "Annual moss",
		audience_effect: "Stakeholders read steady, compounding movement instead of a spike",
		scenes: [
			"年度报告",
			"ESG 披露",
			"长期规划"
		],
		palette_source: "Color Hunt sage/forest set; cover wash adapted from uiGradients “Sage Persuasion” / “Moss”",
		palette: {
			background: ["#F7F9F1", "#14200F"],
			surface: ["#E8EEDB", "#223418"],
			accent: "#3F6B2E",
			accent_inverted: "#A9D48C",
			text: ["#1B2614", "#F1F5E8"]
		},
		typography: {
			display: {
				family: "Noto Sans SC",
				weight: 700
			},
			body: {
				family: "Noto Sans SC",
				weight: 400
			},
			latin: {
				family: "Arial",
				weight: 700
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "-0.01em",
			label_tracking: "0.16em",
			body_tracking: "0.01em",
			label_case: "upper",
			numerals: "tabular",
			measure: "32-40 CJK characters per line; charts carry an explicit unit and year"
		},
		poster_moves: [
			"Poster A — annual poster: a 240px year numeral at 5% ink, a 72px title offset 48px.",
			"Poster B — vertical year: 2026 set one digit per line in a 1em column, the 72px title to its right.",
			"Poster C — ghost growth: bilingual ghost “ANNUAL / 年报” at 120px and 8% ink behind the 64px title."
		],
		motifs: [
			"contour-lines",
			"wave-texture",
			"dot-matrix"
		],
		signature: "A 240px year numeral watermark on the cover, set in the latin face at 4% ink.",
		composition_cycle: [
			"hero",
			"data-focus",
			"editorial-split",
			"layered",
			"process",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"base",
			"base",
			"inverse",
			"base"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 2,
			max_same_composition_run: 1
		},
		decoration: [
			"Year watermark: a 240px latin numeral at 4% ink on the cover; no other oversized type.",
			"Long-horizon charts: 1px #D3DDC5 grid rules, one accent line, no fills except a 12% accent band.",
			"Data cards: #E8EEDB fill, 1px #D3DDC5 border, 8px radius; figures in #3F6B2E.",
			"Page number bottom-right at 12px in #616E56; reporting period bottom-left at 12px.",
			"Section labels at 16px in accent, set on one line."
		],
		avoid: [
			"No leaf or flower clip-art, no eco icons, no gradients on data pages.",
			"No more than one chart per page.",
			"No accent fill larger than a 12% band."
		],
		image_treatment: "Landscape and material photography at 3:2 with a 1px frame, desaturated 15% and warmed slightly. Generated imagery is not allowed; the data is the visual.",
		gradients: [{
			name: "Sage Wash",
			angle: 165,
			stops: ["#F7F9F1", "#E7EED8"],
			group: "base",
			max_pages: 2,
			note: "Cover and one section page only; a pale re-tone of uiGradients Sage Persuasion. Solid #F7F9F1 fallback; dark text."
		}],
		layout_notes: {
			hero: "Sage gradient field with a 72px title left, a 240px year numeral watermark right at 4%, and the reporting period at 16px.",
			"editorial-split": "Commitment left at 44px, measured result right as a 3-row table; no card around the table.",
			"asymmetric-split": "8fr/4fr; the right rail is a long-horizon sparkline drawn with 1px rules and one accent line.",
			process: "Three stages as a horizontal timeline with 32px numerals and a 1px rail; one accent segment marks the current year.",
			layered: "Three period cards on one baseline with 8px radii, figures in accent and 24px gaps.",
			"data-focus": "A multi-year comparison table first, with one 88px compound number above it in the latin face; no pie charts.",
			quote: "A 44px stakeholder line centred between 1px rules above and below, attribution at 16px.",
			"full-bleed": "Inverse forest #14200F field with a 240px year numeral at 6% white and a 44px section title.",
			closing: "Flat sage field, 56px ask, the year at 16px in tracking and one 1px rule; no gradient."
		}
	},
	{
		id: "techwear-signal",
		name: "机能信号",
		concept: "Industrial techwear poster",
		audience_effect: "The room reads a hard-edged industrial poster: three stacked layers, one yellow signal, and no ornament that does not carry information",
		scenes: [
			"潮流新品发布",
			"品牌视觉提案",
			"活动主视觉",
			"机能产品介绍"
		],
		palette_source: "Industrial graphic / techwear poster reference: warning yellow #F5D400, ink black #0A0A0A and paper white #F2F0E8; flat colours only, no gradient",
		palette: {
			background: ["#F2F0E8", "#0A0A0A"],
			surface: ["#F5D400", "#1B1B1B"],
			accent: "#111111",
			accent_inverted: "#F5D400",
			text: ["#111111", "#F2F0E8"]
		},
		typography: {
			display: {
				family: "Microsoft YaHei",
				weight: 900
			},
			body: {
				family: "Microsoft YaHei",
				weight: 400
			},
			latin: {
				family: "Arial",
				weight: 900
			},
			code: {
				family: "DejaVu Sans",
				weight: 400
			}
		},
		type_treatment: {
			display_tracking: "-0.04em",
			label_tracking: "0.18em",
			body_tracking: "0.01em",
			label_case: "upper",
			numerals: "tabular",
			measure: "28-36 CJK characters per line; body copy stays a short 2-4 line block"
		},
		poster_moves: [
			"Poster A — cropped mega type: a 240px index numeral or headline bled off the top or right edge by 15%, with a 12px coordinate label pinned to its baseline.",
			"Poster B — yellow slab collage: a 72px title stacked over a 45%-width signal-yellow block and a halftone photo strip, the block offset 24px down-left.",
			"Poster C — barcode footer: a 160px figure top-left, three 12px coordinate labels down the right edge, and a barcode strip along the bottom 72px.",
			"Poster D — stencil stack: three lines of 64-96px type overlapping a square-grid field and a checkerboard band, with one arrow pointing into the number."
		],
		motifs: [
			"halftone-dots",
			"square-grid",
			"barcode",
			"checkerboard"
		],
		signature: "三层叠印：L1 纸白底 + 1px 网格与定位十字；L2 信号黄块面 + 黄黑双色调照片与半调/棋盘格条带；L3 裁切超大标题、240px 索引数字、12-16px 坐标微标签、箭头与条码。",
		composition_cycle: [
			"hero",
			"editorial-split",
			"asymmetric-split",
			"process",
			"layered",
			"data-focus",
			"quote",
			"full-bleed",
			"closing"
		],
		background_cycle: [
			"base",
			"base",
			"inverse",
			"base",
			"base",
			"base",
			"inverse",
			"base",
			"inverse",
			"base",
			"accent"
		],
		rhythm_limits: {
			max_grouped_frame_slides: 2,
			max_same_composition_run: 1
		},
		decoration: [
			"L1 底层：纸白 #F2F0E8 或墨黑 #0A0A0A 底，80px 一格 1px 网格线（浅底 rgba(17,17,17,0.10)，深底 rgba(242,240,232,0.12)），四角 12px 定位十字与页边刻度，全部压在内容层之下。",
			"L2 中层：信号黄 #F5D400 直角块面（无圆角、无阴影）承载标题或关键数字，最多占页宽 55%；照片做黄黑双色调或高对比黑白，边缘贴 8px 半调网点或 24px 棋盘格条带。",
			"L3 前层：64-120px 微软雅黑 900 超大标题，字距 -0.04em，允许裁切出页；240px 索引数字置左上或右侧（opacity 0.12-1）；12-16px 坐标微标签（如 \"SEC.02 / 34.05N 118.24W\"）只贴页边；箭头与条码条收尾。",
			"色彩纪律：纸白与墨黑压底，信号黄只做块面与反色强调，正文与微标签始终用墨黑或纸白；每页信号黄块面不超过两块。",
			"页脚：左下 12px 坐标标签，右下 12px 页码；条码条只出现在页脚或侧边栏，高度不超过 120px。"
		],
		avoid: [
			"No Swiss International Style minimalism: keep the grid, halftone, collage and high-contrast slabs; do not turn this into a clean white poster.",
			"No rounded cards, soft shadows, glassmorphism or colour gradients; every slab is square-cornered and flat.",
			"No extra hues or pastel tints: only paper white, ink black, signal yellow and their opacities.",
			"No halftone or checkerboard behind body copy; textures hug edges, slabs and photo bands only.",
			"No more than two 240px-class numerals on one page, and never overlap a mega title with a micro-label."
		],
		image_treatment: "Photos as yellow-black duotone (#F5D400 / #0A0A0A) or hard-contrast black and white, hard-cropped square corners, with an 8px halftone dot field or checkerboard band. Body copy never sits on a photo; use an 85% ink or paper scrim.",
		gradients: [],
		layout_notes: {
			hero: "L1 纸白底 + 1px 网格与四角定位十字；L2 左侧 45% 信号黄块面压一张半调双色调照片；L3 120px 裁切标题压块面左上，右侧 240px 索引数字，页脚条码。",
			"editorial-split": "L1 网格底线；L2 右栏 40% 信号黄块面放三条证据，下沿贴棋盘格条；L3 左栏 56px 标题 + 12px 坐标标签，正文墨黑 20px。",
			"asymmetric-split": "L1 网格 + 右侧 1px 刻度尺；L2 窄栏信号黄块面只放一个 96px 数字；L3 宽栏 64px 标题与 16px 微标签，对比行共享基线。",
			process: "L1 纸白底 + 水平 1px 导轨；L2 四个直角步骤块，当前步用信号黄 #F5D400 块面，其余纸白描边；L3 32px 序号、20px 步骤名与 12px 坐标标签。",
			layered: "L1 网格底；L2 三张直角纸白/墨黑块面错位 24px 叠放，最上层为信号黄块面；L3 每张块面一个 48px 标题与 12px 编号，边缘用半调条带收口。",
			"data-focus": "L1 纸白底 + 网格；L2 顶部信号黄通栏条放核心数字；L3 左侧 96px 指标 + 右侧三行数据表（1px 行线、tabular 数字），页脚条码。",
			quote: "L1 墨黑底 + 低透明网格与定位十字；L2 左上 160px 信号黄引号块面或半调条带；L3 56px 纸白引文 + 16px 黄色署名与 12px 坐标标签。",
			"full-bleed": "L1 墨黑整版底 + 1px 网格；L2 一张满版黄黑双色调照片或信号黄斜切块面；L3 240px 纸白/黄色章节数字压照片边缘，44px 标题底部左对齐。",
			closing: "L1 墨黑 #111111 底 + 低透明网格；L2 底部 45% 信号黄块面；L3 56px 纸白行动号召、16px 黄色日期与页脚条码，无照片。"
		}
	}
];
//#endregion
//#region src/slide-taxonomy.ts
/**
* Slide taxonomy shared by the outline schema, the art direction schema and the
* built-in theme library. It lives in its own module because all three need it:
* keeping it in `outline.ts` made `outline.ts -> themes.ts -> outline.ts` a
* cycle, which breaks the moment any of those modules is loaded first.
*/
const SLIDE_TYPES = [
	"cover",
	"agenda",
	"section",
	"content",
	"comparison",
	"timeline",
	"process",
	"data",
	"quote",
	"summary",
	"ending"
];
const SLIDE_LAYOUTS = [
	"cover",
	"center",
	"title-content",
	"split",
	"two-column",
	"three-column",
	"grid",
	"hero-image",
	"image-left",
	"image-right",
	"timeline-horizontal",
	"timeline-vertical",
	"process-horizontal",
	"process-vertical",
	"chart-focus",
	"quote-focus",
	"full-bleed",
	"closing"
];
/**
* Which layouts can carry which slide roles. A layout that appears here for the
* wrong role is rejected before anything is rendered, so this table is the
* single authority behind both the schema and the model-facing layout guide.
*/
const SLIDE_TYPE_LAYOUTS = {
	cover: ["cover"],
	center: [
		"cover",
		"section",
		"quote",
		"ending"
	],
	"title-content": [
		"agenda",
		"content",
		"summary"
	],
	split: [
		"content",
		"comparison",
		"data"
	],
	"two-column": [
		"agenda",
		"content",
		"comparison",
		"data",
		"summary"
	],
	"three-column": [
		"agenda",
		"content",
		"summary"
	],
	grid: [
		"agenda",
		"content",
		"data",
		"summary"
	],
	"hero-image": [
		"cover",
		"section",
		"content"
	],
	"image-left": ["content", "quote"],
	"image-right": ["content", "quote"],
	"timeline-horizontal": ["timeline"],
	"timeline-vertical": ["timeline"],
	"process-horizontal": ["process"],
	"process-vertical": ["process"],
	"chart-focus": ["data"],
	"quote-focus": ["quote"],
	"full-bleed": [
		"cover",
		"section",
		"quote",
		"ending"
	],
	closing: ["ending"]
};
/** Slide roles that may legitimately carry no visible content item. */
const CONTENT_OPTIONAL_TYPES = [
	"cover",
	"section",
	"ending"
];
/** Slide roles whose layout must be compatible with an ordered point sequence. */
const SEQUENCED_TYPES = ["timeline", "process"];
//#endregion
//#region src/outline.ts
const noMarkup = (value) => !/[\r\n]/u.test(value) && !/<\/?[a-z][^>]*>/iu.test(value);
function cleanString(max, multiline = false) {
	return z.string().transform((value) => value.normalize("NFC").trim()).pipe(z.string().refine((value) => [...value].length >= 1 && [...value].length <= max, `must contain 1..${max} Unicode code points`).refine((value) => multiline || noMarkup(value), "must not contain newlines or HTML"));
}
function safeReference(max) {
	return cleanString(max).refine((value) => {
		try {
			const url = new URL(value);
			return (url.protocol === "http:" || url.protocol === "https:") && url.username === "" && url.password === "";
		} catch {
			if (isAbsolute(value) || value.includes("\\")) return false;
			return value.split("/").every((segment) => segment !== ".." && segment !== "." && segment.length > 0);
		}
	}, "must be a public HTTP(S) URL or safe workspace-relative path");
}
const Point = z.strictObject({
	kind: z.literal("point"),
	text: cleanString(180),
	label: cleanString(40).optional(),
	group: cleanString(40).optional(),
	level: z.union([z.literal(1), z.literal(2)]).default(1),
	emphasis: z.boolean().default(false)
});
const Data = z.strictObject({
	kind: z.literal("data"),
	label: cleanString(60),
	value: z.union([z.number().finite(), cleanString(40)]),
	unit: cleanString(20).optional(),
	source: safeReference(500).optional(),
	note: cleanString(120).optional(),
	group: cleanString(40).optional(),
	emphasis: z.boolean().default(false)
});
const Image = z.strictObject({
	kind: z.literal("image"),
	role: z.enum([
		"hero",
		"supporting",
		"background",
		"portrait",
		"logo",
		"diagram"
	]),
	intent: cleanString(160),
	query: cleanString(160).optional(),
	asset: safeReference(240).optional(),
	caption: cleanString(120).optional(),
	group: cleanString(40).optional()
}).superRefine((item, context) => {
	if (item.query === void 0 === (item.asset === void 0)) context.addIssue({
		code: "custom",
		message: "image requires exactly one of query or asset"
	});
	if (item.role === "background" && item.caption !== void 0) context.addIssue({
		code: "custom",
		path: ["caption"],
		message: "background images cannot have captions"
	});
});
const Chart = z.strictObject({
	kind: z.literal("chart"),
	chart_type: z.enum([
		"bar",
		"line",
		"area",
		"pie",
		"donut",
		"scatter",
		"bubble",
		"radar",
		"waterfall",
		"funnel",
		"heatmap",
		"table"
	]),
	subject: cleanString(120),
	data_ref: safeReference(240).optional(),
	takeaway: cleanString(180),
	group: cleanString(40).optional()
});
const Note = z.strictObject({
	kind: z.literal("note"),
	purpose: z.enum(["speaker", "production"]),
	text: cleanString(500, true)
});
const OutlineContentItemSchema = z.discriminatedUnion("kind", [
	Point,
	Data,
	Image,
	Chart,
	Note
]);
const Style = z.strictObject({
	layout: z.enum(SLIDE_LAYOUTS),
	background: z.enum([
		"light",
		"dark",
		"accent",
		"image"
	]),
	accent: z.string().regex(/^#[0-9A-Fa-f]{6}$/u).transform((value) => value.toUpperCase()),
	title_font: cleanString(80),
	body_font: cleanString(80),
	visual_direction: cleanString(200)
});
const Slide = z.strictObject({
	page: z.number().int().min(1).max(60),
	type: z.enum(SLIDE_TYPES),
	title: cleanString(80),
	content: z.array(OutlineContentItemSchema).max(12),
	style: Style
}).superRefine((slide, context) => {
	const visible = slide.content.filter((item) => item.kind !== "note");
	const notes = slide.content.filter((item) => item.kind === "note");
	if (visible.length > 8) context.addIssue({
		code: "custom",
		path: ["content"],
		message: "a slide can contain at most 8 visible items"
	});
	if (notes.length > 2) context.addIssue({
		code: "custom",
		path: ["content"],
		message: "a slide can contain at most 2 notes"
	});
	if (![...CONTENT_OPTIONAL_TYPES].includes(slide.type) && visible.length === 0) context.addIssue({
		code: "custom",
		path: ["content"],
		message: `${slide.type} requires at least one visible item`
	});
	const titleLimit = slide.type === "cover" ? 80 : 60;
	if ([...slide.title].length > titleLimit) context.addIssue({
		code: "custom",
		path: ["title"],
		message: `${slide.type} title exceeds ${titleLimit} code points`
	});
	if (!SLIDE_TYPE_LAYOUTS[slide.style.layout].includes(slide.type)) context.addIssue({
		code: "custom",
		path: ["style", "layout"],
		message: `${slide.style.layout} is incompatible with ${slide.type}`
	});
	const images = slide.content.filter((item) => item.kind === "image");
	const backgrounds = images.filter((item) => item.role === "background");
	if (slide.style.background === "image" && backgrounds.length !== 1) context.addIssue({
		code: "custom",
		path: ["content"],
		message: "image background requires exactly one background image item"
	});
	if (slide.style.background !== "image" && backgrounds.length > 0) context.addIssue({
		code: "custom",
		path: ["content"],
		message: "background image item requires style.background=image"
	});
	if ([
		"hero-image",
		"image-left",
		"image-right"
	].includes(slide.style.layout) && images.every((item) => item.role === "background")) context.addIssue({
		code: "custom",
		path: ["content"],
		message: `${slide.style.layout} requires a non-background image`
	});
	const charts = slide.content.filter((item) => item.kind === "chart");
	if (slide.style.layout === "chart-focus" && charts.length !== 1) context.addIssue({
		code: "custom",
		path: ["content"],
		message: "chart-focus requires exactly one chart"
	});
	if (slide.type === "data" && slide.style.layout !== "chart-focus" && charts.length > 2) context.addIssue({
		code: "custom",
		path: ["content"],
		message: "data slides allow at most two charts"
	});
	for (const [index, chart] of slide.content.entries()) {
		if (chart.kind !== "chart" || chart.data_ref !== void 0) continue;
		const dataReady = slide.content.some((item) => item.kind === "data");
		const pending = slide.content.some((item) => item.kind === "note" && item.purpose === "production" && /(?:待补.*数据|data.*pending)/iu.test(item.text));
		if (!dataReady && !pending) context.addIssue({
			code: "custom",
			path: [
				"content",
				index,
				"data_ref"
			],
			message: "chart without data_ref requires a data item or explicit pending-data production note"
		});
	}
	if (slide.type === "comparison") {
		if (new Set(visible.flatMap((item) => "group" in item && item.group !== void 0 ? [item.group] : [])).size < 2) context.addIssue({
			code: "custom",
			path: ["content"],
			message: "comparison requires at least two explicit groups"
		});
	}
	if (SEQUENCED_TYPES.includes(slide.type)) {
		const points = slide.content.filter((item) => item.kind === "point").length;
		if (points < 3 || points > 8) context.addIssue({
			code: "custom",
			path: ["content"],
			message: `${slide.type} requires 3..8 point items`
		});
	}
});
const PptOutlineSchema = z.array(Slide).min(1).max(60).superRefine((slides, context) => {
	slides.forEach((slide, index) => {
		if (slide.page !== index + 1) context.addIssue({
			code: "custom",
			path: [index, "page"],
			message: `page must be ${index + 1}`
		});
	});
});
/**
* Check that an authored outline and plan still belong to the theme they name.
* Selecting a theme and then using unrelated colours or fonts is the failure
* this catches: the deck reads as neither the theme nor the brief.
*/
function themeConformanceFindings(theme, outline, designPlan) {
	const findings = [];
	if (designPlan === void 0) findings.push(`THEME_PLAN_MISSING: theme ${theme.id} was selected but no art_direction was supplied, so nothing enforces the theme`);
	else for (const finding of themeFindingsForPlan(theme, designPlan)) findings.push(`${finding.code}: ${finding.message}`);
	const palette = /* @__PURE__ */ new Set([
		...theme.palette.background,
		...theme.palette.surface,
		...theme.palette.text,
		theme.palette.accent,
		theme.palette.accent_inverted
	]);
	const families = new Set(Object.values(theme.typography).map((role) => role.family));
	for (const slide of outline) {
		if (!palette.has(slide.style.accent)) findings.push(`THEME_ACCENT_DRIFT (page ${slide.page}): style.accent ${slide.style.accent} is not defined by theme ${theme.id}`);
		for (const [role, family] of [["title_font", slide.style.title_font], ["body_font", slide.style.body_font]]) if (!families.has(family)) findings.push(`THEME_FONT_DRIFT (page ${slide.page}, ${role}): ${family} is not one of theme ${theme.id} typography families`);
	}
	return findings;
}
function resolveTheme(themeId) {
	return validateTheme(findTheme(themeId));
}
function bodyText(slide) {
	const values = [];
	for (const item of slide.content) if (item.kind === "point") values.push(item.label ?? "", item.text);
	else if (item.kind === "data") values.push(item.label, String(item.value), item.unit ?? "", item.note ?? "");
	else if (item.kind === "image") values.push(item.caption ?? "", item.intent);
	else if (item.kind === "chart") values.push(item.subject, item.takeaway);
	return values.filter(Boolean).join(" ") || slide.title;
}
function resolveFontPlan(outline, designPlan, options) {
	if (options === void 0) return {
		outline,
		...designPlan === void 0 ? {} : { designPlan },
		warnings: []
	};
	const resolvedOutline = structuredClone(outline);
	const resolvedDesign = designPlan === void 0 ? void 0 : structuredClone(designPlan);
	const warnings = /* @__PURE__ */ new Set();
	for (const slide of resolvedOutline) {
		const title = resolveRegisteredFont(slide.style.title_font, slide.title, options.discovered, options.platform);
		const body = resolveRegisteredFont(slide.style.body_font, bodyText(slide), options.discovered, options.platform);
		slide.style.title_font = title.resolved.name;
		slide.style.body_font = body.resolved.name;
		if (title.warning !== void 0) warnings.add(`FONT_FALLBACK (page ${slide.page}, title): ${title.warning}`);
		if (body.warning !== void 0) warnings.add(`FONT_FALLBACK (page ${slide.page}, body): ${body.warning}`);
	}
	if (resolvedDesign !== void 0) {
		const samples = {
			display: resolvedOutline.map((slide) => slide.title).join(" "),
			body: resolvedOutline.map(bodyText).join(" "),
			latin: "AaZz09",
			code: "AaZz09_{}[]();"
		};
		for (const role of Object.keys(samples)) {
			const requested = resolvedDesign.typography[role].family;
			const resolved = resolveRegisteredFont(requested, samples[role], options.discovered, options.platform);
			resolvedDesign.typography[role].family = resolved.resolved.name;
			if (resolved.warning !== void 0) warnings.add(`FONT_FALLBACK (art_direction.${role}): ${resolved.warning}`);
		}
	}
	return {
		outline: resolvedOutline,
		...resolvedDesign === void 0 ? {} : { designPlan: resolvedDesign },
		warnings: [...warnings]
	};
}
function validatePptOutline(value) {
	const result = PptOutlineSchema.safeParse(value);
	if (result.success) return result.data;
	const issues = result.error.issues.map((issue) => ({
		path: issue.path,
		message: issue.message
	}));
	throw new PptError("PPT_OUTLINE_INVALID", `PPT outline validation failed: ${describeIssues(issues)}`, { details: { issues: issues.map((issue) => ({
		path: issue.path.join("."),
		message: issue.message
	})) } });
}
async function readOptionalFile(path) {
	try {
		return new Uint8Array(await readFile(path));
	} catch {
		return;
	}
}
async function restoreOptionalFile(path, content) {
	try {
		if (content === void 0) await rm(path, { force: true });
		else await atomicWriteFile(path, content, { overwrite: true });
	} catch {}
}
async function writePptOutline(workspace, artifactTitle, value, outputRoot = "ppt-output", signal, artDirection, fontResolution, themeId, artifactDir) {
	const validatedOutline = validatePptOutline(value);
	const validatedDesignPlan = artDirection === void 0 ? void 0 : validateArtDirection(artDirection, validatedOutline.length);
	const theme = themeId === void 0 ? void 0 : resolveTheme(themeId);
	const resolved = resolveFontPlan(validatedOutline, validatedDesignPlan, fontResolution);
	const outline = resolved.outline;
	const designPlan = resolved.designPlan;
	const reuseDirectory = artifactDir !== void 0 && artifactDir.trim().length > 0;
	if (!reuseDirectory && (artifactTitle === void 0 || artifactTitle.trim().length === 0)) throw new PptError("PPT_OUTLINE_INVALID", "ppt_outline requires artifact_title unless artifact_dir is supplied");
	const paths = reuseDirectory ? await prepareExistingArtifactDirectory(workspace, artifactDir.trim(), outputRoot) : await allocateArtifactDirectory(workspace, artifactTitle, outputRoot);
	const previous = reuseDirectory ? {
		outline: await readOptionalFile(paths.outline),
		designPlan: await readOptionalFile(paths.designPlan)
	} : void 0;
	try {
		await atomicWriteJson(paths.outline, outline, {
			signal,
			...reuseDirectory ? { overwrite: true } : {}
		});
		if (designPlan !== void 0) await atomicWriteJson(paths.designPlan, designPlan, {
			signal,
			...reuseDirectory ? { overwrite: true } : {}
		});
		else if (reuseDirectory) await rm(paths.designPlan, { force: true });
	} catch (error) {
		if (previous === void 0) await Promise.all([rm(paths.outline, { force: true }), rm(paths.designPlan, { force: true })]);
		else {
			await restoreOptionalFile(paths.outline, previous.outline);
			await restoreOptionalFile(paths.designPlan, previous.designPlan);
		}
		throw error;
	}
	const typeCounts = {};
	const fonts = /* @__PURE__ */ new Set();
	const blocking = [];
	for (const slide of outline) {
		typeCounts[slide.type] = (typeCounts[slide.type] ?? 0) + 1;
		fonts.add(slide.style.title_font);
		fonts.add(slide.style.body_font);
		if (slide.content.some((item) => item.kind === "chart" && item.data_ref === void 0 && !slide.content.some((other) => other.kind === "data"))) blocking.push(`page ${slide.page}: chart data is explicitly pending`);
	}
	if (designPlan !== void 0) for (const role of Object.values(designPlan.typography)) fonts.add(role.family);
	const themeFindings = theme === void 0 ? [] : themeConformanceFindings(theme, outline, designPlan);
	return {
		artifact_dir: workspaceRelative(workspace, paths.root),
		outline_path: workspaceRelative(workspace, paths.outline),
		...designPlan === void 0 ? {} : { design_plan_path: workspaceRelative(workspace, paths.designPlan) },
		design_status: designPlan === void 0 ? "legacy" : "directed",
		page_count: outline.length,
		type_counts: typeCounts,
		fonts: [...fonts].sort(),
		warnings: [
			...resolved.warnings,
			...designPlan === void 0 ? ["ART_DIRECTION_MISSING: legacy outline created without design-plan.json"] : artDirectionFindings(designPlan).map((finding) => `${finding.code}${finding.page === void 0 ? "" : ` (page ${finding.page})`}: ${finding.message}`),
			...themeFindings
		],
		blocking_warnings: blocking,
		...theme === void 0 ? {} : { theme: {
			id: theme.id,
			name: theme.name,
			palette_source: theme.palette_source,
			accent: theme.palette.accent,
			accent_inverted: theme.palette.accent_inverted,
			findings: themeFindings
		} }
	};
}
//#endregion
//#region src/html.ts
const LEAF_KINDS = /* @__PURE__ */ new Set([
	"text",
	"image",
	"shape",
	"svg",
	"table"
]);
/** `NodeFilter.SHOW_TEXT`, inlined so the walker call does not depend on the DOM library's globals. */
const SHOW_TEXT = 4;
const BLOCKED_ELEMENTS = /* @__PURE__ */ new Set([
	"SCRIPT",
	"IFRAME",
	"OBJECT",
	"EMBED",
	"FORM",
	"INPUT",
	"TEXTAREA",
	"SELECT",
	"VIDEO",
	"AUDIO",
	"CANVAS",
	"FOREIGNOBJECT"
]);
const ALLOWED_CSS_PREFIXES = [
	"width",
	"height",
	"min-",
	"max-",
	"box-sizing",
	"position",
	"top",
	"right",
	"bottom",
	"left",
	"display",
	"flex",
	"grid",
	"gap",
	"row-gap",
	"column-gap",
	"align-",
	"justify-",
	"place-",
	"order",
	"margin",
	"padding",
	"font",
	"line-height",
	"letter-spacing",
	"text-",
	"white-space",
	"word-break",
	"overflow",
	"color",
	"background",
	"border",
	"border-radius",
	"opacity",
	"z-index",
	"object-fit",
	"object-position",
	"list-style",
	"vertical-align",
	"transform",
	"transform-origin"
];
const BLOCKED_CSS = /(?:^|[;{])\s*(?:filter|animation|transition|clip-path|mask|mix-blend-mode|perspective|backdrop-filter|box-shadow)\s*:/imu;
const REMOTE_RESOURCE = /(?:url\s*\(\s*['"]?\s*(?:https?:|data:|javascript:|file:)|@import\b)/iu;
function cssProperties(css) {
	const result = /* @__PURE__ */ new Set();
	for (const match of css.matchAll(/(?:^|[;{])\s*([a-z-]+)\s*:/gimu)) result.add(match[1].toLowerCase());
	return [...result];
}
function localReference(value) {
	if (value.trim().length === 0 || value.includes("\0") || value.includes("\\") || isAbsolute(value)) return false;
	try {
		new URL(value);
		return false;
	} catch {}
	return value.split("/").every((segment) => segment !== ".." && segment !== ".");
}
const PPT_HTML_MAX_BYTES = 5242880;
async function validateDeckHtmlSource(workspace, artifactRoot, html, outlineLength, designPlan, strictDesign = false, fontDirs) {
	if (Buffer.byteLength(html) > 5242880) throw new PptError("PPT_RESOURCE_LIMIT", "HTML source exceeds 5 MiB");
	const { Window } = await import("happy-dom");
	const domWindow = new Window();
	domWindow.document.write(html);
	const document = domWindow.document;
	const issues = [];
	const unsupported = /* @__PURE__ */ new Set();
	const registryIndex = /* @__PURE__ */ new Map();
	for (const font of FONT_REGISTRY) {
		const canonical = fontKey(font.name);
		for (const key of fontNameKeys(font.name, ...font.aliases ?? [])) registryIndex.set(key, canonical);
	}
	const registryFontKeys = [...registryIndex.keys()];
	const usedFonts = /* @__PURE__ */ new Set();
	const primaryFonts = /* @__PURE__ */ new Set();
	const designFindings = designPlan === void 0 ? [] : artDirectionFindings(designPlan);
	for (const element of document.querySelectorAll("*")) {
		if (BLOCKED_ELEMENTS.has(element.tagName)) issues.push(`blocked element: ${element.tagName.toLowerCase()}`);
		for (const attribute of [...element.attributes]) {
			if (/^on/iu.test(attribute.name)) issues.push(`event handler attribute is blocked: ${attribute.name}`);
			if ([
				"src",
				"href",
				"xlink:href"
			].includes(attribute.name) && attribute.value.trim().length > 0) {
				if (!localReference(attribute.value)) issues.push(`non-local resource is blocked: ${attribute.value.slice(0, 120)}`);
			}
		}
	}
	const css = [...[...document.querySelectorAll("style")].map((style) => style.textContent ?? ""), ...[...document.querySelectorAll("[style]")].map((element) => element.getAttribute("style") ?? "")].map((block) => `${block};`).join("\n");
	if (REMOTE_RESOURCE.test(css)) issues.push("CSS contains a remote, data, script, or file resource");
	if (BLOCKED_CSS.test(css)) issues.push("CSS contains an unsupported effects or animation property");
	for (const property of cssProperties(css)) if (!ALLOWED_CSS_PREFIXES.some((prefix) => prefix.endsWith("-") ? property.startsWith(prefix) : property === prefix || property.startsWith(`${prefix}-`))) unsupported.add(property);
	if (unsupported.size > 0) issues.push(`unsupported CSS properties: ${[...unsupported].sort().join(", ")}`);
	for (const match of css.matchAll(/font-family\s*:\s*([^;}{]+)/gimu)) {
		const families = match[1].split(",").map((value) => value.trim().replace(/^['"]|['"]$/g, "")).filter(Boolean);
		if (families[0] !== void 0) primaryFonts.add(families[0]);
		for (const family of families) usedFonts.add(family);
	}
	const installed = fontDirs !== void 0 || [...usedFonts].some((family) => !fontNameMatches(registryFontKeys, family)) ? await listInstalledFontFamilies(fontDirs ?? []) : [];
	const installedKeys = fontNameKeys(...installed.flatMap((entry) => [entry.family, entry.postscriptName]));
	const fontFamilyIndex = new Map(registryIndex);
	for (const entry of installed) {
		const registeredKey = matchFontName(registryIndex.keys(), entry.family) ?? (entry.postscriptName === null ? void 0 : matchFontName(registryIndex.keys(), entry.postscriptName));
		const canonical = registeredKey === void 0 ? fontKey(entry.family) : registryIndex.get(registeredKey);
		for (const key of fontNameKeys(entry.family, entry.postscriptName)) if (!fontFamilyIndex.has(key)) fontFamilyIndex.set(key, canonical);
	}
	const canonicalFamilyKey = (name) => {
		const key = matchFontName(fontFamilyIndex.keys(), name);
		return key === void 0 ? fontKey(name) : fontFamilyIndex.get(key);
	};
	const installedNames = /* @__PURE__ */ new Set();
	for (const entry of installed) {
		installedNames.add(entry.family);
		for (const name of [entry.family, entry.postscriptName]) {
			if (name === null) continue;
			const registered = registeredFont(name);
			if (registered !== void 0) installedNames.add(registered.name);
		}
	}
	const allowedFontKeys = [.../* @__PURE__ */ new Set([...registryFontKeys, ...installedKeys])];
	for (const family of usedFonts) if (!fontNameMatches(allowedFontKeys, family)) issues.push(`unauthorized font: ${family}`);
	const slides = [...document.querySelectorAll(".ppt-slide[data-page]")];
	if (slides.length !== outlineLength) issues.push(`expected ${outlineLength} .ppt-slide elements, found ${slides.length}`);
	const ids = /* @__PURE__ */ new Set();
	slides.forEach((slide, index) => {
		if (slide.dataset.page !== String(index + 1)) issues.push(`slide ${index + 1} has non-contiguous data-page`);
		const planned = designPlan?.slides[index];
		if (planned !== void 0) {
			if (slide.dataset.artComposition !== planned.composition) issues.push(`page ${index + 1} data-art-composition must be ${planned.composition}`);
			if (slide.dataset.artDensity !== planned.density) issues.push(`page ${index + 1} data-art-density must be ${planned.density}`);
			if (slide.dataset.artBackground !== planned.background_role) issues.push(`page ${index + 1} data-art-background must be ${planned.background_role}`);
			const roleElements = [...slide.querySelectorAll("[data-art-role]")];
			for (const element of roleElements) if (!ART_ROLES.includes(element.dataset.artRole ?? "")) issues.push(`page ${index + 1} has invalid data-art-role: ${element.dataset.artRole ?? ""}`);
			const anchors = roleElements.filter((element) => element.dataset.artRole === "visual-anchor");
			if (planned.visual_anchor.kind === "none" && anchors.length !== 0) issues.push(`page ${index + 1} declares no visual anchor but HTML contains ${anchors.length}`);
			if (planned.visual_anchor.kind !== "none" && anchors.length !== 1) issues.push(`page ${index + 1} requires exactly one visual-anchor, found ${anchors.length}`);
			const frames = roleElements.filter((element) => element.dataset.artRole === "frame").length;
			if (planned.frame_policy === "none" && frames > 0) issues.push(`page ${index + 1} frame_policy=none but HTML contains frames`);
			if (planned.frame_policy === "single" && frames > 1) issues.push(`page ${index + 1} frame_policy=single but HTML contains ${frames} frames`);
			if (planned.frame_policy === "grouped" && frames < 2) designFindings.push({
				code: "ART_GROUPED_FRAMES_NOT_REALIZED",
				severity: "warning",
				message: "grouped frame policy is not visibly realized",
				page: index + 1
			});
		}
		const walker = document.createTreeWalker(slide, SHOW_TEXT);
		for (let node = walker.nextNode(); node !== null; node = walker.nextNode()) if ((node.textContent ?? "").trim().length > 0 && node.parentElement?.closest("[data-ppt-id][data-ppt-kind]") === null) {
			issues.push(`page ${index + 1} contains visible text outside a convertible leaf`);
			break;
		}
		for (const leaf of slide.querySelectorAll("[data-ppt-id], [data-ppt-kind]")) {
			const id = leaf.dataset.pptId;
			const kind = leaf.dataset.pptKind;
			if (id === void 0 || !/^[A-Za-z][A-Za-z0-9_.-]{0,79}$/u.test(id)) issues.push(`page ${index + 1} has invalid or missing data-ppt-id`);
			else if (ids.has(id)) issues.push(`duplicate data-ppt-id: ${id}`);
			else ids.add(id);
			if (kind === void 0 || !LEAF_KINDS.has(kind)) issues.push(`page ${index + 1} has invalid or missing data-ppt-kind`);
			if (leaf.querySelector("[data-ppt-id][data-ppt-kind]") !== null) issues.push(`${id ?? "unknown"} is not a leaf`);
			if (kind === "image" && leaf.tagName !== "IMG") issues.push(`${id ?? "unknown"} kind=image must be an img`);
			if (kind === "svg" && leaf.tagName !== "svg") issues.push(`${id ?? "unknown"} kind=svg must be an svg`);
			if (kind === "table" && leaf.tagName !== "TABLE") issues.push(`${id ?? "unknown"} kind=table must be a table`);
			const z = leaf.dataset.pptZ;
			if (z !== void 0 && (!/^-?\d+$/u.test(z) || Math.abs(Number(z)) > 1e4)) issues.push(`${id ?? "unknown"} has invalid data-ppt-z`);
		}
	});
	if (designPlan !== void 0) {
		const plannedFonts = new Set(Object.values(designPlan.typography).map((role) => role.family));
		const usedFamilyKeys = new Set([...usedFonts].map(canonicalFamilyKey));
		for (const family of plannedFonts) if (!usedFamilyKeys.has(canonicalFamilyKey(family))) designFindings.push({
			code: "ART_FONT_ROLE_UNUSED",
			severity: "warning",
			message: `planned font family ${family} is not declared in HTML CSS`
		});
		if (strictDesign) {
			for (const finding of designFindings) if (finding.severity === "warning") issues.push(`${finding.code}${finding.page === void 0 ? "" : ` page ${finding.page}`}: ${finding.message}`);
		}
	}
	const assetReferences = /* @__PURE__ */ new Set();
	for (const element of document.querySelectorAll("img[src], svg image[href], svg image[xlink\\:href]")) assetReferences.add(element.getAttribute("src") ?? element.getAttribute("href") ?? element.getAttribute("xlink:href") ?? "");
	for (const match of css.matchAll(/url\s*\(\s*['"]?([^'")]+)['"]?\s*\)/gimu)) assetReferences.add(match[1].trim());
	for (const ref of assetReferences) {
		if (!localReference(ref)) continue;
		try {
			if (!isPathInside(artifactRoot, await resolveWorkspacePath(workspace, join(artifactRoot, ref), {
				mustExist: true,
				kind: "file"
			}))) issues.push(`asset leaves artifact directory: ${ref}`);
		} catch {
			issues.push(`missing or invalid local asset: ${ref}`);
		}
	}
	domWindow.close();
	if (issues.length > 0) throw new PptError("HTML_CREATE_VALIDATION_FAILED", `HTML static validation failed: ${describeIssues(issues)}`, { details: { issues } });
	return {
		fonts: [...usedFonts].sort(),
		primaryFonts: [...primaryFonts].sort(),
		unsupported: [...unsupported].sort(),
		designFindings,
		allowedFonts: [.../* @__PURE__ */ new Set([...FONT_REGISTRY.map((font) => font.name), ...installed.map((entry) => entry.family)])].sort(),
		installedFonts: [...installedNames].sort(),
		installedFontKeys: [...new Set(installedKeys)].sort(),
		fontFamilyIndex
	};
}
async function createHtmlDeck(browser, owner, workspace, outlinePathInput, html, signal, designPlanPathInput, strictDesign = false, fontDirs) {
	throwIfAborted(signal);
	const outlinePath = await resolveWorkspacePath(workspace, outlinePathInput, {
		mustExist: true,
		kind: "file"
	});
	const artifactRoot = dirname(outlinePath);
	const outline = validatePptOutline(JSON.parse(await readFile(outlinePath, "utf8")));
	let designPlan;
	const planPath = await resolveWorkspacePath(workspace, designPlanPathInput ?? join(artifactRoot, "design-plan.json"));
	if (dirname(planPath) !== artifactRoot) throw new PptError("HTML_CREATE_INPUT_INVALID", "design plan must be in the same artifact directory as outline.json");
	try {
		designPlan = validateArtDirection(JSON.parse(await readFile(planPath, "utf8")), outline.length);
	} catch (error) {
		if (designPlanPathInput !== void 0 || error.code !== "ENOENT") throw error;
	}
	if (outline.some((slide) => slide.content.some((item) => item.kind === "chart" && item.data_ref === void 0 && !slide.content.some((other) => other.kind === "data")))) throw new PptError("HTML_CREATE_INPUT_INVALID", "outline still contains a chart with explicitly pending data");
	const output = join(artifactRoot, "deck.html");
	const validation = await validateDeckHtmlSource(workspace, artifactRoot, html, outline.length, designPlan, strictDesign, fontDirs);
	if (fontDirs !== void 0) {
		const unavailable = validation.primaryFonts.filter((font) => !fontNameMatches(validation.installedFontKeys, font));
		if (unavailable.length > 0) throw new PptError("PPT_DEPENDENCY_MISSING", "HTML declares a primary font that is not installed on this machine", { details: {
			unavailable,
			available: [...validation.installedFonts].sort(),
			scope: "installed"
		} });
	}
	const temporary = join(artifactRoot, `.deck.${process.pid}.${randomUUID()}.html`);
	const previewDirectory = join(artifactRoot, "preview");
	try {
		await atomicWriteText(temporary, html, { signal });
		const rendered = await browser.renderHtmlPreview(owner, workspace, temporary, previewDirectory, outline.length, [.../* @__PURE__ */ new Set([...validation.allowedFonts, ...validation.fonts])], signal);
		validation.designFindings.push(...designRuleFindings(rendered.designPages.map((page) => page.sample)));
		if (designPlan !== void 0) for (const page of rendered.designPages) {
			const planned = designPlan.slides[page.page - 1];
			const typographyRole = (role) => {
				if (role === "title" || role === "subtitle") return "display";
				if (role === "body" || role === "supporting" || role === "frame" || role === "diagram") return "body";
				if (role === "metric") return "latin";
				if (role === "code") return "code";
				if (role === "visual-anchor") {
					if (planned.visual_anchor.kind === "typography") return "display";
					if (planned.visual_anchor.kind === "code") return "code";
					if (planned.visual_anchor.kind === "data") return "latin";
				}
			};
			for (const roleStyle of page.roleStyles) {
				const role = typographyRole(roleStyle.role);
				if (role === void 0) continue;
				const expected = designPlan.typography[role];
				const declaredFamily = matchFontName(validation.fontFamilyIndex.keys(), roleStyle.fontFamily);
				const expectedFamily = matchFontName(validation.fontFamilyIndex.keys(), expected.family);
				if (!((declaredFamily === void 0 ? fontKey(roleStyle.fontFamily) : validation.fontFamilyIndex.get(declaredFamily)) === (expectedFamily === void 0 ? fontKey(expected.family) : validation.fontFamilyIndex.get(expectedFamily))) || roleStyle.fontWeight !== expected.weight) validation.designFindings.push({
					code: "ART_TYPOGRAPHY_ROLE_MISMATCH",
					severity: "warning",
					page: page.page,
					message: `${roleStyle.role} uses ${roleStyle.fontFamily} ${roleStyle.fontWeight}, expected ${expected.family} ${expected.weight}`
				});
			}
			const minimum = planned.visual_anchor.min_area_ratio;
			if (minimum !== void 0 && (page.anchorAreaRatio ?? 0) < minimum) validation.designFindings.push({
				code: "ART_VISUAL_ANCHOR_TOO_SMALL",
				severity: "warning",
				page: page.page,
				message: `visual anchor covers ${((page.anchorAreaRatio ?? 0) * 100).toFixed(1)}% of the slide, below the planned ${(minimum * 100).toFixed(1)}%`
			});
			if (page.page > 1 && !planned.allow_intentional_repeat) {
				const previous = rendered.designPages[page.page - 2];
				const intersection = page.occupancy.filter((value, index) => value === 1 && previous.occupancy[index] === 1).length;
				const union = page.occupancy.filter((value, index) => value === 1 || previous.occupancy[index] === 1).length;
				if (union > 0 && intersection / union > .88) validation.designFindings.push({
					code: "ART_SILHOUETTE_REPEATED",
					severity: "warning",
					page: page.page,
					message: "adjacent slide occupancy silhouettes are highly similar"
				});
			}
		}
		if (strictDesign && validation.designFindings.some((finding) => finding.severity === "warning")) throw new PptError("HTML_CREATE_VALIDATION_FAILED", "HTML design fidelity validation failed in strict mode", { details: { issues: validation.designFindings.map((finding) => ({
			code: finding.code,
			page: finding.page,
			message: finding.message
		})) } });
		await atomicWriteText(output, html, {
			signal,
			overwrite: true
		});
		const designValidation = join(artifactRoot, "design-validation.json");
		await atomicWriteJson(designValidation, {
			version: 1,
			mode: designPlan === void 0 ? "legacy" : "directed",
			checks: [...designPlan === void 0 ? [] : [
				"html-art-attributes",
				"art-roles",
				"visual-anchor-area",
				"frame-policy",
				"occupancy-silhouette",
				"font-declarations",
				"computed-typography-roles"
			], "refactoring-ui-laws"],
			pages: rendered.designPages.map(({ sample: _sample, ...evidence }) => evidence),
			findings: validation.designFindings
		}, {
			signal,
			overwrite: true
		});
		return {
			html_path: workspaceRelative(workspace, output),
			page_count: outline.length,
			preview_paths: rendered.previews,
			fonts: [.../* @__PURE__ */ new Set([...validation.fonts, ...rendered.fonts])].sort(),
			external_resources: "none",
			warnings: [
				...designPlan === void 0 ? ["ART_DIRECTION_MISSING: HTML validated in legacy design mode"] : [],
				...validation.designFindings.map((finding) => `${finding.code}${finding.page === void 0 ? "" : ` (page ${finding.page})`}: ${finding.message}`),
				...rendered.warnings
			],
			unsupported_css: validation.unsupported,
			design_status: designPlan === void 0 ? "legacy" : "directed",
			design_findings: validation.designFindings,
			design_validation_path: workspaceRelative(workspace, designValidation)
		};
	} finally {
		await rm(temporary, { force: true });
	}
}
//#endregion
//#region src/zip.ts
const ZIP_LOCAL_SIGNATURE = 67324752;
const ZIP_CENTRAL_SIGNATURE = 33639248;
const ZIP_END_SIGNATURE = 101010256;
const ZIP_FLAG_ENCRYPTED = 1;
const ZIP_FLAG_DESCRIPTOR = 8;
const ZIP64_SENTINEL = 4294967295;
/** DOS epoch: a fixed timestamp keeps a rewritten package reproducible. */
const DOS_TIME = 0;
const DOS_DATE = 33;
const CRC32_TABLE = (() => {
	const table = /* @__PURE__ */ new Uint32Array(256);
	for (let index = 0; index < 256; index += 1) {
		let value = index;
		for (let bit = 0; bit < 8; bit += 1) value = (value & 1) === 1 ? 3988292384 ^ value >>> 1 : value >>> 1;
		table[index] = value >>> 0;
	}
	return table;
})();
function crc32(data) {
	let value = 4294967295;
	for (let index = 0; index < data.length; index += 1) value = value >>> 8 ^ CRC32_TABLE[(value ^ data[index]) & 255];
	return (value ^ 4294967295) >>> 0;
}
function findEndOfCentralDirectory(view, length) {
	if (length < 22) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "PPTX is not a readable ZIP package");
	for (let offset = length - 22; offset >= 0; offset -= 1) {
		if (view.getUint32(offset, true) !== ZIP_END_SIGNATURE) continue;
		if (offset + 22 + view.getUint16(offset + 20, true) === length) return offset;
	}
	throw new PptError("PPT_CREATE_INVALID_PACKAGE", "PPTX is not a readable ZIP package: end of central directory is missing");
}
function parseZipDirectory(data) {
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const end = findEndOfCentralDirectory(view, data.byteLength);
	const count = view.getUint16(end + 10, true);
	const comment = data.slice(end + 22, end + 22 + view.getUint16(end + 20, true));
	const entries = [];
	let cursor = view.getUint32(end + 16, true);
	for (let index = 0; index < count; index += 1) {
		if (view.getUint32(cursor, true) !== ZIP_CENTRAL_SIGNATURE) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "PPTX zip central directory is malformed");
		const flags = view.getUint16(cursor + 8, true);
		const method = view.getUint16(cursor + 10, true);
		const crc = view.getUint32(cursor + 16, true);
		const compressedSize = view.getUint32(cursor + 20, true);
		const uncompressedSize = view.getUint32(cursor + 24, true);
		const nameLength = view.getUint16(cursor + 28, true);
		const extraLength = view.getUint16(cursor + 30, true);
		const entryCommentLength = view.getUint16(cursor + 32, true);
		const localOffset = view.getUint32(cursor + 42, true);
		const centralSize = 46 + nameLength + extraLength + entryCommentLength;
		if ((flags & ZIP_FLAG_ENCRYPTED) !== 0 || (flags & ZIP_FLAG_DESCRIPTOR) !== 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "PPTX zip entries with encryption or data descriptors are unsupported");
		if (compressedSize === ZIP64_SENTINEL || uncompressedSize === ZIP64_SENTINEL || localOffset === ZIP64_SENTINEL) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "PPTX zip64 archives are unsupported");
		if (view.getUint32(localOffset, true) !== ZIP_LOCAL_SIGNATURE) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "PPTX zip local header is malformed");
		const localNameLength = view.getUint16(localOffset + 26, true);
		const localExtraLength = view.getUint16(localOffset + 28, true);
		const dataOffset = localOffset + 30 + localNameLength + localExtraLength;
		entries.push({
			name: strFromU8(data.subarray(cursor + 46, cursor + 46 + nameLength)),
			method,
			compressed_size: compressedSize,
			uncompressed_size: uncompressedSize,
			local_header_offset: localOffset,
			flags,
			version_needed: view.getUint16(cursor + 6, true),
			time: view.getUint16(cursor + 12, true),
			date: view.getUint16(cursor + 14, true),
			crc,
			local_extra: data.slice(localOffset + 30 + localNameLength, dataOffset),
			data_offset: dataOffset,
			header: data.slice(localOffset, dataOffset + compressedSize),
			central: data.slice(cursor, cursor + centralSize)
		});
		cursor += centralSize;
	}
	return {
		entries,
		comment
	};
}
function readZipDirectory(data) {
	try {
		return parseZipDirectory(data);
	} catch (error) {
		throw asPptError(error, "PPT_CREATE_INVALID_PACKAGE", "PPTX zip directory is not readable");
	}
}
function readEntryBytes(entry, data) {
	const raw = data.subarray(entry.data_offset, entry.data_offset + entry.compressed_size);
	if (entry.method === 0) return raw.slice();
	if (entry.method !== 8) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `unsupported zip compression method ${entry.method} for ${entry.name}`);
	try {
		return decompressSync(raw);
	} catch (error) {
		throw new PptError("PPT_CREATE_INVALID_PACKAGE", `zip entry is not readable: ${entry.name}`, { cause: error });
	}
}
function rebuildLocalEntry(entry, contents) {
	const name = strToU8(entry.name);
	const payload = entry.method === 8 ? deflateSync(contents, { level: 6 }) : contents.slice();
	const crc = crc32(contents);
	const header = new Uint8Array(30 + name.byteLength + entry.local_extra.byteLength + payload.byteLength);
	const view = new DataView(header.buffer);
	view.setUint32(0, ZIP_LOCAL_SIGNATURE, true);
	view.setUint16(4, Math.max(entry.version_needed, 20), true);
	view.setUint16(6, entry.flags, true);
	view.setUint16(8, entry.method, true);
	view.setUint16(10, entry.time, true);
	view.setUint16(12, entry.date, true);
	view.setUint32(14, crc, true);
	view.setUint32(18, payload.byteLength, true);
	view.setUint32(22, contents.byteLength, true);
	view.setUint16(26, name.byteLength, true);
	view.setUint16(28, entry.local_extra.byteLength, true);
	header.set(name, 30);
	header.set(entry.local_extra, 30 + name.byteLength);
	header.set(payload, 30 + name.byteLength + entry.local_extra.byteLength);
	return {
		header,
		crc,
		compressed_size: payload.byteLength,
		uncompressed_size: contents.byteLength
	};
}
/** Builds the local header and central directory record for an appended part. */
function buildAddedEntry(name, contents) {
	const nameBytes = strToU8(name);
	const payload = deflateSync(contents, { level: 6 });
	const crc = crc32(contents);
	const header = new Uint8Array(30 + nameBytes.byteLength + payload.byteLength);
	const view = new DataView(header.buffer);
	view.setUint32(0, ZIP_LOCAL_SIGNATURE, true);
	view.setUint16(4, 20, true);
	view.setUint16(6, 0, true);
	view.setUint16(8, 8, true);
	view.setUint16(10, DOS_TIME, true);
	view.setUint16(12, DOS_DATE, true);
	view.setUint32(14, crc, true);
	view.setUint32(18, payload.byteLength, true);
	view.setUint32(22, contents.byteLength, true);
	view.setUint16(26, nameBytes.byteLength, true);
	view.setUint16(28, 0, true);
	header.set(nameBytes, 30);
	header.set(payload, 30 + nameBytes.byteLength);
	const central = new Uint8Array(46 + nameBytes.byteLength);
	const centralView = new DataView(central.buffer);
	centralView.setUint32(0, ZIP_CENTRAL_SIGNATURE, true);
	centralView.setUint16(4, 20, true);
	centralView.setUint16(6, 20, true);
	centralView.setUint16(8, 0, true);
	centralView.setUint16(10, 8, true);
	centralView.setUint16(12, DOS_TIME, true);
	centralView.setUint16(14, DOS_DATE, true);
	centralView.setUint32(16, crc, true);
	centralView.setUint32(20, payload.byteLength, true);
	centralView.setUint32(24, contents.byteLength, true);
	centralView.setUint16(28, nameBytes.byteLength, true);
	centralView.setUint32(42, 0, true);
	central.set(nameBytes, 46);
	return {
		header,
		central,
		crc,
		compressed_size: payload.byteLength,
		uncompressed_size: contents.byteLength
	};
}
function patchCentralEntry(entry, offset, crc, compressedSize, uncompressedSize) {
	const central = entry.central.slice();
	const view = new DataView(central.buffer, central.byteOffset, central.byteLength);
	view.setUint32(16, crc, true);
	view.setUint32(20, compressedSize, true);
	view.setUint32(24, uncompressedSize, true);
	view.setUint32(42, offset, true);
	return central;
}
function rewriteZip(data, plan) {
	const directory = readZipDirectory(data);
	const present = new Set(directory.entries.map((entry) => entry.name));
	for (const name of plan.additions?.keys() ?? []) if (present.has(name)) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `zip entry already exists: ${name}`);
	const locals = [];
	const centrals = [];
	let offset = 0;
	let count = 0;
	for (const entry of directory.entries) {
		const replacement = plan.transform?.(entry.name, () => readEntryBytes(entry, data));
		if (replacement === null) continue;
		let header = entry.header;
		let crc = entry.crc;
		let compressedSize = entry.compressed_size;
		let uncompressedSize = entry.uncompressed_size;
		if (replacement !== void 0) {
			const rebuilt = rebuildLocalEntry(entry, replacement);
			header = rebuilt.header;
			crc = rebuilt.crc;
			compressedSize = rebuilt.compressed_size;
			uncompressedSize = rebuilt.uncompressed_size;
		}
		locals.push(header);
		centrals.push(patchCentralEntry(entry, offset, crc, compressedSize, uncompressedSize));
		offset += header.byteLength;
		count += 1;
	}
	for (const [name, contents] of plan.additions ?? []) {
		const added = buildAddedEntry(name, contents);
		new DataView(added.central.buffer).setUint32(42, offset, true);
		locals.push(added.header);
		centrals.push(added.central);
		offset += added.header.byteLength;
		count += 1;
	}
	const centralSize = centrals.reduce((total, entry) => total + entry.byteLength, 0);
	const output = new Uint8Array(offset + centralSize + 22 + directory.comment.byteLength);
	let cursor = 0;
	for (const part of [...locals, ...centrals]) {
		output.set(part, cursor);
		cursor += part.byteLength;
	}
	const view = new DataView(output.buffer);
	view.setUint32(cursor, ZIP_END_SIGNATURE, true);
	view.setUint16(cursor + 8, count, true);
	view.setUint16(cursor + 10, count, true);
	view.setUint32(cursor + 12, centralSize, true);
	view.setUint32(cursor + 16, offset, true);
	view.setUint16(cursor + 20, directory.comment.byteLength, true);
	output.set(directory.comment, cursor + 22);
	return output;
}
//#endregion
//#region src/transitions.ts
/**
* Slide transitions live outside the pptxgenjs feature set, so a deck opts in by
* declaring a per-page plan and letting the PPTX writer rewrite only the slide XML
* parts after pptxgenjs produced the package. Every other zip entry is copied
* verbatim so the result stays byte-comparable with the untouched archive.
*/
const SLIDE_TRANSITION_TYPES = [
	"cut",
	"fade",
	"dissolve",
	"push",
	"wipe",
	"cover",
	"pull"
];
const SLIDE_TRANSITION_DIRECTIONS = [
	"left",
	"right",
	"up",
	"down"
];
const SLIDE_TRANSITION_SPEEDS = [
	"slow",
	"med",
	"fast"
];
const PRESENTATION_NAMESPACE$1 = "http://schemas.openxmlformats.org/presentationml/2006/main";
const SLIDE_PART$4 = /^ppt\/slides\/slide(\d+)\.xml$/u;
const DIRECTIONAL_TYPES = [
	"push",
	"wipe",
	"cover",
	"pull"
];
const DIRECTION_ATTRIBUTES = {
	left: "l",
	right: "r",
	up: "u",
	down: "d"
};
function isSlideTransitionType(value) {
	return SLIDE_TRANSITION_TYPES.includes(value);
}
function normalizeSlideTransition(transition) {
	const type = transition.type;
	if (!isSlideTransitionType(type)) throw new PptError("PPT_CREATE_INPUT_INVALID", `unsupported slide transition type: ${type}`, { details: { supported: [...SLIDE_TRANSITION_TYPES] } });
	if (transition.direction !== void 0) {
		if (!DIRECTIONAL_TYPES.includes(type)) throw new PptError("PPT_CREATE_INPUT_INVALID", `slide transition ${type} does not accept a direction`);
		if (!SLIDE_TRANSITION_DIRECTIONS.includes(transition.direction)) throw new PptError("PPT_CREATE_INPUT_INVALID", `unsupported slide transition direction: ${String(transition.direction)}`);
	}
	if (transition.speed !== void 0 && !SLIDE_TRANSITION_SPEEDS.includes(transition.speed)) throw new PptError("PPT_CREATE_INPUT_INVALID", `unsupported slide transition speed: ${String(transition.speed)}`);
	if (transition.advanceAfterMs !== void 0 && (!Number.isInteger(transition.advanceAfterMs) || transition.advanceAfterMs <= 0)) throw new PptError("PPT_CREATE_INPUT_INVALID", `slide transition advanceAfterMs must be a positive integer: ${String(transition.advanceAfterMs)}`);
	if (transition.advanceOnClick !== void 0 && transition.advanceOnClick !== false) throw new PptError("PPT_CREATE_INPUT_INVALID", "slide transition advanceOnClick may only be set to false");
	const normalized = { type };
	if (transition.direction !== void 0) normalized.direction = transition.direction;
	if (transition.speed !== void 0) normalized.speed = transition.speed;
	if (transition.advanceAfterMs !== void 0) normalized.advanceAfterMs = transition.advanceAfterMs;
	if (transition.advanceOnClick === false) normalized.advanceOnClick = false;
	return normalized;
}
function transitionElementXml(transition) {
	const normalized = normalizeSlideTransition(transition);
	const attributes = [];
	if (normalized.advanceOnClick === false) attributes.push("advClick=\"0\"");
	if (normalized.advanceAfterMs !== void 0) attributes.push(`advTm="${normalized.advanceAfterMs}"`);
	if (normalized.speed !== void 0 && normalized.type !== "cut") attributes.push(`spd="${normalized.speed}"`);
	const direction = DIRECTIONAL_TYPES.includes(normalized.type) && normalized.direction !== void 0 ? ` dir="${DIRECTION_ATTRIBUTES[normalized.direction]}"` : "";
	return `${attributes.length === 0 ? "<p:transition>" : `<p:transition ${attributes.join(" ")}>`}<p:${normalized.type}${direction}/></p:transition>`;
}
function elementEndOffset$1(body, name) {
	const match = new RegExp(`<${name}\\b[^>]*?(/?)>`, "u").exec(body);
	if (match === null) return -1;
	if (match[1] === "/") return match.index + match[0].length;
	const close = body.indexOf(`</${name}>`, match.index + match[0].length);
	if (close < 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `slide XML has an unterminated ${name} element`);
	return close + name.length + 3;
}
/** CT_Slide order is cSld, clrMapOvr, transition, timing, extLst. */
function transitionInsertionOffset(body) {
	const csldEnd = elementEndOffset$1(body, "p:cSld");
	if (csldEnd < 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML has no p:cSld element");
	const clrMapEnd = elementEndOffset$1(body, "p:clrMapOvr");
	return clrMapEnd >= csldEnd ? clrMapEnd : csldEnd;
}
function injectSlideTransition(xml, transition) {
	const element = transitionElementXml(transition);
	const root = /<p:sld\b[^>]*>/u.exec(xml);
	if (root === null) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML does not contain a p:sld root element");
	const bodyStart = root.index + root[0].length;
	const bodyEnd = xml.lastIndexOf("</p:sld>");
	if (bodyEnd < bodyStart) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML has an unterminated p:sld root element");
	const body = xml.slice(bodyStart, bodyEnd);
	if (/<p:transition\b/u.test(body)) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML already declares a p:transition element");
	const payload = /xmlns:p=/u.test(root[0]) ? element : element.replace("<p:transition", `<p:transition xmlns:p="${PRESENTATION_NAMESPACE$1}"`);
	const at = bodyStart + transitionInsertionOffset(body);
	return `${xml.slice(0, at)}${payload}${xml.slice(at)}`;
}
function rewritePptxTransitions(data, plan) {
	if (plan.size === 0) return data;
	const targets = /* @__PURE__ */ new Map();
	for (const [page, transition] of plan) {
		if (!Number.isInteger(page) || page < 1) throw new PptError("PPT_CREATE_INPUT_INVALID", `slide transition page must be a positive integer: ${String(page)}`);
		targets.set(page, transition);
	}
	const injected = /* @__PURE__ */ new Set();
	const output = rewriteZip(data, { transform: (name, read) => {
		const match = SLIDE_PART$4.exec(name);
		const page = match === null ? void 0 : Number(match[1]);
		const transition = page === void 0 ? void 0 : targets.get(page);
		if (page === void 0 || transition === void 0) return void 0;
		injected.add(page);
		return strToU8(injectSlideTransition(strFromU8(read()), transition));
	} });
	for (const page of targets.keys()) if (!injected.has(page)) throw new PptError("PPT_CREATE_INPUT_INVALID", `no slide part matches transition page ${page}`);
	return output;
}
//#endregion
//#region src/animation.ts
/**
* Text and shape animation lives in the slide's `p:timing` timeline, which
* pptxgenjs does not emit at all. A deck opts in by declaring, per page, which
* element plays which entrance effect; the finished package is then rewritten so
* only `ppt/slides/slideN.xml` changes.
*
* The effect catalogue and every literal in the emitted XML below were taken from
* timelines that PowerPoint 16.0 wrote itself (probed through COM), not from the
* prose of the specification, because the specification deliberately leaves the
* `presetID` numbering unspecified:
*
* - `presetClass` partitions the `presetID` numbering space. `presetID="10"` is
*   Fade only under `presetClass="entr"`; the same number means something else
*   under `emph`, `exit`, or `path`. This module therefore always writes both.
* - `presetSubtype` is a direction bitmask, not a per-effect enum:
*   1 = from top, 2 = from right, 4 = from bottom, 8 = from left, 16 = in,
*   32 = out. Derived values are the bitwise or: 10 = 2|8 = horizontal,
*   5 = 1|4 = vertical, 9 = top-left, 3 = top-right, 6 = bottom-right,
*   12 = bottom-left. Confirmed against the defaults PowerPoint emits
*   (Fade 0, Blinds 10, Box 16, Strips 12, Wheel 1, Zoom 16, Split 21).
* - The renderer obeys the effect *nodes*, not the preset triple: `p:animEffect`
*   carries a filter string and `p:anim` carries explicit from/to values, while
*   the preset triple only drives the UI's effect list. That is why a direction
*   change is expressed by rewriting the node, and why `peek` can legitimately
*   pair `presetSubtype="4"` with `filter="wipe(up)"` (PowerPoint emits exactly
*   that: peek's filter runs opposite to its subtype).
* - Every entrance effect PowerPoint emitted carried a `p:set` that forces
*   `style.visibility` to `visible`; without it the shape can stay hidden.
*/
const TEXT_ANIMATION_EFFECTS = [
	"appear",
	"flash-once",
	"fade",
	"dissolve",
	"wedge",
	"wipe",
	"blinds",
	"checkerboard",
	"random-bars",
	"box",
	"circle",
	"diamond",
	"plus",
	"split",
	"strips",
	"wheel",
	"zoom",
	"fly-in",
	"crawl",
	"peek",
	"stretch",
	"swivel",
	"spiral",
	"bounce",
	"credits",
	"float-in",
	"grow-turn",
	"rise-up",
	"unfold"
];
const TEXT_ANIMATION_DIRECTIONS = [
	"left",
	"right",
	"up",
	"down"
];
const TEXT_ANIMATION_STARTS = [
	"on-click",
	"with-previous",
	"after-previous"
];
const PRESENTATION_NAMESPACE = "http://schemas.openxmlformats.org/presentationml/2006/main";
const SLIDE_PART$3 = /^ppt\/slides\/slide(\d+)\.xml$/u;
const SHAPE_ID = /<p:cNvPr id="(\d+)" name="([^"]*)"/gu;
/** Bit values of the `presetSubtype` direction mask. */
const SUBTYPE_TOP = 1;
const SUBTYPE_RIGHT = 2;
const SUBTYPE_BOTTOM = 4;
const SUBTYPE_LEFT = 8;
const SUBTYPE_IN = 16;
const DIRECTION_BITS = {
	up: SUBTYPE_TOP,
	right: SUBTYPE_RIGHT,
	down: SUBTYPE_BOTTOM,
	left: SUBTYPE_LEFT
};
const directionBit = (direction) => DIRECTION_BITS[direction];
/** Effects whose direction only collapses to a horizontal or vertical axis. */
const axesSubtype = (horizontal, vertical) => (direction) => direction === "up" || direction === "down" ? vertical : horizontal;
const HORIZONTAL = 10;
const VERTICAL = 5;
/**
* A motion that slides the shape in from an off-slide edge. The from-bottom
* pair is PowerPoint's own output; the other edges are its mirror images about
* the slide centre, using the same `1 + size/2` offset convention.
*/
function edgeMotion(direction) {
	if (direction === "down") return {
		attr: "ppt_y",
		from: "1+#ppt_h/2",
		to: "#ppt_y",
		additive: true
	};
	if (direction === "up") return {
		attr: "ppt_y",
		from: "-#ppt_h/2",
		to: "#ppt_y",
		additive: true
	};
	if (direction === "right") return {
		attr: "ppt_x",
		from: "1+#ppt_w/2",
		to: "#ppt_x",
		additive: true
	};
	return {
		attr: "ppt_x",
		from: "-#ppt_w/2",
		to: "#ppt_x",
		additive: true
	};
}
function horizontalVertical(horizontal, vertical) {
	return {
		left: horizontal,
		right: horizontal,
		up: vertical,
		down: vertical
	};
}
const EFFECT_DEFINITIONS = {
	appear: {
		presetID: 1,
		subtype: 0,
		nodes: { kind: "visibility" }
	},
	"flash-once": {
		presetID: 11,
		subtype: 0,
		nodes: { kind: "visibility" }
	},
	fade: {
		presetID: 10,
		subtype: 0,
		nodes: {
			kind: "filter",
			filter: "fade"
		}
	},
	dissolve: {
		presetID: 9,
		subtype: 0,
		nodes: {
			kind: "filter",
			filter: "dissolve"
		}
	},
	wedge: {
		presetID: 20,
		subtype: 0,
		nodes: {
			kind: "filter",
			filter: "wedge"
		}
	},
	wipe: {
		presetID: 22,
		subtype: SUBTYPE_BOTTOM,
		subtypeFor: directionBit,
		nodes: {
			kind: "filter",
			filter: "wipe(down)",
			directional: {
				up: "wipe(up)",
				down: "wipe(down)",
				left: "wipe(left)",
				right: "wipe(right)"
			}
		}
	},
	blinds: {
		presetID: 3,
		subtype: HORIZONTAL,
		subtypeFor: axesSubtype(HORIZONTAL, VERTICAL),
		nodes: {
			kind: "filter",
			filter: "blinds(horizontal)",
			directional: horizontalVertical("blinds(horizontal)", "blinds(vertical)")
		}
	},
	checkerboard: {
		presetID: 5,
		subtype: HORIZONTAL,
		subtypeFor: axesSubtype(HORIZONTAL, VERTICAL),
		nodes: {
			kind: "filter",
			filter: "checkerboard(across)",
			directional: horizontalVertical("checkerboard(across)", "checkerboard(down)")
		}
	},
	"random-bars": {
		presetID: 14,
		subtype: HORIZONTAL,
		subtypeFor: axesSubtype(HORIZONTAL, VERTICAL),
		nodes: {
			kind: "filter",
			filter: "randombar(horizontal)",
			directional: horizontalVertical("randombar(horizontal)", "randombar(vertical)")
		}
	},
	box: {
		presetID: 4,
		subtype: SUBTYPE_IN,
		subtypeFor: directionBit,
		nodes: {
			kind: "filter",
			filter: "box(in)"
		}
	},
	circle: {
		presetID: 6,
		subtype: SUBTYPE_IN,
		subtypeFor: directionBit,
		nodes: {
			kind: "filter",
			filter: "circle(in)"
		}
	},
	diamond: {
		presetID: 8,
		subtype: SUBTYPE_IN,
		subtypeFor: directionBit,
		nodes: {
			kind: "filter",
			filter: "diamond(in)"
		}
	},
	plus: {
		presetID: 13,
		subtype: SUBTYPE_IN,
		subtypeFor: directionBit,
		nodes: {
			kind: "filter",
			filter: "plus(in)"
		}
	},
	split: {
		presetID: 16,
		subtype: 21,
		nodes: {
			kind: "filter",
			filter: "barn(inVertical)"
		}
	},
	strips: {
		presetID: 18,
		subtype: 12,
		nodes: {
			kind: "filter",
			filter: "strips(downLeft)"
		}
	},
	wheel: {
		presetID: 21,
		subtype: 1,
		nodes: {
			kind: "filter",
			filter: "wheel(1)"
		}
	},
	zoom: {
		presetID: 23,
		subtype: SUBTYPE_IN,
		nodes: {
			kind: "motion",
			motions: () => [{
				attr: "ppt_w",
				from: 0,
				to: "#ppt_w"
			}, {
				attr: "ppt_h",
				from: 0,
				to: "#ppt_h"
			}]
		}
	},
	"fly-in": {
		presetID: 2,
		subtype: SUBTYPE_BOTTOM,
		subtypeFor: directionBit,
		nodes: {
			kind: "motion",
			motions: (direction) => [edgeMotion(direction ?? "down")]
		}
	},
	crawl: {
		presetID: 7,
		subtype: SUBTYPE_BOTTOM,
		subtypeFor: directionBit,
		nodes: {
			kind: "motion",
			motions: (direction) => [edgeMotion(direction ?? "down")]
		}
	},
	peek: {
		presetID: 12,
		subtype: SUBTYPE_BOTTOM,
		subtypeFor: directionBit,
		nodes: {
			kind: "filter",
			filter: "wipe(up)",
			directional: {
				up: "wipe(down)",
				down: "wipe(up)",
				left: "wipe(right)",
				right: "wipe(left)"
			}
		}
	},
	stretch: {
		presetID: 17,
		subtype: HORIZONTAL,
		subtypeFor: axesSubtype(HORIZONTAL, VERTICAL),
		nodes: {
			kind: "motion",
			motions: (direction) => direction === "up" || direction === "down" ? [{
				attr: "ppt_h",
				from: 0,
				to: "#ppt_h"
			}] : [{
				attr: "ppt_w",
				from: 0,
				to: "#ppt_w"
			}]
		}
	},
	swivel: {
		presetID: 19,
		subtype: HORIZONTAL,
		subtypeFor: axesSubtype(HORIZONTAL, VERTICAL),
		nodes: {
			kind: "motion",
			motions: (direction) => direction === "up" || direction === "down" ? [{
				attr: "ppt_h",
				from: 0,
				to: "#ppt_h"
			}] : [{
				attr: "ppt_w",
				from: 0,
				to: "#ppt_w"
			}]
		}
	},
	spiral: {
		presetID: 15,
		subtype: 0,
		nodes: {
			kind: "motion",
			motions: () => [
				{
					attr: "ppt_w",
					from: 0,
					to: "#ppt_w"
				},
				{
					attr: "ppt_h",
					from: 0,
					to: "#ppt_h"
				},
				{
					attr: "ppt_x",
					from: "#ppt_x",
					to: "#ppt_x"
				},
				{
					attr: "ppt_y",
					from: "#ppt_y",
					to: "#ppt_y"
				}
			]
		}
	},
	bounce: {
		presetID: 26,
		subtype: 0,
		nodes: {
			kind: "motion",
			motions: () => [{
				attr: "ppt_y",
				from: "#ppt_y-0.25",
				to: "#ppt_y",
				additive: true
			}]
		}
	},
	credits: {
		presetID: 28,
		subtype: 0,
		nodes: {
			kind: "motion",
			motions: () => [{
				attr: "ppt_y",
				from: "#ppt_y+1",
				to: "#ppt_y-1",
				additive: true
			}]
		}
	},
	"float-in": {
		presetID: 30,
		subtype: 0,
		nodes: {
			kind: "motion",
			motions: () => [
				{
					attr: "style.rotation",
					from: -90,
					to: 0
				},
				{
					attr: "ppt_x",
					from: "#ppt_x+0.4",
					to: "#ppt_x-0.05",
					additive: true
				},
				{
					attr: "ppt_y",
					from: "#ppt_y-0.4",
					to: "#ppt_y+0.1",
					additive: true
				}
			]
		}
	},
	"grow-turn": {
		presetID: 31,
		subtype: 0,
		nodes: {
			kind: "motion",
			motions: () => [
				{
					attr: "ppt_w",
					from: 0,
					to: "#ppt_w"
				},
				{
					attr: "ppt_h",
					from: 0,
					to: "#ppt_h"
				},
				{
					attr: "style.rotation",
					from: 90,
					to: 0
				}
			]
		}
	},
	"rise-up": {
		presetID: 37,
		subtype: 0,
		nodes: {
			kind: "motion",
			motions: () => [{
				attr: "ppt_y",
				from: "#ppt_y+1",
				to: "#ppt_y-.03",
				additive: true
			}]
		}
	},
	unfold: {
		presetID: 40,
		subtype: 0,
		nodes: {
			kind: "motion",
			motions: () => [{
				attr: "ppt_x",
				from: "#ppt_x-.1",
				to: "#ppt_x",
				additive: true
			}]
		}
	}
};
function isTextAnimationEffect(value) {
	return TEXT_ANIMATION_EFFECTS.includes(value);
}
function isTextAnimationDirection(value) {
	return TEXT_ANIMATION_DIRECTIONS.includes(value);
}
function fail(message) {
	throw new PptError("PPT_CREATE_INPUT_INVALID", message);
}
function normalizeTextAnimation(animation) {
	if (typeof animation.target !== "string" || animation.target.trim() === "") fail("text animation target must be a non-empty element id");
	if (!isTextAnimationEffect(animation.effect)) fail(`unsupported text animation effect: ${String(animation.effect)}`);
	const definition = EFFECT_DEFINITIONS[animation.effect];
	if (animation.direction !== void 0) {
		if (!isTextAnimationDirection(animation.direction)) fail(`unsupported text animation direction: ${String(animation.direction)}`);
		if (definition.subtypeFor === void 0) fail(`text animation effect ${animation.effect} does not accept a direction`);
	}
	if (animation.start !== void 0 && !TEXT_ANIMATION_STARTS.includes(animation.start)) fail(`unsupported text animation start: ${String(animation.start)}`);
	if (animation.durationMs !== void 0 && (!Number.isInteger(animation.durationMs) || animation.durationMs < 1 || animation.durationMs > 6e4)) fail(`text animation durationMs must be an integer between 1 and 60000: ${String(animation.durationMs)}`);
	const normalized = {
		target: animation.target.trim(),
		effect: animation.effect
	};
	if (animation.direction !== void 0) normalized.direction = animation.direction;
	if (animation.byParagraph === true) normalized.byParagraph = true;
	if (animation.start !== void 0) normalized.start = animation.start;
	if (animation.durationMs !== void 0) normalized.durationMs = animation.durationMs;
	return normalized;
}
function planSlideAnimations(entries) {
	const plan = /* @__PURE__ */ new Map();
	for (const entry of entries) {
		if (!Number.isInteger(entry.page) || entry.page < 1) fail(`text animation page must be a positive integer: ${String(entry.page)}`);
		if (entry.animations.length > 24) fail(`page ${entry.page} declares ${entry.animations.length} text animations; the limit is 24`);
		const seen = /* @__PURE__ */ new Set();
		const animations = entry.animations.map((animation) => {
			const normalized = normalizeTextAnimation(animation);
			const key = `${normalized.target}\u0000${normalized.byParagraph === true ? "paragraph" : "shape"}`;
			if (seen.has(key)) fail(`page ${entry.page} declares two animations for ${normalized.target}; a target may be animated once per build unit`);
			seen.add(key);
			return normalized;
		});
		plan.set(entry.page, animations);
	}
	return plan;
}
/** `p:spTgt/@spid` addresses `p:cNvPr/@id`, so the id has to come from the slide part. */
function indexShapes$1(xml) {
	const idByName = /* @__PURE__ */ new Map();
	for (const match of xml.matchAll(SHAPE_ID)) idByName.set(match[2], match[1]);
	const paragraphCountByName = /* @__PURE__ */ new Map();
	for (const [name, id] of idByName) {
		const start = xml.indexOf(`<p:cNvPr id="${id}"`);
		if (start < 0) continue;
		const end = xml.indexOf("</p:sp>", start);
		const block = xml.slice(start, end < 0 ? void 0 : end);
		const paragraphs = [...block.matchAll(/<a:p[ >]/gu)].length;
		const paragraphProperties = [...block.matchAll(/<a:pPr[ >]/gu)].length;
		paragraphCountByName.set(name, Math.max(paragraphs, paragraphProperties));
	}
	return {
		idByName,
		paragraphCountByName
	};
}
function escapeAttribute(value) {
	return value.replace(/&/gu, "&amp;").replace(/</gu, "&lt;").replace(/>/gu, "&gt;").replace(/"/gu, "&quot;");
}
var TimelineBuilder = class {
	nextId = 1;
	id() {
		const value = this.nextId;
		this.nextId += 1;
		return value;
	}
};
function targetXml(spid, paragraph) {
	if (paragraph === void 0) return `<p:spTgt spid="${spid}"/>`;
	return `<p:spTgt spid="${spid}"><p:txEl><p:pRg st="${paragraph}" end="${paragraph}"/></p:txEl></p:spTgt>`;
}
function visibilitySet(builder, target) {
	return `<p:set><p:cBhvr><p:cTn id="${builder.id()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl>${target}</p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>`;
}
function animEffectNode(builder, target, filter, durationMs) {
	return `<p:animEffect transition="in" filter="${escapeAttribute(filter)}"><p:cBhvr><p:cTn id="${builder.id()}" dur="${durationMs}"/><p:tgtEl>${target}</p:tgtEl></p:cBhvr></p:animEffect>`;
}
/**
* A numeric from/to is written as `p:fltVal` and a formula as `p:strVal`, because
* PowerPoint rejects a formula it cannot parse but happily reads a literal — this
* is exactly how it writes Zoom's zero scale itself.
*/
function animNode(builder, target, motion, durationMs) {
	const value = (input) => typeof input === "number" ? `<p:fltVal val="${input}"/>` : `<p:strVal val="${escapeAttribute(input)}"/>`;
	return `<p:anim calcmode="lin" valueType="num">${motion.additive === true ? "<p:cBhvr additive=\"base\">" : "<p:cBhvr>"}<p:cTn id="${builder.id()}" dur="${durationMs}" fill="hold"/><p:tgtEl>${target}</p:tgtEl><p:attrNameLst><p:attrName>${motion.attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val>${value(motion.from)}</p:val></p:tav><p:tav tm="100000"><p:val>${value(motion.to)}</p:val></p:tav></p:tavLst></p:anim>`;
}
function effectXml(builder, animation, shape, start) {
	const spid = shape.idByName.get(animation.target);
	if (spid === void 0) throw new PptError("PPT_CREATE_INPUT_INVALID", `text animation target is not present on the slide: ${animation.target}`);
	const definition = EFFECT_DEFINITIONS[animation.effect];
	const durationMs = animation.durationMs ?? 500;
	const paragraphs = animation.byParagraph === true ? shape.paragraphCountByName.get(animation.target) ?? 0 : 0;
	if (animation.byParagraph === true && paragraphs < 1) throw new PptError("PPT_CREATE_INPUT_INVALID", `byParagraph animation target has no text paragraphs: ${animation.target}`);
	const units = animation.byParagraph === true ? Array.from({ length: paragraphs }, (_, index) => index) : [void 0];
	const subtype = definition.subtypeFor !== void 0 && animation.direction !== void 0 ? definition.subtypeFor(animation.direction) : definition.subtype;
	const buildOne = (paragraph) => {
		const effectId = builder.id();
		const target = targetXml(spid, paragraph);
		const parts = [visibilitySet(builder, target)];
		if (definition.nodes.kind === "visibility") {} else if (definition.nodes.kind === "filter") {
			const filter = animation.direction === void 0 ? definition.nodes.filter : definition.nodes.directional?.[animation.direction] ?? definition.nodes.filter;
			parts.push(animEffectNode(builder, target, filter, durationMs));
		} else for (const motion of definition.nodes.motions(animation.direction)) parts.push(animNode(builder, target, motion, durationMs));
		return `<p:par><p:cTn id="${effectId}" presetID="${definition.presetID}" presetClass="entr" presetSubtype="${subtype}" fill="hold" grpId="0" nodeType="__NODE__"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${parts.join("")}</p:childTnLst></p:cTn></p:par>`;
	};
	const nodeType = start === "with-previous" ? "withEffect" : start === "after-previous" ? "afterEffect" : "clickEffect";
	if (units.length === 1) return buildOne(units[0]).replace("__NODE__", nodeType);
	return units.map((paragraph) => buildOne(paragraph).replace("__NODE__", "clickEffect")).join("");
}
/** Every `on-click` opens a new timeline group; the first animation always opens one. */
function planAnimationGroups(animations) {
	const groups = [];
	for (const animation of animations) {
		const requested = animation.start ?? "on-click";
		if (groups.length === 0 || requested === "on-click") {
			groups.push([{
				animation,
				start: "on-click"
			}]);
			continue;
		}
		groups[groups.length - 1].push({
			animation,
			start: requested
		});
	}
	return groups;
}
function animationTimingXml(animations, shape) {
	if (animations.length === 0) throw new PptError("PPT_CREATE_INPUT_INVALID", "a slide animation timeline needs at least one animation");
	const builder = new TimelineBuilder();
	const rootId = builder.id();
	const seqId = builder.id();
	const groups = [];
	for (const group of planAnimationGroups(animations)) {
		const groupId = builder.id();
		const innerId = builder.id();
		let effects = "";
		for (const planned of group) effects += effectXml(builder, planned.animation, shape, planned.start);
		groups.push(`<p:par><p:cTn id="${groupId}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${innerId}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${effects}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`);
	}
	return `<p:timing><p:tnLst><p:par><p:cTn id="${rootId}" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="${seqId}" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${groups.join("")}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
}
function elementEndOffset(body, name) {
	const match = new RegExp(`<${name}\\b[^>]*?(/?)>`, "u").exec(body);
	if (match === null) return -1;
	if (match[1] === "/") return match.index + match[0].length;
	const close = body.indexOf(`</${name}>`, match.index + match[0].length);
	if (close < 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `slide XML has an unterminated ${name} element`);
	return close + name.length + 3;
}
/** CT_Slide order is cSld, clrMapOvr, transition, timing, extLst. */
function timingInsertionOffset(body) {
	const csldEnd = elementEndOffset(body, "p:cSld");
	if (csldEnd < 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML has no p:cSld element");
	const clrMapEnd = elementEndOffset(body, "p:clrMapOvr");
	const transitionEnd = elementEndOffset(body, "p:transition");
	return Math.max(csldEnd, clrMapEnd, transitionEnd);
}
function injectSlideAnimation(xml, animations) {
	const root = /<p:sld\b[^>]*>/u.exec(xml);
	if (root === null) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML does not contain a p:sld root element");
	const bodyStart = root.index + root[0].length;
	const bodyEnd = xml.lastIndexOf("</p:sld>");
	if (bodyEnd < bodyStart) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML has an unterminated p:sld root element");
	const withoutTiming = xml.slice(bodyStart, bodyEnd).replace(/<p:timing\b[\s\S]*?<\/p:timing>/u, "");
	if (withoutTiming.includes("<p:timing")) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML has an unterminated p:timing element");
	const payload = animationTimingXml(animations, indexShapes$1(xml));
	const namespaced = /xmlns:p=/u.test(root[0]) ? payload : payload.replace("<p:timing", `<p:timing xmlns:p="${PRESENTATION_NAMESPACE}"`);
	const at = bodyStart + timingInsertionOffset(withoutTiming);
	const rebuilt = `${withoutTiming.slice(0, at)}${namespaced}${withoutTiming.slice(at)}`;
	return `${xml.slice(0, bodyStart)}${rebuilt}${xml.slice(bodyEnd)}`;
}
function rewritePptxAnimations(data, plan) {
	if (plan.size === 0) return data;
	const targets = /* @__PURE__ */ new Map();
	for (const [page, animations] of plan) {
		if (!Number.isInteger(page) || page < 1) fail(`text animation page must be a positive integer: ${String(page)}`);
		targets.set(page, animations);
	}
	const injected = /* @__PURE__ */ new Set();
	const output = rewriteZip(data, { transform: (name, read) => {
		const match = SLIDE_PART$3.exec(name);
		const page = match === null ? void 0 : Number(match[1]);
		const animations = page === void 0 ? void 0 : targets.get(page);
		if (page === void 0 || animations === void 0) return void 0;
		injected.add(page);
		return strToU8(injectSlideAnimation(strFromU8(read()), animations));
	} });
	for (const page of targets.keys()) if (!injected.has(page)) fail(`no slide part matches text animation page ${page}`);
	return output;
}
//#endregion
//#region src/slide-background.ts
const SLIDE_PART$2 = /^ppt\/slides\/slide(\d+)\.xml$/u;
const HEX_COLOR$1 = /^#([0-9a-f]{3}|[0-9a-f]{6})$/iu;
const RGB_COLOR = /^rgb(?:a)?\(([^)]*)\)$/iu;
const STOP = /^(#(?:[0-9a-f]{3}|[0-9a-f]{6})|rgba?\([^)]*\))(?:\s+(-?(?:\d+(?:\.\d*)?|\.\d+)%))?$/iu;
const ANGLE = /^-?(?:\d+(?:\.\d*)?|\.\d+)deg$/iu;
const COMMA_COMPONENTS = /^(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)(?:\s*,\s*(\d+(?:\.\d+)?))?$/u;
const SPACE_COMPONENTS = /^(\d+(?:\.\d+)?)\s+(\d+(?:\.\d+)?)\s+(\d+(?:\.\d+)?)(?:\s*\/\s*(\d+(?:\.\d+)?))?$/u;
const MIN_STOPS = 2;
const MAX_STOPS = 6;
const DEFAULT_ANGLE_DEG = 180;
function parseColorComponents(body) {
	const comma = COMMA_COMPONENTS.exec(body);
	if (comma !== null) return [
		comma[1],
		comma[2],
		comma[3],
		comma[4]
	];
	const space = SPACE_COMPONENTS.exec(body);
	if (space !== null) return [
		space[1],
		space[2],
		space[3],
		space[4]
	];
}
/** Normalizes `#rgb`, `#rrggbb`, `rgb(...)`, and fully opaque `rgba(...)` to uppercase hex. */
function parseColorToken(value) {
	const trimmed = value.trim();
	const hex = HEX_COLOR$1.exec(trimmed);
	if (hex !== null) {
		const digits = hex[1];
		return (digits.length === 3 ? digits.split("").map((digit) => `${digit}${digit}`).join("") : digits).toUpperCase();
	}
	const rgb = RGB_COLOR.exec(trimmed);
	if (rgb === null) return void 0;
	const components = parseColorComponents(rgb[1].trim());
	if (components === void 0) return void 0;
	const [red, green, blue, alphaText] = components;
	const channels = [
		red,
		green,
		blue
	].map((channel) => Number(channel));
	if (channels.some((channel) => !Number.isFinite(channel) || channel < 0 || channel > 255)) return void 0;
	if (alphaText !== void 0) {
		const alpha = Number(alphaText);
		if (!Number.isFinite(alpha) || alpha < 0 || alpha > 1) return void 0;
		if (alpha !== 1) return void 0;
	}
	return channels.map((channel) => Math.round(channel).toString(16).padStart(2, "0")).join("").toUpperCase();
}
function cssColorToHex(value) {
	return parseColorToken(value);
}
function splitTopLevel(value) {
	const parts = [];
	let depth = 0;
	let start = 0;
	for (let index = 0; index < value.length; index += 1) {
		const character = value[index];
		if (character === "(") depth += 1;
		else if (character === ")") {
			depth -= 1;
			if (depth < 0) return void 0;
		} else if (character === "," && depth === 0) {
			parts.push(value.slice(start, index).trim());
			start = index + 1;
		}
	}
	if (depth !== 0) return void 0;
	parts.push(value.slice(start).trim());
	return parts;
}
const CARDINAL_ANGLES = {
	top: 0,
	right: 90,
	bottom: 180,
	left: 270
};
const CORNER_ANGLES = {
	"top-right": 45,
	"bottom-right": 135,
	"bottom-left": 225,
	"top-left": 315
};
function parseDirection(token) {
	const normalized = token.trim().replace(/\s+/gu, " ").toLowerCase();
	if (ANGLE.test(normalized)) {
		const value = Number.parseFloat(normalized);
		return Number.isFinite(value) ? (value % 360 + 360) % 360 : void 0;
	}
	if (!normalized.startsWith("to ")) return void 0;
	const words = normalized.slice(3).split(" ").filter(Boolean);
	if (words.length === 1) return CARDINAL_ANGLES[words[0]];
	if (words.length !== 2) return void 0;
	const [first, second] = words;
	const validSide = (word) => word === "top" || word === "right" || word === "bottom" || word === "left";
	if (!validSide(first) || !validSide(second)) return void 0;
	const vertical = first === "top" || first === "bottom" ? first : second;
	const horizontal = first === "left" || first === "right" ? first : second;
	if ((vertical === "top" || vertical === "bottom") && (horizontal === "left" || horizontal === "right")) return CORNER_ANGLES[`${vertical}-${horizontal}`];
}
/** Fills omitted stop positions from the nearest positioned neighbours, defaulting to 0 and 100. */
function resolveStopPositions(stops) {
	const positions = stops.map((stop) => stop.position);
	if (positions[0] === void 0) positions[0] = 0;
	if (positions[positions.length - 1] === void 0) positions[positions.length - 1] = 100;
	let lastPositioned = positions[0];
	for (let index = 1; index < positions.length; index += 1) {
		const current = positions[index];
		if (current === void 0) continue;
		if (current < lastPositioned) positions[index] = lastPositioned;
		else lastPositioned = current;
	}
	for (let index = 0; index < positions.length; index += 1) {
		if (positions[index] !== void 0) continue;
		let previous = index - 1;
		while (positions[previous] === void 0) previous -= 1;
		let next = index + 1;
		while (positions[next] === void 0) next += 1;
		const previousPosition = positions[previous];
		const nextPosition = positions[next];
		positions[index] = previousPosition + (nextPosition - previousPosition) * (index - previous) / (next - previous);
	}
	return stops.map((stop, index) => ({
		color: stop.color,
		position: positions[index]
	}));
}
function parseLinearGradient(image) {
	const trimmed = image.trim();
	const prefix = /^linear-gradient\(/iu.exec(trimmed);
	if (prefix === null) return void 0;
	const open = prefix[0].length - 1;
	let depth = 0;
	let close = -1;
	for (let index = open; index < trimmed.length; index += 1) {
		const character = trimmed[index];
		if (character === "(") depth += 1;
		else if (character === ")") {
			depth -= 1;
			if (depth === 0) {
				close = index;
				break;
			}
			if (depth < 0) return void 0;
		}
	}
	if (close !== trimmed.length - 1) return void 0;
	const parts = splitTopLevel(trimmed.slice(open + 1, close));
	if (parts === void 0 || parts.length < MIN_STOPS) return void 0;
	let angleDeg = DEFAULT_ANGLE_DEG;
	let firstStop = 0;
	const direction = parts[0];
	if (/^to\s/iu.test(direction) || ANGLE.test(direction)) {
		const parsedAngle = parseDirection(direction);
		if (parsedAngle === void 0) return void 0;
		angleDeg = parsedAngle;
		firstStop = 1;
	}
	const stopTokens = parts.slice(firstStop);
	if (stopTokens.length < MIN_STOPS || stopTokens.length > MAX_STOPS) return void 0;
	const stops = [];
	for (const token of stopTokens) {
		const match = STOP.exec(token);
		if (match === null) return void 0;
		const color = parseColorToken(match[1]);
		if (color === void 0) return void 0;
		const stop = { color };
		if (match[2] !== void 0) {
			const position = Number.parseFloat(match[2]);
			if (!Number.isFinite(position) || position < 0 || position > 100) return void 0;
			stop.position = position;
		}
		stops.push(stop);
	}
	return {
		angleDeg,
		stops: resolveStopPositions(stops)
	};
}
function planSlideBackground(background) {
	if (background === void 0) return void 0;
	const gradient = parseLinearGradient(background.image);
	if (gradient !== void 0) return {
		solid: gradient.stops[0].color,
		gradient
	};
	const solid = cssColorToHex(background.color);
	return solid === void 0 ? void 0 : { solid };
}
function slideBackgroundXml(plan) {
	return `<p:bg><p:bgPr>${plan.gradient === void 0 ? `<a:solidFill><a:srgbClr val="${plan.solid}"/></a:solidFill>` : "<a:gradFill rotWithShape=\"1\"><a:gsLst>" + plan.gradient.stops.map((stop) => `<a:gs pos="${Math.round(stop.position * 1e3)}"><a:srgbClr val="${stop.color}"/></a:gs>`).join("") + `</a:gsLst><a:lin ang="${Math.round((plan.gradient.angleDeg - 90 + 360) % 360 * 6e4)}" scaled="0"/></a:gradFill>`}<a:effectLst/></p:bgPr></p:bg>`;
}
function injectSlideBackground(xml, plan) {
	const opening = /<p:cSld\b[^>]*>/u.exec(xml);
	if (opening === null) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML has no p:cSld element");
	const contentStart = opening.index + opening[0].length;
	const background = slideBackgroundXml(plan);
	if (opening[0].endsWith("/>")) {
		const expanded = `${opening[0].slice(0, -2).trimEnd()}>`;
		return `${xml.slice(0, opening.index)}${expanded}${background}</p:cSld>${xml.slice(contentStart)}`;
	}
	const contentEnd = xml.indexOf("</p:cSld>", contentStart);
	if (contentEnd < 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML has an unterminated p:cSld element");
	const existing = /<p:bg\b[^>]*>/u.exec(xml.slice(contentStart, contentEnd));
	if (existing === null) return `${xml.slice(0, contentStart)}${background}${xml.slice(contentStart)}`;
	const start = contentStart + existing.index;
	const openingTag = existing[0];
	let end = start + openingTag.length;
	if (!openingTag.endsWith("/>")) {
		const closing = xml.indexOf("</p:bg>", start + openingTag.length);
		if (closing < 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML has an unterminated p:bg element");
		end = closing + 7;
	}
	return `${xml.slice(0, start)}${background}${xml.slice(end)}`;
}
function rewritePptxSlideBackgrounds(data, plans) {
	if (plans.size === 0) return data;
	const targets = /* @__PURE__ */ new Map();
	for (const [page, plan] of plans) {
		if (!Number.isInteger(page) || page < 1) throw new PptError("PPT_CREATE_INPUT_INVALID", `slide background page must be a positive integer: ${String(page)}`);
		targets.set(page, plan);
	}
	const injected = /* @__PURE__ */ new Set();
	const output = rewriteZip(data, { transform: (name, read) => {
		const match = SLIDE_PART$2.exec(name);
		const page = match === null ? void 0 : Number(match[1]);
		const plan = page === void 0 ? void 0 : targets.get(page);
		if (page === void 0 || plan === void 0) return void 0;
		injected.add(page);
		return strToU8(injectSlideBackground(strFromU8(read()), plan));
	} });
	for (const page of targets.keys()) if (!injected.has(page)) throw new PptError("PPT_CREATE_INPUT_INVALID", `no slide part matches background page ${page}`);
	return output;
}
//#endregion
//#region src/text-effects.ts
const SLIDE_PART$1 = /^ppt\/slides\/slide(\d+)\.xml$/u;
const SHAPE = /<p:sp\b[\s\S]*?<\/p:sp>/gu;
const SHAPE_NAME = /<p:cNvPr\b[^>]*\bname="([^"]*)"/u;
const TEXT_BODY = /<p:txBody>[\s\S]*?<\/p:txBody>/u;
/**
* A run colour with no alpha is self-closing; one that already carries an
* `<a:alpha>` child (pptxgenjs writes this for an `rgba()` colour) is a paired
* element. Both forms must match, or the element opacity is dropped whenever
* the colour itself is translucent.
*/
const TEXT_COLOR = /<a:srgbClr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:srgbClr>)/gu;
const ALPHA_ELEMENT = /<a:alpha\b[^>]*\/>/u;
const ALPHA_VALUE = /\bval="(\d+)"/u;
const PERCENT_UNITS$1 = 1e5;
function alphaValue(opacity) {
	return Math.round(Math.max(0, Math.min(1, opacity)) * PERCENT_UNITS$1);
}
/**
* Multiply the element opacity into a colour's existing `<a:alpha>` child, or
* add one when the colour is opaque.
*/
function applyOpacity(children, opacity) {
	const clamped = Math.max(0, Math.min(1, opacity));
	const existing = ALPHA_ELEMENT.exec(children);
	if (existing === null) return `${children}<a:alpha val="${alphaValue(clamped)}"/>`;
	const parsed = Number(ALPHA_VALUE.exec(existing[0])?.[1]);
	const combined = Math.max(0, Math.min(PERCENT_UNITS$1, Math.round(clamped * (Number.isFinite(parsed) ? Math.max(0, Math.min(PERCENT_UNITS$1, parsed)) : PERCENT_UNITS$1))));
	return children.replace(ALPHA_ELEMENT, `<a:alpha val="${combined}"/>`);
}
function namedShape(xml, id) {
	for (const match of xml.matchAll(SHAPE)) {
		if (SHAPE_NAME.exec(match[0])?.[1] !== id) continue;
		return {
			start: match.index,
			end: match.index + match[0].length,
			text: match[0]
		};
	}
}
function injectTextOpacity(xml, entries) {
	let output = xml;
	for (const entry of entries) {
		const shape = namedShape(output, entry.id);
		if (shape === void 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `slide XML has no text shape named ${entry.id}`);
		const patched = shape.text.replace(TEXT_BODY, (body) => body.replace(TEXT_COLOR, (_match, attributes, children) => `<a:srgbClr${attributes}>${applyOpacity(children ?? "", entry.opacity)}</a:srgbClr>`));
		if (patched === shape.text) continue;
		output = `${output.slice(0, shape.start)}${patched}${output.slice(shape.end)}`;
	}
	return output;
}
function rewritePptxTextOpacity(data, plan) {
	if (plan.size === 0) return data;
	const targets = /* @__PURE__ */ new Map();
	for (const [page, entries] of plan) {
		if (!Number.isInteger(page) || page < 1) throw new PptError("PPT_CREATE_INPUT_INVALID", `text opacity page must be a positive integer: ${String(page)}`);
		if (entries.length > 0) targets.set(page, entries);
	}
	if (targets.size === 0) return data;
	const injected = /* @__PURE__ */ new Set();
	const output = rewriteZip(data, { transform: (name, read) => {
		const match = SLIDE_PART$1.exec(name);
		const page = match === null ? void 0 : Number(match[1]);
		const entries = page === void 0 ? void 0 : targets.get(page);
		if (page === void 0 || entries === void 0) return void 0;
		injected.add(page);
		return strToU8(injectTextOpacity(strFromU8(read()), entries));
	} });
	for (const page of targets.keys()) if (!injected.has(page)) throw new PptError("PPT_CREATE_INPUT_INVALID", `no slide part matches text opacity page ${page}`);
	return output;
}
//#endregion
//#region src/svg-geometry.ts
const IDENTITY_MATRIX = [
	1,
	0,
	0,
	1,
	0,
	0
];
/** 96 CSS px per inch, 914400 EMU per inch. */
const EMU_PER_PX = 9525;
function pxToEmu(px) {
	return Math.round(px * EMU_PER_PX);
}
function multiplyMatrix(left, right) {
	const [a1, b1, c1, d1, e1, f1] = left;
	const [a2, b2, c2, d2, e2, f2] = right;
	return [
		a1 * a2 + c1 * b2,
		b1 * a2 + d1 * b2,
		a1 * c2 + c1 * d2,
		b1 * c2 + d1 * d2,
		a1 * e2 + c1 * f2 + e1,
		b1 * e2 + d1 * f2 + f1
	];
}
function applyMatrix(matrix, point) {
	const [a, b, c, d, e, f] = matrix;
	return {
		x: a * point.x + c * point.y + e,
		y: b * point.x + d * point.y + f
	};
}
/** SVG number: optional sign, digits with optional fraction, optional exponent. */
const NUMBER_SOURCE = "[-+]?(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:[eE][-+]?\\d+)?";
const NUMBER_PATTERN = new RegExp(`^${NUMBER_SOURCE}$`);
const NUMBER_SCAN_RE = new RegExp(NUMBER_SOURCE, "g");
const PATH_TOKEN_RE = new RegExp(`([MmLlHhVvCcSsQqTtAaZz])|(${NUMBER_SOURCE})`, "g");
/** Whitespace with at most one comma: the only legal gap between two tokens. */
const GAP_SEPARATOR_RE = /^[ \t\r\n]*(?:,[ \t\r\n]*)?$/;
const WHITESPACE_RE = /^[ \t\r\n]*$/;
/** Transform arguments need a real separator, so `10-20` stays invalid. */
const ARG_SEPARATOR_RE = /^[ \t\r\n]*,?[ \t\r\n]*$/;
const TRANSFORM_FUNCTION_RE = /([A-Za-z][A-Za-z0-9]*)[ \t\r\n]*\(([^()]*)\)/g;
const TRANSFORM_GAP_RE = /^[ \t\r\n]*(?:,[ \t\r\n]*)?$/;
function invalid(message) {
	throw new PptError("SVG_GEOMETRY_INVALID", message);
}
/**
* Scan every token of one geometry value while asserting that the gaps carry
* nothing but separators. A comma therefore only survives between two numbers:
* `M,1` and `M 1,L 2` are rejected, `M1.5.5` splits into `1.5` and `.5`.
*/
function scanTokens(value, literal, withCommands) {
	if (value.trim() === "") invalid(`${literal} must not be empty`);
	const pattern = withCommands ? PATH_TOKEN_RE : NUMBER_SCAN_RE;
	const tokens = [];
	let cursor = 0;
	let previousKind;
	for (const match of value.matchAll(pattern)) {
		const index = match.index ?? 0;
		const command = withCommands ? match[1] : void 0;
		const kind = command === void 0 ? "number" : "command";
		const raw = command ?? (withCommands ? match[2] : match[0]) ?? "";
		if (raw === "") invalid(`${literal} contains unsupported syntax at offset ${index}`);
		const gap = value.slice(cursor, index);
		if (!GAP_SEPARATOR_RE.test(gap)) invalid(`${literal} contains unsupported syntax at offset ${cursor}: ${JSON.stringify(gap)}`);
		if (gap.includes(",") && (previousKind === void 0 || previousKind === "command" || kind === "command")) invalid(`${literal} has a misplaced comma at offset ${cursor}`);
		tokens.push({
			kind,
			raw,
			offset: index
		});
		previousKind = kind;
		cursor = index + raw.length;
	}
	const trailing = value.slice(cursor);
	if (!WHITESPACE_RE.test(trailing)) invalid(`${literal} contains unsupported trailing syntax at offset ${cursor}: ${JSON.stringify(trailing)}`);
	if (tokens.length === 0) invalid(`${literal} must contain at least one number`);
	return tokens;
}
function finiteTokenValue(token, literal) {
	const value = Number(token.raw);
	if (!Number.isFinite(value)) invalid(`${literal} contains a non-finite number ${JSON.stringify(token.raw)} at offset ${token.offset}`);
	return value;
}
/**
* Parse one transform value into the local-to-parent matrix.
*
* Transforms compose in document order with the leftmost applied last, so the
* accumulator is multiplied on the right: `translate(10,20) scale(2)` yields
* `[2,0,0,2,10,20]` and maps (1,1) to (12,22).
*/
function parseTransform(value) {
	const text = value.trim();
	if (text === "") return IDENTITY_MATRIX;
	let result = IDENTITY_MATRIX;
	let cursor = 0;
	for (const match of text.matchAll(TRANSFORM_FUNCTION_RE)) {
		const index = match.index ?? 0;
		const gap = text.slice(cursor, index);
		if (!TRANSFORM_GAP_RE.test(gap) || cursor === 0 && gap.includes(",")) invalid(`SVG transform list has unsupported syntax at offset ${cursor}: ${JSON.stringify(gap)}`);
		const name = match[1] ?? "";
		const rawArguments = match[2] ?? "";
		const source = `${name}(${rawArguments})`;
		const args = parseTransformArguments(rawArguments, source);
		result = multiplyMatrix(result, transformMatrix(name, args, source));
		cursor = index + (match[0]?.length ?? source.length);
	}
	const trailing = text.slice(cursor);
	if (!WHITESPACE_RE.test(trailing)) invalid(`SVG transform list has unsupported trailing syntax at offset ${cursor}: ${JSON.stringify(trailing)}`);
	return result;
}
function parseTransformArguments(raw, source) {
	const text = raw.trim();
	if (text === "") return [];
	const values = [];
	let cursor = 0;
	for (const match of text.matchAll(NUMBER_SCAN_RE)) {
		const index = match.index ?? 0;
		const token = match[0] ?? "";
		const gap = text.slice(cursor, index);
		if (values.length === 0) {
			if (gap !== "") invalid(`${source} has unsupported syntax at offset ${index}`);
		} else if (gap === "" || !ARG_SEPARATOR_RE.test(gap)) invalid(`${source} has unsupported syntax at offset ${cursor}: ${JSON.stringify(gap)}`);
		values.push(finiteTokenValue({
			kind: "number",
			raw: token,
			offset: index
		}, source));
		cursor = index + token.length;
	}
	const trailing = text.slice(cursor);
	if (!WHITESPACE_RE.test(trailing)) invalid(`${source} has unsupported trailing syntax at offset ${cursor}: ${JSON.stringify(trailing)}`);
	return values;
}
function transformMatrix(name, args, source) {
	switch (name) {
		case "matrix": {
			if (args.length !== 6) invalid(`${source} requires 6 numbers`);
			const [a = 1, b = 0, c = 0, d = 1, e = 0, f = 0] = args;
			return [
				a,
				b,
				c,
				d,
				e,
				f
			];
		}
		case "translate": {
			if (args.length !== 1 && args.length !== 2) invalid(`${source} requires 1 or 2 numbers`);
			const [tx = 0, ty = 0] = args;
			return [
				1,
				0,
				0,
				1,
				tx,
				ty
			];
		}
		case "scale": {
			if (args.length !== 1 && args.length !== 2) invalid(`${source} requires 1 or 2 numbers`);
			const [sx = 1, sy = sx] = args;
			return [
				sx,
				0,
				0,
				sy,
				0,
				0
			];
		}
		case "rotate": {
			if (args.length !== 1 && args.length !== 3) invalid(`${source} requires 1 or 3 numbers`);
			const [degrees = 0, cx = 0, cy = 0] = args;
			const radians = degrees * Math.PI / 180;
			const cos = Math.cos(radians);
			const sin = Math.sin(radians);
			const rotation = [
				cos,
				sin,
				-sin,
				cos,
				0,
				0
			];
			if (args.length === 1) return rotation;
			const toCentre = [
				1,
				0,
				0,
				1,
				cx,
				cy
			];
			const fromCentre = [
				1,
				0,
				0,
				1,
				-cx,
				-cy
			];
			return multiplyMatrix(multiplyMatrix(toCentre, rotation), fromCentre);
		}
		case "skewX": {
			if (args.length !== 1) invalid(`${source} requires 1 number`);
			const [degrees = 0] = args;
			return [
				1,
				0,
				Math.tan(degrees * Math.PI / 180),
				1,
				0,
				0
			];
		}
		case "skewY": {
			if (args.length !== 1) invalid(`${source} requires 1 number`);
			const [degrees = 0] = args;
			return [
				1,
				Math.tan(degrees * Math.PI / 180),
				0,
				1,
				0,
				0
			];
		}
		default: invalid(`unsupported SVG transform ${source}`);
	}
}
const PATH_ARG_COUNTS = {
	M: 2,
	m: 2,
	L: 2,
	l: 2,
	H: 1,
	h: 1,
	V: 1,
	v: 1,
	C: 6,
	c: 6,
	S: 4,
	s: 4,
	Q: 4,
	q: 4,
	T: 2,
	t: 2,
	A: 7,
	a: 7,
	Z: 0,
	z: 0
};
/**
* Split compact arc flags without loosening the numeric grammar: `a5 5 0 0110 10`
* carries one token `0110` that stands for the large-arc flag `0`, the sweep flag
* `1` and the x coordinate `10`.
*/
function expandArcArguments(tokens, command) {
	const argumentCount = PATH_ARG_COUNTS[command];
	if (argumentCount === void 0) invalid(`path command ${command} is not supported`);
	const pending = [...tokens];
	const expanded = [];
	let argumentIndex = 0;
	while (pending.length > 0) {
		const token = pending.shift();
		if (token === void 0) break;
		const position = argumentIndex % argumentCount;
		if (position === 3 || position === 4) {
			const flag = token.raw[0];
			if (flag !== "0" && flag !== "1") invalid(`path arc flag at offset ${token.offset} must be exactly 0 or 1; got ${JSON.stringify(token.raw)}`);
			expanded.push({
				kind: "number",
				raw: flag,
				offset: token.offset
			});
			const remainder = token.raw.slice(1);
			if (remainder !== "") {
				const nextPosition = (position + 1) % argumentCount;
				if (!(nextPosition === 3 || nextPosition === 4 ? remainder[0] === "0" || remainder[0] === "1" : NUMBER_PATTERN.test(remainder))) invalid(`path arc flag at offset ${token.offset} must be exactly 0 or 1; got ${JSON.stringify(token.raw)}`);
				pending.unshift({
					kind: "number",
					raw: remainder,
					offset: token.offset + 1
				});
			}
		} else expanded.push(token);
		argumentIndex += 1;
	}
	return expanded;
}
function parsePathCommands(tokens) {
	const first = tokens[0];
	if (first === void 0 || first.kind !== "command" || first.raw !== "M" && first.raw !== "m") invalid("path d must begin with M or m");
	const commands = [];
	let index = 0;
	while (index < tokens.length) {
		const commandToken = tokens[index];
		if (commandToken === void 0) break;
		if (commandToken.kind !== "command") invalid(`path d requires a command at offset ${commandToken.offset}`);
		const command = commandToken.raw;
		index += 1;
		if (command === "Z" || command === "z") {
			commands.push({
				cmd: "Z",
				args: []
			});
			continue;
		}
		const argumentTokens = [];
		while (index < tokens.length) {
			const next = tokens[index];
			if (next === void 0 || next.kind !== "number") break;
			argumentTokens.push(next);
			index += 1;
		}
		const argumentCount = PATH_ARG_COUNTS[command];
		if (argumentCount === void 0) invalid(`path command ${command} is not supported`);
		const expanded = command === "A" || command === "a" ? expandArcArguments(argumentTokens, command) : argumentTokens;
		if (expanded.length === 0) invalid(`path command ${command} at offset ${commandToken.offset} requires ${argumentCount} argument(s)`);
		if (expanded.length % argumentCount !== 0) invalid(`path command ${command} at offset ${commandToken.offset} has ${expanded.length} argument(s); expected a multiple of ${argumentCount}`);
		for (let groupIndex = 0; groupIndex < expanded.length; groupIndex += argumentCount) {
			const values = expanded.slice(groupIndex, groupIndex + argumentCount).map((token) => finiteTokenValue(token, "path d"));
			if (command === "A" || command === "a") {
				const [rx = 0, ry = 0] = values;
				if (rx < 0 || ry < 0) invalid("path arc radii must be non-negative");
			}
			let emitted = command;
			if (groupIndex > 0 && command === "M") emitted = "L";
			else if (groupIndex > 0 && command === "m") emitted = "l";
			commands.push({
				cmd: emitted,
				args: values
			});
		}
	}
	return commands;
}
/** Resolve every relative command against the pen and the subpath start. */
function toAbsolute(commands) {
	const result = [];
	let cx = 0;
	let cy = 0;
	let sx = 0;
	let sy = 0;
	for (const command of commands) {
		const [a0 = 0, a1 = 0, a2 = 0, a3 = 0, a4 = 0, a5 = 0, a6 = 0] = command.args;
		switch (command.cmd) {
			case "M":
				cx = a0;
				cy = a1;
				sx = cx;
				sy = cy;
				result.push({
					cmd: "M",
					args: [cx, cy]
				});
				break;
			case "m":
				cx += a0;
				cy += a1;
				sx = cx;
				sy = cy;
				result.push({
					cmd: "M",
					args: [cx, cy]
				});
				break;
			case "L":
				cx = a0;
				cy = a1;
				result.push({
					cmd: "L",
					args: [cx, cy]
				});
				break;
			case "l":
				cx += a0;
				cy += a1;
				result.push({
					cmd: "L",
					args: [cx, cy]
				});
				break;
			case "H":
				cx = a0;
				result.push({
					cmd: "L",
					args: [cx, cy]
				});
				break;
			case "h":
				cx += a0;
				result.push({
					cmd: "L",
					args: [cx, cy]
				});
				break;
			case "V":
				cy = a0;
				result.push({
					cmd: "L",
					args: [cx, cy]
				});
				break;
			case "v":
				cy += a0;
				result.push({
					cmd: "L",
					args: [cx, cy]
				});
				break;
			case "C":
				result.push({
					cmd: "C",
					args: [
						a0,
						a1,
						a2,
						a3,
						a4,
						a5
					]
				});
				cx = a4;
				cy = a5;
				break;
			case "c": {
				const absolute = [
					cx + a0,
					cy + a1,
					cx + a2,
					cy + a3,
					cx + a4,
					cy + a5
				];
				result.push({
					cmd: "C",
					args: absolute
				});
				cx = absolute[4];
				cy = absolute[5];
				break;
			}
			case "S":
				result.push({
					cmd: "S",
					args: [
						a0,
						a1,
						a2,
						a3
					]
				});
				cx = a2;
				cy = a3;
				break;
			case "s": {
				const absolute = [
					cx + a0,
					cy + a1,
					cx + a2,
					cy + a3
				];
				result.push({
					cmd: "S",
					args: absolute
				});
				cx = absolute[2];
				cy = absolute[3];
				break;
			}
			case "Q":
				result.push({
					cmd: "Q",
					args: [
						a0,
						a1,
						a2,
						a3
					]
				});
				cx = a2;
				cy = a3;
				break;
			case "q": {
				const absolute = [
					cx + a0,
					cy + a1,
					cx + a2,
					cy + a3
				];
				result.push({
					cmd: "Q",
					args: absolute
				});
				cx = absolute[2];
				cy = absolute[3];
				break;
			}
			case "T":
				result.push({
					cmd: "T",
					args: [a0, a1]
				});
				cx = a0;
				cy = a1;
				break;
			case "t": {
				const absolute = [cx + a0, cy + a1];
				result.push({
					cmd: "T",
					args: absolute
				});
				cx = absolute[0];
				cy = absolute[1];
				break;
			}
			case "A":
				result.push({
					cmd: "A",
					args: [
						a0,
						a1,
						a2,
						a3,
						a4,
						a5,
						a6
					]
				});
				cx = a5;
				cy = a6;
				break;
			case "a": {
				const absolute = [
					a0,
					a1,
					a2,
					a3,
					a4,
					cx + a5,
					cy + a6
				];
				result.push({
					cmd: "A",
					args: absolute
				});
				cx = absolute[5];
				cy = absolute[6];
				break;
			}
			case "Z":
				result.push({
					cmd: "Z",
					args: []
				});
				cx = sx;
				cy = sy;
				break;
			default: invalid(`path command ${command.cmd} is not supported`);
		}
	}
	return result;
}
/** Mirror a control point through the current point: `c' = 2·p - c`. */
function reflectControlPoint(control, current) {
	return {
		x: 2 * current.x - control.x,
		y: 2 * current.y - control.y
	};
}
/**
* Exact quadratic-to-cubic elevation: both cubic controls sit on the legs of the
* quadratic at two thirds of their length, which preserves the curve exactly.
*/
function quadToCubic(control, from, to) {
	const ratio = 2 / 3;
	return {
		c1: {
			x: from.x + ratio * (control.x - from.x),
			y: from.y + ratio * (control.y - from.y)
		},
		c2: {
			x: to.x + ratio * (control.x - to.x),
			y: to.y + ratio * (control.y - to.y)
		}
	};
}
/**
* Convert an endpoint-parameterized arc to cubic segments of at most 90 degrees.
*
* This is the SVG spec's F.6.5 centre conversion followed by the standard
* `4/3·tan(Δ/4)` handle length per sub-segment, so a half circle costs two
* cubics and a full circle four.
*/
function arcToCubics(fromX, fromY, radiusX, radiusY, rotationDegrees, largeArc, sweep, toX, toY) {
	if (Math.abs(fromX - toX) < 1e-10 && Math.abs(fromY - toY) < 1e-10) return [];
	let rx = Math.abs(radiusX);
	let ry = Math.abs(radiusY);
	if (rx < 1e-10 || ry < 1e-10) return [{
		type: "line",
		to: {
			x: toX,
			y: toY
		}
	}];
	const phi = rotationDegrees * Math.PI / 180;
	const cosPhi = Math.cos(phi);
	const sinPhi = Math.sin(phi);
	const dx = (fromX - toX) / 2;
	const dy = (fromY - toY) / 2;
	const x1p = cosPhi * dx + sinPhi * dy;
	const y1p = -sinPhi * dx + cosPhi * dy;
	const x1p2 = x1p * x1p;
	const y1p2 = y1p * y1p;
	let rx2 = rx * rx;
	let ry2 = ry * ry;
	const lambda = x1p2 / rx2 + y1p2 / ry2;
	if (lambda > 1) {
		const growth = Math.sqrt(lambda);
		rx *= growth;
		ry *= growth;
		rx2 = rx * rx;
		ry2 = ry * ry;
	}
	const numerator = Math.max(rx2 * ry2 - rx2 * y1p2 - ry2 * x1p2, 0);
	const denominator = rx2 * y1p2 + ry2 * x1p2;
	let sq = denominator > 1e-10 ? Math.sqrt(numerator / denominator) : 0;
	if (largeArc === sweep) sq = -sq;
	const cxp = sq * rx * y1p / ry;
	const cyp = -sq * ry * x1p / rx;
	const centerX = cosPhi * cxp - sinPhi * cyp + (fromX + toX) / 2;
	const centerY = sinPhi * cxp + cosPhi * cyp + (fromY + toY) / 2;
	const angleBetween = (ux, uy, vx, vy) => {
		const magnitude = Math.sqrt((ux * ux + uy * uy) * (vx * vx + vy * vy));
		if (magnitude < 1e-10) return 0;
		const cosine = Math.max(-1, Math.min(1, (ux * vx + uy * vy) / magnitude));
		const angle = Math.acos(cosine);
		return ux * vy - uy * vx < 0 ? -angle : angle;
	};
	const theta1 = angleBetween(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry);
	let deltaTheta = angleBetween((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry);
	if (sweep === 0 && deltaTheta > 0) deltaTheta -= 2 * Math.PI;
	else if (sweep === 1 && deltaTheta < 0) deltaTheta += 2 * Math.PI;
	const segmentCount = Math.max(1, Math.ceil(Math.abs(deltaTheta) / (Math.PI / 2)));
	const segmentAngle = deltaTheta / segmentCount;
	const handle = 4 / 3 * Math.tan(segmentAngle / 4);
	const project = (unitX, unitY) => {
		const x = rx * unitX;
		const y = ry * unitY;
		return {
			x: cosPhi * x - sinPhi * y + centerX,
			y: sinPhi * x + cosPhi * y + centerY
		};
	};
	const pieces = [];
	for (let index = 0; index < segmentCount; index += 1) {
		const t1 = theta1 + index * segmentAngle;
		const t2 = theta1 + (index + 1) * segmentAngle;
		const cosT1 = Math.cos(t1);
		const sinT1 = Math.sin(t1);
		const cosT2 = Math.cos(t2);
		const sinT2 = Math.sin(t2);
		pieces.push({
			type: "cubic",
			c1: project(cosT1 - handle * sinT1, sinT1 + handle * cosT1),
			c2: project(cosT2 + handle * sinT2, sinT2 - handle * cosT2),
			to: project(cosT2, sinT2)
		});
	}
	return pieces;
}
/** Turn the absolute command stream into subpaths of move/line/cubic/close. */
function normalizeCommands(commands) {
	const subpaths = [];
	let current;
	let penX = 0;
	let penY = 0;
	let startX = 0;
	let startY = 0;
	let lastControl = {
		x: 0,
		y: 0
	};
	let previousCommand = "";
	const openSubPath = (x, y) => {
		const subpath = {
			start: {
				x,
				y
			},
			segments: [{
				type: "move",
				to: {
					x,
					y
				}
			}],
			closed: false
		};
		subpaths.push(subpath);
		return subpath;
	};
	const requireOpen = (command) => {
		if (current === void 0) invalid(`path command ${command} must follow a move command: a close ends its subpath`);
		return current;
	};
	for (const command of commands) {
		const [a0 = 0, a1 = 0, a2 = 0, a3 = 0, a4 = 0, a5 = 0, a6 = 0] = command.args;
		switch (command.cmd) {
			case "M":
				penX = a0;
				penY = a1;
				startX = penX;
				startY = penY;
				current = openSubPath(penX, penY);
				lastControl = {
					x: penX,
					y: penY
				};
				break;
			case "L": {
				const subpath = requireOpen("L");
				penX = a0;
				penY = a1;
				subpath.segments.push({
					type: "line",
					to: {
						x: penX,
						y: penY
					}
				});
				lastControl = {
					x: penX,
					y: penY
				};
				break;
			}
			case "C": {
				const subpath = requireOpen("C");
				const c1 = {
					x: a0,
					y: a1
				};
				const c2 = {
					x: a2,
					y: a3
				};
				const to = {
					x: a4,
					y: a5
				};
				subpath.segments.push({
					type: "cubic",
					c1,
					c2,
					to
				});
				penX = to.x;
				penY = to.y;
				lastControl = c2;
				break;
			}
			case "S": {
				const subpath = requireOpen("S");
				const c1 = previousCommand === "C" || previousCommand === "S" ? reflectControlPoint(lastControl, {
					x: penX,
					y: penY
				}) : {
					x: penX,
					y: penY
				};
				const c2 = {
					x: a0,
					y: a1
				};
				const to = {
					x: a2,
					y: a3
				};
				subpath.segments.push({
					type: "cubic",
					c1,
					c2,
					to
				});
				penX = to.x;
				penY = to.y;
				lastControl = c2;
				break;
			}
			case "Q": {
				const subpath = requireOpen("Q");
				const control = {
					x: a0,
					y: a1
				};
				const to = {
					x: a2,
					y: a3
				};
				const { c1, c2 } = quadToCubic(control, {
					x: penX,
					y: penY
				}, to);
				subpath.segments.push({
					type: "cubic",
					c1,
					c2,
					to
				});
				penX = to.x;
				penY = to.y;
				lastControl = control;
				break;
			}
			case "T": {
				const subpath = requireOpen("T");
				const control = previousCommand === "Q" || previousCommand === "T" ? reflectControlPoint(lastControl, {
					x: penX,
					y: penY
				}) : {
					x: penX,
					y: penY
				};
				const to = {
					x: a0,
					y: a1
				};
				const { c1, c2 } = quadToCubic(control, {
					x: penX,
					y: penY
				}, to);
				subpath.segments.push({
					type: "cubic",
					c1,
					c2,
					to
				});
				penX = to.x;
				penY = to.y;
				lastControl = control;
				break;
			}
			case "A": {
				const subpath = requireOpen("A");
				const pieces = arcToCubics(penX, penY, a0, a1, a2, a3, a4, a5, a6);
				for (const piece of pieces) subpath.segments.push(piece);
				penX = a5;
				penY = a6;
				lastControl = {
					x: penX,
					y: penY
				};
				break;
			}
			case "Z": {
				const subpath = requireOpen("Z");
				subpath.segments.push({ type: "close" });
				subpath.closed = true;
				penX = startX;
				penY = startY;
				lastControl = {
					x: penX,
					y: penY
				};
				current = void 0;
				break;
			}
			default: invalid(`path command ${command.cmd} is not supported`);
		}
		previousCommand = command.cmd;
	}
	return subpaths;
}
/** Parse one path `d` value and normalize to absolute move/line/cubic/close. */
function parsePathData(d) {
	return normalizeCommands(toAbsolute(parsePathCommands(scanTokens(d, "path d", true))));
}
/** Parse a `points` value into coordinate pairs. */
function parsePoints(value) {
	const tokens = scanTokens(value, "points", false);
	if (tokens.length % 2 !== 0) invalid(`points has ${tokens.length} numeric value(s); expected coordinate pairs`);
	const count = tokens.length / 2;
	if (count < 2) invalid(`points requires at least 2 coordinate pair(s); got ${count}`);
	const points = [];
	for (let index = 0; index < tokens.length; index += 2) {
		const xToken = tokens[index];
		const yToken = tokens[index + 1];
		if (xToken === void 0 || yToken === void 0) invalid("points is missing a coordinate");
		points.push({
			x: finiteTokenValue(xToken, "points"),
			y: finiteTokenValue(yToken, "points")
		});
	}
	return points;
}
/** Turn a point list into one subpath (polyline open, polygon closed). */
function polylineToSubPaths(points, closed) {
	const first = points[0];
	if (first === void 0) return [];
	const segments = [{
		type: "move",
		to: {
			x: first.x,
			y: first.y
		}
	}];
	for (let index = 1; index < points.length; index += 1) {
		const point = points[index];
		if (point === void 0) continue;
		segments.push({
			type: "line",
			to: {
				x: point.x,
				y: point.y
			}
		});
	}
	if (closed) segments.push({ type: "close" });
	return [{
		start: {
			x: first.x,
			y: first.y
		},
		segments,
		closed
	}];
}
/** Apply an affine matrix to every coordinate of every subpath. */
function transformSubPaths(subpaths, matrix) {
	return subpaths.map((subpath) => {
		const segments = subpath.segments.map((segment) => {
			switch (segment.type) {
				case "move": return {
					type: "move",
					to: applyMatrix(matrix, segment.to)
				};
				case "line": return {
					type: "line",
					to: applyMatrix(matrix, segment.to)
				};
				case "cubic": return {
					type: "cubic",
					c1: applyMatrix(matrix, segment.c1),
					c2: applyMatrix(matrix, segment.c2),
					to: applyMatrix(matrix, segment.to)
				};
				case "close": return { type: "close" };
			}
		});
		return {
			start: applyMatrix(matrix, subpath.start),
			segments,
			closed: subpath.closed
		};
	});
}
/**
* Control-point bounding box, the same convention the reference converter uses:
* curve extremes are not solved exactly, so the box can be slightly larger than
* the painted curve, never smaller. Coordinates are in the caller's space (px).
*/
function pathBounds(subpaths) {
	let minX = Number.POSITIVE_INFINITY;
	let minY = Number.POSITIVE_INFINITY;
	let maxX = Number.NEGATIVE_INFINITY;
	let maxY = Number.NEGATIVE_INFINITY;
	let seen = false;
	const include = (point) => {
		seen = true;
		if (point.x < minX) minX = point.x;
		if (point.y < minY) minY = point.y;
		if (point.x > maxX) maxX = point.x;
		if (point.y > maxY) maxY = point.y;
	};
	for (const subpath of subpaths) {
		include(subpath.start);
		for (const segment of subpath.segments) switch (segment.type) {
			case "move":
			case "line":
				include(segment.to);
				break;
			case "cubic":
				include(segment.c1);
				include(segment.c2);
				include(segment.to);
		}
	}
	if (!seen) return void 0;
	return {
		x: minX,
		y: minY,
		w: maxX - minX,
		h: maxY - minY
	};
}
/**
* Serialize subpaths as `<a:pathLst>`, with every point translated to the box
* origin and scaled to EMU. The returned `<a:path w="…" h="…">` covers the box,
* so the shape's `a:ext` and the path space agree and PowerPoint does not
* rescale the geometry.
*/
function pathListXml(subpaths, box, options) {
	const scale = options.scale ?? 1;
	const width = Math.round(box.w * scale * EMU_PER_PX);
	const height = Math.round(box.h * scale * EMU_PER_PX);
	const clamp = (value, limit) => Math.min(Math.max(value, 0), Math.max(limit, 0));
	const xOf = (point) => clamp(Math.round((point.x - box.x) * scale * EMU_PER_PX), width);
	const yOf = (point) => clamp(Math.round((point.y - box.y) * scale * EMU_PER_PX), height);
	const pt = (point) => `<a:pt x="${xOf(point)}" y="${yOf(point)}"/>`;
	const parts = [];
	for (const subpath of subpaths) for (const segment of subpath.segments) switch (segment.type) {
		case "move":
			parts.push(`<a:moveTo>${pt(segment.to)}</a:moveTo>`);
			break;
		case "line":
			parts.push(`<a:lnTo>${pt(segment.to)}</a:lnTo>`);
			break;
		case "cubic":
			parts.push(`<a:cubicBezTo>${pt(segment.c1)}${pt(segment.c2)}${pt(segment.to)}</a:cubicBezTo>`);
			break;
		case "close": parts.push("<a:close/>");
	}
	return `<a:pathLst><a:path w="${width}" h="${height}" fill="${options.fill ? "norm" : "none"}" stroke="1">${parts.join("")}</a:path></a:pathLst>`;
}
/**
* DrawingML presets are rhythms in multiples of the line width (ECMA-376
* ST_PresetLineDashVal): each 1 is one line width of ink and each 0 one line
* width of gap. A preset therefore reproduces an SVG `stroke-dasharray` only
* when the authored lengths match these multiples times the stroke width;
* anything else keeps its exact lengths as a custom dash.
*/
const DASH_PRESET_FAMILIES = [
	{
		multiples: [1, 3],
		preset: "dot"
	},
	{
		multiples: [1, 1],
		preset: "sysDot"
	},
	{
		multiples: [3, 1],
		preset: "sysDash"
	},
	{
		multiples: [4, 3],
		preset: "dash"
	},
	{
		multiples: [8, 3],
		preset: "lgDash"
	},
	{
		multiples: [
			3,
			1,
			1,
			1
		],
		preset: "sysDashDot"
	},
	{
		multiples: [
			4,
			3,
			1,
			3
		],
		preset: "dashDot"
	},
	{
		multiples: [
			8,
			3,
			1,
			3
		],
		preset: "lgDashDot"
	},
	{
		multiples: [
			3,
			1,
			1,
			1,
			1,
			1
		],
		preset: "sysDashDotDot"
	},
	{
		multiples: [
			8,
			3,
			1,
			3,
			1,
			3
		],
		preset: "lgDashDotDot"
	}
];
/** 100,000 DrawingML units make one line width (100% of the stroke width). */
const DASH_UNITS_PER_LINE_WIDTH = 1e5;
function invalidDash(value, reason) {
	throw new PptError("SVG_GEOMETRY_INVALID", `invalid stroke-dasharray ${JSON.stringify(value)}: ${reason}`);
}
/**
* Map `stroke-dasharray` to a DrawingML preset when the pattern is exactly one
* of the named rhythms at this stroke width, otherwise to one `<a:ds>` pair per
* dash/gap pair expressed in 1/1000 of a percent of the line width. Malformed
* values throw instead of silently degrading to a solid line.
*/
function dashFromArray(value, strokeWidthPx) {
	const text = value.trim();
	if (text === "") invalidDash(value, "the value is empty");
	if (text.toLowerCase() === "none") return { preset: "solid" };
	const values = [];
	for (const token of text.split(/[\s,]+/u)) {
		if (token === "") continue;
		if (!NUMBER_PATTERN.test(token)) invalidDash(value, `unsupported length ${JSON.stringify(token)}`);
		const parsed = Number(token);
		if (!Number.isFinite(parsed)) invalidDash(value, `length ${JSON.stringify(token)} is not finite`);
		if (parsed < 0) invalidDash(value, `length ${JSON.stringify(token)} is negative`);
		values.push(parsed);
	}
	if (values.length === 0) invalidDash(value, "no lengths were found");
	const pattern = values.length % 2 === 0 ? values : [...values, ...values];
	if (pattern.every((entry) => entry === 0)) return { preset: "solid" };
	const strokeWidth = Number.isFinite(strokeWidthPx) && strokeWidthPx > 0 ? strokeWidthPx : 1;
	for (const family of DASH_PRESET_FAMILIES) {
		if (family.multiples.length !== pattern.length) continue;
		if (family.multiples.every((multiple, index) => {
			const expected = multiple * strokeWidth;
			const actual = pattern[index] ?? 0;
			return Math.abs(actual - expected) <= 1e-6 * Math.max(1, expected);
		})) return { preset: family.preset };
	}
	const segments = [];
	for (let index = 0; index < pattern.length; index += 2) {
		const dash = pattern[index] ?? 0;
		const gap = pattern[index + 1] ?? 0;
		segments.push({
			d: Math.max(1, Math.round(dash / strokeWidth * DASH_UNITS_PER_LINE_WIDTH)),
			sp: Math.max(1, Math.round(gap / strokeWidth * DASH_UNITS_PER_LINE_WIDTH))
		});
	}
	return { custom: segments };
}
//#endregion
//#region src/svg-ooxml.ts
/** DrawingML angles are 60,000ths of a degree. */
const ANGLE_UNITS_PER_DEGREE = 6e4;
/** DrawingML percentages (alpha, gradient stop offsets, adjustments) are 100,000ths. */
const PERCENT_UNITS = 1e5;
const MIN_GRADIENT_STOPS = 2;
/** PowerPoint's gradient UI, and its renderer, stop being reliable past 8 stops. */
const MAX_GRADIENT_STOPS = 8;
/** DrawingML's default miter limit; matches the reference converter. */
const MITER_LIMIT = 8e5;
const CAP_VALUE = {
	butt: "flat",
	round: "rnd",
	square: "sq"
};
const HEX_COLOR = /^[0-9a-f]{6}$/iu;
const SLIDE_PART = /^ppt\/slides\/slide(\d+)\.xml$/u;
const SP_OPEN = "<p:sp";
const SP_CLOSE = "</p:sp>";
const CNV_PR = /<p:cNvPr\b[^>]*>/u;
const NAME_ATTRIBUTE = /\sname="([^"]*)"/u;
const ID_ATTRIBUTE = /\sid="(\d+)"/u;
const ANY_CNV_PR = /<p:cNvPr\b[^>]*>/gu;
function assertNever(value) {
	throw new PptError("SVG_GEOMETRY_INVALID", `unsupported value: ${String(value)}`);
}
/** Rounds a 0..1 ratio into DrawingML's integer 100,000ths. */
function percentUnits(ratio) {
	return Number.isFinite(ratio) ? Math.round(ratio * PERCENT_UNITS) : 0;
}
/** `<a:alpha>`; DrawingML has no alpha at 100%, so an opaque paint stays bare. */
function alphaXml(opacity) {
	if (opacity === void 0 || !(opacity < 1)) return "";
	return `<a:alpha val="${Math.min(Math.max(percentUnits(opacity), 0), PERCENT_UNITS)}"/>`;
}
/** Combines a paint's own alpha with the element opacity that multiplies it. */
function combinedOpacity(elementOpacity, paintAlpha) {
	if (elementOpacity === void 0 && paintAlpha === void 0) return void 0;
	return (elementOpacity ?? 1) * (paintAlpha ?? 1);
}
function normalizeColor(color) {
	const digits = color.trim().replace(/^#/u, "");
	if (!HEX_COLOR.test(digits)) throw new PptError("SVG_GEOMETRY_INVALID", `paint color must be a six-digit hex RGB value: ${color}`);
	return digits.toUpperCase();
}
function colorXml(color, opacity) {
	const value = normalizeColor(color);
	const alpha = alphaXml(opacity);
	return alpha === "" ? `<a:srgbClr val="${value}"/>` : `<a:srgbClr val="${value}">${alpha}</a:srgbClr>`;
}
function stopOffset(stop) {
	return Number.isFinite(stop.offset) ? Math.min(Math.max(stop.offset, 0), 1) : 0;
}
/**
* `<a:gsLst>` content. DrawingML requires the stops in ascending `pos` order —
* a list that arrives unsorted is reordered here, and out-of-range offsets are
* clamped so the emitted `pos` stays inside 0..100000.
*/
function gradientStopsXml(stops, opacity) {
	if (stops.length < MIN_GRADIENT_STOPS) throw new PptError("SVG_GEOMETRY_INVALID", `a gradient needs at least ${MIN_GRADIENT_STOPS} stops, received ${stops.length}`);
	if (stops.length > MAX_GRADIENT_STOPS) throw new PptError("SVG_GEOMETRY_INVALID", `a gradient supports at most ${MAX_GRADIENT_STOPS} stops, received ${stops.length}`);
	return [...stops].sort((left, right) => stopOffset(left) - stopOffset(right)).map((stop) => `<a:gs pos="${percentUnits(stopOffset(stop))}">${colorXml(stop.color, combinedOpacity(opacity, stop.alpha))}</a:gs>`).join("");
}
function angleUnits(angleDeg) {
	const normalized = Number.isFinite(angleDeg) ? (angleDeg % 360 + 360) % 360 : 0;
	return Math.round(normalized * ANGLE_UNITS_PER_DEGREE);
}
/** `<a:solidFill>` / `<a:gradFill>` / `<a:noFill>` for a paint. */
function paintXml(paint, opacity) {
	switch (paint.type) {
		case "none": return "<a:noFill/>";
		case "solid": return `<a:solidFill>${colorXml(paint.color, combinedOpacity(opacity, paint.alpha))}</a:solidFill>`;
		case "linear": return `<a:gradFill rotWithShape="1"><a:gsLst>${gradientStopsXml(paint.stops, opacity)}</a:gsLst><a:lin ang="${angleUnits(paint.angleDeg)}" scaled="1"/></a:gradFill>`;
		case "radial": {
			const left = percentUnits(paint.focusX);
			const top = percentUnits(paint.focusY);
			return `<a:gradFill><a:gsLst>${gradientStopsXml(paint.stops, opacity)}</a:gsLst><a:path path="circle"><a:fillToRect l="${left}" t="${top}" r="${PERCENT_UNITS - left}" b="${PERCENT_UNITS - top}"/></a:path></a:gradFill>`;
		}
		default: return assertNever(paint);
	}
}
/** Dash patterns: a custom pair list wins over a preset, both are optional. */
function dashXml(dash) {
	if (dash === void 0) return "";
	if (dash.custom !== void 0 && dash.custom.length > 0) {
		const units = (value) => Number.isFinite(value) ? Math.max(1, Math.round(value)) : 1;
		return `<a:custDash>${dash.custom.map((segment) => `<a:ds d="${units(segment.d)}" sp="${units(segment.sp)}"/>`).join("")}</a:custDash>`;
	}
	return dash.preset === void 0 ? "" : `<a:prstDash val="${dash.preset}"/>`;
}
function joinXml(join) {
	if (join === "round") return "<a:round/>";
	if (join === "bevel") return "<a:bevel/>";
	if (join === "miter") return `<a:miter lim="${MITER_LIMIT}"/>`;
	return "";
}
/** `<a:headEnd>` / `<a:tailEnd>`; `none` is DrawingML's default, so it is omitted. */
function lineEndXml(tag, end) {
	if (end === void 0 || end === "none") return "";
	return `<a:${tag} type="${end}" w="med" len="med"/>`;
}
/** `<a:ln>` for a stroke, including dash, cap, join and line ends. */
function strokeXml(stroke, opacity) {
	if (stroke.paint.type === "none") return "<a:ln><a:noFill/></a:ln>";
	const width = Math.round(stroke.widthPx * EMU_PER_PX);
	if (!Number.isFinite(width) || width <= 0) return "<a:ln><a:noFill/></a:ln>";
	return `<a:ln w="${width}"${stroke.cap === void 0 ? "" : ` cap="${CAP_VALUE[stroke.cap]}"`}>` + paintXml(stroke.paint, opacity) + dashXml(stroke.dash) + joinXml(stroke.join) + lineEndXml("headEnd", stroke.headEnd) + lineEndXml("tailEnd", stroke.tailEnd) + "</a:ln>";
}
/**
* The `roundRect` adjustment is the corner radius as a fraction of the short
* side, capped at 0.5 (a stadium end). A radius supplied without a short side
* means "as round as possible".
*/
function roundRectAdj(geometry) {
	const shortSide = Math.min(geometry.box.w, geometry.box.h);
	const radiusPx = geometry.radiusPx ?? 0;
	const ratio = shortSide > 0 ? radiusPx / shortSide : .5;
	return percentUnits(Math.min(Math.max(ratio, 0), .5));
}
/**
* `flipH`/`flipV` belong on `a:xfrm`. For a `prst="line"` shape the preset runs
* from (0,0) to (w,h), so the flags are what puts the arrowheads on the SVG's
* real endpoints.
*/
function flipAttributes(geometry) {
	return `${geometry.flipH === true ? " flipH=\"1\"" : ""}${geometry.flipV === true ? " flipV=\"1\"" : ""}`;
}
function presetGeometryXml(geometry) {
	const adjustments = geometry.preset === "roundRect" ? `<a:avLst><a:gd name="adj" fmla="val ${roundRectAdj(geometry)}"/></a:avLst>` : "<a:avLst/>";
	return `<a:prstGeom prst="${geometry.preset}">${adjustments}</a:prstGeom>`;
}
function customGeometryXml(geometry) {
	const box = {
		x: geometry.box.x,
		y: geometry.box.y,
		w: Math.max(geometry.box.w, 1),
		h: Math.max(geometry.box.h, 1)
	};
	return "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"l\" t=\"t\" r=\"r\" b=\"b\"/>" + pathListXml(geometry.subpaths, box, { fill: geometry.fillable }) + "</a:custGeom>";
}
function escapeXmlAttribute(value) {
	return value.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll("\"", "&quot;").replaceAll("'", "&apos;");
}
/** A complete `<p:sp>` for one SVG leaf. */
function shapeXml(spec, shapeId) {
	const box = spec.geometry.kind === "path" ? {
		x: spec.geometry.box.x,
		y: spec.geometry.box.y,
		w: Math.max(spec.geometry.box.w, 1),
		h: Math.max(spec.geometry.box.h, 1)
	} : spec.geometry.box;
	const flip = spec.geometry.kind === "preset" ? flipAttributes(spec.geometry) : "";
	const geometry = spec.geometry.kind === "preset" ? presetGeometryXml(spec.geometry) : customGeometryXml(spec.geometry);
	const line = spec.stroke === void 0 ? "<a:ln><a:noFill/></a:ln>" : strokeXml(spec.stroke, spec.opacity);
	return `<p:sp><p:nvSpPr><p:cNvPr id="${shapeId}" name="${escapeXmlAttribute(spec.id)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${flip}><a:off x="${pxToEmu(box.x)}" y="${pxToEmu(box.y)}"/><a:ext cx="${Math.max(1, pxToEmu(box.w))}" cy="${Math.max(1, pxToEmu(box.h))}"/></a:xfrm>` + geometry + paintXml(spec.fill, spec.opacity) + line + "</p:spPr></p:sp>";
}
/** Index of the `>` that closes a start tag, ignoring `>` inside attribute values. */
function findTagEnd(xml, from) {
	let quote;
	for (let index = from; index < xml.length; index += 1) {
		const character = xml[index];
		if (quote !== void 0) {
			if (character === quote) quote = void 0;
			continue;
		}
		if (character === "\"" || character === "'") {
			quote = character;
			continue;
		}
		if (character === ">") return index;
	}
	return -1;
}
function shapeStartAt(xml, index) {
	const next = xml[index + 5];
	return next !== void 0 && (next === ">" || next === " " || next === "	" || next === "\n" || next === "\r");
}
/** Counts opening `<p:sp>` tags, so a rewrite can prove it stayed balanced. */
function countShapeStarts(xml) {
	let count = 0;
	let cursor = xml.indexOf(SP_OPEN);
	while (cursor >= 0) {
		if (shapeStartAt(xml, cursor)) count += 1;
		cursor = xml.indexOf(SP_OPEN, cursor + 5);
	}
	return count;
}
function countOccurrences(xml, needle) {
	let count = 0;
	let cursor = xml.indexOf(needle);
	while (cursor >= 0) {
		count += 1;
		cursor = xml.indexOf(needle, cursor + needle.length);
	}
	return count;
}
/** Next free `p:cNvPr/@id`, used when the placeholder carried no id. */
function nextShapeId(xml) {
	let highest = 1;
	for (const match of xml.matchAll(ANY_CNV_PR)) {
		const id = ID_ATTRIBUTE.exec(match[0]);
		if (id !== null) highest = Math.max(highest, Number(id[1]));
	}
	return highest + 1;
}
/**
* Indexes every top-level `<p:sp>` in a slide part by its escaped
* `p:cNvPr/@name`. One scan serves every replacement on a page; the old
* per-spec lookup re-read the whole slide for each shape and made a page of
* n leaves quadratic. The first shape wins, matching `locateShape`.
*/
function indexShapes(xml) {
	const index = /* @__PURE__ */ new Map();
	let cursor = xml.indexOf(SP_OPEN);
	while (cursor >= 0) {
		if (!shapeStartAt(xml, cursor)) {
			cursor = xml.indexOf(SP_OPEN, cursor + 5);
			continue;
		}
		const tagEnd = findTagEnd(xml, cursor + 5);
		if (tagEnd < 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML has an unterminated p:sp start tag");
		let end;
		if (xml[tagEnd - 1] === "/") end = tagEnd + 1;
		else {
			let depth = 1;
			let scan = tagEnd + 1;
			for (;;) {
				const opening = xml.indexOf(SP_OPEN, scan);
				const closing = xml.indexOf(SP_CLOSE, scan);
				if (closing < 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "slide XML has an unterminated p:sp element");
				if (opening >= 0 && opening < closing && shapeStartAt(xml, opening)) {
					depth += 1;
					scan = opening + 5;
					continue;
				}
				depth -= 1;
				scan = closing + 7;
				if (depth === 0) {
					end = scan;
					break;
				}
			}
			const element = xml.slice(cursor, end);
			const identity = CNV_PR.exec(element);
			const name = identity === null ? null : NAME_ATTRIBUTE.exec(identity[0]);
			if (identity !== null && name !== null && !index.has(name[1])) {
				const id = ID_ATTRIBUTE.exec(identity[0]);
				index.set(name[1], {
					start: cursor,
					end,
					...id === null ? {} : { id: Number(id[1]) }
				});
			}
		}
		cursor = xml.indexOf(SP_OPEN, end);
	}
	return index;
}
/**
* Rewrites every planned shape on one slide. The index is built once, the
* free id cursor is computed once, and the replacements are spliced from the
* end of the slide backwards so earlier offsets stay valid. Output is
* byte-identical to replacing the shapes one at a time in plan order.
*/
function rewriteSlideShapes(xml, specs) {
	if (specs.length === 0) return xml;
	const index = indexShapes(xml);
	let nextId = nextShapeId(xml);
	const edits = /* @__PURE__ */ new Map();
	for (const spec of specs) {
		const located = index.get(escapeXmlAttribute(spec.id));
		if (located === void 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `no shape named ${spec.id} in slide XML`);
		const previous = edits.get(located);
		let shapeId;
		if (previous !== void 0) shapeId = previous.id;
		else if (located.id !== void 0) shapeId = located.id;
		else {
			shapeId = nextId;
			nextId += 1;
		}
		edits.set(located, {
			xml: shapeXml(spec, shapeId),
			id: shapeId
		});
	}
	let replaced = xml;
	for (const [located, edit] of [...edits.entries()].sort((left, right) => right[0].start - left[0].start)) replaced = `${replaced.slice(0, located.start)}${edit.xml}${replaced.slice(located.end)}`;
	const openings = countShapeStarts(replaced);
	const closings = countOccurrences(replaced, SP_CLOSE);
	if (openings !== closings) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `slide XML has unbalanced p:sp elements after rewriting shapes (${openings} open, ${closings} closed)`);
	return replaced;
}
/** Rewrite every slide part named in `plans`; pages without plans stay untouched. */
function rewritePptxSlideShapes(data, plans) {
	if (plans.size === 0) return data;
	const targets = /* @__PURE__ */ new Map();
	for (const [page, specs] of plans) {
		if (!Number.isInteger(page) || page < 1) throw new PptError("PPT_CREATE_INPUT_INVALID", `slide shape page must be a positive integer: ${String(page)}`);
		targets.set(page, specs);
	}
	const rewritten = /* @__PURE__ */ new Set();
	const output = rewriteZip(data, { transform: (name, read) => {
		const match = SLIDE_PART.exec(name);
		const page = match === null ? void 0 : Number(match[1]);
		const specs = page === void 0 ? void 0 : targets.get(page);
		if (page === void 0 || specs === void 0) return void 0;
		rewritten.add(page);
		return strToU8(rewriteSlideShapes(strFromU8(read()), specs));
	} });
	for (const page of targets.keys()) if (!rewritten.has(page)) throw new PptError("PPT_CREATE_INPUT_INVALID", `no slide part matches shape page ${page}`);
	return output;
}
//#endregion
//#region src/pptx.ts
const PPTX_UNZIP_LIMITS = {
	maxEntryBytes: 67108864,
	maxTotalBytes: 268435456
};
/**
* Decompress a PPTX once under explicit size limits. Quality runs reuse the
* returned map across structural, image, and CJK checks instead of unzipping
* the same archive several times.
*/
function unzipPptxPackage(data, limits = {}) {
	const maxEntryBytes = limits.maxEntryBytes ?? PPTX_UNZIP_LIMITS.maxEntryBytes;
	const maxTotalBytes = limits.maxTotalBytes ?? PPTX_UNZIP_LIMITS.maxTotalBytes;
	let total = 0;
	let exceeded;
	let files;
	try {
		files = unzipSync(data, { filter: (file) => {
			if (file.originalSize > maxEntryBytes) {
				exceeded = `entry ${file.name} is ${file.originalSize} bytes, above the ${maxEntryBytes} byte entry limit`;
				return false;
			}
			total += file.originalSize;
			if (total > maxTotalBytes) {
				exceeded = `uncompressed total exceeds the ${maxTotalBytes} byte limit at ${file.name}`;
				return false;
			}
			return true;
		} });
	} catch (error) {
		throw new PptError("PPT_CREATE_INVALID_PACKAGE", "PPTX is not a readable ZIP package", { cause: error });
	}
	if (exceeded !== void 0) throw new PptError("PPT_RESOURCE_LIMIT", `PPTX archive exceeds extraction limits: ${exceeded}`);
	return files;
}
function color(value) {
	if (value === "transparent") return void 0;
	const match = /rgba?\(\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)(?:\s*[,/]\s*(\d+(?:\.\d+)?))?\s*\)/iu.exec(value);
	if (match === null) return void 0;
	const hex = [
		match[1],
		match[2],
		match[3]
	].map((channel) => Math.max(0, Math.min(255, Math.round(Number(channel)))).toString(16).padStart(2, "0")).join("").toUpperCase();
	const alpha = match[4] === void 0 ? 1 : Math.max(0, Math.min(1, Number(match[4])));
	return {
		hex,
		transparency: Math.round((1 - alpha) * 1e5) / 1e3
	};
}
function baseOptions(element) {
	return {
		x: pxToInches(element.box.x),
		y: pxToInches(element.box.y),
		w: pxToInches(element.box.w),
		h: pxToInches(element.box.h),
		objectName: element.id
	};
}
function textOptions(style) {
	const foreground = color(style.color);
	const fill = color(style.backgroundColor);
	const line = color(style.borderColor);
	const align = [
		"left",
		"center",
		"right",
		"justify"
	].includes(style.textAlign) ? style.textAlign : "left";
	return {
		fontFace: style.fontFamily,
		fontSize: pxToPoints(style.fontSizePx),
		bold: style.fontWeight >= 600,
		italic: style.fontStyle === "italic",
		color: foreground?.hex ?? "000000",
		...foreground !== void 0 && foreground.transparency > 0 ? { transparency: foreground.transparency } : {},
		margin: 0,
		breakLine: false,
		fit: "none",
		align,
		valign: style.verticalAlign === "bottom" ? "bottom" : style.verticalAlign === "middle" ? "mid" : "top",
		lineSpacing: pxToPoints(style.lineHeightPx),
		...style.letterSpacingPx !== 0 ? { charSpacing: pxToPoints(style.letterSpacingPx) } : {},
		...style.rotationDeg === 0 ? {} : { rotate: style.rotationDeg },
		...fill === void 0 ? {} : { fill: {
			color: fill.hex,
			transparency: fill.transparency
		} },
		...style.borderStyle === "none" || style.borderWidthPx <= 0 || line === void 0 ? { line: { type: "none" } } : { line: {
			color: line.hex,
			transparency: line.transparency,
			width: pxToPoints(style.borderWidthPx)
		} }
	};
}
function imageSource(pathOrUrl, workspace, artifactRoot) {
	let path;
	if (isLocalFilesystemPath(pathOrUrl)) path = pathOrUrl;
	else {
		let parsed;
		try {
			parsed = new URL(pathOrUrl);
		} catch {
			parsed = void 0;
		}
		if (parsed === void 0) path = pathOrUrl;
		else if (parsed.protocol === "file:") path = fileURLToPath(parsed);
		else throw new PptError("PPT_CREATE_ASSET_MISSING", "PPTX images must be local frozen files");
	}
	if (!isPathInside(workspace, path) || !isPathInside(artifactRoot, path)) throw new PptError("PPT_CREATE_ASSET_MISSING", `image is outside the artifact directory: ${path}`);
	return path;
}
function addNativeElement(pptx, slide, element, workspace, artifactRoot) {
	const base = baseOptions(element);
	if (element.nativeShape !== void 0) {
		const spec = element.nativeShape;
		const fill = spec.fill.type === "solid" ? spec.fill.color : spec.fill.type === "none" ? void 0 : spec.fill.stops[0]?.color;
		const line = spec.stroke?.paint.type === "solid" ? spec.stroke.paint.color : void 0;
		slide.addShape(pptx.ShapeType.rect, {
			...base,
			objectName: element.id,
			fill: fill === void 0 ? { type: "none" } : { color: fill },
			line: spec.stroke === void 0 || line === void 0 ? { type: "none" } : {
				color: line,
				width: pxToPoints(Math.max(.75, spec.stroke.widthPx))
			}
		});
		return;
	}
	if (element.kind === "text") {
		const runs = (element.runs ?? []).map((run) => {
			const foreground = color(run.color);
			return {
				text: run.text,
				options: {
					fontFace: run.fontFamily,
					fontSize: pxToPoints(run.fontSizePx),
					bold: run.fontWeight >= 600,
					italic: run.fontStyle === "italic",
					color: foreground?.hex ?? "000000",
					...foreground !== void 0 && foreground.transparency > 0 ? { transparency: foreground.transparency } : {},
					...run.textDecoration.includes("underline") ? { underline: { style: "sng" } } : {}
				}
			};
		});
		slide.addText(runs.length > 0 ? runs : element.text ?? "", {
			...base,
			...textOptions(element.style),
			...element.noWrap === true ? { wrap: false } : {}
		});
		return;
	}
	if (element.kind === "image") {
		if (element.imagePath === void 0) throw new PptError("PPT_CREATE_ASSET_MISSING", `image path missing for ${element.id}`);
		const path = imageSource(element.imagePath, workspace, artifactRoot);
		const fit = element.style.objectFit === "contain" ? "contain" : "cover";
		slide.addImage({
			path,
			...base,
			sizing: {
				type: fit,
				w: base.w,
				h: base.h
			},
			transparency: Math.round((1 - element.style.opacity) * 100)
		});
		return;
	}
	if (element.kind === "svg") {
		if (element.svg === void 0) throw new PptError("PPT_CREATE_UNSUPPORTED_ELEMENT", `SVG markup missing for ${element.id}`);
		const data = `data:image/svg+xml;base64,${Buffer.from(element.svg).toString("base64")}`;
		slide.addImage({
			data,
			...base,
			sizing: {
				type: "contain",
				w: base.w,
				h: base.h
			}
		});
		return;
	}
	if (element.kind === "table") {
		slide.addTable((element.table ?? []).map((row) => row.map((cell) => ({ text: cell }))), {
			...base,
			border: {
				type: "solid",
				color: color(element.style.borderColor)?.hex ?? "999999",
				pt: pxToPoints(Math.max(1, element.style.borderWidthPx))
			},
			color: color(element.style.color)?.hex ?? "000000",
			fill: color(element.style.backgroundColor)?.hex ?? "FFFFFF",
			fontFace: element.style.fontFamily,
			fontSize: pxToPoints(element.style.fontSizePx),
			margin: 0
		});
		return;
	}
	const fill = color(element.style.backgroundColor);
	const line = color(element.style.borderColor);
	const radius = Number.parseFloat(element.style.borderRadius);
	const shape = /%/u.test(element.style.borderRadius) && radius >= 50 ? pptx.ShapeType.ellipse : radius > 0 ? pptx.ShapeType.roundRect : pptx.ShapeType.rect;
	slide.addShape(shape, {
		...base,
		fill: fill === void 0 ? { type: "none" } : {
			color: fill.hex,
			transparency: fill.transparency
		},
		line: element.style.borderStyle === "none" || element.style.borderWidthPx <= 0 || line === void 0 ? { type: "none" } : {
			color: line.hex,
			transparency: line.transparency,
			width: pxToPoints(element.style.borderWidthPx)
		}
	});
}
function relationshipSource(path) {
	if (path === "_rels/.rels") return "";
	const index = path.indexOf("/_rels/");
	if (index < 0 || !path.endsWith(".rels")) return "";
	return `${path.slice(0, index)}/${path.slice(index + 7, -5)}`;
}
function inspectPptxPackage(data, expectedPages, preloaded) {
	const files = preloaded ?? unzipPptxPackage(data);
	const names = Object.keys(files).sort();
	for (const required of [
		"[Content_Types].xml",
		"_rels/.rels",
		"ppt/presentation.xml",
		"ppt/_rels/presentation.xml.rels"
	]) if (files[required] === void 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `PPTX entry is missing: ${required}`);
	const slideNames = names.filter((name) => /^ppt\/slides\/slide\d+\.xml$/u.test(name)).sort((a, b) => Number(a.match(/\d+/u)[0]) - Number(b.match(/\d+/u)[0]));
	if (slideNames.length !== expectedPages) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `expected ${expectedPages} slides, found ${slideNames.length}`);
	slideNames.forEach((name, index) => {
		if (name !== `ppt/slides/slide${index + 1}.xml`) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `slide sequence is not contiguous at ${name}`);
	});
	const presentation = strFromU8(files["ppt/presentation.xml"]);
	const size = /<p:sldSz\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/u.exec(presentation);
	if (size === null) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "presentation slide size is missing");
	const widthEmu = Number(size[1]);
	const heightEmu = Number(size[2]);
	if (widthEmu !== 12192e3 || heightEmu !== 6858e3) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `unexpected slide size: ${widthEmu}x${heightEmu}`);
	const presentationRels = strFromU8(files["ppt/_rels/presentation.xml.rels"]);
	const relationTargets = /* @__PURE__ */ new Map();
	for (const match of presentationRels.matchAll(/<Relationship\b([^>]*)>/giu)) {
		const id = /\bId="([^"]+)"/iu.exec(match[1])?.[1];
		const target = /\bTarget="([^"]+)"/iu.exec(match[1])?.[1];
		if (id !== void 0 && target !== void 0) relationTargets.set(id, posix.normalize(posix.join("ppt", target)));
	}
	const orderedSlideIds = [...presentation.matchAll(/<p:sldId\b[^>]*\br:id="([^"]+)"/giu)].map((match) => match[1]);
	if (orderedSlideIds.length !== expectedPages) throw new PptError("PPT_CREATE_INVALID_PACKAGE", "presentation slide order list does not match page count");
	orderedSlideIds.forEach((id, index) => {
		if (relationTargets.get(id) !== `ppt/slides/slide${index + 1}.xml`) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `presentation slide order is invalid at page ${index + 1}`);
	});
	for (const name of names.filter((entry) => entry.endsWith(".rels"))) {
		const xml = strFromU8(files[name]);
		if (/TargetMode="External"/iu.test(xml)) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `external relationship is forbidden: ${name}`);
		const source = relationshipSource(name);
		const base = source === "" ? "" : posix.dirname(source);
		for (const match of xml.matchAll(/<Relationship\b[^>]*\bTarget="([^"]+)"[^>]*>/giu)) {
			const target = match[1];
			if (/^[a-z]+:/iu.test(target)) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `non-package relationship target: ${target}`);
			const resolved = target.startsWith("/") ? target.slice(1) : posix.normalize(posix.join(base, target));
			if (files[resolved] === void 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `relationship target is missing: ${resolved}`);
		}
	}
	for (const name of names.filter((entry) => entry.startsWith("ppt/media/") && !entry.endsWith("/"))) if (files[name].byteLength === 0) throw new PptError("PPT_CREATE_INVALID_PACKAGE", `empty media part: ${name}`);
	return {
		pageCount: slideNames.length,
		widthEmu,
		heightEmu,
		entries: names
	};
}
async function createPptx(browser, owner, workspace, htmlPathInput, outlinePathInput, outputPathInput, fallbackMode = "reject", signal, transitions, animations, fontDirs) {
	throwIfAborted(signal, "PPT_CREATE_ABORTED");
	const [htmlPath, outlinePath, outputPath] = await Promise.all([
		resolveWorkspacePath(workspace, htmlPathInput, {
			mustExist: true,
			kind: "file"
		}),
		resolveWorkspacePath(workspace, outlinePathInput, {
			mustExist: true,
			kind: "file"
		}),
		resolveWorkspacePath(workspace, outputPathInput)
	]);
	const artifactRoot = dirname(outlinePath);
	if (dirname(htmlPath) !== artifactRoot || dirname(outputPath) !== artifactRoot) throw new PptError("PPT_CREATE_INPUT_INVALID", "HTML, outline, and PPTX output must share one artifact directory");
	const outline = validatePptOutline(JSON.parse(await readFile(outlinePath, "utf8")));
	try {
		await validateDeckHtmlSource(workspace, artifactRoot, await readFile(htmlPath, "utf8"), outline.length, void 0, false, fontDirs);
	} catch (error) {
		const issues = error instanceof PptError && Array.isArray(error.details?.issues) ? error.details.issues.map(String) : [];
		if (issues.some((issue) => /missing or invalid local asset/iu.test(issue))) throw new PptError("PPT_CREATE_ASSET_MISSING", "HTML references a missing or invalid local asset", {
			cause: error,
			details: { issues }
		});
		throw error;
	}
	let ir;
	try {
		ir = await browser.extractDeckIr(owner, workspace, htmlPath, outline.length, signal);
	} catch (error) {
		if (signal?.aborted) throw new PptError("PPT_CREATE_ABORTED", "PPTX creation was cancelled", { cause: error });
		throw error;
	}
	outline.forEach((slide, index) => {
		ir.slides[index].speakerNotes = slide.content.flatMap((item) => item.kind === "note" && item.purpose === "speaker" ? [item.text] : []);
	});
	const rasterized = [];
	for (const slide of ir.slides) for (const element of slide.elements) {
		if (element.unsupportedReason === void 0) continue;
		if (fallbackMode !== "rasterize-element") throw new PptError("PPT_CREATE_UNSUPPORTED_ELEMENT", `page ${slide.page} element ${element.id}: ${element.unsupportedReason}`);
		const target = join(artifactRoot, "assets", "rasterized", `page-${slide.page}-${element.id}.png`);
		const imagePath = await browser.rasterizeElement(owner, workspace, htmlPath, element.id, target, signal);
		rasterized.push({
			page: slide.page,
			element_id: element.id,
			reason: element.unsupportedReason,
			image_path: imagePath
		});
		element.kind = "image";
		element.imagePath = join(workspace, imagePath);
		delete element.unsupportedReason;
	}
	return writeDeckPptx({
		ir,
		outline,
		workspace,
		artifactRoot,
		outputPath,
		signal,
		...transitions === void 0 ? {} : { transitions },
		...animations === void 0 ? {} : { animations },
		rasterized,
		subject: "Editable PPTX generated from constrained HTML"
	});
}
/** Both HTML and SVG share this writer, OOXML validation and atomic commit. */
async function writeDeckPptx(options) {
	const { ir, outline, workspace, artifactRoot, outputPath, signal, transitions, animations, nativeShapes } = options;
	const rasterized = options.rasterized ?? [];
	const backgroundPlans = /* @__PURE__ */ new Map();
	for (const slide of ir.slides) {
		const plan = planSlideBackground(slide.background);
		if (plan !== void 0) backgroundPlans.set(slide.page, plan);
	}
	const gradientPlans = /* @__PURE__ */ new Map();
	for (const [page, plan] of backgroundPlans) if (plan.gradient !== void 0) gradientPlans.set(page, plan);
	const opacityPlans = /* @__PURE__ */ new Map();
	for (const slide of ir.slides) {
		const entries = slide.elements.filter((element) => element.kind === "text" && element.style.opacity < .999).map((element) => ({
			id: element.id,
			opacity: element.style.opacity
		}));
		if (entries.length > 0) opacityPlans.set(slide.page, entries);
	}
	const pptx = new PptxGenJS();
	pptx.defineLayout({
		name: "DSH_PPT_16_9",
		width: SLIDE_WIDTH_IN,
		height: SLIDE_HEIGHT_IN
	});
	pptx.layout = "DSH_PPT_16_9";
	pptx.author = "DSH PPT";
	pptx.company = "DSH";
	pptx.subject = options.subject ?? "Editable PPTX generated from constrained HTML";
	pptx.title = outline[0]?.title ?? "Presentation";
	let nativeElementCount = 0;
	for (const slideIr of ir.slides) {
		const slide = pptx.addSlide();
		const background = backgroundPlans.get(slideIr.page);
		if (background !== void 0 && background.gradient === void 0) slide.background = { color: background.solid };
		for (const element of slideIr.elements) {
			addNativeElement(pptx, slide, element, workspace, artifactRoot);
			if (!rasterized.some((item) => item.page === slideIr.page && item.element_id === element.id)) nativeElementCount += 1;
		}
		if (slideIr.speakerNotes.length > 0) slide.addNotes(slideIr.speakerNotes.join("\n\n"));
	}
	const temporary = join(artifactRoot, `.deck.${process.pid}.${Date.now()}.pptx`);
	try {
		await pptx.writeFile({
			fileName: temporary,
			compression: true
		});
		throwIfAborted(signal, "PPT_CREATE_ABORTED");
		let bytes = new Uint8Array(await readFile(temporary));
		bytes = rewritePptxSlideBackgrounds(bytes, gradientPlans);
		bytes = rewritePptxTextOpacity(bytes, opacityPlans);
		if (nativeShapes !== void 0 && nativeShapes.size > 0) bytes = rewritePptxSlideShapes(bytes, nativeShapes);
		if (transitions !== void 0) bytes = rewritePptxTransitions(bytes, transitions);
		if (animations !== void 0) bytes = rewritePptxAnimations(bytes, animations);
		inspectPptxPackage(bytes, outline.length);
		await atomicWriteFile(outputPath, bytes, { signal });
		return {
			pptx_path: workspaceRelative(workspace, outputPath),
			page_count: outline.length,
			native_element_count: nativeElementCount,
			rasterized_elements: [...rasterized],
			structural_status: "passed"
		};
	} catch (error) {
		if (signal?.aborted) throw new PptError("PPT_CREATE_ABORTED", "PPTX creation was cancelled", { cause: error });
		throw error;
	} finally {
		await rm(temporary, { force: true });
	}
}
//#endregion
//#region src/ppt-image.ts
const KEYNOTE_SCRIPT = `on run argv
  set inputPath to item 1 of argv
  set outputPath to item 2 of argv
  set inputFile to POSIX file inputPath as alias
  set outputFile to POSIX file outputPath
  tell application "Keynote"
    set sourceDocument to open inputFile
    export sourceDocument to outputFile as slide images with properties {image format:PNG}
    close sourceDocument saving no
  end tell
end run
`;
const POWERPOINT_SCRIPT = `param(
  [Parameter(Mandatory=$true)][string]$InputPptx,
  [Parameter(Mandatory=$true)][string]$OutputDir
)
$ErrorActionPreference = "Stop"
$application = $null
$presentation = $null
try {
  $application = New-Object -ComObject PowerPoint.Application
  $presentation = $application.Presentations.Open($InputPptx, $true, $true, $false)
  $presentation.Export($OutputDir, "PNG", 1280, 720)
  Write-Output ("PowerPoint " + $application.Version)
} finally {
  if ($presentation -ne $null) { $presentation.Close() }
  if ($application -ne $null) { $application.Quit() }
  if ($presentation -ne $null) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($presentation) }
  if ($application -ne $null) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($application) }
}
`;
const POWERPOINT_MAC_SCREEN_SCRIPT = `on run argv
  set inputPath to item 1 of argv
  set outputDirectory to item 2 of argv
  set pageCount to (item 3 of argv) as integer
  set captureBinary to item 4 of argv
  set screenIndex to (item 5 of argv) as integer
  set inputFile to POSIX file inputPath as alias
  set sourcePresentation to missing value
  set showView to missing value
  tell application "Microsoft PowerPoint"
    try
      activate
      open inputFile
      set sourcePresentation to active presentation
      set settings to slide show settings of sourcePresentation
      try
        set advance mode of settings to slide show advance manual advance
      end try
      try
        set range type of settings to slide show range show all
      end try
      try
        set loop until stopped of settings to false
      end try
      try
        set show with presenter of settings to false
      end try
      set showWindow to run slide show settings
      set showView to slideshow view of showWindow
      delay 1
      repeat with pageNumber from 1 to pageCount
        if pageNumber > 1 then
          go to next slide showView
          delay 1
        end if
        set targetPath to outputDirectory & "/page-" & my zeroPad(pageNumber) & ".png"
        do shell script quoted form of captureBinary & " -x -D " & screenIndex & " " & quoted form of targetPath
      end repeat
      exit slide show showView
      close sourcePresentation saving no
    on error errorMessage number errorNumber
      try
        if showView is not missing value then exit slide show showView
      end try
      try
        if sourcePresentation is not missing value then close sourcePresentation saving no
      end try
      error errorMessage number errorNumber
    end try
  end tell
end run

on zeroPad(pageNumber)
  if pageNumber < 10 then return "00" & pageNumber
  if pageNumber < 100 then return "0" & pageNumber
  return pageNumber as text
end zeroPad
`;
const PPTX_EXTENSION = /\.pptx$/iu;
/** Basename of a PPTX path without its extension, regardless of extension casing. */
function pptxBaseName(path) {
	return basename(path).replace(PPTX_EXTENSION, "");
}
function xmlEscape(value) {
	return value.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll("\"", "&quot;").replaceAll("'", "&apos;");
}
function fontconfigDocument(fontDirs, cacheDir) {
	return `<?xml version="1.0"?>\n<!DOCTYPE fontconfig SYSTEM "fonts.dtd">\n<fontconfig>\n${[...new Set(fontDirs.map((path) => path.replaceAll("\\", "/")))].map((path) => `  <dir>${xmlEscape(path)}</dir>`).join("\n")}\n  <cachedir>${xmlEscape(cacheDir.replaceAll("\\", "/"))}</cachedir>\n  <config><rescan><int>30</int></rescan></config>\n</fontconfig>\n`;
}
function pptxPageCount(data) {
	let files;
	try {
		files = unzipSync(data);
	} catch (error) {
		throw new PptError("PPT_CREATE_INVALID_PACKAGE", "PPTX is not a readable ZIP package", { cause: error });
	}
	const pages = Object.keys(files).filter((name) => /^ppt\/slides\/slide\d+\.xml$/u.test(name)).length;
	boundedInteger(pages, "PPTX page count", 1, DEFAULT_LIMITS.maxSlides);
	inspectPptxPackage(data, pages);
	return pages;
}
async function firstExecutable(subprocess, candidates, signal) {
	for (const candidate of candidates) try {
		return await subprocess.resolveExecutable(candidate, void 0, signal);
	} catch {}
}
async function firstExisting(candidates) {
	for (const candidate of candidates) try {
		await access(candidate);
		return candidate;
	} catch {}
}
async function fingerprint(path, fallback) {
	if (path === void 0) return fallback;
	try {
		const info = await stat(path);
		return `${basename(path)}:${Math.round(info.mtimeMs)}:${info.size}`;
	} catch {
		return fallback;
	}
}
async function filesRecursively(root) {
	const output = [];
	for (const item of await readdir(root, { withFileTypes: true })) {
		const path = join(root, item.name);
		if (item.isDirectory()) output.push(...await filesRecursively(path));
		else if (item.isFile()) output.push(path);
	}
	return output;
}
function naturalPageNumber(path) {
	const numbers = basename(path).match(/\d+/gu);
	return numbers === null ? Number.MAX_SAFE_INTEGER : Number(numbers.at(-1));
}
function processFailure(name, exitCode, stdout, stderr) {
	const diagnostic = safeErrorMessage(stderr.trim() || stdout.trim(), 1e3);
	return withRenderFailureHint(`${name} exited with ${exitCode ?? "no exit code"}${diagnostic.length === 0 ? "" : `: ${diagnostic}`}`);
}
const ACL_DENIAL_PATTERN = /windows-acl-run|grantWrite|\bWin32\b[^\n]{0,30}\b5\b|access\s+(?:is\s+)?denied|\bEACCES\b|\bEPERM\b/iu;
const APPROVAL_DENIAL_PATTERN = /approval|approve|审批|批准|permission\s+(?:request|prompt)|(?:user|host)\s+(?:denied|rejected)|denied\s+by\s+(?:the\s+)?(?:user|host)/iu;
const ACL_DENIAL_HINT = "修复提示：workspace ACL 拒绝了沙箱授权（windows-acl-run / grantWrite / Win32 5 / access denied）。可改用 --permission-mode danger-full-access，或换一个可写工作区，或检查该目录及其上级目录的 ACL。";
const APPROVAL_DENIAL_HINT = "修复提示：本机原生渲染需要宿主审批但未获批准。可在 dsh-ppt 插件配置中设置 nativeRenderApproval: 'allow'，或在交互 profile 中运行以完成审批。";
/** Actionable remediation for a renderer failure, keyed on its diagnostic text. */
function renderFailureHint(detail) {
	const hints = [];
	if (ACL_DENIAL_PATTERN.test(detail)) hints.push(ACL_DENIAL_HINT);
	if (APPROVAL_DENIAL_PATTERN.test(detail)) hints.push(APPROVAL_DENIAL_HINT);
	return hints.length === 0 ? void 0 : hints.join("\n");
}
function withRenderFailureHint(message) {
	const hint = renderFailureHint(message);
	return hint === void 0 || message.includes(hint) ? message : `${message}\n${hint}`;
}
async function createContactSheets(workspace, previews, targetDir, signal) {
	const results = [];
	await mkdir(targetDir, { recursive: true });
	for (let start = 0; start < previews.length; start += 4) {
		throwIfAborted(signal);
		const paths = previews.slice(start, start + 4);
		const composites = await Promise.all(paths.map(async (path, index) => ({
			input: await sharp(join(workspace, path)).resize(620, 349, {
				fit: "contain",
				background: "#FFFFFF"
			}).png().toBuffer(),
			left: index % 2 * 640 + 10,
			top: Math.floor(index / 2) * 360 + 5
		})));
		const target = join(targetDir, `contact-sheet-${String(start / 4 + 1).padStart(3, "0")}.png`);
		await atomicWriteFile(target, await sharp({ create: {
			width: 1280,
			height: 720,
			channels: 4,
			background: "#E5E7EB"
		} }).composite(composites).png().toBuffer(), {
			overwrite: true,
			signal
		});
		results.push(workspaceRelative(workspace, target));
	}
	return results;
}
var PptImageRuntime = class {
	subprocess;
	sandbox;
	resources;
	executables;
	fontDirs;
	platform;
	constructor(subprocess, sandbox, resources, executables = {}, fontDirs = [], platform = process.platform) {
		this.subprocess = subprocess;
		this.sandbox = sandbox;
		this.resources = resources;
		this.executables = executables;
		this.fontDirs = fontDirs;
		this.platform = platform;
	}
	async render(owner, workspace, pptxPathInput, options = {}, signal) {
		throwIfAborted(signal);
		const pptxPath = await resolveWorkspacePath(workspace, pptxPathInput, {
			mustExist: true,
			kind: "file"
		});
		if (!PPTX_EXTENSION.test(pptxPath)) throw new PptError("PPT_PATH_INVALID", "ppt_image requires a .pptx file");
		const bytes = new Uint8Array(await readFile(pptxPath));
		const pageCount = pptxPageCount(bytes);
		const hash = createHash("sha256").update(bytes).digest("hex");
		const artifactRoot = dirname(pptxPath);
		const outputDirectory = await resolveWorkspacePath(workspace, options.outputDirectory ?? join(workspaceRelative(workspace, artifactRoot), "preview", "pptx"));
		if (dirname(dirname(outputDirectory)) !== artifactRoot && dirname(outputDirectory) !== artifactRoot) throw new PptError("PPT_PATH_INVALID", "ppt_image output directory must remain inside the PPTX artifact directory");
		await mkdir(outputDirectory, { recursive: true });
		const manifestPath = join(outputDirectory, "render-manifest.json");
		const attempts = [];
		if (this.subprocess === void 0 || this.sandbox === void 0) return {
			status: "not_available",
			page_count: pageCount,
			image_paths: [],
			contact_sheet_paths: [],
			cached: false,
			attempts: [{
				backend: "libreoffice",
				status: "not_available",
				message: "DSH subprocess or sandbox service is unavailable"
			}],
			warnings: []
		};
		const requested = options.backend ?? "auto";
		for (const backend of pptImageBackendOrder(this.platform, requested)) {
			throwIfAborted(signal);
			const available = await this.discover(backend, signal);
			if (available === void 0) {
				attempts.push({
					backend,
					status: "not_available",
					message: `${backend} rendering dependencies were not found`
				});
				continue;
			}
			if (options.force !== true) {
				const cached = await this.cachedResult(workspace, manifestPath, hash, available, attempts);
				if (cached !== void 0) return cached;
			}
			const temporary = join(artifactRoot, `.ppt-image-${randomUUID()}`);
			const rawDirectory = join(temporary, "raw");
			const normalizedDirectory = join(temporary, "normalized");
			await Promise.all([mkdir(rawDirectory, { recursive: true }), mkdir(normalizedDirectory, { recursive: true })]);
			this.resources.open(owner, workspace);
			const untrack = this.resources.trackTemporaryPath(owner, temporary);
			try {
				await this.renderBackend(available, workspace, pptxPath, temporary, rawDirectory, options.nativeAutomationApproved === true, options.screenIndex, signal);
				const rawImages = (await filesRecursively(rawDirectory)).filter((path) => /\.png$/iu.test(path)).sort((left, right) => naturalPageNumber(left) - naturalPageNumber(right) || left.localeCompare(right));
				if (rawImages.length !== pageCount) throw new PptError("PPT_RENDER_FAILED", `${backend} rendered ${rawImages.length} pages, expected ${pageCount}`);
				const normalized = [];
				for (let index = 0; index < rawImages.length; index += 1) {
					throwIfAborted(signal);
					const source = rawImages[index];
					const metadata = await sharp(source, { limitInputPixels: DEFAULT_LIMITS.maxImagePixels }).metadata();
					if (metadata.width === void 0 || metadata.height === void 0) throw new PptError("PPT_RENDER_FAILED", `${basename(source)} has no decodable dimensions`);
					const ratio = metadata.width / metadata.height;
					const target = join(normalizedDirectory, `page-${String(index + 1).padStart(3, "0")}.png`);
					let pipeline = sharp(source, { limitInputPixels: DEFAULT_LIMITS.maxImagePixels }).flatten({ background: "#FFFFFF" });
					if (available.captureMethod === "screen-capture") {
						const targetRatio = 16 / 9;
						if (ratio > targetRatio) {
							const width = Math.max(1, Math.floor(metadata.height * targetRatio));
							pipeline = pipeline.extract({
								left: Math.floor((metadata.width - width) / 2),
								top: 0,
								width,
								height: metadata.height
							});
						} else {
							const height = Math.max(1, Math.floor(metadata.width / targetRatio));
							pipeline = pipeline.extract({
								left: 0,
								top: Math.floor((metadata.height - height) / 2),
								width: metadata.width,
								height
							});
						}
					} else if (Math.abs(ratio / (16 / 9) - 1) > .03) throw new PptError("PPT_RENDER_FAILED", `${basename(source)} is not a supported 16:9 slide image`);
					await pipeline.resize(1280, 720, { fit: "fill" }).toColourspace("srgb").png().toFile(target);
					normalized.push(target);
				}
				for (const name of await readdir(outputDirectory)) if (/^page-\d+\.png$/u.test(name)) await rm(join(outputDirectory, name), {
					force: true,
					maxRetries: 10,
					retryDelay: 100
				});
				const imagePaths = [];
				for (let index = 0; index < normalized.length; index += 1) {
					const target = join(outputDirectory, `page-${String(index + 1).padStart(3, "0")}.png`);
					await atomicWriteFile(target, await readFile(normalized[index]), {
						overwrite: true,
						signal
					});
					imagePaths.push(workspaceRelative(workspace, target));
				}
				const contactRoot = dirname(outputDirectory);
				for (const name of await readdir(contactRoot)) if (/^contact-sheet-\d+\.png$/u.test(name)) await rm(join(contactRoot, name), {
					force: true,
					maxRetries: 10,
					retryDelay: 100
				});
				const contactSheets = await createContactSheets(workspace, imagePaths, contactRoot, signal);
				const warnings = available.captureMethod === "screen-capture" ? ["PowerPoint screen capture is a last-resort renderer; slide animations and multi-display configuration can affect the captured frame."] : [];
				await atomicWriteJson(manifestPath, {
					version: 2,
					pptx_path: workspaceRelative(workspace, pptxPath),
					pptx_sha256: hash,
					backend,
					backend_version: available.version,
					capture_method: available.captureMethod,
					page_count: pageCount,
					image_paths: imagePaths,
					contact_sheet_paths: contactSheets,
					warnings,
					generated_at: (/* @__PURE__ */ new Date()).toISOString()
				}, {
					overwrite: true,
					signal
				});
				attempts.push({
					backend,
					capture_method: available.captureMethod,
					status: "passed",
					message: `${backend} rendered ${pageCount} pages`
				});
				return {
					status: "passed",
					backend,
					backend_version: available.version,
					capture_method: available.captureMethod,
					page_count: pageCount,
					image_paths: imagePaths,
					contact_sheet_paths: contactSheets,
					manifest_path: workspaceRelative(workspace, manifestPath),
					cached: false,
					attempts,
					warnings
				};
			} catch (error) {
				if (signal?.aborted) throwIfAborted(signal);
				attempts.push({
					backend,
					capture_method: available.captureMethod,
					status: "failed",
					message: withRenderFailureHint(safeErrorMessage(error))
				});
			} finally {
				try {
					await rm(temporary, {
						recursive: true,
						force: true,
						maxRetries: 10,
						retryDelay: 100
					});
					untrack();
				} catch {}
			}
		}
		return {
			status: attempts.some((attempt) => attempt.status === "failed") ? "failed" : "not_available",
			page_count: pageCount,
			image_paths: [],
			contact_sheet_paths: [],
			cached: false,
			attempts,
			warnings: []
		};
	}
	async discover(backend, signal) {
		if (backend === "keynote") {
			if (this.platform !== "darwin") return void 0;
			const [osascript, keynote] = await Promise.all([firstExecutable(this.subprocess, this.executables.osascript ?? appleScriptCandidates(this.platform), signal), firstExisting(this.executables.keynote ?? keynoteCandidates(this.platform))]);
			if (osascript === void 0 || keynote === void 0) return void 0;
			return {
				backend,
				captureMethod: "native-export",
				version: await fingerprint(keynote, "Keynote"),
				executables: {
					osascript,
					keynote
				}
			};
		}
		if (backend === "powerpoint") {
			if (this.platform === "darwin") {
				const [osascript, powerpoint, screencapture] = await Promise.all([
					firstExecutable(this.subprocess, this.executables.osascript ?? appleScriptCandidates(this.platform), signal),
					firstExisting(this.executables.powerpoint ?? powerPointCandidates(this.platform)),
					firstExecutable(this.subprocess, this.executables.screencapture ?? screenCaptureCandidates(this.platform), signal)
				]);
				if (osascript === void 0 || powerpoint === void 0 || screencapture === void 0) return void 0;
				return {
					backend,
					captureMethod: "screen-capture",
					version: await fingerprint(powerpoint, "PowerPoint-screen-capture"),
					executables: {
						osascript,
						powerpoint,
						screencapture
					}
				};
			}
			if (this.platform !== "win32") return void 0;
			const powershell = await firstExecutable(this.subprocess, this.executables.powershell ?? powerShellCandidates(this.platform), signal);
			if (powershell === void 0) return void 0;
			const powerpoint = await firstExisting(this.executables.powerpoint ?? powerPointCandidates(this.platform));
			return {
				backend,
				captureMethod: "native-export",
				version: await fingerprint(powerpoint, "PowerPoint-COM"),
				executables: {
					powershell,
					...powerpoint === void 0 ? {} : { powerpoint }
				}
			};
		}
		const [soffice, pdftoppm] = await Promise.all([firstExecutable(this.subprocess, this.executables.soffice ?? libreOfficeCandidates(this.platform), signal), firstExecutable(this.subprocess, this.executables.pdftoppm ?? pdfToPpmCandidates(this.platform), signal)]);
		if (soffice === void 0 || pdftoppm === void 0) return void 0;
		return {
			backend,
			captureMethod: "pdf-raster",
			version: await fingerprint(soffice, "LibreOffice"),
			executables: {
				soffice,
				pdftoppm
			}
		};
	}
	async cachedResult(workspace, manifestPath, hash, available, attempts) {
		try {
			const manifest = JSON.parse(await readFile(manifestPath, "utf8"));
			if (manifest.version !== 2 || manifest.pptx_sha256 !== hash || manifest.backend !== available.backend || manifest.backend_version !== available.version || manifest.capture_method !== available.captureMethod) return void 0;
			for (const path of [...manifest.image_paths, ...manifest.contact_sheet_paths]) await resolveWorkspacePath(workspace, path, {
				mustExist: true,
				kind: "file"
			});
			attempts.push({
				backend: available.backend,
				capture_method: available.captureMethod,
				status: "passed",
				message: "reused complete render cache"
			});
			return {
				status: "passed",
				backend: manifest.backend,
				backend_version: manifest.backend_version,
				capture_method: manifest.capture_method,
				page_count: manifest.page_count,
				image_paths: manifest.image_paths,
				contact_sheet_paths: manifest.contact_sheet_paths,
				manifest_path: workspaceRelative(workspace, manifestPath),
				cached: true,
				attempts,
				warnings: manifest.warnings
			};
		} catch {
			return;
		}
	}
	async renderBackend(available, workspace, pptxPath, temporary, rawDirectory, nativeAutomationApproved, screenIndexInput, signal) {
		if (available.backend === "keynote") {
			const script = join(temporary, "render.applescript");
			await atomicWriteText(script, KEYNOTE_SCRIPT, { signal });
			const output = join(rawDirectory, "export");
			const argv = [
				available.executables.osascript,
				script,
				pptxPath,
				output
			];
			const command = nativeAutomationApproved ? argv : (await this.sandbox.confine(argv, {
				mode: "workspace-write",
				workspaceRoot: workspace
			})).argv;
			const result = await runCollected(this.subprocess, command, {
				cwd: dirname(pptxPath),
				signal,
				timeoutMs: 9e4,
				maxOutputBytes: 32768
			});
			if (result.exitCode !== 0) throw new PptError("PPT_RENDER_FAILED", processFailure("Keynote export", result.exitCode, result.stdout, result.stderr));
			return;
		}
		if (available.backend === "powerpoint") {
			if (this.platform === "darwin") {
				const screenIndex = screenIndexInput ?? 1;
				boundedInteger(screenIndex, "screen_index", 1, 16);
				const script = join(temporary, "render-powerpoint-screen.applescript");
				const sourceCopy = join(temporary, "source.pptx");
				await copyFile(pptxPath, sourceCopy);
				await atomicWriteText(script, POWERPOINT_MAC_SCREEN_SCRIPT, { signal });
				const argv = [
					available.executables.osascript,
					script,
					sourceCopy,
					rawDirectory,
					String(pptxPageCount(new Uint8Array(await readFile(sourceCopy)))),
					available.executables.screencapture,
					String(screenIndex)
				];
				const command = nativeAutomationApproved ? argv : (await this.sandbox.confine(argv, {
					mode: "workspace-write",
					workspaceRoot: workspace
				})).argv;
				const result = await runCollected(this.subprocess, command, {
					cwd: dirname(pptxPath),
					signal,
					timeoutMs: 18e4,
					maxOutputBytes: 32768
				});
				if (result.exitCode !== 0) throw new PptError("PPT_RENDER_FAILED", processFailure("PowerPoint screen capture", result.exitCode, result.stdout, result.stderr));
				return;
			}
			const script = join(temporary, "render.ps1");
			const output = join(rawDirectory, "export");
			await mkdir(output, { recursive: true });
			await atomicWriteText(script, POWERPOINT_SCRIPT, { signal });
			const argv = [
				available.executables.powershell,
				"-NoProfile",
				"-NonInteractive",
				"-ExecutionPolicy",
				"Bypass",
				"-File",
				script,
				"-InputPptx",
				pptxPath,
				"-OutputDir",
				output
			];
			const command = nativeAutomationApproved ? argv : (await this.sandbox.confine(argv, {
				mode: "workspace-write",
				workspaceRoot: workspace
			})).argv;
			const result = await runCollected(this.subprocess, command, {
				cwd: dirname(pptxPath),
				signal,
				timeoutMs: 9e4,
				maxOutputBytes: 32768
			});
			if (result.exitCode !== 0) throw new PptError("PPT_RENDER_FAILED", processFailure("PowerPoint export", result.exitCode, result.stdout, result.stderr));
			return;
		}
		const profile = join(temporary, "profile");
		const fontCache = join(temporary, "font-cache");
		const fontconfig = join(temporary, "fonts.conf");
		const pdfDirectory = join(temporary, "pdf");
		await Promise.all([
			mkdir(profile, { recursive: true }),
			mkdir(fontCache, { recursive: true }),
			mkdir(pdfDirectory, { recursive: true })
		]);
		const renderFontDirs = [...systemFontDirectories(this.platform), ...this.fontDirs];
		await atomicWriteText(fontconfig, fontconfigDocument(renderFontDirs, fontCache), { signal });
		const renderEnv = {
			FONTCONFIG_FILE: fontconfig,
			FONTCONFIG_PATH: temporary,
			XDG_CACHE_HOME: fontCache,
			SAL_PRIVATE_FONTPATH: renderFontDirs.join(delimiter)
		};
		const convert = await this.sandbox.confine([
			available.executables.soffice,
			"--headless",
			"--nologo",
			"--nodefault",
			"--nolockcheck",
			"--norestore",
			`-env:UserInstallation=${pathToFileURL(profile).href}`,
			"--convert-to",
			"pdf",
			"--outdir",
			pdfDirectory,
			pptxPath
		], {
			mode: "workspace-write",
			workspaceRoot: workspace
		});
		if (convert.enforcement !== "full") throw new PptError("PPT_RENDER_FAILED", "LibreOffice sandbox enforcement is partial");
		const converted = await runCollected(this.subprocess, convert.argv, {
			cwd: dirname(pptxPath),
			signal,
			timeoutMs: 6e4,
			maxOutputBytes: 32768,
			env: renderEnv
		});
		if (converted.exitCode !== 0) throw new PptError("PPT_RENDER_FAILED", processFailure("LibreOffice", converted.exitCode, converted.stdout, converted.stderr));
		const pdf = join(pdfDirectory, `${pptxBaseName(pptxPath)}.pdf`);
		await access(pdf);
		const raster = await this.sandbox.confine([
			available.executables.pdftoppm,
			"-png",
			"-r",
			"96",
			"-scale-to-x",
			"1280",
			"-scale-to-y",
			"720",
			"-cropbox",
			pdf,
			join(rawDirectory, "page")
		], {
			mode: "workspace-write",
			workspaceRoot: workspace
		});
		const rasterized = await runCollected(this.subprocess, raster.argv, {
			cwd: dirname(pptxPath),
			signal,
			timeoutMs: 6e4,
			maxOutputBytes: 32768
		});
		if (rasterized.exitCode !== 0) throw new PptError("PPT_RENDER_FAILED", processFailure("pdftoppm", rasterized.exitCode, rasterized.stdout, rasterized.stderr));
	}
};
const visualReviewSchema = z.object({
	version: z.literal(1),
	status: z.enum([
		"not_performed",
		"passed",
		"failed",
		"not_available"
	]),
	checklist: z.array(z.string().min(1).max(500)).max(120),
	reviewed_assets: z.array(z.string().min(1).max(500)).max(200),
	findings: z.array(z.object({
		page: z.number().int().positive().optional(),
		severity: z.enum(["warning", "error"]),
		message: z.string().min(1).max(1e3)
	}).strict()).max(500),
	completed_at: z.iso.datetime({ offset: true }).optional()
}).strict();
/**
* Human- and model-readable shape of visual-review.json. The apply step's
* errors repeat it so a caller that only sees the message can still author a
* valid review without reading this module.
*/
const VISUAL_REVIEW_SCHEMA_DESCRIPTION = [
	"Expected visual-review.json shape:",
	"{\"version\":1,\"status\":\"passed\"|\"failed\"|\"not_performed\"|\"not_available\",",
	"\"checklist\":[string],\"reviewed_assets\":[workspace-relative image paths],",
	"\"findings\":[{\"page\"?:number,\"severity\":\"warning\"|\"error\",\"message\":string}],",
	"\"completed_at\"?:\"ISO-8601 datetime\"}.",
	"Start from visual-review.template.json in the artifact directory; status \"not_performed\" means the review is unfinished.",
	"\"passed\" additionally requires the report's render_status to be \"passed\", a non-empty reviewed_assets list covering every contact sheet and high-risk preview, and no error findings."
].join(" ");
/** A schema-valid starter document for visual-review.json. */
function visualReviewTemplate(checklist = REVIEW_BASE_CHECKS) {
	return {
		version: 1,
		status: "not_performed",
		checklist: [...checklist],
		reviewed_assets: [],
		findings: []
	};
}
/** True for an unfinished starter review (the template shape), which is not worth archiving. */
function isTemplateVisualReview(value) {
	if (typeof value !== "object" || value === null) return false;
	const review = value;
	return review.status === "not_performed" && Array.isArray(review.reviewed_assets) && review.reviewed_assets.length === 0 && Array.isArray(review.findings) && review.findings.length === 0;
}
/**
* Keep the last authored review before a quality pass resets visual-review.json.
* Template-shaped placeholders are ignored; a malformed document is archived
* verbatim so a human can still recover it.
*/
async function archiveVisualReview(reviewPath, previousPath = join(dirname(reviewPath), "visual-review.previous.json")) {
	let raw;
	try {
		raw = await readFile(reviewPath, "utf8");
	} catch (error) {
		if (error.code === "ENOENT") return false;
		throw error;
	}
	let parsed;
	try {
		parsed = JSON.parse(raw);
	} catch {
		parsed = void 0;
	}
	if (isTemplateVisualReview(parsed)) return false;
	await copyFile(reviewPath, previousPath);
	return true;
}
async function mapLimited(items, limit, mapper) {
	const results = new Array(items.length);
	let next = 0;
	const workers = Array.from({ length: Math.min(limit, items.length) }, async () => {
		while (true) {
			const index = next;
			next += 1;
			if (index >= items.length) return;
			results[index] = await mapper(items[index], index);
		}
	});
	await Promise.all(workers);
	return results;
}
const REVIEW_BASE_CHECKS = [
	"Inspect every contact sheet for consistency and blank, black, duplicated, or missing pages.",
	"Inspect cover, agenda, data/chart, comparison, ending, and every machine-flagged page at full resolution.",
	"Check text clipping, overlap, hierarchy, alignment, contrast, image quality, stretched images, and font substitution.",
	"Record reviewed asset paths and page-specific findings; do not edit report.json directly."
];
/**
* Build the model-review checklist. `artDirectionReviewChecklist` caps its own output,
* so when a plan has more pages than the returned items cover, append an explicit note
* telling the reviewer how many items were omitted rather than truncating silently.
*/
function buildReviewChecklist(designPlan) {
	const base = [...REVIEW_BASE_CHECKS, ...DESIGN_REVIEW_PROBES];
	if (designPlan === void 0) return [...base, "This deck has no design-plan.json; record that Art Direction fidelity could not be verified."];
	const items = artDirectionReviewChecklist(designPlan);
	const expected = designPlan.slides.length + 2;
	const omitted = Math.max(0, expected - items.length);
	return omitted === 0 ? [...base, ...items] : [
		...base,
		...items,
		`Review checklist truncated: ${omitted} art-direction item(s) were omitted; inspect the remaining pages against the art direction and record findings.`
	];
}
function computeOverallStatus(report) {
	const statuses = [
		report.structural_status,
		report.render_status,
		report.automatic_visual_status,
		report.model_visual_status
	];
	if (statuses.includes("failed")) return "failed";
	return statuses.every((status) => status === "passed") ? "verified" : "unverified";
}
function synchronizeStatuses(report) {
	report.structural_status = report.layers.structural.status;
	report.render_status = report.layers.render.status;
	report.automatic_visual_status = report.layers.automatic_visual.status;
	report.model_visual_status = report.layers.model_visual.status;
	report.overall_status = computeOverallStatus(report);
}
function structuralFindings(data, files, expectedPages) {
	inspectPptxPackage(data, expectedPages, files);
	const findings = [];
	for (let page = 1; page <= expectedPages; page += 1) {
		const xml = strFromU8(files[`ppt/slides/slide${page}.xml`]);
		for (const block of xml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/gu)) {
			if (!/<p:txBody\b/u.test(block[0]) || !/\btxBox="1"/u.test(block[0])) continue;
			if ([...block[0].matchAll(/<a:t>([\s\S]*?)<\/a:t>/gu)].map((match) => match[1].replace(/<[^>]+>/gu, "")).join("").trim().length === 0) findings.push({
				code: "EMPTY_TEXT_BOX",
				severity: "error",
				message: "slide contains an empty text box",
				page
			});
		}
		const pictures = [...xml.matchAll(/<p:pic\b[\s\S]*?<\/p:pic>/gu)];
		const textCount = [...xml.matchAll(/<a:t>\s*[^<\s][\s\S]*?<\/a:t>/gu)].length;
		if (pictures.length === 1 && textCount === 0 && /<a:off x="0" y="0"\/>[\s\S]*?<a:ext cx="12192000" cy="6858000"\/>/u.test(pictures[0][0])) findings.push({
			code: "FULL_PAGE_RASTER",
			severity: "error",
			message: "slide degraded to a single full-page image",
			page
		});
	}
	const allXml = Object.entries(files).filter(([name]) => name.endsWith(".xml")).map(([, bytes]) => strFromU8(bytes)).join("\n");
	const visibleText = [...allXml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/gu)].map((match) => match[1]).join("\n");
	if (/(?:�|\bTODO\b|\bTBD\b|\bPLACEHOLDER\b|待补(?:充|数据)?)/iu.test(visibleText)) findings.push({
		code: "PLACEHOLDER_TEXT",
		severity: "error",
		message: "placeholder or replacement text remains in the PPTX"
	});
	const sizes = [...allXml.matchAll(/<(?:a:rPr|a:defRPr)\b[^>]*\bsz="(\d+)"/gu)].map((match) => Number(match[1]) / 100);
	if (sizes.some((size) => size > 0 && size < 10)) findings.push({
		code: "SMALL_FONT",
		severity: "warning",
		message: `minimum detected font size is ${Math.min(...sizes).toFixed(1)}pt`
	});
	return findings;
}
async function imageQualityFindings(files, expectedPages, signal) {
	const findings = [];
	for (let page = 1; page <= expectedPages; page += 1) {
		throwIfAborted(signal);
		const slide = strFromU8(files[`ppt/slides/slide${page}.xml`]);
		const relName = `ppt/slides/_rels/slide${page}.xml.rels`;
		const rels = files[relName] === void 0 ? "" : strFromU8(files[relName]);
		const targets = /* @__PURE__ */ new Map();
		for (const match of rels.matchAll(/<Relationship\b([^>]*)>/giu)) {
			const id = /\bId="([^"]+)"/iu.exec(match[1])?.[1];
			const target = /\bTarget="([^"]+)"/iu.exec(match[1])?.[1];
			if (id !== void 0 && target !== void 0) targets.set(id, posix.normalize(posix.join("ppt/slides", target)));
		}
		for (const match of slide.matchAll(/<p:pic\b[\s\S]*?<\/p:pic>/gu)) {
			const block = match[0];
			const relationId = /<a:blip\b[^>]*\br:embed="([^"]+)"/iu.exec(block)?.[1];
			const extent = /<a:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/iu.exec(block);
			const target = relationId === void 0 ? void 0 : targets.get(relationId);
			if (extent === null || target === void 0 || files[target] === void 0 || target.endsWith(".svg")) continue;
			let metadata;
			try {
				metadata = await sharp(files[target]).metadata();
			} catch {
				continue;
			}
			if (metadata.width === void 0 || metadata.height === void 0) continue;
			const displayWidth = Number(extent[1]) / 914400 * 96;
			const displayHeight = Number(extent[2]) / 914400 * 96;
			if (metadata.width + 1 < displayWidth || metadata.height + 1 < displayHeight) findings.push({
				code: "LOW_RES_IMAGE",
				severity: "warning",
				message: `${basename(target)} is ${metadata.width}x${metadata.height} but displayed near ${Math.round(displayWidth)}x${Math.round(displayHeight)}`,
				page
			});
			const sourceRatio = metadata.width / metadata.height;
			const displayRatio = displayWidth / displayHeight;
			if (!/<a:srcRect\b/u.test(block) && Math.abs(sourceRatio / displayRatio - 1) > .15) findings.push({
				code: "STRETCHED_IMAGE",
				severity: "error",
				message: `${basename(target)} aspect ratio does not match its uncropped display box`,
				page
			});
		}
	}
	return findings;
}
async function analyzePage(path, page, signal) {
	throwIfAborted(signal);
	const { data, info } = await sharp(path).removeAlpha().raw().toBuffer({ resolveWithObject: true });
	throwIfAborted(signal);
	if (info.width !== 1280 || info.height !== 720) return {
		metrics: {
			page,
			width: info.width,
			height: info.height
		},
		findings: [{
			code: "RENDER_SIZE",
			severity: "error",
			message: `rendered page is ${info.width}x${info.height}, expected 1280x720`,
			page
		}]
	};
	const channels = info.channels;
	const background = [
		data[0],
		data[1],
		data[2]
	];
	let sum = 0;
	let sumSquares = 0;
	let changed = 0;
	let black = 0;
	let edgeChanged = 0;
	let edgePixels = 0;
	for (let y = 0; y < info.height; y += 1) for (let x = 0; x < info.width; x += 1) {
		const offset = (y * info.width + x) * channels;
		const r = data[offset];
		const g = data[offset + 1];
		const b = data[offset + 2];
		const luminance = (r + g + b) / 3;
		sum += luminance;
		sumSquares += luminance * luminance;
		const differs = Math.abs(r - background[0]) + Math.abs(g - background[1]) + Math.abs(b - background[2]) > 45;
		if (differs) changed += 1;
		if (luminance < 5) black += 1;
		if (x < 4 || y < 4 || x >= info.width - 4 || y >= info.height - 4) {
			edgePixels += 1;
			if (differs) edgeChanged += 1;
		}
	}
	const pixels = info.width * info.height;
	const mean = sum / pixels;
	const stdev = Math.sqrt(Math.max(0, sumSquares / pixels - mean * mean));
	const coverage = changed / pixels;
	const blackRatio = black / pixels;
	const edgeRatio = edgeChanged / edgePixels;
	const findings = [];
	if (coverage < .005 || stdev < 1) findings.push({
		code: "BLANK_PAGE",
		severity: "error",
		message: "rendered page is blank or nearly uniform",
		page
	});
	if (blackRatio > .98) findings.push({
		code: "BLACK_PAGE",
		severity: "error",
		message: "rendered page is almost entirely black",
		page
	});
	if (edgeRatio > .12) findings.push({
		code: "EDGE_CONTENT",
		severity: "warning",
		message: "significant content touches the slide boundary",
		page
	});
	return {
		metrics: {
			page,
			width: info.width,
			height: info.height,
			mean,
			stdev,
			content_coverage: coverage,
			black_ratio: blackRatio,
			edge_ratio: edgeRatio
		},
		findings
	};
}
async function compareImages(htmlPath, pptxPath, page, signal) {
	throwIfAborted(signal);
	const left = await sharp(htmlPath).removeAlpha().raw().toBuffer({ resolveWithObject: true });
	const right = await sharp(pptxPath).removeAlpha().raw().toBuffer({ resolveWithObject: true });
	throwIfAborted(signal);
	if (left.info.width !== right.info.width || left.info.height !== right.info.height || left.info.channels !== right.info.channels) return {
		metrics: { page },
		findings: [{
			code: "PREVIEW_DIMENSION_MISMATCH",
			severity: "error",
			message: "HTML and PPTX preview dimensions differ",
			page
		}]
	};
	let total = 0;
	let gross = 0;
	for (let index = 0; index < left.data.length; index += 1) {
		const delta = Math.abs(left.data[index] - right.data[index]);
		total += delta;
		if (delta > 64) gross += 1;
	}
	const meanAbsoluteDifference = total / left.data.length;
	const grossDifferenceRatio = gross / left.data.length;
	const findings = [];
	if (meanAbsoluteDifference > 45 || grossDifferenceRatio > .35) findings.push({
		code: "LAYOUT_DRIFT",
		severity: "error",
		message: `HTML/PPTX render drift is too large (MAD ${meanAbsoluteDifference.toFixed(1)}, gross ${(grossDifferenceRatio * 100).toFixed(1)}%)`,
		page
	});
	else if (meanAbsoluteDifference > 25 || grossDifferenceRatio > .18) findings.push({
		code: "LAYOUT_DRIFT_WARNING",
		severity: "warning",
		message: "HTML/PPTX render difference is elevated",
		page
	});
	return {
		metrics: {
			page,
			mean_absolute_difference: meanAbsoluteDifference,
			gross_difference_ratio: grossDifferenceRatio
		},
		findings
	};
}
function cjkTextRegions(files, expectedPages) {
	const regions = [];
	for (let page = 1; page <= expectedPages; page += 1) {
		const xml = strFromU8(files[`ppt/slides/slide${page}.xml`]);
		for (const match of xml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/gu)) {
			const block = match[0];
			const text = [...block.matchAll(/<a:t>([\s\S]*?)<\/a:t>/gu)].map((item) => item[1]).join("");
			if (!/[\u3400-\u9FFF\uF900-\uFAFF]/u.test(text)) continue;
			const transform = /<a:xfrm\b[^>]*>[\s\S]*?<a:off\b[^>]*\bx="(\d+)"[^>]*\by="(\d+)"[^>]*\/>[\s\S]*?<a:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"[^>]*\/>/u.exec(block);
			if (transform === null) continue;
			regions.push({
				page,
				x: Number(transform[1]) / 9525,
				y: Number(transform[2]) / 9525,
				width: Number(transform[3]) / 9525,
				height: Number(transform[4]) / 9525
			});
		}
	}
	return regions;
}
async function regionEdgeCount(path, region) {
	const left = Math.max(0, Math.min(1279, Math.floor(region.x)));
	const top = Math.max(0, Math.min(719, Math.floor(region.y)));
	const width = Math.max(1, Math.min(1280 - left, Math.ceil(region.width)));
	const height = Math.max(1, Math.min(720 - top, Math.ceil(region.height)));
	const { data, info } = await sharp(path).extract({
		left,
		top,
		width,
		height
	}).removeAlpha().raw().toBuffer({ resolveWithObject: true });
	let edges = 0;
	for (let y = 0; y < height - 1; y += 1) for (let x = 0; x < width - 1; x += 1) {
		const current = (y * width + x) * info.channels;
		const right = current + info.channels;
		const down = current + width * info.channels;
		let delta = 0;
		for (let channel = 0; channel < Math.min(3, info.channels); channel += 1) {
			delta += Math.abs(data[current + channel] - data[right + channel]);
			delta += Math.abs(data[current + channel] - data[down + channel]);
		}
		if (delta > 80) edges += 1;
	}
	return edges;
}
async function cjkRenderFindings(files, htmlPreviews, pptxPreviews, expectedPages, signal) {
	const byPage = /* @__PURE__ */ new Map();
	for (const region of cjkTextRegions(files, expectedPages)) byPage.set(region.page, [...byPage.get(region.page) ?? [], region]);
	const findings = [];
	for (const [page, regions] of byPage) {
		throwIfAborted(signal);
		let htmlEdges = 0;
		let renderedEdges = 0;
		for (const region of regions) {
			htmlEdges += await regionEdgeCount(htmlPreviews[page - 1], region);
			renderedEdges += await regionEdgeCount(pptxPreviews[page - 1], region);
		}
		if (htmlEdges < 100) continue;
		const ratio = renderedEdges / htmlEdges;
		if (ratio < .45) findings.push({
			code: "CJK_GLYPHS_MISSING",
			severity: "error",
			message: `rendered CJK text edge coverage is only ${(ratio * 100).toFixed(1)}% of the HTML preview`,
			page
		});
		else if (ratio < .65) findings.push({
			code: "CJK_FONT_SUBSTITUTION",
			severity: "warning",
			message: `rendered CJK text edge coverage is reduced to ${(ratio * 100).toFixed(1)}% of the HTML preview`,
			page
		});
	}
	return findings;
}
var QualityRuntime = class {
	pptImage;
	constructor(subprocess, sandbox, resources, executables = {}, fontDirs = [], pptImage) {
		this.pptImage = pptImage ?? new PptImageRuntime(subprocess, sandbox, resources, executables, fontDirs);
	}
	async refresh(owner, workspace, pptxPathInput, modelReviewAvailable, signal, nativeAutomationApproved = false) {
		throwIfAborted(signal);
		const pptxPath = await resolveWorkspacePath(workspace, pptxPathInput, {
			mustExist: true,
			kind: "file"
		});
		const artifactRoot = dirname(pptxPath);
		const reportPath = join(artifactRoot, "report.json");
		const visualReviewPath = join(artifactRoot, "visual-review.json");
		let existing;
		try {
			existing = JSON.parse(await readFile(reportPath, "utf8"));
		} catch (error) {
			if (error.code === "ENOENT") return void 0;
			throw error;
		}
		if (existing.version !== 1 || existing.machine_owned !== true || existing.pptx_path !== workspaceRelative(workspace, pptxPath)) throw new PptError("PPT_QUALITY_FAILED", "existing report.json is not the machine report for this PPTX");
		const expectedPages = pptxPageCount(new Uint8Array(await readFile(pptxPath)));
		const previewPaths = Array.from({ length: expectedPages }, (_, index) => workspaceRelative(workspace, join(artifactRoot, "preview", `page-${String(index + 1).padStart(3, "0")}.png`)));
		const htmlPreviews = [];
		try {
			if (existing.conversion?.source !== "svg-lane") {
				await Promise.all(previewPaths.map((path) => resolveWorkspacePath(workspace, path, {
					mustExist: true,
					kind: "file"
				})));
				htmlPreviews.push(...previewPaths);
			}
		} catch {
			htmlPreviews.length = 0;
		}
		return this.evaluate(owner, workspace, workspaceRelative(workspace, pptxPath), htmlPreviews, workspaceRelative(workspace, reportPath), workspaceRelative(workspace, visualReviewPath), expectedPages, modelReviewAvailable, existing.conversion, signal, nativeAutomationApproved);
	}
	async evaluate(owner, workspace, pptxPathInput, htmlPreviewInputs, reportPathInput, visualReviewPathInput, expectedPages, modelReviewAvailable, conversion, signal, nativeAutomationApproved = false) {
		throwIfAborted(signal);
		expectedPages = boundedInteger(expectedPages, "expectedPages", 1, DEFAULT_LIMITS.maxSlides);
		const pptxPath = await resolveWorkspacePath(workspace, pptxPathInput, {
			mustExist: true,
			kind: "file"
		});
		const reportPath = await resolveWorkspacePath(workspace, reportPathInput);
		const visualReviewPath = await resolveWorkspacePath(workspace, visualReviewPathInput);
		const artifactRoot = dirname(pptxPath);
		let designPlan;
		try {
			designPlan = validateArtDirection(JSON.parse(await readFile(join(artifactRoot, "design-plan.json"), "utf8")), expectedPages);
		} catch (error) {
			if (error.code !== "ENOENT") throw error;
		}
		let htmlDesignValidation = {};
		try {
			if (conversion?.source !== "svg-lane") htmlDesignValidation = JSON.parse(await readFile(join(artifactRoot, "design-validation.json"), "utf8"));
		} catch (error) {
			if (error.code !== "ENOENT") throw error;
		}
		const designFindings = [...designPlan === void 0 ? [] : artDirectionFindings(designPlan), ...htmlDesignValidation.findings ?? []].filter((finding, index, all) => all.findIndex((other) => other.code === finding.code && other.page === finding.page) === index);
		const htmlPreviews = await Promise.all(htmlPreviewInputs.map(async (path) => workspaceRelative(workspace, await resolveWorkspacePath(workspace, path, {
			mustExist: true,
			kind: "file"
		}))));
		const report = {
			version: 1,
			machine_owned: true,
			generated_at: (/* @__PURE__ */ new Date()).toISOString(),
			pptx_path: workspaceRelative(workspace, pptxPath),
			structural_status: "not_performed",
			render_status: "not_performed",
			automatic_visual_status: "not_performed",
			model_visual_status: modelReviewAvailable ? "not_performed" : "not_available",
			overall_status: "unverified",
			layers: {
				structural: {
					status: "not_performed",
					findings: []
				},
				render: {
					status: "not_performed",
					findings: []
				},
				automatic_visual: {
					status: "not_performed",
					findings: [],
					pages: [],
					html_comparison_pages: [],
					design_fidelity: {
						mode: designPlan === void 0 ? "legacy" : "directed",
						checks: designPlan === void 0 ? [] : [
							"art-direction-schema",
							"page-sequence",
							"composition-rhythm",
							"frame-budget",
							"review-checklist",
							...htmlDesignValidation.checks ?? []
						],
						pages: htmlDesignValidation.pages ?? designPlan?.slides.map((slide) => ({
							page: slide.page,
							composition: slide.composition,
							density: slide.density,
							background_role: slide.background_role,
							visual_anchor: slide.visual_anchor.kind,
							frame_policy: slide.frame_policy
						})) ?? [],
						findings: designFindings
					}
				},
				model_visual: {
					status: modelReviewAvailable ? "not_performed" : "not_available",
					findings: []
				}
			},
			artifacts: {
				html_previews: htmlPreviews,
				pptx_previews: [],
				contact_sheets: [],
				high_risk_previews: [],
				visual_review: workspaceRelative(workspace, visualReviewPath)
			},
			...conversion === void 0 ? {} : { conversion }
		};
		let pptxFiles;
		try {
			const bytes = new Uint8Array(await readFile(pptxPath));
			report.pptx_sha256 = createHash("sha256").update(bytes).digest("hex");
			const files = unzipPptxPackage(bytes);
			pptxFiles = files;
			report.layers.structural.findings = [...structuralFindings(bytes, files, expectedPages), ...await imageQualityFindings(files, expectedPages, signal)];
			report.layers.structural.status = report.layers.structural.findings.some((item) => item.severity === "error") ? "failed" : "passed";
		} catch (error) {
			report.layers.structural.status = "failed";
			report.layers.structural.findings.push({
				code: "STRUCTURE_INVALID",
				severity: "error",
				message: error instanceof Error ? error.message : String(error)
			});
		}
		const review = {
			version: 1,
			status: modelReviewAvailable ? "not_performed" : "not_available",
			checklist: buildReviewChecklist(designPlan),
			reviewed_assets: [],
			findings: []
		};
		const rendered = await this.pptImage.render(owner, workspace, workspaceRelative(workspace, pptxPath), {
			backend: "auto",
			nativeAutomationApproved
		}, signal);
		if (rendered.status === "not_available") {
			report.layers.render.status = "not_available";
			report.layers.render.findings.push({
				code: "RENDERER_NOT_AVAILABLE",
				severity: "warning",
				message: rendered.attempts.map((attempt) => `${attempt.backend}: ${attempt.message}`).join("; ") || "no supported PPTX renderer was found"
			});
			report.layers.automatic_visual.status = "not_available";
		} else if (rendered.status === "failed") {
			report.layers.render.status = "failed";
			report.layers.render.findings.push({
				code: "RENDER_FAILED",
				severity: "error",
				message: rendered.attempts.map((attempt) => `${attempt.backend}: ${attempt.message}`).join("; ")
			});
			report.layers.automatic_visual.status = "not_performed";
		} else {
			report.layers.render.status = "passed";
			report.layers.render.name = rendered.backend;
			report.layers.render.version = rendered.backend_version;
			report.artifacts.pptx_previews = rendered.image_paths;
			report.artifacts.contact_sheets = rendered.contact_sheet_paths;
			try {
				const analyses = await mapLimited(report.artifacts.pptx_previews, 4, (path, index) => analyzePage(join(workspace, path), index + 1, signal));
				report.layers.automatic_visual.pages = analyses.map((item) => item.metrics);
				const comparable = htmlPreviews.length === expectedPages;
				const comparisons = comparable ? await mapLimited(report.artifacts.pptx_previews, 4, (path, index) => compareImages(join(workspace, htmlPreviews[index]), join(workspace, path), index + 1, signal)) : [];
				const cjkFindings = comparable && pptxFiles !== void 0 ? await cjkRenderFindings(pptxFiles, htmlPreviews.map((path) => join(workspace, path)), report.artifacts.pptx_previews.map((path) => join(workspace, path)), expectedPages, signal) : [];
				report.layers.automatic_visual.html_comparison_pages = comparisons.map((item) => item.metrics);
				report.layers.automatic_visual.findings = [
					...designFindings,
					...analyses.flatMap((item) => item.findings),
					...comparisons.flatMap((item) => item.findings),
					...cjkFindings
				];
				report.layers.automatic_visual.status = report.layers.automatic_visual.findings.some((item) => item.severity === "error") ? "failed" : "passed";
				const risky = /* @__PURE__ */ new Set([...report.layers.structural.findings.flatMap((item) => item.page === void 0 ? [] : [item.page]), ...report.layers.automatic_visual.findings.flatMap((item) => item.page === void 0 ? [] : [item.page])]);
				for (const page of [...risky].sort((a, b) => a - b)) {
					throwIfAborted(signal);
					const source = join(workspace, report.artifacts.pptx_previews[page - 1]);
					const target = join(artifactRoot, "preview", `high-risk-page-${String(page).padStart(3, "0")}.png`);
					await copyFile(source, target);
					report.artifacts.high_risk_previews.push(workspaceRelative(workspace, target));
				}
			} catch (error) {
				if (signal?.aborted) throwIfAborted(signal);
				report.layers.automatic_visual.status = "failed";
				report.layers.automatic_visual.findings.push({
					code: "AUTOMATIC_VISUAL_FAILED",
					severity: "error",
					message: error instanceof Error ? error.message : String(error)
				});
			}
		}
		synchronizeStatuses(report);
		await archiveVisualReview(visualReviewPath);
		await atomicWriteJson(join(artifactRoot, "visual-review.template.json"), visualReviewTemplate(review.checklist), { overwrite: true });
		await atomicWriteJson(visualReviewPath, review, { overwrite: true });
		await atomicWriteJson(reportPath, report, { overwrite: true });
		return report;
	}
	/**
	* Structural report for SVG conversion or when a revised deck still needs rendering.
	*
	* SVG has no HTML previews to compare against and this pass does not ask for
	* a PPTX render, so the two layers that *can* run without either — package
	* structure and image quality — are the two it runs. Everything else is
	* recorded as `not_performed`, which keeps the report honest: `overall_status`
	* stays `unverified` until someone actually calls `ppt_image`.
	*/
	async evaluateStructural(workspace, pptxPathInput, reportPathInput, visualReviewPathInput, expectedPages, modelReviewAvailable, conversion, signal) {
		throwIfAborted(signal);
		expectedPages = boundedInteger(expectedPages, "expectedPages", 1, DEFAULT_LIMITS.maxSlides);
		const pptxPath = await resolveWorkspacePath(workspace, pptxPathInput, {
			mustExist: true,
			kind: "file"
		});
		const reportPath = await resolveWorkspacePath(workspace, reportPathInput);
		const visualReviewPath = await resolveWorkspacePath(workspace, visualReviewPathInput);
		const artifactRoot = dirname(pptxPath);
		let designPlan;
		try {
			designPlan = validateArtDirection(JSON.parse(await readFile(join(artifactRoot, "design-plan.json"), "utf8")), expectedPages);
		} catch (error) {
			if (error.code !== "ENOENT") throw error;
		}
		const designFindings = designPlan === void 0 ? [] : artDirectionFindings(designPlan);
		const reviewTemplate = visualReviewTemplate(buildReviewChecklist(designPlan));
		const report = {
			version: 1,
			machine_owned: true,
			generated_at: (/* @__PURE__ */ new Date()).toISOString(),
			pptx_path: workspaceRelative(workspace, pptxPath),
			structural_status: "not_performed",
			render_status: "not_performed",
			automatic_visual_status: "not_performed",
			model_visual_status: modelReviewAvailable ? "not_performed" : "not_available",
			overall_status: "unverified",
			layers: {
				structural: {
					status: "not_performed",
					findings: []
				},
				render: {
					status: "not_performed",
					findings: []
				},
				automatic_visual: {
					status: "not_performed",
					findings: designFindings,
					pages: [],
					html_comparison_pages: [],
					design_fidelity: {
						mode: designPlan === void 0 ? "legacy" : "directed",
						checks: designPlan === void 0 ? [] : [
							"art-direction-schema",
							"page-sequence",
							"composition-rhythm",
							"frame-budget",
							"review-checklist"
						],
						pages: designPlan?.slides.map((slide) => ({
							page: slide.page,
							composition: slide.composition,
							density: slide.density,
							background_role: slide.background_role,
							visual_anchor: slide.visual_anchor.kind,
							frame_policy: slide.frame_policy
						})) ?? [],
						findings: designFindings
					}
				},
				model_visual: {
					status: modelReviewAvailable ? "not_performed" : "not_available",
					findings: []
				}
			},
			artifacts: {
				html_previews: [],
				pptx_previews: [],
				contact_sheets: [],
				high_risk_previews: [],
				visual_review: workspaceRelative(workspace, visualReviewPath)
			},
			...conversion === void 0 ? {} : { conversion }
		};
		try {
			const bytes = new Uint8Array(await readFile(pptxPath));
			report.pptx_sha256 = createHash("sha256").update(bytes).digest("hex");
			const files = unzipPptxPackage(bytes);
			report.layers.structural.findings = [...structuralFindings(bytes, files, expectedPages), ...await imageQualityFindings(files, expectedPages, signal)];
			report.layers.structural.status = report.layers.structural.findings.some((item) => item.severity === "error") ? "failed" : "passed";
		} catch (error) {
			report.layers.structural.status = "failed";
			report.layers.structural.findings.push({
				code: "STRUCTURE_INVALID",
				severity: "error",
				message: error instanceof Error ? error.message : String(error)
			});
		}
		synchronizeStatuses(report);
		await atomicWriteJson(join(artifactRoot, "visual-review.template.json"), reviewTemplate, { overwrite: true });
		await atomicWriteJson(reportPath, report, { overwrite: true });
		return report;
	}
};
async function applyVisualReview(workspace, reportPathInput, reviewPathInput, pptxPathInput) {
	const reportPath = await resolveWorkspacePath(workspace, reportPathInput, {
		mustExist: true,
		kind: "file"
	});
	const reviewPath = await resolveWorkspacePath(workspace, reviewPathInput, {
		mustExist: true,
		kind: "file"
	});
	const report = JSON.parse(await readFile(reportPath, "utf8"));
	if (pptxPathInput !== void 0 && workspaceRelative(workspace, await resolveWorkspacePath(workspace, pptxPathInput)) !== report.pptx_path) throw new PptError("PPT_QUALITY_FAILED", "quality report is for a different PPTX; refresh the requested deck first");
	const pptxPath = await resolveWorkspacePath(workspace, report.pptx_path, {
		mustExist: true,
		kind: "file"
	});
	if (report.pptx_sha256 !== createHash("sha256").update(await readFile(pptxPath)).digest("hex")) throw new PptError("PPT_QUALITY_FAILED", "quality report does not match the current PPTX bytes; run ppt_image with refresh_quality=true");
	const parsed = visualReviewSchema.safeParse(JSON.parse(await readFile(reviewPath, "utf8")));
	if (!parsed.success) throw new PptError("PPT_QUALITY_FAILED", `visual-review.json does not match the required schema. ${VISUAL_REVIEW_SCHEMA_DESCRIPTION}`, { details: parsed.error.flatten() });
	const review = parsed.data;
	if (review.version !== 1 || ![
		"passed",
		"failed",
		"not_available"
	].includes(review.status)) throw new PptError("PPT_QUALITY_FAILED", `visual-review.json has not been completed with a valid status (status must be one of: passed, failed, not_available; not_performed means the review is unfinished). ${VISUAL_REVIEW_SCHEMA_DESCRIPTION}`);
	if (review.status === "passed" && report.render_status !== "passed") throw new PptError("PPT_QUALITY_FAILED", "a passed visual review requires a render of the current PPTX");
	if (review.status === "passed" && review.reviewed_assets.length === 0) throw new PptError("PPT_QUALITY_FAILED", "a passed visual review must record reviewed asset paths");
	if (review.status === "passed" && review.findings.some((item) => item.severity === "error")) throw new PptError("PPT_QUALITY_FAILED", "a passed visual review cannot contain error findings");
	const reviewedAssets = /* @__PURE__ */ new Set();
	for (const asset of review.reviewed_assets) reviewedAssets.add(workspaceRelative(workspace, await resolveWorkspacePath(workspace, asset, {
		mustExist: true,
		kind: "file"
	})));
	if (review.status === "passed") {
		const missing = [...report.artifacts.contact_sheets, ...report.artifacts.high_risk_previews].filter((asset) => !reviewedAssets.has(asset));
		if (missing.length > 0) throw new PptError("PPT_QUALITY_FAILED", "a passed visual review must cover every contact sheet and high-risk preview", { details: { missing } });
	}
	report.layers.model_visual = {
		status: review.status === "passed" ? "passed" : review.status === "failed" ? "failed" : "not_available",
		findings: review.findings.map((item) => ({
			code: "MODEL_VISUAL_REVIEW",
			severity: item.severity,
			message: item.message,
			...item.page === void 0 ? {} : { page: item.page }
		}))
	};
	synchronizeStatuses(report);
	await atomicWriteJson(reportPath, report, { overwrite: true });
	return report;
}
//#endregion
export { safeErrorMessage as $, SLIDE_LAYOUTS as A, findMotif as B, readEntryBytes as C, createHtmlDeck as D, PPT_HTML_MAX_BYTES as E, gradientCss as F, isLocalFilesystemPath as G, ImageSearchRuntime as H, listThemes as I, workspaceRelative as J, isPathInside as K, planThemePages as L, PPT_THEMES as M, contrastRatio as N, validatePptOutline as O, findTheme as P, runCollected as Q, themeFindings as R, SLIDE_TRANSITION_TYPES as S, throwIfAborted as St, rewriteZip as T, describeImageSearchDegradation as U, renderMotif as V, atomicWriteFile as W, boundedInteger as X, DEFAULT_LIMITS as Y, validatePublicHttpUrl as Z, TEXT_ANIMATION_EFFECTS as _, screenCaptureCandidates as _t, createPptx as a, summarizeFontAvailability as at, SLIDE_TRANSITION_DIRECTIONS as b, asPptError as bt, IDENTITY_MATRIX as c, appleScriptCandidates as ct, parsePoints as d, keynoteCandidates as dt, FONT_REGISTRY as et, parseTransform as f, libreOfficeCandidates as ft, TEXT_ANIMATION_DIRECTIONS as g, pptImageBackendOrder as gt, transformSubPaths as h, powerShellCandidates as ht, PptImageRuntime as i, registeredFont as it, SLIDE_TYPES as j, writePptOutline as k, dashFromArray as l, browserSystemCandidates as lt, polylineToSubPaths as m, powerPointCandidates as mt, applyVisualReview as n, discoverRegisteredFonts as nt, inspectPptxPackage as o, installFontFile as ot, pathBounds as p, pdfToPpmCandidates as pt, resolveWorkspacePath as q, isTemplateVisualReview as r, installedFontsAsDiscovered as rt, writeDeckPptx as s, listInstalledFonts as st, QualityRuntime as t, buildFontCatalog as tt, parsePathData as u, isSupportedPlatform as ut, TEXT_ANIMATION_STARTS as v, PPT_ERROR_CODES as vt, readZipDirectory as w, SLIDE_TRANSITION_SPEEDS as x, describeIssues as xt, planSlideAnimations as y, PptError as yt, validateTheme as z };

//# sourceMappingURL=quality-rq_vwbDO.mjs.map