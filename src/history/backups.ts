/*
 * Backups written by DocxPlugin.backup(): `<plugin dir>/backups/<path with __>__<timestamp>.docx`.
 * Listing and restoring are kept here, behind a small file system interface (a subset of
 * Obsidian's DataAdapter), so they can be tested without Obsidian.
 */
import JSZip from "jszip";

export interface BackupFs {
	exists(path: string): Promise<boolean>;
	list(path: string): Promise<{ files: string[]; folders: string[] }>;
	readBinary(path: string): Promise<ArrayBuffer>;
}

export interface BackupEntry { path: string; name: string; time: Date | null; label: string }

/** Same rule as DocxPlugin.backup() in main.ts. */
export const backupStem = (filePath: string) => filePath.replace(/\.docx$/i, "").replace(/[\\/:*?"<>|]/g, "__");

const STAMP = /^(\d{4})-(\d{2})-(\d{2})_(\d{2})(\d{2})(\d{2})\.docx$/i; // moment format YYYY-MM-DD_HHmmss (local time)
const ISO_STAMP = /^(\d{4})-(\d{2})-(\d{2})T(\d{2})-(\d{2})-(\d{2})-(\d{3})Z\.docx$/i; // fallback: ISO with : and . replaced

/** Parses the timestamp part of a backup name ("2026-11-21_143005.docx"); null when it is not one. */
export function parseStamp(rest: string): Date | null {
	let m = STAMP.exec(rest);
	if (m) return new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +m[6]);
	m = ISO_STAMP.exec(rest);
	if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +m[6], +m[7]));
	return null;
}

const pad = (n: number) => String(n).padStart(2, "0");
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

/** "Today 14:30:05", "Yesterday 09:12:00", "3 Nov 2026 16:45" */
export function formatTime(d: Date, now = new Date()): string {
	const hms = `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
	const day = (x: Date) => new Date(x.getFullYear(), x.getMonth(), x.getDate()).getTime();
	const diff = Math.round((day(now) - day(d)) / 86400000);
	if (diff === 0) return "Today " + hms;
	if (diff === 1) return "Yesterday " + hms;
	return `${d.getDate()} ${MONTHS[d.getMonth()]} ${d.getFullYear()} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

/** Backups of one document, newest first. */
export async function listBackups(fs: BackupFs, dir: string, filePath: string, now = new Date()): Promise<BackupEntry[]> {
	if (!(await fs.exists(dir))) return [];
	const stem = backupStem(filePath) + "__";
	const out: BackupEntry[] = [];
	for (const p of (await fs.list(dir)).files) {
		const name = p.slice(p.lastIndexOf("/") + 1);
		if (!name.startsWith(stem)) continue;
		const time = parseStamp(name.slice(stem.length));
		if (!time) continue; // another document whose name starts the same way
		out.push({ path: p, name, time, label: formatTime(time, now) });
	}
	out.sort((a, b) => (b.time!.getTime() - a.time!.getTime()) || b.name.localeCompare(a.name));
	return out;
}

/** Throws unless the bytes are a readable Word package. */
export async function assertDocx(data: ArrayBuffer | Uint8Array): Promise<void> {
	let zip: JSZip;
	try { zip = await JSZip.loadAsync(data); } catch { throw new Error("The backup is not a readable Word document."); }
	if (!zip.file("word/document.xml") && !zip.file("_rels/.rels")) throw new Error("The backup is not a Word document.");
}

export interface RestoreDeps {
	fs: BackupFs;
	/** saves unsaved edits in an open view first, so they end up in the safety backup */
	flush?(): Promise<void>;
	readCurrent(): Promise<ArrayBuffer>;
	/** writes a backup of the current bytes (DocxPlugin.backup, which also prunes old backups) */
	backupCurrent(data: ArrayBuffer): Promise<void>;
	writeCurrent(data: ArrayBuffer): Promise<void>;
	reload(): Promise<void>;
}

/**
 * Restores a backup: the backup is read before anything else (making the safety backup may
 * prune old backups, including this one), then the current file is backed up, then the
 * backup bytes replace it and open views reload.
 */
export async function restoreBackup(deps: RestoreDeps, backupPath: string): Promise<void> {
	await deps.flush?.();
	const bytes = await deps.fs.readBinary(backupPath);
	await assertDocx(bytes);
	const current = await deps.readCurrent();
	await deps.backupCurrent(current);
	await deps.writeCurrent(bytes);
	await deps.reload();
}
