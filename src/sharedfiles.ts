import { Command } from "commander";
import { chmodSync, createWriteStream, existsSync, mkdirSync, readFileSync, renameSync, statSync, unlinkSync } from "fs";
import { Readable } from "stream";
import { pipeline } from "stream/promises";
import { createHash } from "crypto";
import { join, resolve as resolvePath } from "path";
import { homedir } from "os";
import { GraphError, graphRawRequest, graphRequest, out, err } from "./graph.js";
import { QuickXorHash } from "./quickxor.js";

// Read-only access to a SharePoint or OneDrive sharing link, as the signed-in
// account (Graph /shares/{u!base64url(link)}). The link is a secret: it is read
// from an argument, --url-file or stdin, and never printed. Errors show only the
// HTTP status and the Graph error code.

export function shareId(url: string): string {
  const b64 = Buffer.from(url, "utf8").toString("base64").replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
  return `u!${b64}`;
}

// A local file name from a remote one: one segment, no separators or control characters.
export function safeLocalName(name: string): string {
  const n = name.replace(/[\u0000-\u001f\u007f/\\]/g, "_").trim();
  if (!n || n === "." || n === "..") return "_";
  return n.startsWith(".") ? `_${n}` : n;
}

function sharedFail(e: any): never {
  if (e instanceof GraphError) {
    let code = "";
    try {
      const body = String(e.message).replace(/^Graph API \d+:\s*/, "");
      code = JSON.parse(body)?.error?.code || "";
    } catch {
      // no JSON body
    }
    const hint =
      e.status === 403 || e.status === 401
        ? " The signed-in account may not be allowed on this link, or the token lacks a files scope (Files.Read.All)."
        : "";
    err(`Graph answered ${e.status}${code ? ` (${code})` : ""} for the sharing link.${hint}`, `SHARED_${e.status}`);
  }
  err(`Failed: ${String(e?.message || e).replace(/https?:\/\/\S+/g, "<url>")}`, "SHARED_FAILED");
}

async function readUrl(arg: string | undefined, opts: { urlFile?: string }): Promise<string> {
  let url = arg;
  if (!url && opts.urlFile) url = readFileSync(resolvePath(opts.urlFile.replace(/^~(?=\/|$)/, homedir())), "utf8");
  if (!url && !process.stdin.isTTY) {
    const chunks: Buffer[] = [];
    for await (const c of process.stdin) chunks.push(c as Buffer);
    url = Buffer.concat(chunks).toString("utf8");
  }
  url = (url || "").trim();
  if (!/^https:\/\//.test(url)) err("Give the sharing link as an argument, --url-file PATH, or on stdin", "BAD_URL");
  return url;
}

function slim(i: any, path: string) {
  return {
    name: i.name,
    id: i.id,
    type: i.folder ? "folder" : "file",
    size: i.size,
    path,
    lastModified: i.lastModifiedDateTime,
    hash: i.file?.hashes?.quickXorHash || i.file?.hashes?.sha1Hash || null,
  };
}

async function listChildren(base: string): Promise<any[]> {
  const items: any[] = [];
  let url: string | null = `${base}/children?$top=200`;
  for (let hops = 0; url && hops < 50; hops++) {
    const data = await graphRequest(url);
    items.push(...(data?.value || []));
    url = data?.["@odata.nextLink"] || null;
  }
  return items;
}

type Entry = { item: any; path: string; base: string };

// The root item, then every file below it. A folder child is read through its
// own drive id and item id, so the link is used once.
async function walk(sid: string): Promise<{ root: any; entries: Entry[] }> {
  const root = await graphRequest(`/shares/${sid}/driveItem`);
  const entries: Entry[] = [];
  if (!root.folder) {
    entries.push({ item: root, path: root.name, base: `/shares/${sid}/driveItem` });
    return { root, entries };
  }
  const queue: { base: string; prefix: string }[] = [{ base: `/shares/${sid}/driveItem`, prefix: "" }];
  while (queue.length) {
    const { base, prefix } = queue.shift()!;
    for (const item of await listChildren(base)) {
      const path = prefix ? `${prefix}/${item.name}` : item.name;
      entries.push({ item, path, base });
      const driveId = item.parentReference?.driveId;
      if (item.folder && driveId) queue.push({ base: `/drives/${driveId}/items/${item.id}`, prefix: path });
    }
  }
  return { root, entries };
}

export function registerSharedFiles(files: Command) {
  files
    .command("shared-ls")
    .description("List what a SharePoint or OneDrive sharing link points to, as the signed-in account (read only; the link is never printed)")
    .argument("[url]", "Sharing link (or use --url-file, or stdin)")
    .option("--url-file <path>", "Read the link from a file")
    .action(async (url, opts) => {
      try {
        const sid = shareId(await readUrl(url, opts));
        const { root, entries } = await walk(sid);
        out({
          root: { name: root.name, type: root.folder ? "folder" : "file" },
          count: entries.length,
          items: entries.map((e) => slim(e.item, e.path)),
        });
      } catch (e: any) {
        sharedFail(e);
      }
    });

  files
    .command("shared-get")
    .description("Download every file a sharing link points to into a folder (0700 folder, 0600 files; streams to disk; never prints the link)")
    .argument("[url]", "Sharing link (or use --url-file, or stdin)")
    .option("--url-file <path>", "Read the link from a file")
    .requiredOption("--out <dir>", "Folder to write into")
    .action(async (url, opts) => {
      try {
        const sid = shareId(await readUrl(url, opts));
        const dir = resolvePath(opts.out.replace(/^~(?=\/|$)/, homedir()));
        mkdirSync(dir, { recursive: true, mode: 0o700 });
        chmodSync(dir, 0o700);
        const { entries } = await walk(sid);
        const results: any[] = [];
        for (const { item, path } of entries) {
          if (item.folder) continue;
          const name = safeLocalName(path.replace(/\//g, "__"));
          const target = join(dir, name);
          if (existsSync(target)) {
            results.push({ path, skipped: "local file exists" });
            continue;
          }
          const direct = item["@microsoft.graph.downloadUrl"];
          const driveId = item.parentReference?.driveId;
          const res = direct
            ? await graphRawRequest(direct)
            : await graphRawRequest(`/drives/${driveId}/items/${item.id}/content`);
          if (!res.ok || !res.body) throw new GraphError(res.status, `Graph API ${res.status}: download failed`);
          const tmp = join(dir, `.${name}.part-${process.pid}`);
          const sha = createHash("sha256");
          const qxh = new QuickXorHash();
          let size = 0;
          try {
            await pipeline(
              Readable.fromWeb(res.body as any),
              async function* (source) {
                for await (const chunk of source) {
                  sha.update(chunk);
                  qxh.update(chunk);
                  size += chunk.length;
                  yield chunk;
                }
              },
              createWriteStream(tmp, { flags: "wx", mode: 0o600 })
            );
            chmodSync(tmp, 0o600);
            if (item.size != null && size !== item.size) throw new Error(`size mismatch: got ${size}, expected ${item.size}`);
            const remoteQxh = item.file?.hashes?.quickXorHash;
            if (remoteQxh && qxh.digestBase64() !== remoteQxh) throw new Error("quickXorHash mismatch");
            renameSync(tmp, target);
          } catch (e) {
            try {
              if (existsSync(tmp)) unlinkSync(tmp);
            } catch {
              // nothing to clean
            }
            throw e;
          }
          results.push({ path, localPath: target, size: statSync(target).size, sha256: sha.digest("hex") });
        }
        out({ out: dir, count: results.length, files: results });
      } catch (e: any) {
        sharedFail(e);
      }
    });
}
