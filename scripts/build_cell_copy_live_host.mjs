import {build} from "esbuild";
import path from "node:path";
import {mkdirSync} from "node:fs";
const root=path.resolve(import.meta.dirname,"..");
const source=path.resolve(process.argv[2]??root);
const out=path.resolve(process.argv[3]??path.join(root,"outputs/cell-copy-fix-20261107"));mkdirSync(out,{recursive:true});
await build({entryPoints:[path.join(source,"scripts/cell_copy_live_host.ts")],outfile:path.join(out,"host.mjs"),bundle:true,platform:"node",format:"esm",target:"node24",
 alias:{"@excel-bro/core":path.join(source,"packages/core/src")},loader:{".css":"empty",".png":"dataurl",".svg":"dataurl"},define:{"import.meta.env":JSON.stringify({DEV:true,MODE:"test"})}});
