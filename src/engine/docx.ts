// Entry point of the Word accessibility engine. Runs fully in the browser: the file is
// read, checked and fixed in memory and never leaves the device.
import type { DocxSession, FixPlan, FixResult, OpenDocx } from "./types";
import { analyze } from "./check";
import { applyPlan } from "./fix";
import { DOCX_MIME, loadPackage, savePackage } from "./package";

export type * from "./types";
export { DOCX_MIME };

export const openDocx: OpenDocx = async (data: ArrayBuffer, fileName: string): Promise<DocxSession> => {
  // Keep a private copy: every fix starts again from the original bytes, so applying
  // a plan twice (or a different plan) never stacks changes.
  const original = ArrayBuffer.isView(data)
    ? new Uint8Array((data as ArrayBufferView).buffer, (data as ArrayBufferView).byteOffset, (data as ArrayBufferView).byteLength).slice()
    : new Uint8Array(data).slice();
  const { report } = await analyze(await loadPackage(original), fileName);

  return {
    report,
    async applyFixes(plan: FixPlan): Promise<FixResult> {
      const pkg = await loadPackage(original);
      const changes = await applyPlan(pkg, await analyze(pkg, fileName), plan ?? {});
      let bytes = pkg.dirty.size ? await savePackage(pkg) : original;
      let after = (await analyze(await loadPackage(bytes), fileName)).report;
      // Heading changes can alter text size (and so the contrast needed); if contrast
      // fixing was asked for and something still fails, run one more contrast pass.
      if (plan?.contrast && after.issues.some((i) => i.rule === "contrast")) {
        const again = await loadPackage(bytes);
        changes.push(...(await applyPlan(again, await analyze(again, fileName), { contrast: true })));
        bytes = await savePackage(again);
        after = (await analyze(await loadPackage(bytes), fileName)).report;
      }
      return {
        blob: new Blob([bytes as BlobPart], { type: DOCX_MIME }),
        before: report,
        after,
        changes,
      };
    },
  };
};
