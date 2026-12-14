import * as React from "react";
import { createDocxTextCopy, type DocxDocumentStore } from "@extend-ai/react-docx/agent";
import { File01Icon } from "@hugeicons/core-free-icons";
import { HugeiconsIcon } from "@hugeicons/react";
import { agentChatFor } from "@/agent/use-agent-chat";
import { Button } from "@/components/ui/button";
import {
  Dialog, DialogDescription, DialogFooter, DialogHeader, DialogPanel, DialogPopup, DialogTitle,
} from "@/components/ui/dialog";
import { RibbonButton } from "@/components/ribbon";

export function ExportTextCopy({ store, disabled }: { store: DocxDocumentStore; disabled: boolean }) {
  const [preview, setPreview] = React.useState<ReturnType<typeof createDocxTextCopy> | string>();
  const [saving, setSaving] = React.useState(false);
  const [failed, setFailed] = React.useState(false);
  const open = () => {
    setFailed(false);
    if (agentChatFor(store).getState().running) {
      setPreview("Wait for the assistant to finish editing, then try again.");
    } else if (store.agentRevisions?.pending) {
      setPreview("Accept or reject the proposed edits before exporting a text copy.");
    } else {
      setPreview(createDocxTextCopy(store.getModel()));
    }
  };
  const save = async () => {
    if (!preview || typeof preview === "string" || saving) return;
    setSaving(true);
    try {
      const bytes = await preview.getDocxBytes();
      const link = document.createElement("a");
      link.href = URL.createObjectURL(new Blob([bytes], {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      }));
      link.download = "Text copy.docx";
      link.click();
      setTimeout(() => URL.revokeObjectURL(link.href), 1000);
      setPreview(undefined);
    } catch {
      setFailed(true);
    } finally {
      setSaving(false);
    }
  };
  return (
    <>
      <RibbonButton label="Export text copy" showLabel disabled={disabled} onClick={open}>
        <HugeiconsIcon icon={File01Icon} aria-hidden="true" />
      </RibbonButton>
      <Dialog open={preview !== undefined} onOpenChange={open => { if (!open && !saving) setPreview(undefined); }}>
        <DialogPopup className="sm:max-w-xl" showCloseButton={typeof preview !== "string"}>
          <DialogHeader>
            <DialogTitle>Export text copy</DialogTitle>
            <DialogDescription>
              {typeof preview === "string" ? preview :
                "Only the text below goes into the new Word document. It omits formatting, images, headers, footers, comments, revision history and original metadata. Check for sensitive details before sharing."}
            </DialogDescription>
          </DialogHeader>
          {preview && typeof preview !== "string" && (
            <DialogPanel>
              <pre className="max-h-[45vh] overflow-auto whitespace-pre-wrap break-words rounded-md border p-3 font-sans text-sm">{preview.text}</pre>
              {failed && <p role="alert">Could not create the copy. Try again.</p>}
            </DialogPanel>
          )}
          <DialogFooter>
            <Button variant="outline" disabled={saving} onClick={() => setPreview(undefined)}>
              {typeof preview === "string" ? "Close" : "Cancel"}
            </Button>
            {preview && typeof preview !== "string" && (
              <Button onClick={save} disabled={saving || !preview.text.trim()}>Save copy</Button>
            )}
          </DialogFooter>
        </DialogPopup>
      </Dialog>
    </>
  );
}
