import { lazy, Suspense, useState } from "react";
import { CodeIcon, ArrowDown01Icon } from "@hugeicons/core-free-icons";
import { HugeiconsIcon } from "@hugeicons/react";
import {
  Dialog,
  DialogPopup,
  DialogTitle,
  DialogHeader,
  DialogDescription,
  DialogPanel,
} from "@/components/ui/dialog";
import {
  Menu,
  MenuItem,
  MenuLinkItem,
  MenuPopup,
  MenuRadioGroup,
  MenuRadioItem,
  MenuSeparator,
  MenuTrigger,
} from "@/components/ui/menu";
import { Glass } from "./glass";
import { themes, useChangeSkin, useSkin, type SkinName } from "./skin";

const Source = lazy(() => import("./skin-source"));

function Swatch({ name }: { name: SkinName }) {
  return (
    <span aria-hidden="true" data-theme-swatch={name}>
      {name === "terminal" && ">_"}
    </span>
  );
}

export function ThemeMenu() {
  const name = useSkin();
  const onChange = useChangeSkin();
  const [showCode, setShowCode] = useState(false);
  if (!onChange) return null;
  return (
    <>
      <Menu>
        <MenuTrigger
          data-theme-picker=""
          data-slot="button"
          aria-label={`Theme, ${themes[name]}`}
          title="Theme"
        >
          <Glass kind="action" />
          <Swatch name={name} />
          <span data-theme-name="">{themes[name]}</span>
          <HugeiconsIcon icon={ArrowDown01Icon} aria-hidden="true" />
        </MenuTrigger>
        <MenuPopup align="end" sideOffset={7} data-theme-menu="" aria-label="Theme">
          <MenuRadioGroup
            value={name}
            onValueChange={(value) => onChange(value as SkinName)}
            aria-label="Theme"
          >
            {(Object.keys(themes) as SkinName[]).map((key) => (
              <MenuRadioItem key={key} value={key} data-choice={key} label={themes[key]} closeOnClick>
                <Swatch name={key} />
                {themes[key]}
              </MenuRadioItem>
            ))}
          </MenuRadioGroup>
          <MenuSeparator />
          <MenuItem data-view-wrapper="" onClick={() => setShowCode(true)}>
            <HugeiconsIcon icon={CodeIcon} aria-hidden="true" /> View wrapper
          </MenuItem>
          {name === "glass" && (
            <MenuLinkItem data-view-wrapper="" href="/vanilla.html">
              <HugeiconsIcon icon={CodeIcon} aria-hidden="true" /> Vanilla JS
            </MenuLinkItem>
          )}
        </MenuPopup>
      </Menu>
      <Dialog open={showCode} onOpenChange={setShowCode}>
        <DialogPopup>
          <DialogHeader>
            <DialogTitle>Playground skin</DialogTitle>
            <DialogDescription>
              Change the skin to restyle the ribbon, controls and assistant while the editor stays mounted.
            </DialogDescription>
          </DialogHeader>
          <DialogPanel>
            <pre className="overflow-auto rounded-lg bg-muted p-4 text-xs leading-5">{`<Skin name="${name}">\n  <App />\n</Skin>`}</pre>
            {showCode && (
              <Suspense fallback={null}>
                <Source />
              </Suspense>
            )}
          </DialogPanel>
        </DialogPopup>
      </Dialog>
    </>
  );
}
