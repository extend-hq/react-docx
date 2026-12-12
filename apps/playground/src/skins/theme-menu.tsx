import { ArrowDown01Icon } from "@hugeicons/core-free-icons";
import { HugeiconsIcon } from "@hugeicons/react";
import { Menu, MenuPopup, MenuRadioGroup, MenuRadioItem, MenuTrigger } from "@/components/ui/menu";
import { themes, useChangeSkin, useSkin, type SkinName } from "./skin";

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
  if (!onChange) return null;
  return (
    <Menu>
      <MenuTrigger
        data-theme-picker=""
        data-slot="button"
        aria-label={`Theme, ${themes[name]}`}
        title="Theme"
      >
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
      </MenuPopup>
    </Menu>
  );
}
