import type { FormFieldRunNode, ImageRunNode } from "./types";

export function resolveFormFieldSourcePreview(
  field: FormFieldRunNode
): ImageRunNode | undefined {
  const preview = field.sourcePreview;
  if (
    field.fieldType !== "checkbox" ||
    typeof field.sourceXml !== "string" ||
    !field.sourceXml.trim() ||
    !preview ||
    typeof preview.relationshipId !== "string" ||
    !preview.relationshipId.trim() ||
    typeof preview.shapeId !== "string" ||
    !preview.shapeId.trim() ||
    typeof preview.checked !== "boolean" ||
    preview.checked !== Boolean(field.checked ?? field.widget?.checkbox?.defaultChecked)
  ) {
    return undefined;
  }

  const image = preview.image;
  if (!image || image.type !== "image") {
    return undefined;
  }
  const hasSource = typeof image.src === "string" && image.src.trim().length > 0;
  const hasData = (image.data instanceof Uint8Array || Array.isArray(image.data))
    && image.data.length > 0;
  return hasSource || hasData ? image : undefined;
}

/**
 * What a form control shows. This is the control's part of its paragraph's
 * text: every text offset in the paragraph counts it, on screen and in edits.
 */
export function formFieldDisplayValue(field: FormFieldRunNode): string {
  switch (field.fieldType) {
    case "checkbox":
      return field.checked ?? field.widget?.checkbox?.defaultChecked
        ? field.checkedSymbol ?? "☒"
        : field.uncheckedSymbol ?? "☐";
    case "dropdown":
      return field.options?.find(option =>
        (option.value ?? option.displayText) === field.value
      )?.displayText ?? field.value ?? field.options?.[0]?.displayText ?? "";
    case "date":
      return field.value || field.placeholder || "";
    case "text":
      return field.value || field.widget?.text?.defaultText || field.placeholder || "";
    default:
      return field.value ?? "";
  }
}

export function invalidateFormFieldSource(
  field: FormFieldRunNode
): FormFieldRunNode {
  return { ...field, sourceXml: undefined, sourcePreview: undefined };
}
