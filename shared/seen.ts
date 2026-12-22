import { hashOf, withoutPassingFields } from "./convert.ts";
import type { Change, ShapeElement, SlideElement, SlideSnapshot, Snapshot, TextFormatPatch } from "./document.ts";

const printOf = (value: unknown) => hashOf(JSON.stringify(value, withoutPassingFields));

/** A read by a version that kept no hashes says too little to tell a change by. */
const slidePrint = ({ contentHash, speakerNotes }: SlideSnapshot) => (contentHash === undefined ? undefined : printOf([contentHash, speakerNotes]));
const elementPrint = (element: SlideElement) => (element.contentHash === undefined ? undefined : printOf(element));

const elementNamed = (snapshot: Snapshot, objectId: string) => snapshot.slides.flatMap(({ elements }) => elements).find((element) => element.objectId === objectId);

/** Differs once a slide, its speaker notes or an element changed; undefined when this read of the deck has nothing with the id. */
export function objectPrint(snapshot: Snapshot, objectId: string): string | undefined {
  const slide = snapshot.slides.find((candidate) => candidate.objectId === objectId);
  if (slide) return slidePrint(slide);
  const element = elementNamed(snapshot, objectId);
  return element && elementPrint(element);
}

/** Only what the format sets, over all of the shape's text, as the send restyles all of it. */
function restyledPrint({ textStyle, textStyles, align, aligns }: ShapeElement, { align: newAlign, ...newStyle }: TextFormatPatch) {
  const properties = Object.keys(newStyle) as (keyof typeof newStyle)[];
  const looks = (textStyles ?? [textStyle]).map((style) => JSON.stringify(properties.map((property) => style?.[property] ?? null)));
  const looksInARow = looks.filter((look, index) => look !== looks[index - 1]);
  return printOf([properties, looksInARow, newAlign === undefined ? null : (aligns ?? [align ?? null])]);
}

/** Differs once what a change deletes, moves or restyles changed; undefined for a change that carries what it replaces, as an edit of text does. */
export function targetPrint(change: Change, snapshot: Snapshot): string | undefined {
  switch (change.kind) {
    case "deleteSlide":
      return objectPrint(snapshot, change.slideId);
    case "deleteElement":
      return objectPrint(snapshot, change.elementId);
    case "moveSlide":
      return printOf(snapshot.slides.map(({ objectId }) => objectId));
    case "setBackground": {
      const slide = snapshot.slides.find(({ objectId }) => objectId === change.slideId);
      return slide?.backgroundHash === undefined ? undefined : printOf([slide.background ?? null, slide.backgroundHash]);
    }
    case "formatText": {
      const shape = elementNamed(snapshot, change.elementId);
      return shape?.kind !== "shape" || shape.contentHash === undefined ? undefined : restyledPrint(shape, change.format);
    }
    default:
      return undefined;
  }
}
