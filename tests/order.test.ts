import { describe, expect, test } from "bun:test";
import type { AppAuthor } from "../mirador/api.ts";
import { snapshotOf, type GooglePresentationResponse } from "../shared/convert.ts";
import { projectDeck } from "../shared/deck.ts";
import { newDocument, type GoogleSlides } from "../shared/document.ts";
import { applyOperation } from "../shared/operations.ts";
import { planPush } from "../shared/push.ts";
import { applyBatch, makePresentationFixture } from "./fake-slides.ts";

const YOU: AppAuthor = { kind: "you" };
const SLIDES = ["A", "B", "C", "D"];
const POSITIONS = SLIDES.map((_, index) => index + 1);

const idsOf = (presentation: GooglePresentationResponse) => presentation.slides!.map(({ objectId }) => objectId);

const applied = (doc: GoogleSlides, op: Record<string, unknown>) => applyOperation(doc, op, YOU).document;

const reorderings: Array<{ name: string; ops: Array<Record<string, unknown>> }> = [
  ...POSITIONS.flatMap((slide) => POSITIONS.filter((to) => to !== slide).map((to) => ({ name: `slide ${slide} to ${to}`, ops: [{ op: "moveSlide", slide, to }] }))),
  ...POSITIONS.flatMap((slide) => [...POSITIONS, 5].map((at) => ({ name: `a copy of slide ${slide} at ${at}`, ops: [{ op: "duplicateSlide", slide, at }] }))),
  { name: "a move beside a slide to delete", ops: [{ op: "deleteSlide", slide: 1 }, { op: "moveSlide", slide: 1, to: 2 }] },
  { name: "a new slide beside a slide to delete", ops: [{ op: "deleteSlide", slide: 2 }, { op: "addSlide", at: 2, layout: "BLANK" }, { op: "moveSlide", slide: 1, to: 4 }] },
  { name: "one move after another", ops: [{ op: "moveSlide", slide: 1, to: 3 }, { op: "moveSlide", slide: 2, to: 4 }, { op: "moveSlide", slide: 4, to: 1 }] },
];

const deckOf = (slides: string[]) => ({ ...makePresentationFixture(), slides: slides.map((objectId) => ({ objectId, pageElements: [] })) });

/** The deck after a Send, whose view the user made the changes on, when Google has `meanwhile` by then. */
function sentOver(meanwhile: string[], ops: Array<Record<string, unknown>>) {
  const doc = ops.reduce(applied, applied(newDocument(), { op: "pulled", snapshot: snapshotOf(deckOf(SLIDES), "ana@example.com", 1000) }));
  const presentation = deckOf(meanwhile);
  const { requests, problems } = planPush(doc, snapshotOf(presentation, "ana@example.com", 2000));
  applyBatch(presentation, requests);
  return { order: idsOf(presentation).map((id) => (id.startsWith("mirador_") ? "new" : id)), problems };
}

describe("a change that stays behind", () => {
  const unapproved = (id: string) => ({ op: "approve", id, approved: false });

  test("that adds, moves or deletes a slide leaves a later move between the slides the view showed", () => {
    expect(sentOver(SLIDES, [{ op: "addSlide", at: 1, layout: "BLANK" }, { op: "moveSlide", slide: 2, to: 3 }, unapproved("c1")]).order).toEqual(["B", "A", "C", "D"]);
    expect(sentOver(SLIDES, [{ op: "moveSlide", slide: 4, to: 1 }, { op: "moveSlide", slide: 2, to: 3 }, unapproved("c1")]).order).toEqual(["B", "A", "C", "D"]);
    expect(sentOver(SLIDES, [{ op: "deleteSlide", slide: 1 }, { op: "moveSlide", slide: 1, to: 2 }, unapproved("c1")]).order).toEqual(["A", "C", "B", "D"]);
  });

  test("leaves a later new slide or copy behind the slide the view showed it behind", () => {
    expect(sentOver(SLIDES, [{ op: "deleteSlide", slide: 1 }, { op: "addSlide", at: 2, layout: "BLANK" }, unapproved("c1")]).order).toEqual(["A", "B", "new", "C", "D"]);
    expect(sentOver(SLIDES, [{ op: "moveSlide", slide: 1, to: 4 }, { op: "duplicateSlide", slide: 1, at: 2 }, unapproved("c1")]).order).toEqual(["A", "B", "new", "C", "D"]);
  });
});

test("a new slide goes behind the one the view showed it behind, whatever slides others added or deleted meanwhile", () => {
  expect(sentOver(["X", "A", "B", "Y", "C", "D"], [{ op: "addSlide", at: 3, layout: "BLANK" }]).order).toEqual(["X", "A", "B", "new", "Y", "C", "D"]);
  expect(sentOver(["A", "C", "D"], [{ op: "addSlide", at: 3, layout: "BLANK" }]).order).toEqual(["A", "new", "C", "D"]);
});

describe("Send puts the slides in the order the view showed", () => {
  test.each(reorderings)("$name", ({ ops }) => {
    const presentation = deckOf(SLIDES);
    const snapshot = snapshotOf(presentation, "ana@example.com", 1000);
    const doc = ops.reduce(applied, applied(newDocument(), { op: "pulled", snapshot }));
    const shown = projectDeck(snapshot, doc.changes).activeSlides.map(({ objectId }) => objectId);

    const { requests, problems } = planPush(doc, snapshot);
    applyBatch(presentation, requests);

    expect(problems).toEqual({});
    expect(idsOf(presentation)).toEqual(shown);
  });
});
