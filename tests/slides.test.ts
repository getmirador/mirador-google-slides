import { describe, expect, test } from "bun:test";
import type { AppAuthor } from "../mirador/api.ts";
import { snapshotOf } from "../shared/convert.ts";
import { projectDeck } from "../shared/deck.ts";
import { describeDocument } from "../shared/describe.ts";
import { newDocument, presentationIdFromUrl, slideIdFromUrl, type GoogleSlides } from "../shared/document.ts";
import { applyOperation, parseDocument } from "../shared/operations.ts";
import { makePresentationFixture } from "./fake-slides.ts";

const AGENT: AppAuthor = { kind: "agent", conversationId: "conv-1", turnSeq: 1 };
const YOU: AppAuthor = { kind: "you" };

function loadedDoc(): GoogleSlides {
  const snap = snapshotOf(makePresentationFixture(), "ana@example.com", 1000, {
    comments: [{ id: "cm_1", content: "Check NPS", resolved: false, author: { displayName: "Ben" }, replies: [] }],
  });
  let doc = newDocument();
  doc = applyOperation(doc, { op: "link", url: "https://docs.google.com/presentation/d/1testPresentationIdForMiradorSlides/edit#slide=id.p" }, AGENT).document;
  doc = applyOperation(doc, { op: "pulled", snapshot: snap }, AGENT).document;
  return doc;
}

describe("presentationIdFromUrl", () => {
  test("extracts ID from Google Slides URLs and raw IDs", () => {
    expect(presentationIdFromUrl("https://docs.google.com/presentation/d/1AbCdEfGhIjKlMnOpQrStUvWxYz/edit#slide=id.g123")).toBe(
      "1AbCdEfGhIjKlMnOpQrStUvWxYz",
    );
    expect(presentationIdFromUrl("1AbCdEfGhIjKlMnOpQrStUvWxYz")).toBe("1AbCdEfGhIjKlMnOpQrStUvWxYz");
    expect(presentationIdFromUrl("https://example.com/nope")).toBeNull();
    expect(slideIdFromUrl("https://docs.google.com/presentation/d/abc/edit?slide=id.h5bf1_0_123#slide=id.h5bf1_0_123")).toBe("h5bf1_0_123");
    expect(slideIdFromUrl("https://docs.google.com/presentation/d/abc/edit#slide=id.g99")).toBe("g99");
    expect(slideIdFromUrl("https://docs.google.com/presentation/d/abc/edit")).toBeNull();
  });
});

describe("operations & projection", () => {
  test("agent proposes text, table cell, notes, format, addSlide, moveSlide, addTextBox, background, deleteSlide", () => {
    let doc = loadedDoc();

    doc = applyOperation(doc, { op: "setText", slide: 1, element: "title", text: "Q4 Launch Plan" }, AGENT).document;
    doc = applyOperation(doc, { op: "setTableCell", slide: 2, row: 1, col: 1, text: "72" }, AGENT).document;
    doc = applyOperation(doc, { op: "setNotes", slide: 2, notes: "Highlight the 24% activation jump." }, AGENT).document;
    doc = applyOperation(doc, { op: "formatText", slide: 1, element: "subtitle", bold: true, color: "#188038", align: "LEFT" }, AGENT).document;
    doc = applyOperation(doc, { op: "addSlide", at: 2, layout: "TITLE_AND_BODY", title: "Agenda", body: "1. Recap\n2. Metrics", notes: "Quick intro" }, AGENT).document;
    doc = applyOperation(doc, { op: "addTextBox", slide: 1, text: "Confidential", x: 520, y: 360, w: 160, h: 30, fontSize: 10 }, AGENT).document;
    doc = applyOperation(doc, { op: "setBackground", slide: 1, color: "#f8f9fa" }, AGENT).document;

    expect(doc.changes).toHaveLength(7);
    expect(doc.changes.every((c) => !c.approved && c.author === "agent")).toBe(true);

    const deck = projectDeck(doc.snapshot!, doc.changes);
    expect(deck.activeSlides).toHaveLength(3);
    expect(deck.activeSlides[0]!.background).toBe("#f8f9fa");
    expect(deck.activeSlides[1]!.addedBy?.title).toBe("Agenda");
    expect(deck.activeSlides[2]!.speakerNotes).toBe("Highlight the 24% activation jump.");

    // Agent can also edit a pending added slide's title directly in place.
    const edited = applyOperation(doc, { op: "setText", slide: 2, element: "title", text: "Updated Agenda" }, AGENT).document;
    expect(edited.changes).toHaveLength(7);
    const updatedDeck = projectDeck(edited.snapshot!, edited.changes);
    expect(updatedDeck.activeSlides[1]!.addedBy?.title).toBe("Updated Agenda");

    // Moving Slide 3 to position 1 reorders the projected deck.
    const moved = applyOperation(edited, { op: "moveSlide", slide: 3, to: 1 }, AGENT).document;
    const movedDeck = projectDeck(moved.snapshot!, moved.changes);
    expect(movedDeck.activeSlides[0]!.objectId).toBe("slide_2");

    // Describe lists all slides, pending changes, and operations.
    const desc = describeDocument(moved);
    expect(desc).toContain("# Q4 Product Launch");
    expect(desc).toContain("Updated Agenda");
    expect(desc).toContain("Highlight the 24% activation jump.");
    expect(desc).toContain("## Pending changes (8, 0 approved)");
  });

  test("only user can approve changes; user edits are pre-approved and support inverse restore", () => {
    let doc = loadedDoc();
    doc = applyOperation(doc, { op: "setText", slide: 1, element: "title", text: "New Title" }, AGENT).document;

    expect(() => applyOperation(doc, { op: "approve", id: "c1" }, AGENT)).toThrow("Only the user");
    expect(() => applyOperation(doc, { op: "approveAll" }, AGENT)).toThrow("Only the user");

    const approved = applyOperation(doc, { op: "approve", id: "c1" }, YOU);
    expect(approved.document.changes[0]!.approved).toBe(true);

    // Inverse restores previous state.
    const undone = applyOperation(approved.document, approved.inverse, YOU).document;
    expect(undone.changes[0]!.approved).toBe(false);

    // User's own edit is immediately approved.
    const userEdit = applyOperation(doc, { op: "setNotes", slide: 1, notes: "My note" }, YOU).document;
    expect(userEdit.changes[1]!.approved).toBe(true);
    expect(userEdit.changes[1]!.author).toBe("you");
  });

  test("the agent can't take the user's own edits away, nor bring an approval in with an earlier state", () => {
    let doc = loadedDoc();
    doc = applyOperation(doc, { op: "setText", slide: 1, element: "title", text: "My title" }, YOU).document;
    doc = applyOperation(doc, { op: "addTextBox", slide: 1, text: "My footnote" }, YOU).document;
    doc = applyOperation(doc, { op: "addSlide", at: 3, layout: "TITLE_AND_BODY", title: "My slide" }, YOU).document;
    doc = applyOperation(doc, { op: "addSlide", at: 4, layout: "TITLE_AND_BODY", title: "The agent's slide" }, AGENT).document;
    doc = applyOperation(doc, { op: "setBackground", slide: 4, color: "#ffeecc" }, YOU).document;
    const footnote = projectDeck(doc.snapshot!, doc.changes).activeSlides[0]!.elements.at(-1)!.objectId;

    const takingAway = [
      { op: "drop", id: "c1" },
      { op: "drop", id: "c4" },
      { op: "deleteElement", slide: 1, element: footnote },
      { op: "deleteSlide", slide: 3 },
      { op: "deleteSlide", slide: 4 },
      { op: "link", url: "https://docs.google.com/presentation/d/1anotherPresentationIdForMiradorSlides/edit" },
    ];
    for (const op of takingAway) {
      expect(() => applyOperation(doc, op, AGENT)).toThrow("is the user's own edit; the agent cannot drop it.");
      expect(() => applyOperation(doc, op, YOU)).not.toThrow();
    }

    expect(() => applyOperation(doc, { op: "pushed", sent: ["c1"] }, AGENT)).toThrow("Only the user's Send tells what was sent.");
    expect(() => applyOperation(doc, { op: "undoneSend" }, AGENT)).toThrow("Only the user can undo the last send.");

    const own = applyOperation(doc, { op: "setNotes", slide: 1, notes: "The agent's note" }, AGENT).document;
    expect(applyOperation(own, { op: "drop", id: "c6" }, AGENT).document.changes).toHaveLength(5);

    const forged = { ...own, changes: own.changes.map((change) => ({ ...change, approved: true })) };
    expect(() => applyOperation(own, { op: "restore", document: forged }, AGENT)).toThrow("Only the user");
  });

  test("the agent fills in what the user left empty in a slide or text box they add, and replaces nothing they wrote there", () => {
    let doc = loadedDoc();
    doc = applyOperation(doc, { op: "addSlide", at: 3, layout: "TITLE_AND_BODY", title: "My slide", body: "" }, YOU).document;
    doc = applyOperation(doc, { op: "addTextBox", slide: 1, text: "My footnote", bold: true }, YOU).document;
    const footnote = projectDeck(doc.snapshot!, doc.changes).activeSlides[0]!.elements.at(-1)!.objectId;

    const replacing = [
      { op: "setText", slide: 3, element: "title", text: "The agent's title" },
      { op: "setText", slide: 1, element: footnote, text: "" },
      { op: "formatText", slide: 1, element: footnote, bold: false },
    ];
    for (const op of replacing) {
      expect(() => applyOperation(doc, op, AGENT)).toThrow("The user wrote this in change");
      expect(applyOperation(doc, op, YOU).document.changes.every(({ approved }) => approved)).toBe(true);
    }

    const fillingIn = [
      { op: "setText", slide: 3, element: "body", text: "The agent's plan" },
      { op: "setNotes", slide: 3, notes: "The agent's notes" },
      { op: "formatText", slide: 1, element: footnote, fontSize: 9 },
    ];
    const filledIn = fillingIn.reduce((each, op) => applyOperation(each, op, AGENT).document, doc);
    expect(filledIn.changes).toMatchObject([
      { title: "My slide", body: "The agent's plan", notes: "The agent's notes", approved: false },
      { text: "My footnote", format: { bold: true, fontSize: 9 }, approved: false },
    ]);
  });

  test("what the user wrote in a slide the agent adds is theirs, and the agent goes on with the rest", () => {
    let doc = loadedDoc();
    doc = applyOperation(doc, { op: "addSlide", at: 3, layout: "TITLE_AND_BODY", title: "The agent's title", body: "The agent's plan" }, AGENT).document;
    expect(applyOperation(doc, { op: "drop", id: "c1" }, AGENT).document.changes).toEqual([]);
    doc = applyOperation(doc, { op: "setText", slide: 3, element: "title", text: "My title" }, YOU).document;

    expect(() => applyOperation(doc, { op: "drop", id: "c1" }, AGENT)).toThrow("is the user's own edit; the agent cannot drop it.");
    expect(() => applyOperation(doc, { op: "setText", slide: 3, element: "title", text: "The agent's title" }, AGENT)).toThrow("The user wrote this in change c1");
    const shortened = applyOperation(doc, { op: "setText", slide: 3, element: "body", text: "Shorter" }, AGENT).document;
    expect(shortened.changes).toMatchObject([{ author: "agent", title: "My title", body: "Shorter", approved: false }]);
  });

  test("deleteSlide refuses deleting the only remaining slide, and parseDocument round-trips JSON", () => {
    let doc = loadedDoc();
    doc = applyOperation(doc, { op: "deleteSlide", slide: 2 }, YOU).document;
    expect(() => applyOperation(doc, { op: "deleteSlide", slide: 1 }, YOU)).toThrow("only remaining slide");

    const serialized = JSON.stringify(doc);
    const parsed = parseDocument(serialized);
    expect(parsed.presentationId).toBe(doc.presentationId);
    expect(parsed.changes).toHaveLength(1);
  });

  test("comments operations validate existing threads", () => {
    let doc = loadedDoc();
    doc = applyOperation(doc, { op: "comment", slide: 1, content: "Looks sharp" }, AGENT).document;
    doc = applyOperation(doc, { op: "reply", commentId: "cm_1", content: "Updated to 72" }, AGENT).document;
    doc = applyOperation(doc, { op: "resolveComment", commentId: "cm_1", resolved: true }, YOU).document;
    expect(doc.changes).toHaveLength(3);
    expect(() => applyOperation(doc, { op: "reply", commentId: "missing", content: "Hi" }, AGENT)).toThrow("No comment thread");
  });
});
