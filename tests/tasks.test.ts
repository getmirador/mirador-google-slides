import { afterEach, describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { clearTaskCaches, pull, push, signInTask, undoSend } from "../host/tasks.ts";
import type { AppAuthor, AppTaskContext } from "../mirador/api.ts";
import { describeDocument } from "../shared/describe.ts";
import type { GooglePageProperties } from "../shared/convert.ts";
import { newDocument, type GoogleSlides, type SlideSnapshot } from "../shared/document.ts";
import { applyOperation } from "../shared/operations.ts";
import { fakeGcloud, fakeSlides, makePresentationFixture, SLIDE_PICTURE, type FakeSlides } from "./fake-slides.ts";

const AGENT: AppAuthor = { kind: "agent", conversationId: "conv-1", turnSeq: 1 };
const YOU: AppAuthor = { kind: "you" };
const URL = "https://docs.google.com/presentation/d/1testPresentationIdForMiradorSlides/edit";

let server: FakeSlides | null = null;
const origEnv = {
  api: process.env.GOOGLE_SLIDES_API_URL,
  drive: process.env.GOOGLE_DRIVE_API_URL,
  gcloud: process.env.GOOGLE_SLIDES_GCLOUD,
};

afterEach(() => {
  server?.stop();
  server = null;
  clearTaskCaches();
  if (origEnv.api === undefined) delete process.env.GOOGLE_SLIDES_API_URL;
  else process.env.GOOGLE_SLIDES_API_URL = origEnv.api;
  if (origEnv.drive === undefined) delete process.env.GOOGLE_DRIVE_API_URL;
  else process.env.GOOGLE_DRIVE_API_URL = origEnv.drive;
  if (origEnv.gcloud === undefined) delete process.env.GOOGLE_SLIDES_GCLOUD;
  else process.env.GOOGLE_SLIDES_GCLOUD = origEnv.gcloud;
});

function setup(accounts: string[], readers = accounts) {
  const fixture = makePresentationFixture();
  server = fakeSlides(fixture, readers, [
    { id: "cm_1", content: "Check Q4 NPS", resolved: false, author: { displayName: "Ben" }, replies: [] },
  ]);
  const gcloud = fakeGcloud(accounts);
  process.env.GOOGLE_SLIDES_API_URL = server.url;
  process.env.GOOGLE_DRIVE_API_URL = server.url;
  process.env.GOOGLE_SLIDES_GCLOUD = gcloud.program;
  return { server, gcloud };
}

function makeCtx(docRef: { doc: GoogleSlides }, author: AppAuthor, folder = mkdtempSync(join(tmpdir(), "slides-doc-"))): AppTaskContext<GoogleSlides> {
  let seq = 1;
  return {
    get document() {
      return docRef.doc;
    },
    file: (p) => join(folder, p),
    documentFolder: folder,
    workspaceFolder: folder,
    pluginFolder: "/tmp",
    author,
    async apply(op) {
      const res = applyOperation(docRef.doc, op, author);
      docRef.doc = res.document;
      return { seq: seq++, author, summary: res.summary, touched: res.touched ?? [], at: Date.now() };
    },
    progress() {},
    signal: new AbortController().signal,
  };
}

describe("Google Slides tasks", () => {
  test("pull reads presentation + comments, retries 401 token once", async () => {
    const { server } = setup(["ana@example.com"]);
    server.expireNextToken = "token-for-ana@example.com";

    const state = { doc: applyOperation(newDocument(), { op: "link", url: URL }, AGENT).document };
    const summary = await pull.run(makeCtx(state, AGENT));

    expect(summary).toContain("Q4 Product Launch");
    expect(summary).toContain("2 slides");
    expect(summary).toContain("1 open comment");
    expect(state.doc.snapshot?.slides).toHaveLength(2);
    expect(state.doc.snapshot?.comments).toHaveLength(1);
  });

  test("push goes on to the next account when an expired token can't be renewed", async () => {
    const { server, gcloud } = setup(["ben@example.com", "ana@example.com"]);
    const state = { doc: applyOperation(newDocument(), { op: "link", url: URL }, AGENT).document };
    await pull.run(makeCtx(state, AGENT));
    expect(state.doc.snapshot?.account).toBe("ben@example.com");
    state.doc = applyOperation(state.doc, { op: "setText", slide: 1, element: "title", text: "Q4 Launch v2" }, YOU).document;
    state.doc = applyOperation(state.doc, { op: "approveAll" }, YOU).document;

    writeFileSync(join(gcloud.folder, "expired"), "ben@example.com\n");
    server.expireNextToken = "token-for-ben@example.com";
    expect(await push.run(makeCtx(state, YOU))).toContain("Sent 1 change");
    expect(state.doc.snapshot?.account).toBe("ana@example.com");
  });

  test("push sends atomic batchUpdate with writeControl, skips deleteText on empty notes, populates new slide notes, and sends Drive comments", async () => {
    const { server } = setup(["ana@example.com"]);
    const state = { doc: applyOperation(newDocument(), { op: "link", url: URL }, AGENT).document };
    await pull.run(makeCtx(state, AGENT));

    // Agent proposes: text edit, empty-notes edit (must NOT emit deleteText!), table cell edit, addSlide with notes, comment & reply.
    state.doc = applyOperation(state.doc, { op: "setText", slide: 1, element: "title", text: "Q4 Launch v2" }, AGENT).document;
    state.doc = applyOperation(state.doc, { op: "setNotes", slide: 2, notes: "Explain latency win" }, AGENT).document;
    state.doc = applyOperation(state.doc, { op: "setTableCell", slide: 2, row: 1, col: 1, text: "75" }, AGENT).document;
    state.doc = applyOperation(
      state.doc,
      { op: "addSlide", at: 3, layout: "TITLE_AND_BODY", title: "Next Steps", body: "Ship beta", notes: "Close with Q&A" },
      AGENT,
    ).document;
    state.doc = applyOperation(state.doc, { op: "comment", slide: 1, content: "Great opening" }, AGENT).document;
    state.doc = applyOperation(state.doc, { op: "reply", commentId: "cm_1", content: "Updated to 75" }, AGENT).document;

    // Agent cannot push.
    await expect(push.run(makeCtx(state, AGENT))).rejects.toThrow("Only the user");

    // User approves all and pushes.
    state.doc = applyOperation(state.doc, { op: "approveAll" }, YOU).document;
    const summary = await push.run(makeCtx(state, YOU));
    expect(summary).toContain("Sent 6 changes");
    expect(state.doc.changes).toHaveLength(0);

    // First batch is main Slides batchUpdate with writeControl.requiredRevisionId.
    expect(server.batches.length).toBe(2); // main batch + follow-up notes for newly created slide
    expect(server.batches[0]!.writeControl).toEqual({ requiredRevisionId: "rev-001" });

    const reqs = server.batches[0]!.requests as Array<Record<string, unknown>>;
    // s1_title had existing text -> deleteText + insertText.
    expect(reqs.some((r) => (r.deleteText as { objectId?: string } | undefined)?.objectId === "s1_title")).toBe(true);
    expect(reqs.some((r) => (r.insertText as { objectId?: string; text?: string } | undefined)?.text === "Q4 Launch v2")).toBe(true);

    // notes_shape_2 was empty -> MUST NOT emit deleteText for notes_shape_2, only insertText!
    expect(reqs.some((r) => (r.deleteText as { objectId?: string } | undefined)?.objectId === "notes_shape_2")).toBe(false);
    expect(reqs.some((r) => (r.insertText as { objectId?: string; text?: string } | undefined)?.objectId === "notes_shape_2")).toBe(true);

    // createSlide used matched layoutId from presentation.layouts.
    const createReq = reqs.find((r) => "createSlide" in r) as { createSlide: { slideLayoutReference: { layoutId?: string } } };
    expect(createReq.createSlide.slideLayoutReference.layoutId).toBe("layout_title_body");

    // Follow-up batch wrote speaker notes onto the new slide's speakerNotesObjectId.
    const notesBatchJson = JSON.stringify(server.batches[1]!.requests);
    expect(notesBatchJson).toContain("Close with Q&A");

    // Drive v3 comment and reply posted.
    expect(server.drivePosts).toHaveLength(2);
    expect(server.drivePosts[0]!.body).toEqual({ content: "[Slide 1] Great opening" });
    expect(server.drivePosts[1]!.body).toEqual({ content: "Updated to 75" });
  });

  test("push detects conflicts on modified shapes while sending non-conflicting edits", async () => {
    const { server } = setup(["ana@example.com"]);
    const state = { doc: applyOperation(newDocument(), { op: "link", url: URL }, AGENT).document };
    await pull.run(makeCtx(state, AGENT));

    state.doc = applyOperation(state.doc, { op: "setText", slide: 1, element: "title", text: "Our Title" }, AGENT).document;
    state.doc = applyOperation(state.doc, { op: "setText", slide: 1, element: "subtitle", text: "Our Subtitle" }, AGENT).document;
    state.doc = applyOperation(state.doc, { op: "approveAll" }, YOU).document;

    // Collaborator edits Slide 1 title directly on Google Slides.
    server.presentation.slides![0]!.pageElements![0]!.shape!.text = {
      textElements: [{ textRun: { content: "Someone Else's Title\n" } }],
    };

    const summary = await push.run(makeCtx(state, YOU));
    expect(summary).toContain("Sent 1 change; 1 conflicted");
    expect(state.doc.changes).toHaveLength(1);
    expect(state.doc.changes[0]!.id).toBe("c1");
    expect(state.doc.changes[0]!.problem).toContain("changed in Google Slides");
    expect(server.batches).toHaveLength(1);
    expect(JSON.stringify(server.batches[0]!.requests)).toContain("Our Subtitle");
    expect(JSON.stringify(server.batches[0]!.requests)).not.toContain("Our Title");
  });

  test("undo-send restores previous text and deletes added text box when unchanged", async () => {
    const { server } = setup(["ana@example.com"]);
    const state = { doc: applyOperation(newDocument(), { op: "link", url: URL }, AGENT).document };
    await pull.run(makeCtx(state, AGENT));

    state.doc = applyOperation(state.doc, { op: "setText", slide: 1, element: "title", text: "Changed Title" }, YOU).document;
    state.doc = applyOperation(state.doc, { op: "addTextBox", slide: 1, text: "Footnote" }, YOU).document;
    await push.run(makeCtx(state, YOU));
    expect(state.doc.lastSend).toBeTruthy();

    const addedId = state.doc.lastSend!.entries.find((e) => e.kind === "createdObject")!.objectId;

    const undoSummary = await undoSend.run(makeCtx(state, YOU));
    expect(undoSummary).toContain("Undid the last send (2 changes restored)");
    expect(state.doc.lastSend).toBeNull();
    const undoJson = JSON.stringify(server.batches[1]!.requests);
    expect(undoJson).toContain("Q4 Product Launch");
    expect(undoJson).toContain(`"deleteObject":{"objectId":"${addedId}"}`);
  });

  async function loadedDeck() {
    const { server } = setup(["ana@example.com"]);
    const state = { doc: applyOperation(newDocument(), { op: "link", url: URL }, AGENT).document };
    await pull.run(makeCtx(state, AGENT));
    const apply = (op: Record<string, unknown>, author = AGENT) => (state.doc = applyOperation(state.doc, op, author).document);
    const slide = (id: string) => server.presentation.slides!.find(({ objectId }) => objectId === id)!;
    const element = (id: string) => server.presentation.slides!.flatMap(({ pageElements }) => pageElements ?? []).find(({ objectId }) => objectId === id)!;
    const slideIds = () => server.presentation.slides!.map(({ objectId }) => objectId);
    return { server, state, apply, slide, element, slideIds, send: () => push.run(makeCtx(state, YOU)), undo: () => undoSend.run(makeCtx(state, YOU)) };
  }

  const textOf = (text: string) => ({ textElements: [{ textRun: { content: `${text}\n` } }] });

  type Deck = Awaited<ReturnType<typeof loadedDeck>>;
  const collaborations: Array<{ name: string; op: Record<string, unknown>; meanwhile: (deck: Deck) => void; problem: string }> = [
    {
      name: "a slide to delete whose text somebody edited",
      op: { op: "deleteSlide", slide: 2 },
      meanwhile: ({ element }) => (element("s2_body").shape!.text = textOf("Activation up 31%")),
      problem: "Slide 2 changed in Google Slides since you approved deleting it",
    },
    {
      name: "a slide to delete whose speaker notes somebody wrote",
      op: { op: "deleteSlide", slide: 2 },
      meanwhile: ({ slide }) => (slide("slide_2").slideProperties!.notesPage!.pageElements![0]!.shape!.text = textOf("Mention the outage")),
      problem: "Slide 2 changed in Google Slides since you approved deleting it",
    },
    {
      name: "a text box to delete that somebody edited",
      op: { op: "deleteElement", slide: 1, element: "s1_subtitle" },
      meanwhile: ({ element }) => (element("s1_subtitle").shape!.text = textOf("Shipping together")),
      problem: "subtitle on Slide 1 changed in Google Slides since you approved deleting it",
    },
    {
      name: "a move in a deck somebody reordered",
      op: { op: "moveSlide", slide: 2, to: 1 },
      meanwhile: ({ server }) => server.presentation.slides!.unshift({ objectId: "slide_0", pageElements: [] }),
      problem: "The order of the slides changed in Google Slides since you approved this move",
    },
    {
      name: "formatting that somebody set too",
      op: { op: "formatText", slide: 2, element: "body", fontSize: 20 },
      meanwhile: ({ element }) => element("s2_body").shape!.text!.textElements!.forEach(({ textRun }) => textRun && (textRun.style = { fontSize: { magnitude: 12, unit: "PT" } })),
      problem: "The formatting of body on Slide 2 changed in Google Slides since you approved this",
    },
    {
      name: "formatting that somebody set on a word further on",
      op: { op: "formatText", slide: 2, element: "body", bold: true },
      meanwhile: ({ element }) => void element("s2_body").shape!.text!.textElements!.push({ textRun: { content: "At last\n", style: { bold: true } } }),
      problem: "The formatting of body on Slide 2 changed in Google Slides since you approved this",
    },
    {
      name: "an alignment that somebody set on a paragraph further on",
      op: { op: "formatText", slide: 1, element: "title", align: "START" },
      meanwhile: ({ element }) => void element("s1_title").shape!.text!.textElements!.push({ paragraphMarker: { style: { alignment: "END" } } }, { textRun: { content: "2026\n" } }),
      problem: "The formatting of centered title on Slide 1 changed in Google Slides since you approved this",
    },
    {
      name: "a background that somebody put a picture on",
      op: { op: "setBackground", slide: 2, color: "#ffeecc" },
      meanwhile: ({ slide }) => (slide("slide_2").pageProperties = { pageBackgroundFill: { stretchedPictureFill: { contentUrl: "https://lh7.googleusercontent.com/beach" } } } as GooglePageProperties),
      problem: "The background of Slide 2 changed in Google Slides since you approved this",
    },
    {
      name: "a text box to delete whose second word somebody recoloured",
      op: { op: "deleteElement", slide: 1, element: "s1_subtitle" },
      meanwhile: ({ element }) => void element("s1_subtitle").shape!.text!.textElements!.push({ textRun: { content: " ", style: { strikethrough: true } } }),
      problem: "subtitle on Slide 1 changed in Google Slides since you approved deleting it",
    },
    {
      name: "a background that somebody set too",
      op: { op: "setBackground", slide: 2, color: "#ffeecc" },
      meanwhile: ({ slide }) => (slide("slide_2").pageProperties = { pageBackgroundFill: { solidFill: { color: { rgbColor: { red: 0, green: 0, blue: 1 } } } } }),
      problem: "The background of Slide 2 changed in Google Slides since you approved this",
    },
  ];

  test.each(collaborations)("push keeps back $name, until the user approves it again", async ({ op, meanwhile, problem }) => {
    const deck = await loadedDeck();
    deck.apply(op);
    deck.apply({ op: "approveAll" }, YOU);
    meanwhile(deck);

    expect(await deck.send()).toContain("Nothing sent: 1 change conflicted");
    expect(deck.server.batches).toHaveLength(0);
    expect(deck.state.doc.changes[0]).toMatchObject({ approved: false, problem: expect.stringContaining(problem) });

    deck.apply({ op: "approve", id: "c1" }, YOU);
    expect(await deck.send()).toContain("Sent 1 change");
    expect(deck.server.batches).toHaveLength(1);
  });

  test("push sends what others left alone, whatever they changed beside it", async () => {
    const { apply, element, slide, send, slideIds } = await loadedDeck();
    apply({ op: "formatText", slide: 2, element: "body", fontSize: 20 });
    apply({ op: "setBackground", slide: 2, color: "#ffeecc" });
    apply({ op: "deleteElement", slide: 2, element: "s2_title" });
    apply({ op: "deleteSlide", slide: 1 });
    apply({ op: "approveAll" }, YOU);
    element("s2_body").shape!.text!.textElements!.find(({ textRun }) => textRun)!.textRun!.content = "Activation up 31%\n";
    slide("slide_2").slideProperties!.notesPage!.pageElements![0]!.shape!.text = textOf("Mention the outage");

    expect(await send()).toContain("Sent 4 changes");
    expect(slideIds()).toEqual(["slide_2"]);
  });

  test("reading the deck again after an approval doesn't approve what changed since, and neither does approving all the rest", async () => {
    const { apply, element, send, slideIds, state } = await loadedDeck();
    apply({ op: "deleteSlide", slide: 2 });
    apply({ op: "approve", id: "c1" }, YOU);
    element("s2_body").shape!.text = textOf("Activation up 31%");
    await pull.run(makeCtx(state, AGENT));
    apply({ op: "setNotes", slide: 1, notes: "Welcome" });
    apply({ op: "approveAll" }, YOU);

    expect(await send()).toContain("Sent 1 change; 1 conflicted");
    expect(slideIds()).toContain("slide_2");
  });

  test("push sends what was approved on a deck an older version read, which kept too little to tell a change by", async () => {
    const { apply, send, slideIds, state } = await loadedDeck();
    for (const slide of state.doc.snapshot!.slides as Partial<SlideSnapshot>[]) {
      delete slide.contentHash;
      delete slide.backgroundHash;
      slide.elements!.forEach((element) => delete element.contentHash);
    }
    apply({ op: "setBackground", slide: 2, color: "#ffeecc" });
    apply({ op: "formatText", slide: 2, element: "body", fontSize: 20 });
    apply({ op: "deleteElement", slide: 2, element: "s2_title" });
    apply({ op: "deleteSlide", slide: 1 });
    apply({ op: "approveAll" }, YOU);

    expect(await send()).toContain("Sent 4 changes");
    expect(slideIds()).toEqual(["slide_2"]);
  });

  test("undo-send leaves the new slide and text box somebody worked on since, and deletes the others", async () => {
    const { apply, element, send, undo, server, state, slideIds } = await loadedDeck();
    apply({ op: "addSlide", at: 3, layout: "TITLE_AND_BODY", title: "Roadmap", body: "Ship v2", notes: "Q&A" }, YOU);
    apply({ op: "addSlide", at: 4, layout: "TITLE_AND_BODY", title: "Budget", body: "Flat", notes: "Skip if late" }, YOU);
    apply({ op: "addTextBox", slide: 1, text: "Footnote" }, YOU);
    await send();
    const [roadmap, budget] = slideIds().slice(2);
    const [footnote] = server.presentation.slides![0]!.pageElements!.map(({ objectId }) => objectId).filter((id) => id.startsWith("mirador_box"));
    element(`${roadmap}_body`).shape!.text = textOf("Ship v2 in March");
    element(footnote!).transform = { ...element(footnote!).transform, translateX: 0 };

    const said = await undo();
    expect(said).toContain("(1 change restored)");
    expect(said).toContain("added text box changed since the send");
    expect(said).toContain("slide “Roadmap” changed since the send");
    expect(slideIds()).toEqual(["slide_1", "slide_2", roadmap!]);
    expect(slideIds()).not.toContain(budget!);
    expect(element(footnote!)).toBeDefined();
    expect(state.doc.lastSend).toBeNull();
  });

  test("undo-send leaves a new slide it couldn't read after the send", async () => {
    const { server, apply, send, undo, slideIds } = await loadedDeck();
    apply({ op: "addSlide", at: 3, layout: "BLANK" }, YOU);
    server.failReads = "after a send";
    await send();
    server.failReads = false;

    await expect(undo()).rejects.toThrow("couldn't be read after the send, so it may have changed since");
    expect(slideIds()).toHaveLength(3);
  });

  test("push puts a new slide at the end when the deck got shorter than its place", async () => {
    const { server, apply, send, slideIds } = await loadedDeck();
    apply({ op: "addSlide", at: 3, layout: "BLANK" }, YOU);
    server.presentation.slides!.pop();

    expect(await send()).toContain("Sent 1 change");
    expect(slideIds()).toEqual(["slide_1", expect.stringMatching(/^mirador_slide/)]);
  });

  test("pull keeps Google's picture of each slide next to the document, and fetches a slide again only when it changed", async () => {
    const { server } = setup(["ana@example.com"]);
    const folder = mkdtempSync(join(tmpdir(), "slides-doc-"));
    const pictures = join(folder, ".gslides-pictures", "1testPresentationIdForMiradorSlides");
    const state = { doc: applyOperation(newDocument(), { op: "link", url: URL }, AGENT).document };

    await pull.run(makeCtx(state, AGENT, folder));
    const firstPaths = state.doc.snapshot!.slides.map((slide) => slide.picture!);
    expect(server.thumbnailsAsked.toSorted()).toEqual(["slide_1", "slide_2"]);
    expect(firstPaths.every((path) => readFileSync(join(folder, path)).equals(SLIDE_PICTURE))).toBe(true);
    expect(readFileSync(join(folder, ".gslides-pictures", ".gitignore"), "utf8")).toBe("*\n");
    expect(describeDocument(state.doc)).toContain(`picture: ${firstPaths[1]}`);

    server.presentation.slides![0]!.slideProperties!.notesPage!.pageElements![0]!.shape!.text = {
      textElements: [{ textRun: { content: "New talking points\n" } }],
    };
    await pull.run(makeCtx(state, AGENT, folder));
    expect(server.thumbnailsAsked).toHaveLength(2);

    server.presentation.slides![1]!.pageElements![0]!.shape!.text = { textElements: [{ textRun: { content: "Renamed\n" } }] };
    await pull.run(makeCtx(state, AGENT, folder));
    expect(server.thumbnailsAsked.slice(2)).toEqual(["slide_2"]);
    const secondPaths = state.doc.snapshot!.slides.map((slide) => slide.picture!);
    expect(secondPaths[0]).toBe(firstPaths[0]!);
    expect(secondPaths[1]).not.toBe(firstPaths[1]!);
    expect(existsSync(join(folder, firstPaths[1]!))).toBe(false);
    expect(readdirSync(pictures).toSorted()).toEqual(secondPaths.map((path) => path.split("/").at(-1)!).toSorted());
  });

  test("pull waits out Google's picture rate limit, and still reads the deck when pictures can't be had", async () => {
    const { server } = setup(["ana@example.com"]);
    const state = { doc: applyOperation(newDocument(), { op: "link", url: URL }, AGENT).document };

    server.rateLimitedThumbnails = 3;
    await pull.run(makeCtx(state, AGENT));
    expect(server.rateLimitedThumbnails).toBe(0);
    expect(state.doc.snapshot!.slides.every((slide) => slide.picture)).toBe(true);

    server.failThumbnails = true;
    const summary = await pull.run(makeCtx(state, AGENT));
    expect(summary).toContain("Google's pictures of 2 slides couldn't be fetched");
    expect(state.doc.snapshot!.slides.some((slide) => slide.picture)).toBe(false);
  });

  test("sign-in task runs gcloud auth login and reports accounts", async () => {
    const { gcloud } = setup([]);
    writeFileSync(join(gcloud.folder, "next-sign-in"), "ana@example.com\n");
    const state = { doc: newDocument() };
    const summary = await signInTask.run(makeCtx(state, YOU));
    expect(summary).toContain("Signed in (ana@example.com)");
  });

  test("surfaces quota project error when slides.googleapis.com requires x-goog-user-project and succeeds once set", async () => {
    const { server } = setup(["ana@example.com"]);
    server.requiredQuotaProject = "my-slides-gcp-proj";

    const state = { doc: applyOperation(newDocument(), { op: "link", url: URL }, AGENT).document };
    await expect(pull.run(makeCtx(state, AGENT))).rejects.toThrow("quota project");

    state.doc = applyOperation(state.doc, { op: "setQuotaProject", project: "my-slides-gcp-proj" }, YOU).document;
    const summary = await pull.run(makeCtx(state, YOU));
    expect(summary).toContain("Q4 Product Launch");
    expect(server.quotaProjectsSeen).toContain("my-slides-gcp-proj");

    state.doc = applyOperation(state.doc, { op: "setText", slide: 1, element: "title", text: "Quota Works" }, YOU).document;
    const pushSummary = await push.run(makeCtx(state, YOU));
    expect(pushSummary).toContain("Sent 1 change");
  });
});
