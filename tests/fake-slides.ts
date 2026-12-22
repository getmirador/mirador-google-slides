import { chmodSync, mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { EMU_PER_PT, type GoogleDriveComment, type GooglePage, type GooglePageElement, type GooglePageProperties, type GooglePresentationResponse } from "../shared/convert.ts";

const emu = (pt: number) => Math.round(pt * EMU_PER_PT);

/** Google reports this size for every table; the drawn size comes from its columns and rows. */
const TABLE_PLACEHOLDER_SIZE = { width: { magnitude: 3_000_000, unit: "EMU" }, height: { magnitude: 3_000_000, unit: "EMU" } };

/** A 1×1 PNG, standing in for Google's rendering of a slide. */
export const SLIDE_PICTURE = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==", "base64");

export const thumbnailPathPattern = /^\/v1\/presentations\/[^/]+\/pages\/([^/]+)\/thumbnail$/;
export const picturePathPattern = /^\/pictures\/([^/]+)\.png$/;

export function makePresentationFixture(): GooglePresentationResponse {
  return {
    presentationId: "1testPresentationIdForMiradorSlides",
    title: "Q4 Product Launch",
    revisionId: "rev-001",
    pageSize: {
      width: { magnitude: emu(720), unit: "EMU" },
      height: { magnitude: emu(405), unit: "EMU" },
    },
    masters: [
      {
        objectId: "master_1",
        pageProperties: {
          pageBackgroundFill: {
            solidFill: { color: { rgbColor: { red: 1, green: 1, blue: 1 } } },
          },
          colorScheme: {
            colors: [
              { type: "DARK1", color: { red: 0.12, green: 0.13, blue: 0.14 } },
              { type: "LIGHT1", color: { red: 1, green: 1, blue: 1 } },
              { type: "ACCENT1", color: { red: 0.1, green: 0.45, blue: 0.91 } },
            ],
          },
        },
      },
    ],
    layouts: [
      {
        objectId: "layout_title",
        layoutProperties: { masterObjectId: "master_1", name: "TITLE", displayName: "Title Slide" },
        pageElements: [
          { objectId: "layout_title_ph", shape: { placeholder: { type: "CENTERED_TITLE", index: 0 } } },
          { objectId: "layout_subtitle_ph", shape: { placeholder: { type: "SUBTITLE", index: 0 } } },
        ],
      },
      {
        objectId: "layout_title_body",
        layoutProperties: { masterObjectId: "master_1", name: "TITLE_AND_BODY", displayName: "Title and Body" },
        pageElements: [
          { objectId: "layout_tb_title", shape: { placeholder: { type: "TITLE", index: 0 } } },
          { objectId: "layout_tb_body", shape: { placeholder: { type: "BODY", index: 0 } } },
        ],
      },
    ],
    slides: [
      {
        objectId: "slide_1",
        slideProperties: {
          masterObjectId: "master_1",
          layoutObjectId: "layout_title",
          notesPage: {
            objectId: "notes_page_1",
            notesProperties: { speakerNotesObjectId: "notes_shape_1" },
            pageElements: [
              {
                objectId: "notes_shape_1",
                shape: {
                  shapeType: "TEXT_BOX",
                  text: { textElements: [{ textRun: { content: "Welcome everyone to Q4 launch.\n" } }] },
                },
              },
            ],
          },
        },
        pageElements: [
          {
            objectId: "s1_title",
            size: { width: { magnitude: emu(600), unit: "EMU" }, height: { magnitude: emu(80), unit: "EMU" } },
            transform: { scaleX: 1, scaleY: 1, translateX: emu(60), translateY: emu(110), unit: "EMU" },
            shape: {
              shapeType: "TEXT_BOX",
              placeholder: { type: "CENTERED_TITLE", index: 0 },
              text: {
                textElements: [
                  { paragraphMarker: { style: { alignment: "CENTER" } } },
                  {
                    textRun: {
                      content: "Q4 Product Launch\n",
                      style: { bold: true, fontSize: { magnitude: 36, unit: "PT" }, foregroundColor: { opaqueColor: { themeColor: "DARK1" } } },
                    },
                  },
                ],
              },
            },
          },
          {
            objectId: "s1_subtitle",
            size: { width: { magnitude: emu(540), unit: "EMU" }, height: { magnitude: emu(50), unit: "EMU" } },
            transform: { scaleX: 1, scaleY: 1, translateX: emu(90), translateY: emu(210), unit: "EMU" },
            shape: {
              shapeType: "TEXT_BOX",
              placeholder: { type: "SUBTITLE", index: 0 },
              text: {
                textElements: [
                  { paragraphMarker: { style: { alignment: "CENTER" } } },
                  {
                    textRun: {
                      content: "Shipping faster together\n",
                      style: { fontSize: { magnitude: 18, unit: "PT" }, foregroundColor: { opaqueColor: { themeColor: "ACCENT1" } } },
                    },
                  },
                ],
              },
            },
          },
        ],
      },
      {
        objectId: "slide_2",
        slideProperties: {
          masterObjectId: "master_1",
          layoutObjectId: "layout_title_body",
          notesPage: {
            objectId: "notes_page_2",
            notesProperties: { speakerNotesObjectId: "notes_shape_2" },
            pageElements: [
              {
                objectId: "notes_shape_2",
                shape: {
                  shapeType: "TEXT_BOX",
                  text: { textElements: [{ textRun: { content: "\n" } }] },
                },
              },
            ],
          },
        },
        pageElements: [
          {
            objectId: "s2_title",
            size: { width: { magnitude: emu(620), unit: "EMU" }, height: { magnitude: emu(55), unit: "EMU" } },
            transform: { scaleX: 1, scaleY: 1, translateX: emu(50), translateY: emu(30), unit: "EMU" },
            shape: {
              shapeType: "TEXT_BOX",
              placeholder: { type: "TITLE", index: 0 },
              text: {
                textElements: [
                  { textRun: { content: "Key Metrics\n", style: { bold: true, fontSize: { magnitude: 26, unit: "PT" } } } },
                ],
              },
            },
          },
          {
            objectId: "s2_body",
            size: { width: { magnitude: emu(280), unit: "EMU" }, height: { magnitude: emu(240), unit: "EMU" } },
            transform: { scaleX: 1, scaleY: 1, translateX: emu(50), translateY: emu(105), unit: "EMU" },
            shape: {
              shapeType: "TEXT_BOX",
              placeholder: { type: "BODY", index: 0 },
              text: {
                textElements: [
                  { paragraphMarker: { bullet: { listId: "l1" } } },
                  { textRun: { content: "Activation up 24%\n", style: { fontSize: { magnitude: 16, unit: "PT" } } } },
                  { paragraphMarker: { bullet: { listId: "l1" } } },
                  { textRun: { content: "Latency cut in half\n", style: { fontSize: { magnitude: 16, unit: "PT" } } } },
                ],
              },
            },
          },
          {
            objectId: "s2_table",
            size: TABLE_PLACEHOLDER_SIZE,
            transform: { scaleX: 1, scaleY: 1, translateX: emu(360), translateY: emu(105), unit: "EMU" },
            table: {
              rows: 2,
              columns: 2,
              tableColumns: [{ columnWidth: { magnitude: emu(180), unit: "EMU" } }, { columnWidth: { magnitude: emu(120), unit: "EMU" } }],
              tableRows: [
                {
                  rowHeight: { magnitude: emu(70), unit: "EMU" },
                  tableCells: [
                    {
                      location: { rowIndex: 0, columnIndex: 0 },
                      text: { textElements: [{ textRun: { content: "Metric\n", style: { bold: true } } }] },
                    },
                    {
                      location: { rowIndex: 0, columnIndex: 1 },
                      text: { textElements: [{ textRun: { content: "Q4\n", style: { bold: true } } }] },
                    },
                  ],
                },
                {
                  rowHeight: { magnitude: emu(70), unit: "EMU" },
                  tableCells: [
                    {
                      location: { rowIndex: 1, columnIndex: 0 },
                      text: { textElements: [{ textRun: { content: "NPS\n" } }] },
                    },
                    {
                      location: { rowIndex: 1, columnIndex: 1 },
                      text: { textElements: [{ textRun: { content: "68\n" } }] },
                    },
                  ],
                },
              ],
            },
          },
          {
            objectId: "s2_group",
            transform: { scaleX: 1, scaleY: 1, translateX: emu(360), translateY: emu(270), unit: "EMU" },
            elementGroup: {
              children: [
                {
                  objectId: "s2_caption",
                  size: { width: { magnitude: emu(300), unit: "EMU" }, height: { magnitude: emu(40), unit: "EMU" } },
                  transform: { scaleX: 1, scaleY: 1, translateX: emu(10), translateY: emu(5), unit: "EMU" },
                  shape: {
                    shapeType: "TEXT_BOX",
                    text: { textElements: [{ textRun: { content: "Source: Q4 analytics\n", style: { italic: true, fontSize: { magnitude: 11, unit: "PT" } } } }] },
                  },
                },
              ],
            },
          },
        ],
      },
    ],
  };
}

interface SentRequest {
  createSlide?: { objectId: string; insertionIndex: number; placeholderIdMappings?: Array<{ objectId: string }> };
  duplicateObject?: { objectId: string; objectIds: Record<string, string> };
  updateSlidesPosition?: { slideObjectIds: string[]; insertionIndex: number };
  createShape?: { objectId: string; shapeType: string; elementProperties: { pageObjectId: string } & Pick<GooglePageElement, "size" | "transform"> };
  insertText?: { objectId: string; cellLocation?: { rowIndex: number; columnIndex: number }; text: string };
  deleteText?: { objectId: string; cellLocation?: { rowIndex: number; columnIndex: number } };
  updatePageProperties?: { objectId: string; pageProperties: GooglePageProperties };
  deleteObject?: { objectId: string };
}

const textBox = (objectId: string): GooglePageElement => ({ objectId, shape: { shapeType: "TEXT_BOX", text: { textElements: [{ textRun: { content: "\n" } }] } } });

/** Does to the deck what Google does with a batch, for the requests the plugin sends other than text formatting. */
export function applyBatch(presentation: GooglePresentationResponse, requests: unknown[]) {
  const slides = (presentation.slides ??= []);
  const onSlides = () => slides.flatMap(({ pageElements = [], slideProperties }) => [...pageElements, ...(slideProperties?.notesPage?.pageElements ?? [])]);

  const write = ({ objectId, cellLocation }: NonNullable<SentRequest["deleteText"]>, text: string) => {
    const element = onSlides().find((candidate) => candidate.objectId === objectId);
    const holder = cellLocation ? element?.table?.tableRows?.[cellLocation.rowIndex]?.tableCells?.[cellLocation.columnIndex] : element?.shape;
    if (!holder) return;
    const style = holder.text?.textElements?.find(({ textRun }) => textRun)?.textRun?.style;
    holder.text = { textElements: [{ textRun: { content: `${text}\n`, ...(style && { style }) } }] };
  };

  for (const request of requests as SentRequest[]) {
    if (request.createSlide) {
      const { objectId, insertionIndex, placeholderIdMappings = [] } = request.createSlide;
      if (insertionIndex < 0 || insertionIndex > slides.length) throw new Error(`Invalid requests: the insertion index ${insertionIndex} is not in the deck of ${slides.length} slides.`);
      slides.splice(insertionIndex, 0, {
        objectId,
        slideProperties: {
          notesPage: { objectId: `notes_page_${objectId}`, notesProperties: { speakerNotesObjectId: `notes_shape_${objectId}` }, pageElements: [textBox(`notes_shape_${objectId}`)] },
        },
        pageElements: placeholderIdMappings.map((mapping) => textBox(mapping.objectId)),
      });
    }
    if (request.duplicateObject) {
      const { objectId, objectIds } = request.duplicateObject;
      const source = slides.findIndex((slide) => slide.objectId === objectId);
      slides.splice(source + 1, 0, { ...structuredClone(slides[source]!), objectId: objectIds[objectId]! });
    }
    if (request.updateSlidesPosition) {
      const { slideObjectIds, insertionIndex } = request.updateSlidesPosition;
      if (insertionIndex < 0 || insertionIndex > slides.length) throw new Error(`Invalid requests: the insertion index ${insertionIndex} is not in the deck of ${slides.length} slides.`);
      const moves = ({ objectId }: { objectId: string }) => slideObjectIds.includes(objectId);
      const before = slides.slice(0, insertionIndex).filter((slide) => !moves(slide));
      const after = slides.slice(insertionIndex).filter((slide) => !moves(slide));
      slides.splice(0, slides.length, ...before, ...slides.filter(moves), ...after);
    }
    if (request.createShape) {
      const { objectId, elementProperties } = request.createShape;
      const { pageObjectId, size, transform } = elementProperties;
      const slide = slides.find((candidate) => candidate.objectId === pageObjectId)!;
      slide.pageElements = [...(slide.pageElements ?? []), { ...textBox(objectId), size, transform }];
    }
    if (request.deleteText) write(request.deleteText, "");
    if (request.insertText) write(request.insertText, request.insertText.text);
    if (request.updatePageProperties) {
      const { objectId, pageProperties } = request.updatePageProperties;
      const slide = slides.find((candidate) => candidate.objectId === objectId)!;
      slide.pageProperties = { ...slide.pageProperties, ...pageProperties };
    }
    if (request.deleteObject) {
      const { objectId } = request.deleteObject;
      const slide = slides.findIndex((candidate) => candidate.objectId === objectId);
      if (slide !== -1) slides.splice(slide, 1);
      else slides.forEach((each) => (each.pageElements = each.pageElements?.filter((element) => element.objectId !== objectId)));
    }
  }
}

export interface FakeSlides {
  url: string;
  batches: Array<{ requests: unknown[]; writeControl?: { requiredRevisionId?: string } }>;
  drivePosts: Array<{ pathname: string; body: unknown }>;
  tokens: string[];
  quotaProjectsSeen: Array<string | null>;
  requests: Array<{ method: string; pathname: string; search: string }>;
  readers: Set<string>;
  /** When set, Slides API requests without this x-goog-user-project header get Google's real SERVICE_DISABLED 403. */
  requiredQuotaProject: string | null;
  presentation: GooglePresentationResponse;
  comments: GoogleDriveComment[];
  expireNextToken: string | null;
  /** The slides whose picture was asked for, in order. */
  thumbnailsAsked: string[];
  /** How many picture requests get Google's 429 before they succeed. */
  rateLimitedThumbnails: number;
  failThumbnails: boolean;
  /** Whether reading the presentation fails with Google's 500 from the first batch on. */
  failReads: "after a send" | false;
  stop(): void;
}

let reads = 0;

/** Google gives each page the presentation's revision, which any edit anywhere changes. */
function asRead(presentation: GooglePresentationResponse) {
  const revisionId = `page-rev-${++reads}`;
  const inRevision = (pages: GooglePage[] = []) => pages.map((page) => ({ ...page, revisionId }));
  return { ...presentation, slides: inRevision(presentation.slides), layouts: inRevision(presentation.layouts), masters: inRevision(presentation.masters) };
}

export function fakeSlides(
  presentation: GooglePresentationResponse,
  readers: string[],
  comments: GoogleDriveComment[] = [],
): FakeSlides {
  const fake: FakeSlides = {
    url: "",
    batches: [],
    drivePosts: [],
    tokens: [],
    quotaProjectsSeen: [],
    requests: [],
    readers: new Set(readers),
    requiredQuotaProject: null,
    presentation,
    comments,
    expireNextToken: null,
    thumbnailsAsked: [],
    rateLimitedThumbnails: 0,
    failThumbnails: false,
    failReads: false,
    stop: () => server.stop(true),
  };

  const server = Bun.serve({
    port: 0,
    async fetch(request) {
      const token = request.headers.get("authorization")?.replace(/^Bearer /, "") ?? "";
      const quotaProject = request.headers.get("x-goog-user-project");
      fake.tokens.push(token);
      fake.quotaProjectsSeen.push(quotaProject);
      const url = new URL(request.url);
      fake.requests.push({ method: request.method, pathname: url.pathname, search: url.search });
      if (picturePathPattern.test(url.pathname)) return new Response(SLIDE_PICTURE, { headers: { "Content-Type": "image/png" } });

      if (fake.expireNextToken && token === fake.expireNextToken) {
        fake.expireNextToken = null;
        return Response.json({ error: { message: "Request had invalid authentication credentials." } }, { status: 401 });
      }
      const account = token.replace(/^token-for-/, "");
      if (!fake.readers.has(account)) {
        return Response.json({ error: { message: "The caller does not have permission" } }, { status: 403 });
      }
      if (url.pathname.startsWith("/v1/presentations/") && fake.requiredQuotaProject && quotaProject !== fake.requiredQuotaProject) {
        return Response.json(
          {
            error: {
              code: 403,
              message: "The slides.googleapis.com API requires a quota project, which is not set by default.",
              status: "PERMISSION_DENIED",
              details: [{ reason: "SERVICE_DISABLED" }],
            },
          },
          { status: 403 },
        );
      }

      const thumbnailOf = thumbnailPathPattern.exec(url.pathname)?.[1];
      if (request.method === "GET" && thumbnailOf) {
        if (fake.rateLimitedThumbnails > 0) {
          fake.rateLimitedThumbnails--;
          return Response.json({ error: { code: 429, message: "Quota exceeded for quota metric 'Expensive read requests'" } }, { status: 429, headers: { "Retry-After": "0" } });
        }
        if (fake.failThumbnails) return Response.json({ error: { code: 500, message: "Internal error" } }, { status: 500 });
        fake.thumbnailsAsked.push(thumbnailOf);
        return Response.json({ width: 1600, height: 900, contentUrl: `${fake.url}/pictures/${thumbnailOf}.png` });
      }

      if (request.method === "GET" && url.pathname.startsWith("/v1/presentations/")) {
        if (fake.failReads && fake.batches.length > 0) return Response.json({ error: { code: 500, message: "Internal error" } }, { status: 500 });
        return Response.json(asRead(fake.presentation));
      }

      if (request.method === "POST" && url.pathname.endsWith(":batchUpdate")) {
        const body = (await request.json()) as { requests: unknown[]; writeControl?: { requiredRevisionId?: string } };
        fake.batches.push(body);
        applyBatch(fake.presentation, body.requests);
        return Response.json({
          presentationId: fake.presentation.presentationId,
          replies: [],
          writeControl: { requiredRevisionId: fake.presentation.revisionId },
        });
      }

      if (request.method === "GET" && url.pathname.includes("/drive/v3/files/") && url.pathname.endsWith("/comments")) {
        return Response.json({ comments: fake.comments });
      }

      if (request.method === "POST" && url.pathname.includes("/drive/v3/files/")) {
        const body = await request.json();
        fake.drivePosts.push({ pathname: url.pathname, body });
        return Response.json({ id: `drive_${fake.drivePosts.length}` });
      }

      return new Response("not found", { status: 404 });
    },
  });

  fake.url = `http://127.0.0.1:${server.port}`;
  return fake;
}

export function fakeGcloud(accounts: string[]) {
  const folder = mkdtempSync(join(tmpdir(), "fake-gcloud-slides-"));
  writeFileSync(join(folder, "accounts"), accounts.map((a) => `${a}\n`).join(""));
  writeFileSync(join(folder, "expired"), "");
  writeFileSync(join(folder, "next-sign-in"), "");
  writeFileSync(join(folder, "calls.log"), "");
  const program = join(folder, "gcloud");
  writeFileSync(
    program,
    `#!/bin/sh
dir='${folder}'
echo "$*" >> "$dir/calls.log"
case "$1 $2" in
  "auth list") cat "$dir/accounts" ;;
  "auth print-access-token")
    if grep -qx "$3" "$dir/expired"; then echo "ERROR: (gcloud.auth.print-access-token) Reauthentication failed. cannot prompt during non-interactive execution." >&2; exit 1; fi
    if ! grep -qx "$3" "$dir/accounts"; then echo "ERROR: no credentials for $3" >&2; exit 1; fi
    echo "token-for-$3" ;;
  "auth login") cat "$dir/next-sign-in" >> "$dir/accounts" ;;
  *) echo "unexpected: $*" >&2; exit 2 ;;
esac
`,
  );
  chmodSync(program, 0o755);
  return { folder, program };
}
