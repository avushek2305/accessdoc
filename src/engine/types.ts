// Contract between the UI and the Word (.docx) accessibility engine. Keep stable.
// The engine runs in the browser (DOMParser/XMLSerializer, JSZip) and in Node tests
// (@xmldom/xmldom installed as globals by the test setup).

export type Severity = "error" | "warning" | "tip";

export type RuleId =
  | "doc-title"          // WCAG 2.4.2 Page Titled: core.xml dc:title missing
  | "doc-language"       // WCAG 3.1.1 Language of Page: no w:lang default
  | "image-alt"          // WCAG 1.1.1 Non-text Content: picture without alt text, not marked decorative
  | "no-headings"        // WCAG 1.3.1 / 2.4.6: long document with no Heading styles
  | "fake-heading"       // WCAG 1.3.1: short bold/large paragraph styled to look like a heading
  | "heading-skip"       // WCAG 1.3.1: heading levels skip (H1 -> H3)
  | "table-header"       // WCAG 1.3.1: table with no repeating header row
  | "table-merged"       // WCAG 1.3.1: merged cells make tables hard to read (warning)
  | "link-text"          // WCAG 2.4.4 Link Purpose: "click here", "here", bare URL
  | "contrast"           // WCAG 1.4.3 Contrast (Minimum): text colour below 4.5:1 (3:1 large)
  | "empty-paragraphs"   // best practice: runs of blank paragraphs used for spacing
  | "manual-list"        // WCAG 1.3.1: typed "•", "-", "1." instead of a real list
  | "small-text"         // best practice: body text under 9 pt
  | "floating-object";   // best practice: text boxes / floating shapes break reading order

export interface Issue {
  id: string;            // unique within the report
  rule: RuleId;
  severity: Severity;
  wcag: string;          // e.g. "1.1.1 Non-text Content (A)"
  title: string;         // short, plain words
  detail: string;        // one or two sentences, what and why, plain words
  where?: string;        // e.g. 'Paragraph 12: "Course objectives"'
  fix: "auto" | "input" | "manual"; // auto = engine fixes; input = user supplies text; manual = guidance only
  refId?: string;        // ImageItem/LinkItem/HeadingCandidate id this issue is about
}

export interface ImageItem {
  id: string;
  name: string;          // docPr name
  alt: string;           // current alt text (descr or title)
  decorative: boolean;
  thumbnail?: string;    // object URL / data URL of the image (browser only), may be absent
  context: string;       // nearby paragraph text, to help the user write alt text
}

export interface LinkItem {
  id: string;
  text: string;
  url: string;
  weak: boolean;         // non-descriptive text
  suggestion: string;    // suggested better text (e.g. derived from URL / context)
}

export interface HeadingCandidate {
  id: string;
  text: string;
  currentLevel: number;  // 0 = not a heading today
  suggestedLevel: number;// 1..3
}

export interface DocStats {
  paragraphs: number;
  words: number;
  images: number;
  tables: number;
  links: number;
  headings: number;
}

export interface DocReport {
  fileName: string;
  title: string;         // current dc:title ("" if none)
  language: string;      // current default language ("" if none)
  stats: DocStats;
  issues: Issue[];
  images: ImageItem[];
  links: LinkItem[];
  headingCandidates: HeadingCandidate[];
  score: number;         // 0..100, 100 = no errors or warnings
  checkedAt: string;     // ISO timestamp
}

/** What the user approved. Anything left undefined is not changed. */
export interface FixPlan {
  title?: string;
  language?: string;                                  // BCP-47, e.g. "en-US"
  images?: Record<string, { alt: string; decorative: boolean }>;
  links?: Record<string, string>;                     // linkId -> new visible text
  headings?: Record<string, number>;                  // candidateId -> level 1..3 (0 = leave as body text)
  tableHeaders?: boolean;                             // mark first row of every table as a repeating header
  contrast?: boolean;                                 // darken low-contrast text colours to pass 4.5:1
  emptyParagraphs?: boolean;                          // collapse runs of 2+ blank paragraphs to 1
}

export interface FixResult {
  blob: Blob;            // fixed .docx (application/vnd.openxmlformats-officedocument.wordprocessingml.document)
  before: DocReport;
  after: DocReport;      // re-check of the fixed file
  changes: string[];     // human-readable list of what was changed
}

export interface DocxSession {
  report: DocReport;
  applyFixes(plan: FixPlan): Promise<FixResult>;
}

/** Entry point. Throws Error with a friendly message for non-docx / corrupt files. */
export type OpenDocx = (data: ArrayBuffer, fileName: string) => Promise<DocxSession>;
