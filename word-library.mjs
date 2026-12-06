export {
  Document,
  Packer,
  Paragraph,
  TextRun,
  AlignmentType,
  LevelFormat,
  HeadingLevel,
  ImageRun,
  Table,
  TableRow,
  TableCell,
  Bookmark,
  InternalHyperlink,
  ExternalHyperlink,
  PageBreak,
  ColumnBreak,
  Tab,
  PositionalTab,
  SymbolRun,
  CheckBox,
  SimpleField,
  SimpleMailMergeField,
  PageReference,
  NumberedItemReference,
  SequentialIdentifier,
  TableOfContents,
  FootnoteReferenceRun,
  EndnoteReferenceRun,
  InsertedTextRun,
  DeletedTextRun,
  patchDetector,
  patchDocument,
  ImagePatch
} from "docx";
export { ShapeRun, ShapeGroupRun, ShapeCanvasRun } from "docx/shapes";
export { TextWatermark, ImageWatermark } from "docx/watermarks";
export { ChartRun, ChartDataPatch } from "docx/charts";
export { latexToMath, Math } from "docx/math";
export { htmlToContent, htmlToRuns } from "docx/html";
export { EmbeddedFileRun } from "docx/embedded-files";
export { createBibliography, Citation } from "docx/bibliography";
export { estimatePageNumbers } from "docx/layout";
