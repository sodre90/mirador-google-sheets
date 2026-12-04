import { pull, push, signInTask, undoSend } from "../host/tasks.ts";
import { describeDocument } from "../shared/describe.ts";
import { newDocument, type GoogleSheet } from "../shared/document.ts";
import { applyOperation, parseDocument } from "../shared/operations.ts";
import type { AppHost } from "./api.ts";

const host: AppHost<GoogleSheet> = {
  parse: parseDocument,
  serialize: (document) => `${JSON.stringify(document, null, 2)}\n`,
  apply: applyOperation,
  describe: describeDocument,
  create: newDocument,
  tasks: { pull, push, "undo-send": undoSend, "sign-in": signInTask },
};

export default host;
