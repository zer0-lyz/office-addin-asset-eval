import type { WordContextInfo } from "../types/office";

const CONNECTION_TEST_TEXT = "资产评估助手已连接";

export async function getWordContext(): Promise<WordContextInfo | null> {
  if (typeof Word === "undefined") {
    return null;
  }

  return Word.run(async (context) => {
    const body = context.document.body;
    const selection = context.document.getSelection();

    body.load("text");
    selection.load("text");

    await context.sync();

    const bodyText = normalizeText(body.text);
    const selectedText = normalizeText(selection.text);

    return {
      hasBody: bodyText.length > 0,
      isEmpty: bodyText.length === 0,
      selectedText,
      selectionLabel: selectedText || "当前未选中文本",
    };
  });
}

export async function insertConnectionTestText(): Promise<boolean> {
  if (typeof Word === "undefined") {
    return false;
  }

  return Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.insertText(CONNECTION_TEST_TEXT, Word.InsertLocation.replace);
    await context.sync();
    return true;
  });
}

export async function insertWordTestStamp(text: string): Promise<boolean> {
  if (typeof Word === "undefined") {
    return false;
  }

  return Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.insertText(text, Word.InsertLocation.replace);
    await context.sync();
    return true;
  });
}

function normalizeText(value: string | undefined | null): string {
  return value?.trim() ?? "";
}
