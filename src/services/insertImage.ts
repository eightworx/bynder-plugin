/* global Office, fetch, FileReader, Blob, Response */
/* Bridge: external image URL -> Blob -> Base64 -> Office document. */

import { t } from "./i18n";

function blobToBase64(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error(t("readFailed")));
    reader.onload = () => {
      // result is a data URL: "data:image/png;base64,XXXX" – Office wants only the XXXX part
      const result = reader.result as string;
      resolve(result.substring(result.indexOf(",") + 1));
    };
    reader.readAsDataURL(blob);
  });
}

export async function imageUrlToBase64(url: string): Promise<string> {
  let res: Response;
  try {
    res = await fetch(url);
  } catch {
    throw new Error(t("fetchFailed"));
  }
  if (!res.ok)
    throw new Error(t("downloadFailed", { status: res.status, statusText: res.statusText }));
  return blobToBase64(await res.blob());
}

function friendlyOfficeError(err: Office.Error): string {
  switch (err.code) {
    case 5001: // Document is read-only / protected
    case 5002:
    case 5003:
      return t("docLocked");
    case 5004:
      return t("badLocation");
    default:
      return t("officeError", { code: err.code, message: err.message });
  }
}

export async function insertImageFromUrl(url: string): Promise<void> {
  const base64 = await imageUrlToBase64(url);
  await new Promise<void>((resolve, reject) => {
    Office.context.document.setSelectedDataAsync(
      base64,
      { coercionType: Office.CoercionType.Image },
      (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
        else reject(new Error(friendlyOfficeError(result.error)));
      }
    );
  });
}
