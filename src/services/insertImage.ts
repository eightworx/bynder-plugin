/* global Office, fetch, FileReader, Blob, Response */
/* Bridge: external image URL -> Blob -> Base64 -> Office document. */

function blobToBase64(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error("Kunne ikke lese bildedata."));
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
    throw new Error("Kunne ikke hente bildet (nettverk eller CORS-blokkering).");
  }
  if (!res.ok) throw new Error(`Bildenedlasting feilet: ${res.status} ${res.statusText}`);
  return blobToBase64(await res.blob());
}

function friendlyOfficeError(err: Office.Error): string {
  switch (err.code) {
    case 5001: // Document is read-only / protected
    case 5002:
    case 5003:
      return "Dokumentet er låst eller skrivebeskyttet. Opphev beskyttelsen og prøv igjen.";
    case 5004:
      return "Bildet kan ikke settes inn på dette stedet. Plasser markøren i selve dokumentteksten.";
    default:
      return `Office-feil ${err.code}: ${err.message}`;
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
