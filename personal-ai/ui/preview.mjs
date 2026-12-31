// This module is used both in the browser before sharing and on the server.
// Never guess which end marker the user meant.
export const MAX_SOURCE = 12000;
export const MAX_DRAFT = 16000;
export const DEADLINE_MINUTES = 15;

// Permit readable line breaks and tabs. Reject malformed Unicode,
// directional overrides and invisible delimiters in both directions.
export function hasHiddenCharacters(text) {
  return /[\p{Cc}\p{Cs}\p{Bidi_Control}\u00ad\u200b\u2060\ufeff]/u.test(
    text.replace(/[\t\n\r]/g, ""),
  );
}

export function preview(input) {
  if (typeof input !== "string" || input.length > MAX_SOURCE)
    return { error: "Use up to 12,000 characters." };
  if (!input.trim()) return { error: "Enter some notes or try an example." };

  let start = 0,
    opened = "",
    count = 0,
    output = "";
  for (const match of input.matchAll(/\[(\/?)(PRIVATE|PRIVILEGED)\]/gi)) {
    const kind = match[2].toUpperCase();
    if (match[1]) {
      if (opened !== kind)
        return {
          error: "Match each private opening tag with its closing tag.",
        };
      opened = "";
      start = match.index + match[0].length;
      count++;
    } else {
      if (opened)
        return {
          error: "Use separate private passages. Tags cannot be nested.",
        };
      output += input.slice(start, match.index) + "[REDACTED]";
      opened = kind;
    }
  }
  if (opened) return { error: "Close the private passage before continuing." };
  output = (output + input.slice(start)).trim();
  if (
    /\[\s*\/?\s*priv(?:at|ileg)|(?:^|[^a-z])\/?(?:private|privileged)\s*\]/i.test(
      output,
    )
  )
    return { error: "Check the spelling and brackets of your private tags." };
  if (!output.replace(/\[REDACTED\]/gi, "").trim())
    return { error: "Include some non-private text for this task." };
  if (hasHiddenCharacters(output))
    return {
      error: "Remove hidden control characters and check the text again.",
    };
  // A few common pasted credential formats. Users must still check all text.
  if (
    /-----BEGIN [^-\n]*PRIVATE KEY-----|\b(?:Bearer\s+[A-Za-z0-9._~+/=-]{12,}|sk-[\w-]{20,}|gh[pousr]_\w{20,}|eyJ[\w-]{10,}\.[\w-]{8,}\.[\w-]{8,})|\b(?:api[ _-]?key|access[ _-]?token|password|client[ _-]?secret|authorization|set-cookie)\s*[:=]\s*(?!\[REDACTED\])\S{4,}/i.test(
      output,
    )
  )
    return {
      error:
        "This looks like a credential. Remove or mark the private part before sharing.",
    };
  return { text: output, count };
}
