// Header-only read of one message, for reply matching (`emails headers --id ID`).
// It asks Graph for exactly these fields and prints only these. It never selects or prints
// a body, a subject, a preview or an attachment name.

export const HEADER_NAMES = [
  "Message-ID", "In-Reply-To", "References", "From", "To", "Cc", "Date", "Authentication-Results", "X-GXB-Task",
] as const;

// The only fields Graph is asked for. internetMessageHeaders holds every header (the subject
// too), so pickHeaders() filters it down to HEADER_NAMES.
export const HEADER_SELECT = "id,internetMessageId,conversationId,from,internetMessageHeaders";

export function headersPath(id: string): string {
  return `/me/messages/${encodeURIComponent(id)}?$select=${HEADER_SELECT}`;
}

export function pickHeaders(msg: any) {
  const all: { name?: string; value?: string }[] = Array.isArray(msg?.internetMessageHeaders) ? msg.internetMessageHeaders : [];
  const headers: Record<string, string | string[] | null> = {};
  for (const name of HEADER_NAMES) {
    const values = all
      .filter((h) => String(h?.name ?? "").toLowerCase() === name.toLowerCase())
      .map((h) => String(h.value ?? ""));
    headers[name] = values.length > 1 ? values : values.length === 1 ? values[0] : null;
  }
  const from = msg?.from?.emailAddress?.address;
  return {
    id: msg?.id ?? null,
    internetMessageId: msg?.internetMessageId ?? null,
    conversationId: msg?.conversationId ?? null,
    from: typeof from === "string" ? from : null,
    headers,
  };
}
