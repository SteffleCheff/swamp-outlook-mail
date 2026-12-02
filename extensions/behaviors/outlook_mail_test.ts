import { assertEquals, assertRejects } from "jsr:@std/assert@1";
import { createModelTestContext } from "jsr:@swamp-club/swamp-testing";
import { behavior } from "./outlook_mail.ts";

function stubFetch(handler: (url: string, init?: RequestInit) => unknown) {
  const original = globalThis.fetch;
  const calls: string[] = [];
  globalThis.fetch = (input: string | URL | Request, init?: RequestInit) => {
    const url = String(input);
    calls.push(url);
    return Promise.resolve(Response.json(handler(url, init)));
  };
  return { calls, restore: () => (globalThis.fetch = original) };
}

Deno.test("listMessages rotates the refresh token and flattens headers", async () => {
  const fetchStub = stubFetch((url, init) => {
    if (url.endsWith("/token")) {
      assertEquals(new URLSearchParams(String(init?.body)).get("refresh_token"), "old");
      return { access_token: "at", refresh_token: "new" };
    }
    return {
      value: [{
        id: "m1",
        receivedDateTime: "2026-12-01T10:00:00Z",
        from: { emailAddress: { name: "Ann", address: "ann@example.com" } },
        subject: "Hi",
        isRead: false,
        bodyPreview: "Hello",
      }],
    };
  });
  try {
    const { context, getWrittenResources } = createModelTestContext({
      globalArgs: { clientId: "cid" },
      storedResources: { session: { refreshToken: "old", updatedAt: "2026-12-01T00:00:00Z" } },
    });
    await behavior.methods.listMessages.execute(
      { top: 5, unreadOnly: true, before: "2026-11-01T00:00:00Z" },
      context as never,
    );

    const written = getWrittenResources();
    assertEquals(written[0].data.refreshToken, "new");
    assertEquals(written[1].data.messages, [{
      id: "m1",
      receivedAt: "2026-12-01T10:00:00Z",
      from: "Ann <ann@example.com>",
      subject: "Hi",
      isRead: false,
      preview: "Hello",
    }]);
    const graphUrl = decodeURIComponent(fetchStub.calls[1]).replaceAll("+", " ");
    assertEquals(graphUrl.includes("and isRead eq false"), true);
    assertEquals(graphUrl.includes("and receivedDateTime lt 2026-11-01T00:00:00Z"), true);
  } finally {
    fetchStub.restore();
  }
});

Deno.test("methods fail clearly before signIn", async () => {
  const { context } = createModelTestContext({ globalArgs: { clientId: "cid" } });
  await assertRejects(
    () => behavior.methods.getMessage.execute({ id: "m1" }, context as never),
    Error,
    "Run the signIn method first",
  );
});
