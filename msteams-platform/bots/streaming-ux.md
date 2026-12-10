---
title: Stream Agent Messages
description: Stream agent messages in Microsoft Teams to show real-time informative updates and progressive responses. Learn how to implement streaming with Teams SDK or REST API.
ms.date: 12/09/2026
ms.topic: article
zone_pivot_groups: teams-sdk-languages
---

# Stream agent messages

A Teams agent can provide realtime updates about its status as it prepares a chat response to a user, then stream the response content into the conversation as it's being generated. Using these techniques, agents can clearly acknowledge receipt of user messages, communicate liveness, and maximize overall responsiveness.

::: zone pivot="teams-sdk-csharp"

> [!NOTE]
> Implementing the streaming experience shown here with Teams SDK requires package `Microsoft.Teams.Apps` version 2.1.0 or newer. Agents using older versions of Teams SDK can only use the streaming API in one-on-one conversations between an agent and a user, and informative updates and response generation will render in a legacy experience.

::: zone-end

::: zone pivot="teams-sdk-python"

> [!NOTE]
> Implementing the streaming experience shown here with Teams SDK requires package `microsoft-teams-apps` version 2.0.15 or newer. Agents using older versions of Teams SDK can only use the streaming API in one-on-one conversations between an agent and a user, and informative updates and response generation will render in a legacy experience.

::: zone-end

::: zone pivot="teams-sdk-typescript"

> [!NOTE]
> Implementing the streaming experience shown here with Teams SDK requires package `@microsoft/teams.apps` version 2.0.14 or newer. Agents using older versions of Teams SDK can only use the streaming API in one-on-one conversations between an agent and a user, and informative updates and response generation will render in a legacy experience.

::: zone-end

## User experience

Message streaming consists of two phases: optional informative updates followed by message content streaming.

### Informative updates

Informative updates are short texts that an agent can optionally display while preparing to stream a response to a user message. They're shown directly beneath the chat message to which the agent is responding, not in message bubbles, and are accompanied by an animated icon. Each new update the agent sends replaces the previous one.

:::image type="content" source="../assets/images/bots/stream-informative-update.png" alt-text="Screenshot of an informative update under the user's request." lightbox="../assets/images/bots/stream-informative-update.png":::

Updates don't create notifications or trigger the unread message badge for the conversation. In group chats, channels, and meeting chats, informative updates are displayed to everyone in the conversation.

### Message content streaming

Message content streaming appends chunks of message content into a conversation bubble as an agent emits them.

:::image type="content" source="../assets/images/bots/stream-response-start.png" alt-text="Screenshot of the agent's response as it starts streaming." lightbox="../assets/images/bots/stream-response-start.png":::

Emitting the first content chunk creates the bubble and stops the display of informative updates. The bubble's position in the conversation remains fixed as streamed content is appended, and the bubble animates when the agent signals that streaming is complete.

Streamed messages sent using extended Markdown mode render their formatting progressively to provide a smooth reading experience. See [Format agent messages](how-to/format-your-bot-messages.md) for more information.

## General developer considerations for streaming

- An agent can have more than one stream open in the same conversation, for example one at the top level and one in a thread, and can have streams open in multiple conversations concurrently.
- Each informative update text must not be more than 1 kb or 1000 characters.
- Streams time out 10 minutes after the agent writes the first informative update or content chunk. After that, the service rejects further chunks for that message with a `403 ContentStreamNotAllowed` error and the message `Content stream finished due to exceeded streaming time.` Pacing requests doesn't extend this wall-clock limit.
- Informative updates and message content streaming are intended for responding to specific user messages within the context of the received message's activity handler. They're not supported in [proactive messaging scenarios](how-to/conversations/send-proactive-messages.md).

> [!IMPORTANT]
> An informative update starts the same 10-minute window as a response chunk. If lengthy preparation is required before any output is available, complete that work before opening the stream so that it doesn't consume the streaming window.

Rendering:

- Once an agent begins emitting streamed content, any further informative updates it emits will not be displayed.
- [Extended Markdown mode](how-to/format-your-bot-messages.md) is compatible with message content streaming and enables progressively rendered formatting.
- Some messaging features, such as attachment, AI labels, feedback buttons, and sensitivity labels are only rendered once the agent finishes streaming. For more information, see [attachments](/azure/bot-service/rest-api/bot-framework-rest-connector-add-rich-cards), [AI Content Labels](~/agents-in-teams/integrate-ai/ai-content-labels.md), and [user feedback controls](~/agents-in-teams/integrate-ai/user-feedback-controls.md).

## Implement streaming with Teams SDK

The stream is exposed on the incoming message activity context. Use the stream object to send informative updates, emit content chunks, and finalize the response when generation is complete. The SDK handles throttling for you, so you can emit chunks as your model produces them without manually pacing each request. In C#, the writer paces chunks but doesn't retry a request that the service throttles with `429`. In TypeScript and Python, the SDK closes the context's stream automatically when the handler returns normally, if you haven't closed it explicitly. In C#, you must explicitly close every stream with `writer.FinalizeResponseAsync()`.

::: zone pivot="teams-sdk-csharp"

Use `TeamsStreamingWriter` to write informative updates and stream content from the message context. After appending all content chunks, explicitly close the stream by calling `writer.FinalizeResponseAsync(finalActivity)` with the final message activity. The C# SDK doesn't close the stream automatically when the handler returns. When the streamed response uses richer formatting, set the final message activity's `TextFormat` property to `extendedmarkdown`.

```csharp
teams.OnMessage(async (context, cancellationToken) =>
{
  TeamsStreamingWriter writer = TeamsStreamingWriter.CreateFromContext(context);

  await writer.SendInformativeUpdateAsync("Reviewing the latest project status...", cancellationToken);
  await Task.Delay(1000, cancellationToken);

  var finalActivity = new MessageActivityInput
  {
    TextFormat = TextFormats.ExtendedMarkdown,
    Text = """
    ## Project status

    - [x] API tests passed
    - [x] Deployment checks completed
    - [ ] Final sign-off pending

    The release is on track for Friday.
    """
  };

  await writer.AppendResponseAsync(finalActivity.Text, cancellationToken);
  await writer.FinalizeResponseAsync(finalActivity);
});
```

The emitted content can include markdown headings, task lists, and emphasis to improve readability while the message streams in.

For a more natural streaming experience, append a sequence of markdown-formatted text chunks and let Teams progressively render them as they arrive. A chunk's text format also applies to the following chunks and to the final message.

```csharp
teams.OnMessage(async (context, cancellationToken) =>
{
  TeamsStreamingWriter writer = TeamsStreamingWriter.CreateFromContext(context);

  await writer.SendInformativeUpdateAsync("Starting the *extended* markdown stream...", TextFormats.Markdown, cancellationToken);
  await Task.Delay(1000, cancellationToken);

  string[] chunks =
  [
    "### Release summary\n\n- [x] Build complete\n- [x] Tests passed\n",
    "- [ ] Final sign-off pending\n\nThe app is ready to ship once approval is received.\n",
    "**Important:** package validation is still running in the background.",
  ];

  foreach (string chunk in chunks)
  {
    await Task.Delay(500, cancellationToken);
    await writer.AppendResponseAsync(new MessageActivityInput().WithText(chunk, TextFormats.ExtendedMarkdown), cancellationToken);
  }

  await writer.FinalizeResponseAsync(cancellationToken: cancellationToken);
});
```

### Chunk pacing and errors

In SDK 2.1 or later, `TeamsStreamingWriter` accumulates response text and paces streamed sends roughly 500 milliseconds apart. Each `AppendResponseAsync()` call appends its chunk to the buffer, but if less than 500 milliseconds has passed since the previous send, the call returns without sending. Otherwise, it sends the accumulated text inline as part of the awaited call.

There's no trailing timer. A final chunk buffered within that interval is sent by the next eligible `AppendResponseAsync()` call or by `FinalizeResponseAsync()`. Always finalize the response to flush the remaining text. Don't add a delay for each generated token; the streaming path already handles pacing.

`TeamsStreamingWriter` doesn't retry failed sends. In SDK 2.2 or later, it handles streaming timeouts internally, but other streaming errors propagate to the handler.

### Handle a streaming timeout

In SDK 2.2 or later, if a stream exceeds the 10-minute limit, `writer.TimedOut` becomes `true`. The SDK stops sending streamed chunks but continues buffering generated text. Calling `writer.FinalizeResponseAsync()` updates the original message in place with the full buffered text, so the response isn't lost when streaming times out.

### Continue a response beyond 10 minutes

For a long-running response, hand off from streaming to ordinary message updates before the 10-minute window closes. This pattern uses `TeamsStreamingWriter` in SDK 2.2 or later:

1. Track elapsed time from the first informative update or response chunk, not from the start of the handler.
1. Stream normally, then call `writer.FinalizeResponseAsync()` before the limit, for example after nine minutes. Keep track of whether the handoff has occurred separately from the follow-up message ID.
1. Send one follow-up message with `context.ReplyAsync()` and `new ReplyOptions { Mode = ReplyMode.Thread }`, so it goes in the same thread as the stream, and retain its returned `SendActivityResponse.Id`. If you created the writer with the match-level placement, use `context.SendAsync()` instead. Include only text generated after the handoff, because the finalized streamed message already contains the earlier text.
1. Accumulate subsequent text and edit the follow-up message with `context.Api.Conversations.UpdateActivityAsync()`, using the conversation ID and the follow-up message ID. Pace these edits in seconds, for example every three seconds, rather than sending an update for each token.
1. When generation ends, send a final update with all remaining continuation text. If no handoff was needed, finalize the stream instead.

`FinalizeResponseAsync()` doesn't return the finalized message or expose its ID, so this pattern uses a separate follow-up message. The reply or send method always creates a new activity, even if the supplied activity contains an ID; use `UpdateActivityAsync()` to edit the follow-up.

The returned response and its `Id` can be null. Without a message ID, the continuation can't be edited. Don't send another follow-up merely because the ID is missing.

Ordinary activity updates aren't subject to the streaming time limit, but they remain subject to normal activity throttling. Check `writer.TimedOut` to detect whether the stream exceeded its window before the handoff.

::: zone-end

::: zone pivot="teams-sdk-typescript"

Use the `stream` object on the incoming message activity context to send informative updates and emit content chunks. `stream.update` can be called multiple times with different update text, and `stream.emit` writes a chunk of message content into the active conversation bubble. The SDK handles throttling for you, so you can emit chunks as your model produces them without manually pacing requests. If you don't close the stream explicitly, the SDK finalizes it automatically when the message handler exits.

Use `stream.emit` to write a chunk of content to the stream. Chunks will be rendered into the message as soon as they are received by Teams. After the first call to `stream.emit`, `stream.update` has no effect.

```typescript
app.on('message', async ({ activity, stream }) => {
  stream.update("Preparing a project status update...");
  await new Promise(resolve => setTimeout(resolve, 1000));

  const summary = [
    '## Project status',
    '',
    '- [x] API tests passed',
    '- [x] Build completed',
    '- [ ] Final sign-off pending',
    '',
    'The rollout is still on track for Friday.'
  ].join('\n');

  // AI labels and cards render only after the stream is closed.
  stream.emit(new MessageActivityInput(summary).withTextFormat('extendedmarkdown'));
});
```

For a more natural streaming experience, emit a sequence of markdown-formatted text chunks and let Teams progressively render them as they arrive.

```typescript
app.on('message', async ({ stream }) => {
  stream.update('Starting the *extended* markdown stream...', 'markdown');
  await new Promise(resolve => setTimeout(resolve, 1000));

  for (const chunk of [
    '### Release summary\n\n- [x] Build complete\n- [x] Tests passed\n',
    '- [ ] Final sign-off pending\n\nThe app is ready to ship once approval is received.\n',
    '**Important:** package validation is still running in the background.',
  ]) {
    await new Promise(resolve => setTimeout(resolve, 500));
    stream.emit(new MessageActivityInput(chunk).withTextFormat('extendedmarkdown'));
  }
});
```

::: zone-end

::: zone pivot="teams-sdk-python"

Use the `stream` object on the incoming message activity context to send informative updates and emit content chunks. `stream.update` can be called multiple times with different update text, and `stream.emit` writes a chunk of message content into the active conversation bubble. The SDK handles throttling for you, so you can emit chunks as your model produces them without manually pacing requests. If you don't close the stream explicitly, the SDK finalizes it automatically when the message handler exits.

Use `stream.emit` to write a chunk of content to the stream. Chunks will be rendered into the message as soon as they are received by Teams. After the first call to `stream.emit`, `stream.update` has no effect.

```python
@app.on_message
async def handle_message(ctx: ActivityContext[MessageActivity]):
    ctx.stream.update("Preparing a status update...")
    await asyncio.sleep(1)

    status = """## Project status

- [x] API tests passed
- [x] Build completed
- [ ] Final sign-off pending

The rollout is still on track for Friday.
"""

    # AI labels and cards render only after the stream is closed.
    ctx.stream.emit(MessageActivityInput(text=status).with_text_format("extendedmarkdown"))
```

For a more natural streaming experience, emit a sequence of markdown-formatted text chunks and let Teams progressively render them as they arrive.

```python
@app.on_message
async def handle_message(ctx: ActivityContext[MessageActivity]):
    ctx.stream.update("Starting the *extended* markdown stream...", "markdown")
    await asyncio.sleep(1)

    for message in [
        "### Release summary\n\n- [x] Build complete\n- [x] Tests passed\n",
        "- [ ] Final sign-off pending\n\nThe app is ready to ship once approval is received.\n",
        "**Important:** package validation is still running in the background.",
    ]:
        await asyncio.sleep(0.5)
        ctx.stream.emit(MessageActivityInput(text=message).with_text_format("extendedmarkdown"))
```

::: zone-end

### Informative updates and attachments

> [!NOTE]
> Teams no longer supports stopping a streamed message. Starting with Teams SDK 2.2, the SDK's stream cancellation APIs are deprecated, and the cancellation property always returns `false`. Don't rely on them to stop generation.

::: zone pivot="teams-sdk-csharp"

`writer.SendInformativeUpdateAsync()` throws `InvalidOperationException` if response content has already started.

`writer.Cancelled` is obsolete in SDK 2.2 and later and always returns `false`. Remove any code that depends on it.

`FinalizeResponseAsync()` accepts a final activity containing only attachments. If no streamed message exists, it sends that activity as a new message.

::: zone-end

::: zone pivot="teams-sdk-typescript"

`stream.canceled` and `StreamCancelledError` are deprecated in SDK 2.2 and later. `stream.canceled` always returns `false`. Remove any code that depends on them.

A stream needs response text or an informative update to create its message. If its only output is attachments, `stream.close()` doesn't create a message. Use `send()` to send those attachments instead.

::: zone-end

::: zone pivot="teams-sdk-python"

`ctx.stream.canceled` is deprecated in SDK 2.2 and later and always returns `False`. `ctx.stream.emit()` no longer raises `StreamCancelledError`. Remove any code that depends on stream cancellation.

A stream needs response text or an informative update to create its message. If its only output is attachments, `ctx.stream.close()` doesn't create a message. Use `ctx.send()` to send those attachments instead.

::: zone-end

### Stream placement in threads

> [!NOTE]
> Stream placement is available starting in Teams SDK version 2.3.0. The stream placement APIs are in preview and may change.

A stream that answers an eligible top-level chat message starts a thread under that message by default, the same place the context-level reply method answers with the default reply mode. In earlier versions, the stream stayed at the top level, so after you upgrade, streamed answers to top-level chat messages appear in a thread. In a channel, a stream goes in the thread of the user's message. If the first request returns `404` in a channel, the SDK sends it through the legacy channel threading endpoint, keeping the stream in the thread. When the user's message is already in a thread, the stream goes in that thread. When threading isn't supported or the required reply chain information isn't available, for example in a meeting, the stream goes to the same conversation as the incoming activity. The app's reply mode controls only the context-level reply method, not streams. You choose placement per stream when you create it, and there's no app-level stream placement setting. For more information about threads, see [Use threads in channels and one-on-one agent chats](how-to/conversations/agent-chat-threads.md).

To keep a stream at the level of the user's message instead, create a separate stream with the match-level placement. A created stream is independent of the default stream and of other created streams, and your code closes it. A created stream that your code doesn't close is left to the service's streaming timeout. Everything sent on a stream lands where the stream lands, including Adaptive Cards and other attachments on the final message.

::: zone pivot="teams-sdk-csharp"

`TeamsStreamingWriter.CreateFromContext(context)` uses the thread placement. To choose the placement, pass `CreateStreamOptions`. A null `Placement` uses `StreamPlacement.Thread`. The routing options are internal, so create the writer with `CreateFromContext` to start it in a thread.

```csharp
teams.OnMessage(async (context, cancellationToken) =>
{
    // Starts a thread under a top-level chat message.
    TeamsStreamingWriter writer = TeamsStreamingWriter.CreateFromContext(context);
    await writer.AppendResponseAsync("This answer streams in the thread.", cancellationToken);
    await writer.FinalizeResponseAsync(cancellationToken: cancellationToken);

    // Stays at the level of the user's message.
    TeamsStreamingWriter topLevel = TeamsStreamingWriter.CreateFromContext(
        context,
        new CreateStreamOptions { Placement = StreamPlacement.MatchLevel });
    await topLevel.AppendResponseAsync("This answer streams at the level of the user's message.", cancellationToken);
    await topLevel.FinalizeResponseAsync(cancellationToken: cancellationToken);
});
```

::: zone-end

::: zone pivot="teams-sdk-typescript"

`stream` in a handler uses the thread placement. `stream.create()` returns a separate stream, with the thread placement unless you pass `{ placement: 'matchLevel' }`. Your code closes each created stream. For a custom activity sender, `IActivitySender.createStream(ref, options)` accepts the experimental `StreamOptions` type with `replyChain: { chatOrChannelId, replyChainId }`.

```typescript
app.on('message', async ({ stream }) => {
  // Starts a thread under a top-level chat message.
  stream.emit('This answer streams in the thread.');

  // Stays at the level of the user's message.
  const topLevel = stream.create({ placement: 'matchLevel' });
  topLevel.emit("This answer streams at the level of the user's message.");
  await topLevel.close();
});
```

::: zone-end

::: zone pivot="teams-sdk-python"

`ctx.stream` uses the thread placement. `ctx.stream.create()` returns a separate stream, with the thread placement unless you pass `placement="match_level"`. Your code closes each created stream. When you construct an `HttpStream` yourself, pass `StreamOptions(StreamReplyChain(chat_or_channel_id, reply_chain_id))` as `options`. Both option types are experimental.

```python
@app.on_message
async def handle_message(ctx: ActivityContext[MessageActivity]):
    # Starts a thread under a top-level chat message.
    ctx.stream.emit("This answer streams in the thread.")

    # Stays at the level of the user's message.
    top_level = ctx.stream.create(placement="match_level")
    top_level.emit("This answer streams at the level of the user's message.")
    await top_level.close()
```

::: zone-end

### Run streams at the same time

Streams are independent, so you can send on more than one at the same time, for example a detailed answer in the thread and a short summary at the level of the user's message.

::: zone pivot="teams-sdk-csharp"

```csharp
teams.OnMessage(async (context, cancellationToken) =>
{
    TeamsStreamingWriter thread = TeamsStreamingWriter.CreateFromContext(context);
    TeamsStreamingWriter topLevel = TeamsStreamingWriter.CreateFromContext(
        context,
        new CreateStreamOptions { Placement = StreamPlacement.MatchLevel });

    await Task.WhenAll(
        thread.SendInformativeUpdateAsync("Preparing the detailed answer...", cancellationToken),
        topLevel.SendInformativeUpdateAsync("Preparing a summary...", cancellationToken));

    await Task.WhenAll(
        thread.AppendResponseAsync("The detailed answer streams in the thread.", cancellationToken),
        topLevel.AppendResponseAsync("The summary streams at the level of the user's message.", cancellationToken));

    // Finals are spaced because the service can throttle simultaneous finalization in one conversation.
    await thread.FinalizeResponseAsync(cancellationToken: cancellationToken);
    await Task.Delay(1000, cancellationToken);
    await topLevel.FinalizeResponseAsync(cancellationToken: cancellationToken);
});
```

::: zone-end

::: zone pivot="teams-sdk-typescript"

```typescript
app.on('message', async ({ stream }) => {
  const topLevel = stream.create({ placement: 'matchLevel' });

  stream.update('Preparing the detailed answer...');
  topLevel.update('Preparing a summary...');

  stream.emit('The detailed answer streams in the thread.');
  topLevel.emit("The summary streams at the level of the user's message.");

  // The service can throttle streams that send or finish simultaneously in the same conversation.
  await Promise.all([stream.close(), topLevel.close()]);
});
```

::: zone-end

::: zone pivot="teams-sdk-python"

```python
@app.on_message
async def handle_message(ctx: ActivityContext[MessageActivity]):
    top_level = ctx.stream.create(placement="match_level")

    ctx.stream.update("Preparing the detailed answer...")
    top_level.update("Preparing a summary...")

    ctx.stream.emit("The detailed answer streams in the thread.")
    top_level.emit("The summary streams at the level of the user's message.")

    # The service can throttle streams that send or finish simultaneously in the same conversation.
    await asyncio.gather(ctx.stream.close(), top_level.close())
```

::: zone-end

::: zone pivot="teams-sdk-typescript"

### Stream events

Each stream has its own `events`, which emit `chunk` for each chunk sent and `close` when the stream closes. The events on `stream` in a handler describe only the default stream, so subscribe on a created stream to observe it. Chunks and final messages sent on any stream also trigger the app's `activity.sent` event. For more information about app events, see [Listen to events](../concepts/listening-events.md).

::: zone-end

::: zone pivot="teams-sdk-python"

### Stream events

Each stream has its own handlers. Register them with `on_chunk`, called for each chunk sent, and `on_close`, called when the stream closes. Handlers registered on `ctx.stream` describe only the default stream, so register on a created stream to observe it. Chunks and final messages sent on any stream also trigger the app's `activity_sent` event. For more information about app events, see [Listen to events](../concepts/listening-events.md).

::: zone-end

### Reuse a stream

After a stream is closed successfully, sending more content on the same stream starts a new response at the same placement. Wait for the close to finish before you send more. The new response is a separate message with its own 10-minute streaming window; it doesn't reopen or extend the closed message. To run streams independently, or to place them differently, create separate streams instead.

::: zone pivot="teams-sdk-csharp"

```csharp
TeamsStreamingWriter writer = TeamsStreamingWriter.CreateFromContext(context);
await writer.AppendResponseAsync("First answer.", cancellationToken);
await writer.FinalizeResponseAsync(cancellationToken: cancellationToken);

// Starts a second response at the same placement.
await writer.AppendResponseAsync("Second answer.", cancellationToken);
await writer.FinalizeResponseAsync(cancellationToken: cancellationToken);
```

::: zone-end

::: zone pivot="teams-sdk-typescript"

```typescript
const answer = stream.create();
answer.emit('First answer.');
await answer.close();

// Starts a second response at the same placement.
answer.emit('Second answer.');
await answer.close();
```

::: zone-end

::: zone pivot="teams-sdk-python"

```python
answer = ctx.stream.create()
answer.emit("First answer.")
await answer.close()

# Starts a second response at the same placement.
answer.emit("Second answer.")
await answer.close()
```

::: zone-end

### Handle stream errors

In TypeScript and Python, when the service rejects the request that starts the streamed response, for example with a not-allowed `403` or a plan conflict, the error is surfaced by awaiting `close()`, not by the synchronous `emit()` call. A `400` or `403` rejection, or a plan conflict, stops further attempts. After other failures, such as a network error or a `404`, `429`, or `5xx` response, the next `emit()` or `update()` tries again. After one of those other failures, if the stream still hasn't started when you call `close()`, `close()` makes one final attempt and throws the latest error if that attempt fails.

In TypeScript and Python, if you don't close the default stream yourself, the SDK closes it after your handler returns. If that close throws, the error goes to the app's error event, the turn fails, and Teams might redeliver the message. To handle the rejection yourself, close the default stream in your handler and catch the error, or create a stream with the match-level placement instead. This doesn't apply to streams you create with `create()`, which the SDK never closes for you, so their errors surface only where you await `close()`.

In C#, the awaited writer call that sends that request throws on rejection. If you don't catch the exception, the turn fails, and Teams might redeliver the message. To handle the rejection, catch the exception from the writer call, or create the writer with the match-level placement instead. In a chat, the SDK doesn't automatically resend a rejected streamed response at the top level.

::: zone pivot="teams-sdk-typescript"

### Test doubles for the context stream

`stream` in a handler is typed `IContextStreamer`. If your tests replace it with a test double, the double must implement `create()`, which returns an `IStreamer`.

::: zone-end

::: zone pivot="teams-sdk-python"

### Test doubles for the context stream

`ctx.stream` is typed `ContextStreamerProtocol`. If your tests replace it with a test double, the double must implement `create(*, placement="thread")`, which returns a `StreamerProtocol`.

::: zone-end

## Implement streaming via REST API

Despite its name, content streaming does not depend on HTTP streaming or similar technologies. At the HTTP API level, it's implemented as a sequence of requests. Each request either sets a new informative update text to be displayed or updates the contents of the streamed message.

### Open a stream

To begin streaming, send an activity payload to the `/conversations/<conversationId>/activities` endpoint including the following required payload values (in addition to other required values):

- `type`: `typing`
- `replyToId`: The ID of the user message being responded to. Optional in one-on-one conversations, but streaming and informative updates will render in a legacy experience.
- `text`: The first informative update text. If skipping the informative update phase, the first content chunk.
- `entities[0].type`: `streamInfo`
- `entities[0].streamType`: `informative`. If skipping the informative update phase and sending the first content chunk, set to `streaming`.
- `entities[0].streamSequence`: 1

```json
POST /conversations/<conversationId>/activities HTTP/1.1

{
  "type": "typing",
  "serviceurl": "<https://smba.trafficmanager.net/amer/>",
  "channelId": "msteams",
  "from": {
    "id": "<botId>",
    "name": "<BotName>"
  },
  "conversation": {
    "conversationType": "personal",
    "id": "<conversationId>"
  },
  "recipient": {
    "id": "<recipientId>",
    "name": "<recipientName>",
    "aadObjectId": "<recipient aad objecID>"
  },
  "locale": "en-US",
  "replyToId": "<userMessageId>",
  "text": "Searching through documents...",
  "entities":[
    {
      "type": "streaminfo",
      "streamType": "informative",
      "streamSequence": 1
    }
  ]
}
```

The `201 Created` response will include a JSON payload with an `id` property whose value must be used as the `entities.streamId` value in all subsequent requests.

### Send informative updates and message content updates

Once the stream is open, send additional requests using the stream's ID to display informative updates and stream message content. Include the following payload values:

- `type`: `typing`
- `replyToId`: The ID of the user message being responded to. Optional in one-on-one conversations, but streaming and informative updates will render in a legacy experience.
- `text`: The new informative update text to display, or the entirety of the message content generated to this point
- `entities[0].type`: `streamInfo`
- `entities[0].streamType`: `informative` if setting a new informative update text, `streaming` if updating the message content
- `entities[0].streamSequence`: \<Incremented with each request sent\>

Once you begin sending message content, do not send any further informative updates, as they will not be displayed.

When streaming message content, each request represents a full message update, not just new content to be appended. Accumulate content locally as it is generated and send the entire accumulated value as the payload's `text` with each request. Requests that attempt to change content provided in previous request will result in a `403 ContentStreamNotAllowed` error with the message `Request streamed content should contain the previously streamed content`.

Each streaming request can include additional `entities` values representing message features, but most features will not be rendered in the Teams client until the stream is closed.

The service is rate-limited to 1 per second, per stream. Buffer generated content to throttle requests as necessary.

```json
POST /conversations/<conversationId>/activities HTTP/1.1 
{
  "type": "typing",
  "serviceurl": "https://smba.trafficmanager.net/amer/",
  "channelId": "msteams",
  "from": {
    "id": "<botId>",
    "name": "<BotName>"
  },
  "conversation": {
    "conversationType": "personal",
    "id" : "<conversationId>"
  },
  "recipient": {
    "id": "<recipientId>",
    "name": "<recipientName>",
    "aadObjectId": "<recipient aad objecID>"
  },
  "locale": "en -US",
  "replyToId": "<userMessageId>",
  "text": "Searching through emails...",
  "entities":[
    {
      "type": "streaminfo",
      "streamId": "a-0000l",
      "streamType": "informative",
      "streamSequence": 2
    }
  ],
}
```

### Close the stream

Once message generation is complete, close the stream by sending a message activity with the following payload properties:

- `type`: `message`
- `replyToId`: The ID of the user message being responded to. Optional in one-on-one conversations, but streaming and informative updates will render in a legacy experience.
- `text`: The complete message contents
- `entities[0].type`: `streamInfo`
- `entities[0].streamId`: The `id` value obtained from the initial response
- `entities[0].streamType`: `final`

Do not include `entities[0].streamSequence` in the final request payload.

```json
POST /conversations/<conversationId>/activities HTTP/1.1
{
  "type": "message",
  "serviceurl" : "https://smba.trafficmanager.net/amer/ ",
  "channelId": "msteams",
  "from": {
    "id": "<botId>",
    "name": "<BotName>"
  },
  "conversation": {
    "conversationType": "personal",
    "id" : "<conversationId>"
  },
  "recipient": {
    "id" : "recipientId>",
    "name": "<recipientName>",
    "aadObjectId": "<recipient aad objecID>"
  },
  "locale": "en-US",
  "replyToId": "<userMessageId>", // ID of the user's message that the agent is responding to. Required in conversations other than one-on-one chats.
  "text": "A brown fox jumped over the fence.", // (required) first streaming content.
  "entities":[
    {
      "type": "streaminfo",
      "streamId": "a-0000l", // // (required) must be present for any subsequent request after the first chunk.
      "streamType": "final", // (required) final is only allowed for the last message of the streaming.
    }
  ],
}
```

## Response codes

The following are the success and error codes:

### Success codes

| HTTP status code | Return value | Description |
| --- | --- | --- |
| `201` | `streamId`, this is the same as `activityId` such as `{"id":"1728640934763"}` | The agent returns this value after sending the initial streaming request. </br> For any subsequent streaming requests, the `streamId` is required. |
| `202` | `{}` | Success code for any subsequent streaming requests. |

### Error codes

| HTTP status code | Error code | Error message | Description |
| --- | --- | --- | --- |
| `202` | `ContentStreamSequenceOrderPreConditionFailed` | `PreCondition failed exception when processing streaming activity.` | Few streaming requests might arrive out of sequence and get dropped. The most recent streaming request, determined by `streamSequence`, is used when requests are received in a disordered manner. Ensure to send each request in a sequential manner. |
| `400` | `BadRequest` | Depending on the scenario, you might encounter various error messages such as `Start streaming activities should include text` | The incoming payload doesn't adhere to or contain the necessary values. |
| `403` | `ContentStreamNotAllowed` | `Content stream is not allowed` | The streaming API feature isn't allowed for the user or agent. |
| `403` | `ContentStreamNotAllowed` | `Content stream is not allowed on an already completed streamed message` | An agent can't continuously stream on a message that has already streamed and completed. |
| `403` | `ContentStreamNotAllowed` | `Content stream finished due to exceeded streaming time.` | The agent exceeded the 10-minute streaming limit, measured from the first informative update or content chunk. |
| `403` | `ContentStreamNotAllowed` | `Message size too large` | The agent sent a message that exceeds the current [message size](~/bots/how-to/format-your-bot-messages.md) restriction. |
| `403` | `ContentStreamNotAllowed` | `Request streamed content should contain the previously streamed content` | The incoming content for the stream message does not contain what has been already streamed. |
| `429` | NA | `API calls quota exceeded` | The number of messages streamed by the agent has exceeded quota. |

## Code sample

| Sample name | Description | Node.js | C# | Python |
| --- | --- | --- | --- | --- |
| Teams SDK streaming sample | This sample shows how to stream agent responses, including progressive rendering of extended Markdown formatting. | [View](https://github.com/microsoft/teams.ts/tree/main/examples/stream) | [View](https://github.com/microsoft/teams.net/tree/main/samples/StreamingBot) | [View](https://github.com/microsoft/teams.py/tree/main/examples/stream) |

## See also

- [Format your bot messages](how-to/format-your-bot-messages.md)
- [AI Content Labels](~/agents-in-teams/integrate-ai/ai-content-labels.md)
- [User feedback controls](~/agents-in-teams/integrate-ai/user-feedback-controls.md)
- [Teams SDK](/microsoftteams/platform/teams-sdk/welcome)
- [Best practices and features checklist for Teams agents](how-to/teams-conversational-ai/agents-best-practices-features-checklist.md)
