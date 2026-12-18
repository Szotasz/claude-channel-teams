# Polls (`create_poll`, `close_poll`)

Claude sends a poll card to a conversation. People vote with one click and the plugin counts the votes itself, so a vote is never a message to Claude.

## The tools

`create_poll` takes:

- `conversation_id`: the conversation to post in, passed through unchanged from the `<channel>` tag.
- `question`: the question (at most 300 characters).
- `options`: 2 to 10 answers, each at most 100 characters. They must differ from each other (case and surrounding spaces are ignored).
- `closes_in_minutes`: optional integer from 5 to 10080. The poll closes by itself after that time.
- `public`: optional boolean. Post publicly even though the latest message in the conversation was a private (targeted) one.

It returns `poll created (poll_id=<id>, conv=<conversation_id>, message_id=<id>)`. The `message_id` part is left out when Teams did not return an id for the sent card.

`close_poll` takes `poll_id`, the id that `create_poll` returned. It returns the result text: the question, one line per option with its count and the names of the voters, and `closed`. If the poll was already closed, the text ends with `(already closed)`. If the card could not be updated, it ends with `(the card could not be updated)`. An unknown `poll_id` is an error.

## How a vote works

The card has one `Action.Execute` button per option. All buttons use the reserved verb `teams-plugin-poll`, and the choice is in the button data (the poll id and the option number). There is no input field, because Teams has been reported not to send input values for `Action.Execute` in channels.

- Only people on the allowlist can vote, identified by their Entra object id. Anyone else gets "Not allowed." and nothing changes.
- Each person has one vote. A new click replaces the earlier choice.
- The person who clicked gets the updated card as the answer to the click. When the vote changed, the card message is also updated for everyone.
- A card from Claude (the `reply` tool) may not contain the reserved verb; it is refused.

## Closing

`close_poll` closes the poll at once and returns the result. It sends no event to Claude.

With `closes_in_minutes`, the plugin checks once a minute for polls whose time has come. For each one it closes the poll, updates the card and sends Claude one event. The event text starts with `[Poll closed]`, followed by the result, and its tag carries `poll_closed="<id>"`.

A closed card has no buttons. A click on a closed poll or an unknown poll records nothing.

## What is stored

Polls are kept in `<state dir>/polls.json`, mode 0600, written atomically (a temporary file, then a rename). For each poll the file holds the question, the options, the conversation id and message id, the creation and closing times, and for each voter the Entra object id, the chosen option and the display name.

Who voted for what is visible to everyone who sees the card.

At most 200 polls are kept. When the file is full, the oldest closed poll is dropped to make room. With 200 open polls, `create_poll` refuses.

A file that cannot be read stops the poll tools and the votes: they answer with an error instead of starting over with an empty file.

## Limits

- Several plugin processes on one state directory are not supported. There is no cross-process lock.
- An expiry that falls while the plugin is not running is handled at the next check after it starts.
- If the plugin stops between closing a poll and sending the event, that event is not sent again.
- A vote counts only in the conversation the poll was posted to; a click on a copy of the card elsewhere is answered "This poll is no longer available."
- A vote stays counted when its voter is later removed from the allowlist; that person's new clicks are refused.
- Voter names are shown as Teams gives them; Adaptive Card text formatting in a name (for example a link) is rendered.
- A click after the closing time is not counted, even before the plugin closes the poll (it checks once a minute); the clicker sees the closed card.
- A card update still being sent when the plugin stops is lost; the stored votes are kept and the next update of that poll shows them.

Not measured against a live Teams: the card and invoke shapes follow the Microsoft Teams Universal Actions documentation. Polls with more than six options are not measured on a live Teams client; some clients may show the extra buttons in an overflow menu.
