# Decisions

Small reversible decisions made during development. Owner decisions are marked.

## 2026-12-22, v0.7.9 (T-33)

- A DROP whose every status is `250 ... RESOLVER.GRP.Expanded` or `RESOLVER.FWD.Forwarded` is not a failure: Exchange logs it for the group or the forwarding mailbox after the mail went on to the new addresses (seen in the lab). Any other DROP stays Failed.
- An empty group (expanded, no members) counts as Delivered with 0 recipients: nothing is left to wait for, and it does not change the rate over recipients.
- POISONMESSAGE counts as Failed until a later delivery of the same message, for example after the poison queue was released.
- A reached result limit is a visible note, not an error: the CLI exit code stays 0. A server that did not answer is an error: exit code 1.
- After a refresh the selection stays on the same queue. When that queue is gone, or a failed read emptied the grid before, nothing is selected, so the next action cannot hit another queue. The first load right after Connect, behind another tab, still marks the first row: the grid does it itself when it is shown.
- The server field and `-Server` for a remote connection take only a host name, FQDN or IPv4 address, because the value goes into `http://<server>/PowerShell/`.
- Protocol logging toggle: Disable when any connector of the selected type logs, otherwise Enable for all of them. Send connectors are changed for the whole organization and the prompt says so.

## 2026-12-21, v0.7.8 (T-32)

- Owner decision A: a message with some recipients delivered and some failed is Partial; the delivery rate is over recipients; the 95% alert uses it.
- A message with a recipient that has no outcome yet stays Pending, even when other recipients already failed or got it: Partial and Failed describe finished messages only (agreed with the plan).
- Statistics By Recipient and By Domain are unchanged: they already work per recipient.

## 2026-12-21, v0.7.7 (T-31)

- DROP counts as not delivered (Failed) for the recipients it names, or for every recipient still pending when it names none. Exchange logs DROP for messages removed without an NDR (spam, completed moderation requests); for the sender such mail did not arrive.
- PROCESS counts as delivered: Exchange logs it when a message was processed successfully and no DELIVER follows (for example system and moderation messages).
- EXPAND and RESOLVE use RelatedRecipientAddress (group, address as sent); Trace-ExchangeMessage now keeps that field. Older data without it leaves the group or alias Pending.
- Events with neither MessageId nor InternalMessageId are each a separate message.
- CLI exit code: 0 also when a search finds nothing (not an error), 1 for any error, including one failed report section.
- Message with several recipients and some failures: the rule stays "any failed recipient = Failed" until the owner chooses (question in T-31). Superseded in v0.7.8.
