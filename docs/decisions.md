# Decisions

Small reversible decisions made during development. Owner decisions are marked.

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
