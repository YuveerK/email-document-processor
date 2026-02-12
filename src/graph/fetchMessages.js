async function fetchAllMessagesFromSender({
  client,
  senderEmail,
  pageSize,
  log,
}) {
  const messages = [];
  let page = 1;

  // NOTE: orderby makes paging stable and predictable
  let request = client
    .api("/me/messages")
    .filter(`from/emailAddress/address eq '${senderEmail}'`)
    .select("id,subject,receivedDateTime,hasAttachments")
    .orderby("receivedDateTime desc")
    .top(pageSize);

  while (true) {
    log("INFO", `GRAPH    │ requesting messages page ${page}...`);
    const res = await request.get();

    const count = res?.value?.length || 0;
    log("INFO", `GRAPH    │ page ${page} returned ${count} messages`);
    if (count > 0) messages.push(...res.value);

    const nextLink = res["@odata.nextLink"];
    if (!nextLink) {
      log(
        "INFO",
        "GRAPH    │ no @odata.nextLink — message pagination finished",
      );
      break;
    }

    request = client.api(nextLink);
    page++;
  }

  log("INFO", `GRAPH    │ total messages fetched: ${messages.length}`);
  return messages;
}

module.exports = { fetchAllMessagesFromSender };
