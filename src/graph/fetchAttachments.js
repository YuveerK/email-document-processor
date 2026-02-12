async function fetchAttachmentMetas({ client, messageId }) {
  // Keep payload small: no contentBytes here
  return client
    .api(`/me/messages/${messageId}/attachments`)
    .select("id,name,@odata.type,contentType,size")
    .get();
}

async function fetchFileAttachmentContent({ client, messageId, attachmentId }) {
  // Fetch contentBytes only when we need it
  return client
    .api(`/me/messages/${messageId}/attachments/${attachmentId}`)
    .select("id,name,@odata.type,contentBytes")
    .get();
}

module.exports = { fetchAttachmentMetas, fetchFileAttachmentContent };
