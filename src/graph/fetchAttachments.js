// src/graph/fetchAttachments.js

async function fetchAttachmentMetas({ client, messageId }) {
  return client
    .api(`/me/messages/${messageId}/attachments`)
    .select("id,name,contentType,size")
    .get();
}

async function fetchFileAttachmentContent({ client, messageId, attachmentId }) {
  // Do NOT $select contentBytes (fails because base type is microsoft.graph.attachment)
  return client
    .api(`/me/messages/${messageId}/attachments/${attachmentId}`)
    .get();
}

module.exports = { fetchAttachmentMetas, fetchFileAttachmentContent };
