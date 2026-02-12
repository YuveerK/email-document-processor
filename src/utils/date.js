function safeYear(receivedDateTime) {
  const d = new Date(receivedDateTime);
  if (Number.isNaN(d.getTime())) return null;
  return d.getFullYear();
}

function safeDatePrefix(receivedDateTime) {
  const d = new Date(receivedDateTime);
  if (Number.isNaN(d.getTime())) return "unknown-date";
  return d.toISOString().split("T")[0];
}

module.exports = { safeYear, safeDatePrefix };
