import {
  formatDeviceCodeEndpointError,
  formatDeviceCodeLoginPrompt,
  getDeviceCodeEndpointDiagnostic,
} from "../dist/auth.js";

function assert(condition, message) {
  if (!condition) throw new Error(message);
}

function assertIncludes(actual, expected, message) {
  if (!String(actual).includes(expected)) {
    throw new Error(`${message}: expected ${JSON.stringify(actual)} to include ${JSON.stringify(expected)}`);
  }
}

function jsonResponse(body, status = 200, statusText = "OK") {
  return new Response(JSON.stringify(body), {
    headers: { "Content-Type": "application/json" },
    status,
    statusText,
  });
}

{
  const diagnostic = formatDeviceCodeEndpointError(400, {
    error: "unauthorized_client",
    error_codes: [7000112],
    error_description:
      "AADSTS7000112: Application '00000000-0000-0000-0000-000000000000'(mcp-outlook) is disabled. " +
      "Trace ID: trace Correlation ID: correlation Timestamp: 2026-06-02 16:16:27Z",
  });
  assertIncludes(diagnostic, "unauthorized_client", "diagnostic error");
  assertIncludes(diagnostic, "AADSTS7000112", "diagnostic AADSTS code");
  assertIncludes(diagnostic, "is disabled", "diagnostic disabled app reason");
  assertIncludes(diagnostic, "AZURE_CLIENT_ID", "diagnostic setup advice");
  assert(!diagnostic.includes("00000000-0000-0000-0000-000000000000"), "diagnostic should redact GUIDs");
  assert(!diagnostic.includes("Trace ID"), "diagnostic should omit trace metadata");
}

{
  const prompt = formatDeviceCodeLoginPrompt({
    message: "Use the full Microsoft message",
    userCode: "ABCD-EFGH",
    verificationUri: "https://microsoft.com/devicelogin",
  });
  assert(prompt === "Use the full Microsoft message", "device-code prompt should prefer Microsoft message");
}

{
  const prompt = formatDeviceCodeLoginPrompt({
    userCode: "ABCD-EFGH",
    verificationUri: "https://microsoft.com/devicelogin",
  });
  assertIncludes(prompt, "https://microsoft.com/devicelogin", "fallback prompt verification URI");
  assertIncludes(prompt, "ABCD-EFGH", "fallback prompt user code");
}

{
  const prompt = formatDeviceCodeLoginPrompt({});
  assert(prompt === null, "empty device-code response should not print undefined");
}

{
  const calls = [];
  const fetchMock = async (url, options = {}) => {
    calls.push({ options, url: String(url) });
    return jsonResponse({
      error: "unauthorized_client",
      error_codes: [7000112],
      error_description: "AADSTS7000112: Application 'client'(mcp-outlook) is disabled. Trace ID: trace",
    }, 400, "Bad Request");
  };

  const diagnostic = await getDeviceCodeEndpointDiagnostic("client-id", "common", fetchMock);
  assertIncludes(diagnostic, "unauthorized_client", "endpoint diagnostic error");
  assertIncludes(diagnostic, "is disabled", "endpoint diagnostic reason");
  assertIncludes(calls[0].url, "/common/oauth2/v2.0/devicecode", "endpoint diagnostic URL");
  assertIncludes(calls[0].options.body.toString(), "scope=", "endpoint diagnostic scope");
}

{
  const diagnostic = await getDeviceCodeEndpointDiagnostic(
    "client-id",
    "common",
    async () => jsonResponse({
      device_code: "device",
      expires_in: 900,
      interval: 5,
      message: "message",
      user_code: "code",
      verification_uri: "https://microsoft.com/devicelogin",
    })
  );
  assert(diagnostic === null, "successful endpoint check should not report a diagnostic");
}

console.log("Auth tests passed");
