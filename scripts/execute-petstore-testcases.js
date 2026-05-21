const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const BASE_URL = 'https://petstore.swagger.io/v2';
const workbookPath = path.resolve(__dirname, '../tests/petstore-api-testcases.xlsx');
const reportDir = path.resolve(__dirname, '../reports');
const reportJsonPath = path.join(reportDir, 'petstore-api-test-report.json');
const reportHtmlPath = path.join(reportDir, 'petstore-api-test-report.html');

function parseHeaders(headerText) {
  const headers = {};
  if (!headerText || !headerText.trim()) return headers;
  headerText.split(';').forEach((part) => {
    const [rawName, ...rawValue] = part.split(':');
    if (!rawName || rawValue.length === 0) return;
    const name = rawName.trim();
    let value = rawValue.join(':').trim();
    value = value
      .replace(/<valid_oauth_token>/gi, 'valid-oauth-token')
      .replace(/<expired_token>/gi, 'expired-token')
      .replace(/<valid_token>/gi, 'valid-token')
      .replace(/<admin_token>/gi, 'admin-token');
    headers[name] = value;
  });
  return headers;
}

function normalizeEndpoint(endpoint) {
  const text = endpoint.trim();
  const match = text.match(/^(GET|POST|PUT|DELETE|PATCH)\s+(.+)$/i);
  return match ? match[2].trim() : text;
}

function buildUrl(endpoint, requestData) {
  let url = normalizeEndpoint(endpoint);
  const pathParams = {};

  if (requestData && requestData.includes('=')) {
    requestData.split('&').forEach((part) => {
      const [key, value] = part.split('=');
      if (key) pathParams[key.trim()] = value === undefined ? '' : decodeURIComponent(value.trim());
    });
  }

  const placeholderMatches = [...url.matchAll(/\{([^}]+)\}/g)];
  placeholderMatches.forEach((match) => {
    const key = match[1];
    if (pathParams[key] !== undefined) {
      url = url.replace(match[0], encodeURIComponent(pathParams[key]));
      delete pathParams[key];
    }
  });

  let query = '';
  const hasQuery = url.includes('?');
  if (Object.keys(pathParams).length > 0) {
    query = Object.entries(pathParams)
      .map(([key, value]) => `${encodeURIComponent(key)}=${encodeURIComponent(value)}`)
      .join('&');
  }

  if (query) {
    url += hasQuery ? `&${query}` : `?${query}`;
  }

  if (!url.startsWith('http')) {
    url = `${BASE_URL}${url.startsWith('/') ? '' : '/'}${url}`;
  }

  return url;
}

function normalizeRequestData(rawData) {
  if (!rawData || !rawData.trim()) return '';
  if (rawData.includes('<1000-char string>')) {
    return rawData.replace(/<1000-char string>/g, 'A'.repeat(1000));
  }
  return rawData.trim();
}

function shouldSendBody(method, endpoint, requestData) {
  if (!requestData) return false;
  const jsonLike = requestData.startsWith('{') || requestData.startsWith('[');
  return method === 'POST' || method === 'PUT' || jsonLike;
}

function evaluateResponse(expected, status, bodyText) {
  if (!expected || !expected.trim()) {
    return { match: true, note: 'No expected response content specified.' };
  }

  const normalized = expected.toLowerCase();
  const bodyLower = bodyText ? bodyText.toLowerCase() : '';

  if (normalized.includes('error') || normalized.includes('invalid') || normalized.includes('not found') || normalized.includes('unauthorized')) {
    if (status >= 400) {
      return { match: true, note: 'Expected error condition matches HTTP error status.' };
    }
    return { match: false, note: 'Expected failure but response status indicates success.' };
  }

  if (normalized.includes('success') || normalized.includes('created') || normalized.includes('updated') || normalized.includes('deleted') || normalized.includes('array of') || normalized.includes('pet object') || normalized.includes('order object') || normalized.includes('user object') || normalized.includes('object with')) {
    if (status >= 200 && status < 300) {
      return { match: true, note: 'Expected success/object result and response status indicates success.' };
    }
    return { match: false, note: 'Expected success but response status indicates failure.' };
  }

  if (bodyLower.includes(normalized)) {
    return { match: true, note: 'Expected response text appears in actual response.' };
  }

  return { match: false, note: 'Unable to verify expected response from descriptive text.' };
}

function renderHtmlReport(summary, results) {
  const rows = results
    .map((result) => {
      const statusClass = result.passed ? 'passed' : 'failed';
      return `<tr class="${statusClass}"><td>${result.Testcase_ID}</td><td>${result.Scenario}</td><td>${result.HTTP_Method}</td><td>${result.Endpoint}</td><td>${result.Expected_Status_Code}</td><td>${result.actualStatus}</td><td>${result.passed ? 'PASS' : 'FAIL'}</td><td>${result.reason}</td><td><pre>${result.shortBody}</pre></td></tr>`;
    })
    .join('\n');

  return `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Petstore API Test Execution Report</title>
<style>
body{font-family:Arial, sans-serif;padding:24px;background:#f4f6f8;color:#111}
table{width:100%;border-collapse:collapse;margin-top:16px}
th,td{border:1px solid #d1d5db;padding:8px;text-align:left;vertical-align:top}
th{background:#111;color:#fff}
tr.passed{background:#ecfdf5}
tr.failed{background:#fef2f2}
pre{white-space:pre-wrap;word-wrap:break-word;margin:0;font-size:12px}
.summary{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:16px;margin-top:16px}
.card{padding:16px;background:#fff;border:1px solid #d1d5db;border-radius:8px}
</style>
</head>
<body>
<h1>Petstore API Test Execution Report</h1>
<p>Base URL: ${BASE_URL}</p>
<div class="summary">
<div class="card"><strong>Total Testcases</strong><div>${summary.total}</div></div>
<div class="card"><strong>Passed</strong><div>${summary.passed}</div></div>
<div class="card"><strong>Failed</strong><div>${summary.failed}</div></div>
<div class="card"><strong>Execution Time</strong><div>${summary.elapsed}s</div></div>
<div class="card"><strong>Pass Rate</strong><div>${summary.passRate}%</div></div>
<div class="card"><strong>Report Generated</strong><div>${new Date().toISOString()}</div></div>
</div>
<table>
<thead>
<tr><th>Testcase_ID</th><th>Scenario</th><th>Method</th><th>Endpoint</th><th>Expected</th><th>Actual</th><th>Status</th><th>Reason</th><th>Response Snippet</th></tr>
</thead>
<tbody>
${rows}
</tbody>
</table>
</body>
</html>`;
}

(async () => {
  if (!fs.existsSync(reportDir)) {
    fs.mkdirSync(reportDir, { recursive: true });
  }

  const workbook = XLSX.readFile(workbookPath);
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });

  const results = [];
  let passed = 0;
  let failed = 0;
  let skipped = 0;
  const startTime = Date.now();

  for (const row of rows) {
    const id = row.Testcase_ID || row['Testcase_ID'] || row['Testcase ID'];
    if (!id) continue;
    const originalEndpoint = (row.Endpoint || '').trim();
    const endpoint = normalizeEndpoint(originalEndpoint);
    const scenario = (row.Scenario || '').trim();
    let method = (row.HTTP_Method || '').trim().toUpperCase();
    const endpointMethodMatch = originalEndpoint.match(/^(GET|POST|PUT|DELETE|PATCH)\s+/i);
    if (!method && endpointMethodMatch) {
      method = endpointMethodMatch[1].toUpperCase();
    }
    const rawRequestData = normalizeRequestData(row.Request_Data || '');
    const rawHeaders = row.Headers_Auth || '';
    const expectedStatus = parseInt(row.Expected_Status_Code, 10) || 0;
    const expectedResponse = String(row.Expected_Response || '').trim();

    const url = buildUrl(endpoint, rawRequestData);
    const headers = parseHeaders(rawHeaders);
    let body = undefined;
    if (shouldSendBody(method, endpoint, rawRequestData)) {
      body = rawRequestData;
      if (body && !headers['Content-Type'] && body.trim().startsWith('{')) {
        headers['Content-Type'] = 'application/json';
      }
    }

    let actualStatus = 0;
    let responseText = '';
    let passedTest = false;
    let reason = '';

    try {
      const response = await fetch(url, {
        method,
        headers,
        body,
      });
      actualStatus = response.status;
      responseText = await response.text();

      const statusMatch = expectedStatus === actualStatus;
      const responseEval = evaluateResponse(expectedResponse, actualStatus, responseText);
      const contentMatch = responseEval.match;

      if (statusMatch) {
        if (expectedResponse) {
          passedTest = contentMatch;
          reason = contentMatch ? responseEval.note : `Status matched but response check failed: ${responseEval.note}`;
        } else {
          passedTest = true;
          reason = 'Status matched and no response text was asserted.';
        }
      } else {
        passedTest = false;
        reason = `Expected status ${expectedStatus} but got ${actualStatus}. ${responseEval.note}`;
      }
    } catch (error) {
      responseText = String(error.message || error);
      actualStatus = 0;
      passedTest = false;
      reason = `Request failed: ${error.message || error}`;
    }

    if (passedTest) {
      passed += 1;
    } else {
      failed += 1;
    }

    const shortBody = responseText.length > 300 ? `${responseText.slice(0, 300)}...` : responseText;
    results.push({
      Testcase_ID: id,
      Scenario: scenario,
      Endpoint: endpoint,
      HTTP_Method: method,
      Expected_Status_Code: expectedStatus,
      actualStatus,
      passed: passedTest,
      reason,
      shortBody,
      headers,
      requestData: rawRequestData,
      fullResponse: responseText,
    });
  }

  const elapsed = Math.round((Date.now() - startTime) / 1000);
  const total = results.length;
  const passRate = total ? Math.round((passed / total) * 100) : 0;
  const summary = { total, passed, failed, skipped, elapsed, passRate };

  fs.writeFileSync(reportJsonPath, JSON.stringify({ summary, results }, null, 2), 'utf8');
  fs.writeFileSync(reportHtmlPath, renderHtmlReport(summary, results), 'utf8');

  console.log('Petstore API testcase execution completed.');
  console.log(`Total: ${total}, Passed: ${passed}, Failed: ${failed}, Skipped: ${skipped}`);
  console.log(`Report JSON: ${reportJsonPath}`);
  console.log(`Report HTML: ${reportHtmlPath}`);
  process.exit(failed > 0 ? 1 : 0);
})();
