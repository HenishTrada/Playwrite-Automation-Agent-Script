const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const testcases = [
  { Testcase_ID: 'TC-001', Scenario: 'Valid login with correct email and password', Test_Data: 'email: user@example.com; password: CorrectP@ss123', Expected_Result: 'User is logged in and redirected to dashboard', Severity: 'Critical', Priority: 'High' },
  { Testcase_ID: 'TC-002', Scenario: 'Login with incorrect password', Test_Data: 'email: user@example.com; password: WrongPass', Expected_Result: 'Login fails with error "Invalid credentials"', Severity: 'High', Priority: 'High' },
  { Testcase_ID: 'TC-003', Scenario: 'Login with non-existent user', Test_Data: 'email: noone@example.com; password: AnyPass', Expected_Result: 'Login fails with error "User not found" or generic invalid credentials', Severity: 'High', Priority: 'High' },
  { Testcase_ID: 'TC-004', Scenario: 'Empty email field', Test_Data: 'email: ""; password: CorrectP@ss123', Expected_Result: 'Validation error shown: "Email is required"', Severity: 'Medium', Priority: 'Medium' },
  { Testcase_ID: 'TC-005', Scenario: 'Empty password field', Test_Data: 'email: user@example.com; password: ""', Expected_Result: 'Validation error shown: "Password is required"', Severity: 'Medium', Priority: 'Medium' },
  { Testcase_ID: 'TC-006', Scenario: 'Invalid email format', Test_Data: 'email: useratexample.com; password: AnyPass', Expected_Result: 'Validation error shown: "Enter a valid email"', Severity: 'Medium', Priority: 'Medium' },
  { Testcase_ID: 'TC-007', Scenario: 'SQL injection attempt in email field', Test_Data: "email: ' OR 1=1 --@example.com; password: any", Expected_Result: 'Input is treated as string; authentication not bypassed; safe error or invalid credentials', Severity: 'Critical', Priority: 'High' },
  { Testcase_ID: 'TC-008', Scenario: 'Cross-site scripting attempt in email field', Test_Data: 'email: <script>alert(1)</script>@example.com; password: any', Expected_Result: 'Inputs are sanitized/escaped; no script execution', Severity: 'Critical', Priority: 'High' },
  { Testcase_ID: 'TC-009', Scenario: 'Very long input values', Test_Data: 'email: <512-char string>@example.com; password: <512-char string>', Expected_Result: 'Fields either truncate or show validation error; no crash or slowdown', Severity: 'Medium', Priority: 'Low' },
  { Testcase_ID: 'TC-010', Scenario: 'Leading/trailing whitespace in credentials', Test_Data: 'email: " user@example.com "; password: " CorrectP@ss123 "', Expected_Result: 'Whitespace is trimmed and login succeeds (if credentials valid)', Severity: 'Low', Priority: 'Low' },
  { Testcase_ID: 'TC-011', Scenario: 'Case sensitivity check for email and password', Test_Data: 'email: User@Example.com; password: correctp@ss123', Expected_Result: 'Email may be case-insensitive; password is case-sensitive; authentication behaves per spec', Severity: 'Medium', Priority: 'Medium' },
  { Testcase_ID: 'TC-012', Scenario: 'Account lockout after multiple failed attempts', Test_Data: '5 consecutive failed logins with wrong password', Expected_Result: 'Account is temporarily locked and user is notified', Severity: 'High', Priority: 'High' },
  { Testcase_ID: 'TC-013', Scenario: 'Remember me functionality', Test_Data: 'Check remember me and login', Expected_Result: 'Session persists across browser restarts per spec', Severity: 'Low', Priority: 'Low' },
  { Testcase_ID: 'TC-014', Scenario: 'Password with special characters and unicode', Test_Data: 'email: user@example.com; password: Pässwørd!@#$', Expected_Result: 'Login succeeds if password correct; special chars handled', Severity: 'Medium', Priority: 'Medium' },
  { Testcase_ID: 'TC-015', Scenario: 'Login while user account is inactive/disabled', Test_Data: 'email: inactive@example.com; password: AnyPass', Expected_Result: 'Login blocked with message "Account inactive" or contact support', Severity: 'High', Priority: 'Medium' }
];

const wb = XLSX.utils.book_new();
const ws = XLSX.utils.json_to_sheet(testcases, {header: ['Testcase_ID','Scenario','Test_Data','Expected_Result','Severity','Priority']});
XLSX.utils.book_append_sheet(wb, ws, 'Login Testcases');

const outDir = path.resolve(__dirname, '..', 'tests');
if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });
const outPath = path.join(outDir, 'login-testcases.xlsx');
XLSX.writeFile(wb, outPath);

console.log('Wrote', outPath);
