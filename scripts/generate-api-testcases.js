const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

// Comprehensive test cases for Petstore API
const testcases = [
  // ======================== PET ENDPOINTS ========================
  // POST /pet - Add a new pet
  { Testcase_ID: 'TC-P-001', Endpoint: 'POST /pet', Scenario: 'Add new pet with all required fields', Preconditions: 'API is accessible; OAuth token with write:pets scope', HTTP_Method: 'POST', Request_Data: '{"id": 1, "name": "Buddy", "photoUrls": ["http://example.com/photo.jpg"], "status": "available"}', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>; Content-Type: application/json', Expected_Status_Code: 200, Expected_Response: 'Pet object with assigned ID and all fields', Database_Validation: 'Pet record inserted in database', Priority: 'High', Severity: 'Critical', Test_Type: 'Functional', Coverage_Notes: 'Positive test; validates pet creation with required fields' },
  
  { Testcase_ID: 'TC-P-002', Endpoint: 'POST /pet', Scenario: 'Add pet with missing required field (name)', Preconditions: 'API is accessible; OAuth token with write:pets scope', HTTP_Method: 'POST', Request_Data: '{"id": 2, "photoUrls": ["http://example.com/photo.jpg"], "status": "available"}', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>; Content-Type: application/json', Expected_Status_Code: 405, Expected_Response: 'Error: Invalid input or 405 Method Not Allowed', Database_Validation: 'No pet record created', Priority: 'High', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Validation test; missing required field should fail' },

  { Testcase_ID: 'TC-P-003', Endpoint: 'POST /pet', Scenario: 'Add pet with invalid data type for status', Preconditions: 'API is accessible; OAuth token with write:pets scope', HTTP_Method: 'POST', Request_Data: '{"id": 3, "name": "Max", "photoUrls": ["url"], "status": "invalid_status"}', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>; Content-Type: application/json', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid status value', Database_Validation: 'No pet record created', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Enum validation; status must be available/pending/sold' },

  { Testcase_ID: 'TC-P-004', Endpoint: 'POST /pet', Scenario: 'Add pet with malformed JSON', Preconditions: 'API is accessible; OAuth token with write:pets scope', HTTP_Method: 'POST', Request_Data: '{"id": 4, "name": "Buddy" invalid json}', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>; Content-Type: application/json', Expected_Status_Code: 400, Expected_Response: 'Error: Bad Request or JSON parse error', Database_Validation: 'No pet record created', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Input validation; malformed JSON must be rejected' },

  { Testcase_ID: 'TC-P-005', Endpoint: 'POST /pet', Scenario: 'Add pet without authentication token', Preconditions: 'API is accessible', HTTP_Method: 'POST', Request_Data: '{"id": 5, "name": "Charlie", "photoUrls": ["url"], "status": "available"}', Headers_Auth: 'Content-Type: application/json', Expected_Status_Code: 401, Expected_Response: 'Error: Unauthorized', Database_Validation: 'No pet record created', Priority: 'High', Severity: 'Critical', Test_Type: 'Security', Coverage_Notes: 'Authorization test; missing credential should fail' },

  { Testcase_ID: 'TC-P-006', Endpoint: 'POST /pet', Scenario: 'Add pet with expired OAuth token', Preconditions: 'API is accessible; expired OAuth token', HTTP_Method: 'POST', Request_Data: '{"id": 6, "name": "Luna", "photoUrls": ["url"], "status": "available"}', Headers_Auth: 'Authorization: Bearer <expired_token>; Content-Type: application/json', Expected_Status_Code: 401, Expected_Response: 'Error: Invalid or expired token', Database_Validation: 'No pet record created', Priority: 'High', Severity: 'Critical', Test_Type: 'Security', Coverage_Notes: 'Token expiry validation' },

  { Testcase_ID: 'TC-P-007', Endpoint: 'POST /pet', Scenario: 'Add pet with SQL injection attempt in name field', Preconditions: 'API is accessible; OAuth token with write:pets scope', HTTP_Method: 'POST', Request_Data: '{"id": 7, "name": "\' OR 1=1 --", "photoUrls": ["url"], "status": "available"}', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>; Content-Type: application/json', Expected_Status_Code: 400, Expected_Response: 'Input treated as string; no injection vulnerability', Database_Validation: 'String stored safely or validation error', Priority: 'High', Severity: 'Critical', Test_Type: 'Security', Coverage_Notes: 'SQL injection prevention' },

  { Testcase_ID: 'TC-P-008', Endpoint: 'POST /pet', Scenario: 'Add pet with extremely long name (boundary)', Preconditions: 'API is accessible; OAuth token with write:pets scope', HTTP_Method: 'POST', Request_Data: '{"id": 8, "name": "<1000-char string>", "photoUrls": ["url"], "status": "available"}', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>; Content-Type: application/json', Expected_Status_Code: 400, Expected_Response: 'Validation error: Name exceeds maximum length', Database_Validation: 'No pet record created or field truncated', Priority: 'Low', Severity: 'Medium', Test_Type: 'Boundary', Coverage_Notes: 'Field length validation' },

  // GET /pet/findByStatus
  { Testcase_ID: 'TC-P-009', Endpoint: 'GET /pet/findByStatus', Scenario: 'Find pets by valid status (available)', Preconditions: 'API is accessible; OAuth token with read:pets scope; pets with "available" status exist', HTTP_Method: 'GET', Request_Data: 'status=available', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>', Expected_Status_Code: 200, Expected_Response: 'Array of pet objects with status=available', Database_Validation: 'Pets retrieved match query criteria', Priority: 'High', Severity: 'High', Test_Type: 'Functional', Coverage_Notes: 'Positive test; filtering by status' },

  { Testcase_ID: 'TC-P-010', Endpoint: 'GET /pet/findByStatus', Scenario: 'Find pets by multiple statuses (comma-separated)', Preconditions: 'API is accessible; OAuth token with read:pets scope', HTTP_Method: 'GET', Request_Data: 'status=available,pending,sold', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>', Expected_Status_Code: 200, Expected_Response: 'Array of pets matching any of the provided statuses', Database_Validation: 'Query results include pets with all specified statuses', Priority: 'Medium', Severity: 'High', Test_Type: 'Functional', Coverage_Notes: 'Pagination/filtering with multiple values' },

  { Testcase_ID: 'TC-P-011', Endpoint: 'GET /pet/findByStatus', Scenario: 'Find pets with invalid status value', Preconditions: 'API is accessible; OAuth token with read:pets scope', HTTP_Method: 'GET', Request_Data: 'status=invalid_status', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid status value', Database_Validation: 'No results or error response', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Enum validation for query parameters' },

  { Testcase_ID: 'TC-P-012', Endpoint: 'GET /pet/findByStatus', Scenario: 'Find pets without required status parameter', Preconditions: 'API is accessible; OAuth token with read:pets scope', HTTP_Method: 'GET', Request_Data: '', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>', Expected_Status_Code: 400, Expected_Response: 'Error: Missing required parameter', Database_Validation: 'No results', Priority: 'High', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Required parameter validation' },

  { Testcase_ID: 'TC-P-013', Endpoint: 'GET /pet/findByStatus', Scenario: 'Find pets without authorization header', Preconditions: 'API is accessible', HTTP_Method: 'GET', Request_Data: 'status=available', Headers_Auth: '', Expected_Status_Code: 401, Expected_Response: 'Error: Unauthorized', Database_Validation: 'No data returned', Priority: 'High', Severity: 'Critical', Test_Type: 'Security', Coverage_Notes: 'Authorization check' },

  // GET /pet/{petId}
  { Testcase_ID: 'TC-P-014', Endpoint: 'GET /pet/{petId}', Scenario: 'Get pet by valid ID', Preconditions: 'API is accessible; API key in header; pet with ID exists', HTTP_Method: 'GET', Request_Data: 'petId=1', Headers_Auth: 'api_key: special-key', Expected_Status_Code: 200, Expected_Response: 'Complete pet object with all fields', Database_Validation: 'Pet data matches database record', Priority: 'High', Severity: 'High', Test_Type: 'Functional', Coverage_Notes: 'Positive test; retrieve by ID' },

  { Testcase_ID: 'TC-P-015', Endpoint: 'GET /pet/{petId}', Scenario: 'Get pet with non-existent ID', Preconditions: 'API is accessible; API key in header', HTTP_Method: 'GET', Request_Data: 'petId=9999999', Headers_Auth: 'api_key: special-key', Expected_Status_Code: 404, Expected_Response: 'Error: Pet not found', Database_Validation: 'No pet record with ID', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Non-existent resource handling' },

  { Testcase_ID: 'TC-P-016', Endpoint: 'GET /pet/{petId}', Scenario: 'Get pet with invalid ID format (non-integer)', Preconditions: 'API is accessible; API key in header', HTTP_Method: 'GET', Request_Data: 'petId=abc123', Headers_Auth: 'api_key: special-key', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid ID supplied', Database_Validation: 'No pet record retrieved', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Data type validation for path parameters' },

  { Testcase_ID: 'TC-P-017', Endpoint: 'GET /pet/{petId}', Scenario: 'Get pet with negative ID', Preconditions: 'API is accessible; API key in header', HTTP_Method: 'GET', Request_Data: 'petId=-1', Headers_Auth: 'api_key: special-key', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid ID supplied', Database_Validation: 'No pet with negative ID', Priority: 'Low', Severity: 'Medium', Test_Type: 'Boundary', Coverage_Notes: 'Boundary value validation' },

  // PUT /pet - Update pet
  { Testcase_ID: 'TC-P-018', Endpoint: 'PUT /pet', Scenario: 'Update pet with valid data', Preconditions: 'API is accessible; OAuth token with write:pets scope; pet exists', HTTP_Method: 'PUT', Request_Data: '{"id": 1, "name": "Updated Buddy", "status": "sold"}', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>; Content-Type: application/json', Expected_Status_Code: 200, Expected_Response: 'Updated pet object', Database_Validation: 'Pet record updated in database', Priority: 'High', Severity: 'High', Test_Type: 'Functional', Coverage_Notes: 'Positive update test' },

  { Testcase_ID: 'TC-P-019', Endpoint: 'PUT /pet', Scenario: 'Update pet that does not exist', Preconditions: 'API is accessible; OAuth token with write:pets scope', HTTP_Method: 'PUT', Request_Data: '{"id": 9999999, "name": "Ghost", "status": "available"}', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>; Content-Type: application/json', Expected_Status_Code: 404, Expected_Response: 'Error: Pet not found', Database_Validation: 'No update performed', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Non-existent resource update' },

  { Testcase_ID: 'TC-P-020', Endpoint: 'PUT /pet', Scenario: 'Update pet with invalid status', Preconditions: 'API is accessible; OAuth token with write:pets scope', HTTP_Method: 'PUT', Request_Data: '{"id": 1, "name": "Buddy", "status": "unknown"}', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>; Content-Type: application/json', Expected_Status_Code: 400, Expected_Response: 'Validation exception', Database_Validation: 'No update performed', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Enum validation in update' },

  // DELETE /pet/{petId}
  { Testcase_ID: 'TC-P-021', Endpoint: 'DELETE /pet/{petId}', Scenario: 'Delete existing pet', Preconditions: 'API is accessible; OAuth token with write:pets scope; pet exists', HTTP_Method: 'DELETE', Request_Data: 'petId=1', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>', Expected_Status_Code: 200, Expected_Response: 'Success or empty response', Database_Validation: 'Pet record deleted from database', Priority: 'High', Severity: 'High', Test_Type: 'Functional', Coverage_Notes: 'Positive delete test' },

  { Testcase_ID: 'TC-P-022', Endpoint: 'DELETE /pet/{petId}', Scenario: 'Delete non-existent pet', Preconditions: 'API is accessible; OAuth token with write:pets scope', HTTP_Method: 'DELETE', Request_Data: 'petId=9999999', Headers_Auth: 'Authorization: Bearer <valid_oauth_token>', Expected_Status_Code: 404, Expected_Response: 'Error: Pet not found', Database_Validation: 'No deletion performed', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Delete non-existent resource' },

  { Testcase_ID: 'TC-P-023', Endpoint: 'DELETE /pet/{petId}', Scenario: 'Delete pet without authorization', Preconditions: 'API is accessible; pet exists', HTTP_Method: 'DELETE', Request_Data: 'petId=1', Headers_Auth: '', Expected_Status_Code: 401, Expected_Response: 'Error: Unauthorized', Database_Validation: 'No deletion performed', Priority: 'High', Severity: 'Critical', Test_Type: 'Security', Coverage_Notes: 'Authorization check for destructive operation' },

  // ======================== STORE ENDPOINTS ========================
  // GET /store/inventory
  { Testcase_ID: 'TC-S-001', Endpoint: 'GET /store/inventory', Scenario: 'Get inventory with valid API key', Preconditions: 'API is accessible; API key in header', HTTP_Method: 'GET', Request_Data: '', Headers_Auth: 'api_key: special-key', Expected_Status_Code: 200, Expected_Response: 'Object with status as keys and quantities as values', Database_Validation: 'Inventory counts match database', Priority: 'High', Severity: 'High', Test_Type: 'Functional', Coverage_Notes: 'Get inventory levels' },

  { Testcase_ID: 'TC-S-002', Endpoint: 'GET /store/inventory', Scenario: 'Get inventory without API key', Preconditions: 'API is accessible', HTTP_Method: 'GET', Request_Data: '', Headers_Auth: '', Expected_Status_Code: 401, Expected_Response: 'Error: Unauthorized', Database_Validation: 'No data returned', Priority: 'High', Severity: 'Critical', Test_Type: 'Security', Coverage_Notes: 'API key validation' },

  // POST /store/order
  { Testcase_ID: 'TC-S-003', Endpoint: 'POST /store/order', Scenario: 'Place order with valid data', Preconditions: 'API is accessible; valid pet ID exists', HTTP_Method: 'POST', Request_Data: '{"id": 1, "petId": 1, "quantity": 2, "shipDate": "2026-05-21T10:00:00Z", "status": "placed", "complete": false}', Headers_Auth: 'Content-Type: application/json', Expected_Status_Code: 200, Expected_Response: 'Order object with order ID', Database_Validation: 'Order record created in database', Priority: 'High', Severity: 'Critical', Test_Type: 'Functional', Coverage_Notes: 'Create order' },

  { Testcase_ID: 'TC-S-004', Endpoint: 'POST /store/order', Scenario: 'Place order with quantity=0', Preconditions: 'API is accessible; valid pet ID exists', HTTP_Method: 'POST', Request_Data: '{"id": 2, "petId": 1, "quantity": 0, "status": "placed", "complete": false}', Headers_Auth: 'Content-Type: application/json', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid Order; quantity must be > 0', Database_Validation: 'No order created', Priority: 'Medium', Severity: 'High', Test_Type: 'Boundary', Coverage_Notes: 'Quantity boundary validation' },

  { Testcase_ID: 'TC-S-005', Endpoint: 'POST /store/order', Scenario: 'Place order with negative quantity', Preconditions: 'API is accessible; valid pet ID exists', HTTP_Method: 'POST', Request_Data: '{"id": 3, "petId": 1, "quantity": -5, "status": "placed", "complete": false}', Headers_Auth: 'Content-Type: application/json', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid Order', Database_Validation: 'No order created', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Negative quantity rejection' },

  { Testcase_ID: 'TC-S-006', Endpoint: 'POST /store/order', Scenario: 'Place order with invalid status', Preconditions: 'API is accessible; valid pet ID exists', HTTP_Method: 'POST', Request_Data: '{"id": 4, "petId": 1, "quantity": 1, "status": "invalid_status", "complete": false}', Headers_Auth: 'Content-Type: application/json', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid Order status', Database_Validation: 'No order created', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Enum validation for order status' },

  { Testcase_ID: 'TC-S-007', Endpoint: 'POST /store/order', Scenario: 'Place order with non-existent pet ID', Preconditions: 'API is accessible', HTTP_Method: 'POST', Request_Data: '{"id": 5, "petId": 9999999, "quantity": 1, "status": "placed", "complete": false}', Headers_Auth: 'Content-Type: application/json', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid pet ID', Database_Validation: 'No order created', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Referential integrity check' },

  // GET /store/order/{orderId}
  { Testcase_ID: 'TC-S-008', Endpoint: 'GET /store/order/{orderId}', Scenario: 'Get order with valid ID', Preconditions: 'API is accessible; order exists', HTTP_Method: 'GET', Request_Data: 'orderId=1', Headers_Auth: '', Expected_Status_Code: 200, Expected_Response: 'Order object with all fields', Database_Validation: 'Order data matches database', Priority: 'High', Severity: 'High', Test_Type: 'Functional', Coverage_Notes: 'Retrieve order by ID' },

  { Testcase_ID: 'TC-S-009', Endpoint: 'GET /store/order/{orderId}', Scenario: 'Get order with ID > 10 (boundary)', Preconditions: 'API is accessible', HTTP_Method: 'GET', Request_Data: 'orderId=11', Headers_Auth: '', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid ID supplied (valid: 1-10)', Database_Validation: 'No order data returned', Priority: 'Medium', Severity: 'Medium', Test_Type: 'Boundary', Coverage_Notes: 'Boundary value on API spec (max=10)' },

  { Testcase_ID: 'TC-S-010', Endpoint: 'GET /store/order/{orderId}', Scenario: 'Get order with ID < 1 (boundary)', Preconditions: 'API is accessible', HTTP_Method: 'GET', Request_Data: 'orderId=0', Headers_Auth: '', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid ID supplied (minimum=1)', Database_Validation: 'No order data returned', Priority: 'Medium', Severity: 'Medium', Test_Type: 'Boundary', Coverage_Notes: 'Minimum boundary validation' },

  { Testcase_ID: 'TC-S-011', Endpoint: 'GET /store/order/{orderId}', Scenario: 'Get order with non-integer ID', Preconditions: 'API is accessible', HTTP_Method: 'GET', Request_Data: 'orderId=abc', Headers_Auth: '', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid ID supplied', Database_Validation: 'No order data returned', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Data type validation for path parameter' },

  // DELETE /store/order/{orderId}
  { Testcase_ID: 'TC-S-012', Endpoint: 'DELETE /store/order/{orderId}', Scenario: 'Delete existing order', Preconditions: 'API is accessible; order exists', HTTP_Method: 'DELETE', Request_Data: 'orderId=1', Headers_Auth: '', Expected_Status_Code: 200, Expected_Response: 'Success or empty response', Database_Validation: 'Order record deleted', Priority: 'High', Severity: 'High', Test_Type: 'Functional', Coverage_Notes: 'Delete order' },

  { Testcase_ID: 'TC-S-013', Endpoint: 'DELETE /store/order/{orderId}', Scenario: 'Delete non-existent order', Preconditions: 'API is accessible', HTTP_Method: 'DELETE', Request_Data: 'orderId=9999', Headers_Auth: '', Expected_Status_Code: 404, Expected_Response: 'Error: Order not found', Database_Validation: 'No deletion performed', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Delete non-existent resource' },

  { Testcase_ID: 'TC-S-014', Endpoint: 'DELETE /store/order/{orderId}', Scenario: 'Delete order with negative ID', Preconditions: 'API is accessible', HTTP_Method: 'DELETE', Request_Data: 'orderId=-1', Headers_Auth: '', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid ID supplied (minimum=1)', Database_Validation: 'No deletion performed', Priority: 'Low', Severity: 'Medium', Test_Type: 'Boundary', Coverage_Notes: 'Negative ID boundary check' },

  // ======================== USER ENDPOINTS ========================
  // POST /user
  { Testcase_ID: 'TC-U-001', Endpoint: 'POST /user', Scenario: 'Create user with all required fields', Preconditions: 'API is accessible', HTTP_Method: 'POST', Request_Data: '{"id": 1, "username": "john_doe", "firstName": "John", "lastName": "Doe", "email": "john@example.com", "password": "SecureP@ss123", "phone": "1234567890", "userStatus": 1}', Headers_Auth: 'Content-Type: application/json', Expected_Status_Code: 200, Expected_Response: 'Success message or user object', Database_Validation: 'User record created', Priority: 'High', Severity: 'Critical', Test_Type: 'Functional', Coverage_Notes: 'Create user' },

  { Testcase_ID: 'TC-U-002', Endpoint: 'POST /user', Scenario: 'Create user with duplicate username', Preconditions: 'API is accessible; user with username exists', HTTP_Method: 'POST', Request_Data: '{"id": 2, "username": "john_doe", "firstName": "Jane", "lastName": "Doe", "email": "jane@example.com", "password": "SecureP@ss456", "phone": "0987654321", "userStatus": 1}', Headers_Auth: 'Content-Type: application/json', Expected_Status_Code: 400, Expected_Response: 'Error: Username already exists', Database_Validation: 'No duplicate user created', Priority: 'High', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Duplicate prevention (unique constraint)' },

  { Testcase_ID: 'TC-U-003', Endpoint: 'POST /user', Scenario: 'Create user with invalid email format', Preconditions: 'API is accessible', HTTP_Method: 'POST', Request_Data: '{"id": 3, "username": "invalid_email", "firstName": "Test", "lastName": "User", "email": "invalid-email", "password": "SecureP@ss789", "phone": "5555555555", "userStatus": 1}', Headers_Auth: 'Content-Type: application/json', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid email format', Database_Validation: 'User not created', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Email format validation' },

  { Testcase_ID: 'TC-U-004', Endpoint: 'POST /user', Scenario: 'Create user with weak password', Preconditions: 'API is accessible', HTTP_Method: 'POST', Request_Data: '{"id": 4, "username": "weak_pwd", "firstName": "Test", "lastName": "User", "email": "test@example.com", "password": "123", "phone": "5555555555", "userStatus": 1}', Headers_Auth: 'Content-Type: application/json', Expected_Status_Code: 400, Expected_Response: 'Error: Password too weak', Database_Validation: 'User not created', Priority: 'Medium', Severity: 'High', Test_Type: 'Security', Coverage_Notes: 'Password strength validation' },

  // GET /user/login
  { Testcase_ID: 'TC-U-005', Endpoint: 'GET /user/login', Scenario: 'Login with correct username and password', Preconditions: 'API is accessible; user exists with valid credentials', HTTP_Method: 'GET', Request_Data: 'username=john_doe&password=SecureP@ss123', Headers_Auth: '', Expected_Status_Code: 200, Expected_Response: 'Auth token in response header X-Token; X-Expires-After timestamp', Database_Validation: 'Login session created or token issued', Priority: 'Critical', Severity: 'Critical', Test_Type: 'Functional', Coverage_Notes: 'Positive login test' },

  { Testcase_ID: 'TC-U-006', Endpoint: 'GET /user/login', Scenario: 'Login with incorrect password', Preconditions: 'API is accessible; user exists', HTTP_Method: 'GET', Request_Data: 'username=john_doe&password=WrongPassword', Headers_Auth: '', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid username/password supplied', Database_Validation: 'No login session created', Priority: 'High', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Invalid credentials rejection' },

  { Testcase_ID: 'TC-U-007', Endpoint: 'GET /user/login', Scenario: 'Login with non-existent username', Preconditions: 'API is accessible', HTTP_Method: 'GET', Request_Data: 'username=nonexistent&password=AnyPassword', Headers_Auth: '', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid username/password supplied or User not found', Database_Validation: 'No login session created', Priority: 'High', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Non-existent user rejection' },

  { Testcase_ID: 'TC-U-008', Endpoint: 'GET /user/login', Scenario: 'Login with SQL injection attempt in username', Preconditions: 'API is accessible', HTTP_Method: 'GET', Request_Data: 'username=\' OR 1=1 --&password=anything', Headers_Auth: '', Expected_Status_Code: 400, Expected_Response: 'Error: Invalid username/password or injection prevented', Database_Validation: 'No authentication bypass', Priority: 'High', Severity: 'Critical', Test_Type: 'Security', Coverage_Notes: 'SQL injection prevention' },

  { Testcase_ID: 'TC-U-009', Endpoint: 'GET /user/login', Scenario: 'Login without password parameter', Preconditions: 'API is accessible; user exists', HTTP_Method: 'GET', Request_Data: 'username=john_doe', Headers_Auth: '', Expected_Status_Code: 400, Expected_Response: 'Error: Missing required parameter (password)', Database_Validation: 'No login session created', Priority: 'High', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Required parameter validation' },

  // GET /user/logout
  { Testcase_ID: 'TC-U-010', Endpoint: 'GET /user/logout', Scenario: 'Logout valid session', Preconditions: 'API is accessible; user is logged in', HTTP_Method: 'GET', Request_Data: '', Headers_Auth: 'Authorization: Bearer <valid_token>', Expected_Status_Code: 200, Expected_Response: 'Success message', Database_Validation: 'Session invalidated or token revoked', Priority: 'High', Severity: 'High', Test_Type: 'Functional', Coverage_Notes: 'Logout and session cleanup' },

  { Testcase_ID: 'TC-U-011', Endpoint: 'GET /user/logout', Scenario: 'Logout without active session', Preconditions: 'API is accessible', HTTP_Method: 'GET', Request_Data: '', Headers_Auth: '', Expected_Status_Code: 200, Expected_Response: 'Success (idempotent)', Database_Validation: 'No session to invalidate', Priority: 'Low', Severity: 'Low', Test_Type: 'Functional', Coverage_Notes: 'Idempotent logout' },

  // GET /user/{username}
  { Testcase_ID: 'TC-U-012', Endpoint: 'GET /user/{username}', Scenario: 'Get user by valid username', Preconditions: 'API is accessible; user exists', HTTP_Method: 'GET', Request_Data: 'username=john_doe', Headers_Auth: '', Expected_Status_Code: 200, Expected_Response: 'User object with all fields', Database_Validation: 'User data matches database', Priority: 'High', Severity: 'High', Test_Type: 'Functional', Coverage_Notes: 'Retrieve user by username' },

  { Testcase_ID: 'TC-U-013', Endpoint: 'GET /user/{username}', Scenario: 'Get user with non-existent username', Preconditions: 'API is accessible', HTTP_Method: 'GET', Request_Data: 'username=nonexistent_user', Headers_Auth: '', Expected_Status_Code: 404, Expected_Response: 'Error: User not found', Database_Validation: 'No user data returned', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Non-existent user lookup' },

  { Testcase_ID: 'TC-U-014', Endpoint: 'GET /user/{username}', Scenario: 'Get user with special characters in username', Preconditions: 'API is accessible; user exists', HTTP_Method: 'GET', Request_Data: 'username=user%40example.com', Headers_Auth: '', Expected_Status_Code: 200, Expected_Response: 'User object or 400 Invalid', Database_Validation: 'User lookup handles URL encoding', Priority: 'Medium', Severity: 'Medium', Test_Type: 'Edge', Coverage_Notes: 'Special character handling in path parameters' },

  // PUT /user/{username}
  { Testcase_ID: 'TC-U-015', Endpoint: 'PUT /user/{username}', Scenario: 'Update user with valid data', Preconditions: 'API is accessible; user exists; authenticated as same user', HTTP_Method: 'PUT', Request_Data: '{"id": 1, "username": "john_doe", "firstName": "Jonathan", "lastName": "Doe", "email": "jonathan@example.com", "password": "NewSecureP@ss", "phone": "9876543210", "userStatus": 1}', Headers_Auth: 'Content-Type: application/json; Authorization: Bearer <valid_token>', Expected_Status_Code: 200, Expected_Response: 'Success message or updated user object', Database_Validation: 'User record updated', Priority: 'High', Severity: 'High', Test_Type: 'Functional', Coverage_Notes: 'Update user information' },

  { Testcase_ID: 'TC-U-016', Endpoint: 'PUT /user/{username}', Scenario: 'Update non-existent user', Preconditions: 'API is accessible; authenticated as admin', HTTP_Method: 'PUT', Request_Data: '{"id": 999, "username": "nonexistent", "firstName": "Ghost", "email": "ghost@example.com"}', Headers_Auth: 'Content-Type: application/json; Authorization: Bearer <admin_token>', Expected_Status_Code: 404, Expected_Response: 'Error: User not found', Database_Validation: 'No user created or updated', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Update non-existent resource' },

  { Testcase_ID: 'TC-U-017', Endpoint: 'PUT /user/{username}', Scenario: 'Update user without authorization', Preconditions: 'API is accessible; user exists', HTTP_Method: 'PUT', Request_Data: '{"firstName": "Hacked"}', Headers_Auth: 'Content-Type: application/json', Expected_Status_Code: 401, Expected_Response: 'Error: Unauthorized', Database_Validation: 'No update performed', Priority: 'High', Severity: 'Critical', Test_Type: 'Security', Coverage_Notes: 'Authorization check for user update' },

  // DELETE /user/{username}
  { Testcase_ID: 'TC-U-018', Endpoint: 'DELETE /user/{username}', Scenario: 'Delete user account', Preconditions: 'API is accessible; user exists; authenticated as same user or admin', HTTP_Method: 'DELETE', Request_Data: 'username=john_doe', Headers_Auth: 'Authorization: Bearer <valid_token>', Expected_Status_Code: 200, Expected_Response: 'Success message', Database_Validation: 'User record deleted or marked inactive', Priority: 'High', Severity: 'High', Test_Type: 'Functional', Coverage_Notes: 'Delete user account' },

  { Testcase_ID: 'TC-U-019', Endpoint: 'DELETE /user/{username}', Scenario: 'Delete non-existent user', Preconditions: 'API is accessible; authenticated as admin', HTTP_Method: 'DELETE', Request_Data: 'username=nonexistent', Headers_Auth: 'Authorization: Bearer <admin_token>', Expected_Status_Code: 404, Expected_Response: 'Error: User not found', Database_Validation: 'No deletion performed', Priority: 'Medium', Severity: 'High', Test_Type: 'Negative', Coverage_Notes: 'Delete non-existent resource' },

  { Testcase_ID: 'TC-U-020', Endpoint: 'DELETE /user/{username}', Scenario: 'Delete user without authorization', Preconditions: 'API is accessible; user exists', HTTP_Method: 'DELETE', Request_Data: 'username=john_doe', Headers_Auth: '', Expected_Status_Code: 401, Expected_Response: 'Error: Unauthorized', Database_Validation: 'No deletion performed', Priority: 'High', Severity: 'Critical', Test_Type: 'Security', Coverage_Notes: 'Authorization check for user deletion' }
];

// Create workbook and worksheet
const wb = XLSX.utils.book_new();
const ws = XLSX.utils.json_to_sheet(testcases, {
  header: [
    'Testcase_ID',
    'Endpoint',
    'Scenario',
    'Preconditions',
    'HTTP_Method',
    'Request_Data',
    'Headers_Auth',
    'Expected_Status_Code',
    'Expected_Response',
    'Database_Validation',
    'Priority',
    'Severity',
    'Test_Type',
    'Coverage_Notes'
  ]
});

// Set column widths
ws['!cols'] = [
  { wch: 12 },
  { wch: 25 },
  { wch: 35 },
  { wch: 30 },
  { wch: 12 },
  { wch: 40 },
  { wch: 35 },
  { wch: 15 },
  { wch: 35 },
  { wch: 30 },
  { wch: 10 },
  { wch: 10 },
  { wch: 12 },
  { wch: 35 }
];

XLSX.utils.book_append_sheet(wb, ws, 'Petstore API Tests');

const outDir = path.resolve(__dirname, '..', 'tests');
if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });
const outPath = path.join(outDir, 'petstore-api-testcases.xlsx');
XLSX.writeFile(wb, outPath);

console.log(`✓ Generated ${testcases.length} comprehensive API test cases`);
console.log(`✓ Saved to: ${outPath}`);
