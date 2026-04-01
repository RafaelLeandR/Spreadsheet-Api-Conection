// Base URL for the public API exposed through ngrok
var baseUrl = "https://nonimperious-judiciously-kacy.ngrok-free.dev";

// Credentials used to authenticate and get a JWT token
var username = "admin";
var password = "123456";

function getToken() {
  // Login endpoint to obtain a JWT access token
  var url = "https://nonimperious-judiciously-kacy.ngrok-free.dev/token";

  var options = {
    method: "post",

    // OAuth2PasswordRequestForm expects form-like data
    payload: {
      username: "admin",
      password: "123456"
    },

    // This header skips the ngrok browser warning page
    headers: {
      "ngrok-skip-browser-warning": "true"
    },

    // Allows us to inspect the response body even if the request fails
    muteHttpExceptions: true
  };

  // Send request to API
  var response = UrlFetchApp.fetch(url, options);

  // Read raw response text
  var text = response.getContentText();

  // Convert JSON string to JavaScript object
  var data = JSON.parse(text);

  // If token is missing, throw an error with the API response
  if (!data.access_token) {
    throw new Error("Error getting token: " + text);
  }

  // Return the JWT token
  return data.access_token;
}

function readApi() {
  // First authenticate and get token
  var token = getToken();

  // Endpoint to retrieve all products
  var url = "https://nonimperious-judiciously-kacy.ngrok-free.dev/products";

  var options = {
    method: "get",
    headers: {
      // Send JWT token in Authorization header
      Authorization: "Bearer " + token,

      // Skip ngrok browser warning page
      "ngrok-skip-browser-warning": "true"
    },
    muteHttpExceptions: true
  };

  // Send GET request
  var response = UrlFetchApp.fetch(url, options);

  // Read response body as text
  var text = response.getContentText();

  // Parse JSON response into an array of products
  var products = JSON.parse(text);

  // Validate response format
  if (!Array.isArray(products)) {
    throw new Error("Invalid response: " + text);
  }

  // Get the currently active sheet
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

  // Clear existing content before writing fresh data
  sheet.clearContents();

  // Prepare header row
  var values = [
    ["ID", "Barcode", "Product Name", "Price (USD)", "Stock", "Category", "Status"]
  ];

  // Add each product as a row in the array
  for (var i = 0; i < products.length; i++) {
    values.push([
      products[i].id,
      products[i].barcode,
      products[i].product_name,
      products[i].price_usd,
      products[i].stock,
      products[i].category,
      products[i].status
    ]);
  }

  // Write all rows to the sheet in a single operation
  sheet.getRange(1, 1, values.length, values[0].length).setValues(values);
}

function saveSelectedLine() {
  // Get active sheet and currently selected cell
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var cell = sheet.getActiveCell();

  // Determine the row of the selected cell
  var row = cell.getRow();

  // Prevent saving the header row
  if (row == 1) {
    SpreadsheetApp.getUi().alert("Select a product row, not the header.");
    return;
  }

  // Read all values from the selected row
  var id = sheet.getRange(row, 1).getValue();
  var barcode = sheet.getRange(row, 2).getValue();
  var productName = sheet.getRange(row, 3).getValue();
  var price = sheet.getRange(row, 4).getValue();
  var stock = sheet.getRange(row, 5).getValue();
  var category = sheet.getRange(row, 6).getValue();
  var status = sheet.getRange(row, 7).getValue();

  // Basic validation for required fields
  if (!barcode || !productName) {
    SpreadsheetApp.getUi().alert("Barcode and Product Name are required.");
    return;
  }

  // Build the JSON payload expected by the API
  var productData = {
    barcode: String(barcode),
    product_name: String(productName),
    price_usd: Number(price),
    stock: Number(stock),
    category: String(category),
    status: String(status)
  };

  // Get authentication token
  var token = getToken();

  // Variables to define request URL and method
  var url = "";
  var method = "";

  // If the row already has an ID, update the existing product
  if (id) {
    url = baseUrl + "/products/" + id;
    method = "put";
  } else {
    // If there is no ID, create a new product
    url = baseUrl + "/products";
    method = "post";
  }

  var options = {
    method: method,

    // Send JSON body
    contentType: "application/json",
    payload: JSON.stringify(productData),

    headers: {
      // Send JWT token in Authorization header
      Authorization: "Bearer " + token,

      // Skip ngrok warning page
      "ngrok-skip-browser-warning": "true"
    },

    // Allow reading error responses
    muteHttpExceptions: true
  };

  // Send request to API
  var response = UrlFetchApp.fetch(url, options);

  // Read API response
  var text = response.getContentText();
  var statusCode = response.getResponseCode();

  // If request succeeded
  if (statusCode >= 200 && statusCode < 300) {
    var result = JSON.parse(text);

    // If this was a new product, write the generated ID back to column A
    if (!id && result.id) {
      sheet.getRange(row, 1).setValue(result.id);
    }

    // Show success message to user
    SpreadsheetApp.getUi().alert("Success: product saved to the API.");
  } else {
    // Show API error message
    SpreadsheetApp.getUi().alert("Error while saving:\n" + text);
  }
}
