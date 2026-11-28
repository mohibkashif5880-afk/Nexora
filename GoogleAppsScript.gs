/** NEXORA order receiver for Google Sheets.
 * Sheet tab name must be exactly: Orders
 * Row 1 headers: Order ID | Order Date | Customer Name | Phone | Address | City | Province | Products | Order Notes | Payment Method
 */
function doPost(e) {
  try {
    var data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var required = ['orderId','customerName','phone','address','city','products'];
    required.forEach(function (key) {
      if (!data[key] || String(data[key]).trim() === '') throw new Error('Missing required field: ' + key);
    });
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Orders');
    if (!sheet) throw new Error('Create a sheet tab named Orders first.');
    sheet.appendRow([
      data.orderId,
      new Date(),
      data.customerName,
      data.phone,
      data.address,
      data.city,
      data.province || '',
      data.products,
      data.notes || '',
      data.payment || 'Cash on Delivery'
    ]);
    return ContentService.createTextOutput(JSON.stringify({success:true, orderId:data.orderId}))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({success:false, message:String(err.message || err)}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
