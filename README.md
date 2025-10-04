# Invoice Processing automation using OCR

### Name: Pranavesh Saikumar
### Regno: 212223040149
### Date: 4-10-2025

## Aim:
 Invoice PDF has to be Processed using OCR to get data like Invoice Number, Date and Total Amount which has to be entered in an excel file.

## Procedure:
Step 1: Create a new process in UiPath Studio.

Step 2: Build a DataTable with columns InvoiceNumber, Date, TotalAmount and assign it to dtInvoice.

Step 3: Use Read PDF With OCR to read the invoice PDF and store output in pdfText.

Step 4: Use Find Matching Pattern or Regex to extract invoiceNumber from pdfText.

Step 5: Use Find Matching Pattern or Regex to extract invoiceDate from pdfText.

Step 6: Use Find Matching Pattern or Regex to extract invoiceAmount from pdfText.

Step 7: Use Add Data Row to add {invoiceNumber, invoiceDate, invoiceAmount} to dtInvoice.

Step 8: Use Excel Application Scope and provide the path to the Excel file.

Step 9: Use Write Range inside Excel Scope to write dtInvoice to "Sheet1" with headers.

Step 10: Run the workflow to process the invoice PDF and save extracted data into Excel.

## Workflow:
<img width="287" height="518" alt="image" src="https://github.com/user-attachments/assets/1e8e6fc1-f29b-40c0-a7f5-990d9fe55479" />

<img width="391" height="427" alt="image" src="https://github.com/user-attachments/assets/7c4683ec-e7fd-4714-bd2e-76017d99cf78" />

## Output:
<img width="930" height="597" alt="image" src="https://github.com/user-attachments/assets/2839ec9c-6b84-4e8b-b879-5b3c46a092d7" />

## Result:
Thus, Invoice PDF has been Processed using OCR to get data like Invoice Number, Date and Total Amount which has been entered in an excel file successfully.
