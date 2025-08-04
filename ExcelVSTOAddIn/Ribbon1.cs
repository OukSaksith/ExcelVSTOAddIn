using Microsoft.Office.Tools.Ribbon;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Net;
using System.Net.Http;
using System.Net.Http.Json;
using System.Net.NetworkInformation;
using Excel = Microsoft.Office.Interop.Excel;


namespace ExcelVSTOAddIn
{

    public partial class Ribbon1
    {
        static WebClient client = new WebClient();



        private void Ribbon1_Load(object sender, RibbonUIEventArgs e)
        {

        }

        private void btnTest_Click(object sender, RibbonControlEventArgs e)
        {
            Excel.Application excelApp = Globals.ThisAddIn.Application;

            // Get the currently active cell
            Excel.Range activeCell = excelApp.ActiveCell;

            // Write the data to the active cell
            activeCell.Value = "Test";

        }

        private void btnDowload_Click(object sender, RibbonControlEventArgs e)
        {
            string URL = "http://localhost:8080/api/Products/all";
            client.BaseAddress = URL;
            client.Headers.Clear();
            //get Json string
            string rawJson = client.DownloadString(URL);
            //get Json Byte string and convert to jsonString utf8
            byte[] b_str = client.DownloadData(URL);
            string str_utf8 = System.Text.Encoding.UTF8.GetString(b_str);
            //convert Json string to series of object 
            List<Dictionary<String, Object>> lstResult = JsonConvert.DeserializeObject<List<Dictionary<String, Object>>>(rawJson);

            // Get the active Excel application instance
            Excel.Application excelApp = Globals.ThisAddIn.Application;

            Excel.Worksheet activeSheet = excelApp.ActiveSheet;
            int row = 1;
            activeSheet.Range["A" + row].Value = "pro_id";
            activeSheet.Range["B" + row].Value = "pro_name";
            activeSheet.Range["C" + row].Value = "price";
            foreach (Dictionary<String, Object> obj in lstResult)
            {
                row++;
                String id = obj["proId"].ToString();
                String name = obj["proName"].ToString();
                String gender = obj["price"].ToString();
                activeSheet.Range["A" + row].Value = id;
                activeSheet.Range["B" + row].Value = name;
                activeSheet.Range["C" + row].Value = gender;
            }

        }

        private async void btnUpload_Click_1Async(object sender, RibbonControlEventArgs e)
        {
            try
            {
                Excel.Application excelApp = Globals.ThisAddIn.Application;
                Excel.Worksheet activeSheet = excelApp.ActiveSheet;

                int startRow = 2; // skip header
                int lastRow = activeSheet.Cells[activeSheet.Rows.Count, "A"]
                    .End(Excel.XlDirection.xlUp).Row;

                var listToSend = new List<ProductDto>();

                for (int row = startRow; row <= lastRow; row++)
                {
                    var proIdObj = (activeSheet.Range["A" + row].Value2);
                    var proNameObj = (activeSheet.Range["B" + row].Value2);
                    var priceObj = (activeSheet.Range["C" + row].Value2);

                    string proId = proIdObj?.ToString();
                    string proName = proNameObj?.ToString();

                    if (string.IsNullOrWhiteSpace(proId) || string.IsNullOrWhiteSpace(proName))
                        continue;

                    decimal price = 0;
                    if (priceObj != null)
                        decimal.TryParse(priceObj.ToString(), out price);

                    listToSend.Add(new ProductDto
                    {
                        ProId = proId,
                        ProName = proName,
                        Price = price
                    });
                }

                if (listToSend.Count == 0)
                {
                    System.Windows.Forms.MessageBox.Show("No valid rows to upload.");
                    return;
                }

                string url = "http://localhost:8080/api/products";

                using (var http = new HttpClient())
                {
                    int successCount = 0;
                    int failCount = 0;
                    var failureDetails = new List<string>();

                    foreach (var item in listToSend)
                    {
                        try
                        {
                            HttpResponseMessage response = await http.PostAsJsonAsync(url, item);
                            if (response.IsSuccessStatusCode)
                            {
                                var created = await response.Content.ReadFromJsonAsync<ProductDto>();
                                successCount++;
                                // Optionally log or use 'created'
                            }
                            else
                            {
                                var content = await response.Content.ReadAsStringAsync();
                                failCount++;
                                failureDetails.Add($"{item.ProId}: {(int)response.StatusCode} {response.ReasonPhrase} - {content}");
                            }
                        }
                        catch (Exception innerEx)
                        {
                            failCount++;
                            failureDetails.Add($"{item.ProId}: exception {innerEx.Message}");
                        }
                    }

                    string summary = $"Upload finished. Success: {successCount}, Failed: {failCount}";
                    if (failureDetails.Count > 0)
                    {
                        summary += Environment.NewLine + "Failures:" + Environment.NewLine + string.Join(Environment.NewLine, failureDetails);
                    }

                    System.Windows.Forms.MessageBox.Show(summary);
                }
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show("Error: " + ex.Message);
            }
        
    }
    }
}
