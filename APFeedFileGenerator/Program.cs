using Oracle.ManagedDataAccess.Client;
using System;
using System.Data;
using Npgsql;
using ClosedXML.Excel;
using System.IO;
using System.Linq;
using System.Drawing;
using DocumentFormat.OpenXml;
using System.Net;
using APFeedFileGenerator;



namespace AP
{
    class AP_Feed
    {
        static void Main(string[] args)
        {
            
            DataTable dtKACE = GetKACEData();
           
            string streamPath = Directory.GetCurrentDirectory();

            //streamPath = @"D:\AP_Output\";
            string path = streamPath.Substring(0, streamPath.IndexOf('\\'));
            streamPath = @path + @"\AP_Generated_Files\";

            if (!Directory.Exists(streamPath))
            {
                Directory.CreateDirectory(streamPath);
                Console.WriteLine("Directory created successfully!");
            }

            if (dtKACE.Rows.Count > 0)
            {
                string param = "";
                foreach (DataRow dr in dtKACE.Rows)
                {
                    param += ",'" + Convert.ToString(dr["submit_policy_number"]) + "'";
                }
                param = param.Remove(0, 1);
                // Set the minimum authentication protocol version to 11
                OracleConfiguration.SqlNetAllowedLogonVersionClient = OracleAllowedLogonVersionClient.Version11;

                // Connection string to your Oracle database
                string oracleDB = "User Id=iims_prd;Password=IIms##1234;Data Source=10.30.100.81:1522/IKBZNP;"; //Data Source=(DESCRIPTION=(CONNECT_TIMEOUT=500)); Max Pool Size=150;
                //string oracleDB = "User Id=ASM_KBZMS;Password=uHerIkbZAsM#1205;Data Source=10.30.100.37:1522/IKBZPROD;"; // production 
                using (OracleConnection conn = new OracleConnection(oracleDB))
                {
                    try
                    {
                        // Open the connection
                        conn.Open();

                        // Create an OracleCommand object
                        OracleCommand cmd = conn.CreateCommand();

                        // Define the SQL query without a trailing semicolon

                        cmd.CommandText = "select CONCAT(today, serialNo) as num_temp_pk_id, ";
                        cmd.CommandText += " CONCAT(today, serialNo) as num_record_id,   TAB.TXT_FIELD_INDICATOR, ";
                        cmd.CommandText += " TAB.interface_reference,";
                        cmd.CommandText += " TAB.txt_operating_unit_name,";
                        cmd.CommandText += " TAB.txt_currency,";
                        cmd.CommandText += " TAB.txt_ar_ap,";
                        cmd.CommandText += " TAB.txt_billing_party_code, ";
                        cmd.CommandText += " TAB.txt_party_name,";
                        cmd.CommandText += " TAB.txt_ar_ap_account_num,";
                        cmd.CommandText += " TAB.dat_due_date,";
                        cmd.CommandText += " TAB.txt_invoice_number, ";
                        cmd.CommandText += " TAB.txt_invoice_type_lookup_code,";
                        cmd.CommandText += " TAB.dat_invoice_date,";
                        cmd.CommandText += " TAB.invoice_amount_dr,";
                        cmd.CommandText += " TAB.invoice_amount_cr, ";
                        cmd.CommandText += " TAB.dat_gl_date , ";
                        cmd.CommandText += " TAB.txt_bank_name,";
                        cmd.CommandText += " TAB.txt_bank_branch_name,";
                        cmd.CommandText += " TAB.txt_bank_account_number,";
                        cmd.CommandText += " TAB.txt_bank_country,";
                        cmd.CommandText += " TAB.name_of_the_person_to_pay,";
                        cmd.CommandText += " TAB.txt_source ,";
                        cmd.CommandText += "TAB.dat_record_push_date,  TAB.num_exchange_rate,";
                        cmd.CommandText += "TAB.base_ccy_amount,";
                        cmd.CommandText += "TAB.transaction_type,";
                        //cmd.CommandText += "TAB.branch_code,";
                        cmd.CommandText += "(select distinct ATS_PROFIT_CENTER";
                        cmd.CommandText += " from IIMS_ACC.T_ACC_TRANSACTION_SEGMENT";
                        cmd.CommandText += " where  ATS_BUSINESS_SOURCE_CODE = TAB.business_source and ATS_BRANCH_CODE = TAB.branch_code and ATS_PROFIT_CENTER is not null order by ATS_CREATED_DATE desc fetch first 1 row only) as Profit_Center,";
                        cmd.CommandText += "TAB.LOB,";
                        cmd.CommandText += "TAB.product_code as product,";
                        cmd.CommandText += "TAB.business_source as channel,";
                        cmd.CommandText += "TAB.no_of_policies,";
                        cmd.CommandText += "TAB.num_invoice_line_number,";
                        cmd.CommandText += "TAB.amount_dr,";
                        cmd.CommandText += "TAB.amount_cr,";
                        cmd.CommandText += "TAB.account_code,";
                        cmd.CommandText += "TAB.TAX_CODE,";
                        cmd.CommandText += "TAB.TAX_AMOUNT,";
                        cmd.CommandText += "TAB.Discount,";
                        cmd.CommandText += "TAB.BP_FAX_NUMBER,";
                        cmd.CommandText += "TAB.BP_EMAIL_ID,";
                        cmd.CommandText += " TAB.pol_policy_number ";
                        cmd.CommandText += " from(";
                        cmd.CommandText += "select TO_CHAR(CURRENT_DATE, 'YYYYMMDD') as today, TO_CHAR(0000000 + ROWNUM, 'FM0000000') as serialNo,";
                        cmd.CommandText += "'H' as txt_field_indicator,";
                        cmd.CommandText += "'AP_Feed_' || TO_CHAR(CURRENT_DATE, 'DDMMYYYY') || '_002' as interface_reference,";
                        cmd.CommandText += "'IKBZG' as txt_operating_unit_name,";
                        cmd.CommandText += "'MMK' as txt_currency,";
                        cmd.CommandText += "'AP' txt_ar_ap,";
                        cmd.CommandText += "'5100000' as txt_billing_party_code,";
                        cmd.CommandText += "REPLACE(ppt.PPA_PTY_PARTY_NAME, ',', ' ') as txt_party_name,";
                        cmd.CommandText += "'21300020' as txt_ar_ap_account_num,";
                        cmd.CommandText += "TO_CHAR(CURRENT_DATE, 'dd/MM/yyyy') as dat_due_date,";
                        cmd.CommandText += "' ' as txt_invoice_number,";
                        cmd.CommandText += "'STANDARD' as txt_invoice_type_lookup_code,";
                        cmd.CommandText += "TO_CHAR(CURRENT_DATE, 'dd/MM/yyyy') as dat_invoice_date,";
                        cmd.CommandText += "'0' as invoice_amount_dr,";
                        cmd.CommandText += "' ' as invoice_amount_cr,";
                        cmd.CommandText += "TO_CHAR(CURRENT_DATE, 'dd/MM/yyyy') as dat_gl_date,";
                        cmd.CommandText += "' ' as txt_bank_name,";
                        cmd.CommandText += "' ' as txt_bank_branch_name,";
                        cmd.CommandText += "' ' as txt_bank_account_number,";
                        cmd.CommandText += "' ' as txt_bank_country,";
                        cmd.CommandText += "REPLACE(ppt.PPA_PTY_PARTY_NAME, ',', ' ') as name_of_the_person_to_pay,";
                        cmd.CommandText += "'KACE' as txt_source,";
                        cmd.CommandText += "' ' as dat_record_push_date,";
                        cmd.CommandText += "'1' as num_exchange_rate,";
                        cmd.CommandText += "' ' as base_ccy_amount,";
                        cmd.CommandText += "'Claim Payable' as transaction_type,";
                        cmd.CommandText += " case when sob.POP_VALUE_DESCRIPTION in ('IAS', 'IAGS') then 'IAS' when sob.POP_VALUE_DESCRIPTION in ('LPLAN', 'LP') then 'LP' when sob.POP_VALUE_DESCRIPTION in ('KBAGS', 'KBAS', 'IKBZBAS') then 'IKBZBAS'  when sob.POP_VALUE_DESCRIPTION in ('PSALE', 'PSSS', 'PSNSS') then 'PSNSS'  when sob.POP_VALUE_DESCRIPTION in ('BASSURANCE', 'BA') then 'BA'  else sob.POP_VALUE_DESCRIPTION end as business_source,";
                        cmd.CommandText += " p.POL_PRODUCT_CODE as product_code, p.POL_POLICY_BRANCH_CODE as branch_code,";
                        cmd.CommandText += " 'PL' as LOB,";
                        cmd.CommandText += "'1' as no_of_policies, ' ' as num_invoice_line_number, ' ' as amount_dr, ' ' as amount_cr,";
                        cmd.CommandText += "  ' ' as account_code,";
                        cmd.CommandText += "' ' TAX_CODE,' '  TAX_AMOUNT,' '  Discount,' '  BP_FAX_NUMBER,' '  BP_EMAIL_ID, pol_policy_number ";
                        cmd.CommandText += " from t_policy p, IIMS_UWR.T_POLICY_PARTY ppt, T_POLICY_PROPERTY sob";
                        cmd.CommandText += " where ppt.PPA_POLICY_PARTY_ID = p.POL_PPA_POLICY_PARTY_ID";
                        cmd.CommandText += " and p.POL_POLICY_ID = ppt.PPA_POL_POLICY_ID";
                        cmd.CommandText += " and sob.POP_POL_POLICY_ID = p.POL_POLICY_ID";
                        cmd.CommandText += " and sob.POP_PAR_PARAMETER_NAME in ('Source of Business')";
                        cmd.CommandText += " and pol_policy_number in (" + param + ")";

                        cmd.CommandText += ") TAB";
                        cmd.CommandText += " union all";
                        cmd.CommandText += " select CONCAT(today, serialNo) as num_temp_pk_id, ";
                        cmd.CommandText += " CONCAT(today, serialNo) as num_record_id,   B.TXT_FIELD_INDICATOR, ";
                        cmd.CommandText += " B.interface_reference,";
                        cmd.CommandText += " B.txt_operating_unit_name,";
                        cmd.CommandText += " B.txt_currency,";
                        cmd.CommandText += " B.txt_ar_ap,";
                        cmd.CommandText += " B.txt_billing_party_code, ";
                        cmd.CommandText += " B.txt_party_name,";
                        cmd.CommandText += " B.txt_ar_ap_account_num,";
                        cmd.CommandText += " B.dat_due_date,";
                        cmd.CommandText += " B.txt_invoice_number, ";
                        cmd.CommandText += " B.txt_invoice_type_lookup_code,";
                        cmd.CommandText += " B.dat_invoice_date,";
                        cmd.CommandText += " B.invoice_amount_dr,";
                        cmd.CommandText += " B.invoice_amount_cr, ";
                        cmd.CommandText += " B.dat_gl_date , ";
                        cmd.CommandText += " B.txt_bank_name,";
                        cmd.CommandText += " B.txt_bank_branch_name,";
                        cmd.CommandText += " B.txt_bank_account_number,";
                        cmd.CommandText += " B.txt_bank_country,";
                        cmd.CommandText += " B.name_of_the_person_to_pay,";
                        cmd.CommandText += " B.txt_source ,";
                        cmd.CommandText += " B.dat_record_push_date,";
                        cmd.CommandText += " B.num_exchange_rate,";
                        cmd.CommandText += " B.base_ccy_amount,";
                        cmd.CommandText += " B.transaction_type,";
                        //cmd.CommandText += " B.branch_code,";
                        cmd.CommandText += " B.Profit_Center,";
                        cmd.CommandText += " B.LOB,";
                        cmd.CommandText += " B.product,";
                        cmd.CommandText += " B.channel,";
                        cmd.CommandText += " B.no_of_policies,";
                        cmd.CommandText += " B.num_invoice_line_number,";
                        cmd.CommandText += " B.amount_dr,";
                        cmd.CommandText += " B.amount_cr,";
                        cmd.CommandText += " B.account_code,";
                        cmd.CommandText += " B.TAX_CODE,";
                        cmd.CommandText += " B.TAX_AMOUNT,";
                        cmd.CommandText += " B.Discount,";
                        cmd.CommandText += " B.BP_FAX_NUMBER,";
                        cmd.CommandText += "B.BP_EMAIL_ID, ";
                        cmd.CommandText += " B.pol_policy_number ";
                        cmd.CommandText += " from(";
                        cmd.CommandText += " select TO_CHAR(CURRENT_DATE, 'YYYYMMDD') as today, TO_CHAR(0000000 + ROWNUM, 'FM0000000') as serialNo,";
                        cmd.CommandText += " 'L' as txt_field_indicator, 'AP_Feed_' || TO_CHAR(CURRENT_DATE, 'DDMMYYYY') || '_002' as interface_reference,";
                        cmd.CommandText += " ' ' as txt_operating_unit_name, ' ' as txt_currency, 'AP' as txt_ar_ap, ' ' as txt_billing_party_code, ' ' as txt_party_name, ' ' as txt_ar_ap_account_num, ' ' as dat_due_date, ' ' as txt_invoice_number,";
                        cmd.CommandText += " ' ' as txt_invoice_type_lookup_code, ' ' as dat_invoice_date, ' ' as invoice_amount_dr, ' ' as invoice_amount_cr, ' ' as dat_gl_date, ' ' as txt_bank_name, ' ' as txt_bank_branch_name,";
                        cmd.CommandText += " ' ' as txt_bank_account_number, ' ' as txt_bank_country, ' ' as name_of_the_person_to_pay, ' ' as txt_source, ' ' as dat_record_push_date, ' ' as num_exchange_rate, ' ' as base_ccy_amount,";
                        cmd.CommandText += " ' ' as transaction_type, ' ' as branch_code, ' ' as Profit_Center, ' ' as LOB, ' ' as product, ' ' as channel, ' ' as no_of_policies, '1' as num_invoice_line_number, ' ' as amount_dr, '0' as amount_cr, case when p.pol_policy_number like '%R%' then '51100011' else '51100010' end as account_code, ' ' as TAX_CODE, ' ' as TAX_AMOUNT, ' ' as Discount, ' ' as BP_FAX_NUMBER, ' ' as BP_EMAIL_ID, pol_policy_number";
                        cmd.CommandText += " from t_policy p where pol_policy_number in (" + param + ") ) B   order by pol_policy_number,TXT_FIELD_INDICATOR";

                        cmd.CommandType = CommandType.Text;

                        //cmd.Parameters.Add(new OracleParameter("param", OracleDbType.Varchar2)).Value = "('POG2024031620279', 'POG2024091976910')";
                        // Execute the command and obtain an OracleDataReader
                        using (OracleDataReader dr = cmd.ExecuteReader())
                        {
                            DataTable dt = new DataTable();
                            dt.Load(dr);
                            conn.Close();
                            Console.WriteLine(" oracle successfully connected ...");
                            DataTable exportedDt = dt.Clone();
                            dt.Columns["NUM_TEMP_PK_ID"].ReadOnly = false;
                            dt.Columns["num_record_id"].ReadOnly = false;

                            exportedDt.Columns["num_temp_pk_id"].MaxLength = 100;
                            exportedDt.Columns["num_record_id"].MaxLength = 100;
                            exportedDt.Columns["txt_invoice_number"].MaxLength = 100; // Set to an appropriate value
                            //exportedDt.Columns["dat_invoice_date"].MaxLength = 100;
                            //exportedDt.Columns["dat_gl_date"].MaxLength = 100;
                            exportedDt.Columns["dat_record_push_date"].MaxLength = 100;
                            //exportedDt.Columns["dat_due_date"].MaxLength = 100;
                            exportedDt.Columns["invoice_amount_cr"].MaxLength = 100;
                            exportedDt.Columns["base_ccy_amount"].MaxLength = 100;
                            exportedDt.Columns["amount_dr"].MaxLength = 100;

                            foreach (DataRow drKace in dtKACE.Rows) // from Case db
                            {

                                DataRow[] rowsToUpdate = dt.Select($"pol_policy_number ='{drKace["submit_policy_number"]}'");// extract from tcs db filer by policy number
                                if (rowsToUpdate.Length > 0)
                                {

                                    foreach (DataRow rows in rowsToUpdate) // 
                                    {
                                        DataTable tempTable = dt.Clone(); // Create a new DataTable with the same schema
                                        tempTable.ImportRow(rows); // Import each DataRow into the tempTable

                                        tempTable.Columns["num_temp_pk_id"].MaxLength = 100;
                                        tempTable.Columns["num_record_id"].MaxLength = 100;
                                        tempTable.Columns["txt_invoice_number"].MaxLength = 100; // Set to an appropriate value
                                        //tempTable.Columns["dat_invoice_date"].MaxLength = 100;
                                        //tempTable.Columns["dat_gl_date"].MaxLength = 100;
                                        tempTable.Columns["dat_record_push_date"].MaxLength = 100;
                                        //tempTable.Columns["dat_due_date"].MaxLength = 100;
                                        tempTable.Columns["invoice_amount_cr"].MaxLength = 100;
                                        tempTable.Columns["base_ccy_amount"].MaxLength = 100;
                                        tempTable.Columns["amount_dr"].MaxLength = 100;
                                        foreach (DataRow tempRow in tempTable.Rows)
                                        {

                                            tempRow["txt_invoice_number"] = Convert.ToString(drKace["invoice_id"]);
                                            if (tempRow["TXT_FIELD_INDICATOR"].ToString() == "H")
                                            {
                                                tempRow["NUM_TEMP_PK_ID"] = drKace["num_temp_pk_id"];
                                                tempRow["NUM_RECORD_ID"] = drKace["num_temp_pk_id"];

                                                //DateTime Date = (DateTime)rows["updated_date"];
                                                //DateTime Date = (DateTime)drKace["dat_due_date"];
                                                //tempRow["dat_invoice_date"] = Date.Date.ToString("dd/MM/yyyy");
                                                //tempRow["dat_gl_date"] = Date.Date.ToString("dd/MM/yyyy");


                                                //tempRow["dat_due_date"] = Date.ToString("dd/MM/yyyy");
                                                tempRow["dat_record_push_date"] = DateTime.Now.ToString("dd/MM/yyyy");

                                                tempRow["invoice_amount_cr"] = Convert.ToInt32(drKace["invoice_amount_cr"]);
                                                tempRow["base_ccy_amount"] = Convert.ToInt32(drKace["base_ccy_amount"]);
                                            }
                                            else if (tempRow["TXT_FIELD_INDICATOR"].ToString() == "L")
                                            {
                                                tempRow["NUM_TEMP_PK_ID"] = drKace["num_temp_pk_id"];
                                                tempRow["NUM_RECORD_ID"] = drKace["num_temp_pk_id"];
                                                tempRow["amount_dr"] = drKace["invoice_amount_cr"];
                                            }
                                            //exportedDt.Rows.Add(tempRow);
                                            exportedDt.ImportRow(tempRow);
                                            //exportedDt.Merge(tempTable);
                                        }

                                    }

                                }
                            }
                            exportedDt.Columns.Remove("POL_POLICY_NUMBER");
                            if (exportedDt.Rows.Count > 0)
                            {                           
                                string currentDate = DateTime.Now.ToString("ddMMyyyy");
                                var fileName = $"AP_Feed_{currentDate}_003_PreProd.csv";                                
                                string csvPath = @streamPath + @fileName;

                                //define file server path
                                //string serverFilePath = @"\\192.168.222.89\Users\potenza\ECLAIM_FEEDFILE_UAT\AP_Generated_Preprod_Files\";
                                string fileserverfolder = $"{DateTime.Now.ToString("yyyyMM")}";
                                string Filepath = $"{DateTime.Now.ToString("yyyyMMdd")}";
                                string serverFilePath = @"\\192.168.222.89\Users\tcs\UAT_Feed Flies\" + @fileserverfolder + @"\" + @Filepath + @"\";

                                string uatServerFilePath = @serverFilePath + @fileName; // to create csv file with current date on file server path
                                var credentials = new NetworkCredential("asm@kbzms.com", "kbzms@2024"); //old pw = kbzms@2024
                                //string logFilePath = @serverFilePath + @"AP_Log_File.txt";
                                // to create log on file server path                         

                                
                                using (new NetworkConnection(@"\\192.168.222.89\Users\tcs\UAT_Feed Flies", credentials))
                                {
                                    if (!Directory.Exists(serverFilePath))
                                    {
                                        Directory.CreateDirectory(serverFilePath);
                                        Console.WriteLine("Directory created successfully in File server!");
                                    }
                                    File.Create(uatServerFilePath).Dispose();
                                    //File.Create(logFilePath).Dispose();
                                    try
                                    {
                                        using (XLWorkbook workbook = new XLWorkbook()) // excel file generating
                                        {
                                            workbook.Worksheets.Add(exportedDt, "AP_Feed");

                                            //string fullPath = Path.Combine(streamPath, fileName);                           

                                            try
                                            {

                                                var worksheet = workbook.Worksheet(1);

                                                // Save the workbook data as a CSV file
                                                using (var writer = new StreamWriter(csvPath))
                                                {
                                                    bool isFirstRow = true;
                                                    string line;
                                                    foreach (var row in worksheet.Rows())
                                                    {
                                                        var values = row.Cells().Select(cell => cell.IsEmpty() ? "" : cell.GetValue<string>().Trim());
                                                        if (isFirstRow)
                                                        {
                                                            line = string.Join(",", values);
                                                            isFirstRow = false;
                                                        }
                                                        else
                                                        {
                                                            line = string.Join(",", values.Select(value => $"\"{value}\""));
                                                        }
                                                        writer.WriteLine(line);
                                                    }
                                                }
                                                Console.WriteLine("Exporting excel...");

                                            }
                                            catch (Exception ex)
                                            {
                                                streamPath = streamPath + @"error.txt";
                                                Console.WriteLine("save csv error ...");
                                                using (StreamWriter streamWriter = new StreamWriter(streamPath, true))
                                                {
                                                    streamWriter.WriteLine($"{DateTime.Now.ToString()} - error message :  {ex.Message}");                                                    
                                                }
                                                //File.Copy(streamPath, logFilePath, true);
                                            }
                                        }

                                        File.Copy(csvPath, uatServerFilePath, true);

                                        Console.WriteLine("File uploaded to UAT folder successfully!");

                                        streamPath = streamPath + @"AP_Log_File.txt";

                                        using (StreamWriter streamWriter = new StreamWriter(streamPath, true))
                                        {
                                            Console.WriteLine("successful log...");
                                            streamWriter.WriteLine($"{DateTime.Now.ToString()} - Successfully generated AP_Feed_File on file path  {streamPath}");

                                            streamWriter.WriteLine($"{DateTime.Now.ToString()} - Successfully Uploaded AP_Feed_File on file server path  {uatServerFilePath}");

                                        }
                                        //File.Copy(streamPath, logFilePath, true);
                                    }
                                    catch (Exception ex)
                                    {
                                        using (StreamWriter streamWriter = new StreamWriter(streamPath, true))
                                        {
                                            streamWriter.WriteLine($"{DateTime.Now.ToString()} - error message :  {ex.Message}");
                                        }
                                        //File.Copy(streamPath, logFilePath, true);
                                        Console.WriteLine("An error occurred while uploading to UAT folder: " + ex.Message);
                                    }
                                }                                
                            }
                        }
                    }
                    catch (OracleException ex)
                    {
                        // Handle any errors that occur during the connection
                        streamPath = streamPath + @"error.txt";
                        Console.WriteLine("error when extract from oracle db ...");
                        using (StreamWriter streamWriter = new StreamWriter(streamPath, true))
                        {
                            streamWriter.WriteLine($"{DateTime.Now.ToString()} - OracleException: {ex.Message}") ;
                        }
                        conn.Close();                       
                    }
                }
            } 
        }
        private static DataTable GetKACEData()
        {
            DataTable dtKACE = new DataTable();
            string PostgreDB = "Host=10.70.2.87;Username=appsupport;Password=Passw0rd;Database=kbzms_preprod_db";
            //string PostgreDB = "Host=10.80.6.9;Username=appsupport;Password=Passw0rd;Database=kbzms-prod"; // production 
            using (var con = new NpgsqlConnection(PostgreDB))
            {
                try
                {
                    con.Open();
                    string sql = "select CONCAT(TO_CHAR(CURRENT_DATE, 'YYYYMMDD'),LPAD(CAST(ROW_NUMBER() OVER (ORDER BY inc.invoice_id) AS VARCHAR), 7, '0')) num_temp_pk_id,";
                    //sql += "CONCAT(TO_CHAR(CURRENT_DATE, 'YYYYMMDD'), LPAD(CAST(ROW_NUMBER() OVER (ORDER BY inc.invoice_id) AS VARCHAR), 7, '0'))  as num_record_id,";
                    sql += "c.claim_id,invoice_id,policy_no,submit_policy_number,Total_Amount-advance_amount as invoice_amount_cr,Total_Amount-advance_amount as base_ccy_amount,policy_holder,DATE(created_at) as Created_Date, Date(updated_At) as updated_date,inc.reg_dt as dat_due_date ,inc.claim_id,'KACE' as txt_source from ka_claim c inner join ka_claim_invoice inc on inc.claim_id = c.claim_id where  DATE(processed_date) = CURRENT_DATE order by invoice_id"; //CURRENT_DATE '06-Jan-2025'
                    var cmd = new NpgsqlCommand(sql, con);

                    NpgsqlDataReader reader = cmd.ExecuteReader();

                    dtKACE.Load(reader);
                    con.Close();

                    //XLWorkbook workbook = new XLWorkbook();
                    //workbook.Worksheets.Add(dtKACE, "WorksheetName");

                    //workbook.SaveAs("D:\\AP\\C# Project\\File write\\Output.xlsx");

                }
                catch (NpgsqlException ex)
                {
                    Console.WriteLine($"NpgsqlException: {ex.Message}");
                    con.Close();
                }                
            }
            return dtKACE;
        }
    }
}