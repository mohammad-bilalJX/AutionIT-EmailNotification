using System;
using System.IO;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Word = Microsoft.Office.Interop.Word;
using Excel = Microsoft.Office.Interop.Excel;
using Microsoft.Office.Interop.Word;
using DataTable = System.Data.DataTable;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using OfficeOpenXml.Drawing.Chart;
using System.Drawing;

namespace NotificationLibrary
{
    public class OpenXMLForDoc
    {
        public List<string> CreateDocument(DataSet ds)
        {
            string FileName = "";
            FileName = AppDomain.CurrentDomain.BaseDirectory + "temp" + ".xlsx";
            if (File.Exists(FileName)) File.Delete(FileName);
            FileInfo newFile = new FileInfo(FileName);
            string ReturnFilename = "";
            List<string> FileNameList= new List<string>();
            int SheetIndex = 1;
            for (int i = 0; i < ds.Tables.Count; i++)
            {
                if (ds.Tables.Count >=(i+3))
                {
                    ReturnFilename = "";
                    ReturnFilename= CreateDocDocument(ds.Tables[i], ds.Tables[i+ 1], ds.Tables[i+2], ds.Tables[i+3], FileName, newFile, SheetIndex);
                    i = i + 3;
                    SheetIndex = SheetIndex + 1;
                    FileNameList.Add(ReturnFilename);
                }
            }
            return FileNameList;
        }

        public string CreateDocDocument(DataTable dtSheetName, DataTable dtCurrentMonthData, DataTable dtNextMonthData,
            DataTable dtChatData, string FileName, FileInfo newFile, int SheetIndex)
        {
            //Create an instance for word app  
            Microsoft.Office.Interop.Word.Application winword = new Microsoft.Office.Interop.Word.Application();

            //Create a missing variable for missing value  
            object missing = System.Reflection.Missing.Value;


            //Create a new document  
            Microsoft.Office.Interop.Word.Document document =
                winword.Documents.Add(ref missing, ref missing, ref missing, ref missing);


            object filename= new object();
            try
            {
                DumpExcelForMonthlyReport(dtChatData, newFile, dtSheetName.Rows[0][0].ToString(), true);

                object oCollapseEnd = Word.WdCollapseDirection.wdCollapseEnd;
                object oPageBreak = Word.WdBreakType.wdPageBreak;
                string ReportMonthYear = dtSheetName.Rows[0][2].ToString();
                //wrdRng.Collapse(ref oCollapseEnd);
                //wrdRng.InsertBreak(ref oPageBreak);
                //wrdRng.Collapse(ref oCollapseEnd);
                //wrdRng.InsertAfter("We're now on page 2. Here's my chart:");
                //wrdRng.InsertParagraphAfter();


               
                //Set animation status for word application  
                //winword.ShowAnimation = false;


                //Set status for word application is to be visible or not.  
                winword.Visible = false;




                //  string Logofilename = @"d:\auctonitlogo.png";
                //Add the footers into the document  
                foreach (Microsoft.Office.Interop.Word.Section wordSection in document.Sections)
                {
                    //Get the footer range and add the footer details.  
                    Microsoft.Office.Interop.Word.Range footerRange = wordSection
                        .Footers[Microsoft.Office.Interop.Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].Range;


                    string strLogoImagepath = AppDomain.CurrentDomain.BaseDirectory + "logo.png";
                    Microsoft.Office.Interop.Word.Shape myShapeFoot = document.Shapes.AddPicture(strLogoImagepath,
                        false, true, Type.Missing, Type.Missing, Type.Missing, Type.Missing, footerRange);
                    myShapeFoot.WrapFormat.Type = WdWrapType.wdWrapBehind;
                    //  myShapeFoot.RelativeHorizontalPosition = Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionPage;
                    myShapeFoot.Left = 10;
                    // myShapeFoot.Height = 50;
                    myShapeFoot.Width = 165;
                    myShapeFoot.Height = 40;
                    // myShapeFoot.Width = 615;
                    // myShapeFoot.RelativeVerticalPosition = Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionPage;
                    myShapeFoot.Top = 685;
                    wordSection.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].PageNumbers.Add();

                }

                Microsoft.Office.Interop.Word.Paragraph top = document.Content.Paragraphs.Add(ref missing);
                top.Range.Bold = 10;
                top.Range.Font.Size = 22;
                top.Range.Font.Color = WdColor.wdColorDarkBlue;
                top.Range.Text = dtSheetName.Rows[0][1].ToString() + Environment.NewLine + Environment.NewLine +
                                 "Auction Services - " + ReportMonthYear;
                top.Range.InsertParagraphAfter();



                Microsoft.Office.Interop.Word.Paragraph SigNature = document.Content.Paragraphs.Add(ref missing);
                SigNature.Range.Bold = 10;
                SigNature.LineSpacingRule = WdLineSpacing.wdLineSpaceExactly;
                SigNature.LineSpacing = 0.8F;
                SigNature.Range.Font.Size = 17;
                SigNature.Range.Font.Color = WdColor.wdColorDarkBlue;
                SigNature.Range.Text = Environment.NewLine + Environment.NewLine + Environment.NewLine +
                                       Environment.NewLine + Environment.NewLine + Environment.NewLine +
                                       Environment.NewLine + Environment.NewLine + Environment.NewLine +
                                       Environment.NewLine + "iCom Analytics Limited " + Environment.NewLine +
                                       "New Delhi";
                SigNature.Range.InsertParagraphAfter();




                // Page Breack
                document.Words.Last.InsertBreak(Word.WdBreakType.wdPageBreak);

                Microsoft.Office.Interop.Word.Paragraph p4 = document.Content.Paragraphs.Add(ref missing);
                p4.Range.Bold = 10;
                p4.Range.Font.Size = 16;
                p4.Range.Text = "Operational Performance.";
                p4.Range.InsertParagraphAfter();


                Decimal SoldQty = 0;
                Decimal SoldTVRs = 0;
                Decimal NewBidder = 0;
                foreach (DataRow row in dtCurrentMonthData.Rows)
                {
                    if (row[0].ToString() == "Sold Qty. (MT)")
                    {
                        for (int i = 1; i < dtCurrentMonthData.Columns.Count; i++)
                        {
                            Decimal tempSoldQty = 0;
                            Decimal.TryParse(row[i].ToString(), out tempSoldQty);
                            SoldQty = SoldQty + tempSoldQty;
                        }
                    }

                    if (row[0].ToString() == "Sold TV (Rs.)")
                    {
                        for (int i = 1; i < dtCurrentMonthData.Columns.Count; i++)
                        {
                            Decimal tempSoldTVRs = 0;
                            Decimal.TryParse(row[i].ToString(), out tempSoldTVRs);
                            SoldTVRs = SoldTVRs + tempSoldTVRs;
                        }
                    }

                    if (row[0].ToString() == "New Bidders Added")
                    {
                        for (int i = 1; i < dtCurrentMonthData.Columns.Count; i++)
                        {
                            Decimal tempNewBidder = 0;
                            Decimal.TryParse(row[i].ToString(), out tempNewBidder);
                            NewBidder = NewBidder + tempNewBidder;
                        }
                    }
                }

                Microsoft.Office.Interop.Word.Paragraph p5 = document.Content.Paragraphs.Add(ref missing);
                p5.Range.Bold = 10;
                p5.Range.Font.Size = 12;
                p5.Range.Text = "In " + ReportMonthYear + " we conducted " +
                                (dtCurrentMonthData.Columns.Count - 1).ToString() + " auctions for you and sold " +
                                SoldQty.ToString() + " MT material for a transaction value of approx. Rs " +
                                SoldTVRs.ToString() + "."
                                + Environment.NewLine + "Four (" + NewBidder.ToString() +
                                ") new bidders were added last month.";
                p5.Range.InsertParagraphAfter();

                Microsoft.Office.Interop.Word.Paragraph paraOperationalPerformance =
                    document.Content.Paragraphs.Add(ref missing);
                Table t1 = document.Tables.Add(paraOperationalPerformance.Range, dtCurrentMonthData.Rows.Count + 1,
                    dtCurrentMonthData.Columns.Count, ref missing, ref missing);
                t1.Borders.Enable = 1;
                foreach (Row row in t1.Rows)
                {
                    if (row.Index == 1)
                    {
                        foreach (Cell cell in row.Cells)
                        {
                            //Header row  
                            cell.Range.Text = dtCurrentMonthData.Columns[cell.ColumnIndex - 1].ToString();
                            cell.Range.Font.Bold = 1;
                            //other format properties goes here  
                            cell.Range.Font.Name = "verdana";
                            cell.Range.Font.Size = 10;
                            //cell.Range.Font.ColorIndex = WdColorIndex.wdGray25;                              
                            cell.Shading.BackgroundPatternColor = WdColor.wdColorGray25;
                            //Center alignment for the Header cells  
                            cell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                            cell.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
                        }
                    }
                    else
                    {
                        DataRow dataRow = dtCurrentMonthData.Rows[row.Index - 2];
                        foreach (Cell cell in row.Cells)
                        {
                            //Header row  
                            if (cell.RowIndex <= 2)
                            {
                                cell.Range.Text = dataRow[cell.ColumnIndex - 1].ToString();
                                cell.Range.Font.Bold = 1;
                                //other format properties goes here  
                                cell.Range.Font.Name = "verdana";
                                cell.Range.Font.Size = 10;
                                //cell.Range.Font.ColorIndex = WdColorIndex.wdGray25;                              
                                cell.Shading.BackgroundPatternColor = WdColor.wdColorGray25;
                                //Center alignment for the Header cells  
                                cell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                                cell.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;

                            }
                            //Data row  
                            else
                            {
                                cell.Range.Text = dataRow[cell.ColumnIndex - 1].ToString();
                            }
                        }
                    }
                }

                // Page Breack
                document.Words.Last.InsertBreak(Word.WdBreakType.wdPageBreak);

                Microsoft.Office.Interop.Word.Paragraph p1 = document.Content.Paragraphs.Add(ref missing);
                p1.Range.Bold = 10;
                p1.Range.Font.Size = 16;
                p1.Range.Text = "Benchmark Prices";
                p1.Range.InsertParagraphAfter();


                Microsoft.Office.Interop.Word.Paragraph p2 = document.Content.Paragraphs.Add(ref missing);
                p2.Range.Bold = 10;
                p2.Range.Font.Size = 12;
                p2.Range.Text =
                    "Please see below prices of Heavy Melting Scrap and HR Coil in Mumbai through the month." +
                    Environment.NewLine;
                p2.Range.InsertParagraphAfter();


                string wbkName = FileName;

                Excel._Application xlApp = new Excel.Application();
                xlApp.Visible = false;
                Excel.Workbook workbook = xlApp.Workbooks.Open(wbkName);
                Excel.Worksheet worksheet = workbook.Sheets[SheetIndex];
                //Word._Application wdApp = new Word.Application();
                //wdApp.Visible = true;

                //Word.Document document = wdApp.Documents.Add();
                worksheet.Range["A1", "j15"].Copy();
                Microsoft.Office.Interop.Word.Paragraph p3 = document.Content.Paragraphs.Add(ref missing);

                //  p3.Range.Bold = 5;
                // p3.Range.Font.Size = 14;
                // p3.Range.Text = "Please see below prices of Heavy Melting Scrap and HR Coil in Mumbai through the month." + Environment.NewLine;
                p3.Range.PasteSpecial();

                // For realesing curent clipboard
                workbook.Application.CutCopyMode = Excel.XlCutCopyMode.xlCopy;
                // p3.Range().PasteSpecial();

                workbook.Close();
                xlApp.Quit();






                if (dtNextMonthData.Rows.Count > 0 && dtNextMonthData.Rows[0]["Auction Number"].ToString() != "No Auction Calendar Found")
                {
                    // Page Breack
                    document.Words.Last.InsertBreak(Word.WdBreakType.wdPageBreak);

                    DateTime CalDate = Convert.ToDateTime(dtNextMonthData.Rows[0]["Auction Date"].ToString());
                    Microsoft.Office.Interop.Word.Paragraph paraCalender = document.Content.Paragraphs.Add(ref missing);
                    paraCalender.Range.Bold = 10;
                    paraCalender.Range.Font.Size = 16;
                    paraCalender.Range.Text =
                        "Auction Calendar for " + CalDate.ToString("MMM yyyy") + Environment.NewLine;
                    Table t2 = document.Tables.Add(paraCalender.Range, dtNextMonthData.Rows.Count + 1,
                        dtNextMonthData.Columns.Count, ref missing, ref missing);
                    t2.Borders.Enable = 1;

                    foreach (Row row in t2.Rows)
                    {
                        if (row.Index == 1)
                        {
                            foreach (Cell cell in row.Cells)
                            {
                                //Header row  
                                cell.Range.Text = dtNextMonthData.Columns[cell.ColumnIndex - 1].ToString();
                                cell.Range.Font.Bold = 1;
                                //other format properties goes here  
                                cell.Range.Font.Name = "verdana";
                                cell.Range.Font.Size = 10;
                                //cell.Range.Font.ColorIndex = WdColorIndex.wdGray25;                              
                                cell.Shading.BackgroundPatternColor = WdColor.wdColorGray25;
                                //Center alignment for the Header cells  
                                cell.VerticalAlignment = WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                                cell.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
                            }
                        }

                        else
                        {
                            DataRow dataRow = dtNextMonthData.Rows[row.Index - 2];
                            foreach (Cell cell in row.Cells)
                            {
                                cell.Range.Text = dataRow[cell.ColumnIndex - 1].ToString();
                            }
                        }
                    }
                }
                else
                {
                    // Page Breack
                    document.Words.Last.InsertBreak(Word.WdBreakType.wdPageBreak);

                    Microsoft.Office.Interop.Word.Paragraph pNoAuctionFound = document.Content.Paragraphs.Add(ref missing);
                    pNoAuctionFound.Range.Bold = 10;
                    pNoAuctionFound.Range.Font.Size = 18;
                    pNoAuctionFound.Range.Text = "No Auction Calendar Found";
                    pNoAuctionFound.Range.InsertParagraphAfter();

                }

                // Page Breack
                document.Words.Last.InsertBreak(Word.WdBreakType.wdPageBreak);



                Microsoft.Office.Interop.Word.Paragraph pIndustry = document.Content.Paragraphs.Add(ref missing);
                pIndustry.Range.Bold = 10;
                pIndustry.Range.Font.Size = 18;
                pIndustry.Range.Text = "Industry News";
                pIndustry.Range.InsertParagraphAfter();


                string str = dtSheetName.Rows[0][3].ToString();
                StringBuilder strdata = new StringBuilder();
                var arrData = str.Split('\n');

                Microsoft.Office.Interop.Word.Paragraph pInformatic;

                foreach (var vardara in arrData)
                {
                    if (vardara.Length > 1)
                    {
                        pInformatic = document.Content.Paragraphs.Add(ref missing);
                        pInformatic.Range.Font.Size = 12;
                        pInformatic.Range.Text = vardara.Replace("\r", "").ToString();
                        Microsoft.Office.Interop.Word.Range prange = pInformatic.Range;
                        prange.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphJustify;
                        prange.ParagraphFormat.LeftIndent = 0;
                        prange.ParagraphFormat.LineSpacing = 15;
                        pInformatic.Range.InsertParagraphAfter();
                    }
                }


                Microsoft.Office.Interop.Word.Paragraph pIndustryFoot = document.Content.Paragraphs.Add(ref missing);
                pIndustryFoot.Range.Bold = 5;
                pIndustryFoot.Range.Font.Size = 16;
                pIndustryFoot.Range.Text = "Source – various online and offline publications";
                pIndustryFoot.Range.InsertParagraphAfter();


                // Microsoft.Office.Interop.Word.Document myWordDocument = winword.ActiveDocument;
                document.Activate();
                Microsoft.Office.Interop.Word.Range myRange =
                    winword.Selection.Range.GoTo(Word.WdGoToItem.wdGoToPage, Word.WdGoToItem.wdGoToPage, 1);
                string strImagepath = FileName = AppDomain.CurrentDomain.BaseDirectory + "BackgroundFrontPage.jpg";
                Microsoft.Office.Interop.Word.Shape myShape = document.Shapes.AddPicture(strImagepath, false, true,
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing, myRange);
                myShape.WrapFormat.Type = WdWrapType.wdWrapBehind;
                myShape.RelativeHorizontalPosition = Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionPage;
                myShape.Left = 0;
                myShape.Height = 800;
                myShape.Width = 615;
                myShape.RelativeVerticalPosition = Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionPage;
                myShape.Top = 0;


                filename = AppDomain.CurrentDomain.BaseDirectory +
                           dtSheetName.Rows[0][0].ToString().Replace(' ', '_').Trim() + ".docx";
                if (File.Exists(filename.ToString()))
                    File.Delete(filename.ToString());

                //Save the document  
                document.SaveAs2(ref filename);
                document.Close(WdSaveOptions.wdSaveChanges, ref missing, ref missing);
                winword.Quit(WdSaveOptions.wdSaveChanges, ref missing, ref missing);
                Console.WriteLine("Document created successfully !");
            }
            catch (Exception ex)
            {
                Console.WriteLine(ex.Message);
                //Save the document  
                document.SaveAs2(ref filename);
                document.Close(WdSaveOptions.wdSaveChanges, ref missing, ref missing);
                winword.Quit(WdSaveOptions.wdSaveChanges, ref missing, ref missing);
            }

            return filename.ToString();
        }




        private void DumpExcelForMonthlyReport(DataTable tbl, FileInfo filename, string sheetname, bool IsNewSheet)
        {
            using (ExcelPackage pck = new ExcelPackage(filename))
            {
                    ExcelWorksheet ws;
                    ws = pck.Workbook.Worksheets.Add(sheetname);
                    #region CurrentMonthData
                        ws.Cells["A10000"].LoadFromDataTable(tbl, true);

                        using (ExcelRange rng = ws.Cells[1, 1, 10000 + tbl.Rows.Count, 50])
                        {
                            rng.AutoFitColumns(10, 10);
                        }

                        

                        using (ExcelRange rng = ws.Cells[10000, 1, 10000 + tbl.Rows.Count, tbl.Columns.Count])
                        {
                            rng.Style.Font.Color.SetColor(Color.White);
                        }

                        //create a new piechart of type Line
                        ExcelLineChart lineChart = ws.Drawings.AddChart("lineChart", eChartType.Line) as ExcelLineChart;

                        //set the title
                        lineChart.Title.Text = "Market Report";

                        //create the ranges for the chart
                        var rangeLabel = ws.Cells[10000, 2, 10000, tbl.Columns.Count];

                        var range1 = ws.Cells["A1:A1"]; // fake initialization

                        for (int i = 0; i <= tbl.Rows.Count - 1; i++)
                        {
                            range1 = ws.Cells[10001 + i, 2, 10001 + i, tbl.Columns.Count];

                            lineChart.Series.Add(range1, rangeLabel);

                            lineChart.Series[i].Header = ws.Cells["A" + (10001 + i).ToString()].Value.ToString();
                        }

                        //position of the legend
                        lineChart.Legend.Position = eLegendPosition.Bottom;

                        //size of the chart
                        lineChart.SetSize(700, 275);

                        //add the chart at cell B11
                        lineChart.SetPosition(0, 0);//(0, 0, 0, 50);




                    #endregion

                  
                

                pck.Save();
            }
        }

    }
}
