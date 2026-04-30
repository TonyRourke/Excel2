using ClosedXML.Excel;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Office2016.Excel;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Wordprocessing;
using MyStuff;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.Json;
using System.Xml;

/*
 * args[0] - case
 * arsg[1] - input filename
 * args[2] - output filename
 * args[3] - number of rows to process
 * 
 */


/* From Full : Collect together the rows with the same Invoice Reference (Column B)
 *  Concatonate the 
 */

class ExcelAccess
{

    public string[] sheets_v1 = {
            "Instructions","Balancing","Expenditure Coding Structure","Income Coding Structure",
            "Expenditure Breakdown","Expenditure Coding","Income Coding","VAT Return","VAT 21","Summary","Income","Catering Activity",
            "Catering Costs","Catering %","Ind Cat - Recovery","Dir Cat - Recovery","Cap Ex","DTC","Pharma Dir","Pharma OH","Pharmacy - Recovery","OH %",
            "OH Recovery","PE Calc","VAT Anal - PE","PE - Restricted" };

    public string[] sheets_full = { "Full", "Sheet1", "V1", "V2" };

    public static void Main(string[] args)
    {
        int expectedArgs = 4;
        string[] argsv = new string[5];

        var ea = new ExcelAccess();

        try
        {
            if (args.Length == 0)
            {
                //look for a json file with the parameters in
                if (ea.ReadJson(argsv) == false)
                {
                    ea.keyboardinput(argsv);
                    if (ea.validateInput(argsv) == false)
                    {
                        Console.WriteLine("Please input filenames\n");
                        Environment.ExitCode = 1;   //error
                        return;
                    }
                }

                Console.WriteLine($"{argsv[0]}, {argsv[1]}, {argsv[2]} ");
            }

            else if (args.Length < expectedArgs)
            {
                Console.WriteLine("Please enter two filenamesnad the number of rows to process\n");
                Environment.ExitCode = 2;   //error
                return;
            }

            else if (args.Length > expectedArgs)
            {
                Console.WriteLine("Please enter only two filenames and the number of rows\n" + args[0] + args[1]);
                Environment.ExitCode = 3;   //error
                return;
            }

            if (args.Length >= expectedArgs)
            {
                argsv[0] = args[0];
                argsv[1] = args[1];
                argsv[2] = args[2];
            }
            if (args.Length > expectedArgs)
                argsv[3] = args[3];


            if (argsv[1].Contains(".xlsx") == false || argsv[2].Contains(".xlsx") == false)
            {
                Console.WriteLine("files must be '.xlsx' format\n");
                Environment.ExitCode = 4;   //error
                return;
            }

            int nRows = int.Parse(args[3]);
            switch (int.Parse(argsv[0]))
            {

                case 0:

                   // if (ea.ReadXLSSheets(argsv[1], argsv[2]))
                    {
                        ea.CutPasteClientData(argsv[1], argsv[2], nRows);
                        ea.GetSuppliers(argsv[2]);
                    }
                    break;

                case 1:
                    ea.WriteSheet(2, argsv[1], argsv[2], nRows);
                    ea.WriteSheet(3, argsv[1], argsv[2], nRows);
                    break;
            }
            
        }
        catch (Exception ex)
        {
            Console.WriteLine("My message " + ex.Message);
        }

        Environment.ExitCode = 0;       //success
    }

    private bool ReadXLSSheets(string filePath, string newfilePath)
    {
        bool foundSheet = false;
       

        try
        {
            Console.WriteLine(filePath + " Reading......");
            var wbook = new XLWorkbook(filePath);

            foreach (var ws in wbook.Worksheets)
            {
                foundSheet = false;

                foundSheet = sheets_full.Contains(ws.Name);
                if (foundSheet == false)
                {
                    Console.WriteLine("Version Error\n " + ws.Name + " does not appear in the list of allowed sheets");
                    return foundSheet;
                }

            }

            if (foundSheet == true)
            {
                WriteBlankSheets(newfilePath, sheets_full);
            }

            Console.WriteLine(filePath + " Done.");

        }
        catch (Exception ex)
        {
            Console.WriteLine(ex.Message);
        }

        return foundSheet;
    }

    private  bool validateInput(string[] args)
    {
        if (args.Length == 0)
            return false;
        if (args[0].Length == 0)
            return false;
        if (args[1].Length == 0)
            return false;
        if (args[2].Length == 0)
            return false;
        if (args[3].Length == 0)
            return false;

        return true;

    }


    public bool ReadJson(string[] args)
    {
        string filePath = "InputStrings.json";

        try
        {
            string jsonString = File.ReadAllText(filePath);
            InputStrings inputStrings = JsonSerializer.Deserialize<InputStrings>(jsonString);

            args[0] = inputStrings.inputfilename;
            args[1] = inputStrings.outputfilename;
            args[2] = inputStrings.sheetname;

            return true;
        }
        catch
        {
            return false;
        }
    }


    private bool keyboardinput(string[] argsv)
    {
        Console.WriteLine("Enter the full path and name of the input file : ");
        argsv[0] = Console.ReadLine();

        Console.WriteLine("Enter the full path and name of the output file : ");
        argsv[1] = Console.ReadLine();

        Console.WriteLine("Enter the name of the sheet to copy : ");
        argsv[2] = Console.ReadLine();

        return true;

    }
    

    private void WriteBlankSheets(string filePath, string[] sheets)
    {
        using var workbook = new XLWorkbook();
        workbook.Properties.Author = "Colbeck Brighton";
        try
        {
            foreach (string sheet in sheets)
            {
                // Add a blank WorkSheet
                Console.WriteLine("Found sheet " + sheet) ;

                var worksheet = workbook.AddWorksheet(sheet);
            }

            workbook.SaveAs(filePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine(ex.Message);
        }

    }

    private  void CutPasteClientData(string inFilePath, string outFilePath, int nRows)
    {
        Console.WriteLine(inFilePath + " Reading......to write to " + outFilePath + ".....");

        Stopwatch stopwatch = new Stopwatch();
        TimeSpan elapsedTime;

        int col = 1;
        int row = 1;
        int i = 0;
        int j = 0;
        try
        {
            stopwatch.Start();
            var inworkbook = new XLWorkbook(inFilePath);

            foreach (var ws in inworkbook.Worksheets)
            {
                if (ws.Name == sheets_full[0])
                {
                    Console.WriteLine($"{ws.Name} sheet to  {outFilePath} ...");
                    CutPasteSheetText(sheets_full[i++], outFilePath, ws, nRows);
                }
                
                elapsedTime = stopwatch.Elapsed;
                Console.WriteLine("Elapsed Time  : " + elapsedTime.TotalSeconds + " sec");

            }
        }
        catch (Exception ex)
        {
            Console.WriteLine(ex.Message);
        }
       
    }

    private void WriteSheet(int sheetNo,string inFilePath, string outFilePath, int nRows)
    {
        var inworkbook = new XLWorkbook(inFilePath);

        foreach (var ws in inworkbook.Worksheets)
        {
            if (ws.Name == sheets_full[sheetNo])
            {
                Console.WriteLine($"{ws.Name} sheet to  {outFilePath} ...");
                CutPasteSheetCell(sheets_full[sheetNo], outFilePath, ws, nRows);
            }
        }

    }

    private static void CutPasteSheetText(string sheetName, string outFilePath, IXLWorksheet ws, int nRows)
    {
        var outworkbook = new XLWorkbook(outFilePath);
        IXLWorksheet worksheet;
        Stopwatch stopwatch = new Stopwatch();
        TimeSpan elapsedTime;

        stopwatch.Start();

        try
        {
            outworkbook.TryGetWorksheet(sheetName, out worksheet);

            var Range = ws.RangeUsed();

            if (Range == null)
            {
                Console.WriteLine(ws.Name + " has Null range");
                return;
            }
            Console.WriteLine("Name : " + ws.Name + " Reading to ..." + "(" + ws.FirstRowUsed()!.RowNumber().ToString() + ", " + ws.FirstColumnUsed()!.ColumnNumber().ToString() + ")" + "(" + ws.LastRowUsed()!.RowNumber().ToString() + ", " + ws.LastColumnUsed()!.ColumnNumber().ToString() + ") " + Range.ToString());

            var firstCell = ws.FirstCellUsed();
            var lastCell = ws.LastCellUsed();


            int LastRow = nRows;
            if (LastRow == 0)
                LastRow = ws.LastRowUsed()!.RowNumber();
            else
                LastRow = ws.FirstRowUsed()!.RowNumber() + nRows;

            int RowOut = worksheet.FirstColumnUsed()!.FirstCellUsed().WorksheetRow().RowNumber();
             

            int increment = LastRow / 100;
            if (increment < 1)
                increment = 1;

            for (int cc = ws.FirstRowUsed()!.RowNumber(); cc < LastRow; cc += increment)
            {
                try
                {
                    
                    for (int dd = ws.FirstColumnUsed()!.ColumnNumber(); dd <= ws.LastColumnUsed()!.ColumnNumber(); dd++)
                    {
                        IXLCell Cell = ws.Cell(cc, dd);
                        worksheet.Cell(RowOut, dd).Value = Cell.Value;
                    }
                    RowOut++;

                    elapsedTime = stopwatch.Elapsed;
                    Console.WriteLine("Elapsed Time  : " + elapsedTime.TotalSeconds + " sec" + " Row " + cc.ToString());
                }
                catch (Exception ex)
                {
                    Console.WriteLine(ex.Message);
                }

            }

            outworkbook.SaveAs(outFilePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine(ex.Message);
        }

    }

    private static void CutPasteSheetCell (string sheetName, string outFilePath, IXLWorksheet ws, int nRows)
    {
        var outworkbook = new XLWorkbook(outFilePath);
        IXLWorksheet worksheet;
        Stopwatch stopwatch = new Stopwatch();
        TimeSpan elapsedTime;

        stopwatch.Start();

        try
        {
            outworkbook.TryGetWorksheet(sheetName, out worksheet);

            var Range = ws.RangeUsed();

            if (Range == null)
            {
                Console.WriteLine(ws.Name + " has Null range");
                return;
            }
            Console.WriteLine("Name : " + ws.Name + " Reading to ..." + "(" + ws.FirstRowUsed()!.RowNumber().ToString() + ", " + ws.FirstColumnUsed()!.ColumnNumber().ToString() + ")" + "(" + ws.LastRowUsed()!.RowNumber().ToString() + ", " + ws.LastColumnUsed()!.ColumnNumber().ToString() + ") " + Range.ToString());

            var firstCell = ws.FirstCellUsed();
            var lastCell = ws.LastCellUsed();


            int LastRow = nRows;
            if (LastRow == 0)
                LastRow = ws.LastRowUsed()!.RowNumber();
            else
                LastRow = ws.FirstRowUsed()!.RowNumber() + nRows;

            int increment = LastRow / 100;
            if (increment < 1)
                increment = 1;

            for (int cc = ws.FirstRowUsed()!.RowNumber(); cc < LastRow; cc += increment)
            {
                try
                {

                    var xCell = ws.Cell(cc, ws.FirstColumnUsed()!.ColumnNumber());
                    var yCell = ws.Cell(cc + increment, ws.LastColumnUsed()!.ColumnNumber());
                    var rngData = ws.Range(xCell, yCell);

                    rngData.CopyTo(worksheet.Cell(cc, ws.FirstColumnUsed()!.ColumnNumber()));

                    elapsedTime = stopwatch.Elapsed;
                    Console.WriteLine("Elapsed Time  : " + elapsedTime.TotalSeconds + " sec" + " Row " + cc.ToString());
                }
                catch (Exception ex)
                {
                    Console.WriteLine(ex.Message);
                }

            }

            outworkbook.SaveAs(outFilePath);

        }
        catch (Exception ex)
        {
            Console.WriteLine(ex.Message);
        }

    }

    private void CreateV1(string inputFilePath)
    {
        

    }

    private void CreateV2(string inputFilePath)
    {

    }
   
    private void GetSuppliers(string inputFilePath)
    {
        //create sheet1
        //read the client data and extract the supplier info from columns H and G and write to sheet1
        var workbook = new XLWorkbook(inputFilePath);
        IXLWorksheet wsFull;
        IXLWorksheet wssheet1;
        Stopwatch stopwatch = new Stopwatch();
        TimeSpan elapsedTime;
        string insheetname = "Full";
        string outsheetname = "sheet1";
        var SupplierInfo = new List<System.Tuple<string, string>>();


        stopwatch.Start();

        try
        {
            workbook.TryGetWorksheet(insheetname, out wsFull);
            workbook.TryGetWorksheet(outsheetname, out wssheet1);

            //wssheet1 = workbook.AddWorksheet(outsheetname);

            var Range = wsFull.RangeUsed();

            if (Range == null)
            {
                Console.WriteLine(wsFull.Name + " has Null range");
                return;
            }
            Console.WriteLine("Name : " + wsFull.Name + " Reading to ..." + "(" + wsFull.FirstRowUsed()!.RowNumber().ToString() + ", " + wsFull.FirstColumnUsed()!.ColumnNumber().ToString() + ")" + "(" + wsFull.LastRowUsed()!.RowNumber().ToString() + ", " + wsFull.LastColumnUsed()!.ColumnNumber().ToString() + ") " + Range.ToString());

            var firstCell = wsFull.FirstCellUsed();
            var lastCell = wsFull.LastCellUsed();

            int G = 7;
            int H = 8;
            int F = wsFull.Column("G").FirstCellUsed().WorksheetRow().RowNumber();//  .FirstRowUsed()!.RowNumber();
            int L = wsFull.Column("G").LastCellUsed().WorksheetRow().RowNumber();//  .FirstRowUsed()!.RowNumber();
            int R1 = F + 1;

            for (int cc = F + 1; cc < L; cc += 1)
            {
                //run through the Full sheet and read the supplier code (G) and name (H)

                string string1 = wsFull.Cell(cc,G).Value.ToString();
                string string2 = wsFull.Cell(cc,H).Value.ToString();
                System.Tuple<string, string> T1 = System.Tuple.Create(string1, string2);

                if (SupplierInfo.Contains(T1) == false)
                {
                    //put the SupplierInfo in columns A and B of sheet1
                    //wsFull G,H to wssheet1 A,B
                    wssheet1.Cell(R1, 1).Value = string1;
                    wssheet1.Cell(R1,2).Value = string2;
                    R1++;
                    SupplierInfo.Add(T1);
                }
            }

            SupplierInfo.Clear();

            //save the worksheet
            workbook.Save();

        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    private static void WriteXLS_CellStuff(string filePath, string sheetName, List<IXLCell>cellList)
    {
        try
        {

            using var workbook = new XLWorkbook(filePath);
            //  workbook.Properties.Modified = "Colbeck Brighton";

            int row = 1;
            int col = 1;

            // get the WorkSheet
            IXLWorksheet worksheet;
            workbook.TryGetWorksheet(sheetName, out worksheet); //workbook.AddWorksheet("Expenditure Coding Structure");

            // Add data and styles to the new worksheet
            foreach (var cell in cellList)
            {
                row = cell.WorksheetRow().RowNumber();
                col = cell.WorksheetColumn().ColumnNumber();
                cell.CopyTo(worksheet.Cell(row,col));
            }

            workbook.SaveAs(filePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine(ex.Message);
        }

    }

 

    private static void ReadXLS(string filePath, string newfilePath)
    {
        List<IXLCell> thisCellStuff = new List<IXLCell>();

        string[] sheets_v1 = {
            "Instructions","Balancing","Expenditure Coding Structure","Income Coding Structure",
            "Expenditure Breakdown","Expenditure Coding","Income Coding","VAT Return","VAT 21","Summary","Income","Catering Activity",
            "Catering Costs","Catering %","Ind Cat - Recovery","Dir Cat - Recovery","Cap Ex","DTC","Pharma Dir","Pharma OH","Pharmacy - Recovery","OH %",
            "OH Recovery","PE Calc","VAT Anal - PE","PE - Restricted" };

        try
        {
            var wbook = new XLWorkbook(filePath);

            foreach (var ws in wbook.Worksheets)
            {
                Console.WriteLine("Name : " + ws.Name);
                foreach (var row in ws.RowsUsed())
                {
                    foreach (var cell in row.CellsUsed())
                    {
                        thisCellStuff.Add(cell);

                        Console.Write(cell.Value.ToString() + "\t"); // Display cell values
                    }
                    Console.WriteLine();
                }

                //WriteXLS_ECS(newfilePath, ECS);
                WriteXLS_CellStuff(newfilePath, ws.Name, thisCellStuff);
                thisCellStuff.Clear();
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine(ex.Message);
        }

        Console.WriteLine("ALL DONE");
    }

    private static void xReadXLS(string filePath, string newfilePath)
    {
        List<ExpenditureCodingStructure> ECS = new List<ExpenditureCodingStructure>();
        List<ExpenditureBreakdown> EBD = new List<ExpenditureBreakdown>();
        List<IXLCell> thisCellStuff = new List<IXLCell>();

        string[] sheets_v1 = {
            "Instructions","Balancing","Expenditure Coding Structure","Income Coding Structure",
            "Expenditure Breakdown","Expenditure Coding","Income Coding","VAT Return","VAT 21","Summary","Income","Catering Activity",
            "Catering Costs","Catering %","Ind Cat - Recovery","Dir Cat - Recovery","Cap Ex","DTC","Pharma Dir","Pharma OH","Pharmacy - Recovery","OH %",
            "OH Recovery","PE Calc","VAT Anal - PE","PE - Restricted" };

        try
        {
            var wbook = new XLWorkbook(filePath);

            foreach (var ws in wbook.Worksheets)
            {
                Console.WriteLine("Name : " + ws.Name);

                if (ws.Name == sheets_v1[2])
                {
                    //ecsRoutine(ws, ECS);

                    foreach (var row in ws.RowsUsed())
                    {
                        foreach (var cell in row.CellsUsed())
                        {
                            thisCellStuff.Add(cell);

                            Console.Write(cell.Value.ToString() + "\t"); // Display cell values
                        }
                        Console.WriteLine();
                    }

                    //WriteXLS_ECS(newfilePath, ECS);
                    WriteXLS_CellStuff(newfilePath, ws.Name, thisCellStuff);
                    thisCellStuff.Clear();
                }

                if (ws.Name == sheets_v1[4])
                {
                    ebdRoutine(ws, EBD);

                    foreach (var row in ws.RowsUsed())
                    {
                        foreach (var cell in row.CellsUsed())
                        {
                            thisCellStuff.Add(cell);

                            if (cell.HasArrayFormula)
                            {
                                Console.Write(cell.FormulaA1.ToString() + " FORMULA 1 \t"); // Display cell values
                                Console.ReadLine();
                            }
                            if (cell.HasFormula)
                            {
                                Console.Write(cell.FormulaA1.ToString() + " FORMULA 2 \t"); // Display cell values
                               // Console.ReadLine();
                            }
                            if (cell.HasComment)
                            {
                                Console.Write(cell.GetComment().ToString() + " COMMENT \t"); // Display cell values
                                Console.ReadLine();
                            }

                            Console.Write(cell.Value.ToString() + "\t"); // Display cell values
                        }
                        Console.WriteLine();
                    }

                   // WriteXLS_EBD(newfilePath, EBD);
                    WriteXLS_CellStuff(newfilePath, ws.Name, thisCellStuff);
                    thisCellStuff.Clear();

                }

                Console.ReadLine();
            }

        }
        catch (Exception ex)
        {
            Console.WriteLine(ex.Message);
        }

        Console.WriteLine("ALL DONE");
    }

    private static void ecsRoutine(IXLWorksheet sheet, List<ExpenditureCodingStructure> ECS)
    {

        //read all the sheet information
        foreach (var row in sheet.RowsUsed())
        {
            //Console.Write(row.RowNumber + "\t");

            ExpenditureCodingStructure ecs = new ExpenditureCodingStructure
            {
                Expenditure = row.Cell(1).GetString(),
                Expenditure_Type = row.Cell(2).GetString(),
                Concatenate = row.Cell(3).GetString(),
                Expenditure_Code = row.Cell(4).GetString(),
                Comment = row.Cell(5).GetString()
            };

            ECS.Add(ecs);
        }
    }

    private static void ebdRoutine(IXLWorksheet sheet, List<ExpenditureBreakdown> EBD)
    {

        //read all the sheet information
        foreach (var row in sheet.RowsUsed())
        {
            //Console.Write(row.RowNumber + "\t");
            int cell = 1;

            ExpenditureBreakdown ebd = new ExpenditureBreakdown
            {
                CostCenterName = row.Cell(cell++).GetString(),
                AccountName = row.Cell(cell++).GetString(),
                Net = row.Cell(cell++).GetString(),
                VAT = row.Cell(cell++).GetString(),
                VATRecoveryPosition = row.Cell(cell++).GetString(),
                Activity = row.Cell(cell++).GetString(),
                Contracted_outServicesVATRecovery = row.Cell(cell++).GetString(),
                BusinessVATRecovered = row.Cell(cell++).GetString(),
                VATNotRevovered= row.Cell(cell++).GetString()

            };

            EBD.Add(ebd);
        }
    }

    //insert data into an existing file/sheet
    private static void WriteXLS_ECS(string filePath, List<ExpenditureCodingStructure> ECS)
    {
        try
        {

            using var workbook = new XLWorkbook(filePath);
            //  workbook.Properties.Modified = "Colbeck Brighton";

            int row = 1;
            int col = 1;

            // get the WorkSheet
            IXLWorksheet worksheet;
            workbook.TryGetWorksheet("Expenditure Coding Structure", out worksheet); //workbook.AddWorksheet("Expenditure Coding Structure");

            // Add data and styles to the new worksheet
            foreach (var ecs in ECS)
            {
                Console.WriteLine($"{ecs.Expenditure} - {ecs.Expenditure_Type} - {ecs.Concatenate} - {ecs.Expenditure_Code} - {ecs.Comment}");

                col = 1;

                worksheet.Cell(row, col++).Value = ecs.Expenditure;

                worksheet.Cell(row, col++).Value = ecs.Expenditure_Type;

                worksheet.Cell(row, col++).Value = ecs.Concatenate;

                worksheet.Cell(row, col++).Value = ecs.Expenditure_Code;

                worksheet.Cell(row, col++).Value = ecs.Comment;

                row++;    //next row
            }

            workbook.SaveAs(filePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine(ex.Message);
        }


    }

    private static void WriteXLS_EBD(string filePath, List<ExpenditureBreakdown> EBD)
    {
        try
        {

            using var workbook = new XLWorkbook(filePath);
            //  workbook.Properties.Modified = "Colbeck Brighton";

            int row = 1;
            int col = 1;

            // get the WorkSheet
            IXLWorksheet worksheet;
            workbook.TryGetWorksheet("Expenditure Breakdown", out worksheet); //workbook.AddWorksheet("Expenditure Coding Structure");

            // Add data and styles to the new worksheet
            foreach (var ebd in EBD)
            {
                Console.WriteLine($"{ebd.CostCenterName} - {ebd.AccountName} - {ebd.Net} - {ebd.VAT} - {ebd.VATRecoveryPosition} - {ebd.Activity} - {ebd.Contracted_outServicesVATRecovery} - {ebd.BusinessVATRecovered} - {ebd.VATNotRevovered}");

                col = 1;

                worksheet.Cell(row, col++).Value = ebd.CostCenterName;
                worksheet.Cell(row, col++).Value = ebd.AccountName;
                worksheet.Cell(row, col++).Value = ebd.Net;
                worksheet.Cell(row, col++).Value = ebd.VAT;
                worksheet.Cell(row, col++).Value = ebd.VATRecoveryPosition;
                worksheet.Cell(row, col++).Value = ebd.Activity;
                worksheet.Cell(row, col++).Value = ebd.Contracted_outServicesVATRecovery;
                worksheet.Cell(row, col++).Value = ebd.BusinessVATRecovered;
                worksheet.Cell(row, col++).Value = ebd.VATNotRevovered;

                row++;    //next row
            }

            workbook.SaveAs(filePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine(ex.Message);
        }


    }

}
