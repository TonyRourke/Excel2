using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace MyStuff
{
    internal class ExpenditureCodingStructure
    {
        public string Expenditure { get; set; }
        public string Expenditure_Type { get; set; }
        public string Concatenate { get; set; }
        public string Expenditure_Code { get; set; }
        public string Comment { get; set; }


    }

    internal class ExpenditureBreakdown
    {
        public string CostCenterName { get; set; }
        public string AccountName { get; set; }
        public string Net { get; set; }
        public string VAT { get; set; }
        public string VATRecoveryPosition { get; set; }
        public string Activity { get; set; }
        public string Contracted_outServicesVATRecovery { get; set; }
        public string BusinessVATRecovered { get; set; }
        public string VATNotRevovered { get; set; }
    }

    public class InputStrings
    { 
        public string inputfilename { get; set; }
        public string outputfilename { get; set; }
        public string sheetname { get; set; }

    }

}
