using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OBDII
{
    public class DiagnosticCode
    {
        private int _codeId;
        private string _codeName;
        private string _codeDescription;
        private string _codePossible;

        
        public int CodeId
        {
            get { return _codeId; }
            set { _codeId = value; }
        }

        public string CodeName
        {
            get { return _codeName; }
            set { _codeName = value; }
        }

        public string CodeDescription
        {
            get { return _codeDescription; }
            set { _codeDescription = value; }
        }

        public string CodePossible
        {
            get { return _codePossible; }
            set { _codePossible = value; }
        }

        public DiagnosticCode()
        {
            _codeId = -1;
            _codeName = "";
            _codeDescription = "";
            _codePossible = "";
        }

    }
}
