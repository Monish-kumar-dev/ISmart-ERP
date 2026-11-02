using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace SWOT_MFG
{
    class EmpClass
    {
            static string Code,Name;
            public static string Ecode;
            public static string EName
            {
                get
                {
                    return Code;

                }
                set
                {
                    Code = value;
                    Name = value;
                }
            }
        // 
    }
}
