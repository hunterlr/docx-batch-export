using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace WindowsFormsApplication1
{
    class cellClass
    {
        public int id = 0;
        public string title = "";
        public string time = "";
        public string area = "";
        public string web = "";
        public string webtype = "";
        public string author = "";
        public string wnum = "";
        public string rnum = "";
        public string incline = "";
        public string url = "";
        public string court = "";
        public string remark = "";
        public string content = "";
        public string warning = "";
        public int excelnum = 14;

        public string getexcelstr(int i)
        {
            switch (i)
            {
                case 0:
                    return title;
                case 1:
                    return remark;
                case 2:
                    return time;
                case 3:
                    return area;
                case 4:
                    return web;
                case 5:
                    return webtype;
                case 6:
                    return author;
                case 7:
                    return wnum;
                case  8:
                    return rnum;
                case 9:
                    return incline;
                case 10:
                    return url;
                case 11:
                    return "是";
                case 12:
                    return court;
                case 13:
                    return warning;
                default:
                    return "";
            }
        }
    }
}
