using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace WindowsFormsApplication1
{
    class regCellString
    {
        public static string id = @"[\d]+";
        public static string title = @"[\d]+、\s标题：";
        public static string time = @"发布时间：";
        public static string area = @"所属地区：";
        public static string web = @"来源网站：";
        public static string webtype = @"媒体类型：";
        public static string author = @"作者：";
        public static string wnum = @"访问数：";
        public static string rnum = @"回复数：";
        public static string incline = @"正负倾向：";
        public static string url = @"原文链接：";
        public static string court = @"涉及法院：";
        public static string remark = @"摘要：";
        public static string content = @"(\{\{\{p\}\}\})?正文：[\s\S]*?(\{\{\{p\}\}\})?";
        public static string warning = @"舆情预警：";
    }
}
