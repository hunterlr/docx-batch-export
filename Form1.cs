using NPOI.HSSF.UserModel;
using NPOI.OpenXmlFormats.Wordprocessing;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;


namespace WindowsFormsApplication1
{
    public partial class Form1 : Form
    {

        List<cellClass> celllist = new List<cellClass>();
        cellClass tmpcellClass = new cellClass();
        ToolTip tp = new ToolTip();
        string alltitle = "";
        string alltime = "";
        bool isableadd = false;
        string tempxlsx = "./temp.xlsx";
        string tempalldocx = "./tempall.docx";
        string tempalldocx2 = "./tempall_2.docx";
        string tempcdocx = "./tempc.docx";
        string ttime = "";
        //int filesnum = 0;
        int process = 0;
        int processall = 0;

        private BackgroundWorker m_BackgroundWorker;
        public Form1()
        {
            InitializeComponent();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            OpenFileDialog srcDiaglog = new OpenFileDialog();
            srcDiaglog.Multiselect = true;
            srcDiaglog.Filter = "word2007文件|*.docx";
            if (srcDiaglog.ShowDialog() == DialogResult.OK)
            {
                //srcTextbox.Text = srcDiaglog.FileName;
                //srcTextbox.ForeColor = SystemColors.InfoText;

                foreach (string filename in srcDiaglog.FileNames)
                {
                    if (!srcTextboxs.Items.Contains(filename))
                        srcTextboxs.Items.Add(filename);
                }
                //srcTextboxs
            }

        }

        private void button2_Click(object sender, EventArgs e)
        {
            FolderBrowserDialog folderDialog = new FolderBrowserDialog();
            if (folderDialog.ShowDialog() == DialogResult.OK)
            {
                folderTextbox.Text = folderDialog.SelectedPath;
                folderTextbox.ForeColor = SystemColors.InfoText;
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {

            //button3.Text = "正在导出文件...";
            //button3.Visible = false;
            if (srcTextboxs.Items.Count == 0)
            {
                MessageBox.Show("请选择要导入的docx文件");
                return;
            }
            if (folderTextbox.Text == "选择导出文件夹")
            {
                MessageBox.Show("请选择选择导出文件夹");
                return;
            }

            m_BackgroundWorker = new BackgroundWorker(); // 实例化后台对象

            m_BackgroundWorker.WorkerReportsProgress = true; // 设置可以通告进度
            m_BackgroundWorker.WorkerSupportsCancellation = false; // 设置可以取消

            m_BackgroundWorker.DoWork += new DoWorkEventHandler(DoWork);
            m_BackgroundWorker.ProgressChanged += new ProgressChangedEventHandler(UpdateProgress);
            m_BackgroundWorker.RunWorkerCompleted += new RunWorkerCompletedEventHandler(CompletedWork);
            m_BackgroundWorker.RunWorkerAsync(this);



            //MessageBox.Show("ok");
        }

        private void DoWork(object sender, DoWorkEventArgs e)
        {
            try
            {
                BackgroundWorker bw = sender as BackgroundWorker;
                readfiles();
                processall = celllist.Count + 2;
                writefile(bw);
            }
            catch (Exception ex)
            {
                endhandle();
                MessageBox.Show(ex.ToString());
            }
        }
        void UpdateProgress(object sender, ProgressChangedEventArgs e)
        {
            int progress = e.ProgressPercentage;
            label2.Visible = true;
            label2.Text = "正在导出文件" + process + "/" + processall;
        }


        void CompletedWork(object sender, RunWorkerCompletedEventArgs e)
        {
            endhandle();
        }

        private void endhandle()
        {
            celllist = new List<cellClass>();
            tmpcellClass = new cellClass();
            isableadd = false;
            alltitle = "";
            alltime = "";
            //srcTextbox.Text = "选择文件";
            //srcTextbox.ForeColor = SystemColors.GrayText;
            folderTextbox.Text = "选择导出文件夹";
            folderTextbox.ForeColor = SystemColors.GrayText;
            srcTextboxs.Items.Clear();
            //button3.Text = "导出";
            //button3.Visible = true;
            process = 0;
            processall = 0;
            label2.Visible = false;
        }

        private void readfiles()
        {
            for (int i = 0; i < srcTextboxs.Items.Count; i++)
            {
                readfile(srcTextboxs.Items[i].ToString());
            }

            //celllist.Sort((x, y) =>
            //{
            //    int value = x.id.CompareTo(y.id);
            //    return value;
            //});

        }

        private void readfile(string path)
        {
            using (FileStream stream = File.OpenRead(path))
            {
                NPOI.XWPF.UserModel.XWPFDocument doc = new NPOI.XWPF.UserModel.XWPFDocument(stream);

                var tables = doc.Tables;

                foreach (var table in tables)    //遍历表格
                {
                    foreach (var row in table.Rows)    //遍历行  
                    {
                        foreach (NPOI.XWPF.UserModel.XWPFTableCell cell in row.GetTableCells())
                        {
                            string tmp = "";
                            if (cell.Paragraphs.Count > 1)
                            {
                                foreach (var para in cell.Paragraphs)
                                {
                                    string text = para.ParagraphText;
                                    //处理段落      
                                    //sb.Append(text + ",");
                                    tmp = tmp + "{{{p}}}" + text;
                                }
                            }
                            else
                            {
                                tmp = cell.GetText();
                            }

                            //string 

                            handletmpstr(tmp);
                        }
                    }
                }
                if (!celllist.Contains(tmpcellClass))
                {
                    celllist.Add(tmpcellClass);
                    tmpcellClass = new cellClass();
                }
                stream.Close();
                isableadd = false;
            }
        }


        private bool handletmpstr(string tmp)
        {
            if (Regex.IsMatch(tmp, @"[0-9]{8}[早|午|晚]报"))
            {
                if (alltitle == "")
                {
                    alltitle = tmp;
                    alltime = getalltime();
                }
                else
                {
                    if (alltitle != tmp)
                    {
                        throw new Exception("文件标题不同");
                    }
                }
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.title))
            {
                if (isableadd == true)
                {
                    celllist.Add(tmpcellClass);
                    tmpcellClass = new cellClass();
                }

                tmpcellClass.title = Regex.Replace(tmp, regCellString.title, "").Trim();
                //tmpcellClass.id = int.Parse(Regex.Replace(tmp, regCellString.id, "").Trim());
                tmpcellClass.id = int.Parse(Regex.Match(tmp, regCellString.id).ToString().Trim());
                isableadd = true;
                return true;

            }
            if (isableadd == false)
                return true;
            if (Regex.IsMatch(tmp, regCellString.time))
            {
                tmpcellClass.time = Regex.Replace(tmp, regCellString.time, "");
                tmpcellClass.time = tmpcellClass.time.Substring(0, tmpcellClass.time.LastIndexOf(":")).Trim();
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.area))
            {
                tmpcellClass.area = Regex.Replace(tmp, regCellString.area, "").Trim();
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.web))
            {
                tmpcellClass.web = Regex.Replace(tmp, regCellString.web, "").Split('-')[0].Trim();
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.webtype))
            {
                tmpcellClass.webtype = Regex.Replace(tmp, regCellString.webtype, "").Trim();
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.author))
            {
                tmpcellClass.author = Regex.Replace(tmp, regCellString.author, "").Trim();
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.wnum))
            {
                tmpcellClass.wnum = Regex.Replace(tmp, regCellString.wnum, "").Trim();
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.rnum))
            {
                tmpcellClass.rnum = Regex.Replace(tmp, regCellString.rnum, "").Trim();
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.incline))
            {
                tmpcellClass.incline = Regex.Replace(tmp, regCellString.incline, "").Trim();
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.url))
            {
                tmpcellClass.url = Regex.Replace(tmp, regCellString.url, "").Trim();
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.court))
            {
                tmpcellClass.court = Regex.Replace(tmp, regCellString.court, "").Trim();
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.warning))
            {
                tmpcellClass.warning = Regex.Replace(tmp, regCellString.warning, "").Trim();
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.remark))
            {
                tmpcellClass.remark = Regex.Replace(tmp, regCellString.remark, "").Trim();
                return true;
            }
            if (Regex.IsMatch(tmp, regCellString.content))
            {
                tmpcellClass.content = Regex.Replace(tmp, regCellString.content, "{{{p}}}").Trim();
                return true;
            }
            return true;

        }

        private void writefile(BackgroundWorker bw)
        {
            //MessageBox.Show(celllist.ToString());
            string path = folderTextbox.Text;
            if (!Directory.Exists(path))
            {
                Directory.CreateDirectory(path);
            }
            if (!Directory.Exists(path + "/" + ttime))
            {
                Directory.CreateDirectory(path + "/" + ttime);
            }
            createexcel(path + "/" + ttime);

            process += 1;
            bw.ReportProgress(process);
            createwordall(path + "/" + ttime);
            createwordall2(path + "/" + ttime);
            process += 1;
            bw.ReportProgress(process);
            createwordc(bw, path + "/" + ttime);

            // //创建工作薄
            //HSSFWorkbook wk = new HSSFWorkbook();
            ////创建一个名称为mySheet的表
            //ISheet tb = wk.CreateSheet("mySheet"); 
            ////创建一行，此行为第二行
            //IRow row = tb.CreateRow(1);                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         
            //for (int i = 0; i < 20; i++)    
            //{
            //    ICell cell = row.CreateCell(i);  //在第二行中创建单元格
            //    cell.SetCellValue(i);//循环往第二行的单元格中添加数据
            //}
            //using (FileStream fs = File.OpenWrite(@"D:/myxls.xls")) //打开一个xls文件，如果没有则自行创建，如果存在myxls.xls文件则在创建是不要打开该文件！
            //{
            //    wk.Write(fs);   //向打开的这个xls文件中写入mySheet表并保存。
            //    MessageBox.Show("提示：创建成功！");
            //}
            MessageBox.Show("导出成功！");
            return;
        }

        private void createexcel(string path)
        {
            //生成excel
            string tempPath = tempxlsx;
            XSSFWorkbook wk = null;
            using (FileStream fs = File.Open(tempPath, FileMode.Open,
            FileAccess.Read))
            {
                //把xls文件读入workbook变量里，之后就可以关闭了  
                wk = new XSSFWorkbook(fs);
                fs.Close();
            }
            ISheet sheet1 = wk.GetSheetAt(0);
            ISheet sheet2 = wk.GetSheetAt(1);
            int i = 0;
            foreach (var cellc in celllist)
            {
                IRow row = sheet1.CreateRow(i + 1);
                IRow row2 = sheet2.CreateRow(i + 1);
                row.Height = 60 * 20;
                row2.Height = 60 * 20;
                for (int j = 0; j < cellc.excelnum; j++)
                {
                    string tmpvalue = cellc.getexcelstr(j);
                    ICell cell = row.CreateCell(j);
                    IFont cellfont = wk.CreateFont();
                    cellfont.FontHeight = 14;
                    cellfont.FontName = "宋体";

                    ICellStyle cellstyle = wk.CreateCellStyle();
                    IDataFormat dataformat = wk.CreateDataFormat();
                    cellstyle.SetFont(cellfont);
                    cellstyle.BorderTop = cellstyle.BorderRight = cellstyle.BorderLeft = cellstyle.BorderBottom = NPOI.SS.UserModel.BorderStyle.Thin;
                    if (j == 0 || j == 1 || j == 10)
                    {
                        cellstyle.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Left;
                    }
                    else
                    {
                        cellstyle.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Center;
                    }


                    if (j == 10)
                    {
                        cellfont.Color = NPOI.HSSF.Util.HSSFColor.Blue.Index;
                        cellfont.Underline = FontUnderlineType.Single;
                        XSSFHyperlink link = new XSSFHyperlink(HyperlinkType.Url);
                        link.Address = cellc.getexcelstr(j);
                        cell.Hyperlink = link;

                    }

                    cellstyle.VerticalAlignment = VerticalAlignment.Center;
                    cellstyle.WrapText = true;
                    cell.CellStyle = cellstyle;
                    if (j == 2)
                    {
                        //tmpvalue = tmpvalue.Replace("-", "/");
                        //tmpvalue += ":00";
                        DateTime dt = DateTime.ParseExact(tmpvalue, "yyyy-M-d HH:mm", System.Globalization.CultureInfo.InvariantCulture);
                        cell.SetCellValue(dt);
                        cellstyle.DataFormat = dataformat.GetFormat("yyyy/MM/dd HH:mm:ss");
                    }
                    else
                    {
                        cell.SetCellValue(tmpvalue);
                    }




                }
                for (int k = 0; k < 2; k++)
                {
                    ICell cell = row2.CreateCell(k);
                    IFont cellfont = wk.CreateFont();
                    cellfont.FontHeight = 14;
                    cellfont.FontName = "宋体";
                    ICellStyle cellstyle = wk.CreateCellStyle();
                    cellstyle.SetFont(cellfont);
                    cellstyle.BorderTop = cellstyle.BorderRight = cellstyle.BorderLeft = cellstyle.BorderBottom = NPOI.SS.UserModel.BorderStyle.Thin;
                    cellstyle.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Left;
                    cellstyle.VerticalAlignment = VerticalAlignment.Center;
                    cellstyle.WrapText = true;
                    cell.CellStyle = cellstyle;
                    if (k == 0)
                    {
                        cell.SetCellValue(cellc.title + ".docx");
                    }
                }
                i++;
            }






            using (FileStream fs = File.OpenWrite(path + @"/最高执行指挥中心首页舆情信息" + alltitle + ".xlsx")) //打开一个xls文件，如果没有则自行创建，如果存在myxls.xls文件则在创建是不要打开该文件！
            {
                wk.Write(fs);   //向打开的这个xls文件中写入mySheet表并保存。

            }
        }

        private void createwordall(string path)
        {
            string filePath = tempalldocx;
            FileStream fs = File.OpenRead(filePath);
            NPOI.XWPF.UserModel.XWPFDocument doc = new NPOI.XWPF.UserModel.XWPFDocument(fs);
            fs.Close();

            var cc = celllistfliter();

            foreach (var para in doc.Paragraphs)
            {
                ReplaceKey(doc, para, cc.Count);
            }

            var table = doc.Tables[0];

            int i = 0;
            foreach (var cellc in cc)
            {

                NPOI.XWPF.UserModel.XWPFTableRow m_Row = table.CreateRow();
                m_Row.GetCTRow().AddNewTrPr().AddNewTrHeight().val = (ulong)426;

                setcelltextstyle(m_Row.GetCell(0), (i + 1).ToString(), NPOI.XWPF.UserModel.ParagraphAlignment.CENTER);
                setcelltextstyle(m_Row.GetCell(1), cellc.title, NPOI.XWPF.UserModel.ParagraphAlignment.LEFT);
                setcelltextstyle(m_Row.GetCell(2), cellc.area, NPOI.XWPF.UserModel.ParagraphAlignment.CENTER);
                setcelltextstyle(m_Row.GetCell(3), cellc.court, NPOI.XWPF.UserModel.ParagraphAlignment.CENTER);
                setcelltextstyle(m_Row.GetCell(4), cellc.warning, NPOI.XWPF.UserModel.ParagraphAlignment.CENTER);
                setcelltextstyle(m_Row.GetCell(5), cellc.time, NPOI.XWPF.UserModel.ParagraphAlignment.CENTER);
                i++;
            }
            int j = 0;
            foreach (var cellc in cc)
            {

                createp((j + 1) + "." + cellc.title, 0, doc);
                createp(cellc.url, 0, doc, cellc.url);
                createp(cellc.remark, Indentation("宋体", 21, 2, FontStyle.Regular), doc);
                createp("", 0, doc);
                j++;
            }

            createp("", 0, doc);
            createp("", 0, doc);
            createp("", 0, doc);

            using (FileStream fsc = File.OpenWrite(path + "/" + alltitle + "_执行舆情监测.docx"))
            {
                doc.Write(fsc);
                fsc.Close();
            }
        }


        private void createwordall2(string path)
        {
            string filePath = tempalldocx2;
            FileStream fs = File.OpenRead(filePath);
            NPOI.XWPF.UserModel.XWPFDocument doc = new NPOI.XWPF.UserModel.XWPFDocument(fs);
            fs.Close();

            var cc = celllistfliter();

            int inline1 = celllist.Count(x => x.incline == "正面");
            int inline0 = celllist.Count(x => x.incline == "中性");

            foreach (var para in doc.Paragraphs)
            {
                ReplaceKey(doc, para, inline1, inline0);
            }


            var table = doc.Tables[0];
            //NPOI.XWPF.UserModel.XWPFTableRow m_Row = table.CreateRow();

            foreach (var row in table.Rows)
            {
                int inline1_0 = celllist.Count(x => x.incline == "正面" && x.area == row.GetCell(0).GetText());
                if (inline1_0 > 0)
                    setcelltextstyle(row.GetCell(1), inline1_0.ToString(), NPOI.XWPF.UserModel.ParagraphAlignment.CENTER, "#FF0000");
                int inline0_0 = celllist.Count(x => x.incline == "中性" && x.area == row.GetCell(0).GetText());
                if (inline0_0 > 0)
                    setcelltextstyle(row.GetCell(2), inline0_0.ToString(), NPOI.XWPF.UserModel.ParagraphAlignment.CENTER, "#FF0000");
                int inline1_1 = celllist.Count(x => x.incline == "正面" && x.area == row.GetCell(3).GetText());
                if (inline1_1 > 0)
                    setcelltextstyle(row.GetCell(4), inline1_1.ToString(), NPOI.XWPF.UserModel.ParagraphAlignment.CENTER, "#FF0000");
                int inline0_1 = celllist.Count(x => x.incline == "中性" && x.area == row.GetCell(3).GetText());
                if (inline0_1 > 0)
                    setcelltextstyle(row.GetCell(5), inline0_1.ToString(), NPOI.XWPF.UserModel.ParagraphAlignment.CENTER, "#FF0000");
            }



            using (FileStream fsc = File.OpenWrite(path + "/" + alltitle + "_执行舆情监测_2.docx"))
            {
                doc.Write(fsc);
                fsc.Close();
            }
        }


        private void createwordc(BackgroundWorker bw, string path)
        {
            string filePath = tempcdocx;

            foreach (var cellc in celllist)
            {
                FileStream fs = File.OpenRead(filePath);
                NPOI.XWPF.UserModel.XWPFDocument doc = new NPOI.XWPF.UserModel.XWPFDocument(fs);
                fs.Close();
                var tmp = doc;
                foreach (var para in tmp.Paragraphs)
                {
                    ReplaceKey(tmp, para, cellc);
                }
                if (cellc.content.Contains(@"{{{p}}}"))
                {
                    string[] strc = Regex.Split(cellc.content, @"\{\{\{p\}\}\}", RegexOptions.IgnoreCase);
                    for (int j = 1; j < strc.Length; j++)
                    {
                        NPOI.OpenXmlFormats.Wordprocessing.CT_P m_p = tmp.Document.body.AddNewP();
                        //段间距360为1.5倍
                        m_p.AddNewPPr().AddNewSpacing().line = "360";

                        m_p.AddNewPPr().AddNewSpacing().lineRule = NPOI.OpenXmlFormats.Wordprocessing.ST_LineSpacingRule.auto;

                        NPOI.XWPF.UserModel.XWPFParagraph gp = new NPOI.XWPF.UserModel.XWPFParagraph(m_p, tmp);
                        gp.IndentationFirstLine = Indentation("宋体", 24, 2, FontStyle.Regular);//首行缩进


                        NPOI.XWPF.UserModel.XWPFRun xr = gp.CreateRun();
                        //xr.GetCTR().AddNewRPr().AddNewRFonts().eastAsia = "宋体";
                        xr.FontFamily = "宋体";
                        xr.FontSize = 12;
                        xr.SetText(strc[j]);
                    }
                }


                try
                {
                    using (FileStream fsc = File.OpenWrite(path + "/" + cellc.title + ".docx"))
                    {
                        tmp.Write(fsc);
                        fsc.Close();
                        process += 1;
                        bw.ReportProgress(process);
                    }
                }
                catch (Exception ex)
                {
                    string filepath = path + "/" + cellc.title + ".docx";
                    throw new Exception("无法创建文件：" + filepath);
                }

            }

        }

        private void ReplaceKey(NPOI.XWPF.UserModel.XWPFDocument tmp, NPOI.XWPF.UserModel.XWPFParagraph para, cellClass cellc)
        {
            string text = para.ParagraphText;
            var runs = para.Runs;

            for (int i = 0; i < runs.Count; i++)
            {
                var run = runs[i];
                text = run.ToString();

                text = text.Replace(@"{{{title}}}", cellc.title);
                text = text.Replace(@"{{{time}}}", cellc.time);
                text = text.Replace(@"{{{url}}}", cellc.url);

                runs[i].SetText(text, 0);


            }
        }

        private void ReplaceKey(NPOI.XWPF.UserModel.XWPFDocument tmp, NPOI.XWPF.UserModel.XWPFParagraph para, int num)
        {
            string text = para.ParagraphText;
            var runs = para.Runs;

            for (int i = 0; i < runs.Count; i++)
            {
                var run = runs[i];
                text = run.ToString();

                text = text.Replace(@"{{{allname}}}", alltitle + "_执行舆情监测");
                text = text.Replace(@"{{{alltime}}}", alltime);
                text = text.Replace(@"{{{allnum}}}", num.ToString());

                runs[i].SetText(text, 0);

            }
        }

        private void ReplaceKey(NPOI.XWPF.UserModel.XWPFDocument tmp, NPOI.XWPF.UserModel.XWPFParagraph para, int inline1, int inline0)
        {
            string text = para.ParagraphText;
            var runs = para.Runs;

            for (int i = 0; i < runs.Count; i++)
            {
                var run = runs[i];
                text = run.ToString();

                text = text.Replace(@"{{{inline_1}}}", inline1.ToString());
                text = text.Replace(@"{{{inline_0}}}", inline0.ToString());

                runs[i].SetText(text, 0);

            }
        }

        private void setcelltextstyle(NPOI.XWPF.UserModel.XWPFTableCell cell, string text, NPOI.XWPF.UserModel.ParagraphAlignment pa)
        {
            cell.GetCTTc().AddNewTcPr().AddNewVAlign().val = ST_VerticalJc.center;
            //cell0.GetCTTc().AddNewP().AddNewPPr().AddNewJc().val = ST_Jc.center;
            NPOI.XWPF.UserModel.XWPFDocument tmp = new NPOI.XWPF.UserModel.XWPFDocument();
            NPOI.XWPF.UserModel.XWPFParagraph p0 = tmp.CreateParagraph();
            p0.Alignment = pa;
            NPOI.XWPF.UserModel.XWPFRun r0 = p0.CreateRun();
            r0.SetText(text);
            cell.SetParagraph(p0);
        }


        private void setcelltextstyle(NPOI.XWPF.UserModel.XWPFTableCell cell, string text, NPOI.XWPF.UserModel.ParagraphAlignment pa, string color)
        {
            cell.GetCTTc().AddNewTcPr().AddNewVAlign().val = ST_VerticalJc.center;
            //cell.GetCTTc().AddNewRPr().AddNewColor().val = ST_VerticalJc.center;
            //cell0.GetCTTc().AddNewP().AddNewPPr().AddNewJc().val = ST_Jc.center;
            NPOI.XWPF.UserModel.XWPFDocument tmp = new NPOI.XWPF.UserModel.XWPFDocument();
            NPOI.XWPF.UserModel.XWPFParagraph p0 = tmp.CreateParagraph();
            p0.Alignment = pa;
            NPOI.XWPF.UserModel.XWPFRun r0 = p0.CreateRun();
            r0.GetCTR().AddNewRPr().AddNewB().val = true;//字体颜色
            r0.GetCTR().AddNewRPr().AddNewColor().val = color;//字体颜色
            r0.SetText(text);
            cell.SetParagraph(p0);
        }

        private void createp(string text, int indentation, NPOI.XWPF.UserModel.XWPFDocument doc, string link = "")
        {
            NPOI.OpenXmlFormats.Wordprocessing.CT_P m_p = doc.Document.body.AddNewP();

            //段间距360为1.5倍
            m_p.AddNewPPr().AddNewSpacing().line = "360";

            m_p.AddNewPPr().AddNewSpacing().lineRule = NPOI.OpenXmlFormats.Wordprocessing.ST_LineSpacingRule.auto;

            NPOI.XWPF.UserModel.XWPFParagraph gp = new NPOI.XWPF.UserModel.XWPFParagraph(m_p, doc);

            gp.IndentationFirstLine = indentation;//首行缩进


            NPOI.XWPF.UserModel.XWPFRun xr = gp.CreateRun();
            xr.GetCTR().AddNewRPr().AddNewRFonts().eastAsia = "宋体";

            xr.SetText(text);
            if (link != "")
            {
                //NPOI.XWPF.UserModel.XWPFStyles m_styles = doc.CreateStyles();
                //CT_Style m_ctstyle = new CT_Style();
                //m_ctstyle.link = new CT_String();
                //m_ctstyle.link.val = link;


            }


        }
        protected int Indentation(String fontname, int fontsize, int Indentationfonts, FontStyle fs)
        {
            //字显示宽度，用于段首行缩进

            //字号与fontsize关系
            //初号（0号）=84，小初=72，1号=52，2号=44，小2=36，3号=32，小3=30，4号=28，
            //小4=24，5号=21，小5=18，6号=15，小6=13，7号=11，8号=10

            Graphics m_tmpGr = this.CreateGraphics();
            m_tmpGr.PageUnit = GraphicsUnit.Point;
            SizeF size = m_tmpGr.MeasureString("好", new Font(fontname, fontsize * 0.75F, fs));
            return (int)size.Width * Indentationfonts * 10;
        }

        private string getalltime()
        {
            Match m = Regex.Match(alltitle, @"[0-9]{8}");
            string tdate = m.ToString();
            ttime = alltitle.Substring(tdate.Length);
            DateTime dt = new DateTime();
            try
            {
                dt = DateTime.ParseExact(tdate, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture);
            }
            catch (Exception ex)
            {
                throw new Exception("文件标题不符合规范");
            }
            string fromd = "";
            string tod = "";
            string fromt = "";
            string tot = "";
            switch (ttime)
            {
                case "早报":
                    fromd = string.Format("{0:yyyy.MM.dd}", dt.AddDays(-1));
                    tod = string.Format("{0:yyyy.MM.dd}", dt);
                    fromt = "18:00:00";
                    tot = "8:00:00";
                    break;
                case "午报":
                    fromd = string.Format("{0:yyyy.MM.dd}", dt);
                    tod = string.Format("{0:yyyy.MM.dd}", dt);
                    fromt = "8:00:00";
                    tot = "12:00:00";
                    break;
                case "晚报":
                    fromd = string.Format("{0:yyyy.MM.dd}", dt);
                    tod = string.Format("{0:yyyy.MM.dd}", dt);
                    fromt = "12:00:00";
                    tot = "18:00:00";
                    break;
                default:
                    break;

            }
            //DateTime dt = Convert.ToDateTime(tdate);
            //string fromd = dt.ToShortDateString();
            //string tod = dt.ToShortDateString();
            string alltime = fromd + " " + fromt + " - " + tod + " " + tot;
            return alltime;
        }

        private void folderTextbox_MouseHover(object sender, EventArgs e)
        {
            if (folderTextbox.Text != "选择导出文件夹")
            {
                //var control = folderTextbox;
                Point _mousePoint = Control.MousePosition;
                int _x = this.PointToClient(_mousePoint).X;
                int _y = this.PointToClient(_mousePoint).Y;
                tp.Show(folderTextbox.Text, this, _x, _y);
                //
            }

        }

        private void folderTextbox_MouseLeave(object sender, EventArgs e)
        {
            tp.Hide(this);
        }

        private void srcTextboxs_SelectedIndexChanged(object sender, EventArgs e)
        {
            //string sv = ((ListBox)sender).SelectedItem.ToString();
            //MessageBox.Show(sv);
            if (srcTextboxs.SelectedItem == null)
                button4.Enabled = true;
        }

        private void button4_Click(object sender, EventArgs e)
        {
            srcTextboxs.Items.Remove(srcTextboxs.SelectedItem);
            //if (srcTextboxs.SelectedItem == null)
            //    button4.Enabled = false;

        }

        private List<cellClass> celllistfliter()
        {
            List<cellClass> cc = new List<cellClass>();
            foreach (var cell in celllist)
            {
                if (cell.incline != "负面")
                    continue;
                cc.Add(cell);
            }

            return cc;
        }

    }
}
