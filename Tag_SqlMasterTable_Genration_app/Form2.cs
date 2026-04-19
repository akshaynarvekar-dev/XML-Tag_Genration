using System;
using System.Linq;
using System.Windows.Forms;
using System.Xml.Linq;
using System.Text.RegularExpressions;


namespace Tag_SqlMasterTable_Genration_app
{
    public partial class Form2 : Form
    {
        public Form2()
        {
            InitializeComponent();
        }

        private XElement generatedXml;

        private void btn_Generate_Click(object sender, EventArgs e)
        {
            txt_TagName.Clear();
            txt_DataType.Clear();
            txt_PlcAddress.Clear();

            XElement root = new XElement("DriverSettings");
            int tagId = 1;
            XElement manualTag = new XElement("Tag",
            new XAttribute("ID", 0),
            new XElement("Name", "IPAddress"),
            new XElement("Type", ""),
            new XElement("TagType", ""),
            new XElement("Description", "IPAddress"),
            new XElement("Starting_Address", "192.168.3.40"),
            new XElement("Length", "9600"),
            new XElement("StartUp", ""),
            new XElement("Continuous", ""),
            new XElement("Time_Interval", ""),
            new XElement("Event", ""),
            new XElement("Event_Frequency", "")
);
            root.Add(manualTag);


            ProcessSheetUsingHeaders(txt_ExcelInput.Text, root, ref tagId, "Scada Analog Tag");
            ProcessSheetUsingHeaders(txt_ExcelInput2.Text, root, ref tagId, "Scada Digital Tag");
            ProcessSheetUsingHeaders(txt_ExcelInput3.Text, root, ref tagId, "Scada Datalog Tag");
            ProcessSheetUsingHeaders(txt_ExcelInput4.Text, root, ref tagId, "Scada Alarms Tag");
            ProcessSheetUsingHeaders(txt_ExcelInput5.Text, root, ref tagId, "Scada Events Tag");

            XDocument finalDoc = new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
            txt_CorrectedOutput.Text = finalDoc.ToString(SaveOptions.None);

            for (int i = 0; i < 10; i++)
            {
                XElement emptyTag = new XElement("Tag",
                    new XAttribute("ID", tagId++),
                    new XElement("Name", ""),
                    new XElement("Type", ""),
                    new XElement("TagType", ""),
                    new XElement("Description", ""),
                    new XElement("Starting_Address", ""),
                    new XElement("Length", ""),
                    new XElement("StartUp", ""),
                    new XElement("Continuous", ""),
                    new XElement("Time_Interval", ""),
                    new XElement("Event", ""),
                    new XElement("Event_Frequency", "")
                );
                root.Add(emptyTag);
            }



            generatedXml = root;
        }

        private void ProcessSheetUsingHeaders(string sheetText, XElement root, ref int tagId, string sheetName)
        {
            var lines = sheetText.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
            if (lines.Length == 0) return;

            // Normalize headers (case-insensitive)
            var headerColumns = lines[0].Split('\t').Select(h => h.Trim().ToLower()).ToList();
            int groupIndex = headerColumns.IndexOf("group");
            int plcAddressIndex = headerColumns.IndexOf("plc address");
            int dataTypeIndex = headerColumns.IndexOf("datatype"); // Optional

            if (groupIndex < 0 || plcAddressIndex < 0)
            {
                MessageBox.Show($"Missing required columns (Group or PLC Address) in sheet: {sheetName}");
                return;
            }

            var dataLines = lines.Skip(1);
            var groupedTags = dataLines
                .Select(line => line.Split('\t'))
                .Where(columns => columns.Length > Math.Max(groupIndex, plcAddressIndex))
                .GroupBy(columns => columns[groupIndex].Trim().Replace(" ", ""));

            foreach (var group in groupedTags)
            {
                string groupName = Regex.Replace(group.Key, @"\s*\(.*?\)", "").Trim();


                var addresses = group
                .Select(columns => Regex.Replace(columns[plcAddressIndex].Trim(), @"\.(\w)$", @".$1"))

                .Where(addr => !string.IsNullOrWhiteSpace(addr))
                .Distinct()
                .ToList();


                if (addresses.Count == 0)
                    continue;

                string plcAddresses = string.Join(",", addresses);

                // Use INT if Datatype column is missing
                string dataType = dataTypeIndex >= 0
                    ? group.Select(columns =>
                        columns.Length > dataTypeIndex ? columns[dataTypeIndex].Trim() : null)
                        .FirstOrDefault(dt => !string.IsNullOrWhiteSpace(dt)) ?? "INT"
                    : "INT";

                string description = groupName;
                int length = addresses.Count;

                txt_TagName.AppendText(groupName + Environment.NewLine);
                txt_DataType.AppendText(dataType + Environment.NewLine);
                txt_PlcAddress.AppendText(plcAddresses + Environment.NewLine);

                XElement tagElem = new XElement("Tag",
                    new XAttribute("ID", tagId++),
                    new XElement("Name", groupName),
                    new XElement("Type", dataType),
                    new XElement("TagType", "Random"),
                    new XElement("Description", $"{description}"),
                    new XElement("Starting_Address", plcAddresses),
                    new XElement("Length", length),
                    new XElement("StartUp", "No"),
                    new XElement("Continuous", "No"),
                    new XElement("Time_Interval", "No"),
                    new XElement("Event", "No"),
                    new XElement("Event_Frequency", "None")

                );

                root.Add(tagElem);
            }
        }
        protected override CreateParams CreateParams
        {
            get
            {
                const int CS_NOCLOSE = 0x200;
                CreateParams cp = base.CreateParams;
                cp.ClassStyle |= CS_NOCLOSE;
                return cp;
            }
        }










        private void btn_Download_Click(object sender, EventArgs e)
        {
            if (generatedXml == null)
            {
                MessageBox.Show("Please generate the XML first.");
                return;
            }

            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.Filter = "XML files (*.xml)|*.xml";
            saveFileDialog.FileName = "EtherNetIP.xml";

            if (saveFileDialog.ShowDialog() == DialogResult.OK)
            {
                generatedXml.Save(saveFileDialog.FileName);
                MessageBox.Show("XML file saved successfully.");
            }
        }


        private void lbl_PlcAddress_Click(object sender, EventArgs e) { }

        private void lbl_DataType_Click(object sender, EventArgs e) { }

        private void lbl_DataType_Click_1(object sender, EventArgs e)
        {

        }

        private void lbl_TagName_Click(object sender, EventArgs e)
        {

        }

        private void lbl_Description_Click(object sender, EventArgs e)
        {

        }

        private void Form2_Load_1(object sender, EventArgs e)
        {

        }
    }
}
