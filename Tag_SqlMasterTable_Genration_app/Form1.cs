using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;
using System.Data.OleDb;

using System.Data.SqlClient;

using System.IO;
using System.Data.Sql;
using System.Text;
using System.Threading;  
using System.Text.RegularExpressions;

namespace Tag_SqlMasterTable_Genration_app
{
    public partial class Form1 : Form
    {
        
        SqlConnection conn;
        int TagIdCounter = 0;
        string NewTag = "";
        string Path = "";
        string fileName = ""; bool sqlfill = true;

        public Form1()
        {
            InitializeComponent();
        }

//        private void Btn_Import_ICD_Click(object sender, EventArgs e)
//        {
//            TagIdCounter = 0;
//            if (txt_SqlServerName.Text != "" && textBox1.Text != "" && Txt_XmlFilPath.Text != "")
//            {
//                sqlfill = true;
//                fetch_ICD_data();
//            }
//            else
//            {
//                if (MessageBox.Show("To generate sql tables Server Name and Database Name must Entered. You want to generate only xml file?", "Details", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == System.Windows.Forms.DialogResult.Yes)
//                {
//                    sqlfill = false;

//                   fetch_ICD_data();
//                }
//               // MessageBox.Show("Before Selecting ICD, Please Enter Server Name and Database Name and Choose Path to Store Xml File !");
//            }
//        }
        
//        #region Xml file path choose Button Click
//        private void button1_Click(object sender, EventArgs e)
//        {
//            try
//            {
//                if (folderBrowserDialog1.ShowDialog() == DialogResult.OK)
//                {
//                    Txt_XmlFilPath.Text = folderBrowserDialog1.SelectedPath;
//                    Path = Txt_XmlFilPath.Text;

//                    fileName = Path + "\\EtherNetIP.xml";
//                    // Check if file already exists. If yes, delete it.     
//                    if (File.Exists(fileName))
//                    {
//                        if (MessageBox.Show("Folder Already Have File with Name EtherNetIP. Do you want to Delete it and Create New?", "Update Details", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == System.Windows.Forms.DialogResult.Yes)
//                        {
//                            File.Delete(fileName);
//                        }
//                        else
//                        {
//                            MessageBox.Show("Please Choose Different Path Or Delete file and try again !");
//                        }
//                    }
//                    // Create a new file     
//                    using (FileStream fs = File.Create(fileName))
//                    {
//                    }
//                }
//            }
//            catch(Exception)
//            {}           
//        }
//#endregion

//        #region Fetch data from ICD
//        public void fetch_ICD_data()
//        {
//            try
//            {
//                DataTable Alarm = new DataTable();
//                DataTable Event = new DataTable();
//                DataTable ScreenParameter = new DataTable();
//                DataTable StationDetails = new DataTable();

//                DataTable SCADA_DIGITAL_TAGS = new DataTable();
//                DataTable SCADA_ANALOG_TAGS = new DataTable();
//                DataTable DriverDetails = new DataTable();
//                DataTable SCADA_DATA_LOG = new DataTable();

//                int alarms_inserted = 0; int Events_inserted = 0; int ScreenPara_inserted = 0; int StationDetails_inserted = 0;
//                int alarms_XmlTag_Created = 0; int DriverDetails_XmlTag_Created = 0; int SCADA_DIGITAL_TAGS_Created = 0;
//                int SCADA_Analog_TAGS_Created = 0; int SCADA_Data_TAGS_Created = 0; int Event_TAGS_Created = 0;       
            

//                string FileName;
//                String constr = "";

//                OpenFileDialog openFileDialog1 = new OpenFileDialog();
//                openFileDialog1.InitialDirectory = @"D:\";
//                openFileDialog1.Filter = "Excel Worksheets|*.xlsx";
//                if (openFileDialog1.ShowDialog() == DialogResult.OK)
//                { }

//                FileName = openFileDialog1.FileName;

//                Excel.Application xlApp;
//                Excel.Workbook xlWorkBook;
//                xlApp = new Excel.Application();
//                xlWorkBook = xlApp.Workbooks.Open(@FileName, 0, true, 5, "", "", true, Microsoft.Office.Interop.Excel.XlPlatform.xlWindows, "\t", false, false, 0, true, 1, 0);

//                constr = "Provider = Microsoft.ACE.OLEDB.12.0; Data Source = " + FileName + "; Extended Properties = 'Excel 12.0 XML;HDR=YES;'; ";
//                OleDbConnection con = new OleDbConnection(constr);

//                String[] excelSheets = new String[xlWorkBook.Worksheets.Count];
//                int i = 0;
//                foreach (Microsoft.Office.Interop.Excel.Worksheet wSheet in xlWorkBook.Worksheets)
//                {
//                    excelSheets[i] = wSheet.Name;
//                    i++;
//                } 
//                try
//                {
//                    if (con.State == ConnectionState.Closed)
//                    {
//                        con.Open();
//                    }
//                }
//                catch (Exception ex) { }
               
//      #region function calling

//                if (excelSheets.Contains("Driver Details"))
//                {
//                    try
//                    {
//                        OleDbCommand oconn = new OleDbCommand("select * from [Driver details$]", con);
//                        OleDbDataAdapter sda = new OleDbDataAdapter(oconn);
//                        sda.Fill(DriverDetails);
//                        DriverDetails_XmlTag_Created = CreateDriverDetailsTags(DriverDetails);
//                    }
//                    catch(Exception)
//                    {}
//                }
//                else
//                {
//                    File.AppendAllText(fileName, "<DriverSettings>\n");
//                }
//                if (excelSheets.Contains("Alarms"))
//                {
//                    try
//                    {
//                        OleDbCommand oconn = new OleDbCommand("select * from [Alarms$]", con);
//                        OleDbDataAdapter sda = new OleDbDataAdapter(oconn);
//                        sda.Fill(Alarm);
//                        alarms_XmlTag_Created = CreateAlarmTags(Alarm);
//                    }
//                    catch (Exception)
//                    { }

//                    try
//                    {
//                        if (sqlfill == true)
//                        {
//                            int exists = ExecuteSQLQuery("select * from AlarmMaster");
//                            if (exists == 1)
//                            {
//                                try
//                                {
//                                    if (MessageBox.Show("AlarmMaster Table Already exists in Database. Do you want to Delete it and Create New?", "Update Details", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == System.Windows.Forms.DialogResult.Yes)
//                                    {
//                                        int deleted = ExecuteSQLQuery("drop table AlarmMaster");
//                                        if (deleted == 1)
//                                        {
//                                            alarms_inserted = FillAlarmTable(Alarm);
//                                        }
//                                    }
//                                    alarms_inserted = 1;
//                                }
//                                catch (Exception) { }
//                            }
//                            else
//                            {
//                                alarms_inserted = FillAlarmTable(Alarm);
//                            }
//                        }
//                    }
//                    catch (Exception) { }
//                }
//                if (excelSheets.Contains("SCADA DIGITAL TAGS"))
//                {
//                    try
//                    {
//                        OleDbCommand oconn = new OleDbCommand("select * from [SCADA DIGITAL TAGS$]", con);
//                        OleDbDataAdapter sda = new OleDbDataAdapter(oconn);
//                        sda.Fill(SCADA_DIGITAL_TAGS);
//                        SCADA_DIGITAL_TAGS_Created = Create_SCADA_DIGITAL_TAGS(SCADA_DIGITAL_TAGS);
//                    }
//                    catch (Exception)
//                    { }
//                }
//                if (excelSheets.Contains("SCADA ANALOG TAGS"))
//                {
//                    try
//                    {
//                        OleDbCommand oconn = new OleDbCommand("select * from [SCADA ANALOG TAGS$]", con);
//                        OleDbDataAdapter sda = new OleDbDataAdapter(oconn);
//                        sda.Fill(SCADA_ANALOG_TAGS);
//                        SCADA_Analog_TAGS_Created = Create_SCADA_Analog_TAGS(SCADA_ANALOG_TAGS);
//                    }
//                    catch (Exception)
//                    { }
//                }
//                if (excelSheets.Contains("EVENTS"))
//                {
//                    try
//                    {
//                        OleDbCommand oconn = new OleDbCommand("select * from [EVENTS$]", con);
//                        OleDbDataAdapter sda = new OleDbDataAdapter(oconn);
//                        sda.Fill(Event);
//                        Event_TAGS_Created = Create_Events_TAGS(Event);
//                    }
//                    catch (Exception)
//                    { }

//                    try
//                    {
//                        if (sqlfill == true)
//                        {
//                            int exists = ExecuteSQLQuery("select * from EventMaster");
//                            if (exists == 1)
//                            {
//                                try
//                                {
//                                    if (MessageBox.Show("EventMaster Table Already exists in Database. Do you want to Delete it and Create New?", "Update Details", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == System.Windows.Forms.DialogResult.Yes)
//                                    {
//                                        int deleted = ExecuteSQLQuery("drop table EventMaster");
//                                        if (deleted == 1)
//                                        {
//                                            Events_inserted = FillEventTable(Event);
//                                        }
//                                    }
//                                    Events_inserted = 1;
//                                }
//                                catch (Exception) { }
//                            }
//                            else
//                            {
//                                Events_inserted = FillEventTable(Event);
//                            }
//                        }
//                    }
//                    catch (Exception) { }
//                }
//                if (excelSheets.Contains("SCADA DATA LOG"))
//                {
//                    try
//                    {
//                        OleDbCommand oconn = new OleDbCommand("select * from [SCADA DATA LOG$]", con);
//                        OleDbDataAdapter sda = new OleDbDataAdapter(oconn);
//                        sda.Fill(SCADA_DATA_LOG);
//                        SCADA_Data_TAGS_Created = Create_Datalog_TAGS(SCADA_DATA_LOG);
//                    }
//                    catch (Exception)
//                    { }
//                }
//                if (excelSheets.Contains("Station Details"))
//                {
//                    try
//                    {
//                        OleDbCommand oconn = new OleDbCommand("select * from [Station Details$]", con);
//                        OleDbDataAdapter sda = new OleDbDataAdapter(oconn);
//                        sda.Fill(StationDetails);

//                    }
//                    catch (Exception)
//                    { }

//                    try
//                    {
//                        if (sqlfill == true)
//                        {
//                            int exists = ExecuteSQLQuery("select * from StationMaster");
//                            if (exists == 1)
//                            {
//                                try
//                                {
//                                    if (MessageBox.Show("StationMaster Table Already exists in Database. Do you want to Delete it and Create New?", "Update Details", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == System.Windows.Forms.DialogResult.Yes)
//                                    {
//                                        int deleted = ExecuteSQLQuery("drop table StationMaster");
//                                        if (deleted == 1)
//                                        {
//                                            StationDetails_inserted = FillStationDetailsTable(StationDetails);
//                                        }
//                                    }
//                                    StationDetails_inserted = 1;
//                                }
//                                catch (Exception) { }
//                            }
//                            else
//                            {
//                                StationDetails_inserted = FillStationDetailsTable(StationDetails);
//                            }
//                        }
//                    }
//                    catch (Exception)
//                    { }
//                }
//                if (excelSheets.Contains("Screen Parameter"))
//                {
//                    try
//                    {
//                        OleDbCommand oconn = new OleDbCommand("select * from [Screen Parameter$]", con);
//                        OleDbDataAdapter sda = new OleDbDataAdapter(oconn);
//                        sda.Fill(ScreenParameter);
//                    }
//                    catch (Exception)
//                    { }

//                    try
//                    {
//                        if (sqlfill == true)
//                        {
//                            int exists = ExecuteSQLQuery("select * from ScreenParameter");
//                            if (exists == 1)
//                            {
//                                try
//                                {
//                                    if (MessageBox.Show("ScreenParameter Table Already exists in Database. Do you want to Delete it and Create New?", "Update Details", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == System.Windows.Forms.DialogResult.Yes)
//                                    {
//                                        int deleted = ExecuteSQLQuery("drop table ScreenParameter");
//                                        if (deleted == 1)
//                                        {
//                                            ScreenPara_inserted = FillScreenParameterTable(ScreenParameter);
//                                            ScnParameterFROMstationDetails(StationDetails);
//                                        }
//                                    }

//                                    ScreenPara_inserted = 1;
//                                }
//                                catch (Exception) { }
//                            }
//                            else
//                            {
//                                ScreenPara_inserted = FillScreenParameterTable(ScreenParameter);
//                                ScnParameterFROMstationDetails(StationDetails);
//                            }
//                        }
//                    }
//                    catch (Exception)
//                    { }
//                }
               
//#endregion 
                
//                //if (alarms_inserted == 1 && Events_inserted == 1 && ScreenPara_inserted == 1 && StationDetails_inserted==1)
//                //{
//                //    if (DriverDetails_XmlTag_Created == 1 && alarms_XmlTag_Created == 1 && SCADA_DIGITAL_TAGS_Created == 1 && SCADA_Analog_TAGS_Created == 1 && Event_TAGS_Created == 1 && SCADA_Data_TAGS_Created==1)
//                //    {
//                         File.AppendAllText(fileName, "</DriverSettings>");
//                         MessageBox.Show("Successfully Created Master Tables and Inserted values");
//                //    }
//                //}
//                con.Close();

//            }
//            catch (Exception ex)
//            {
//            }
//        }
//        #endregion 

//        //sql master tables fill
//        #region Fill Alarm Table in database
//        public int FillAlarmTable(DataTable alarm)
//        {
//            string AlarmGroup="";
//            string AlarmName="";
//            string AlarmHelp = "";
//            string AlarmPriority="";
//            string AlarmAddress = "";
//            int AlarmSerialNumber=0;
//            string insertInAlarm = "";
//            int inserted;

//            try
//            {
//                if (alarm != null)
//                {
//                    String CreateTable = "CREATE TABLE [dbo].[AlarmMaster]([AlarmName] [varchar](100) NULL,[AlarmText] [varchar](100) NULL,[AlarmHelp] [varchar](3000) NULL,[isACK] [bit] NULL,[isON] [bit] NULL,[isOFF] [bit] NULL,[AlarmPriority] [varchar](50) NULL,[CausesDownTime] [bit] NULL,[AlarmSerialNumber] [int] NULL,[AlarmGroup] [varchar](50) NULL,[AlarmAddress] [varchar](50) NULL) ON [PRIMARY]";
//                    int Created = ExecuteSQLQuery(CreateTable);

//                    if (Created == 1)
//                    {
//                        foreach (DataRow dr in alarm.Rows)
//                        {
//                            try
//                            {
//                                if (dr["Alarm Group"].ToString() != "")//AlarmGroup name is not empty
//                                {
//                                    AlarmGroup = dr["Alarm Group"].ToString();
//                                    AlarmName = dr["Alarm Message"].ToString();
//                                    AlarmPriority = dr["Priority"].ToString();
//                                    AlarmHelp = dr["Alarm Help"].ToString();//Remedy
//                                    AlarmAddress = dr["PLC Address"].ToString();

//                                    if (AlarmPriority == "")
//                                    { AlarmPriority = "Low"; }
//                                    AlarmSerialNumber++;


//                                    insertInAlarm = "INSERT INTO AlarmMaster(AlarmName,AlarmText,AlarmHelp,isACK,isON,isOFF,AlarmPriority,CausesDownTime,AlarmSerialNumber,AlarmGroup,AlarmAddress) VALUES('" + AlarmName + "','" + AlarmName + "','"+AlarmHelp+"',0,0,0,'" + AlarmPriority + "',''," + AlarmSerialNumber + ",'" + AlarmGroup + "','" + AlarmAddress + "')";

//                                    inserted = ExecuteSQLQuery(insertInAlarm);
//                                }
//                                else if (dr["PLC Address"].ToString() != "") //AlarmGroup name is empty but attribute not empty
//                                {
//                                    AlarmName = dr["Alarm Message"].ToString();
//                                    AlarmPriority = dr["Priority"].ToString();
//                                    AlarmAddress = dr["PLC Address"].ToString();
//                                    if (AlarmPriority == "")
//                                    { AlarmPriority = "Low"; }
//                                    AlarmSerialNumber++;


//                                    insertInAlarm = "INSERT INTO AlarmMaster(AlarmName,AlarmText,AlarmHelp,isACK,isON,isOFF,AlarmPriority,CausesDownTime,AlarmSerialNumber,AlarmGroup,AlarmAddress) VALUES('" + AlarmName + "','" + AlarmName + "','" + AlarmHelp + "',0,0,0,'" + AlarmPriority + "',''," + AlarmSerialNumber + ",'" + AlarmGroup + "','" + AlarmAddress + "')";

//                                    inserted = ExecuteSQLQuery(insertInAlarm);
//                                }
//                                else
//                                {
//                                }
//                            }
//                            catch (Exception)
//                            {
//                            }
//                        }
//                        return 1;
//                    }

//                    return 0;
//                }
//                else
//                {
//                    MessageBox.Show("There is no data in Alarm Sheet");
//                    return 1;
//                }
//            }
//            catch (Exception ex)
//            {
//                return 0;
//            }
//        }
//        #endregion 

//        #region Fill Event Table in database
//        public int FillEventTable(DataTable eVent)
//        {
//            string EventGroup = "";
//            string EventName = "";
//            int EventSerialNo = 0;
//            string insertInEvent = "";
//            string EventAddress = "";
//            int inserted;

//            try
//            {
//                if (eVent != null)
//                {
//                    String CreateTable = "CREATE TABLE [dbo].[EventMaster]([EventName] [varchar](100) NULL,[EventText] [varchar](100) NULL,[EventAddress] [varchar](50) NULL,[EventGroup] [varchar](50) NULL,[EventOnCondition] [bit] NULL,[EventSerialNo] [int] NULL,[EventOffCondition] [bit] NULL) ON [PRIMARY]";
//                    int Created = ExecuteSQLQuery(CreateTable);

//                    if (Created == 1)
//                    {
//                        foreach (DataRow dr in eVent.Rows)
//                        {
//                            try
//                            {
//                                if (dr["Event Group"].ToString() != "" && dr["Event Type"].ToString() != "")//EventGroup name is not empty
//                                {
//                                    EventGroup = dr["Event Group"].ToString().Trim();
//                                    EventName = dr["Attribute Name"].ToString().Trim();
//                                    EventAddress = dr["PLC Address"].ToString().Trim();
//                                    EventSerialNo++;
                                    
//                                    insertInEvent = "insert into EventMaster(EventName,EventText,EventGroup,EventOnCondition,EventSerialNo,EventOffCondition,EventAddress) values('" + EventName + "','" + EventName + "','" + EventGroup + "',1," + EventSerialNo + ",0,'"+EventAddress+"')";

//                                    inserted = ExecuteSQLQuery(insertInEvent);
//                                }
//                                else if (dr["Attribute Name"].ToString() != "" && dr["PLC Address"].ToString() != "") //EventGroup name is empty
//                                {
//                                    EventName = dr["Attribute Name"].ToString().Trim();
//                                    EventAddress = dr["PLC Address"].ToString().Trim();
//                                    EventSerialNo++;

//                                    insertInEvent = "insert into EventMaster(EventName,EventText,EventGroup,EventOnCondition,EventSerialNo,EventOffCondition,EventAddress) values('" + EventName + "','" + EventName + "','" + EventGroup + "',1," + EventSerialNo + ",0,'" + EventAddress + "')";

//                                    inserted = ExecuteSQLQuery(insertInEvent);
//                                }
//                                else
//                                {
//                                }
//                            }
//                            catch (Exception ex)
//                            {
//                            }
//                        }
//                        return 1;
//                    }

//                    return 0;
//                }
//                else
//                {
//                    MessageBox.Show("There is no data in Event Sheet");
//                    return 1;
//                }
//            }
//            catch (Exception ex)
//            {
//                return 0;
//            }
//        }
//        #endregion 

//        #region Fill Screen Parameter in Database
//        public int FillScreenParameterTable(DataTable scnParameter)
//        {
//            string ParameterName = "";
//            string ParameterType = "";
//            int ParameterID;
//            string insertIn_ScrenPara = "";
//            int inserted;

//            try
//            {
//                if (scnParameter != null)
//                {
//                    String CreateTable = "CREATE TABLE [dbo].[ScreenParameter]([ParameterName] [varchar](100) NULL,[ParameterType] [varchar](100) NULL,[ParameterID] [int] NULL) ON [PRIMARY]";
//                    int Created = ExecuteSQLQuery(CreateTable);

//                    if (Created == 1)
//                    {
//                        foreach (DataRow dr in scnParameter.Rows)
//                        {
//                            try
//                            {
//                                if (dr["Parameter Type"].ToString() != "")//EventGroup name is not empty
//                                {
//                                    ParameterType = dr["Parameter Type"].ToString();
//                                    ParameterName = dr["Parameter Name"].ToString();
//                                    ParameterID = Convert.ToInt16(dr["Parameter ID"]);

//                                    insertIn_ScrenPara = "insert into ScreenParameter(ParameterName,ParameterType,ParameterID) values('" + ParameterName.Trim() + "','" + ParameterType.Trim() + "',"+ParameterID + ")";

//                                    inserted = ExecuteSQLQuery(insertIn_ScrenPara);
//                                }
//                                else if (dr["Parameter Name"].ToString() != "") //EventGroup name is empty
//                                {
//                                    //ParameterType = dr[0].ToString();
//                                    ParameterName = dr["Parameter Name"].ToString();
//                                    ParameterID = Convert.ToInt16(dr["Parameter ID"]);

//                                    insertIn_ScrenPara = "insert into ScreenParameter(ParameterName,ParameterType,ParameterID) values('" + ParameterName.Trim() + "','" + ParameterType.Trim() + "'," + ParameterID + ")";

//                                    inserted = ExecuteSQLQuery(insertIn_ScrenPara);
//                                }
//                                else
//                                {
//                                }
//                            }
//                            catch (Exception)
//                            {
//                            }
//                        }
//                        return 1;
//                    }

//                    return 0;
//                }
//                else
//                {
//                    MessageBox.Show("There is no data in Event Sheet");
//                    return 1;
//                }
//            }
//            catch (Exception ex)
//            {
//                return 0;
//            }
//        }
//        #endregion 
        
//        #region Fill StationMaster Details in Database 
//        public int FillStationDetailsTable(DataTable StationDetails)
//        {
//            int StationNumber;
//            string StationName = "";
//            int CurrentLoadNumber=0;
//            string Temperature="";
//            string current="";
//            string pH="";
//            int temp; int curr; int ph;
//            int partNoCount = 1;
//            string PartNumber = "stnpart" + partNoCount;
//            string insertIn_StationMaster = "";
//            int inserted;


//            try
//            {
//                if (StationDetails != null)
//                {
//                    #region Station details table generation
//                    String CreateTable = "CREATE TABLE [dbo].[StationMaster]([StationNumber] [int] NOT NULL,[StationName] [varchar](50) NOT NULL,[SequenceNumber] [int] NULL,[StationDimension] [varchar](50) NULL,[ConstructionMaterial] [varchar](50) NULL,[OtherInfoOfStation] [varchar](50) NULL,	[StnDipTimeRange] [varchar](50) NULL,[MaintainenceScheduleDate] [datetime] NULL,[CurrentLoadNumber] [varchar](50) NOT NULL,[PartNumber] [varchar](50) NOT NULL,[TempLowSetValue] [varchar](20) NULL,[TempHighSetValue] [varchar](20) NULL,[ActualTemp] [varchar](20) NULL,[TimeAboveSetTemp_SP] [varchar](20) NULL,[TimeAboveSetTemp_PV] [varchar](20) NULL,[SetCurrentValue] [varchar](20) NULL,[ActualCurrent_Amp] [varchar](20) NULL,[ActualVoltage_PV] [varchar](20) NULL,[ActualAmpHr] [varchar](20) NULL,[SetPointVoltage] [varchar](20) NULL,[pHLowSetValue] [varchar](20) NULL,[pHHighSetValue] [varchar](20) NULL,[pHActualValue] [varchar](20) NULL,[DosingPumpDetails] [varchar](50) NULL,[LastDosingDateTime] [datetime] NULL,[DosingQty] [varchar](20) NULL,[DosingSetPoints] [varchar](20) NULL,[DosingActual_AmpHr] [varchar](20) NULL,[EnergyConsumedKW] [varchar](20) NULL,[ActualTempMinLimit] [varchar](20) NULL,[ActualTempMaxLimit] [varchar](20) NULL,[SetTempMinLimit] [varchar](20) NULL,[SetTempMaxLimit] [varchar](20) NULL,[SetTemp] [varchar](20) NULL,[isTempControllerPresent] [bit] NULL,[ispHMeterPresent] [bit] NULL,[isRectifierPresent] [bit] NULL,[TempStnName] [varchar](50) NULL,[TemperatureValueIndex] numeric(18, 0) NULL,[CurrentValueIndex] numeric(18, 0) NULL,[pHValueIndex] numeric(18, 0) NULL,[VoltageValueIndex] numeric(18, 0) NULL) ON [PRIMARY]";
//                    int Created = ExecuteSQLQuery(CreateTable);

//                    if (Created == 1)
//                    {
//                        foreach (DataRow dr in StationDetails.Rows)
//                        {
//                            try
//                            {
//                                if (dr["Station No"].ToString() != "")//Tank Sequence name is not empty
//                                {
//                                    StationNumber = Convert.ToInt16(dr[0]);
//                                    StationName = dr["Station Name"].ToString();

//                                    if (dr["Temperature"].ToString() != "")
//                                    {
//                                        string[] Tem = dr["Temperature"].ToString().Split('(');
//                                        Temperature = Tem[0].Replace("T", string.Empty);
//                                        temp = Convert.ToInt16(Temperature) - 1;
//                                        Temperature = temp.ToString();
//                                        //Temperature = TemperatureCount.ToString(); 
//                                    }
//                                    else
//                                    { Temperature = "NULL"; }

//                                    if (dr["Rectifier"].ToString() != "")
//                                    {
//                                        string[] cur = dr["Rectifier"].ToString().Split('(');
//                                        current = cur[0].Replace("R", string.Empty);
//                                        curr = Convert.ToInt16(current) - 1;
//                                        current = curr.ToString();
//                                        //current = currentCount.ToString(); currentCount++; 
//                                    }
//                                    else
//                                    { current = "NULL"; }

//                                    if (dr["pH"].ToString() != "")
//                                    {
//                                        string[] PH = dr["pH"].ToString().Split('(');
//                                        pH = PH[0].Replace("pH", string.Empty);
//                                        ph = Convert.ToInt16(pH) - 1;
//                                        pH = ph.ToString();
//                                        //pH = pHCount.ToString(); pHCount++; 
//                                    }
//                                    else
//                                    { pH = "NULL"; }

//                                    insertIn_StationMaster = "insert into StationMaster(StationNumber,StationName,CurrentLoadNumber,TempLowSetValue,TempHighSetValue,ActualTemp,SetCurrentValue,ActualCurrent_Amp,ActualVoltage_PV,pHLowSetValue,pHHighSetValue,pHActualValue,PartNumber,TemperatureValueIndex,CurrentValueIndex,pHValueIndex,VoltageValueIndex) values(" + StationNumber + ",'" + StationName + "'," + CurrentLoadNumber + ",'" + Temperature + "','" + Temperature + "','" + Temperature + "','" + current + "','" + current + "','" + current + "','" + pH + "','" + pH + "','" + pH + "','" + PartNumber + "'," + Temperature + "," + current + "," + pH + "," + current + ")";

//                                    inserted = ExecuteSQLQuery(insertIn_StationMaster);
//                                    CurrentLoadNumber++;
//                                    partNoCount++;
//                                    PartNumber = "stnpart" + partNoCount;
//                                }
//                                else
//                                {
//                                }
//                            }
//                            catch (Exception)
//                            {
//                            }
//                        }
//                        return 1;
//                    }

//                    return 0;

//                    #endregion                    
//                }
//                else
//                {
//                    MessageBox.Show("There is no data in Station Details Sheet");
//                    return 1;
//                }
//            }
//            catch (Exception ex)
//            {
//                return 0;
//            }
//        }
//        #endregion 

//        #region generate screen parameter from directly  from station Details 
//        public void ScnParameterFROMstationDetails(DataTable StationDetails)
//        {
//            try
//            {
//                string ParameterName = "";
//                string ParameterType = "";
//                int ParameterID;
//                string index = ""; int count = 0; int NoOfRecords = 0;

//                foreach (DataRow dr in StationDetails.Rows)
//                {
//                    try
//                    {
//                        if (dr["Name of Parameter"].ToString() != "")
//                        {
//                            NoOfRecords++; //here we get how many parameters are there
//                        }
//                    }
//                    catch(Exception)
//                    {}
//                }

//                //define length for column name and no as Noof parameters(NoOfRecords)
//                string[] ColumnNames = new string[NoOfRecords]; 
//                string[] ColumnNO = new string[NoOfRecords]; 
//                foreach (DataRow dr in StationDetails.Rows)
//                {                    
//                    if(dr["Name of Parameter"].ToString()!="")
//                    {
//                        ColumnNames[count] = dr["Name of Parameter"].ToString();//here we get column name
//                        ColumnNO[count] = dr["Number of Parameters"].ToString();//here we get how many values that column contains
//                        count++;
//                    }
//                }
              
//                string[] WithbracketName=null;               

//                //for column 0th i.e temperature
//                for(int NoOfColumns=0;NoOfColumns<count;NoOfColumns++)//for each parameter .i.e. column like temperature,ph,filterpump , dosing etc
//                {
//                    try
//                    {
//                        if (ColumnNO[NoOfColumns] != "0")//if parameter not having 0 count in index
//                        {
//                            // string str = "Load Type(LT)";
//                            string[] With_bracket_Name = ColumnNames[NoOfColumns].Split('(');//split into 2 e.g. Dosing(D)=Dosing  D)
//                            string colName = With_bracket_Name[0].Trim();//Dosing
//                            string ShortForm = With_bracket_Name[1].Replace(")", string.Empty).Trim();//D
//                            string colNm = "";

//                            foreach (DataRow dr in StationDetails.Rows) //for each row in stationdeatil table
//                            {
//                                try
//                                {
//                                    if (dr[colName].ToString() != "") //if value is not empty
//                                    {
//                                        string a = dr[colName].ToString(); //e.g. pH2 (ELECTROLESS NICKEL-1,2)
//                                        if (a.Contains("(")) //that means it is common for 2 or more stations like pH2 (ELECTROLESS NICKEL-1,2)
//                                        {
//                                            string[] INIname = a.Split('('); //here we split pH2 ELECTROLESS NICKEL-1,2)
//                                            if (colNm != INIname[0].Trim())//if different name
//                                            {
//                                                colNm = INIname[0].Trim();
//                                                ParameterID = Convert.ToInt16(INIname[0].Replace(ShortForm, string.Empty).Trim()); //1
//                                                ParameterType = With_bracket_Name[0].Trim();
//                                                ParameterName = INIname[1].Replace(")", string.Empty).Trim(); //ELECTROLESS NICKEL-1,2)=ELECTROLESS NICKEL-1,2

//                                                string insertIn_ScrenPara = "insert into ScreenParameter(ParameterName,ParameterType,ParameterID) values('" + ParameterName.Trim() + "','" + ParameterType.Trim() + "'," + ParameterID + ")";
//                                                int inserted = ExecuteSQLQuery(insertIn_ScrenPara);
//                                            }
//                                            else//it same name again ignore
//                                            { }
//                                        }
//                                        else //for only one tank  //like T1
//                                        {
//                                            ParameterID = Convert.ToInt16(a.Replace(ShortForm, string.Empty).Trim());
//                                            ParameterType = colName.Trim();

//                                            ParameterName = (dr["Station Name"].ToString() +" (Stn. "+dr["Station No"].ToString()).Trim()+")";

//                                            string insertIn_ScrenPara = "insert into ScreenParameter(ParameterName,ParameterType,ParameterID) values('" + ParameterName.Trim() + "','" + ParameterType.Trim() + "'," + ParameterID + ")";
//                                            int inserted = ExecuteSQLQuery(insertIn_ScrenPara);
//                                        }
//                                    }
//                                }
//                                catch (Exception ex)
//                                { }
//                            }
//                        }
//                    }
//                    catch (Exception ex)
//                    { }
//                }
//            }
//            catch(Exception ex)
//            {}
//        }
//        #endregion

//        //query execution
//        #region sql Query initialisation and execution
//        //--- Initialize connection ---
//        public void getConnection()
//        {
//            try
//            {
//                if (conn == null)
//                {
//                    string ConnectionString;
                    
//                    ConnectionString = "Data Source="+txt_SqlServerName.Text+";Initial Catalog="+textBox1.Text+";Integrated Security=True";
//                    //ConnectionString = "Data Source=ACCOUNTS-PC\WINCC;Initial Catalog=NeoKraft_STDB;Integrated Security=True";
//                    conn = new SqlConnection(ConnectionString);
//                }

//                if (conn.State == ConnectionState.Closed)
//                {
//                    conn.Open();
//                }
//            }
//            catch (Exception ex)
//            { 
//            }
//        }
//        public int ExecuteSQLQuery(String query)
//        {
//            try
//            {
//                string cmdUpdateDb = query;
//                this.getConnection();
//                SqlCommand olecmdInsert = new SqlCommand(cmdUpdateDb, conn);
//                olecmdInsert.ExecuteNonQuery();
//                conn.Close();
//                return 1;
//            }
//            catch (Exception ex)
//            {
//                return 0;
//            }
//        }
//        //--- Get data as datatable from provided table name ---
//        public DataTable getData(string tableName)
//        {
//            try
//            {
//                this.getConnection();
//                DataSet DS = new DataSet();
//                DataTable DT = new DataTable();

//                string StrCommand = "SELECT *  FROM " + tableName;
//                using (SqlCommand cmd = new SqlCommand(StrCommand, conn))
//                {
//                    SqlDataAdapter DA = new SqlDataAdapter(cmd);
//                    DA.Fill(DS);
//                    DT = DS.Tables[0];
//                }
//                conn.Close();
//                return DT;
//            }
//            catch (Exception ex)
//            {
//                return null;
//            }
//        }
//        #endregion

//        //xml tag gerneration
//        #region Driver Details sheet Tag Generation
//        public int CreateDriverDetailsTags(DataTable DriverDetails)
//        {
//            try
//            {
//                if (DriverDetails != null)
//                {
//                    foreach (DataRow dr in DriverDetails.Rows)
//                    {
//                        try
//                        {
//                            if (dr["PLC communication address details"].ToString() != "")//address name is not empty
//                            {
//                                string a = "<?xml version=\"1.0\" encoding=\"utf-8\"?>\n";
//                                string b = "<DriverSettings>\n";
//                                string c = "<Tag ID=\"" + TagIdCounter + "\">\n\t";
//                                string d = "<Name>IPAddress</Name>";
//                                string e = "\n\t<Type></Type>\n\t";
//                                string f = "<TagType></TagType>\n\t";
//                                string g = "<Description>IPAddress</Description>\n\t";
//                                string h = "<Starting_Address>" + dr["PLC communication address details"].ToString() + "</Starting_Address>\n\t";
//                                string i = "<Length></Length>\n\t<StartUp></StartUp>\n\t";
//                                string j = "<Continuous></Continuous>\n\t<Time_Interval></Time_Interval>\n\t";
//                                string k = "<Event></Event>\n\t";
//                                string l = "<Event_Frequency></Event_Frequency>\n";
//                                string m = "</Tag>\n";

//                                NewTag = a + b + c + d + e + f + g + h + i + j + k + l + m;
//                                File.AppendAllText(fileName, NewTag);
//                                TagIdCounter++;
//                                return 1;
//                            }
//                        }
//                        catch (Exception ex)
//                        {
//                            ErrorLogger.LogError.ErrorLog("Error CreateDriverDetailsTags() ", DateTime.Now.ToString()," # " +ex.Message.ToString()+ " # ", "No", 1);
//                            return 0;
//                        }
//                    }
//                    return 1;
//                }
//                else
//                {
//                    MessageBox.Show("There is no data in Driver Details Sheet");
//                    return 1;
//                }
//            }
//            catch (Exception ex)
//            {
//                ErrorLogger.LogError.ErrorLog("Error CreateDriverDetailsTags() ", DateTime.Now.ToString(), " # " + ex.Message.ToString() + " # ", "No", 1);
//                return 0;
//            }
//        }
//        #endregion

//        #region  Alarm Tag Generation
//        public int CreateAlarmTags(DataTable alarm)
//        {
//            try
//            {
//                string TagName = ""; string TagType = ""; string TagAddress = ""; int AddressLength = 0;
//                string ContinuousTag = ""; string StartUpTag = "";

//                if (alarm != null)
//                {
//                    foreach (DataRow dr in alarm.Rows)
//                    {
//                        try
//                        {
//                            if (dr["Alarm Group"].ToString() != "" && dr["PLC Address"].ToString() != "")//AlarmTagname is not empty
//                            {
//                                if (TagName != "")
//                                {
//                                    string c = "<Tag ID=\"" + TagIdCounter + "\">\n\t";
//                                    string d = "<Name>" + TagName.Replace(" ", String.Empty).Trim() + "</Name>";
//                                    string e = "\n\t<Type>" + TagType + "</Type>\n\t";
//                                    string f = "<TagType>Random</TagType>\n\t";
//                                    string g = "<Description>" + TagName.Replace(" ", String.Empty).Trim() + "</Description>\n\t";
//                                    string h = "<Starting_Address>" + TagAddress + "</Starting_Address>\n\t";
//                                    string i = "<Length>" + AddressLength + "</Length>\n\t<StartUp>" + StartUpTag + "</StartUp>\n\t";
//                                    string j = "<Continuous>" + ContinuousTag + "</Continuous>\n\t<Time_Interval>No</Time_Interval>\n\t";
//                                    string k = "<Event>No</Event>\n\t";
//                                    string l = "<Event_Frequency>None</Event_Frequency>\n";
//                                    string m = "</Tag>\n";
//                                    NewTag = c + d + e + f + g + h + i + j + k + l + m;
//                                    File.AppendAllText(fileName, NewTag);

//                                    TagName = "";
//                                    AddressLength = 0;
//                                    TagIdCounter++;
//                                }
//                                TagName = dr["Alarm Group"].ToString();
//                                TagType = "";
//                                if (dr["Datatype"].ToString() == "bit" || dr["Datatype"].ToString() == "Bit" || dr["Datatype"].ToString() == "BIT")
//                                {
//                                    TagType = "BOOL";
//                                }
//                                TagAddress = dr["PLC Address"].ToString();
//                                AddressLength++;

//                                if (dr["Continuous"].ToString() == "yes" || dr["Continuous"].ToString() == "Yes" || dr["Continuous"].ToString() == "YES")
//                                {
//                                    ContinuousTag = "Yes";
//                                }
//                                else if (dr["Continuous"].ToString() == "no" || dr["Continuous"].ToString() == "No" || dr["Continuous"].ToString() == " NO")
//                                {
//                                    ContinuousTag = "No";
//                                }
//                                else { ContinuousTag = "No"; }

//                                if (dr["StartUp"].ToString() == "yes" || dr["StartUp"].ToString() == "Yes" || dr["StartUp"].ToString() == "YES")
//                                {
//                                    StartUpTag = "Yes";
//                                }
//                                else if (dr["StartUp"].ToString() == "no" || dr["StartUp"].ToString() == "No" || dr["StartUp"].ToString() == " NO")
//                                {
//                                    StartUpTag = "No";
//                                }
//                                else { StartUpTag = "No"; }
                                
//                            }
//                            else if (dr["Alarm Message"].ToString() != "")//AlarmTagname is not empty and wagon alarms are not empty
//                            {
//                                if(dr["PLC Address"].ToString() != "")
//                                {
//                                    TagAddress = TagAddress + "," + dr["PLC Address"].ToString();
//                                    AddressLength++;
//                                }
//                                else
//                                {
//                                    ErrorLogger.LogError.ErrorLog("In 'ALARM Sheet' for column Alarm Message=" + dr["Alarm Message"].ToString() + " PLC Address is missing at position " + AddressLength, DateTime.Now.ToString(), "", "No", 1);
//                                    TagAddress = TagAddress + "," ;
//                                    AddressLength++;
//                                }
//                            }
//                            else
//                            {
//                            }
//                        }
//                        catch (Exception ex)
//                        {
//                            ErrorLogger.LogError.ErrorLog("Error CreateAlarmTags() ", DateTime.Now.ToString(), " # " + ex.Message.ToString() + " # ", "No", 1);
//                            return 0;
//                        }
//                    }
//                    if (TagName!="" && TagAddress != "")
//                    {
//                        string c = "<Tag ID=\"" + TagIdCounter + "\">\n\t";
//                        string d = "<Name>" + TagName.Replace(" ", String.Empty).Trim() + "</Name>";
//                        string e = "\n\t<Type>" + TagType + "</Type>\n\t";
//                        string f = "<TagType>Random</TagType>\n\t";
//                        string g = "<Description>" + TagName.Replace(" ", String.Empty).Trim() + "</Description>\n\t";
//                        string h = "<Starting_Address>" + TagAddress + "</Starting_Address>\n\t";
//                        string i = "<Length>" + AddressLength + "</Length>\n\t<StartUp>" + StartUpTag + "</StartUp>\n\t";
//                        string j = "<Continuous>" + ContinuousTag + "</Continuous>\n\t<Time_Interval>No</Time_Interval>\n\t";
//                        string k = "<Event>No</Event>\n\t";
//                        string l = "<Event_Frequency>None</Event_Frequency>\n";
//                        string m = "</Tag>\n";
//                        NewTag = c + d + e + f + g + h + i + j + k + l + m;
//                        File.AppendAllText(fileName, NewTag);
//                        TagIdCounter++;
//                    }
//                    return 1;
//                }
//                else
//                {
//                    MessageBox.Show("There is no data in alarm Sheet");
//                    return 1;
//                }
//            }
//            catch (Exception ex)
//            {
//                ErrorLogger.LogError.ErrorLog("Error CreateAlarmTags() ", DateTime.Now.ToString(), " # " + ex.Message.ToString() + " # ", "No", 1);
//                return 0;
//            }
//        }
//        #endregion
        
//        #region SCADA_DIGITAL_TAGS Generation
//        public int Create_SCADA_DIGITAL_TAGS(DataTable SCADA_DIGITAL)
//        {
//            try
//            {
//                string TagName = ""; string TagType = ""; string TagAddress = ""; int AddressLength = 0;
//                string ContinuousTag = ""; string StartUpTag = "";
//                if (SCADA_DIGITAL != null)
//                {
//                    foreach (DataRow dr in SCADA_DIGITAL.Rows)
//                    {
//                        try
//                        {
//                            if (dr["Group"].ToString() != "" && dr["PLC Address"].ToString() != "")//Tagname is not empty
//                            {
//                                if (TagName != "")
//                                {
//                                    string c = "<Tag ID=\"" + TagIdCounter + "\">\n\t";
//                                    string d = "<Name>" + TagName.Replace(" ", String.Empty).Trim() + "</Name>";
//                                    string e = "\n\t<Type>" + TagType + "</Type>\n\t";
//                                    string f = "<TagType>Random</TagType>\n\t";
//                                    string g = "<Description>" + TagName.Replace(" ", String.Empty).Trim() + "</Description>\n\t";
//                                    string h = "<Starting_Address>" + TagAddress + "</Starting_Address>\n\t";
//                                    string i = "<Length>" + AddressLength + "</Length>\n\t<StartUp>" + StartUpTag + "</StartUp>\n\t";
//                                    string j = "<Continuous>" + ContinuousTag + "</Continuous>\n\t<Time_Interval>No</Time_Interval>\n\t";
//                                    string k = "<Event>No</Event>\n\t";
//                                    string l = "<Event_Frequency>None</Event_Frequency>\n";
//                                    string m = "</Tag>\n";
//                                    NewTag = c + d + e + f + g + h + i + j + k + l + m;
//                                    File.AppendAllText(fileName, NewTag);

//                                    TagName = "";
//                                    AddressLength = 0;
//                                    TagIdCounter++;
//                                }
//                                TagName = dr["Group"].ToString()+ dr["Attribute Name"].ToString(); //newly added 22-7-2020
//                                TagType = "";
//                                if (dr["Datatype"].ToString() == "bit" || dr["Datatype"].ToString() == "Bit" || dr["Datatype"].ToString() == "BIT")
//                                {
//                                    TagType = "BOOL";
//                                }
//                                TagAddress = dr["PLC Address"].ToString();
//                                AddressLength++;

//                                if (dr["Continuous"].ToString() == "yes" || dr["Continuous"].ToString() == "Yes" || dr["Continuous"].ToString() == "YES")
//                                {
//                                    ContinuousTag = "Yes";
//                                }
//                                else if (dr["Continuous"].ToString() == "no" || dr["Continuous"].ToString() == "No" || dr["Continuous"].ToString() == " NO")
//                                {
//                                    ContinuousTag = "No";
//                                }
//                                else { ContinuousTag = "No"; }

//                                if (dr["StartUp"].ToString() == "yes" || dr["StartUp"].ToString() == "Yes" || dr["StartUp"].ToString() == "YES")
//                                {
//                                    StartUpTag = "Yes";
//                                }
//                                else if (dr["StartUp"].ToString() == "no" || dr["StartUp"].ToString() == "No" || dr["StartUp"].ToString() == " NO")
//                                {
//                                    StartUpTag = "No";
//                                }
//                                else { StartUpTag = "No"; }
//                            }
//                            else if (dr["Description"].ToString()!="")//AlarmTagname is not empty and wagon alarms are not empty
//                            {
//                                if(dr["PLC Address"].ToString() != "")
//                                {
//                                    TagAddress = TagAddress + "," + dr["PLC Address"].ToString();
//                                    AddressLength++;
//                                }
//                                else
//                                {
//                                    ErrorLogger.LogError.ErrorLog("In 'DIGITAL TAG Sheet' for column Description=" + dr["Alarm Message"].ToString() + " PLC Address is missing at position " + AddressLength, DateTime.Now.ToString(), "", "No", 1);
//                                    TagAddress = TagAddress + ",";
//                                    AddressLength++;
//                                }
//                            }
//                            else
//                            {
//                            }
//                        }
//                        catch (Exception ex)
//                        {
//                            ErrorLogger.LogError.ErrorLog("Error Create_SCADA_DIGITAL_TAGS() ", DateTime.Now.ToString(), " # " + ex.Message.ToString() + " # ", "No", 1);
//                            return 0;
//                        }
//                    }
//                    if (TagName!="" && TagAddress != "")
//                    {
//                        string c = "<Tag ID=\"" + TagIdCounter + "\">\n\t";
//                        string d = "<Name>" + TagName.Replace(" ", String.Empty).Trim() + "</Name>";
//                        string e = "\n\t<Type>" + TagType + "</Type>\n\t";
//                        string f = "<TagType>Random</TagType>\n\t";
//                        string g = "<Description>" + TagName.Replace(" ", String.Empty).Trim() + "</Description>\n\t";
//                        string h = "<Starting_Address>" + TagAddress + "</Starting_Address>\n\t";
//                        string i = "<Length>" + AddressLength + "</Length>\n\t<StartUp>" + StartUpTag + "</StartUp>\n\t";
//                        string j = "<Continuous>" + ContinuousTag + "</Continuous>\n\t<Time_Interval>No</Time_Interval>\n\t";
//                        string k = "<Event>No</Event>\n\t";
//                        string l = "<Event_Frequency>None</Event_Frequency>\n";
//                        string m = "</Tag>\n";
//                        NewTag = c + d + e + f + g + h + i + j + k + l + m;
//                        File.AppendAllText(fileName, NewTag);
//                        TagIdCounter++;
//                    }
//                    return 1;
//                }
//                else
//                {
//                    MessageBox.Show("There is no data in SCADA DIGITAL TAGS Sheet");
//                    return 1;
//                }
//            }
//            catch (Exception ex)
//            {
//                ErrorLogger.LogError.ErrorLog("Error Create_SCADA_DIGITAL_TAGS() ", DateTime.Now.ToString(), " # " + ex.Message.ToString() + " # ", "No", 1);
//                return 0;
//            }
//        }
//        #endregion
        
//        #region SCADA_Events_TAGS Generation
//        public int Create_Events_TAGS(DataTable Events)
//        {
//            try
//            {
//                string TagName = ""; string TagType = ""; string TagAddress = ""; int AddressLength = 0;
//                string ContinuousTag = ""; string StartUpTag = "";
//                if (Events != null)
//                {
//                    foreach (DataRow dr in Events.Rows)
//                    {
//                        try
//                        {
//                            if (dr["Event Group"].ToString() != "" && dr["PLC Address"].ToString() != "")//Tagname is not empty
//                            {
//                                if (TagName != "")
//                                {
//                                    string c = "<Tag ID=\"" + TagIdCounter + "\">\n\t";
//                                    string d = "<Name>" + TagName.Replace(" ", String.Empty).Trim() + "</Name>";
//                                    string e = "\n\t<Type>" + TagType + "</Type>\n\t";
//                                    string f = "<TagType>Random</TagType>\n\t";
//                                    string g = "<Description>" + TagName.Replace(" ", String.Empty).Trim() + "</Description>\n\t";
//                                    string h = "<Starting_Address>" + TagAddress + "</Starting_Address>\n\t";
//                                    string i = "<Length>" + AddressLength + "</Length>\n\t<StartUp>" + StartUpTag + "</StartUp>\n\t";
//                                    string j = "<Continuous>" + ContinuousTag + "</Continuous>\n\t<Time_Interval>No</Time_Interval>\n\t";
//                                    string k = "<Event>No</Event>\n\t";
//                                    string l = "<Event_Frequency>None</Event_Frequency>\n";
//                                    string m = "</Tag>\n";
//                                    NewTag = c + d + e + f + g + h + i + j + k + l + m;
//                                    File.AppendAllText(fileName, NewTag);

//                                    TagName = "";
//                                    AddressLength = 0;
//                                    TagIdCounter++;
//                                }
//                                TagName = dr["Event Group"].ToString()+ dr["Event Type"].ToString(); 
//                                TagType = "";
//                                if (dr["Datatype"].ToString() == "bit" || dr["Datatype"].ToString() == "Bit" || dr["Datatype"].ToString() == "BIT")
//                                {
//                                    TagType = "BOOL";
//                                }
//                                TagAddress = dr["PLC Address"].ToString();
//                                AddressLength++;

//                                if (dr["Continuous"].ToString() == "yes" || dr["Continuous"].ToString() == "Yes" || dr["Continuous"].ToString() == "YES")
//                                {
//                                    ContinuousTag = "Yes";
//                                }
//                                else if (dr["Continuous"].ToString() == "no" || dr["Continuous"].ToString() == "No" || dr["Continuous"].ToString() == " NO")
//                                {
//                                    ContinuousTag = "No";
//                                }
//                                else { ContinuousTag = "No"; }

//                                if (dr["StartUp"].ToString() == "yes" || dr["StartUp"].ToString() == "Yes" || dr["StartUp"].ToString() == "YES")
//                                {
//                                    StartUpTag = "Yes";
//                                }
//                                else if (dr["StartUp"].ToString() == "no" || dr["StartUp"].ToString() == "No" || dr["StartUp"].ToString() == " NO")
//                                {
//                                    StartUpTag = "No";
//                                }
//                                else { StartUpTag = "No"; }
//                            }
//                            else if (dr["Attribute Name"].ToString() != "")//AlarmTagname is not empty and wagon alarms are not empty
//                            {
//                                if (TagAddress != "")
//                                {
//                                    TagAddress = TagAddress + "," + dr["PLC Address"].ToString();
//                                    AddressLength++;
//                                }
//                                else
//                                {
//                                    ErrorLogger.LogError.ErrorLog("In 'Event Sheet' for column  Attribute Name =" + dr["Attribute Name"].ToString() + " PLC Address is missing at position " + AddressLength, DateTime.Now.ToString(), "", "No", 1);
//                                    TagAddress = TagAddress + ",";
//                                    AddressLength++;
//                                }
//                            }
//                            else
//                            {
//                            }
//                        }
//                        catch (Exception ex)
//                        {
//                            ErrorLogger.LogError.ErrorLog("Error Create_Events_TAGS() ", DateTime.Now.ToString(), " # " + ex.Message.ToString() + " # ", "No", 1);
//                            return 0;
//                        }
//                    }
//                    if (TagName!="" && TagAddress != "")
//                    {
//                            string c = "<Tag ID=\"" + TagIdCounter + "\">\n\t";
//                            string d = "<Name>" + TagName.Replace(" ", String.Empty).Trim() + "</Name>";
//                            string e = "\n\t<Type>" + TagType + "</Type>\n\t";
//                            string f = "<TagType>Random</TagType>\n\t";
//                            string g = "<Description>" + TagName.Replace(" ", String.Empty).Trim() + "</Description>\n\t";
//                            string h = "<Starting_Address>" + TagAddress + "</Starting_Address>\n\t";
//                            string i = "<Length>" + AddressLength + "</Length>\n\t<StartUp>" + StartUpTag + "</StartUp>\n\t";
//                            string j = "<Continuous>" + ContinuousTag + "</Continuous>\n\t<Time_Interval>No</Time_Interval>\n\t";
//                            string k = "<Event>No</Event>\n\t";
//                            string l = "<Event_Frequency>None</Event_Frequency>\n";
//                            string m = "</Tag>\n";
//                            NewTag = c + d + e + f + g + h + i + j + k + l + m;
//                            File.AppendAllText(fileName, NewTag);
//                            TagIdCounter++;
//                    }
//                    return 1;
//                }
//                else
//                {
//                    MessageBox.Show("There is no data in Events Sheet");
//                    return 1;
//                }
//            }
//            catch (Exception ex)
//            {
//                ErrorLogger.LogError.ErrorLog("Error Create_Events_TAGS() ", DateTime.Now.ToString(), " # " + ex.Message.ToString() + " # ", "No", 1);
//                return 0;
//            }
//        }
//        #endregion

//        #region SCADA_Analog_TAGS Generation
//        public int Create_SCADA_Analog_TAGS(DataTable SCADA_Analog)
//        {
//            try
//            {
//                string TagName = ""; string TagType = ""; string TagAddress = ""; int AddressLength = 0; bool REALtype = false;
//                string ContinuousTag = ""; string StartUpTag = "";
//                if (SCADA_Analog != null) //check table is not empty
//                {
//                    foreach (DataRow dr in SCADA_Analog.Rows) //for each row in table
//                    {
//                        try
//                        {
//                            //it execute only when new tag is arrive
//                            if (dr["Group"].ToString() != "" && dr["PLC Address"].ToString() != "")//rows Tagname and address not empty
//                            {
//                                if (TagName != "") //if tagname is not empty
//                                {
//                                    string c = "<Tag ID=\"" + TagIdCounter + "\">\n\t";
//                                    string d = "<Name>" + TagName.Replace(" ", String.Empty).Trim() + "</Name>";
//                                    string e = "\n\t<Type>" + TagType + "</Type>\n\t";
//                                    string f = "<TagType>Random</TagType>\n\t";
//                                    string g = "<Description>" + TagName.Replace(" ", String.Empty).Trim() + "</Description>\n\t";
//                                    string h = "<Starting_Address>" + TagAddress + "</Starting_Address>\n\t";
//                                    string i = "<Length>" + AddressLength + "</Length>\n\t<StartUp>" + StartUpTag + "</StartUp>\n\t";
//                                    string j = "<Continuous>" + ContinuousTag + "</Continuous>\n\t<Time_Interval>No</Time_Interval>\n\t";
//                                    string k = "<Event>No</Event>\n\t";
//                                    string l = "<Event_Frequency>None</Event_Frequency>\n";
//                                    string m = "</Tag>\n";
//                                    NewTag = c + d + e + f + g + h + i + j + k + l + m;
//                                    File.AppendAllText(fileName, NewTag);

//                                    REALtype = false;
//                                    TagName = "";
//                                    AddressLength = 0;
//                                    TagAddress = "";
//                                    TagIdCounter++;
//                                }

//                                //initialise tag type tag addresses
//                                TagName = dr["Group"].ToString() + dr["Attribute Name"].ToString(); 
//                                TagType = "";
//                                if (dr["Datatype"].ToString() == "bit" || dr["Datatype"].ToString() == "Bit" || dr["Datatype"].ToString() == "BIT")
//                                {
//                                    TagType = "BOOL";
//                                }
//                                else if (dr["Datatype"].ToString() == "int" || dr["Datatype"].ToString() == "Int" || dr["Datatype"].ToString() == "INT")
//                                {
//                                    TagType = "INT";
//                                }
//                                else if (dr["Datatype"].ToString() == "data register" || dr["Datatype"].ToString() == "Data Register" || dr["Datatype"].ToString() == "DATA REGISTER")
//                                {
//                                    TagType = "INT";
//                                }
//                                else if (dr["Datatype"].ToString() == "real" || dr["Datatype"].ToString() == "Real" || dr["Datatype"].ToString() == "Real")
//                                {
//                                    TagType = "Real";
//                                    REALtype = true;
//                                }

//                                if (REALtype == false)
//                                {
//                                    TagAddress = TagAddress + dr["PLC Address"].ToString();
//                                    AddressLength++;
//                                }
//                                else
//                                {
//                                    TagAddress = TagAddress + dr["PLC Address"].ToString();
//                                    AddressLength++;

//                                    string NextAddress = getNextRealAdress(dr["PLC Address"].ToString());
//                                    if (NextAddress != "")
//                                    {
//                                        TagAddress = TagAddress + NextAddress;
//                                        AddressLength++;
//                                    }
//                                }

//                                if (dr["Continuous"].ToString() == "yes" || dr["Continuous"].ToString() == "Yes" || dr["Continuous"].ToString() == "YES")
//                                {
//                                    ContinuousTag = "Yes";
//                                }
//                                else if (dr["Continuous"].ToString() == "no" || dr["Continuous"].ToString() == "No" || dr["Continuous"].ToString() == " NO")
//                                {
//                                    ContinuousTag = "No";
//                                }
//                                else { ContinuousTag = "No"; }

//                                if (dr["StartUp"].ToString() == "yes" || dr["StartUp"].ToString() == "Yes" || dr["StartUp"].ToString() == "YES")
//                                {
//                                    StartUpTag = "Yes";
//                                }
//                                else if (dr["StartUp"].ToString() == "no" || dr["StartUp"].ToString() == "No" || dr["StartUp"].ToString() == " NO")
//                                {
//                                    StartUpTag = "No";
//                                }
//                                else { StartUpTag = "No"; }
//                            }
//                            //execute and update address
//                            else if (dr["Description"].ToString() != "")//tagaddress tagaddress is not empty
//                            {
//                                if (dr["PLC Address"].ToString() != "") //tagaddress is also not null
//                                {
//                                    if (REALtype == false)
//                                    {
//                                        TagAddress = TagAddress + "," + dr["PLC Address"].ToString();
//                                        AddressLength++;
//                                    }
//                                    else
//                                    {
//                                        TagAddress = TagAddress + "," + dr["PLC Address"].ToString();
//                                        AddressLength++;

//                                        string NextAddress = getNextRealAdress(dr["PLC Address"].ToString());
//                                        if (NextAddress != "")
//                                        {
//                                            TagAddress = TagAddress + NextAddress;
//                                            AddressLength++;
//                                        }
//                                    }
//                                }
//                                else
//                                {
//                                    ErrorLogger.LogError.ErrorLog("In 'ANALOG TAGS Sheet' for column  Description=" + dr["Description"].ToString() + " PLC Address is missing at position " + AddressLength, DateTime.Now.ToString(), "", "No", 1);
//                                    TagAddress = TagAddress + ",";
//                                    AddressLength++;
//                                }
//                            }
//                            else
//                            {
//                            }
//                        }
//                        catch (Exception ex)
//                        {
//                            ErrorLogger.LogError.ErrorLog("Error Create_SCADA_Analog_TAGS() ", DateTime.Now.ToString(), " # " + ex.Message.ToString() + " # ", "No", 1);
//                            return 0;
//                        }
//                    }
//                    if (TagName != "" && TagAddress != "")
//                    {
//                        string c = "<Tag ID=\"" + TagIdCounter + "\">\n\t";
//                        string d = "<Name>" + TagName.Replace(" ", String.Empty).Trim() + "</Name>";
//                        string e = "\n\t<Type>" + TagType + "</Type>\n\t";
//                        string f = "<TagType>Random</TagType>\n\t";
//                        string g = "<Description>" + TagName.Replace(" ", String.Empty).Trim() + "</Description>\n\t";
//                        string h = "<Starting_Address>" + TagAddress + "</Starting_Address>\n\t";
//                        string i = "<Length>" + AddressLength + "</Length>\n\t<StartUp>" + StartUpTag + "</StartUp>\n\t";
//                        string j = "<Continuous>" + ContinuousTag + "</Continuous>\n\t<Time_Interval>No</Time_Interval>\n\t";
//                        string k = "<Event>No</Event>\n\t";
//                        string l = "<Event_Frequency>None</Event_Frequency>\n";
//                        string m = "</Tag>\n";
//                        NewTag = c + d + e + f + g + h + i + j + k + l + m;
//                        File.AppendAllText(fileName, NewTag);
//                        REALtype = false;
//                        TagAddress = "";
//                        TagIdCounter++;
//                    }
//                    return 1;
//                }
//                else
//                {
//                    MessageBox.Show("There is no data in SCADA Analog TAGS Sheet");
//                    return 1;
//                }
//            }
//            catch (Exception ex)
//            {
//                ErrorLogger.LogError.ErrorLog("Error Create_SCADA_Analog_TAGS() ", DateTime.Now.ToString(), " # " + ex.Message.ToString() + " # ", "No", 1);
//                return 0;
//            }
//        }
//        #endregion
                
//        #region SCADA_Datalog_TAGS Generation
//        public int Create_Datalog_TAGS(DataTable SCADA_Datalog)
//        {
//            try
//            {
//                string TagName = ""; string TagType = ""; string TagAddress = ""; int AddressLength = 0; bool REALtype = false;
//                string ContinuousTag = ""; string StartUpTag = "";
//                if (SCADA_Datalog != null) //check table is not empty
//                {
//                    foreach (DataRow dr in SCADA_Datalog.Rows) //for each row in table
//                    {
//                        try
//                        {
//                            //it execute only when new tag is arrive
//                            if (dr["GROUP"].ToString() != "" && dr["PLC Address"].ToString() != "")//rows Tagname and address not empty  // 
//                            {
//                                if (TagName != "") //if tagname is not empty
//                                {
//                                    string c = "<Tag ID=\"" + TagIdCounter + "\">\n\t";
//                                    string d = "<Name>" + TagName.Replace(" ", String.Empty).Trim() + "</Name>";
//                                    string e = "\n\t<Type>" + TagType + "</Type>\n\t";
//                                    string f = "<TagType>Random</TagType>\n\t";
//                                    string g = "<Description>" + TagName.Replace(" ", String.Empty).Trim() + "</Description>\n\t";
//                                    string h = "<Starting_Address>" + TagAddress + "</Starting_Address>\n\t";
//                                    string i = "<Length>" + AddressLength + "</Length>\n\t<StartUp>" + StartUpTag + "</StartUp>\n\t";
//                                    string j = "<Continuous>" + ContinuousTag + "</Continuous>\n\t<Time_Interval>No</Time_Interval>\n\t";
//                                    string k = "<Event>No</Event>\n\t";
//                                    string l = "<Event_Frequency>None</Event_Frequency>\n";
//                                    string m = "</Tag>\n";
//                                    NewTag = c + d + e + f + g + h + i + j + k + l + m;
//                                    File.AppendAllText(fileName, NewTag);

//                                    REALtype = false;
//                                    TagName = "";
//                                    AddressLength = 0;
//                                    TagAddress = "";
//                                    TagIdCounter++;
//                                }

//                                //initialise tag type tag addresses
//                                TagName = dr["GROUP"].ToString() + dr["Attribute Name"].ToString();
//                                TagType = "";
//                                if (dr["Datatype"].ToString() == "bit" || dr["Datatype"].ToString() == "Bit" || dr["Datatype"].ToString() == "BIT")
//                                {
//                                    TagType = "BOOL";
//                                }
//                                else if (dr["Datatype"].ToString() == "int" || dr["Datatype"].ToString() == "Int" || dr["Datatype"].ToString() == "INT")
//                                {
//                                    TagType = "INT";
//                                }
//                                else if (dr["Datatype"].ToString() == "data register" || dr["Datatype"].ToString() == "Data Register" || dr["Datatype"].ToString() == "DATA REGISTER")
//                                {
//                                    TagType = "INT";
//                                }
//                                else if (dr["Datatype"].ToString() == "real" || dr["Datatype"].ToString() == "Real" || dr["Datatype"].ToString() == "Real")
//                                {
//                                    TagType = "INT";
//                                    REALtype = true;
//                                }

//                                if (REALtype == false)
//                                {
//                                    TagAddress = TagAddress + dr["PLC Address"].ToString();
//                                    AddressLength++;
//                                }
//                                else
//                                {
//                                    TagAddress = TagAddress + dr["PLC Address"].ToString();
//                                    AddressLength++;

//                                    string NextAddress = getNextRealAdress(dr["PLC Address"].ToString());
//                                    if (NextAddress != "")
//                                    {
//                                        TagAddress = TagAddress + NextAddress;
//                                        AddressLength++;
//                                    }
//                                }

//                                if (dr["Continuous"].ToString() == "yes" || dr["Continuous"].ToString() == "Yes" || dr["Continuous"].ToString() == "YES")
//                                {
//                                    ContinuousTag = "Yes";
//                                }
//                                else if (dr["Continuous"].ToString() == "no" || dr["Continuous"].ToString() == "No" || dr["Continuous"].ToString() == " NO")
//                                {
//                                    ContinuousTag = "No";
//                                }
//                                else { ContinuousTag = "No"; }

//                                if (dr["StartUp"].ToString() == "yes" || dr["StartUp"].ToString() == "Yes" || dr["StartUp"].ToString() == "YES")
//                                {
//                                    StartUpTag = "Yes";
//                                }
//                                else if (dr["StartUp"].ToString() == "no" || dr["StartUp"].ToString() == "No" || dr["StartUp"].ToString() == " NO")
//                                {
//                                    StartUpTag = "No";
//                                }
//                                else { StartUpTag = "No"; }
//                            }
//                            //execute each time and update address
//                            else if (dr["Description"].ToString() != "" && TagName != "")//AlarmTagname attribute is not empty
//                            {
//                                if (dr["PLC Address"].ToString() != "") //tagaddress is also not null
//                                {

//                                    if (REALtype == false)
//                                    {
//                                        TagAddress = TagAddress + "," + dr["PLC Address"].ToString();
//                                        AddressLength++;
//                                    }
//                                    else
//                                    {
//                                        TagAddress = TagAddress + "," + dr["PLC Address"].ToString();
//                                        AddressLength++;

//                                        string NextAddress = getNextRealAdress(dr["PLC Address"].ToString());
//                                        if (NextAddress != "")
//                                        {
//                                            TagAddress = TagAddress + NextAddress;
//                                            AddressLength++;
//                                        }
//                                    }
//                                }
//                                else
//                                {
//                                    ErrorLogger.LogError.ErrorLog("In 'DATALOG Sheet' for column  Description=" + dr["Description"].ToString() + " PLC Address is missing at position " + AddressLength, DateTime.Now.ToString(), "", "No", 1);
//                                    TagAddress = TagAddress + ",";
//                                    AddressLength++;
//                                }
//                            }
//                            else if (TagName != "" && dr["PLC Address"].ToString() == "" && dr["GROUP"].ToString() == "" && dr["Attribute Name"].ToString() == "" && dr["Datatype"].ToString() == "")
//                            {
//                                string c = "<Tag ID=\"" + TagIdCounter + "\">\n\t";
//                                string d = "<Name>" + TagName.Replace(" ", String.Empty).Trim() + "</Name>";
//                                string e = "\n\t<Type>" + TagType + "</Type>\n\t";
//                                string f = "<TagType>Random</TagType>\n\t";
//                                string g = "<Description>" + TagName.Replace(" ", String.Empty).Trim() + "</Description>\n\t";
//                                string h = "<Starting_Address>" + TagAddress + "</Starting_Address>\n\t";
//                                string i = "<Length>" + AddressLength + "</Length>\n\t<StartUp>" + StartUpTag + "</StartUp>\n\t";
//                                string j = "<Continuous>" + ContinuousTag + "</Continuous>\n\t<Time_Interval>No</Time_Interval>\n\t";
//                                string k = "<Event>No</Event>\n\t";
//                                string l = "<Event_Frequency>None</Event_Frequency>\n";
//                                string m = "</Tag>\n";
//                                NewTag = c + d + e + f + g + h + i + j + k + l + m;
//                                File.AppendAllText(fileName, NewTag);

//                                REALtype = false;
//                                TagName = "";
//                                AddressLength = 0;
//                                TagAddress = "";
//                                TagIdCounter++;
//                            }
//                            else
//                            {

//                            }
//                        }
//                        catch (Exception ex)
//                        {
//                            ErrorLogger.LogError.ErrorLog("Error Create_Datalog_TAGS() ", DateTime.Now.ToString(), " # " + ex.Message.ToString() + " # ", "No", 1);
//                            return 0;
//                        }
//                    }
//                    if (TagName != "" && TagAddress != "")
//                    {
//                        string c = "<Tag ID=\"" + TagIdCounter + "\">\n\t";
//                        string d = "<Name>" + TagName.Replace(" ", String.Empty).Trim() + "</Name>";
//                        string e = "\n\t<Type>" + TagType + "</Type>\n\t";
//                        string f = "<TagType>Random</TagType>\n\t";
//                        string g = "<Description>" + TagName.Replace(" ", String.Empty).Trim() + "</Description>\n\t";
//                        string h = "<Starting_Address>" + TagAddress + "</Starting_Address>\n\t";
//                        string i = "<Length>" + AddressLength + "</Length>\n\t<StartUp>" + StartUpTag + "</StartUp>\n\t";
//                        string j = "<Continuous>" + ContinuousTag + "</Continuous>\n\t<Time_Interval>No</Time_Interval>\n\t";
//                        string k = "<Event>No</Event>\n\t";
//                        string l = "<Event_Frequency>None</Event_Frequency>\n";
//                        string m = "</Tag>\n";
//                        NewTag = c + d + e + f + g + h + i + j + k + l + m;
//                        File.AppendAllText(fileName, NewTag);
//                        REALtype = false;
//                        TagAddress = "";
//                        TagIdCounter++;
//                    }
//                    return 1;
//                }
//                else
//                {
//                    MessageBox.Show("There is no data in SCADA Data TAGS Sheet");
//                    return 1;
//                }
//            }
//            catch (Exception ex)
//            {
//                ErrorLogger.LogError.ErrorLog("Error Create_Datalog_TAGS() ", DateTime.Now.ToString(), " # " + ex.Message.ToString() + " # ", "No", 1);
//                return 0;
//            }
//        }
//        #endregion
        
//        //function to calculate next address for real data typw
//        #region getNextRealAdress 
//        public static string getNextRealAdress(string input)
//        {
//            try
//            {
//                string alpha="";
//                string num="";
//                //string special="";

//                for (int i = 0; i < input.Length; i++)
//                {
//                    if (Char.IsDigit(input[i]))
//                    { num = num + input[i]; }
//                    else if ((input[i] >= 'A' && input[i] <= 'Z') || (input[i] >= 'a' && input[i] <= 'z'))
//                    { alpha = alpha + input[i]; }
//                    else
//                    { }
//                        //special=special+input[i];
//                }

//                int a = Convert.ToInt32(num);
//                a = a + 1;
//                string NextAddr = "," + alpha + a.ToString();

//                return NextAddr;
//            }
//            catch(Exception)
//            { return ""; }
//        }
//#endregion

        private void Form1_Load(object sender, System.EventArgs e)
        {    
            //var instances = SqlDataSourceEnumerator.Instance.GetDataSources();
            //foreach (DataRow instance in instances.AsEnumerable())
            //{
            //    //Console.WriteLine($"ServerName: {instance["ServerName"]}; "+" Instance: {instance["InstanceName"]}");
            //    string a = instance["ServerName"].ToString();
            //    string b = instance["InstanceName"].ToString();
            //    comboBox1.Items.Add(a);
            //    //comboBox1.Items.Add($"ServerName: {instance["ServerName"]}; "+" Instance: {instance["InstanceName"]}");
            //}


            //DataTable instances = SqlDataSourceEnumerator.Instance.GetDataSources();
            //foreach (DataRow row in instances.Rows)
            //{
            //    string name = row["ServerName"].ToString();
            //    if (row["InstanceName"] != null && row["InstanceName"].ToString() != string.Empty)
            //        name += string.Format(@"{0}", row["InstanceName"]);
            //    this.comboBox1.Items.Add(name);
            //}
        
        }
        private void Btn_OpenNewForm_Click(object sender, EventArgs e)
        {
            pnlDatabaseSheet.Visible = false; // Hide other panel

            pnlXmlTagGeneration.Controls.Clear();

            Form2 form2 = new Form2();
            form2.TopLevel = false;
            form2.FormBorderStyle = FormBorderStyle.None;
            form2.Dock = DockStyle.Fill;

            pnlXmlTagGeneration.Controls.Add(form2);
            pnlXmlTagGeneration.Visible = true;
            pnlXmlTagGeneration.BringToFront(); // Bring to front
            form2.Show();
        }

        private void Btn_DatabaseSheetGen_Click(object sender, EventArgs e)
        {
            pnlXmlTagGeneration.Visible = false; // Hide other panel

            pnlDatabaseSheet.Controls.Clear();

            Form3 form3 = new Form3();
            form3.TopLevel = false;
            form3.FormBorderStyle = FormBorderStyle.None;
            form3.Dock = DockStyle.Fill;

            pnlDatabaseSheet.Controls.Add(form3);
            pnlDatabaseSheet.Visible = true;
            pnlDatabaseSheet.BringToFront(); // Bring to front
            form3.Show();
        }


        private void AddCloseButtonToPanel(Panel panel)
        {
            Button btnClose = new Button
            {
                Text = "X",
                Font = new Font("Arial", 10, FontStyle.Bold),
                ForeColor = Color.White,
                BackColor = Color.Red,
                Size = new Size(30, 30),
                Location = new Point(panel.Width - 35, 5),
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };

            btnClose.Click += (s, e) => panel.Visible = false;
            panel.Controls.Add(btnClose);
        }


        private void CloseParentPanel_Click(object sender, EventArgs e)
        {
            var button = sender as Button;
            var panel = button?.Parent as Panel;
            if (panel != null)
                panel.Visible = false;
        }
        private void Btn_SqlServerConnection_Click(object sender, EventArgs e)
        {
            pnlXmlTagGeneration.Visible = false; // Hide other panel if visible

            pnlDatabaseSheet.Controls.Clear(); // Clear previous controls

            Form4 form4 = new Form4();
            form4.TopLevel = false;
            form4.FormBorderStyle = FormBorderStyle.None;
            form4.Dock = DockStyle.Fill;

            pnlDatabaseSheet.Controls.Add(form4);
            pnlDatabaseSheet.Visible = true;
            pnlDatabaseSheet.BringToFront(); // Bring to front
            form4.Show();
        }




        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void comboBox1_SelectedIndexChanged_1(object sender, EventArgs e)
        {

        }

        private void panel1_Paint(object sender, PaintEventArgs e)
        {

        }
    }
}
