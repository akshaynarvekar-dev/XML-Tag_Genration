using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace Tag_SqlMasterTable_Genration_app
{
    public partial class Form3 : Form
    {
        public Form3()
        {
            InitializeComponent();
        }

        private void btn_Generate_Click(object sender, EventArgs e)
        {
            txt_Output.Clear();

            List<string> allInputs = new List<string>
            {
                txt_ExcelInput1.Text,
                txt_ExcelInput2.Text,
                txt_ExcelInput3.Text
            };

            StringBuilder outputBuilder = new StringBuilder();

            // 🔽 Add alarm header row
            outputBuilder.AppendLine("AlarmName\tAlarmText\tAlarmHelp\tisACK\tisON\tisOFF\tAlarmPriority\tCausesDownTime\tAlarmSerialNumber\tAlarmGroup\tAlarmAddress\tAlarmOnCondition\tAlarmOFFCondition\tSrNo\tupdateStatus");

            int serialNumber = 1;

            foreach (var sheetText in allInputs)
            {
                var lines = sheetText.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
                if (lines.Length < 2)
                    continue;

                var headers = lines[0].Split('\t').Select(h => h.Trim().ToLower()).ToList();

                int alarmMsgIndex = headers.IndexOf("alarm message");
                int plcAddressIndex = headers.IndexOf("plc address");
                int alarmGroupIndex = headers.IndexOf("alarm group");

                if (alarmMsgIndex == -1 || plcAddressIndex == -1 || alarmGroupIndex == -1)
                    continue; // Not an alarm sheet, go to next


                var dataLines = lines.Skip(1);

                foreach (var line in dataLines)
                {
                    var cols = line.Split('\t');
                    if (cols.Length <= Math.Max(alarmMsgIndex, plcAddressIndex))
                        continue;

                    string alarmMsg = cols[alarmMsgIndex].Trim();
                    string plcAddr = cols[plcAddressIndex].Trim();

                    if (string.IsNullOrWhiteSpace(alarmMsg) || string.IsNullOrWhiteSpace(plcAddr))
                        continue;

                    string groupRaw = cols[alarmGroupIndex].Trim();
                    string groupClean = CleanGroupName(groupRaw);

                    string row = string.Join("\t", new string[]
                    {
                        alarmMsg,
                        alarmMsg,
                        "NULL",
                        "0",
                        "0",
                        "1",
                        "high",
                        "0",
                        serialNumber.ToString(),
                        groupClean,
                        plcAddr,
                        "1",
                        "0",
                        serialNumber.ToString(),
                        "YES"
                    });

                    outputBuilder.AppendLine(row);
                    serialNumber++;
                }
            }

            // 🔽 Add Event Sheet parsing here (for txt_ExcelInput2)
            // 🔽 Add Event Sheet parsing here (for txt_ExcelInput2)
            string eventSheetText = txt_ExcelInput2.Text;
            var eventLines = eventSheetText.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);

            if (eventLines.Length > 1)
            {
                outputBuilder.AppendLine(); // Add empty line
                outputBuilder.AppendLine("EventName\tEventText\tEventAddress\tEventGroup\tEventOnCondition\tEventSerialNo\tEventOFFCondition\tWagonOperation\tStationNo");

                var headers = eventLines[0].Split('\t').Select(h => h.Trim().ToLower()).ToList();
                int eventGroupIndex = headers.IndexOf("event group");
                int attributeNameIndex = headers.IndexOf("attribute name");
                int plcAddrIndex = headers.IndexOf("plc address");
                int descIndex = headers.IndexOf("description");

                // Map for tracking group-wise EventSerialNo
                int eventSerial = 1;

                foreach (var line in eventLines.Skip(1))
                {
                    var cols = line.Split('\t');
                    if (cols.Length <= Math.Max(attributeNameIndex, plcAddrIndex))
                        continue;

                    string eventName = cols[attributeNameIndex].Trim();
                    string eventText = eventName;
                    string eventAddress = plcAddrIndex >= 0 ? cols[plcAddrIndex].Trim() : "";
                    string eventGroup = eventGroupIndex >= 0 ? cols[eventGroupIndex].Trim() : "";
                    string description = descIndex >= 0 && descIndex < cols.Length ? cols[descIndex].Trim() : "";

                    if (string.IsNullOrWhiteSpace(eventName) || string.IsNullOrWhiteSpace(eventAddress))
                        continue;

                    // Group-based EventSerialNo
                    

                    // Always NA for WagonOperation
                    string wagonOp = "NA";

                    // StationNo from [Dxxxx] in description
                    string stationNo = ExtractStationNoFromDescription(description);

                    string row = string.Join("\t", new string[]
                    {
        eventName,
        eventText,
        eventAddress,
        eventGroup,
        "1",
        eventSerial.ToString(),
        "0",
        wagonOp,
        stationNo
                    });

                    outputBuilder.AppendLine(row);
                    eventSerial++;
                }

            }

            // 🔽 Add Station Info Sheet parsing here (for txt_ExcelInput3)
            // 🔽 Add Station Info Sheet parsing here (for txt_ExcelInput3)
            // ✅ Station Info Sheet: Only output 3 columns for 19 predefined stations (dynamic lookup)
            string stationInputText = txt_ExcelInput3.Text;
            var stationLines = stationInputText.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);

            if (stationLines.Length > 1)
            {
                outputBuilder.AppendLine(); // Empty line before station data
                outputBuilder.AppendLine("StationNumber\tShortStnName\tStationName\tSendToWebIndiscada\tSequenceNumber\tStationDimension\tConstructionMaterial\tOtherInfoOfStation\tStnDipTimeRange\tMaintainenceScheduleDate\tCurrentLoadNumber\tPartNumber\tActualConductivity\tTempLowSetValue\tTempHighSetValue\tActualTemp\tTimeAboveSetTemp_SP\tTimeAboveSetTemp_PV\tSetCurrentValue\tActualCurrent_Amp\tActualVoltage_PV\tActualAmpHr\tSetPointVoltage\tpHLowSetValue\tpHHighSetValue\tpHActualValue\tDosingPumpDetails\tLastDosingDateTime\tDosingQty\tDosingSetPoints\tDosingActual_AmpHr\tEnergyConsumedKW\tActualTempMinLimit\tActualTempMaxLimit\tSetTempMinLimit\tSetTempMaxLimit\tSetTemp\tisTempControllerPresent\tispHMeterPresent\tisRectifierPresent\tTempStnName\tTemperatureValueIndex\tCurrentValueIndex\tpHValueIndex\tConductivityValueIndex\tVoltageValueIndex\tSrNo\tupdateStatus");

                Dictionary<string, int> headerFlags = new Dictionary<string, int>();
                for (int i = 0; i < stationLines.Length; i++)
                {
                    if (stationLines[i].ToLower().StartsWith("st. no")) break;

                    var parts = stationLines[i].Split('\t');
                    if (parts.Length >= 2 && int.TryParse(parts[1].Trim(), out int flag))
                    {
                        headerFlags[parts[0].Trim().ToLower()] = flag;
                    }
                }

                int tempIndex = 0;
                int rectIndex = 0;
                int currentIndex = 0;
                int phIndex = 0;


                string[] headers = stationLines.First(line => line.ToLower().Contains("st. no")).Split('\t');
                var headerMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < headers.Length; i++)
                    headerMap[headers[i].Trim()] = i;

                int stNoIndex = headerMap.ContainsKey("St. No.") ? headerMap["St. No."] : -1;
                int tankNameIndex = headerMap.ContainsKey("Tank Name") ? headerMap["Tank Name"] : -1;

                if (stNoIndex == -1 || tankNameIndex == -1)
                {
                    MessageBox.Show("Missing 'St. No.' or 'Tank Name' columns.");
                    return;
                }

                var dataLines = stationLines
                    .SkipWhile(line => !line.ToLower().StartsWith("st. no"))
                    .Skip(1)
                    .ToList();

                // ✅ Sort by StationNumber (stNoIndex already set above)
                dataLines = dataLines
                    .Where(line =>
                    {
                        var parts = line.Split('\t');
                        return parts.Length > stNoIndex && int.TryParse(parts[stNoIndex].Trim(), out _);
                    })
                    .OrderBy(line =>
                    {
                        var parts = line.Split('\t');
                        return int.Parse(parts[stNoIndex].Trim());
                    })
                    .ToList();

                var processedStations = new HashSet<string>(); // To track unique stations

                bool isSecondBlock = false;

                foreach (var line in dataLines)
                {
                    if ((line.Contains("Cross transfer Pre dip")) || (line.Contains("Cross Trolly")))
                    {
                        isSecondBlock = true;
                    }

                    var cols = line.Split('\t');
                    if (cols.Length <= Math.Max(stNoIndex, tankNameIndex)) continue;

                    if (!int.TryParse(cols[stNoIndex].Trim(), out int stationNumber)) continue;

                    string tankName = cols[tankNameIndex].Trim();
                    string stationKey = $"{stationNumber}|{tankName}";
                    if (processedStations.Contains(stationKey)) continue;
                    processedStations.Add(stationKey);

                    string[] row = new string[47];
                    row[0] = stationNumber.ToString();
                    row[1] = tankName.Length >= 2 ? tankName.Substring(0, 2) : tankName;
                    row[2] = tankName;
                    row[3] = "NULL";

                    // ✅ Assign SequenceNumber
                    row[4] = isSecondBlock ? "2" : "1";

                    for (int j = 5; j <= 12; j++) row[j] = "NULL"; // Default NULLs
                    row[10] = currentIndex.ToString(); currentIndex++; // CurrentLoadNumber

                    int tempColIndex = headerMap.ContainsKey("Temp") ? headerMap["Temp"] : -1;
                    int rectColIndex = headerMap.ContainsKey("Rect") ? headerMap["Rect"] : -1;
                    int phColIndex = headerMap.ContainsKey("pH") ? headerMap["pH"] : -1;
                    int dosingColIndex = headerMap.ContainsKey("Dosing") ? headerMap["Dosing"] : -1;


                    // ---- TEMP ----
                    bool hasTemp = tempColIndex != -1 &&
                                   cols.Length > tempColIndex &&
                                   !string.IsNullOrWhiteSpace(cols[tempColIndex]) &&
                                   cols[tempColIndex].Trim().StartsWith("T", StringComparison.OrdinalIgnoreCase);

                    if (hasTemp)
                    {
                        row[13] = row[14] = row[15] = tempIndex.ToString();
                        row[37] =row[36] ="1";
                        row[41] = tempIndex.ToString();
                        tempIndex++;
                        row[35] = "NULL";
                    }
                    else
                    {
                        row[13] = row[14] = row[15] = "NULL";
                        row[37] = row[36] = "NULL";
                        row[41] = "NULL";
                    }

                    row[16] = row[17] = "NULL";

                    // ---- RECTIFIER ----
                    bool hasRect = rectColIndex != -1 &&cols.Length > rectColIndex &&!string.IsNullOrWhiteSpace(cols[rectColIndex]) &&
                    cols[rectColIndex].Trim().StartsWith("R", StringComparison.OrdinalIgnoreCase);


                    if (hasRect)
                    {
                        row[18] = row[19] = row[20] = rectIndex.ToString(); // Rectifier fields
                        row[21] = rectIndex.ToString();
                        row[42] = row[45] = rectIndex.ToString();  // CurrentValueIndex
                        row[39] = "1";                   // isRectifierPresent

                        rectIndex++;
                    }
                    else
                    {
                        row[18] = row[19] = row[20] = row[21] = row[45] = "NULL";               // VoltageValueIndex
                        row[42] = "NULL";               // CurrentValueIndex
                        row[39] = "NULL";               // isRectifierPresent
                        row[34] = "NULL";
                        row[35] = "NULL";
                    }



                    // ---- pH METER ----
                    bool hasPH = phColIndex != -1 &&
                                 cols.Length > phColIndex &&
                                 !string.IsNullOrWhiteSpace(cols[phColIndex]) &&
                                 cols[phColIndex].Trim().StartsWith("P", StringComparison.OrdinalIgnoreCase);

                    if (hasPH)
                    {
                        row[23] = row[24] = row[25] = phIndex.ToString();
                        row[43] = phIndex.ToString();
                        row[38] = "1";
                        phIndex++;
                    }
                    else
                    {
                        row[23] = row[24] = row[25] = "NULL";
                        row[43] = "NULL";
                        row[38] = "NULL";
                    }



                    // Set default NULLs but skip 23–25 which are pH value positions
                    
                    for (int j = 22; j <= 34; j++)
                    {
                        if (j != 23 && j != 24 && j != 25 && j != 35)
                            row[j] = "NULL";
                    }


                    row[40] = "NULL"; // TempStnName
                    row[44] = "NULL"; // ConductivityValueIndex, VoltageValueIndex
                    row[46] = stationNumber.ToString(); // SrNo


                    // ---- DOSING PUMP (D) ----
                    bool hasDosing = dosingColIndex != -1 &&
                                     cols.Length > dosingColIndex &&
                                    !string.IsNullOrWhiteSpace(cols[dosingColIndex]) &&
                                     cols[dosingColIndex].Trim().StartsWith("D", StringComparison.OrdinalIgnoreCase);

                    if (hasDosing)
                    {
                        row[28] = row[29] = row[30] = "1";
                        

                    }
                    else
                    {
                        row[28] = row[29] = row[30] = "NULL";
                    }




                    //// ---- HEATER ----
                    //int heaterColIndex = headerMap.ContainsKey("Heater") ? headerMap["Heater"] : -1;
                    //bool hasHeater = heaterColIndex != -1 &&
                    //                 cols.Length > heaterColIndex &&
                    //                 !string.IsNullOrWhiteSpace(cols[heaterColIndex]) &&
                    //                 cols[heaterColIndex].Trim().StartsWith("H", StringComparison.OrdinalIgnoreCase);

                    //row[35] = hasHeater ? "1" : "NULL";

                    //// ---- LEVEL SENSOR (LS) ----
                    //int lsColIndex = headerMap.ContainsKey("Level Sensor") ? headerMap["Level Sensor"] : -1;
                    //bool hasLS = lsColIndex != -1 &&
                    //             cols.Length > lsColIndex &&
                    //             !string.IsNullOrWhiteSpace(cols[lsColIndex]) &&
                    //             cols[lsColIndex].Trim().StartsWith("LS", StringComparison.OrdinalIgnoreCase);

                    //row[36] = hasLS ? "1" : "NULL";

                    //// ---- FILTER (F) ----
                    //int filterColIndex = headerMap.ContainsKey("Filter") ? headerMap["Filter"] : -1;
                    //bool hasFilter = filterColIndex != -1 &&
                    //                 cols.Length > filterColIndex &&
                    //                 !string.IsNullOrWhiteSpace(cols[filterColIndex]) &&
                    //                 cols[filterColIndex].Trim().StartsWith("F", StringComparison.OrdinalIgnoreCase);

                    //row[27] = hasFilter ? "1" : "NULL"; // Reusing an existing column for filter if any or repurpose

                    //// ---- SOLENOID VALVE (S) ----
                    //int solenoidColIndex = headerMap.ContainsKey("Solonide Valve") ? headerMap["Solonide Valve"] : -1;
                    //bool hasSolenoid = solenoidColIndex != -1 &&
                    //                   cols.Length > solenoidColIndex &&
                    //                   !string.IsNullOrWhiteSpace(cols[solenoidColIndex]) &&
                    //                   cols[solenoidColIndex].Trim().StartsWith("SV", StringComparison.OrdinalIgnoreCase);

                    //row[28] = hasSolenoid ? "1" : "NULL"; // Reusing an existing column or assign new

                    //// ---- BASE BARREL (BB) ----
                    //int bbColIndex = headerMap.ContainsKey("Base Barrel") ? headerMap["Base Barrel"] : -1;
                    //bool hasBB = bbColIndex != -1 &&
                    //             cols.Length > bbColIndex &&
                    //             !string.IsNullOrWhiteSpace(cols[bbColIndex]) &&
                    //             cols[bbColIndex].Trim().StartsWith("BB", StringComparison.OrdinalIgnoreCase);

                    //row[29] = hasBB ? "1" : "NULL"; // Reusing column if needed


                    outputBuilder.AppendLine(string.Join("\t", row.Concat(new[] { "YES" })));
                }

            }

            txt_Output.Text = outputBuilder.ToString();
        }
        private void btn_DownloadExcel_Click(object sender, EventArgs e)
        {
            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Filter = "Excel Files|*.xlsx";
                sfd.FileName = "Output.xlsx";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        string[] lines = txt_Output.Text.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.None);

                        using (var workbook = new XLWorkbook())
                        {
                            var worksheet = workbook.Worksheets.Add("Output");

                            for (int i = 0; i < lines.Length; i++)
                            {
                                var cells = lines[i].Split('\t');
                                for (int j = 0; j < cells.Length; j++)
                                {
                                    worksheet.Cell(i + 1, j + 1).Value = cells[j];
                                }
                            }

                            workbook.SaveAs(sfd.FileName);
                            MessageBox.Show("Excel file saved successfully.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Error saving Excel file:\n" + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private string ExtractStationNoFromDescription(string description)
            {
                if (string.IsNullOrWhiteSpace(description))
                    return "NA";

                int start = description.IndexOf('[');
                int end = description.IndexOf(']');

                if (start != -1 && end != -1 && end > start)
                {
                    return description.Substring(start + 1, end - start - 1).Trim();
                }

                return "NA";
            }


            private string CleanGroupName(string rawGroup)
        {
            if (rawGroup.Contains("Temperature Controller"))
                return "Temperature Controller";
            return rawGroup;
        }

        private (string wagonOp, string stationNo) GetWagonInfo(string eventGroup)
        {
            if (eventGroup.StartsWith("W", StringComparison.OrdinalIgnoreCase) &&
                int.TryParse(eventGroup.Substring(1), out int wagonNum))
            {
                string address = $"D{5000 + wagonNum * 10}";
                return (address, address);
            }
            return ("NA", "NA");
        }

        private void Form3_Load(object sender, EventArgs e)
        {

        }
    }
}
