using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace FareWizard
{
    public static class Program
    {
        [STAThread]
        public static int Main(string[] args)
        {
            if (args != null && args.Any(a => string.Equals(a, "--selftest", StringComparison.OrdinalIgnoreCase)))
            {
                return RunSelfTest();
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
            return 0;
        }

        private static int RunSelfTest()
        {
            try { Console.OutputEncoding = Encoding.UTF8; } catch { }
            Console.WriteLine("=== FARE WIZARD SELF-TEST BAŞLATILIYOR ===");

            string tempDir = Path.Combine(Path.GetTempPath(), "FareWizard_SelfTest_" + Guid.NewGuid().ToString("N").Substring(0, 8));
            Directory.CreateDirectory(tempDir);
            try
            {
                // 1. Örnek çalışma şablonları üretimi ve okunması
                string pPast, pFw, pReq, pGiven;
                GroupFareWizardEngine.CreateSampleInputWorkbooks(tempDir, out pPast, out pFw, out pReq, out pGiven);

                // 2. PivotTable 42 filtre satırlı + carry-forward + Total satırlı CSV okuma testi
                string pivotSimPath = Path.Combine(tempDir, "PivotTable_Simulasyon.csv");
                StringBuilder sbPivotSim = new StringBuilder();
                for (int fi = 1; fi <= 42; fi++)
                {
                    sbPivotSim.AppendLine(string.Format("FILTER_FIELD_{0};All", fi));
                }
                sbPivotSim.AppendLine("MARKET_SEMIROUTE;FLIGHT_YM;FLIGHT_YMD;LF;UNIT_REV;LF_L;LF_DIFF;ASK;ASK_L;ASK_%;NET_YR_REV;NET_YR_REV_L;CYCLE;CYCLE_L;CYCLE_%;PAX;PAX_L;PAX_%;RY;RY_L;RY_%;RASK;RASK_L;RASK_%;CAP;CAP_L;CAP_%;UNIT_REV_L;UNIT_REV_%;NET_YR_REV_DIFF;KB_GELIR;KB_GELIR_L");
                sbPivotSim.AppendLine("CDGESB;202501;20250128;95,8%;139;98,9%;-3,2 p.;489.510;486.920;1%;25.246;23.568;1;1;0%;181;185;-2%;5;5;10%;5,2;4,8;7%;189;188;1%;127;10%;1.678;25.246;23.568");
                sbPivotSim.AppendLine(";;20250129;91,0%;145;94,0%;-3,0 p.;489.510;486.920;1%;24.940;23.100;1;1;0%;172;177;-3%;5;5;8%;5,1;4,7;7%;189;188;1%;131;11%;1.840;24.940;23.100");
                sbPivotSim.AppendLine("CDGESB Total;;93,4%;142;96,5%;-3,1 p.;979.020;973.840;1%;50.186;46.668;2;2;0%;353;362;-2%;5;5;9%;5,15;4,75;7%;378;376;1%;129;10%;3.518;50.186;46.668");
                File.WriteAllText(pivotSimPath, sbPivotSim.ToString(), new UTF8Encoding(true));

                List<CompanyFlightMetricRow> pivotRows = GroupFareWizardEngine.ParseCompanyFlightReport(pivotSimPath, "PAST", 189);
                bool pivotParseOk = pivotRows.Count == 2 &&
                                    pivotRows[0].MarketSemiRoute == "CDG-ESB" &&
                                    pivotRows[0].FlightYm == "2025-01" &&
                                    pivotRows[0].FlightYmd == "28/01/2025" &&
                                    Math.Abs(pivotRows[0].LoadFactorPct - 95.8) < 0.05 &&
                                    Math.Abs(pivotRows[0].UnitRev - 139.0) < 0.05 &&
                                    Math.Abs(pivotRows[0].LfLastYearPct - 98.9) < 0.05 &&
                                    Math.Abs(pivotRows[0].UnitRevLastYear - 127.0) < 0.05 &&
                                    pivotRows[0].SoldPax == 181 &&
                                    pivotRows[0].Capacity == 189 &&
                                    pivotRows[1].MarketSemiRoute == "CDG-ESB" &&
                                    pivotRows[1].FlightYm == "2025-01" &&
                                    pivotRows[1].FlightYmd == "29/01/2025";

                List<CompanyFlightMetricRow> wizPastRows = GroupFareWizardEngine.ParseCompanyFlightReport(pPast, "PAST", 189);
                List<CompanyFlightMetricRow> wizFwRows = GroupFareWizardEngine.ParseCompanyFlightReport(pFw, "FORWARD", 189);
                List<AgencyFareRequestInput> wizReqRows = GroupFareWizardEngine.ParseAgencyRequestFile(pReq);
                List<PastGivenGroupFareRow> wizGivenRows = GroupFareWizardEngine.ParsePastGivenFaresFile(pGiven);

                // 3. CDG-ESB 14.05.2025 tekil senaryosu (189 koltuk, %90 LF, 19 atıl, 11 displaced, 160 USD)
                AgencyFareRequestInput cdgEsbReq = wizReqRows.FirstOrDefault(x => x.MarketSemiRoute == "CDG-ESB");
                List<CompanyFlightMetricRow> cdgSinglePast = wizPastRows.Where(x => x.FlightYmd == "14/05/2025" && x.MarketSemiRoute == "CDG-ESB").ToList();
                FareWizardAnalysisResult cdgRes = GroupFareWizardEngine.AnalyzeSingleRequest(cdgEsbReq, cdgSinglePast, new List<CompanyFlightMetricRow>(), wizGivenRows, 189);

                // 4. Toplu analiz ve 4 sayfalı Excel (.xlsx) çıktısı
                string wizOutXlsx = Path.Combine(tempDir, "Wizard_Out.xlsx");
                List<FareWizardAnalysisResult> allWizRes = GroupFareWizardEngine.AnalyzeRequests(wizReqRows, wizPastRows, wizFwRows, wizGivenRows, 189);
                GroupFareWizardEngine.ExportWizardAnalysisToExcelXlsx(wizOutXlsx, allWizRes, wizGivenRows, wizPastRows, wizFwRows);

                // 5. Hat Bazlı Peak Tarih Eşleşmesi (SAW-BUD 28.03.2027)
                string budPeakReason;
                RoutePeakDateRule budPeakRule;
                bool routePeakOk = RouteMileageAndTaxManager.MatchRoutePeak("SAW-BUD", new DateTime(2027, 3, 28), null, out budPeakReason, out budPeakRule) &&
                                   budPeakRule != null && budPeakRule.PremiumPct > 0;

                // 6. Roundtrip Özetleri ve Talep Listesinde 'Base+YR' Sütunu Doldurma
                List<RoundtripFareWizardSummary> rtSummaries = GroupFareWizardEngine.BuildRoundtripSummaries(allWizRes);
                bool roundtripSummaryOk = rtSummaries != null && rtSummaries.Count > 0;
                string filledReqCsv = Path.Combine(tempDir, "Filled_Req.csv");
                int filledRowsCount;
                FareWizardDocumentExporter.FillAgencyRequestExcelWithBaseYr(pReq, filledReqCsv, allWizRes, out filledRowsCount);
                bool fillBaseYrOk = File.Exists(filledReqCsv) && filledRowsCount > 0;

                // 7. Sefer Bazlı Detaylı Word (.docx) ve PDF (.pdf) Rapor Çıktıları + İnteraktif Linkler
                string wizOutDocx = Path.Combine(tempDir, "Wizard_Out.docx");
                string wizOutPdf = Path.Combine(tempDir, "Wizard_Out.pdf");
                FareWizardDocumentExporter.ExportAnalysisToWordDocx(wizOutDocx, allWizRes, rtSummaries);
                FareWizardDocumentExporter.ExportAnalysisToPdf(wizOutPdf, allWizRes, rtSummaries);
                bool docExportOk = File.Exists(wizOutDocx) && new FileInfo(wizOutDocx).Length > 500 &&
                                   File.Exists(wizOutPdf) && new FileInfo(wizOutPdf).Length > 500;

                string pdfRawAscii = File.Exists(wizOutPdf) ? Encoding.ASCII.GetString(File.ReadAllBytes(wizOutPdf)) : "";
                bool pdfInteractiveLinksOk = pdfRawAscii.IndexOf("/Subtype /Link", StringComparison.OrdinalIgnoreCase) >= 0 &&
                                             pdfRawAscii.IndexOf("/Dest", StringComparison.OrdinalIgnoreCase) >= 0;

                string docxXmlContent = "";
                if (File.Exists(wizOutDocx))
                {
                    using (ZipArchive docxZip = ZipFile.OpenRead(wizOutDocx))
                    {
                        ZipArchiveEntry docEntry = docxZip.GetEntry("word/document.xml");
                        if (docEntry != null)
                        {
                            using (StreamReader sr = new StreamReader(docEntry.Open(), Encoding.UTF8))
                            {
                                docxXmlContent = sr.ReadToEnd();
                            }
                        }
                    }
                }
                bool docxBookmarksAndMonthlyOk = docxXmlContent.Contains("w:anchor=\"leg_1\"") &&
                                                 docxXmlContent.Contains("w:anchor=\"top_summary\"") &&
                                                 docxXmlContent.Contains("BACAK BAZLI AYLIK ANALİZ");

                // 8. Grup Kategorisi ("6"=Seri, "G"=Hac/Umre, Diğer=Münferit)
                bool groupCatOk = RouteMileageAndTaxManager.ClassifyGroupCategoryByClass("6MSTE155") == "Seri" &&
                                  RouteMileageAndTaxManager.ClassifyGroupCategoryByClass("GUMRE") == "Hac/Umre" &&
                                  RouteMileageAndTaxManager.ClassifyGroupCategoryByClass("Y") == "Münferit";

                // 9. AirmilesCalculator Mil Bazlı Prorasyon (MAD-ESB = 1932 mil [%68.15], ESB-GYD = 903 mil [%31.85])
                int[] madGydMiles;
                int madGydTotMiles;
                double[] madGydShares = RouteMileageAndTaxManager.CalculateMileageProrationShares(
                    new List<string> { "MAD-ESB", "ESB-GYD" }, out madGydMiles, out madGydTotMiles);
                bool mileageProrationOk = madGydMiles != null && madGydMiles.Length == 2 &&
                                          madGydMiles[0] == 1932 && madGydMiles[1] == 903 && madGydTotMiles == 2835 &&
                                          Math.Abs(madGydShares[0] * 100.0 - 68.15) < 0.05 &&
                                          Math.Abs(madGydShares[1] * 100.0 - 31.85) < 0.05;

                // 10. USD Vergi Düşümü (Toplam Ücret - Vergi USD = Base+YR)
                bool taxDeductionOk = cdgRes != null &&
                                      cdgRes.RouteTaxUsd > 0 &&
                                      Math.Abs((cdgRes.PrimaryRecommendedBaseYr + cdgRes.RouteTaxUsd) - cdgRes.PrimaryRecommendedTotalWithTax) < 0.05 &&
                                      wizGivenRows.Count > 0 &&
                                      wizGivenRows[0].TaxUsd > 0 &&
                                      Math.Abs((wizGivenRows[0].NetBaseYrUnitFare + wizGivenRows[0].TaxUsd) - wizGivenRows[0].GrossTotalUnitFare) < 0.05;

                // 11. 2026-2028 Peak Kataloğu
                List<RoutePeakDateRule> defaultPeaks = RouteMileageAndTaxManager.GetDefaultSamplePeakRules();
                string gydReason, vkoReason, jedReason;
                RoutePeakDateRule gydRule, vkoRule, jedRule;
                bool catalogPeaks2026_2028Ok = defaultPeaks != null && defaultPeaks.Count >= 400 &&
                                               RouteMileageAndTaxManager.MatchRoutePeak("SAW-GYD", new DateTime(2027, 3, 21), null, out gydReason, out gydRule) &&
                                               RouteMileageAndTaxManager.MatchRoutePeak("SAW-VKO", new DateTime(2028, 1, 3), null, out vkoReason, out vkoRule) &&
                                               RouteMileageAndTaxManager.MatchRoutePeak("SAW-JED", new DateTime(2027, 5, 16), null, out jedReason, out jedRule);

                // 12. DOW ve Ramazan/Kurban Bayramı Kaydırma Analizi
                List<PastGivenGroupFareRow> dowAndHolidayGivenPool = new List<PastGivenGroupFareRow>(wizGivenRows)
                {
                    new PastGivenGroupFareRow
                    {
                        AgencyName = "SOMESTR TUR",
                        MarketSemiRoute = "SAW-VIE",
                        FlightDateText = "20/01/2026",
                        ParsedFlightDate = new DateTime(2026, 1, 20),
                        Year = 2026, Month = 1, Day = 20, PaxCount = 40, Currency = "USD",
                        GivenUnitFare = 210.0, GrossTotalUnitFare = 210.0, TaxUsd = 21.81, NetBaseYrUnitFare = 188.19,
                        ResClass = "G", GroupCategory = "Münferit", Status = "PC"
                    },
                    new PastGivenGroupFareRow
                    {
                        AgencyName = "BAYRAM EXPRESS",
                        MarketSemiRoute = "SAW-BUD",
                        FlightDateText = "20/03/2026",
                        ParsedFlightDate = new DateTime(2026, 3, 20),
                        Year = 2026, Month = 3, Day = 20, PaxCount = 45, Currency = "USD",
                        GivenUnitFare = 265.0, GrossTotalUnitFare = 265.0, TaxUsd = 21.81, NetBaseYrUnitFare = 243.19,
                        ResClass = "G", GroupCategory = "Münferit", Status = "PC"
                    }
                };

                AgencyFareRequestInput dowReq = new AgencyFareRequestInput
                {
                    RefNo = "DOW-TEST-01", AgencyName = "TEST ACENTE DOW", MarketSemiRoute = "SAW-VIE",
                    FlightDateText = "26/01/2027", ParsedFlightDate = new DateTime(2027, 1, 26),
                    FlightYm = "2027-01", RequestedPax = 35, TargetCurrency = "USD"
                };
                FareWizardAnalysisResult dowRes = GroupFareWizardEngine.AnalyzeSingleRequest(dowReq, wizPastRows, wizFwRows, dowAndHolidayGivenPool, 189);
                bool dowAnalysisOk = dowRes != null &&
                                     dowRes.RequestedDayOfWeekName == "Salı" &&
                                     dowRes.PastDowGivenFaresCount > 0 &&
                                     dowRes.PastDowGivenFaresSummary.Contains("SOMESTR TUR");

                AgencyFareRequestInput ramazan2027Req = new AgencyFareRequestInput
                {
                    RefNo = "RMZ-2027-01", AgencyName = "BAYRAM ACENTE", MarketSemiRoute = "SAW-BUD",
                    FlightDateText = "09/03/2027", ParsedFlightDate = new DateTime(2027, 3, 9),
                    FlightYm = "2027-03", RequestedPax = 40, TargetCurrency = "USD"
                };
                FareWizardAnalysisResult ramazan2027Res = GroupFareWizardEngine.AnalyzeSingleRequest(ramazan2027Req, wizPastRows, wizFwRows, dowAndHolidayGivenPool, 189);

                AgencyFareRequestInput nonBayram2027Req = new AgencyFareRequestInput
                {
                    RefNo = "NON-RMZ-2027-02", AgencyName = "NORMAL ACENTE", MarketSemiRoute = "SAW-BUD",
                    FlightDateText = "20/03/2027", ParsedFlightDate = new DateTime(2027, 3, 20),
                    FlightYm = "2027-03", RequestedPax = 30, TargetCurrency = "USD"
                };
                FareWizardAnalysisResult nonBayram2027Res = GroupFareWizardEngine.AnalyzeSingleRequest(nonBayram2027Req, wizPastRows, wizFwRows, dowAndHolidayGivenPool, 189);

                bool holidayShiftDetectionOk = ramazan2027Res != null &&
                                               ramazan2027Res.IsReligiousHolidayRequest &&
                                               ramazan2027Res.HolidayMovementPredictionNote.IndexOf("(Acente Ramazan Bayramını talep ediyor)", StringComparison.OrdinalIgnoreCase) >= 0 &&
                                               ramazan2027Res.PastHolidayGivenFaresSummary.Contains("BAYRAM EXPRESS") &&
                                               nonBayram2027Res != null &&
                                               !nonBayram2027Res.IsReligiousHolidayRequest &&
                                               nonBayram2027Res.PastCalendarDateWasHolidayWarning &&
                                               !nonBayram2027Res.PastDateGivenFaresSummary.Contains("BAYRAM EXPRESS");

                // 13. CAP/CYCLE ve Kapasite/Konma Gerçek Kapasite Hesabı & Bacak Bazlı Aylık Analiz
                string capCyclePastCsv = Path.Combine(tempDir, "cap_cycle_past.csv");
                File.WriteAllText(capCyclePastCsv, "TARIH;HAT;CAP;CYCLE;DF%;AVG FARE;CURR\r\n15/06/2025;SAW-CDG;360;2;85,0;110;EUR\r\n", Encoding.UTF8);
                List<CompanyFlightMetricRow> capCyclePastRows = GroupFareWizardEngine.ParseCompanyFlightReport(capCyclePastCsv, "PAST", 189);

                string capKonmaFwCsv = Path.Combine(tempDir, "cap_konma_fw.csv");
                File.WriteAllText(capKonmaFwCsv, "TARIH;HAT;KAPASITE;KONMA;DF%;AVG FARE;CURR\r\n15/06/2026;SAW-CDG;440;2;50,0;105;EUR\r\n", Encoding.UTF8);
                List<CompanyFlightMetricRow> capKonmaFwRows = GroupFareWizardEngine.ParseCompanyFlightReport(capKonmaFwCsv, "FORWARD", 189);

                AgencyFareRequestInput capCycleReq = new AgencyFareRequestInput
                {
                    RefNo = "CAP-CYC-01", AgencyName = "KAPASITE TEST ACENTE", MarketSemiRoute = "SAW-CDG",
                    FlightDateText = "15/06/2026", ParsedFlightDate = new DateTime(2026, 6, 15),
                    FlightYm = "2026-06", RequestedPax = 36, TargetCurrency = "EUR"
                };
                FareWizardAnalysisResult capCycleRes = GroupFareWizardEngine.AnalyzeSingleRequest(capCycleReq, capCyclePastRows, capKonmaFwRows, dowAndHolidayGivenPool, 189);

                bool realCapFormulaOk = capCycleRes != null &&
                                        capCycleRes.PastRealCapacity == 180 &&
                                        Math.Abs(capCycleRes.PastCapacitySharePct - 20.0) < 0.5 &&
                                        Math.Abs(capCycleRes.CabinBlockSharePct - 20.0) < 0.5 &&
                                        capCycleRes.ForwardRealCapacity == 220 &&
                                        Math.Abs(capCycleRes.ForwardCapacitySharePct - 16.0) < 0.5 &&
                                        capCycleRes.ForwardDailySoldSeats == 110 &&
                                        capCycleRes.ForwardDailyRemainingSeats == 110;

                List<FareWizardAnalysisResult> multiFlightBsz = new List<FareWizardAnalysisResult>
                {
                    new FareWizardAnalysisResult { RowNumber = 1, MarketSemiRoute = "BSZ-ESB", FlightYm = "2027-07", ParsedFlightDate = new DateTime(2027, 7, 5), Currency = "USD", HasPastMonthlyMatch = true, PastMonthlyMatchedYm = "2026-07", PastMonthlyTotalCycle = 15, PastMonthlyRealCapacity = 186, PastMonthlyAvgLfPct = 88.0, PastMonthlyAvgUnitRev = 140 },
                    new FareWizardAnalysisResult { RowNumber = 2, MarketSemiRoute = "BSZ-ESB", FlightYm = "2027-07", ParsedFlightDate = new DateTime(2027, 7, 12), Currency = "USD", HasPastMonthlyMatch = true, PastMonthlyMatchedYm = "2026-07", PastMonthlyTotalCycle = 15, PastMonthlyRealCapacity = 186, PastMonthlyAvgLfPct = 88.0, PastMonthlyAvgUnitRev = 140 },
                    new FareWizardAnalysisResult { RowNumber = 3, MarketSemiRoute = "BSZ-ESB", FlightYm = "2027-08", ParsedFlightDate = new DateTime(2027, 8, 3), Currency = "USD", HasPastMonthlyMatch = true, PastMonthlyMatchedYm = "2026-08", PastMonthlyTotalCycle = 16, PastMonthlyRealCapacity = 186, PastMonthlyAvgLfPct = 91.0, PastMonthlyAvgUnitRev = 152 },
                    new FareWizardAnalysisResult { RowNumber = 4, MarketSemiRoute = "BSZ-ESB", FlightYm = "2027-08", ParsedFlightDate = new DateTime(2027, 8, 17), Currency = "USD", HasPastMonthlyMatch = true, PastMonthlyMatchedYm = "2026-08", PastMonthlyTotalCycle = 16, PastMonthlyRealCapacity = 186, PastMonthlyAvgLfPct = 91.0, PastMonthlyAvgUnitRev = 152 },
                    new FareWizardAnalysisResult { RowNumber = 5, MarketSemiRoute = "BSZ-ESB", FlightYm = "2027-09", ParsedFlightDate = new DateTime(2027, 9, 7), Currency = "USD", HasPastMonthlyMatch = true, PastMonthlyMatchedYm = "2026-09", PastMonthlyTotalCycle = 14, PastMonthlyRealCapacity = 186, PastMonthlyAvgLfPct = 85.0, PastMonthlyAvgUnitRev = 135 },
                    new FareWizardAnalysisResult { RowNumber = 6, MarketSemiRoute = "BSZ-ESB", FlightYm = "2027-09", ParsedFlightDate = new DateTime(2027, 9, 21), Currency = "USD", HasPastMonthlyMatch = true, PastMonthlyMatchedYm = "2026-09", PastMonthlyTotalCycle = 14, PastMonthlyRealCapacity = 186, PastMonthlyAvgLfPct = 85.0, PastMonthlyAvgUnitRev = 135 }
                };
                List<UniqueRouteMonthSummary> uniqueBszMonths = GroupFareWizardEngine.BuildUniqueRouteMonthSummaries(multiFlightBsz);

                bool legMonthlyAnalysisAtStartOk = capCycleRes != null &&
                                                   capCycleRes.PastMonthlyTotalCycle == 2 &&
                                                   Math.Abs(capCycleRes.PastMonthlyRealCapacity - 180.0) < 0.05 &&
                                                   capCycleRes.ForwardMonthlyTotalCycle == 2 &&
                                                   Math.Abs(capCycleRes.ForwardMonthlyRealCapacity - 220.0) < 0.05 &&
                                                   uniqueBszMonths != null &&
                                                   uniqueBszMonths.Count == 3 &&
                                                   uniqueBszMonths[0].RequestedYm == "2027-07" &&
                                                   uniqueBszMonths[1].RequestedYm == "2027-08" &&
                                                   uniqueBszMonths[2].RequestedYm == "2027-09" &&
                                                   !(capCycleRes.YieldCommentary ?? "").Contains("[📊 BACAK BAZLI AYLIK ANALİZ");

                bool lowHighFaresOk = cdgRes != null &&
                                      cdgRes.RecommendedTierCount == 2 &&
                                      cdgRes.RecommendedLowBaseYr > 0 &&
                                      cdgRes.RecommendedHighBaseYr > cdgRes.RecommendedLowBaseYr &&
                                      Math.Abs(cdgRes.PrimaryRecommendedFare - cdgRes.RecommendedLowBaseYr) < 0.01 &&
                                      Math.Abs((cdgRes.RecommendedLowBaseYr + cdgRes.RouteTaxUsd) - cdgRes.RecommendedLowTotalWithTax) < 0.05 &&
                                      Math.Abs((cdgRes.RecommendedHighBaseYr + cdgRes.RouteTaxUsd) - cdgRes.RecommendedHighTotalWithTax) < 0.05;

                // 13B. SpreadsheetReader XLSX geri okuma ve All Data TSV içe aktarma testi
                List<KeyValuePair<int, List<string>>> readBackXlsxRows = SpreadsheetReader.ReadXlsxRows(wizOutXlsx);
                bool xlsxReadBackOk = readBackXlsxRows != null && readBackXlsxRows.Count >= 3;

                string sampleAllDataTsv = Path.Combine(tempDir, "sample_master_all_data.tsv");
                File.WriteAllText(sampleAllDataTsv,
                    "RequestNo\tConfirmDate\tPnr\tPnrCreateDate\tPnrStatus\tSrName\tSrType\tRequestDate\tGroupOfferDate\tRequestType\tAdultCount\tChildCount\tInfantCount\tTotalPaxCount\tGroupReqStatus\tSchDepDt\tFlightNo\tFromAirport\tToAirport\tResClass\tFareBasis\tOptionDate\tLastActionDate\tTotalAmount\tCurrency\r\n" +
                    "TESTREQ001\t\t\t\t\tDEMO AGENCY\tAG\t01-01-2026\t02-01-2026\tSeries\t20\t0\t0\t20\tPC\t15-06-2026 08:00\t101\tMAD\tESB\t6\t6TEST\t\t\t6000\tUSD\r\n" +
                    "TESTREQ001\t\t\t\t\tDEMO AGENCY\tAG\t01-01-2026\t02-01-2026\tSeries\t20\t0\t0\t20\tPC\t15-06-2026 14:00\t102\tESB\tGYD\t6\t6TEST\t\t\t6000\tUSD\r\n",
                    new UTF8Encoding(false));
                List<PastGivenGroupFareRow> extractedAllData = GroupFareWizardEngine.ExtractPastGivenFaresFromAllDataPool(null, sampleAllDataTsv);
                bool allDataImportOk = extractedAllData != null &&
                                       extractedAllData.Count == 2 &&
                                       extractedAllData[0].GroupCategory == "Seri" &&
                                       extractedAllData[0].MarketSemiRoute == "MAD-ESB" &&
                                       extractedAllData[1].MarketSemiRoute == "ESB-GYD" &&
                                       Math.Abs(extractedAllData[0].MileageSharePct - 68.15) < 0.05;

                if (!pivotParseOk || !routePeakOk || !roundtripSummaryOk || !fillBaseYrOk || !docExportOk ||
                    !groupCatOk || !mileageProrationOk || !taxDeductionOk || !catalogPeaks2026_2028Ok ||
                    !dowAnalysisOk || !holidayShiftDetectionOk || !realCapFormulaOk ||
                    !pdfInteractiveLinksOk || !docxBookmarksAndMonthlyOk || !legMonthlyAnalysisAtStartOk ||
                    !lowHighFaresOk || !xlsxReadBackOk || !allDataImportOk ||
                    cdgRes == null || cdgRes.PastDailyIdleSeats != 19 || cdgRes.DisplacedRetailSeats != 11 ||
                    !cdgRes.PastDateGivenFaresSummary.Contains("ANATOLIA TOURS") ||
                    !File.Exists(wizOutXlsx))
                {
                    Console.WriteLine(string.Format(
                        "[FAIL] Fare Wizard analiz testi başarısız! Pivot={0}, Peak={1}, Rt={2}, Fill={3}, Doc={4}, Cat={5}, Mile={6}, Tax={7}, Cat26_28={8}, Dow={9}, Holiday={10}, RealCap={11}, PdfLink={12}, DocxLink={13}, LegMonth={14}, LowHigh={15}, XlsxRead={16}, AllData={17}, Idle={18}, Disp={19}",
                        pivotParseOk, routePeakOk, roundtripSummaryOk, fillBaseYrOk, docExportOk,
                        groupCatOk, mileageProrationOk, taxDeductionOk, catalogPeaks2026_2028Ok,
                        dowAnalysisOk, holidayShiftDetectionOk, realCapFormulaOk,
                        pdfInteractiveLinksOk, docxBookmarksAndMonthlyOk, legMonthlyAnalysisAtStartOk,
                        lowHighFaresOk, xlsxReadBackOk, allDataImportOk,
                        cdgRes != null ? cdgRes.PastDailyIdleSeats : -1,
                        cdgRes != null ? cdgRes.DisplacedRetailSeats : -1));
                    return 1;
                }

                Console.WriteLine(string.Format(
                    "[PASS] Yield & Kapasite + Peak ({0} kural) + DOW ({1}) + Bayram + Prorasyon + USD Vergi (CDG-ESB LOW={2:0}$ / HIGH={3:0}$ Base+YR, Vergi={4:0}$) + Excel/Word/PDF ({5} RT özet, {6} satır Base+YR) + AllData TSV doğrulandı.",
                    defaultPeaks.Count, dowRes.RequestedDayOfWeekName, cdgRes.RecommendedLowBaseYr, cdgRes.RecommendedHighBaseYr, cdgRes.RouteTaxUsd, rtSummaries.Count, filledRowsCount));

                // 14. Excel Pivot Otomatik Düzenleyici & Şablon Motoru (ExcelPivotAutomator)
                List<ExcelPivotTemplate> defaultPivotTpls = ExcelPivotAutomator.LoadTemplates();
                bool pivotTplCountOk = defaultPivotTpls != null && defaultPivotTpls.Count >= 4;

                List<KeyValuePair<int, List<string>>> samplePivotGrid = new List<KeyValuePair<int, List<string>>>
                {
                    new KeyValuePair<int, List<string>>(1, new List<string>
                    {
                        "[DimMarket].[MARKET_SEMIROUTE]", "FLIGHT_YM", "FLIGHT_YMD", "Sum of CAP", "Toplam CYCLE", "Sum of PAX", "Average of LF", "Ortalama UNIT_REV"
                    }),
                    new KeyValuePair<int, List<string>>(2, new List<string>
                    {
                        "CDGESB", "202505", "14/05/2025", "440", "2", "396", "0.90", "158.5"
                    }),
                    new KeyValuePair<int, List<string>>(3, new List<string>
                    {
                        "ESBCDG", "202505", "21/05/2025", "220", "1", "198", "0.90", "162.0"
                    }),
                    new KeyValuePair<int, List<string>>(4, new List<string>
                    {
                        "SAWADB", "202505", "22/05/2025", "189", "1", "150", "0.7936", "55.0"
                    })
                };

                ExcelPivotTemplate filterTestTpl = new ExcelPivotTemplate
                {
                    TemplateName = "Test Filtre",
                    TargetDataset = "PAST",
                    FilterSpecs = new List<string> { "MARKET_SEMIROUTE=CDGESB,ESBCDG" }
                };
                ExcelPivotAutomator.ApplyPostExtractionFilters(samplePivotGrid, filterTestTpl, null);
                List<CompanyFlightMetricRow> parsedFromPivotGrid = GroupFareWizardEngine.ParseCompanyFlightRows(samplePivotGrid, "PAST", 189);
                bool pivotAutoParseOk = parsedFromPivotGrid != null &&
                                        parsedFromPivotGrid.Count == 2 &&
                                        parsedFromPivotGrid[0].MarketSemiRoute == "CDG-ESB" &&
                                        parsedFromPivotGrid[0].Capacity == 220 &&
                                        Math.Abs(parsedFromPivotGrid[0].LoadFactorPct - 90.0) < 0.01 &&
                                        Math.Abs(parsedFromPivotGrid[0].UnitRev - 158.5) < 0.01;
                if (!pivotTplCountOk || !pivotAutoParseOk)
                {
                    Console.WriteLine("[FAIL] ExcelPivotAutomator şablon ve Pivot başlığı ayrıştırma testi başarısız!");
                    return 1;
                }

                // 15. Geçmiş Son 1 Yıl ve İleri Talep Gün/Ay Otomatik Tarih Filtreleri
                DateTime todayDate = DateTime.Today;
                DateTime withinOneYearDate = todayDate.AddMonths(-4);
                DateTime olderThanOneYearDate = todayDate.AddMonths(-15);
                List<CompanyFlightMetricRow> rawPastMetrics = new List<CompanyFlightMetricRow>
                {
                    new CompanyFlightMetricRow { MarketSemiRoute = "CDG-ESB", ParsedDate = withinOneYearDate, FlightYm = withinOneYearDate.ToString("yyyy-MM"), FlightYmd = withinOneYearDate.ToString("dd.MM.yyyy"), Capacity = 220, SoldPax = 198, LoadFactorPct = 90 },
                    new CompanyFlightMetricRow { MarketSemiRoute = "CDG-ESB", ParsedDate = olderThanOneYearDate, FlightYm = olderThanOneYearDate.ToString("yyyy-MM"), FlightYmd = olderThanOneYearDate.ToString("dd.MM.yyyy"), Capacity = 220, SoldPax = 180, LoadFactorPct = 81.8 }
                };
                ExcelPivotTemplate past1YrTpl = new ExcelPivotTemplate { TargetDataset = "PAST", FilterPastLastOneYear = true };
                List<CompanyFlightMetricRow> filteredPastMetrics = ExcelPivotAutomator.FilterCompanyMetricsByDateRules(rawPastMetrics, past1YrTpl, null);
                bool pastOneYearFilterOk = filteredPastMetrics != null && filteredPastMetrics.Count == 1 &&
                                           filteredPastMetrics[0].ParsedDate.HasValue &&
                                           filteredPastMetrics[0].ParsedDate.Value.Date == withinOneYearDate.Date;

                List<AgencyFareRequestInput> sampleAgencyReqsForDate = new List<AgencyFareRequestInput>
                {
                    new AgencyFareRequestInput { MarketSemiRoute = "CDG-ESB", ParsedFlightDate = new DateTime(2027, 6, 15), FlightYm = "2027-06", RequestedPax = 40 }
                };
                List<CompanyFlightMetricRow> rawForwardMetrics = new List<CompanyFlightMetricRow>
                {
                    new CompanyFlightMetricRow { MarketSemiRoute = "CDG-ESB", ParsedDate = new DateTime(2027, 6, 15), FlightYm = "2027-06", FlightYmd = "15.06.2027", Capacity = 220, SoldPax = 110, LoadFactorPct = 50 },
                    new CompanyFlightMetricRow { MarketSemiRoute = "CDG-ESB", ParsedDate = new DateTime(2027, 6, 22), FlightYm = "2027-06", FlightYmd = "22.06.2027", Capacity = 220, SoldPax = 90, LoadFactorPct = 40.9 },
                    new CompanyFlightMetricRow { MarketSemiRoute = "CDG-ESB", ParsedDate = new DateTime(2027, 9, 10), FlightYm = "2027-09", FlightYmd = "10.09.2027", Capacity = 220, SoldPax = 60, LoadFactorPct = 27.2 }
                };
                ExcelPivotTemplate fwdAgencyDateTpl = new ExcelPivotTemplate { TargetDataset = "FORWARD", FilterForwardToAgencyDatesAndMonths = true, FilterForwardStrictExactDaysOnly = false };
                List<CompanyFlightMetricRow> filteredFwdMonth = ExcelPivotAutomator.FilterCompanyMetricsByDateRules(rawForwardMetrics, fwdAgencyDateTpl, sampleAgencyReqsForDate);
                fwdAgencyDateTpl.FilterForwardStrictExactDaysOnly = true;
                List<CompanyFlightMetricRow> filteredFwdExactDay = ExcelPivotAutomator.FilterCompanyMetricsByDateRules(rawForwardMetrics, fwdAgencyDateTpl, sampleAgencyReqsForDate);
                bool fwdAgencyDateFilterOk = filteredFwdMonth != null && filteredFwdMonth.Count == 2 &&
                                             filteredFwdExactDay != null && filteredFwdExactDay.Count == 1 &&
                                             filteredFwdExactDay[0].ParsedDate.HasValue &&
                                             filteredFwdExactDay[0].ParsedDate.Value == new DateTime(2027, 6, 15);
                if (!pastOneYearFilterOk || !fwdAgencyDateFilterOk)
                {
                    Console.WriteLine("[FAIL] Geçmiş Son 1 Yıl veya İleri Talep Gün/Ay filtre testi başarısız!");
                    return 1;
                }
                Console.WriteLine(string.Format("[PASS] ExcelPivotAutomator Testi: {0} şablon, OLAP/Pivot başlıkları ve tarih filtreleri doğrulandı.", defaultPivotTpls.Count));

                // 16. Yüklü kalıcı veri havuzu dosyalarının (data/) bütünlük testi
                List<CompanyFlightMetricRow> cachedPast = GroupFareWizardEngine.LoadCompanyMetricsFromCache(GroupFareWizardEngine.PastFlightsCacheFilePath, "PAST", 189);
                List<CompanyFlightMetricRow> cachedForward = GroupFareWizardEngine.LoadCompanyMetricsFromCache(GroupFareWizardEngine.ForwardFlightsCacheFilePath, "FORWARD", 189);
                List<PastGivenGroupFareRow> cachedGiven = GroupFareWizardEngine.LoadPastGivenFaresFromCache();
                List<RouteTaxUsdEntry> cachedTaxes = RouteMileageAndTaxManager.LoadRouteTaxesUsd();
                List<RoutePeakDateRule> cachedPeaks = RouteMileageAndTaxManager.LoadRoutePeakRules();
                if (cachedPast.Count == 0 || cachedForward.Count == 0 || cachedGiven.Count == 0 || cachedTaxes.Count == 0 || cachedPeaks.Count == 0)
                {
                    Console.WriteLine("[FAIL] Kalıcı veri havuzlarından biri boş yüklendi!");
                    return 1;
                }
                Console.WriteLine(string.Format(
                    "[PASS] Kalıcı Veri Havuzları Doğrulandı: Geçmiş Uçuş={0:N0}, İleri Uçuş={1:N0}, Verilen Grup Ücretleri={2:N0}, Vergi (USD)={3:N0}, Peak Kuralı={4:N0}",
                    cachedPast.Count, cachedForward.Count, cachedGiven.Count, cachedTaxes.Count, cachedPeaks.Count));

                // 17. Faz 2: Pusula Series Manuel Referans Excel + Base+YR Vergisiz Prorasyon + Dönem/Acente Çapası (350-400 -> 360-410) + 4 Bloklu Kısa Yorum
                string manualSeriesCsv = Path.Combine(tempDir, "pusula_series_ref.csv");
                StringBuilder sbSeries = new StringBuilder();
                sbSeries.AppendLine("NO;AGT NAME;PAX;TALEP NO;DEP DATE 1;FLIGHT NO 1;DEP 1;ARR 1;CLASS 1;FLIGHT NO 2;DEP 2;ARR 2;CLASS 2;DEP DATE 2;FLIGHT NO 3;DEP 3;ARR 3;CLASS 3;FLIGHT NO 4;DEP 4;ARR 4;CLASS 4;Base+YR;GRUP PNR");
                sbSeries.AppendLine("1;BAKU TURIZM;30;SR-2026-01;15.01.2026;VF501;GYD;ESB;6M;;;;;22.01.2026;VF502;ESB;GYD;6M;;;;;350;ABC123");
                sbSeries.AppendLine("2;BAKU TURIZM;30;SR-2026-02;12.03.2026;VF501;GYD;ESB;6M;;;;;19.03.2026;VF502;ESB;GYD;6M;;;;;400;DEF456");
                sbSeries.AppendLine("3;SILKWAY TUR;25;SR-2026-03;10.02.2026;VF601;TAS;ESB;6M;VF602;ESB;SAW;6M;17.02.2026;VF603;ESB;TAS;6M;;;;;450;GHI789");
                File.WriteAllText(manualSeriesCsv, sbSeries.ToString(), new UTF8Encoding(true));

                List<PastGivenGroupFareRow> parsedManualRefs = GroupFareWizardEngine.ParseManualSeriesReferenceFile(manualSeriesCsv);
                List<PastGivenGroupFareRow> bakuJanRows = parsedManualRefs.Where(x => x.RequestNo == "SR-2026-01").ToList();
                List<PastGivenGroupFareRow> bakuMarRows = parsedManualRefs.Where(x => x.RequestNo == "SR-2026-02").ToList();
                List<PastGivenGroupFareRow> silkway3Seg = parsedManualRefs.Where(x => x.RequestNo == "SR-2026-03").ToList();

                bool seriesParseOk = parsedManualRefs.Count == 7 &&
                                     bakuJanRows.Count == 2 &&
                                     bakuJanRows.All(x => x.IsManualReference && x.IsFareNetBaseYr && Math.Abs(x.JourneyBaseYrTotal - 350.0) < 0.05 && Math.Abs(x.NetBaseYrUnitFare - 175.0) < 0.5 && Math.Abs((x.NetBaseYrUnitFare + x.TaxUsd) - x.GrossTotalUnitFare) < 0.5) &&
                                     bakuMarRows.Count == 2 &&
                                     bakuMarRows.All(x => x.IsManualReference && x.IsFareNetBaseYr && Math.Abs(x.JourneyBaseYrTotal - 400.0) < 0.05 && Math.Abs(x.NetBaseYrUnitFare - 200.0) < 0.5) &&
                                     silkway3Seg.Count == 3 &&
                                     silkway3Seg.All(x => x.IsManualReference && x.IsFareNetBaseYr && Math.Abs(x.JourneyBaseYrTotal - 450.0) < 0.05) &&
                                     Math.Abs(silkway3Seg.Sum(x => x.NetBaseYrUnitFare) - 450.0) <= 2.5;

                // GYD-ESB + ESB-GYD Şubat 2027 (Oca-Nis dönemi, +10$ toplam artış -> 350-400$ yerine 360-410$)
                List<AgencyFareRequestInput> gydFebReqs = new List<AgencyFareRequestInput>
                {
                    new AgencyFareRequestInput
                    {
                        RowNumber = 1, JourneyGroupId = 1, RefNo = "NEW-2027-01", AgencyName = "BAKU TURIZM LTD. STI.",
                        MarketSemiRoute = "GYD-ESB", FullJourneyRoutes = "GYD-ESB / ESB-GYD", LegDirection = "Gidiş",
                        FlightDateText = "10/02/2027", ParsedFlightDate = new DateTime(2027, 2, 10), FlightYm = "2027-02",
                        RequestedPax = 30, TargetCurrency = "USD"
                    },
                    new AgencyFareRequestInput
                    {
                        RowNumber = 2, JourneyGroupId = 1, RefNo = "NEW-2027-01", AgencyName = "BAKU TURIZM LTD. STI.",
                        MarketSemiRoute = "ESB-GYD", FullJourneyRoutes = "GYD-ESB / ESB-GYD", LegDirection = "Dönüş",
                        FlightDateText = "17/02/2027", ParsedFlightDate = new DateTime(2027, 2, 17), FlightYm = "2027-02",
                        RequestedPax = 30, TargetCurrency = "USD"
                    }
                };
                ManualReferencePricingOptions usd10Opts = new ManualReferencePricingOptions { Enabled = true, YoYMode = "USD", YoYValue = 10.0 };
                List<FareWizardAnalysisResult> gydUsd10Res = GroupFareWizardEngine.AnalyzeRequests(
                    gydFebReqs, new List<CompanyFlightMetricRow>(), new List<CompanyFlightMetricRow>(), parsedManualRefs, 189, null, null, usd10Opts);
                List<RoundtripFareWizardSummary> gydUsd10Rt = GroupFareWizardEngine.BuildRoundtripSummaries(gydUsd10Res);

                bool anchorUsd10Ok = gydUsd10Res.Count == 2 &&
                                     gydUsd10Res.All(x => x.UsedManualReferenceAnchor &&
                                                          x.ManualReferenceMatchScope == "Aynı Acente • Oca-Nis" &&
                                                          x.JourneyLegCount == 2 &&
                                                          Math.Abs(x.JourneyLowBaseYr - 360.0) < 0.01 &&
                                                          Math.Abs(x.JourneyHighBaseYr - 410.0) < 0.01 &&
                                                          Math.Abs(x.JourneyPrimaryBaseYr - 360.0) < 0.01) &&
                                     gydUsd10Rt.Count == 1 &&
                                     gydUsd10Rt[0].UsedManualReferenceAnchor &&
                                     Math.Abs(gydUsd10Rt[0].RoundtripLowBaseYr - 360.0) < 0.01 &&
                                     Math.Abs(gydUsd10Rt[0].RoundtripHighBaseYr - 410.0) < 0.01 &&
                                     Math.Abs(gydUsd10Rt[0].RoundtripRecommendedBaseYr - 360.0) < 0.01;

                // Yüzde (+%3) modu testi: 350*1.03 = 360.5 -> 360 Total, 400*1.03 = 412 -> 412 Total
                ManualReferencePricingOptions pct3Opts = new ManualReferencePricingOptions { Enabled = true, YoYMode = "PCT", YoYValue = 3.0 };
                List<FareWizardAnalysisResult> gydPct3Res = GroupFareWizardEngine.AnalyzeRequests(
                    gydFebReqs, new List<CompanyFlightMetricRow>(), new List<CompanyFlightMetricRow>(), parsedManualRefs, 189, null, null, pct3Opts);
                List<RoundtripFareWizardSummary> gydPct3Rt = GroupFareWizardEngine.BuildRoundtripSummaries(gydPct3Res);
                bool anchorPct3Ok = gydPct3Rt.Count == 1 &&
                                    Math.Abs(gydPct3Rt[0].RoundtripLowBaseYr - 360.0) <= 2.0 &&
                                    Math.Abs(gydPct3Rt[0].RoundtripHighBaseYr - 412.0) <= 2.0;

                // Tam ay (Mart 2027 Peak/Bayram dışı -> geçen yıl Mart 400$ üst kademe -> RoundtripRecommendedBaseYr = 410$)
                List<AgencyFareRequestInput> gydMarReqs = new List<AgencyFareRequestInput>
                {
                    new AgencyFareRequestInput
                    {
                        RowNumber = 1, JourneyGroupId = 1, RefNo = "NEW-2027-02", AgencyName = "BAKU TURIZM",
                        MarketSemiRoute = "GYD-ESB", FullJourneyRoutes = "GYD-ESB / ESB-GYD", LegDirection = "Gidiş",
                        FlightDateText = "01/03/2027", ParsedFlightDate = new DateTime(2027, 3, 1),
                        FlightYm = "2027-03", RequestedPax = 30, TargetCurrency = "USD"
                    },
                    new AgencyFareRequestInput
                    {
                        RowNumber = 2, JourneyGroupId = 1, RefNo = "NEW-2027-02", AgencyName = "BAKU TURIZM",
                        MarketSemiRoute = "ESB-GYD", FullJourneyRoutes = "GYD-ESB / ESB-GYD", LegDirection = "Dönüş",
                        FlightDateText = "03/03/2027", ParsedFlightDate = new DateTime(2027, 3, 3),
                        FlightYm = "2027-03", RequestedPax = 30, TargetCurrency = "USD"
                    }
                };
                List<FareWizardAnalysisResult> gydMarResList = GroupFareWizardEngine.AnalyzeRequests(
                    gydMarReqs, new List<CompanyFlightMetricRow>(), new List<CompanyFlightMetricRow>(), parsedManualRefs, 189, null, null, usd10Opts);
                List<RoundtripFareWizardSummary> gydMarRt = GroupFareWizardEngine.BuildRoundtripSummaries(gydMarResList);
                bool exactMonthTierOk = gydMarRt.Count == 1 &&
                                        gydMarResList.All(x => x.UsedManualReferenceAnchor && Math.Abs(x.JourneyPrimaryBaseYr - 410.0) < 0.01) &&
                                        Math.Abs(gydMarRt[0].RoundtripRecommendedBaseYr - 410.0) < 0.01;

                // Çapa kapalıyken (Enabled = false) Yield motorunu ezmemeli
                ManualReferencePricingOptions disabledOpts = new ManualReferencePricingOptions { Enabled = false, YoYMode = "USD", YoYValue = 10.0 };
                FareWizardAnalysisResult gydDisabledRes = GroupFareWizardEngine.AnalyzeSingleRequest(
                    gydFebReqs[0], new List<CompanyFlightMetricRow>(), new List<CompanyFlightMetricRow>(), parsedManualRefs, 189, null, null, disabledOpts);
                bool anchorDisabledOk = gydDisabledRes != null &&
                                        !gydDisabledRes.UsedManualReferenceAnchor &&
                                        gydDisabledRes.MatchedManualReferenceFares != null &&
                                        gydDisabledRes.MatchedManualReferenceFares.Count > 0;

                // 4 Bloklu Kısa Yorum (Total Base+YR Vergisiz, one-way ayrımı YOK) + Word/PDF Export doğrulaması
                string cText = gydUsd10Res[0].YieldCommentary ?? "";
                bool fourBlockCommentaryOk = cText.Contains("1. ÖNERİLEN ÜCRET") &&
                                             cText.Contains("Total Base+YR (Vergisiz): LOW 360 USD | HIGH 410 USD") &&
                                             !cText.Contains("LOW 180") &&
                                             !cText.Contains("Bacak Base+YR:") &&
                                             !cText.Contains("Vergi Dahil Toplam:") &&
                                             cText.Contains("2. KAPASİTE & DOLULUK") &&
                                             cText.Contains("3. GEÇMİŞ KIYAS & MANUEL REFERANS") &&
                                             cText.Contains("4. PEAK, BAYRAM & NOTLAR") &&
                                             cText.Contains("Manuel Series Ref");

                string manualDocx = Path.Combine(tempDir, "ManualRef_Out.docx");
                string manualPdf = Path.Combine(tempDir, "ManualRef_Out.pdf");
                FareWizardDocumentExporter.ExportAnalysisToWordDocx(manualDocx, gydUsd10Res, gydUsd10Rt);
                FareWizardDocumentExporter.ExportAnalysisToPdf(manualPdf, gydUsd10Res, gydUsd10Rt);
                string manualDocxXml = "";
                if (File.Exists(manualDocx))
                {
                    using (ZipArchive z = ZipFile.OpenRead(manualDocx))
                    {
                        ZipArchiveEntry eDoc = z.GetEntry("word/document.xml");
                        if (eDoc != null)
                        {
                            using (StreamReader sr = new StreamReader(eDoc.Open(), Encoding.UTF8))
                                manualDocxXml = sr.ReadToEnd();
                        }
                    }
                }
                bool manualDocExportOk = File.Exists(manualDocx) && File.Exists(manualPdf) &&
                                         manualDocxXml.Contains("1. ÖNERİLEN ÜCRET") &&
                                         manualDocxXml.Contains("ÖNERİLEN TOTAL Base+YR (LOW / HIGH)") &&
                                         !manualDocxXml.Contains("Gidiş (LOW / HIGH)") &&
                                         manualDocxXml.Contains("MANUEL SERIES");

                // Manuel Series cache kaydet/yükle round-trip (mevcut dosyayı koruyarak)
                string manualCachePath = GroupFareWizardEngine.ManualSeriesRefsCacheFilePath;
                bool hadExistingManualCache = File.Exists(manualCachePath);
                byte[] existingManualCacheBytes = hadExistingManualCache ? File.ReadAllBytes(manualCachePath) : null;
                bool manualCacheRoundTripOk = false;
                try
                {
                    GroupFareWizardEngine.SaveManualSeriesReferencesToCache(parsedManualRefs);
                    List<PastGivenGroupFareRow> reloadedManual = GroupFareWizardEngine.LoadManualSeriesReferencesFromCache();
                    manualCacheRoundTripOk = reloadedManual.Count == parsedManualRefs.Count &&
                                             reloadedManual.All(x => x.IsManualReference && x.IsFareNetBaseYr) &&
                                             Math.Abs(reloadedManual[0].JourneyBaseYrTotal - 350.0) < 0.05 &&
                                             Math.Abs(reloadedManual[0].NetBaseYrUnitFare - 175.0) < 0.5;
                }
                finally
                {
                    if (hadExistingManualCache && existingManualCacheBytes != null)
                        File.WriteAllBytes(manualCachePath, existingManualCacheBytes);
                    else if (File.Exists(manualCachePath))
                        File.Delete(manualCachePath);
                }

                if (!seriesParseOk || !anchorUsd10Ok || !anchorPct3Ok || !exactMonthTierOk ||
                    !anchorDisabledOk || !fourBlockCommentaryOk || !manualDocExportOk || !manualCacheRoundTripOk)
                {
                    Console.WriteLine(string.Format(
                        "[FAIL] Faz 2/3 Total Base+YR / Manuel Series / 4 Bloklu Yorum testi başarısız! Parse={0}, Usd10={1}, Pct3={2}, ExactMonth={3}, Disabled={4}, Commentary={5}, DocExport={6}, Cache={7}",
                        seriesParseOk, anchorUsd10Ok, anchorPct3Ok, exactMonthTierOk,
                        anchorDisabledOk, fourBlockCommentaryOk, manualDocExportOk, manualCacheRoundTripOk));
                    return 1;
                }

                Console.WriteLine(string.Format(
                    "[PASS] Total Base+YR (Vergisiz) & Manuel Series Testi: GYD-ESB/ESB-GYD 350-400$ (+10$) ➔ Total {0:0}-{1:0}$ | Mart Önerilen={2:0}$ | (+%3) ➔ {3:0}-{4:0}$ | One-way ayrımı olmadan doğrulandı.",
                    gydUsd10Rt[0].RoundtripLowBaseYr, gydUsd10Rt[0].RoundtripHighBaseYr, gydMarRt[0].RoundtripRecommendedBaseYr,
                    gydPct3Rt[0].RoundtripLowBaseYr, gydPct3Rt[0].RoundtripHighBaseYr));

                Console.WriteLine("=== TÜM FARE WIZARD TESTLERİ %100 BAŞARIYLA GEÇTİ ===");
                return 0;
            }
            catch (Exception ex)
            {
                Console.WriteLine("[FAIL] Beklenmeyen test hatası: " + ex.ToString());
                return 1;
            }
            finally
            {
                try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
            }
        }
    }
}
