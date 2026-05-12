using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Linq;
using Tekla.Structures;
using Tekla.Structures.Geometry3d;
using Tekla.Structures.Model;
using TSG = Tekla.Structures.Geometry3d;
using TSM = Tekla.Structures.Model;
using TSMUI = Tekla.Structures.Model.UI;
using TeklaMacroBuilder;


namespace Services
{
    public static class TeklaService
    {
        public static bool IsTeklaModelConnected()
        {
            TSM.Model model = new TSM.Model();
            return model.GetConnectionStatus();
        }

        // Class-level helpers for mapping Excel Cells[i,j] -> table[i-1, j-2]
        private static object GetTableValue(DataTable tbl, int excelRow, int excelCol)
        {
            int rowIndex = excelRow - 2;
            int colIndex = excelCol - 1;
            if (rowIndex < 0 || rowIndex >= tbl.Rows.Count) return null;
            if (colIndex < 0 || colIndex >= tbl.Columns.Count) return null;
            return tbl.Rows[rowIndex][colIndex];
        }

        private static string GetTableString(DataTable tbl, int excelRow, int excelCol)
        {
            var v = GetTableValue(tbl, excelRow, excelCol);
            return v == null ? string.Empty : Convert.ToString(v) ?? string.Empty;
        }

        public static void SaveModel()
        {
            ModelHandler handler = new ModelHandler();
            handler.Save();
        }

        public static void SaveModelAs(string targetDirectory, string newModelName)
        {
            if (string.IsNullOrWhiteSpace(targetDirectory))
                throw new ArgumentException("Target directory cannot be null or empty.", nameof(targetDirectory));

            if (string.IsNullOrWhiteSpace(newModelName))
                throw new ArgumentException("New model name cannot be null or empty.", nameof(newModelName));

            string escapedDirectory = EscapeForMacroString(targetDirectory);
            string escapedModelName = EscapeForMacroString(newModelName);

            new MacroBuilder()
                .ModalDialog(1)
                .Callback("acmdDisplaySaveModelAsDialog", "", "main_frame")
                .ValueChange("SaveModelDialog", "DirectoryOptionMenu", escapedDirectory)
                .ValueChange("SaveModelDialog", "ModelNameOptionMenu", escapedModelName)
                .PushButton("SaveModelOkButton", "SaveModelDialog")
                .Run();
        }

        private static string EscapeForMacroString(string value)
        {
            return value
                .Replace("\\", "\\\\")
                .Replace("\"", "\\\"");
        }

        public static void CloseModel()
        {
            ModelHandler handler = new ModelHandler();
            handler.Close();

/*            new MacroBuilder()
                .ModalDialog(1)
                .Callback("acmdFileClose", "", "main_frame")
                .Run();
*/        }

        public static void BuildModelFromTable(DataTable table, string modelPath = "")
        {
            TSM.Model MyModel = new TSM.Model();

            if (!MyModel.GetConnectionStatus())
            {
                Debug.WriteLine("Unable to connect to Tekla Structures model.");
                return;
            }

            if (!string.IsNullOrEmpty(modelPath))
            {
                ModelHandler modelHandler = new ModelHandler();
                bool ok = modelHandler.Open(modelPath); // Not asynchronous
            }


            Stopwatch stopwatch = new Stopwatch();
            stopwatch.Start();

            List<TSM.Part> Weldedpart_Col = new List<TSM.Part>();
            List<string> WeldName_Col = new List<string>();

            List<string> Column2_Col = new List<string>();
            List<string> Column2Name_Col = new List<string>();
            List<string> AssemblyAttrib_Col = new List<string>();


            // Determine last Excel row equivalent using DataTable rows:
            int LRFCol = table.Rows.Count + 1; // mapping: excel row = tableRowIndex + 1
            Debug.WriteLine("Last Row: " + LRFCol);

            for (int i = 2; i <= LRFCol; i++)
            {
                // Part Category
                string CellName = GetTableString(table, i, 14).Trim();

                // Assembly
                string WeldName = GetTableString(table, i, 15).Trim();
                if (string.IsNullOrEmpty(WeldName) || WeldName == "Blank".ToLower())
                {
                    WeldName = "NONE";
                }

                else if (WeldName.Contains("-MP"))
                {
                    WeldName = WeldName.Replace("-MP", string.Empty);
                }

                Column2Name_Col.Add(WeldName);

                if (string.Equals(CellName, "Component", StringComparison.OrdinalIgnoreCase))
                {
                    string Stud_Name = GetTableString(table, i, 20);

                    double XValDoub = Math.Round(Convert.ToDouble(GetTableString(table, i, 16)), 0);
                    double YValDoub = Math.Round(Convert.ToDouble(GetTableString(table, i, 17)), 0);
                    double ZValDoub = Math.Round(Convert.ToDouble(GetTableString(table, i, 18)), 0);
                    double Stud_DegreDoub = Math.Round(Convert.ToDouble(GetTableString(table, i, 19)), 0);

                    CustomPart detail = new CustomPart();
                    detail.Position.Plane = Position.PlaneEnum.LEFT;
                    detail.Position.Rotation = Position.RotationEnum.BACK;
                    detail.Position.RotationOffset = Stud_DegreDoub;
                    detail.Position.Depth = Position.DepthEnum.MIDDLE;
                    detail.Name = Stud_Name;
                    detail.SetInputPositions(new TSG.Point(XValDoub, YValDoub, ZValDoub), new TSG.Point(XValDoub, YValDoub, ZValDoub + 2850));
                    detail.Insert();
                }



                if (string.Equals(CellName, "Assembly", StringComparison.OrdinalIgnoreCase))
                {
                    string AssemblyWallNo = GetTableString(table, i, 15).Trim();
                    string AssemblyName = GetTableString(table, i, 16).Trim();
                    string AssemblyPrefix = GetTableString(table, i, 17).Trim();
                    string AssemblyStNo = GetTableString(table, i, 18).Trim();

                    string AssemblyModNo = GetTableString(table, i, 8).Trim();
                    string AssemblyLvlNo = GetTableString(table, i, 9).Trim();
                    string AssemblyPrjCd = GetTableString(table, i, 10).Trim();

                    AssemblyWallNo = AssemblyWallNo.Replace(@"-MP", string.Empty);
                    AssemblyAttrib_Col.Add(AssemblyWallNo + "," + AssemblyName + "," + AssemblyPrefix + "," + AssemblyStNo + "," + AssemblyModNo + "," + AssemblyLvlNo + "," + AssemblyPrjCd);
                }

                if (string.Equals(CellName, "Polygon", StringComparison.OrdinalIgnoreCase))
                {

                    List<TSG.Point> Cont_Col = new List<TSG.Point>();

                    int lastColumn = table.Columns.Count + 1; // Excel column index equivalent
                    for (int j = table.Columns.Count - 1; j >= 0; j--)
                    {
                        var value = table.Rows[i - 2][j];

                        if (value != DBNull.Value && value != null && !string.IsNullOrWhiteSpace(value.ToString()))
                        {
                            lastColumn = j;
                            break;
                        }
                    }


                    for (int cli = 26; cli <= lastColumn; cli++)
                    {

                        double xpt = Convert.ToDouble(GetTableString(table, i, cli));
                        double ypt = Convert.ToDouble(GetTableString(table, i, cli + 1));
                        double zpt = Convert.ToDouble(GetTableString(table, i, cli + 2));

                        TSG.Point CntrPt = new TSG.Point(xpt, ypt, zpt);

                        Cont_Col.Add(CntrPt);

                        cli = cli + 2;

                    }

                    // Ensure consistent winding so plate normals point upward: if computed polygon normal has negative Z, reverse point order
                    if (Cont_Col.Count >= 3)
                    {
                        var normal = ComputePolygonNormal(Cont_Col);
                        if (normal.Z < 0)
                        {
                            Cont_Col.Reverse();
                        }
                    }

                    ContourPlate contourPlate = new ContourPlate();
                    contourPlate.Profile.ProfileString = GetTableString(table, i, 16);

                    TSM.Position.DepthEnum contourPlate_Dep = new Position.DepthEnum();
                    string Cont_DepStr = GetTableString(table, i, 17);
                    string Cont_Name = GetTableString(table, i, 14);
                    string Cont_Mat = GetTableString(table, i, 18);
                    string Cont_Fin = GetTableString(table, i, 19);
                    string Cont_Cls = GetTableString(table, i, 20);
                    string Cont_ParNo = GetTableString(table, i, 21);
                    string Cont_AslyNo = GetTableString(table, i, 22);

                    string Cont_PLName = GetTableString(table, i, 11);
                    string Cont_PLAsPrX = GetTableString(table, i, 12);
                    string Cont_PLSPPrX = GetTableString(table, i, 13);

                    contourPlate_Dep = DepMethod(Cont_DepStr, contourPlate_Dep);

                    contourPlate.Position.Depth = contourPlate_Dep;
                    contourPlate.Name = Cont_PLName;
                    contourPlate.PartNumber.Prefix = Cont_PLSPPrX;
                    contourPlate.AssemblyNumber.Prefix = Cont_PLAsPrX;
                    contourPlate.Material.MaterialString = Cont_Mat;
                    contourPlate.Finish = Cont_Fin;
                    contourPlate.Class = Cont_Cls;
                    contourPlate.PartNumber.StartNumber = Convert.ToInt32(Cont_ParNo);
                    contourPlate.AssemblyNumber.StartNumber = Convert.ToInt32(Cont_AslyNo);

                    foreach (TSG.Point PT1 in Cont_Col)
                    {
                        contourPlate.AddContourPoint(new ContourPoint(PT1, new Chamfer()));
                    }

                    contourPlate.Insert();


                    string Cont_UD1 = GetTableString(table, i, 15);

                    if (!string.IsNullOrEmpty(Cont_UD1))
                    {

                        Cont_UD1 = Cont_UD1.Replace(@"-MP", string.Empty);
                        contourPlate.SetUserProperty("USER_FIELD_4", Cont_UD1);
                    }

                    string Cont_UD2 = GetTableString(table, i, 23);

                    if (!string.IsNullOrEmpty(Cont_UD2))
                    {
                        contourPlate.SetUserProperty("USER_FIELD_2", Cont_UD2);
                    }

                    if (!string.IsNullOrEmpty(GetTableString(table, i, 24)))
                    {
                        string Cont_UD3 = GetTableString(table, i, 24);
                        contourPlate.SetUserProperty("USER_FIELD_3", Cont_UD3);
                    }

                    if (!string.IsNullOrEmpty(GetTableString(table, i, 25)))
                    {
                        string Cont_UD4 = GetTableString(table, i, 25);
                        contourPlate.SetUserProperty("USER_FIELD_1", Cont_UD4);
                    }

                    if (!string.IsNullOrEmpty(GetTableString(table, i, 8)))
                    {
                        string PartModNo = GetTableString(table, i, 8);
                        contourPlate.SetUserProperty("Module_No", PartModNo);
                    }
                    if (!string.IsNullOrEmpty(GetTableString(table, i, 9)))
                    {
                        string PartLvlNo = GetTableString(table, i, 9);
                        contourPlate.SetUserProperty("Level_No", PartLvlNo);
                    }
                    if (!string.IsNullOrEmpty(GetTableString(table, i, 10)))
                    {
                        string PartPrjCd = GetTableString(table, i, 10);
                        contourPlate.SetUserProperty("Project_Code", PartPrjCd);
                    }

                    contourPlate.SetUserProperty("MYASLYPRFX", Cont_PLAsPrX);
                    contourPlate.Modify();
                    Column2_Col.Add(WeldName + "," + contourPlate.Identifier.ID.ToString());
                    MyModel.CommitChanges();

                    //**********************HOLES **********************************

                    if (!string.IsNullOrEmpty(GetTableString(table, i, 6)))
                    {
                        HoleOnPlates(MyModel, table, i, contourPlate);
                    }

                    if (!string.IsNullOrEmpty(GetTableString(table, i, 7)))
                    {
                        BoltHoleOnplate(MyModel, table, i, contourPlate);
                    }

                    if (!string.IsNullOrEmpty(GetTableString(table, i, 3)))
                    {
                        MJH_UD_Detail_CNP(MyModel, table, i, contourPlate);
                    }

                    //**********************HOLES **********************************


                }

                if (!string.Equals(CellName, "Component", StringComparison.OrdinalIgnoreCase))
                {
                    if (!string.Equals(CellName, "Polygon", StringComparison.OrdinalIgnoreCase))
                    {
                        if (!string.Equals(CellName, "Assembly", StringComparison.OrdinalIgnoreCase))
                        {

                            string ST_XVal = GetTableString(table, i, 16);
                            string ST_YVal = GetTableString(table, i, 17);
                            string ST_ZVal = GetTableString(table, i, 18);

                            string ED_XVal = GetTableString(table, i, 19);
                            string ED_YVal = GetTableString(table, i, 20);
                            string ED_ZVal = GetTableString(table, i, 21);

                            string MembProfile = GetTableString(table, i, 22);

                            string ST_Deg = GetTableString(table, i, 23);
                            string ED_Deg = GetTableString(table, i, 24);

                            string Stud_Deg = GetTableString(table, i, 25);

                            string ST_PlanDeg = GetTableString(table, i, 26);
                            string ED_PlanDeg = GetTableString(table, i, 27);


                            string TestMemb_Name = GetTableString(table, i, 14);
                            string TestMemb_Mat = GetTableString(table, i, 36);
                            string TestMemb_Fin = GetTableString(table, i, 37);
                            string TestMemb_Cls = GetTableString(table, i, 38);
                            string TestMemb_ParNo = GetTableString(table, i, 39);
                            string TestMemb_AslyNo = GetTableString(table, i, 40);

                            string TMB_PLName = GetTableString(table, i, 11);
                            string TMB_PLAsPrX = GetTableString(table, i, 12);
                            string TMB_PLSPPrX = GetTableString(table, i, 13);


                            TSG.Point Startpt = new TSG.Point(Convert.ToDouble(ST_XVal), Convert.ToDouble(ST_YVal), Convert.ToDouble(ST_ZVal));
                            TSG.Point Endpt = new TSG.Point(Convert.ToDouble(ED_XVal), Convert.ToDouble(ED_YVal), Convert.ToDouble(ED_ZVal));
                            double StartAngl = Convert.ToDouble(ST_Deg);
                            double EndAngl = Convert.ToDouble(ED_Deg);

                            double StartplanAngl = Convert.ToDouble(ST_PlanDeg);
                            double EndplanAngl = Convert.ToDouble(ED_PlanDeg);

                            double StudAngl = Convert.ToDouble(Stud_Deg);


                            Beam TestMemb = new Beam();
                            TSM.Position.RotationEnum RotEnum = Position.RotationEnum.FRONT;
                            TestMemb.Position.RotationOffset = StudAngl;
                            TSM.Position.PlaneEnum PlanEnum = Position.PlaneEnum.MIDDLE;
                            TSM.Position.DepthEnum DepEnum = Position.DepthEnum.FRONT;

                            if ((CellName == "RSA") || (CellName == "PFC") || (CellName == "Plate") || (CellName == "Column"))
                            {


                                /*                                if (CellName == "RSA" && (TMB_PLName == "EXTERNALWALL" || TMB_PLName == "HEADER"))
                                                                {
                                                                    Debug.WriteLine("RSA");
                                                                }
                                */
                                string PlaneStr = GetTableString(table, i, 28);
                                string RotStr = GetTableString(table, i, 29);
                                string DepStr = GetTableString(table, i, 30);

                                TSM.Position.PlaneEnum Memb_Plane = new Position.PlaneEnum();
                                TSM.Position.RotationEnum Memb_Rot = new Position.RotationEnum();
                                TSM.Position.DepthEnum Memb_Dep = new Position.DepthEnum();

                                Memb_Plane = PlaneMethod(PlaneStr, Memb_Plane);
                                Memb_Rot = RotMethod(RotStr, Memb_Rot);
                                Memb_Dep = DepMethod(DepStr, Memb_Dep);

                                RotEnum = Memb_Rot;
                                PlanEnum = Memb_Plane;
                                DepEnum = Memb_Dep;
                            }

                            TestMemb.Class = TestMemb_Cls;
                            TestMemb.Finish = TestMemb_Fin;
                            TestMemb.Material.MaterialString = TestMemb_Mat;
                            TestMemb.Name = TMB_PLName;
                            TestMemb.AssemblyNumber.Prefix = TMB_PLAsPrX;
                            TestMemb.PartNumber.Prefix = TMB_PLSPPrX;

                            TestMemb.AssemblyNumber.StartNumber = Convert.ToInt32(TestMemb_AslyNo);
                            TestMemb.PartNumber.StartNumber = Convert.ToInt32(TestMemb_ParNo);

                            TestMemb.Profile.ProfileString = MembProfile;
                            TestMemb.Position.Rotation = RotEnum;
                            TestMemb.Position.Plane = PlanEnum;
                            TestMemb.Position.Depth = DepEnum;
                            TestMemb.StartPoint = Startpt;
                            TestMemb.EndPoint = Endpt;
                            TestMemb.Insert();
                            TestMemb.SetUserProperty("MYASLYPRFX", TMB_PLAsPrX);
                            TestMemb.Modify();
                            Identifier MyMembId = TestMemb.Identifier;
                            //**********************HOLES **********************************

                            if (!string.IsNullOrEmpty(GetTableString(table, i, 6)))
                            {
                                double MembXDiff = Endpt.X - Startpt.X;
                                double MembYDiff = Endpt.Y - Startpt.Y;
                                double MemberDegree = Math.Atan2(MembYDiff, MembXDiff) * 180.0 / Math.PI;

                                HoleOnBeams(MyModel, table, i, TestMemb, MemberDegree);
                            }

                            if (!string.IsNullOrEmpty(GetTableString(table, i, 7)))
                            {
                                double MembXDiff = Endpt.X - Startpt.X;
                                double MembYDiff = Endpt.Y - Startpt.Y;
                                double MemberDegree = Math.Atan2(MembYDiff, MembXDiff) * 180.0 / Math.PI;

                                BoltHoleOnBeams(MyModel, table, i, TestMemb);
                            }

                            if (!string.IsNullOrEmpty(GetTableString(table, i, 3)))
                            {

                                MJH_UD_Detail(MyModel, table, i, TestMemb);
                            }


                            //**********************HOLES **********************************


                            //**********************POLYGON CUT**********************************

                            if (!string.IsNullOrEmpty(GetTableString(table, i, 46)))
                            {
                                List<string> ContorPt_Col = new List<string>();
                                string CntrSplit = GetTableString(table, i, 46);
                                ContorPt_Col = CntrSplit.Split('*').ToList();

                                TSM.Beam FatherBm = TestMemb;
                                TSM.ContourPlate ChildBM = new TSM.ContourPlate();


                                for (int il = 0; il <= ContorPt_Col.Count - 3; il = il + 3)
                                {
                                    double XPtVal = Convert.ToDouble(ContorPt_Col[il]);
                                    double YPtVal = Convert.ToDouble(ContorPt_Col[il + 1]);
                                    double ZPtVal = Convert.ToDouble(ContorPt_Col[il + 2]);

                                    TSG.Point NewPoint1 = new TSG.Point(XPtVal, YPtVal, ZPtVal);
                                    ContourPoint CntPt = new ContourPoint(NewPoint1, null);

                                    ChildBM.AddContourPoint(CntPt);
                                }

                                double Prfdepth = 0.0;
                                TestMemb.Select();
                                TestMemb.GetReportProperty("PROFILE.HEIGHT", ref Prfdepth);
                                Prfdepth = (Prfdepth * 2) + 25;
                                ChildBM.Profile.ProfileString = "PL" + Prfdepth.ToString();
                                ChildBM.Position.Depth = Position.DepthEnum.MIDDLE;
                                ChildBM.Insert();

                                ChildBM.Class = BooleanPart.BooleanOperativeClassName;
                                BooleanPart Partcut = new BooleanPart();
                                Partcut.Father = FatherBm;
                                Partcut.SetOperativePart(ChildBM);
                                Partcut.Type = BooleanPart.BooleanTypeEnum.BOOLEAN_CUT;
                                Partcut.Insert();
                                ChildBM.Delete();


                            }

                            if (!string.IsNullOrEmpty(GetTableString(table, i, 47)))
                            {
                                List<string> ContorPt_Col = new List<string>();
                                string CntrSplit = GetTableString(table, i, 47);
                                ContorPt_Col = CntrSplit.Split('*').ToList();

                                TSM.Beam FatherBm = TestMemb;
                                TSM.ContourPlate ChildBM = new TSM.ContourPlate();


                                for (int il = 0; il <= ContorPt_Col.Count - 3; il = il + 3)
                                {
                                    double XPtVal = Convert.ToDouble(ContorPt_Col[il]);
                                    double YPtVal = Convert.ToDouble(ContorPt_Col[il + 1]);
                                    double ZPtVal = Convert.ToDouble(ContorPt_Col[il + 2]);

                                    TSG.Point NewPoint1 = new TSG.Point(XPtVal, YPtVal, ZPtVal);
                                    ContourPoint CntPt = new ContourPoint(NewPoint1, null);

                                    ChildBM.AddContourPoint(CntPt);
                                }

                                double Prfdepth = 0.0;
                                TestMemb.GetReportProperty("PROFILE.HEIGHT", ref Prfdepth);
                                Prfdepth = Prfdepth + 25;
                                ChildBM.Profile.ProfileString = "PL" + Prfdepth.ToString();
                                ChildBM.Position.Depth = TestMemb.Position.Depth;
                                ChildBM.Insert();

                                ChildBM.Class = BooleanPart.BooleanOperativeClassName;
                                BooleanPart Partcut = new BooleanPart();
                                Partcut.Father = FatherBm;
                                Partcut.SetOperativePart(ChildBM);
                                Partcut.Type = BooleanPart.BooleanTypeEnum.BOOLEAN_CUT;
                                Partcut.Insert();
                                ChildBM.Delete();


                            }

                            //**********************POLYGON CUT**********************************

                            TestMemb.Identifier = MyMembId;

                            if (!string.IsNullOrEmpty(GetTableString(table, i, 15)))
                            {
                                string Cont_UD1 = GetTableString(table, i, 15);

                                if (Cont_UD1.Trim().Contains("-MP"))
                                {
                                    Cont_UD1 = Cont_UD1.Replace(@"-MP", string.Empty);
                                }

                                TestMemb.SetUserProperty("USER_FIELD_4", Cont_UD1);
                            }

                            if (!string.IsNullOrEmpty(GetTableString(table, i, 41)))
                            {
                                string TestMemb_UD2 = GetTableString(table, i, 41);

                                TestMemb.SetUserProperty("USER_FIELD_2", TestMemb_UD2);
                            }

                            if (!string.IsNullOrEmpty(GetTableString(table, i, 42)))
                            {
                                string TestMemb_UD3 = GetTableString(table, i, 42);
                                TestMemb.SetUserProperty("USER_FIELD_3", TestMemb_UD3);
                            }

                            if (!string.IsNullOrEmpty(GetTableString(table, i, 43)))
                            {
                                string TestMemb_UD4 = GetTableString(table, i, 43);
                                TestMemb.SetUserProperty("USER_FIELD_1", TestMemb_UD4);
                            }
                            if (!string.IsNullOrEmpty(GetTableString(table, i, 8)))
                            {
                                string PartModNo = GetTableString(table, i, 8);
                                TestMemb.SetUserProperty("Module_No", PartModNo);
                            }
                            if (!string.IsNullOrEmpty(GetTableString(table, i, 9)))
                            {
                                string PartLvlNo = GetTableString(table, i, 9);
                                TestMemb.SetUserProperty("Level_No", PartLvlNo);
                            }
                            if (!string.IsNullOrEmpty(GetTableString(table, i, 10)))
                            {
                                string PartPrjCd = GetTableString(table, i, 10);
                                TestMemb.SetUserProperty("Project_Code", PartPrjCd);
                            }

                            TestMemb.Modify();
                            Column2_Col.Add(WeldName + "," + TestMemb.Identifier.ID.ToString());
                            TestMemb.Select();

                            double PrfHt = 0.0;
                            double PrfWd = 0.0;

                            TestMemb.GetReportProperty("PROFILE.HEIGHT", ref PrfHt);
                            TestMemb.GetReportProperty("PROFILE.WIDTH", ref PrfWd);

                            double ProfleHt = PrfWd;
                            double ProfleWdth = PrfHt;

                            double xDiff = Endpt.X - Startpt.X;
                            double yDiff = Endpt.Y - Startpt.Y;
                            double MEMBDEGRE = Math.Atan2(yDiff, xDiff) * 180.0 / Math.PI;


                            Vector newXvector = new Vector(Endpt.X - Startpt.X, Endpt.Y - Startpt.Y, 0.0);

                            Vector newYvector = new Vector(-newXvector.Y, newXvector.X, 0);

                            if (newXvector == new Vector(0, 0, 0))
                            {
                                if (CellName != "Column")
                                {
                                    TSM.WorkPlaneHandler planeHandler = MyModel.GetWorkPlaneHandler();
                                    TSM.TransformationPlane MyNewPlane = new TSM.TransformationPlane(TestMemb.GetCoordinateSystem());
                                    planeHandler.SetCurrentTransformationPlane(MyNewPlane);
                                    TSMUI.ViewHandler.RedrawWorkplane();
                                    MyModel.CommitChanges();
                                }
                            }

                            if (newXvector != new Vector(0, 0, 0))
                            {
                                if (CellName != "V-Brace")
                                {
                                    TransformationPlane newPlane = new TransformationPlane(Startpt, newXvector, newYvector);
                                    MyModel.GetWorkPlaneHandler().SetCurrentTransformationPlane(newPlane);
                                    TSMUI.ViewHandler.RedrawWorkplane();
                                    MyModel.CommitChanges();

                                    TestMemb.Select();

                                    TSG.Point STPT = TestMemb.StartPoint;
                                    TSG.Point EDPT = TestMemb.EndPoint;

                                    double STXTanVal = Math.Tan(((StartAngl - 90) * Math.PI / 180)) * -1;
                                    double EDTXTanVal = Math.Tan(((90 - EndAngl) * Math.PI / 180)) * -1;

                                    double STXPlanTanVal = Math.Tan(((StartplanAngl - 90) * Math.PI / 180)) * -1;
                                    double EDTXPlanTanVal = Math.Tan(((90 - EndplanAngl) * Math.PI / 180)) * -1;

                                    if (ST_ZVal != ED_ZVal)
                                    {
                                        STXTanVal = Math.Tan(((StartAngl - 90) * Math.PI / 180));
                                        EDTXTanVal = Math.Tan(((90 - EndAngl) * Math.PI / 180));

                                        STXPlanTanVal = Math.Tan(((StartplanAngl - 90) * Math.PI / 180));
                                        EDTXPlanTanVal = Math.Tan(((90 - EndplanAngl) * Math.PI / 180));
                                    }

                                    STXTanVal = STXTanVal * ProfleHt;
                                    EDTXTanVal = EDTXTanVal * ProfleHt;

                                    STXPlanTanVal = STXPlanTanVal * ProfleWdth;
                                    EDTXPlanTanVal = EDTXPlanTanVal * ProfleWdth;

                                    Fitting MyFitEd = new Fitting();
                                    MyFitEd.Plane = new Plane();
                                    MyFitEd.Plane.Origin = new TSG.Point(EDPT);
                                    MyFitEd.Plane.AxisX = new Vector(EDTXTanVal, 0, ProfleHt);
                                    MyFitEd.Plane.AxisY = new Vector(EDTXPlanTanVal, ProfleWdth, 0);
                                    MyFitEd.Father = TestMemb;
                                    MyFitEd.Insert();

                                    Fitting MyFitSt = new Fitting();
                                    MyFitSt.Plane = new Plane();
                                    MyFitSt.Plane.Origin = new TSG.Point(STPT);
                                    MyFitSt.Plane.AxisX = new Vector(STXTanVal, 0, ProfleHt);
                                    MyFitSt.Plane.AxisY = new Vector(STXPlanTanVal, ProfleWdth, 0);
                                    MyFitSt.Father = TestMemb;
                                    MyFitSt.Insert();
                                }
                            }

                            if ((CellName == "Column"))
                            {
                                string Col_Deg = GetTableString(table, i, 31);

                                double ColcutAngl = Convert.ToDouble(Col_Deg);

                                newXvector = TestMemb.GetCoordinateSystem().AxisX;

                                if (ColcutAngl == 0)
                                {
                                    newYvector = TestMemb.GetCoordinateSystem().AxisY;
                                }
                                if (ColcutAngl == 90)
                                {
                                    newYvector = new Vector(-TestMemb.GetCoordinateSystem().AxisY.Y, TestMemb.GetCoordinateSystem().AxisY.X, 0);
                                }

                                TransformationPlane newPlane = new TransformationPlane(Startpt, newXvector, newYvector);
                                MyModel.GetWorkPlaneHandler().SetCurrentTransformationPlane(newPlane);
                                TSMUI.ViewHandler.RedrawWorkplane();
                                MyModel.CommitChanges();

                                TestMemb.Select();

                                TSG.Point STPT = TestMemb.StartPoint;
                                TSG.Point EDPT = TestMemb.EndPoint;

                                double STXTanVal = Math.Tan(((StartAngl - 90) * Math.PI / 180)) * -1;
                                double EDTXTanVal = Math.Tan(((90 - EndAngl) * Math.PI / 180)) * -1;

                                double STXPlanTanVal = Math.Tan(((StartplanAngl - 90) * Math.PI / 180)) * -1;
                                double EDTXPlanTanVal = Math.Tan(((90 - EndplanAngl) * Math.PI / 180)) * -1;

                                if (ST_ZVal != ED_ZVal)
                                {
                                    STXTanVal = Math.Tan(((StartAngl - 90) * Math.PI / 180));
                                    EDTXTanVal = Math.Tan(((90 - EndAngl) * Math.PI / 180));

                                    STXPlanTanVal = Math.Tan(((StartplanAngl - 90) * Math.PI / 180));
                                    EDTXPlanTanVal = Math.Tan(((90 - EndplanAngl) * Math.PI / 180));
                                }

                                STXTanVal = STXTanVal * ProfleHt;
                                EDTXTanVal = EDTXTanVal * ProfleHt;

                                STXPlanTanVal = STXPlanTanVal * ProfleWdth;
                                EDTXPlanTanVal = EDTXPlanTanVal * ProfleWdth;

                                Fitting MyFitEd = new Fitting();
                                MyFitEd.Plane = new Plane();
                                MyFitEd.Plane.Origin = new TSG.Point(EDPT);
                                MyFitEd.Plane.AxisX = new Vector(EDTXTanVal, 0, ProfleHt);
                                MyFitEd.Plane.AxisY = new Vector(EDTXPlanTanVal, ProfleWdth, 0);
                                MyFitEd.Father = TestMemb;
                                MyFitEd.Insert();

                                Fitting MyFitSt = new Fitting();
                                MyFitSt.Plane = new Plane();
                                MyFitSt.Plane.Origin = new TSG.Point(STPT);
                                MyFitSt.Plane.AxisX = new Vector(STXTanVal, 0, ProfleHt);
                                MyFitSt.Plane.AxisY = new Vector(STXPlanTanVal, ProfleWdth, 0);
                                MyFitSt.Father = TestMemb;
                                MyFitSt.Insert();
                            }

                            if ((CellName == "V-Brace"))
                            {
                                string Col_Deg = GetTableString(table, i, 31);
                                double ColcutAngl = Convert.ToDouble(Col_Deg);

                                newXvector = TestMemb.GetCoordinateSystem().AxisX;

                                if (ColcutAngl == 0)
                                {
                                    newYvector = TestMemb.GetCoordinateSystem().AxisY;
                                }
                                if (ColcutAngl == 90)
                                {
                                    newYvector = new Vector(-TestMemb.GetCoordinateSystem().AxisY.Y, TestMemb.GetCoordinateSystem().AxisY.X, 0);
                                }

                                TransformationPlane newPlane = new TransformationPlane(Startpt, newXvector, newYvector);
                                MyModel.GetWorkPlaneHandler().SetCurrentTransformationPlane(newPlane);
                                TSMUI.ViewHandler.RedrawWorkplane();
                                MyModel.CommitChanges();

                                TestMemb.Select();

                                TSG.Point STPT = TestMemb.StartPoint;
                                TSG.Point EDPT = TestMemb.EndPoint;

                                double STXTanVal = Math.Tan(((StartAngl - 90) * Math.PI / 180)) * -1;
                                double EDTXTanVal = Math.Tan(((90 - EndAngl) * Math.PI / 180)) * -1;

                                double STXPlanTanVal = Math.Tan(((StartplanAngl - 90) * Math.PI / 180)) * -1;
                                double EDTXPlanTanVal = Math.Tan(((90 - EndplanAngl) * Math.PI / 180)) * -1;

                                if (ST_ZVal != ED_ZVal)
                                {
                                    STXTanVal = Math.Tan(((StartAngl - 90) * Math.PI / 180));
                                    EDTXTanVal = Math.Tan(((90 - EndAngl) * Math.PI / 180));

                                    STXPlanTanVal = Math.Tan(((StartplanAngl - 90) * Math.PI / 180));
                                    EDTXPlanTanVal = Math.Tan(((90 - EndplanAngl) * Math.PI / 180));
                                }

                                STXTanVal = STXTanVal * ProfleHt;
                                EDTXTanVal = EDTXTanVal * ProfleHt;

                                STXPlanTanVal = STXPlanTanVal * ProfleWdth;
                                EDTXPlanTanVal = EDTXPlanTanVal * ProfleWdth;

                                Fitting MyFitEd = new Fitting();
                                MyFitEd.Plane = new Plane();
                                MyFitEd.Plane.Origin = new TSG.Point(EDPT);
                                MyFitEd.Plane.AxisX = new Vector(EDTXTanVal, 0, ProfleHt);
                                MyFitEd.Plane.AxisY = new Vector(EDTXPlanTanVal, ProfleWdth, 0);
                                MyFitEd.Father = TestMemb;
                                MyFitEd.Insert();

                                Fitting MyFitSt = new Fitting();
                                MyFitSt.Plane = new Plane();
                                MyFitSt.Plane.Origin = new TSG.Point(STPT);
                                MyFitSt.Plane.AxisX = new Vector(STXTanVal, 0, ProfleHt);
                                MyFitSt.Plane.AxisY = new Vector(STXPlanTanVal, ProfleWdth, 0);
                                MyFitSt.Father = TestMemb;
                                MyFitSt.Insert();
                            }

                            MyModel.GetWorkPlaneHandler().SetCurrentTransformationPlane(new TransformationPlane());
                            TSMUI.ViewHandler.RedrawWorkplane();
                            MyModel.CommitChanges();
                        }
                    }
                }
            }

            Column2Name_Col = Column2Name_Col.Distinct().ToList();

            string itemToRemove = "NONE";
            Column2Name_Col.RemoveAll(x => ((string)x) == itemToRemove);


            foreach (string name in Column2Name_Col)
            {

                Beam TestMembWeld = new Beam();
                TSM.Beam dummyPart = new TSM.Beam();
                dummyPart.StartPoint = new Tekla.Structures.Geometry3d.Point(0, 0);
                dummyPart.EndPoint = new Tekla.Structures.Geometry3d.Point(0, 10);
                dummyPart.Profile.ProfileString = "0*0";
                dummyPart.Insert();
                dummyPart.Select();

                TSM.Assembly NewAsly = dummyPart.GetAssembly();


                foreach (string IDNAM in Column2_Col)
                {
                    string[] NamGuid = IDNAM.Split(',');

                    string ColBname = NamGuid[0];
                    int MembGuid = Convert.ToInt32(NamGuid[1]);

                    string WeldMPName = ColBname;


                    if (ColBname.Trim().Contains("-MP"))
                    {
                        ColBname = ColBname.Replace(@"-MP", string.Empty);
                    }

                    if (name.Trim() == ColBname.Trim())
                    {
                        TestMembWeld.Identifier.ID = MembGuid;
                        TestMembWeld.Select();
                        NewAsly.Add(TestMembWeld);

                        if (WeldMPName.Trim().Contains("MP"))
                        {
                            NewAsly.SetMainPart(TestMembWeld);

                        }

                        TestMembWeld.SetUserProperty("USER_FIELD_4", ColBname);
                        NewAsly.Modify();
                    }
                }

                //*********************************************************************************

                dummyPart.Delete();
                NewAsly.Modify();

                TSM.Beam OldIndBeam = new Beam();


                TSM.Part MP_ATAssly = NewAsly.GetMainPart() as TSM.Part;

                string UF1 = "";

                MP_ATAssly.Select();
                MP_ATAssly.GetReportProperty("USER_FIELD_4", ref UF1);

                foreach (string AspSp in AssemblyAttrib_Col)
                {
                    string[] NamGuid = AspSp.Split(',');
                    string W_No = NamGuid[0];
                    string W_Nam = NamGuid[1];
                    string W_pre = NamGuid[2];
                    string W_stno = NamGuid[3];
                    int MembSt = Int16.Parse(NamGuid[3]);

                    string Mod_No = NamGuid[4];
                    string Lvl_No = NamGuid[5];
                    string ProjCod = NamGuid[6];

                    if (W_No == UF1)
                    {
                        TSM.Assembly MPassembly = NewAsly;
                        TSM.Part MPBM = MPassembly.GetMainPart() as TSM.Part;
                        string ASPRFX = "";
                        MPBM.GetUserProperty("MYASLYPRFX", ref ASPRFX);
                        MPBM.AssemblyNumber.Prefix = ASPRFX;
                        MPBM.SetUserProperty("MYASLYPRFX", string.Empty);
                        MPBM.Modify();
                        MPassembly.AssemblyNumber.Prefix = W_pre;
                        MPassembly.AssemblyNumber.StartNumber = MembSt;
                        MPassembly.Name = W_Nam;
                        MPassembly.SetUserProperty("Module_No", Mod_No);
                        MPassembly.SetUserProperty("Level_No", Lvl_No);
                        MPassembly.SetUserProperty("Project_Code", ProjCod);

                        MPassembly.Modify();
                    }

                }

            }

            MyModel.CommitChanges();

            stopwatch.Stop();

            Console.WriteLine($"Elapsed time: {stopwatch.ElapsedMilliseconds} ms");

            System.Diagnostics.Process[] process = System.Diagnostics.Process.GetProcessesByName("Microsoft Excel");

            foreach (System.Diagnostics.Process p in process)
            {
                if (!string.IsNullOrEmpty(p.ProcessName) && p.StartTime.AddSeconds(+10) > DateTime.Now)
                {
                    try
                    {
                        p.Kill();
                    }

                    catch { }
                }
            }

            Debug.WriteLine("Completed");
        }

        private static void MJH_UD_Detail(TSM.Model MyModel, DataTable table, int i, Beam TestMemb)
        {
            List<string> HolesPt_Col = new List<string>();
            List<string> MJHData_Col = new List<string>();

            string CntrSplit = GetTableString(table, i, 3);
            MJHData_Col = CntrSplit.Split('#').ToList();

            string UD_Name = MJHData_Col[0];

            TestMemb.Select();
            for (int il = 1; il <= 10; il++)
            {
                TestMemb.SetUserProperty(UD_Name + "-UD_" + il, MJHData_Col[il]);

            }
            TestMemb.Modify();
        }

        private static void MJH_UD_Detail_CNP(TSM.Model MyModel, DataTable table, int i, TSM.ContourPlate TestMemb)
        {
            List<string> HolesPt_Col = new List<string>();
            List<string> MJHData_Col = new List<string>();

            string CntrSplit = GetTableString(table, i, 3);
            MJHData_Col = CntrSplit.Split('#').ToList();


            string UD_Name = MJHData_Col[0];

            TestMemb.Select();
            for (int il = 1; il <= 10; il++)
            {
                TestMemb.SetUserProperty(UD_Name + "-UD_" + il, MJHData_Col[il]);
            }
            TestMemb.Modify();
        }
        private static void BoltHoleOnBeams(TSM.Model MyModel, DataTable table, int i, Beam TestMemb)
        {

            List<string> HolesPt_Col = new List<string>();
            List<string> MulHolesPt_Col = new List<string>();

            string CntrSplit = GetTableString(table, i, 7);
            MulHolesPt_Col = CntrSplit.Split('/').ToList();

            foreach (string AspSp in MulHolesPt_Col)
            {
                HolesPt_Col = AspSp.Split('*').ToList();
                double XPtVal = Convert.ToDouble(HolesPt_Col[0]);
                double YPtVal = Convert.ToDouble(HolesPt_Col[1]);
                double ZPtVal = Convert.ToDouble(HolesPt_Col[2]);


                double BoltSize = Convert.ToDouble(HolesPt_Col[3]);
                double BoltToler = Convert.ToDouble(HolesPt_Col[4]);
                double BoltCutLen = Convert.ToDouble(HolesPt_Col[5]);

                string HoleDirn = HolesPt_Col[6];

                double HoleSize = (BoltSize + BoltToler);

                TSG.Point NewPt = new TSG.Point(XPtVal, YPtVal, ZPtVal);

                TSM.Beam ImagBeam = new TSM.Beam();

                ImagBeam.StartPoint = NewPt;
                ImagBeam.EndPoint = new TSG.Point(NewPt.X, NewPt.Y, NewPt.Z + 10);
                ImagBeam.Profile.ProfileString = "PL0X0";
                ImagBeam.Insert();

                TransformationPlane currentTP = MyModel.GetWorkPlaneHandler().GetCurrentTransformationPlane();

                MyModel.GetWorkPlaneHandler().SetCurrentTransformationPlane(new TransformationPlane(TestMemb.GetCoordinateSystem()));
                MyModel.CommitChanges();

                ImagBeam.Select();

                TSG.Point LocalNewPt = ImagBeam.StartPoint;

                TestMemb.Select();

                double HorUpperVal = (TestMemb.EndPoint.Y - TestMemb.StartPoint.Y);

                double HorLowerVal = (TestMemb.EndPoint.X - TestMemb.StartPoint.X);

                double HorAngle = Math.Atan((HorUpperVal / HorLowerVal));

                string dircn = HoleDirn.Trim();

                HorAngle = HorAngle * (180 / Math.PI);

                double UpperVal = (TestMemb.EndPoint.Z - TestMemb.StartPoint.Z);

                double LowerVal = (Math.Pow((TestMemb.EndPoint.X - TestMemb.StartPoint.X), 2) + Math.Pow((TestMemb.EndPoint.Y - TestMemb.StartPoint.Y), 2));

                double CalVal = (UpperVal / Math.Sqrt(LowerVal));

                double VerAngle = Math.Atan(CalVal);

                VerAngle = VerAngle * (180 / Math.PI);

                BoltArray myboltarry = new BoltArray();
                myboltarry.PartToBeBolted = TestMemb;
                myboltarry.PartToBoltTo = TestMemb;

                if (dircn == "T")
                {
                    myboltarry.FirstPosition = new TSG.Point(LocalNewPt.X, LocalNewPt.Y, LocalNewPt.Z);
                    myboltarry.SecondPosition = new TSG.Point(LocalNewPt.X, LocalNewPt.Y, LocalNewPt.Z - 50);
                    myboltarry.Position.Rotation = Position.RotationEnum.TOP;
                    myboltarry.Position.RotationOffset = VerAngle;
                }

                if (dircn == "S")
                {
                    myboltarry.FirstPosition = new TSG.Point(LocalNewPt.X, LocalNewPt.Y, LocalNewPt.Z);
                    myboltarry.SecondPosition = new TSG.Point(LocalNewPt.X, LocalNewPt.Y + 50, LocalNewPt.Z);
                    myboltarry.Position.Rotation = Position.RotationEnum.BACK;
                    myboltarry.Position.RotationOffset = -HorAngle;
                }

                myboltarry.BoltStandard = "8.8XOX";
                myboltarry.BoltSize = BoltSize;
                myboltarry.Tolerance = BoltToler;
                myboltarry.CutLength = BoltCutLen;

                myboltarry.Position.Depth = Position.DepthEnum.MIDDLE;
                myboltarry.Position.Plane = Position.PlaneEnum.MIDDLE;


                myboltarry.Bolt = false;

                myboltarry.AddBoltDistX(0);
                myboltarry.AddBoltDistY(0);

                ImagBeam.Delete();
                myboltarry.Insert();

                MyModel.GetWorkPlaneHandler().SetCurrentTransformationPlane(currentTP);

                MyModel.CommitChanges();

            }

        }
        private static void BoltHoleOnplate(TSM.Model MyModel, DataTable table, int i, TSM.ContourPlate TestMemb)
        {

            List<string> HolesPt_Col = new List<string>();
            List<string> MulHolesPt_Col = new List<string>();

            string CntrSplit = GetTableString(table, i, 7);
            MulHolesPt_Col = CntrSplit.Split('/').ToList();

            foreach (string AspSp in MulHolesPt_Col)
            {
                HolesPt_Col = AspSp.Split('*').ToList();
                double XPtVal = Convert.ToDouble(HolesPt_Col[0]);
                double YPtVal = Convert.ToDouble(HolesPt_Col[1]);
                double ZPtVal = Convert.ToDouble(HolesPt_Col[2]);


                double BoltSize = Convert.ToDouble(HolesPt_Col[3]);
                double BoltToler = Convert.ToDouble(HolesPt_Col[4]);
                double BoltCutLen = Convert.ToDouble(HolesPt_Col[5]);

                string HoleDirn = HolesPt_Col[6];

                double HoleSize = (BoltSize + BoltToler);

                TSG.Point NewPt = new TSG.Point(XPtVal, YPtVal, ZPtVal);

                TSM.Beam ImagBeam = new TSM.Beam();

                ImagBeam.StartPoint = NewPt;
                ImagBeam.EndPoint = new TSG.Point(NewPt.X, NewPt.Y, NewPt.Z + 10);
                ImagBeam.Profile.ProfileString = "PL0X0";
                ImagBeam.Insert();

                TransformationPlane currentTP = MyModel.GetWorkPlaneHandler().GetCurrentTransformationPlane();

                MyModel.GetWorkPlaneHandler().SetCurrentTransformationPlane(new TransformationPlane(TestMemb.GetCoordinateSystem()));
                MyModel.CommitChanges();

                ImagBeam.Select();

                TSG.Point LocalNewPt = ImagBeam.StartPoint;

                TestMemb.Select();

                string dircn = HoleDirn.Trim();

                BoltArray myboltarry = new BoltArray();
                myboltarry.PartToBeBolted = TestMemb;
                myboltarry.PartToBoltTo = TestMemb;

                if (dircn == "T")
                {
                    myboltarry.FirstPosition = new TSG.Point(LocalNewPt.X, LocalNewPt.Y, LocalNewPt.Z);
                    myboltarry.SecondPosition = new TSG.Point(LocalNewPt.X, LocalNewPt.Y + 50, LocalNewPt.Z);
                    myboltarry.Position.Rotation = Position.RotationEnum.BACK;
                }

                if (dircn == "S")
                {
                    myboltarry.FirstPosition = new TSG.Point(LocalNewPt.X, LocalNewPt.Y, LocalNewPt.Z);
                    myboltarry.SecondPosition = new TSG.Point(LocalNewPt.X, LocalNewPt.Y, LocalNewPt.Z - 50);
                    myboltarry.Position.Rotation = Position.RotationEnum.TOP;
                }

                myboltarry.BoltStandard = "8.8XOX";
                myboltarry.BoltSize = BoltSize;
                myboltarry.Tolerance = BoltToler;
                myboltarry.CutLength = BoltCutLen;

                myboltarry.Position.Depth = Position.DepthEnum.MIDDLE;
                myboltarry.Position.Plane = Position.PlaneEnum.MIDDLE;


                myboltarry.Bolt = false;

                myboltarry.AddBoltDistX(0);
                myboltarry.AddBoltDistY(0);

                ImagBeam.Delete();
                myboltarry.Insert();

                /*                MyModel.CommitChanges();
                */
                MyModel.GetWorkPlaneHandler().SetCurrentTransformationPlane(currentTP);

                MyModel.CommitChanges();

            }

        }
        private static void HoleOnBeams(TSM.Model MyModel, DataTable table, int i, Beam TestMemb, double MemberDegree)
        {

            List<string> HolesPt_Col = new List<string>();
            List<string> MulHolesPt_Col = new List<string>();

            string CntrSplit = GetTableString(table, i, 6);
            MulHolesPt_Col = CntrSplit.Split('/').ToList();

            foreach (string AspSp in MulHolesPt_Col)
            {
                HolesPt_Col = AspSp.Split('*').ToList();
                double XPtVal = Convert.ToDouble(HolesPt_Col[0]);
                double YPtVal = Convert.ToDouble(HolesPt_Col[1]);
                double ZPtVal = Convert.ToDouble(HolesPt_Col[2]);

                double EDXPtVal = Convert.ToDouble(HolesPt_Col[3]);
                double EDYPtVal = Convert.ToDouble(HolesPt_Col[4]);
                double EDZPtVal = Convert.ToDouble(HolesPt_Col[5]);

                double BoltSize = Convert.ToDouble(HolesPt_Col[6]);
                double BoltToler = Convert.ToDouble(HolesPt_Col[7]);
                double BoltCutLen = Convert.ToDouble(HolesPt_Col[8]);

                double HoleSize = (BoltSize + BoltToler);

                TSG.Point StPt = new TSG.Point(XPtVal, YPtVal, ZPtVal);
                TSG.Point EdPt = new TSG.Point(EDXPtVal, EDYPtVal, EDZPtVal);

                TSM.Beam ChildBM = new TSM.Beam();
                ChildBM.Profile.ProfileString = "ROD" + HoleSize.ToString();
                ChildBM.Position.Depth = Position.DepthEnum.MIDDLE;
                ChildBM.Position.Plane = Position.PlaneEnum.MIDDLE;
                ChildBM.Position.Rotation = Position.RotationEnum.TOP;
                ChildBM.StartPoint = StPt;
                ChildBM.EndPoint = EdPt;
                ChildBM.Insert();

                ChildBM.Class = BooleanPart.BooleanOperativeClassName;
                BooleanPart Partcut = new BooleanPart();
                Partcut.Father = TestMemb;
                Partcut.SetOperativePart(ChildBM);
                Partcut.Type = BooleanPart.BooleanTypeEnum.BOOLEAN_CUT;
                Partcut.Insert();
                ChildBM.Delete();

            }
        }

        private static void HoleOnPlates(TSM.Model MyModel, DataTable table, int i, TSM.ContourPlate TestMemb)
        {
            List<string> HolesPt_Col = new List<string>();
            List<string> MulHolesPt_Col = new List<string>();

            string CntrSplit = GetTableString(table, i, 6);
            MulHolesPt_Col = CntrSplit.Split('/').ToList();

            foreach (string AspSp in MulHolesPt_Col)
            {
                HolesPt_Col = AspSp.Split('*').ToList();
                double XPtVal = Convert.ToDouble(HolesPt_Col[0]);
                double YPtVal = Convert.ToDouble(HolesPt_Col[1]);
                double ZPtVal = Convert.ToDouble(HolesPt_Col[2]);

                double EDXPtVal = Convert.ToDouble(HolesPt_Col[3]);
                double EDYPtVal = Convert.ToDouble(HolesPt_Col[4]);
                double EDZPtVal = Convert.ToDouble(HolesPt_Col[5]);

                double BoltSize = Convert.ToDouble(HolesPt_Col[6]);
                double BoltToler = Convert.ToDouble(HolesPt_Col[7]);
                double BoltCutLen = Convert.ToDouble(HolesPt_Col[8]);

                double HoleSize = (BoltSize + BoltToler);

                TSG.Point StPt = new TSG.Point(XPtVal, YPtVal, ZPtVal);
                TSG.Point EdPt = new TSG.Point(EDXPtVal, EDYPtVal, EDZPtVal);

                TSM.Beam ChildBM = new TSM.Beam();
                ChildBM.Profile.ProfileString = "ROD" + HoleSize.ToString();
                ChildBM.Position.Depth = Position.DepthEnum.MIDDLE;
                ChildBM.Position.Plane = Position.PlaneEnum.MIDDLE;
                ChildBM.Position.Rotation = Position.RotationEnum.TOP;
                ChildBM.StartPoint = StPt;
                ChildBM.EndPoint = EdPt;
                ChildBM.Insert();

                ChildBM.Class = BooleanPart.BooleanOperativeClassName;
                BooleanPart Partcut = new BooleanPart();
                Partcut.Father = TestMemb;
                Partcut.SetOperativePart(ChildBM);
                Partcut.Type = BooleanPart.BooleanTypeEnum.BOOLEAN_CUT;
                Partcut.Insert();
                ChildBM.Delete();

            }

        }

        private static Position.PlaneEnum PlaneMethod(string PlaneStr, Position.PlaneEnum Memb_Plane)
        {
            if (PlaneStr == "Right")
            {
                Memb_Plane = Position.PlaneEnum.RIGHT;
            }
            if (PlaneStr == "Middle")
            {
                Memb_Plane = Position.PlaneEnum.MIDDLE;
            }
            if (PlaneStr == "Left")
            {
                Memb_Plane = Position.PlaneEnum.LEFT;
            }

            return Memb_Plane;
        }

        private static Position.RotationEnum RotMethod(string RotStr, Position.RotationEnum Memb_Rot)
        {
            if (RotStr == "Back")
            {
                Memb_Rot = Position.RotationEnum.BACK;
            }
            if (RotStr == "Below")
            {
                Memb_Rot = Position.RotationEnum.BELOW;
            }
            if (RotStr == "Front")
            {
                Memb_Rot = Position.RotationEnum.FRONT;
            }
            if (RotStr == "Top")
            {
                Memb_Rot = Position.RotationEnum.TOP;
            }
            return Memb_Rot;
        }

        private static Position.DepthEnum DepMethod(string DepStr, Position.DepthEnum Memb_Dep)
        {
            if (DepStr == "Behind")
            {
                Memb_Dep = Position.DepthEnum.BEHIND;
            }
            if (DepStr == "Front")
            {
                Memb_Dep = Position.DepthEnum.FRONT;
            }
            if (DepStr == "Middle")
            {
                Memb_Dep = Position.DepthEnum.MIDDLE;
            }

            return Memb_Dep;
        }

        // Compute polygon normal using Newell's method. Returned vector direction indicates winding/orientation.
        private static TSG.Vector ComputePolygonNormal(List<TSG.Point> pts)
        {
            double nx = 0.0, ny = 0.0, nz = 0.0;
            int n = pts.Count;
            for (int i = 0; i < n; i++)
            {
                int j = (i + 1) % n;
                nx += (pts[i].Y - pts[j].Y) * (pts[i].Z + pts[j].Z);
                ny += (pts[i].Z - pts[j].Z) * (pts[i].X + pts[j].X);
                nz += (pts[i].X - pts[j].X) * (pts[i].Y + pts[j].Y);
            }

            return new TSG.Vector(nx, ny, nz);
        }
    }
}



