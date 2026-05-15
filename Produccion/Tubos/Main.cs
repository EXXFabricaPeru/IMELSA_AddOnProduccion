using EXX_AddonProduccion.App;
using EXX_AddonProduccion.Entities;
using Microsoft.Win32;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EXX_AddonProduccion.Produccion.Tubos
{
    public class Main
    {
        #region Control Formulario
        private static double Totalizado = 0;
        private static int ncount = -1, det2LastRow;

        public static void LoadForm(ref Form oForm)
        {
            try
            {
                SAPbouiCOM.Matrix oListaPT = (SAPbouiCOM.Matrix)oForm.Items.Item("1_U_G").Specific;

                BuildCFLProductoTerminado(oForm);

                Globals.Query = Properties.Resources.ObtenerUnidadesMedida;
                Globals.LlenarComboMatrix(oListaPT, "Unit", Globals.Query, false, "");

            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                oForm.Freeze(false);
            }
        }

        public static void FormMode(MenuEvent pVal, ref Form oForm)
        {

        }

        public static void FormOK(MenuEvent pVal, ref Form oForm)
        {

        }

        private static void BuildCFLProductoTerminado(Form oForm)
        {
            SAPbouiCOM.ChooseFromList oCFL_BP;
            oCFL_BP = oForm.ChooseFromLists.Item("CFL_0");

            SAPbouiCOM.Conditions oCons;
            SAPbouiCOM.Condition oCon;

            oCons = oCFL_BP.GetConditions();
            oCon = oCons.Add();
            oCon.Alias = "InvntITem";
            oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
            oCon.CondVal = "Y";

            oCon.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;

            oCon = oCons.Add();
            oCon.Alias = "U_EXX_PRD_TIPART";
            oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
            oCon.CondVal = "3";

            oCon.Relationship = SAPbouiCOM.BoConditionRelationship.cr_AND;

            oCon = oCons.Add();
            oCon.Alias = "TreeType";
            oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
            oCon.CondVal = "P";

            oCFL_BP.SetConditions(oCons);
        }

        public static void CFLItemCode(ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.ActionSuccess)
                {
                    SAPbouiCOM.IChooseFromListEvent oCFLEvento = (SAPbouiCOM.IChooseFromListEvent)pVal;
                    string sCFL_ID = oCFLEvento.ChooseFromListUID;
                    SAPbouiCOM.ChooseFromList oCFL = oForm.ChooseFromLists.Item(sCFL_ID);
                    SAPbouiCOM.DataTable oDataTable = oCFLEvento.SelectedObjects;
                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO");

                    if (oDataTable != null)
                    {
                        oDataSource.SetValue("U_ItemCode", 0, oDataTable.GetValue("ItemCode", 0).ToString());
                        oDataSource.SetValue("U_ItemName", 0, oDataTable.GetValue("ItemName", 0).ToString());
                        oDataSource.SetValue("U_Density", 0, oDataTable.GetValue("U_EXX_PRD_ESP", 0).ToString());
                        oDataSource.SetValue("U_Yield", 0, oDataTable.GetValue("U_EXX_PRD_REND", 0).ToString());
                        oDataSource.SetValue("U_Type", 0, oDataTable.GetValue("U_EXX_PRD_TIPO", 0).ToString());
                        oDataSource.SetValue("U_Shape", 0, oDataTable.GetValue("U_EXX_PRD_FORMA", 0).ToString());
                        oDataSource.SetValue("U_Dimension", 0, oDataTable.GetValue("U_EXX_PRD_DIM", 0).ToString());
                        oDataSource.SetValue("U_Develop", 0, oDataTable.GetValue("U_EXX_PRD_DES", 0).ToString());
                        oDataSource.SetValue("U_Length", 0, oDataTable.GetValue("U_EXX_PRD_LAR", 0).ToString());
                        oDataSource.SetValue("U_UWeight", 0, oDataTable.GetValue("IWeight1", 0).ToString());
                        oDataSource.SetValue("U_Unit", 0, oDataTable.GetValue("InvntryUom", 0).ToString());
                        oDataSource.SetValue("U_Weight", 0, "0.00");
                    }
                }
            }
            catch (Exception ex)
            {
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                GC.Collect();
                oForm.Freeze(false);
            }
        }

        public static void CFLWhsCode(ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.ActionSuccess)
                {
                    SAPbouiCOM.IChooseFromListEvent oCFLEvento = (SAPbouiCOM.IChooseFromListEvent)pVal;
                    string sCFL_ID = oCFLEvento.ChooseFromListUID;
                    SAPbouiCOM.ChooseFromList oCFL = oForm.ChooseFromLists.Item(sCFL_ID);
                    SAPbouiCOM.DataTable oDataTable = oCFLEvento.SelectedObjects;
                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO");

                    if (oDataTable != null)
                    {
                        if (pVal.ItemUID == "WhsCode")
                        {
                            oDataSource.SetValue("U_WhsCode", 0, oDataTable.GetValue("WhsCode", 0).ToString());
                            oDataSource.SetValue("U_WhsName", 0, oDataTable.GetValue("WhsName", 0).ToString());
                        }
                        else
                        {
                            oDataSource.SetValue("U_WhsCode2", 0, oDataTable.GetValue("WhsCode", 0).ToString());
                            oDataSource.SetValue("U_WhsName2", 0, oDataTable.GetValue("WhsName", 0).ToString());
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                GC.Collect();
                oForm.Freeze(false);
            }
        }

        public static void CambiarModoCorte(ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.ActionSuccess)
                {
                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO");
                    SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("1_U_G").Specific;
                    oDataSource.SetValue("U_Quantity", 0, "0");
                    //if (oDataSource.GetValue("U_MCorte", 0).ToString() == "0")
                    //    oMatrix.Columns.Item("Quantity").Editable = true;
                    //else
                    //    oMatrix.Columns.Item("Quantity").Editable = false;

                    oMatrix.Clear();
                }
            }
            catch (Exception ex)
            {
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                GC.Collect();
                oForm.Freeze(false);
            }
        }
        #endregion

        #region Controles
        public static void ValidarRegistro(ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.BeforeAction && oForm.Mode == BoFormMode.fm_ADD_MODE)
                {
                    oForm.Freeze(true);
                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO");
                    SAPbouiCOM.DBDataSource oDataSource1 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO1");
                    SAPbouiCOM.DBDataSource oDataSource2 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO2");
                    SAPbouiCOM.Matrix oMateriaPrima = (SAPbouiCOM.Matrix)oForm.Items.Item("0_U_G").Specific;

                    SAPbouiCOM.Matrix oListaMP = (SAPbouiCOM.Matrix)oForm.Items.Item("0_U_G").Specific;
                    SAPbouiCOM.Matrix oListaPiezas = (SAPbouiCOM.Matrix)oForm.Items.Item("1_U_G").Specific;

                    string Almacen = oDataSource.GetValue("U_WhsCode", 0);
                    double totalMP = Convert.ToDouble(oDataSource.GetValue("U_Weight", 0));
                    //double totalPT = Convert.ToDouble(oDataSource.GetValue("U_UWeight", 0)) * Convert.ToDouble(((SAPbouiCOM.EditText)oListaPiezas.Columns.Item("Quantity").Cells.Item(0).Specific).Value);
                    //if (totalPT > totalMP) throw new Exception("El peso de las tubos excede al de la materia prima.");

                    for (int i = 0; i < oDataSource1.Size; i++)
                    {
                        bool seleccionado = ((SAPbouiCOM.CheckBox)oMateriaPrima.Columns.Item("Estado").Cells.Item(i + 1).Specific).Checked;
                        //string Marcado = oDataSource1.GetValue("U_Estado", i);
                        if (seleccionado)
                        {
                            OITM mp = new OITM();
                            mp.ItemCode = oDataSource1.GetValue("U_ItemCode", i);
                            mp.ItemName = oDataSource1.GetValue("U_ItemName", i);
                            mp.Batch = oDataSource1.GetValue("U_BatchNumber", i);
                            mp.Weight = Convert.ToDouble(((SAPbouiCOM.EditText)oMateriaPrima.Columns.Item("Weight").Cells.Item(i + 1).Specific).Value);

                            Globals.Query = Properties.Resources.ObtenerStockRealTubos;
                            Globals.Query = string.Format(Globals.Query, Almacen, mp.Batch, mp.ItemCode);
                            Globals.RunQuery(Globals.Query);
                            Globals.oRec.MoveFirst();
                            double stockReal = Convert.ToDouble(Globals.oRec.Fields.Item("StockLote").Value.ToString());
                            Globals.Release(Globals.oRec);

                            if (stockReal < totalMP) throw new Exception($"El lote {mp.Batch} solo cuenta con {stockReal} de stock, es posible que tenga stock comprometido en otra producción.");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                GC.Collect();
                oForm.Freeze(false);
            }
        }

        public static void ListarLotesMP(ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.BeforeAction && oForm.Mode == BoFormMode.fm_ADD_MODE)
                {
                    oForm.Freeze(true);
                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO");
                    SAPbouiCOM.DBDataSource oDataSource1 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO1");

                    SAPbouiCOM.Matrix oListaMP = (SAPbouiCOM.Matrix)oForm.Items.Item("0_U_G").Specific;
                    SAPbouiCOM.DataTable dt0 = oForm.DataSources.DataTables.Item("DT_0");

                    string ItemCode = oDataSource.GetValue("U_ItemCode", 0);
                    string WhsCode = oDataSource.GetValue("U_WhsCode", 0);

                    if (string.IsNullOrEmpty(ItemCode)) throw new Exception("Debe seleccionar un código de materia prima");
                    if (string.IsNullOrEmpty(WhsCode)) throw new Exception("Debe seleccionar un código de almacén");

                    #region Lista Lotes MP

                    string query = Properties.Resources.ObtenerLotesFlejes;
                    query = string.Format(query, ItemCode, WhsCode);
                    oListaMP.Clear();
                    dt0.Rows.Clear();
                    dt0.ExecuteQuery(query);
                    int indice = oListaMP.RowCount;
                    for (int i = 0; i < dt0.Rows.Count; i++)
                    {
                        if (i > 0) oListaMP.AddRow();
                        oListaMP.FlushToDataSource();
                        oDataSource1.SetValue("U_Estado", indice, dt0.GetValue("Estado", i).ToString());
                        oDataSource1.SetValue("U_ItemCode", indice, dt0.GetValue("ItemCode", i).ToString());
                        oDataSource1.SetValue("U_ItemName", indice, dt0.GetValue("ItemName", i).ToString());
                        oDataSource1.SetValue("U_WhsCode", indice, dt0.GetValue("WhsCode", i).ToString());
                        oDataSource1.SetValue("U_BatchNumber", indice, dt0.GetValue("BatchNum", i).ToString());
                        oDataSource1.SetValue("U_WeightStock", indice, dt0.GetValue("WeightStoc", i).ToString());
                        oDataSource1.SetValue("U_Weight", indice, dt0.GetValue("Weight", i).ToString());
                        //oDataSource1.SetValue("U_Unit", indice, dt0.GetValue("Unit", i).ToString());
                        oListaMP.LoadFromDataSource();
                        indice++;
                    }
                    oListaMP.AutoResizeColumns();
                    Totalizado = 0;
                    SAPbouiCOM.EditText oTotal = (SAPbouiCOM.EditText)oForm.Items.Item("Weight").Specific;
                    oTotal.Value = Totalizado.ToString("N" + Globals.CtdDec);
                    dt0.Rows.Clear();
                    #endregion
                }
            }
            catch (Exception ex)
            {
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                GC.Collect();
                oForm.Freeze(false);
            }
        }

        public static void ControlLotesIP(ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.ActionSuccess && oForm.Mode == BoFormMode.fm_ADD_MODE)
                {
                    SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item(pVal.ItemUID).Specific;
                    bool GridEnabled = oMatrix.Item.Enabled;
                    if (pVal.ColUID == "Estado" & GridEnabled)
                    {
                        if (pVal.Row <= oMatrix.RowCount && pVal.Row != 0)
                        {
                            SAPbouiCOM.CheckBox oCheckBox = (SAPbouiCOM.CheckBox)oMatrix.Columns.Item(pVal.ColUID).Cells.Item(pVal.Row).Specific;
                            bool value = (oCheckBox.Checked);
                            if (pVal.Modifiers == SAPbouiCOM.BoModifiersEnum.mt_SHIFT & det2LastRow != 0)
                            {
                                if (pVal.Row > det2LastRow)
                                {
                                    for (int i = det2LastRow; i <= pVal.Row; i++)
                                    {
                                        oMatrix.SelectRow(i, value, value);
                                    }
                                }
                                else
                                {
                                    for (int i = pVal.Row; i <= det2LastRow; i++)
                                    {
                                        oMatrix.SelectRow(i, value, value);
                                    }
                                }
                            }
                            else
                            {
                                oMatrix.SelectRow(pVal.Row, value, value);
                            }
                            det2LastRow = pVal.Row;

                            SAPbouiCOM.EditText oCelda = (SAPbouiCOM.EditText)oMatrix.Columns.Item("WeightS").Cells.Item(pVal.Row).Specific;
                            SAPbouiCOM.EditText oCeldaUsar = (SAPbouiCOM.EditText)oMatrix.Columns.Item("Weight").Cells.Item(pVal.Row).Specific;
                            double dImporte = Convert.ToDouble(oCelda.Value);
                            double dImporteUsar = Convert.ToDouble(string.IsNullOrEmpty(oCeldaUsar.Value) ? "0" : oCeldaUsar.Value);
                            if (value)
                            {
                                if (dImporteUsar > 0)
                                    Totalizado += dImporteUsar;
                                else
                                {
                                    oCeldaUsar.Value = dImporte.ToString("N" + Globals.CtdDec);
                                    Totalizado += dImporte;
                                }
                            }
                            else
                            {
                                oCeldaUsar.Value = "0.00";
                                Totalizado -= dImporteUsar;
                            }

                            SAPbouiCOM.EditText oTotal = (SAPbouiCOM.EditText)oForm.Items.Item("Weight").Specific;
                            oTotal.Value = Totalizado.ToString("N" + Globals.CtdDec);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                GC.Collect();
                oForm.Freeze(false);
            }
        }

        public static void ControlLotesLF(ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.ActionSuccess)
                {
                    SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item(pVal.ItemUID).Specific;
                    bool GridEnabled = oMatrix.Item.Enabled;
                    SAPbouiCOM.CheckBox oCheck = null;
                    SAPbouiCOM.EditText oCampo = null;
                    if (pVal.ColUID == "Weight" & GridEnabled)
                    {
                        oCheck = (SAPbouiCOM.CheckBox)oMatrix.Columns.Item("Estado").Cells.Item(pVal.Row).Specific;
                        oCampo = (SAPbouiCOM.EditText)oMatrix.Columns.Item("WeightS").Cells.Item(pVal.Row).Specific;
                        double saldo = Convert.ToDouble(oCampo.Value);
                        oCampo = (SAPbouiCOM.EditText)oMatrix.Columns.Item(pVal.ColUID).Cells.Item(pVal.Row).Specific;
                        double modificado = Convert.ToDouble(oCampo.Value);

                        if (oCheck.Checked)
                        {
                            if (modificado > saldo || modificado <= 0) { oCampo = (SAPbouiCOM.EditText)oMatrix.Columns.Item(pVal.ColUID).Cells.Item(pVal.Row).Specific; oCampo.Value = saldo.ToString(); }
                            if (modificado <= 0) throw new Exception("La cantidad a usar no puede ser cero o negativo.");
                        }
                        else
                        {

                        }

                        oCampo = (SAPbouiCOM.EditText)oMatrix.Columns.Item("WeightS").Cells.Item(pVal.Row).Specific;
                        double montoant = Convert.ToDouble(oCampo.Value.ToString());
                        if (oCheck.Checked) Totalizado = Totalizado - montoant + modificado;
                        oCampo.Value = modificado.ToString();

                        oCampo = (SAPbouiCOM.EditText)oForm.Items.Item("Weight").Specific;
                        oCampo.Value = Totalizado.ToString("N" + Globals.CtdDec);
                    }
                }
            }
            catch (Exception ex)
            {
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                GC.Collect();
                oForm.Freeze(false);
            }
        }
        #endregion

        #region Procesar Cortes
        public static void ProyectarProduccion(ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.BeforeAction && oForm.Mode == BoFormMode.fm_ADD_MODE)
                {
                    SAPbouiCOM.Matrix oMateriaPrima = (SAPbouiCOM.Matrix)oForm.Items.Item("0_U_G").Specific;
                    SAPbouiCOM.Matrix oProductoTerminado = (SAPbouiCOM.Matrix)oForm.Items.Item("1_U_G").Specific;
                    List<OITM> MateriaPrima = new List<OITM>();
                    List<OITM> ProductoTerminado = new List<OITM>();

                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO");
                    SAPbouiCOM.DBDataSource oDataSource1 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO1");
                    SAPbouiCOM.DBDataSource oDataSource2 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO2");

                    string DocEntry = oDataSource.GetValue("DocEntry", 0);
                    string Date = oDataSource.GetValue("U_Date", 0);
                    string Modo = oDataSource.GetValue("U_MCorte", 0);
                    int cantidad = Convert.ToInt32(oDataSource.GetValue("U_Quantity", 0));
                    double pesoUnit = Convert.ToDouble(oDataSource.GetValue("U_UWeight", 0));
                    double rendimiento = Convert.ToDouble(oDataSource.GetValue("U_Yield", 0));

                    if (string.IsNullOrEmpty(Date)) throw new Exception("Debe ingresar la fecha de producción");
                    if (Modo == "0" && cantidad <= 0) throw new Exception("Para el modo de proyeccción 'Usuario' debe ingresar una cantidad mayor a 0");
                    if (Modo == "0")
                    {
                        double totalMP = Convert.ToDouble(oDataSource.GetValue("U_Weight", 0)) * 1000 * (1 + Math.Abs(1 - rendimiento));
                        double totalPT = Convert.ToDouble(oDataSource.GetValue("U_UWeight", 0)) * Convert.ToDouble(oDataSource.GetValue("U_Quantity", 0));
                        if (totalPT > totalMP) throw new Exception("El peso de los tubos excede al de la materia prima.");
                    }

                    SAPbouiCOM.Folder oFolder = (SAPbouiCOM.Folder)oForm.Items.Item("1_U_FD").Specific;
                    oFolder.Select();

                    for (int i = 0; i < oDataSource1.Size; i++)
                    {
                        bool seleccionado = ((SAPbouiCOM.CheckBox)oMateriaPrima.Columns.Item("Estado").Cells.Item(i + 1).Specific).Checked;
                        if (seleccionado)
                        {
                            OITM mp = new OITM();
                            mp.ItemCode = oDataSource1.GetValue("U_ItemCode", i);
                            mp.ItemName = oDataSource1.GetValue("U_ItemName", i);
                            mp.Batch = oDataSource1.GetValue("U_BatchNumber", i);
                            mp.Weight = Convert.ToDouble(((SAPbouiCOM.EditText)oMateriaPrima.Columns.Item("Weight").Cells.Item(i + 1).Specific).Value);
                            MateriaPrima.Add(mp);
                        }
                    }

                    if (MateriaPrima.Count == 0) throw new Exception("Debe seleccionar al menos un lote de materia prima.");
                    Globals.InformationMessage("Calculando cantidad de tubos, por favor espere...");
                    oForm.Freeze(true);

                    Globals.Query = $"SELECT IFNULL(\"U_EXX_PRD_TIPO\", '') \"U_EXX_PRD_TIPO\",  IFNULL(\"U_EXX_PRD_FORMA\", '') \"U_EXX_PRD_FORMA\", IFNULL(\"U_EXX_PRD_ESP\", 0) \"U_EXX_PRD_ESP\" FROM OITM WHERE \"ItemCode\" = '{oDataSource.GetValue("U_ItemCode", 0)}'";
                    Globals.RunQuery(Globals.Query);
                    Globals.oRec.MoveFirst();
                    string TipoMat = Globals.oRec.Fields.Item("U_EXX_PRD_TIPO").Value.ToString();
                    string Forma = Globals.oRec.Fields.Item("U_EXX_PRD_FORMA").Value.ToString();
                    string Espesor = Convert.ToDouble(Globals.oRec.Fields.Item("U_EXX_PRD_ESP").Value.ToString()).ToString("F2");
                    Globals.Release(Globals.oRec);

                    OITM pt = new OITM();
                    pt.ItemCode = oDataSource.GetValue("U_ItemCode", 0);
                    pt.ItemName = oDataSource.GetValue("U_ItemName", 0);
                    pt.Perform = Convert.ToDouble(oDataSource.GetValue("U_Yield", 0));
                    pt.WhsCode = oDataSource.GetValue("U_WhsCode", 0);
                    pt.Batch = $"{TipoMat}_{Forma}_{Espesor}";
                    pt.Unit = oDataSource.GetValue("U_Unit", 0);
                    pt.Weight = Convert.ToDouble(oDataSource.GetValue("U_UWeight", 0));
                    pt.Piezas = Modo == "0" ? cantidad : Convert.ToInt32(MateriaPrima.Sum(x => x.Weight) * 1000 * pt.Perform / pt.Weight);
                    ProductoTerminado.Add(pt);

                    //Obtiene merma
                    Globals.Query = Properties.Resources.ObtenerListaMerma;
                    Globals.Query = string.Format(Globals.Query, pt.ItemCode);
                    Globals.RunQuery(Globals.Query);
                    Globals.oRec.MoveFirst();

                    double TotalTeorico = MateriaPrima.Sum(x => x.Weight) * rendimiento * 1000;
                    double TotalReal = pt.Piezas * pt.Weight;
                    double TotalMerma = Math.Abs(TotalReal - TotalTeorico);
                    double TotalRendMerma = 0;

                    while (!(Globals.oRec.EoF))
                    {
                        pt = new OITM();
                        pt.ItemCode = Globals.oRec.Fields.Item("ItemCode").Value.ToString();
                        pt.ItemName = Globals.oRec.Fields.Item("ItemName").Value.ToString();
                        pt.Perform = Convert.ToDouble(Globals.oRec.Fields.Item("U_EXX_PRD_REND").Value.ToString());
                        pt.WhsCode = oDataSource.GetValue("U_WhsCode", 0);
                        pt.Batch = Globals.oRec.Fields.Item("FrgnName").Value.ToString();
                        pt.Unit = Globals.oRec.Fields.Item("InvntryUom").Value.ToString();
                        //pt.Weight = Math.Round(MateriaPrima.Sum(x => x.Weight) * pt.Perform, Globals.CtdDec, MidpointRounding.AwayFromZero);
                        pt.Weight = 0; // Math.Abs((ProductoTerminado[0].Piezas * pesoUnit) - (MateriaPrima.Sum(x => x.Weight) * rendimiento));
                        pt.Piezas = 1;
                        TotalRendMerma += pt.Perform;
                        ProductoTerminado.Add(pt);
                        Globals.oRec.MoveNext();
                    }

                    ProductoTerminado.ForEach(x =>
                    {
                        if (x.ItemCode != ProductoTerminado[0].ItemCode)
                            x.Weight = Math.Round(x.Perform / TotalRendMerma * TotalMerma /1000, Globals.CtdDec, MidpointRounding.AwayFromZero);
                    });

                    oProductoTerminado.Clear();
                    int indice = 0;
                    for (int i = 0; i < ProductoTerminado.Count; i++)
                    {
                        if (indice > 0) oProductoTerminado.AddRow();
                        oProductoTerminado.FlushToDataSource();

                        oDataSource2.SetValue("U_ItemCode", indice, ProductoTerminado[i].ItemCode);
                        oDataSource2.SetValue("U_ItemName", indice, ProductoTerminado[i].ItemName);
                        oDataSource2.SetValue("U_BatchNumber", indice, ProductoTerminado[i].Batch);
                        oDataSource2.SetValue("U_Perform", indice, ProductoTerminado[i].Perform.ToString("N" + Globals.CtdDec));
                        oDataSource2.SetValue("U_Unit", indice, ProductoTerminado[i].Unit);

                        if (i == 0) oDataSource2.SetValue("U_Quantity", indice, ProductoTerminado[i].Piezas.ToString("N" + Globals.CtdDec));
                        else oDataSource2.SetValue("U_Quantity", indice, ProductoTerminado[i].Weight.ToString("N" + Globals.CtdDec));
                        oProductoTerminado.LoadFromDataSource();
                        indice++;
                    }

                    oDataSource.SetValue("U_Quantity", 0, ProductoTerminado[0].Piezas.ToString());
                    oProductoTerminado.AutoResizeColumns();
                    Globals.SuccessMessage("La proyección de tubos ha culminado satisfactoriamente.");
                }
            }
            catch (Exception ex)
            {
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                Globals.Release(Globals.oRec);
                GC.Collect();
                oForm.Freeze(false);
            }
        }
        #endregion

        #region Generar Ordenes de fabricacion
        public static void GenerarFabricacion(ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (oForm.Mode != BoFormMode.fm_OK_MODE) throw new Exception("Para generar la producción primero debe crear el registro.");
                if (oForm.Mode == BoFormMode.fm_OK_MODE && pVal.BeforeAction)
                {
                    SAPbouiCOM.Matrix mMateriaPrima = (SAPbouiCOM.Matrix)oForm.Items.Item("0_U_G").Specific;
                    List<OITM> oMateriaPrima = new List<OITM>();
                    List<OITM> oProductosTerminados = new List<OITM>();

                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO");
                    SAPbouiCOM.DBDataSource oDataSource1 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO1");
                    SAPbouiCOM.DBDataSource oDataSource2 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_TUBO2");

                    string DocEntry = oDataSource.GetValue("DocEntry", 0);
                    string WhsCode = oDataSource.GetValue("U_WhsCode", 0);
                    string WhsCodeR = oDataSource.GetValue("U_WhsCode2", 0);
                    DateTime Fecha = Globals.convertStringToDateFormatB1(oDataSource.GetValue("U_Date", 0), "yyyyMMdd");

                    if (oDataSource2.Size == 0 || Convert.ToDouble(oDataSource2.GetValue("U_Quantity", 0)) <= 0) throw new Exception("Primero debe presionar el botón 'Proyectar'.");

                    for (int i = 0; i < oDataSource1.Size; i++)
                    {
                        bool seleccionado = ((SAPbouiCOM.CheckBox)mMateriaPrima.Columns.Item("Estado").Cells.Item(i + 1).Specific).Checked;
                        if (seleccionado)
                        {
                            OITM mp = new OITM();
                            mp.ItemCode = oDataSource1.GetValue("U_ItemCode", i);
                            mp.ItemName = oDataSource1.GetValue("U_ItemName", i);
                            mp.WhsCode = oDataSource1.GetValue("U_WhsCode", i); ;
                            mp.Batch = oDataSource1.GetValue("U_BatchNumber", i);
                            mp.Weight = Convert.ToDouble(((SAPbouiCOM.EditText)mMateriaPrima.Columns.Item("Weight").Cells.Item(i + 1).Specific).Value);
                            oMateriaPrima.Add(mp);
                        }
                    }

                    for (int i = 0; i < oDataSource2.Size; i++)
                    {
                        OITM pt = new OITM();
                        pt.ItemCode = oDataSource2.GetValue("U_ItemCode", i);
                        pt.ItemName = oDataSource2.GetValue("U_ItemName", i);
                        pt.Batch = oDataSource2.GetValue("U_BatchNumber", i);
                        pt.WhsCode = WhsCodeR;
                        pt.Quantity = Convert.ToDouble(oDataSource2.GetValue("U_Quantity", i));
                        pt.Perform = Convert.ToDouble(oDataSource2.GetValue("U_Perform", i));
                        pt.Weight = Math.Round((oMateriaPrima.Sum(x => x.Weight) * pt.Perform), Globals.CtdDec, MidpointRounding.AwayFromZero);
                        oProductosTerminados.Add(pt);
                    }

                    Globals.InformationMessage("Generando orden de producción, por favor espere...");
                    oForm.Freeze(true);

                    Globals.StartTransaction();
                    oProductosTerminados[0].DocEntry = CrearOrdenProduccion(oProductosTerminados, oMateriaPrima, Fecha);
                    ActualizarOrdenProduccion(oProductosTerminados[0], SAPbobsCOM.BoProductionOrderStatusEnum.boposReleased);
                    CrearEmisionProduccion(oProductosTerminados, oMateriaPrima, Fecha);
                    CrearReciboProduccion(oProductosTerminados, Fecha);
                    ActualizarOrdenProduccion(oProductosTerminados[0], SAPbobsCOM.BoProductionOrderStatusEnum.boposClosed);

                    ActualizarUDOTubos(DocEntry, oProductosTerminados[0]);
                    CerrarUDOTubos(DocEntry);
                    Globals.CommitTransaction();

                    if (Globals.SBO_Application.Menus.Item("1304").Enabled)
                        Globals.SBO_Application.Menus.Item("1304").Activate();//Actualizar registro en pantalla

                }
            }
            catch (Exception ex)
            {
                if (Globals.InTransaction()) Globals.RollBackTransaction();
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                GC.Collect();
                oForm.Freeze(false);
            }
        }

        public static int CrearOrdenProduccion(List<OITM> productoTeminado, List<OITM> MateriaPrima, DateTime Fecha)
        {
            SAPbobsCOM.ProductionOrders oPO = (SAPbobsCOM.ProductionOrders)Globals.oCompany.GetBusinessObject(BoObjectTypes.oProductionOrders);
            try
            {
                oPO.ItemNo = productoTeminado[0].ItemCode;
                oPO.Warehouse = productoTeminado[0].WhsCode;
                oPO.PostingDate = Fecha;
                oPO.StartDate = Fecha;
                oPO.DueDate = Fecha;

                oPO.ProductionOrderType = BoProductionOrderTypeEnum.bopotSpecial;
                oPO.ProductionOrderStatus = BoProductionOrderStatusEnum.boposPlanned;
                oPO.PlannedQuantity = productoTeminado[0].Quantity;

                oPO.Lines.ItemNo = MateriaPrima[0].ItemCode;
                oPO.Lines.ItemType = ProductionItemType.pit_Item;
                oPO.Lines.PlannedQuantity = MateriaPrima.Sum(x => x.Weight);
                oPO.Lines.Warehouse = MateriaPrima[0].WhsCode;
                oPO.Lines.Add();

                for (int i = 1; i < productoTeminado.Count; i++)
                {
                    oPO.Lines.ItemType = ProductionItemType.pit_Item;
                    oPO.Lines.ItemNo = productoTeminado[i].ItemCode;
                    oPO.Lines.PlannedQuantity = productoTeminado[i].Quantity * -1;
                    oPO.Lines.Warehouse = productoTeminado[i].WhsCode;
                    oPO.Lines.Add();
                }

                //Obtener lista de recursos
                Globals.Query = Properties.Resources.ObtenerListaRecursos;
                Globals.Query = string.Format(Globals.Query, productoTeminado[0].ItemCode);
                Globals.RunQuery(Globals.Query);
                Globals.oRec.MoveFirst();

                while (!(Globals.oRec.EoF))
                {
                    oPO.Lines.ItemType = ProductionItemType.pit_Resource;
                    oPO.Lines.ItemNo = Globals.oRec.Fields.Item("VisResCode").Value.ToString();
                    oPO.Lines.BaseQuantity = 1;
                    oPO.Lines.Warehouse = MateriaPrima[0].WhsCode;
                    oPO.Lines.Add();
                    Globals.oRec.MoveNext();
                }

                int retVal = oPO.Add();
                if (retVal == 0)
                    return Convert.ToInt32(Globals.oCompany.GetNewObjectKey());
                else
                    throw new Exception(Globals.oCompany.GetLastErrorCode() + ": " + Globals.oCompany.GetLastErrorDescription());
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                Globals.Release(oPO);
                Globals.Release(Globals.oRec);
            }
        }

        public static void ActualizarOrdenProduccion(OITM productoTerminado, BoProductionOrderStatusEnum Estado)
        {
            SAPbobsCOM.ProductionOrders oPO = (SAPbobsCOM.ProductionOrders)Globals.oCompany.GetBusinessObject(BoObjectTypes.oProductionOrders);
            try
            {
                oPO.GetByKey(productoTerminado.DocEntry);

                if (Estado == SAPbobsCOM.BoProductionOrderStatusEnum.boposClosed)
                    oPO.ClosingDate = oPO.StartDate;

                oPO.ProductionOrderStatus = Estado;

                int retVal = oPO.Update();
                if (retVal != 0)
                    throw new Exception(Globals.oCompany.GetLastErrorCode() + ": " + Globals.oCompany.GetLastErrorDescription());
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                Globals.Release(oPO);
            }
        }

        public static void CrearEmisionProduccion(List<OITM> productoTerminado, List<OITM> materiaPrima, DateTime Fecha)
        {
            SAPbobsCOM.Documents OIGE = (SAPbobsCOM.Documents)Globals.oCompany.GetBusinessObject(BoObjectTypes.oInventoryGenExit);
            try
            {
                OIGE.DocDate = Fecha;
                OIGE.JournalMemo = "Emisión para producción";

                OIGE.Lines.SetCurrentLine(0);
                OIGE.Lines.BaseType = 202;
                OIGE.Lines.BaseEntry = productoTerminado[0].DocEntry;
                OIGE.Lines.BaseLine = 0;
                OIGE.Lines.Quantity = materiaPrima.Sum(x => x.Weight);
                OIGE.Lines.WarehouseCode = materiaPrima[0].WhsCode;

                //AGREGA LOTES
                for (int i = 0; i < materiaPrima.Count; i++)
                {
                    OIGE.Lines.BatchNumbers.BatchNumber = materiaPrima[i].Batch;
                    OIGE.Lines.BatchNumbers.Quantity = materiaPrima[i].Weight;
                    OIGE.Lines.BatchNumbers.BaseLineNumber = 0;
                    OIGE.Lines.BatchNumbers.Add();
                }
                OIGE.Lines.Add();

                int retVal = OIGE.Add();
                if (retVal != 0)
                    throw new Exception(Globals.oCompany.GetLastErrorCode() + ": " + Globals.oCompany.GetLastErrorDescription());
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                Globals.Release(OIGE);
            }
        }

        public static void CrearReciboProduccion2(List<OITM> productoTerminado, DateTime Fecha)
        {
            SAPbobsCOM.Documents OIGN = (SAPbobsCOM.Documents)Globals.oCompany.GetBusinessObject(BoObjectTypes.oInventoryGenEntry);
            try
            {
                OIGN.GetByKey(34);
                OIGN.SaveXML(@"C:\EXXIS_DEV\oign.xml");
                Globals.Release(OIGN);

                OIGN = (SAPbobsCOM.Documents)Globals.oCompany.GetBusinessObject(BoObjectTypes.oInventoryGenEntry);
                OIGN.DocDate = Fecha;
                OIGN.JournalMemo = "Recibo de producción";

                for (int i = 0; i < productoTerminado.Count; i++)
                {
                    OIGN.Lines.BaseType = (int)BoObjectTypes.oProductionOrders;
                    if (i == 0) OIGN.Lines.TransactionType = BoTransactionTypeEnum.botrntComplete;
                    OIGN.Lines.BaseEntry = productoTerminado[0].DocEntry;
                    if (i > 0) OIGN.Lines.BaseLine = i;
                    OIGN.Lines.Quantity = productoTerminado[i].Quantity;
                    OIGN.Lines.WarehouseCode = productoTerminado[0].WhsCode;

                    //AGREGA LOTES
                    if (!string.IsNullOrEmpty(productoTerminado[i].Batch))
                    {
                        OIGN.Lines.BatchNumbers.BatchNumber = productoTerminado[i].Batch;
                        OIGN.Lines.BatchNumbers.Quantity = productoTerminado[i].Quantity;
                        OIGN.Lines.BatchNumbers.Add();
                    }
                    OIGN.Lines.Add();
                }

                int retVal = OIGN.Add();
                if (retVal != 0)
                    throw new Exception(Globals.oCompany.GetLastErrorCode() + ": " + Globals.oCompany.GetLastErrorDescription());
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                Globals.Release(OIGN);
            }
        }

        public static void CrearReciboProduccion(List<OITM> pruductoTerminado, DateTime Fecha)
        {
            SAPbobsCOM.Documents OIGN = (SAPbobsCOM.Documents)Globals.oCompany.GetBusinessObject(BoObjectTypes.oInventoryGenEntry);
            try
            {
                OIGN.DocDate = Fecha;
                OIGN.JournalMemo = "Recibo de producción";

                //for (int i = 0; i < pruductoTerminado.Count; i++)
                for (int i = 0; i < 1; i++)
                {
                    OIGN.Lines.SetCurrentLine(i);
                    if (i == 0)
                    {
                        OIGN.Lines.BaseType = (int)BoObjectTypes.oProductionOrders;
                        OIGN.Lines.BaseEntry = pruductoTerminado[0].DocEntry;
                        OIGN.Lines.TransactionType = BoTransactionTypeEnum.botrntComplete;
                        OIGN.Lines.Quantity = pruductoTerminado[i].Quantity;
                        //AGREGA LOTES
                        if (!string.IsNullOrEmpty(pruductoTerminado[i].Batch))
                        {
                            OIGN.Lines.BatchNumbers.BatchNumber = pruductoTerminado[i].Batch;
                            OIGN.Lines.BatchNumbers.Quantity = pruductoTerminado[i].Quantity;
                            OIGN.Lines.BatchNumbers.Add();
                        }
                    }
                    else
                    {
                        //OIGN.Lines.BaseType = (int)BoObjectTypes.oProductionOrders;
                        //OIGN.Lines.BaseEntry = pruductoTerminado[0].DocEntry;
                        OIGN.Lines.ItemCode = pruductoTerminado[i].ItemCode;
                        //OIGN.Lines.BaseLine = i; 
                        OIGN.Lines.Quantity = pruductoTerminado[i].Quantity;
                    }

                    OIGN.Lines.WarehouseCode = pruductoTerminado[0].WhsCode;
                    OIGN.Lines.Add();
                }

                //Agregar subproductos

                int retVal = OIGN.Add();
                if (retVal != 0)
                    throw new Exception(Globals.oCompany.GetLastErrorCode() + ": " + Globals.oCompany.GetLastErrorDescription());
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                Globals.Release(OIGN);
            }
        }

        public static SAPbobsCOM.CompanyService oCmpSrv;
        public static SAPbobsCOM.GeneralService oGeneralService;
        public static SAPbobsCOM.GeneralDataParams oGeneralParams;
        public static SAPbobsCOM.GeneralData oGeneralData;
        public static SAPbobsCOM.GeneralData oChild;
        public static SAPbobsCOM.GeneralDataCollection oChildren;

        public static bool ActualizarUDOTubos(string DocEntry, OITM productoTerminado)
        {
            try
            {
                oCmpSrv = Globals.oCompany.GetCompanyService();
                oGeneralService = oCmpSrv.GetGeneralService("EXX_PRD_TUBO"); // CCHICAC
                oGeneralParams = (SAPbobsCOM.GeneralDataParams)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);

                oGeneralParams.SetProperty("DocEntry", DocEntry);
                oGeneralData = oGeneralService.GetByParams(oGeneralParams);
                oGeneralData.SetProperty("U_DocEntry", productoTerminado.DocEntry.ToString());

                oGeneralService.Update(oGeneralData);
                return true;
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                Globals.Release(oGeneralService);
                Globals.Release(oGeneralData);
                Globals.Release(oGeneralParams);
                Globals.Release(oCmpSrv);
            }
        }

        public static bool CerrarUDOTubos(string DocEntry)
        {
            try
            {
                oCmpSrv = Globals.oCompany.GetCompanyService();
                oGeneralService = oCmpSrv.GetGeneralService("EXX_PRD_TUBO"); // CCHICAC
                oGeneralParams = (SAPbobsCOM.GeneralDataParams)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);

                oGeneralParams.SetProperty("DocEntry", DocEntry);
                oGeneralService.Close(oGeneralParams);
                return true;
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                Globals.Release(oGeneralService);
                Globals.Release(oGeneralParams);
                Globals.Release(oCmpSrv);
            }
        }
        #endregion
    }
}
