using EXX_AddonProduccion.App;
using EXX_AddonProduccion.Entities;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Runtime.Remoting.Messaging;
using System.Text;
using System.Threading.Tasks;

namespace EXX_AddonProduccion.Produccion.Flejes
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
                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("2_U_G").Specific;
                BuildCFLMateriaPrima(oForm);
                SetColumnSum(oMatrix, "Weight");
                SetColumnSum(oMatrix, "Width");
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

        public static void SetColumnSum(SAPbouiCOM.Matrix oMatrix, string Columna)
        {
            oMatrix.Columns.Item(Columna).ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;
        }

        public static void FormMode(MenuEvent pVal, ref Form oForm)
        {

        }

        public static void FormOK(MenuEvent pVal, ref Form oForm)
        {

        }

        private static void BuildCFLMateriaPrima(Form oForm)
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
            oCon.CondVal = "1";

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
                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE");

                    if (oDataTable != null)
                    {
                        oDataSource.SetValue("U_ItemCode", 0, oDataTable.GetValue("ItemCode", 0).ToString());
                        oDataSource.SetValue("U_ItemName", 0, oDataTable.GetValue("ItemName", 0).ToString());
                        oDataSource.SetValue("U_Width", 0, oDataTable.GetValue("BWidth1", 0).ToString());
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
                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE");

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
                    oForm.Items.Item("3").Click(BoCellClickType.ct_Regular);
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
                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE");
                    SAPbouiCOM.DBDataSource oDataSource1 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE1");
                    SAPbouiCOM.DBDataSource oDataSource3 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE3");
                    SAPbouiCOM.Matrix oMateriaPrima = (SAPbouiCOM.Matrix)oForm.Items.Item("0_U_G").Specific;

                    SAPbouiCOM.Matrix oListaMP = (SAPbouiCOM.Matrix)oForm.Items.Item("0_U_G").Specific;
                    SAPbouiCOM.Matrix oListaPiezas = (SAPbouiCOM.Matrix)oForm.Items.Item("2_U_G").Specific;

                    string Almacen = oDataSource.GetValue("U_WhsCode", 0);
                    double totalMP = Convert.ToDouble(oDataSource.GetValue("U_Weight", 0));
                    double totalPT = Convert.ToDouble(oListaPiezas.Columns.Item("Weight").ColumnSetting.SumValue);

                    if (totalPT > totalMP) throw new Exception("El peso de los flejes excede al de la materia prima.");

                    for (int i = 0; i < oDataSource1.Size; i++)
                    {
                        bool seleccionado = ((SAPbouiCOM.CheckBox)oMateriaPrima.Columns.Item("Estado").Cells.Item(i + 1).Specific).Checked;
                        //string Marcado = oDataSource1.GetValue("U_Estado", i);
                        if (seleccionado)
                        {
                            OITM mp = new OITM();
                            mp.ItemCode = oDataSource1.GetValue("U_ItemCode", i);
                            mp.ItemName = oDataSource1.GetValue("U_ItemName", i);
                            mp.Width = Convert.ToDouble(oDataSource.GetValue("U_Width", 0));
                            mp.Batch = oDataSource1.GetValue("U_BatchNumber", i);
                            mp.Weight = Convert.ToDouble(((SAPbouiCOM.EditText)oMateriaPrima.Columns.Item("Weight").Cells.Item(i + 1).Specific).Value);

                            Globals.Query = Properties.Resources.ObtenerStockRealFlejes;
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
                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE");
                    SAPbouiCOM.DBDataSource oDataSource1 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE1");
                    SAPbouiCOM.DBDataSource oDataSource2 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE2");

                    SAPbouiCOM.Matrix oListaMP = (SAPbouiCOM.Matrix)oForm.Items.Item("0_U_G").Specific;
                    SAPbouiCOM.Matrix oListaPT = (SAPbouiCOM.Matrix)oForm.Items.Item("1_U_G").Specific;
                    SAPbouiCOM.Matrix oCortes = (SAPbouiCOM.Matrix)oForm.Items.Item("2_U_G").Specific;
                    SAPbouiCOM.DataTable dt0 = oForm.DataSources.DataTables.Item("DT_0");
                    SAPbouiCOM.DataTable dt1 = oForm.DataSources.DataTables.Item("DT_1");

                    oCortes.Clear();

                    string ItemCode = oDataSource.GetValue("U_ItemCode", 0);
                    string WhsCode = oDataSource.GetValue("U_WhsCode", 0);
                    string WhsCode2 = oDataSource.GetValue("U_WhsCode2", 0);

                    if (string.IsNullOrEmpty(ItemCode)) throw new Exception("Debe seleccionar un código de materia prima");
                    if (string.IsNullOrEmpty(WhsCode)) throw new Exception("Debe seleccionar un código de almacén de consumo");
                    if (string.IsNullOrEmpty(WhsCode2)) throw new Exception("Debe seleccionar un código de almacén de recepción");

                    #region Lista Lotes MP

                    string query = Properties.Resources.ObtenerLotesBobina;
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
                        oListaMP.LoadFromDataSource();
                        indice++;
                    }
                    oListaMP.AutoResizeColumns();
                    Totalizado = 0;
                    SAPbouiCOM.EditText oTotal = (SAPbouiCOM.EditText)oForm.Items.Item("Weight").Specific;
                    oTotal.Value = Totalizado.ToString("N" + Globals.CtdDec);
                    dt0.Rows.Clear();
                    #endregion

                    #region Lista Productos Terminados
                    query = Properties.Resources.ObtenerProductosTerminados;
                    query = string.Format(query, ItemCode, WhsCode);
                    oListaPT.Clear();
                    dt1.Rows.Clear();
                    dt1.ExecuteQuery(query);
                    indice = oListaPT.RowCount;
                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        if (i > 0) oListaPT.AddRow();
                        oListaPT.FlushToDataSource();
                        oDataSource2.SetValue("U_Estado", indice, dt1.GetValue("Marcar", i).ToString());
                        oDataSource2.SetValue("U_ItemCode", indice, dt1.GetValue("ItemCode", i).ToString());
                        oDataSource2.SetValue("U_ItemName", indice, dt1.GetValue("ItemName", i).ToString());
                        oDataSource2.SetValue("U_Width", indice, dt1.GetValue("Width", i).ToString());
                        oDataSource2.SetValue("U_Piezas", indice, dt1.GetValue("Piezas", i).ToString());
                        oListaPT.LoadFromDataSource();
                        indice++;
                    }
                    oListaPT.AutoResizeColumns();
                    dt1.Rows.Clear();
                    Globals.SuccessMessage("Lista de lotes cargada satisfactoriamente.");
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

                            SAPbouiCOM.EditText oCelda = (SAPbouiCOM.EditText)oMatrix.Columns.Item("WeightStoc").Cells.Item(pVal.Row).Specific;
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
                        oCampo = (SAPbouiCOM.EditText)oMatrix.Columns.Item("WeightStoc").Cells.Item(pVal.Row).Specific;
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

                        oCampo = (SAPbouiCOM.EditText)oMatrix.Columns.Item("WeightStoc").Cells.Item(pVal.Row).Specific;
                        double montoant = Convert.ToDouble(oCampo.Value.ToString());
                        if (oCheck.Checked) Totalizado = Totalizado - montoant + modificado;
                        //oCampo.Value = modificado.ToString();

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

        #region Procesar Cortes
        public static void ProyectarCorte(ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.BeforeAction && oForm.Mode == BoFormMode.fm_ADD_MODE)
                {
                    SAPbouiCOM.Matrix oMateriaPrima = (SAPbouiCOM.Matrix)oForm.Items.Item("0_U_G").Specific;
                    SAPbouiCOM.Matrix oProductoTerminado = (SAPbouiCOM.Matrix)oForm.Items.Item("1_U_G").Specific;
                    SAPbouiCOM.Matrix oCortes = (SAPbouiCOM.Matrix)oForm.Items.Item("2_U_G").Specific;
                    List<OITM> MateriaPrima = new List<OITM>();
                    List<OITM> ProductoTerminado = new List<OITM>();

                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE");
                    SAPbouiCOM.DBDataSource oDataSource1 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE1");
                    SAPbouiCOM.DBDataSource oDataSource2 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE2");
                    SAPbouiCOM.DBDataSource oDataSource3 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE3");

                    for (int i = 0; i < oDataSource1.Size; i++)
                    {
                        bool seleccionado = ((SAPbouiCOM.CheckBox)oMateriaPrima.Columns.Item("Estado").Cells.Item(i + 1).Specific).Checked;
                        //string Marcado = oDataSource1.GetValue("U_Estado", i);
                        if (seleccionado)
                        {
                            OITM mp = new OITM();
                            mp.ItemCode = oDataSource1.GetValue("U_ItemCode", i);
                            mp.ItemName = oDataSource1.GetValue("U_ItemName", i);
                            mp.Width = Convert.ToDouble(oDataSource.GetValue("U_Width", 0));
                            mp.Batch = oDataSource1.GetValue("U_BatchNumber", i);
                            mp.Weight = Convert.ToDouble(((SAPbouiCOM.EditText)oMateriaPrima.Columns.Item("Weight").Cells.Item(i + 1).Specific).Value);

                            MateriaPrima.Add(mp);
                        }
                    }


                    oForm.Freeze(true);
                    if (oDataSource.GetValue("U_MCorte", 0) == "1")
                    {
                        for (int i = 0; i < oDataSource2.Size; i++)
                        {
                            bool seleccionado = ((SAPbouiCOM.CheckBox)oProductoTerminado.Columns.Item("Estado").Cells.Item(i + 1).Specific).Checked;
                            //string Marcado = oDataSource1.GetValue("U_Estado", i);
                            if (seleccionado)
                            {
                                OITM pt = new OITM();
                                pt.ItemCode = oDataSource2.GetValue("U_ItemCode", i);
                                pt.ItemName = oDataSource2.GetValue("U_ItemName", i);
                                pt.Width = Convert.ToDouble(oDataSource2.GetValue("U_Width", i));
                                pt.Batch = string.Empty;
                                pt.Weight = 0;
                                pt.Piezas = Convert.ToInt32(((SAPbouiCOM.EditText)oProductoTerminado.Columns.Item("Piezas").Cells.Item(i + 1).Specific).Value);
                                ProductoTerminado.Add(pt);
                            }
                        }

                        if ((double)MateriaPrima[0].Width < ProductoTerminado.Sum(x => x.Piezas * x.Width))
                            throw new Exception("La cantidad de piezas a cortar excede el ancho de la plancha de bobina, cambie los datos.");

                        if (MateriaPrima.Count == 0 || ProductoTerminado.Count == 0) throw new Exception("Debe seleccionar al menos un lote de materia prima y un producto terminado.");

                        Globals.InformationMessage("Obteniendo lista de cortes, por favor espere...");

                        double largoPlancha = MateriaPrima[0].Width;
                        GenerarCortesAutomatico(ref MateriaPrima, ProductoTerminado, largoPlancha);
                    }
                    else
                    {
                        for (int i = 0; i < oDataSource2.Size; i++)
                        {
                            bool seleccionado = ((SAPbouiCOM.CheckBox)oProductoTerminado.Columns.Item("Estado").Cells.Item(i + 1).Specific).Checked;
                            int piezas = Convert.ToInt32(((SAPbouiCOM.EditText)oProductoTerminado.Columns.Item("Piezas").Cells.Item(i + 1).Specific).Value);

                            if (seleccionado && piezas > 0)
                            {
                                OITM pt = new OITM();
                                pt.ItemCode = oDataSource2.GetValue("U_ItemCode", i);
                                pt.ItemName = oDataSource2.GetValue("U_ItemName", i);
                                pt.Width = Convert.ToDouble(oDataSource2.GetValue("U_Width", i));
                                pt.Batch = string.Empty;
                                pt.Weight = 0;
                                pt.Piezas = piezas;

                                ProductoTerminado.Add(pt);
                            }
                        }

                        if ((double)MateriaPrima[0].Width < ProductoTerminado.Sum(x => x.Piezas * x.Width))
                            throw new Exception("La cantidad de piezas a cortar excede el ancho de la plancha de bobina, cambie los datos.");

                        if (MateriaPrima.Count == 0 || ProductoTerminado.Count == 0)
                            throw new Exception("Debe seleccionar al menos un lote de materia prima y un producto terminado.");

                        Globals.InformationMessage("Generando cortes, por favor espere...");

                        // ordenar productos por ancho descendente (reduce merma)
                        ProductoTerminado = ProductoTerminado
                            .OrderByDescending(x => x.Width)
                            .ToList();

                        double largoPlancha = MateriaPrima[0].Width;
                        MateriaPrima.ForEach(x => { x.Cortes = new List<OITM>(); });
                        GenerarCortesManual(ref MateriaPrima, ProductoTerminado, largoPlancha);
                    }

                    oCortes.Clear();
                    int indice = 0;
                    for (int i = 0; i < MateriaPrima.Count; i++)
                    {
                        var mp = MateriaPrima[i];

                        if (mp.Cortes != null && mp.Cortes.Count > 0)
                        {
                            foreach (var obj in mp.Cortes)
                            {
                                if (indice > 0) oCortes.AddRow();
                                oCortes.FlushToDataSource();

                                oDataSource3.SetValue("U_ItemCode", indice, obj.ItemCode);
                                oDataSource3.SetValue("U_ItemName", indice, obj.ItemName);
                                oDataSource3.SetValue("U_BatchNumber", indice, obj.Batch);
                                oDataSource3.SetValue("U_Width", indice, obj.Width.ToString("N2"));
                                oDataSource3.SetValue("U_Quantity", indice, "1");
                                oDataSource3.SetValue("U_Weight", indice, obj.Weight.ToString("N" + Globals.CtdDec));

                                oCortes.LoadFromDataSource();
                                indice++;
                            }
                        }
                    }

                    oCortes.AutoResizeColumns();
                    Globals.SuccessMessage("La proyección de cortes ha culminado satisfactoriamente.");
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

        public static void GenerarCortesAutomatico(ref List<OITM> materiaPrima, List<OITM> productosTerminados, double largoPlancha)
        {
            string ScrapCode = ConfigurationManager.AppSettings["SCRAPCODE"];
            string ScrapName = ConfigurationManager.AppSettings["SCRAPNAME"];

            if (materiaPrima == null) throw new ArgumentNullException(nameof(materiaPrima));
            if (productosTerminados == null) throw new ArgumentNullException(nameof(productosTerminados));

            double anchoPlancha = materiaPrima[0].Width;

            // =========================
            // GENERAR PATRÓN PARA UNA PLANCHA
            // =========================

            var patron = new List<OITM>();
            var produccion = new Dictionary<string, int>();

            double usado = 0;

            // Asegurar producción mínima
            foreach (var pt in productosTerminados)
            {
                int min = pt.Piezas > 0 ? pt.Piezas : 1;

                produccion[pt.ItemCode] = min;

                for (int i = 0; i < min; i++)
                {
                    patron.Add(pt);
                    usado += pt.Width;
                }
            }

            if (usado > anchoPlancha)
                throw new Exception("La producción mínima excede el ancho de la plancha.");

            double restante = anchoPlancha - usado;

            // =========================
            // OPTIMIZACIÓN BALANCEADA
            // =========================

            while (true)
            {
                OITM mejor = null;
                int menorProduccion = int.MaxValue;
                double mayorWidth = 0;

                foreach (var pt in productosTerminados)
                {
                    if (pt.Width > restante)
                        continue;

                    int prodActual = produccion[pt.ItemCode];

                    if (prodActual < menorProduccion ||
                       (prodActual == menorProduccion && pt.Width > mayorWidth))
                    {
                        menorProduccion = prodActual;
                        mayorWidth = pt.Width;
                        mejor = pt;
                    }
                }

                if (mejor == null)
                    break;

                patron.Add(mejor);

                produccion[mejor.ItemCode]++;

                restante -= mejor.Width;
            }

            double scrapWidth = Math.Round(restante, 6);

            // =========================
            // REPLICAR EN TODAS LAS PLANCHAS
            // =========================

            Globals.Query = $"SELECT IFNULL(\"U_EXX_PRD_TIPO\", '') \"U_EXX_PRD_TIPO\", IFNULL(\"U_EXX_PRD_ESP\", 0) \"U_EXX_PRD_ESP\" FROM OITM WHERE \"ItemCode\" = '{materiaPrima[0].ItemCode}'";
            Globals.RunQuery(Globals.Query);
            Globals.oRec.MoveFirst();
            string TipoMat = Globals.oRec.Fields.Item("U_EXX_PRD_TIPO").Value.ToString();
            string Espesor = Convert.ToDouble(Globals.oRec.Fields.Item("U_EXX_PRD_ESP").Value.ToString()).ToString("F2");
            Globals.Release(Globals.oRec);

            foreach (var mp in materiaPrima)
            {
                mp.Cortes = new List<OITM>();

                var correlativos = new Dictionary<string, int>();

                foreach (var p in patron)
                {
                    if (!correlativos.ContainsKey(p.ItemCode))
                        correlativos[p.ItemCode] = 0;

                    correlativos[p.ItemCode]++;

                    int correlativo = correlativos[p.ItemCode];

                    mp.Cortes.Add(new OITM
                    {
                        ItemCode = p.ItemCode,
                        ItemName = p.ItemName,
                        Width = p.Width,
                        Batch = $"{mp.Batch}_{p.Width.ToString().PadLeft(3, '0')}_{TipoMat}_{Espesor}_{correlativo:D3}",
                        Piezas = 1,
                        Cortes = new List<OITM>()
                    });
                }

                // Agregar SCRAP
                mp.Cortes.Add(new OITM
                {
                    ItemCode = ScrapCode,
                    ItemName = ScrapName,
                    Width = scrapWidth,
                    Batch = mp.Batch,
                    Piezas = 0,
                    Cortes = new List<OITM>()
                });

                // =========================
                // ORDENAR: PRODUCTOS → SCRAP
                // =========================

                var scrap = mp.Cortes.FirstOrDefault(x => x.ItemCode == ScrapCode);

                var cortesOrdenados = mp.Cortes
                    .Where(x => x.ItemCode != ScrapCode)
                    .OrderBy(x => x.ItemCode)
                    .ThenBy(x => x.Batch)
                    .ToList();

                if (scrap != null)
                    cortesOrdenados.Add(scrap);

                mp.Cortes = new List<OITM>();
                mp.Cortes = cortesOrdenados;
            }

            // =========================
            // CALCULAR PESOS
            // =========================

            foreach (var mp in materiaPrima)
            {
                double pesoUsado = 0;

                foreach (var corte in mp.Cortes)
                {
                    if (corte.ItemCode == ScrapCode)
                        continue;

                    corte.Weight = Math.Round(
                        corte.Width * mp.Weight / mp.Width,
                        Globals.CtdDec,
                        MidpointRounding.AwayFromZero);

                    pesoUsado += corte.Weight;
                }

                var scrap = mp.Cortes.First(x => x.ItemCode == ScrapCode);

                scrap.Weight = Math.Round(
                    mp.Weight - pesoUsado,
                    Globals.CtdDec,
                    MidpointRounding.AwayFromZero);
            }
        }


        public static void GenerarCortesManual(ref List<OITM> materiaPrima, List<OITM> productosTerminados, double largoPlancha)
        {
            string ScrapCode = ConfigurationManager.AppSettings["SCRAPCODE"];
            string ScrapName = ConfigurationManager.AppSettings["SCRAPNAME"];

            if (materiaPrima == null) throw new ArgumentNullException(nameof(materiaPrima));
            if (productosTerminados == null) throw new ArgumentNullException(nameof(productosTerminados));

            double scrapWidth = Math.Round(materiaPrima[0].Width - productosTerminados.Sum(x => x.Width * x.Piezas), 2);

            Globals.Query = $"SELECT IFNULL(\"U_EXX_PRD_TIPO\", '') \"U_EXX_PRD_TIPO\", IFNULL(\"U_EXX_PRD_ESP\", 0) \"U_EXX_PRD_ESP\" FROM OITM WHERE \"ItemCode\" = '{materiaPrima[0].ItemCode}'";
            Globals.RunQuery(Globals.Query);
            Globals.oRec.MoveFirst();
            string TipoMat = Globals.oRec.Fields.Item("U_EXX_PRD_TIPO").Value.ToString();
            string Espesor = Convert.ToDouble(Globals.oRec.Fields.Item("U_EXX_PRD_ESP").Value.ToString()).ToString("F2");
            Globals.Release(Globals.oRec);

            // =========================
            // REPLICAR CORTES EN TODAS LAS PLANCHAS
            // =========================
            foreach (var mp in materiaPrima)
            {
                mp.Cortes = new List<OITM>();

                var correlativos = new Dictionary<string, int>();

                foreach (var pt in productosTerminados)
                {
                    if (!correlativos.ContainsKey(pt.ItemCode))
                        correlativos[pt.ItemCode] = 0;

                    for (int i = 0; i < pt.Piezas; i++)
                    {
                        correlativos[pt.ItemCode]++;

                        int correlativo = correlativos[pt.ItemCode];

                        mp.Cortes.Add(new OITM
                        {
                            ItemCode = pt.ItemCode,
                            ItemName = pt.ItemName,
                            Width = pt.Width,
                            //Batch = $"{mp.Batch}_{pt.Width.ToString().PadLeft(3, '0')}_{correlativo:D3}",
                            Batch = $"{mp.Batch}_{pt.Width.ToString().PadLeft(3, '0')}_{TipoMat}_{Espesor}_{correlativo:D3}",
                            Piezas = 1,
                            Cortes = new List<OITM>()
                        });
                    }
                }

                // SCRAP
                mp.Cortes.Add(new OITM
                {
                    ItemCode = ScrapCode,
                    ItemName = ScrapName,
                    Width = scrapWidth,
                    Batch = mp.Batch,
                    Piezas = 0,
                    Cortes = new List<OITM>()
                });
            }

            // =========================
            // CALCULAR PESOS
            // =========================
            foreach (var mp in materiaPrima)
            {
                double pesoUsado = 0;

                foreach (var corte in mp.Cortes)
                {
                    if (corte.ItemCode == ScrapCode)
                        continue;

                    corte.Weight = Math.Round(
                        corte.Width * mp.Weight / mp.Width,
                        Globals.CtdDec,
                        MidpointRounding.AwayFromZero);

                    pesoUsado += corte.Weight;
                }

                var scrap = mp.Cortes.First(x => x.ItemCode == ScrapCode);

                scrap.Weight = Math.Round(
                    mp.Weight - pesoUsado,
                    Globals.CtdDec,
                    MidpointRounding.AwayFromZero);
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
                    string ScrapCode = ConfigurationManager.AppSettings["SCRAPCODE"];
                    SAPbouiCOM.Matrix oMateriaPrima = (SAPbouiCOM.Matrix)oForm.Items.Item("0_U_G").Specific;
                    SAPbouiCOM.Matrix oProductoTerminado = (SAPbouiCOM.Matrix)oForm.Items.Item("1_U_G").Specific;
                    SAPbouiCOM.Matrix oCortes = (SAPbouiCOM.Matrix)oForm.Items.Item("2_U_G").Specific;
                    List<OITM> MateriaPrima = new List<OITM>();
                    List<OITM> ProductoTerminado = new List<OITM>();
                    List<OITM> ProductoTerminadoLotes = new List<OITM>();

                    SAPbouiCOM.DBDataSource oDataSource = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE");
                    SAPbouiCOM.DBDataSource oDataSource1 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE1");
                    SAPbouiCOM.DBDataSource oDataSource2 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE2");
                    SAPbouiCOM.DBDataSource oDataSource3 = oForm.DataSources.DBDataSources.Item("@EXX_PRD_FLEJE3");

                    string DocEntry = oDataSource.GetValue("DocEntry", 0);
                    string WhsCode = oDataSource.GetValue("U_WhsCode", 0);
                    string WhsCodeR = oDataSource.GetValue("U_WhsCode2", 0);

                    for (int i = 0; i < oDataSource1.Size; i++)
                    {
                        bool seleccionado = ((SAPbouiCOM.CheckBox)oMateriaPrima.Columns.Item("Estado").Cells.Item(i + 1).Specific).Checked;
                        //string Marcado = oDataSource1.GetValue("U_Estado", i);
                        if (seleccionado)
                        {
                            OITM mp = new OITM();
                            mp.ItemCode = oDataSource1.GetValue("U_ItemCode", i);
                            mp.ItemName = oDataSource1.GetValue("U_ItemName", i);
                            mp.WhsCode = WhsCode;
                            mp.Width = Convert.ToDouble(oDataSource.GetValue("U_Width", 0));
                            mp.Batch = oDataSource1.GetValue("U_BatchNumber", i);
                            mp.Weight = Convert.ToDouble(((SAPbouiCOM.EditText)oMateriaPrima.Columns.Item("Weight").Cells.Item(i + 1).Specific).Value);

                            MateriaPrima.Add(mp);
                        }
                    }

                    for (int i = 0; i < oDataSource3.Size; i++)
                    {
                        OITM pt = new OITM();
                        string ItemCode = oDataSource3.GetValue("U_ItemCode", i);
                        pt.ItemCode = ItemCode;
                        pt.ItemName = oDataSource3.GetValue("U_ItemName", i);
                        pt.WhsCode = WhsCodeR;
                        pt.Width = Convert.ToDouble(oDataSource3.GetValue("U_Width", i));
                        if (ScrapCode == ItemCode) pt.Batch = DocEntry + "_" + oDataSource3.GetValue("U_BatchNumber", i);
                        else pt.Batch = oDataSource3.GetValue("U_BatchNumber", i);
                        pt.Weight = Convert.ToDouble(oDataSource3.GetValue("U_Weight", i));
                        ProductoTerminadoLotes.Add(pt);
                    }

                    for (int i = 0; i < oDataSource2.Size; i++)
                    {
                        bool seleccionado = ((SAPbouiCOM.CheckBox)oProductoTerminado.Columns.Item("Estado").Cells.Item(i + 1).Specific).Checked;
                        //string Marcado = oDataSource1.GetValue("U_Estado", i);
                        if (seleccionado)
                        {
                            OITM pt = new OITM();
                            pt.ItemCode = oDataSource2.GetValue("U_ItemCode", i);
                            pt.ItemName = oDataSource2.GetValue("U_ItemName", i);
                            pt.Width = Convert.ToDouble(oDataSource2.GetValue("U_Width", i));
                            pt.WhsCode = WhsCodeR;
                            pt.Batch = string.Empty;
                            pt.Weight = ProductoTerminadoLotes.Where(x => x.ItemCode == pt.ItemCode).Sum(y => y.Weight);
                            pt.Piezas = ProductoTerminadoLotes.Where(x => x.ItemCode == pt.ItemCode).Sum(y => y.Piezas);
                            ProductoTerminado.Add(pt);
                        }
                    }


                    if (ProductoTerminadoLotes.Count == 0) throw new Exception("Primero debe presionar el botón 'Proyectar Corte'.");
                    Globals.InformationMessage("Generando ordenes de producción, por favor espere...");
                    oForm.Freeze(true);

                    Globals.StartTransaction();
                    bool cargaScrap = true;
                    double cantidadScrap = ProductoTerminadoLotes.Where(x => x.ItemCode == ScrapCode).ToList().Sum(y => y.Weight);
                    if (cantidadScrap == 0) cargaScrap = false;

                    foreach (var pt in ProductoTerminado)
                    {
                        if (ProductoTerminadoLotes.Where(x => x.ItemCode == pt.ItemCode).Sum(y => y.Weight) > 0)
                        {
                            pt.DocEntry = CrearOrdenProduccion(pt, ProductoTerminadoLotes, MateriaPrima[0], cargaScrap);
                            ActualizarOrdenProduccion(pt, SAPbobsCOM.BoProductionOrderStatusEnum.boposReleased);
                            CrearEmisionProduccion(pt, ProductoTerminadoLotes.Where(x => x.ItemCode == pt.ItemCode).ToList(), MateriaPrima, cargaScrap, ProductoTerminadoLotes.Where(x => x.ItemCode == ScrapCode).ToList());
                            CrearReciboProduccion(pt, ProductoTerminadoLotes.Where(x => x.ItemCode == pt.ItemCode).ToList(), cargaScrap, ProductoTerminadoLotes.Where(x => x.ItemCode == ScrapCode).ToList());
                            ActualizarOrdenProduccion(pt, SAPbobsCOM.BoProductionOrderStatusEnum.boposClosed);
                            cargaScrap = false;
                        }
                    }

                    ActualizarUDOFlejes(DocEntry, ProductoTerminado);
                    CerrarUDOFlejes(DocEntry);
                    Globals.CommitTransaction();

                    if (Globals.SBO_Application.Menus.Item("1304").Enabled)
                        Globals.SBO_Application.Menus.Item("1304").Activate();//Actualizar registro en pantalla
                    Globals.SuccessMessage("Generación de órdenes de producción culminó satisfactoriamente");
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

        public static int CrearOrdenProduccion(OITM productoTeminado, List<OITM> productoTerminadoLotes, OITM MateriaPrima, bool CargaScrap)
        {
            SAPbobsCOM.ProductionOrders oPO = (SAPbobsCOM.ProductionOrders)Globals.oCompany.GetBusinessObject(BoObjectTypes.oProductionOrders);
            try
            {
                DateTime Fecha = DateTime.Now;
                oPO.ItemNo = productoTeminado.ItemCode;
                oPO.Warehouse = productoTeminado.WhsCode;
                oPO.PostingDate = Fecha;
                oPO.StartDate = Fecha;
                oPO.DueDate = Fecha;
                oPO.ProductionOrderType = BoProductionOrderTypeEnum.bopotSpecial;
                oPO.ProductionOrderStatus = BoProductionOrderStatusEnum.boposPlanned;
                oPO.PlannedQuantity = productoTeminado.Weight;

                oPO.Lines.ItemNo = MateriaPrima.ItemCode;
                oPO.Lines.ItemType = ProductionItemType.pit_Item;
                oPO.Lines.BaseQuantity = 1; //productoTerminadoLotes.Where(x => x.ItemCode == productoTeminado.ItemCode).Sum(y => y.Weight) / productoTeminado.Weight;
                oPO.Lines.Warehouse = MateriaPrima.WhsCode;
                oPO.Lines.Add();

                if (CargaScrap)
                {
                    string ScrapCode = ConfigurationManager.AppSettings["SCRAPCODE"];
                    var listaScrap = productoTerminadoLotes.Where(x => x.ItemCode == ScrapCode).ToList();
                    oPO.Lines.ItemType = ProductionItemType.pit_Item;
                    oPO.Lines.ItemNo = ScrapCode;
                    oPO.Lines.PlannedQuantity = listaScrap.Sum(x => x.Weight) * -1;
                    oPO.Lines.Warehouse = listaScrap[0].WhsCode;
                    oPO.Lines.Add();
                }

                //Obtener lista de recursos
                Globals.Query = Properties.Resources.ObtenerListaRecursos;
                Globals.Query = string.Format(Globals.Query, productoTeminado.ItemCode);
                Globals.RunQuery(Globals.Query);
                Globals.oRec.MoveFirst();

                while (!(Globals.oRec.EoF))
                {
                    oPO.Lines.ItemType = ProductionItemType.pit_Resource;
                    oPO.Lines.ItemNo = Globals.oRec.Fields.Item("VisResCode").Value.ToString();
                    oPO.Lines.BaseQuantity = 1;
                    oPO.Lines.Warehouse = MateriaPrima.WhsCode;
                    oPO.Lines.Add();
                    Globals.oRec.MoveNext();
                }

                oPO.Lines.Add();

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

        public static void CrearEmisionProduccion(OITM productoTerminado, List<OITM> productoTerminadoLotes, List<OITM> materiaPrima, bool CargaScrap, List<OITM> listaScrap)
        {
            SAPbobsCOM.Documents OIGE = (SAPbobsCOM.Documents)Globals.oCompany.GetBusinessObject(BoObjectTypes.oInventoryGenExit);
            try
            {
                OIGE.DocDate = DateTime.Now;

                OIGE.JournalMemo = "Emisión para producción";

                OIGE.Lines.SetCurrentLine(0);
                OIGE.Lines.BaseType = 202;
                OIGE.Lines.BaseEntry = productoTerminado.DocEntry;
                OIGE.Lines.BaseLine = 0;
                if (CargaScrap) OIGE.Lines.Quantity = Math.Round(productoTerminado.Weight, Globals.CtdDec, MidpointRounding.AwayFromZero) + listaScrap.Sum(x => x.Weight);
                else OIGE.Lines.Quantity = Math.Round(productoTerminado.Weight, Globals.CtdDec, MidpointRounding.AwayFromZero);
                OIGE.Lines.WarehouseCode = materiaPrima[0].WhsCode;
                //OIGE.Lines.WarehouseCode = productoTerminado.WhsCode;

                //AGREGA LOTES
                for (int i = 0; i < materiaPrima.Count; i++)
                {
                    var lotes = productoTerminadoLotes.Where(x => x.Batch.Contains(materiaPrima[i].Batch)).ToList();
                    if (lotes.Count > 0)
                    {
                        OIGE.Lines.BatchNumbers.BatchNumber = materiaPrima[i].Batch;
                        if (CargaScrap) OIGE.Lines.BatchNumbers.Quantity = Math.Round(lotes.Sum(x => x.Weight), Globals.CtdDec, MidpointRounding.AwayFromZero) + listaScrap.Where(x => x.Batch.Contains(materiaPrima[i].Batch)).ToList().Sum(y => y.Weight);
                        else OIGE.Lines.BatchNumbers.Quantity = Math.Round(lotes.Sum(x => x.Weight), Globals.CtdDec, MidpointRounding.AwayFromZero);
                        OIGE.Lines.BatchNumbers.BaseLineNumber = 0;
                        OIGE.Lines.BatchNumbers.Add();
                    }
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

        public static void CrearReciboProduccion(OITM pruductoTerminado, List<OITM> productoTerminadoLotes, bool CargaScrap, List<OITM> listaScrap)
        {
            SAPbobsCOM.Documents OIGN = (SAPbobsCOM.Documents)Globals.oCompany.GetBusinessObject(BoObjectTypes.oInventoryGenEntry);
            try
            {
                OIGN.DocDate = DateTime.Now;

                OIGN.JournalMemo = "Recibo de producción";
                OIGN.Lines.SetCurrentLine(0);
                OIGN.Lines.BaseType = 202;
                OIGN.Lines.BaseEntry = pruductoTerminado.DocEntry;
                OIGN.Lines.TransactionType = BoTransactionTypeEnum.botrntComplete;
                OIGN.Lines.Quantity = pruductoTerminado.Weight;
                OIGN.Lines.WarehouseCode = pruductoTerminado.WhsCode;

                //AGREGA LOTES
                for (int i = 0; i < productoTerminadoLotes.Count; i++)
                {
                    OIGN.Lines.BatchNumbers.BatchNumber = productoTerminadoLotes[i].Batch;
                    OIGN.Lines.BatchNumbers.Quantity = productoTerminadoLotes[i].Weight;
                    OIGN.Lines.BatchNumbers.BaseLineNumber = 0;
                    OIGN.Lines.BatchNumbers.Add();
                }
                OIGN.Lines.Add();


                if (CargaScrap)
                {
                    OIGN.Lines.SetCurrentLine(1);
                    OIGN.Lines.BaseType = 202;
                    OIGN.Lines.BaseEntry = pruductoTerminado.DocEntry;
                    OIGN.Lines.BaseLine = 1;
                    OIGN.Lines.Quantity = listaScrap.Sum(x => x.Weight);
                    OIGN.Lines.WarehouseCode = pruductoTerminado.WhsCode;

                    for (int i = 0; i < listaScrap.Count; i++)
                    {
                        OIGN.Lines.BatchNumbers.BatchNumber = listaScrap[i].Batch;
                        OIGN.Lines.BatchNumbers.Quantity = listaScrap[i].Weight;
                        OIGN.Lines.BatchNumbers.BaseLineNumber = 1;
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

        public static SAPbobsCOM.CompanyService oCmpSrv;
        public static SAPbobsCOM.GeneralService oGeneralService;
        public static SAPbobsCOM.GeneralDataParams oGeneralParams;
        public static SAPbobsCOM.GeneralData oGeneralData;
        public static SAPbobsCOM.GeneralData oChild;
        public static SAPbobsCOM.GeneralDataCollection oChildren;

        public static bool ActualizarUDOFlejes(string DocEntry, List<OITM> productoTerminado)
        {
            try
            {
                oCmpSrv = Globals.oCompany.GetCompanyService();
                oGeneralService = oCmpSrv.GetGeneralService("EXX_PRD_FLEJE"); // CCHICAC
                oGeneralParams = (SAPbobsCOM.GeneralDataParams)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);

                oGeneralParams.SetProperty("DocEntry", DocEntry);
                oGeneralData = oGeneralService.GetByParams(oGeneralParams);

                oChildren = oGeneralData.Child("EXX_PRD_FLEJE2");

                if (oChildren.Count >= productoTerminado.Count)
                {
                    for (int i = 0; i < productoTerminado.Count; i++)
                    {
                        oChild = oChildren.Item(i);
                        string Marcado = oChild.GetProperty("U_Estado").ToString();
                        if (Marcado == "Y")
                            oChild.SetProperty("U_DocEntry", productoTerminado[i].DocEntry.ToString());
                    }
                }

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

        public static bool CerrarUDOFlejes(string DocEntry)
        {
            try
            {
                oCmpSrv = Globals.oCompany.GetCompanyService();
                oGeneralService = oCmpSrv.GetGeneralService("EXX_PRD_FLEJE"); // CCHICAC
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
        #endregion
    }
}