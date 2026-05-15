using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EXX_AddonProduccion.App
{
    public class Globals
    {
        public static string ShortName = "(EXX)";
        public static string AddOnName = "Addon de Producción";
        public static string AddOnVersion = "1.0.0.6";
        public static SAPbouiCOM.Application SBO_Application = Application.SBO_Application;
        public static SAPbouiCOM.EventFilters oFilters;
        public static SAPbouiCOM.EventFilter oFilter;
        public static SAPbobsCOM.Company oCompany;
        public static SAPbobsCOM.Recordset oRec = default(SAPbobsCOM.Recordset);
        public static SAPbobsCOM.Recordset oRec2 = default(SAPbobsCOM.Recordset);

        public static SAPbobsCOM.CompanyService oCmpSrv;
        public static Application oApp;
        public static string Query;
        public static long lRetCode;
        public static string Path;
        public static int CtdDec;

        public static SAPbobsCOM.Recordset RunQuery(string query)
        {
            try
            {
                oRec = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRec.DoQuery(query);

                return oRec;
            }
            catch (Exception ex)
            {
                MessageBox(ex.Message);
                return null;
            }
        }

        public static void StartTransaction()
        {
            try
            {
                oCompany.StartTransaction();
            }
            catch (Exception ex)
            {

                throw ex;
            }
        }

        public static bool InTransaction()
        {
            try
            {
                return oCompany.InTransaction;
            }
            catch (Exception ex)
            {

                throw ex;
            }
        }

        public static void CommitTransaction()
        {
            try
            {
                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
            }
            catch (Exception ex)
            {

                throw ex;
            }
        }
        public static void RollBackTransaction()
        {
            try
            {
                if (oCompany.InTransaction)
                {
                    oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                }
            }
            catch (Exception ex)
            {

                throw ex;
            }
        }

        public static object Release(object objeto)
        {
            if (objeto != null)
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(objeto);
                Query = null;
                GC.Collect();
            }
            return null;
        }

        public static void ErrorMessage(String msg)
        {
            SBO_Application.SetStatusBarMessage(ShortName + ": " + msg, SAPbouiCOM.BoMessageTime.bmt_Short);
        }

        public static void InformationMessage(String msg)
        {
            SBO_Application.SetStatusBarMessage(ShortName + ": " + msg, SAPbouiCOM.BoMessageTime.bmt_Short, false);
        }

        public static void SuccessMessage(String msg)
        {
            SBO_Application.SetStatusBarMessage(ShortName + ": " + msg, SAPbouiCOM.BoMessageTime.bmt_Short, false);
        }
        public static void SuccessMessage2(String msg)
        {
            SBO_Application.StatusBar.SetText(ShortName + ": " + msg, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
        }

        public static void MessageBox(String msg)
        {
            SBO_Application.MessageBox(msg);
        }

        public static void LoadForm(String Frm)
        {
            SAPbouiCOM.MenuItem menu = SBO_Application.Menus.Item("47616");
            try
            {
                if (menu.SubMenus.Count > 0)
                {
                    for (int i = 0; i < menu.SubMenus.Count; i++)
                    {
                        if (menu.SubMenus.Item(i).String.Contains(Frm))
                        {
                            menu.SubMenus.Item(i).Activate();
                            break;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                SBO_Application.SetStatusBarMessage("ERROR: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Long, true);
            }
        }

        public static void LlenarCombo(SAPbouiCOM.Form oForm, string ncombo, string qcombo, bool optLinea, string valLinea)
        {
            SAPbouiCOM.ComboBox oCombo = (SAPbouiCOM.ComboBox)oForm.Items.Item(ncombo).Specific;
            Globals.RunQuery(qcombo);
            Globals.oRec.MoveFirst();

            while (oCombo.ValidValues.Count > 0)
            {
                oCombo.ValidValues.Remove(0, SAPbouiCOM.BoSearchKey.psk_Index);
            }

            if (optLinea) { oCombo.ValidValues.Add(valLinea, valLinea); }
            oCombo.ValidValues.Add("-", " ");
            while (!Globals.oRec.EoF)
            {
                oCombo.ValidValues.Add(Globals.oRec.Fields.Item(0).Value.ToString(), Globals.oRec.Fields.Item(1).Value.ToString());
                Globals.oRec.MoveNext();
            }
            if (oCombo.ValidValues.Count > 0) oCombo.Select(0, SAPbouiCOM.BoSearchKey.psk_Index);
            Globals.Release(oCombo);
            Globals.Release(Globals.oRec);
        }

        public static DataTable RecorsetToDataTable(SAPbobsCOM.Recordset SAPRecordset)
        {
            DataTable dtTable = new DataTable();
            DataColumn NewCol;
            DataRow NewRow;
            int ColCount;

            try
            {
                for (ColCount = 0; ColCount < SAPRecordset.Fields.Count; ColCount++)
                {
                    NewCol = new DataColumn(SAPRecordset.Fields.Item(ColCount).Name);
                    dtTable.Columns.Add(NewCol);
                }

                while (!(SAPRecordset.EoF))
                {
                    NewRow = dtTable.NewRow();
                    //populate each column in the row we're creating
                    for (ColCount = 0; ColCount < SAPRecordset.Fields.Count; ColCount++)
                        NewRow[SAPRecordset.Fields.Item(ColCount).Name] = SAPRecordset.Fields.Item(ColCount).Value;

                    //Add the row to the datatable
                    dtTable.Rows.Add(NewRow);

                    SAPRecordset.MoveNext();
                }

                return dtTable;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }

        public static void LlenarComboMatrix(SAPbouiCOM.Matrix oMatrix, string nColumn, string qcombo, bool optLinea, string valLinea)
        {
            Globals.RunQuery(qcombo);
            Globals.oRec.MoveFirst();

            while (oMatrix.Columns.Item(nColumn).ValidValues.Count > 0)
            {
                oMatrix.Columns.Item(nColumn).ValidValues.Remove(0, SAPbouiCOM.BoSearchKey.psk_Index);
            }

            if (optLinea) { oMatrix.Columns.Item(nColumn).ValidValues.Add(valLinea, valLinea); }

            while (!Globals.oRec.EoF)
            {
                oMatrix.Columns.Item(nColumn).ValidValues.Add(Globals.oRec.Fields.Item(0).Value.ToString(), Globals.oRec.Fields.Item(1).Value.ToString());
                Globals.oRec.MoveNext();
            }
            //if (oMatrix.Columns.Item(nColumn).ValidValues.Count > 0) oMatrix.Columns.Item(nColumn)(0, SAPbouiCOM.BoSearchKey.psk_Index);
            Globals.Release(Globals.oRec);
        }

        public static void LoadConfig()
        {
            try
            {
                Globals.Query = Properties.Resources.ObtenerConfiguracion;
                Globals.RunQuery(Globals.Query);

                if (Globals.oRec.RecordCount > 0)
                {
                    Globals.oRec.MoveFirst();
                    Globals.CtdDec = Convert.ToInt32(Globals.oRec.Fields.Item("QtyDec").Value.ToString());
                }
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                Globals.Release(Globals.oRec);
            }
        }

        public static DateTime convertStringToDateFormatB1(string date, string format)
        {
            try
            {
                DateTime resultado;
                if (DateTime.TryParseExact(date,
                                           format,
                                           System.Globalization.CultureInfo.InvariantCulture,
                                           System.Globalization.DateTimeStyles.None,
                                           out resultado)) { }
                ;

                return resultado;
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                GC.Collect();
            }
        }

        public static string LoadFromXML(ref string FileName)
        {
            System.Xml.XmlDocument oXmlDoc = null;
            string sPath = null;
            oXmlDoc = new System.Xml.XmlDocument();
            sPath = System.Windows.Forms.Application.StartupPath;
            oXmlDoc.Load(sPath + FileName);
            return (oXmlDoc.InnerXml);
        }

        public static void SetDecimalSeparator()
        {
            try
            {
                string decSeparator = Globals.oCompany.GetCompanyService().GetAdminInfo().DecimalSeparator;
                string thsSeparator = Globals.oCompany.GetCompanyService().GetAdminInfo().ThousandsSeparator;

                CultureInfo currentCulture = System.Threading.Thread.CurrentThread.CurrentCulture;
                CultureInfo newCulture = new CultureInfo(currentCulture.IetfLanguageTag);
                newCulture.NumberFormat.NumberDecimalSeparator = decSeparator;
                newCulture.NumberFormat.CurrencyDecimalSeparator = decSeparator;
                newCulture.NumberFormat.PercentDecimalSeparator = decSeparator;
                newCulture.NumberFormat.NumberGroupSeparator = thsSeparator;
                newCulture.NumberFormat.CurrencyGroupSeparator = thsSeparator;
                newCulture.NumberFormat.PercentGroupSeparator = thsSeparator;

                System.Threading.Thread.CurrentThread.CurrentCulture = newCulture;
                CultureInfo.DefaultThreadCurrentCulture = newCulture;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
    }
}
