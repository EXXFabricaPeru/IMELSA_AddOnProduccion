using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EXX_AddonProduccion.App
{
    public class Metadata
    {
        public static void CreateMetadata()
        {
            try
            {
                #region Valores Validos
                List<List<String>> TrueFalseValues = new List<List<String>>();
                agregarValorValido("Y", "SI", ref TrueFalseValues);
                agregarValorValido("N", "NO", ref TrueFalseValues);

                List<List<String>> ModoCorte = new List<List<String>>();
                agregarValorValido("0", "Usuario", ref ModoCorte);
                agregarValorValido("1", "Addon", ref ModoCorte);

                List<List<String>> TipoItem = new List<List<String>>();
                agregarValorValido("1", "Materia Prima", ref TipoItem);
                agregarValorValido("2", "Producto Intermedio", ref TipoItem);
                agregarValorValido("3", "Producto Terminado", ref TipoItem);
                agregarValorValido("4", "Scrap", ref TipoItem);
                agregarValorValido("5", "Merma", ref TipoItem);
                #endregion

                crearTabla("EXX_PRD_FORMA", "Lista formas de artículos", SAPbobsCOM.BoUTBTableType.bott_NoObject);
                crearTabla("EXX_PRD_TIPO", "Lista tipos de artículos", SAPbobsCOM.BoUTBTableType.bott_NoObject);

                crearCampo("OITM", "EXX_PRD_TIPART", "Tipo de artículo", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 2, "", "", false, TipoItem);
                crearCampo("OITM", "EXX_PRD_REND", "Rendimiento", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "", "", false, null);
                crearCampo("OITM", "EXX_PRD_TIPO", "Tipo", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, "", "EXX_PRD_TIPO", false, null);
                crearCampo("OITM", "EXX_PRD_FORMA", "Forma", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, "", "EXX_PRD_FORMA", false, null);
                crearCampo("OITM", "EXX_PRD_DIM", "Dimensión pulgadas", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", false, null);
                crearCampo("OITM", "EXX_PRD_ESP", "Espesor", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", false, null);
                crearCampo("OITM", "EXX_PRD_DES", "Desarrollo", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", false, null);
                crearCampo("OITM", "EXX_PRD_LAR", "Largo", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", false, null);
                //crearCampo("OITM", "EXX_PRD_PESO", "Peso Unitario", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", false, null);


                #region UDO - PRODUCCION DE FLEJES
                crearTabla("EXX_PRD_FLEJE", "Producción de Flejes", SAPbobsCOM.BoUTBTableType.bott_Document);
                crearCampo("EXX_PRD_FLEJE", "ItemCode", "Código materia prima", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE", "ItemName", "Descripción", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE", "WhsCode", "Almacén", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE", "WhsName", "Descripción Almacén", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE", "WhsCode2", "Almacén Recepción", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", false, null);
                crearCampo("EXX_PRD_FLEJE", "WhsName2", "Descripción Almacén", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", false, null);
                crearCampo("EXX_PRD_FLEJE", "Width", "Ancho", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE", "MCorte", "Modo de corte", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 1, "0", "", false, ModoCorte);
                crearCampo("EXX_PRD_FLEJE", "Weight", "Total MP(Ton)", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);

                //Selección de materia prima
                crearTabla("EXX_PRD_FLEJE1", "Producción de Flejes - D1", SAPbobsCOM.BoUTBTableType.bott_DocumentLines);
                crearCampo("EXX_PRD_FLEJE1", "ItemCode", "Código materia prima", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE1", "ItemName", "Descripción", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE1", "WhsCode", "Almacén", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE1", "BatchNumber", "Lote", SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, 36, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE1", "WeightStock", "Stock en Almacén", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);
                crearCampo("EXX_PRD_FLEJE1", "Estado", "Marcar", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 10, "N", "", true, TrueFalseValues);
                crearCampo("EXX_PRD_FLEJE1", "Weight", "Cantidad a usar", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);

                //Selección de flejes
                crearTabla("EXX_PRD_FLEJE2", "Producción de Flejes - D2", SAPbobsCOM.BoUTBTableType.bott_DocumentLines);
                crearCampo("EXX_PRD_FLEJE2", "Estado", "Marcar", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 10, "N", "", true, TrueFalseValues);
                crearCampo("EXX_PRD_FLEJE2", "ItemCode", "Código Fleje", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE2", "ItemName", "Descripción", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE2", "Width", "Ancho", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE2", "Piezas", "Piezas mín. Producir", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_Quantity, 5, "0", "", true, null);
                crearCampo("EXX_PRD_FLEJE2", "DocEntry", "N° Producción", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 15, "", "", false, null);

                //Lista de flejes a cortar
                crearTabla("EXX_PRD_FLEJE3", "Producción de Flejes - D3", SAPbobsCOM.BoUTBTableType.bott_DocumentLines);
                crearCampo("EXX_PRD_FLEJE3", "Quantity", "Piezas", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_Quantity, 5, "0", "", true, null);
                crearCampo("EXX_PRD_FLEJE3", "ItemCode", "Código Fleje", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE3", "ItemName", "Descripción", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE3", "BatchNumber", "Lote Fleje", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 36, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE3", "Width", "Ancho", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "", "", true, null);
                crearCampo("EXX_PRD_FLEJE3", "Weight", "Peso", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);
                #endregion

                #region UDO - PRODUCCION DE TUBOS
                crearTabla("EXX_PRD_TUBO", "Producción de Tubos", SAPbobsCOM.BoUTBTableType.bott_Document);
                crearCampo("EXX_PRD_TUBO", "Date", "Fecha de producción", SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, 10, "", "", true, null);
                crearCampo("EXX_PRD_TUBO", "Hour", "Hora", SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_Time, 10, "", "", true, null);
                crearCampo("EXX_PRD_TUBO", "ItemCode", "Código producto terminado", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_TUBO", "ItemName", "Descripción", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, "", "", true, null);
                crearCampo("EXX_PRD_TUBO", "WhsCode", "Almacén", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_TUBO", "WhsName", "Descripción Almacén", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_TUBO", "WhsCode2", "Almacén Recepción", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", false, null);
                crearCampo("EXX_PRD_TUBO", "WhsName2", "Descripción Almacén", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", false, null);
                crearCampo("EXX_PRD_TUBO", "Type", "Tipo", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, "", "", true, null);
                crearCampo("EXX_PRD_TUBO", "Shape", "Forma", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, "", "", true, null);
                crearCampo("EXX_PRD_TUBO", "Dimension", "Dimensión", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);
                crearCampo("EXX_PRD_TUBO", "Yield", "Rendimiento", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);
                crearCampo("EXX_PRD_TUBO", "Density", "Espesor", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);
                crearCampo("EXX_PRD_TUBO", "Develop", "Desarrollo", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);
                crearCampo("EXX_PRD_TUBO", "Length", "Largo", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);
                crearCampo("EXX_PRD_TUBO", "UWeight", "Peso Unitario", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);
                crearCampo("EXX_PRD_TUBO", "Unit", "Unidad Medida", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_TUBO", "DocEntry", "N° Producción", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 15, "", "", false, null);
                crearCampo("EXX_PRD_TUBO", "Weight", "Total MP(Ton)", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);
                crearCampo("EXX_PRD_TUBO", "MCorte", "Modo de corte", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 1, "0", "", false, ModoCorte);
                crearCampo("EXX_PRD_TUBO", "Quantity", "Cantidad tubos", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0", "", true, null);

                //Selección de materia prima
                crearTabla("EXX_PRD_TUBO1", "Producción de Tubos - D1", SAPbobsCOM.BoUTBTableType.bott_DocumentLines);
                crearCampo("EXX_PRD_TUBO1", "Estado", "Marcar", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 10, "N", "", true, TrueFalseValues);
                crearCampo("EXX_PRD_TUBO1", "ItemCode", "Código materia prima", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_TUBO1", "ItemName", "Descripción", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, "", "", true, null);
                crearCampo("EXX_PRD_TUBO1", "WhsCode", "Almacén", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_TUBO1", "BatchNumber", "Lote", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 36, "", "", true, null);
                crearCampo("EXX_PRD_TUBO1", "WeightStock", "Stock en Almacén", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);
                crearCampo("EXX_PRD_TUBO1", "Weight", "Cantidad a usar", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);

                //Lista de flejes a cortar
                crearTabla("EXX_PRD_TUBO2", "Producción de Tubos - D2", SAPbobsCOM.BoUTBTableType.bott_DocumentLines);
                crearCampo("EXX_PRD_TUBO2", "ItemCode", "Código artículo", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_TUBO2", "ItemName", "Descripción", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, "", "", true, null);
                crearCampo("EXX_PRD_TUBO2", "BatchNumber", "Lote", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 36, "", "", true, null);
                crearCampo("EXX_PRD_TUBO2", "Perform", "Rendimiento", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "", "", false, null);
                crearCampo("EXX_PRD_TUBO2", "Unit", "Unidad Medida", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, "", "", true, null);
                crearCampo("EXX_PRD_TUBO2", "Quantity", "Cantidad/Peso", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, 10, "0.00", "", true, null);
                #endregion
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }

        private static void agregarValorValido(String Value, String Description, ref List<List<String>> ValidValues)
        {
            List<String> ValidValue = new List<String>();
            ValidValue.Add(Value);
            ValidValue.Add(Description);
            ValidValues.Add(ValidValue);
        }

        private static bool crearTabla(string tabla, string nombretabla, SAPbobsCOM.BoUTBTableType tipo = SAPbobsCOM.BoUTBTableType.bott_NoObject)//CHG
        {
            SAPbobsCOM.UserTablesMD oTablaUser = (SAPbobsCOM.UserTablesMD)Globals.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserTables);
            try
            {
                if (!oTablaUser.GetByKey(tabla))
                {
                    oTablaUser.TableName = tabla;
                    oTablaUser.TableDescription = nombretabla;
                    oTablaUser.TableType = tipo;

                    int RetVal = oTablaUser.Add();
                    if ((RetVal != 0))
                    {
                        String errMsg;
                        int errCode;
                        Globals.oCompany.GetLastError(out errCode, out errMsg);
                        throw new Exception(errMsg);
                    }
                    else
                        return true;
                }
                else
                    return false;
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oTablaUser);
            }
        }

        private static void crearCampo(string tabla, string campo, string descripcion, SAPbobsCOM.BoFieldTypes tipo,
            SAPbobsCOM.BoFldSubTypes subtipo, int tamaño, string ValorPorDefecto, string sLinkedTable,
            Boolean Mandatory, List<List<String>> ValidValues, string sLinkedUDO = "", SAPbobsCOM.UDFLinkedSystemObjectTypesEnum iLinkedSystem = 0)//CHG
        {
            int existeCampo = 0;

            SAPbobsCOM.Recordset rs = (SAPbobsCOM.Recordset)Globals.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            string cadena = "select \"FieldID\" from CUFD where (\"TableID\"='" + tabla + "' or \"TableID\"='@" + tabla + "') and \"AliasID\"='" + campo + "'";
            rs.DoQuery(cadena);

            existeCampo = rs.RecordCount;
            int FieldID = Convert.ToInt32(rs.Fields.Item(0).Value);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
            rs = null;

            SAPbobsCOM.UserFieldsMD oCampo = null;

            try
            {
                if (existeCampo == 0)//Crear
                {
                    oCampo = (SAPbobsCOM.UserFieldsMD)Globals.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields);
                    oCampo.TableName = tabla;
                    oCampo.Name = campo;
                    oCampo.Description = descripcion;
                    oCampo.Type = tipo;
                    oCampo.SubType = subtipo;
                    oCampo.Mandatory = Mandatory ? SAPbobsCOM.BoYesNoEnum.tYES : SAPbobsCOM.BoYesNoEnum.tNO;

                    if (tamaño > 0)
                    {
                        oCampo.EditSize = tamaño;
                    }

                    if (sLinkedTable.Length > 0)
                        oCampo.LinkedTable = sLinkedTable;

                    if (sLinkedUDO.Length > 0)
                        oCampo.LinkedUDO = "";

                    if (iLinkedSystem > 0)
                        oCampo.LinkedSystemObject = iLinkedSystem;

                    if (ValidValues != null)
                    {
                        foreach (List<String> ValidValue in ValidValues)
                        {
                            oCampo.ValidValues.Value = ValidValue[0];
                            oCampo.ValidValues.Description = ValidValue[1];
                            oCampo.ValidValues.Add();
                        }
                    }

                    if (ValorPorDefecto.ToString() != "")
                    {
                        oCampo.DefaultValue = ValorPorDefecto;
                    }

                    int RetVal = oCampo.Add();
                    if (RetVal != 0)
                    {
                        String errMsg;
                        int errCode;
                        Globals.oCompany.GetLastError(out errCode, out errMsg);
                        throw new Exception(errMsg);
                    }
                }
            }
            catch (Exception ex)
            {
                throw ex;
            }
            finally
            {
                if (oCampo != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oCampo);
            }
        }
    }
}
