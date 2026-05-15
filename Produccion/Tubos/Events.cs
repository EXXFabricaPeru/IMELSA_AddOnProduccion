using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EXX_AddonProduccion.Produccion.Tubos
{
    public class Events
    {
        public static void ItemPressed(ref ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                switch (pVal.ItemUID)
                {
                    case "1":
                        Main.ValidarRegistro(pVal, oForm, out BubbleEvent); break;
                    case "3":
                        Main.ListarLotesMP(pVal, oForm, out BubbleEvent); break;
                    case "4":
                        Main.ProyectarProduccion(pVal, oForm, out BubbleEvent); break;
                    case "5":
                        Main.GenerarFabricacion(pVal, oForm, out BubbleEvent); break;
                    case "0_U_G":
                        Main.ControlLotesIP(pVal, oForm, out BubbleEvent); break;
                }

            }
            catch (Exception ex)
            {
                oForm.Freeze(false);
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                GC.Collect();
            }
        }

        public static void LostFocus(ref ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (oForm.Mode == BoFormMode.fm_ADD_MODE) { }
                switch (pVal.ItemUID)
                {
                    case "0_U_G":
                        Main.ControlLotesLF(pVal, oForm, out BubbleEvent);
                        break;
                }
            }
            catch (Exception ex)
            {
                oForm.Freeze(false);
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                GC.Collect();
            }
        }

        public static void ChooseFromList(ref ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (oForm.Mode != BoFormMode.fm_FIND_MODE)
                    switch (pVal.ItemUID)
                    {
                        case "ItemCode":
                            Main.CFLItemCode(pVal, oForm, out BubbleEvent); break;
                        case "WhsCode":
                        case "WhsCode2":
                            Main.CFLWhsCode(pVal, oForm, out BubbleEvent); break;
                    }
            }
            catch (Exception ex)
            {
                oForm.Freeze(false);
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                GC.Collect();
            }
        }

        public static void ComboSelect(ref ItemEvent pVal, Form oForm, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (oForm.Mode != BoFormMode.fm_FIND_MODE)
                    switch (pVal.ItemUID)
                    {
                        case "MCorte":
                            Main.CambiarModoCorte(pVal, oForm, out BubbleEvent); break;
                    }
            }
            catch (Exception ex)
            {
                oForm.Freeze(false);
                BubbleEvent = false;
                throw ex;
            }
            finally
            {
                GC.Collect();
            }
        }
    }
}
