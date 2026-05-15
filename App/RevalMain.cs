using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http.Headers;
using System.Text;
using System.Threading.Tasks;
using SAPbouiCOM;

namespace EXX_AddonProduccion.App
{
    class RevalMain
    {
        public RevalMain()
        {
            try
            {
                Connect.SetApplication();
                Connect.ConnectToCompany();

                Globals.SBO_Application.AppEvent += new _IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);
                Metadata.CreateMetadata();

                Globals.LoadConfig();
                Menu.LoadMenu();
                Globals.SetDecimalSeparator();

                Globals.SBO_Application.MenuEvent += new _IApplicationEvents_MenuEventEventHandler(SBO_Application_MenuEvent);
                Globals.SBO_Application.ItemEvent += new _IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
                Globals.SBO_Application.FormDataEvent += new SAPbouiCOM._IApplicationEvents_FormDataEventEventHandler(SBO_Application_FormDataEvent);
                Globals.SBO_Application.StatusBar.SetText(Globals.AddOnName + " v." + Globals.AddOnVersion + " Conectada con éxito.", SAPbouiCOM.BoMessageTime.bmt_Short, (SAPbouiCOM.BoStatusBarMessageType)SAPbouiCOM.BoStatusBarMessageType.smt_Success);//Cambiar mensaje de conexion
                Globals.oApp.Run();
            }
            catch (Exception ex)
            {
                Globals.ErrorMessage(ex.Message);
            }
        }

        private void SBO_Application_MenuEvent(ref MenuEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                SAPbouiCOM.Form oForm;
                if (!pVal.BeforeAction)
                {
                    switch (pVal.MenuUID)
                    {
                        case "EXX_PRD_FLEJE":
                            Globals.LoadForm("EXX_PRD_FLEJE");
                            oForm = Globals.SBO_Application.Forms.ActiveForm;
                            Produccion.Flejes.Main.LoadForm(ref oForm);
                            break;
                        case "EXX_PRD_TUBO":
                            Globals.LoadForm("EXX_PRD_TUBO");
                            oForm = Globals.SBO_Application.Forms.ActiveForm;
                            Produccion.Tubos.Main.LoadForm(ref oForm);
                            break;
                        case "1281": //Buscar
                        case "1282": //Nuevo
                            oForm = Globals.SBO_Application.Forms.ActiveForm;
                            switch (oForm.TypeEx)
                            {
                                case "UDO_FT_EXX_PRD_FLEJE":
                                    Produccion.Flejes.Main.FormMode(pVal, ref oForm);
                                    break;
                                case "UDO_FT_EXX_PRD_TUBO":
                                    Produccion.Tubos.Main.FormMode(pVal, ref oForm);
                                    break;
                            }
                            break;
                        case "1304": //Actualizar
                            oForm = Globals.SBO_Application.Forms.ActiveForm;
                            switch (oForm.TypeEx)
                            {
                                case "UDO_FT_EXX_PRD_FLEJE":
                                    Produccion.Flejes.Main.FormOK(pVal, ref oForm);
                                    break;
                                case "UDO_FT_EXX_PRD_TUBO":
                                    Produccion.Tubos.Main.FormOK(pVal, ref oForm);
                                    break;
                            }
                            break;
                    }
                }
            }
            catch (Exception ex)
            {
                Globals.ErrorMessage(ex.Message);
            }
        }

        private void SBO_Application_ItemEvent(string FormUID, ref ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            if (pVal.FormTypeEx != "0")
            {
                try
                {
                    SAPbouiCOM.Form oForm = Globals.SBO_Application.Forms.Item(pVal.FormUID);
                    switch (pVal.FormTypeEx)
                    {
                        case "UDO_FT_EXX_PRD_FLEJE":
                            switch (pVal.EventType)
                            {
                                case BoEventTypes.et_ITEM_PRESSED:
                                    Produccion.Flejes.Events.ItemPressed(ref pVal, oForm, out BubbleEvent);
                                    break;
                                case BoEventTypes.et_LOST_FOCUS:
                                    Produccion.Flejes.Events.LostFocus(ref pVal, oForm, out BubbleEvent);
                                    break;
                                case BoEventTypes.et_CHOOSE_FROM_LIST:
                                    Produccion.Flejes.Events.ChooseFromList(ref pVal, oForm, out BubbleEvent);
                                    break;
                                case BoEventTypes.et_COMBO_SELECT:
                                    Produccion.Flejes.Events.ComboSelect(ref pVal, oForm, out BubbleEvent);
                                    break;
                            }
                            break;
                        case "UDO_FT_EXX_PRD_TUBO":
                            switch (pVal.EventType)
                            {
                                case BoEventTypes.et_ITEM_PRESSED:
                                    Produccion.Tubos.Events.ItemPressed(ref pVal, oForm, out BubbleEvent);
                                    break;
                                case BoEventTypes.et_LOST_FOCUS:
                                    Produccion.Tubos.Events.LostFocus(ref pVal, oForm, out BubbleEvent);
                                    break;
                                case BoEventTypes.et_CHOOSE_FROM_LIST:
                                    Produccion.Tubos.Events.ChooseFromList(ref pVal, oForm, out BubbleEvent);
                                    break;
                                case BoEventTypes.et_COMBO_SELECT:
                                    Produccion.Tubos.Events.ComboSelect(ref pVal, oForm, out BubbleEvent);
                                    break;
                            }
                            break;
                    }
                }
                catch (Exception ex)
                {
                    BubbleEvent = false;
                    if (ex.Message != "Form - Invalid Form" && ex.Message != "Invalid Choose From List  [66000-104]")
                        Globals.ErrorMessage(ex.Message);
                }
            }
        }

        private void SBO_Application_FormDataEvent(ref BusinessObjectInfo pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            if (pVal.FormTypeEx != "0")
            {
                try
                {
                    SAPbouiCOM.Form oForm = Globals.SBO_Application.Forms.Item(pVal.FormUID);
                    
                }
                catch (Exception ex)
                {
                    BubbleEvent = false;
                    Globals.ErrorMessage(ex.Message);
                }
            }
        }

        private void SBO_Application_AppEvent(BoAppEventTypes EventType)
        {
            switch (EventType)
            {
                case BoAppEventTypes.aet_CompanyChanged:
                case BoAppEventTypes.aet_FontChanged:
                case BoAppEventTypes.aet_LanguageChanged:
                    Globals.SBO_Application.MessageBox(Globals.AddOnName + " finalizará");
                    Environment.Exit(Environment.ExitCode);
                    System.Windows.Forms.Application.Exit();
                    break;
                case BoAppEventTypes.aet_ServerTerminition:
                case BoAppEventTypes.aet_ShutDown:
                    Environment.Exit(Environment.ExitCode);
                    System.Windows.Forms.Application.Exit();
                    break;
                default:
                    break;
            }
        }
    }
}
