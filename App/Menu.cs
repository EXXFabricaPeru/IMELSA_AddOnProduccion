using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EXX_AddonProduccion.App
{
    public class Menu
    {
        public static void LoadMenu()
        {
            SAPbouiCOM.Menus oMenus = default(SAPbouiCOM.Menus);
            SAPbouiCOM.MenuItem oMenuItem = default(SAPbouiCOM.MenuItem);
            oMenus = Globals.SBO_Application.Menus;
            SAPbouiCOM.MenuCreationParams oCreationPackage = default(SAPbouiCOM.MenuCreationParams);
            oCreationPackage = (SAPbouiCOM.MenuCreationParams)Globals.SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_MenuCreationParams);

            try
            {
                #region Producción de Flejes
                oMenuItem = Globals.SBO_Application.Menus.Item("4352");
                oMenus = oMenuItem.SubMenus;

                oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_STRING;
                oCreationPackage.UniqueID = "EXX_PRD_FLEJE";
                oCreationPackage.String = "EXX - Producción de Flejes";
                //oCreationPackage.Position = 8;
                #region ExisteMenu
                try
                {
                    if (oMenus.Exists("EXX_PRD_FLEJE"))
                    {
                        Globals.SBO_Application.Menus.RemoveEx("EXX_PRD_FLEJE");
                    }
                    oMenus.AddEx(oCreationPackage);
                }
                catch (Exception)
                { }
                #endregion
                #endregion

                #region Producción de Tubos
                oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_STRING;
                oCreationPackage.UniqueID = "EXX_PRD_TUBO";
                oCreationPackage.String = "EXX - Producción de Tubos";
                //oCreationPackage.Position = 8;
                #region ExisteMenu
                try
                {
                    if (oMenus.Exists("EXX_PRD_TUBO"))
                    {
                        Globals.SBO_Application.Menus.RemoveEx("EXX_PRD_TUBO");
                    }
                    oMenus.AddEx(oCreationPackage);
                }
                catch (Exception)
                { }
                #endregion
                #endregion
            }
            catch (Exception ex)
            {
                Globals.SBO_Application.SetStatusBarMessage(ex.Message.ToString(), SAPbouiCOM.BoMessageTime.bmt_Short, false);
            }
        }
    }
}
