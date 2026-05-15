using EXX_AddonProduccion.App;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace EXX_AddonProduccion
{
    static class Program
    {
        /// <summary>
        /// Punto de entrada principal para la aplicación.
        /// </summary>
        [STAThread]
        static void Main()
        {
            try
            {
                RevalMain oBPPRun = new RevalMain();
                System.Windows.Forms.Application.Run();
            }
            catch (Exception ex)
            {
                Globals.SBO_Application.MessageBox(ex.Message.ToString());
            }
        }
    }
}
