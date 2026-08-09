using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration.CustomUI;
using FXLUIs.fxlWPF;

namespace FXLUIs
{
    [ComVisible(true)]
    public class fxlRbnX : ExcelRibbon
    {
        public override string GetCustomUI(string RibbonID)
        {
            // Note: Embedded resource path format: "DefaultNamespace.Folder.Filename.xml"
            string RbnSrc = "FXLUIs.fxlRibbonX.fxlRbnX.xml";

            Assembly assembly = Assembly.GetExecutingAssembly();
            using (Stream stream = assembly.GetManifestResourceStream(RbnSrc))
            {
                if (stream == null)
                {
                    throw new FileNotFoundException($"Could not find embedded resource: {RbnSrc}");
                }

                using (StreamReader reader = new StreamReader(stream))
                {
                    return reader.ReadToEnd();
                }
            }
        }

        // This matches the onAction attribute in your XML
        //public void rbnEventFMDI(IRibbonControl control)
        //{
        //    // Your metadata logic goes here
        //    MessageBox.Show("Get MetaData action triggered successfully!");
        //}

        public void fxlWpfPVVC(IRibbonControl control)
        {
            fxlWindowManager.ShowPVVCWindow();
        }

        public void fxlWpfCWiz(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfPnC(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfC2T(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfT2C(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlCtrlMrg(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfFFI(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfFFU(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfWWI(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfWSN(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfCDP(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfCDS(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlLockSht(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfS2V(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfVNWW(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlSortByName(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlSortByColor(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlSortByList(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlCtrlShtMrgAll(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlCtrlShtMrgSlct(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlCtrlShtMrgLst(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfDataParsing(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfColParsing(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfShParsing(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfCondParsing(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfFormatSelection(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlNRow(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlNCol(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlNCell(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlCtrlNum2Wrd(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlCtrlRefAdd(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfSPSRTA(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfSPSRTU(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfCtrlBrdrClr(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfRefChg(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfF4Fs(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfCmtWork(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfOld2New(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }

        public void fxlWpfTrimmer(IRibbonControl control)
        {
            MessageBox.Show("Ribbon triggered successfully!");
        }


    }
}
