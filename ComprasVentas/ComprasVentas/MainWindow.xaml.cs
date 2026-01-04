using System;
using System.Collections.Generic;
using System.Windows;
using System.Globalization;
using ClosedXML.Excel;
using Microsoft.Win32;
using System.Windows.Controls;
using System.Windows.Media.Imaging;

namespace ComprasVentas
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
            WindowStartupLocation = WindowStartupLocation.CenterScreen;

            SelectorCompras.Titulo = "Compras";
            SelectorVentas.Titulo = "Ventas";
            SelectorRemuneraciones.Titulo = "Remuneraciones";

            SelectorCompras.Title.Text = string.Format("Archivos de {0} seleccionados", SelectorCompras.Titulo.ToLower());
            SelectorVentas.Title.Text  = string.Format("Archivos de {0} seleccionados", SelectorVentas.Titulo.ToLower());
            SelectorRemuneraciones.Title.Text = string.Format("Archivos de {0} seleccionados", SelectorRemuneraciones.Titulo.ToLower());

            DropperCompras.Titulo = "Compras";
            DropperVentas.Titulo = "Ventas";
            DropperRemuneraciones.Titulo = "Remuneraciones";

            DropperCompras.titleImage.Source = new BitmapImage(new Uri(@"/imagenes/compra.ico", UriKind.Relative));
            DropperVentas.titleImage.Source  = new BitmapImage(new Uri(@"/imagenes/venta.ico", UriKind.Relative));

            DropperVentas.MonthFiles  = SelectorVentas;
            DropperCompras.MonthFiles = SelectorCompras;
            DropperRemuneraciones.MonthFiles = SelectorRemuneraciones;

            
        }

        private bool proceder = true;

        public List<string> infoDebugArchivo = new List<string>();
        private bool excelSeleccionado = false;

        FileDialog file { get; set; }

        public string[] ResumenCompra { get; set; }
        public string[] ResumenVenta { get; set; }

        public string[] ResumenRemuneraciones { get; set; }

        public string Usuario
        {
            get { return Nombre.Text; }
        }


        private void ProcesarCompras()
        {
            string[] resumenCompra = { " ", " "," "," "," "," "," "," "," "," "," "," "};


            if (SelectorCompras.FilePaths.Length != 0)
            {
                string[] files = SelectorCompras.FilePaths;
               
                for (int i = 0; i < files.Length; i++)
                {
                    if(string.IsNullOrWhiteSpace(files[i])) continue;

                    string fileName = System.IO.Path.GetFileName(files[i]);
                    
                    if (fileName.StartsWith("RCV_COMPRA_REGISTRO_"))
                        resumenCompra[i] = RealizarResumenCompraMes(files[i], i);
                    else
                        infoDebugArchivo.Add(string.Format("Nombre del archivo '{0}' no inicia con: RCV_COMPRA_REGISTRO_", fileName));
                        
                }

                ResumenCompra = resumenCompra;
            }
        }

        private void RealizarResumen()
        {
            try
            {

                string mes = "";
                string[] lineSplitted;

                XLWorkbook wb;
                IXLWorksheet ws;

                string wsName = "Sheet1";

                if (!excelSeleccionado) proceder = false;

                if (!proceder) return;


                
                wb = new XLWorkbook(file.FileName);

                ProcesarCompras();
                ProcesarVentas();
                ProcesarRemuneraciones();

                if (!string.IsNullOrWhiteSpace(Usuario))
                    wsName = Usuario;

               
                if (!wb.Worksheets.Contains(wsName))
                    ws = wb.Worksheets.Add(wsName);
                else
                    ws = wb.Worksheet(wsName);
                

                
                ws.Range("B2:H2").Merge();
                ws.Range("J2:M2").Merge();
                ws.Range("O2:Q2").Merge();

                foreach (char l in "BJO")
                {
                    ws.Cell(String.Format("{0}2", l)).Style.Font.FontSize = 24;
                    ws.Cell(String.Format("{0}2", l)).Style.Font.SetBold();
                    ws.Cell(String.Format("{0}2", l)).Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);
                }

                ws.Cell("B2").SetValue("COMPRAS");
                ws.Cell("J2").SetValue("VENTAS");
                ws.Cell("O2").SetValue("REMUNERACIONES");

                foreach (char l in "BCDEFGHJKLMOP")
                    ws.Cell(String.Format("{0}4", l)).Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);

                ws.Cell("B4").SetValue("s/d cr");
                ws.Cell("C4").SetValue("Exento");
                ws.Cell("D4").SetValue("Neto");
                ws.Cell("E4").SetValue("IVA");
                ws.Cell("F4").SetValue("IVA NO rec.");
                ws.Cell("G4").SetValue("Total");
                ws.Cell("H4").SetValue("Otro");

                ws.Cell("J4").SetValue("Exento");
                ws.Cell("K4").SetValue("Neto");
                ws.Cell("L4").SetValue("IVA");
                ws.Cell("M4").SetValue("Total");

                ws.Cell("O4").SetValue("Sueldos Por Pagar");
                ws.Cell("P4").SetValue("Cotizaciones");

                foreach (char letter in "BCDEFGHJKLMOP")
                    ws.Cell(string.Format("{0}17", letter)).SetFormulaA1(string.Format("SUM({0}5:{0}16)", letter));
                


                for (int i = 0; i < 12; i++)
                {
                    if (ResumenCompra.Length > i)
                    {
                        if (ResumenCompra[i] != "error")
                        {
                            lineSplitted = ResumenCompra[i].Split(';');

                            if (!string.IsNullOrWhiteSpace(ResumenCompra[i]))
                            {
                                ws.Cell(i + 5, 1).SetValue(lineSplitted[0]);

                                bool flag = false;
                                for (int k = 1; k < 8; k++)
                                {
                                    if (!string.IsNullOrWhiteSpace(lineSplitted[k]))
                                        flag = true;
                                }

                                if (flag)
                                {
                                    for (int j = 1; j < 8; j++)
                                        ws.Cell(i + 5, j + 1).SetValue(Int64.Parse(lineSplitted[j], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite));
                                }

                            }
                            else
                            {
                                mes = GetMes(i);

                                ws.Cell(i + 5, 1).SetValue(mes);
                                for (int j = 1; j < 8; j++)
                                {
                                    if (string.IsNullOrWhiteSpace(ws.Cell(i + 5, j + 1).GetValue<string>()))
                                        ws.Cell(i + 5, j + 1).SetValue(0);
                                }

                            }
                        }
                    }

                    if (ResumenVenta.Length > i)
                    {
                        if (ResumenVenta[i] != "error")
                        {
                            lineSplitted = ResumenVenta[i].Split(';');
                            if (!string.IsNullOrWhiteSpace(ResumenVenta[i]))
                            {

                                bool flag = false;
                                for (int k = 2; k < 6; k++)
                                {
                                    if (!string.IsNullOrWhiteSpace(lineSplitted[k]))
                                        flag = true;
                                }

                                if (flag)
                                {
                                    for (int j = 2; j < 6; j++)
                                        ws.Cell(i + 5, j + 8).SetValue(Int64.Parse(lineSplitted[j], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite));
                                }
                            }
                            else
                            {
                                for (int j = 2; j < 6; j++)
                                {
                                    if (string.IsNullOrWhiteSpace(ws.Cell(i + 5, j + 8).GetValue<string>()))
                                        ws.Cell(i + 5, j + 8).SetValue(0);
                                }
                            }
                        }
                    }

                    if (ResumenRemuneraciones.Length > i)
                    {
                        if (ResumenRemuneraciones[i] != "error")
                        {
                            ulong valor = 0;
                            bool flag;

                            if (!string.IsNullOrWhiteSpace(ResumenRemuneraciones[i]))
                            {
                                lineSplitted = ResumenRemuneraciones[i].Split(';');

                                flag = UInt64.TryParse(lineSplitted[0], out valor);
                                if (flag)
                                    ws.Cell(i + 5, 15).SetValue(valor);

                                flag = UInt64.TryParse(lineSplitted[1], out valor);
                                if (flag)
                                    ws.Cell(i + 5, 16).SetValue(valor);
                            }
                            else
                            {
                                if (string.IsNullOrWhiteSpace(ws.Cell(i + 5, 15).GetValue<string>()))
                                    ws.Cell(i + 5, 15).SetValue(0);
                                if (string.IsNullOrWhiteSpace(ws.Cell(i + 5, 16).GetValue<string>()))
                                    ws.Cell(i + 5, 16).SetValue(0);
                            }
                        }
                    }

                }


                ws.CellsUsed().Style.NumberFormat.Format = "#,##0";
                ws.ColumnsUsed().AdjustToContents();

                
                if (!string.IsNullOrWhiteSpace(file.FileName))
                {
                    wb.SaveAs(file.FileName);
                    infoDebugArchivo.Add("Resumen finalizado.");
                    displayStateOfProcess();
                }
                else
                {
                    infoDebugArchivo.Add("No se selecciono un archivo.");
                    displayStateOfProcess();
                }
                
            }
            catch (Exception)
            {
                infoDebugArchivo.Add("No se pudo proceder, revise no tener el archivo abierto.");
                displayStateOfProcess();
                return;
            }
            
                
        }

        private void ProcesarRemuneraciones()
        {
            string mes;
            string[] resumenRemuneraciones = { " ", " ", " ", " ", " ", " ", " ", " ", " ", " ", " ", " " };


            if (SelectorRemuneraciones.FilePaths.Length != 0)
            {
                string[] files = SelectorRemuneraciones.FilePaths;

                for (int i = 0; i < files.Length; i++)
                {
                    if (string.IsNullOrWhiteSpace(files[i])) continue;

                    string fileName = System.IO.Path.GetFileName(files[i]);

                    mes = GetMes(i);

                    resumenRemuneraciones[i] = RealizarResumenRemuneracionesMes(files[i], i);

                }

                ResumenRemuneraciones = resumenRemuneraciones;
            }
        }

        private string RealizarResumenRemuneracionesMes(string fileName, int mesIndex)
        {
            ulong sueldoPP = 0, cotizaciones = 0;
            string line;
            string[] data;

            ulong auxSueldoPP = 0;
            bool flag = false;

            var cotizacionesDic = new Dictionary<string, bool>()
            {   
                { "AFP HABITAT",  false },
                { "AFP MODELO",   false },
                
                { "AFP CAPITAL",    false},
                { "AFP CUPRUM",     false },
                { "AFP PLAN VITAL", false },
                { "AFP PROVIDA",    false },
                { "AFP UNO",         false },

                { "AFC TRABAJADOR", false },
                { "AFC EMPLEADOR",  false },
                
                { "SALUD FONASA",        false },
                { "SALUD COLMENA",       false },
                { "SALUD BANMEDICA",     false },
                { "SALUD CONSALUD",      false },
                { "SALUD CRUZ BLANCA",   false },
                { "SALUD NUEVA MASVIDA", false },
                { "SALUD MAS VIDA", false },
                { "SALUD VIDA TRES",     false },
                { "CARGAS FAMILIARES", false },
                
                { "SEGURO ACCIDENTE", false },
                { "SEGURO INVALIDEZ", false },
                { "SEGURO CCAF", false },

                { "PRESTAMO", false },


            };

            try
            {
                System.IO.StreamReader file = new System.IO.StreamReader(fileName);
                while ((line = file.ReadLine()) != null)
                {
                    data = line.Split(';');

                    string str = data[9].Trim();
                    string[] strArray = str.Split(new Char[0], StringSplitOptions.RemoveEmptyEntries);
                    string dataToCompare = "";

                    foreach (string i in strArray)
                    {
                        dataToCompare = dataToCompare + i + " ";
                    }

                    dataToCompare = dataToCompare.Trim();
                    dataToCompare = dataToCompare.ToUpper();

                    if (dataToCompare.StartsWith("REMUNERACIONES POR PAGAR"))
                    {
                        flag = UInt64.TryParse(data[8], out auxSueldoPP);

                        if (flag)
                            sueldoPP += auxSueldoPP;
                    }
                    else if (cotizacionesDic.ContainsKey(dataToCompare))
                    {
                        if(cotizacionesDic[dataToCompare] == false)
                        {
                            Tuple<ulong, bool> c = AddCotizacion(data, cotizacionesDic[dataToCompare]);
                            if (c.Item2 == true)
                            {
                                cotizacionesDic[dataToCompare] = true;
                                if(dataToCompare == "CARGAS FAMILIARES")
                                    cotizaciones -= c.Item1;
                                else
                                    cotizaciones += c.Item1;
                            }
                        }
                        

                    }

                }

                return sueldoPP.ToString() + ";" + cotizaciones.ToString();
            }
            catch
            {
                return "error";
            }
        }

        Tuple<ulong, bool> AddCotizacion(string[] data, bool seguroFlag)
        {
            ulong auxCotizacion;
            ulong aux = 0;

            if(!seguroFlag)
            {
                bool flag = UInt64.TryParse(data[8], out auxCotizacion);

                if (flag)
                {
                    if(auxCotizacion != 0)
                        return Tuple.Create(auxCotizacion, true);
                    else
                    {
                        bool flag2 = UInt64.TryParse(data[7], out auxCotizacion);
                        if (flag2)
                        {
                            return Tuple.Create(auxCotizacion, true);
                        }
                    }
                }
                else
                {
                    bool flag2 = UInt64.TryParse(data[7], out auxCotizacion);
                    if (flag2)
                    {
                        return Tuple.Create(auxCotizacion, true);
                    }
                }
            }

            return Tuple.Create(aux, true);
        }

        void displayStateOfProcess()
        {
            string aux = "";
            foreach (string info in infoDebugArchivo)
                aux += (info + Environment.NewLine);
            StateDisplayer.Text = aux;

            infoDebugArchivo = new List<string>();
        }

        private string RealizarResumenCompraMes(string fileName, int mesIndex)
        {
            long counter = 0, sd_Cr = 0, exento = 0, neto = 0, iva = 0, ivaNoRecuperable = 0, total = 0, otro = 0;
            string line, mes;
            string[] data;

            mes = GetMes(mesIndex);

            try
            {
                System.IO.StreamReader file = new System.IO.StreamReader(fileName);
                while ((line = file.ReadLine()) != null)
                {
                    if (counter != 0)
                    {
                        data = line.Split(';');
                        if (data[1] == "61")
                        {
                            for (int i = 9; i < 13; i++)
                            {
                                if (data[i] != "" && data[i] != "0")
                                    data[i] = "-" + data[i];
                            }
                            if (data[14] != "" && data[14] != "0")
                                data[14] = "-" + data[14];
                            if (data[25] != "" && data[25] != "0")
                                data[25] = "-" + data[25];
                        }

                        if (data[12] != "" && data[12] != "0")
                        {
                            if (data[10] != "" && data[10] != "0")
                            {
                                sd_Cr += Int64.Parse(data[10], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite);
                                data[10] = "0";
                            }

                        }
                        if (data[11] == "" || data[11] == "0")
                        {
                            if (data[10] != "" && data[10] != "0")
                            {
                                exento += Int64.Parse(data[10], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite);
                                data[10] = "0";
                            }

                        }

                        if (data[10] != "" && data[10] != "0")
                            neto += Int64.Parse(data[10], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite);

                        if (data[11] != "" && data[11] != "0")
                            iva += Int64.Parse(data[11], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite);
                        if (data[12] != "" && data[12] != "0")
                            ivaNoRecuperable += Int64.Parse(data[12], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite);
                        if (data[14] != "" && data[14] != "0")
                            total += Int64.Parse(data[14], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite);
                        if (data[25] != "" && data[25] != "0")
                            otro += Int64.Parse(data[25], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite);
                    }
                    counter++;
                }

                file.Close();

                return mes + ";" + sd_Cr + ";" + exento + ";" + neto + ";" + iva + ";" + ivaNoRecuperable + ";" + total + ";" + otro;
            }
            catch
            {
                return "error";
            }
            
        }

        private string GetMes(int index)
        {
            switch (index)
            {
                case 0:
                    return "Enero";
                case 1:
                    return "Febrero";
                case 2:
                    return "Marzo";
                case 3:
                    return "Abril";
                case 4:
                    return "Mayo";
                case 5:
                    return "Junio";
                case 6:
                    return "Julio";
                case 7:
                    return "Agosto";
                case 8:
                    return "Septiembre";
                case 9:
                    return "Octubre";
                case 10:
                    return "Noviembre";
                case 11:
                    return "Diciembre";

                default:
                    return "error";
            }
            
        }

        private void ProcesarVentas()
        {
            string[] resumenVenta = { " ", " ", " ", " ", " ", " ", " ", " ", " ", " ", " ", " " };

            if (SelectorVentas.FilePaths.Length != 0)
            {
                string[] files = SelectorVentas.FilePaths;

                for (int i = 0; i < files.Length; i++)
                {
                    if (string.IsNullOrWhiteSpace(files[i])) continue;

                    string fileName = System.IO.Path.GetFileName(files[i]);
                    if (fileName.StartsWith("RCV_RESUMEN_VENTA_"))
                        resumenVenta[i] = RealizarResumenVentaMes(files[i], i);
                    else
                        infoDebugArchivo.Add(string.Format("Nombre del archivo '{0}' no inicia con: RCV_RESUMEN_VENTA_", fileName));
                }
                
                ResumenVenta = resumenVenta;
            }
        }

        private string RealizarResumenVentaMes(string fileName, int mesIndex)
        {
            long counter = 0, exento = 0, neto = 0, iva = 0, total = 0;
            string line, mes;
            string[] data;

            mes = GetMes(mesIndex);

            try
            {
                System.IO.StreamReader file = new System.IO.StreamReader(fileName);
                while ((line = file.ReadLine()) != null)
                {
                    if (counter != 0)
                    {
                        data = line.Split(';');
                        if (data[0].Substring(data[0].Length - 4) == "(61)")
                        {
                            for(int i = 2; i < 6; i++)
                            {
                                data[i] = "-" + data[i];
                            }
                        }

                        exento += Int64.Parse(data[2], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite);
                        neto   += Int64.Parse(data[3], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite);
                        iva    += Int64.Parse(data[4], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite);
                        total  += Int64.Parse(data[5], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite);
                    }
                    counter++;
                }

                file.Close();

                return ";;" + exento + ";" + neto + ";" + iva + ";" + total;
            }
            catch
            {
                return "error";
            }
        }

        private void BtnResumir_Click(object sender, RoutedEventArgs e)
        {
            RealizarResumen();
        }

        private void BtnReset_Click(object sender, RoutedEventArgs e)
        {
            Nombre.Text = "";
            SelectorCompras.Visibility = Visibility.Hidden;
            SelectorVentas.Visibility = Visibility.Hidden;
            SelectorRemuneraciones.Visibility = Visibility.Hidden;

            DropperCompras.ResetFilePaths();
            DropperVentas.ResetFilePaths();
            DropperRemuneraciones.ResetFilePaths();

            SelectorCompras.ResetFilesDisplayed();
            SelectorVentas.ResetFilesDisplayed();
            SelectorRemuneraciones.ResetFilesDisplayed();

            DropperCompras.Visibility = Visibility.Visible;
            DropperVentas.Visibility = Visibility.Visible;
            DropperRemuneraciones.Visibility = Visibility.Visible;

            infoDebugArchivo = new List<string>();
            displayStateOfProcess();
        }

        private void BtnGenLibroCaja(object sender, RoutedEventArgs e)
        {
            try
            {
                XLWorkbook wb;
                IXLWorksheet ws;

                string wsName = "Sheet1";

                if (!excelSeleccionado) proceder = false;

                if (!proceder)
                {
                    infoDebugArchivo.Add("No se pudo proceder, revise haber seleccionado un archivo.");
                    displayStateOfProcess();
                    return;
                }

                if (!string.IsNullOrWhiteSpace(Usuario))
                    wsName = Usuario;

                
                wb = new XLWorkbook(file.FileName);
                if (!wb.Worksheets.Contains(wsName))
                    ws = wb.Worksheets.Add(wsName);
                else
                    ws = wb.Worksheet(wsName);
                

                

                ws.Range("B22:E22").Merge();
                ws.Cell("B22").SetValue("LIBRO CAJA");
                ws.Cell("B22").Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);

                int firstRow = 24, sOffset = 9, offset, fila;

                ws.Cell(24, "A").SetValue("FECHA");
                for (int i = 0; i < 12; i++)
                {
                    offset = sOffset * i;
                    fila = firstRow + offset;

                    ws.Cell(fila, "B").SetValue("DETALLE");
                    ws.Cell(fila, "C").SetValue("DEBE");
                    ws.Cell(fila, "D").SetValue("HABER");
                    ws.Cell(fila, "E").SetValue("SALDO");

                    ws.Cell(fila + 1, "B").SetValue("Saldo inicial");
                    ws.Cell(fila + 2, "B").SetValue("Pago cotiz mes/año");
                    ws.Cell(fila + 3, "B").SetValue("Pago f/29");
                    ws.Cell(fila + 4, "B").SetValue("Cent registro ventas");
                    ws.Cell(fila + 5, "B").SetValue("Cent registro compras");
                    ws.Cell(fila + 6, "B").SetValue("Pago sueldos");
                    ws.Cell(fila + 7, "B").SetValue("Total del mes");
                    ws.Cell(fila + 4, "A").SetValue(GetMes(i));

                    if (i > 0)
                        ws.Cell(fila + 1, "E").SetFormulaA1(string.Format("+E{0}", fila-2));

                    for (int j = 2; j < 7; j++)
                        ws.Cell(fila + j, "E").SetFormulaA1(string.Format("=C{0}-D{0}+E{1}", fila + j, fila + j - 1));

                    foreach (char c in "CDE")
                        ws.Cell(fila + 7, c.ToString()).SetFormulaA1(string.Format("=SUM(" + c.ToString() + "{0}:" + c.ToString() + "{1})", fila + 1, fila + 6));

                    ws.Cell(fila + 4, "C").SetFormulaA1(string.Format("=+M{0}", firstRow + i - 19));
                    ws.Cell(fila + 5, "D").SetFormulaA1(string.Format("=+G{0}", firstRow + i - 19));
                    ws.Cell(fila + 6, "D").SetFormulaA1(string.Format("=+O{0}", firstRow + i - 19));


                    ws.CellsUsed().Style.NumberFormat.Format = "#,##0";
                    ws.ColumnsUsed().AdjustToContents();
                }

                
                if (!string.IsNullOrWhiteSpace(file.FileName))
                {
                    wb.SaveAs(file.FileName);
                    infoDebugArchivo.Add("Libro caja añadido");

                }
                else
                {
                    infoDebugArchivo.Add("No se selecciono un archivo.");
                }
                
                displayStateOfProcess();
            }
            catch (Exception)
            {

                infoDebugArchivo.Add("No se pudo proceder, revise no tener el archivo abierto.");
                displayStateOfProcess();
                return;
            }
        }

        private void ChangeExcel_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                this.file = new OpenFileDialog();
                file.Filter = "Excel Files | *.xlsx";
                

                if (this.file.ShowDialog() == true)
                {
                    ExcelFile.Text = System.IO.Path.GetFileName(file.FileName);
                    excelSeleccionado = true;
                }

            }
            catch (Exception)
            {
                infoDebugArchivo.Add("Archivo esta siendo usado");
                displayStateOfProcess();

                proceder = false;
                return;
            }

        }

    }

}
