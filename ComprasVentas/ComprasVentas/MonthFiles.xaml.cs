using Microsoft.Win32;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace ComprasVentas
{
    /// <summary>
    /// Interaction logic for MonthFiles.xaml
    /// </summary>
    public partial class MonthFiles : UserControl
    {
        public MonthFiles()
        {
            InitializeComponent();

            filesToDisplay = new TextBlock[] { FileEnero, FileFebrero, FileMarzo, FileAbril, FileMayo, FileJunio,
                                               FileJulio, FileAgosto, FileSeptiembre, FileOctubre, FileNoviembre, 
                                               FileDiciembre };

            FilePaths = new string[12] { "", "", "", "", "", "", "", "", "", "", "", "" };
        }

        public TextBlock[] filesToDisplay { get; set; }

        public string Titulo { get; set; }

        public string[] FilePaths { get; set; }

        public string GetFilePath(uint index) 
        {
            if (index < FilePaths.Length)
                return FilePaths[index];
            return "";
        } 

        public void ReplaceFilePath(uint index, string filePath) 
        {
            if (index > filesToDisplay.Length) return;

            string fName = System.IO.Path.GetFileName(filePath);
            if (string.IsNullOrWhiteSpace(fName)) return;

            var bc = new BrushConverter();
            string errorColor = "#910707";
            string goodColor  = "#0b6100";
            string background = goodColor;
            
            if(!fName.EndsWith("_contabilidad.csv"))
            { 
                string comparador = (index + 1).ToString() + ".csv";
                if ((index + 1) < 10)
                    comparador = "0" + comparador;

                if (!fName.EndsWith(comparador))
                    background = errorColor;
                else if (Titulo == "Ventas" && !fName.StartsWith("RCV_RESUMEN_VENTA_"))
                    background = errorColor;
                else if (Titulo == "Compras" && !fName.StartsWith("RCV_COMPRA_REGISTRO_"))
                    background = errorColor;
            }else
            {
                if (Titulo != "Remuneraciones")
                    background = errorColor;
            }

            FilePaths[index] = filePath;
            filesToDisplay[index].Text = fName;
            filesToDisplay[index].Background = (Brush)bc.ConvertFrom(background);
            
        }

        public void ResetFilesDisplayed()
        {
            var bc = new BrushConverter();
            string defaultColor = "#53354a";

            FilePaths = new string[] { "", "", "", "", "", "", "", "", "", "", "", "" };

            for(uint i = 0; i < filesToDisplay.Length; i++)
            {
                filesToDisplay[i].Text = "";
                filesToDisplay[i].Background = (Brush)bc.ConvertFrom(defaultColor);
            }
        }

        private void ChangeFile_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog file = new OpenFileDialog();
            file.Filter = "CSV Files | *.csv";

            if (file.ShowDialog() == true)
            {
                if (sender.Equals(EneroBtn))
                    ReplaceFilePath(0, file.FileName);
                else if (sender.Equals(FebreroBtn))
                    ReplaceFilePath(1, file.FileName);
                else if (sender.Equals(MarzoBtn))
                    ReplaceFilePath(2, file.FileName);
                else if (sender.Equals(AbrilBtn))
                    ReplaceFilePath(3, file.FileName);
                else if (sender.Equals(MayoBtn))
                    ReplaceFilePath(4, file.FileName);
                else if (sender.Equals(JunioBtn))
                    ReplaceFilePath(5, file.FileName);
                else if (sender.Equals(JulioBtn))
                    ReplaceFilePath(6, file.FileName);
                else if (sender.Equals(AgostoBtn))
                    ReplaceFilePath(7, file.FileName);
                else if (sender.Equals(SeptiembreBtn))
                    ReplaceFilePath(8, file.FileName);
                else if (sender.Equals(OctubreBtn))
                    ReplaceFilePath(9, file.FileName);
                else if (sender.Equals(NoviembreBtn))
                    ReplaceFilePath(10, file.FileName);
                else if (sender.Equals(DiciembreBtn))
                    ReplaceFilePath(11, file.FileName);

            }

        }
    }
}
