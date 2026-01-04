using System;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;


namespace ComprasVentas
{
    /// <summary>
    /// Interaction logic for DropFiles.xaml
    /// </summary>
    public partial class DropFiles : UserControl
    {
        private string[] _filesPaths = new string[] { "", "", "", "", "", "", "", "", "", "", "", "" };
        private string _titulo;

        private MonthFiles _monthFiles;

        public MonthFiles MonthFiles
        {
            get { return _monthFiles; }
            set { _monthFiles = value; }
        }

        public string[] FilesPaths
        {
            get { return _filesPaths; }
            set { _filesPaths = value; }
        }

        public void ResetFilePaths()
        {
            FilesPaths = new string[] { "", "", "", "", "", "", "", "", "", "", "", "" };
        }

        public string Titulo
        {
            get { return _titulo; }
            set 
            {
                string aux = string.Format("Registro de {0}", value);
                titulo.Text = aux;
                _titulo = aux;
            }
        }

        public DropFiles()
        {
            InitializeComponent();
        }

        private void FilesUploaded_Drop(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string mes = "";
                string[] auxFilePaths = new string[12] {"","","","","","","","","","","","" };
                int offset = 0;

                foreach (string filePath in (string[])e.Data.GetData(DataFormats.FileDrop))
                {

                    if (filePath.EndsWith("_contabilidad.csv")) offset = 19;
                    else offset = 6;

                    mes = filePath.Substring(filePath.Length - offset).Substring(0, 2);
                    int nMes;
                    bool flag = Int32.TryParse(mes, out nMes);

                    if (flag)
                    {
                        if (nMes < 13 && nMes > 0)
                        {
                            nMes -= 1;
                            auxFilePaths[nMes] = filePath;
                        }
                    }

                }
                

                FilesPaths = auxFilePaths;
                
                Visibility = Visibility.Hidden;

                if (MonthFiles == null) return;

                for (uint i = 0; (i < FilesPaths.Length && i < 12); i++)
                    MonthFiles.ReplaceFilePath(i, FilesPaths[i]);
                MonthFiles.Visibility = Visibility.Visible;
            }
        }
    }
}
