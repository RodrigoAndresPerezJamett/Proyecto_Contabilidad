using MvvmCross.ViewModels;
using MvxStarter.Core.Models;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Text;


namespace MvxStarter.Core.ViewModels
{
    public class SueldoViewModel : MvxViewModel
    {
        private ObservableCollection<AfpModel> _afps = new ObservableCollection<AfpModel>();
        private AfpModel _selectedAfp;

        private ObservableCollection<IsapreModel> _isapres = new ObservableCollection<IsapreModel>();
        private IsapreModel _selectedIsapre;

        private ObservableCollection<SegCesantiaModel> _segurosCesantia = new ObservableCollection<SegCesantiaModel>();
        private SegCesantiaModel _selectedTipoContrato;
        private SegCesantiaModel _selectedTipoOcupacion;

        private int _liquido;
        private double _selectedTipoSeguroCesantia;

        public SueldoViewModel()
        {
            Afps.Add(new AfpModel { Nombre = "Capital", Tasa = 11.44 });
            Afps.Add(new AfpModel { Nombre = "Cuprum", Tasa = 11.44 });
            Afps.Add(new AfpModel { Nombre = "Habitat", Tasa = 11.27 });
            Afps.Add(new AfpModel { Nombre = "Plan Vital", Tasa = 11.16 });
            Afps.Add(new AfpModel { Nombre = "Provida", Tasa = 11.45 });
            Afps.Add(new AfpModel { Nombre = "Modelo", Tasa = 10.77 });
            Afps.Add(new AfpModel { Nombre = "Uno", Tasa = 10.69 });

            Isapres.Add(new IsapreModel { Nombre = "Fonasa", Tasa = 7.0 });
            Isapres.Add(new IsapreModel { Nombre = "Otra", Tasa = 1.0 });

            SegurosCesantia.Add(new SegCesantiaModel { TipoContrato = "Indefinido", TipoOcupacion = "Empleador" });
            SegurosCesantia.Add(new SegCesantiaModel { TipoContrato = "Plazo", TipoOcupacion = "Trabajador"});
        }

        public double TasaAfp
        {
            get { 
                if(SelectedAfp != null)
                    return SelectedAfp.Tasa;
                return 0;
            }
        }

        public double TasaIsapre 
        { 
            get
            {
                if (SelectedIsapre != null)
                    return SelectedIsapre.Tasa;
                return 0;
            }
        }

        public ObservableCollection<AfpModel> Afps
        {
            get { return _afps; }
            set { _afps = value; } 
        }

        public ObservableCollection<IsapreModel> Isapres
        {
            get { return _isapres; }
            set { _isapres = value; }
        }

        public AfpModel SelectedAfp
        {
            get { return _selectedAfp; }
            set 
            {
                SetProperty(ref _selectedAfp, value);
                RaisePropertyChanged(() => TasaAfp);
                RaisePropertyChanged(() => Prevision);
                RaisePropertyChanged(() => Sueldo);
            }
        }

        public IsapreModel SelectedIsapre
        {
            get { return _selectedIsapre; }
            set
            {
                SetProperty(ref _selectedIsapre, value);
                RaisePropertyChanged(() => TasaIsapre);
                RaisePropertyChanged(() => Prevision);
                RaisePropertyChanged(() => Sueldo);
            }
        }

        public ObservableCollection<SegCesantiaModel> SegurosCesantia
        {
            get { return _segurosCesantia; }
            set { SetProperty(ref _segurosCesantia, value); }
        }

        public SegCesantiaModel SelectedTipoContrato
        {
            get { return _selectedTipoContrato; }
            set 
            {
                SetProperty(ref _selectedTipoContrato, value);
                RaisePropertyChanged(() => SelectedSeguroCesantia);
                RaisePropertyChanged(() => Prevision);
                RaisePropertyChanged(() => Sueldo);
            }
        }
        public SegCesantiaModel SelectedTipoOcupacion
        {
            get { return _selectedTipoOcupacion; }
            set 
            {
                SetProperty(ref _selectedTipoOcupacion, value);
                RaisePropertyChanged(() => SelectedSeguroCesantia);
                RaisePropertyChanged(() => Prevision);
                RaisePropertyChanged(() => Sueldo);
            }
        }

        public double SelectedSeguroCesantia 
        {
            get {

                if (SelectedTipoContrato != null && SelectedTipoOcupacion != null)
                {
                    if (SelectedTipoContrato.TipoContrato == "Indefinido" && SelectedTipoOcupacion.TipoOcupacion == "Trabajador")
                        SetProperty(ref _selectedTipoSeguroCesantia, 0.6);

                    else if (SelectedTipoContrato.TipoContrato == "Indefinido" && SelectedTipoOcupacion.TipoOcupacion == "Empleador")
                        SetProperty(ref _selectedTipoSeguroCesantia, 2.4);

                    else if (SelectedTipoContrato.TipoContrato == "Plazo" && SelectedTipoOcupacion.TipoOcupacion == "Empleador")
                        SetProperty(ref _selectedTipoSeguroCesantia, 3.4);
                    else
                        SetProperty(ref _selectedTipoSeguroCesantia, 0.0);
                }
                else
                    SetProperty(ref _selectedTipoSeguroCesantia, 0.0);

                return _selectedTipoSeguroCesantia;
            }
        }

        public int Liquido
        {
            get { return _liquido; }
            set
            {
                _liquido = value;
                RaisePropertyChanged(() => Prevision);
                RaisePropertyChanged(() => Sueldo);
            }
        }

        public double PorcentajeCotizacion
        {
            get
            {
                double tasaTotal = 0.0;

                if (SelectedIsapre != null)
                    tasaTotal += SelectedIsapre.Tasa;
                if (SelectedAfp != null)
                    tasaTotal += SelectedAfp.Tasa;
                if(SelectedTipoOcupacion != null && SelectedTipoContrato != null)
                    tasaTotal += SelectedSeguroCesantia;

                return tasaTotal;
            }
        }

        public int Prevision
        {
            get
            {
                double prevision = (Liquido * PorcentajeCotizacion) / (100.0 - PorcentajeCotizacion);
                return (int)prevision;
            }
        }

        public int Sueldo
        {
            get { return Prevision + Liquido; }
        }
    }
}
