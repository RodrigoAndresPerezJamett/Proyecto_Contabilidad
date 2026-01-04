using Caliburn.Micro;
using Contabilidad.Models;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Contabilidad.ViewModels
{
    public class ShellViewModel : Screen
    {
        private BindableCollection<AfpModel> _afp = new BindableCollection<AfpModel>();
        private AfpModel _selectedAfp;

        private BindableCollection<IsapreModel> _isapre = new BindableCollection<IsapreModel>();
        private IsapreModel _selectedIsapre;

        private int _liquido;



        public ShellViewModel()
        {
            Afp.Add(new AfpModel { Nombre = "Capital", Tasa = 11.44 });
            Afp.Add(new AfpModel { Nombre = "Cuprum", Tasa = 11.44 });
            Afp.Add(new AfpModel { Nombre = "Habitat", Tasa = 11.27 });
            Afp.Add(new AfpModel { Nombre = "Plan Vital", Tasa = 11.16 });
            Afp.Add(new AfpModel { Nombre = "Provida", Tasa = 11.45 });
            Afp.Add(new AfpModel { Nombre = "Modelo", Tasa = 10.77 });
            Afp.Add(new AfpModel { Nombre = "Uno", Tasa = 10.69 });

            Isapre.Add(new IsapreModel { Nombre = "Fonasa", Tasa = 7.0 });
            Isapre.Add(new IsapreModel { Nombre = "Otra", Tasa = 1.0 });
        }

        public BindableCollection<AfpModel> Afp
        {
            get { return _afp; }
            set { _afp = value; }
        }

        public AfpModel SelectedAfp
        {
            get { return _selectedAfp; }
            set
            {
                _selectedAfp = value;
                NotifyOfPropertyChange(() => SelectedAfp);
                NotifyOfPropertyChange(() => Sueldo);
            }
        }

        public BindableCollection<IsapreModel> Isapre
        {
            get { return _isapre; }
            set { _isapre = value; }
        }

        public IsapreModel SelectedIsapre
        {
            get { return _selectedIsapre; }
            set {
                _selectedIsapre = value;
                NotifyOfPropertyChange(() => SelectedIsapre);
                NotifyOfPropertyChange(() => Sueldo);
            }
        }

        public int Liquido
        {
            get { return _liquido; }
            set {
                _liquido = value;
                NotifyOfPropertyChange(() => Sueldo);
            }
        }

        public double PorcentajeCotizacion
        {
            get {
                if(SelectedIsapre != null && SelectedAfp != null)
                    return SelectedIsapre.Tasa + SelectedAfp.Tasa;
                return 0;
            }
        }

        public int Prevision
        {
            get
            {
                double prevision = (Liquido * PorcentajeCotizacion) / (100.0 - PorcentajeCotizacion);
                return (int) prevision;
            }
        }

        public int Sueldo
        {
            get { return Prevision + Liquido; }
        }
    }
}
