using MercadoLivreUpdaterApp.MercadoLivreUpdaterApp;

namespace MercadoLivreUpdaterApp
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        private void BtnAtualizarML_Click(object sender, EventArgs e)
        {
            MercadoLivreUpdater updater = new MercadoLivreUpdater();
            updater.IniciarAtualizacao();
        }
    }
}
