using System;
using System.Windows.Forms;
using excel = Microsoft.Office.Interop.Excel;

namespace ProfittoSinistri
{
    public partial class wMainVPS : Form
    {
        //Variabili indispensabili per il calcolo.
        private double sinistriTotali = 0.00, sinistriElaborati = 0.00, sinistriArchiviati = 0.00;
        //Datatable dove salvare i dati.
        private System.Data.DataTable _dt = new System.Data.DataTable("VelocitaProfitto");
        private string fileNameXML = ""; //Nome del file XML da salvare
        
        //Inizializzazione dei componenti
        public wMainVPS()
        {
            InitializeComponent();
        }

        //Costruttore della classe
        public double VelocitaProfittoSinistro { get; set; }

        //Carico il datatable al caricamento della finestra
        private void wMainVPS_Load(object sender, EventArgs e)
        {
            //Aggiungo le colonne al datatable.
            _dt.Columns.Add("Data_VPS", typeof(DateTime));
            _dt.Columns.Add("SinistriTotali", typeof(double));
            _dt.Columns.Add("SinistrriArchiviati", typeof(double));
            _dt.Columns.Add("SinistriElaborati", typeof(double));
            _dt.Columns.Add("ProfittoPerc", typeof(double));
        }

        //Evento di esportazione del lavoro
        private void btnExport_Click(object sender, EventArgs e)
        {
            if (_dt.Rows.Count == 0) {
                MessageBox.Show("Nessuna elaborazione da esportare!",
                    "Attenzione", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            //Se ho già un file salvato allora scrivo su questo.
            if (!String.IsNullOrEmpty(fileNameXML))
            {
                excel.Application xlsApp = new excel.Application();

                //_dt.WriteXml(fileNameXML);
            }
            else
            {
                //Altrimento lo salvo.
                SaveFileDialog sfd = new SaveFileDialog
                {
                    Filter = "File Excel (*.xlsx)|*.xlsx"
                };

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    exportExcel(sfd.FileName);
                    //_dt.WriteXml(sfd.FileName);
                    fileNameXML = sfd.FileName; //Imposto il file name per ulteriori salvataggi futuri.
                }
            }

        }

        //Evento di caricamento del lavoro precedente
        private void btnLoadXML_Click(object sender, EventArgs e) 
        {
            //Apro la finestra di selezione del file XML salvato e carico il datatable.
            OpenFileDialog ofd = new OpenFileDialog
            {
                Filter = "File XML (*.xml)|*.xml"
            };

            if (ofd.ShowDialog() == DialogResult.OK) {
                fileNameXML = ofd.FileName;
                _dt.ReadXml(fileNameXML);
                dataGridView1.DataSource = _dt;
            }
        }

        //Calcolo della velocità di profitto dei sinistri.
        private void btnEvaluateVPS_Click(object sender, EventArgs e)
        {
            bool controllo = checkValues();

            if (!controllo) {
                MessageBox.Show("Alcuni parametri mancanti: Sinistri totali, Sinistri elaborati!",
                    "Attenzione", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (String.IsNullOrEmpty(txtSxArchivied.Text))
                txtSxArchivied.Text = "0";

            //Converto tutto in double.
            sinistriTotali = Convert.ToDouble(txtSxTotal.Text);
            sinistriElaborati = Convert.ToDouble(txtSxElaborated.Text);
            sinistriArchiviati = Convert.ToDouble(txtSxArchivied.Text);

            //Calcolo la velocità di profitto e aggiungo le righe al datatable.
            VelocitaProfittoSinistro = (double) (sinistriElaborati / (sinistriTotali - sinistriArchiviati));
            VelocitaProfittoSinistro = VelocitaProfittoSinistro * 100;
            txtVPS.Text = VelocitaProfittoSinistro.ToString("N2");

            addValuesToList();

        }

        private void btnChiudi_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Assicurarsi di aver salvato il lavoro.",
                            "Attenzione",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Exclamation);
            this.Close();
        }

        private void btnAiuto_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Inserire i parametri di:"+
                            "\n-Sinistri totali, ovvero i sinistri lavorati nella giornata lavorativa;"+   
                            "\n-Sinistri archiviati, ovvero i sinistri che non sono stati elaborati (sinistri senza seguito);"+
                            "\n-Sinistri elaborati, ovvero i sinistri completati."+
                            "\nI campi Sinistri totali e Sinistri elaborati SONO OBBLIGATORI!"+
                            "\nPer calcolare la velocità di profitto premere 'Calcola VPS'.",
                            "Informazioni", 
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);
        }

        //Aggiungo la riga al datatable.
        protected void addValuesToList() {
            _dt.Rows.Add(DateTime.Today, sinistriTotali, sinistriArchiviati, sinistriElaborati, Math.Round(VelocitaProfittoSinistro,2));
            dataGridView1.DataSource = _dt;
        }

        //Controllo i parametri di ingresso per il calcolo
        protected bool checkValues() {
            bool checkOK = true;
            if (String.IsNullOrEmpty(txtSxTotal.Text)&&String.IsNullOrEmpty(txtSxElaborated.Text)) {
                checkOK = false;
            }
            return checkOK;
        }

        protected void exportExcel(string fName) {
            excel.Application xlsApp = new excel.Application();
        }

    }
}
