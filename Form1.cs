using Microsoft.Office.Interop.Excel;
using System;
using System.Windows;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.OleDb;
using System.Diagnostics.Eventing.Reader;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Collections;
using System.Diagnostics;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using System.Net.NetworkInformation;
using System.Threading;
using System.Reflection;
using System.Media;
using System.Runtime.Remoting.Lifetime;
using System.Security.Policy;
using System.Runtime.Remoting.Contexts;
using Excel = Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;
using System.Net;
using System.Xml.Linq;


namespace Steco_Excel_ence_
{
    public partial class Form : System.Windows.Forms.Form
    {
        string nomdutexte;
        string dateAsText;
        string heureateAsText;
        int recordCount;
        string filename;
        string filename2;
        string filename3;
        string filenam8;
        string filenameXLS;
        string filenameDWG;
        string s;
        int counter;
        string pathes;
        int nombredePDF;
        int nombredeDXF;
        int nombredeTAG;
        int nombredeJPEG;
        int nombredeTraçage;
        int nombredeDWG;
        int nombredelignetraitée;
        int nombredeplantracé;
        int nombre;
        StreamWriter st;
        string choix;
        int controle;
        int nombrePrefixes;
        string cheminFichier;


        public Form()
        {
            InitializeComponent();
            killprocess();
            this.colonne.SelectedIndex = 19;//0
            this.iris.SelectedIndex = 18;//8
            this.Fabrication.SelectedIndex = 8;//2
            this.Camion.SelectedIndex = 40;//3
            this.MaximizeBox = false;
            this.FormBorderStyle = FormBorderStyle.FixedSingle;

            //pathes = "O:\\3_Standards_Clients\\Argumat"; // l'adresse de la bibliothèque, à changer ou à ajouter si besoin
        }


        private void ouvrir_Click(object sender, EventArgs e)
        {
            
            readExcel();

        }

        public void killprocess()
        {

            Process[] prc = Process.GetProcesses();

            for (int i = 0, loopTo = prc.Length - 1; i <= loopTo; i++)
            {
                if (prc[i].ProcessName == "EXCEL")
                {
                    prc[i].Kill();
                }
            }
            return;
        }


        public static int GetTableRows(string fileName)
        {
            Microsoft.Office.Interop.Excel.Application xlApp = new Microsoft.Office.Interop.Excel.Application();

            var xlWorkbook = xlApp.Workbooks.Open(@fileName);

            Microsoft.Office.Interop.Excel._Worksheet xlWorksheet = xlWorkbook.Sheets[1];
            Microsoft.Office.Interop.Excel.Range xlRange = xlWorksheet.UsedRange;
            int rowCount = xlRange.Rows.Count;
            return rowCount;
        }


        private void readExcel()
        {
            Excel.Application excelApp = new Excel.Application();
            Excel.Workbook workbook = excelApp.Workbooks.Add();
            excelApp.Quit();
            

            // Libérer les objets COM
            Marshal.ReleaseComObject(workbook);
            Marshal.ReleaseComObject(excelApp);

            workbook = null;
            excelApp = null;

            // Forcer le garbage collector
            GC.Collect();
            GC.WaitForPendingFinalizers();

            ouvrir.Enabled = false;
            colonne.Enabled = false;
            iris.Enabled = false;
            Fabrication.Enabled = false;
            Camion.Enabled = false;
            action.Text = "en attente...";
            OFD1.Filter = "Données|*.xlsx||*.xls";
            OFD1.FileName = "";
            OFD1.Title = "Chargement du doc Excel";
            OFD1.ShowDialog();
            if (OFD1.FileName != "")
            {
                
                adresse.ForeColor = Color.Blue; 
                adresse.Text = OFD1.FileName;
                Stopwatch stopWatch = new Stopwatch();
                stopWatch.Start();
                killprocess();
                StreamReader sr = new StreamReader(OFD1.FileName);
                adresse.ForeColor = Color.Green;
                adresse.Text = Path.GetFileName(OFD1.FileName);
                ArecupererBOX.Enabled = false;
                sr.Close();
                shoot();
                var lines = File.ReadLines(@System.Windows.Forms.Application.StartupPath + "//" + nomdutexte + "//Liste.txt").Count();
                nombre = lines - 2;
                action.Text = "en attente de " + nombre + " lignes à traiter";
                Go();
                ouvrir.Enabled = true;
                colonne.Enabled = true;
                iris.Enabled = true;

                ArecupererBOX.Enabled = true;
                action.Enabled = true;

                stopWatch.Stop();
                TimeSpan ts = stopWatch.Elapsed;
                string elapsedTime = String.Format("{0:00}min {1:00}s", ts.Minutes, ts.Seconds); //définition du chrono
                MessageBox.Show("Recherche terminée en :\n" + elapsedTime, "Steco Excel(ence)");

                return;
            }
            else
            {
                adresse.Text = "en attente...";
                killprocess();
                action.Enabled = false;
                ArecupererBOX.Enabled = true;
                ouvrir.Enabled = true;
                colonne.Enabled = true;
                Fabrication.Enabled = true;
                Camion.Enabled = true;
                iris.Enabled = true;
                return;
            }
        }

        private void scan_Click(object sender, EventArgs e)
        {
        }

        public void shoot()
        {
            adresse.Text = "création de la Liste des plans de la nomenclature...";
            pathes = BiblioAdresse.Text;
            StreamReader sr = new StreamReader(OFD1.FileName);
            string filePath = Path.GetFullPath(OFD1.FileName);

            dateAsText = DateTime.Now.ToString("dddd dd MMMM yyyy"); // date
            heureateAsText = DateTime.Now.ToString("HH") + "h" + DateTime.Now.ToString("mm") + "min" + DateTime.Now.ToString("ss") + "s"; // heure

            DirectoryInfo di = Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "//" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText); // création du dossier de reception
            StreamWriter sw = new StreamWriter(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt"); //création du nom de dumpeur

            using (FileStream fs = File.Create(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien 2.txt")) // création du fichier récap des plans tracé
            {
                // Rien à écrire, on le laisse vide, sera rempli plus tard
            }
            sr.Close();
            nomdutexte = Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText;

            int nombredeligne = GetTableRows(filePath); //recherche du nombre de lignes

            Microsoft.Office.Interop.Excel.Application excel = new Microsoft.Office.Interop.Excel.Application(); // pour travailler Excel
            Workbook wb; // adresse du document Excel
            Worksheet ws; // page du document Excel
            wb = excel.Workbooks.Open(filePath);
            ws = wb.Worksheets[1]; // feuille défini par l'opérateur

            recordCount = nombredeligne; //nombre de lignes/cellules à dumper

            int counter = 7;
            while (counter <= recordCount) // début d'incrémentation
            { 

                Range cell = ws.Range[colonne.Text + counter];
                Range cellIris = ws.Range[iris.Text + counter];
                Range cellFabrication = ws.Range[Fabrication.Text + counter];
                Range cellCamion = ws.Range[Camion.Text + counter];
                if ((cell.Value != null) && (cellIris.Value == "ST1") && (cellFabrication.Value == "F") && cellCamion.Value == null) // si cellule nulle et pas de X dans la colonne IRIS
                {
                    sw.WriteLine(cell.Value);
                }
                counter++;  // on incrémente, counter = counter + 1


            }
            if (counter >= recordCount) // fin de l'incrémentation
            {
                sw.Close();
                wb.Close();
                killprocess(); // on tue tous les processus EXCEL en cours
                Reductiondutxt(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
                File.AppendAllText(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt", Environment.NewLine + "-----"); 
                adresse.ForeColor = System.Drawing.SystemColors.WindowText;
                adresse.ForeColor = Color.Blue;
                adresse.Text = Path.GetFileName(OFD1.FileName);
                action.ForeColor = System.Drawing.SystemColors.WindowText;
                action.Text = "fichier Liste.txt nettoyé et trié, en attente..."; // affichage de l'action en cours
                return;
            }
            

        }


        private void Reductiondutxt(string cheminFichier) // tris : alphabetique et doublons
        {
            
            // Lire toutes les lignes
            var lignes = File.ReadAllLines(cheminFichier);

            // Stocker les préfixes uniques (8 premiers caractères)
            HashSet<string> prefixesUniques = new HashSet<string>();

            foreach (var ligne in lignes)
            {
                if (string.IsNullOrWhiteSpace(ligne))
                    continue;

                string prefixe = ligne.Length >= 8 ? ligne.Substring(0, 8) : ligne;

                prefixesUniques.Add(prefixe); // HashSet évite les doublons
            }

            // Trier les préfixes
            var prefixesTriés = prefixesUniques
                .OrderBy(p => p, StringComparer.CurrentCultureIgnoreCase)
                .ToList();

            // Écrire dans le fichier (écrasement)
            File.WriteAllLines(cheminFichier, prefixesTriés);

            Console.WriteLine("✅ Nettoyage et tri terminés !");
            
        }
        

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void Go()
        {
            action.ForeColor = Color.Red;
            ouvrir.Enabled = false;
            colonne.Enabled = false;
            iris.Enabled = false;
            Fabrication.Enabled = false;
            Camion.Enabled = false;
            ArecupererBOX.Enabled = false;
                       
            recordCount = recordCount - 6;
            nombredePDF = 0;
            nombredeDWG = 0;
            nombredeTAG = 0;
            nombredeJPEG = 0;
            nombredeTraçage= 0;
            nombredeDXF = 0;
            nombredeplantracé = 0;
            nombrePrefixes = 0;



            if (PDF.Checked == true)
            { action.Text = ("recherche de PDF (plans modifiés par STECO)..."); // affichage de l'action recherche de 
                Thread PDFer = new Thread(CopiedesfichiersPDF); // évite les freezes
                choix = "Plan(s) modifié(s) par STECO en PDF";
                PDFer.Start();
                PDFer.Join();
            }

            if (DWG.Checked == true) // DXF et DWG
            {
                action.Text = ("recherche de DWG (plan client modifié)...\n\n   " + nombredePDF + " Plan(s) modifié(s) par STECO en PDF récupéré(s)"); // affichage de l'action recherche de 
                Thread DWGer = new Thread(CopiedesfichiersDWG); // évite les freezes
                choix = "Plans IRIS en DWG";
                DWGer.Start();
                DWGer.Join();
            }

            if (TAG.Checked == true)
            {
                action.Text = ("recherche de TAG (traçage informatique)...\n\n   " + nombredePDF + " Plan(s) modifié(s) par STECO en PDF récupéré(s)\n   " + nombredeDWG + " DWG récupéré(s) (plans client)"); // affichage de l'action recherche de 
                Thread TAGer = new Thread(CopiedesfichiersTag); // évite les freezes
                choix = "Traçages en TAG ou JPG";
                TAGer.Start();
                TAGer.Join();

                action.Text = ("recherche de JPG (traçage papier)...\n\n   " + nombredePDF + " Plan(s) modifié(s) par STECO en PDF récupéré(s)\n   " + nombredeDWG + " DWG récupéré(s) (plans client)\n   " + nombredeTAG + " TAG récupéré(s) (traçages informatiques)"); // affichage de l'action recherche de 
                Thread JPEGer = new Thread(CopiedesfichiersJPEG); // évite les freezes Thread JPEGer = new Thread(CopiedesfichiersJPEG); // évite les freezes
                choix = "TraçageS en TAG ou JPG";
                JPEGer.Start();
                JPEGer.Join();
                File.AppendAllText(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien 2.txt", Environment.NewLine + "-----");

            }


            if (DXF.Checked == true) // sous traitance
            {
                action.Text = ("recherche de sous-traitance...\n\n   " + nombredePDF + " Plan(s) modifié(s) par STECO en PDF récupéré(s)\n   " + nombredeDWG + " DWG récupéré(s) (plans client)\n   " + nombredeTraçage + " traçage(s) récupéré(s) (TAG ou JPG)"); // affichage de l'action recherche de
                Thread DXFer = new Thread(CopiefichiersDXF); // évite les freezes Thread DWGer = new Thread(CopiedesfichiersDWG); // évite les freezes
                choix = "Sous-traitance en DXF";
                DXFer.Start();
                DXFer.Join();
            }
            int total = nombredePDF + nombredeDWG + nombredeTraçage + nombredeDXF;

            action.ForeColor = System.Drawing.SystemColors.WindowText;


            System.Drawing.Font fontOriginal = action.Font;
            action.Font = new System.Drawing.Font(action.Font, FontStyle.Bold);
            if (TAG.Checked == true)
            {
                action.Text = ("recherche du nombre de plan tracé"); // affichage de l'action recherche de 
                Thread NBREPLANer = new Thread(NBREPLAN); // évite les freezes
                choix = "Traçages en TAG ou JPG";
                NBREPLANer.Start();
                NBREPLANer.Join();
                nombrePrefixes = nombrePrefixes - 1;
                action.Text = ("Fichier(s) récupéré(s) :     " + total + " fichiers\n\n   " + nombredePDF + " Plan(s) modifié(s) par STECO en PDF récupéré(s)\n   " + nombredeDWG + " DWG récupéré(s) (plans client)\n   " + nombredeTraçage + " traçage(s) récupéré(s) (TAG ou JPG)\n   " + nombredeDXF + " DXF récupéré(s) (sous-traitance)\n\n   " + nombrePrefixes + " tracés sur les " + nombre + " à traiter (soit " + nombrePrefixes * 100/nombre + "%)"); // affichage de l'action recherche de 
            }
            if (TAG.Checked == false)
            {
                action.Text = ("Fichier(s) récupéré(s) :     " + total + " fichiers\n\n   " + nombredePDF + " Plan(s) modifié(s) par STECO en PDF récupéré(s)\n   " + nombredeDWG + " DWG récupéré(s) (plans client)\n   " + nombredeTraçage + " traçage(s) récupéré(s) (TAG ou JPG)\n   " + nombredeDXF + " DXF récupéré(s) (sous-traitance)\n"); // affichage de l'action recherche de 
                
            }
            action.Font = fontOriginal;
            string cheminFichier1 = System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt";
            string cheminFichier2 = System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien 2.txt";
                using (FileStream fs = File.Create(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste des plans qui restent à tracer.txt")) // création du fichier récap des plans tracé
            {
                // Rien à écrire, on le laisse vide, sera rempli plus tard
            }

            string cheminFichierDiff = System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste des plans qui restent à tracer.txt";

                // Lire les lignes des deux fichiers
                var lignes1 = File.ReadAllLines(cheminFichier1).Select(l => l.Trim()).ToHashSet();
                var lignes2 = File.ReadAllLines(cheminFichier2).Select(l => l.Trim()).ToHashSet();

                // Trouver les lignes uniques à chaque fichier
                var differences = lignes1.Except(lignes2).Concat(lignes2.Except(lignes1));

                // Écrire les différences dans le fichier de sortie
                File.WriteAllLines(cheminFichierDiff, differences);

                Console.WriteLine("✅ Lignes différentes enregistrées dans : " + cheminFichierDiff);

                colonne.Enabled = true;
                iris.Enabled = true;
                Fabrication.Enabled = true;
                Camion.Enabled = true;
                ouvrir.Enabled = true;
        }

        private void CopiedesfichiersPDF() // plan PDF modifié par STECO
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/" + choix); // création du dossier de réception

            while (counter <= recordCount)
            {

                filename = sr.ReadLine(); // le nom de fichier à chercher

                if (filename == ("-----"))
                {
                    return;
                }
                if (filename.Length >= 8)
                { filenam8 = filename.Substring(0, 8); }


                string folderPath = BiblioAdresse.Text + "\\"+"PDF";
                string prefix = filenam8 + "-MODIF";

                var matchingFiles = Directory.GetFiles(folderPath, "*.pdf").Where(file => Path.GetFileName(file).StartsWith(prefix, StringComparison.OrdinalIgnoreCase));

                foreach (var file in matchingFiles)
                {
                    string fileName = Path.GetFileName(file);
                    string destinationPath = System.Windows.Forms.Application.StartupPath + "\\" + nomdutexte + "\\" + "Plan(s) modifié(s) par STECO en PDF" + "\\" + prefix +".PDF";


                    if (!File.Exists(destinationPath) && prefix != "")
                    {
                        File.Copy(file, destinationPath);
                        nombredePDF = nombredePDF + 1;

                    }
                    
                    
                }
                                      
           
                counter++;
            }
            sr.Close();
        }

        private void CopiedesfichiersDWG() // plan DWG (plan client)
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/" + choix); // création du dossier de réception

            while (counter <= recordCount)
            {

                filename = sr.ReadLine(); // le nom de fichier à chercher

                if (filename == ("-----"))
                {
                    return;
                }
                if (filename.Length >= 8)
                { filenam8 = filename.Substring(0, 8); }

                string folderPath = BiblioAdresse.Text + "\\" + "DWG";
                string prefix = filenam8;

                var matchingFiles = Directory.GetFiles(folderPath, "*.DWG").Where(file => Path.GetFileName(file).StartsWith(prefix, StringComparison.OrdinalIgnoreCase));

                foreach (var file in matchingFiles)
                {
                    string fileName = Path.GetFileName(file);
                    string destinationPath = System.Windows.Forms.Application.StartupPath + "\\" + nomdutexte + "\\" + "Plans IRIS en DWG" + "\\" + fileName;

                    if (!File.Exists(destinationPath) && prefix != "")
                    {
                        File.Copy(file, destinationPath);
                        nombredeDWG = nombredeDWG + 1;
                    }
                }

                counter++;
            }
            sr.Close();
        }

        private void CopiedesfichiersTag() // tag informatique
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/" + choix); // création du dossier de réception

            while (counter <= recordCount)
            {

                filename = sr.ReadLine(); // le nom de fichier à chercher

                if (filename == ("-----"))
                {
                    return;
                }
                if (filename.Length >= 8)
                { filenam8 = filename.Substring(0, 8); }

                string folderPath = BiblioAdresse.Text + "\\" + "TAG et JPG";
                string prefix = filenam8;

                var matchingFiles = Directory.GetFiles(folderPath, "*.TAG").Where(file => Path.GetFileName(file).StartsWith(prefix, StringComparison.OrdinalIgnoreCase));
               
                foreach (var file in matchingFiles)
                {
                    string fileName = Path.GetFileName(file);
                    string destinationPath = System.Windows.Forms.Application.StartupPath + "\\" + nomdutexte + "\\" + "Traçages en TAG ou JPG" + "\\" + fileName;

                    if (!File.Exists(destinationPath) && prefix != "")
                    {
                        File.Copy(file, destinationPath);
                        nombredeTraçage = nombredeTraçage + 1;


                        File.AppendAllText(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien 2.txt", filenam8 + Environment.NewLine);
                    }
                }
                Reductiondutxt(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien 2.txt");

                counter++;
            }
             sr.Close();
            
        }


        private void CopiedesfichiersJPEG() // Traçage papier
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/" + choix); // création du dossier de réception

            while (counter <= recordCount)
            {

                filename = sr.ReadLine(); // le nom de fichier à chercher

                if (filename == ("-----"))
                {
                    return;
                }
                if (filename.Length >= 8)
                { filenam8 = filename.Substring(0, 8); }

                string folderPath = BiblioAdresse.Text + "\\" + "TAG et JPG";
                string prefix = filenam8;

                var matchingFiles = Directory.GetFiles(folderPath, "*.JPG").Where(file => Path.GetFileName(file).StartsWith(prefix, StringComparison.OrdinalIgnoreCase));

                foreach (var file in matchingFiles)
                {
                    string fileName = Path.GetFileName(file);
                    string destinationPath = System.Windows.Forms.Application.StartupPath + "\\" + nomdutexte + "\\" + "Traçages en TAG ou JPG" + "\\" + fileName;

                    if (!File.Exists(destinationPath) && prefix != "")
                    {
                        File.Copy(file, destinationPath);
                        nombredeTraçage = nombredeTraçage + 1;
                        File.AppendAllText(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien 2.txt", filenam8 + Environment.NewLine);

                    }
                }
                Reductiondutxt(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/ne sert à rien 2.txt");

                counter++;
            }
            sr.Close();
            
        }


        private void CopiefichiersDXF() // sous-traitance
        {
            counter = 1; // variable, départ à 1, la fin sera = au nombre de ligne du doc Excel
            StreamReader sr = new StreamReader(System.Windows.Forms.Application.StartupPath + "/" + Path.GetFileNameWithoutExtension(OFD1.FileName) + " du " + dateAsText + " à " + heureateAsText + "/Liste.txt");
            Directory.CreateDirectory(System.Windows.Forms.Application.StartupPath + "/" + nomdutexte + "/" + choix); // création du dossier de réception

            while (counter <= recordCount)
            {

                filename = sr.ReadLine(); // le nom de fichier à chercher

                if (filename == ("-----"))
                {
                    return;
                }
                if (filename.Length >= 8)
                { filenam8 = filename.Substring(0, 8); }

                string folderPath = BiblioAdresse.Text + "\\" + "DXF";
                string prefix = filenam8;

                var matchingFiles = Directory.GetFiles(folderPath, "*.DXF").Where(file => Path.GetFileName(file).StartsWith(prefix, StringComparison.OrdinalIgnoreCase));

                foreach (var file in matchingFiles)
                {
                    string fileName = Path.GetFileName(file);
                    string nomSansExtension = Path.GetFileNameWithoutExtension(fileName); // "12345678-AAA"

                    string destinationPath = System.Windows.Forms.Application.StartupPath + "\\" + nomdutexte + "\\" + "Sous-traitance en DXF" + "\\" + fileName;
                    if (nomSansExtension.Length >= 6)
                    {
                        string derniersCaracteres = nomSansExtension.Substring(nomSansExtension.Length - 6, 6);
                        if (derniersCaracteres =="-LASER" || derniersCaracteres == "OUPAGE" || derniersCaracteres == "SINAGE")
                      { 
                            if (!File.Exists(destinationPath) && prefix != "")
                            {
                                File.Copy(file, destinationPath);
                                nombredeDXF = nombredeDXF + 1;
                            }
                       }
                    }
                }

                counter++;
            }
            sr.Close();

        }


        private void NBREPLAN() // sous-traitance
        {
            string dossier = System.Windows.Forms.Application.StartupPath + "\\" + nomdutexte + "\\" + "Traçages en TAG ou JPG"; // Remplace par ton chemin

            HashSet<string> prefixesUniques = new HashSet<string>();

            foreach (var fichier in Directory.GetFiles(dossier))
            {
                string nom = Path.GetFileNameWithoutExtension(fichier);

                if (nom.Length >= 8)
                {
                    string prefixA = nom.Substring(0, 8);
                    prefixesUniques.Add(prefixA);
                }
            }

            nombrePrefixes = prefixesUniques.Count;

        }
        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void label4_Click(object sender, EventArgs e)
        {

        }
    }
    }






