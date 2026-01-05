using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Windows.Forms;
using System.IO;
using System.Drawing;
using System.Threading;
using System.Diagnostics;
using System.Drawing.Imaging;
using System.Text;
using ImageMagick;
using MediaDevices;
using System.Data.SqlClient;
using Microsoft.VisualBasic;
using IWshRuntimeLibrary;

namespace stav_objednavky
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
            this.Load += Form1_Load;
        }
        List<string> objednavky = new List<string>();
        List<MediaDevice> listDevices = new List<MediaDevice>();
        string databaseCredentials;
        string cesta_obj;
        string google;
        string log;
        string focus = "";
        string newGroup = "nově přidané";
        string defaultGroup = "prázdná složka";
        string hlavniObj;
        Boolean telefon = false;
        Boolean vsechny = false;
        int v = 0;
        int sizeX;
        int sizeY;
        int positionX;
        int positionY;
        
        // Change file extension from "TMP" to appropriate type so that the appropriate file association will be found
		DataObject dragObject = new System.Windows.Forms.DataObject();
        StringCollection filePaths = new StringCollection();


        // expand TreeNode pro všechny 
        private TreeNode RecursiveDirWalkSpravaFotek(TreeNode node)
        {
            
            string path = (string)node.Tag;
            node.Nodes.Clear();

            if (!path.Contains("\\"))
            {
                for (int i = 0; i < listDevices.Count; i++)
                {
                    if (listDevices[i].Description == path)
                    {
                         v = i;
                    }
                }
            }

            if (path.Contains(":\\"))
            {
                try
                {
                    string[] dirs = System.IO.Directory.GetDirectories(path);
                    for (int t = 0; t < dirs.Length; t++)
                    {
                        TreeNode n = new TreeNode(dirs[t].Substring(dirs[t].LastIndexOf('\\') + 1));
                        n.Tag = dirs[t];
                        node.Nodes.Add(n);
                        n.Nodes.Add(new TreeNode("..."));
                    }
                }
                catch (Exception)
                {
                    MessageBox.Show("Přístup odepřen!");
                }
            }
            else
            {
                try
                {
                    MediaDevice md = listDevices[v];

                    md.Connect();
                    string[] dirs;

                    if (path.Contains("\\"))
                    {
                        path = path.Replace(md.Description, "");
                        dirs = md.GetDirectories(path);
                    }
                    else
                    {
                        dirs = md.GetDirectories("\\");
                    }


                    for (int t = 0; t < dirs.Length; t++)
                    {
                        TreeNode n = new TreeNode(dirs[t].Substring(dirs[t].LastIndexOf('\\') + 1));
                        n.Tag = md.Description + dirs[t];
                        node.Nodes.Add(n);
                        n.Nodes.Add(new TreeNode("..."));
                    }
                    md.Disconnect();
                }
                catch (Exception)
                {

                }
            }
            return node;
        }

        private void NactiJednotky()
        {
            treeView_spravaFotekObsahPC.Nodes.Clear();
            DriveInfo[] drives = DriveInfo.GetDrives();

            foreach (DriveInfo drive in drives)
            {
                try
                {
                    string jmenoDisku = "";
                    if (drive.DriveType.ToString() == "Network")
                    {
                        string userRoot = "HKEY_CURRENT_USER";
                        string subkey = "Network";
                        string keyName = userRoot + "\\" + subkey + "\\" + drive.Name.Remove(1);
                        string valueName = "RemotePath";

                        jmenoDisku = Microsoft.Win32.Registry.GetValue(keyName, valueName, string.Empty).ToString();
                        jmenoDisku = jmenoDisku.Remove(0, jmenoDisku.LastIndexOf(@"\") + 1);

                        //string zdojCesta = GetMappedDrivePath(sourceDrive);

                    }
                    else jmenoDisku = drive.VolumeLabel;

                    TreeNode node = new TreeNode(jmenoDisku + "(" + drive.Name + ")");
                    node.Tag = drive.Name;
                    node.ImageIndex = 0; // drive icon
                    treeView_spravaFotekObsahPC.Nodes.Add(node);
                    node.Nodes.Add(new TreeNode("..."));
                }
                catch (Exception)
                {

                }
            }
            
        }

        private void telefony()
        {
            
            foreach (var zarizeni in MediaDevice.GetDevices())
            {
                zarizeni.Connect();

                TreeNode node = new TreeNode(zarizeni.Description);
                node.Tag = zarizeni.Description;
                treeView_spravaFotekObsahPC.Nodes.Add(node);
                node.Nodes.Add(new TreeNode("..."));
                listDevices.Add(zarizeni);

                zarizeni.Disconnect();
            }

            // otevře složku kamery
            if (treeView_spravaFotekObsahPC.GetNodeCount(true) >= 1)
            {
                treeView_spravaFotekObsahPC.Nodes[0].Expand();

                if (treeView_spravaFotekObsahPC.Nodes[0].GetNodeCount(true) >= 1)
                {
                    treeView_spravaFotekObsahPC.Nodes[0].Nodes[0].Expand();
                    MediaDevice md = listDevices[0];

                    md.Connect();
                    var directories = md.GetDirectories(((string)treeView_spravaFotekObsahPC.Nodes[0].Nodes[0].Tag).Replace(md.Description, ""));
                    int i = 0;

                    foreach (string directory in directories)
                    {
                        if (treeView_spravaFotekObsahPC.Nodes[0].Nodes[0].Nodes[i].Text == "DCIM")
                        {
                            treeView_spravaFotekObsahPC.Nodes[0].Nodes[0].Nodes[i].Expand();
                            md.Connect();
                            var subDirectories = md.GetDirectories(((string)treeView_spravaFotekObsahPC.Nodes[0].Nodes[0].Nodes[i].Tag).Replace(md.Description, ""));
                            int l = 0;
                            foreach (var subdirectory in subDirectories)
                            {
                                if (treeView_spravaFotekObsahPC.Nodes[0].Nodes[0].Nodes[i].Nodes[l].Text.ToLower() == "camera")
                                {
                                    treeView_spravaFotekObsahPC.SelectedNode = treeView_spravaFotekObsahPC.Nodes[0].Nodes[0].Nodes[i].Nodes[l];
                                    break;
                                }
                                l++;
                            }
                            md.Disconnect();

                        }
                        i++;
                    }







                    md.Disconnect();
                }
                
                

            }

        }


        private void callGoogle ()
        {
            string[] dirs = System.IO.Directory.GetDirectories(google);
            for (int t = 0; t < dirs.Length; t++)
            {
                if (dirs[t].Substring(dirs[t].LastIndexOf('\\') + 1) != ".tmp.drivedownload")
                {
                    TreeNode n = new TreeNode(dirs[t].Substring(dirs[t].LastIndexOf('\\') + 1));
                    n.ImageIndex = 1; // dir icon
                    n.Tag = dirs[t];
                    treeView_spravaFotekObsahPC.Nodes.Add(n);
                    n.Nodes.Add(new TreeNode("..."));
                }
                
            }

            string[] directories = System.IO.Directory.GetDirectories(google);
            int i = 0;

            foreach (string directory in directories)
            {
                if (treeView_spravaFotekObsahPC.Nodes[i].Text == "DriveSyncFiles")
                {
                    treeView_spravaFotekObsahPC.SelectedNode = treeView_spravaFotekObsahPC.Nodes[i];
                    break; 
                }
                i++;
            }


        }


        private void Form1_Load(object sender, EventArgs e)
        {
            
            

            if (System.IO.File.Exists("config.txt"))
            {
                StreamReader sr = new StreamReader("config.txt");
                string line = sr.ReadLine();
                google = line.Replace("google-", "").Replace(" ","");
                line = sr.ReadLine();
                cesta_obj = line.Replace("cesta_objednavek-","").Replace(" ","");
                line = sr.ReadLine();
                log = line.Replace("log-", "").Replace(" ", "");
                line = sr.ReadLine();
                WindowState = (FormWindowState)Enum.Parse(typeof(FormWindowState), line.Replace("state-", "").Replace(" ", ""));
                line = sr.ReadLine();
                sizeX = Int32.Parse(line.Replace("sizeX-", "").Replace(" ", ""));
                line = sr.ReadLine();
                sizeY = Int32.Parse(line.Replace("sizeY-", "").Replace(" ", ""));
                line = sr.ReadLine();
                positionX = Int32.Parse(line.Replace("positionX-", "").Replace(" ", ""));
                line = sr.ReadLine();
                positionY = Int32.Parse(line.Replace("positionY-", "").Replace(" ", ""));
                databaseCredentials = Int32.Parse(line.Replace("databaseCredentials-", "").Replace(" ", ""));




                sr.Close();
                ClientSize = new Size(sizeX, sizeY);
                Location = new Point(positionX, positionY);
                Refresh();
            }
            else
            {
                cesta_obj = @"\\server100\entryshare$\dokumenty\baleni";
                google = "D:\\google";
                log = "\\\\server100\\entryshare$\\Dokumenty\\Baleni\\log.txt";
                
            }

            if (System.IO.File.Exists("mtpCache.jpg"))
            {
                System.IO.File.Delete("mtpCache.jpg");
            }




            treeView_umisteni.Nodes.Clear();
            treeView_spravaFotekObjednavka.Nodes.Clear();
            treeView_spravaFotekObsahPC.Nodes.Clear();
            listView_spravaFotekObsahPC.Items.Clear();
            telefon = false;
            callGoogle();

            
            listView_spravaFotekObjednavka.AllowDrop = false;
            var directories = System.IO.Directory.GetDirectories(cesta_obj);
            objednavky.Clear();
            hlavniObj = "";
            foreach (var directory in directories)
            {
                objednavky.Add(Path.GetFileNameWithoutExtension(directory));
            }


            treeView_spravaFotekObjednavka_slozky();

            vsechny = true;
            textBox1.Enabled = true;


        }



        private void treeView_spravaFotekObsahPC_BeforeExpand(object sender, TreeViewCancelEventArgs e)
        {
            if ((e.Node.Nodes.Count == 1) && (e.Node.Nodes[0].Text == "..."))
            {
                RecursiveDirWalkSpravaFotek(e.Node);
            }
        }






        // ZOBRAZENÍ FOTEK V SOUBORU

        private void treeView_spravaFotekObsahPC_AfterSelect(object sender, TreeViewEventArgs e)
        {
            if (treeView_spravaFotekObsahPC.SelectedNode != null)
            {
                if (treeView_spravaFotekObsahPC.SelectedNode.Tag != null)
                {
                    imageList_ObsahPC.Images.Clear();
                    listView_spravaFotekObsahPC.Items.Clear();
                    listView_spravaFotekObsahPC.Groups.Clear();
                    this.listView_spravaFotekObsahPC.View = View.LargeIcon;
                    this.imageList_ObsahPC.ImageSize = new System.Drawing.Size(80, 80);
                    this.listView_spravaFotekObsahPC.LargeImageList = this.imageList_ObsahPC;



                    string path = (string)treeView_spravaFotekObsahPC.SelectedNode.Tag;
                    List<string> listCest = new List<string>();
                    string sdate = "ostatní";


                    if (telefon == true)
                    {
                        MediaDevice md = listDevices[0];
                        md.Connect();
                        Cursor = Cursors.AppStarting;
                        foreach (string item in md.GetFiles(path.Replace(md.Description, "")))
                        {
                            if (Path.GetExtension(item) == ".jpg" && Path.GetFileNameWithoutExtension(item).StartsWith(".") == false)
                                try
                                {
                                    Stream streamFoto = new MemoryStream();
                                    md.DownloadFile(item, streamFoto);
                                    this.imageList_ObsahPC.Images.Add(item, System.Drawing.Image.FromStream(streamFoto));
                                    // VYHRABAT METADATA
                                    var propertyFound = false;
                                    foreach (var prop in System.Drawing.Image.FromStream(streamFoto).PropertyItems)
                                    {
                                        if (prop.Id == 36867) propertyFound = true;
                                    }

                                    if (propertyFound == true)
                                    {
                                        PropertyItem propItem = System.Drawing.Image.FromStream(streamFoto).GetPropertyItem(36867);

                                        //Convert date taken metadata to a DateTime object
                                        sdate = Encoding.UTF8.GetString(propItem.Value).Trim();
                                        string secondhalf = sdate.Substring(sdate.IndexOf(" "), (sdate.Length - sdate.IndexOf(" ")));
                                        string firsthalf = sdate.Substring(0, 10);
                                        List<string> datum = new List<string>();
                                        datum.AddRange(firsthalf.Split(':', ' '));
                                        Console.Write(" " + datum[1]);
                                        sdate = datum[2] + "." + datum[1] + "." + datum[0] + " " + secondhalf.Remove(secondhalf.Length - 4);

                                        Boolean vytvorit = true;
                                        if (listView_spravaFotekObsahPC.Groups.Count > 0)
                                        {
                                            Console.Write(" ");
                                            foreach (ListViewGroup groupendo in listView_spravaFotekObsahPC.Groups)
                                            {
                                                long datum1 = long.Parse(sdate.Replace(":", "").Replace(".", "").Replace(" ", ""));
                                                long datum2 = long.Parse(groupendo.Header.Replace(":", "").Replace(".", "").Replace(" ", ""));
                                                Console.Write(groupendo.Header);
                                                if ((datum1 - datum2 > 5) || (datum1 - datum2 < 0))
                                                {
                                                    vytvorit = true;
                                                }
                                                else
                                                {
                                                    vytvorit = false;
                                                    break;
                                                }
                                            }
                                            if (vytvorit == true)
                                            {
                                                var group1 = listView_spravaFotekObsahPC.Groups[sdate];

                                                if (group1 == null)
                                                {
                                                    ListViewGroup promGroup = new ListViewGroup(sdate);
                                                    promGroup.Name = sdate;
                                                    listView_spravaFotekObsahPC.Groups.Add(promGroup);

                                                }
                                            }

                                        }
                                        else
                                        {
                                            var group1 = listView_spravaFotekObsahPC.Groups[sdate];

                                            if (group1 == null)
                                            {
                                                ListViewGroup promGroup = new ListViewGroup(sdate);
                                                promGroup.Name = sdate;
                                                listView_spravaFotekObsahPC.Groups.Add(promGroup);
                                            }
                                        }
                                    }


                                    listCest.Add(md.Description + item);
                                    streamFoto.Close();
                                }
                                catch (Exception)
                                {
                                    
                                }
                        }
                        Cursor = Cursors.Default;
                        md.Disconnect();
                    }

                    else
                    {
                        DirectoryInfo dir = new DirectoryInfo(path);
                        try
                        {
                            foreach (FileInfo file in dir.GetFiles())
                            {
                                try
                                {
                                    if (Path.GetExtension(file.FullName) == ".jpg" )
                                    {
                                        System.Drawing.Image myImage = System.Drawing.Image.FromFile(file.FullName);
                                        this.imageList_ObsahPC.Images.Add(file.FullName, myImage);
                                        listCest.Add(file.FullName);
                                        Console.Write(Path.GetFileNameWithoutExtension(file.FullName));
                                        // VYHRABAT METADATA

                                        var propertyFound = false;
                                        foreach (var prop in myImage.PropertyItems)
                                        {
                                            if (prop.Id == 36867) propertyFound = true;
                                        }

                                        if (propertyFound == true)
                                        {
                                            PropertyItem propItem = myImage.GetPropertyItem(36867);

                                            //Convert date taken metadata to a DateTime object
                                            sdate = Encoding.UTF8.GetString(propItem.Value).Trim();
                                            string secondhalf = sdate.Substring(sdate.IndexOf(" "), (sdate.Length - sdate.IndexOf(" ")));
                                            string firsthalf = sdate.Substring(0, 10);
                                            List<string> datum = new List<string>();
                                            datum.AddRange(firsthalf.Split(':', ' '));
                                            Console.Write(" " + datum[1]);
                                            sdate = datum[2] + "." + datum[1] + "." + datum[0] + " " + secondhalf.Remove(secondhalf.Length - 4);

                                            Boolean vytvorit = true;
                                            if (listView_spravaFotekObsahPC.Groups.Count > 0)
                                            {
                                                Console.Write(" ");
                                                foreach (ListViewGroup groupendo in listView_spravaFotekObsahPC.Groups)
                                                {
                                                    long datum1 = long.Parse(sdate.Replace(":", "").Replace(".", "").Replace(" ", ""));
                                                    long datum2 = long.Parse(groupendo.Header.Replace(":", "").Replace(".", "").Replace(" ", ""));
                                                    Console.Write(groupendo.Header);
                                                    if ((datum1 - datum2 > 5) || (datum1 - datum2 < 0))
                                                    {
                                                        vytvorit = true;
                                                    }
                                                    else
                                                    {
                                                        vytvorit = false;
                                                        break;
                                                    }
                                                }
                                                if (vytvorit == true)
                                                {
                                                    var group1 = listView_spravaFotekObsahPC.Groups[sdate];

                                                    if (group1 == null)
                                                    {
                                                        ListViewGroup promGroup = new ListViewGroup(sdate);
                                                        promGroup.Name = sdate;
                                                        listView_spravaFotekObsahPC.Groups.Add(promGroup);

                                                    }
                                                }

                                            }
                                            else
                                            {
                                                var group1 = listView_spravaFotekObsahPC.Groups[sdate];

                                                if (group1 == null)
                                                {
                                                    ListViewGroup promGroup = new ListViewGroup(sdate);
                                                    promGroup.Name = sdate;
                                                    listView_spravaFotekObsahPC.Groups.Add(promGroup);
                                                }
                                            }
                                        }
                                        myImage.Dispose();
                                    }









                                }
                                catch
                                {
                                    var ham = MessageBox.Show("chyba při načítání fotek nebo tvorbě skupin", "chyba", MessageBoxButtons.YesNo);
                                }
                            }
                        }
                        catch { var ham = MessageBox.Show("Přístup ke složce odepřen", "chyba", MessageBoxButtons.YesNo); }
                        
                    }
                    if (listView_spravaFotekObsahPC.Groups.Count == 0)
                    {
                        ListViewGroup promGroup = new ListViewGroup(defaultGroup);
                        promGroup.Name = defaultGroup;
                        listView_spravaFotekObsahPC.Groups.Add(promGroup);
                    }
                    int j = 0;

                    while (j < this.imageList_ObsahPC.Images.Count)
                    {
                        ListViewItem item = new ListViewItem();
                        item.ImageIndex = j;
                        item.Tag = listCest[j];
                        item.Text = Path.GetFileNameWithoutExtension(listCest[j]);
                        item.Name = j.ToString();

                        if (telefon == true)
                        {
                            MediaDevice md = listDevices[0];
                            md.Connect();

                            Stream streamFoto = new MemoryStream();
                            md.DownloadFile(listCest[j].Replace(md.Description, ""), streamFoto);

                            // VYHRABAT METADATA
                            System.Drawing.Image myImage = System.Drawing.Image.FromStream(streamFoto);
                            var propertyFound = false;
                            foreach (var prop in myImage.PropertyItems)
                            {
                                if (prop.Id == 36867) propertyFound = true;
                            }

                            if (propertyFound == true)
                            {
                                PropertyItem propItem = myImage.GetPropertyItem(36867);

                                //Convert date taken metadata to a DateTime object
                                sdate = Encoding.UTF8.GetString(propItem.Value).Trim();
                                string secondhalf = sdate.Substring(sdate.IndexOf(" "), (sdate.Length - sdate.IndexOf(" ")));
                                string firsthalf = sdate.Substring(0, 10);
                                List<string> datum = new List<string>();
                                datum.AddRange(firsthalf.Split(':', ' '));
                                Console.Write(" " + datum[1]);
                                item.ToolTipText = datum[2] + "." + datum[1] + "." + datum[0] + " " + secondhalf.Remove(secondhalf.Length - 4);
                            }
                            if (listView_spravaFotekObsahPC.Groups.Count > 0)
                            {
                                foreach (ListViewGroup groupendo in listView_spravaFotekObsahPC.Groups)
                                {
                                    long datum1 = long.Parse(item.ToolTipText.Replace(":", "").Replace(".", "").Replace(" ", ""));
                                    long datum2 = long.Parse(groupendo.Header.Replace(":", "").Replace(".", "").Replace(" ", ""));
                                    Console.Write(" ");
                                    if ((datum1 - datum2 < 6) && (datum1 - datum2 >= 0))
                                    {
                                        item.ToolTipText = groupendo.Header;
                                        Console.WriteLine("");
                                        break;
                                    }

                                }

                                item.Group = listView_spravaFotekObsahPC.Groups[item.ToolTipText];
                            }
                            myImage.Dispose();
                            md.Disconnect();
                            streamFoto.Close();




                           

                                

                               
                            
                            myImage.Dispose();




                        }

                        else
                        {
                            // VYHRABAT METADATA
                            System.Drawing.Image myImage = System.Drawing.Image.FromFile(listCest[j]);
                            var propertyFound = false;
                            foreach (var prop in myImage.PropertyItems)
                            {
                                if (prop.Id == 36867) propertyFound = true;
                            }

                            if (propertyFound == true)
                            {
                                PropertyItem propItem = myImage.GetPropertyItem(36867);

                                //Convert date taken metadata to a DateTime object
                                sdate = Encoding.UTF8.GetString(propItem.Value).Trim();
                                string secondhalf = sdate.Substring(sdate.IndexOf(" "), (sdate.Length - sdate.IndexOf(" ")));
                                string firsthalf = sdate.Substring(0, 10);
                                List<string> datum = new List<string>();
                                datum.AddRange(firsthalf.Split(':', ' '));
                                Console.Write(" " + datum[1]);
                                item.ToolTipText = datum[2] + "." + datum[1] + "." + datum[0] + " " + secondhalf.Remove(secondhalf.Length - 4);

                                if (listView_spravaFotekObsahPC.Groups.Count > 0)
                                {
                                    foreach (ListViewGroup groupendo in listView_spravaFotekObsahPC.Groups)
                                    {
                                        long datum1 = long.Parse(item.ToolTipText.Replace(":", "").Replace(".", "").Replace(" ", ""));
                                        long datum2 = long.Parse(groupendo.Header.Replace(":", "").Replace(".", "").Replace(" ", ""));
                                        Console.Write(" ");
                                        if ((datum1 - datum2 < 6) && (datum1 - datum2 >= 0))
                                        {
                                            item.ToolTipText = groupendo.Header;
                                            Console.WriteLine("");
                                            break;
                                        }

                                    }


                                }

                                item.Group = listView_spravaFotekObsahPC.Groups[item.ToolTipText];
                            }
                            myImage.Dispose();


                        }
                        j++;
                        this.listView_spravaFotekObsahPC.Items.Add(item);
                    }
                    if (listView_spravaFotekObsahPC.Items.Count == 0)
                    {
                        ListViewItem item = new ListViewItem();
                        item.Group = listView_spravaFotekObsahPC.Groups[defaultGroup];
                        listView_spravaFotekObsahPC.Items.Add(item);
                    }
                    Console.Write(" ");





                    GC.Collect();
                }
            }
            if (treeView_spravaFotekObsahPC.SelectedNode.Level > 0)
            {
                treeView_spravaFotekObsahPC.SelectedNode.SelectedImageIndex = 1;
            }

            listView_spravaFotekObsahPC.Sorting = System.Windows.Forms.SortOrder.Descending;
            listView_spravaFotekObsahPC.Sort();
        }



        // OTEVŘENÍ FOTO Z MOBILU VE WINDOWS
        private void listView_spravaFotekObsahPC_MouseDoubleClick_1(object sender, MouseEventArgs e)
        {
            if (listView_spravaFotekObsahPC.SelectedItems != null)
            {

                if (telefon == true)
                {
                    if (listView_spravaFotekObsahPC.SelectedItems[0].Tag.ToString().Contains(listDevices[0].Description))
                    {
                        MediaDevice md = listDevices[0];
                        md.Connect();
                        MediaFileInfo mdf = md.GetFileInfo(listView_spravaFotekObsahPC.SelectedItems[0].Tag.ToString().Replace(md.Description, ""));
                        Cursor = Cursors.AppStarting;
                        try
                        {
                            string mtpCache = "mtpCache.jpg";
                            if (System.IO.File.Exists(mtpCache))
                            {
                                System.IO.File.Delete(mtpCache);
                            }
                            string source = listView_spravaFotekObsahPC.SelectedItems[0].Tag.ToString().Replace(md.Description, "");
                            md.DownloadFile(source, mtpCache);
                            Thread.Sleep(200);
                            Process.Start(mtpCache);
                        }
                        catch (Exception)
                        {
                            Console.WriteLine("Nelze zobrazit!");
                        }
                        Cursor = Cursors.Default;
                        md.Disconnect();
                    }

                }
                else
                {   
                    if (listView_spravaFotekObsahPC.SelectedItems[0].Text.ToString() != "")
                        Process.Start(listView_spravaFotekObsahPC.SelectedItems[0].Tag.ToString());
                }


            }
            
        }


        //SLOŽKY OBJEDNAVEK
        private void treeView_spravaFotekObjednavka_slozky()
        {


            imageList_objednavka.Images.Clear();
            listView_spravaFotekObjednavka.Items.Clear();

            treeView_spravaFotekObjednavka.Nodes.Clear();
            GC.Collect();

            treeView_spravaFotekObjednavka.Tag = cesta_obj;
            string stroj = treeView_spravaFotekObjednavka.Tag.ToString();

            if (System.IO.Directory.Exists(stroj))
            {




                string FolderName = new DirectoryInfo(cesta_obj).Name;


                var directories = System.IO.Directory.GetDirectories(cesta_obj);
                string folder = FolderName;
                List<string> existuje = new List<string>();
                int l;      // Jestli existuje soubor objednávky
                foreach (var vybrano in objednavky)
                {
                    l = 0;


                    foreach (var directory in directories)
                    {
                        folder = new DirectoryInfo(directory).Name;

                        if (folder == vybrano.ToString())
                        {

                            int i = 0;
                            foreach (TreeNode n in treeView_spravaFotekObjednavka.Nodes)
                            {
                                if (n.Tag.ToString() == vybrano)
                                { i = 1; }

                            }

                            if (i == 0)
                            {
                                TreeNode node = new TreeNode(folder);
                                node.Tag = folder;
                                if (folder == hlavniObj) { node.ForeColor = System.Drawing.Color.Red; }
                                else { node.ForeColor = System.Drawing.Color.Black; }
                                treeView_spravaFotekObjednavka.Nodes.Add(node);
                            }

                            l = 1;


                        }

                    }
                    if (l != 1)
                    {
                        //nová složka
                        int i = 0;
                        foreach (TreeNode n in treeView_spravaFotekObjednavka.Nodes)
                        {
                            if (n.Tag.ToString() == vybrano) { i = 1; }

                        }
                        if (i == 0)
                        {
                            System.IO.Directory.CreateDirectory(cesta_obj + "\\" + vybrano);
                            TreeNode node = new TreeNode(vybrano);
                            node.Tag = vybrano;
                            if (vybrano == hlavniObj) { node.ForeColor = System.Drawing.Color.Red; }
                            else { node.ForeColor = System.Drawing.Color.Black; }
                            treeView_spravaFotekObjednavka.Nodes.Add(node);
                        }




                    }
                    
                }
                



            }
        }





        // ZOBRAZENÍ FOTEK OBJEDNAVKY
        private void treeView_spravaFotekObjednavka_AfterSelect(object sender, TreeViewEventArgs e)
        {


            treeView_umisteni.Nodes.Clear();



            imageList_objednavka.Images.Clear();
            listView_spravaFotekObjednavka.Items.Clear();
            listView_spravaFotekObjednavka.Groups.Clear();
            if (true)
            {
                ListViewGroup promGroup = new ListViewGroup(newGroup);
                promGroup.Name = newGroup;
                listView_spravaFotekObjednavka.Groups.Add(promGroup);
            }


            listView_spravaFotekObjednavka.View = View.LargeIcon;
            imageList_objednavka.ImageSize = new System.Drawing.Size(80, 80);
            listView_spravaFotekObjednavka.LargeImageList = imageList_objednavka;

            string path = treeView_spravaFotekObjednavka.Tag.ToString() + "\\" + e.Node.Text;
            List<string> listCest = new List<string>();

            DirectoryInfo dir = new DirectoryInfo(path);
            if (dir.Exists)
            {
                foreach (FileInfo file in dir.GetFiles())
                {



                    if (file.Name != "Thumbs.db")
                    {
                        try
                        {


                            //Ohraničení obrázků



                            //Zástupce
                            if (System.IO.Path.GetExtension(file.FullName) == ".lnk")
                            {


                                WshShell shell = new WshShell();
                                WshShortcut shortcut = (WshShortcut)shell.CreateShortcut(file.FullName);


                                System.Drawing.Image img = System.Drawing.Image.FromFile(shortcut.TargetPath);

                                using (System.Drawing.Graphics g = System.Drawing.Graphics.FromImage(img))
                                {
                                    // Create a new pen.
                                    System.Drawing.Pen reddish = new System.Drawing.Pen(Brushes.Red);

                                    // Set the pen's width.
                                    reddish.Width = (img.Width / 70) + (img.Height / 70);
                                    g.DrawRectangle(reddish, 0, 0, img.Width, img.Height);


                                }
                                this.imageList_objednavka.Images.Add(img);
                                
                                // VYHRABAT METADATA
                                var propertyFound = false;
                                foreach (var prop in img.PropertyItems)
                                {
                                    if (prop.Id == 36867) propertyFound = true;
                                }
                                string sdate = "ostatní";
                                if (propertyFound == true)
                                {
                                    PropertyItem propItem = img.GetPropertyItem(36867);

                                    //Convert date taken metadata to a DateTime object
                                    sdate = Encoding.UTF8.GetString(propItem.Value).Trim();
                                    sdate = sdate.Substring(0, 10); 
                                    List<string> datum = new List<string>();
                                    datum.AddRange(sdate.Split(':'));
                                    Console.Write(" " + datum[1]);
                                    sdate = datum[2] + "." + datum[1] + "." + datum[0];
                                }
                                img.Dispose();




                                var group = listView_spravaFotekObjednavka.Groups[sdate];

                                if (group == null)
                                {
                                    ListViewGroup promGroup = new ListViewGroup(sdate);
                                    promGroup.Name = sdate;
                                    listView_spravaFotekObjednavka.Groups.Add(promGroup);
                                }



                                listCest.Add(shortcut.TargetPath);
                            }

                            else
                            {


                                System.Drawing.Image img = System.Drawing.Image.FromFile(file.FullName);
                                this.imageList_objednavka.Images.Add(img);
                                listCest.Add(file.FullName);
                                // VYHRABAT METADATA
                                var propertyFound = false;
                                foreach (var prop in img.PropertyItems)
                                {
                                    if (prop.Id == 36867) propertyFound = true;
                                }
                                string sdate = "ostatní";
                                if (propertyFound == true)
                                {
                                    PropertyItem propItem = img.GetPropertyItem(36867);

                                    //Convert date taken metadata to a DateTime object
                                    sdate = Encoding.UTF8.GetString(propItem.Value).Trim();
                                    sdate = sdate.Substring(0, 10); 
                                    List<string> datum = new List<string>();
                                    datum.AddRange(sdate.Split(':'));
                                    Console.Write(" " + datum[1]);
                                    sdate =  datum[2] + "." + datum[1] + "." + datum[0];
                                }
                                
                                var group = listView_spravaFotekObjednavka.Groups[sdate];

                                if (group == null)
                                {
                                    ListViewGroup promGroup = new ListViewGroup(sdate);
                                    promGroup.Name = sdate;
                                    listView_spravaFotekObjednavka.Groups.Add(promGroup);
                                }
                                
                                
                                img.Dispose();
                            }



                        }
                        catch
                        {
                            
                        }
                    }

                }
                int k = 0;
                while (k < this.imageList_objednavka.Images.Count)
                {

                    ListViewItem item = new ListViewItem();
                    item.ImageIndex = k;
                    item.Tag = listCest[k];
                    item.Text = Path.GetFileNameWithoutExtension(listCest[k].Remove(0, listCest[k].LastIndexOf(@"\") + 1));
                    item.Name = k.ToString();

                    // VYHRABAT METADATA
                    System.Drawing.Image myImage = System.Drawing.Image.FromFile(listCest[k]);
                    var propertyFound = false;
                    foreach (var prop in myImage.PropertyItems)
                    {
                        if (prop.Id == 36867) propertyFound = true;
                    }
                    string sdate = "ostatní";
                    if (propertyFound == true)
                    {
                        PropertyItem propItem = myImage.GetPropertyItem(36867);

                        //Convert date taken metadata to a DateTime object
                        sdate = Encoding.UTF8.GetString(propItem.Value).Trim();
                        sdate = sdate.Substring(0, 10); 
                        List<string> datum = new List<string>();
                        datum.AddRange(sdate.Split(':'));
                        Console.Write(" " + datum[1]);
                        sdate = datum[2] + "." + datum[1] + "." + datum[0];
                    }
                    myImage.Dispose();
                    item.Group = listView_spravaFotekObjednavka.Groups[sdate];
                    this.listView_spravaFotekObjednavka.Items.Add(item);

                    k++;



                }

            }
            Console.Write(" ");
            if (listView_spravaFotekObjednavka.Groups.Count == 1)
            {
                ListViewGroup promGroup = new ListViewGroup(defaultGroup);
                promGroup.Name = defaultGroup;
                listView_spravaFotekObjednavka.Groups.Add(promGroup);
            }
            if (listView_spravaFotekObjednavka.Items.Count == 0)
            {
                ListViewItem item = new ListViewItem();
                item.Name = "empty";
                item.Group = listView_spravaFotekObjednavka.Groups[defaultGroup];
                listView_spravaFotekObjednavka.Items.Add(item);
            }

            GC.Collect();




        }
                //Otevření fotky v z objednávek ve windows prohlížeči obrázků
        private void listView_spravaFotekObjednavka_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (listView_spravaFotekObjednavka.SelectedItems != null)
            {
             
                Process.Start(listView_spravaFotekObjednavka.SelectedItems[0].Tag.ToString());
                
            }
        }
        





        private void listView_spravaFotekObsahPC_ItemDrag(object sender, ItemDragEventArgs e)
        {
            focus = "PC";
           /* // create array or collection for all selected items
            var items = new List<ListViewItem>();
            // add dragged one first
            items.Add((ListViewItem)e.Item);
            // optionally add the other selected ones
            foreach (ListViewItem lvi in listView_spravaFotekObsahPC.SelectedItems)
            {
                if (!items.Contains(lvi))
                {
                    items.Add(lvi);
                }
            }*/
            filePaths.Clear();
            if (listView_spravaFotekObsahPC.SelectedItems[0].Text != "")
            {
                foreach (ListViewItem lvi in listView_spravaFotekObsahPC.SelectedItems)
                {
                    filePaths.Add(lvi.Tag.ToString());

                }
                dragObject.SetFileDropList(filePaths);
                // pass the items to move...
                //listView_spravaFotekObsahPC.DoDragDrop(items, DragDropEffects.Move);
                DoDragDrop(dragObject, DragDropEffects.All);
            }
            

            
        }

        private void listView_spravaFotekObjednavka_ItemDrag(object sender, ItemDragEventArgs e)
        {
            focus = "objednavka";
            /* // create array or collection for all selected items
             var items = new List<ListViewItem>();
             // add dragged one first
             items.Add((ListViewItem)e.Item);
             // optionally add the other selected ones
             foreach (ListViewItem lvi in listView_spravaFotekObjednavka.SelectedItems)
             {
                 if (!items.Contains(lvi))
                 {
                     items.Add(lvi);
                 }
             }
             filePaths.Clear();
             if (items[0].Text != "")
             {
                 foreach (ListViewItem lvi in items)
                 {
                     filePaths.Add(lvi.Tag.ToString());

                 }
                 dragObject.SetFileDropList(filePaths);
                 // pass the items to move...
                 listView_spravaFotekObjednavka.DoDragDrop(items, DragDropEffects.Move);
             }
                 */
            filePaths.Clear();
            if (listView_spravaFotekObjednavka.SelectedItems[0].Text != "")
            {
                foreach (ListViewItem lvi in listView_spravaFotekObjednavka.SelectedItems)
                {
                    filePaths.Add(lvi.Tag.ToString());

                }
                dragObject.SetFileDropList(filePaths);
                // pass the items to move...
                //listView_spravaFotekObsahPC.DoDragDrop(items, DragDropEffects.Move);
                DoDragDrop(dragObject, DragDropEffects.All);
            }

        }


        // this SHOULD look at KeyState to disallow actions not supported
        private void listView_spravaFotekObjednavka_DragOver(object sender, DragEventArgs e)
        {
           // if (e.Data.GetDataPresent(typeof(List<ListViewItem>)))
            {
                e.Effect = DragDropEffects.Move;
            }
        }

        private void panel_kos_DragOver(object sender, DragEventArgs e)
        {
            //if (e.Data.GetDataPresent(typeof(List<ListViewItem>)))
            {
                e.Effect = DragDropEffects.Move;
            }
        }





        






        // Vložení foto do složky objednávky
        private void listView_spravaFotekObjednavka_DragDrop(object sender, DragEventArgs e)
        {
            string[] filerino = (string[])e.Data.GetData(DataFormats.FileDrop, true);
            int l = 0;
            var objekt = "kok";
            DirectoryInfo dir = new DirectoryInfo(cesta_obj + "\\" + hlavniObj + "\\");
            List<int> existuje = new List<int>();
            existuje.Clear();
            
            foreach (FileInfo file in dir.GetFiles())
            {
                string[] files = file.Name.Split('_');
                
                    if (files[0] == hlavniObj)
                    {
                        existuje.Add(Int32.Parse(Path.GetFileNameWithoutExtension(files[1])));
                    }
                
                
            }
            List<ListViewItem> items = new List<ListViewItem>();
            foreach (string filtr in filerino)
            {
                foreach (ListViewItem item in listView_spravaFotekObsahPC.Items)
                {
                    if (item.Tag.ToString() == filtr)
                        items.Add(item);
                }

               
                    
                
            }
              
            //if (e.Data.GetDataPresent(typeof(List<ListViewItem>)))
            {
                
                //var items = (List<ListViewItem>)e.Data.GetData(typeof(List<ListViewItem>));
                /**/






                if (telefon == true)
                {
                    //Přesun z telefonu 
                    foreach (ListViewItem lvi in items)
                    {
                        //Stažení z mobilu
                        MediaDevice md = listDevices[0];
                        md.Connect();
                        Boolean pohoda = false;
                        while (pohoda == false)
                        {
                            Console.Write(" ");
                            if (existuje.Count > 0)
                            {
                                foreach (int ex in existuje)
                                    if (l < ex)
                                    {
                                        l = ex;
                                    }
                                Console.Write(" ");
                            }
                            pohoda = true;
                        }
                        l++;
                        string source = lvi.Tag.ToString().Replace(md.Description, "");
                        
                        md.DownloadFile(source, cesta_obj + "\\" + hlavniObj + "\\" + Path.GetFileName(lvi.Tag.ToString()));
                        

                        string FileExt = Path.GetExtension(lvi.Tag.ToString()).ToString();
                        
                        if (FileExt == ".jpg")
                        {

                            try
                            {
                                using (var image = new MagickImage(cesta_obj + "\\" + hlavniObj + "\\" + Path.GetFileName(lvi.Tag.ToString())))
                                {
                                    image.SetCompression(CompressionMethod.LosslessJPEG);
                                    image.Quality = 50;
                                    // Save frame as jpg
                                    image.Write(cesta_obj + "\\" + hlavniObj + "\\" + hlavniObj + "_" + l + ".jpg");
                                }

                                md.DeleteFile(source);
                                System.IO.File.Delete(cesta_obj + "\\" + hlavniObj + "\\" + Path.GetFileName(lvi.Tag.ToString()));

                            }
                            catch { var ham = MessageBox.Show(cesta_obj + "\\" + hlavniObj + "\\" + Path.GetFileName(lvi.Tag.ToString()) + " nejze zmenšit", "chyba", MessageBoxButtons.YesNo); }


                        }
                        StreamWriter swk = new StreamWriter(log, true);
                        swk.WriteLine(DateTime.Now.ToString("dd/MM/yyyy HH:mm") + "-" + System.Environment.UserName + ": Inserted: " + hlavniObj + "\\" + hlavniObj + "_" + l + ".jpg");
                        swk.Close();



                        using (SqlConnection connection = new SqlConnection(databaseCredentials))
                        {
                            connection.Open();
                            //kontrola vazby
                            Boolean vazba = false;
                            using (SqlCommand command1 = new SqlCommand("SELECT [objednavka],[objednavka_nadrazena] FROM [dbo].[Baleni_objednavky] WHERE [objednavka] = '" + hlavniObj + "' and [objednavka_nadrazena] = '" + hlavniObj + "'", connection))
                            {

                                var reader = command1.ExecuteReader();
                                while (reader.Read())
                                {
                                    objekt = reader["objednavka"].ToString();

                                    if (objekt != null)
                                    {
                                        vazba = true;
                                    }


                                }
                                reader.Close();
                            }
                            connection.Close();
                            if (vazba == false)
                            {
                                String query = "INSERT INTO [dbo].[Baleni_objednavky]([objednavka],[objednavka_nadrazena]) VALUES (@objednavka,@nadrazena)";

                                using (SqlCommand command = new SqlCommand(query, connection))
                                {
                                    command.Parameters.AddWithValue("@objednavka", hlavniObj);
                                    command.Parameters.AddWithValue("@nadrazena", hlavniObj);
                                    connection.Open();
                                    command.ExecuteNonQuery();
                                    connection.Close();




                                }
                            }
                        }








                        // přesunutí v listView
                        if (treeView_spravaFotekObjednavka.SelectedNode.Text != hlavniObj)
                        {
                            Bitmap img = new Bitmap(imageList_ObsahPC.Images[lvi.ImageIndex]);
                            using (System.Drawing.Graphics g = System.Drawing.Graphics.FromImage(img))
                            {
                                // Create a new pen.
                                System.Drawing.Pen reddish = new System.Drawing.Pen(Brushes.Red);

                                // Set the pen's width.
                                reddish.Width = (img.Width / 70) + (img.Height / 70);
                                g.DrawRectangle(reddish, 0, 0, img.Width, img.Height);


                            }
                            imageList_objednavka.Images.Add(img);


                        }
                        else
                        {
                            imageList_objednavka.Images.Add(imageList_ObsahPC.Images[lvi.ImageIndex]);
                        }

                        
                        lvi.ListView.Items.Remove(lvi);
                        lvi.ImageIndex = imageList_objednavka.Images.Count - 1;
                        lvi.Text = hlavniObj + "_" + l;
                        lvi.Tag = cesta_obj + "\\" + hlavniObj + "\\" + hlavniObj + "_" + l + Path.GetExtension(lvi.Tag.ToString());
                        lvi.Group = listView_spravaFotekObjednavka.Groups[newGroup];
                        listView_spravaFotekObjednavka.Items.Add(lvi);
                        


                        //LINK  
                        int vr = objednavky.Count;
                        int slozka = 0;
                        if (vr > 1)
                        {


                            //zápis hlavní složky fotky do databáze
                            using (SqlConnection connection1 = new SqlConnection(databaseCredentials))
                            {




                                while (slozka < vr)
                                {
                                    if (objednavky[slozka] != hlavniObj)
                                    {
                                        //kontrola vazby
                                        Boolean vazba = false;
                                        using (SqlCommand command1 = new SqlCommand("SELECT [objednavka],[objednavka_nadrazena] FROM [dbo].[Baleni_objednavky] WHERE [objednavka] = '" + objednavky[slozka] + "' and [objednavka_nadrazena] = '" + hlavniObj + "'", connection1))
                                        {
                                            connection1.Open();
                                            var reader1 = command1.ExecuteReader();
                                            while (reader1.Read())
                                            {
                                                objekt = reader1["objednavka"].ToString();
                                                if (objekt != null)
                                                {


                                                    vazba = true;
                                                }


                                            }
                                            reader1.Close();
                                            connection1.Close();
                                        }
                                        try
                                        {
                                            if (vazba == false)
                                            {
                                                String query = "INSERT INTO [dbo].[Baleni_objednavky]([objednavka],[objednavka_nadrazena]) VALUES ('" + objednavky[slozka] + "','" + hlavniObj + "')";
                                                using (SqlCommand command = new SqlCommand(query, connection1))
                                                {
                                                    connection1.Open();
                                                    command.ExecuteNonQuery();
                                                    connection1.Close();
                                                }
                                            }
                                        }
                                        catch
                                        {
                                            var ham = MessageBox.Show(objednavky[slozka] + " nejze zapsat", "chyba", MessageBoxButtons.YesNo);
                                        }



                                    }



                                    slozka++;
                                }





                            }






                            slozka = 0;
                            //tvorba linků
                            while (slozka < vr)
                            {

                                if (objednavky[slozka] != hlavniObj)
                                {
                                    WshShell wsh = new WshShell();
                                    IWshRuntimeLibrary.IWshShortcut shortcut = wsh.CreateShortcut(
                                    cesta_obj + "\\" + objednavky[slozka] + "\\" + lvi.Text + ".lnk") as IWshRuntimeLibrary.IWshShortcut;
                                    shortcut.Arguments = "";
                                    shortcut.TargetPath = cesta_obj + "\\" + hlavniObj + "\\" + lvi.Text + Path.GetExtension(lvi.Tag.ToString());
                                    shortcut.IconLocation = cesta_obj + "\\" + hlavniObj + "\\" + lvi.Text + Path.GetExtension(lvi.Tag.ToString());
                                    // metadata odpad
                                    shortcut.WindowStyle = 1;
                                    shortcut.Description = "my shortcut description";
                                    shortcut.WorkingDirectory = cesta_obj;
                                    shortcut.Save();
                                    StreamWriter swkk = new StreamWriter(log, true);
                                    swkk.WriteLine(DateTime.Now.ToString("dd/MM/yyyy HH:mm") + "-" + System.Environment.UserName + ": Made link: " + objednavky[slozka] + "\\" + lvi.Text + ".lnk");
                                    swkk.Close();
                                    GC.Collect();
                                }

                                slozka++;


                            }
                        }


                        




                        md.Disconnect();

                    }
                }
                else
                {
                    foreach (ListViewItem lvi in items)
                    {

                        Boolean pohoda = false;
                        while (pohoda == false)
                        {
                            if (existuje.Count > 0)
                            {
                                foreach (int ex in existuje)
                                    if (l < ex)
                                    {
                                        l = ex;
                                    }
                            }
                            pohoda = true;
                        }
                        l++;
                        string source = lvi.Tag.ToString();









                        string FileExt = Path.GetExtension(lvi.Tag.ToString()).ToString();

                        if (FileExt == ".jpg")
                        {

                            try
                            {
                                using (var image = new MagickImage(source))
                                {
                                    image.SetCompression(CompressionMethod.LosslessJPEG);
                                    image.Quality = 50;
                                    // Save frame as jpg
                                    image.Write(cesta_obj + "\\" + hlavniObj + "\\" + hlavniObj + "_" + l + ".jpg");
                                }

                                System.IO.File.Delete(source);

                            }
                            catch { var ham = MessageBox.Show(cesta_obj + "\\" + hlavniObj + "\\" + Path.GetFileName(lvi.Tag.ToString()) + " nejze zmenšit", "chyba", MessageBoxButtons.YesNo); }


                        }
                        StreamWriter swk = new StreamWriter(log,true);
                        swk.WriteLine(DateTime.Now.ToString("dd/MM/yyyy HH:mm") +"-" + System.Environment.UserName + ": Inserted: "  + hlavniObj + "\\" + hlavniObj + "_" + l + ".jpg");
                        swk.Close();













                        using (SqlConnection connection = new SqlConnection(databaseCredentials))
                        {
                            connection.Open();
                            //kontrola vazby
                            Boolean vazba = false;
                            using (SqlCommand command1 = new SqlCommand("SELECT [objednavka],[objednavka_nadrazena] FROM [dbo].[Baleni_objednavky] WHERE [objednavka] = '" + hlavniObj + "' and [objednavka_nadrazena] = '" + hlavniObj + "'", connection))
                            {

                                var reader = command1.ExecuteReader();
                                while (reader.Read())
                                {
                                    objekt = reader["objednavka"].ToString();

                                    if (objekt != null)
                                    {
                                        vazba = true;
                                    }


                                }
                                reader.Close();
                            }
                            connection.Close();
                            if (vazba == false)
                            {
                                String query = "INSERT INTO [dbo].[Baleni_objednavky]([objednavka],[objednavka_nadrazena]) VALUES (@objednavka,@nadrazena)";

                                using (SqlCommand command = new SqlCommand(query, connection))
                                {
                                    command.Parameters.AddWithValue("@objednavka", hlavniObj);
                                    command.Parameters.AddWithValue("@nadrazena", hlavniObj);
                                    connection.Open();
                                    command.ExecuteNonQuery();
                                    connection.Close();




                                }
                            }

                            

                        }




                        // přesunutí v listView
                        if (treeView_spravaFotekObjednavka.SelectedNode.Text != hlavniObj)
                        {
                            Bitmap img = new Bitmap(imageList_ObsahPC.Images[lvi.ImageIndex]);
                            using (System.Drawing.Graphics g = System.Drawing.Graphics.FromImage(img))
                            {
                                // Create a new pen.
                                System.Drawing.Pen reddish = new System.Drawing.Pen(Brushes.Red);

                                // Set the pen's width.
                                reddish.Width = (img.Width / 70) + (img.Height / 70);
                                g.DrawRectangle(reddish, 0, 0, img.Width, img.Height);


                            }
                            imageList_objednavka.Images.Add(img);
                            img.Dispose();

                        }
                        else
                        {
                            imageList_objednavka.Images.Add(imageList_ObsahPC.Images[lvi.ImageIndex]);
                        }

                        lvi.ImageIndex = imageList_objednavka.Images.Count - 1;
                        lvi.Text = hlavniObj + "_" + l;
                        lvi.Tag = cesta_obj + "\\" + hlavniObj + "\\" + hlavniObj + "_" + l + ".jpg";
                        lvi.ListView.Items.Remove(lvi);
                        lvi.Group = listView_spravaFotekObjednavka.Groups[newGroup];
                        listView_spravaFotekObjednavka.Items.Add(lvi);




                        //LINK  
                        int vr = objednavky.Count;
                        int slozka = 0;
                        
                        if (vr > 1)
                        {


                            //zápis hlavní složky fotky do databáze
                            using (SqlConnection connection1 = new SqlConnection(databaseCredentials))
                            {
                                



                                while (slozka < vr)
                                {
                                    if (objednavky[slozka] != hlavniObj)
                                    {
                                        //kontrola vazby
                                        Boolean vazba = false;
                                        using (SqlCommand command1 = new SqlCommand("SELECT [objednavka],[objednavka_nadrazena] FROM [dbo].[Baleni_objednavky] WHERE [objednavka] = '" + objednavky[slozka] + "' and [objednavka_nadrazena] = '" + hlavniObj + "'", connection1))
                                        {
                                            connection1.Open();
                                            var reader1 = command1.ExecuteReader();
                                            while (reader1.Read())
                                            {
                                                objekt = reader1["objednavka"].ToString();
                                                if (objekt != null)
                                                {
                                                    
                                                    
                                                    vazba = true;
                                                }


                                            }
                                            reader1.Close();
                                            connection1.Close();
                                        }
                                        try
                                        {
                                            if (vazba == false)
                                            {
                                                String query = "INSERT INTO [dbo].[Baleni_objednavky]([objednavka],[objednavka_nadrazena]) VALUES ('" + objednavky[slozka] + "','" + hlavniObj + "')";
                                                using (SqlCommand command = new SqlCommand(query, connection1))
                                                {
                                                    connection1.Open();
                                                    command.ExecuteNonQuery();
                                                    connection1.Close();
                                                }
                                            }
                                        }
                                        catch
                                        {
                                            var ham = MessageBox.Show(objednavky[slozka] + " nejze zapsat","chyba",MessageBoxButtons.YesNo);
                                        }
                                        


                                    }



                                    slozka++;
                                }

                                



                            }






                            slozka = 0;
                            //tvorba linků
                            while (slozka < vr)
                            {

                                if (objednavky[slozka] != hlavniObj)
                                {
                                    WshShell wsh1 = new WshShell();
                                    
                                    
                                    IWshRuntimeLibrary.IWshShortcut shortcuto = wsh1.CreateShortcut(cesta_obj + "\\" + objednavky[slozka] + "\\" + lvi.Text + ".lnk") as IWshRuntimeLibrary.IWshShortcut;
                                    shortcuto.Arguments = "";
                                    shortcuto.TargetPath =   cesta_obj + "\\" + hlavniObj + "\\" + lvi.Text + Path.GetExtension(lvi.Tag.ToString());
                                    shortcuto.IconLocation = cesta_obj + "\\" + hlavniObj + "\\" + lvi.Text + Path.GetExtension(lvi.Tag.ToString());
                                    // metadata odpad
                                    shortcuto.WindowStyle = 1;
                                    shortcuto.Description = "my shortcut description";
                                    shortcuto.WorkingDirectory = cesta_obj + objednavky[slozka];
                                    shortcuto.Save();
                                    StreamWriter swkk = new StreamWriter(log, true);
                                    swkk.WriteLine(DateTime.Now.ToString("dd/MM/yyyy HH:mm") + "-" + System.Environment.UserName + ": Made link: " + objednavky[slozka] + "\\" + lvi.Text + ".lnk");
                                    swkk.Close();

                                    GC.Collect();
                                    
                                }

                                slozka++;


                            }
                        }









                        
                    }

                }
                    

                if (listView_spravaFotekObjednavka.Items.Count > 1)
                {
                    listView_spravaFotekObjednavka.Items["empty"].Remove();
                    
                }





            }
            
        }

        







        

        

        private void button1_Click(object sender, EventArgs e)
        {
            vsechny = false;
            textBox1.Enabled = false;
            listView_spravaFotekObjednavka.AllowDrop = true;
            // Výběr objednávek


            string message, title;
                object myValue;
                title = "Výběr objednávek";
                message = "Hlavní objednávka";
                objednavky.Clear();


                
                myValue = Interaction.InputBox(message, title);
            if (myValue.ToString().Length > 3)
            {
              
                    objednavky.Add(myValue.ToString().Replace("=", "-").ToUpper());
                    hlavniObj = myValue.ToString().Replace("=", "-").ToUpper();
                




                message = "Poddružené objednávky:";
                int i = 0;
                while (i == 0)
                {
                    myValue = Interaction.InputBox(message, title);
                    
                    if (myValue.ToString().Length > 3)
                    {
                        objednavky.Add(myValue.ToString().Replace("=", "-").ToUpper());
                    }
                    
                    else
                    {
                        i = 1;
                    }
                }




                treeView_umisteni.Nodes.Clear();
                treeView_spravaFotekObjednavka_slozky();
                if (treeView_spravaFotekObjednavka.Nodes.Count > 0)
                {
                    treeView_spravaFotekObjednavka.SelectedNode = treeView_spravaFotekObjednavka.Nodes[0];
                }
            }
                


            
        }

        private static ImageCodecInfo GetEncoderInfo(string mimeType)
        {
            // Get image codecs for all image formats 
            ImageCodecInfo[] codecs = ImageCodecInfo.GetImageEncoders();

            // Find the correct image codec 
            for (int i = 0; i < codecs.Length; i++)
                if (codecs[i].MimeType == mimeType)
                    return codecs[i];

            return null;
        }


        /**/
        
        private void panel_kos_DragDrop(object sender, DragEventArgs e)
        {
            if (focus == "PC")
            {
                //if (e.Data.GetDataPresent(typeof(List<ListViewItem>)))
                {

                    string[] filerino = (string[])e.Data.GetData(DataFormats.FileDrop, true);

                    List<ListViewItem> items = new List<ListViewItem>();
                    foreach (string filtr in filerino)
                    {
                        foreach (ListViewItem item in listView_spravaFotekObsahPC.Items)
                        {
                            if (item.Tag.ToString() == filtr)
                                items.Add(item);
                        }




                    }


                    //var items = (List<ListViewItem>)e.Data.GetData(typeof(List<ListViewItem>));

                    var confirmResult = MessageBox.Show("Potvrdit smazání",
                                         "Potvrdit smazání vybraných fotek? ",
                                         MessageBoxButtons.YesNo);
                    if (confirmResult == DialogResult.Yes)
                    {
                        if (telefon == true)
                        {
                            MediaDevice md = listDevices[v];

                            md.Connect();
                            foreach (ListViewItem lvi in items)
                            {
                                
                                if (md.FileExists(lvi.Tag.ToString().Replace(md.Description,"")))
                                {
                                    md.DeleteFile(lvi.Tag.ToString().Replace(md.Description, ""));
                                    listView_spravaFotekObsahPC.Items.Remove(lvi);
                                }

                                
                            }
                            md.Disconnect();
                        }
                        else
                        {
                            foreach (ListViewItem lvi in items)
                            {

                                if (System.IO.File.Exists(lvi.Tag.ToString()))
                                {
                                    System.IO.File.Delete(lvi.Tag.ToString());
                                    listView_spravaFotekObsahPC.Items.Remove(lvi);
                                }


                            }
                        }
                        
                    }
                        
                }
            }
            else
            if (focus == "objednavka")
            { 
                //DirectoryInfo dir = new DirectoryInfo(cesta_obj + "\\" + treeView_spravaFotekObjednavka.SelectedNode.Text + "\\");
                List<string> smazat = new List<string>();
                List<string> slozkaFotky = new List<string>();
                List<string> souborFotky = new List<string>();
               // if (e.Data.GetDataPresent(typeof(List<ListViewItem>)))
                {
                    string[] filerino = (string[])e.Data.GetData(DataFormats.FileDrop, true);

                    List<ListViewItem> items = new List<ListViewItem>();
                    foreach (string filtr in filerino)
                    {
                        foreach (ListViewItem item in listView_spravaFotekObjednavka.Items)
                        {
                            if (item.Tag.ToString() == filtr)
                                items.Add(item);
                        }




                    }
                    //  var items = (List<ListViewItem>)e.Data.GetData(typeof(List<ListViewItem>));


                    foreach (ListViewItem lvi in items)
                    {
                        slozkaFotky.Clear();
                        slozkaFotky.AddRange(lvi.Text.Split('_'));
                        using (SqlConnection connection1 = new SqlConnection(databaseCredentials))
                        {
                            connection1.Open();
                            using (SqlCommand command1 = new SqlCommand("SELECT [objednavka], [objednavka_nadrazena] FROM[dbo].[Baleni_objednavky]  WHERE [objednavka_nadrazena] ='" + slozkaFotky[0] + "'", connection1))
                            {


                                smazat.Clear();
                                var reader1 = command1.ExecuteReader();
                                while (reader1.Read())
                                {
                                    string slozka = reader1["objednavka"].ToString();
                                    if (System.IO.File.Exists(cesta_obj + "\\" + slozka + "\\" + listView_spravaFotekObjednavka.SelectedItems[0].Text + ".jpg") || System.IO.File.Exists(cesta_obj + "\\" + slozka + "\\" + listView_spravaFotekObjednavka.SelectedItems[0].Text + ".lnk"))
                                        smazat.Add(slozka);


                                }
                                reader1.Close();

                            }
                            connection1.Close();
                        }


                        if (smazat.Count > 1)
                        {
                            string varovani = "Tímto smažete i kopie této fotky u objednávek ";
                            foreach (string slozka in smazat)
                            {
                                if (slozka != treeView_spravaFotekObjednavka.SelectedNode.Text)
                                    varovani += slozka + ", ";
                            }




                            var confirmResult = MessageBox.Show(varovani,
                                         "Potvrdit smazání fotky " + lvi.Text,
                                         MessageBoxButtons.YesNo);
                            if (confirmResult == DialogResult.Yes)
                            {

                                //Smazání fotky ze složky
                                foreach (string slozka in smazat)
                                {
                                    string fileExt = Path.GetExtension(lvi.Tag.ToString());
                                    Console.Write(" ");

                                    if (System.IO.File.Exists(cesta_obj + "\\" + slozka + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".jpg"))
                                    {
                                        try
                                        {
                                            System.IO.File.Delete(cesta_obj + @"\" + slozka + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".jpg");
                                            StreamWriter sw = new StreamWriter(log, true);
                                            sw.WriteLine(DateTime.Now.ToString("dd/MM/yyyy HH:mm") + "-" + System.Environment.UserName + ": Deleted: " + slozka + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".jpg");
                                            sw.Close();
                                        }
                                        catch
                                        {
                                            var ham = MessageBox.Show("chyba",
                                                lvi.Tag.ToString() + " nelze smazat",
                                                MessageBoxButtons.YesNo);
                                        }
                                    }

                                    
                                    if (System.IO.File.Exists(cesta_obj + "\\" + slozka + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".lnk"))
                                    {
                                        try
                                        {
                                            System.IO.File.Delete(cesta_obj + @"\" + slozka + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".lnk");
                                            StreamWriter sw = new StreamWriter(log, true);
                                            sw.WriteLine(DateTime.Now.ToString("dd/MM/yyyy HH:mm") + "-" + System.Environment.UserName + ": Deleted: " + slozka + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".lnk");
                                            sw.Close();
                                        }
                                        catch
                                        {
                                            var ham = MessageBox.Show("chyba",
                                                lvi.Tag.ToString() + " nelze smazat",
                                                MessageBoxButtons.YesNo);
                                        }
                                    }




                                    
                                    



                                    using (SqlConnection connection1 = new SqlConnection(databaseCredentials))
                                    {
                                        DirectoryInfo director = new DirectoryInfo(cesta_obj + "\\" + slozka);
                                        int count = 0;
                                        foreach (FileInfo file in director.GetFiles())
                                        {
                                            souborFotky.Clear();
                                            souborFotky.AddRange(file.Name.Split('_'));
                                            if (souborFotky[0] == slozkaFotky[0])
                                            {
                                                count++;
                                            }
                                        }


                                        

                                        if (count == 0)
                                        {
                                            connection1.Open();
                                            using (SqlCommand command = new SqlCommand("DELETE FROM [KOMFI].[dbo].[Baleni_objednavky] WHERE [objednavka] = @objednavka and [objednavka_nadrazena] = @nadrazena", connection1))
                                            {
                                                souborFotky.Clear();
                                                souborFotky.AddRange(Path.GetFileNameWithoutExtension(lvi.Tag.ToString()).Split('_'));
                                                command.Parameters.AddWithValue("@objednavka", slozka);
                                                command.Parameters.AddWithValue("@nadrazena", souborFotky[0]);



                                                command.ExecuteNonQuery();
                                            }
                                            connection1.Close();
                                        }
                                    }



                                }





                                // odstranění z listView

                                lvi.ListView.Items.Remove(lvi);






                            }

                        }   
                        if (smazat.Count == 1)
                        {

                            string fileExt = Path.GetExtension(lvi.Tag.ToString());
                            Console.Write(" ");

                            if (System.IO.File.Exists(cesta_obj + "\\" + smazat[0] + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".jpg"))
                            {
                                try
                                {
                                    System.IO.File.Delete(cesta_obj + @"\" + smazat[0] + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".jpg");
                                    StreamWriter sw = new StreamWriter(log, true);
                                    sw.WriteLine(DateTime.Now.ToString("dd/MM/yyyy HH:mm") + "-" + System.Environment.UserName + ": Deleted: " + smazat[0] + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".jpg");
                                    sw.Close();
                                }
                                catch
                                {
                                    var ham = MessageBox.Show("chyba",
                                        lvi.Tag.ToString() + " nelze smazat",
                                        MessageBoxButtons.YesNo);
                                }
                            }

                            
                            if (System.IO.File.Exists(cesta_obj + "\\" + smazat[0] + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".lnk"))
                            {
                                try
                                {
                                    System.IO.File.Delete(cesta_obj + @"\" + smazat[0] + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".lnk");
                                    StreamWriter sw = new StreamWriter(log, true);
                                    sw.WriteLine(DateTime.Now.ToString("dd/MM/yyyy HH:mm") + "-" + System.Environment.UserName + ": Deleted: " + smazat[0] + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".lnk");
                                    sw.Close();
                                }
                                catch
                                {
                                    var ham = MessageBox.Show("chyba",
                                        lvi.Tag.ToString() + " nelze smazat",
                                        MessageBoxButtons.YesNo);
                                }
                            }
                        



                            using (SqlConnection connection1 = new SqlConnection(databaseCredentials))
                            {
                                DirectoryInfo director = new DirectoryInfo(cesta_obj + "\\" + smazat[0]);
                                int count = 0;
                                foreach (FileInfo file in director.GetFiles())
                                {
                                    souborFotky.Clear();
                                    souborFotky.AddRange(file.Name.Split('_'));
                                    if (souborFotky[0] == slozkaFotky[0])
                                    {
                                        count++;
                                    }
                                }


                                

                                if (count == 0)
                                {
                                    connection1.Open();
                                    using (SqlCommand command = new SqlCommand("DELETE FROM [KOMFI].[dbo].[Baleni_objednavky] WHERE [objednavka] = @objednavka and [objednavka_nadrazena] = @nadrazena", connection1))
                                    {
                                        souborFotky.Clear();
                                        souborFotky.AddRange(Path.GetFileNameWithoutExtension(lvi.Tag.ToString()).Split('_'));
                                        command.Parameters.AddWithValue("@objednavka", smazat[0]);
                                        command.Parameters.AddWithValue("@nadrazena", souborFotky[0]);



                                        command.ExecuteNonQuery();
                                    }
                                    connection1.Close();
                                }
                            }






                            // odstranění z listView

                            lvi.ListView.Items.Remove(lvi);





                            








                        }



                    }
                    
                    treeView_umisteni.Nodes.Clear();












                }
            }
            
        }

        private void button2_Click(object sender, EventArgs e)
        {
            listView_spravaFotekObsahPC.Items.Clear();
            treeView_spravaFotekObsahPC.Nodes.Clear();
            telefon = true;
            telefony();
            
        }

        private void button3_Click(object sender, EventArgs e)
        {
            vsechny = true;
            textBox1.Enabled = true;
            treeView_umisteni.Nodes.Clear();
            listView_spravaFotekObjednavka.AllowDrop = false;
            var directories = System.IO.Directory.GetDirectories(cesta_obj);
            objednavky.Clear();
            hlavniObj = "";
            foreach (var directory in directories)
            {
                objednavky.Add(Path.GetFileNameWithoutExtension(directory));
            }


            treeView_spravaFotekObjednavka_slozky();
        }

        private void listView_spravaFotekObjednavka_MouseClick(object sender, MouseEventArgs e)
        {
            if (listView_spravaFotekObjednavka.SelectedItems != null)
            {   
                if (listView_spravaFotekObjednavka.SelectedItems[0].Name != "empty")
                {
                    treeView_umisteni.Nodes.Clear();
                    List<string> slozkaFotky = new List<string>();
                    slozkaFotky.Clear();
                    slozkaFotky.AddRange(listView_spravaFotekObjednavka.SelectedItems[0].Text.Split('_'));
                    using (SqlConnection connection1 = new SqlConnection(databaseCredentials))
                    {
                        connection1.Open();
                        using (SqlCommand command1 = new SqlCommand("SELECT [objednavka], [objednavka_nadrazena] FROM[dbo].[Baleni_objednavky]  WHERE [objednavka_nadrazena] ='" + slozkaFotky[0] + "'", connection1))
                        {



                            var reader1 = command1.ExecuteReader();
                            while (reader1.Read())
                            {

                                string slozka = reader1["objednavka"].ToString();
                                if (System.IO.File.Exists(cesta_obj + "\\" + slozka + "\\" + listView_spravaFotekObjednavka.SelectedItems[0].Text + ".jpg") || System.IO.File.Exists(cesta_obj + "\\" + slozka + "\\" + listView_spravaFotekObjednavka.SelectedItems[0].Text + ".lnk"))
                                {
                                    TreeNode node = new TreeNode(slozka);
                                    node.Tag = slozka;
                                    node.Text = slozka;
                                    treeView_umisteni.Nodes.Add(node);

                                }






                            }
                            reader1.Close();

                        }
                        connection1.Close();
                    }
                } 

            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            treeView_spravaFotekObsahPC.Nodes.Clear();
            listView_spravaFotekObsahPC.Items.Clear();
            telefon = false;
            NactiJednotky();
            
        }

        private void button5_Click(object sender, EventArgs e)
        {
            treeView_spravaFotekObsahPC.Nodes.Clear();
            listView_spravaFotekObsahPC.Items.Clear();
            telefon = false;
            callGoogle();
        }

        private void Form1_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (System.IO.File.Exists("mtpCache.jpg"))
            {
                System.IO.File.Delete("mtpCache.jpg");
            }



            StreamWriter sw = new StreamWriter("config.txt");
            sw.WriteLine("google-" + google);
            sw.WriteLine("cesta_objednavek-" + cesta_obj);
            sw.WriteLine("log-" + log);
            sw.WriteLine("state-" + WindowState.ToString());
            sw.WriteLine("sizeX-" + ClientSize.Width);
            sw.WriteLine("sizeY-" + ClientSize.Height);
            sw.WriteLine("positionX-" + Location.X);
            sw.WriteLine("positionY-" + Location.Y);
            sw.WriteLine("databaseCredentials-" + databaseCredentials);


            sw.Close();

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            if (vsechny == true)
            {
                treeView_umisteni.Nodes.Clear();
                var directories = System.IO.Directory.GetDirectories(cesta_obj);
                objednavky.Clear();
                hlavniObj = "";
                foreach (var directory in directories)
                {
                    if (directory.Contains(textBox1.Text.ToUpper()))
                    {
                        objednavky.Add(Path.GetFileNameWithoutExtension(directory));
                    }
                    
                }


                treeView_spravaFotekObjednavka_slozky();
            }
        }
        

        private void listView_spravaFotekObsahPC_KeyDown(object sender, KeyEventArgs e)
        {
            if(e.KeyData == Keys.Delete)
            {
                if (listView_spravaFotekObsahPC.SelectedItems.Count > 0)
                {
                    if (listView_spravaFotekObsahPC.SelectedItems[0].Text.ToString() != "")
                    {
                        var confirmResult = MessageBox.Show("Potvrdit smazání vybraných fotek",
                                         "Varování",
                                         MessageBoxButtons.YesNo);
                        if (confirmResult == DialogResult.Yes)
                        {
                            if (telefon == true)
                            {
                                foreach (ListViewItem lvi in listView_spravaFotekObsahPC.SelectedItems)
                                {
                                    MediaDevice md = listDevices[v];

                                    md.Connect();
                                    if (md.FileExists(lvi.Tag.ToString().Replace(md.Description, "")))
                                    {
                                        md.DeleteFile(lvi.Tag.ToString().Replace(md.Description, ""));
                                        listView_spravaFotekObsahPC.Items.Remove(lvi);
                                    }

                                }
                            }
                            else
                            {
                                foreach (ListViewItem lvi in listView_spravaFotekObsahPC.SelectedItems)
                                {

                                    if (System.IO.File.Exists(lvi.Tag.ToString()))
                                    {
                                        System.IO.File.Delete(lvi.Tag.ToString());
                                        listView_spravaFotekObsahPC.Items.Remove(lvi);
                                    }


                                }
                            }
                        }
                            



                    }
                    
                }
            }
        }

        private void listView_spravaFotekObjednavka_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyData == Keys.Delete)
            {
                if (listView_spravaFotekObjednavka.SelectedItems.Count > 0)
                {
                    if (listView_spravaFotekObjednavka.SelectedItems[0].Text.ToString() != "")
                    {
                        //DirectoryInfo dir = new DirectoryInfo(cesta_obj + "\\" + treeView_spravaFotekObjednavka.SelectedNode.Text + "\\");
                        List<string> smazat = new List<string>();
                        List<string> slozkaFotky = new List<string>();
                        List<string> souborFotky = new List<string>();
                        treeView_umisteni.Nodes.Clear();
                        var items = listView_spravaFotekObjednavka.SelectedItems;


                        foreach (ListViewItem lvi in items)
                        {
                            slozkaFotky.Clear();
                            slozkaFotky.AddRange(lvi.Text.Split('_'));
                            using (SqlConnection connection1 = new SqlConnection(databaseCredentials))
                            {
                                connection1.Open();
                                using (SqlCommand command1 = new SqlCommand("SELECT [objednavka], [objednavka_nadrazena] FROM[dbo].[Baleni_objednavky]  WHERE [objednavka_nadrazena] ='" + slozkaFotky[0] + "'", connection1))
                                {


                                    smazat.Clear();
                                    var reader1 = command1.ExecuteReader();
                                    while (reader1.Read())
                                    {
                                        string slozka = reader1["objednavka"].ToString();
                                        if (System.IO.File.Exists(cesta_obj + "\\" + slozka + "\\" + listView_spravaFotekObjednavka.SelectedItems[0].Text + ".jpg") || System.IO.File.Exists(cesta_obj + "\\" + slozka + "\\" + listView_spravaFotekObjednavka.SelectedItems[0].Text + ".lnk"))
                                            smazat.Add(slozka);


                                    }
                                    reader1.Close();

                                }
                                connection1.Close();
                            }


                            if (smazat.Count > 1)
                            {
                                string varovani = "Tímto smažete i kopie této fotky u objednávek ";
                                foreach (string slozka in smazat)
                                {
                                    if (slozka != treeView_spravaFotekObjednavka.SelectedNode.Text)
                                        varovani += slozka + ", ";
                                }




                                var confirmResult = MessageBox.Show(varovani,
                                             "Potvrdit smazání fotky " + lvi.Text,
                                             MessageBoxButtons.YesNo);
                                if (confirmResult == DialogResult.Yes)
                                {

                                    //Smazání fotky ze složky
                                    foreach (string slozka in smazat)
                                    {
                                        string fileExt = Path.GetExtension(lvi.Tag.ToString());
                                        Console.Write(" ");

                                        if (System.IO.File.Exists(cesta_obj + "\\" + slozka + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".jpg"))
                                        {
                                            try
                                            {
                                                System.IO.File.Delete(cesta_obj + @"\" + slozka + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".jpg");
                                                StreamWriter sw = new StreamWriter(log, true);
                                                sw.WriteLine(DateTime.Now.ToString("dd/MM/yyyy HH:mm") + "-" + System.Environment.UserName + ": Deleted: " + slozka + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".jpg");
                                                sw.Close();
                                            }
                                            catch
                                            {
                                                var ham = MessageBox.Show("chyba",
                                                    lvi.Tag.ToString() + " nelze smazat",
                                                    MessageBoxButtons.YesNo);
                                            }
                                        }

                                        
                                        if (System.IO.File.Exists(cesta_obj + "\\" + slozka + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".lnk"))
                                        {
                                            try
                                            {
                                                System.IO.File.Delete(cesta_obj + @"\" + slozka + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".lnk");
                                                StreamWriter sw = new StreamWriter(log, true);
                                                sw.WriteLine(DateTime.Now.ToString("dd/MM/yyyy HH:mm") + "-" + System.Environment.UserName + ": Deleted: " + slozka + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".lnk");
                                                sw.Close();
                                            }
                                            catch
                                            {
                                                var ham = MessageBox.Show("chyba",
                                                    lvi.Tag.ToString() + " nelze smazat",
                                                    MessageBoxButtons.YesNo);
                                            }
                                        }









                                        using (SqlConnection connection1 = new SqlConnection(databaseCredentials))
                                        {
                                            DirectoryInfo director = new DirectoryInfo(cesta_obj + "\\" + slozka);
                                            int count = 0;
                                            foreach (FileInfo file in director.GetFiles())
                                            {
                                                souborFotky.Clear();
                                                souborFotky.AddRange(file.Name.Split('_'));
                                                if (souborFotky[0] == slozkaFotky[0])
                                                {
                                                    count++;
                                                }
                                            }




                                            if (count == 0)
                                            {
                                                connection1.Open();
                                                using (SqlCommand command = new SqlCommand("DELETE FROM [KOMFI].[dbo].[Baleni_objednavky] WHERE [objednavka] = @objednavka and [objednavka_nadrazena] = @nadrazena", connection1))
                                                {
                                                    souborFotky.Clear();
                                                    souborFotky.AddRange(Path.GetFileNameWithoutExtension(lvi.Tag.ToString()).Split('_'));
                                                    command.Parameters.AddWithValue("@objednavka", slozka);
                                                    command.Parameters.AddWithValue("@nadrazena", souborFotky[0]);



                                                    command.ExecuteNonQuery();
                                                }
                                                connection1.Close();
                                            }
                                        }



                                    }





                                    // odstranění z listView

                                    lvi.ListView.Items.Remove(lvi);






                                }

                            }
                            if (smazat.Count == 1)
                            {

                                string fileExt = Path.GetExtension(lvi.Tag.ToString());
                                Console.Write(" ");

                                if (System.IO.File.Exists(cesta_obj + "\\" + smazat[0] + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".jpg"))
                                {
                                    try
                                    {
                                        System.IO.File.Delete(cesta_obj + @"\" + smazat[0] + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".jpg");
                                        StreamWriter sw = new StreamWriter(log, true);
                                        sw.WriteLine(DateTime.Now.ToString("dd/MM/yyyy HH:mm") + "-" + System.Environment.UserName + ": Deleted: " + smazat[0] + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".jpg");
                                        sw.Close();
                                    }
                                    catch
                                    {
                                        var ham = MessageBox.Show("chyba",
                                            lvi.Tag.ToString() + " nelze smazat",
                                            MessageBoxButtons.YesNo);
                                    }
                                }

                                
                                if (System.IO.File.Exists(cesta_obj + "\\" + smazat[0] + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".lnk"))
                                {
                                    try
                                    {
                                        System.IO.File.Delete(cesta_obj + @"\" + smazat[0] + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".lnk");
                                        StreamWriter sw = new StreamWriter(log, true);
                                        sw.WriteLine(DateTime.Now.ToString("dd/MM/yyyy HH:mm") + "-" + System.Environment.UserName + ": Deleted: " + smazat[0] + "\\" + Path.GetFileNameWithoutExtension(lvi.Tag.ToString()) + ".lnk");
                                        sw.Close();
                                    }
                                    catch
                                    {
                                        var ham = MessageBox.Show("chyba",
                                            lvi.Tag.ToString() + " nelze smazat",
                                            MessageBoxButtons.YesNo);
                                    }
                                }




                                using (SqlConnection connection1 = new SqlConnection(databaseCredentials))
                                {
                                    DirectoryInfo director = new DirectoryInfo(cesta_obj + "\\" + smazat[0]);
                                    int count = 0;
                                    foreach (FileInfo file in director.GetFiles())
                                    {
                                        souborFotky.Clear();
                                        souborFotky.AddRange(file.Name.Split('_'));
                                        if (souborFotky[0] == slozkaFotky[0])
                                        {
                                            count++;
                                        }
                                    }




                                    if (count == 0)
                                    {
                                        connection1.Open();
                                        using (SqlCommand command = new SqlCommand("DELETE FROM [KOMFI].[dbo].[Baleni_objednavky] WHERE [objednavka] = @objednavka and [objednavka_nadrazena] = @nadrazena", connection1))
                                        {
                                            souborFotky.Clear();
                                            souborFotky.AddRange(Path.GetFileNameWithoutExtension(lvi.Tag.ToString()).Split('_'));
                                            command.Parameters.AddWithValue("@objednavka", smazat[0]);
                                            command.Parameters.AddWithValue("@nadrazena", souborFotky[0]);



                                            command.ExecuteNonQuery();
                                        }
                                        connection1.Close();
                                    }
                                }






                                // odstranění z listView

                                lvi.ListView.Items.Remove(lvi);














                            }



                        }
















                    }
                }
            }
        }

        private void treeView_spravaFotekObjednavka_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyData == Keys.Delete)
            {

                if(treeView_spravaFotekObjednavka.SelectedNode.Tag.ToString() != "")
                {

                    DirectoryInfo dir = new DirectoryInfo(cesta_obj + "\\" + treeView_spravaFotekObjednavka.SelectedNode.Tag.ToString());
                    if (dir.Exists)
                    {
                        int count = 0;
                        foreach (FileInfo files in dir.GetFiles())
                        {
                            if (files.Extension == ".jpg" || files.Extension == ".lnk")
                            {
                                count = 1;
                                break;
                            }
                        }
                        if (count == 0)
                        {
                            System.IO.Directory.Delete(cesta_obj + "\\" + treeView_spravaFotekObjednavka.SelectedNode.Tag.ToString(),true);
                            treeView_spravaFotekObjednavka.Nodes.Remove(treeView_spravaFotekObjednavka.SelectedNode);
                        }
                        else
                        {
                            var ham = MessageBox.Show("Složka není prázdná",
                                                    "chyba",
                                                    MessageBoxButtons.YesNo);
                        }
                    }
                    
                }



            }
        
        }

        private void listView_spravaFotekObsahPC_SelectedIndexChanged(object sender, EventArgs e)
        {

        }
    }
}

