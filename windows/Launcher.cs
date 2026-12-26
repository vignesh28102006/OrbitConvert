using System;
using System.IO;
using System.Diagnostics;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Microsoft.Win32;
class Orbit {
 static string root=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"OrbitDesktop");
 static string launcher=Path.Combine(root,"Menu","Orbit.exe");
 static string ReadVersion(string path){
  string v=File.ReadAllText(path).Trim();
  if(!Regex.IsMatch(v,@"^v[0-9]+\.[0-9]+\.[0-9]+$"))throw new Exception("Invalid version");
  return v;
 }
 static void Install(string src){
  string v=ReadVersion(Path.Combine(src,"version.txt"));
  string dir=Path.Combine(root,v);
  Directory.CreateDirectory(dir);
  File.Copy(Path.Combine(src,"OrbitCore.exe"),Path.Combine(dir,"OrbitCore.exe"),true);
  Directory.CreateDirectory(Path.GetDirectoryName(launcher));
  foreach(string f in Directory.GetFiles(Path.Combine(src,"Menu"))){
   string target=Path.Combine(root,"Menu",Path.GetFileName(f));
   if(!File.Exists(target))File.Copy(f,target);
  }
  if(!File.Exists(launcher))File.Copy(Application.ExecutablePath,launcher);
  File.WriteAllText(Path.Combine(root,"current.txt"),v);
  string automatic=Path.Combine(root,"automatic");
  if(MessageBox.Show("Automatically download and install Orbit Convert updates from GitHub?","Orbit Convert",MessageBoxButtons.YesNo)==DialogResult.Yes)
   File.WriteAllText(automatic,"yes");
  else File.Delete(automatic);
  dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
  dynamic link=shell.CreateShortcut(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs),"Orbit Convert.lnk"));
  link.TargetPath=launcher;link.IconLocation=Path.Combine(root,"Menu","Orbit.ico");link.Save();
  bool direct=false;
  try{
   var ps=new ProcessStartInfo(Path.Combine(Environment.SystemDirectory,@"WindowsPowerShell\v1.0\powershell.exe"),
    "-NoProfile -NonInteractive -Command \"if (!(Get-AppxPackage OrbitDesktop.Menu)) {Add-AppxPackage -Register (Join-Path $env:LOCALAPPDATA 'OrbitDesktop/Menu/AppxManifest.xml') -ErrorAction Stop}; if (!(Get-AppxPackage OrbitDesktop.Menu)){exit 1}\"");
   ps.UseShellExecute=false;ps.CreateNoWindow=true;
   using(var p=Process.Start(ps)){p.WaitForExit();direct=p.ExitCode==0;}
  }catch(Exception){}
  foreach(string ext in new[]{"doc","docx","rtf","odt","pdf","txt"}){
   string key=@"Software\Classes\SystemFileAssociations\."+ext+@"\shell\OrbitDesktop";
   if(direct){Registry.CurrentUser.DeleteSubKeyTree(key,false);continue;}
   using(var k=Registry.CurrentUser.CreateSubKey(key)){
    k.SetValue("","Convert");k.SetValue("MultiSelectModel","Single");
    k.SetValue("Icon",Path.Combine(root,"Menu","Orbit.ico"));
    using(var cmd=k.CreateSubKey("command"))cmd.SetValue("","\""+launcher+"\" \"%1\"");
   }
  }
  MessageBox.Show("Installed "+v+". Open Orbit Convert from Start or "+(direct?"right-click a document and choose Convert.":"right-click a document and choose Show more options > Convert."),"Orbit Convert");
 }
 [STAThread]
 static void Main(string[] args){
  try{
   string src=AppDomain.CurrentDomain.BaseDirectory;
   if(File.Exists(Path.Combine(src,"version.txt"))){Install(src);return;}
   string v=ReadVersion(Path.Combine(root,"current.txt"));
   string cmd="";
   foreach(string a in args)cmd+=" \""+Path.GetFullPath(a)+"\"";
   Process.Start(new ProcessStartInfo(Path.Combine(root,v,"OrbitCore.exe"),cmd){UseShellExecute=false,WorkingDirectory=root});
  }catch(Exception e){MessageBox.Show(e.Message,"Orbit Convert");}
 }
}

