using System;
using System.Linq;
using System.IO;
using System.Text;
using System.Collections.Generic;
namespace PosterCutSetup {
 internal static class Sim {
  public sealed class ProfileKey:IDisposable{
   public object GetValue(string name)=>Settings.TryGetValue(name,out var x)?x:null;
   public void SetValue(string name,string value){Settings[name]=value;}
   public void DeleteValue(string name,bool fail){Settings.Remove(name);}
   public void Dispose(){}
  }
  public static Dictionary<string,string> Settings=new Dictionary<string,string>();
  public static string ModelRoot=Path.GetFullPath("files");
  public static void PlatformCheck(CorelConnectionLease c){c.AssertOwned();}
  public static bool FailIcons;
  public sealed class Code {
   public string text="";
   public int CountOfLines=>text.Length==0 ? 0 : text.Split('\n').Length;
   public string Lines(int index,int n)=>String.Join("\r\n",text.Split('\n').Skip(index-1).Take(n));
   public void InsertLines(int pos,string add){var l=CountOfLines==0?new List<string>():text.Split('\n').ToList();l.InsertRange(pos-1,add.Replace("\r","").Split('\n'));text=String.Join("\n",l);}
   public void DeleteLines(int pos,int n){var l=text.Split('\n').ToList();l.RemoveRange(pos-1,n);text=String.Join("\n",l);}
   public int writes;
   public void AddFromString(string add){writes++;InsertLines(CountOfLines+1,add);}
  }
  public sealed class Component {
   public int Type=>Name=="ThisMacroStorage"?100:1;
   public string Name{get;set;}
   public Code CodeModule{get;}=new Code();
  }
  public sealed class Components {
   public List<Component> list=new List<Component>();
   public int Count=>list.Count;
   public Component Item(string name)=>list.FirstOrDefault(c=>c.Name==name);
   public Component Item(int index)=>list[index-1];
   public Component Add(int type){var c=new Component{Name="New"+Count};list.Add(c);return c;}
   public void Remove(Component c){list.Remove(c);}
  }
  public sealed class Addin {
   public string Name{get;set;} public string FullFileName{get;set;}
   public bool Dirty{get;set;} public bool Stuck{get;set;}
   public Project Parent{get;set;}
   public void Unload(){if(!Stuck)Parent.extra.Remove(this);}
  }
  public sealed class Project {
   public List<Addin> extra=new List<Addin>();
   public int Count=>extra.Count+1;
   public object Item(int i)=>i==1?(object)this:extra[i-2];
   public string Name=>"GlobalMacros";
   public string FileName{get;set;}
   public string FullFileName=>FileName;
   public bool Dirty=>false;
   public bool Locked=>false;
   public bool PasswordProtected=>false;
   public bool Saved=>true;
   public Components VBComponents{get;}=new Components();
   public Project Item(string name)=>name==Name?this:null;
   public bool Enabled=>true;
   public Project FindControl(int a,int b)=>this;
   public void Execute(){File.WriteAllText(FileName,new string('x',600)+String.Join("\n",VBComponents.list.Select(c=>c.Name+"="+c.CodeModule.text)));}
  }
  public sealed class Manager{
   public Project Projects{get;}=new Project();
   public string UserGMSPath{get;set;} public string GMSPath{get;set;}
   public int paints,cancels;public bool refusePaint;
   public void RunMacro(string proj,string command){if(proj=="GlobalMacros" && command=="PosterCut06.RPKPaintNow"){if(refusePaint)throw new IOException("VBA disabled");paints++;}if(command=="PosterCut06.RPKCancelStartup082")cancels++;}
  }
  public sealed class IDE {
   public Project ActiveVBProject{get;set;}
   public Project CommandBars=>ActiveVBProject;
   public Project VBProjects=>ActiveVBProject;
  }
  public sealed class Button {
   public string Tag{get;set;} public string Caption{get;set;} public string Parameter{get;set;}
   public string ToolTipText{get;set;} public string DescriptionText{get;set;}
   public Buttons Controls{get;set;}
   public string ID{get;set;}=Guid.NewGuid().ToString("D");
   public string icon; public bool Visible{get;set;}=true;
   public bool SetCustomIcon(string path){if(FailIcons&&Parameter.EndsWith(".Neon"))return false;icon=path;return File.Exists(path);}
  }
  public sealed class Buttons {
   public List<Button> list=new List<Button>();
   public int Count=>list.Count;
   public Button Item(int i)=>list[i-1];
   public void Remove(int i)=>list.RemoveAt(i-1);
   public Button AddCustomButton(string category,string macro,int pos,bool temp){
    var b=new Button{Parameter=macro};if(pos==0)list.Add(b);else list.Insert(pos-1,b);return b;
   }
  }
  public sealed class Bar {
   public Bars parent;
   public string Name{get;set;}
   public string Local; public string NameLocal=>Local??Name;
   public bool BuiltIn=>Name=="Standard";
   public bool Visible{get;set;}
   public int Position{get;set;} public int Left{get;set;}
   public Buttons Controls{get;}=new Buttons();
   public void Delete(){if(BuiltIn)throw new Exception("foreign");parent.list.Remove(this);}
  }
  public sealed class Bars {
   public List<Bar> list=new List<Bar>();
   public int Count=>list.Count;
   public Bar Item(int i)=>list[i-1];
   public Bar Add(string name,int pos,bool temp){var b=new Bar{parent=this,Name=name};list.Add(b);return b;}
  }
  public sealed class App:ICorelConnectionPlatform {
   public List<string> Documents{get;}=new List<string>();
   public IDE VBE{get;}=new IDE();
   public Manager GMSManager{get;}=new Manager();
   public Bars CommandBars{get;}=new Bars();
   public App AppWindow=>this;
   public int Handle=>0; public int Width=>1920;public int Left=>-1920;
   public void Refresh(){}
   public int SessionId=>1;public string Sid=>"S-model";
   public CorelProcess process; public CorelConnectionLease lease;
   public int[] Discover()=>new[]{process.Major};public CorelProcess[] Running()=>new[]{process};
   public string CurVer()=>"";public object GetActive(string a)=>this;
   public CorelProcess Identify(object app)=>Object.ReferenceEquals(this,app)?process:null;
   public void ValidateExactServer(string exact,int major){throw new Exception("server");}
   public object StartExact(string exact,int major){throw new Exception("launch");}
   public Components modules=>GMSManager.Projects.VBComponents;
   public Code storage=>modules.Item("ThisMacroStorage").CodeModule;
   public string path=>GMSManager.Projects.FileName;
   public string signature=>"Bar-"+process.Major;
   public string slot=>"Template-"+process.Major;
   public App(int major){
    GMSManager.UserGMSPath=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),"Corel","CorelDRAW Graphics Suite",major.ToString(),"Draw","GMS");
    string machine=Path.GetFullPath("Corel"+major);
    GMSManager.GMSPath=Path.Combine(machine,"Draw","GMS");
    process=new CorelProcess(major,100+major,1,1000,Sid,Path.Combine(machine,"Programs64","CorelDRW.exe"));
    lease=new CorelConnectionLease(this,process,this,false);
    var g=GMSManager.Projects;
    g.FileName=Path.GetFullPath("GlobalMacros-"+major+".gms");
    VBE.ActiveVBProject=g;
    modules.Add(100).Name="ThisMacroStorage";
    storage.text="Option Explicit\n' Existing user procedures";
    CommandBars.Add("Standard",1,false).Controls.AddCustomButton("","Other.Foo.Bar",0,false);
    g.Execute();
   }
  }
  static int num;
  static void Check(bool ok,string text){if(!ok)throw new Exception(text);num++;}
  static void Rejected(Action action,string text){
   try {action();}catch(Exception e){Check(e.Message.Contains(text),e.ToString());return;}
   throw new Exception("expected refusal "+text);
  }
  static void TestEcut(Kit kit,int v){
   int before=num;
   var a=new App(v);
   var dir=a.GMSManager.UserGMSPath;
   var machine=a.GMSManager.GMSPath;
   Directory.CreateDirectory(dir);Directory.CreateDirectory(machine);
   string single=Path.Combine(dir,"eCut.gms"),other=Path.Combine(machine,"ECUT6.GMS");
   var unrelated=Path.Combine(dir,"eCut_Custom.gms");
   var separate=Path.Combine(ModelRoot,"Other"+v,"eCut.gms");
   Directory.CreateDirectory(Path.GetDirectoryName(separate));
   File.WriteAllText(single,"one");File.WriteAllText(other,"two");
   File.WriteAllText(unrelated,"user");File.WriteAllText(separate,"elsewhere");
   var projs=a.GMSManager.Projects;
   var live=new Addin{Parent=projs,FullFileName=single,Name="eCut"};
   projs.extra.Add(live);
   var bar=a.CommandBars.Add("eCut 7",1,false);bar.Visible=true;
   bar.Controls.AddCustomButton("","eCut.Run.Command",0,false);
   var standard=a.CommandBars.Item(1);standard.Visible=true;
   var command=standard.Controls.AddCustomButton("","eCut6.Module.Start",0,false);
   var near=a.CommandBars.Add("eCut My Tools",1,false);near.Visible=true;
   var journal=new List<string>();
   Func<Ecut> make=()=>new Ecut(kit,a.lease,journal.Add);
   bool ok;string title;
   make().Run(false,true,out ok,out title);
   Check(!ok&&bar.Visible&&File.Exists(single)&&projs.Count==2,"read only");
   a.Documents.Add("keep.cdr");
   make().Run(false,false,out ok,out title);
   Check(!ok&&File.Exists(single)&&bar.Visible&&projs.Count==2&&a.Documents.Count==1,"open protected");
   a.Documents.Clear();
   live.Dirty=true;
   make().Run(true,false,out ok,out title);
   Check(!ok&&File.Exists(single)&&projs.Count==2&&bar.Visible,"dirty");
   live.Dirty=false;live.Stuck=true;
   make().Run(true,false,out ok,out title);
   Check(!ok&&File.Exists(single)&&projs.Count==2&&bar.Visible,"unload failed");
   live.Stuck=false;
   FailIcons=true;
   string report=make().Run(false,false,out ok,out title);
   FailIcons=false;
   Check(!ok&&!File.Exists(single)&&!File.Exists(other)&&!bar.Visible&&!command.Visible&&projs.Count==1,"independent cleanup "+report);
   File.WriteAllText(single,"one");File.WriteAllText(other,"two");bar.Visible=true;command.Visible=true;
   projs.extra.Add(live);
   report=make().Run(false,false,out ok,out title);
   Check(ok&&!File.Exists(single)&&!File.Exists(other)&&!bar.Visible&&!command.Visible&&projs.Count==1,"one click "+report);
   Check(standard.Visible&&standard.Controls.Item(1).Visible&&near.Visible&&File.ReadAllText(unrelated)=="user"&&File.ReadAllText(separate)=="elsewhere","scoped");
   Check(Directory.GetFiles(Path.Combine(ModelRoot,"Backups"),"*.bak",SearchOption.AllDirectories).Any(p=>File.ReadAllText(p)=="one"),"backup");
   var panel=a.CommandBars.list.Single(b=>b.Name=="RPKTools");var ids=Settings[a.signature];
   Check(panel.Visible&&panel.Controls.Count==13,"panel");
   panel.Visible=false;bar.Visible=true;
   File.Delete(kit.Template);
   report=make().Run(false,false,out ok,out title);
   Check(ok&&kit.Ready()&&!bar.Visible&&panel.Visible&&Settings[a.signature]==ids&&a.CommandBars.Count==4,"repair repeat "+report);
   report=make().Run(false,true,out ok,out title);
   Check(ok&&report.Contains("13/13"),"post check "+report);
   File.AppendAllText(kit.Template,"user edit");
   make().Run(false,false,out ok,out title);
   Check(ok&&kit.Ready(),"edited runtime repaired");
   File.WriteAllBytes(kit.Template,kit.Data[Kit.Page]);
   var ghost=a.CommandBars.Add("eCut 6",1,false);ghost.Visible=true;
   make().Run(true,false,out ok,out title);
   Check(ok&&!ghost.Visible&&panel.Visible&&Settings[a.signature]==ids,"ghost");
   var old=Path.Combine(dir,"ecut7.gms");File.WriteAllText(old,"seven");
   var foreign=ghost.Controls.AddCustomButton("","Other.Module.User",0,false);
   ghost.Visible=true;
   make().Run(true,false,out ok,out title);
   Check(!ok&&File.Exists(old)&&ghost.Visible&&foreign.Visible,"mixed bar protected");
   ghost.Controls.list.Remove(foreign);
   make().Run(true,false,out ok,out title);
   Check(ok&&!File.Exists(old)&&!ghost.Visible&&panel.Visible,"standalone removal");
   projs.extra.Add(new Addin{Parent=projs,Name="eCut",FullFileName=separate});
   panel.Visible=false;
   report=make().Run(false,false,out ok,out title);
   Check(!ok&&File.Exists(separate)&&panel.Visible&&title.Contains("Проверьте eCut"),"independent "+report);
   projs.extra.Clear();
   var link=Path.Combine(dir,"eCut.gms");
   File.CreateSymbolicLink(link,separate);
   make().Run(true,false,out ok,out title);
   Check(!ok&&File.Exists(link)&&File.Exists(separate),"symlink");
   File.Delete(link);
   CorelSupportedMigration.RemoveSelected(kit,a.lease,true);
   Check(Settings.Count==0,"cleanup");
   Console.WriteLine("ECUT v"+v+" PASS "+(num-before)+" assertions");
  }
  static void TestReinstall(Kit kit,int v){
   int start=num;
   var a=new App(v);
   string key=MigrationCore.Main,demo=MigrationCore.Demo;
   var pair=MigrationCore.PackagePair(kit.Data);
   var other=a.modules.Add(1);other.Name="Unrelated";other.CodeModule.text="Sub MyCommand()\nEnd Sub";
   var logs=new List<string>();
   bool ok;string title;
   Action<string> install=step=>{
    string result=new Ecut(kit,a.lease,logs.Add).Run(false,false,out ok,out title);
    Check(ok,step+" "+result+" "+String.Join(" | ",logs.Skip(Math.Max(0,logs.Count-4))));
    Check(a.modules.Count==4&&MigrationCore.Same(a.modules.Item(key).CodeModule.text,pair[key])&&
      MigrationCore.Same(a.modules.Item(demo).CodeModule.text,pair[demo]),step+" wrong pair");
    Check(a.CommandBars.list.Count(b=>b.Name=="RPKTools")==1&&a.CommandBars.list.Single(b=>b.Name=="RPKTools").Visible,step+" wrong panel");
    Check(a.modules.Item("Unrelated")==other&&other.CodeModule.text=="Sub MyCommand()\nEnd Sub",step+" other module changed");
   };
   a.modules.Add(1).Name=key;a.modules.Add(1).Name=demo;
   a.modules.Item(key).CodeModule.text="Option Explicit\n' RPKTools interrupted\nPublic Sub Nest()\nEnd Sub";
   a.modules.Item(demo).CodeModule.text=pair[demo].Replace("\r","");
   a.GMSManager.Projects.Execute();
   var dir=a.GMSManager.UserGMSPath;Directory.CreateDirectory(dir);
   string old=Path.Combine(dir,"eCut.gms");
   File.WriteAllText(old,"one");
   var proj=new Addin{Parent=a.GMSManager.Projects,FullFileName=old,Name="eCut"};
   a.GMSManager.Projects.extra.Add(proj);
   var ghost=a.CommandBars.Add("eCut",1,false);ghost.Visible=true;
   install("unrecognised pair with eCut");
   Check(!ghost.Visible&&!File.Exists(old)&&a.GMSManager.Projects.extra.Count==0,"eCut remained");
   Check(Directory.GetFiles(Path.Combine(ModelRoot,"Backups"),key+".bas.utf8",SearchOption.AllDirectories)
    .Any(f=>File.ReadAllText(f).Contains("RPKTools interrupted")),"before image");
   string map=Settings[a.signature],hooks=a.storage.text;
   int writes=a.modules.Item(key).CodeModule.writes;
   install("same version forced");
   Check(a.modules.Item(key).CodeModule.writes==writes&&Settings[a.signature]==map&&a.storage.text==hooks,"reuse verified module without duplicate hooks");
   var bar=a.CommandBars.list.Single(b=>b.Name=="RPKTools");
   a.modules.Remove(a.modules.Item(demo));a.modules.Item(key).CodeModule.text="";
   bar.Controls.Remove(4);bar.Visible=false;Settings.Remove(a.signature);
   Settings[a.slot]=Path.Combine(ModelRoot,"Package-079-0000000000",Kit.Page);
   a.GMSManager.Projects.Execute();
   install("blank main and missing demo with stale package and partial toolbar");
   Check(bar.Controls.Count==13&&Settings[a.slot]==kit.Template&&Settings[a.signature]!=map,"broken map not rebuilt");
   a.modules.Remove(a.modules.Item(key));a.modules.Item(demo).CodeModule.text="Sub Test()\nEnd Sub";
   Settings[a.signature]="broken";Settings.Remove(a.slot);a.GMSManager.Projects.Execute();
   install("missing main altered demo and invalid map");
   a.modules.Remove(a.modules.Item(key));a.modules.Remove(a.modules.Item(demo));
   bar.Controls.list.Clear();a.GMSManager.Projects.Execute();
   install("stale toolbar and missing modules");
   Check(bar.Controls.Count==13,"empty toolbar not recovered");
   var duplicate=bar.Controls.AddCustomButton("","GlobalMacros.PosterCut06.Nest",0,false);
   var custom=bar.Controls.AddCustomButton("","Custom.My.Custom",0,false);
   bar.Controls.Remove(2);
   Settings[a.signature]="";
   install("duplicate button and custom control");
   Check(!bar.Controls.list.Contains(duplicate)&&custom.Visible&&bar.Controls.Count==14,"extra controls");
   bar.Delete();Settings[a.signature]="broken";
   a.modules.Item(key).CodeModule.text="Option Explicit\n' old partial";
   a.modules.Remove(a.modules.Item(demo));a.GMSManager.Projects.Execute();
   FailIcons=true;
   new Ecut(kit,a.lease,logs.Add).Run(false,false,out ok,out title);
   FailIcons=false;
   Check(!ok&&a.modules.Item(key).CodeModule.text.Contains("old partial")&&a.modules.Item(demo)==null&&Settings[a.signature]=="broken","rollback partial");
   install("retry after interrupted publication");
   Check(a.storage.text==hooks,"duplicated hooks");
   CorelSupportedMigration.RemoveSelected(kit,a.lease,true);
   Check(a.modules.Count==2&&Settings.Count==0,"remove after repair");
   Console.WriteLine("REINSTALL v"+v+" PASS "+(num-start)+" assertions");
  }
  static void TestShortcuts(Kit kit,int v){
   int start=num;
   var a=new App(v);
   var old=a.CommandBars.Add("eCut 7",1,false);old.Visible=true;
   var standard=a.CommandBars.Item(1);
   standard.Visible=true;
   var stale=standard.Controls.AddCustomButton("","GlobalMacros.PosterCut06.Neon",0,false);
   var logs=new List<string>();
   Func<Ecut> run=()=>new Ecut(kit,a.lease,logs.Add);
   bool ok;string title;
   var report=run().Run(false,false,out ok,out title);
   Check(ok&&!old.Visible&&logs.Any(l=>l.Contains("13/13")&&l.Contains("0.8.14"))&&logs.Any(s=>s.Contains("файлов 0")&&s.Contains("кнопок 1")),"manager "+report);
   var panel=a.CommandBars.list.Single(b=>b.Name=="RPKTools");
   Check(!standard.Controls.list.Contains(stale)&&standard.Visible&&standard.Controls.Item(1).Visible&&panel.Visible&&panel.Controls.Count==13,"separate toolbar");
   Check(a.GMSManager.paints==0,"no macro execution");
   var map=Settings[a.signature];
   var tag=standard.Controls.AddCustomButton("","",0,false);tag.Tag="RPKTools/06/SignStudio";
   var foreign=standard.Controls.AddCustomButton("","Other.Tool.Neon",0,false);
   foreign.Caption="GlobalMacros.PosterCut06.Neon";foreign.ToolTipText="PosterCut06.Measure";
   var nested=standard.Controls.AddCustomButton("","",0,false);nested.Controls=new Buttons();
   var child=nested.Controls.AddCustomButton("","PosterCut06.Nest",0,false);
   var sibling=nested.Controls.AddCustomButton("","Other.Macro.Nest",0,false);
   var copy=a.CommandBars.Add("POSTER Cut 06",1,false);copy.Visible=true;
   copy.Controls.AddCustomButton("","GlobalMacros.PosterCut06.LedFill",0,false);
   var partial=panel.Controls.Item(3);
   panel.Controls.list.Remove(partial);standard.Controls.list.Add(partial);
   panel.Delete();
   report=run().Run(false,false,out ok,out title);
   Check(ok&&Settings[a.signature]!=map&&!copy.Visible&&!standard.Controls.list.Contains(tag)&&!nested.Controls.list.Contains(child)&&!standard.Controls.list.Contains(partial),"fragments "+report);
   Check(foreign.Visible&&sibling.Visible&&nested.Visible&&standard.Visible,"leave other commands intact");
   panel=a.CommandBars.list.Single(b=>b.Name=="RPKTools");map=Settings[a.signature];
   Check(panel.Controls.Count==13&&panel.Visible,"rebuild with partial registration");
   var shared=standard.Controls.AddCustomButton("","GlobalMacros.PosterCut06.Measure",0,false);
   shared.ID=panel.Controls.Item(2).ID;
   var alias=a.CommandBars.Add("RPKTools (2)",1,false);alias.Visible=true;
   alias.Controls.AddCustomButton("","GlobalMacros.PosterCut06.Nest",0,false);
   report=run().Run(false,false,out ok,out title);
   Check(ok&&Settings[a.signature]==map&&!standard.Controls.list.Contains(shared)&&!alias.Visible&&panel.Visible,"copied ID "+report);
   var other=a.CommandBars.Add("RPKTools",1,false);other.Visible=true;
   other.Controls.AddCustomButton("","PosterCut06.Neon",0,false);
   report=run().Run(false,false,out ok,out title);
   Check(ok&&!other.Visible&&panel.Visible&&Settings[a.signature]==map,"duplicate "+report);
   other.Delete();
   panel.Name="Workspace";panel.Local="RPKTools";Settings.Remove(a.signature);
   panel.Visible=false;
   report=run().Run(false,false,out ok,out title);
   Check(ok&&panel.Visible&&Settings[a.signature]==map&&a.CommandBars.list.Count(b=>b.NameLocal=="RPKTools")==1,"localized name "+report);
   a.GMSManager.refusePaint=true;
   report=run().Run(false,false,out ok,out title);
   Check(ok&&a.GMSManager.paints==0,"installer must not run VBA");
   a.GMSManager.refusePaint=false;
   report=run().Run(false,false,out ok,out title);
   Check(ok&&Settings[a.signature]==map&&panel.Controls.Count==13,"retry after disabled VBA");
   panel.Name="RPKTools";panel.Local=null;
   panel.Delete();Settings.Remove(a.signature);
   standard.Controls.list.Add(stale);stale.Visible=true;FailIcons=true;
   report=run().Run(false,false,out ok,out title);
   FailIcons=false;
   Check(!ok&&stale.Visible&&a.CommandBars.list.All(b=>b.Name!="RPKTools"),"no shortcut cleanup on failed creation");
   report=run().Run(false,false,out ok,out title);
   Check(ok&&!standard.Controls.list.Contains(stale)&&a.CommandBars.list.Count(b=>b.Name=="RPKTools")==1,"repeat with leftovers "+report);
   CorelSupportedMigration.RemoveSelected(kit,a.lease,true);
   Check(Settings.Count==0&&standard.Visible&&foreign.Visible,"clean uninstall");
   Console.WriteLine("SHORTCUTS v"+v+" PASS "+(num-start)+" assertions");
  }
  static void Main(){
   Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
   var kit=new Kit(ModelRoot);
   TestShortcuts(kit,20);TestShortcuts(kit,25);
   if(Environment.GetEnvironmentVariable("RPK_SHORTCUT_ONLY")=="1")return;
   TestReinstall(kit,20);TestReinstall(kit,25);
   if(Environment.GetEnvironmentVariable("RPK_REPAIR_ONLY")=="1")return;
   TestEcut(kit,20);TestEcut(kit,25);
   var suite=Enumerable.Range(20,8).Select(i=>new App(i)).ToList();
   foreach(var a in suite){
    int v=a.process.Major;
    var original=File.ReadAllBytes(a.path);
    a.Documents.Add("open.cdr");
    Rejected(()=>CorelSupportedMigration.Install(kit,a.lease),"документы");a.Documents.Clear();
    Check(File.ReadAllBytes(a.path).SequenceEqual(original),"changed open doc");
    FailIcons=true;
    Rejected(()=>CorelSupportedMigration.Install(kit,a.lease),"значок");
    FailIcons=false;
    Check(a.modules.Count==1&&a.CommandBars.Count==1&&!Settings.ContainsKey(a.slot)&&!Settings.ContainsKey(a.signature),"failed rollback");
    Check(original.SequenceEqual(File.ReadAllBytes(a.path)),"GMS rollback");
    CorelSupportedMigration.Install(kit,a.lease);
    var sig=Settings[a.signature];string events=a.storage.text;
    Check(Settings[a.slot]==kit.Template&&a.modules.Count==3&&a.CommandBars.Count==2,"not installed");
    var buttons=a.CommandBars.Item(2).Controls;
    Check(buttons.Count==13&&buttons.list.All(b=>File.Exists(b.icon))&&sig.Split('|').Length==13,"missing icons");
    Check(a.GMSManager.paints==0&&events.Split('\n').Length==2&&!events.Contains("PosterCut06.RPKPaintNow")&&!events.Contains("RPKRestore077"),"startup events");
    bool current;
    Check(CorelSupportedMigration.VerifyInstalled(kit,a.lease,out current).Contains("13/13")&&current,"verification");
    buttons.Item(2).icon=null;buttons.Item(2).Visible=false;a.CommandBars.Item(2).Visible=false;
    CorelSupportedMigration.VerifyInstalled(kit,a.lease,out current);Check(!current,"hidden");
    int backups=Directory.GetDirectories(Path.Combine(ModelRoot,"Backups")).Length;
    CorelSupportedMigration.Install(kit,a.lease);
    Check(Settings[a.signature]==sig&&a.storage.text==events&&a.GMSManager.paints==0&&a.CommandBars.Count==2,"duplicate");
    Check(Directory.GetDirectories(Path.Combine(ModelRoot,"Backups")).Length==backups,"redundant backup");
    Check(buttons.list.All(x=>x.Visible&&File.Exists(x.icon))&&a.CommandBars.Item(2).Visible,"visible");
    FailIcons=true;
    Rejected(()=>CorelSupportedMigration.Install(kit,a.lease),"значок");
    FailIcons=false;
    Check(a.modules.Count==3&&a.CommandBars.Count==2&&Settings[a.signature]==sig,"repeat failed icon");
    var tag=buttons.Item(1).Tag;buttons.Item(1).Tag="Foreign";
    Rejected(()=>CorelSupportedMigration.RemoveSelected(kit,a.lease,false),"привязка");
    Check(Settings[a.signature]==sig&&buttons.Count==13,"changed foreign callback");buttons.Item(1).Tag=tag;
    CorelSupportedMigration.RemoveSelected(kit,a.lease,false);
    Check(a.modules.Count==3&&a.CommandBars.Count==1&&!Settings.ContainsKey(a.signature)&&Settings[a.slot]==kit.Template,"hide");
    CorelSupportedMigration.RemoveSelected(kit,a.lease,false);
    CorelSupportedMigration.Install(kit,a.lease);
    Check(a.modules.Count==3&&a.CommandBars.Count==2&&Settings[a.signature]!=sig&&events==a.storage.text,"recreate");
    string restored=Settings[a.signature];
    foreach(var label in new[]{"7146","v9c","080rc1","080rc2","081rc","082rc","083rc","086rc","087rc"}){
     var before=MigrationCore.PackagePair(Kit.ReadBaseline(label));
     foreach(var item in before)a.modules.Item(item.Key).CodeModule.text=item.Value.Replace("\r","");
     if(label=="v9c")Settings.Remove(a.slot);
     else Settings[a.slot]=Path.Combine(kit.Base,"Package-079-"+(label=="7146"?"1966f804b2":label=="080rc1"?"e418150154":label=="087rc"?"b6792c34f1":label=="086rc"?"de491dbaf8":label=="083rc"?"d61fe23669":label=="082rc"?"08ba7e9e49":label=="081rc"?"239f77389c":"d31c7dea5f"),Kit.Page);
     a.GMSManager.Projects.Execute();
     var desc=CorelSupportedMigration.VerifyInstalled(kit,a.lease,out current);
     Check(!current&&(label!="081rc"||desc.Contains("0.8.1")),"previous version "+label);
     foreach(var button in buttons.list){button.icon="stale";button.Visible=false;}
     CorelSupportedMigration.Install(kit,a.lease);
     Check(buttons.list.All(x=>x.Visible&&x.icon.StartsWith(kit.Home)&&File.Exists(x.icon)),"old icons "+label);
     Check(CorelSupportedMigration.VerifyInstalled(kit,a.lease,out current).Contains("13/13")&&current,"upgrade verified "+label);
     Check(a.CommandBars.Count==2&&Settings[a.signature]==restored&&Settings[a.slot]==kit.Template&&a.storage.text==events,"upgrade "+label);
    }
    // No toolbar persisted on close, but both old macros and the registry survived.
    a.CommandBars.Item(2).Delete();
    CorelSupportedMigration.VerifyInstalled(kit,a.lease,out current);Check(!current,"orphaned registry");
    var legacy=MigrationCore.PackagePair(Kit.ReadBaseline("081rc"));
    foreach(var item in legacy)a.modules.Item(item.Key).CodeModule.text=item.Value.Replace("\r","");
    Settings[a.slot]=Path.Combine(kit.Base,"Package-079-239f77389c",Kit.Page);
    a.GMSManager.Projects.Execute();
    FailIcons=true;
    Rejected(()=>CorelSupportedMigration.Install(kit,a.lease),"значок");
    FailIcons=false;
    Check(Settings[a.signature]==restored&&a.CommandBars.Count==1&&Settings[a.slot].Contains("239f77389c"),"orphan recovery rollback");
    CorelSupportedMigration.Install(kit,a.lease);
    Check(Settings[a.signature]!=restored&&a.CommandBars.Count==2,"recover missing 081 toolbar");
    var oldPanel=a.CommandBars.Item(2).Controls;
    var partial=oldPanel.Item(1);oldPanel.list.Remove(partial);
    var other=oldPanel.AddCustomButton("","MyPrivate.User.Macro",0,false);
    Rejected(()=>CorelSupportedMigration.Install(kit,a.lease),"содержит другие");
    Check(oldPanel.Count==13&&oldPanel.list.Contains(other),"foreign button preserved");
    oldPanel.list.Remove(other);
    var neon=oldPanel.list.Single(b=>b.Parameter.EndsWith(".Neon"));oldPanel.list.Remove(neon);
    FailIcons=true;
    Rejected(()=>CorelSupportedMigration.Install(kit,a.lease),"значок");
    FailIcons=false;
    Check(oldPanel.Count==11&&a.CommandBars.Count==2,"partial toolbar rollback");
    CorelSupportedMigration.Install(kit,a.lease);
    Check(oldPanel.Count==13&&a.CommandBars.Count==2&&CorelSupportedMigration.VerifyInstalled(kit,a.lease,out current).Contains("13/13")&&current,"partial toolbar restored");
    oldPanel.list=Settings[a.signature].Split('|').Select(id=>oldPanel.list.Single(b=>b.ID==id)).ToList();
    partial=oldPanel.Item(1);
    partial.Visible=false;
    CorelSupportedMigration.VerifyInstalled(kit,a.lease,out current);Check(!current,"one hidden");
    partial.Visible=true;
    var sticker=new Button{Tag="RPKTools/06/PosterFinNest",Caption="Тираж стикеров",ToolTipText="RPKTools / Тираж стикеров",Parameter="GlobalMacros.PosterCut06.PosterFinNest"};
    oldPanel.list.Insert(12,sticker);
    string oldIds=String.Join("|",oldPanel.list.Select(b=>b.ID));
    Settings[a.signature]=oldIds;Settings.Remove(a.slot);
    foreach(var item in MigrationCore.PackagePair(Kit.ReadBaseline("qa-v7")))a.modules.Item(item.Key).CodeModule.text=item.Value.Replace("\r","");
    a.GMSManager.Projects.Execute();
    CorelSupportedMigration.Install(kit,a.lease);
    Check(Settings[a.signature]==oldIds&&Settings[a.slot]==kit.Template&&oldPanel.Count==14&&a.CommandBars.Count==2,"v7 panel lost");
    foreach(var b in oldPanel.list){b.Tag="";b.Parameter="";}
    CorelSupportedMigration.Install(kit,a.lease);
    Check(Settings[a.signature]==oldIds&&a.storage.text==events,"restart lost tags");
    Check(Settings.Count==(v-19)*2,"other versions changed");
    Console.WriteLine("v"+v+" OK simulated install, update, remove shortcut, reinstall, 7146/v9c/RC1/0.8.0/0.8.1/0.8.2/0.8.3/0.8.6/0.8.12/v7 upgrades, lost tags, interrupted icon setup");
   }
   foreach(var a in suite){
    var modified=a.modules.Item("PosterCut06").CodeModule;
    modified.text="Option Explicit\n' RPKTools damaged previous package";
    a.GMSManager.Projects.Execute();
    CorelSupportedMigration.RemoveSelected(kit,a.lease,true);
    Check(a.modules.Count==1&&a.CommandBars.Count==1&&Directory.GetFiles(Path.Combine(ModelRoot,"Backups"),"PosterCut06.bas.utf8",SearchOption.AllDirectories).Any(f=>File.ReadAllText(f).Contains("damaged previous package")),"missing backup of interrupted release");
    CorelSupportedMigration.Install(kit,a.lease);
    CorelSupportedMigration.RemoveSelected(kit,a.lease,true);
    Check(a.GMSManager.cancels==0,"no VBA on removal");
    Check(a.storage.text=="Option Explicit\n' Existing user procedures"&&a.modules.Count==1&&a.CommandBars.Count==1,"full");
    Check(a.CommandBars.Item(1).Controls.Item(1).Parameter=="Other.Foo.Bar","foreign command");
    Check(!Settings.ContainsKey(a.slot)&&!Settings.ContainsKey(a.signature),"foreign setting");
    CorelSupportedMigration.Install(kit,a.lease);
    var mine=a.CommandBars.Item(2);var foreign=a.CommandBars.Item(1).Controls;
    foreign.list.AddRange(mine.Controls.list);mine.Controls.list.Clear();mine.Delete();
    Check(foreign.Count==14,"combined");
    a.storage.text+="\nPrivate Sub MyCommand()\n    PosterCut06.Neon\nEnd Sub";
    Rejected(()=>CorelSupportedMigration.RemoveSelected(kit,a.lease,true),"дополнительные ссылки");
    Check(foreign.Count==14&&a.modules.Count==3,"external reference");
    a.CommandBars.Item(1).Visible=false;
    CorelSupportedMigration.Install(kit,a.lease);
    Check(a.CommandBars.Item(1).Visible&&foreign.Item(1).Visible,"restored host");
    a.storage.text=a.storage.text.Split(new string[]{"\nPrivate Sub MyCommand"},StringSplitOptions.None)[0];
    CorelSupportedMigration.RemoveSelected(kit,a.lease,true);
    Check(foreign.Count==1&&foreign.Item(1).Parameter=="Other.Foo.Bar","preserve mixed bar");
    Check(a.CommandBars.Count==1&&a.modules.Count==1&&kit.Ready(),"repeat cycle");
   }
   Check(Settings.Count==0,"residual references");
   Console.WriteLine("PASS "+num+" offline assertions. Windows, COM, VBA and physical redraw are not simulated faithfully.");
  }
 }
}
