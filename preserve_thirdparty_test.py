"""Classic beta: exercise exact installation flow in the preexisting isolated model."""
from pathlib import Path
from tempfile import TemporaryDirectory
import subprocess,sys
scenario=r'''
  static void Main(){
   Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
   var kit=new Kit(ModelRoot);
   foreach(int v in new[]{20,25}){
    var a=new App(v);
    var dir=a.GMSManager.UserGMSPath;
    var machine=a.GMSManager.GMSPath;
    Directory.CreateDirectory(dir);Directory.CreateDirectory(machine);
    string single=Path.Combine(dir,"eCut.gms"),other=Path.Combine(machine,"ECUT6.GMS"),unrelated=Path.Combine(dir,"eCut_Custom.gms");
    File.WriteAllText(single,"one");File.WriteAllText(other,"two");File.WriteAllText(unrelated,"foreign");
    var projs=a.GMSManager.Projects;
    var live=new Addin{Parent=projs,FullFileName=single,Name="eCut"};
    projs.extra.Add(live);
    var bar=a.CommandBars.Add("eCut 7",1,false);bar.Visible=true;
    var pluginButton=bar.Controls.AddCustomButton("","eCut.Run.Command",0,false);
    var standard=a.CommandBars.Item(1);standard.Visible=true;
    var builtin=standard.Controls.Item(1);
    var command=standard.Controls.AddCustomButton("","eCut6.Module.Start",0,false);
    var near=a.CommandBars.Add("eCut My Tools",1,false);near.Visible=true;
    var log=new List<string>();
    Action<string> preserve=phase=>{
      Check(File.Exists(single)&&File.ReadAllText(single)=="one",phase+" user GMS");
      Check(File.Exists(other)&&File.ReadAllText(other)=="two",phase+" machine GMS");
      Check(File.Exists(unrelated)&&File.ReadAllText(unrelated)=="foreign",phase+" foreign GMS");
      Check(projs.extra.Contains(live)&&projs.Count==2,phase+" loaded project");
      Check(a.CommandBars.list.Contains(bar)&&bar.Visible&&pluginButton.Visible&&bar.Controls.list.Contains(pluginButton),phase+" eCut toolbar");
      Check(standard.Controls.list.Contains(command)&&command.Visible&&standard.Controls.list.Contains(builtin)&&builtin.Visible,phase+" Standard foreign controls");
      Check(a.CommandBars.list.Contains(near)&&near.Visible,phase+" other toolbar");
    };
    Func<bool,bool,bool> run=(only,check)=>{
      bool ok;string title;
      string details=new Ecut(kit,a.lease,log.Add).Run(only,check,out ok,out title,true,false);
      Console.WriteLine(v+" "+only+" "+check+" "+ok+" "+title);
      if(!ok)Console.WriteLine(details);
      return ok;
    };
    Check(!run(false,true),"before install verification");preserve("read only");
    a.Documents.Add("keep.cdr");
    Check(!run(false,false)&&a.Documents.Count==1,"open document protected");preserve("open document refusal");
    a.Documents.Clear();
    Check(!run(true,false),"legacy removal action rejected");preserve("legacy action refusal");
    FailIcons=true;Check(!run(false,false),"injected icon fault");FailIcons=false;preserve("failed installation");
    Check(run(false,false),"first install");preserve("install");
    Check(standard.Controls.Count==15&&standard.Controls.Item(15).Parameter.EndsWith(".RPKCodes"),"13 new toolbar buttons, QR last");
    string ids=Settings[a.signature];
    Check(run(false,false),"repeat install");preserve("repeat");
    Check(standard.Controls.Count==15&&Settings[a.signature]==ids,"idempotent");
    Check(run(false,true),"verification while eCut present");preserve("verify");
    CorelSupportedMigration.RemoveSelected(kit,a.lease,true);
    preserve("remove RPKTools");Check(standard.Controls.Count==2,"only RPKTools removed");
    Console.WriteLine("PASS v"+v+" preserve third-party files, loaded project, 3 foreign controls/bars, and 13 RPKTools commands");
   }
   Console.WriteLine("PRESERVE_THIRDPARTY PASS "+num);
  }
 }
}
'''
with TemporaryDirectory() as td:
 p=Path(td)
 (p/'Fixture.cs').write_text(Path('Sim.cs').read_text().split('  static void Main(){')[0]+scenario)
 (p/'driver.py').write_text(Path('lifecycle.py').read_text().replace("Path('Sim.cs').resolve()",repr(str(p/'Fixture.cs'))))
 subprocess.run([sys.executable,str(p/'driver.py')],check=True)
