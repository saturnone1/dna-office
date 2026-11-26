using System;
using System.IO;
using AgentOffice.Taskpane;
namespace AgentOffice.Tests {
 internal static class SettingsCompatibilityTests {
  public static void Run() {
   var dir=Path.Combine(Path.GetTempPath(), "DnA-save-"+Guid.NewGuid().ToString("N")); Directory.CreateDirectory(dir);
   var path=Path.Combine(dir,"settings.json");
   try {
    SettingsStorage.Update(path,d=>{d["language"]="ko";d["provider"]="preserve";});
    using(var scanner=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite)) {
     SettingsStorage.Update(path,d=>d["confirmChanges"]=false);
     Program.Equal("reader holding a non-delete-share handle does not block settings save",false,SettingsStorage.Read(path)["confirmChanges"]);
     Program.Equal("shared-reader save preserves other settings","preserve",SettingsStorage.Read(path)["provider"]);
     Program.True("compatibility save keeps recovery copy",File.Exists(path+".bak"));
     Program.Equal("recovery copy is original valid JSON","preserve",SettingsStorage.Read(path+".bak")["provider"]);
     SettingsStorage.Update(path,d=>d["provider"]="x");
     Program.Equal("shorter settings writes truncate old trailing bytes","x",SettingsStorage.Read(path)["provider"]);

    }
   } finally { foreach(var file in Directory.GetFiles(dir)) File.Delete(file); Directory.Delete(dir); }
  }
 }
}
