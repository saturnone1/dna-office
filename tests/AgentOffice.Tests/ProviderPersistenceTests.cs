using System;
using System.IO;
using System.Collections.Generic;
using AgentOffice.Agent;
namespace AgentOffice.Tests {
 internal static class ProviderPersistenceTests {
  public static void Run() {
   var dir=Path.Combine(Path.GetTempPath(),"DnA-provider-"+Guid.NewGuid().ToString("N")); Directory.CreateDirectory(dir);
   AgentOffice.Taskpane.HostSettings.TestPath=Path.Combine(dir,"settings.json");
   var path=AgentOffice.Taskpane.HostSettings.TestPath;
   try {
    AgentOffice.Taskpane.SettingsStorage.Update(path,d=>{ d["language"]="ko";d["confirmChanges"]=false;d["editEngines"]="obsolete-invalid-mode"; });
    using(var scanner=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite)) {
     ProviderSettings.Save("dummy-local-test-key","https://example.invalid/v1","local-test-model",null,null,null);
     var api=ProviderSettings.ToApiJson();
     Program.Equal("provider save succeeds while scanner holds file","local-test-model",api["model"]);
     Program.Equal("provider secret decrypts after save","dummy-local-test-key",api["apiKey"]);
     Program.True("saved API key is encrypted",!File.ReadAllText(path).Contains("dummy-local-test-key"));
     Program.Equal("provider save preserves Korean","ko",AgentOffice.Taskpane.SettingsStorage.Read(path)["language"]);
     Program.Equal("provider save preserves approval",false,AgentOffice.Taskpane.SettingsStorage.Read(path)["confirmChanges"]);
     Program.True("obsolete editing route cannot block or survive a settings save",!AgentOffice.Taskpane.SettingsStorage.Read(path).ContainsKey("editEngines"));
    }
    using (ProviderSettings.BeginRequest()) {
     ProviderSettings.Save("updated-dummy-key", "https://updated.invalid/v1", "updated-model", null, null, null);
     Program.Equal("in-flight request retains its provider URL","https://example.invalid/v1",ProviderSettings.BaseUrl);
     Program.Equal("in-flight request retains its matching key","dummy-local-test-key",ProviderSettings.ApiKey);
     Program.Equal("in-flight request retains its matching model","local-test-model",ProviderSettings.Model);
    }
    Program.Equal("a new request uses the saved provider URL","https://updated.invalid/v1",ProviderSettings.BaseUrl);
    Program.Equal("a new request uses the saved provider key","updated-dummy-key",ProviderSettings.ApiKey);
    var before=File.ReadAllBytes(path);
    File.SetAttributes(path,FileAttributes.ReadOnly);
    try { ProviderSettings.Save(null,null,"must-not-save",null,null,null);Program.True("read-only settings are not overwritten",false); }
    catch(UnauthorizedAccessException) { Program.True("read-only settings are not overwritten",true); }
    finally { File.SetAttributes(path,FileAttributes.Normal); }
    Program.True("save denial preserves previous data",Convert.ToBase64String(before)==Convert.ToBase64String(File.ReadAllBytes(path)));
   } finally { foreach(var file in Directory.GetFiles(dir)) File.Delete(file); Directory.Delete(dir); }
  }
 }
}
// Host-only dependencies are replaced; ProviderSettings and SettingsStorage are production sources.
namespace AgentOffice.Taskpane {
 internal static class HostSettings {
  internal static string TestPath;
  public static string ExportDirectory { get { return null; } }
  internal static Dictionary<string,object> LoadFresh() { return SettingsStorage.Read(TestPath); }
  internal static void SaveMutate(Action<Dictionary<string,object>> mutate, bool recoverInvalid = false) { SettingsStorage.Update(TestPath,mutate,recoverInvalid); }
 }
}
namespace AgentOffice.Agent { internal static class ImageGeneration { internal static string ResolveProvider() { return "openai"; } } }
namespace AgentOffice.Bridge { internal static class Log { public static void Error(string message,Exception e) {} } }
