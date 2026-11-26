using System;using System.IO;using System.Linq;using System.Reflection;using System.Collections.Generic;using System.Diagnostics;using System.Runtime.CompilerServices;using System.Web.Script.Serialization;using System.Security.Cryptography;
public static class StructuredDiscoveryMainC9 {
 public static int Main(string[] a){string d=a[0];AppDomain.CurrentDomain.AssemblyResolve+=(s,e)=>{string p=Path.Combine(Path.GetDirectoryName(Path.GetFullPath(a[2])),new AssemblyName(e.Name).Name+".dll");if(File.Exists(p))return Assembly.LoadFrom(p);p=Path.Combine(d,new AssemblyName(e.Name).Name+".dll");return File.Exists(p)?Assembly.LoadFrom(p):null;};return StructuredDiscoveryRunC9.Run(a);}
}
public static class StructuredDiscoveryRunC9 {
 sealed class Handler:Microsoft.VisualStudio.TestPlatform.ObjectModel.Client.ITestDiscoveryEventsHandler2 {
  public readonly List<Microsoft.VisualStudio.TestPlatform.ObjectModel.TestCase> Cases=new List<Microsoft.VisualStudio.TestPlatform.ObjectModel.TestCase>();public readonly List<object> Messages=new List<object>();public bool Completed,Aborted;public long Total;
  public void HandleDiscoveredTests(IEnumerable<Microsoft.VisualStudio.TestPlatform.ObjectModel.TestCase> cases){if(cases!=null)Cases.AddRange(cases);}
  public void HandleDiscoveryComplete(Microsoft.VisualStudio.TestPlatform.ObjectModel.Client.DiscoveryCompleteEventArgs args,IEnumerable<Microsoft.VisualStudio.TestPlatform.ObjectModel.TestCase> last){HandleDiscoveredTests(last);Completed=true;Aborted=args.IsAborted;Total=args.TotalCount;}
  public void HandleLogMessage(Microsoft.VisualStudio.TestPlatform.ObjectModel.Logging.TestMessageLevel level,string message){Messages.Add(new{level=level.ToString(),message=message});}
  public void HandleRawMessage(string raw){}
 }
 [MethodImpl(MethodImplOptions.NoInlining)]public static int Run(string[] a){
  string console=a[1],assembly=Path.GetFullPath(a[2]),settings=File.ReadAllText(a[3]),outPath=a[4],nonce=a[5];if(File.Exists(outPath))throw new InvalidOperationException("Fresh discovery path already exists");
  var start=DateTimeOffset.UtcNow;var h=new Handler();var wrapper=new Microsoft.TestPlatform.VsTestConsole.TranslationLayer.VsTestConsoleWrapper(console);string error=null;
  try{wrapper.StartSession();if(a.Length>6&&a[6].Length>0)wrapper.InitializeExtensions(Directory.GetFiles(a[6],"*TestAdapter.dll"));wrapper.DiscoverTests(new[]{assembly},settings,new Microsoft.VisualStudio.TestPlatform.ObjectModel.Client.TestPlatformOptions(),h);}
  catch(Exception e){error=e.ToString();}
  finally{wrapper.EndSession();}
  var providerRows=new List<object>();var expanded=new List<Dictionary<string,object>>();var serializer=new JavaScriptSerializer{MaxJsonLength=int.MaxValue};
  var recipes=a.Length>7?serializer.Deserialize<Dictionary<string,object>[]>(File.ReadAllText(a[7])):new Dictionary<string,object>[0];
  foreach(var c in h.Cases){var matches=recipes.Where(r=>(string)r["fqn"]==c.FullyQualifiedName).ToArray();if(matches.Length==0){expanded.Add(new Dictionary<string,object>{{"fqn",c.FullyQualifiedName},{"display_name",c.DisplayName},{"id",c.Id.ToString()},{"source",c.Source},{"executor_uri",c.ExecutorUri.ToString()}});continue;}if(matches.Length!=1)throw new InvalidOperationException("Ambiguous provider recipe");var recipe=matches[0];
   if(c.Id.ToString()!=(string)recipe["base_id"])throw new InvalidOperationException("Unexpected actual base discovery ID");
   var tf=Assembly.LoadFrom(Path.Combine(Path.GetDirectoryName(assembly),"Microsoft.VisualStudio.TestPlatform.TestFramework.dll"));var product=Assembly.LoadFrom(assembly);string fqn=c.FullyQualifiedName;int dot=fqn.LastIndexOf('.');var type=product.GetType(fqn.Substring(0,dot),true);var method=type.GetMethod(fqn.Substring(dot+1),BindingFlags.Public|BindingFlags.Instance);if(method==null)throw new InvalidOperationException("Missing exact data method");
   var attrs=method.GetCustomAttributes(false).Where(x=>x.GetType().FullName=="Microsoft.VisualStudio.TestTools.UnitTesting.DynamicDataAttribute").ToArray();if(attrs.Length!=1||attrs[0].GetType().Assembly!=tf)throw new InvalidOperationException("Wrong actual DynamicData attribute/framework");var attr=attrs[0];var dataSource=tf.GetType("Microsoft.VisualStudio.TestTools.UnitTesting.ITestDataSource",true);var get=dataSource.GetMethod("GetData");var display=dataSource.GetMethod("GetDisplayName");var values=(System.Collections.IEnumerable)get.Invoke(attr,new object[]{method});int index=0;
   foreach(object entry in values){var args=(object[])entry;string name=(string)display.Invoke(attr,new object[]{method,args});var typed=args.Select(x=>new{type=x==null?null:x.GetType().FullName,value=x}).ToArray();expanded.Add(new Dictionary<string,object>{{"fqn",fqn},{"display_name",name},{"id",c.Id.ToString()},{"source",c.Source},{"executor_uri",c.ExecutorUri.ToString()}});providerRows.Add(new{fqn=fqn,provider=(string)recipe["provider"],index=index++,base_id=c.Id.ToString(),display_name=name,arguments=typed,attribute_type=attr.GetType().FullName,framework_location=tf.Location,framework_mvid=tf.ManifestModule.ModuleVersionId.ToString(),method_metadata_token=method.MetadataToken});}
   if(index!=Convert.ToInt32(recipe["expected_rows"]))throw new InvalidOperationException("Wrong provider expansion row population");
  }
  foreach(var r in recipes)if(!h.Cases.Any(c=>c.FullyQualifiedName==(string)r["fqn"]))throw new InvalidOperationException("Missing provider rollup");
  var rows=expanded.ToArray();
  var record=new{schema="C9_FRESH_STRUCTURED_MANAGED_DISCOVERY_V1",run_nonce=nonce,pid=Process.GetCurrentProcess().Id,start_utc=start.ToString("O"),end_utc=DateTimeOffset.UtcNow.ToString("O"),completed=h.Completed,aborted=h.Aborted,total=(long)rows.Length,raw_sdk_total=h.Total,raw_sdk_case_count=h.Cases.Count,provider_rows=providerRows,cases=rows,messages=h.Messages,error=error,assembly=assembly,console=Path.GetFullPath(console),console_sha256=BitConverter.ToString(SHA256.Create().ComputeHash(File.ReadAllBytes(console))).Replace("-","").ToLowerInvariant()};
  using(var f=new StreamWriter(new FileStream(outPath,FileMode.CreateNew)))f.Write(new JavaScriptSerializer{MaxJsonLength=int.MaxValue}.Serialize(record));return error==null&&h.Completed&&!h.Aborted?0:1;
 }
}
