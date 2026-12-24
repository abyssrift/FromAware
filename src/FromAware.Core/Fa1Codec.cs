using System;using System.Collections.Generic;using System.Globalization;using System.Linq;using System.Text;using FromAware.Contracts;
namespace FromAware.Core
{
 public static class Fa1Codec
 {
  public const int MaxLineBytes=64*1024;static string B(string s){return Convert.ToBase64String(Encoding.UTF8.GetBytes(s??""));}static string U(string s){return Encoding.UTF8.GetString(Convert.FromBase64String(s));}
  public static IEnumerable<string> Encode(AccountDescriptor a,IEnumerable<HistoryCandidate> cs){foreach(HistoryCandidate c in cs){if(c==null||c.AccountKey!=a.Key)continue;string[] f={"FA1",B(a.Key),B(a.Smtp),B(c.Name??c.Smtp),B(c.Smtp),c.Source==HistorySource.Sent?"S":"I",c.NewestUtc.ToUniversalTime().Ticks.ToString(CultureInfo.InvariantCulture),B(string.Join("\x1f",(c.Aliases??new List<string>()).Take(8)))};string line=String.Join("\t",f);if(Encoding.UTF8.GetByteCount(line)<=MaxLineBytes)yield return line;}yield return "EOS\t"+B(a.Key);}
  public static bool TryDecodeLine(string line,out string[] fields){fields=null;if(String.IsNullOrEmpty(line)||Encoding.UTF8.GetByteCount(line)>MaxLineBytes)return false;try{string[] f=line.Split(new[]{'\t'});if(f.Length==2&&f[0]=="EOS"){fields=new[]{"EOS",U(f[1])};return fields[1].Length>0;}if(f.Length!=8||f[0]!="FA1")return false;for(int i=1;i<5;i++)U(f[i]);long ticks;if((f[5]!="S"&&f[5]!="I")||!long.TryParse(f[6],NumberStyles.Integer,CultureInfo.InvariantCulture,out ticks))return false;U(f[7]);fields=new[]{"FA1",U(f[1]),U(f[2]),U(f[3]),U(f[4]),f[5],f[6],U(f[7])};return fields[1].Length>0&&fields[2].Length>0;}catch{return false;}}
 }
}
