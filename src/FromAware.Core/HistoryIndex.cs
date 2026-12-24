using System;
using System.Collections.Generic;
using System.Linq;
using FromAware.Contracts;
namespace FromAware.Core
{
 public sealed class HistoryIndex
 {
  readonly Dictionary<string,HistoryCandidate> items=new Dictionary<string,HistoryCandidate>(StringComparer.Ordinal);
  const int MaxAliases=8;
  public void Add(string accountKey,string name,string smtp,HistorySource source,DateTime newestUtc)
  {
   string normalized;if(!AccountIdentity.TryNormalizeSmtp(smtp,out normalized))return;
   string clean=TextSafety.CleanName(name,256), key=accountKey+"\0"+normalized;HistoryCandidate item;
   if(!items.TryGetValue(key,out item)){item=new HistoryCandidate{AccountKey=accountKey,Smtp=normalized,Source=source,NewestUtc=newestUtc.ToUniversalTime()};items.Add(key,item);}
   DateTime utc=newestUtc.ToUniversalTime();
   if(source==HistorySource.Sent && item.Source!=HistorySource.Sent){
       item.Source=source; item.NewestUtc=utc; item.Name=null;
   }else if(source==item.Source && utc>item.NewestUtc)item.NewestUtc=utc;
   if(clean.Length==0||string.Equals(clean,normalized,StringComparison.OrdinalIgnoreCase))return;
   if(string.IsNullOrEmpty(item.Name))item.Name=clean;
   if(!item.Aliases.Contains(clean,StringComparer.OrdinalIgnoreCase))item.Aliases.Add(clean);
   item.Aliases=item.Aliases.Take(MaxAliases).ToList();
  }
  public ICollection<HistoryCandidate> Items {get{return items.Values;}}
 }
 public sealed class ScanOptions
 {public int InboxLimit=5000;public int SentLimit=1000;public int LegacySampleLimit=25;public int MaxNameLength=256;public static readonly ScanOptions Default=new ScanOptions();}
}
