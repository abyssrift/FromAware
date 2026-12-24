using System;
using System.Collections.Generic;
using System.Linq;
using FromAware.Contracts;
using FromAware.Core;
using FromAware.Outlook;
public sealed class MultiCheck : IRunningOutlookDataSource {
    public List<OutlookStoreInfo> Stores = new List<OutlookStoreInfo>();
    public bool IsAvailable {get{return true;}}
    public IReadOnlyList<OutlookStoreInfo> GetStores() {return Stores;}
    public bool HasDefaultSent(OutlookStoreInfo s) {return true;}
    public IEnumerable<OutlookMessage> ReadLegacySentSample(OutlookStoreInfo s,int limit){throw new InvalidOperationException("Wrong fallback");}
    static DateTime epoch=new DateTime(2026,1,1,0,0,0,DateTimeKind.Utc);
    public IEnumerable<OutlookMessage> ReadInbox(OutlookStoreInfo x, int limit) {
        string id=x.StoreId;
        foreach(var from in new[]{"received"+id+"@example.invalid", "both@example.invalid", Stores[0].SmtpAddress, "evil;double@bad.invalid", "bad\u202ealias@example.invalid", "two\nlines@example.invalid"}) {
            yield return new OutlookMessage("Inbox "+id,from,null,null,null,from,epoch.AddDays(5));
        }
    }
    public IEnumerable<OutlookMessage> ReadSent(OutlookStoreInfo x,int limit) {
        string s=x.SmtpAddress,id=x.StoreId;
        yield return new OutlookMessage(null,s,null,null,null,"sent"+id+"@example.invalid",epoch);
        yield return new OutlookMessage("Sent "+id,s,null,null,null,"both@example.invalid",epoch.AddDays(2));
        yield return new OutlookMessage("Old "+id,s,null,null,null,"BOTH@example.invalid",epoch);
        yield return new OutlookMessage("Self",s,null,null,null,Stores[0].SmtpAddress,epoch);
        yield return new OutlookMessage("Cross","wrong@example.invalid",null,null,null,"wrong@example.invalid",epoch);
        yield return new OutlookMessage("Unsafe",s,null,null,null,"evil;other@bad.invalid",epoch);
    }
    static void Require(bool check,string message){if(!check)throw new Exception(message);}
    static void Run(int count) {
        var input=new MultiCheck();
        for(int i=0;i<count;i++)input.Stores.Add(new OutlookStoreInfo(new object(),"me"+i+"@example.invalid","id"+i,"My account","IMAP"));
        var catalog = new OutlookAccountCatalog(input).Discover(); Require(catalog.Count==count,"Count");
        var own=new HashSet<string>(catalog.Select(x=>x.Smtp),StringComparer.OrdinalIgnoreCase);
        var reader = new OutlookHistoryReader(input, input.Stores,null);
        foreach(var a in catalog) {
            var r=reader.Refresh(a,own);
            Require(String.IsNullOrEmpty(r.Error),"Read failure "+r.Error);
            Require(r.SentCount==2&&r.InboxOnlyCount==1&&r.Candidates.Count==3,"counts "+r.SentCount+" "+r.InboxOnlyCount+" "+String.Join(",",r.Candidates.Select(c=>c.Smtp)));
            Require(r.Candidates.All(c=>c.AccountKey==a.Key),"cross-key");
            var expected = new[]{"sent"+a.StoreId+"@example.invalid","received"+a.StoreId+"@example.invalid","both@example.invalid"};
            Require(new HashSet<string>(r.Candidates.Select(c=>c.Smtp)).SetEquals(expected),"cross-address");
            var both=r.Candidates.Single(c=>c.Smtp==expected[2]);
            Require(both.Name=="Sent "+a.StoreId && both.Aliases.Contains("Old "+a.StoreId),"wrong label or alias");
        }
        Console.WriteLine("PASS: "+count+" mailboxes. No missing, extra, unsafe, borrowed or self addresses.");
    }
    public static void Main(){
        foreach(int count in new[]{0,1,3,4,40,128})Run(count);
        var src=new MultiCheck();
        src.Stores.Add(new OutlookStoreInfo(new object(),"same@example.invalid","A","One","IMAP"));
        src.Stores.Add(new OutlookStoreInfo(new object(),"same@example.invalid","B","Two","IMAP"));
        src.Stores.Add(new OutlookStoreInfo(new object(),"other@example.invalid","B","Three","IMAP"));
        var catalog=new OutlookAccountCatalog(src).Discover();
        Require(!catalog.Any(x=>x.InboxSupported||x.SentSupported),"Ambiguous SMTP or store advertised as usable");
        Console.WriteLine("PASS: ambiguous stores and sender identities blocked.");
    }
}
