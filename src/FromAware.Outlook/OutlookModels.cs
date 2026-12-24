using System;
using System.Collections.Generic;
namespace FromAware.Outlook
{

public sealed class OutlookStoreInfo { public object Store; public string SmtpAddress, StoreId, DisplayName, StoreKind; public OutlookStoreInfo(object store,string smtp,string id,string display,string kind){Store=store;SmtpAddress=smtp;StoreId=id;DisplayName=display;StoreKind=kind;} }
public sealed class OutlookMessage { public string Name,SenderSmtp,RepresentingSmtp,SendUsingSmtp,SendUsingStoreId,RecipientSmtp; public List<string> RecipientSmtps = new List<string>(); public DateTime SentUtc; public bool IsExchangeAmbiguous; public OutlookMessage(string n,string s,string r,string u,string us,string rec,DateTime t,bool amb){Name=n;SenderSmtp=s;RepresentingSmtp=r;SendUsingSmtp=u;SendUsingStoreId=us;RecipientSmtp=rec;SentUtc=t;IsExchangeAmbiguous=amb;if(rec!=null)RecipientSmtps.Add(rec);} public OutlookMessage(string n,string s,string r,string u,string us,string rec,DateTime t):this(n,s,r,u,us,rec,t,false){} }
public interface IRunningOutlookDataSource
{
    bool IsAvailable { get; }
    IReadOnlyList<OutlookStoreInfo> GetStores();
    IEnumerable<OutlookMessage> ReadInbox(OutlookStoreInfo store, int limit);
    IEnumerable<OutlookMessage> ReadSent(OutlookStoreInfo store, int limit);
    IEnumerable<OutlookMessage> ReadLegacySentSample(OutlookStoreInfo store, int limit);
    bool HasDefaultSent(OutlookStoreInfo store);
}
}
