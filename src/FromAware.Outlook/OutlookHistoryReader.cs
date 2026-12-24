using System;
using System.Collections.Generic;
using System.Linq;
using FromAware.Contracts;
using FromAware.Core;

namespace FromAware.Outlook
{
    public sealed class OutlookHistoryReader : IAccountHistoryReader
    {
        readonly IRunningOutlookDataSource source;
        readonly Dictionary<string,OutlookStoreInfo> stores = new Dictionary<string,OutlookStoreInfo>(StringComparer.Ordinal);
        readonly ScanOptions options;
        readonly HashSet<string> owners = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public OutlookHistoryReader(IRunningOutlookDataSource s):this(s,null,null) {}
        public OutlookHistoryReader(IRunningOutlookDataSource s, IEnumerable<OutlookStoreInfo> all, ScanOptions o)
        {
            source=s; options=o??ScanOptions.Default;
            var raw=(all??s.GetStores()).ToList();
            var accounts=OutlookAccountCatalog.Describe(raw);
            for(int i=0;i<accounts.Count;i++)
            {
                var a=accounts[i]; if(!String.IsNullOrEmpty(a.Smtp))owners.Add(a.Smtp);
                if(a.InboxSupported || a.SentSupported)stores.Add(a.Key,raw[i]);
            }
        }

        public AccountRefreshResult Refresh(AccountDescriptor account,ISet<string> ownSmtpAddresses)
        {
            var result=new AccountRefreshResult{Account=account};
            OutlookStoreInfo store; string smtp,key;
            if(account==null || !AccountIdentity.TryCreate(account.Smtp,account.StoreId,out smtp,out key)
                || account.Key!=key || !stores.TryGetValue(key,out store) || !(account.SentSupported || account.InboxSupported))
            { result.Error="Missing or ambiguous mailbox identity"; return result; }
            var own=new HashSet<string>(owners,StringComparer.OrdinalIgnoreCase);
            if(ownSmtpAddresses!=null)own.UnionWith(ownSmtpAddresses);
            var index=new HistoryIndex();
            bool sentOk=false,inboxOk=false;
            try
            {
                if (account.SentSupported)
                {
                    bool primary=source.HasDefaultSent(store);
                    var sent=primary ? source.ReadSent(store,options.SentLimit) : source.ReadLegacySentSample(store,options.SentLimit);
                    foreach(var msg in sent)
                    {
                        if(!ExactSender(msg,account))continue;
                        IEnumerable<string> recipients=msg.RecipientSmtps;
                        if(msg.RecipientSmtps==null || msg.RecipientSmtps.Count==0)recipients=new[]{msg.RecipientSmtp};
                        foreach(string raw in recipients)
                        {
                            string address;
                            if(AccountIdentity.TryNormalizeSmtp(raw,out address) && !own.Contains(address))
                                index.Add(key,msg.Name,address,HistorySource.Sent,msg.SentUtc);
                        }
                    }
                    sentOk=true;
                }
            }
            catch { sentOk=false; }
            try
            {
                if(account.InboxSupported)
                {
                    foreach(var msg in source.ReadInbox(store,options.InboxLimit))
                    {
                        string address;
                        if(AccountIdentity.TryNormalizeSmtp(msg.SenderSmtp,out address) && !own.Contains(address))
                            index.Add(key,msg.Name,address,HistorySource.InboxOnly,msg.SentUtc);
                    }
                    inboxOk=true;
                }
            }
            catch { inboxOk=false; }
            account.SentSupported=sentOk; account.InboxSupported=inboxOk;
            if(!sentOk && !inboxOk){ result.Error="Mail folders unavailable"; return result; }
            foreach(var c in index.Items.OrderByDescending(x=>x.Source==HistorySource.Sent).ThenByDescending(x=>x.NewestUtc).ThenBy(x=>x.Smtp,StringComparer.Ordinal).Take(2000))
            {
                if(String.IsNullOrWhiteSpace(c.Name))c.Name=c.Smtp;
                result.Candidates.Add(c);
                if(c.Source==HistorySource.Sent)result.SentCount++;else result.InboxOnlyCount++;
            }
            return result;
        }
        internal static bool ExactSender(OutlookMessage m,AccountDescriptor a)
        {
            if(m==null || m.IsExchangeAmbiguous || (!String.IsNullOrWhiteSpace(m.SendUsingStoreId) &&
                !String.Equals(m.SendUsingStoreId.Trim(),a.StoreId,StringComparison.Ordinal)))return false;
            bool verified=false;
            foreach(string raw in new[]{m.SenderSmtp,m.RepresentingSmtp,m.SendUsingSmtp})
            {
                if(String.IsNullOrWhiteSpace(raw))continue;
                string value;
                if(!AccountIdentity.TryNormalizeSmtp(raw,out value) || value!=a.Smtp)return false;
                verified=true;
            }
            return verified;
        }
    }
}
