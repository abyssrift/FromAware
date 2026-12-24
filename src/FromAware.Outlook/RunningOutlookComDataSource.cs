using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using FromAware.Core;

namespace FromAware.Outlook
{
    /// <summary>All calls are confined to the scan's STA. No Outlook instance is started.</summary>
    public sealed class RunningOutlookComDataSource : IRunningOutlookDataSource, IDisposable
    {
        const string Tag="http://schemas.microsoft.com/mapi/proptag/";
        readonly object app;
        List<OutlookStoreInfo> stores;
        public RunningOutlookComDataSource()
        {
            try { app=Marshal.GetActiveObject("Outlook.Application"); } catch { }
        }
        public bool IsAvailable {get{return app!=null;}}
        public IReadOnlyList<OutlookStoreInfo> GetStores()
        {
            if(stores!=null)return stores;
            var result=new List<OutlookStoreInfo>();
            object session=null,accounts=null;
            try
            {
                session=Get(app,"Session"); accounts=Get(session,"Accounts");
                int count=Convert.ToInt32(Get(accounts,"Count"));
                for(int i=1;i<=count;i++)
                {
                    object account=null,store=null;
                    try
                    {
                        account=Call(accounts,"Item",i);
                        store=TryGet(account,"DeliveryStore");
                        string type=Convert.ToString(TryGet(account,"AccountType"));
                        result.Add(new OutlookStoreInfo(store,Text(account,"SmtpAddress"),Text(store,"StoreID"),
                            Text(account,"DisplayName"),type=="1"?"IMAP":type=="0"?"Exchange":type));
                    }
                    finally { Release(account); }
                }
                return stores=result;
            }
            catch {foreach(var row in result)Release(row.Store);throw;}
            finally { Release(accounts); Release(session); }
        }
        public void Dispose()
        {
            if(stores!=null)foreach(var row in stores)Release(row.Store);
            stores=null; Release(app);
        }
        static object Default(OutlookStoreInfo store,int kind)
        {
            object folder=null;
            try
            {
                folder=Call(store.Store,"GetDefaultFolder",kind);
                if(folder!=null && String.Equals(Text(folder,"StoreID"),store.StoreId,StringComparison.OrdinalIgnoreCase))return folder;
            }
            catch { }
            Release(folder); return null;
        }
        public bool HasDefaultSent(OutlookStoreInfo store)
        {
            object folder=Default(store,5);
            Release(folder); return folder!=null;
        }
        public IEnumerable<OutlookMessage> ReadSent(OutlookStoreInfo store,int limit)
        {
            return SentRows(Default(store,5),limit,null);
        }
        public IEnumerable<OutlookMessage> ReadLegacySentSample(OutlookStoreInfo store,int limit)
        {
            if(store.StoreKind!="IMAP")throw new InvalidOperationException();
            object folder=null,inbox=null,children=null;
            try
            {
                inbox=Default(store,6); children=Get(inbox,"Folders"); folder=Call(children,"Item","Sent");
                if(folder==null || !String.Equals(Text(folder,"StoreID"),store.StoreId,StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException();
            }
            catch {Release(folder);throw;}
            finally {Release(children);Release(inbox);}
            return SentRows(folder,limit,store.SmtpAddress);
        }
        static string Property(object item,string tag)
        {
            object accessor=null;
            try { accessor=Get(item,"PropertyAccessor"); return Convert.ToString(Call(accessor,"GetProperty",Tag+tag)); }
            catch {return "";}
            finally {Release(accessor);}
        }
        static string Sender(object item)
        {
            string value;
            if(AccountIdentity.TryNormalizeSmtp(Text(item,"SenderEmailAddress"),out value))return value;
            return AccountIdentity.TryNormalizeSmtp(Property(item,"0x5D01001F"),out value)?value:"";
        }
        static IEnumerable<OutlookMessage> SentRows(object folder,int limit,string requiredSender)
        {
            if(folder==null)throw new InvalidOperationException();
            object items=null;
            try
            {
                items=Get(folder,"Items"); Call(items,"Sort","[SentOn]",true);
                int count=Math.Min(limit,Convert.ToInt32(Get(items,"Count")));
                if(requiredSender!=null)
                {
                    if(count==0)throw new InvalidOperationException();
                    for(int i=1;i<=Math.Min(count,25);i++)
                    {
                        object probe=null;
                        try
                        {
                            probe=Call(items,"Item",i);
                            if(!String.Equals(Sender(probe),requiredSender,StringComparison.OrdinalIgnoreCase))throw new InvalidOperationException();
                        }
                        finally {Release(probe);}
                    }
                }
                for(int i=1;i<=count;i++)
                {
                    object message=null,recipients=null;
                    var batch=new List<OutlookMessage>();
                    try
                    {
                        message=Call(items,"Item",i);
                        string sender=Sender(message);
                        if(sender.Length==0)continue;
                        string represented=Property(message,"0x5D02001F");
                        DateTime time=Convert.ToDateTime(Get(message,"SentOn")).ToUniversalTime();
                        recipients=Get(message,"Recipients");
                        int n=Math.Min(200,Convert.ToInt32(Get(recipients,"Count")));
                        for(int j=1;j<=n;j++)
                        {
                            object recipient=null;
                            try
                            {
                                recipient=Call(recipients,"Item",j);
                                string smtp;
                                if(!AccountIdentity.TryNormalizeSmtp(Text(recipient,"Address"),out smtp)
                                    && !AccountIdentity.TryNormalizeSmtp(Property(recipient,"0x39FE001F"),out smtp))continue;
                                batch.Add(new OutlookMessage(Text(recipient,"Name"),sender,represented,null,null,smtp,time));
                            }
                            catch { }
                            finally { Release(recipient); }
                        }
                    }
                    catch { }
                    finally {Release(recipients);Release(message);}
                    foreach(var row in batch)yield return row;
                }
            }
            finally {Release(items);Release(folder);}
        }
        public IEnumerable<OutlookMessage> ReadInbox(OutlookStoreInfo store,int limit)
        {
            object folder=Default(store,6),table=null,columns=null;
            if(folder==null)throw new InvalidOperationException();
            try
            {
                table=Call(folder,"GetTable");columns=Get(table,"Columns");
                Call(columns,"RemoveAll");
                foreach(string tag in new[]{"0x0C1F001F","0x5D01001F","0x0C1A001F","0x0E060040"})
                    Release(Call(columns,"Add",Tag+tag));
                try {Call(table,"Sort","[ReceivedTime]",true);} catch { }
                int seen=0;
                while(seen<limit && !Convert.ToBoolean(Get(table,"EndOfTable")))
                {
                    Array rows=Call(table,"GetArray",Math.Min(250,limit-seen)) as Array;
                    if(rows==null || rows.Rank!=2 || rows.GetLength(1)!=4 || rows.GetLength(0)==0)break;
                    int col=rows.GetLowerBound(1);
                    for(int i=rows.GetLowerBound(0);i<=rows.GetUpperBound(0) && seen<limit;i++,seen++)
                    {
                        string email;
                        if(!AccountIdentity.TryNormalizeSmtp(Convert.ToString(rows.GetValue(i,col+1)),out email)
                            && !AccountIdentity.TryNormalizeSmtp(Convert.ToString(rows.GetValue(i,col)),out email))continue;
                        object date=rows.GetValue(i,col+3);
                        DateTime time=date is DateTime?((DateTime)date).ToUniversalTime():DateTime.FromFileTimeUtc(0);
                        yield return new OutlookMessage(Convert.ToString(rows.GetValue(i,col+2)),email,null,null,null,email,time);
                    }
                }
            }
            finally { Release(columns);Release(table);Release(folder); }
        }
        static object Get(object o,string name){return o.GetType().InvokeMember(name,BindingFlags.GetProperty,null,o,null);}
        static object TryGet(object o,string name){try{return Get(o,name);}catch{return null;}}
        static object Call(object o,string name,params object[] args)
        {return o.GetType().InvokeMember(name,BindingFlags.InvokeMethod|BindingFlags.GetProperty,null,o,args);}
        static string Text(object o,string name){return Convert.ToString(TryGet(o,name))??"";}
        static void Release(object o){if(o!=null && Marshal.IsComObject(o))try{Marshal.ReleaseComObject(o);}catch{}}
    }
}
