using System;
using System.Collections.Generic;
using System.Linq;
using FromAware.Contracts;
using FromAware.Core;

namespace FromAware.Outlook
{
    public sealed class OutlookAccountCatalog : IAccountCatalog
    {
        readonly IRunningOutlookDataSource source;
        public OutlookAccountCatalog(IRunningOutlookDataSource value) { source=value; }

        public IList<AccountDescriptor> Discover()
        {
            if (source==null || !source.IsAvailable) return new List<AccountDescriptor>();
            return Describe(source.GetStores());
        }

        internal static List<AccountDescriptor> Describe(IEnumerable<OutlookStoreInfo> stores)
        {
            var result=new List<AccountDescriptor>();
            foreach (var store in stores)
            {
                string smtp,key;
                bool known=AccountIdentity.TryCreate(store.SmtpAddress,store.StoreId,out smtp,out key);
                result.Add(new AccountDescriptor {
                    Smtp=smtp, Key=known ? key : "unsupported-"+result.Count, StoreId=(store.StoreId??"").Trim(),
                    DisplayName=TextSafety.CleanName(store.DisplayName), StoreKind=TextSafety.CleanName(store.StoreKind),
                    Status=known ? "Ready" : "Missing account identity", InboxSupported=known, SentSupported=known
                });
            }
            // Reject every member of a collision, including a collision with an unsupported account.
            foreach (Func<AccountDescriptor,string> field in new Func<AccountDescriptor,string>[] { a=>a.Smtp, a=>a.StoreId })
            foreach (var group in result.Where(a=>!String.IsNullOrWhiteSpace(field(a))).GroupBy(field,StringComparer.OrdinalIgnoreCase))
            {
                if(group.Count()==1)continue;
                foreach (var a in group) { a.Status="Ambiguous sender or shared store"; a.InboxSupported=a.SentSupported=false; }
            }
            return result;
        }
    }
}
