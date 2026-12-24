using System;
using System.Collections.Generic;

namespace FromAware.Contracts
{
    public enum HistorySource { Sent, InboxOnly }

    public sealed class AccountDescriptor
    {
        public string Key, Smtp, StoreId, DisplayName, StoreKind, Status;
        public bool InboxSupported, SentSupported;
    }

    public sealed class HistoryCandidate
    {
        public string AccountKey, Name, Smtp;
        public HistorySource Source;
        public List<string> Aliases = new List<string>();
        public DateTime NewestUtc;
    }

    public sealed class AccountRefreshResult
    {
        public AccountDescriptor Account;
        public List<HistoryCandidate> Candidates = new List<HistoryCandidate>();
        public int SentCount, InboxOnlyCount;
        public string Error;
    }

    public interface IAccountCatalog
    {
        IList<AccountDescriptor> Discover();
    }

    public interface IAccountHistoryReader
    {
        AccountRefreshResult Refresh(AccountDescriptor account, ISet<string> ownSmtpAddresses);
    }

    public interface IComposeAccountSource
    {
        bool TryGetAccountKey(IntPtr composeHwnd, out string accountKey, out string reason);
    }
}
