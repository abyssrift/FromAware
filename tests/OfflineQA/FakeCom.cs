using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.Serialization;
using FromAware.Contracts;
using FromAware.Core;
using FromAware.Outlook;
public sealed class FakeCom {
    public class Set {
        public object[] data;
        public Set(params object[] rows){data=rows;}
        public int Count {get{return data.Length;}}
        public object Item(int one){return data[one-1];}
        public bool sorted;
        public void Sort(string field,bool desc){sorted=field=="[SentOn]"&&desc;}
    }
    public class Rec {
        public string Address {get;set;}
        public string Name {get;set;}
        public object PropertyAccessor { get{throw new Exception("No PR_SMTP_ADDRESS for this message");} }
    }
    public class Mail {
        public string SenderName {get{return "Mailbox Owner";}}
        public string SenderEmailAddress {get;set;}
        public DateTime SentOn {get{return new DateTime(2026,2,1);}}
        public Set Recipients {get;set;}
    }
    public class ColumnsFake {
        public List<string> fields = new List<string>();
        public void RemoveAll(){fields.Clear();}
        public void Add(string name){fields.Add(name);}
    }
    public class Table {
        public ColumnsFake Columns {get;set;}
        public Table(){Columns=new ColumnsFake();}
        public void Sort(string a,bool b){}
        int offset;
        public bool EndOfTable {get{return offset>=501;}}
        public object[,] GetArray(int n){
            n=Math.Min(n,501-offset);
            if(n==0)throw new Exception("Off-end read");
            object[,] arr=new object[n,4];for(int i=0;i<n;i++){
              string adr="mail"+offset+"@example.invalid";
              arr[i,0]=offset%2==0?adr:"/o=internal/example";
              arr[i,1]=offset%2==0?"":adr;
              arr[i,2]="Inbox "+offset;arr[i,3]=DateTime.UtcNow.AddMinutes(-offset);
              offset++;
            }return arr;
        }
    }
    public class Folder {
        public string StoreID {get{return "one";}}
        public Set Items{get;set;}
        public Table GetTable(){return new Table();}
    }
    public class Store {
        public Folder inbox=new Folder();
        public Folder sent=new Folder();
        public string StoreID{get{return "one";}}
        public Folder GetDefaultFolder(int t){if(t==5)return sent;if(t==6)return inbox;throw new Exception("Unexpected folder access");}
    }
    static void Require(bool check,string name){if(!check)throw new Exception(name);}
    static int Test(){
        // Construct an inert adapter without calling GetActiveObject or touching Outlook.
        var src=(RunningOutlookComDataSource)FormatterServices.GetUninitializedObject(typeof(RunningOutlookComDataSource));
        Store s=new Store();
        var store=new OutlookStoreInfo(s,"work@example.invalid",s.StoreID,"Demo","IMAP");
        var valid=new Mail{SenderEmailAddress=store.SmtpAddress,Recipients=new Set(new Rec{Name="Sam",Address="sam@example.invalid"},new Rec{Name="Pat",Address="pat@example.invalid"})};
        var foreign=new Mail{SenderEmailAddress="personal@example.invalid",Recipients=new Set(new Rec{Name="No",Address="foreign@example.invalid"})};
        s.sent.Items=new Set(foreign,valid);
        var inbox=src.ReadInbox(store,5000).ToList();
        Require(inbox.Count==501,"paging");
        Require(inbox.First().SenderSmtp=="mail0@example.invalid" && inbox.Last().SenderSmtp=="mail500@example.invalid","table address extraction");
        Console.WriteLine("PASS: 501 Inbox entries across three pages.");
        var sent=src.ReadSent(store,1000).Where(m=>m.SenderSmtp==store.SmtpAddress).ToList();
        Require(sent.Count==2 && sent.Any(x=>x.RecipientSmtp=="sam@example.invalid"&&x.Name=="Sam") && sent.Any(x=>x.RecipientSmtp=="pat@example.invalid"&&x.Name=="Pat"),"per-recipient name/address pairs");
        Require(s.sent.Items.sorted,"sent items need newest-first ordering");
        Console.WriteLine("PASS: Sent name/address pairs, missing MAPI property, per-message handling and newest-first sorting.");
        return 0;
    }
    public static int Main(){try{return Test();}catch(Exception e){Console.WriteLine("FAIL: "+e);return 1;}}
}
