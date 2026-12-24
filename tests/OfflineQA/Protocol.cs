using System;
using System.IO;
using System.Linq;
using System.Collections;
using System.Collections.Generic;
using System.Reflection;
using System.Diagnostics;
using FromAware.Contracts;
using FromAware.Core;

class Protocol
{
    static int Read()
    {
        var type=typeof(Fa1Codec).Assembly.GetType("FromAware.Helper.HistoryHelperProgram",true);
        var method=type.GetMethod("ReadRecords",BindingFlags.NonPublic|BindingFlags.Static);
        try
        {
            var result=(IDictionary)method.Invoke(null,new object[]{"key1",null});
            var list=(Array)result["work@example.invalid"];
            var candidate=list.GetValue(0);
            var fields=candidate.GetType();
            if((string)fields.GetField("Address").GetValue(candidate)!="alex@example.invalid")return 2;
            if(!((string[])fields.GetField("Aliases").GetValue(candidate)).Contains("Previous Name"))return 3;
            return 0;
        }
        catch(TargetInvocationException e){ if(e.InnerException is InvalidDataException)return 4; throw; }
    }
    static void Check(IEnumerable<string> lines,int expected,string name)
    {
        var info=new ProcessStartInfo(Assembly.GetExecutingAssembly().Location,"child")
            { UseShellExecute=false,RedirectStandardInput=true,CreateNoWindow=true };
        using(var p=Process.Start(info))
        {
            using(var input=p.StandardInput)foreach(var line in lines)input.WriteLine(line);
            if(!p.WaitForExit(5000)){p.Kill();throw new Exception("Timeout");}
            if(p.ExitCode!=expected)throw new Exception(name+" had unexpected result "+p.ExitCode);
            Console.WriteLine("PASS: "+name);
        }
    }
    public static int Main(string[] args)
    {
        if(args.Length>0)return Read();
        var a=new AccountDescriptor{Key="key1",Smtp="work@example.invalid"};
        var rows=new[]{new HistoryCandidate{AccountKey=a.Key,Smtp="alex@example.invalid",Name="Alex",
            Aliases=new List<string>{"Alex","Previous Name"},NewestUtc=DateTime.UtcNow},
            new HistoryCandidate{AccountKey=a.Key,Smtp="blank@example.invalid",Name="",NewestUtc=DateTime.UtcNow}};
        var good=Fa1Codec.Encode(a,rows).ToArray();
        Check(good,0,"same account with aliases and blank name");
        Check(good.Take(2),4,"missing end marker is rejected");
        Check(good.Concat(new[]{good[0]}),4,"trailing rows are rejected");
        a.Smtp="other@example.invalid";
        Check(new[]{good[0],Fa1Codec.Encode(a,rows).First(),good.Last()},4,"mixed sender rejected");
        a.Key="wrong";rows[0].AccountKey="wrong";
        Check(Fa1Codec.Encode(a,rows),4,"wrong key rejected");
        return 0;
    }
}
