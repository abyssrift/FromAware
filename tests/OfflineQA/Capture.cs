using System;
using System.Drawing;
using System.Windows.Forms;
using System.Reflection;
using System.Linq;
using System.Collections.Generic;
using System.IO;
using System.Threading;

class Capture {
    [STAThread] static int Main(string[] args) {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        var input=Path.GetFullPath(args[0]);
        AppDomain.CurrentDomain.AssemblyResolve += (s, e) => {
            var path=Path.Combine(Path.GetDirectoryName(input), new AssemblyName(e.Name).Name+".dll");
            return File.Exists(path)?Assembly.LoadFrom(path):null;
        };
        var a = Assembly.LoadFrom(input);
        var types = a.GetTypes();
        var cand = types.Single(t=> t.Name=="Candidate");
        var action = typeof(Action<>).MakeGenericType(cand);
        var popup = types.Single(t => t.Name == "SuggestionPopup");
        var ptr = Delegate.CreateDelegate(action,typeof(Capture).GetMethod("Accept"));
        using(var form=(Form)Activator.CreateInstance(popup,ptr,false)){
            var list = Array.CreateInstance(cand, 3);
            list.SetValue(Activator.CreateInstance(cand,"Sam Rivera","sam@studio.example.invalid",true,new string[0]),0);
            list.SetValue(Activator.CreateInstance(cand,"Mina Chen","mina@studio.example.invalid",true,new string[0]),1);
            list.SetValue(Activator.CreateInstance(cand,"Alex Morgan","alex@studio.example.invalid",false,new string[0]),2);
            var h=form.Handle;
            popup.GetMethod("SetItems").Invoke(form,new object[]{list,"work@example.invalid",432,3});
            form.PerformLayout();
            foreach(Control c in form.Controls){ var ch=c.Handle; c.PerformLayout(); Console.WriteLine(c.GetType().Name+" "+c.Bounds); }
            using(var bitmap=new Bitmap(form.Width,form.Height)){
                form.DrawToBitmap(bitmap, new Rectangle(Point.Empty,form.Size));
                bitmap.Save("suggestions.png",System.Drawing.Imaging.ImageFormat.Png);
            }
            var rows = form.Controls.Cast<Control>().Single(t=>t.GetType().Name=="SuggestionRows");
            MethodInfo click = rows.GetType().GetMethod("OnDown",BindingFlags.Instance|BindingFlags.NonPublic);
            MethodInfo release = rows.GetType().GetMethod("OnUp",BindingFlags.Instance|BindingFlags.NonPublic);
            var x = new object[]{rows, new MouseEventArgs(MouseButtons.Left,1,60,72,0)};
            click.Invoke(rows,x);release.Invoke(rows,x);
            if(selected!=list.GetValue(1)) throw new Exception("Click mismatch");
            Console.WriteLine("PASS: exact row click.");
            selected=null;
            Thread.Sleep(650);
            click.Invoke(rows,x); var pick=list.GetValue(2);list.SetValue(pick,1); popup.GetMethod("SetItems").Invoke(form,new object[]{list,"other@example.invalid",432,3});release.Invoke(rows,x);
            if(selected!=null) throw new Exception("Stale click!");
            Console.WriteLine("PASS: stale click rejected when sender and suggestions change.");
            list.SetValue(Activator.CreateInstance(cand,"Long",new string('w',60)+"@studio.example.invalid",true,new string[0]),1);
            popup.GetMethod("SetItems").Invoke(form,new object[]{list,"other@example.invalid",432,3});click.Invoke(rows,x);release.Invoke(rows,x);
            if(selected!=null) throw new Exception("Truncated address inserted!");
            Console.WriteLine("PASS: overwide address cannot be clicked.");
        }
        var layout = types.Single(t=>t.Name=="PopupLayout");
        var compute=layout.GetMethod("Compute");
        int cases=0;
        foreach(var work in new[]{new Rectangle(-1920,0,1920,1040),new Rectangle(0,0,1366,728),new Rectangle(1800,-300,3840,2100),new Rectangle(0,0,800,600)}) {
          foreach(int count in new[]{1,3,7,8,9,16,2000}){
            foreach(int left in new[]{work.Left,work.Left+70,work.Left+work.Width/2,work.Right-40}) {
              for(int top=work.Top;top<work.Bottom-24;top+=12) {
                var target=new Rectangle(left,top,40,24);
                var res=compute.Invoke(null,new object[]{target,work,38,56,28,count,560});
                Rectangle bounds=(Rectangle)layout.GetField("Bounds").GetValue(res);
                int cap=(int)layout.GetField("Capacity").GetValue(res);
                if(cap<1||cap>Math.Min(8,count)||!work.Contains(bounds)||target.IntersectsWith(bounds)||bounds.Height!=38+cap*56+(cap<count?28:0))throw new Exception("Layout failure: "+bounds+" target "+target+" work "+work);
                cases++;
              }
            }
          }
        }
        Console.WriteLine("PASS: "+cases+" positions across 4 work areas, no overlap or clipping.");
        return 0;
    }
    static object selected;
    public static void Accept(object item){ selected=item; }
}
