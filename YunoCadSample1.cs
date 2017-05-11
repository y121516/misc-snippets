using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using M = Informatix.MGDS;
using Yuno.Cad;

static public class MathUtil
{
    const double Delta = 0.001;

    public static bool ApproximatelyEquals(this double value, double other, double delta = Delta) => Math.Abs(value - other) < Math.Abs(delta);

    public static T Clamp<T>(this T val, T min, T max) where T : IComparable<T>
        => val.CompareTo(min) < 0 ? min
         : val.CompareTo(max) > 0 ? max
         : val;
}

namespace ConsoleApplication1
{
    class Program
    {
        static void Main(string[] args)
        {
            Sessions.Any.Converse(cs =>
            {
                foreach (var doc in cs.Documents.Scan().Select(d => d.Activate().Resynch()).Take(1))
                {
                    doc.Selection.Mode = M.SelectionMode.Prim;
                    var ps = doc.Views.Scan().Take(1)
                            .SelectMany(v => v.Objects.Scan("E"))
                            .SelectMany(o => o.Primitives.Scan().OfLine().Where(p => p.Length > 10000));
                    doc.Selection.Add(ps);
                }
            });
        }

         static void GetOcdList()
        {
            Session session;
            if (YunoCad.Sessions.Count < 1)
            {
                session = Session.Start();
            }
            else
            {
                session = YunoCad.Sessions.First();
            }


            session.Converse(cs =>
            {
                var tarManFile = @"C:\Program Files\Informatix\MicroGDS 10.0\Sample Drawings\Office.man";
                cs.File.OpenMan(tarManFile, isReadOnly: true);
                foreach (var o in cs.Documents.Scan().Take(1).Select(d => d.Activate().Resynch())
                    .SelectMany(d => d.Views.Scan().Take(1))
                    .SelectMany(v => v.Objects.Scan("H")))
                {
                    Console.WriteLine(o.Name);
                }
                cs.File.Close(M.Save.DoNotSave);
            });
            session.DontSaveExit();
        }
        /*
        # MicroGDSと通信開始
        $mg_cv = New-Object Informatix.MGDS.Conversation
        [void]$mg_cv.Start($sid, $mg_timeout)

        # ファイルを開く
        $RetVal = [Informatix.MGDS.Cad]::OpenMANFile($TarManFile, $true)

        # オブジェクトの情報を取得
        for($bStat = [Informatix.MGDS.Cad]::ObjectScan("H");
           $bStat -eq 1; $bStat = [Informatix.MGDS.Cad]::ObjectNext())
        {
           $objname = ""
           [Informatix.MGDS.Cad]::GetCurObjName([ref]$objname)
           Write-Output "... $objname"
        }

        # ファイルを閉じる
        $bArg = [Informatix.MGDS.Save]::DoNotSave
        if ($IsBoot -eq $true)
        {
           $RetVal = [Informatix.MGDS.Cad]::Exit($bArg, $bArg)
        }
        else
        {
           $RetVal = [Informatix.MGDS.Cad]::CloseFile($bArg)
        }

        # MicroGDSと通信切断
        [void]$mg_cv.Stop
        */

        void Serarch()
        {
            //var searchFor = "P4"; // "WB1", etc...
            //            [string]$text = Get-CurPriText
            //if([System.Text.RegularExpressions.Regex]::IsMatch($text, $Pattern, $Options)){
        }

        private static void StylePaths()
        {
            Sessions.Any.Converse(cs =>
            {
                foreach (var d in cs.Documents.Scan().Select(d => d.Activate().Resynch()).Take(1))
                {
                    var paths = d.StylePaths;
                    d.StylePaths = new string[0];
                    d.StylePaths = new[] { "" };
                    d.StylePaths = new[] { @"C:\" };
                    d.StylePaths = new[] { @"C:\", @"D:\" };
                }
            });
        }

        private static void b()
        {
            Sessions.Any.Converse(cs =>
            {
                foreach (var p in cs.Documents.Scan().Select(d => d.Activate().Resynch()).Take(1)
                        .SelectMany(d => d.Views.Scan().Take(1))
                        .SelectMany(v => v.Objects.Scan())
                        .SelectMany(o => o.Primitives.Scan().OfClumpMesh()))
                {
                }
            });
        }

        void a()
        {
            Sessions.Any.Converse(cs =>
            {
                var pref = cs.Preference;
                var a = pref.ColorTable[ColorNumber.Col1];
                Console.WriteLine(cs.Preference.Backup);
                cs.Preference.Backup = M.Backup.Never;
                Console.WriteLine(cs.Preference.Backup);
                cs.Preference.Backup = M.Backup.Every1;
                Console.WriteLine(cs.Preference.Backup);
                cs.Preference.Backup = M.Backup.Every15;
                Console.WriteLine(cs.Preference.Backup);
                cs.Preference.Backup = M.Backup.Every30;
                Console.WriteLine(cs.Preference.Backup);
                cs.Preference.Backup = M.Backup.Every60;
                Console.WriteLine(cs.Preference.Backup);
                cs.Preference.Backup = Preference.BackupMinute(10);
                Console.WriteLine(cs.Preference.Backup);
            });
        }
        static void FS()
        {
            Sessions.Any.Converse((cs) =>
            {
                var docs = cs.Documents;
                foreach (var d in docs.Scan().Take(1).Select((doc) => doc.Activate().Resynch()))
                {
                    foreach (var p in d.Selection.Primitives())
                    {
                        p.MakeCurrent((cp) =>
                        {
                            if (!IsFS(cp)) cp.SelectRemove();
                        });
                    }
                }
            });
        }

        static void AllTitle()
        {
            foreach (var title in YunoCad.Sessions.Select(s => s.Converse(cs => cs.Title)))
            {
                Console.WriteLine(title);
            }
        }

        static bool IsFS(CurrentPrimitive cp)
            => IsLine(cp) && IsFSColour(cp.Reset().Colour);

        static bool IsLine(CurrentPrimitive cp)
            => cp.Type == "LINE";

        static bool IsFSColour(int cpColor)
            => new[] { 0, 2, 3, 4, 6, 7, 121, }.Any(color => color == cpColor);

        bool IsUraPiece6(CurrentLinePrimitive p)
            => p.NumberOfPoints == 6 && p.Reset().Colour == 6;

        static bool Is2holeUraPiece(CurrentLinePrimitive p)
            => p.NumberOfPoints == 10 && p.Reset().Colour == 6;

        static void Select2holeUraPiece(Documents docs)
        {
            foreach (var doc in docs.Scan().Select((doc) => doc.Activate().Resynch()))
            {
                var prims = doc.Views.Scan().Take(1)
                    .SelectMany(view => view.Objects.Scan())
                    .SelectMany(obj => obj.Primitives.Scan().OfLine())
                    .Where(p => Is2holeUraPiece(p));
                Console.WriteLine("{0}", prims.Count());
                doc.Selection.Add(prims);
            }
        }

        // 頂点数が6の裏ピースを選択する
        void SelectUraPiece6(Documents docs)
        {
            foreach (var doc in docs.Scan().Select((doc) => doc.Activate().Resynch()))
            {
                var prims = doc.Views.Scan().Take(1)
                    .SelectMany(view => view.Objects.Scan())
                    .SelectMany(obj => obj.Primitives.Scan().OfLine())
                    .Where(p => IsUraPiece6(p));
                doc.Selection.Add(prims);
            }
        }

        // だいたい 1252.5 ぐらいの線を選択する
        void SelectLine(Documents docs)
        {
            foreach (var doc in docs.Scan().Select((doc) => doc.Activate().Resynch()))
            {
                Console.WriteLine($"{doc.ID}, {doc.Name}");
                var prims = doc.Views.Scan().Take(1)
                    .SelectMany(view => view.Objects.Scan())
                    .SelectMany(obj => obj.Primitives.Scan().OfLine())
                    .Where(prim => prim.Length.ApproximatelyEquals(1252.5));
                doc.Selection.Add(prims);
            }
        }
    }
}
