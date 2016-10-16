using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using MC = Informatix.MGDS.Cad;
using Yuno.Cad;

namespace FullScale
{
    class Program
    {
        static void Main(string[] args)
        {
            Sessions.Any.Converse(cs =>
            {
                foreach (var d in cs.Documents.ScanResynch().Take(1))
                {
                    d.Selection.CopyToClipboard();
                }
                var curDoc = cs.Documents.CreateNew();
                curDoc.Paste();

                var center = GetCenterPoint(curDoc.Views.Scan().Take(1)
                    .SelectMany(v => v.Objects.Scan())
                    .SelectMany(o => o.Primitives.Scan().OfLine()));

                var obj = curDoc.Selection.Objects().First();
                var co = obj.ToCurrent();
                co.Move(center, new MC.Vector());
            });
        }

        private static MC.Vector GetCenterPoint(IEnumerable<CurrentLinePrimitive> clp)
        {
            var min = new MC.Vector();
            var max = new MC.Vector();

            foreach (var line in clp)
            {
                MC.Vector[] pts = line.Pts();
                foreach (var pt in pts)
                {
                    if (pt.x < min.x) min.x = pt.x;
                    if (pt.y < min.y) min.y = pt.y;

                    if (pt.x > max.x) max.x = pt.x;
                    if (pt.y > max.y) max.y = pt.y;
                }
            }
            return new MC.Vector((min.x + max.x) / 2, (min.y + max.y) / 2, 0);
        }
    }
}
