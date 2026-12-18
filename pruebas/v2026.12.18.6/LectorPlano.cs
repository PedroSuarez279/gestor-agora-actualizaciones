using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;

public static class LectorPlano
{
    public sealed class Mesa
    {
        public string Name;
        public double X, Y;
    }

    private sealed class Mark
    {
        public Rectangle Bounds;
        public readonly List<Point> Points = new List<Point>();
    }

    private static readonly string[][] Digits = {
        new[]{"5,0 2,1 0,4 0,10 2,14 5,15 8,14 10,10 10,5 8,1 5,0"},
        new[]{"1,5 5,0 5,15","0,7 8,0 8,15","2,0 2,15"},
        new[]{"0,3 2,0 7,0 10,3 9,6 6,9 1,13 0,15 10,15","0,3 3,0 8,0 10,3 10,6 1,13 10,15","2,3 3,1 6,0 7,2 6,5 0,15 10,15"},
        new[]{"0,1 6,0 9,2 9,5 5,7 9,9 10,12 7,15 2,15 0,13","0,0 8,0 6,5 3,7 8,8 10,11 8,15 1,15"},
        new[]{"7,0 0,10 10,10;7,4 7,15","0,0 0,8 10,8;8,0 8,15","0,2 0,8 8,8 8,15;8,8 8,0","3,0 0,7 10,7;10,2 9,15"},
        new[]{"10,0 1,0 0,7 4,6 8,7 10,10 9,13 6,15 1,14","10,0 1,0 1,8 5,7 9,8 10,12 7,15 2,15"},
        new[]{"9,0 5,1 1,5 0,10 2,14 6,15 9,13 9,9 6,7 2,8 0,10","10,0 6,1 2,4 0,9 1,13 5,15 9,13 10,10 8,7 4,7 1,9"},
        new[]{"0,0 10,0 4,15","0,1 10,0 6,7 3,15;1,7 8,7"},
        new[]{"5,7 1,4 1,1 6,0 9,2 8,5 5,7 1,9 0,12 3,15 7,15 10,12 9,9 5,7"},
        new[]{"9,8 6,9 2,8 0,5 1,1 5,0 8,2 10,6 9,11 6,15"}
    };

    private static List<Mark> Components(bool[] ink, int width, int height)
    {
        var marks = new List<Mark>();
        var queue = new Queue<int>();
        var visited = new bool[ink.Length];
        for (int i = 0; i < ink.Length; i++)
        {
            if (!ink[i] || visited[i]) continue;
            var mark = new Mark();
            queue.Enqueue(i);
            visited[i] = true;
            int left=width, right=0, top=height, bottom=0;
            while (queue.Count != 0)
            {
                int index=queue.Dequeue(), x=index%width, y=index/width;
                mark.Points.Add(new Point(x,y));
                left=Math.Min(left,x); right=Math.Max(right,x); top=Math.Min(top,y); bottom=Math.Max(bottom,y);
                for (int dy=-1; dy<=1; dy++)
                    for (int dx=-1; dx<=1; dx++)
                    {
                        int nx=x+dx, ny=y+dy;
                        if (nx<0 || nx>=width || ny<0 || ny>=height) continue;
                        int next=ny*width+nx;
                        if (!ink[next] || visited[next]) continue;
                        visited[next]=true;
                        queue.Enqueue(next);
                    }
            }
            mark.Bounds=Rectangle.FromLTRB(left,top,right+1,bottom+1);
            if (mark.Points.Count >= 4) marks.Add(mark);
        }
        return marks;
    }

    private static PointF[] Normalize(IEnumerable<PointF> input, int turn)
    {
        var points = input.Select(p => turn==1 ? new PointF(-p.Y,p.X) :
            turn==2 ? new PointF(-p.X,-p.Y) : turn==3 ? new PointF(p.Y,-p.X) : p).ToArray();
        float left=points.Min(p=>p.X), top=points.Min(p=>p.Y);
        float w=Math.Max(1,points.Max(p=>p.X)-left), h=Math.Max(1,points.Max(p=>p.Y)-top);
        return points.Select(p=>new PointF((p.X-left)/w,(p.Y-top)/h)).ToArray();
    }

    private static PointF[] Prototype(string glyph)
    {
        var points = new List<PointF>();
        foreach (string stroke in glyph.Split(';'))
        {
            var path = stroke.Split(' ').Select(p=>p.Split(',')).Select(p=>new PointF(int.Parse(p[0]),int.Parse(p[1]))).ToArray();
            for (int i=1; i<path.Length; i++)
            {
                PointF a=path[i-1], b=path[i];
                for (int t=0; t<8; t++) points.Add(new PointF(a.X+(b.X-a.X)*t/8, a.Y+(b.Y-a.Y)*t/8));
            }
        }
        return Normalize(points,0);
    }

    private static double Distance(PointF[] a, PointF[] b)
    {
        double sum=0;
        foreach (PointF p in a)
        {
            double best=2;
            foreach (PointF q in b)
            {
                double x=p.X-q.X, y=p.Y-q.Y;
                best=Math.Min(best,x*x+y*y);
            }
            sum+=best;
        }
        return sum/a.Length;
    }

    private static IEnumerable<Mark> FindTables(List<Mark> marks, int width, int height)
    {
        return marks.Where(m => {
            Rectangle r=m.Bounds;
            return r.Width>=width*.035 && r.Width<=width*.30 && r.Height>=height*.025 && r.Height<=height*.25 &&
                r.Width>=r.Height*.48 && r.Width<=r.Height*2 && m.Points.Count>=r.Width+r.Height &&
                m.Points.Count<r.Width*r.Height*.35;
        });
    }

    public static Mesa[] Read(Bitmap image)
    {
        int width=image.Width,height=image.Height;
        var mask=new bool[width*height];
        for (int y=0;y<height;y++)
            for (int x=0;x<width;x++) {
                Color c=image.GetPixel(x,y);
                mask[y*width+x]=c.B-c.R>=-7 && c.B-c.G>=4 && c.G<145;
            }
        var marks=Components(mask,width,height);
        var candidates=FindTables(marks,width,height).ToArray();
        var tables=candidates.Where(m=>!candidates.Any(outer=>outer!=m && outer.Bounds.Contains(m.Bounds)))
            .OrderBy(m=>m.Bounds.Top).ThenBy(m=>m.Bounds.Left).ToArray();
        if (tables.Length==0) return new Mesa[0];
        var samples=Digits.Select(g=>g.Select(Prototype).ToArray()).ToArray();
        var scores=new double[tables.Length,4,10];
        for (int i=0;i<tables.Length;i++)
        {
            Rectangle r=tables[i].Bounds;
            var inner=Rectangle.Inflate(r,-r.Width/7,-r.Height/7);
            var inside=marks.Where(m=>m!=tables[i] && inner.Contains(m.Bounds) && m.Points.Count>=7)
                .SelectMany(m=>m.Points).Select(p=>new PointF(p.X,p.Y)).ToArray();
            for (int turn=0;turn<4;turn++)
            {
                var glyph=inside.Length<8 ? null : Normalize(inside,turn);
                for (int digit=0;digit<10;digit++)
                    scores[i,turn,digit]=glyph==null ? 1 : samples[digit].Min(p=>Distance(glyph,p)+Distance(p,glyph));
            }
        }
        int orientation=Enumerable.Range(0,4).OrderBy(turn=>Enumerable.Range(0,tables.Length)
            .Sum(i=>Enumerable.Range(0,10).Min(d=>scores[i,turn,d]))).First();
        var result=new List<Mesa>();
        for (int i=0;i<tables.Length;i++)
        {
            Rectangle r=tables[i].Bounds;
            int digit=Enumerable.Range(0,10).OrderBy(d=>scores[i,orientation,d]).First();
            string name=scores[i,orientation,digit]<.065 ? digit.ToString() : null;
            result.Add(new Mesa{Name=name,X=(r.Left+r.Width/2.0)/width,Y=(r.Top+r.Height/2.0)/height});
        }
        return result.ToArray();
    }
}
