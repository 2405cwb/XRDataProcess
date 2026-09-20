using System;
using System.IO;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using XRDataProcess;
class YuGuangSafetyTests
{
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode)] static extern bool SetDllDirectory(string path);
    [DllImport("YuGuang.dll")] static extern int YG_LoadImg(string path, ref int w, ref int h);
    [DllImport("YuGuang.dll")] static extern int YG_GetImgBufSafe(IntPtr p, int capacity);
    [DllImport("YuGuang.dll")] static extern int YG_GetImgBufNewSafe(IntPtr p, int capacity);
    [DllImport("YuGuang.dll")] static extern int YG_GetLastErrorCode();
    [DllImport("YuGuang.dll")] static extern void YG_Recover();
    [DllImport("YuGuang.dll")] static extern int YG_Mode(int mode);
    [DllImport("YuGuang.dll")] static extern void YG_SetPara(int ld,int dbd,int w);
    [DllImport("YuGuang.dll")] static extern void YG_Adjust2();
    [DllImport("YuGuang.dll")] static extern void YG_ZmGen();
    [DllImport("YuGuang.dll")] static extern void YG_ZmGet([Out] float[] values,int w);
    [DllImport("YuGuang.dll")] static extern void YG_ZmSet(float[] values,int w);
    [DllImport("YuGuang.dll")] static extern int YG_RH_Set(int enabled,ref int radius,ref int strength);
    [DllImport("YuGuang.dll")] static extern void YG_Ruihua2();
    static int checks;
    static void Check(bool ok,string message) { checks++; if(!ok) { Console.WriteLine("FAIL: "+message); Environment.Exit(1); } }
    static byte[] Read(bool adjusted,int size)
    {
        byte[] bytes=new byte[size+16]; for(int i=0;i<bytes.Length;i++) bytes[i]=0xA5;
        GCHandle h=GCHandle.Alloc(bytes,GCHandleType.Pinned);
        try {
            int result=adjusted?YG_GetImgBufNewSafe(h.AddrOfPinnedObject(),size):YG_GetImgBufSafe(h.AddrOfPinnedObject(),size);
            Check(result==1,"copy failed");
            for(int i=size;i<bytes.Length;i++) Check(bytes[i]==0xA5,"copy overran destination");
        } finally {h.Free();}
        return bytes;
    }
    static void Reject(string path,int error)
    {
        int w=99,h=88;Check(YG_LoadImg(path,ref w,ref h)==0,"bad image accepted");
        Check(w==0&&h==0,"failed load retained dimensions");
        Check(YG_GetLastErrorCode()==error,"wrong load error: "+YG_GetLastErrorCode());
        IntPtr p=Marshal.AllocHGlobal(32);
        try{Marshal.WriteByte(p,0,77);Check(YG_GetImgBufSafe(p,32)==0,"stale original exposed");Check(YG_GetImgBufNewSafe(p,32)==0,"stale adjusted exposed");Check(Marshal.ReadByte(p)==77,"failure wrote destination");}
        finally{Marshal.FreeHGlobal(p);}
        YG_ZmGen();YG_Adjust2();YG_Ruihua2();
    }
    static byte[] Oversize(byte[] original,int width,int height)
    {
        byte[] bytes=(byte[])original.Clone();
        for(int i=2;i<bytes.Length-9;) {
            Check(bytes[i]==255,"invalid test JPEG marker");int marker=bytes[i+1];int len=(bytes[i+2]<<8)|bytes[i+3];
            if(marker==0xC0||marker==0xC1||marker==0xC2){bytes[i+5]=(byte)(height>>8);bytes[i+6]=(byte)height;bytes[i+7]=(byte)(width>>8);bytes[i+8]=(byte)width;return bytes;}
            i+=len+2;
        } throw new Exception("SOF not found");
    }
    static void Main(string[] args)
    {
        SetDllDirectory(args[0]);string dir=args[1];Directory.CreateDirectory(dir);
        string rgb=Path.Combine(dir,"rgb7x5.jpg");
        using(Bitmap b=new Bitmap(7,5)){for(int y=0;y<5;y++)for(int x=0;x<7;x++)b.SetPixel(x,y,Color.FromArgb(30+x*20,70+y*20,120+x*5));b.Save(rgb,ImageFormat.Jpeg);}
        string broken=Path.Combine(dir,"broken.jpg");File.WriteAllText(broken,"not a jpeg");
        Reject(broken,3);Reject(Path.Combine(dir,"absent.jpg"),2);
        foreach(int[] dims in new int[][]{new int[]{8192,8192},new int[]{16000,2},new int[]{7,9000}}){string big=Path.Combine(dir,"oversize.jpg");File.WriteAllBytes(big,Oversize(File.ReadAllBytes(rgb),dims[0],dims[1]));Reject(big,4);}
        string truncated=Path.Combine(dir,"truncated.jpg");byte[] raw=File.ReadAllBytes(rgb);Array.Resize(ref raw,raw.Length-20);File.WriteAllBytes(truncated,raw);Reject(truncated,3);
        int w=0,h=0;Check(YG_LoadImg(rgb,ref w,ref h)==3&&w==7&&h==5,"RGB load");
        int size=w*h*3;byte[] original=Read(false,size);
        IntPtr small=Marshal.AllocHGlobal(size+16);
        try {Marshal.WriteByte(small,91);Check(YG_GetImgBufSafe(small,size-1)==0,"undersized accepted");Check(YG_GetImgBufNewSafe(small,-1)==0,"negative capacity accepted");Check(Marshal.ReadByte(small)==91,"undersized wrote bytes");Check(YG_GetImgBufSafe(IntPtr.Zero,size)==0,"null accepted");}finally{Marshal.FreeHGlobal(small);}
        using(Bitmap b=new Bitmap(w,h,PixelFormat.Format24bppRgb)){YuGuangBitmapBuffer.CopyToBitmap(b,3,YG_GetImgBufSafe);for(int y=0;y<h;y++)for(int x=0;x<w;x++){int i=(y*w+x)*3;Color c=b.GetPixel(x,y);Check(c.R==original[i]&&c.G==original[i+1]&&c.B==original[i+2],"RGB/stride mismatch");}}
        YG_Recover();byte[] recovered=Read(true,size);for(int i=0;i<size;i++)Check(original[i]==recovered[i],"recover changed pixels");
        YG_ZmGen();float[] zm=new float[w];YG_ZmGet(zm,w);
        for(int x=0;x<w;x++){double sum=0;for(int y=0;y<h;y++){int i=(y*w+x)*3;sum+=(299*original[i]+587*original[i+1]+114*original[i+2])/1000.0;}Check(Math.Abs(zm[x]-(sum/h-128)/128)<0.000001,"luminance wrong column");}
        float[] identityCurve=new float[w];for(int x=0;x<w;x++)identityCurve[x]=1;YG_ZmSet(identityCurve,w);YG_Mode(3);YG_SetPara(6,0,w);YG_Recover();YG_Adjust2();byte[] adjusted=Read(true,size);
        for(int i=0;i<size;i++)Check(adjusted[i]==Math.Min(255,original[i]+10),"mode3 skipped a channel/row");
        int radius=1,strength=4;YG_RH_Set(1,ref radius,ref strength);YG_Recover();YG_Ruihua2();byte[] sharp=Read(true,size);
        for(int y=0;y<h;y+=2)for(int x=0;x<w;x+=2)for(int c=0;c<3;c++){
            int rows=Math.Min(2,h-y),cols=Math.Min(2,w-x),sum=0;
            for(int dy=0;dy<rows;dy++)for(int dx=0;dx<cols;dx++)sum+=original[((y+dy)*w+x+dx)*3+c];
            int mean=sum/(rows*cols);
            for(int dy=0;dy<rows;dy++)for(int dx=0;dx<cols;dx++){int i=((y+dy)*w+x+dx)*3+c;int expected=Math.Max(0,Math.Min(255,(original[i]-mean)*2+mean));Check(sharp[i]==expected,"sharp edge/channel mismatch");}
        }
        radius=int.MaxValue;strength=int.MaxValue;YG_RH_Set(1,ref radius,ref strength);radius=0;strength=0;YG_RH_Set(1,ref radius,ref strength);Check(radius==10&&strength==100,"sharp bounds not clamped");
        radius=31;strength=100;YG_RH_Set(1,ref radius,ref strength);YG_Recover();YG_Ruihua2();Read(true,size);
        radius=-5;strength=-5;YG_RH_Set(1,ref radius,ref strength);YG_Recover();YG_Ruihua2();
        // 灰度 JPEG 由同工具链 cjpeg 从 PGM 生成，确保覆盖真正的单通道输入。
        string pgm=Path.Combine(dir,"gray.pgm"),gray=Path.Combine(dir,"gray.jpg");
        using(var f=File.Create(pgm)){byte[] header=System.Text.Encoding.ASCII.GetBytes("P5\n7 5\n255\n");f.Write(header,0,header.Length);for(int i=0;i<35;i++)f.WriteByte((byte)(i*5));}
        var start=new System.Diagnostics.ProcessStartInfo(args[2],"-outfile \""+gray+"\" \""+pgm+"\"");start.UseShellExecute=false;start.CreateNoWindow=true;
        using(var process=System.Diagnostics.Process.Start(start)){process.WaitForExit();Check(process.ExitCode==0,"gray fixture generation");}
        Check(YG_LoadImg(gray,ref w,ref h)==1,"gray load");byte[] grayPixels=Read(false,8*5);
        using(Bitmap b=new Bitmap(w,h,PixelFormat.Format8bppIndexed)){YuGuangBitmapBuffer.CopyToBitmap(b,1,YG_GetImgBufSafe);BitmapData d=b.LockBits(new Rectangle(0,0,w,h),ImageLockMode.ReadOnly,b.PixelFormat);try{for(int y=0;y<h;y++)for(int x=0;x<w;x++)Check(Marshal.ReadByte(d.Scan0,y*d.Stride+x)==grayPixels[y*8+x],"gray stride");}finally{b.UnlockBits(d);}}
        for(int n=3;n<args.Length;n++){
            Check(YG_LoadImg(args[n],ref w,ref h)==3,"customer load");using(Bitmap b=new Bitmap(w,h,PixelFormat.Format24bppRgb))using(Bitmap reference=new Bitmap(args[n])){YuGuangBitmapBuffer.CopyToBitmap(b,3,YG_GetImgBufSafe);for(int y=0;y<h;y+=100)for(int x=0;x<w;x+=100)Check(b.GetPixel(x,y)==reference.GetPixel(x,y),"customer sample mismatch");}
        }
        Console.WriteLine("PASS: "+checks+" checks; invalid/truncated/oversize, safe capacity, RGB/gray stride, recover, illumination, sharpening edges and parameters, customer samples.");
    }
}
