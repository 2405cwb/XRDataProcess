// YuGuang.cpp : Defines the entry point for the DLL application.
//

#include "stdafx.h"
#include <stdio.h>
#include <stdlib.h>
#include <jpeglib.h>
#include <setjmp.h>
#include <algorithm>
#include <cmath>

int m_mode = 0;
#define  MaxWidth 15756
#define  MaxHeight 8064
//BYTE    m_map1[256];
//BYTE    m_mm[8192*256];
//BYTE*   m_map2[8192];
//
//int     m_ld=0;             //亮度
//int     m_dbd=0;            //对比度
//float   m_zm[8192]={0};     //照明度
//int		m_tmpSumA[8192]={0};
int  picInfo = 1 ;	//cwb   picture passPassageway
#if 0
//20230218 cwb 扩大容量
unsigned char m_imgbuf[33554432];//8192*4096  //2168
unsigned char m_imgbufNew[33554432];//8192*4096
#endif
//unsigned char m_imgbuf[56604800];//10640*5320 
//unsigned char m_imgbufNew[56604800];//10640*5320 


BYTE    m_map1[256];
BYTE    m_mm[MaxWidth * 256];
BYTE*   m_map2[MaxWidth];

int     m_ld = 0;             //亮度
int     m_dbd = 0;            //对比度
float   m_zm[MaxWidth] = { 0 };     //照明度
int		m_tmpSumA[MaxWidth] = { 0 };
unsigned char m_imgbuf[MaxWidth*MaxHeight];//3*5252*2688
unsigned char m_imgbufNew[MaxWidth*MaxHeight];
BITMAPINFO *BI;
// 彩色数据紧密排列，灰度数据逐行四字节对齐；尺寸只在成功解码后生效。
int m_imageWidth = 0;
int m_imageStride = 0;
size_t m_imageBytes = 0;
int m_lastError = 0; // 1 参数，2 文件打开，3 JPEG 解码，4 尺寸，5 颜色空间
CRITICAL_SECTION m_imageLock;
struct YgLockGuard
{
    explicit YgLockGuard(CRITICAL_SECTION& lock) : m_lock(lock)
    {
        EnterCriticalSection(&m_lock);
    }
    ~YgLockGuard()
    {
        LeaveCriticalSection(&m_lock);
    }
    CRITICAL_SECTION& m_lock;
};
#define YG_GUARD YgLockGuard guard(m_imageLock)

extern "C" void YG_InitSynchronization()
{
    InitializeCriticalSection(&m_imageLock);
}

extern "C" void YG_DestroySynchronization()
{
    DeleteCriticalSection(&m_imageLock);
}


struct my_error_mgr {
	struct jpeg_error_mgr pub;
	jmp_buf setjmp_buffer;
};

typedef struct my_error_mgr *my_error_ptr;
METHODDEF(void)
	my_error_exit (j_common_ptr cinfo)
{
	my_error_ptr myerr = (my_error_ptr)cinfo->err;
	char buffer[JMSG_LENGTH_MAX];
	(*cinfo->err->format_message)(cinfo, buffer); // 获取错误消息
	// 通过加载状态向调用端报告错误，GUI 程序不依赖标准错误流。 // 输出到控制台
	longjmp(myerr->setjmp_buffer, 1);
}

static BITMAPINFO* BmpInfo()
{
	static BYTE buf[sizeof(BITMAPINFOHEADER)+256*sizeof(RGBQUAD)];
	static BITMAPINFO* info = 0;
	if(info!=0)
		return info;
	info = (BITMAPINFO*)buf;
	memset(buf,0,sizeof(buf));
	BITMAPINFOHEADER& H = info->bmiHeader;
	H.biSize = 40;
	H.biPlanes = 1;
	H.biBitCount = 8;
	RGBQUAD* Q = info->bmiColors;
	for(int i=256; --i>=0;)
	{
		Q[i].rgbBlue = Q[i].rgbGreen = Q[i].rgbRed = i;
		Q[i].rgbReserved = 0;
	}
	return info;
}
//单通道输出   测试
bool read_JPEG_file(const char* strImageName, unsigned char* image_buffer, int* destimgwidth, int* destimgheight)
{
    *destimgwidth = 0;
    *destimgheight = 0;
    m_imageWidth = 0;
    m_imageStride = 0;
    m_imageBytes = 0;
    picInfo = 0;
    m_lastError = 0;
    if (!strImageName || !*strImageName)
    {
        m_lastError = 1;
        return false;
    }
    FILE* infile = NULL;
    if (fopen_s(&infile, strImageName, "rb") != 0 || !infile)
    {
        m_lastError = 2;
        return false;
    }
    // 解码状态放在堆上，避免 longjmp 后使用值已改变的自动局部对象。
    jpeg_decompress_struct* cinfo = (jpeg_decompress_struct*)calloc(1, sizeof(jpeg_decompress_struct));
    if (!cinfo)
    {
        fclose(infile);
        m_lastError = 3;
        return false;
    }
    my_error_mgr jerr;
    cinfo->err = jpeg_std_error(&jerr.pub);
    jerr.pub.error_exit = my_error_exit;
    if (setjmp(jerr.setjmp_buffer))
    {
        if (cinfo->mem) jpeg_destroy_decompress(cinfo);
        free(cinfo);
        fclose(infile);
        m_lastError = 3;
        return false;
    }
    jpeg_create_decompress(cinfo);
    jpeg_stdio_src((j_decompress_ptr)cinfo, infile);
    jpeg_read_header(cinfo, TRUE);
    int channels = 0;
    if (cinfo->jpeg_color_space == JCS_GRAYSCALE)
        channels = 1;
    else if (cinfo->jpeg_color_space == JCS_RGB || cinfo->jpeg_color_space == JCS_YCbCr)
        channels = 3;
    else
        m_lastError = 5;
    const size_t width = cinfo->image_width;
    const size_t height = cinfo->image_height;
    const size_t aligned = (width + 3) / 4 * 4;
    // 宽度也受列映射数组限制。先检查，再解码，绝不让 JPEG 写出固定数组。
    if (!width || !height || width > MaxWidth || height > MaxHeight ||
        (channels && aligned * height * channels > sizeof(m_imgbuf)))
        m_lastError = 4;
    if (m_lastError)
    {
        jpeg_destroy_decompress(cinfo);
        free(cinfo);
        fclose(infile);
        return false;
    }
    cinfo->out_color_space = channels == 1 ? JCS_GRAYSCALE : JCS_RGB;
    jpeg_start_decompress(cinfo);
    const size_t stride = channels == 1 ? aligned : width * 3;
    memset(image_buffer, 0, stride * height);
    while (cinfo->output_scanline < cinfo->output_height)
    {
        JSAMPROW row = image_buffer + cinfo->output_scanline * stride;
        jpeg_read_scanlines(cinfo, &row, 1);
    }
    jpeg_finish_decompress(cinfo);
    // 截断 JPEG 常被 libjpeg 作为警告容错；导入时仍应明确拒绝不完整数据。
    bool complete = cinfo->err->num_warnings == 0;
    jpeg_destroy_decompress(cinfo);
    free(cinfo);
    fclose(infile);
    if (!complete)
    {
        m_lastError = 3;
        return false;
    }
    *destimgwidth = (int)width;
    *destimgheight = (int)height;
    m_imageWidth = (int)width;
    m_imageStride = (int)stride;
    m_imageBytes = stride * height;
    picInfo = channels;
    memcpy(m_imgbufNew, m_imgbuf, m_imageBytes);
    return true;
}

extern "C" __declspec(dllexport) void
YG_GetImgBuf(BYTE* destbits)
{
    YG_GUARD;
    // 保留旧 ABI；新调用端必须使用带容量参数的 Safe 接口。
    if (destbits && m_imageBytes) memcpy(destbits, m_imgbuf, m_imageBytes);
}
void init_bm()
{
	int i;
	static int ii = 0;
	if(ii!=0) return;
	ii = 1;

	for(i=256; --i>=0;)
		m_map1[i] = i;
	for(i= MaxWidth; --i>=0;)
	{  
		memcpy(m_mm+i*256,m_map1,256);
		m_map2[i] = m_mm+i*256;
	}

	//memset(m_imgbuf, 0, 33554432);
	memset(m_imgbuf, 0, MaxWidth*MaxHeight);

	BI = BmpInfo();
}

static inline double c2c_base(double zm,int c)
{
	double c0;
	c0 = (1+zm)*128;
	if(c0>128) return c;
	return c*130/(c0+10);
}

//描述：根据亮度、对比度、照明参数算出灰度映射关系
static void C2C_Gen(int ld,int dbd,double zm,BYTE* c2c)
{
	double k,b; int i,c;
	k = 1+dbd*0.1;
	b = (ld-5)*10;
	
	for(i=256; --i>=0;)
	{
		c = (int)(c2c_base(zm,i)*k+b);
		if(c>=256) c=255;
		if(c<0) c = 0;
		c2c[i] = c;
	}
}

extern "C" __declspec(dllexport) void
YG_SetPara(int ld,int dbd, int width)
{
    YG_GUARD;
    m_ld = (std::max)(-100, (std::min)(100, ld));
    m_dbd = (std::max)(-100, (std::min)(100, dbd));
    C2C_Gen(m_ld, m_dbd, 0, m_map1);
    // 填满实际图像列，避免 UI 旧的 4096 常量使宽图右侧使用过期参数。
    int count = m_imageWidth ? m_imageWidth : (std::max)(0, (std::min)(MaxWidth, width));
    for (int i = 0; i < count; ++i)
        C2C_Gen(m_ld, m_dbd, m_zm[i], m_mm + i * 256);
}

extern "C" __declspec(dllexport) void
YG_GetPara(int* ld,int* dbd)
{
    YG_GUARD;
    if (ld) *ld = m_ld;
    if (dbd) *dbd = m_dbd;
}

extern "C" __declspec(dllexport) int
YG_Mode(int mode)
{
    YG_GUARD;
    int previous = m_mode;
    m_mode = (mode == 1 || mode == 3) ? mode : 0;
    return previous;
}

static void _map(int n,BYTE* M,BYTE* B)
{
	if(M==0 || B==0)
		return;
	for(;--n>=0; ++B)
	{
		*B = M[*B];
	}
}

static void _map2(int n,BYTE* M,BYTE* B,int w)
{
	if(M==0 || B==0)
		return;
	for(;--n>=0; B+=w)
	{
		*B = M[*B];
	}
}

extern "C" __declspec(dllexport) void 
YG_Adjust(int w,int h,BYTE* bits)
{
    YG_GUARD;
    if (!bits || w <= 0 || w > MaxWidth || h <= 0 || h > MaxHeight) return;
    if (m_mode == 1) _map(w * h, m_map1, bits);
    else if (m_mode == 3)
        for (int i = 0; i < w; ++i) _map2(h, m_map2[i], bits + i, w);
}

extern "C" __declspec(dllexport) void 
	YG_Adjust2()
{
    YG_GUARD;
    if (!m_imageBytes || !(m_mode & 1)) return;
    for (int y = 0; y < BI->bmiHeader.biHeight; ++y)
    {
        BYTE* row = m_imgbufNew + y * m_imageStride;
        for (int x = 0; x < m_imageWidth; ++x)
        {
            BYTE* map = m_mode == 3 ? m_map2[x] : m_map1;
            for (int c = 0; c < picInfo; ++c)
                row[x * picInfo + c] = map[row[x * picInfo + c]];
        }
    }
}

extern "C" __declspec(dllexport) void 
	YG_Copy(int w,int h,BYTE* srcbits,BYTE* destbits)
{
    YG_GUARD;
    if (!srcbits || !destbits || w <= 0 || w > MaxWidth || h <= 0 || h > MaxHeight) return;
    memmove(destbits, srcbits, (size_t)w * h);
}

extern "C" __declspec(dllexport) void 
	YG_Recover()
{
    YG_GUARD;
    if (m_imageBytes) memcpy(m_imgbufNew, m_imgbuf, m_imageBytes);
}



//描述：获取照明分析参数
//参数：照明分析参数
extern "C" __declspec(dllexport) 
	void YG_ZmGet(float* zm, int width)
{
    YG_GUARD;
    if (!zm || width <= 0 || width > MaxWidth) return;
    memcpy(zm, m_zm, (size_t)width * sizeof(float));
}

extern "C" __declspec(dllexport) 
	void YG_GetImgBufNew(BYTE* destbits)
{
    YG_GUARD;
    if (destbits && m_imageBytes) memcpy(destbits, m_imgbufNew, m_imageBytes);
}

//描述：设置照明分析参数
//参数：照明分析参数
extern "C" __declspec(dllexport) 
	void YG_ZmSet(float* zm, int width)
{
    YG_GUARD;
    if (!zm || width <= 0 || width > MaxWidth) return;
    for (int i = 0; i < width; ++i)
        m_zm[i] = std::isfinite(zm[i]) ? (std::max)(-1.0f, (std::min)(1.0f, zm[i])) : 0.0f;
}

//描述：加这个函数防止360判本dll有毒
extern "C" __declspec(dllexport) 
	void Fuck360(BYTE* B)
{
}

////描述：从图像获取照明分析参数
////参数：图像的首地址
//extern "C" __declspec(dllexport) 
//	void YG_ZmGen(BYTE* B, int width, int height)
//{
//	if(B==NULL) return;
//
//    int i; 
//	double v;
//    memset(m_tmpSumA, 0, width*sizeof(int));
//
//    for(i=width*height; --i>=0;)
//    {
//        m_tmpSumA[i%width] += B[i];
//    }
//    for(i=width; --i>=0;)
//    {
//        v = (double)(m_tmpSumA[i])/height;
//        v = (v-128)/128;
//        m_zm[i] = (float)v;
//    }
//}

//描述：从图像获取照明分析参数
//参数：图像的首地址
extern "C" __declspec(dllexport) 
	void YG_ZmGen()
{
    YG_GUARD;
    if (!m_imageBytes) return;
    for (int x = 0; x < m_imageWidth; ++x)
    {
        double sum = 0;
        for (int y = 0; y < BI->bmiHeader.biHeight; ++y)
        {
            const BYTE* pixel = m_imgbuf + y * m_imageStride + x * picInfo;
            sum += picInfo == 1 ? pixel[0] : (299 * pixel[0] + 587 * pixel[1] + 114 * pixel[2]) / 1000.0;
        }
        m_zm[x] = (float)((sum / BI->bmiHeader.biHeight - 128) / 128);
    }
}

extern "C" __declspec(dllexport) int YG_LoadImg(const char* fpath, int* imgw, int* imgh)
{
    YG_GUARD;
    BI->bmiHeader.biWidth = 0;
    BI->bmiHeader.biHeight = 0;
    m_imageWidth = 0;
    m_imageStride = 0;
    m_imageBytes = 0;
    picInfo = 0;
    if (!imgw || !imgh)
    {
        m_lastError = 1;
        return 0;
    }
    if (!read_JPEG_file(fpath, m_imgbuf, imgw, imgh)) return 0;
    BI->bmiHeader.biWidth = *imgw;
    BI->bmiHeader.biHeight = *imgh;
    // 项目/图片切换后不沿用上一张图像的照明曲线。
    memset(m_zm, 0, sizeof(m_zm));
    YG_SetPara(m_ld, m_dbd, m_imageWidth);
    return picInfo;
}

extern "C" __declspec(dllexport) void YG_PaintImg(HWND hmain)
{
    YG_GUARD;
    if (!hmain || !m_imageBytes) return;
    RECT rc;
    if (!GetClientRect(hmain, &rc)) return;
    BITMAPINFO colorInfo = {};
    const BITMAPINFO* info = BI;
    const BYTE* pixels = m_imgbuf;
    BYTE* colorPixels = NULL;
    if (picInfo == 3)
    {
        // GDI 使用 BGR 和按字节对齐的行宽，不能直接绘制紧密 RGB 缓冲区。
        const int stride = (m_imageWidth * 3 + 3) / 4 * 4;
        const size_t colorBytes = (size_t)stride * BI->bmiHeader.biHeight;
        colorPixels = (BYTE*)HeapAlloc(GetProcessHeap(), HEAP_ZERO_MEMORY, colorBytes);
        if (!colorPixels) return;
        for (int y = 0; y < BI->bmiHeader.biHeight; ++y)
            for (int x = 0; x < m_imageWidth; ++x)
                for (int c = 0; c < 3; ++c)
                    colorPixels[y * stride + x * 3 + c] = m_imgbuf[y * m_imageStride + x * 3 + 2 - c];
        colorInfo.bmiHeader = BI->bmiHeader;
        colorInfo.bmiHeader.biBitCount = 24;
        pixels = colorPixels;
        info = &colorInfo;
    }
    HDC hdc = GetDC(hmain);
    if (!hdc)
    {
        if (colorPixels) HeapFree(GetProcessHeap(), 0, colorPixels);
        return;
    }
    SetStretchBltMode(hdc, HALFTONE);
    StretchDIBits(hdc, 0, 0, rc.right, rc.bottom, 0, BI->bmiHeader.biHeight,
        m_imageWidth, -BI->bmiHeader.biHeight, pixels, info, DIB_RGB_COLORS, SRCCOPY);
    ReleaseDC(hmain, hdc);
    if (colorPixels) HeapFree(GetProcessHeap(), 0, colorPixels);
}
/////////////////////// 以下是图像蜕化的代码 /////////////////////// 

#include <algorithm>
#include <numeric>

int m_rh=0;  //是否支持锐化
int m_rh_r=0;   //锐化半径
int m_rh_d=0;   //锐化度

extern "C" __declspec(dllexport) int
YG_RH_Set(int rh,int* pr,int* pd)
{
    YG_GUARD;
    int previous = m_rh;
    if (!pr || !pd) return previous;
    int radius = m_rh_r, strength = m_rh_d;
    m_rh = rh ? 1 : 0;
    // 半径是 2 的指数，只允许 1..10（2..1024 像素），0 表示关闭。
    m_rh_r = (std::max)(0, (std::min)(10, *pr));
    m_rh_d = (std::max)(0, (std::min)(100, *pd));
    *pr = radius;
    *pd = strength;
    return previous;
}

// 块平均锐化：边缘不足一个块时使用实际像素数，颜色通道独立计算。
void SharpenPixels(BYTE* bits, int width, int height, int stride, int channels)
{
    if (!bits || !m_rh || m_rh_r <= 0 || m_rh_r > 10 || m_rh_d <= 0) return;
    const int radius = 1 << m_rh_r;
    for (int y = 0; y < height; y += radius)
    {
        const int rows = (std::min)(radius, height - y);
        for (int x = 0; x < width; x += radius)
        {
            const int columns = (std::min)(radius, width - x);
            for (int c = 0; c < channels; ++c)
            {
                unsigned long long sum = 0;
                for (int dy = 0; dy < rows; ++dy)
                    for (int dx = 0; dx < columns; ++dx)
                        sum += bits[(y + dy) * stride + (x + dx) * channels + c];
                const int average = (int)(sum / (rows * columns));
                for (int dy = 0; dy < rows; ++dy)
                    for (int dx = 0; dx < columns; ++dx)
                    {
                        BYTE& value = bits[(y + dy) * stride + (x + dx) * channels + c];
                        int adjusted = (value - average) * (4 + m_rh_d) / 4 + average;
                        value = (BYTE)(std::max)(0, (std::min)(255, adjusted));
                    }
            }
        }
    }
}
extern "C" __declspec(dllexport) void YG_Ruihua(int w, int h, BYTE* bits)
{
    YG_GUARD;
    if (w <= 0 || w > MaxWidth || h <= 0 || h > MaxHeight) return;
    SharpenPixels(bits, w, h, w, 1);
}
extern "C" __declspec(dllexport) void YG_Ruihua2()
{
    YG_GUARD;
    if (m_imageBytes)
        SharpenPixels(m_imgbufNew, m_imageWidth, BI->bmiHeader.biHeight, m_imageStride, picInfo);
}

// 目标容量由托管端传入，失败时不写任何字节。
extern "C" __declspec(dllexport) int YG_GetImgBufSafe(BYTE* destbits, int capacity)
{
    YG_GUARD;
    if (!destbits || !m_imageBytes || capacity < 0 || (size_t)capacity < m_imageBytes) return 0;
    memcpy(destbits, m_imgbuf, m_imageBytes);
    return 1;
}
extern "C" __declspec(dllexport) int YG_GetImgBufNewSafe(BYTE* destbits, int capacity)
{
    YG_GUARD;
    if (!destbits || !m_imageBytes || capacity < 0 || (size_t)capacity < m_imageBytes) return 0;
    memcpy(destbits, m_imgbufNew, m_imageBytes);
    return 1;
}
extern "C" __declspec(dllexport) int YG_GetLastErrorCode()
{
    YG_GUARD;
    return m_lastError;
}
