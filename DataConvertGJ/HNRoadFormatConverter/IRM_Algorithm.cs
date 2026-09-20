using HNRoadFormatConverter.Properties;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Media.Animation;

namespace HNRoadFormatConverter
{
    public static class IRM_Algorithm
    {
        private static double[,] ST100 = new double[4, 4]
{
    { 0.9994014, 0.004442351, 0.0002188854, 5.72179E-05 },
    { -0.2570548, 0.975036, 0.007966216, 0.02458427 },
    { 0.003960378, 0.0003814527, 0.9548048, 0.004055587 },
    { 1.687312, 0.1638951, -19.34264, 0.7948701 }
};
        private static double[] PR100 = new double[4] { 0.0003793992, 0.2490886, 0.04123478, 17.65532 };



        private static double[,] ST250 = new double[4, 4]
{
    { 0.9966071, 0.01091514, -0.002083274, 0.0003190145 },
    { -0.5563044, 0.9438768, -0.8324718, 0.05064701 },
    { 0.02153176, 0.002126763, 0.7508714, 0.008221888 },
    { 3.335013, 0.3376467, -39.12762, 0.4347564 }
};
        private static double[] PR250 = new double[4] { 0.005476107, 1.388776, 0.2275968, 35.79262 };

        /// <summary>
        /// 
        /// </summary>
        /// <param name="fpath"></param>
        /// <param name="fname"></param>
        /// <param name="side">0 左 1右</param>
        /// <param name="Count"></param>
        /// <param name="spacing"></param>
        public static List<double> WorkBankIRIAlgo_withSpeed(string fpath, string outPath,int side, int Count,double spacing)
        {
             
            string sideStr = side == 0 ? "L" : "R";
            int iriSideIndex = side == 0 ? 1 : 2;
            int length = Count;

            Count = (int)(Count / spacing);
            List<double> Points = new List<double>();
 
            double DeltLen = spacing;

            //加载抽样后的路面纵断面值
            string[] sdata = File.ReadAllLines(fpath);
            sdata = sdata.Skip(1).ToArray(); // 移除第一行并重新赋值 

            int qplusenum = Convert.ToInt32(DeltLen / spacing);//250mm内有多少个编码器脉冲
            int len = sdata.Length; 
            double[] oridata = new double[len];
           


            string[] s;
            for (int i = 0; i < len; i++)
            {
                s = sdata[i].Split(',');
                if (s.Length > 3)
                {
                    try
                    {
                        oridata[i] = double.Parse(s[iriSideIndex]);
                         
                    }
                    catch (System.Exception)
                    {
                        if (i > 1)
                        {
                            oridata[i] = oridata[i - 1] * 2 - oridata[i - 2];
                           

                        }
                    }
                }
            }
            double[] Src = new double[(len + qplusenum - 1) / qplusenum];
            int[] SrcTime = new int[Src.Length]; // 新增：抽样后的时间数据

            for (int i = 0, j = 0; i < len; i += qplusenum, ++j)
            {
                Src[j] = oridata[i];
              
            }

            float DX = (float)DeltLen;
            double[,] ST = ST250;
            double[] PR = PR250;

            if ((int)(DX * 1000f) == 100)
            {
                ST = ST100;
                PR = PR100;
            }

            return CalculateIriLikeTwoDimensional(Src, DeltLen, Count, ST, PR);


        }



        public static List<double> WorkBankIRIAlgo_withSpeed(List<string> datas, int side, int Count, double spacing)
        {

            string sideStr = side == 0 ? "L" : "R";
            int iriSideIndex = side == 0 ? 1 : 2;
            int length = Count;

            Count = (int)(Count / spacing);
            List<double> Points = new List<double>();

            double DeltLen = spacing;

            //加载抽样后的路面纵断面值
            string[] sdata = datas.ToArray();
           

            int qplusenum = Convert.ToInt32(DeltLen / 0.1);//250mm内有多少个编码器脉冲
            int len = sdata.Length;
            double[] oridata = new double[len];



            string[] s;
            for (int i = 0; i < len; i++)
            {
                s = sdata[i].Split(',');
                if (s.Length > 3)
                {
                    try
                    {
                        oridata[i] = double.Parse(s[iriSideIndex]);

                    }
                    catch (System.Exception)
                    {
                        if (i > 1)
                        {
                            oridata[i] = oridata[i - 1] * 2 - oridata[i - 2];


                        }
                    }
                }
            }
            double[] Src = new double[(len + qplusenum - 1) / qplusenum];
            int[] SrcTime = new int[Src.Length]; // 新增：抽样后的时间数据

            for (int i = 0, j = 0; i < len; i += qplusenum, ++j)
            {
                Src[j] = oridata[i];

            }

            float DX = (float)DeltLen;
            double[,] ST = ST250;
            double[] PR = PR250;

            if ((int)(DX * 1000f) == 100)
            {
                ST = ST100;
                PR = PR100;
            }

            return CalculateIriLikeTwoDimensional(Src, DeltLen, Count, ST, PR);


        }

        /// <summary>
        /// 与二维软件 MyIRIMTD_new.GenerateIRI_NEW 保持同一计算口径。
        /// 0.1 m 采样使用 0.3 m 跨度坡度，并在 10 m 边界先结算前段。
        /// </summary>
        private static List<double> CalculateIriLikeTwoDimensional(
            double[] source,
            double deltaLength,
            int pointsPerSegment,
            double[,] stateMatrix,
            double[] inputMatrix)
        {
            List<double> result = new List<double>();
            int slopeStep = Math.Abs(deltaLength - 0.1) < 0.000001 ? 3 : 1;
            if (source == null || source.Length <= slopeStep || pointsPerSegment <= 0)
            {
                return result;
            }

            int initializeIndex = (int)Math.Round(11.0 / deltaLength);
            initializeIndex = Math.Min(initializeIndex, source.Length - 1);
            double initialSlope = (source[initializeIndex] - source[0]) / 11.0;
            double[] oldState = new double[4] { initialSlope, 0.0, initialSlope, 0.0 };
            double sum = 0.0;
            int count = 0;

            for (int index = slopeStep; index < source.Length; ++index)
            {
                // 二维软件在边界点计算前先输出已累计的前一段。
                if (index % pointsPerSegment == 0 && count > 0)
                {
                    result.Add(sum / count);
                    sum = 0.0;
                    count = 0;
                }

                double slopeDistance = slopeStep * deltaLength;
                double ysu = (source[index] - source[index - slopeStep]) / slopeDistance;
                double[] state = new double[4];
                for (int row = 0; row < 4; ++row)
                {
                    state[row] = inputMatrix[row] * ysu;
                    for (int column = 0; column < 4; ++column)
                    {
                        state[row] += stateMatrix[row, column] * oldState[column];
                    }
                }

                sum += Math.Abs(state[0] - state[2]);
                ++count;
                oldState = state;
            }

            if (count > 0)
            {
                result.Add(sum / count);
            }
            return result;
        }
    }
}
