using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace HNRoadFormatConverter.Entitys
{
    public struct PicAndMile
    {
        /// <summary>
        /// 原始图片
        /// </summary>
        public string PicPath { get; set; }

        /// <summary>仅线阵路面图携带有效区域，前方图像和普通工程为 null。</summary>
        public Services.ImageProcessing.RoadImageCropOptions RoadCrop { get; set; }

        /// <summary>路面图所属二三维工程的镜像设置，前方图为 null。</summary>
        public Services.ImageProcessing.RoadImageMirrorOptions RoadMirror { get; set; }

        /// <summary>
        /// 结果图片名称
        /// </summary>
        public string ResultPicName { get; set; }


        public void updateResultPicName(string name)
        {
            this.ResultPicName = name;
        }
        /// <summary>
        /// 原始对应文本
        /// </summary>
        public string sourceTxt { get; set; }

        /// <summary>
        /// 转换后文本
        /// </summary>
        public string ResultTxt { get; set; } 
        public int Mile { get; set; }

        /// <summary>
        /// 校桩前相对桩号，按工程起点从0开始和图像采集间隔累计。
        /// </summary>
        public int BeforeCalibrationMile { get; set; }

        /// <summary>
        /// 校桩后相对桩号，由 Road2Mile.txt 或 Street2Mile.txt 的绝对桩号换算得到。
        /// </summary>
        public int AfterCalibrationMile { get; set; }

    }
}
