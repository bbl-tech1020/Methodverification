from report.models import *
import xlrd
import numpy as np
import pandas as pd
from icecream import ic

import re
def parse_superscript_and_subscript(text):
    # 匹配“前一个字符加上'(上标)'或'(下标)'”的模式
    pattern = re.compile(r'(\w)(\(上标\)|\(下标\))')
    # 替换匹配的文本，将前一个字符转换为HTML上标或下标格式
    def replace_func(match):
        if match.group(2) == '(上标)':
            return f'<sup>{match.group(1)}</sup>'
        elif match.group(2) == '(下标)':
            return f'<sub>{match.group(1)}</sub>'
    
    return pattern.sub(replace_func, text)
# 创建一个新的函数，用于处理列表中的每个字符串
def process_list_with_superscripts_and_subscripts(texts):
    # 对列表中的每个字符串应用上下标处理
    return [parse_superscript_and_subscript(text) for text in texts]

def related_OtherSetup(InstrumentNum,Project,id):

    VerifyTime = ReportInfo.objects.get(id=id).verifytime
    VerifyTime = str(VerifyTime).replace("-","")

    try:
        OtherSetupTable = OtherSetup.objects.get(InstrumentNum=InstrumentNum,Project=Project)
    except:
        OtherSetupTable = OtherSetup.objects.get(InstrumentNum=InstrumentNum,Project=Project,Upload__contains=VerifyTime)

    file = OtherSetupTable.Upload
    data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
    file_data = data.sheets()[0]
    nrows = file_data.nrows
    ncols = file_data.ncols

    # 1 文字内容抓取

    # 验证指标参数设置
    IntraP_RowIndex=0 # 重复性精密度
    InterP_RowIndex=0 # 中间精密度
    PT_RowIndex=0 # PT
    Recycle_RowIndex=0 # 加标回收率
    LOQ_RowIndex=0 # LOQ
    LOD_RowIndex=0 # LOD
    CRR_RowIndex=0 # 稀释倍数
    MS_RowIndex=0 # 基质特异性
    MatrixEffect_RowIndex=0 # 基质效应
    Carryover_RowIndex=0 # 携带效应
    HandleStability_RowIndex=0 # 样品处理后稳定性
    StoreStability_RowIndex=0 # 样品储存稳定性
    ReferenceInterval_RowIndex=0 # 参考区间
    KeepSamplesForReview_RowIndex=0 # 留样复查

    # 仪器条件参数设置
    ZPMethodTexts_RowIndex = 0 # 质谱方法描述性内容
    YXMethodTexts_RowIndex = 0 # 液相方法描述性内容
    Column_RowIndex = 0 # 色谱柱
    InstrumentModel_RowIndex = 0 # 仪器型号

    DetectionEquipmentTexts_RowIndex = 0 # 检测设备描述性内容
    AuxiliaryEquipmentTexts_RowIndex = 0 # 辅助设备描述性内容

    ReagentsTexts_RowIndex = 0 # 主要试剂描述性内容
    ConsumablesTexts_RowIndex = 0 # 主要耗材描述性内容

    SamplePrepareTexts_RowIndex = 0 # 样品处理描述性内容

    # 其他参数设置
    OtherParameter_RowIndex=0

    for i in range(nrows):

        # 验证指标参数设置
        if "重复性精密度" in str(file_data.row_values(i)[0]):
            IntraP_RowIndex=i

        if "中间精密度" in str(file_data.row_values(i)[0]):
            InterP_RowIndex=i

        if "3  PT" in str(file_data.row_values(i)[0]):
            PT_RowIndex=i

        if "加标回收率" in str(file_data.row_values(i)[0]):
            Recycle_RowIndex=i

        if "方法定量限与线性范围" in str(file_data.row_values(i)[0]):
            LOQ_RowIndex=i

        if "方法检出限" in str(file_data.row_values(i)[0]):
            LOD_RowIndex=i

        if "临床可报告范围" in str(file_data.row_values(i)[0]):
            CRR_RowIndex=i

        if "基质特异性" in str(file_data.row_values(i)[0]):
            MS_RowIndex=i

        if "基质效应" in str(file_data.row_values(i)[0]):
            MatrixEffect_RowIndex=i
            
        if "携带效应" in str(file_data.row_values(i)[0]):
            Carryover_RowIndex=i

        if "样品处理后稳定性" in str(file_data.row_values(i)[0]):
            HandleStability_RowIndex=i

        if "样品储存稳定性" in str(file_data.row_values(i)[0]):
            StoreStability_RowIndex=i

        if "参考区间" in str(file_data.row_values(i)[0]):
            ReferenceInterval_RowIndex=i
        
        if "留样复查" in str(file_data.row_values(i)[0]):
            KeepSamplesForReview_RowIndex=i

        # 仪器条件参数设置
        if "质谱方法描述性内容" in str(file_data.row_values(i)[0]):
            ZPMethodTexts_RowIndex=i

        if "液相方法描述性内容" in str(file_data.row_values(i)[0]):
            YXMethodTexts_RowIndex=i

        if "色谱柱" in str(file_data.row_values(i)[0]):
            Column_RowIndex=i

        if "仪器型号" in str(file_data.row_values(i)[0]):
            InstrumentModel_RowIndex=i

        if "检测设备描述性内容" in str(file_data.row_values(i)[0]):
            DetectionEquipmentTexts_RowIndex=i

        if "辅助设备描述性内容" in str(file_data.row_values(i)[0]):
            AuxiliaryEquipmentTexts_RowIndex=i

        if "主要试剂描述性内容" in str(file_data.row_values(i)[0]):
            ReagentsTexts_RowIndex=i

        if "主要耗材描述性内容" in str(file_data.row_values(i)[0]):
            ConsumablesTexts_RowIndex=i

        if "样品处理描述性内容" in str(file_data.row_values(i)[0]):
            SamplePrepareTexts_RowIndex=i

        # 其他参数设置
        if "其他参数设置" in str(file_data.row_values(i)[0]):
            OtherParameter_RowIndex=i

    # 1 重复性精密度相关数据
    IntraP_MinSampleNum=int(file_data.row_values(IntraP_RowIndex+1)[1]) # 所需最小样本数
    IntraP_MaxCV=file_data.row_values(IntraP_RowIndex+2)[1] # 最大允许CV
    IntraP_Texts=file_data.row_values(IntraP_RowIndex+3)[1].splitlines() # 描述性内容
    IntraP_Texts = process_list_with_superscripts_and_subscripts(IntraP_Texts)

    # 2 中间精密度相关数据
    InterP_MinSampleNum=file_data.row_values(InterP_RowIndex+1)[1] # 所需最小样本数
    InterP_MaxCV=file_data.row_values(InterP_RowIndex+2)[1] # 最大允许CV
    InterP_Texts=file_data.row_values(InterP_RowIndex+3)[1].splitlines() # 描述性内容
    InterP_Texts = process_list_with_superscripts_and_subscripts(InterP_Texts)

    # 3 PT相关数据
    PT_MinSampleNum=file_data.row_values(PT_RowIndex+1)[1] # 所需最小样本数
    PT_MaxCV=file_data.row_values(PT_RowIndex+2)[1] # 最大允许CV
    PT_Texts=file_data.row_values(PT_RowIndex+3)[1].splitlines() # 描述性内容
    PT_Texts = process_list_with_superscripts_and_subscripts(PT_Texts)

    # 4 加标回收率相关数据
    Recycle_Min=file_data.row_values(Recycle_RowIndex+1)[1] # 回收率下限
    Recycle_Max=file_data.row_values(Recycle_RowIndex+2)[1] # 回收率上限
    Recycle_Texts=file_data.row_values(Recycle_RowIndex+3)[1].splitlines() # 描述性内容
    Recycle_Texts = process_list_with_superscripts_and_subscripts(Recycle_Texts)

    # 留样复查描述性内容
    try:
        KeepSamplesForReview_Texts=file_data.row_values(KeepSamplesForReview_RowIndex+2)[1].splitlines() # 描述性内容
        KeepSamplesForReview_Texts = process_list_with_superscripts_and_subscripts(KeepSamplesForReview_Texts)
    except:
        KeepSamplesForReview_Texts = ''

    # 5 LOQ相关数据
    LOQ_Min=file_data.row_values(LOQ_RowIndex+1)[1] # 回收率下限
    LOQ_Max=file_data.row_values(LOQ_RowIndex+2)[1] # 回收率上限
    LOQ_MaxCV=file_data.row_values(LOQ_RowIndex+2)[1] # 最大允许CV
    LOQ_Texts=file_data.row_values(LOQ_RowIndex+4)[1].splitlines() # 描述性内容
    LOQ_Texts = process_list_with_superscripts_and_subscripts(LOQ_Texts)

    # 6 LOD相关数据
    LOD_Texts=file_data.row_values(LOD_RowIndex+1)[1].splitlines() # 描述性内容
    LOD_Texts = process_list_with_superscripts_and_subscripts(LOD_Texts)

    # 7 临床可报告范围相关数据
    CRR_Min=file_data.row_values(CRR_RowIndex+1)[1] # 回收率下限
    CRR_Max=file_data.row_values(CRR_RowIndex+2)[1] # 回收率上限
    CRR_Texts=file_data.row_values(CRR_RowIndex+3)[1].splitlines() # 描述性内容
    CRR_Texts = process_list_with_superscripts_and_subscripts(CRR_Texts)

    # 8 基质特异性相关数据
    MS_Texts=file_data.row_values(MS_RowIndex+1)[1].splitlines() # 描述性内容
    MS_Texts = process_list_with_superscripts_and_subscripts(MS_Texts)

    # 9 基质效应相关数据
    MatrixEffect_MaxBias=file_data.row_values(MatrixEffect_RowIndex+1)[1] # 最大允许偏差
    MatrixEffect_Texts=file_data.row_values(MatrixEffect_RowIndex+2)[1].splitlines() # 描述性内容
    MatrixEffect_Texts = process_list_with_superscripts_and_subscripts(MatrixEffect_Texts)

    # 10 携带效应相关数据
    Carryover_Accept=file_data.row_values(Carryover_RowIndex+1)[1] # 最大允许偏差
    Carryover_Texts=file_data.row_values(Carryover_RowIndex+2)[1].splitlines() # 描述性内容
    Carryover_Texts = process_list_with_superscripts_and_subscripts(Carryover_Texts)

    # 11 样品处理后稳定性相关数据
    HandleStability_Min=file_data.row_values(HandleStability_RowIndex+1)[1] # 回收率下限
    HandleStability_Max=file_data.row_values(HandleStability_RowIndex+2)[1] # 回收率上限
    HandleStability_Texts=file_data.row_values(HandleStability_RowIndex+3)[1].splitlines() # 描述性内容
    HandleStability_Texts = process_list_with_superscripts_and_subscripts(HandleStability_Texts)

    # 12 样品储存稳定性相关数据
    StoreStability_Min=file_data.row_values(StoreStability_RowIndex+1)[1] # 回收率下限
    StoreStability_Max=file_data.row_values(StoreStability_RowIndex+2)[1] # 回收率上限
    StoreStability_Texts=file_data.row_values(StoreStability_RowIndex+3)[1].splitlines() # 描述性内容
    StoreStability_Texts = process_list_with_superscripts_and_subscripts(StoreStability_Texts)

    # 13 参考区间相关数据
    ReferenceInterval_Min=file_data.row_values(ReferenceInterval_RowIndex+1)[1] # 回收率下限
    ReferenceInterval_Max=file_data.row_values(ReferenceInterval_RowIndex+2)[1] # 回收率上限
    ReferenceInterval_Texts=file_data.row_values(ReferenceInterval_RowIndex+3)[1].splitlines() # 描述性内容
    ReferenceInterval_Texts = process_list_with_superscripts_and_subscripts(ReferenceInterval_Texts)

    # 仪器条件参数设置相关数据
    ZPMethodTexts = file_data.row_values(ZPMethodTexts_RowIndex)[1].splitlines() # 质谱方法描述性内容
    YXMethodTexts = file_data.row_values(YXMethodTexts_RowIndex)[1].splitlines() # 液相方法描述性内容
    Column = file_data.row_values(Column_RowIndex)[1] # 色谱柱
    InstrumentModel = file_data.row_values(InstrumentModel_RowIndex)[1] # 仪器型号

    DetectionEquipmentTexts = file_data.row_values(DetectionEquipmentTexts_RowIndex)[1].splitlines() # 检测设备
    AuxiliaryEquipmentTexts = file_data.row_values(AuxiliaryEquipmentTexts_RowIndex)[1].splitlines() # 辅助设备

    ReagentsTexts = file_data.row_values(ReagentsTexts_RowIndex)[1].splitlines() # 主要试剂
    ConsumablesTexts = file_data.row_values(ConsumablesTexts_RowIndex)[1].splitlines() # 主要耗材

    SamplePrepareTexts = file_data.row_values(SamplePrepareTexts_RowIndex)[1].splitlines() # 样品处理

    # 其他参数设置相关数据
    ChineseTitle = file_data.row_values(OtherParameter_RowIndex+1)[1] # 中文标题
    EnglishTitle = file_data.row_values(OtherParameter_RowIndex+2)[1]  # 英文标题
    Unit = file_data.row_values(OtherParameter_RowIndex+3)[1]  # 单位
    Digits = int(file_data.row_values(OtherParameter_RowIndex+4)[1])  # 有效位数

    # 设置上标或下标
    ZPMethodTexts = process_list_with_superscripts_and_subscripts(ZPMethodTexts)
    YXMethodTexts = process_list_with_superscripts_and_subscripts(YXMethodTexts)
    Column = parse_superscript_and_subscript(Column)
    InstrumentModel = parse_superscript_and_subscript(InstrumentModel)
    DetectionEquipmentTexts = process_list_with_superscripts_and_subscripts(DetectionEquipmentTexts)
    AuxiliaryEquipmentTexts = process_list_with_superscripts_and_subscripts(AuxiliaryEquipmentTexts)
    ReagentsTexts = process_list_with_superscripts_and_subscripts(ReagentsTexts)
    ConsumablesTexts = process_list_with_superscripts_and_subscripts(ConsumablesTexts)
    SamplePrepareTexts = process_list_with_superscripts_and_subscripts(SamplePrepareTexts)
    ChineseTitle = parse_superscript_and_subscript(ChineseTitle).splitlines()[0]
    EnglishTitle = parse_superscript_and_subscript(EnglishTitle).splitlines()[0]

    try:
        CompoundsNum = int(file_data.row_values(OtherParameter_RowIndex+5)[1]) # 化合物个数
    except:
        CompoundsNum = file_data.row_values(OtherParameter_RowIndex+5)[1]

    Protocol_ID1 = file_data.row_values(OtherParameter_RowIndex+6)[1]  # Protocol_ID1
    Protocol_ID2 = file_data.row_values(OtherParameter_RowIndex+7)[1]  # Protocol_ID2

    # 2 表格内容抓取
    PTAccept_RowIndex=0 # PT可接受标准
    ZPMethod_RowIndex=0 # 质谱方法
    YXMethod_RowIndex=0 # 液相方法
    YXMethod2_RowIndex=0 # 液相方法2
    Reagents_RowIndex=0 # 主要试剂表格
    
    PTAccept_Dict={"norm":[],"LOQ":[],"Units":[],"Digits":[],"Range1":[],"Standard1":[],"Range2":[],"Standard2":[]}
    ZPMethod_Dict={}
    YXMethod_Dict={}
    YXMethod2_Dict={}
    Reagents_Dict={}
    KeepSamplesForReview_Dict={"疾病简称":[],"化合物名称":[],"建议与解释":[]}

    for i in range(nrows):
        if "可接受标准及其他" in str(file_data.row_values(i)[0]):
            PTAccept_RowIndex=i
        if "质谱方法（首行输入列名）" in str(file_data.row_values(i)[0]):
            ZPMethod_RowIndex=i
        if "3 液相方法" in str(file_data.row_values(i)[0]):
            YXMethod_RowIndex=i
        if "液相方法2(双系统仪器填写)" in str(file_data.row_values(i)[0]):
            YXMethod2_RowIndex=i
        if "主要试剂表格" in str(file_data.row_values(i)[0]):
            Reagents_RowIndex=i
    
    # PTAccept_Dict内容抓取
    for j in range(PTAccept_RowIndex+2,Recycle_RowIndex-2):
        PTAccept_Dict['norm'].append(file_data.row_values(j)[0])
        PTAccept_Dict['LOQ'].append(file_data.row_values(j)[1])
        PTAccept_Dict['Units'].append(file_data.row_values(j)[2])
        try:
            PTAccept_Dict['Digits'].append(int(file_data.row_values(j)[3]))
        except:
            PTAccept_Dict['Digits'].append(file_data.row_values(j)[3])
        PTAccept_Dict['Range1'].append(file_data.row_values(j)[4])
        PTAccept_Dict['Standard1'].append(file_data.row_values(j)[5])
        PTAccept_Dict['Range2'].append(file_data.row_values(j)[6])
        PTAccept_Dict['Standard2'].append(file_data.row_values(j)[7])

    Unitlist = PTAccept_Dict[list(PTAccept_Dict)[2]]

    # KeepSamplesForReview_Dict内容抓取
    if KeepSamplesForReview_RowIndex!=0:
        for j in range(KeepSamplesForReview_RowIndex+2,ZPMethod_RowIndex-3):
            KeepSamplesForReview_Dict['疾病简称'].append(file_data.row_values(j)[0])
            KeepSamplesForReview_Dict['化合物名称'].append(file_data.row_values(j)[1])
            KeepSamplesForReview_Dict['建议与解释'].append(file_data.row_values(j)[2])

    # ZPMethod_Dict内容抓取
    for j in range(ncols):
        if file_data.row_values(ZPMethod_RowIndex+1)[j]!='':
            ZPMethod_Dict[file_data.row_values(ZPMethod_RowIndex+1)[j]]=[]
            for k in range(ZPMethod_RowIndex+2,ZPMethodTexts_RowIndex-2):
                ic(file_data.row_values(k)[j])
                ZPMethod_Dict[file_data.row_values(ZPMethod_RowIndex+1)[j]].append(str(file_data.row_values(k)[j]))


    # YXMethod_Dict内容抓取
    for j in range(ncols):
        if file_data.row_values(YXMethod_RowIndex+1)[j]!='':
            YXMethod_Dict[file_data.row_values(YXMethod_RowIndex+1)[j]]=[]
            for k in range(YXMethod_RowIndex+2,YXMethod2_RowIndex-2):
                YXMethod_Dict[file_data.row_values(YXMethod_RowIndex+1)[j]].append(str(file_data.row_values(k)[j]))
    
    ic(YXMethod_Dict)

    # YXMethod2_Dict内容抓取
    for j in range(ncols):
        if file_data.row_values(YXMethod2_RowIndex+1)[j]!='':
            YXMethod2_Dict[file_data.row_values(YXMethod2_RowIndex+1)[j]]=[]
            for k in range(YXMethod2_RowIndex+2,YXMethodTexts_RowIndex-2):
                YXMethod2_Dict[file_data.row_values(YXMethod2_RowIndex+1)[j]].append(str(file_data.row_values(k)[j]))

    # Reagents_Dict内容抓取
    for j in range(ncols):
        if file_data.row_values(Reagents_RowIndex+1)[j]!='':
            Reagents_Dict[file_data.row_values(Reagents_RowIndex+1)[j]]=[]
            for k in range(Reagents_RowIndex+2,ReagentsTexts_RowIndex-2):
                Reagents_Dict[file_data.row_values(Reagents_RowIndex+1)[j]].append(str(file_data.row_values(k)[j]))


    AdminInfo_dict={ # 验证指标参数设置相关数据
                    "IntraP_MinSampleNum":IntraP_MinSampleNum,"IntraP_MaxCV":IntraP_MaxCV,"IntraP_Texts":IntraP_Texts,
                    "InterP_MinSampleNum":InterP_MinSampleNum,"InterP_MaxCV":InterP_MaxCV,"InterP_Texts":InterP_Texts,
                    "PT_MinSampleNum":PT_MinSampleNum,"PT_MaxCV":PT_MaxCV,"PT_Texts":PT_Texts,
                    "Recycle_Min":Recycle_Min,"Recycle_Max":Recycle_Max,"Recycle_Texts":Recycle_Texts,
                    "KeepSamplesForReview_Texts":KeepSamplesForReview_Texts,
                    "LOQ_Min":LOQ_Min,"LOQ_Max":LOQ_Max,"LOQ_MaxCV":LOQ_MaxCV,"LOQ_Texts":LOQ_Texts,
                    "LOD_Texts":LOD_Texts,
                    "CRR_Min":CRR_Min,"CRR_Max":CRR_Max,"CRR_Texts":CRR_Texts,
                    "MS_Texts":MS_Texts,
                    "MatrixEffect_MaxBias":MatrixEffect_MaxBias,"MatrixEffect_Texts":MatrixEffect_Texts,
                    "Carryover_Accept":Carryover_Accept,"Carryover_Texts":Carryover_Texts,
                    "HandleStability_Min":HandleStability_Min,"HandleStability_Max":HandleStability_Max,"HandleStability_Texts":HandleStability_Texts,
                    "StoreStability_Min":StoreStability_Min,"StoreStability_Max":StoreStability_Max,"StoreStability_Texts":StoreStability_Texts,
                    "ReferenceInterval_Min":ReferenceInterval_Min,"ReferenceInterval_Max":ReferenceInterval_Max,"ReferenceInterval_Texts":ReferenceInterval_Texts,

                    # 仪器条件参数设置相关数据
                    "ZPMethodTexts":ZPMethodTexts,"YXMethodTexts":YXMethodTexts,"Column":Column,"InstrumentModel":InstrumentModel,"DetectionEquipmentTexts":DetectionEquipmentTexts,"AuxiliaryEquipmentTexts":AuxiliaryEquipmentTexts,
                    "ReagentsTexts":ReagentsTexts,"ConsumablesTexts":ConsumablesTexts,"SamplePrepareTexts":SamplePrepareTexts,

                    # 其他参数设置相关数据
                    "ChineseTitle":ChineseTitle,"EnglishTitle":EnglishTitle,"Unit":Unit,"Digits":Digits,"CompoundsNum":CompoundsNum,"Protocol_ID1":Protocol_ID1,"Protocol_ID2":Protocol_ID2,

                    # 表格相关数据
                    "PTAccept_Dict":PTAccept_Dict,"ZPMethod_Dict":ZPMethod_Dict,"YXMethod_Dict":YXMethod_Dict,"YXMethod2_Dict":YXMethod2_Dict,"Reagents_Dict":Reagents_Dict,"KeepSamplesForReview_Dict":KeepSamplesForReview_Dict}

    ic(AdminInfo_dict["ZPMethod_Dict"])
    ic(ZPMethod_RowIndex)

    return AdminInfo_dict