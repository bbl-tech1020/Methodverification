from django.db import models
from django.contrib.auth.models import User 
from django.dispatch import receiver
from django.db.models.signals import post_save, pre_save
from django.db.models.signals import pre_delete
from django.dispatch.dispatcher import receiver
from django.core.exceptions import ObjectDoesNotExist
import time
import psutil
from django.core.files.storage import default_storage
import os
from django.utils.text import slugify


# 一 各验证指标数据存储表
# 1 主表
class ReportInfo(models.Model):
    InstrumentNum = models.CharField(max_length=32)  # 仪器编号
    DetectionPlatform = models.CharField(max_length=32)  # 检测平台(内分泌、药物浓度)
    Project = models.CharField(max_length=32)  # 检测项目
    InstrumentPlatform = models.CharField(max_length=32)  # 仪器平台(液质,液相,ICP-MS...)
    InstrumentFactory = models.CharField(max_length=32)  # 仪器厂家(AB,Agilent...)
    
    verifyoccasion = models.CharField(max_length=32)  # 验证时机
    Protocol_ID1 = models.CharField(max_length=32)  # 英文代码
    Protocol_ID2 = models.CharField(max_length=32)  # 中文代码
    verifytime = models.DateField(auto_now_add=True)  # 验证时间
    status = models.CharField(max_length=32)  # 报告状态
    

# 报告流程表单
class ReportFlowChart(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    number = models.CharField(max_length=32)  # 操作编号
    operation = models.CharField(max_length=32)  # 操作
    operator = models.CharField(max_length=32)  # 操作人
    time = models.CharField(max_length=32)  # 操作时间
    receiver = models.CharField(max_length=32)  # 接收人

# 报告操作日志
class ReportLog(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    operation = models.CharField(max_length=32)  # 操作
    operator = models.CharField(max_length=32)  # 操作人
    time = models.CharField(max_length=32)  # 操作时间


# 2 验证原因表
class Validation_Reason(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    reason = models.CharField(max_length=500,blank=True)  # 验证原因

# 3 各验证指标表
# 3.1 精密度(重复性精密度，中间精密度)
class JMD(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    Experimentnum = models.CharField(max_length=32)  # 实验号
    norm = models.CharField(max_length=32)  # 化合物：D2,D3
    namejmd = models.CharField(max_length=32)  # 精密度名称：批内,批间
    low = models.CharField(max_length=32)  # 低浓度
    median = models.CharField(max_length=32)  # 中浓度
    high = models.CharField(max_length=32)  # 高浓度

# 3.2.1 PT
class PT(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    Experimentnum = models.CharField(max_length=32)  # 实验号
    norm = models.CharField(max_length=32)  # 指标：MN,NMN,3-MT
    value = models.CharField(max_length=32)  # 结果

    templates = models.CharField(max_length=32)  # 模板

    # 模板1:可接受区间 需要用到的字段
    accept1 = models.CharField(max_length=32)  # 可接受区间下限
    accept2 = models.CharField(max_length=32)  # 可接收区间上限

    # 模板2:可接受标准 需要用到的字段
    target = models.CharField(max_length=32)  # 靶值(需手动输入)
    received = models.CharField(max_length=32)  # 可接受标准
    bias = models.CharField(max_length=32)  # 偏倚

    # 通用字段
    PT_pass = models.CharField(max_length=32)  # 是否通过

# 3.2.2 血斑CAH二级筛查 PT
class PTDBS(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    Experimentnum = models.CharField(max_length=32)  # 实验号

    OHP17_1 = models.CharField(max_length=32) 
    A4_1 = models.CharField(max_length=32) 
    Cortisol_1 = models.CharField(max_length=32) 
    DF11_1 = models.CharField(max_length=32) 
    DF21_1 = models.CharField(max_length=32) 
    Ratio_1 = models.CharField(max_length=32) 
    CA_1 = models.CharField(max_length=32) 

    OHP17_2 = models.CharField(max_length=32) 
    A4_2 = models.CharField(max_length=32) 
    Cortisol_2 = models.CharField(max_length=32) 
    DF11_2 = models.CharField(max_length=32) 
    DF21_2 = models.CharField(max_length=32) 
    Ratio_2 = models.CharField(max_length=32) 
    CA_2 = models.CharField(max_length=32) 

# 3.3 仪器比对
class InstrumentCompare(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    textarea = models.CharField(max_length=32)  # 文字输入框

# 3.3 加标回收率
class RECYCLE(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    Experimentnum = models.CharField(max_length=32)  # 本底：sam1,sam2,sam3
    norm = models.CharField(max_length=32)  # 指标：MN,NMN,3-MT
    level = models.CharField(max_length=32)  # 低中高
    sam_conc = models.CharField(max_length=32)  # 本底结果
    theory_conc = models.CharField(max_length=32)  # 本底加标理论值
    end_conc1 = models.CharField(max_length=32)  # 本底浓度最终值1
    end_conc2 = models.CharField(max_length=32)  # 本底浓度最终值2
    end_conc3 = models.CharField(max_length=32)  # 本底浓度最终值3
    end_recycle1 = models.CharField(max_length=32)  # 回收率1
    end_recycle2 = models.CharField(max_length=32)  # 回收率2
    end_recycle3 = models.CharField(max_length=32)  # 回收率3

# 3.3 加标回收率NEW
class RECYCLENEW(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    Experimentnum = models.CharField(max_length=32)  # 本底：sam1
    norm = models.CharField(max_length=32)  # 指标：MN,NMN,3-MT
    level = models.CharField(max_length=32)  # LL,低,中,高
    sam_conc = models.CharField(max_length=32)  # 本底结果
    theory_conc = models.CharField(max_length=32)  # 本底加标理论值
    end_conc1 = models.CharField(max_length=32)  # 本底浓度最终值1
    end_conc2 = models.CharField(max_length=32)  # 本底浓度最终值2
    end_conc3 = models.CharField(max_length=32)  # 本底浓度最终值3
    end_conc4 = models.CharField(max_length=32)  # 本底浓度最终值4
    end_conc5 = models.CharField(max_length=32)  # 本底浓度最终值5

    end_recycle1 = models.CharField(max_length=32)  # 回收率1
    end_recycle2 = models.CharField(max_length=32)  # 回收率2
    end_recycle3 = models.CharField(max_length=32)  # 回收率3
    end_recycle4 = models.CharField(max_length=32)  # 回收率4
    end_recycle5 = models.CharField(max_length=32)  # 回收率5

# 留样复查
class KeepSamplesForReviewMainTable(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    Experimentnum = models.CharField(max_length=32)  # 样本实验号
    Explanation = models.CharField(max_length=32)  # 建议与解释

class KeepSamplesForReviewDetailTable(models.Model):
    keepsamplesforreviewmaintable = models.ForeignKey(KeepSamplesForReviewMainTable, on_delete=models.CASCADE)  # 外键
    SerialNumber = models.CharField(max_length=32)  # 序列号
    CompoundName = models.CharField(max_length=32)  # 化合物名称
    Result = models.CharField(max_length=32)  # 结果
    AbnormalFlag = models.CharField(max_length=32)  # 异常标记
    NormalLowValue = models.CharField(max_length=32)  # 正常低值
    NormalHighValue = models.CharField(max_length=32)  # 正常高值

class KeepSamplesForReviewDetail_NPBPTable(models.Model):
    # 每一列数据对应一个字段
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    PorN = models.CharField(max_length=32, blank=True)  # 对应“阴阳性”
    date = models.CharField(max_length=32, blank=True)  # 对应“原标本检测日期”
    sample_number = models.CharField(max_length=32, blank=True)  # 对应“原实验号”
    phe = models.CharField(max_length=32, blank=True)  # 对应“Phe (μmol/L)”
    creatinine = models.CharField(max_length=32, blank=True)  # 对应“肌酐 (μmol/L)”
    np_umol = models.CharField(max_length=32, blank=True)  # 对应“NP (μmol/L)”
    bp_umol = models.CharField(max_length=32, blank=True)  # 对应“BP (μmol/L)”
    np_mol = models.CharField(max_length=32, blank=True)  # 对应“NP (mmol/molGr)”
    bp_mol = models.CharField(max_length=32, blank=True)  # 对应“BP (mmol/molGr)”
    bio_percentage = models.CharField(max_length=32, blank=True)  # 对应“生物蝶呤百分率（B%）”
    clinical_interpretation = models.CharField(max_length=50, blank=True)  # 对应“临床判读”
    pt_substitution = models.CharField(max_length=32, blank=True)  # 对应“替代PT”
    np2_umol = models.CharField(max_length=32, blank=True)  # 对应“NP（μmol/L）”
    bp2_umol = models.CharField(max_length=32, blank=True)  # 对应“BP（μmol/L）”
    np2_mol = models.CharField(max_length=32, blank=True)  # 对应“NP（mmol/molGr）”
    bp2_mol = models.CharField(max_length=32, blank=True)  # 对应“BP（mmol/molGr）”
    bio_percentage2 = models.CharField(max_length=32, blank=True)  # 对应“生物蝶呤百分率（B%）”
    bias_np = models.CharField(max_length=32, blank=True)  # 对应“Bias（NP）”
    bias_bp = models.CharField(max_length=32, blank=True)  # 对应“Bias（BP）”
    clinical_interpretation2 = models.CharField(max_length=50, blank=True)  # 对应第二个“临床判读”

    def __str__(self):
        return f"Record {self.id} - {self.date}"

# 3.4 线性测量范围-AMR
# 3.4.1 数据
class AMR(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    Experimentnum = models.CharField(max_length=32)  # 曲线：S1,S2,S3...
    norm = models.CharField(max_length=32)  # 指标：MN,NMN,3-MT
    therory_conc = models.CharField(max_length=32)  # 理论浓度
    test_conc1 = models.CharField(max_length=32)  # 检测值1
    test_conc2 = models.CharField(max_length=32)  # 检测值2
    test_conc3 = models.CharField(max_length=32)  # 检测值3
    test_conc4 = models.CharField(max_length=32)  # 检测值4
    test_conc5 = models.CharField(max_length=32)  # 检测值5
    test_conc6 = models.CharField(max_length=32)  # 检测值6
    recycle1 = models.CharField(max_length=32)  # 回收率1
    recycle2 = models.CharField(max_length=32)  # 回收率2
    recycle3 = models.CharField(max_length=32)  # 回收率3
    recycle4 = models.CharField(max_length=32)  # 回收率4
    recycle5 = models.CharField(max_length=32)  # 回收率5
    recycle6 = models.CharField(max_length=32)  # 回收率6
    meanrecycle = models.CharField(max_length=32)  # 平均回收率
    cvtest_conc = models.CharField(max_length=32)  # 检测值CV

# 3.4.2 图片
class AMRpicture(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    # 由于settings.py中MEDIA_ROOT的设置，upload_to会将图片默认保存在test1下的media文件夹下的img文件夹中
    img = models.ImageField(upload_to='loq', null=True)
    name = models.CharField(max_length=32)  # 图片名称

# 删除报告时，相应文件夹中的图片文件也相应删除
@receiver(pre_delete, sender=AMRpicture)
def mymodel_delete(sender, instance, **kwargs):
    instance.img.delete(False)


# 3.5 方法检出限-LOD
# 3.5.1 数据
class LOD(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    Experimentnum = models.CharField(max_length=32)  # 实验号
    norm = models.CharField(max_length=32)  # 化合物：D2,D3
    result = models.CharField(max_length=32)  # 结果数据

# 3.5.2 图片
class LODpicture(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    img = models.ImageField(upload_to='lod', null=True)
    name = models.CharField(max_length=32)  # 图片名称
    conclusion = models.CharField(max_length=500)  # 结论

# 删除报告时，相应文件夹中的图片文件也相应删除
@receiver(pre_delete, sender=LODpicture)
def LODpicture_delete(sender, instance, **kwargs):
    instance.img.delete(False)

# 3.6 结论
class AMRconsluion(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    name = models.CharField(max_length=32)  # 化合物
    lodconclusion = models.CharField(max_length=500)
    loqconclusion = models.CharField(max_length=500)
    amrconclusion = models.CharField(max_length=500)

# 3.7 临床可报告范围1(需上传文件)
class CRR(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    Dilution = models.CharField(max_length=32)  # 稀释倍数
    norm = models.CharField(max_length=32)  # 指标：MN,NMN,3-MT
    test_conc1 = models.CharField(max_length=32)  # 检测值1
    test_conc2 = models.CharField(max_length=32)  # 检测值2
    test_conc3 = models.CharField(max_length=32)  # 检测值3
    test_conc4 = models.CharField(max_length=32)  # 检测值4
    test_conc5 = models.CharField(max_length=32)  # 检测值5
    mean_conc = models.CharField(max_length=32)  # 检测值均值
    cv_conc = models.CharField(max_length=32)  # 检测值cv
    calresults = models.CharField(max_length=32)  # 计算结果(检测均值或回收率)

# 3.8 临床可报告范围2(无需上传文件)
class CRR2(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    norm = models.CharField(max_length=32)  # 指标：MN,NMN,3-MT
    crr = models.CharField(max_length=32)  # 临床可报告范围

# 3.9 基质特异性
class MS(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    img = models.ImageField(upload_to='ms', null=True)
    name = models.CharField(max_length=32)  # 图片名称
    conclusion = models.CharField(max_length=200)  # 结论

# 删除报告时，相应文件夹中的图片文件也相应删除
@receiver(pre_delete, sender=MS)
def MS_delete(sender, instance, **kwargs):
    instance.img.delete(False)

# 3.10 携带效应1(通用性表格:适用于VD,药物浓度等)
class Carryover(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    norm = models.CharField(max_length=32)  # 指标：D2,D3
    systermnum = models.CharField(max_length=32)  # 针对多系统情况：系统编号
    C1_1 = models.CharField(max_length=32)
    C2_1 = models.CharField(max_length=32)
    C3_1 = models.CharField(max_length=32)
    C1_2 = models.CharField(max_length=32)
    C2_2 = models.CharField(max_length=32)
    C3_2 = models.CharField(max_length=32)
    C1_3 = models.CharField(max_length=32)
    C2_3 = models.CharField(max_length=32)
    C3_3 = models.CharField(max_length=32)
    C1mean = models.CharField(max_length=32)
    C3mean = models.CharField(max_length=32)
    bias = models.FloatField()

# 3.11 携带效应2(特殊表格:适用于元素等)
class Carryover2(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    norm = models.CharField(max_length=32)  # 指标：D2,D3
    L01 = models.CharField(max_length=32)
    L02 = models.CharField(max_length=32)
    L03 = models.CharField(max_length=32)
    H04 = models.CharField(max_length=32)
    H05 = models.CharField(max_length=32)
    L06 = models.CharField(max_length=32)
    H07 = models.CharField(max_length=32)
    H08 = models.CharField(max_length=32)
    L09 = models.CharField(max_length=32)
    L10 = models.CharField(max_length=32)
    L11 = models.CharField(max_length=32)
    L12 = models.CharField(max_length=32)
    H13 = models.CharField(max_length=32)
    H14 = models.CharField(max_length=32)
    L15 = models.CharField(max_length=32)
    H16 = models.CharField(max_length=32)
    H17 = models.CharField(max_length=32)
    L18 = models.CharField(max_length=32)
    H19 = models.CharField(max_length=32)
    H20 = models.CharField(max_length=32)
    L21 = models.CharField(max_length=32)
    X1 = models.CharField(max_length=32)
    X2 = models.CharField(max_length=32)
    SD1 = models.CharField(max_length=32)

# 3.12 基质效应
class Matrixeffect(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    samplename = models.CharField(max_length=32)  # 样本编号:A,B,C,D...
    norm = models.CharField(max_length=32)  # 指标：D2,D3
    Area_1 = models.CharField(max_length=32)
    IS_Area_1 = models.CharField(max_length=32)
    Area_IS_Area_1 = models.CharField(max_length=32)
    Area_2 = models.CharField(max_length=32)
    IS_Area_2 = models.CharField(max_length=32)
    Area_IS_Area_2 = models.CharField(max_length=32)
    Area_3 = models.CharField(max_length=32)
    IS_Area_3 = models.CharField(max_length=32)
    Area_IS_Area_3 = models.CharField(max_length=32)
    singlemean = models.CharField(max_length=32)  # 单一样本均值
    complexmean = models.CharField(max_length=32)  # 混合样本均值
    bias1 = models.CharField(max_length=32)
    bias2 = models.CharField(max_length=32)
    bias3 = models.CharField(max_length=32)

# 3.13 样品稳定性
class Stability(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    norm = models.CharField(max_length=32)  # 化合物名称
    namestability = models.CharField(max_length=32)  # 稳定性名称：样品储存稳定性,样品处理后稳定性
    temperature = models.CharField(max_length=32)  # 验证温度：室温，冷藏，冷冻
    time = models.FloatField()  # 验证时间：0h,5h,24h,48h...
    L01 = models.CharField(max_length=32)  # 低浓度水平1
    L02 = models.CharField(max_length=32)  # 低浓度水平2
    L03 = models.CharField(max_length=32)  # 低浓度水平3
    M01 = models.CharField(max_length=32)  # 中浓度水平1
    M02 = models.CharField(max_length=32)  # 中浓度水平2
    M03 = models.CharField(max_length=32)  # 中浓度水平3
    H01 = models.CharField(max_length=32)  # 高浓度水平1
    H02 = models.CharField(max_length=32)  # 高浓度水平2
    H03 = models.CharField(max_length=32)  # 高浓度水平3

# 3.14 参考区间
class Reference_Interval(models.Model):
    reportinfo = models.ForeignKey(ReportInfo, on_delete=models.CASCADE)  # 外键
    norm = models.CharField(max_length=32)  # 化合物
    Experimentnum = models.CharField(max_length=32)  # 实验号
    Result = models.CharField(max_length=32)  # 结果


##########################分界线###############################


# 20230315新增，其他参数设置
class OtherSetup(models.Model):

    # 检测平台
    内分泌检测平台 = '内分泌检测平台'
    遗传代谢病检测平台 = '遗传代谢病检测平台'
    微量营养素检测平台 = '微量营养素检测平台'
    治疗药物检测平台 = '治疗药物检测平台'
    研发与创新平台 = '研发与创新平台'
    DetectionPlatform_CHOICES = (
        ('内分泌检测平台', '内分泌检测平台'),
        ('遗传代谢病检测平台', '遗传代谢病检测平台'),
        ('微量营养素检测平台', '微量营养素检测平台'),
        ('治疗药物检测平台', '治疗药物检测平台'),
        ('研发与创新平台', '研发与创新平台'),
    )

    # 仪器平台
    液质 = '液质'
    液相 = '液相'
    气相 = '气相'
    ICP_MS = 'ICP-MS'
    UV = 'UV'
    InstrumentPlatform_CHOICES = (
        ('液质', '液质'),
        ('液相', '液相'),
        ('气相', '气相'),
        ('ICP-MS', 'ICP-MS'),
        ('UV', 'UV'),
        ('气质', '气质'),
    )
    
    # 仪器厂家
    AB = 'AB'
    Agilent = 'Agilent'
    岛津 = '岛津'   
    Thermo = 'Thermo'
    Waters = 'Waters'
    InstrumentFactory_CHOICES = (
        ('AB', 'AB'),
        ('Agilent', 'Agilent'),
        ('岛津', '岛津'),
        ('Thermo', 'Thermo'),
        ('Waters', 'Waters'),
    )
    
    DetectionPlatform = models.CharField(max_length=32, choices=DetectionPlatform_CHOICES, verbose_name="检测平台")
    InstrumentPlatform = models.CharField(max_length=32, choices=InstrumentPlatform_CHOICES, verbose_name="仪器平台")
    InstrumentFactory = models.CharField(max_length=32, choices=InstrumentFactory_CHOICES, verbose_name="仪器厂家")
    InstrumentNum = models.CharField(max_length=32, verbose_name="仪器编号")
    Project = models.CharField(max_length=32, verbose_name="项目名称") 

    Upload = models.FileField(upload_to='uploads/',verbose_name="参数设置文件上传") 

    def save(self, *args, **kwargs):
        print('调用保存方法')
        # 检查是否是更新现有实例
        if self.pk:
            try:
                old_instance = OtherSetup.objects.get(pk=self.pk)
                if old_instance.Upload != self.Upload:
                    # 删除旧文件
                    try:
                        old_instance.Upload.delete(save=False)
                    except:
                        pass
            except OtherSetup.DoesNotExist:
                pass
        super(OtherSetup, self).save(*args, **kwargs)

    def delete(self, *args, **kwargs):
        # 删除存储中的文件
        if self.Upload:
            self.Upload.delete(save=False)
        super(OtherSetup, self).delete(*args, **kwargs)

    def __str__(self):
        return f"{self.Upload.name}"

    class Meta:
        verbose_name = "参数设置"
        verbose_name_plural = "参数设置"

# 删除报告时，相应文件夹中的文件也相应删除
@receiver(pre_delete, sender=OtherSetup)
def OtherSetup_delete(sender, instance, **kwargs):
    instance.Upload.delete(False)


# 用户模型扩展
class Profile(models.Model):
    user = models.OneToOneField(User, on_delete=models.CASCADE)
    内分泌检测平台 = '内分泌检测平台'
    遗传代谢病检测平台 = '遗传代谢病检测平台'
    微量营养素检测平台 = '微量营养素检测平台'
    治疗药物检测平台 = '治疗药物检测平台'
    研发与创新平台 = '研发与创新平台'
    临床服务一部 = '临床服务一部'
    临床服务二部 = '临床服务二部'
    中心负责人 = '中心负责人'
    DetectionPlatform_CHOICES = (
        ('内分泌检测平台', '内分泌检测平台'),
        ('遗传代谢病检测平台', '遗传代谢病检测平台'),
        ('微量营养素检测平台', '微量营养素检测平台'),
        ('治疗药物检测平台', '治疗药物检测平台'),
        ('研发与创新平台', '研发与创新平台'),
        ('内分泌检测平台&研发与创新平台', '内分泌检测平台&研发与创新平台'),
        ('临床服务一部', '临床服务一部'),
        ('临床服务二部', '临床服务二部'),
        ('中心负责人 ', '中心负责人 '),
    )
    DetectionPlatform = models.CharField(
        max_length=16, choices=DetectionPlatform_CHOICES, verbose_name="检测平台", blank=True)

    CAH组 = 'CAH组'
    IMD组 = 'IMD组'
    UOA组 = 'UOA组'
    VD组 = 'VD组'
    VAE组 = 'VAE组'
    IGF1组 = 'IGF1组'
    药物浓度组 = '药物浓度组'
    儿茶酚胺激素组 = '儿茶酚胺激素组'
    血儿茶酚胺组 = '血儿茶酚胺组'
    元素组 = '元素组'
    研发组 = '研发组'
    Group_CHOICES = (
        ('CAH组', 'CAH组'),
        ('IMD组', 'IMD组'),
        ('UOA组', 'UOA组'),
        ('VD组', 'VD组'),
        ('VAE组', 'VAE组'),
        ('IGF1组', 'IGF1组'),
        ('药物浓度组', '药物浓度组'),
        ('儿茶酚胺激素组', '儿茶酚胺激素组'),
        ('血儿茶酚胺组', '血儿茶酚胺组'),
        ('元素组', '元素组'),
        ('研发组', '研发组'),
    )
    Group = models.CharField(max_length=16, choices=Group_CHOICES, verbose_name="项目组", blank=True)

    def __str__(self):
        return ""

    class Meta:
        verbose_name = "所属检测平台及项目组"
        verbose_name_plural = "所属检测平台及项目组"


@receiver(post_save, sender=User)
def create_user_profile(sender, instance, created, **kwargs):
    try:
        instance.profile.save()
    except ObjectDoesNotExist:
        Profile.objects.create(user=instance)


@receiver(post_save, sender=User)
def save_user_profile(sender, instance, **kwargs):
    instance.profile.save()



class BulkGetOrCreateManager(models.Manager):
    def bulk_get_or_create(self, objs, lookup_field=None):
        assert lookup_field, "Not set 'lookup_field' for 'bulk_get_or_create'"

        lookup = {f'{lookup_field}__in': [
            getattr(obj, lookup_field) for obj in objs]}
        existing_objects = [
            obj for obj in self.get_queryset().filter(**lookup)
        ]
        existing_object_lookup_fields = [
            getattr(obj, lookup_field) for obj in existing_objects]
        non_existing_objects = [
            obj for obj in objs if getattr(obj, lookup_field) not in existing_object_lookup_fields
        ]
        self.bulk_create(non_existing_objects, batch_size=999)

        return super().get_queryset().filter(**lookup)

# 仪器比对报告生成系统数据库表
# 1 参数设置
class ICS_parameters_table(models.Model):
    project = models.CharField(max_length=32,unique = True)  # 项目名称
    criteria1_range = models.CharField(max_length=32)  # 判断标准一适用范围
    criteria1 = models.CharField(max_length=32)  # 判断标准一
    criteria2_range = models.CharField(max_length=32)  # 判断标准二适用范围
    criteria2 = models.CharField(max_length=32)  # 判断标准二
    level1 = models.CharField(max_length=32)  # 医学决定水平一
    level2 = models.CharField(max_length=32)  # 医学决定水平二
    digits = models.CharField(max_length=32)  # 有效数字位数
    unit= models.CharField(max_length=32)  # 单位
    LOQ = models.CharField(max_length=32)  # LOQ
    ALE = models.CharField(max_length=32)  # ALE

# 2 报告主表
class ICS_main_table(models.Model):
    project = models.CharField(max_length=32)  # 比对项目名称
    target = models.CharField(max_length=32)  # 检测系统A
    compare = models.CharField(max_length=32)  # 检测系统B
    lastdate = models.CharField(max_length=32)  # 上次验证时间
    english_code = models.CharField(max_length=32)  # 英文代码
    chinese_code = models.CharField(max_length=32)  # 中文代码

    compare_goal = models.CharField(max_length=32)  # 比对目的
    reagent = models.CharField(max_length=32)  # 检测试剂
    batch = models.CharField(max_length=32)  # 批号
    testdate = models.CharField(max_length=32)  # 检测日期
    assessdate = models.CharField(max_length=32)  # 评估日期
    testname = models.CharField(max_length=32)  # 检测人员

    researchname = models.CharField(max_length=32)  # 调查者
    researchdate1 = models.CharField(max_length=32)  # 调查日期1
    director = models.CharField(max_length=32)  # 主任
    researchdate2 = models.CharField(max_length=32)  # 调查日期2

# 3 报告相关数据表
class ICS_data_table(models.Model):
    ics_main_table = models.ForeignKey(ICS_main_table,on_delete = models.CASCADE)
    samplename = models.CharField(max_length=32)  # 样本编号
    resultA = models.CharField(max_length=32)  # 检测系统A结果
    resultB = models.CharField(max_length=32)  # 检测系统B结果
    bias = models.CharField(max_length=32)  # 偏倚/一致性判断
