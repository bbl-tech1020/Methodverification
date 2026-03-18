from re import *
from django.http import JsonResponse,HttpResponse, HttpResponseRedirect
from django.shortcuts import render, redirect
from django.db.models import Q
import pandas as pd
from report import models
from report import jmd, Accuracy, amr, crr, ms, Carry_over, Matrix_effect, Sample_Stability,Sample_ReferenceInterval,QC,others
from .models import *
import time
import re
import datetime
from itertools import combinations,permutations
import math
import numpy as np
from report.effectnum import *
from report.others import *
from icecream import ic
from statistics import median,sqrt
import json

# 认证模块
from django.contrib import auth

# 对应数据库
from django.contrib.auth.models import User
from django.contrib.auth import authenticate, login, logout

def is_list_empty(lst):
    for element in lst:
        if element != "":
            return False
    return True

def replace_all_elements(lst, new_element):
    lst[:] = [new_element] * len(lst)

# 获取用户名和用户等级
def get_UserInfo(request):
    # 判断是否用户是否登录，以在最上方导航栏显示“登录”或“未登录”状态，与layout.html关联
    try:
        name = User.objects.get(username=request.user).first_name
    except:
        name = "未登录"
    if isinstance(request.user, auth.models.AnonymousUser):  # 判断是否为未登录用户
        User_class = 0
    else:
        User_class = 1

    # 不同用户等级表格
    # 1A 检验技术员
    Level1A = User.objects.filter(groups__name='检验技术员')
    Level1A_list=[]
    for i in Level1A:
        Level1A_list.append(i.first_name)

    # 1B 检验技术员
    Level1B = User.objects.filter(groups__name='研发人员')
    Level1B_list=[]
    for i in Level1B:
        Level1B_list.append(i.first_name)

    # 2 组长
    Level2 = User.objects.filter(groups__name='组长')
    Level2_list=[]
    for i in Level2:
        Level2_list.append(i.first_name)

    # 3 主管
    Level3 = User.objects.filter(groups__name='主管')
    Level3_list=[]
    for i in Level3:
        Level3_list.append(i.first_name)

    # 4 分主任
    Level4 = User.objects.filter(groups__name='分主任')
    Level4_list=[]
    for i in Level4:
        Level4_list.append(i.first_name)

    # 5 创新部主任
    Level5 = User.objects.filter(groups__name='助理主任')
    Level5_list=[]
    for i in Level5:
        Level5_list.append(i.first_name)

    # 6 开发人员
    Level6 = User.objects.filter(groups__name='开发人员')
    Level6_list=[]
    for i in Level6:
        Level6_list.append(i.first_name)

    if name in Level1A_list:
        level="检验技术员"
    elif name in Level1B_list:
        level="研发人员"
    elif name in Level2_list:
        level="组长"
    elif name in Level3_list:
        level="主管"
    elif name in Level4_list:
        level="分主任"
    elif name in Level5_list:
        level="助理主任"
    elif name in Level6_list:
        level="开发人员"
    else:
        level="未登录"
    
    UserInfo_dict={"name":name,"User_class":User_class,"level":level}

    return UserInfo_dict

# 登陆界面
def get_login_page(request):

    # post接受用户提交的数据
    if request.method == 'POST':
        username = request.POST.get("username")
        password = request.POST.get("pwd")
        user_obj = auth.authenticate(username=username, password=password)

        # 判断用户是否存在,不存在仍然返回登陆界面
        if not user_obj:  
            message = "用户名或密码错误！"
            return render(request, 'report/login.html', locals())
        
        # 登陆成功跳转至报告生成界面
        else:
            auth.login(request, user_obj)
            return redirect("/generation")

    else:
        # 判断是否为未登录用户,不是返回登陆界面
        if isinstance(request.user, auth.models.AnonymousUser):  
            return render(request, 'report/login.html', locals())
         # 否则跳转至报告生成界面
        else:
            return redirect("/generation")

# 用户注销界面
def get_logout_page(request):
    logout(request)
    return render(request, 'report/logout.html', locals())

# 验证界面
def get_verification_page(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']
    
    # 用户在验证界面点击确定按钮后，走post请求
    if request.method == 'POST':

        # 一 接收验证界面传过来的数据
        DetectionPlatform = request.POST["DetectionPlatform"]  # 检测平台(内分泌、药物浓度)
        InstrumentPlatform = request.POST["InstrumentPlatform"]  # 仪器平台(液质,液相,ICP-MS...)  
        InstrumentFactory = request.POST["InstrumentFactory"] # 仪器厂家(AB,Agilent...)
        InstrumentNum = request.POST["InstrumentNum"].strip() # 仪器编号,strip()的作用是去除前后空格
        Project = request.POST["Project"]  # 检测项目
        verifyoccasion = request.POST["verifyoccasion"]  # 验证时机

        # 单击新建按钮才有id
        try:
            id = request.POST["id"]
        except:
            id = ""

        # 三 判断此份报告是否已被创建,时间差>=100代表不是同一份报告

        # 第一种情况：单击新建按钮，无需新建报告。直接关联现有报告
        if id:
            reportinfo = ReportInfo.objects.get(id=id)
            Lid = id

        # 第二种情况：未单击新建按钮，需判断此份报告是否已被创建,时间差>=100代表不是同一份报告
        else:
            # 数据库中找到了相同项目名称和仪器编号的报告，需判断已找到的报告中日期最新的一份报告的创建时间与当前时间差是否>=100，>=100新建报告，否则不新建
            if ReportInfo.objects.filter(InstrumentNum=InstrumentNum, Project=Project):
                A = time.strftime('%Y-%m-%d', time.localtime(time.time()))
                A = datetime.datetime.strptime(A,'%Y-%m-%d')

                reportinfo = ReportInfo.objects.filter(InstrumentNum=InstrumentNum,DetectionPlatform=DetectionPlatform,Project=Project,
                InstrumentPlatform=InstrumentPlatform,InstrumentFactory=InstrumentFactory)

                daysdelta=[]
                existtime=[]
                for i in reportinfo:
                    B = str(i.verifytime)
                    existtime.append(B)
                    B = datetime.datetime.strptime(B,'%Y-%m-%d')
                    C = A-B
                    daysdelta.append(C.days)

                # 日期最新的报告，即daysdelta中的最小值
                if min(daysdelta)>=60:
                    reportinfo = ReportInfo.objects.create(InstrumentNum=InstrumentNum,DetectionPlatform=DetectionPlatform,Project=Project,
                    InstrumentPlatform=InstrumentPlatform,InstrumentFactory=InstrumentFactory,verifyoccasion=verifyoccasion,status="未提交")

                # 如有多份报告存在，又未单击新建按钮，默认关联日期最新的报告
                else:
                    reportinfo = ReportInfo.objects.get(InstrumentNum=InstrumentNum,DetectionPlatform=DetectionPlatform,Project=Project,InstrumentPlatform=InstrumentPlatform,
                    InstrumentFactory=InstrumentFactory,verifytime=existtime[len(existtime)-1])    

            # 数据库中未找到相同项目名称和仪器编号的报告，直接新建报告
            else:
                reportinfo = ReportInfo.objects.create(InstrumentNum=InstrumentNum,DetectionPlatform=DetectionPlatform,Project=Project,
                InstrumentPlatform=InstrumentPlatform,InstrumentFactory=InstrumentFactory,verifyoccasion=verifyoccasion,status="未提交")

            Lid = reportinfo.id

        Lname = name
        Ltime = time.strftime('%Y-%m-%d %H:%M:%S',time.localtime())

        # 二 后台管理系统查找单位,有效位数和化合物个数
        AdminInfo_dict = related_OtherSetup(InstrumentNum,Project,Lid)
        Unit = AdminInfo_dict["Unit"]  # 单位
        Digits = AdminInfo_dict["Digits"]  # 有效位数
        CompoundsNum = AdminInfo_dict["CompoundsNum"]  # 化合物个数
        KeepSamplesForReview_Dict = AdminInfo_dict["KeepSamplesForReview_Dict"]  # 留样复查字典

        # 四 验证原因关联
        if Validation_Reason.objects.filter(reportinfo_id=reportinfo):
            ValidationReasonList=[]
            ValidationReasonTable = Validation_Reason.objects.filter(reportinfo_id=reportinfo)
            for i in ValidationReasonTable:
                ValidationReasonList.append(i.reason)
            ValidationReason=ValidationReasonList[0]

        else:
            ValidationReason = ""

        # 五 AB厂家需根据离子对名称和离子对数值进行表格读取(化合物名称为第一列，母离子和子离子分别为2、3列)
        ZPMethod_Dict = AdminInfo_dict["ZPMethod_Dict"]
        
        # 判断化合物名称、母离子和子离子的列索引
        normABindex = 0
        ZP_Method_precursor_ion_index = 0
        ZP_Method_product_ion_index = 0
        for index in range(len(list(ZPMethod_Dict))):
            if '分析物名称' in list(ZPMethod_Dict)[index] or '化合物名称' in list(ZPMethod_Dict)[index]:
                normABindex = index
            elif '母离子' in list(ZPMethod_Dict)[index]:
                ZP_Method_precursor_ion_index = index
            elif '子离子' in list(ZPMethod_Dict)[index]:
                ZP_Method_product_ion_index = index
        
        if InstrumentFactory == "AB":
            if ZP_Method_precursor_ion_index == 0 or ZP_Method_product_ion_index == 0:
                error_message = '未在后台管理系统里规范设置仪器条件(列名设置不规范)，请检查并规范设置后重新提交数据!'
                return render(request, 'report/error.html', locals())

        MiddlenormAB = ZPMethod_Dict[list(ZPMethod_Dict)[normABindex]]
        MiddleZP_Method_precursor_ion = ZPMethod_Dict[list(ZPMethod_Dict)[ZP_Method_precursor_ion_index]]
        MiddleZP_Method_product_ion = ZPMethod_Dict[list(ZPMethod_Dict)[ZP_Method_product_ion_index]]

        # 查找分析物名称中含有“定量”指示的索引
        dlindex = []
        for index in range(len(MiddlenormAB)):
            if '定量' in MiddlenormAB[index]:
                dlindex.append(index)
        
        normAB = []
        ZP_Method_precursor_ion = []
        ZP_Method_product_ion = []

        for i in range(len(dlindex)):
            normAB.append(MiddlenormAB[dlindex[i]].split('定量')[0])
            ZP_Method_precursor_ion.append(MiddleZP_Method_precursor_ion[dlindex[i]])
            ZP_Method_product_ion.append(MiddleZP_Method_product_ion[dlindex[i]])

        if InstrumentFactory == "AB" and Project!='氨基酸和酰基肉碱':
            if normAB == [] or len(normAB)!=CompoundsNum:
                error_message = '未在后台管理系统里规范设置仪器条件(分析物名称中定量指示词设置不规范)，请检查并规范设置后重新提交数据!'
                return render(request, 'report/error.html', locals())

        # 六 后台管理系统-各项目参数设置-PT指标设置里找到是否设置了每个化合物的单位
        PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
        UnitList = PTAccept_Dict[list(PTAccept_Dict)[2]]
        DigitsList = PTAccept_Dict['Digits']

        # 有效位数
        DigitsList2 = []
        for i in range(CompoundsNum):
            DigitsList2.append(Digits)
        
        if DigitsList != DigitsList2:
            DigitsList = DigitsList2

        # 单位
        UnitList2 = []
        for i in range(CompoundsNum):
            UnitList2.append(Unit)
        
        if UnitList != UnitList2 or ('' in UnitList or UnitList==[]):
            UnitList = UnitList2
        
        # 七 9个验证指标数据提取及操作日志添加
        
        # 1 精密度
        if request.POST["quota"] == "精密度":
            # 1.1 重复性精密度
            if request.POST["jmd"] == "重复性精密度":
                namejmd = "重复性精密度"
                files = request.FILES.getlist('fileuploads')
                if Project=='氨基酸和酰基肉碱':
                    Result = jmd.JMD_AAAC_fileread(files,reportinfo,namejmd,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,AdminInfo_dict,Digits)  
                    return render(request, 'report/project/Jmd_AAAC.html', locals())
                elif Project=='尿液有机酸':
                    Result = jmd.JMD_UOA_fileread(files,reportinfo,namejmd,Digits)  
                    return render(request, 'report/project/Jmd_UOA.html', locals())
                elif Project=='极长链脂肪酸':
                    Result = jmd.JMD_VLCFA_fileread(files,reportinfo,Project,namejmd,Digits)  
                    return render(request, 'report/project/Jmd_VLCFA.html', locals())
                elif Project=='红细胞脂肪酸':
                    Result = jmd.JMD_RBC_fileread(files,reportinfo,Project,namejmd,Digits) 
                    return render(request, 'report/project/Jmd_VLCFA.html', locals())
                else:
                    Result = jmd.IntraP_fileread(files,reportinfo,namejmd,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据"+":"+namejmd, operator = Lname, time = Ltime)

            # 1.2 中间精密度
            elif request.POST["jmd"] == "中间精密度":
                namejmd = "中间精密度"
                files = request.FILES.getlist('fileuploads')
                if InstrumentPlatform == "UV":
                    Result = jmd.IntraP_fileread(files,reportinfo,namejmd,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
                else:
                    if Project=='氨基酸和酰基肉碱':
                        Result = jmd.JMD_AAAC_fileread(files,reportinfo,namejmd,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,AdminInfo_dict,Digits)
                        return render(request, 'report/project/Jmd_AAAC.html', locals())
                    elif Project=='尿液有机酸':
                        Result = jmd.JMD_UOA_fileread(files,reportinfo,namejmd,Digits)  
                        return render(request, 'report/project/Jmd_UOA.html', locals())
                    elif Project=='极长链脂肪酸':
                        Result = jmd.JMD_VLCFA_fileread(files,reportinfo,Project,namejmd,Digits)  
                        return render(request, 'report/project/Jmd_VLCFA.html', locals())
                    elif Project=='红细胞脂肪酸':
                        Result = jmd.JMD_RBC_fileread(files,reportinfo,Project,namejmd,Digits) 
                        return render(request, 'report/project/Jmd_VLCFA.html', locals())
                    else:
                        Result = jmd.InterP_fileread(files,reportinfo,namejmd,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据"+":"+namejmd, operator = Lname, time = Ltime)

            return render(request, 'report/project/Jmd.html', locals())


        # 2 正确度
        elif request.POST["quota"] == "正确度":

            # 2.1 PT
            if request.POST["zqd"] == "PT":
                files = request.FILES.getlist('fileuploads')

                # 判断是否为25OHD项目
                if "25OHD" in Project:
                    Result = Accuracy.PT_25OHD_fileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList,UnitList)
                elif "氨基酸和酰基肉碱" in Project:
                    Result = Accuracy.PT_AACC_fileread(files,reportinfo,Digits)
                    return render(request, 'report/project/PT_AACC.html', locals())
                else:
                    Result = Accuracy.PTfileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList,UnitList)
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：PT", operator = Lname, time = Ltime)
                return render(request, 'report/project/PT.html', locals())

            # 2.2 加标回收率
            elif request.POST["zqd"] == "加标回收":
                files = request.FILES.getlist('fileuploads')
                ic(DetectionPlatform)

                if DetectionPlatform == '治疗药物检测平台':
                    ic('加标回收新方法')
                    Result = Accuracy.Recyclefileread_new(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
                    ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：加标回收率", operator = Lname, time = Ltime)
                    return render(request, 'report/project/Recycle_new.html', locals())
                else:
                    Result = Accuracy.Recyclefileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
                    ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：加标回收率", operator = Lname, time = Ltime)
                    return render(request, 'report/project/Recycle.html', locals())

            # 2.3 仪器比对
            elif request.POST["zqd"] == "仪器比对":
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：仪器比对", operator = Lname, time = Ltime)
                return render(request, 'report/project/InstrumentCompare.html', locals())

            # 2.4 留样复查
            elif request.POST["zqd"] == "留样复查":
                files = request.FILES.getlist('fileuploads')
                if Project=='极长链脂肪酸':
                    Result = Accuracy.KeepSamplesForReview_VLCFA_fileread(files,reportinfo,Digits)  
                    ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：留样复查", operator = Lname, time = Ltime)
                    return render(request, 'report/project/PT.html', locals())
                elif "红细胞脂肪酸" in Project:
                    Result = Accuracy.KeepSamplesForReview_RBC_fileread(files,reportinfo,Digits)
                    return render(request, 'report/project/PT.html', locals())
                elif "尿蝶呤" in Project:
                    return render(request, 'report/project/KeepSamplesForReview_NPBP.html', locals())
                else:
                    Result = Accuracy.KeepSamplesForReviewfileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,AdminInfo_dict,DigitsList,KeepSamplesForReview_Dict,Digits)      
                    return render(request, 'report/project/KeepSamplesForReview.html', locals())
        
        # 3 分析灵敏度与分析测量范围(Analytical Sensitivity and Analytical Measurement Range)
        
        elif request.POST["quota"] == "分析灵敏度与分析测量范围":

            # 3.1 方法定量限与线性范围(Limit of Quantitation and Linearity,LOQ)
            if request.POST["amr"] == "方法定量限与线性范围":
                files = request.FILES.getlist('fileuploads')

                if "氨基酸和酰基肉碱" in Project:
                    Result = amr.LOQ_AACC_fileread(files,reportinfo,Digits)
                    return render(request, 'report/project/LOQ_AACC.html', locals())

                else:
                    # 判断上传的数据文件(不是图片文件)是1个还是多个
                    data_uploadfile_num = 0 
                    for file in files:
                        if '.png' not in file.name and ".jpg" not in file.name and ".JPG" not in file.name and ".PNG" not in file.name and ".jpeg" not in file.name:
                            data_uploadfile_num +=1
                    
                    if data_uploadfile_num == 1:
                        Result = amr.LOQfileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList,Digits)  
                    else:
                        Result = amr.LOQMultiplefileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)    
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：方法定量限与线性范围(LOQ)", operator = Lname, time = Ltime)   
                return render(request, 'report/project/LOQ.html', locals())

            # 3.2 方法检出限(Limit of Detection,LOD)
            elif request.POST["amr"] == "方法检出限":
                files = request.FILES.getlist('fileuploads')
                Result = amr.LODfileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：方法检出限(LOD)", operator = Lname, time = Ltime)   
                return render(request, 'report/project/LOD.html', locals())
            elif request.POST["amr"] == "结论":
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：AMR最终结论", operator = Lname, time = Ltime)  
                return render(request, 'report/project/AMR_conclusion.html', locals())

        elif request.POST["quota"] == "临床可报告范围":
            if request.POST["crr"] == "不做验证":
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：临床可报告范围(不做验证)", operator = Lname, time = Ltime)  
                return render(request, 'report/project/CRRspecial.html', locals())
            else:
                files = request.FILES.getlist('fileuploads')
                Result = crr.CRRfileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：临床可报告范围(稀释倍数)", operator = Lname, time = Ltime) 
                return render(request, 'report/project/CRRgeneral.html', locals())

        elif request.POST["quota"] == "基质特异性":
            files = request.FILES.getlist('fileuploads')
            Result = ms.MSfileread(files,reportinfo)
            ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：基质特异性", operator = Lname, time = Ltime) 
            return render(request, 'report/project/MS.html', locals())

        elif request.POST["quota"] == "基质效应":
            files = request.FILES.getlist('fileuploads')
            Result = Matrix_effect.Matrix_effect_fileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
            ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：基质效应", operator = Lname, time = Ltime) 
            return render(request, 'report/project/Matrix_effect.html', locals())

        elif request.POST["quota"] == "携带效应":        
            if request.POST["carryover"] == "9个样本":
                files = request.FILES.getlist('fileuploads')
                if Project=='尿液有机酸':
                    Result = Carry_over.Carryover_AACC_fileread_9(files,reportinfo,Digits)
                    ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：携带效应(9个样本)", operator = Lname, time = Ltime) 
                    return render(request, 'report/project/Carryover_AACC_9.html', locals())
                elif Project=='极长链脂肪酸' or Project=='红细胞脂肪酸':
                    Result = Carry_over.Carryover_VLCFA_fileread_9(files,reportinfo,Digits)
                    ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：携带效应(9个样本)", operator = Lname, time = Ltime) 
                    return render(request, 'report/project/Carryover_AACC_9.html', locals())
                else:
                    Result = Carry_over.Carryover_9sample_fileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
                    ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：携带效应(9个样本)", operator = Lname, time = Ltime) 
                    return render(request, 'report/project/Carryovergeneral.html', locals())
            elif request.POST["carryover"] == "21个样本":
                files = request.FILES.getlist('fileuploads')
                if Project=='氨基酸和酰基肉碱':
                    Result = Carry_over.Carryover_AACC_fileread_21(files,reportinfo,Digits)
                    ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：携带效应(21个样本)", operator = Lname, time = Ltime) 
                    return render(request, 'report/project/Carryover_AACC_21.html', locals())
            
                else:
                    Result = Carry_over.Carryover_21sample_fileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
                    ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：携带效应(21个样本)", operator = Lname, time = Ltime) 
                    return render(request, 'report/project/Carryoverspecial.html', locals())      

        elif request.POST["quota"] == "样品稳定性":
            if request.POST["stability"] == "样品储存稳定性":   
                namestability = "样品储存稳定性"  
                files = request.FILES.getlist('fileuploads')
                Result = Sample_Stability.store_fileread(files,reportinfo,namestability,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：样品储存稳定性", operator = Lname, time = Ltime) 
            elif request.POST["stability"] == "样品处理后稳定性":    
                namestability = "样品处理后稳定性"  
                files = request.FILES.getlist('fileuploads')
                Result = Sample_Stability.handle_fileread(files,reportinfo,namestability,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList) 
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：样品处理后稳定性", operator = Lname, time = Ltime) 
            return render(request, 'report/project/Sample_Stability.html', locals())

        elif request.POST["quota"] == "参考区间":
            if request.POST["referenceinterval"] == "参考区间建立":     
                files = request.FILES.getlist('fileuploads')
                Result = Sample_ReferenceInterval.create_fileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：参考区间建立", operator = Lname, time = Ltime) 
                return render(request, 'report/project/RI_Create.html', locals())
            elif request.POST["referenceinterval"] == "参考区间验证":        
                files = request.FILES.getlist('fileuploads')
                Result = Sample_ReferenceInterval.quote_fileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList)
                ReportLog.objects.create(reportinfo_id=Lid, operation = "上传数据：参考区间验证", operator = Lname, time = Ltime) 
                return render(request, 'report/project/RI_quote.html', locals())

    else:
        DetectionPlatformList = []  # 检测平台列表，需传到verification.html
        ProjectList = []
        MiddleTable = OtherSetup.objects.all()

        for i in MiddleTable:
            if i.DetectionPlatform not in DetectionPlatformList:
                DetectionPlatformList.append(i.DetectionPlatform)
        DetectionPlatformList.sort()

        for i in range(len(DetectionPlatformList)):
            ProjectList.append([])
            MiddleTable = OtherSetup.objects.filter(DetectionPlatform=DetectionPlatformList[i])
            for j in MiddleTable:
                if j.Project not in ProjectList[i]:
                    ProjectList[i].append(j.Project)

    return render(request, 'report/verification.html', locals())


# 报告生成界面
def get_generation_page(request):

    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    # 查看用户所属平台及项目组
    try:
        userid =  User.objects.get(first_name=name).id
        currentplatform = Profile.objects.get(user_id=userid).DetectionPlatform
    except:
        error_message = "用户名有重复！"
        return render(request, 'report/error.html', locals())

    # 各归属部门只能看到自己平台下的项目
    try:
        if currentplatform=="微量营养素检测平台" or currentplatform=="遗传代谢病检测平台" or currentplatform=="治疗药物检测平台" or currentplatform=="内分泌检测平台" or currentplatform=="研发与创新平台":
            data = ReportInfo.objects.filter(DetectionPlatform=currentplatform)
        elif currentplatform=="临床服务一部":
            data = ReportInfo.objects.filter(Q(DetectionPlatform="微量营养素检测平台") | Q(DetectionPlatform="治疗药物检测平台"))
        elif currentplatform=="临床服务二部":
            data = ReportInfo.objects.filter(Q(DetectionPlatform="治疗药物检测平台") | Q(DetectionPlatform="内分泌检测平台")| Q(DetectionPlatform="微量营养素检测平台"))
        elif currentplatform=="内分泌检测平台&研发与创新平台":
            data = ReportInfo.objects.filter(Q(DetectionPlatform="内分泌检测平台") | Q(DetectionPlatform="研发与创新平台"))
        else:
            data = ReportInfo.objects.all()
    except:
        data = ReportInfo.objects.all()
    return render(request, 'report/generation.html', locals())

# 最终报告预览/删除界面(点击报告预览/删除后跳转界面)
def get_report_page(request, id, operation):

    # 错误报告删除代码
    '''
    report = ReportInfo.objects.filter(id=id)
    report.delete()
    data = ReportInfo.objects.all()
    return render(request, 'report/generation.html', {"data": data})
    '''

    # 一 用户相关信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    # 二 报告基本信息抓取
    # 基本参数(从ReportInfo表中抓取信息)
    DetectionPlatform = ReportInfo.objects.get(id=id).DetectionPlatform  # 检测平台
    InstrumentPlatform = ReportInfo.objects.get(id=id).InstrumentPlatform  # 仪器平台
    InstrumentFactory = ReportInfo.objects.get(id=id).InstrumentFactory # 仪器厂家
    InstrumentNum = ReportInfo.objects.get(id=id).InstrumentNum  # 仪器编号
    Project = ReportInfo.objects.get(id=id).Project  # 检测项目
    status = ReportInfo.objects.get(id=id).status # 报告状态
    Protocol_ID1 = ReportInfo.objects.get(id=id).Protocol_ID1 # 英文代码
    Protocol_ID2 = ReportInfo.objects.get(id=id).Protocol_ID2 # 中文代码
    verifytime = ReportInfo.objects.get(id=id).verifytime # 初始验证时间
    
    if '25OHD' in Project:
        target_date = datetime.date(2024, 1, 1)
        if verifytime <= target_date:
            ConversionofunitsShow = 1
        else:
            ConversionofunitsShow = 0

    elif 'AE' in Project:
        target_date = datetime.date(2024, 1, 20)
        if verifytime <= target_date:
            ConversionofunitsShow = 1
        else:
            ConversionofunitsShow = 0


    AdminInfo_dict = related_OtherSetup(InstrumentNum,Project,id)

    # 中英文标题等(从OtherSetup表中抓取信息)
    ChineseTitle = AdminInfo_dict["ChineseTitle"] # 中文标题
    EnglishTitle = AdminInfo_dict["EnglishTitle"]  # 英文标题
    Unit = AdminInfo_dict["Unit"]  # 单位
    Digits = AdminInfo_dict["Digits"]  # 有效位数
    CompoundsNum = int(AdminInfo_dict["CompoundsNum"])  # 化合物个数
    if not Protocol_ID1:
        Protocol_ID1 = AdminInfo_dict["Protocol_ID1"]  # Protocol_ID1
        Protocol_ID2 = AdminInfo_dict["Protocol_ID2"]  # Protocol_ID2

    # 仪器型号、色谱柱
    Column = AdminInfo_dict["Column"]
    InstrumentModel = AdminInfo_dict["InstrumentModel"]

    # 各化合物单位、有效位数(PT可接受标准处设置)
    UnitsList = AdminInfo_dict["PTAccept_Dict"]["Units"]  # 每个化合物单位列表
    DigitsList = AdminInfo_dict["PTAccept_Dict"]["Digits"]  # 每个化合物有效位数列表
    UnitsNorm = AdminInfo_dict["PTAccept_Dict"]["norm"]
    UnitsDict = {}
    Digitsdict = {}

    # 25OHD项目的有效位数，PT可接受标准处仅设置一个25OHD化合物
    if Project =="25OHD" or Project =="末梢血25OHD":
        UnitsNorm = ['25OHD2','25OHD3']
    elif Project =="AD-质谱法":
        UnitsNorm = ['25-OH-D2','25-OH-D3','VA']
    elif Project =="PTAD-25OHD":
        UnitsNorm = ['PTAD-25OHD2','PTAD-25OHD3']

    if is_list_empty(UnitsList):
        UnitsList = []
        for i in range(CompoundsNum):
            UnitsList.append(Unit)
    else:
        pass

    for i in range(len(UnitsNorm)):
        UnitsDict[UnitsNorm[i]] = UnitsList[i]

    if is_list_empty(DigitsList):
        DigitsList = []
        for i in range(CompoundsNum):
            DigitsList.append(Digits)
    else:
        pass

    for i in range(len(UnitsNorm)):
        Digitsdict[UnitsNorm[i]] = DigitsList[i]
    



    
    try:
        SubmitPerson = ReportFlowChart.objects.get(reportinfo_id=id,operation="报告提交").operator
        SubmitTime = ReportFlowChart.objects.get(reportinfo_id=id,operation="报告提交").time
        CheckPerson = ReportFlowChart.objects.get(reportinfo_id=id,operation="助理主任审核").operator
        CheckTime = ReportFlowChart.objects.get(reportinfo_id=id,operation="助理主任审核").time
    except:
        pass

    #  三 报告具体数据抓取
    #  验证原因
    try:
        ValidationReason = Validation_Reason.objects.get(reportinfo_id=id).reason 
    except:
        ValidationReason = "验证原因未设置"

    YSprojects = ['全血七项', '尿钠钾镁钙', '尿铜锌铅', '血清碘', '尿碘', '血清锂铜锌硒', '全血硒']

    # 总标题索引从6开始  -- 6
    titleindex = 6  

    if DetectionPlatform=="ICP-MS":
        tableindex = 2  # ICP-MS没有液相梯度条件
    else:
        tableindex = 3  # 总表格索引从3开始。表1质谱参数，表2液相梯度条件

    # ---------------------------------------精密度（每个化合物一个表格）---------------------------------------
    JMDindex = titleindex  # 精密度主标题索引 6

    # 1  重复性精密度数据
    PNjmdindex = 0  # 重复性精密度副标题索引   6.1

    tablePNindex_start = tableindex # 第一个化合物的表格索引  表3
    tablePNindex_end = tableindex+CompoundsNum-1 # 最后一个化合物的表格索引  以3个化合物为例，表3+3-1=5

    IntraP_MaxCV = AdminInfo_dict["IntraP_MaxCV"] # 最大允许CV

    if Project == '氨基酸和酰基肉碱':
        PNjmd_data = jmd.extractjmdData_AACC(id,Digits,namejmd = '重复性精密度')
    elif Project == '尿液有机酸':
        PNjmd_data = jmd.extractjmdData_UOA(id,namejmd = '重复性精密度')
    else:
        PNjmd_data = jmd.extractPNjmdData(id,Digitsdict,IntraP_MaxCV)

    
    try:
        if PNjmd_data["JMD_dict"]:
            PNjmdindex += 1  # 重复性精密度副标题索引+1  6.2
            if Project == '氨基酸和酰基肉碱':
                tableindex += 2
            elif Project == '尿液有机酸':
                tableindex += 1
            else:
                tableindex += CompoundsNum
    except:
        pass


    # 2 中间精密度数据
    PJjmdindex = PNjmdindex  # 中间精密度副标题索引

    tablePJindex_start = tableindex
    tablePJindex_end = tableindex+CompoundsNum-1

    InterP_MaxCV = AdminInfo_dict["InterP_MaxCV"] # 最大允许CV

    if Project == '氨基酸和酰基肉碱':
        PJjmd_data = jmd.extractjmdData_AACC(id,Digits,namejmd = '中间精密度')
    elif Project == '尿液有机酸':
        PJjmd_data = jmd.extractjmdData_UOA(id,namejmd = '中间精密度')
    else:
        PJjmd_data = jmd.related_PJjmd(id,Digitsdict,InterP_MaxCV)
    try:
        if PJjmd_data["JMD_dict"]:
            PJjmdindex += 1  # 中间精密度副标题索引+1  -- 6.2
            if Project == '氨基酸和酰基肉碱':
                tableindex += 2
            elif Project == '尿液有机酸':
                tableindex += 1
            else:
                tableindex += CompoundsNum
    except:
        pass

    # 3 精密度结论数据
    JMDconclusionindex = PJjmdindex
    tableJMDconclusionindex = tableindex  # 精密度结论表格索引,不管几个化合物，最终结论都只有一个表格

    try:
        if PNjmd_data["JMD_dict"] and PJjmd_data["JMD_dict"]:
            jmdconclusion_data = jmd.related_jmdendconclusion(id)
        
            if jmdconclusion_data:
                JMDconclusionindex += 1  # 精密度结论副标题索引+1 -- 6.3
                tableindex += 1
    except:
        pass
    
    try:
        if PNjmd_data["JMD_dict"] or PJjmd_data["JMD_dict"]:  # 如果有重复性精密度和中间精密度,总标题索引+1
            titleindex += 1 # -- 7
    except:
        pass

    # --------------------------------------- 正确度（每个化合物一个表格）---------------------------------------

    ZQDindex = titleindex # 正确度主标题索引 

    # 1  PT
    PTindex = 0  # PT副标题索引  7.1

    PT_data = Accuracy.related_PT(id,Digitsdict,Project)

    try:
        if PT_data["PT_dict"]:
            if Project !='血斑CAH二级筛查':
                if Project == '氨基酸和酰基肉碱':
                    PTindex += 1 # # 正确度副标题索引+1  7.2
                    tablePTindex_start = tableindex # 第一个化合物表格索引
                    tablePTindex_end = tableindex+len(PT_data["PT_dict"])-1 # 最后一个化合物的表格索引
                    tableindex = tableindex+len(PT_data["PT_dict"]) # 总表格索引+n
                else:
                    PTindex += 1 # # 正确度副标题索引+1  7.2
                    tablePTindex_start = tableindex # 第一个化合物表格索引
                    tablePTindex_end = tableindex+CompoundsNum-PT_data['delcount']-1 # 最后一个化合物的表格索引
                    tableindex = tableindex+CompoundsNum-PT_data['delcount'] # 总表格索引+n
            else:
                
                PTindex += 1 # # 正确度副标题索引+1  7.2
                tablePTindex_start = tableindex # 第一个化合物表格索引
                tablePTindex_end = tableindex+1 # 最后一个化合物的表格索引
                tableindex = tableindex+2 # 总表格索引+n

    except:
        pass
    
    # 25OHD项目PT仅需一个表格
    if "25OHD" in Project:
        tableindex -=1


    # 2 加标回收率
    Recycleindex = PTindex # --7.1
    Recycle_data = Accuracy.related_recycle(id,Digitsdict)

    try:
        if Recycle_data['Recycle_dict']:
            Recycleindex += 1 # --7.2
            tableRecycleindex_start = tableindex
            tableRecycleindex_end = tableindex+CompoundsNum-Recycle_data['delcount']-1
            tableindex = tableindex+CompoundsNum-Recycle_data['delcount']
    except:
        pass

    # 3 仪器比对
    InstrumentCompareindex = Recycleindex

    # 仪器比对描述性文字
    InstrumentCompare_data = InstrumentCompare.objects.filter(reportinfo_id=id)
    InstrumentCompare_text = []
    for i in InstrumentCompare_data:
        InstrumentCompare_text.append(i.textarea)
    
    if InstrumentCompare_data:
        InstrumentCompareindex += 1

    # 4 留样复查
    KeepSamplesForReviewindex = InstrumentCompareindex

    KSFR_Enddict = {}
    KSFR_Explanation_dict = {}
    KeepSamplesForReviewDetail_NPBPrecords = ''
    
    if "尿蝶呤" in Project:
        KeepSamplesForReviewDetail_NPBPrecords = KeepSamplesForReviewDetail_NPBPTable.objects.all()
    else:
        KeepSamplesForReviewMainTable_data = KeepSamplesForReviewMainTable.objects.filter(reportinfo_id=id)

        for i in KeepSamplesForReviewMainTable_data:
            KSFR_Explanation_dict[i.Experimentnum] = i.Explanation

            KSFR_Enddict[i.Experimentnum] = {}
            keepsamplesforreviewmaintable = KeepSamplesForReviewMainTable.objects.get(reportinfo_id=id,Experimentnum=i.Experimentnum)
            KeepSamplesForReviewDetailTable_data = KeepSamplesForReviewDetailTable.objects.filter(keepsamplesforreviewmaintable=keepsamplesforreviewmaintable)

            for index, item in enumerate(KeepSamplesForReviewDetailTable_data):
                KSFR_Enddict[i.Experimentnum]['ROW'+str(index)] = [item.SerialNumber,item.CompoundName,item.Result,item.AbnormalFlag,item.NormalLowValue,item.NormalHighValue]

    ic(KSFR_Explanation_dict)
    ic(KSFR_Enddict)
    ic(KeepSamplesForReviewDetail_NPBPrecords)

    for key, value in KSFR_Explanation_dict.items():
        KSFR_Explanation_dict[key] = (
            value.replace("与已批准报告结果一致；", "临床符合性一致；")
                .replace("复查结果", "结果")
                .replace("与已批准报告结果一致", "临床符合性一致；")
        )

    if KSFR_Enddict or KeepSamplesForReviewDetail_NPBPrecords:
        KeepSamplesForReviewindex += 1

    try:
        if PT_data["PT_dict"] or Recycle_data['Recycle_dict'] or InstrumentCompare_text or KSFR_Enddict or KeepSamplesForReviewDetail_NPBPrecords:
            titleindex += 1  # 8
    except:
        pass
    
    # --------------------------------------- AMR（每个化合物一个表格）---------------------------------------
    
    AMRindex = titleindex  # AMR主标题索引

    if Project in YSprojects:

        # 2 LOD
        LODindex = 0
        tableLODindex = tableindex
        
        # pictureLODindex_start = pictureindex
        # pictureLODindex_end = pictureindex+CompoundsNum-1

        LOD_data = amr.related_LOD(id)

        # 有数据和图片,同时增加表格和图片索引
        try:
            if LOD_data['LOD_dict'] and LOD_data["objs"]:       
                LODindex += 1
                # pictureindex += CompoundsNum
                tableindex += 1

            # 没有图片,不增加图片索引
            elif LOD_data["LOD_dict"]:
                LODindex += 1
                tableindex += 1
            
            else:
                pass
        except:
            pass


        # 1 LOQ
        LOQindex = LODindex
        pictureindex = 1  # 总图片索引
        tableLOQindex_start = tableindex
        if Project == "血清中6种类固醇激素":
            tableLOQindex_end = tableindex+CompoundsNum+1
        else:
            tableLOQindex_end = tableindex+CompoundsNum-1
        pictureLOQindex_start = pictureindex

        LOQ_data = amr.related_AMR(id,Digitsdict,Project,Unit,UnitsList)

        # 有数据和图片,同时增加表格和图片索引
        try:
            if LOQ_data["AMR_dict"] and LOQ_data["objs"]:
                pictureLOQindex_end = pictureindex+len(LOQ_data["objs"])-1
                LOQindex += 1
                pictureindex += len(LOQ_data["objs"])  # 总图片索引
                tableindex += CompoundsNum

            # 没有图片,不增加图片索引
            elif LOQ_data["AMR_dict"]:
                
                LOQindex += 1
                if Project == "血清中6种类固醇激素":
                    tableindex = tableindex+CompoundsNum+2
                else:
                    tableindex += CompoundsNum
            
            else:
                pass
        except:
            pass

    else:
        # 1 LOQ
        LOQindex = 0
        pictureindex = 1  # 总图片索引
        tableLOQindex_start = tableindex
        if Project == "血清中6种类固醇激素":
            tableLOQindex_end = tableindex+CompoundsNum+1
        else:
            tableLOQindex_end = tableindex+CompoundsNum-1
        pictureLOQindex_start = pictureindex

        LOQ_data = amr.related_AMR(id,Digitsdict,Project,Unit,UnitsList)

        # 有数据和图片,同时增加表格和图片索引
        try:
            if LOQ_data["AMR_dict"] and LOQ_data["objs"]:
                pictureLOQindex_end = pictureindex+len(LOQ_data["objs"])-1
                LOQindex += 1
                pictureindex += len(LOQ_data["objs"])  # 总图片索引
                tableindex += CompoundsNum

            # 没有图片,不增加图片索引
            elif LOQ_data["AMR_dict"]:
                
                LOQindex += 1
                if Project == "血清中6种类固醇激素":
                    tableindex = tableindex+CompoundsNum+2
                else:
                    tableindex += CompoundsNum
            
            else:
                pass
        except:
            pass
        

        # 2 LOD
        LODindex = LOQindex
        tableLODindex = tableindex
        pictureLODindex_start = pictureindex
        pictureLODindex_end = pictureindex+CompoundsNum-1

        LOD_data = amr.related_LOD(id)

        # 有数据和图片,同时增加表格和图片索引
        try:
            if LOD_data['LOD_dict'] and LOD_data["objs"]:
                
                LODindex += 1
                pictureindex += CompoundsNum
                tableindex += 1

            # 没有图片,不增加图片索引
            elif LOD_data["LOD_dict"]:
                LODindex += 1
                tableindex += 1
            
            # 没有表格,不增加表格索引
            elif LOD_data["objs"]:
                LODindex += 1
                # tableindex += 1
            
            else:
                pass
        except:
            pass


    # 3 AMRconclusion
    AMRconclusionindex = LODindex
    tableAMRconclusionindex = tableindex

    AMRconclusion_data = amr.related_AMRconclusion(id)

    try:
        if AMRconclusion_data["AMRconclusion_dict"]:
            AMRconclusionindex += 1
            tableindex += 1
    except:
        pass
    
    try:
        if LOQ_data["AMR_dict"] or LOD_data:
            titleindex += 1
    except:
        pass
        
    # --------------------------------------- 稀释倍数（每个化合物一个表格）---------------------------------------
    
    CRRindex = titleindex # CRR主标题索引

    # 判断是否进行了稀释倍数验证
    DilutionVerify = 1

    CRR2_data = CRR2.objects.filter(reportinfo_id=id)

    CRR2_dict = {}  # 最终需要的字典
    CRR2_norm = []  # 待测物质列表

    for i in CRR2_data:
        if i.norm not in CRR2_norm:
            CRR2_norm.append(i.norm)
    
    for i in CRR2_norm:
        CRR2_dict[i] = CRR2.objects.get(reportinfo_id=id, norm=i).crr  # 每个待测物质对应的临床可报告范围
    
    tableCRRindex = tableindex

    if CRR2_dict:

        DilutionVerify = 0
        tableindex += 1
        titleindex += 1
    
    else:
        # 进行稀释倍数验证      
        Dilutionindex = 0

        if Project == '氨基酸和酰基肉碱':
            Dilution_data = crr.related_CRR_AACC(id,Digits)
            tableDilutionindex_start = tableindex
            tableDilutionindex_end = tableindex+len(Dilution_data["CRR_dict"])-1

            try:
                if Dilution_data["CRR_dict"]:
                    Dilutionindex += 1
                    titleindex += 1

                    tableindex += len(Dilution_data["CRR_dict"])+1
            except:
                pass
            
        else:
            Dilution_data = crr.related_CRR(id,Digitsdict,Digits,Unit)
            tableDilutionindex_start = tableindex
            if Project == '全血七项':
                tableDilutionindex_end = tableindex
                try:
                    if Dilution_data["CRR_dict"]:
                        Dilutionindex += 1
                        titleindex += 1

                        tableindex += 2
                except:
                    pass
            else:
                tableDilutionindex_end = tableindex+CompoundsNum-1
                try:
                    if Dilution_data["CRR_dict"]:
                        Dilutionindex += 1
                        titleindex += 1

                        tableindex += CompoundsNum+1
                except:
                    pass

    # ---------------------------------------------- 基质特异性 --------------------------------------------------
    MSindex = titleindex
    pictureMSindex_start = pictureindex
    
    MS_data = ms.related_MS(id)
    if MS_data:
        titleindex += 1
        pictureMSindex_end = pictureindex+len(MS_data["MS_table"])-1

    # --------------------------------------- 基质效应（每个化合物一个表格）---------------------------------------
    Matrix_effectindex = titleindex # 基质效应主标题索引

    tableMatrix_effectindex_start = tableindex
    tableMatrix_effectindex_end = tableindex+CompoundsNum-1

    Matrix_effect_data = Matrix_effect.related_Matrix_effect(id,Digitsdict)
    try:
        if Matrix_effect_data["Matrixeffect_dict"]:
            titleindex += 1
            tableindex += CompoundsNum
    except:
        pass

    # --------------------------------------- 携带效应 ---------------------------------------
    Carryoverindex = titleindex # 携带效应主标题索引

    if Project == '氨基酸和酰基肉碱':
        Carryover_data = Carry_over.related_Carryover_AACC(id,Digits)
    else:
        Carryover_data = Carry_over.related_Carryover(id,Digitsdict,DigitsList,Digits,Project)

    try:
        if Carryover_data["Carryover_dict"]: 
            titleindex += 1

            # 依据化合物个数，判断需要增加的表格索引
            import math
            tableCarryoverindex_start = tableindex
            tableCarryoverindex_end = tableindex + math.ceil(CompoundsNum/7)-1
            tableindex += math.ceil(CompoundsNum/7)
    except:
        pass

    # --------------------------------------- 样品稳定性 ---------------------------------------
    # 1 数据抓取与参数设置
    Stability_data = Sample_Stability.data_scrap(id)  # 抓取数据库中的数据
    Stabilityindex = titleindex  # 设置标题索引
    tableStabilityindex_start = tableindex  # 设置第一个表格索引
    tableStabilityindex_end = tableindex+CompoundsNum*3-1

    # 2 如果存在数据，自增标题索引和表格索引
    try:
        if Stability_data["Room_conclevel_list"] or Stability_data["textlist"]:
            titleindex += 1
            tableindex += CompoundsNum*2-1
    except:
        pass

    # --------------------------------------- 参考区间 ---------------------------------------
    # 1 数据抓取与参数设置
    Reference_Interval_data = Sample_ReferenceInterval.data_scrap(id)  # 抓取数据库中的数据
    Reference_Interval_index = titleindex  # 设置标题索引
    table_Reference_Interval_index_start = tableindex+1  # 设置第一个表格索引,参考区间在一个表格中显示
    # table_Reference_Interval_index_end = tableindex+CompoundsNum*2-1 # 设置最后一个表格索引索引

    try:
        if Reference_Interval_data["Referenceinterval_dict"]:
            titleindex += 1
            tableindex += 1
    except:
        pass


    # 四 报告描述性内容抓取

    IntraP_MaxCV = int(AdminInfo_dict["IntraP_MaxCV"])
    InterP_MaxCV = int(AdminInfo_dict["InterP_MaxCV"])

    # 验证指标描述性内容
    IntraP_Texts = AdminInfo_dict["IntraP_Texts"]
    InterP_Texts = AdminInfo_dict["InterP_Texts"]
    PT_Texts = AdminInfo_dict["PT_Texts"]
    Recycle_Texts = AdminInfo_dict["Recycle_Texts"]
    KeepSamplesForReview_Texts = AdminInfo_dict["KeepSamplesForReview_Texts"]
    LOQ_Texts = AdminInfo_dict["LOQ_Texts"]
    LOD_Texts = AdminInfo_dict["LOD_Texts"]
    CRR_Texts = AdminInfo_dict["CRR_Texts"]
    MS_Texts = AdminInfo_dict["MS_Texts"]
    MatrixEffect_Texts = AdminInfo_dict["MatrixEffect_Texts"]
    Carryover_Texts = AdminInfo_dict["Carryover_Texts"]
    HandleStability_Texts = AdminInfo_dict["HandleStability_Texts"]
    ReferenceInterval_Texts = AdminInfo_dict["ReferenceInterval_Texts"]

    ic(KeepSamplesForReview_Texts)

    # 仪器条件描述性内容
    ZPMethodTexts = AdminInfo_dict["ZPMethodTexts"]
    YXMethodTexts = AdminInfo_dict["YXMethodTexts"]
    DetectionEquipmentTexts = AdminInfo_dict["DetectionEquipmentTexts"]
    AuxiliaryEquipmentTexts = AdminInfo_dict["AuxiliaryEquipmentTexts"]
    ReagentsTexts = AdminInfo_dict["ReagentsTexts"]
    ic(ReagentsTexts)
    
    ConsumablesTexts = AdminInfo_dict["ConsumablesTexts"]
    SamplePrepareTexts = AdminInfo_dict["SamplePrepareTexts"]

    # 表格内容
    ZPMethod_Dict = AdminInfo_dict["ZPMethod_Dict"]
    ZPMethod_Dict_key = []
    for key in ZPMethod_Dict:
        ZPMethod_Dict_key.append(key)

    ZPMethodResult = {}
    if ZPMethod_Dict[ZPMethod_Dict_key[0]]:
        for j in range(len(ZPMethod_Dict[ZPMethod_Dict_key[0]])):
            ZPMethodResult['ROW'+str(j)]=[]

        for j in range(len(ZPMethod_Dict[ZPMethod_Dict_key[0]])):
            for i in range(len(ZPMethod_Dict_key)):
                ZPMethodResult['ROW'+str(j)].append(ZPMethod_Dict[ZPMethod_Dict_key[i]][j])

    # ZPMethod_DF = pd.DataFrame(data=ZPMethod_Dict).to_html(justify="center",index=False,classes='MSMethodTable')

    YXMethod_Dict = AdminInfo_dict["YXMethod_Dict"]
    YXMethod_Dict_key = []
    for key in YXMethod_Dict:
        YXMethod_Dict_key.append(key)

    YXMethodResult = {}
    try:
        if YXMethod_Dict[YXMethod_Dict_key[0]]:
            for j in range(len(YXMethod_Dict[YXMethod_Dict_key[0]])):
                YXMethodResult['ROW'+str(j)]=[]

            for j in range(len(YXMethod_Dict[YXMethod_Dict_key[0]])):
                for i in range(len(YXMethod_Dict_key)):
                    YXMethodResult['ROW'+str(j)].append(YXMethod_Dict[YXMethod_Dict_key[i]][j])
    except:
        pass

    # YXMethod_DF = pd.DataFrame(data=YXMethod_Dict).to_html(justify="center",index=False,classes='YXMethodTable')

    YXMethod2_Dict = AdminInfo_dict["YXMethod2_Dict"]
    YXMethod2_Dict_key = []
    for key in YXMethod2_Dict:
        YXMethod2_Dict_key.append(key)

    YXMethod2Result = {}

    try:
        if YXMethod2_Dict[YXMethod2_Dict_key[0]]:
            for j in range(len(YXMethod2_Dict[YXMethod2_Dict_key[0]])):
                YXMethod2Result['ROW'+str(j)]=[]

            for j in range(len(YXMethod2_Dict[YXMethod2_Dict_key[0]])):
                for i in range(len(YXMethod2_Dict_key)):
                    YXMethod2Result['ROW'+str(j)].append(YXMethod2_Dict[YXMethod2_Dict_key[i]][j])
    except:
        pass

    # YXMethod2_DF = pd.DataFrame(data=YXMethod2_Dict).to_html(justify="center",index=False,classes='YXMethod2Table')

    Reagents_Dict = AdminInfo_dict["Reagents_Dict"]
    Reagents_Dict_key = []
    for key in Reagents_Dict:
        Reagents_Dict_key.append(key)

    ReagentsResult = {}
    if Reagents_Dict[Reagents_Dict_key[0]]:
        for j in range(len(Reagents_Dict[Reagents_Dict_key[0]])):
            ReagentsResult['ROW'+str(j)]=[]

        for j in range(len(Reagents_Dict[Reagents_Dict_key[0]])):
            for i in range(len(Reagents_Dict_key)):
                ReagentsResult['ROW'+str(j)].append(Reagents_Dict[Reagents_Dict_key[i]][j])

    Reagents_Dict_key1 = list(Reagents_Dict.keys())[0]
    # Reagents_DF = pd.DataFrame(data=Reagents_Dict).to_html(justify="center",index=False,classes='ReagentsTable')
    
    Endconclusion = "由以上各参数验证可知，本方法的精密度（重复性精密度和中间精密度）、正确度（PT,加标回收率,仪器比对,留样复查）、分析灵敏度、分析测量范围、临床可报告范围、基质特异性、基质效应、携带效应、样品稳定性均满足临床开展要求，本方法可以在FXS-YZ26仪器上进行血清雌二醇、雌酮项目临床样本的日常检测。"

    Endconclusion = Endconclusion.replace('FXS-YZ26', InstrumentNum)

    # 判断Project中是否包含仪器编号，如有需在最终结论中切除
    if "-YZ" in Project:
        UpdateProject = Project.split("-YZ")[0]
    elif "-YX" in Project:
        UpdateProject = Project.split("-YX")[0]
    elif "-MS" in Project:
        UpdateProject = Project.split("-MS")[0]
    else:
        UpdateProject = Project
    Endconclusion = Endconclusion.replace('血清雌二醇、雌酮', UpdateProject)

    try:
        if not LOQ_data["AMR_dict"]:      
            Endconclusion = Endconclusion.replace('分析灵敏度、分析测量范围、', '')
    except:
        pass

    if not MS_data:
        Endconclusion = Endconclusion.replace('基质特异性、', '')

    try:
        if not Matrix_effect_data["Matrixeffect_dict"]:
            Endconclusion = Endconclusion.replace('基质效应、', '')
    except:
        pass
    
    try:
        if not(Dilution_data["CRR_dict"] or CRR2_dict):
            Endconclusion = Endconclusion.replace('临床可报告范围、', '')
    except:
        pass

    # 精密度
    try:
        if not PNjmd_data["JMD_dict"] and not PJjmd_data["JMD_dict"]:
            Endconclusion = Endconclusion.replace('精密度（重复性精密度和中间精密度）、', '')
    except:
        pass
    
    try:
        if not PNjmd_data["JMD_dict"]:
            Endconclusion = Endconclusion.replace('重复性精密度和', '')

    except:
        pass

    try:
        if not PJjmd_data["JMD_dict"]:
            Endconclusion = Endconclusion.replace('和中间精密度', '')
    except:
        pass

    # 正确度
    try:
        if not PT_data["PT_dict"] and not Recycle_data['Recycle_dict'] and not InstrumentCompare_text and not KSFR_Enddict:
            Endconclusion = Endconclusion.replace('正确度（PT,加标回收率,仪器比对,留样复查）、', '')
    except:
        pass
    
    try:
        if not PT_data["PT_dict"]:
            Endconclusion = Endconclusion.replace('PT,', '')
    except:
        pass

    try:
        if not Recycle_data['Recycle_dict']:
            Endconclusion = Endconclusion.replace('加标回收率,', '')
    except:
        pass

    try:
        if InstrumentCompare_text == []:   
            Endconclusion = Endconclusion.replace('仪器比对,', '')
    except:
        pass
    
    try:
        if not KSFR_Enddict:
            Endconclusion = Endconclusion.replace(',留样复查', '')
    except:
        pass
    
    
    try:
        if not Carryover_data["Carryover_dict"]:
            Endconclusion = Endconclusion.replace('、携带效应', '')
    except:
        pass
    
    try:
        if not(Stability_data["Room_conclevel_list"]):
            Endconclusion = Endconclusion.replace('、样品稳定性', '')
    except:
        pass

    if not Reference_Interval_data["Referenceinterval_dict"]:
        Endconclusion = Endconclusion.replace('、参考区间', '')

    if id == 424 or Project == '极长链脂肪酸' or Project == '红细胞脂肪酸':
        Endconclusion = Endconclusion.replace('PT', '留样复查')
    
    if Project == '氨基酸和酰基肉碱':
        Endconclusion = Endconclusion.replace('临床可报告范围', '分析灵敏度')
    
    if Project == '尿液有机酸':
        Endconclusion = Endconclusion.replace('留样复查', '临床符合性')
    return render(request, 'report/Report_Operation.html', locals())

# 删除及编辑
def get_reportoperate_page(request,id):

    operation = request.POST["operation"]
    Project = request.POST["Project"]
    if operation =="edit":
        Protocol_ID1_str = request.POST["Protocol_ID1"]
        Protocol_ID2_str = request.POST["Protocol_ID2"]
        ValidationReason_str = request.POST["ValidationReason"]

        ReportInfo.objects.filter(id=id).update(Protocol_ID1 = Protocol_ID1_str)  # 更新Protocol_ID1

        ReportInfo.objects.filter(id=id).update(Protocol_ID2 = Protocol_ID2_str)  # 更新Protocol_ID2
        try:
            Validation_Reason.objects.get(reportinfo_id=id)
            Validation_Reason.objects.filter(reportinfo_id=id).update(reason =  ValidationReason_str)
        except:
            Validation_Reason.objects.create(reportinfo_id=id,reason =  ValidationReason_str)

    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    # 查看用户所属平台及项目组
    try:
        userid =  User.objects.get(first_name=name).id
        currentplatform = Profile.objects.get(user_id=userid).DetectionPlatform
    except:
        error_message = "用户名有重复！"
        return {"error_message": error_message}

    # 数据删除及报告日志功能添加
    Lname = name
    Ltime = time.strftime('%Y-%m-%d %H:%M:%S',time.localtime())
    Lid = id

    if request.method == 'POST':
        # id = int(request.POST.getlist("id")[0])
        quotalist = request.POST.getlist("quota")

        if 'all' not in quotalist:
            if '重复性精密度' in quotalist:
                JMD.objects.filter(reportinfo_id=id, namejmd='重复性精密度').delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：重复性精密度", operator = Lname, time = Ltime)

            if '中间精密度' in quotalist:
                JMD.objects.filter(reportinfo_id=id, namejmd='中间精密度').delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：中间精密度", operator = Lname, time = Ltime)

            if 'PT' in quotalist:
                if Project!='血斑CAH二级筛查':
                    PT.objects.filter(reportinfo_id=id).delete()
                else:
                    PTDBS.objects.filter(reportinfo_id=id).delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：PT", operator = Lname, time = Ltime)

            if '加标回收率' in quotalist:
                RECYCLE.objects.filter(reportinfo_id=id).delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：加标回收率", operator = Lname, time = Ltime)

            if '留样复查' in quotalist:
                if "尿蝶呤" in Project:
                    KeepSamplesForReviewDetail_NPBPTable.objects.filter(reportinfo_id=id).delete()
                else:
                    KeepSamplesForReviewMainTable.objects.filter(reportinfo_id=id).delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：留样复查", operator = Lname, time = Ltime)

            if '仪器比对' in quotalist:
                InstrumentCompare.objects.filter(reportinfo_id=id).delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：仪器比对", operator = Lname, time = Ltime)

            if '方法定量限与线性范围' in quotalist:
                AMR.objects.filter(reportinfo_id=id).delete()
                AMRpicture.objects.filter(reportinfo_id=id).delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：方法定量限与线性范围(LOQ)", operator = Lname, time = Ltime)

            if '方法检出限' in quotalist:
                LOD.objects.filter(reportinfo_id=id).delete()
                LODpicture.objects.filter(reportinfo_id=id).delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：方法检出限(LOD)", operator = Lname, time = Ltime)

            if 'AMR最终结论' in quotalist:
                AMRconsluion.objects.filter(reportinfo_id=id).delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：AMR最终结论", operator = Lname, time = Ltime)

            if '稀释倍数' in quotalist:
                CRR.objects.filter(reportinfo_id=id).delete()
                CRR2.objects.filter(reportinfo_id=id).delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：临床可报告范围(稀释倍数)", operator = Lname, time = Ltime)
                

            if '基质特异性' in quotalist:
                MS.objects.filter(reportinfo_id=id).delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：基质特异性", operator = Lname, time = Ltime)

            if '基质效应' in quotalist:
                Matrixeffect.objects.filter(reportinfo_id=id).delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：基质效应", operator = Lname, time = Ltime)

            if '携带效应' in quotalist:
                Carryover.objects.filter(reportinfo_id=id).delete()
                Carryover2.objects.filter(reportinfo_id=id).delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：携带效应", operator = Lname, time = Ltime)
            
            if '稳定性' in quotalist:
                Stability.objects.filter(reportinfo_id=id).delete()
                ReportLog.objects.create(reportinfo_id=Lid, operation = "删除数据：样品处理后稳定性", operator = Lname, time = Ltime)

        else:
            report = ReportInfo.objects.filter(id=id)
            report.delete()

        try:
            if currentplatform=="微量营养素检测平台" or currentplatform=="遗传代谢病检测平台" or currentplatform=="治疗药物检测平台" or currentplatform=="内分泌检测平台" or currentplatform=="研发与创新平台":
                data = ReportInfo.objects.filter(DetectionPlatform=currentplatform)
            elif currentplatform=="临床服务一部":
                data = ReportInfo.objects.filter(Q(DetectionPlatform="微量营养素检测平台") | Q(DetectionPlatform="遗传代谢病检测平台"))
            elif currentplatform=="临床服务二部":
                data = ReportInfo.objects.filter(Q(DetectionPlatform="治疗药物检测平台") | Q(DetectionPlatform="内分泌检测平台")| Q(DetectionPlatform="微量营养素检测平台"))
            else:
                data = ReportInfo.objects.all()
        except:
            data = ReportInfo.objects.all()
        return render(request, 'report/generation.html', locals())


# 在报告生成界面点击继续验证时跳转的界面
def get_verifyagain_page(request, id):

    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    
    DetectionPlatform_verifyagain = ReportInfo.objects.get(id=id).DetectionPlatform  
    InstrumentPlatform_verifyagain = ReportInfo.objects.get(id=id).InstrumentPlatform
    InstrumentFactory_verifyagain = ReportInfo.objects.get(id=id).InstrumentFactory
    InstrumentNum_verifyagain = ReportInfo.objects.get(id=id).InstrumentNum
    Project_verifyagain = ReportInfo.objects.get(id=id).Project   
    verifyoccasion_verifyagain = ReportInfo.objects.get(id=id).verifyoccasion

    return render(request, 'report/verification.html', locals())

# 验证时机保存
def JMDsave(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    if request.method == 'POST':
        InstrumentNum = request.POST["InstrumentNum"].strip() # 仪器编号,strip()的作用是去除前后空格
        DetectionPlatform = request.POST["DetectionPlatform"]  # 检测平台
        Project = request.POST["Project"]  # 检测项目
        InstrumentPlatform = request.POST["InstrumentPlatform"]  # 仪器平台(液质,液相,ICP-MS...)       
        InstrumentFactory = request.POST["InstrumentFactory"] # 仪器厂家(AB,Agilent...)
        verifyoccasion = request.POST["verifyoccasion"]
        id = request.POST["Lid"]

        reportinfo = ReportInfo.objects.get(id = id)

        if Validation_Reason.objects.filter(reportinfo_id=reportinfo): 
            Validation_Reason.objects.filter(reportinfo_id=reportinfo).update(reason=verifyoccasion)
        else:
            Validation_Reason.objects.create(reportinfo=reportinfo, reason=verifyoccasion)

        HttpResponse = "精密度及验证时机数据保存成功!"
        return render(request, 'report/Datasave.html', locals())

# PT数据保存
def PTsave(request):
    print("调用PTsave")

    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']
    
    # 提取PT.html中的数据，并存入数据库
    if request.method == 'POST':

        # 1 基本信息提取
        InstrumentNum = request.POST["InstrumentNum"].strip() # 仪器编号,strip()的作用是去除前后空格
        DetectionPlatform = request.POST["DetectionPlatform"]  # 检测平台
        Project = request.POST["Project"]  # 检测项目
        InstrumentPlatform = request.POST["InstrumentPlatform"]  # 仪器平台(液质,液相,ICP-MS...)       
        # InstrumentFactory = request.POST["InstrumentFactory"] # 仪器厂家(AB,Agilent...)
        verifyoccasion = request.POST["verifyoccasion"]
        id = request.POST["Lid"]

        # 2 模板信息提取
        templates = request.POST["templates"]  # 模板

        # 3 数据抓取

        if Project=='血斑CAH二级筛查':
            PT_DBSdict = eval(str(request.POST.getlist("PT_DBSdict")[0]))
            PT_num = int(request.POST.getlist("PT_num")[0])  # PT样本数
            id = request.POST["Lid"]

            Experimentnum = []
            for key in PT_DBSdict.keys():
                Experimentnum.append(key)

            for i in range(1, PT_num+1):
                string_17OHP = "17-OHP"+str(i)
                string_A4 = "A4"+str(i)
                string_Cortisol = "Cortisol"+str(i)
                string_11DF = "11DF"+str(i)
                string_21DF = "21DF"+str(i)
                string_Ratio = "Ratio"+str(i)
                string_CA = "CA"+str(i)

                PT_DBSdict[Experimentnum[i-1]].append(request.POST.get(string_17OHP))
                PT_DBSdict[Experimentnum[i-1]].append(request.POST.get(string_A4))
                PT_DBSdict[Experimentnum[i-1]].append(request.POST.get(string_Cortisol))
                PT_DBSdict[Experimentnum[i-1]].append(request.POST.get(string_11DF))
                PT_DBSdict[Experimentnum[i-1]].append(request.POST.get(string_21DF))
                PT_DBSdict[Experimentnum[i-1]].append(request.POST.get(string_Ratio))
                PT_DBSdict[Experimentnum[i-1]].append(request.POST.get(string_CA))
        

            reportinfo = ReportInfo.objects.get(id = id)
            insert_list = []
            for key,value in PT_DBSdict.items():
                insert_list.append(PTDBS(reportinfo=reportinfo, Experimentnum=key, OHP17_1=value[0],A4_1=value[1],Cortisol_1=value[2],
                DF11_1=value[3],DF21_1=value[4],Ratio_1=value[5],CA_1=value[6],OHP17_2=value[7],A4_2=value[8],Cortisol_2=value[9],
                DF11_2=value[10],DF21_2=value[11],Ratio_2=value[12],CA_2=value[13]))

            PTDBS.objects.bulk_create(insert_list)
            HttpResponse = "PT数据保存成功!"
            return render(request, 'report/Datasave.html', locals())
        
        else:
            if Project=='氨基酸和酰基肉碱':
                PT_dict = eval(str(request.POST.getlist("PT_dict")[0]))
                lowaccept = []  # 可接受区间下限列表
                upaccept = []  # 可接受区间上限列表
                PTpass = []  # 是否通过列表
                # PTshow=[] # 是否展示当前PT结果列表
                PT_num = int(request.POST.getlist("PT_num")[0])  # PT样本数

                for i in range(1, PT_num+1):
                    string_lowaccept = "lowaccept"+str(i)
                    string_upaccept = "upaccept"+str(i)
                    string_pass = "pass"+str(i)
                    string_show = "show"+str(i)
                    lowaccept.append(request.POST.getlist(string_lowaccept))
                    upaccept.append(request.POST.getlist(string_upaccept))
                    PTpass.append(request.POST.getlist(string_pass))
                    # PTshow.append('1')

                PT_norm = []  # 待测物质列表
                for i in PT_dict.keys():
                    PT_norm.append(i)
                
                ic(PT_norm)

                PT_judgenum = 0
                for i in range(PT_num):
                    for j in range(len(PT_norm)):
                        PT_dict[PT_norm[j]][i].append(lowaccept[i][j])
                        PT_dict[PT_norm[j]][i].append(upaccept[i][j])
                        PT_dict[PT_norm[j]][i].append(PTpass[i][j])

                        # if PTshow[i][j] == "1":
                        #     PT_dict[PT_norm[j]][i].append(lowaccept[i][j])
                        #     PT_dict[PT_norm[j]][i].append(upaccept[i][j])
                        #     PT_dict[PT_norm[j]][i].append(PTpass[i][j])
                        
                        # # PTshow为0时保存""
                        # else:
                        #     PT_dict[PT_norm[j]][i].append("不显示")
                        #     PT_dict[PT_norm[j]][i].append("不显示")
                        #     PT_dict[PT_norm[j]][i].append("不显示")
                    

                        # if PTpass[i][j] == "不通过":
                        #     PT_judgenum += 1


                reportinfo = ReportInfo.objects.get(id = id)

                ic(PT_dict)

                if PT_judgenum == 0:
                    insert_list = []
                    for i in PT_norm:
                        for j in range(len(PT_dict[i])):
                            insert_list.append(PT(reportinfo=reportinfo, norm=i, templates="1",Experimentnum=PT_dict[i][j][0], value=PT_dict[i][j][1],
                                                accept1=PT_dict[i][j][2], accept2=PT_dict[i][j][3], PT_pass=PT_dict[i][j][4], target="",received="",bias=""))

                    PT.objects.bulk_create(insert_list)
                    HttpResponse = "PT数据保存成功!"
                    return render(request, 'report/Datasave.html', locals())


            else:
                # 模板1:存取可接受区间的数据
                if templates=="1":
                    PT_dict = eval(str(request.POST.getlist("PT_dict")[0]))
                    lowaccept = []  # 可接受区间下限列表
                    upaccept = []  # 可接受区间上限列表
                    PTpass = []  # 是否通过列表
                    PTshow=[] # 是否展示当前PT结果列表
                    PT_num = int(request.POST.getlist("PT_num")[0])  # PT样本数

                    for i in range(1, PT_num+1):
                        string_lowaccept = "lowaccept"+str(i)
                        string_upaccept = "upaccept"+str(i)
                        string_pass = "pass"+str(i)
                        string_show = "show"+str(i)
                        lowaccept.append(request.POST.getlist(string_lowaccept))
                        upaccept.append(request.POST.getlist(string_upaccept))
                        PTpass.append(request.POST.getlist(string_pass))
                        PTshow.append(request.POST.getlist(string_show))

                    PT_norm = []  # 待测物质列表
                    for i in PT_dict.keys():
                        PT_norm.append(i)

                    PT_judgenum = 0
                    for i in range(PT_num):
                        for j in range(len(PT_norm)):

                            # PTshow为1时将其他数据结果保存到数据库
                            try:
                                if PTshow[i][j] == "1":
                                    PT_dict[PT_norm[j]][i].append(lowaccept[i][j])
                                    PT_dict[PT_norm[j]][i].append(upaccept[i][j])
                                    PT_dict[PT_norm[j]][i].append(PTpass[i][j])
                                
                                # PTshow为0时保存""
                                else:
                                    PT_dict[PT_norm[j]][i].append("不显示")
                                    PT_dict[PT_norm[j]][i].append("不显示")
                                    PT_dict[PT_norm[j]][i].append("不显示")
                            

                                if PTpass[i][j] == "不通过":
                                    PT_judgenum += 1

                            except:
                                pass

                    reportinfo = ReportInfo.objects.get(id = id)

                    if PT_judgenum == 0:
                        insert_list = []
                        for i in PT_norm:
                            for j in range(len(PT_dict[i])):
                                insert_list.append(PT(reportinfo=reportinfo, norm=i, templates="1",Experimentnum=PT_dict[i][j][0], value=PT_dict[i][j][1],
                                                    accept1=PT_dict[i][j][2], accept2=PT_dict[i][j][3], PT_pass=PT_dict[i][j][4], target="",received="",bias=""))

                        PT.objects.bulk_create(insert_list)
                        HttpResponse = "PT数据保存成功!"
                        return render(request, 'report/Datasave.html', locals())

                    else:
                        if DetectionPlatform=="研发与创新平台":
                            insert_list = []
                            for i in PT_norm:
                                for j in range(len(PT_dict[i])):
                                    insert_list.append(PT(reportinfo=reportinfo, norm=i, templates="1",Experimentnum=PT_dict[i][j][0], value=PT_dict[i][j][1],
                                                        accept1=PT_dict[i][j][2], accept2=PT_dict[i][j][3], PT_pass=PT_dict[i][j][4], target="",received="",bias=""))

                            PT.objects.bulk_create(insert_list)
                        HttpResponse = "PT验证结果中含有不通过数据,请核对后重新提交!"
                        return render(request, 'report/Warning.html', locals())

                # 模板2:存取可接受模板的数据
                else:       
                    PT_dict = eval(str(request.POST.getlist("PT_dict")[0]))
                    targetcolname = request.POST["targetcolname"]
                    ic(targetcolname)

                    PTtarget = []  # 靶值列表
                    PTbias = []  # 偏移或绝对差值列表
                    PTpass = []  # 是否通过列表
                    PTshow = [] # 是否展示当前PT结果列表
                    PT_num = int(request.POST.getlist("PT_num")[0])  # PT样本数

                    for i in range(1, PT_num+1):
                        string_target = "PTtarget"+str(i)
                        string_bias = "bias"+str(i)
                        string_pass = "pass"+str(i)
                        string_show = "show"+str(i)
                        PTtarget.append(request.POST.getlist(string_target))
                        PTbias.append(request.POST.getlist(string_bias))
                        PTpass.append(request.POST.getlist(string_pass))
                        PTshow.append(request.POST.getlist(string_show))

                    PT_norm = []  # 待测物质列表
                    for i in PT_dict.keys():
                        PT_norm.append(i)

                    PT_judgenum = 0
                    for i in range(PT_num):
                        for j in range(len(PT_norm)):
                            # PTshow为1时将其他数据结果保存到数据库
                            if PTshow[i][j] == "1":
                                if "靶值" in targetcolname:
                                    PT_dict[PT_norm[j]][i].append(PTtarget[i][j])
                                    PT_dict[PT_norm[j]][i].append(PTbias[i][j])
                                    PT_dict[PT_norm[j]][i].append(PTpass[i][j])
                                else:
                                    PT_dict[PT_norm[j]][i].append(PTtarget[i][j]+"-"+targetcolname)
                                    PT_dict[PT_norm[j]][i].append(PTbias[i][j])
                                    PT_dict[PT_norm[j]][i].append(PTpass[i][j])
                            
                            # PTshow为0时保存""
                            else:
                                PT_dict[PT_norm[j]][i].append("不显示")
                                PT_dict[PT_norm[j]][i].append("不显示")
                                PT_dict[PT_norm[j]][i].append("不显示")

                            if PTpass[i][j] == "不通过":
                                PT_judgenum += 1

                    reportinfo = ReportInfo.objects.get(id=id)

                    if PT_judgenum == 0:
                        # 判断是否为25-OH-D项目

                        # 1 不是25-OH-D项目
                        if "25OHD" not in Project:
                            insert_list = []
                            for i in PT_norm:
                                for j in range(len(PT_dict[i])):
                                    insert_list.append(PT(reportinfo=reportinfo, norm=i, templates="2",Experimentnum=PT_dict[i][j][0], value=PT_dict[i][j][1],
                                                        target=PT_dict[i][j][3], received=PT_dict[i][j][2], bias=PT_dict[i][j][4], PT_pass=PT_dict[i][j][5],
                                                        accept1="",accept2=""))

                            PT.objects.bulk_create(insert_list)

                        # # 2 是25-OH-D项目
                        else:
                            insert_list = []
                            for i in PT_norm:
                                for j in range(len(PT_dict[i])):
                                
                                    # 2 只显示总D结果,D2和D3结果不显示
                                    insert_list.append(PT(reportinfo=reportinfo, norm=i, templates="2",Experimentnum=PT_dict[i][j][0], 
                                                            value=PT_dict[i][j][1]+"-"+PT_dict[i][j][2]+"-"+PT_dict[i][j][3],target=PT_dict[i][j][5], received=PT_dict[i][j][4], bias=PT_dict[i][j][6], PT_pass=PT_dict[i][j][7],
                                                            accept1="",accept2=""))

                            PT.objects.bulk_create(insert_list)
                        HttpResponse = "PT数据保存成功!"
                        return render(request, 'report/Datasave.html', locals())

                    else:
                        if DetectionPlatform=="研发与创新平台":
                            insert_list = []
                            for i in PT_norm:
                                for j in range(len(PT_dict[i])):
                                    insert_list.append(PT(reportinfo=reportinfo, norm=i, templates="2",Experimentnum=PT_dict[i][j][0], value=PT_dict[i][j][1],
                                                        target=PT_dict[i][j][3], received=PT_dict[i][j][2], bias=PT_dict[i][j][4], PT_pass=PT_dict[i][j][5],
                                                        accept1="",accept2=""))

                            PT.objects.bulk_create(insert_list)
                        HttpResponse = "PT验证结果中含有不通过数据,请核对后重新提交!"
                        return render(request, 'report/Warning.html', locals())


def PT_AACCsave(request):
    if request.method == 'POST':
        id = request.POST["Lid"]
        PT_num = int(request.POST["PT_num"])
        ic(PT_num)

        reportinfo = ReportInfo.objects.get(id=id)
        norm_list = request.POST.getlist('norm')
        Experimentnum_list = request.POST.getlist('Experimentnum')
        value_list = request.POST.getlist('value')
        # accept1_list = request.POST.getlist('accept1')
        accept2_list = request.POST.getlist('accept2')
        PT_pass_list = request.POST.getlist('PT_pass')
        
        for i in range(len(norm_list)):
            for j in range(PT_num):
                PT.objects.create(
                    reportinfo=reportinfo,
                    Experimentnum=Experimentnum_list[i*PT_num+j],
                    norm=norm_list[i],
                    value=value_list[i*PT_num+j],
                    templates='0',
                    accept1='',
                    accept2=accept2_list[i*PT_num+j],
                    PT_pass=PT_pass_list[i*PT_num+j],
                    target = '',
                    received = '',
                    bias = ''      
                )

        HttpResponse = "PT数据保存成功"
        return render(request, 'report/Datasave.html', locals())

def Recyclesave(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    # level = UserInfo_dict['level']

    # 提取Recycle.html中的数据，并存入数据库   
    if request.method == 'POST':

        # 1 基本信息提取
        InstrumentNum = request.POST["InstrumentNum"].strip() # 仪器编号,strip()的作用是去除前后空格
        DetectionPlatform = request.POST["DetectionPlatform"]  # 检测平台
        Project = request.POST["Project"]  # 检测项目
        InstrumentPlatform = request.POST["InstrumentPlatform"]  # 仪器平台(液质,液相,ICP-MS...)       
        InstrumentFactory = request.POST["InstrumentFactory"] # 仪器厂家(AB,Agilent...)
        verifyoccasion = request.POST["verifyoccasion"]
        id = request.POST["Lid"]

        # 2 提取html中的数据
        Recycle_dict = eval(str(request.POST.getlist("Recycle_enddict_savedata")[0])) # 需要提取数据保存字典，而不是数据展示字典
        theoryconc1 = request.POST.getlist("theoryconc1")
        theoryconc2 = request.POST.getlist("theoryconc2")
        theoryconc3 = request.POST.getlist("theoryconc3")
        endlowrecycle1 = request.POST.getlist("endlowrecycle1")
        endlowrecycle2 = request.POST.getlist("endlowrecycle2")
        endlowrecycle3 = request.POST.getlist("endlowrecycle3")
        endlowrecycle = [endlowrecycle1, endlowrecycle2, endlowrecycle3]

        endmedianrecycle1 = request.POST.getlist("endmedianrecycle1")
        endmedianrecycle2 = request.POST.getlist("endmedianrecycle2")
        endmedianrecycle3 = request.POST.getlist("endmedianrecycle3")
        endmedianrecycle = [endmedianrecycle1,endmedianrecycle2, endmedianrecycle3]

        endhighrecycle1 = request.POST.getlist("endhighrecycle1")
        endhighrecycle2 = request.POST.getlist("endhighrecycle2")
        endhighrecycle3 = request.POST.getlist("endhighrecycle3")
        endhighrecycle = [endhighrecycle1, endhighrecycle2, endhighrecycle3]

        falsecounter = request.POST.getlist("falsecounter")[0]
        
        norm = []  # 化合物列表
        for key in Recycle_dict.keys():
            norm.append(key)

        samnum = []  # 本底个数列表
        for key, value in Recycle_dict.items():
            samnum.append(len(value))

        if InstrumentPlatform != 'ICP-MS':
            samname = ["RecB-1", "RecB-2", "RecB-3"]  # 本底后缀
        else:
            samname = ["RecB-1", "RecB-3"]  # 本底后缀
        
        if Project == '血清游离甲状腺素和游离三碘甲状腺原氨酸' or Project == '血清游离睾酮':
            samname = ["RecB-1"]  # 本底后缀
            
        # 添加理论浓度，回收率
        for i in range(len(norm)):                  
            norm_dict = Recycle_dict[norm[i]]

            # 判断该化合物的结果是否需要显示
            norm_show = request.POST.get("show"+str(i+1))  

            if norm_show=="1": # 需要显示
                middlenum = int(len(samname))
                for j in range(samnum[i]):  # 循环每个化合物下的本底个数
                    norm_dict[samname[j]].append(theoryconc1[j+middlenum*i])
                    norm_dict[samname[j]].append(theoryconc2[j+middlenum*i])
                    norm_dict[samname[j]].append(theoryconc3[j+middlenum*i])
                    norm_dict[samname[j]].append(endlowrecycle1[j+middlenum*i])
                    norm_dict[samname[j]].append(endlowrecycle2[j+middlenum*i])
                    norm_dict[samname[j]].append(endlowrecycle3[j+middlenum*i])
                    norm_dict[samname[j]].append(endmedianrecycle1[j+middlenum*i])
                    norm_dict[samname[j]].append(endmedianrecycle2[j+middlenum*i])
                    norm_dict[samname[j]].append(endmedianrecycle3[j+middlenum*i])
                    norm_dict[samname[j]].append(endhighrecycle1[j+middlenum*i])
                    norm_dict[samname[j]].append(endhighrecycle2[j+middlenum*i])
                    norm_dict[samname[j]].append(endhighrecycle3[j+middlenum*i])

            else:
                for j in range(samnum[i]):  # 循环每个化合物下的本底个数
                    for k in range(12): # 12为3个理论浓度，9个回收率
                        norm_dict[samname[j]].append("不显示")

        reportinfo = ReportInfo.objects.get(id = id)

        level = ["L", "M", "H"]
        if int(falsecounter) == 0:
            insert_list = []
            for key, value in Recycle_dict.items():  # 循环本底
                for r, c in value.items():
                    for j in range(len(level)):
                        insert_list.append(RECYCLE(reportinfo=reportinfo, norm=key, Experimentnum=r, level=level[j],
                                                   sam_conc=c[j], theory_conc=c[j+12], end_conc1=c[3*j+3], end_conc2=c[3*j+4], 
                                                   end_conc3=c[3*j+5],end_recycle1=c[3*j+15], end_recycle2=c[3*j+16], end_recycle3=c[3*j+17]))

            RECYCLE.objects.bulk_create(insert_list)  # 这种保存数据方法较省时间
            HttpResponse = "加标回收率数据保存成功!"
            level = UserInfo_dict['level']
            return render(request, 'report/Datasave.html', locals())

        else:
            if DetectionPlatform=="研发与创新平台":
                insert_list = []
                for key, value in Recycle_dict.items():  # 循环本底
                    for r, c in value.items():
                        for j in range(len(level)):
                            insert_list.append(RECYCLE(reportinfo=reportinfo, norm=key, Experimentnum=r, level=level[j],
                                                    sam_conc=c[j], theory_conc=c[j+12], end_conc1=c[3*j+3], end_conc2=c[3*j+4], 
                                                    end_conc3=c[3*j+5],end_recycle1=c[3*j+15], end_recycle2=c[3*j+16], end_recycle3=c[3*j+17]))

                RECYCLE.objects.bulk_create(insert_list)  # 这种保存数据方法较省时间
            else:
                insert_list = []
                for key, value in Recycle_dict.items():  # 循环本底
                    for r, c in value.items():
                        for j in range(len(level)):
                            insert_list.append(RECYCLE(reportinfo=reportinfo, norm=key, Experimentnum=r, level=level[j],
                                                    sam_conc=c[j], theory_conc=c[j+12], end_conc1=c[3*j+3], end_conc2=c[3*j+4], 
                                                    end_conc3=c[3*j+5],end_recycle1=c[3*j+15], end_recycle2=c[3*j+16], end_recycle3=c[3*j+17]))

                RECYCLE.objects.bulk_create(insert_list)  # 这种保存数据方法较省时间
            HttpResponse = "加标回收率验证结果中含有不通过数据,请核对后重新提交!"
            level = UserInfo_dict['level']
            return render(request, 'report/Warning.html', locals())


def RecyclesaveNEW(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    # level = UserInfo_dict['level']

    # 提取Recycle.html中的数据，并存入数据库   
    if request.method == 'POST':

        # 1 基本信息提取
        InstrumentNum = request.POST["InstrumentNum"].strip() # 仪器编号,strip()的作用是去除前后空格
        DetectionPlatform = request.POST["DetectionPlatform"]  # 检测平台
        Project = request.POST["Project"]  # 检测项目
        InstrumentPlatform = request.POST["InstrumentPlatform"]  # 仪器平台(液质,液相,ICP-MS...)       
        InstrumentFactory = request.POST["InstrumentFactory"] # 仪器厂家(AB,Agilent...)
        verifyoccasion = request.POST["verifyoccasion"]
        id = request.POST["Lid"]

        # 2 提取html中的数据
        Recycle_dict = eval(str(request.POST.getlist("Recycle_enddict_savedata")[0])) # 需要提取数据保存字典，而不是数据展示字典
        theoryconc_LL = request.POST.getlist("theoryconc_LL")
        theoryconc_low = request.POST.getlist("theoryconc_low")
        theoryconc_M = request.POST.getlist("theoryconc_M")
        theoryconc_H = request.POST.getlist("theoryconc_H")

        endrecycle1_LL = request.POST.getlist("endrecycle1_LL")
        endrecycle2_LL = request.POST.getlist("endrecycle2_LL")
        endrecycle3_LL = request.POST.getlist("endrecycle3_LL")
        endrecycle4_LL = request.POST.getlist("endrecycle4_LL")
        endrecycle5_LL = request.POST.getlist("endrecycle5_LL")

        endrecycle1_low = request.POST.getlist("endrecycle1_low")
        endrecycle2_low = request.POST.getlist("endrecycle2_low")
        endrecycle3_low = request.POST.getlist("endrecycle3_low")
        endrecycle4_low = request.POST.getlist("endrecycle4_low")
        endrecycle5_low = request.POST.getlist("endrecycle5_low")
        # endlowrecycle = [endrecycle1_low, endrecycle2_low, endrecycle3_low]

        endrecycle1_M = request.POST.getlist("endrecycle1_M")
        endrecycle2_M = request.POST.getlist("endrecycle2_M")
        endrecycle3_M = request.POST.getlist("endrecycle3_M")
        endrecycle4_M = request.POST.getlist("endrecycle4_M")
        endrecycle5_M = request.POST.getlist("endrecycle5_M")
        # endmedianrecycle = [endrecycle1_M,endrecycle2_M, endrecycle3_M]

        endrecycle1_H = request.POST.getlist("endrecycle1_H")
        endrecycle2_H = request.POST.getlist("endrecycle2_H")
        endrecycle3_H = request.POST.getlist("endrecycle3_H")
        endrecycle4_H = request.POST.getlist("endrecycle4_H")
        endrecycle5_H = request.POST.getlist("endrecycle5_H")
        # endhighrecycle = [endrecycle1_H, endrecycle2_H, endrecycle3_H]

        falsecounter = request.POST.getlist("falsecounter")[0]
        
        norm = []  # 化合物列表
        for key in Recycle_dict.keys():
            norm.append(key)

        samnum = []  # 本底个数列表
        for key, value in Recycle_dict.items():
            samnum.append(len(value))

        samname = ["RecB-1"]  # 本底后缀
            
        # 添加理论浓度，回收率
        for i in range(len(norm)):                  
            norm_dict = Recycle_dict[norm[i]]

            # 判断该化合物的结果是否需要显示
            norm_show = request.POST.get("show"+str(i+1))  

            if norm_show=="1": # 需要显示
                middlenum = int(len(samname))
                for j in range(samnum[i]):  # 循环每个化合物下的本底个数
                    norm_dict[samname[j]].append(theoryconc_LL[j+middlenum*i])
                    norm_dict[samname[j]].append(theoryconc_low[j+middlenum*i])
                    norm_dict[samname[j]].append(theoryconc_M[j+middlenum*i])
                    norm_dict[samname[j]].append(theoryconc_H[j+middlenum*i])

                    norm_dict[samname[j]].append(endrecycle1_LL[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle2_LL[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle3_LL[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle4_LL[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle5_LL[j+middlenum*i])

                    norm_dict[samname[j]].append(endrecycle1_low[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle2_low[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle3_low[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle4_low[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle5_low[j+middlenum*i])

                    norm_dict[samname[j]].append(endrecycle1_M[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle2_M[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle3_M[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle4_M[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle5_M[j+middlenum*i])

                    norm_dict[samname[j]].append(endrecycle1_H[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle2_H[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle3_H[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle4_H[j+middlenum*i])
                    norm_dict[samname[j]].append(endrecycle5_H[j+middlenum*i])

            else:
                for j in range(samnum[i]):  # 循环每个化合物下的本底个数
                    for k in range(24):
                        norm_dict[samname[j]].append("不显示")

        reportinfo = ReportInfo.objects.get(id = id)

        level = ["LL","L", "M", "H"]

        ic(Recycle_dict)
        if int(falsecounter) == 0:
            insert_list = []
            for key, value in Recycle_dict.items():  # 循环本底
                for r, c in value.items():
                    for j in range(len(level)):
                        insert_list.append(RECYCLENEW(reportinfo=reportinfo, norm=key, Experimentnum=r, level=level[j],
                                                   sam_conc=c[0], theory_conc=c[j+21], 
                                                   end_conc1=c[5*j+1], end_conc2=c[5*j+2], end_conc3=c[5*j+3],end_conc4=c[5*j+4],end_conc5=c[5*j+5],
                                                   end_recycle1=c[5*j+25], end_recycle2=c[5*j+26], end_recycle3=c[5*j+27], end_recycle4=c[5*j+28], end_recycle5=c[5*j+29]))

            RECYCLENEW.objects.bulk_create(insert_list)  # 这种保存数据方法较省时间
            HttpResponse = "加标回收率数据保存成功!"
            level = UserInfo_dict['level']
            return render(request, 'report/Datasave.html', locals())

        else:
            # insert_list = []
            # for key, value in Recycle_dict.items():  # 循环本底
            #     for r, c in value.items():
            #         for j in range(len(level)):
            #             insert_list.append(RECYCLE(reportinfo=reportinfo, norm=key, Experimentnum=r, level=level[j],
            #                                     sam_conc=c[j], theory_conc=c[j+12], end_conc1=c[3*j+3], end_conc2=c[3*j+4], 
            #                                     end_conc3=c[3*j+5],end_recycle1=c[3*j+15], end_recycle2=c[3*j+16], end_recycle3=c[3*j+17]))

            # RECYCLE.objects.bulk_create(insert_list)  # 这种保存数据方法较省时间
            HttpResponse = "加标回收率验证结果中含有不通过数据,请核对后重新提交!"
            level = UserInfo_dict['level']
            return render(request, 'report/Warning.html', locals())


def InstrumentComparesave(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    if request.method == 'POST':
        # 接收验证基本信息，点击继续验证按钮时需用到
        InstrumentNum = request.POST["InstrumentNum"].strip() # 仪器编号,strip()的作用是去除前后空格
        DetectionPlatform = request.POST["DetectionPlatform"]  # 检测平台
        Project = request.POST["Project"]  # 检测项目
        InstrumentPlatform = request.POST["InstrumentPlatform"]  # 仪器平台(液质,液相,ICP-MS...)       
        InstrumentFactory = request.POST["InstrumentFactory"] # 仪器厂家(AB,Agilent...)
        verifyoccasion = request.POST["verifyoccasion"]
        id = request.POST["Lid"]
        
        textarea = request.POST["textarea"]

        reportinfo = ReportInfo.objects.get(id=id)
        InstrumentCompare.objects.create(reportinfo=reportinfo, textarea=textarea)

        HttpResponse = "仪器比对数据保存成功!"
        return render(request, 'report/Datasave.html', locals())

def KeepSamplesForReviewDetail_NPBPsave(request):
    if request.method == 'POST':
        # 从请求体中解析JSON数据
        data = json.loads(request.body).get('data', [])

        # 获取 Lid 值
        lid = json.loads(request.body).get('Lid')
        
        # 获取与 Lid 相关的 ReportInfo 对象，假设 ReportInfo 是另一个模型
        reportinfo = ReportInfo.objects.get(id=lid)  # 根据实际情况修改获取 reportinfo 的方式

        ic(data)

        for col_data in data:
            KeepSamplesForReviewDetail_NPBPTable.objects.create(
                reportinfo=reportinfo,
                PorN=col_data.get('col_1', ''),  # 获取阴阳性字段的数据
                date=col_data.get('col_2', ''),
                sample_number=col_data.get('col_3', ''),
                phe=col_data.get('col_4', ''),
                creatinine=col_data.get('col_5', ''),
                np_umol=col_data.get('col_6', ''),
                bp_umol=col_data.get('col_7', ''),
                np_mol=col_data.get('col_8', ''),
                bp_mol=col_data.get('col_9', ''),
                bio_percentage=col_data.get('col_10', ''),
                clinical_interpretation=col_data.get('col_11', ''),
                pt_substitution=col_data.get('col_12', ''),
                np2_umol=col_data.get('col_13', ''),
                bp2_umol=col_data.get('col_14', ''),
                np2_mol=col_data.get('col_15', ''),
                bp2_mol=col_data.get('col_16', ''),
                bio_percentage2=col_data.get('col_17', ''),
                bias_np=col_data.get('col_18', ''),
                bias_bp=col_data.get('col_19', ''),
                clinical_interpretation2=col_data.get('col_20', ''),
            )
        return JsonResponse({'status': 'success'})
    return JsonResponse({'status': 'fail'})


# LOQ数据保存
def LOQsave(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    if request.method == 'POST':
        
        # 接收验证基本信息，点击继续验证按钮时需用到
        InstrumentNum = request.POST["InstrumentNum"].strip() # 仪器编号,strip()的作用是去除前后空格
        DetectionPlatform = request.POST["DetectionPlatform"]  # 检测平台
        Project = request.POST["Project"]  # 检测项目
        InstrumentPlatform = request.POST["InstrumentPlatform"]  # 仪器平台(液质,液相,ICP-MS...)       
        InstrumentFactory = request.POST["InstrumentFactory"] # 仪器厂家(AB,Agilent...)
        verifyoccasion = request.POST["verifyoccasion"]
        id = request.POST["Lid"]

        if InstrumentPlatform == "液质" or InstrumentPlatform == "气质":
            judgenum = int(request.POST.getlist("judgenum")[0])  # 判断验证结果是否通过
            picturename = request.POST.getlist("picturename")
            AMR_id = int(request.POST.getlist("id")[0])
            objs = AMRpicture.objects.filter(reportinfo_id=AMR_id)

            if judgenum == 0:
                for index, i in enumerate(objs):
                    AMRpicture.objects.filter(img=i.img).update(name=picturename[index].strip())  # 更新数据库中的图片名称,去除前后空格
                HttpResponse = "方法定量限与线性范围数据保存成功!"
                return render(request, 'report/Datasave.html', locals())
            else:
                if Project == 'NPP-I':
                    for index, i in enumerate(objs):
                        AMRpicture.objects.filter(img=i.img).update(name=picturename[index].strip())  # 更新数据库中的图片名称,去除前后空格
                else:
                    for index, i in enumerate(objs):
                        AMRpicture.objects.filter(img=i.img).delete()  # 删除数据库中的图片
                HttpResponse = "方法定量限与线性范围验证结果中含有不通过数据,请核对后重新提交!"
                return render(request, 'report/Warning.html', locals())
        
        else:
            AMR_dict = eval(str(request.POST.getlist("AMR_dict")[0]))
            LOQ_num = int(request.POST.getlist("LOQ_num")[0])  # PT样本数
            LOQ_judge = request.POST["LOQ_judge"]  # 是否通过判断
            picturenum = int(request.POST["picturenum"])  # 图片个数

            # 预定义曲线点标识列表
            S=["AMR-S1","AMR-S2","AMR-S3","AMR-S4","AMR-S5","AMR-S6","AMR-S7","AMR-S8",
            "AMR-S9","AMR-S10","AMR-S11","AMR-S12","AMR-S13","AMR-S14","AMR-S15"] 

            # 获取AMR_dict中的key
            LOQ_norm = []
            for key in AMR_dict.keys():
                LOQ_norm.append(key)

            # 添加理论浓度
            theoryconclist = []
            for i in range(1, LOQ_num+1):
                theoryconc_string = "theoryconc"+str(i)
                theoryconclist.append(request.POST.getlist(theoryconc_string))

            for i in range(LOQ_num):
                for j in range(len(LOQ_norm)):
                    # 理论浓度添加到首位
                    AMR_dict[LOQ_norm[j]][S[i]].insert(0, theoryconclist[i][j])

            # 添加回收率
            recycle_one = []
            recycle_two = []
            recycle_three = []
            recycle_four = []
            recycle_five = []
            recycle_six = []

            for i in range(1, LOQ_num+1):
                recycle_one_string = "recycle_one"+str(i)
                recycle_two_string = "recycle_two"+str(i)
                recycle_three_string = "recycle_three"+str(i)
                recycle_four_string = "recycle_four"+str(i)
                recycle_five_string = "recycle_five"+str(i)
                recycle_six_string = "recycle_six"+str(i)
                recycle_one.append(request.POST.getlist(recycle_one_string))
                recycle_two.append(request.POST.getlist(recycle_two_string))
                recycle_three.append(request.POST.getlist(recycle_three_string))
                recycle_four.append(request.POST.getlist(recycle_four_string))
                recycle_five.append(request.POST.getlist(recycle_five_string))
                recycle_six.append(request.POST.getlist(recycle_six_string))

            for i in range(LOQ_num):
                for j in range(len(LOQ_norm)):
                    AMR_dict[LOQ_norm[j]][S[i]].append(recycle_one[i][j])
                    AMR_dict[LOQ_norm[j]][S[i]].append(recycle_two[i][j])
                    AMR_dict[LOQ_norm[j]][S[i]].append(recycle_three[i][j])
                    AMR_dict[LOQ_norm[j]][S[i]].append(recycle_four[i][j])
                    AMR_dict[LOQ_norm[j]][S[i]].append(recycle_five[i][j])
                    AMR_dict[LOQ_norm[j]][S[i]].append(recycle_six[i][j])

            # 添加平均回收率,检测值CV
            meanrecycle = []
            CV = []
            for i in range(1, LOQ_num+1):
                meanrecycle_string = "meanrecycle"+str(i)
                CV_string = "CV"+str(i)
                meanrecycle.append(request.POST.getlist(meanrecycle_string))
                CV.append(request.POST.getlist(CV_string))

            for i in range(LOQ_num):
                for j in range(len(LOQ_norm)):
                    AMR_dict[LOQ_norm[j]][S[i]].append(meanrecycle[i][j])
                    AMR_dict[LOQ_norm[j]][S[i]].append(CV[i][j])

            # 数据保存
            reportinfo = ReportInfo.objects.get(id=id)

            if LOQ_judge == "通过!":
                insert_list =[]
                for key,value in AMR_dict.items():
                    for r,c in value.items():
                        insert_list.append(AMR(reportinfo=reportinfo,Experimentnum=r,norm=key,therory_conc=c[0],test_conc1=c[1],test_conc2=c[2],
                        test_conc3=c[3],test_conc4=c[4],test_conc5=c[5],test_conc6=c[6],recycle1=c[7],recycle2=c[8],recycle3=c[9],recycle4=c[10],
                        recycle5=c[11],recycle6=c[12],meanrecycle=c[13],cvtest_conc=c[14]))

                AMR.objects.bulk_create(insert_list)

                # 图片保存
                if picturenum!=0:
                    picturename = request.POST.getlist("picturename")
                    AMR_id = int(request.POST.getlist("id")[0])
                    objs = AMRpicture.objects.filter(reportinfo_id=AMR_id)

                    for index, i in enumerate(objs):
                        AMRpicture.objects.filter(img=i.img).update(name=picturename[index])  # 更新数据库中的图片名称

                HttpResponse = "方法定量限与线性范围数据保存成功!"
                return render(request, 'report/Datasave.html', locals())

            else:
                HttpResponse = "方法定量限与线性范围验证结果中含有不通过数据,请核对后重新提交!"
                return render(request, 'report/Warning.html', locals())

def AMR2save(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    if request.method == 'POST':

        # 仪器编号,strip()的作用是去除前后空格
        InstrumentNum = request.POST["InstrumentNum"]
        group = request.POST["group"]  # 项目组
        project = request.POST["project"]  # 项目
        platform = request.POST["platform"]  # 仪器平台(液质,液相,ICP-MS...)
        InstrumentFactory = request.POST["InstrumentFactory"]  # 仪器厂家(AB,Agilent...)
        verifyoccasion = request.POST["verifyoccasion"]  # 验证时机

        dic_AMRsave = eval(str(request.POST.getlist("dicAMR")[0]))
        # dicPT的格式为一个列表，列表里只有一个字符串，字符串里又是一个字典，需要先把该字符串里的字典提取出来
        AMR_judgenum = int(request.POST.getlist('AMRjudgenum')[0])
        picturenum = int(request.POST.getlist('picturenum')[0])
        # objfile_list=request.POST.getlist('objfile')[0].split(',')

        AMR2save_norm = []  # 化合物列表
        for key in dic_AMRsave.keys():
            AMR2save_norm.append(key)

        AMR_STD = ['AMR-STD-1', 'AMR-STD-2', 'AMR-STD-3', 'AMR-STD-4', 'AMR-STD-5',
                   'AMR-STD-6', 'AMR-STD-7', 'AMR-STD-8', 'AMR-STD-9', 'AMR-STD-10']  # 预先定义列表
        for i in range(len(AMR2save_norm)):
            for j in range(len(dic_AMRsave[AMR2save_norm[i]])):
                string_theoryconc = 'theoryconc'+str(j+1)
                dic_AMRsave[AMR2save_norm[i]][AMR_STD[j]].insert(
                    0, request.POST.getlist(string_theoryconc)[i])  # 首位添加理论浓度

                # 依次添加六个回收率、平均回收率和CV
                string_recycle1 = 'recycle_one'+str(j+1)
                dic_AMRsave[AMR2save_norm[i]][AMR_STD[j]].append(
                    request.POST.getlist(string_recycle1)[i])

                string_recycle2 = 'recycle_two'+str(j+1)
                dic_AMRsave[AMR2save_norm[i]][AMR_STD[j]].append(
                    request.POST.getlist(string_recycle2)[i])

                string_recycle3 = 'recycle_three'+str(j+1)
                dic_AMRsave[AMR2save_norm[i]][AMR_STD[j]].append(
                    request.POST.getlist(string_recycle3)[i])

                string_recycle4 = 'recycle_four'+str(j+1)
                dic_AMRsave[AMR2save_norm[i]][AMR_STD[j]].append(
                    request.POST.getlist(string_recycle4)[i])

                string_recycle5 = 'recycle_five'+str(j+1)
                dic_AMRsave[AMR2save_norm[i]][AMR_STD[j]].append(
                    request.POST.getlist(string_recycle5)[i])

                string_recycle6 = 'recycle_six'+str(j+1)
                dic_AMRsave[AMR2save_norm[i]][AMR_STD[j]].append(
                    request.POST.getlist(string_recycle6)[i])

                string_meanrecycle = 'meanrecycle'+str(j+1)
                dic_AMRsave[AMR2save_norm[i]][AMR_STD[j]].append(
                    request.POST.getlist(string_meanrecycle)[i])

                string_CV = 'CV'+str(j+1)
                dic_AMRsave[AMR2save_norm[i]][AMR_STD[j]].append(
                    request.POST.getlist(string_CV)[i])

        reportinfo = ReportInfo.objects.get(id=id)

        if AMR_judgenum == 0:
            insert_list = []
            for key, value in dic_AMRsave.items():
                for r, c in value.items():
                    insert_list.append(AMR(reportinfo=reportinfo, Experimentnum=r, norm=key, therory_conc=c[0], test_conc1=c[1], test_conc2=c[2],
                                           test_conc3=c[3], test_conc4=c[4], test_conc5=c[5], test_conc6=c[6], recycle1=c[7], recycle2=c[8], recycle3=c[9], recycle4=c[10],
                                           recycle5=c[11], recycle6=c[12], meanrecycle=c[13], cvtest_conc=c[14]))

            AMR.objects.bulk_create(insert_list)

            if picturenum != 0:
                picturename = request.POST.getlist("picturename")
                AMR2_id = int(request.POST.getlist("id")[0])
                objs = AMRpicture.objects.filter(reportinfo_id=AMR2_id)
                for index, i in enumerate(objs):
                    AMRpicture.objects.filter(img=i.img).update(
                        name=picturename[index])  # 更新数据库中的图片名称

            HttpResponse = "方法定量限与线性范围数据保存成功!"
            return render(request, 'report/Datasave.html', locals())

        else:
            insert_list = []
            for key, value in dic_AMRsave.items():
                for r, c in value.items():
                    insert_list.append(AMR(reportinfo=reportinfo, Experimentnum=r, norm=key, therory_conc=c[0], test_conc1=c[1], test_conc2=c[2],
                                           test_conc3=c[3], test_conc4=c[4], test_conc5=c[5], test_conc6=c[6], recycle1=c[7], recycle2=c[8], recycle3=c[9], recycle4=c[10],
                                           recycle5=c[11], recycle6=c[12], meanrecycle=c[13], cvtest_conc=c[14]))

            AMR.objects.bulk_create(insert_list)

            if picturenum != 0:
                picturename = request.POST.getlist("picturename")
                AMR2_id = int(request.POST.getlist("id")[0])

                # for file in objfile:
                #     AMRpicture.objects.create(reportinfo = reportinfo,img = file,name="")

                objs = AMRpicture.objects.filter(reportinfo_id=AMR2_id)
                for index, i in enumerate(objs):
                    AMRpicture.objects.filter(img=i.img).update(
                        name=picturename[index])  # 更新数据库中的图片名称

            HttpResponse = "方法定量限与线性范围验证结果中含有不通过数据,请核对后重新提交!"
            return render(request, 'report/HttpResponse-danger.html', locals())

def LODsave(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    if request.method == 'POST':
        # 仪器编号,strip()的作用是去除前后空格
        InstrumentNum = request.POST["InstrumentNum"].strip() # 仪器编号,strip()的作用是去除前后空格
        DetectionPlatform = request.POST["DetectionPlatform"]  # 检测平台
        Project = request.POST["Project"]  # 检测项目
        InstrumentPlatform = request.POST["InstrumentPlatform"]  # 仪器平台(液质,液相,ICP-MS...)       
        InstrumentFactory = request.POST["InstrumentFactory"] # 仪器厂家(AB,Agilent...)
        verifyoccasion = request.POST["verifyoccasion"]

        picturename = request.POST.getlist("picturename")
        conclusion = request.POST.getlist("conclusion")[0]
        id = request.POST["Lid"]

        objs = LODpicture.objects.filter(reportinfo_id = id)
        for index, i in enumerate(objs):
            LODpicture.objects.filter(img=i.img).update(name=picturename[index])
            LODpicture.objects.filter(img=i.img).update(conclusion=conclusion)

        objs = LODpicture.objects.filter(reportinfo_id = id)

    HttpResponse = "方法检出限数据保存成功!"
    return render(request, 'report/Datasave.html', locals())

def AMR_conclusionsave(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    if request.method == 'POST':
        # 接收验证基本信息，点击继续验证按钮时需用到
        InstrumentNum = request.POST["InstrumentNum"].strip() # 仪器编号,strip()的作用是去除前后空格
        DetectionPlatform = request.POST["DetectionPlatform"]  # 检测平台
        Project = request.POST["Project"]  # 检测项目
        InstrumentPlatform = request.POST["InstrumentPlatform"]  # 仪器平台(液质,液相,ICP-MS...)       
        InstrumentFactory = request.POST["InstrumentFactory"] # 仪器厂家(AB,Agilent...)
        verifyoccasion = request.POST["verifyoccasion"]

        id = request.POST["Lid"]
        compound = request.POST.getlist("compound")
        lod = request.POST.getlist("lod")
        loq = request.POST.getlist("loq")
        amr = request.POST.getlist("amr")

        for i in range(len(compound)):
            AMRconsluion.objects.create(reportinfo_id=id, name=compound[i], lodconclusion=lod[i], loqconclusion=loq[i], amrconclusion=amr[i])

    HttpResponse = "AMR最终结论数据保存成功!"
    return render(request, 'report/Datasave.html', locals())

def CRRsave(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    if request.method == 'POST':
        id = request.POST["Lid"]
        compound = request.POST.getlist("compound")
        crr = request.POST.getlist("crr")

        for i in range(len(compound)):
            CRR2.objects.create(reportinfo_id=id, norm=compound[i], crr=crr[i])

    HttpResponse = "临床可报告范围数据保存成功!"
    return render(request, 'report/Datasave.html', locals())

def MSsave(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    if request.method == 'POST':
        picturename = request.POST.getlist("picturename")
        conclusion = request.POST.getlist("conclusion")[0]
        id = request.POST["Lid"]
        objs = MS.objects.filter(reportinfo_id=id)
        for index, i in enumerate(objs):
            MS.objects.filter(img=i.img).update(name=picturename[index])
            MS.objects.filter(img=i.img).update(conclusion=conclusion)

        # objs = MS.objects.filter(reportinfo_id=id)

    HttpResponse = "基质特异性数据保存成功!"
    return render(request, 'report/Datasave.html', locals())

def Sample_Stability_Save(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    # 提取Sample_Stability.html中的数据，并存入数据库
    if request.method == 'POST':   
        # 一 基本信息提取，layout.html中需要用到
        InstrumentNum = request.POST["InstrumentNum"].strip() # 仪器编号,strip()的作用是去除前后空格
        DetectionPlatform = request.POST["DetectionPlatform"]  # 检测平台
        Project = request.POST["Project"]  # 检测项目
        InstrumentPlatform = request.POST["InstrumentPlatform"]  # 仪器平台(液质,液相,ICP-MS...)       
        InstrumentFactory = request.POST["InstrumentFactory"] # 仪器厂家(AB,Agilent...)
        verifyoccasion = request.POST["verifyoccasion"]
        namestability = request.POST["namestability"]  # 稳定性名称
        id = request.POST["Lid"]

        # 二 判断验证结论是否通过
        conclusion = int(request.POST["conclusion"])

        # 1 验证未通过，不抓取数据，直接返回提示界面
        if conclusion > 0:
            # 2.1 提取html中的字典和对应的浓度水平
            Room_tem_dict = eval(str(request.POST.getlist("Room_tem_dict")[0]))
            Refrigerate_tem_dict = eval(str(request.POST.getlist("Refrigerate_tem_dict")[0]))
            Freeze_tem_dict = eval(str(request.POST.getlist("Freeze_tem_dict")[0]))

            Room_conclevel_list = eval(str(request.POST.getlist("Room_conclevel_list")[0]))
            Refrigerate_conclevel_list = eval(str(request.POST.getlist("Refrigerate_conclevel_list")[0]))
            Freeze_conclevel_list = eval(str(request.POST.getlist("Freeze_conclevel_list")[0]))

            # 2.2 判断用户是否修改了验证时间，方法是分别比较Room_tem_dict和Refrigerate_tem_dict中的时间和input框中的时间
            # 2.2.1 比较Room_tem_dict中每个化合物的验证时间（即比较上传文件中的时间和用户点击保存后的时间）
            for key,value in Room_tem_dict.items():
                # 用户点击保存后的时间
                list1 = request.POST.getlist("Room_tem_time_"+key)
                # 上传文件中的时间
                list2 = []
                
                for i in value.keys():
                    list2.append(i)
                
                # 判断list1和list2是否相等，不相等需用用户输入的时间替换原来的时间
                if list1 !=list2:
                    # 字典替换key的方法
                    a = value.values()
                    b = list1
                    Room_tem_dict[key] = dict(zip(b,a))

            # 2.2.2 比较Refrigerate_tem_dict中每个化合物的验证时间（即比较上传文件中的时间和用户点击保存后的时间）
            for key,value in Refrigerate_tem_dict.items():
                # 用户点击保存后的时间
                list1 = request.POST.getlist("Refrigerate_tem_time_"+key)
                # 上传文件中的时间
                list2 = []
                
                for i in value.keys():
                    list2.append(i)
                
                # 判断list1和list2是否相等，不相等需用用户输入的时间替换原来的时间
                if list1 !=list2:

                    # 字典替换key的方法
                    a = value.values()
                    b = list1
                    Refrigerate_tem_dict[key] = dict(zip(b,a))

            # 2.2.3 比较Freeze_tem_dict中每个化合物的验证时间（即比较上传文件中的时间和用户点击保存后的时间）
            for key,value in Freeze_tem_dict.items():
                # 用户点击保存后的时间
                list1 = request.POST.getlist("Freeze_tem_time_"+key)
                # 上传文件中的时间
                list2 = []
                
                for i in value.keys():
                    list2.append(i)
                
                # 判断list1和list2是否相等，不相等需用用户输入的时间替换原来的时间
                if list1 !=list2:

                    # 字典替换key的方法
                    a = value.values()
                    b = list1
                    Freeze_tem_dict[key] = dict(zip(b,a))

            # 2.3 添加数据进入数据库
            # 2.3.1 关联主表
            reportinfo = ReportInfo.objects.get(id = id)

            # 2.3.2 添加室温
            insert_list_Room_tem = []
            
            # 3个浓度水平
            if len(Room_conclevel_list)==3:
                for key,value in Room_tem_dict.items():
                    for i,j in value.items(): 
                        insert_list_Room_tem.append(Stability(reportinfo=reportinfo, norm=key, namestability = namestability, temperature="Room_tem", time=i,L01=j[0],L02=j[1],L03=j[2],
                        M01=j[3],M02=j[4],M03=j[5],H01=j[6],H02=j[7],H03=j[8]))

            # 两个浓度水平
            else:
                if "低" not in Room_conclevel_list:
                    for key,value in Room_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Room_tem.append(Stability(reportinfo=reportinfo, norm=key, namestability = namestability, temperature="Room_tem", time=i,L01="/",L02="/",L03="/",
                            M01=j[0],M02=j[1],M03=j[2],H01=j[3],H02=j[4],H03=j[5]))

                elif "中" not in Room_conclevel_list:
                    for key,value in Room_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Room_tem.append(Stability(reportinfo=reportinfo, norm=key, namestability = namestability, temperature="Room_tem", time=i,M01="/",M02="/",M03="/",
                            L01=j[0],L02=j[1],L03=j[2],H01=j[3],H02=j[4],H03=j[5]))
                
                elif "高" not in Room_conclevel_list:
                    for key,value in Room_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Room_tem.append(Stability(reportinfo=reportinfo, norm=key, namestability = namestability, temperature="Room_tem", time=i,H01="/",H02="/",H03="/",
                            L01=j[0],L02=j[1],L03=j[2],M01=j[3],M02=j[4],M03=j[5]))

            Stability.objects.bulk_create(insert_list_Room_tem)

            # 2.3.3 添加冷藏
            insert_list_Refrigerate_tem = []

            # 3个浓度水平
            if len(Refrigerate_conclevel_list)==3:
                for key,value in Refrigerate_tem_dict.items():
                    for i,j in value.items(): 
                        insert_list_Refrigerate_tem.append(Stability(reportinfo=reportinfo, norm=key, namestability = namestability, temperature="Refrigerate_tem", time=i,L01=j[0],L02=j[1],L03=j[2],
                        M01=j[3],M02=j[4],M03=j[5],H01=j[6],H02=j[7],H03=j[8]))

            # 两个浓度水平
            else:
                if "低" not in Refrigerate_conclevel_list:
                    for key,value in Refrigerate_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Refrigerate_tem.append(Stability(reportinfo=reportinfo, norm=key, namestability = namestability, temperature="Refrigerate_tem", time=i,L01="/",L02="/",L03="/",
                            M01=j[0],M02=j[1],M03=j[2],H01=j[3],H02=j[4],H03=j[5]))

                elif "中" not in Refrigerate_conclevel_list:
                    for key,value in Refrigerate_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Refrigerate_tem.append(Stability(reportinfo=reportinfo, norm=key, namestability = namestability, temperature="Refrigerate_tem", time=i,M01="/",M02="/",M03="/",
                            L01=j[0],L02=j[1],L03=j[2],H01=j[3],H02=j[4],H03=j[5]))
                
                elif "高" not in Refrigerate_conclevel_list:
                    for key,value in Refrigerate_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Refrigerate_tem.append(Stability(reportinfo=reportinfo, norm=key, namestability = namestability, temperature="Refrigerate_tem", time=i,H01="/",H02="/",H03="/",
                            L01=j[0],L02=j[1],L03=j[2],M01=j[3],M02=j[4],M03=j[5]))

            Stability.objects.bulk_create(insert_list_Refrigerate_tem)

            # 2.3.4 添加冷冻
            insert_list_Freeze_tem = []

             # 3个浓度水平
            if len(Freeze_conclevel_list)==3:
                for key,value in Freeze_tem_dict.items():
                    for i,j in value.items(): 
                        insert_list_Freeze_tem.append(Stability(reportinfo=reportinfo, norm=key, namestability = namestability, temperature="Freeze_tem", time=i,L01=j[0],L02=j[1],L03=j[2],
                        M01=j[3],M02=j[4],M03=j[5],H01=j[6],H02=j[7],H03=j[8]))

            # 两个浓度水平
            else:
                if "低" not in Freeze_conclevel_list:
                    for key,value in Freeze_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Freeze_tem.append(Stability(reportinfo=reportinfo, norm=key, namestability = namestability, temperature="Freeze_tem", time=i,L01="/",L02="/",L03="/",
                            M01=j[0],M02=j[1],M03=j[2],H01=j[3],H02=j[4],H03=j[5]))

                elif "中" not in Freeze_conclevel_list:
                    for key,value in Freeze_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Freeze_tem.append(Stability(reportinfo=reportinfo, norm=key, namestability = namestability, temperature="Freeze_tem", time=i,M01="/",M02="/",M03="/",
                            L01=j[0],L02=j[1],L03=j[2],H01=j[3],H02=j[4],H03=j[5]))
                
                elif "高" not in Freeze_conclevel_list:
                    for key,value in Freeze_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Freeze_tem.append(Stability(reportinfo=reportinfo, norm=key, namestability = namestability, temperature="Freeze_tem", time=i,H01="/",H02="/",H03="/",
                            L01=j[0],L02=j[1],L03=j[2],M01=j[3],M02=j[4],M03=j[5]))

            Stability.objects.bulk_create(insert_list_Freeze_tem)

            HttpResponse = "样品稳定性验证结果中含有不通过数据,请核对后重新提交!"
            return render(request, 'report/Warning.html', locals())

        # 2 验证通过，抓取验证结果界面中的数据
        else:  
            # 2.1 提取html中的字典和对应的浓度水平
            Room_tem_dict = eval(str(request.POST.getlist("Room_tem_dict")[0]))
            Refrigerate_tem_dict = eval(str(request.POST.getlist("Refrigerate_tem_dict")[0]))
            Freeze_tem_dict = eval(str(request.POST.getlist("Freeze_tem_dict")[0]))

            Room_conclevel_list = eval(str(request.POST.getlist("Room_conclevel_list")[0]))
            Refrigerate_conclevel_list = eval(str(request.POST.getlist("Refrigerate_conclevel_list")[0]))
            Freeze_conclevel_list = eval(str(request.POST.getlist("Freeze_conclevel_list")[0]))

            # 2.2 判断用户是否修改了验证时间，方法是分别比较Room_tem_dict和Refrigerate_tem_dict中的时间和input框中的时间
            # 2.2.1 比较Room_tem_dict中每个化合物的验证时间（即比较上传文件中的时间和用户点击保存后的时间）
            for key,value in Room_tem_dict.items():
                # 用户点击保存后的时间
                list1 = request.POST.getlist("Room_tem_time_"+key)
                # 上传文件中的时间
                list2 = []
                
                for i in value.keys():
                    list2.append(i)
                
                # 判断list1和list2是否相等，不相等需用用户输入的时间替换原来的时间
                if list1 !=list2:
                    # 字典替换key的方法
                    a = value.values()
                    b = list1
                    Room_tem_dict[key] = dict(zip(b,a))

            # 2.2.2 比较Refrigerate_tem_dict中每个化合物的验证时间（即比较上传文件中的时间和用户点击保存后的时间）
            for key,value in Refrigerate_tem_dict.items():
                # 用户点击保存后的时间
                list1 = request.POST.getlist("Refrigerate_tem_time_"+key)
                # 上传文件中的时间
                list2 = []
                
                for i in value.keys():
                    list2.append(i)
                
                # 判断list1和list2是否相等，不相等需用用户输入的时间替换原来的时间
                if list1 !=list2:

                    # 字典替换key的方法
                    a = value.values()
                    b = list1
                    Refrigerate_tem_dict[key] = dict(zip(b,a))

            # 2.2.3 比较Freeze_tem_dict中每个化合物的验证时间（即比较上传文件中的时间和用户点击保存后的时间）
            for key,value in Freeze_tem_dict.items():
                # 用户点击保存后的时间
                list1 = request.POST.getlist("Freeze_tem_time_"+key)
                # 上传文件中的时间
                list2 = []
                
                for i in value.keys():
                    list2.append(i)
                
                # 判断list1和list2是否相等，不相等需用用户输入的时间替换原来的时间
                if list1 !=list2:

                    # 字典替换key的方法
                    a = value.values()
                    b = list1
                    Freeze_tem_dict[key] = dict(zip(b,a))

            # 2.3 添加数据进入数据库
            # 2.3.1 关联主表
            reportinfo = ReportInfo.objects.get(id = id)

            # 2.3.2 添加室温
            insert_list_Room_tem = []
            
            # 3个浓度水平
            if len(Room_conclevel_list)==3:
                for key,value in Room_tem_dict.items():
                    for i,j in value.items(): 
                        insert_list_Room_tem.append(Stability(reportinfo=reportinfo, norm=key, temperature="Room_tem", time=i,L01=j[0],L02=j[1],L03=j[2],
                        M01=j[3],M02=j[4],M03=j[5],H01=j[6],H02=j[7],H03=j[8]))

            # 两个浓度水平
            else:
                if "低" not in Room_conclevel_list:
                    for key,value in Room_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Room_tem.append(Stability(reportinfo=reportinfo, norm=key, temperature="Room_tem", time=i,L01="/",L02="/",L03="/",
                            M01=j[0],M02=j[1],M03=j[2],H01=j[3],H02=j[4],H03=j[5]))

                elif "中" not in Room_conclevel_list:
                    for key,value in Room_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Room_tem.append(Stability(reportinfo=reportinfo, norm=key, temperature="Room_tem", time=i,M01="/",M02="/",M03="/",
                            L01=j[0],L02=j[1],L03=j[2],H01=j[3],H02=j[4],H03=j[5]))
                
                elif "高" not in Room_conclevel_list:
                    for key,value in Room_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Room_tem.append(Stability(reportinfo=reportinfo, norm=key, temperature="Room_tem", time=i,H01="/",H02="/",H03="/",
                            L01=j[0],L02=j[1],L03=j[2],M01=j[3],M02=j[4],M03=j[5]))

            Stability.objects.bulk_create(insert_list_Room_tem)

            # 2.3.3 添加冷藏
            insert_list_Refrigerate_tem = []

            # 3个浓度水平
            if len(Refrigerate_conclevel_list)==3:
                for key,value in Refrigerate_tem_dict.items():
                    for i,j in value.items(): 
                        insert_list_Refrigerate_tem.append(Stability(reportinfo=reportinfo, norm=key, temperature="Refrigerate_tem", time=i,L01=j[0],L02=j[1],L03=j[2],
                        M01=j[3],M02=j[4],M03=j[5],H01=j[6],H02=j[7],H03=j[8]))

            # 两个浓度水平
            else:
                if "低" not in Refrigerate_conclevel_list:
                    for key,value in Refrigerate_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Refrigerate_tem.append(Stability(reportinfo=reportinfo, norm=key, temperature="Refrigerate_tem", time=i,L01="/",L02="/",L03="/",
                            M01=j[0],M02=j[1],M03=j[2],H01=j[3],H02=j[4],H03=j[5]))

                elif "中" not in Refrigerate_conclevel_list:
                    for key,value in Refrigerate_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Refrigerate_tem.append(Stability(reportinfo=reportinfo, norm=key, temperature="Refrigerate_tem", time=i,M01="/",M02="/",M03="/",
                            L01=j[0],L02=j[1],L03=j[2],H01=j[3],H02=j[4],H03=j[5]))
                
                elif "高" not in Refrigerate_conclevel_list:
                    for key,value in Refrigerate_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Refrigerate_tem.append(Stability(reportinfo=reportinfo, norm=key, temperature="Refrigerate_tem", time=i,H01="/",H02="/",H03="/",
                            L01=j[0],L02=j[1],L03=j[2],M01=j[3],M02=j[4],M03=j[5]))

            Stability.objects.bulk_create(insert_list_Refrigerate_tem)

            # 2.3.4 添加冷冻
            insert_list_Freeze_tem = []

             # 3个浓度水平
            if len(Freeze_conclevel_list)==3:
                for key,value in Freeze_tem_dict.items():
                    for i,j in value.items(): 
                        insert_list_Freeze_tem.append(Stability(reportinfo=reportinfo, norm=key, temperature="Freeze_tem", time=i,L01=j[0],L02=j[1],L03=j[2],
                        M01=j[3],M02=j[4],M03=j[5],H01=j[6],H02=j[7],H03=j[8]))

            # 两个浓度水平
            else:
                if "低" not in Freeze_conclevel_list:
                    for key,value in Freeze_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Freeze_tem.append(Stability(reportinfo=reportinfo, norm=key, temperature="Freeze_tem", time=i,L01="/",L02="/",L03="/",
                            M01=j[0],M02=j[1],M03=j[2],H01=j[3],H02=j[4],H03=j[5]))

                elif "中" not in Freeze_conclevel_list:
                    for key,value in Freeze_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Freeze_tem.append(Stability(reportinfo=reportinfo, norm=key, temperature="Freeze_tem", time=i,M01="/",M02="/",M03="/",
                            L01=j[0],L02=j[1],L03=j[2],H01=j[3],H02=j[4],H03=j[5]))
                
                elif "高" not in Freeze_conclevel_list:
                    for key,value in Freeze_tem_dict.items():
                        for i,j in value.items(): 
                            insert_list_Freeze_tem.append(Stability(reportinfo=reportinfo, norm=key, temperature="Freeze_tem", time=i,H01="/",H02="/",H03="/",
                            L01=j[0],L02=j[1],L03=j[2],M01=j[3],M02=j[4],M03=j[5]))

            Stability.objects.bulk_create(insert_list_Freeze_tem)

            HttpResponse = "样品处理后稳定性数据保存成功!"
            return render(request, 'report/Datasave.html', locals())

def verifyagain(request,id):
    if request.method == 'POST':
        InstrumentNum_verifyagain = request.POST["InstrumentNum"]
        DetectionPlatform_verifyagain = request.POST["DetectionPlatform"]
        Project_verifyagain = request.POST["Project"]  # 项目
        InstrumentPlatform_verifyagain = request.POST["InstrumentPlatform"]
        InstrumentFactory_verifyagain = request.POST["InstrumentFactory"]
        verifyoccasion_verifyagain = request.POST["verifyoccasion"]  # 验证时机
    else:
        pass

    return render(request, 'report/verification.html', locals())

def returnback(request):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    # 查看用户所属平台及项目组
    try:
        userid =  User.objects.get(first_name=name).id
        currentplatform = Profile.objects.get(user_id=userid).DetectionPlatform
    except:
        error_message = "用户名有重复！"
        return render(request, 'report/error.html', locals())

    # 各归属部门只能看到自己平台下的项目
    try:
        if currentplatform=="微量营养素检测平台" or currentplatform=="遗传代谢病检测平台" or currentplatform=="治疗药物检测平台" or currentplatform=="内分泌检测平台" or currentplatform=="研发与创新平台":
            data = ReportInfo.objects.filter(DetectionPlatform=currentplatform)
        elif currentplatform=="临床服务一部":
            data = ReportInfo.objects.filter(Q(DetectionPlatform="微量营养素检测平台") | Q(DetectionPlatform="遗传代谢病检测平台"))
        elif currentplatform=="临床服务二部":
            data = ReportInfo.objects.filter(Q(DetectionPlatform="治疗药物检测平台") | Q(DetectionPlatform="内分泌检测平台")| Q(DetectionPlatform="微量营养素检测平台"))
        elif currentplatform=="内分泌检测平台&研发与创新平台":
            data = ReportInfo.objects.filter(Q(DetectionPlatform="内分泌检测平台") | Q(DetectionPlatform="研发与创新平台"))
        else:
            data = ReportInfo.objects.all()
    except:
        data = ReportInfo.objects.all()
    return render(request, 'report/generation.html', locals())

def get_flowchart_page(request, id):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    # 流程表单数据抓取
    Flowcharttable = ReportFlowChart.objects.filter(reportinfo_id=id)
    Fnumber = []
    Foperation = []
    Foperator = []
    Ftime = []
    Freceiver = []

    for i in Flowcharttable:
        Fnumber.append(i.number)
        Foperation.append(i.operation)
        Foperator.append(i.operator)
        Ftime.append(i.time)
        Freceiver.append(i.receiver)

    return render(request, 'report/log/flowchart.html', locals())

def get_operatelog_page(request, id):
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    # 操作日志数据抓取
    Operatelogtable = ReportLog.objects.filter(reportinfo_id=id)
    Ooperation = []
    Ooperator = []
    Otime = []

    for i in Operatelogtable:
        Ooperation.append(i.operation)
        Ooperator.append(i.operator)
        Otime.append(i.time)
        
    return render(request, 'report/log/operatelog.html', locals())

import time
def submitcheck(request, id, checklevel):
    try:
        name = User.objects.get(username=request.user).first_name
    except:
        name = "未注册用户"
    

    Userid = User.objects.get(first_name = name).id
    DetectionPlatform = Profile.objects.get(user_id=Userid).DetectionPlatform

    receiver = "" # 接收人
    if DetectionPlatform=="内分泌检测平台":
        receiver = "李冰玲"
    elif DetectionPlatform=="药物浓度检测平台":
        receiver = "邓珍容"
    elif DetectionPlatform=="微量营养素检测平台":
        receiver = "余木俊"
    elif DetectionPlatform=="遗传代谢病检测平台":
        receiver = "陈秀如"
    else:
        receiver = "佘旭辉"

    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    # 修改提交审核报告的状态，并赋值流程表单操作编号和操作
    Fnumber = "" # 操作编号
    Foperation = ""
    if checklevel == "submitcheck":
        ReportInfo.objects.filter(id=id).update(status="待审核")
        Fnumber = "001"
        Foperation = "报告提交"
    elif checklevel == "level1check":
        ReportInfo.objects.filter(id=id).update(status="主管已审核")
        Fnumber = "002"
        Foperation = "主管审核"
    elif checklevel == "level2check":
        ReportInfo.objects.filter(id=id).update(status="分主任已审核")
        Fnumber = "003"
        Foperation = "临床服务部分主任审核"
    elif checklevel == "level3check":
        ReportInfo.objects.filter(id=id).update(status="助理主任已审核")
        Fnumber = "004"
        Foperation = "助理主任审核"
    else:
        ReportInfo.objects.filter(id=id).update(status="未提交")

    # 查看用户所属平台及项目组
    try:
        userid =  User.objects.get(first_name=name).id
        currentplatform = Profile.objects.get(user_id=userid).DetectionPlatform
    except:
        error_message = "用户名有重复！"
        return {"error_message": error_message}

    # 各归属部门只能看到自己平台下的项目
    try:
        if currentplatform=="微量营养素检测平台" or currentplatform=="遗传代谢病检测平台" or currentplatform=="治疗药物检测平台" or currentplatform=="内分泌检测平台" or currentplatform=="研发与创新平台":
            data = ReportInfo.objects.filter(DetectionPlatform=currentplatform)
        elif currentplatform=="临床服务一部":
            data = ReportInfo.objects.filter(Q(DetectionPlatform="微量营养素检测平台") | Q(DetectionPlatform="遗传代谢病检测平台"))
        elif currentplatform=="临床服务二部":
            data = ReportInfo.objects.filter(Q(DetectionPlatform="治疗药物检测平台") | Q(DetectionPlatform="内分泌检测平台")| Q(DetectionPlatform="微量营养素检测平台"))
        elif currentplatform=="内分泌检测平台&研发与创新平台":
            data = ReportInfo.objects.filter(Q(DetectionPlatform="内分泌检测平台") | Q(DetectionPlatform="研发与创新平台"))
        else:
            data = ReportInfo.objects.all()
    except:
        data = ReportInfo.objects.all()

    # 保存流程表单
    Fchecklevel = checklevel
    Fname = name  
    Ftime = time.strftime('%Y-%m-%d %H:%M:%S',time.localtime())
    Freceiver = receiver

    ReportFlowChart.objects.create(reportinfo_id=id, number = Fnumber, operation = Foperation, operator = Fname, time = Ftime, receiver = Freceiver)
    ReportLog.objects.create(reportinfo_id=id, operation = Foperation, operator = Fname, time = Ftime)

    if checklevel == "level3check":
        submitperson = ReportFlowChart.objects.get(reportinfo_id=id,operation="报告提交").operator
        submittime = ReportFlowChart.objects.get(reportinfo_id=id,operation="报告提交").time
        checkperson = ReportFlowChart.objects.get(reportinfo_id=id,operation="助理主任审核").operator
        checktime = ReportFlowChart.objects.get(reportinfo_id=id,operation="助理主任审核").time

    return render(request, 'report/generation.html', locals())


# 方法学验证系统使用说明
def instructions(request):
    return render(request, 'report/Instructions/index.html')


# 仪器比对报告生成系统
def ICS_index(request):
    # 用户信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']
    return render(request, 'report/ICS/index.html',locals())

# 仪器比对报告生成系统 - 定量项目仪器比对报告 - 首页
def ICS_QuantitativeReports(request):
    # 用户信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    data = ICS_main_table.objects.all()
    return render(request, 'report/ICS/QuantitativeReports/QuantitativeReports.html', locals())

# 仪器比对报告生成系统 - 新建报告
def ICS_QuantitativeReports_Create(request):
    # 用户信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    data = ICS_parameters_table.objects.all()
    return render(request, 'report/ICS/QuantitativeReports/Create.html', locals())

def ICS_QuantitativeReports_Edit(request):
    # 用户信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    file = request.FILES.getlist('fileuploads')[0]
    project = request.POST["project"]
    target = request.POST["target"]
    compare = request.POST["compare"]

    # 抓取有效位数
    parameters_table = ICS_parameters_table.objects.filter(project=project)
    digitslst = []
    for i in parameters_table:
        digitslst.append(i.digits)

    ic(digitslst)
    digits = int(float(digitslst[0]))
    
    try:
        file_data = file.read().decode('UTF-8')
    except:
        file_data = file.read().decode('GB2312')
    
    if len(file_data) == 0: 
        file.seek(0) 
        try:
            file_data = file.read().decode('GB2312')
        except:
            file_data = file.read().decode('UTF-8')

    lines = file_data.split('\r\n')

    emptyindex = []
    for i in range(len(lines)):
        if len(lines[i]) != 0:
            # 以逗号分隔字符串,但忽略双引号内的逗号
            lines[i] = re.split(r',\s*(?![^"]*\"\,)', lines[i])
            if lines[i][0]=='':
                emptyindex.append(i)
        else:
            lines[i] = re.split(r',\s*(?![^"]*\"\,)', lines[i])
            if lines[i][0]=='':
                emptyindex.append(i)
            del lines[i]  # 最后一行如为空行，则删除该元素
        

    # 计算循环的最大值
    if emptyindex:
        lastforloopindex = len(lines) - len(emptyindex) + 1
    else:
        lastforloopindex = len(lines)

    A = []
    B = []
    Astr = []
    Bstr = []
    ID = []
    for i in range(1,lastforloopindex):  # 循环原始数据中的每一行
        ID.append(lines[i][0])
        A.append(floateffectnum(lines[i][1],digits))
        B.append(floateffectnum(lines[i][2],digits))
        Astr.append(effectnum(lines[i][1],digits))
        Bstr.append(effectnum(lines[i][2],digits))

    # 样本量
    samplesize=len(A)

    # 计算偏移

    # 抓取对应项目的criteria1_range,criteria2_range,criteria1,criteria2
    criteria1_range = float(ICS_parameters_table.objects.get(project=project).criteria1_range)
    criteria2_range = float(ICS_parameters_table.objects.get(project=project).criteria2_range)
    criteria1 = float(ICS_parameters_table.objects.get(project=project).criteria1)
    criteria2 = float(ICS_parameters_table.objects.get(project=project).criteria2)
    bias = []
    for i in range(0,samplesize):
        if A[i] <= criteria1_range:
            bias.append(B[i]- A[i])
        elif A[i] > criteria2_range:
            bias.append((B[i]- A[i])/A[i]*100)
    
    # 偏倚取绝对值，判断结果是否通过时需要用到
    absbias = []
    for i in range(0,samplesize):
        if A[i] <= criteria1_range:
            absbias.append(abs(bias[i]))
        elif A[i] > criteria2_range:
            absbias.append(abs(bias[i]))

    # 偏倚取小数点后2位，结果展示时需要用到
    biasstr = [new_round(bias[i]) for i in range(0,len(bias))]

    # 偏倚取绝对值，判断结果是否通过时需要用到
    absbias = [abs(float(biasstr[i])) for i in range(0,len(biasstr))]

    # 结果判断1：偏移
    judge1 = 0
    for i in range(len(A)):
        if A[i]<=criteria1_range:
            if absbias[i]>criteria1:
                judge1+=1
        else:
            if absbias[i]>criteria2:
                judge1+=1

    # 抓取对应项目的ALE,level1,level2
    ALE = ICS_parameters_table.objects.get(project=project).ALE
    level1 = float(ICS_parameters_table.objects.get(project=project).level1)
    level2 = float(ICS_parameters_table.objects.get(project=project).level2)
    HalfALE = float(ALE)/2

    # 离群值
    outerID=[]
    z = [abs(A[i]- B[i]) for i in range(0,samplesize)] 
    z1 = 4*float(mean(z))
    for i in range(len(A)):
        if z[i]>z1:
            outerID.append(ID[i])

    # 计算任意两点间的斜率,添加到列表S中
    S = []
    l = len(list(combinations(A,2))) # 排列组合总数
    for i in range(0,(samplesize-1)):
        for j in range((i+1),samplesize):
            if A[i]==A[j]:
                if B[i]>B[j]:
                    S.append(float("inf")) 
                elif B[i]<=B[j]:
                    S.append(float("-inf")) 
                else:
                    # S.append(Nan) 
                    pass
            else:
                S.append(round((B[i]-B[j])/(A[i]-A[j]),7))
    

    # 列表S排序
    S_sort = sorted(S)

    # 创建两个列表S_sort1和S_sort2 
    S_sort1 = S_sort
    S_sort2 = [S_sort[i] for i in range(0,len(S_sort)-1) if S_sort[i]<-1] 

    N = len(S_sort1)
    neg = len([S_sort[i] for i in range(0,len(S_sort)-1) if S_sort[i]<0] )  
    K = len(S_sort2)

    if N%2 == 0: 
        N1 = N/2
        b = (S_sort1[int(N1+K)]+S_sort1[int(N1+K+1)])/2   # 斜率
    elif N%2 == 1:
        N1 = (N-1)/2
        b = S_sort1[int(N1+K+1)]
    else:
        N1 ="Neither!"

    # 计算B-b*A
    lista = [B[i]-b*A[i] for i in range(0,samplesize)] 
    a = median(lista) # 截距

    # 斜率的置信区间norm
    C_gamma = 1.96*sqrt(samplesize*(samplesize-1)*(2*samplesize+5)/18)
    M1 = int(round((N-C_gamma)/2,0))
    M2 = N-M1+1
    b_lower = S_sort1[M1+K]
    b_upper = S_sort1[M2+K]



    # 截距的置信区间
    lista_lower = [B[i]-b_upper*A[i] for i in range(0,samplesize)] 
    lista_upper = [B[i]-b_lower*A[i] for i in range(0,samplesize)] 

    a_lower = median(lista_lower)
    a_upper = median(lista_upper)

    # 带入医学决定水平计算
    Y1 = b*level1+a
    Y1_lower = b_lower*level1+a_lower
    Y1_upper = b_upper*level1+a_upper

    SE1_XC1 = abs(Y1_lower-level1)/level1*100
    SE1_XC2 = abs(Y1_upper-level1)/level1*100
    SE1_XC = max(SE1_XC1,SE1_XC2)

    Y2 = b*level2+a
    Y2_lower = b_lower*level2+a_lower
    Y2_upper = b_upper*level2+a_upper

    SE2_XC1 = abs(Y2_lower-level2)/level2*100
    SE2_XC2 = abs(Y2_upper-level2)/level2*100
    SE2_XC = max(SE2_XC1,SE2_XC2)

    # 其他统计信息
    # 1 最大最小值
    lowestA = new_round(min(A),4)
    lowestB = new_round(min(B),4)
    highestA = new_round(max(A),4)
    highestB = new_round(max(B),4)

    # 2 平均数中位数
    meanA = new_round(mean(A),4)
    meanB = new_round(mean(B),4)
    medianA = new_round(median(A),4)
    medianB = new_round(median(B),4)

    # 3 标准差标准误
    sdA = new_round(sd(A),4)
    sdB = new_round(sd(B),4)
    seA = new_round(se(A),4)
    seB = new_round(se(B),4)

    a = new_round(a,4)
    b = new_round(b,4)
    a_lower = new_round(a_lower,4)
    b_lower = new_round(b_lower,4)
    a_upper = new_round(a_upper,4)
    b_upper = new_round(b_upper,4)

    # 结果判断2：斜率和截距的置信区间
    judge2 = 0
    if float(b_lower)>1 or float(b_upper)<1:
        judge2+=1
    
    if float(a_lower)>0 or float(a_upper)<0:
        judge2+=1


    Y1 = new_round(Y1,4)
    Y2 = new_round(Y2,4)
    Y1_lower = new_round(Y1_lower,4)
    Y2_lower = new_round(Y2_lower,4)
    Y1_upper = new_round(Y1_upper,4)
    Y2_upper = new_round(Y2_upper,4)

    SE1_XCstr = new_round(SE1_XC,1)
    SE2_XCstr = new_round(SE2_XC,1)

    # 结果判断3：SE1_XC和SE2_XC
    judge3 = 0
    if float(SE1_XCstr) > HalfALE or float(SE1_XCstr) > HalfALE:
        judge3+=1

    # 数据保存
    # ICS_main_table.objects.create(project=project,systermA=target,systermB=compare)


    return render(request, 'report/ICS/QuantitativeReports/Edit.html',locals())

def ICS_QuantitativeReports_Save(request):
    # 用户信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    project = request.POST["project"]
    target = request.POST["target"]
    compare = request.POST["compare"]

    lastdate = request.POST["lastdate"] # 上次验证时间
    english_code = request.POST["english_code"] # 英文代码
    chinese_code = request.POST["chinese_code"] # 中文代码

    compare_goal = request.POST["compare_goal"] # 比对目的
    reagent = request.POST["reagent"] # 检测试剂
    batch = request.POST["batch"] # 批号

    testdate = request.POST["testdate"] # 检测日期
    assessdate = request.POST["assessdate"] # 评估日期
    testname = request.POST["testname"] # 检测人员

    researchname = request.POST["researchname"] # 调查者
    researchdate1 = request.POST["researchdate1"] # 调查日期1
    # director = request.POST["director"] # 主任
    # researchdate2 = request.POST["researchdate2"] # 调查日期2

    # 原始数据
    samplename = eval(str(request.POST.getlist("samplename")[0]))
    resultA = eval(str(request.POST.getlist("resultA")[0]))
    resultB = eval(str(request.POST.getlist("resultB")[0]))
    bias = eval(str(request.POST.getlist("bias")[0])) 

    maintableinfo = ICS_main_table.objects.create(project=project,target=target,compare=compare,
    lastdate=lastdate,english_code=english_code,chinese_code=chinese_code,compare_goal=compare_goal,reagent=reagent,batch=batch,
    testdate=testdate,assessdate=assessdate,testname=testname,researchname=researchname,researchdate1=researchdate1,director="",
    researchdate2="")

    insert_list = []
    for i in range(0,len(samplename)):
        insert_list.append(ICS_data_table(ics_main_table=maintableinfo, samplename=samplename[i], 
        resultA=resultA[i],resultB=resultB[i],bias=bias[i]))

    ICS_data_table.objects.bulk_create(insert_list)
    data = ICS_main_table.objects.all()
    return render(request, 'report/ICS/QuantitativeReports/QuantitativeReports.html', locals())

# 仪器比对报告生成系统 - 报告预览、删除、编辑
def ICS_QuantitativeReports_Operate(request,id, operation):

    # 用户信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    # 抓取待预览的报告
    QuantitativeReports = ICS_main_table.objects.get(id=id)

    # 基本信息
    project = QuantitativeReports.project  # 比对项目名称
    target = QuantitativeReports.target  # 检测系统A
    compare = QuantitativeReports.compare  # 检测系统B
    lastdate = QuantitativeReports.lastdate  # 上次验证时间
    english_code = QuantitativeReports.english_code  # 英文代码
    chinese_code = QuantitativeReports.chinese_code  # 中文代码

    compare_goal = QuantitativeReports.compare_goal  # 比对目的
    reagent = QuantitativeReports.reagent  # 检测试剂
    batch = QuantitativeReports.batch  # 批号
    testdate = QuantitativeReports.testdate  # 检测日期
    assessdate = QuantitativeReports.assessdate  # 评估日期
    testname = QuantitativeReports.testname  # 检测人员

    researchname = QuantitativeReports.researchname  # 调查者
    researchdate1 = QuantitativeReports.researchdate1  # 调查日期1
    director = QuantitativeReports.director  # 主任
    researchdate2 = QuantitativeReports.researchdate2  # 调查日期2

    #  单位
    unit = ICS_parameters_table.objects.get(project=project).unit

    criteria1_range = float(ICS_parameters_table.objects.get(project=project).criteria1_range)
    criteria2_range = float(ICS_parameters_table.objects.get(project=project).criteria2_range)

    # 关联数据
    samplename = []
    resultA = []
    resultB = []
    bias = []

    QuantitativeReports_data = ICS_data_table.objects.filter(ics_main_table_id=id)
    for i in QuantitativeReports_data:
        samplename.append(i.samplename)
        resultA.append(i.resultA)
        resultB.append(i.resultB)

        if float(i.resultA) <= criteria1_range:
            bias.append(float(i.resultB)-float(i.resultA))
        elif float(i.resultA) > criteria2_range:
            bias.append((float(i.resultB)-float(i.resultA))/float(i.resultA)*100)

    biasnum = [float(bias[i]) for i in range(0,len(bias))]
    biasstr = [new_round(biasnum[i]) for i in range(0,len(biasnum))]

    ALE = ICS_parameters_table.objects.get(project=project).ALE
    digits = ICS_parameters_table.objects.get(project=project).digits
    HalfALE = float(ALE)/2

    # 求解截距和斜率
    A = [float(resultA[i]) for i in range(0,len(resultA))] 
    B = [float(resultB[i]) for i in range(0,len(resultB))] 

    # 样本量
    samplesize=len(A)

    # 抓取对应项目的ALE,level1,level2,criteria1_range,criteria2_range,criteria1,criteria2
    ALE = ICS_parameters_table.objects.get(project=project).ALE
    level1 = float(ICS_parameters_table.objects.get(project=project).level1)
    level2 = float(ICS_parameters_table.objects.get(project=project).level2)
    criteria1_range = float(ICS_parameters_table.objects.get(project=project).criteria1_range)
    criteria2_range = float(ICS_parameters_table.objects.get(project=project).criteria2_range)
    criteria1 = float(ICS_parameters_table.objects.get(project=project).criteria1)
    criteria2 = float(ICS_parameters_table.objects.get(project=project).criteria2)
    HalfALE = float(ALE)/2

    # 离群值
    # outerID=[]
    # z = [abs(A[i]- B[i]) for i in range(0,samplesize)] 
    # z1 = 4*float(mean(z))
    # for i in range(len(A)):
    #     if z[i]>z1:
    #         outerID.append(ID[i])

    # 计算任意两点间的斜率,添加到列表S中
    S = []
    l = len(list(combinations(A,2))) # 排列组合总数
    for i in range(0,(samplesize-1)):
        for j in range((i+1),samplesize):
            if A[i]==A[j]:
                if B[i]>B[j]:
                    S.append(float("inf")) 
                elif B[i]<=B[j]:
                    S.append(float("-inf")) 
                else:
                    # S.append(Nan) 
                    pass
            else:
                S.append(round((B[i]-B[j])/(A[i]-A[j]),7))

    # 列表S排序
    S_sort = sorted(S)

    # 创建两个列表S_sort1和S_sort2 
    S_sort1 = S_sort
    S_sort2 = [S_sort[i] for i in range(0,len(S_sort)-1) if S_sort[i]<-1] 

    N = len(S_sort1)
    neg = len([S_sort[i] for i in range(0,len(S_sort)-1) if S_sort[i]<0] )  
    K = len(S_sort2)

    if N%2 == 0: 
        N1 = N/2
        b = (S_sort1[int(N1+K)]+S_sort1[int(N1+K+1)])/2   # 斜率
    elif N%2 == 1:
        N1 = (N-1)/2
        b = S_sort1[int(N1+K+1)]
    else:
        N1 = "Neither!"

    # 计算B-b*A
    lista = [B[i]-b*A[i] for i in range(0,samplesize)] 
    a = median(lista) # 截距

    # 斜率的置信区间
    C_gamma = 1.96*sqrt(samplesize*(samplesize-1)*(2*samplesize+5)/18)
    M1 = int(round((N-C_gamma)/2,0))
    M2 = N-M1+1
    b_lower = S_sort1[M1+K]
    b_upper = S_sort1[M2+K]


    # 截距的置信区间
    lista_lower = [B[i]-b_upper*A[i] for i in range(0,samplesize)] 
    lista_upper = [B[i]-b_lower*A[i] for i in range(0,samplesize)] 

    a_lower = median(lista_lower)
    a_upper = median(lista_upper)


    # 带入医学决定水平计算
    Y1 = b*level1+a
    Y1_lower = b_lower*level1+a_lower
    Y1_upper = b_upper*level1+a_upper

    SE1_XC1 = abs(Y1_lower-level1)/level1*100
    SE1_XC2 = abs(Y1_upper-level1)/level1*100
    SE1_XC = max(SE1_XC1,SE1_XC2)

    Y2 = b*level2+a
    Y2_lower = b_lower*level2+a_lower
    Y2_upper = b_upper*level2+a_upper

    SE2_XC1 = abs(Y2_lower-level2)/level2*100
    SE2_XC2 = abs(Y2_upper-level2)/level2*100
    SE2_XC = max(SE2_XC1,SE2_XC2)

    # 其他统计信息
    # 1 最大最小值
    lowestA = new_round(min(A),4)
    lowestB = new_round(min(B),4)
    highestA = new_round(max(A),4)
    highestB = new_round(max(B),4)

    # 2 平均数中位数
    meanA = new_round(mean(A),4)
    meanB = new_round(mean(B),4)
    medianA = new_round(median(A),4)
    medianB = new_round(median(B),4)

    # 3 标准差标准误
    sdA = new_round(sd(A),4)
    sdB = new_round(sd(B),4)
    seA = new_round(se(A),4)
    seB = new_round(se(B),4)

    # 有效位数、小数点后位数转换
    a = new_round(a,4)
    b = new_round(b,4)
    a_lower = new_round(a_lower,4)
    b_lower = new_round(b_lower,4)
    a_upper = new_round(a_upper,4)
    b_upper = new_round(b_upper,4)

    Y1 = new_round(Y1,4)
    Y2 = new_round(Y2,4)
    Y1_lower = new_round(Y1_lower,4)
    Y2_lower = new_round(Y2_lower,4)
    Y1_upper = new_round(Y1_upper,4)
    Y2_upper = new_round(Y2_upper,4)

    SE1_XCstr = new_round(SE1_XC,1)
    SE2_XCstr = new_round(SE2_XC,1)

    return render(request, 'report/ICS/QuantitativeReports/Operation.html', locals())

def ICS_QuantitativeReports_Save2(request,id): 
    # 用户信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    operation = request.POST["operation"]
    if operation == "Check":
        director = request.POST["director"] # 审核日期
        researchdate2 = request.POST["researchdate2"] # 审核日期
        ICS_main_table.objects.filter(id=id).update(director=director,researchdate2=researchdate2)
    elif operation == "Delete":
        ICS_main_table.objects.get(id=id).delete()
    elif operation == "Edit":
        reagent = request.POST["reagent"] # 检测试剂
        batch = request.POST["batch"] # 批号
        testdate = request.POST["testdate"] 
        assessdate = request.POST["assessdate"] 
        testname = request.POST["testname"]
        ICS_main_table.objects.filter(id=id).update(reagent=reagent,batch=batch,testdate=testdate,assessdate=assessdate,testname=testname)
    else:
        pass
    data = ICS_main_table.objects.all()
    return render(request, 'report/ICS/QuantitativeReports/QuantitativeReports.html', locals())

# 仪器比对报告生成系统 - 项目参数设置 - 首页
def ICS_ProjectParameters(request):
    # 用户信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    create = True
    data = ICS_parameters_table.objects.all()
    return render(request, 'report/ICS/ProjectParameters/ProjectParameters.html', locals())

# 仪器比对报告生成系统 - 新建参数设置
def ICS_ProjectParameters_Create(request):
    # 用户信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    return render(request, 'report/ICS/ProjectParameters/Create.html')

# 仪器比对报告生成系统 - 项目参数设置 - 编辑/删除
def ICS_ProjectParameters_Operate(request,id,operation):
    # 用户信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    data = ICS_parameters_table.objects.get(id=id)
    return render(request, 'report/ICS/ProjectParameters/Operation.html', locals())

# 仪器比对报告生成系统 - 新建参数设置 - 保存
def ICS_ProjectParameters_Save(request):
    # 用户信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    project = request.POST["project"]
    criteria1_range = request.POST["criteria1_range"]
    criteria1 = request.POST["criteria1"]
    criteria2_range = request.POST["criteria2_range"]
    criteria2 = request.POST["criteria2"]
    level1 = request.POST["level1"]
    level2 = request.POST["level2"]
    digits = request.POST["digits"]
    unit = request.POST["unit"]
    LOQ = request.POST["LOQ"]
    ALE = request.POST["ALE"]

    # 三 判断此份报告是否已被创建
    if ICS_parameters_table.objects.filter(project=project):
        create = False
        return render(request, 'report/ICS/ProjectParameters/Create.html', locals())
    else:
        ICS_parameters_table.objects.create(project=project,criteria1_range=criteria1_range,criteria1=criteria1,
        criteria2_range=criteria2_range,criteria2=criteria2,level1=level1,level2=level2,digits=digits,unit=unit,
        LOQ=LOQ,ALE=ALE)

        data = ICS_parameters_table.objects.all()
        return render(request, 'report/ICS/ProjectParameters/ProjectParameters.html',locals())

# 仪器比对报告生成系统 - 编辑参数设置 - 保存
def ICS_ProjectParameters_OperateSave(request):
    # 用户信息抓取
    UserInfo_dict = get_UserInfo(request)
    name = UserInfo_dict['name']
    User_class = UserInfo_dict['User_class']
    level = UserInfo_dict['level']

    # 操作
    operation = request.POST["operation"]
    id = request.POST["id"]
    if operation == "Edit":
        project = request.POST["project"]
        criteria1_range = request.POST["criteria1_range"]
        criteria1 = request.POST["criteria1"]
        criteria2_range = request.POST["criteria2_range"]
        criteria2 = request.POST["criteria2"]
        level1 = request.POST["level1"]
        level2 = request.POST["level2"]
        digits = request.POST["digits"]
        unit = request.POST["unit"]
        LOQ = request.POST["LOQ"]
        ALE = request.POST["ALE"]

        ICS_parameters_table.objects.filter(id=id).update(project=project,criteria1_range=criteria1_range,criteria1=criteria1,
        criteria2_range=criteria2_range,criteria2=criteria2,level1=level1,level2=level2,digits=digits,unit=unit,
        LOQ=LOQ,ALE=ALE)
    
    else:
        ICS_parameters_table.objects.filter(id=id).delete()

    data = ICS_parameters_table.objects.all()

    return render(request, 'report/ICS/ProjectParameters/ProjectParameters.html', locals())

