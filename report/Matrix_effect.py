from django.http import HttpResponse,HttpResponseRedirect
import numpy as np
import xlrd
from docx import Document
import math
from report.models import *
from report.effectnum import *
from datetime import datetime
import re
from icecream import ic

def Matrix_effect_fileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList):

    # 后台数据抓取（最小样本数，最大允许CV,PT化合物名称,有效位数,单位）
    maxBias = AdminInfo_dict["MatrixEffect_MaxBias"]

    # 后台管理系统-各项目参数设置-PT指标设置里找到是否设置了每个化合物的单位
    PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
    PTnorm = PTAccept_Dict['norm']

    #  第二步:开始文件读取

    # 创建第二步需要生成的结果容器
    Matrix_effect_dict={} # 定义需要生成的字典
    
    for file in files:
        if InstrumentPlatform=="液质":
            if InstrumentFactory =="Agilent":
                csv_file = file.seek(0)  # 此网址查找到的答案:https://www.jianshu.com/p/0d15ed85df2b
                file_data = file.read().decode('utf-8')
                lines = file_data.split('\r\n')
                for i in range(len(lines)): 
                    if len(lines[i])!=0:
                        lines[i]=re.split(r',\s*(?![^"]*\"\,)', lines[i])  # 以逗号分隔字符串,但忽略双引号内的逗号
                    else:
                        lines[i]=re.split(r',\s*(?![^"]*\"\,)', lines[i])
                        del lines[i] #最后一行如为空行，则删除该元素

                # 药物浓度平台的数据导出格式较不同
                if DetectionPlatform=="治疗药物检测平台":
                    norm = []  # 化合物列表
                    for j in range(len(lines[0])):  # 从第一行开始
                        if " Results" in lines[0][j]:
                            # 若原始字符串中含有','，切割完后首位会多出一个'"',需去除
                            if lines[0][j].split(" Results")[0][0] != '"':
                                norm.append(lines[0][j].split(" Results")[0])
                            else:
                                norm.append(lines[0][j].split(" Results")[0][1:])
        
                    nameindex=0  #实验号索引
                    Areaindex=[]
                    ISAreaindex=[]
                    AreaRatioindex=[]
                    for j in range(len(lines[1])):  #从第二行开始       
                        if lines[1][j] == "Name" :
                            nameindex=j
                        elif lines[1][j]  == "Area" :
                            Areaindex.append(j)
                        elif lines[1][j]  == "IS Area" :
                            ISAreaindex.append(j)
                        elif lines[1][j]  == "Area Ratio" :
                            AreaRatioindex.append(j)

                    # 定性指标的索引
                    dxindex = []
                    for i in range(len(norm)):
                        if "2" in norm[i]:
                            dxindex.append(i)
                    
                    if dxindex!=[]:
                        # 删除norm中的定性指标和定量指标的"1"
                        norm=[norm[i] for i in range(len(norm)) if("2" not in norm[i])]
                        norm=[norm[i].split("1")[0] for i in range(len(norm)) if("1" in norm[i])]
                        
                        # 删除concindex中的dxindex
                        Areaindex=[Areaindex[i] for i in range(len(Areaindex)) if(i not in dxindex)]
                        ISAreaindex=[ISAreaindex[i] for i in range(len(ISAreaindex)) if(i not in dxindex)]
                        AreaRatioindex=[AreaRatioindex[i] for i in range(len(AreaRatioindex)) if(i not in dxindex)]
                        
                
                else:
                    # 从第一行确定化合物名称(含有"-Q Results"),并添加进入化合物列表
                    norm=[] #化合物列表
                    for j in range(len(lines[0])):  #从第一行开始
                        if "-Q Results" in lines[0][j]:
                            if lines[0][j].split("-Q")[0][0]!='"':  # 若原始字符串中含有','，切割完后首位会多出一个'"',需去除  
                                norm.append(lines[0][j].split("-Q")[0])
                            else:
                                norm.append(lines[0][j].split("-Q")[0][1:])
        
                    nameindex=0  #实验号索引
                    Areaindex=[]
                    ISAreaindex=[]
                    AreaRatioindex=[]
                    for j in range(len(lines[1])):  #从第二行开始       
                        if lines[1][j] == "Name" :
                            nameindex=j
                        elif lines[1][j]  == "Area" :
                            Areaindex.append(j)
                        elif lines[1][j]  == "IS Area" :
                            ISAreaindex.append(j)
                        elif lines[1][j]  == "Area Ratio" :
                            AreaRatioindex.append(j)
        
                # 循环每个化合物
                for k in range(len(norm)):  

                    # 每个化合物的字典
                    normdict={}  

                    # 病人基质样本列表(PS-A-1) 
                    PSlist=[]
                    for i in range(len(lines)): 
                        if "PS" in lines[i][nameindex] and lines[i][nameindex][0:4] not in PSlist:
                            PSlist.append(lines[i][nameindex][0:4])

                    # 标准溶液列表
                    STDlist=[]
                    for i in range(len(lines)): 
                        if "STD" in lines[i][nameindex] and "S1" not in lines[i][nameindex] and lines[i][nameindex][0:5] not in STDlist:
                            STDlist.append(lines[i][nameindex][0:5])
                            
                    ic(STDlist)

                    # 混合样本列表
                    MIXlist=[]
                    for i in range(len(lines)): 
                        if "MIX" in lines[i][nameindex] and lines[i][nameindex][0:6] not in MIXlist:
                            MIXlist.append(lines[i][nameindex][0:6])

                    # 循环病人基质样本列表
                    for j in PSlist:
                        middlelist=[] 
                        for i in range(len(lines)):
                            if j in lines[i][nameindex]:
                                middlelist.append(effectnum(lines[i][Areaindex[k]],DigitsList[k]))
                                middlelist.append(effectnum(lines[i][ISAreaindex[k]],DigitsList[k]))

                                divisor=float(effectnum(lines[i][Areaindex[k]],DigitsList[k]))
                                dividend=float(effectnum(lines[i][ISAreaindex[k]],DigitsList[k]))

                                middlelist.append(new_round(divisor/dividend,DigitsList[k]))
                        normdict[j]=middlelist

                    # 循环标准溶液列表
                    for j in STDlist:
                        middlelist=[] 
                        for i in range(len(lines)):
                            if j in lines[i][nameindex]:
                                middlelist.append(effectnum(lines[i][Areaindex[k]],DigitsList[k]))
                                middlelist.append(effectnum(lines[i][ISAreaindex[k]],DigitsList[k]))

                                divisor=float(effectnum(lines[i][Areaindex[k]],DigitsList[k]))
                                dividend=float(effectnum(lines[i][ISAreaindex[k]],DigitsList[k]))

                                middlelist.append(new_round(divisor/dividend,DigitsList[k]))
                        normdict[j]=middlelist

                    # 循环混合样本列表
                    for j in MIXlist:
                        middlelist=[] 
                        for i in range(len(lines)):
                            if j in lines[i][nameindex]:
                                middlelist.append(effectnum(lines[i][Areaindex[k]],DigitsList[k]))
                                middlelist.append(effectnum(lines[i][ISAreaindex[k]],DigitsList[k]))

                                divisor=float(effectnum(lines[i][Areaindex[k]],DigitsList[k]))
                                dividend=float(effectnum(lines[i][ISAreaindex[k]],DigitsList[k]))

                                middlelist.append(new_round(divisor/dividend,DigitsList[k]))
                        normdict[j]=middlelist

                    Matrix_effect_dict[norm[k]]=normdict

            elif InstrumentFactory =="Waters":
                # 内标标识
                ISlist = ["D3", "D4", "D5", "D6", "D7", "D8", "dx", "d4", "d8"]

                # 若是最新的 2.0.1 版本的xlrd包，只支持 .xls 文件，读取.xlsx文件会报错。若要正常读取，需安装旧版本的xlrd：pip3 install xlrd==1.2.0
                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                file_data = data.sheets()[0]
                nrows = file_data.nrows
                ncols = file_data.ncols

                norm = []  # 化合物列表
                Compound_row = []  # 含有“Compound”关键词的所在行(包含内标)
                norm_row = []  # 实际化合物所在行(不包含内标)
                for i in range(nrows):
                    if "Compound" in str(file_data.row_values(i)[0]) and ":" in str(file_data.row_values(i)[0]):
                        Compound_row.append(i)

                    # 判断是否含有内标标识
                    if all(j not in str(file_data.row_values(i)[0]) for j in ISlist):
                        # 如果某一行第一列含有关键词"Compound"，则该行中含有化合物名称，化合物名称在：后
                        if "Compound" in str(file_data.row_values(i)[0]) and ":" in str(file_data.row_values(i)[0]):
                            norm.append(file_data.row_values(i)[0].split(":")[1].strip())  # strip()的作用是去除前后空格
                            norm_row.append(i)

                nameindex=0  #实验号索引
                Areaindex=0
                ISAreaindex=0
                for i in range(len(file_data.row_values(norm_row[0]+2))):  #第一个化合物表格确定samplename和浓度所在列，norm_row[0]为第一个化合物所在行，+2是该化合物表格位于该化合物所在行的下两行
                    if file_data.row_values(norm_row[0]+2)[i]=="ID":
                        nameindex=i
                    elif file_data.row_values(norm_row[0]+2)[i]=="Area":
                        Areaindex=i
                    elif file_data.row_values(norm_row[0]+2)[i]=="IS Area":
                        ISAreaindex=i

                # 未规范设置表格列名
                if nameindex == 0 or Areaindex == 0 or ISAreaindex == 0:
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                # 循环每个化合物
                for k in range(len(norm)):  

                    # 每个化合物的字典
                    normdict={}  

                    # 病人基质样本列表(PS-A-1) 
                    PSlist=[]

                    # 标准溶液列表
                    STDlist=[]

                    # 混合样本列表
                    MIXlist=[]

                    if k < len(norm)-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                        for i in range(norm_row[k], norm_row[k+1]):
                            print(file_data.row_values(i)[nameindex])
                            if "PS" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:4] not in PSlist:
                                PSlist.append(file_data.row_values(i)[nameindex][0:4])

                            elif ("STD-L" in file_data.row_values(i)[nameindex] or "STD-M" in file_data.row_values(i)[nameindex] or "STD-H" in file_data.row_values(i)[nameindex]) and file_data.row_values(i)[nameindex][0:5] not in STDlist:
                                STDlist.append(file_data.row_values(i)[nameindex][0:5])

                            elif "MIX" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:6] not in MIXlist:
                                MIXlist.append(file_data.row_values(i)[nameindex][0:6])

                        # 循环病人基质样本列表
                        for j in PSlist:
                            middlelist=[] 
                            for i in range(norm_row[k], norm_row[k+1]):
                                if j in file_data.row_values(i)[nameindex]:
                                    middlelist.append(effectnum(file_data.row_values(i)[Areaindex],DigitsList[k]))
                                    middlelist.append(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[k]))

                                    divisor=float(effectnum(file_data.row_values(i)[Areaindex],DigitsList[k]))
                                    dividend=float(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[k]))

                                    middlelist.append(new_round(divisor/dividend,3))
                            normdict[j]=middlelist

                        # 循环标准溶液列表
                        for j in STDlist:
                            middlelist=[] 
                            for i in range(norm_row[k], norm_row[k+1]):
                                if j in file_data.row_values(i)[nameindex]:
                                    middlelist.append(effectnum(file_data.row_values(i)[Areaindex],DigitsList[k]))
                                    middlelist.append(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[k]))
                                    
                                    divisor=float(effectnum(file_data.row_values(i)[Areaindex],DigitsList[k]))
                                    dividend=float(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[k]))

                                    middlelist.append(new_round(divisor/dividend,3))
                            normdict[j]=middlelist

                        # 循环混合样本列表
                        for j in MIXlist:
                            middlelist=[] 
                            for i in range(norm_row[k], norm_row[k+1]):
                                if j in file_data.row_values(i)[nameindex]:
                                    middlelist.append(effectnum(file_data.row_values(i)[Areaindex],DigitsList[k]))
                                    middlelist.append(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[k]))
                                    
                                    divisor=float(effectnum(file_data.row_values(i)[Areaindex],DigitsList[k]))
                                    dividend=float(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[k]))

                                    middlelist.append(new_round(divisor/dividend,3))
                            normdict[j]=middlelist
                    
                    else:
                        for i in range(norm_row[k],nrows): 
                            if "PS" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:4] not in PSlist:
                                PSlist.append(file_data.row_values(i)[nameindex][0:4])

                            elif ("STD-L" in file_data.row_values(i)[nameindex] or "STD-M" in file_data.row_values(i)[nameindex] or "STD-H" in file_data.row_values(i)[nameindex]) and file_data.row_values(i)[nameindex][0:5] not in STDlist:
                                STDlist.append(file_data.row_values(i)[nameindex][0:5])

                            elif "MIX" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:6] not in MIXlist:
                                MIXlist.append(file_data.row_values(i)[nameindex][0:6])

                        # 循环病人基质样本列表
                        for j in PSlist:
                            middlelist=[] 
                            for i in range(norm_row[k],nrows): 
                                if j in file_data.row_values(i)[nameindex]:
                                    middlelist.append(effectnum(file_data.row_values(i)[Areaindex],DigitsList[k]))
                                    middlelist.append(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[k]))
                                    
                                    divisor=float(effectnum(file_data.row_values(i)[Areaindex],DigitsList[k]))
                                    dividend=float(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[k]))

                                    middlelist.append(new_round(divisor/dividend,3))
                            normdict[j]=middlelist

                        # 循环标准溶液列表
                        for j in STDlist:
                            middlelist=[] 
                            for i in range(norm_row[k],nrows): 
                                if j in file_data.row_values(i)[nameindex]:
                                    middlelist.append(effectnum(file_data.row_values(i)[Areaindex],DigitsList[k]))
                                    middlelist.append(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[k]))
                                    
                                    divisor=float(effectnum(file_data.row_values(i)[Areaindex],DigitsList[k]))
                                    dividend=float(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[k]))

                                    middlelist.append(new_round(divisor/dividend,3))
                            normdict[j]=middlelist

                        # 循环混合样本列表
                        for j in MIXlist:
                            middlelist=[] 
                            for i in range(norm_row[k],nrows): 
                                if j in file_data.row_values(i)[nameindex]:
                                    middlelist.append(effectnum(file_data.row_values(i)[Areaindex],DigitsList[k]))
                                    middlelist.append(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[k]))
                                    
                                    divisor=float(effectnum(file_data.row_values(i)[Areaindex],DigitsList[k]))
                                    dividend=float(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[k]))

                                    middlelist.append(new_round(divisor/dividend,3))
                            normdict[j]=middlelist

                    Matrix_effect_dict[norm[k]]=normdict

            elif InstrumentFactory =="Thermo":
                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                norm = []  # Thermo的原始数据格式为一个化合物一个sheet,获取每个sheet的名字,即为化合物名称
                sheetindex = []  # 需要的化合物所在sheet索引列表
                for index in range(len(data.sheet_names())):
                    norm.append(data.sheet_names()[index].split("Sheet1")[1])
                    sheetindex.append(index)

                # 循环读取每个sheet工作表,即为每个化合物的表
                for index in range(len(sheetindex)):
                    file_data = data.sheets()[sheetindex[index]]
                    nrows=file_data.nrows
                    ncols=file_data.ncols

                    #第一行确定samplename和浓度所在列
                    nameindex=0
                    Areaindex=0
                    ISAreaindex=0
                    AreaRatioindex=0
                    for i in range(len(file_data.row_values(8))):  
                        if file_data.row_values(8)[i]=="Raw File Name":
                            nameindex=i
                        elif file_data.row_values(8)[i]=="Peak Area":
                            Areaindex=i
                        elif file_data.row_values(8)[i]=="ISTD Area":
                            ISAreaindex=i
                        elif file_data.row_values(8)[i]=="ION Ratio":
                            AreaRatioindex=i

                    # 每个化合物的字典
                    normdict={}  

                    # 病人基质样本列表(PS-A-1) 
                    PSlist=[]

                    # 标准溶液列表
                    STDlist=[]

                    # 混合样本列表
                    MIXlist=[]
                    for i in range(nrows): 
                        if "PS" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:4] not in PSlist:
                            PSlist.append(file_data.row_values(i)[nameindex][0:4])

                        elif ("STD-L" in file_data.row_values(i)[nameindex] or "STD-M" in file_data.row_values(i)[nameindex] or "STD-H" in file_data.row_values(i)[nameindex]) and file_data.row_values(i)[nameindex][0:5] not in STDlist:
                            STDlist.append(file_data.row_values(i)[nameindex][0:5])

                        elif "MIX" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:6] not in MIXlist:
                            MIXlist.append(file_data.row_values(i)[nameindex][0:6])

                    # 循环病人基质样本列表
                    for j in PSlist:
                        middlelist=[] 
                        for i in range(nrows):
                            if j in file_data.row_values(i)[nameindex]:
                                middlelist.append(effectnum(file_data.row_values(i)[Areaindex],DigitsList[j]))
                                middlelist.append(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[j]))

                                divisor=float(effectnum(file_data.row_values(i)[Areaindex],DigitsList[j]))
                                dividend=float(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[j]))

                                middlelist.append(new_round(divisor/dividend,3))
                        normdict[j]=middlelist

                    # 循环标准溶液列表
                    for j in STDlist:
                        middlelist=[] 
                        for i in range(nrows):
                            if j in file_data.row_values(i)[nameindex]:
                                middlelist.append(effectnum(file_data.row_values(i)[Areaindex],DigitsList[j]))
                                middlelist.append(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[j]))
                                
                                divisor=float(effectnum(file_data.row_values(i)[Areaindex],DigitsList[j]))
                                dividend=float(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[j]))

                                middlelist.append(new_round(divisor/dividend,3))
                        normdict[j]=middlelist

                    # 循环混合样本列表
                    for j in MIXlist:
                        middlelist=[] 
                        for i in range(nrows):
                            if j in file_data.row_values(i)[nameindex]:
                                middlelist.append(effectnum(file_data.row_values(i)[Areaindex],DigitsList[j]))
                                middlelist.append(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[j]))
                                
                                divisor=float(effectnum(file_data.row_values(i)[Areaindex],DigitsList[j]))
                                dividend=float(effectnum(file_data.row_values(i)[ISAreaindex],DigitsList[j]))

                                middlelist.append(new_round(divisor/dividend,3))
                        normdict[j]=middlelist
                    
                    Matrix_effect_dict[norm[index]]=normdict

            elif InstrumentFactory =="岛津":
                content= []
                for line in file:
                    try:
                        content.append(line.decode("UTF-8").replace("\r\n", "").split("\t"))  # windows下
                    except:
                        content.append(line.decode("GB2312").replace("\r\n", "").split("\t")) # linux下1

                # 确定样品名和浓度所在列的索引
                nameindex, Areaindex,ISAreaindex,AreaRatioindex = None, None,None, None
                for i, header in enumerate(content[2]):
                    if header == "样品名":
                        nameindex = i
                    elif header == "面积":
                        Areaindex=i 
                    elif header == "内标面积":
                        ISAreaindex=i 
                    elif header == "面积比":
                        AreaRatioindex=i 

                norm = []
                norm_row = []  # 化合物所在行

                for i, row in enumerate(content):
                    if row[0] == "Name":
                        # 若化合物名称后含有“-”，需切除(仅添加第一个化合物)        
                        norm.append(content[i][1])
                        norm_row.append(i)

                # 创建一个新列表来存储每个化合物的起始和结束索引
                indices = []

                # 循环遍历norm_row中的每个元素，除了最后一个
                for i in range(len(norm_row) - 1):
                    start_index = norm_row[i]
                    end_index = norm_row[i + 1] - 1
                    indices.append([start_index, end_index])

                indices.append([norm_row[-1], len(content)])

                # 创建一个新的列表存储过滤后的化合物名和索引
                filtered_norm = []
                filtered_row = indices
                # for name, row in zip(norm, indices):
                #     if all(sub not in name for sub in ['D3', 'D5', 'D7']):
                #         filtered_norm.append(name)
                #         filtered_row.append(row)
                
                # norm = filtered_norm   

                # 循环每个化合物
                for k in range(len(norm)):  

                    # 每个化合物的字典
                    normdict={}  

                    # 病人基质样本列表(PS-A-1) 
                    PSlist=[]

                    # 标准溶液列表
                    STDlist=[]

                    # 混合样本列表
                    MIXlist=[]

                    # 处理每个有效化合物
                    start = filtered_row[k][0] + 1  # 数据开始行，从化合物名称下一行开始
                    end = filtered_row[k][1]        # 结束行，直到下一个化合物的开始

                    for i in range(start, end):
                        if len(content[i]) > nameindex:
                            sample_id = content[i][nameindex]
                            if "PS" in sample_id and sample_id[0:4] not in PSlist:
                                PSlist.append(sample_id[0:4])

                            elif "STD-L" in sample_id or "STD-H" in sample_id:
                                STDlist.append(sample_id[0:5])

                            elif "MIX" in sample_id and sample_id[0:6] not in MIXlist:
                                MIXlist.append(sample_id[0:6])

                    # 循环病人基质样本列表
                    for j in PSlist:
                        middlelist=[] 
                        for i in range(start, end):
                            try:
                                if j in content[i][nameindex]:
                                    middlelist.append(effectnum(content[i][Areaindex],DigitsList[k]))
                                    middlelist.append(effectnum(content[i][ISAreaindex],DigitsList[k]))
                                    middlelist.append(new_round(float(content[i][AreaRatioindex]),3))
                            except:
                                pass
                        normdict[j]=middlelist

                    # 循环标准溶液列表
                    for j in STDlist:
                        middlelist=[] 
                        for i in range(start, end):
                            try:
                                if j in content[i][nameindex]:
                                    middlelist.append(effectnum(content[i][Areaindex],DigitsList[k]))
                                    middlelist.append(effectnum(content[i][ISAreaindex],DigitsList[k]))
                                    middlelist.append(new_round(float(content[i][AreaRatioindex]),3))
                            except:
                                pass
                        normdict[j]=middlelist

                    # 循环混合样本列表
                    for j in MIXlist:
                        middlelist=[] 
                        for i in range(start, end):
                            try:
                                if j in content[i][nameindex]:
                                    middlelist.append(effectnum(content[i][Areaindex],DigitsList[k]))
                                    middlelist.append(effectnum(content[i][ISAreaindex],DigitsList[k]))
                                    middlelist.append(new_round(float(content[i][AreaRatioindex]),3))
                            except:
                                pass
                        normdict[j]=middlelist

                    Matrix_effect_dict[norm[k]]=normdict

            elif InstrumentFactory =="AB":
                # 定义化合物列表，列表统一命名为norm
                norm = normAB

                # 获取上传的文件
                file_data = Document(file)

                # 每个表格最上方的标题内容列表，含有母离子和子离子的信息。需依此及母离子和子离子列表判断table索引
                paragraphs = [] 

                # 若标题长度为0或为换行等，不添加进入标题内容列表
                for p in file_data.paragraphs:
                    if len(p.text) != 0 and p.text != "\n" and len(p.text.strip()) != 0:
                        paragraphs.append(p.text.strip())

                # 确定table索引，母离子和子离子都与后台管理系统中设置的数值相同才证明是需要读取的定量表格
                tableindex = []
                for i in range(len(paragraphs)):
                    for j in range(len(ZP_Method_precursor_ion)):
                        if ZP_Method_precursor_ion[j] in paragraphs[i] and ZP_Method_product_ion[j] in paragraphs[i]:
                            tableindex.append(2*i+1)

                tables = file_data.tables  # 获取文件中的表格集

                # 循环定量表格的索引
                for k in range(len(tableindex)):
                    # 获取文件中的定量表格
                    tablequantify = tables[tableindex[k]] 

                    # 先把表格里的所有数据取出来放进一个列表中，读取速度会比直接读表格快很多
                    cells = tablequantify._cells
                    ROWS = len(tablequantify.rows)
                    COLUMNS = len(tablequantify.columns)
                    rowdatalist = []  # 每一行的数据列表
                    rowdatagatherlist = []  # 每一行的数据列表汇总列表

                    for i in range(ROWS*COLUMNS):
                        text = cells[i].text.replace("\n", "")
                        text = text.strip()  # 去除空白符
                        if i % COLUMNS != 0 or i == 0:
                            rowdatalist.append(text)
                        else:
                            rowdatagatherlist.append(rowdatalist)
                            rowdatalist = []
                            rowdatalist.append(text)
                    rowdatagatherlist.append(rowdatalist)

                    # AB厂家需自行计算Area Ratio值
                    nameindex=0
                    Areaindex=0
                    ISAreaindex=0

                    # 读取表格的第一行的单元格,判断实验号,峰面积和内标峰面积的索引
                    for i in range(len(rowdatagatherlist[0])):
                        if rowdatagatherlist[0][i] == "Sample Name" :
                            nameindex=i
                        elif "Area" in rowdatagatherlist[0][i] and "IS" not in rowdatagatherlist[0][i]:
                            Areaindex=i
                        elif "IS Area" in rowdatagatherlist[0][i]:
                            ISAreaindex=i

                    # 每个化合物的字典
                    normdict={}  

                    # 病人基质样本列表(PS-A-1) 
                    PSlist=[]
                    for i in range(len(rowdatagatherlist)): 
                        if "PS" in rowdatagatherlist[i][nameindex] and rowdatagatherlist[i][nameindex][0:4] not in PSlist:
                            PSlist.append(rowdatagatherlist[i][nameindex][0:4])

                    print(PSlist)

                    # 标准溶液列表
                    STDlist=[]
                    for i in range(len(rowdatagatherlist)): 
                        if "STD-L" in rowdatagatherlist[i][nameindex] or "STD-M" in rowdatagatherlist[i][nameindex] or "STD-H" in rowdatagatherlist[i][nameindex] and rowdatagatherlist[i][nameindex][0:5] not in STDlist:
                            STDlist.append(rowdatagatherlist[i][nameindex][0:5])
                    
                    print(STDlist)

                    # 混合样本列表
                    MIXlist=[]
                    for i in range(len(rowdatagatherlist)): 
                        if "MIX" in rowdatagatherlist[i][nameindex] and rowdatagatherlist[i][nameindex][0:6] not in MIXlist:
                            MIXlist.append(rowdatagatherlist[i][nameindex][0:6])

                    print(MIXlist)

                    # 循环病人基质样本列表
                    for j in PSlist:
                        middlelist=[] 
                        for i in range(len(rowdatagatherlist)):
                            if j in rowdatagatherlist[i][nameindex]:
                                middlelist.append(effectnum(rowdatagatherlist[i][Areaindex],DigitsList[k]))
                                middlelist.append(effectnum(rowdatagatherlist[i][ISAreaindex],DigitsList[k]))

                                divisor=float(effectnum(rowdatagatherlist[i][Areaindex],DigitsList[k]))
                                dividend=float(effectnum(rowdatagatherlist[i][ISAreaindex],DigitsList[k]))

                                middlelist.append(new_round(divisor/dividend,3))
                        normdict[j]=middlelist

                    # 循环标准溶液列表
                    for j in STDlist:
                        middlelist=[] 
                        for i in range(len(rowdatagatherlist)):
                            if j in rowdatagatherlist[i][nameindex]:
                                middlelist.append(effectnum(rowdatagatherlist[i][Areaindex],DigitsList[k]))
                                middlelist.append(effectnum(rowdatagatherlist[i][ISAreaindex],DigitsList[k]))

                                divisor=float(effectnum(rowdatagatherlist[i][Areaindex],DigitsList[k]))
                                dividend=float(effectnum(rowdatagatherlist[i][ISAreaindex],DigitsList[k]))

                                middlelist.append(new_round(divisor/dividend,3))

                        normdict[j]=middlelist

                    # 循环混合样本列表
                    for j in MIXlist:
                        middlelist=[] 
                        for i in range(len(rowdatagatherlist)):
                            if j in rowdatagatherlist[i][nameindex]:
                                middlelist.append(effectnum(rowdatagatherlist[i][Areaindex],DigitsList[k]))
                                middlelist.append(effectnum(rowdatagatherlist[i][ISAreaindex],DigitsList[k]))
                                
                                divisor=float(effectnum(rowdatagatherlist[i][Areaindex],DigitsList[k]))
                                dividend=float(effectnum(rowdatagatherlist[i][ISAreaindex],DigitsList[k]))

                                middlelist.append(new_round(divisor/dividend,3))
                        normdict[j]=middlelist

                    Matrix_effect_dict[norm[k]]=normdict

        elif InstrumentPlatform =="液相":
            pass
        ########文件读取完毕#######
                
    print("Matrix_effect_dict:%s" % (Matrix_effect_dict))
    #  第三步:文件读取完毕后的操作

    '''
    注释2:最终需要生成一个字典Matrix_effect_dict,数据格式如下：
    print(Matrix_effect_dict):
    {"化合物1":{"A":[Area1,IS Area1,Area/IS Area1,Area2,IS Area2,Area/IS Area2,Area3,IS Area3,Area/IS Area3,Area/IS Area的平均值,混合样本Area/IS Area的理论值,偏差],
    "B":[Area1,IS Area1,Area/IS Area1,Area2,IS Area2,Area/IS Area2,Area3,IS Area3,Area/IS Area3,Area/IS Area的平均值,混合样本Area/IS Area的理论值,偏差],...,
    "AL":[Area1,IS Area1,Area/IS Area1,Area2,IS Area2,Area/IS Area2,Area3,IS Area3,Area/IS Area3,Area/IS Area的平均值,混合样本Area/IS Area的理论值,偏差],...}
     "化合物2":...
    }
    '''

    # 添加Area/IS Area的平均值
    for key,value in Matrix_effect_dict.items():
        for r,c in value.items():
            mean_Area_ISArea=new_round((float(c[2])+float(c[5])+float(c[8]))/3,3) #Area/IS Area的平均值
            value[r].append(mean_Area_ISArea)

    # 添加混合样本Area/IS Area的理论值
    for key,value in Matrix_effect_dict.items():
        for r,c in value.items():
            if "PS-" in r or "STD-" in r:  # 判断是否是混合样本
                value[r].append("/") #不是混合样本添加反斜杠
            else: # 混合样本MIX-AL,MIX-AH...,提取PS-A和STD-L,找到对应字典中的值
                mean1=float(value["PS-"+r[4]][9]) #提取第一个A,找到A字典中的Area/IS Area的平均值,即为第9个值
                mean2=float(value["STD-"+r[5]][9]) #提取第二个L,找到L字典中的Area/IS Area的平均值,即为第9个值
                value[r].append(new_round((mean1+mean2)/2,3)) #是混合样本添加mean1和mean2的均值

    # 添加偏差(%)
    Matrix_effect_judgenum=0
    for key,value in Matrix_effect_dict.items():
        for r,c in value.items():
            if "PS-" in r or "STD-" in r:  # 判断是否是混合样本
                for i in [2,5,8]:
                    value[r].append("/") #不是混合样本添加反斜杠
            else: # 混合样本AL,AH...,提取第一个A和第二个L,找到对应字典中的值
                for i in [2,5,8]: # 2,5,8为三个Area/IS Area值在字典中的索引
                    num1=float(value[r][i]) #提取Area/IS Area
                    num2=float(value[r][10]) #提取混合样本Area/IS Area的理论值,索引为10

                    # bias=new_round(abs(num1-num2)/num2*100,2)  取绝对值
                    bias=new_round((num1-num2)/num2*100,2)  # 不取绝对值
                    if float(bias)>maxBias:
                        Matrix_effect_judgenum+=1
                        bias=bias
                    else:
                        bias=bias
                    value[r].append(bias) #是混合样本添加mean1和mean2的均值

    #  第四步:数据存入数据库

    # 如果Matrix_effect_judgenum的值等于0才将数据存入数据库中
    if Matrix_effect_judgenum==0:
        insert_list =[]
        for key,value in Matrix_effect_dict.items():
            for r,c in value.items():
                insert_list.append(Matrixeffect(reportinfo=reportinfo,norm=key,samplename=r,Area_1=c[0],IS_Area_1=c[1],
                Area_IS_Area_1=c[2],Area_2=c[3],IS_Area_2=c[4],Area_IS_Area_2=c[5],Area_3=c[6],IS_Area_3=c[7],Area_IS_Area_3=c[8],
                singlemean=c[9],complexmean=c[10],bias1=c[11],bias2=c[12],bias3=c[13]))    
        Matrixeffect.objects.bulk_create(insert_list)
    else:
        if DetectionPlatform=="研发与创新平台":
            insert_list =[]
            for key,value in Matrix_effect_dict.items():
                for r,c in value.items():
                    insert_list.append(Matrixeffect(reportinfo=reportinfo,norm=key,samplename=r,Area_1=c[0],IS_Area_1=c[1],
                    Area_IS_Area_1=c[2],Area_2=c[3],IS_Area_2=c[4],Area_IS_Area_2=c[5],Area_3=c[6],IS_Area_3=c[7],Area_IS_Area_3=c[8],
                    singlemean=c[9],complexmean=c[10],bias1=c[11],bias2=c[12],bias3=c[13]))    
            Matrixeffect.objects.bulk_create(insert_list)

    return {"Matrix_effect_dict":Matrix_effect_dict,"maxBias":maxBias}


def related_Matrix_effect(id,Digitsdict):
    
    # 定义需要生成的字典
    Matrixeffect_dict = {}  # 最终需要的字典


    # 1 基础数据抓取
    Matrixeffect_data = Matrixeffect.objects.filter(reportinfo_id=id)

    Matrixeffect_norm = []  # 待测物质列表
    for i in Matrixeffect_data:
        if i.norm not in Matrixeffect_norm:
            Matrixeffect_norm.append(i.norm)

    for i in Matrixeffect_norm:
        norm_dict={} #各待测物质的字典
        middle_table = Matrixeffect.objects.filter(reportinfo_id=id,norm=i) #各待测物质的数据表        
        for item in middle_table:
            #没有为每个化合物单独设置有效位数，则调用通用性设置
            if Digitsdict=={} or list(Digitsdict.values())[0]==None:     
                rowlist = [] 
                rowlist.append(item.Area_1)
                rowlist.append(item.IS_Area_1)
                rowlist.append(item.Area_IS_Area_1)
                rowlist.append(item.Area_2)
                rowlist.append(item.IS_Area_2)
                rowlist.append(item.Area_IS_Area_2)
                rowlist.append(item.Area_3)
                rowlist.append(item.IS_Area_3)
                rowlist.append(item.Area_IS_Area_3)
                rowlist.append(item.singlemean)
                rowlist.append(item.complexmean)
                rowlist.append(item.bias1)
                rowlist.append(item.bias2)
                rowlist.append(item.bias3)
                norm_dict[item.samplename]=rowlist
            #为每个化合物单独设置了有效位数，则调用每个化合物的设置
            else:
                rowlist=[] #各待测物质各samplename列表
                rowlist.append(effectnum(item.Area_1,Digitsdict[i]))
                rowlist.append(effectnum(item.IS_Area_1,Digitsdict[i]))
                rowlist.append(item.Area_IS_Area_1)
                rowlist.append(effectnum(item.Area_2,Digitsdict[i]))
                rowlist.append(effectnum(item.IS_Area_2,Digitsdict[i]))
                rowlist.append(item.Area_IS_Area_2)
                rowlist.append(effectnum(item.Area_3,Digitsdict[i]))
                rowlist.append(effectnum(item.IS_Area_3,Digitsdict[i]))
                rowlist.append(item.Area_IS_Area_3)
                rowlist.append(item.singlemean)
                rowlist.append(item.complexmean)
                rowlist.append(item.bias1)
                rowlist.append(item.bias2)
                rowlist.append(item.bias3)
                norm_dict[item.samplename]=rowlist

        Matrixeffect_dict[i]=norm_dict
    
    Matrixeffect_endreport_conclusion="混合样本中" + "、" .join(list(Matrixeffect_dict.keys()))+"的相应值(a)与高低浓度样本和病人样本中"+"、" .join(list(Matrixeffect_dict.keys()))+"响应值的均值(b)差异均在±20%范围内，说明无相对基质效应。"

    ic(Matrixeffect_dict)
    return {"Matrixeffect_dict":Matrixeffect_dict,"Matrixeffect_endreport_conclusion":Matrixeffect_endreport_conclusion}
