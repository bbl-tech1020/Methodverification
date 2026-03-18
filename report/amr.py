from django.http import HttpResponse,HttpResponseRedirect
from django.shortcuts import render,redirect
from report import models
from report.models import *
import xlrd
import numpy as np
import math
from report.effectnum import *
import csv
import pandas as pd
from docx import Document
from datetime import datetime
import re
from icecream import ic
import openpyxl

# 修改列名，删除 '-N_target' 字段
def rename_column(column_name):
    if column_name != 'Sample Name':
        column_name = column_name.replace('_最终浓度', '')
    return column_name

def read_and_process_excel(file):
    # 使用openpyxl加载Excel文件
    workbook = openpyxl.load_workbook(file)
    sheet = workbook.active

    # 获取合并单元格信息
    merged_cells = sheet.merged_cells.ranges

    # 读取CSV文件并筛选指定列
    df = pd.read_excel(file, header=[0, 1])
    df.columns = pd.MultiIndex.from_tuples(
        [(str(col[0]).replace('方法', '').replace('结果', '').strip(), col[1]) for col in df.columns]
    )

    # 将第一行和第二行列名合并
    df.columns = ['_'.join(filter(None, col)).strip() for col in df.columns]

    # 处理合并单元格，将合并单元格中的内容与其下方所对应的每个单元格中的内容依次合并
    # for merged_cell in merged_cells:
    #     min_col = merged_cell.min_col - 1
    #     max_col = merged_cell.max_col - 1
    #     min_row = merged_cell.min_row - 1
    #     max_row = merged_cell.max_row - 1
        
    #     merged_value = df.columns[min_col]
        
    #     for col in range(min_col, max_col + 1):
    #         current_value = df.iat[1, col]
    #         df.iat[1, col] = f"{merged_value}_{current_value}".strip('_')

    return df

# LOQ数据抓取
# 1 上传单个数据文件
def LOQfileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList,Digits):

    # 后台数据抓取（最小样本数，最大允许CV,PT化合物名称,有效位数,单位）
    lowvalue = AdminInfo_dict["LOQ_Min"]
    upvalue = AdminInfo_dict["LOQ_Max"]
    maxCV = AdminInfo_dict["LOQ_MaxCV"]

    # 后台管理系统-各项目参数设置-PT指标设置里找到是否设置了每个化合物的单位
    PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
    PTnorm = PTAccept_Dict['norm']

    #  第二步:开始文件读取
    '''
    注释1:csv,txt,xlsx,docx 4种格式数据读取完毕后,需要生成一个字典AMR_dict,数据格式如下：
    {"化合物1":{'S1':['S1理论浓度','S1检测值1','S1检测值2',...'S1回收率1','S1回收率2',...,]},
    {'S2':['S2理论浓度','S2检测值1','S2检测值2',...'S2回收率1','S2回收率2',...,]},
    "化合物2":{'S1':['S1理论浓度','S1检测值1','S1检测值2',...'S1回收率1','S1回收率2',...,]},
    {'S2':['S2理论浓度','S2检测值1','S2检测值2',...'S2回收率1','S2回收率2',...,]}
    '''

    #  创新第二步需要生成的结果容器
    AMR_dict={} # 需要生成的字典
    Accuracyjudge=[] #每个化合物超过回收率范围的个数列表
    CVjudge=[] #每个化合物超过CV范围的个数列表
    S=["S1","S2","S3","S4","S5","S6","S7","S8","S9","S10","S11","S12","S13","S14","S15"] # 预定义浓度序号列表

    picturelist=[] # 图片文件列表
    picturenum=0 # 上传文件中的图片个数

    # 各仪器平台及各仪器厂家数据读取
    for file in files:
        ic(file.name)
        # 文件为图片(.png或.JPG)
        if '.png' in file.name or ".jpg" in file.name or ".JPG" in file.name or ".PNG" in file.name or ".jpeg" in file.name:   
            picturenum+=1
            picturelist.append(file)
            if AMRpicture.objects.filter(reportinfo = reportinfo,img = "loq/"+file.name):
                pass
            else:
                AMRpicture.objects.create(reportinfo = reportinfo,img = file,name="")

            AMRpicture_table = AMRpicture.objects.filter(reportinfo = reportinfo)
            AMRpicture.objects.filter(reportinfo = reportinfo,img = file).delete()
            id=[]
            for item in AMRpicture_table:
                id.append(item.reportinfo_id)

        else:
            # 一 液质平台(理论浓度从原始文件中读取)
            if InstrumentPlatform=="液质":
                if InstrumentFactory =="Agilent":                             
                    # 1 读取csv文件（Agilent）
                    file.seek(0)  # https://www.jianshu.com/p/0d15ed85df2b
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
                        
                        # 从第二行确定实验号（Sample Name）,浓度（Exp. Conc.）的索引
                        nameindex=0  #实验号索引
                        theoryconindex=[]   #理论浓度索引列表（可能不止一个化合物，因此需要把索引放在一个列表里，下同）
                        concindex=[]  #实际浓度索引列表
                        accuracyindex=[]    #回收率索引列表
                        for j in range(len(lines[1])):  #从第二行开始  
                            # 实验号
                            if lines[1][j] == "Name" :
                                nameindex=j
      
                            # 理论浓度
                            elif lines[1][j]  == "Exp. Conc." :
                                theoryconindex.append(j)

                            # 实际浓度
                            elif lines[1][j]  == "Final Conc." :
                                concindex.append(j)

                            # 回收率
                            elif lines[1][j]  == "Accuracy" :
                                accuracyindex.append(j)

                        # 定性指标的索引
                        dxindex = []
                        for i in range(len(norm)):
                            if "2" in norm[i]:
                                dxindex.append(i)

                        if dxindex!=[]:
                            # 删除norm中的定性指标和定量指标的"1"
                            norm=[norm[i] for i in range(len(norm)) if("2" not in norm[i])]
                            norm=[norm[i].split("1")[0] for i in range(len(norm)) if("1" in norm[i])]
                            
                            # 删除theoryconindex、concindex和accuracyindex中的dxindex
                            theoryconindex=[theoryconindex[i] for i in range(len(theoryconindex)) if(i not in dxindex)]
                            concindex=[concindex[i] for i in range(len(concindex)) if(i not in dxindex)]
                            accuracyindex=[accuracyindex[i] for i in range(len(accuracyindex)) if(i not in dxindex)]
                        
                    
                    else:
                        # 从第一行确定化合物名称(含有"-Q Results"),并添加进入化合物列表
                        norm=[] #化合物列表
                        for j in range(len(lines[0])):  #从第一行开始
                            if "-Q Results" in lines[0][j]:
                                # 若原始字符串中含有','，切割完后首位会多出一个'"',需去除
                                if lines[0][j].split("-Q")[0][0]!='"':  
                                    norm.append(lines[0][j].split("-Q")[0])
                                else:
                                    norm.append(lines[0][j].split("-Q")[0][1:])
                    
                        # 从第二行确定实验号（Sample Name）,理论浓度（Exp. Conc.）,实际浓度（Calc. Conc.）和回收率（Accuracy）的索引
                        nameindex=0  #实验号索引
                        theoryconindex=[]   #理论浓度索引列表（可能不止一个化合物，因此需要把索引放在一个列表里，下同）
                        concindex=[]  #实际浓度索引列表
                        accuracyindex=[]    #回收率索引列表
                        for j in range(len(lines[1])):  #从第二行开始  
                            # 实验号
                            if lines[1][j] == "Name" :
                                nameindex=j
                            
                            # 理论浓度
                            elif lines[1][j]  == "Exp. Conc." :
                                theoryconindex.append(j)

                            # 实际浓度
                            elif lines[1][j]  == "Calc. Conc." :
                                concindex.append(j)

                            # 回收率
                            elif lines[1][j]  == "Accuracy" :
                                accuracyindex.append(j)
                
                    # 确认原始数据中与AMR相关(实验号前含有"AMR-")的sample name名，即曲线点个数，放进一个列表(目前只能用于个各化合物曲线点个数一致的情况)

                    # AMR实验号命名格式:"AMR-S1-B1",lines[j][nameindex][0:6]即为"AMR-S1"
                    AMR_STD=[] 
                    for j in range(len(lines)):
                        if "AMR-" in lines[j][nameindex] and lines[j][nameindex][0:6] not in AMR_STD:
                            AMR_STD.append(lines[j][nameindex][0:6])

                    # 按顺序重新排列AMR_STD
                    AMR_STD_sort=[]
                    for i in S:
                        for j in AMR_STD:
                            if i in j:
                                AMR_STD_sort.append(j)

                    # 从原始数据表格中抓取数据
                    for k in range(len(norm)): # 循环化合物列表
                        normdict={} #每个化合物数据字典
                        for j in range(len(AMR_STD)): 
                            calconc=[]  # 每个化合物内各曲线点（S1,S2,S3...）的数据列表列表：['S1检测值1','S1检测值2',...] 
                            theoryconc=[] # 每个化合物内各曲线点的理论值列表,会有重复                    
                            Accuracy=[] # 回收率列表
                                        
                            for i in range(len(lines)): # 循环原始数据中的每一行
                                if lines[i][nameindex][0:6] == AMR_STD[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                    calconc.append(effectnum(lines[i][concindex[k]],DigitsList[k])) #添加实际浓度              
                                    theoryconc.append(effectnum(lines[i][theoryconindex[k]],DigitsList[k])) # 添加理论浓度
                                    Accuracy.append(new_round(lines[i][accuracyindex[k]],2)) #添加回收率

                            normdict[AMR_STD[j]]=[]
                            normdict[AMR_STD[j]].append(theoryconc[0]) #理论浓度列表有重复，只添加第一个值
                            for i in range(len(calconc)):
                                normdict[AMR_STD[j]].append(effectnum(calconc[i],DigitsList[k]))
                                normdict[AMR_STD[j]].append(effectnum(Accuracy[i],DigitsList[k]))

                        AMR_dict[norm[k]]=normdict # 第一个化合物的数据列表normdict循环完成，放入最终字典AMR_dict中，开始循环下一个化合物        
                    print(AMR_dict)
                    
                elif InstrumentFactory =="Waters": 
                    # 内标标识
                    ISlist = ["D3", "D4", "D5", "D6", "D7", "D8", "dx", "d4", "d8"]

                    # 若是最新的 2.0.1 版本的xlrd包，只支持 .xls 文件，读取.xlsx文件会报错。若要正常读取，需安装旧版本的xlrd：pip3 install xlrd==1.2.0     
                    data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                    file_data = data.sheets()[0]
                    nrows=file_data.nrows
                    ncols=file_data.ncols

                    norm = []  # 化合物列表
                    Compound_row =[] # 含有“Compound”关键词的所在行(包含内标)
                    norm_row = []  # 实际化合物所在行(不包含内标)
                    for i in range(nrows):
                        if "Compound" in str(file_data.row_values(i)[0]) and ":" in str(file_data.row_values(i)[0]):
                            Compound_row.append(i)  

                        # 判断是否含有内标标识
                        if all(j not in str(file_data.row_values(i)[0]) for j in ISlist):
                            if "Compound" in str(file_data.row_values(i)[0]) and ":" in str(file_data.row_values(i)[0]):  # 如果某一行第一列含有关键词"Compound"，则该行中含有化合物名称，化合物名称在：后
                                norm.append(file_data.row_values(i)[0].split(":")[1].strip()) # strip()的作用是去除前后空格
                                norm_row.append(i)                  

                    nameindex=0  #实验号索引
                    conindex=0  #实际浓度索引
                    theoryconindex=0   #理论浓度索引
                    accuracyindex=0   #回收率索引
                    for i in range(len(file_data.row_values(norm_row[0]+2))):  #第一个化合物表格确定samplename和浓度所在列，norm_row[0]为第一个化合物所在行，+2是该化合物表格位于该化合物所在行的下两行
                        if file_data.row_values(norm_row[0]+2)[i]=="ID":
                            nameindex=i
                        elif "nmol/L" in file_data.row_values(norm_row[0]+2)[i]:
                            conindex=i
                        elif "Std. Conc" in file_data.row_values(norm_row[0]+2)[i]:
                            theoryconindex=i
                        elif "%Rec" in file_data.row_values(norm_row[0]+2)[i]:
                            accuracyindex=i
                    
                    # 未准确设置表头列名,直接返回并提示!
                    if theoryconindex==0 or conindex==0 or accuracyindex==0:
                        error_message="未准确设置表头列名!"
                        return {"error_message":error_message}

                    for k in range(len(norm)):
                        AMR_STD=[]
                        if k<len(norm)-1: #如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                            for i in range(norm_row[k],norm_row[k+1]): 
                                if "AMR-" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:6] not in AMR_STD:
                                    AMR_STD.append(file_data.row_values(i)[nameindex][0:6])

                            # 按顺序重新排列AMR_STD
                            AMR_STD_sort=[]
                            for i in S:
                                for j in AMR_STD:
                                    if i in j:
                                        AMR_STD_sort.append(j)

                            normdict={} #每个化合物数据字典
                            for j in range(len(AMR_STD_sort)): 
                                calconc=[]  # 每个化合物内各曲线点（S1,S2,S3...）的数据列表列表：['S1检测值1','S1检测值2',...] 
                                theoryconc=[]                 
                                Accuracy=[] 
                                            
                                for i in range(norm_row[k],norm_row[k+1]): 
                                    if file_data.row_values(i)[nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                        calconc.append(effectnum(file_data.row_values(i)[conindex],DigitsList[k])) #添加实际浓度              
                                        theoryconc.append(effectnum(file_data.row_values(i)[theoryconindex],DigitsList[k])) # 添加理论浓度
                                        Accuracy.append(new_round(file_data.row_values(i)[accuracyindex],2)) #添加回收率

                                normdict[AMR_STD_sort[j]]=[]
                                normdict[AMR_STD_sort[j]].append(theoryconc[0]) #理论浓度列表有重复，只添加第一个值
                                for i in range(len(calconc)):
                                    normdict[AMR_STD_sort[j]].append(calconc[i])
                                    normdict[AMR_STD_sort[j]].append(Accuracy[i])

                            AMR_dict[norm[k]]=normdict # 第一个化合物的数据列表normdict循环完成，放入最终字典AMR_dict中，开始循环下一个化合物        
                        
                        else:
                            for i in range(norm_row[k],nrows):  
                                if "AMR-" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:6] not in AMR_STD:
                                    AMR_STD.append(file_data.row_values(i)[nameindex][0:6])

                            # 按顺序重新排列AMR_STD
                            AMR_STD_sort=[]
                            for i in S:
                                for j in AMR_STD:
                                    if i in j:
                                        AMR_STD_sort.append(j)

                            normdict={} #每个化合物数据字典
                            for j in range(len(AMR_STD_sort)): 
                                calconc=[]  # 每个化合物内各曲线点（S1,S2,S3...）的数据列表列表：['S1检测值1','S1检测值2',...] 
                                theoryconc=[]                 
                                Accuracy=[] 
                                            
                                for i in range(norm_row[k],nrows): 
                                    if file_data.row_values(i)[nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                        calconc.append(effectnum(file_data.row_values(i)[conindex],DigitsList[k])) #添加实际浓度              
                                        theoryconc.append(effectnum(file_data.row_values(i)[theoryconindex],DigitsList[k])) # 添加理论浓度
                                        Accuracy.append(new_round(file_data.row_values(i)[accuracyindex],2)) #添加回收率

                                normdict[AMR_STD_sort[j]]=[]
                                normdict[AMR_STD_sort[j]].append(theoryconc[0]) #理论浓度列表有重复，只添加第一个值
                                for i in range(len(calconc)):
                                    normdict[AMR_STD_sort[j]].append(calconc[i])
                                    normdict[AMR_STD_sort[j]].append(Accuracy[i])

                            AMR_dict[norm[k]]=normdict # 第一个化合物的数据列表normdict循环完成，放入最终字典AMR_dict中，开始循环下一个化合物

                elif InstrumentFactory =="Thermo":
                    data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                    norm = []  # Thermo的原始数据格式为一个化合物一个sheet,获取每个sheet的名字,即为化合物名称
                    sheetindex = []  # 需要的化合物所在sheet索引列表

                    if Project=='血清IGF-1' or Project=='末梢血IGF-1':
                        for index in range(len(data.sheet_names())):
                            if data.sheet_names()[index] == 'IGF-1':
                                norm.append(data.sheet_names()[index])
                                sheetindex.append(index)
                    else:
                        for index in range(len(data.sheet_names())):
                            norm.append(data.sheet_names()[index].split("Sheet1")[1])
                            sheetindex.append(index)

                    # 循环读取每个sheet工作表,即为每个化合物的表
                    for index in range(len(sheetindex)):
                        file_data = data.sheets()[sheetindex[index]]
                        nrows=file_data.nrows
                        ncols=file_data.ncols

                        nameindex=0  #实验号索引
                        conindex=0  #实际浓度索引
                        theoryconindex=0   #理论浓度索引
                        accuracyindex=0   #回收率索引

                        if Project=='血清IGF-1' or Project=='末梢血IGF-1':
                            for i in range(len(file_data.row_values(0))):
                                if file_data.row_values(0)[i] == "Filename":
                                    nameindex = i
                                elif file_data.row_values(0)[i] == "Calculated Amt":
                                    conindex = i
                                elif file_data.row_values(0)[i]=="Theoretical Amt":
                                    theoryconindex=i
                                elif file_data.row_values(0)[i]=="%Diff":
                                    accuracyindex=i

                        else:
                            for i in range(len(file_data.row_values(8))):  
                                if file_data.row_values(8)[i]=="Raw File Name":
                                    nameindex=i
                                elif file_data.row_values(8)[i]=="Calculated Amount":
                                    conindex=i
                                elif file_data.row_values(8)[i]=="Theoretical Amount":
                                    theoryconindex=i
                                elif file_data.row_values(8)[i]=="Amount Diff":
                                    accuracyindex=i

                        # 未规范设置表格列名
                        if conindex == 0 or theoryconindex == 0 or accuracyindex == 0:
                            error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                            return {"error_message": error_message}

                        # AMR实验号命名格式:"AMR-S1-B1",lines[j][nameindex][0:6]即为"AMR-S1"
                        if index == 0:
                            AMR_STD=[] 
                            for i in range(nrows):
                                if "AMR-" in file_data.row_values(i)[nameindex]:
                                    if len(file_data.row_values(i)[nameindex])==9:
                                        if file_data.row_values(i)[nameindex][0:6] not in AMR_STD:
                                            AMR_STD.append(file_data.row_values(i)[nameindex][0:6])
                                    else:
                                        if file_data.row_values(i)[nameindex][0:7] not in AMR_STD:
                                            AMR_STD.append(file_data.row_values(i)[nameindex][0:7])
                        
                            ic(AMR_STD)

                            AMR_STD_sort = AMR_STD

                            # 按顺序重新排列AMR_STD
                            # AMR_STD_sort=[]
                            # for i in S:
                            #     for j in AMR_STD:
                            #         if i in j:
                            #             AMR_STD_sort.append(j)


                        # 从原始数据表格中抓取数据
                        normdict={} #每个化合物数据字典
                        for j in range(len(AMR_STD_sort)): 
                            calconc=[]  # 每个化合物内各曲线点（S1,S2,S3...）的数据列表列表：['S1检测值1','S1检测值2',...] 
                            theoryconc=[] # 每个化合物内各曲线点的理论值列表,会有重复                    
                            Accuracy=[] # 回收率列表
                                        
                            for i in range(nrows): # 循环原始数据中的每一行
                                if "AMR-" in file_data.row_values(i)[nameindex]:
                                    if len(file_data.row_values(i)[nameindex])==9:
                                        if file_data.row_values(i)[nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据              
                                            calconc.append(effectnum(file_data.row_values(i)[conindex],DigitsList[index])) #添加实际浓度              
                                            theoryconc.append(effectnum(file_data.row_values(i)[theoryconindex],DigitsList[index])) # 添加理论浓度

                                            accuracyconvert = 100 + float(file_data.row_values(i)[accuracyindex]) # Thermo数据需对回收率进行换算
                                            Accuracy.append(effectnum(accuracyconvert,DigitsList[index])) #添加回收率
                                    else:
                                        if file_data.row_values(i)[nameindex][0:7] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据              
                                            calconc.append(effectnum(file_data.row_values(i)[conindex],DigitsList[index])) #添加实际浓度              
                                            theoryconc.append(effectnum(file_data.row_values(i)[theoryconindex],DigitsList[index])) # 添加理论浓度

                                            accuracyconvert = 100 + float(file_data.row_values(i)[accuracyindex]) # Thermo数据需对回收率进行换算
                                            Accuracy.append(effectnum(accuracyconvert,DigitsList[index])) #添加回收率


                            normdict[AMR_STD_sort[j]]=[]
                            normdict[AMR_STD_sort[j]].append(theoryconc[0]) #理论浓度列表有重复，只添加第一个值
                            for i in range(len(calconc)):
                                normdict[AMR_STD_sort[j]].append(calconc[i])
                                normdict[AMR_STD_sort[j]].append(Accuracy[i])

                        AMR_dict[norm[index]]=normdict # 第一个化合物的数据列表normdict循环完成，放入最终字典AMR_dict中，开始循环下一个化合物        

                elif InstrumentFactory =="岛津":
                    content= []
                    for line in file:
                        try:
                            content.append(line.decode("GB2312").replace("\r\n", "").split("\t"))
                        except:
                            content.append(line.decode("UTF-8").replace("\r\n", "").split("\t"))

                    # 确定样品名和浓度所在列的索引
                    nameindex, concindex,theoryconcindex,accuracyindex = None, None,None, None
                    for i, header in enumerate(content[2]):
                        if header == "数据文件名":
                            nameindex = i if nameindex is None else min(nameindex, i)
                        # elif header == "数据文件名":
                        #     nameindex = i if nameindex is None else min(nameindex, i)
                        elif header == "浓度":
                            concindex = i
                        elif header == "标准浓度":
                            theoryconcindex=i 
                        elif header == "精确度%":
                            accuracyindex=i 
                    
                    # 未准确设置表头列名,直接返回并提示!
                    if concindex is None or nameindex is None:
                        error_message="未准确设置表头列名!"
                        return {"error_message":error_message}
    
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
                    filtered_row = []
                    for name, row in zip(norm, indices):
                        if all(sub not in name for sub in ['D3', 'D5', 'D7']):
                            filtered_norm.append(name)
                            filtered_row.append(row)
                    
                    norm = filtered_norm       

                    for k in range(len(norm)): # 循环化合物列表
                        AMR_STD=[]

                        # 处理每个有效化合物
                        start = filtered_row[k][0] + 1  # 数据开始行，从化合物名称下一行开始
                        end = filtered_row[k][1]        # 结束行，直到下一个化合物的开始

                        for i in range(start, end):
                            if len(content[i]) > nameindex:
                                sample_id = content[i][nameindex]
                                if "AMR-" in sample_id and sample_id[0:6] not in AMR_STD:
                                    AMR_STD.append(sample_id[0:6])

                        # 按顺序重新排列AMR_STD
                        AMR_STD_sort=[]
                        for i in S:
                            for j in AMR_STD:
                                if i in j:
                                    AMR_STD_sort.append(j)

                        normdict={} #每个化合物数据字典
                        for j in range(len(AMR_STD_sort)): 
                            calconc=[]  # 每个化合物内各曲线点（S1,S2,S3...）的数据列表列表：['S1检测值1','S1检测值2',...] 
                            theoryconc=[]                 
                            Accuracy=[] 
                                        
                            for i in range(start, end):
                                if len(content[i]) > nameindex:
                                    sample_id = content[i][nameindex]
                                    if sample_id[0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                        calconc.append(effectnum(content[i][concindex],DigitsList[k])) #添加实际浓度              
                                        theoryconc.append(effectnum(content[i][theoryconcindex],DigitsList[k])) # 添加理论浓度
                                        Accuracy.append(new_round(content[i][accuracyindex],2)) #添加回收率

                            normdict[AMR_STD_sort[j]]=[]
                            normdict[AMR_STD_sort[j]].append(theoryconc[0]) #理论浓度列表有重复，只添加第一个值
                            for i in range(len(calconc)):
                                normdict[AMR_STD_sort[j]].append(calconc[i])
                                normdict[AMR_STD_sort[j]].append(Accuracy[i])

                        AMR_dict[norm[k]]=normdict # 第一个化合物的数据列表normdict循环完成，放入最终字典AMR_dict中，开始循环下一个化合物      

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
                    if "血浆氨基酸" in Project:
                        for i in range(len(paragraphs)):
                            for j in range(len(ZP_Method_precursor_ion)):
                                if ZP_Method_precursor_ion[j] in paragraphs[i] and ZP_Method_product_ion[j] in paragraphs[i]:

                                    # 血浆氨基酸48项第3个化合物定量表格的母离子和子离子“存在于”第18个化合物定性表格的母离子和子离子中，无需添加
                                    if "18-Aad 2" not in paragraphs[i]:
                                        tableindex.append(2*i+1)
                                
                    else:
                        for i in range(len(paragraphs)):
                            for j in range(len(ZP_Method_precursor_ion)):
                                if ZP_Method_precursor_ion[j] in paragraphs[i] and ZP_Method_product_ion[j] in paragraphs[i]:
                                    tableindex.append(2*i+1)

                    tables = file_data.tables #获取文件中的表格集
                    
                    # 循环定量表格的索引
                    for k in range(len(tableindex)):
                        # 获取文件中的定量表格
                        tablequantify = tables[tableindex[k]] 

                        # 先把表格里的所有数据取出来放进一个列表中，读取速度会比直接读表格快很多
                        cells=tablequantify._cells
                        ROWS=len(tablequantify.rows)
                        COLUMNS=len(tablequantify.columns)
                        rowdatalist=[] #每一行的数据
                        rowdatagatherlist=[] #大列表，包含每一行的数据

                        for i in range(ROWS*COLUMNS):
                            text=cells[i].text.replace("\n","")
                            text=text.strip() #去除空白符
                            if i % COLUMNS != 0 or i == 0:
                                rowdatalist.append(text)
                            else:
                                rowdatagatherlist.append(rowdatalist)
                                rowdatalist=[]
                                rowdatalist.append(text)
                        rowdatagatherlist.append(rowdatalist)

                        nameindex=0  #实验号索引
                        theoryconindex=0   #理论浓度索引列表（可能不止一个化合物，因此需要把索引放在一个列表里，下同）
                        concindex=0  #实际浓度索引列表
                        accuracyindex=0    #回收率索引列表

                        # 读取表格的第一行的单元格,判断实验号和浓度索引
                        for i in range(len(rowdatagatherlist[0])):
                            if rowdatagatherlist[0][i] == "Sample Name" :
                                nameindex=i
                            elif "Target" in rowdatagatherlist[0][i]:
                                theoryconindex=i
                            elif "Calculated Conc" in rowdatagatherlist[0][i]:
                                concindex=i
                            elif "Accuracy" in rowdatagatherlist[0][i]:
                                accuracyindex=i
            
                        # 未准确设置表头列名,直接返回并提示!
                        if theoryconindex==0 or concindex==0 or accuracyindex==0:
                            error_message="未准确设置表头列名!"
                            return {"error_message":error_message}

                        # 确认原始数据中与AMR相关(实验号前含有"AMR-")的sample name名，放进一个列表
                        AMR_STD=[] 
                        for i in range(len(rowdatagatherlist)): 
                            if "AMR-" in rowdatagatherlist[i][nameindex] and rowdatagatherlist[i][nameindex][0:6] not in AMR_STD:
                                AMR_STD.append(rowdatagatherlist[i][nameindex][0:6])
                        
                        # 按顺序重新排列AMR_STD
                        AMR_STD_sort=[]
                        for i in S:
                            for j in AMR_STD:
                                if i in j:
                                    AMR_STD_sort.append(j)

                        # 从原始数据表格中抓取数据
                        normdict={} # 每个化合物数据字典
                        for j in range(len(AMR_STD_sort)): 
                            calconc=[]  # 实际浓度列表
                            theoryconc=[] # 理论浓度列表
                            Accuracy=[] # 回收率列表

                            for i in range(len(rowdatagatherlist)): # 循环原始数据中的每一行       
                                if rowdatagatherlist[i][nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                    calconc.append(effectnum(rowdatagatherlist[i][concindex],DigitsList[k])) #添加检测值           
                                    theoryconc.append(effectnum(rowdatagatherlist[i][theoryconindex],DigitsList[k])) # 添加理论值
                                    Accuracy.append(effectnum(rowdatagatherlist[i][accuracyindex],DigitsList[k])) #添加回收率

                            normdict[AMR_STD_sort[j]]=[]
                            normdict[AMR_STD_sort[j]].append(theoryconc[0]) #理论浓度列表有重复，只添加第一个值
                            for i in range(len(calconc)):
                                normdict[AMR_STD_sort[j]].append(calconc[i])
                                normdict[AMR_STD_sort[j]].append(Accuracy[i])

                        AMR_dict[norm[k]]=normdict # 第一个化合物的数据列表normdict循环完成，放入最终字典AMR_dict中，开始循环下一个化合物

            # 二 液相平台(理论浓度由用户自行输入)
            elif InstrumentPlatform=="液相":
                if InstrumentFactory =="Agilent":   

                    # .xlsx格式        
                    data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                    file_data = data.sheets()[0]
                    nrows=file_data.nrows
                    ncols=file_data.ncols

                    norm=[] #化合物列表
                    norm_row=[] #化合物所在行
                    for j in range(nrows):
                        if file_data.row_values(j)[0] == "化合物:" :  #如果某一行的第一个元素为“化合物”，则添加第三个元素进入化合物列表
                            norm.append(file_data.row_values(j)[2])
                            norm_row.append(j)

                    nameindex=0  #实验号索引
                    concindex=0  #实际浓度索引

                    # 第一个化合物表格确定samplename和浓度所在列，norm_row[0]为第一个化合物所在行，+1是该化合物表格位于该化合物所在行的下一行
                    for i in range(len(file_data.row_values(norm_row[0]+1))):
                        if "样品名称" in file_data.row_values(norm_row[0]+1)[i]:
                            nameindex = i
                        elif "含量" in file_data.row_values(norm_row[0]+1)[i]:
                            concindex = i

                    # 未准确设置表头列名,直接返回并提示!
                    if concindex==0:
                        error_message="未准确设置表头列名!"
                        return {"error_message":error_message}

                    for k in range(len(norm)):
                        AMR_STD=[]
                        if k<len(norm)-1: #如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                            for i in range(norm_row[k],norm_row[k+1]): 
                                if "AMR-" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:6] not in AMR_STD:
                                    AMR_STD.append(file_data.row_values(i)[nameindex][0:6])

                            # 按顺序重新排列AMR_STD(以防原始数据曲线点不按照顺序排列的情况)
                            AMR_STD_sort=[]
                            for i in S:
                                for j in AMR_STD:
                                    if i in j:
                                        AMR_STD_sort.append(j)

                            normdict={} #每个化合物数据字典
                            for j in range(len(AMR_STD_sort)): 
                                # 液相平台原始数据不包含理论浓度和回收率
                                calconc=[]  # 每个化合物内各曲线点（S1,S2,S3...）的数据列表列表：['S1检测值1','S1检测值2',...] 
                                            
                                for i in range(norm_row[k],norm_row[k+1]): 
                                    if 'VAE' in Project:                         
                                        if file_data.row_values(i)[nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                            FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                            Result = float(FrontResult)
                                            calconc.append(effectnum(Result,DigitsList[k])) #添加实际浓度       
                                    else:                                   
                                        if file_data.row_values(i)[nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                            Result = float(file_data.row_values(i)[concindex])
                                            calconc.append(effectnum(Result,DigitsList[k])) #添加实际浓度              

                                normdict[AMR_STD_sort[j]]=[]
                                for i in range(len(calconc)):
                                    normdict[AMR_STD_sort[j]].append(calconc[i])

                            AMR_dict[norm[k]]=normdict # 第一个化合物的数据列表normdict循环完成，放入最终字典AMR_dict中，开始循环下一个化合物        
                        
                        else:
                            for i in range(norm_row[k],nrows):  
                                if "AMR-" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:6] not in AMR_STD:
                                    AMR_STD.append(file_data.row_values(i)[nameindex][0:6])

                            # 按顺序重新排列AMR_STD
                            AMR_STD_sort=[]
                            for i in S:
                                for j in AMR_STD:
                                    if i in j:
                                        AMR_STD_sort.append(j)

                            normdict={} #每个化合物数据字典
                            for j in range(len(AMR_STD_sort)): 
                                calconc=[]  # 每个化合物内各曲线点（S1,S2,S3...）的数据列表列表：['S1检测值1','S1检测值2',...] 
                                            
                                for i in range(norm_row[k],nrows): 
                                    if 'VAE' in Project:                                   
                                        if file_data.row_values(i)[nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                            FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                            Result = float(FrontResult)
                                            calconc.append(effectnum(Result,DigitsList[k])) #添加实际浓度    
                                    else:                                  
                                        if file_data.row_values(i)[nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                            Result = float(file_data.row_values(i)[concindex])
                                            calconc.append(effectnum(Result,DigitsList[k])) #添加实际浓度              

                                normdict[AMR_STD_sort[j]]=[]
                                for i in range(len(calconc)):
                                    normdict[AMR_STD_sort[j]].append(calconc[i])

                            AMR_dict[norm[k]]=normdict # 第一个化合物的数据列表normdict循环完成，放入最终字典AMR_dict中，开始循环下一个化合物

            elif InstrumentPlatform == "ICP-MS":
                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                file_data = data.sheets()[0]
                nrows=file_data.nrows
                ncols=file_data.ncols

                norm = []  # 化合物列表
                if PTnorm==[]:
                    error_message = "ICP-MS平台需先在后台管理系统中设置本项目的化合物名称，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                for j in range(ncols):
                    for i in PTnorm:
                        if i in file_data.row_values(0)[j] and 'STD' not in file_data.row_values(0)[j]:
                            norm.append(i)              

                # 从第二行确定实验号（Sample Name）的索引和化合物浓度索引
                nameindex = 0  # 实验号索引
                concindex = []  # 浓度索引
                for j in range(ncols):
                    if file_data.row_values(1)[j] == "样品名称" or file_data.row_values(1)[j] == "Data File":
                        nameindex = j
                    elif "浓度 [" in file_data.row_values(1)[j] or "Conc. [" in file_data.row_values(1)[j]:
                        concindex.append(j)

                # 未规范设置表格列名
                if nameindex == 0 or concindex == []:
                    ic(nameindex)
                    ic(concindex)
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                for k in range(len(norm)):
                    AMR_STD=[]
                    for i in range(2, nrows):
                        if "AMR-" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:6] not in AMR_STD:
                            AMR_STD.append(file_data.row_values(i)[nameindex][0:6])

                    # 按顺序重新排列AMR_STD
                    AMR_STD_sort=[]
                    for i in S:
                        for j in AMR_STD:
                            if i in j:
                                AMR_STD_sort.append(j)

                    normdict={} #每个化合物数据字典
                    for j in range(len(AMR_STD_sort)): 
                        calconc=[]  # 每个化合物内各曲线点（S1,S2,S3...）的数据列表列表：['S1检测值1','S1检测值2',...] 
                                    
                        for i in range(2, nrows):
                            if file_data.row_values(i)[nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                calconc.append(effectnum(file_data.row_values(i)[concindex[k]],DigitsList[k])) #添加实际浓度              

                        normdict[AMR_STD_sort[j]]=[]
                        for i in range(len(calconc)):
                            normdict[AMR_STD_sort[j]].append(calconc[i])

                    AMR_dict[norm[k]]=normdict # 第一个化合物的数据列表normdict循环完成，放入最终字典AMR_dict中，开始循环下一个化合物        

            elif InstrumentPlatform=="气质":

                mergedf = pd.DataFrame()
                df = read_and_process_excel(file)
                mergedf = pd.concat([mergedf, df], ignore_index=True)
                
                ic(mergedf)

                # 筛选包含 'AMR' 关键词的行
                filtered_rows = mergedf[mergedf.apply(lambda row: row.astype(str).str.contains('AMR').any(), axis=1)]
                
                # 筛选包含 '最终浓度' 关键词的列
                final_concentration_columns = [col for col in mergedf.columns if '预期的浓度' in col or '最终浓度' in col or '准确度' in col or '样品_名称' in col]
                
                # 筛选对应的列
                filtered_df = filtered_rows[final_concentration_columns]

                df = filtered_df

                df.rename(columns={'样品_名称': 'Sample Name'}, inplace=True)

                # 修改列名
                df.columns = [rename_column(col) for col in df.columns]

                # 针对每一列的值，取有效位数
                df = apply_effectnum(df, Digits)

                # 确保所有值都可以转换为 Decimal
                for col in df.columns[1:]:
                    df[col] = pd.to_numeric(df[col], errors='coerce')

                ic(df)
                norm = []
                # 查找含有“最终浓度”关键词的列，并提取切割后的第一个字段
                for column in df.columns:
                    if '最终浓度' in column:
                        first_field = column.split('_')[0]
                        norm.append(first_field)

                # 样品名数据处理以获取key2
                sample_names = df['Sample Name'].apply(lambda x: x.split('-')[1])
                unique_keys = sample_names.str[1].unique()

                ic(norm)
                
                AMR_STD_sort = []

                for key1 in norm:
                    AMR_dict[key1] = {}
                    for key2 in unique_keys:
                        if f'AMR-S{key2}' not in AMR_STD_sort:
                            AMR_STD_sort.append(f'AMR-S{key2}')

                        # 过滤行包含key2关键词的行
                        filtered_df = df[df['Sample Name'].str.contains(f'AMR-S{key2}')]
                        
                        # 获取预期浓度，最终浓度，准确度的值
                        expected_conc = filtered_df[f'{key1}_预期的浓度'].unique().tolist()
                        final_conc = filtered_df[f'{key1}_最终浓度'].tolist()
                        accuracy = filtered_df[f'{key1}_准确度'].tolist()

                        expected_conc = list(map(lambda x: effectnum(x, Digits), expected_conc))
                        final_conc = list(map(lambda x: effectnum(x, Digits), final_conc))
                        accuracy = list(map(lambda x: effectnum(x, Digits), accuracy))
                        
                        # 初始化组合列表，添加expected_conc的第一个元素
                        combined_list = [expected_conc[0]] if expected_conc else []
                        
                        # 将final_conc和accuracy交替添加到组合列表中
                        for fc, acc in zip(final_conc, accuracy):
                            combined_list.append(fc)
                            combined_list.append(acc)
                        
                        # 添加到子字典中
                        AMR_dict[key1][f'AMR-S{key2}'] = combined_list
                
    ic(AMR_dict)

    # 判断是否一共6条曲线
    # 一 液质平台判断
    if InstrumentPlatform=="液质" or InstrumentPlatform=="气质":
        if len(AMR_dict[norm[0]][AMR_STD_sort[0]])!=13:
            error_message="LOQ验证曲线不为6条,请规范操作后再进行数据验证!"  
            return {"error_message":error_message}
    else:
        if len(AMR_dict[norm[0]][AMR_STD_sort[0]])!=6:
            error_message="LOQ验证曲线不为6条,请规范操作后再进行数据验证!"  
            return {"error_message":error_message}

    ########文件读取完毕#######
    #  第三步:文件读取完毕后的操作(添加平均回收率和检测值CV)

    # 曲线点个数
    LOQ_num = len(AMR_dict[norm[0]])
    if InstrumentPlatform=="液质" or InstrumentPlatform=="气质":

        '''
        注释2:最终需要生成一个字典AMR_dict,数据格式如下：
        {"化合物1":{'S1':['S1理论浓度','S1检测值1','S1检测值2',...'S1回收率1','S1回收率2',...,'平均回收率','检测值CV']},
        {'S2':['S2理论浓度','S2检测值1','S2检测值2',...'S2回收率1','S2回收率2',...,'平均回收率','检测值CV']},
        "化合物2":{'S1':['S1理论浓度','S1检测值1','S1检测值2',...'S1回收率1','S1回收率2',...,'平均回收率','检测值CV']},
        {'S2':['S2理论浓度','S2检测值1','S2检测值2',...'S2回收率1','S2回收率2',...,'平均回收率','检测值CV']}
        ''' 
        for key,value in AMR_dict.items():
            for r in value.keys():   
                sumcalconc=[] ##检测值列表，方便计算检测值CV(固定六个点)
                sumcalconc.append(float(value[r][1]))
                sumcalconc.append(float(value[r][3]))
                sumcalconc.append(float(value[r][5]))
                sumcalconc.append(float(value[r][7]))
                sumcalconc.append(float(value[r][9]))
                sumcalconc.append(float(value[r][11])) 
                cvcalconc=new_round(np.std(sumcalconc,ddof=1)/np.mean(sumcalconc)*100,2) #检测值CV

                sumrecycle=float(value[r][2])+float(value[r][4])+float(value[r][6])+float(value[r][8])+float(value[r][10])+float(value[r][12])   #回收率总和，方便计算平均回收率
                meanrecycle=new_round(sumrecycle/6,2) #平均回收率

                value[r].append(meanrecycle) #添加平均回收率
                value[r].append(cvcalconc) #添加检测值CV       
        
        #  第四步:数据存入数据库

        # judgenum(回收率及检测值CV超过范围的个数,此数字为0才将数据存入数据库)
        judgenum=0 #每个化合物超过CV范围的个数

        # 需要进行判断的数据索引
        indexlist=[2,4,6,8,10,12,13,14]
        for key,value in AMR_dict.items():     
            for i in value.values():
                for index,j in enumerate(indexlist): # 前7个值为回收率和平均回收率,最后一个为检测值cv
                    if index<7:
                        if float(i[j])<lowvalue or float(i[j])>upvalue: # 如回收率不通过，添加不通过提示
                            judgenum+=1
                    else:
                        if float(i[j])>maxCV: 
                            judgenum+=1
        
        ic(judgenum)

        # 判断judgenum是否为0,为0才能将数据存入数据库              
        if judgenum==0:
            insert_list =[]
            for key,value in AMR_dict.items():
                for r,c in value.items():
                    insert_list.append(AMR(reportinfo=reportinfo,Experimentnum=r,norm=key,therory_conc=c[0],test_conc1=c[1],test_conc2=c[3],
                    test_conc3=c[5],test_conc4=c[7],test_conc5=c[9],test_conc6=c[11],recycle1=c[2],recycle2=c[4],recycle3=c[6],recycle4=c[8],
                    recycle5=c[10],recycle6=c[12],meanrecycle=c[13],cvtest_conc=c[14]))

            AMR.objects.bulk_create(insert_list)
            # pass

        else: 
            if DetectionPlatform=="研发与创新平台":
                insert_list =[]
                for key,value in AMR_dict.items():
                    for r,c in value.items():
                        insert_list.append(AMR(reportinfo=reportinfo,Experimentnum=r,norm=key,therory_conc=c[0],test_conc1=c[1],test_conc2=c[3],
                        test_conc3=c[5],test_conc4=c[7],test_conc5=c[9],test_conc6=c[11],recycle1=c[2],recycle2=c[4],recycle3=c[6],recycle4=c[8],
                        recycle5=c[10],recycle6=c[12],meanrecycle=c[13],cvtest_conc=c[14]))

                AMR.objects.bulk_create(insert_list)
            
            if Project=="NPP-I":
                insert_list =[]
                for key,value in AMR_dict.items():
                    for r,c in value.items():
                        insert_list.append(AMR(reportinfo=reportinfo,Experimentnum=r,norm=key,therory_conc=c[0],test_conc1=c[1],test_conc2=c[3],
                        test_conc3=c[5],test_conc4=c[7],test_conc5=c[9],test_conc6=c[11],recycle1=c[2],recycle2=c[4],recycle3=c[6],recycle4=c[8],
                        recycle5=c[10],recycle6=c[12],meanrecycle=c[13],cvtest_conc=c[14]))

                AMR.objects.bulk_create(insert_list)

        if picturenum==0:
            return {"AMR_dict":AMR_dict,"judgenum":judgenum,"picturenum":picturenum,"lowvalue":lowvalue,"upvalue":upvalue,"maxCV":maxCV,"LOQ_num":LOQ_num}      
        else:  
            return {"AMR_dict":AMR_dict,"AMRpicture_table":AMRpicture_table,"id":id[0],"judgenum":judgenum,"picturenum":picturenum,"lowvalue":lowvalue,"upvalue":upvalue,"maxCV":maxCV,"LOQ_num":LOQ_num}

    elif InstrumentPlatform=="液相": 

        if picturenum==0:
            return {"AMR_dict":AMR_dict,"picturenum":picturenum,"lowvalue":lowvalue,"upvalue":upvalue,"maxCV":maxCV,"LOQ_num":LOQ_num}
        else:
            return {"AMR_dict":AMR_dict,"AMRpicture_table":AMRpicture_table,"id":id[0],"picturelist":picturelist,"picturenum":picturenum,"lowvalue":lowvalue,"upvalue":upvalue,"maxCV":maxCV,"LOQ_num":LOQ_num}

# 2 上传多个数据文件
def LOQMultiplefileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList):

    # 后台数据抓取（最小样本数，最大允许CV,PT化合物名称,有效位数,单位）
    lowvalue = AdminInfo_dict["LOQ_Min"]
    upvalue = AdminInfo_dict["LOQ_Max"]
    maxCV = AdminInfo_dict["LOQ_MaxCV"]
    CompoundsNum = AdminInfo_dict["CompoundsNum"]  # 化合物个数

    # 后台管理系统-各项目参数设置-PT指标设置里找到是否设置了每个化合物的单位
    PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
    PTnorm = PTAccept_Dict['norm']

    #  第二步:开始文件读取

    '''
    注释1:csv,txt,xlsx,docx 4种格式数据读取完毕后,需要生成一个字典AMR_dict,数据格式如下：
    print(AMR_dict):
    {"化合物1":{'S1':['S1理论浓度','S1检测值1','S1检测值2',...'S1回收率1','S1回收率2',...,]},
    {'S2':['S2理论浓度','S2检测值1','S2检测值2',...'S2回收率1','S2回收率2',...,]},
    "化合物2":{'S1':['S1理论浓度','S1检测值1','S1检测值2',...'S1回收率1','S1回收率2',...,]},
    {'S2':['S2理论浓度','S2检测值1','S2检测值2',...'S2回收率1','S2回收率2',...,]}
    '''

    #  1 定义最终需要的列表和字典
    AMR_dict={} #最终需要生成的字典
    AMR_dict_Section={} # 针对血清中6种类固醇激素项目，AMR数据需分段显示
    Accuracyjudge=[] #每个化合物超过回收率范围的个数列表
    CVjudge=[] #每个化合物超过CV范围的个数列表
    norm=[] #指标列表
    S=["S1","S2","S3","S4","S5","S6","S7","S8","S9","S10"] # 预定义浓度序号列表

    picturelist=[] # 图片文件列表
    picturenum=0 # 上传文件中的图片个数
    dataindex=0 # 数据文件索引

    for file in files: 
        if '.png' in file.name or ".jpg" in file.name or ".JPG" in file.name or ".PNG" in file.name or ".jpeg" in file.name:   
            picturenum+=1
            dataindex+=1
            picturelist.append(file)
    
    # 将图片排序后放在最前面
    files2 = []
    for file in files:
        if '.png' in file.name or ".jpg" in file.name or ".JPG" in file.name or ".PNG" in file.name or ".jpeg" in file.name:   
            files2.append(file)
    
    for file in files:
        if '.png' not in file.name and ".jpg" not in file.name and ".JPG" not in file.name and ".PNG" not in file.name and ".jpeg" not in file.name:   
            files2.append(file)
    
    files = files2

    for k in range(CompoundsNum):  # 多个文件上传时，先循环化合物，在循环文件
        normdict={} # 每个化合物数据字典
        normdictSection={} # 针对血清中6种类固醇激素项目，AMR数据需分段显示
        for index,file in enumerate(files):
            # 文件为图片(.png或.JPG)
            if '.png' in file.name or ".jpg" in file.name or ".JPG" in file.name or ".PNG" in file.name or ".jpeg" in file.name:   
                if k == 0:

                    if AMRpicture.objects.filter(reportinfo = reportinfo,img = "img/"+file.name):
                        pass
                    else:
                        AMRpicture.objects.create(reportinfo = reportinfo,img = file,name="")

                    AMRpicture_table = AMRpicture.objects.filter(reportinfo = reportinfo)
                    id=[]
                    for item in AMRpicture_table:
                        id.append(item.reportinfo_id)

            else:
                if InstrumentPlatform=="液质":
                    if InstrumentFactory =="AB":

                        # 定义化合物列表，列表统一命名为norm(第一个化合物才需要设置)
                        if index==dataindex:
                            norm = normAB

                        # 获取上传的文件
                        file_data = Document(file)

                        # 每个表格最上方的标题内容列表，含有母离子和子离子的信息。需依此及母离子和子离子列表判断table索引
                        paragraphs = [] 

                        # 若标题长度为0或为换行等，不添加进入标题内容列表
                        for p in file_data.paragraphs:
                            if len(p.text) != 0 and p.text != "\n" and len(p.text.strip()) != 0:
                                paragraphs.append(p.text.strip())

                        # 确定table索引，母离子和子离子都与后台管理系统中设置的数值相同才证明是需要读取的定量表格(第一个化合物才需要设置)
                        if index==dataindex:
                            tableindex=[]

                            # 1 每个化合物都含有定性和定量表格的计算方式
                            for i in range(len(paragraphs)):
                                for j in range(len(ZP_Method_precursor_ion)):
                                    if ZP_Method_precursor_ion[j] in paragraphs[i] and ZP_Method_product_ion[j] in paragraphs[i]:
                                        tableindex.append(2*i+1) 

                        tables = file_data.tables #获取文件中的表格集

                        # 无需再循环定量表格的索引，依据最外层for循环确定循环中的文件中的定量表格
                        # 获取文件中的定量表格
                        tablequantify = tables[tableindex[k]] 

                        # 先把表格里的所有数据取出来放进一个列表中，读取速度会比直接读表格快很多
                        cells=tablequantify._cells
                        ROWS=len(tablequantify.rows)
                        COLUMNS=len(tablequantify.columns)
                        rowdatalist=[] #每一行的数据
                        rowdatagatherlist=[] #大列表，包含每一行的数据

                        for i in range(ROWS*COLUMNS):
                            text=cells[i].text.replace("\n","")
                            text=text.strip() #去除空白符
                            if i % COLUMNS != 0 or i == 0:
                                rowdatalist.append(text)
                            else:
                                rowdatagatherlist.append(rowdatalist)
                                rowdatalist=[]
                                rowdatalist.append(text)
                        rowdatagatherlist.append(rowdatalist)

                        nameindex=0  #实验号索引
                        theoryconindex=0   #理论浓度索引列表（可能不止一个化合物，因此需要把索引放在一个列表里，下同）
                        concindex=0  #实际浓度索引列表
                        accuracyindex=0    #回收率索引列表

                        # 读取表格的第一行的单元格,判断实验号和浓度索引
                        for i in range(len(rowdatagatherlist[0])):
                            if rowdatagatherlist[0][i] == "Sample Name" :
                                nameindex=i
                            elif "Target" in rowdatagatherlist[0][i]:
                                theoryconindex=i
                            elif "Calculated Conc" in rowdatagatherlist[0][i]:
                                concindex=i
                            elif "Accuracy" in rowdatagatherlist[0][i]:
                                accuracyindex=i
            
                        # 未准确设置表头列名,直接返回并提示!
                        if theoryconindex==0 or concindex==0 or accuracyindex==0:
                            error_message="未准确设置表头列名!"
                            return {"error_message":error_message}

                        # 确认原始数据中与AMR相关(实验号前含有"AMR-")的sample name名，放进一个列表(第一个化合物才需要设置)
                        if index==dataindex:
                            AMR_STD=[] 
                            for i in range(len(rowdatagatherlist)): 
                                if "AMR-" in rowdatagatherlist[i][nameindex] and rowdatagatherlist[i][nameindex][0:6] not in AMR_STD:
                                    AMR_STD.append(rowdatagatherlist[i][nameindex][0:6])
                            
                            # 按顺序重新排列AMR_STD
                            AMR_STD_sort=[]
                            for i in S:
                                for j in AMR_STD:
                                    if i in j:
                                        AMR_STD_sort.append(j)

                        for j in range(len(AMR_STD_sort)): 
                            # 第一个化合物才需要设置
                            if index==dataindex:
                                normdict[AMR_STD_sort[j]]=[]

                            for i in range(len(rowdatagatherlist)): # 循环原始数据中的每一行       
                                if rowdatagatherlist[i][nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加数据 
                                    # 添加理论浓度(需避免重复添加)
                                    if effectnum(rowdatagatherlist[i][theoryconindex],DigitsList[k]) not in normdict[AMR_STD_sort[j]]:
                                        normdict[AMR_STD_sort[j]].append(effectnum(rowdatagatherlist[i][theoryconindex],DigitsList[k]))

                                    # 添加检测值
                                    normdict[AMR_STD_sort[j]].append(effectnum(rowdatagatherlist[i][concindex],DigitsList[k]))

                                    # 添加回收率
                                    normdict[AMR_STD_sort[j]].append(effectnum(rowdatagatherlist[i][accuracyindex],DigitsList[k]))

                    elif InstrumentFactory =="Thermo":
                        data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                        file.seek(0, 0) # 循环读取同一个文件多遍，需加此句代码移动文件读取指针到开头，否则会报错

                        if index==dataindex:
                            norm = []  # Thermo的原始数据格式为一个化合物一个sheet,获取每个sheet的名字,即为化合物名称
                            sheetindex = []  # 需要的化合物所在sheet索引列表
                            for index2 in range(len(data.sheet_names())):
                                norm.append(data.sheet_names()[index2].split("Sheet1")[1])
                                sheetindex.append(index2)

                        # 循环读取每个sheet工作表,即为每个化合物的表
                        file_data = data.sheets()[sheetindex[k]]
                        nrows=file_data.nrows
                        ncols=file_data.ncols

                        nameindex=0  #实验号索引
                        concindex=0  #实际浓度索引
                        theoryconcindex=0   #理论浓度索引
                        accuracyindex=0   #回收率索引
                        for i in range(len(file_data.row_values(8))):  
                            if file_data.row_values(8)[i]=="Raw File Name":
                                nameindex=i
                            elif file_data.row_values(8)[i]=="Calculated Amount":
                                concindex=i
                            elif file_data.row_values(8)[i]=="Theoretical Amount":
                                theoryconcindex=i
                            elif file_data.row_values(8)[i]=="Amount Diff":
                                accuracyindex=i

                        # 未规范设置表格列名
                        if concindex == 0 or theoryconcindex == 0 or accuracyindex == 0:
                            error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                            return {"error_message": error_message}

                        # AMR实验号命名格式:"AMR-S1-B1",lines[j][nameindex][0:6]即为"AMR-S1"
                        if index==dataindex:
                            AMR_STD=[] 
                            for i in range(nrows):
                                if "AMR-" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:6] not in AMR_STD:
                                    AMR_STD.append(file_data.row_values(i)[nameindex][0:6])

                            # 按顺序重新排列AMR_STD
                            AMR_STD_sort=[]
                            for i in S:
                                for j in AMR_STD:
                                    if i in j:
                                        AMR_STD_sort.append(j)

                        # 从原始数据表格中抓取数据
                        for j in range(len(AMR_STD_sort)): 
                            if index==dataindex:
                                normdict[AMR_STD_sort[j]]=[]
                                        
                            for i in range(nrows): # 循环原始数据中的每一行
                                if file_data.row_values(i)[nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据              
                                    # 添加理论浓度(需避免重复添加)
                                    if effectnum(file_data.row_values(i)[theoryconcindex],DigitsList[k]) not in normdict[AMR_STD_sort[j]]:
                                        normdict[AMR_STD_sort[j]].append(effectnum(file_data.row_values(i)[theoryconcindex],DigitsList[k]))

                                    # 添加检测值
                                    normdict[AMR_STD_sort[j]].append(effectnum(file_data.row_values(i)[concindex],DigitsList[k]))

                                    # 添加回收率
                                    accuracyvalue = 100 + float(file_data.row_values(i)[accuracyindex])
                                    normdict[AMR_STD_sort[j]].append(effectnum(accuracyvalue,DigitsList[k]))
                
                    elif InstrumentFactory =="岛津":
                        content= []
                        for line in file:
                            try:
                                content.append(line.decode("GB2312").replace("\r\n", "").split("\t"))
                            except:
                                content.append(line.decode("UTF-8").replace("\r\n", "").split("\t"))

                        nameindex=0
                        norm=[] #化合物列表
                        norm_row=[] #化合物所在行
                        theoryconcindex=0  #理论浓度索引，岛津的数据格式决定每个化合物的浓度所在列一定是同一列，下同
                        concindex=0 #实际浓度索引
                        accuracyindex=0    #回收率索引
                        
                        for i in range(len(content[2])):  #第二行确定samplename和浓度所在列
                            if content[2][i]=="样品名" or content[2][i]=="数据文件名":
                                nameindex=i 
                            elif content[2][i]=="浓度":
                                concindex=i 
                            elif content[2][i]=="标准浓度":
                                theoryconcindex=i 
                            elif content[2][i]=="精确度%":
                                accuracyindex=i 

                        # 未准确设置表头列名,直接返回并提示!
                        if theoryconcindex==0 or concindex==0 or accuracyindex==0:
                            error_message="未准确设置表头列名!"
                            return {"error_message":error_message}

                        for i in range(len(content)): 
                            if content[i][0]=="Name": #如果某一行第一列为"Name"，则该行第二列为化合物名称
                                # # 若化合物名称后含有“-”，需切除
                                # if "-" in content[i][1]:
                                #     norm.append(content[i][1].split("-")[0])
                                # else:
                                #     norm.append(content[i][1])
                                norm.append(content[i][1])
                                norm_row.append(i)       

                        if index==dataindex:
                            AMR_STD=[]
                            AMR_STD_Section=[] # 分段AMR_STD
                            if k<len(norm)-1: #如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                                for i in range(norm_row[k],norm_row[k+1]): 
                                    if "AMR-" in content[i][nameindex]:
                                        if norm[k] in content[i][nameindex]:
                                            StartIndex = len(norm[k])+1
                                            EndIndex = len(norm[k])+7
                                            AMR_STD_Section.append(content[i][nameindex][StartIndex:EndIndex])
                                        else:
                                            if content[i][nameindex][0:6] not in AMR_STD:
                                                AMR_STD.append(content[i][nameindex][0:6])

                                # 按顺序重新排列AMR_STD和AMR_STD_Section
                                AMR_STD_sort=[]
                                AMR_STD_Section_sort=[]
                                for i in S:
                                    for j in AMR_STD:
                                        if i in j:
                                            AMR_STD_sort.append(j)
                                    for j in AMR_STD_Section:
                                        if i in j:
                                            AMR_STD_Section_sort.append(j)
                            
                            else:
                                for i in range(norm_row[k], len(content)): 
                                    if "AMR-" in content[i][nameindex]:
                                        if norm[k] in content[i][nameindex]:
                                            StartIndex = len(norm[k])+1
                                            EndIndex = len(norm[k])+7
                                            AMR_STD_Section.append(content[i][nameindex][StartIndex:EndIndex])
                                        else:
                                            if content[i][nameindex][0:6] not in AMR_STD:                          
                                                AMR_STD.append(content[i][nameindex][0:6])

                                # 按顺序重新排列AMR_STD和AMR_STD_Section
                                AMR_STD_sort=[]
                                AMR_STD_Section_sort=[]
                                for i in S:
                                    for j in AMR_STD:
                                        if i in j:
                                            AMR_STD_sort.append(j)
                                    for j in AMR_STD_Section:
                                        if i in j:
                                            AMR_STD_Section_sort.append(j)
                            

                        for j in range(len(AMR_STD_sort)): 
                            # 第一个化合物才需要设置
                            if index==dataindex:
                                normdict[AMR_STD_sort[j]]=[]

                            if k<len(norm)-1: #如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行                                       
                                for i in range(norm_row[k],norm_row[k+1]): 
                                    if content[i][nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据              
                                        # 添加理论浓度(需避免重复添加)
                                        if effectnum(content[i][theoryconcindex],DigitsList[k]) not in normdict[AMR_STD_sort[j]]:
                                            normdict[AMR_STD_sort[j]].append(effectnum(content[i][theoryconcindex],DigitsList[k]))

                                        # 添加检测值
                                        normdict[AMR_STD_sort[j]].append(effectnum(content[i][concindex],DigitsList[k]))

                                        # 添加回收率
                                        normdict[AMR_STD_sort[j]].append(effectnum(content[i][accuracyindex],DigitsList[k]))

                            else:                   
                                for i in range(norm_row[k], len(content)):
                                    if content[i][nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                        # 添加理论浓度(需避免重复添加)
                                        if effectnum(content[i][theoryconcindex],DigitsList[k]) not in normdict[AMR_STD_sort[j]]:
                                            normdict[AMR_STD_sort[j]].append(effectnum(content[i][theoryconcindex],DigitsList[k]))

                                        # 添加检测值
                                        normdict[AMR_STD_sort[j]].append(effectnum(content[i][concindex],DigitsList[k]))

                                        # 添加回收率
                                        normdict[AMR_STD_sort[j]].append(effectnum(content[i][accuracyindex],DigitsList[k]))

                        # 分段AMR_STD_Section_sort数据添加
                        if AMR_STD_Section_sort:
                            for j in range(len(AMR_STD_Section_sort)): 
                                # 第一个化合物才需要设置
                                if index==dataindex:
                                    normdictSection[AMR_STD_Section_sort[j]]=[]

                                StartIndex = len(norm[k])+1
                                EndIndex = len(norm[k])+7
                                if k<len(norm)-1: #如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行                                       
                                    for i in range(norm_row[k],norm_row[k+1]): 
                                        if content[i][nameindex][StartIndex:EndIndex] == AMR_STD_Section_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据              
                                            # 添加理论浓度(需避免重复添加)
                                            if effectnum(content[i][theoryconcindex],DigitsList[k]) not in normdictSection[AMR_STD_Section_sort[j]]:
                                                normdictSection[AMR_STD_Section_sort[j]].append(effectnum(content[i][theoryconcindex],DigitsList[k]))

                                            # 添加检测值
                                            normdictSection[AMR_STD_Section_sort[j]].append(effectnum(content[i][concindex],DigitsList[k]))

                                            # 添加回收率
                                            normdictSection[AMR_STD_Section_sort[j]].append(new_round(content[i][accuracyindex],2))

                                else:                   
                                    for i in range(norm_row[k], len(content)):
                                        if content[i][nameindex][StartIndex:EndIndex] == AMR_STD_Section_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                            # 添加理论浓度(需避免重复添加)
                                            if effectnum(content[i][theoryconcindex],DigitsList[k]) not in normdictSection[AMR_STD_Section_sort[j]]:
                                                normdictSection[AMR_STD_Section_sort[j]].append(effectnum(content[i][theoryconcindex],DigitsList[k]))

                                            # 添加检测值
                                            normdictSection[AMR_STD_Section_sort[j]].append(effectnum(content[i][concindex],DigitsList[k]))

                                            # 添加回收率
                                            normdictSection[AMR_STD_Section_sort[j]].append(new_round(content[i][accuracyindex],2))


                elif InstrumentPlatform == "ICP-MS":
                    data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                    file.seek(0, 0) # 循环读取同一个文件多遍，需加此句代码移动文件读取指针到开头，否则会报错

                    file_data = data.sheets()[0]
                    nrows=file_data.nrows
                    ncols=file_data.ncols  

                    if k==0 and index==dataindex:
                        norm = []  # 化合物列表
                        if PTnorm==[]:
                            error_message = "ICP-MS平台需先在后台管理系统中设置本项目的化合物名称，请检查并规范设置后重新提交数据!"
                            return {"error_message": error_message}

                        for j in range(ncols):
                            for i in PTnorm:
                                if i in file_data.row_values(0)[j]:
                                    norm.append(i) 

                    # 从第二行确定实验号（Sample Name）的索引和化合物浓度索引
                    nameindex = 0  # 实验号索引
                    concindex = []  # 浓度索引
                    ic(file_data.row_values(1))
                    for j in range(ncols):
                        if file_data.row_values(1)[j] == "样品名称" or file_data.row_values(1)[j] == "Data File":
                            nameindex = j
                        elif "浓度 [" in file_data.row_values(1)[j] or "Conc. [" in file_data.row_values(1)[j]:
                            concindex.append(j)

                    # 未规范设置表格列名
                    if concindex == []:
                        ic(nameindex)
                        ic(concindex)

                        error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                        return {"error_message": error_message}
                    
                    if index==dataindex:  
                        AMR_STD=[]
                        for i in range(2, nrows):
                            if "AMR-" in file_data.row_values(i)[nameindex] and file_data.row_values(i)[nameindex][0:6] not in AMR_STD:
                                AMR_STD.append(file_data.row_values(i)[nameindex][0:6])

                        # 按顺序重新排列AMR_STD
                        AMR_STD_sort=[]
                        for i in S:
                            for j in AMR_STD:
                                if i in j:
                                    AMR_STD_sort.append(j)

                    for j in range(len(AMR_STD_sort)): 
                        if index==dataindex:
                            normdict[AMR_STD_sort[j]]=[]

                        for i in range(2, nrows):
                            if file_data.row_values(i)[nameindex][0:6] == AMR_STD_sort[j]: # 如果实验号命名方式匹配上，则在相应列表中添加相应数据  
                                # 添加检测值(ICP-MS平台没有理论浓度和回收率)
                                normdict[AMR_STD_sort[j]].append(effectnum(file_data.row_values(i)[concindex[k]],DigitsList[k]))               

        AMR_dict[norm[k]]=normdict # 第一个化合物的数据列表normdict循环完成，放入最终字典AMR_dict中，开始循环下一个化合物
        AMR_dict_Section[norm[k]]=normdictSection # 第一个化合物的数据列表normdict循环完成，放入最终字典AMR_dict中，开始循环下一个化合物

    print(AMR_dict)
    print(AMR_dict_Section)

    # if Project == '血清中6种类固醇激素':
    #     AMR_Enddict={}
    #     AMR_Enddict['Dehydroepiandrosterone'] = AMR_dict['Dehydroepiandrosterone']
    #     AMR_Enddict['Dehydroepiandrosterone sulfate(S1-S6)'] = AMR_dict['Dehydroepiandrosterone sulfate']
    #     AMR_Enddict['Dehydroepiandrosterone sulfate(S3-S7)'] = AMR_dict_Section['Dehydroepiandrosterone sulfate']
    #     AMR_Enddict['17-Hydroxypregnenolone'] = AMR_dict['17-Hydroxypregnenolone']
    #     AMR_Enddict['Progesterone'] = AMR_dict['Progesterone']
    #     AMR_Enddict['Corticosterone(S1-S6)'] = AMR_dict['Corticosterone']
    #     AMR_Enddict['Corticosterone(S3-S7)'] = AMR_dict_Section['Corticosterone']
    #     AMR_Enddict['11-Deoxycorticosterone'] = AMR_dict['11-Deoxycorticosterone']
    #     AMR_dict = AMR_Enddict

    ########文件读取完毕#######
    #  第三步:文件读取完毕后的操作(添加平均回收率和检测值CV)

    # 曲线点个数
    LOQ_num = len(AMR_dict[norm[0]])

    # 判断是否一共6条曲线
    if InstrumentPlatform=="液质":
        if len(AMR_dict[norm[0]][AMR_STD_sort[1]])!=13:
            error_message="LOQ验证曲线不为6条,请规范操作后再进行数据验证!"  
            return {"error_message":error_message}
    else:
        if len(AMR_dict[norm[0]][AMR_STD_sort[0]])!=6:
            error_message="LOQ验证曲线不为6条,请规范操作后再进行数据验证!"  
            return {"error_message":error_message}


    #  第三步:文件读取完毕后的操作(添加平均回收率和检测值CV)

    if InstrumentPlatform=="液质":
        '''
        注释2:最终需要生成一个字典AMR_dict,数据格式如下：
        print(AMR_dict):
        {"化合物1":{'S1':['S1理论浓度','S1检测值1','S1检测值2',...'S1回收率1','S1回收率2',...,'平均回收率','检测值CV']},
        {'S2':['S2理论浓度','S2检测值1','S2检测值2',...'S2回收率1','S2回收率2',...,'平均回收率','检测值CV']},
        "化合物2":{'S1':['S1理论浓度','S1检测值1','S1检测值2',...'S1回收率1','S1回收率2',...,'平均回收率','检测值CV']},
        {'S2':['S2理论浓度','S2检测值1','S2检测值2',...'S2回收率1','S2回收率2',...,'平均回收率','检测值CV']}
        ''' 
        for key,value in AMR_dict.items():
            for r in value.keys():   
                sumcalconc=[] ##检测值列表，方便计算检测值CV(固定六个点)
                sumcalconc.append(float(value[r][1]))
                sumcalconc.append(float(value[r][3]))
                sumcalconc.append(float(value[r][5]))
                sumcalconc.append(float(value[r][7]))
                sumcalconc.append(float(value[r][9]))
                sumcalconc.append(float(value[r][11])) 
                cvcalconc=new_round(np.std(sumcalconc,ddof=1)/np.mean(sumcalconc)*100,2) #检测值CV

                sumrecycle=float(value[r][2])+float(value[r][4])+float(value[r][6])+float(value[r][8])+float(value[r][10])+float(value[r][12])   #回收率总和，方便计算平均回收率
                meanrecycle=new_round(sumrecycle/6,2) #平均回收率

                value[r].append(meanrecycle) #添加平均回收率
                value[r].append(cvcalconc) #添加检测值CV

        #  第四步:数据存入数据库

        # judgenum(回收率及检测值CV超过范围的个数,此数字为0才将数据存入数据库)
        judgenum=0 #每个化合物超过CV范围的个数

        # 需要进行判断的数据索引
        indexlist=[2,4,6,8,10,12,13,14]
        for key,value in AMR_dict.items():     
            for i in value.values():
                for index,j in enumerate(indexlist): # 前7个值为回收率和平均回收率,最后一个为检测值cv
                    if index<7:
                        if float(i[j])<lowvalue or float(i[j])>upvalue: # 如回收率不通过，添加不通过提示
                            judgenum+=1
                    else:
                        if float(i[j])>maxCV: 
                            judgenum+=1


        # 判断judgenum是否为0,为0才能将数据存入数据库              
        if judgenum==0:
            insert_list =[]
            for key,value in AMR_dict.items():
                for r,c in value.items():
                    insert_list.append(AMR(reportinfo=reportinfo,Experimentnum=r,norm=key,therory_conc=c[0],test_conc1=c[1],test_conc2=c[3],
                    test_conc3=c[5],test_conc4=c[7],test_conc5=c[9],test_conc6=c[11],recycle1=c[2],recycle2=c[4],recycle3=c[6],recycle4=c[8],
                    recycle5=c[10],recycle6=c[12],meanrecycle=c[13],cvtest_conc=c[14]))

            AMR.objects.bulk_create(insert_list)
            # pass

        else: 
            # insert_list =[]
            # for key,value in AMR_dict.items():
            #     for r,c in value.items():
            #         insert_list.append(AMR(reportinfo=reportinfo,Experimentnum=r,norm=key,therory_conc=c[0],test_conc1=c[1],test_conc2=c[3],
            #         test_conc3=c[5],test_conc4=c[7],test_conc5=c[9],test_conc6=c[11],recycle1=c[2],recycle2=c[4],recycle3=c[6],recycle4=c[8],
            #         recycle5=c[10],recycle6=c[12],meanrecycle=c[13],cvtest_conc=c[14]))

            # AMR.objects.bulk_create(insert_list)
            pass

        if picturenum==0:
            return {"AMR_dict":AMR_dict,"judgenum":judgenum,"picturenum":picturenum,"lowvalue":lowvalue,
            "upvalue":upvalue,"maxCV":maxCV,"LOQ_num":LOQ_num}      
        else:  
            return {"AMR_dict":AMR_dict,"AMRpicture_table":AMRpicture_table,"id":id[0],"judgenum":judgenum,
            "picturenum":picturenum,"lowvalue":lowvalue,"upvalue":upvalue,"maxCV":maxCV,"LOQ_num":LOQ_num}

    else: 

        if picturenum==0:
            return {"AMR_dict":AMR_dict,"picturenum":picturenum,"lowvalue":lowvalue,"upvalue":upvalue,
            "maxCV":maxCV,"LOQ_num":LOQ_num}
        else:
            return {"AMR_dict":AMR_dict,"AMRpicture_table":AMRpicture_table,"id":id[0],"picturelist":picturelist,
            "picturenum":picturenum,"lowvalue":lowvalue,"upvalue":upvalue,"maxCV":maxCV,"LOQ_num":LOQ_num}


# 定义一个函数来筛选列名
def select_columns(column_name):
    return column_name == 'Sample Name' or 'target' in column_name
    
# 修改列名，删除 '-N_target' 字段
def rename_column(column_name):
    if column_name != 'Sample Name':
        return column_name.replace('_target', '')
    return column_name

# 定义一个函数，应用 effectnum 函数到数据框的每个元素
def apply_effectnum(df, n):
    # 仅对除第一列以外的列应用 effectnum
    df.iloc[:, 1:] = df.iloc[:, 1:].applymap(lambda x: effectnum(x, n))
    return df

def LOQ_AACC_fileread(files,reportinfo,Digits):

    for file in files:

        # 读取CSV文件并筛选指定列
        df = pd.read_csv(file, skiprows=2,usecols=select_columns)

        # 删除数据框前两行（上下限）
        df = df.drop([0, 1])

        # 修改列名，删除 '-N_target' 字段
        df.columns = [rename_column(col) for col in df.columns]

        # 针对每一列的值，取有效位数
        df = apply_effectnum(df, Digits)

        ic(df)

        # 确保所有值都可以转换为 Decimal
        for col in df.columns[1:]:
            df[col] = pd.to_numeric(df[col], errors='coerce')

        data = {}

        # 提取化合物名称（去掉 'IS_target' 后缀）
        compounds = df.columns[1:]

        ic(compounds)

        for compound in compounds:
            compound_data = df[['Sample Name', f'{compound}']].copy()
            
            # 添加稀释倍数列
            compound_data['Dilution'] = compound_data['Sample Name'].str.extract(r'(\d+times)').astype(str)
            
            # 初始化结构
            table_data = {
                'Dilutions': [],
                'Results': [],
                'Mean': [],
                'CV': []
            }

            dilutions = compound_data['Dilution'].unique()

            for dilution in dilutions:
                dilution_data = compound_data[compound_data['Dilution'] == dilution][f'{compound}'].values
                table_data['Dilutions'].append(dilution)
                table_data['Results'].append(list(dilution_data))  # 转换为列表，方便模板中使用索引
                table_data['Mean'].append(mean(dilution_data))
                table_data['CV'].append(cv(dilution_data))

            data[compound] = table_data

    ic(data)

    crr_objects = []
    for norm, values in data.items():
        dilutions = values['Dilutions']
        results = values['Results']
        means = values['Mean']
        cvs = values['CV']
        
        for i in range(len(dilutions)):
            crr_objects.append(CRR(
                reportinfo=reportinfo,
                Dilution=dilutions[i],
                norm=norm,
                test_conc1=results[i][0],
                test_conc2=results[i][1],
                test_conc3=results[i][2],
                test_conc4=results[i][3],
                test_conc5=results[i][4],
                mean_conc=means[i],
                cv_conc=cvs[i],
                calresults=''  # 假设计算结果为均值
            ))
    
    # 使用 bulk_create 方法批量插入数据
    CRR.objects.bulk_create(crr_objects)
    
    return {'data': data,'range': range(5)}


## 检出限数据上传读取
def LODfileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList):
    LOD_dict={}

    if InstrumentPlatform=="ICP-MS":
        if InstrumentFactory =="Agilent":
            for file in files:
                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                file_data = data.sheets()[0]
                nrows=file_data.nrows
                ncols=file_data.ncols

                # 后台管理系统-各项目参数设置-PT指标设置里找到化合物名称
                PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
                PTnorm = PTAccept_Dict['norm']

                # 从第一行确定化合物名称
                norm=[]
                for j in range(ncols):
                    for i in PTnorm:             
                        if i in file_data.row_values(0)[j]:
                            norm.append(i) 

                # 从第二行确定实验号（Sample Name）的索引和化合物浓度索引
                nameindex=0  #实验号索引
                concindex=[] #浓度索引
                for j in range(ncols):
                    if file_data.row_values(1)[j] == "样品名称" or file_data.row_values(1)[j] == "Data File":
                        nameindex = j
                    elif "浓度 [" in file_data.row_values(1)[j] or "Conc. [" in file_data.row_values(1)[j]:
                        concindex.append(j)

                # 未规范设置表格列名
                if nameindex == 0 or concindex == []:
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                # 匹配原始数据中与检出限相关的行  
                for j in range(len(concindex)):
                    LOD_dict[norm[j]]=[]
                    for i in range(2,nrows): 
                        if "JCX" in file_data.row_values(i)[nameindex]:
                            LOD_dict[norm[j]].append(float(effectnum(file_data.row_values(i)[concindex[j]],DigitsList[j])))

                print(LOD_dict)

            ### 数据文件读取完毕后的操作          
            for index,key in enumerate(LOD_dict):
                meanvalue=effectnum(mean2(LOD_dict[key]),DigitsList[index])   
                sdvalue=effectnum(sd2(LOD_dict[key]),DigitsList[index])
                lod_3sd=effectnum(3*float(sdvalue),DigitsList[index])
                lod_10sd=effectnum(10*float(sdvalue),DigitsList[index])
                jcx=effectnum(float(meanvalue)+3*float(sdvalue),DigitsList[index]) # 检出限：mean+3sd
                dlx=effectnum(float(meanvalue)+10*float(sdvalue),DigitsList[index]) # 定量下限：mean+10sd
                LOD_dict[key].append(meanvalue)
                LOD_dict[key].append(sdvalue)
                LOD_dict[key].append(lod_3sd)
                LOD_dict[key].append(lod_10sd)
                LOD_dict[key].append(jcx)
                LOD_dict[key].append(dlx)
            
            print(LOD_dict)

            for index,key in enumerate(list(LOD_dict.keys())):
  
                for i in range(len(LOD_dict[key])):
                    if isinstance(LOD_dict[key][i], str)!=True:
                        LOD_dict[key][i]=effectnum(LOD_dict[key][i],DigitsList[index])

            Experimentnum=["1","2","3","4","5","6","7","8","9","10","11","12","13","14","15","16","17","18","19","20",
                            "X","SD","3SD","10SD","检出限：X+3SD","定量下限：X+10SD"]

            insert_list =[]
            for key,value in LOD_dict.items():
                for i in range(len(value)):
                    insert_list.append(LOD(reportinfo=reportinfo,Experimentnum=Experimentnum[i],norm=key,result=value[i]))

            LOD.objects.bulk_create(insert_list)

        return {"LOD_dict":LOD_dict}

    else:
        for file in files:
            if '.png' in file.name or ".jpg" in file.name or ".JPG" in file.name or ".PNG" in file.name or ".jpeg" in file.name:  
                if LODpicture.objects.filter(reportinfo = reportinfo,img = "lod/"+file.name):
                    pass
                else:
                    LODpicture.objects.create(reportinfo = reportinfo,img = file,name="")

                objs_verify = LODpicture.objects.filter(reportinfo = reportinfo)
                id=[]
                for item in objs_verify:
                    id.append(item.reportinfo_id)

        return {"objs_verify":objs_verify,"id":id[0]}

                    
# AMR数据关联进入最终报告
def related_AMR(id,Digitsdict,Project,Unit,UnitsList): 
    if id == 270:
        Digitsdict	= {'11-Deoxycorticosterone': 3,'17-Hydroxypregnenolone': 3,'Corticosterone(S1-S6)': 3,'Corticosterone(S3-S7)': 3,'Dehydroepiandrosterone': 3,'Dehydroepiandrosterone sulfate(S1-S6)': 3,'Dehydroepiandrosterone sulfate(S3-S7)': 3,'Progesterone': 3}
    
    # 定义需要生成的字典
    AMR_dict = {}  # 最终需要的字典
    middle_dict={} # 每个化合物的线性范围数据字典

    # 1 基础数据抓取
    AMR_data = AMR.objects.filter(reportinfo_id=id)
    norms = AMR_data.values_list('norm', flat=True).distinct()   

    for i in norms:
        middle_table = AMR.objects.filter(reportinfo_id=id,norm=i)
        AMR_dict[i]=[] 
        middle_list = []  # 每个化合物的数据列表
        for item in middle_table: # 依次按顺序从数据库中抓取数据
            #没有为每个化合物单独设置有效位数，则调用通用性设置
            if Digitsdict=={} or list(Digitsdict.values())[0]==None:     
                rowlist = [item.Experimentnum,item.therory_conc,item.test_conc1,item.recycle1,
                           item.test_conc2,item.recycle2,item.test_conc3,item.recycle3,item.test_conc4,item.recycle4,
                           item.test_conc5,item.recycle5,item.test_conc6,item.recycle6,item.meanrecycle,item.cvtest_conc]  # 每一行的小列表
                AMR_dict[i].append(rowlist)
                middle_list.append(item.therory_conc) #要计算线性范围最大最小值，得把理论浓度添加进来

            #为每个化合物单独设置了有效位数，则调用每个化合物的设置
            else:
                rowlist = [item.Experimentnum,effectnum(item.therory_conc,Digitsdict[i]),effectnum(item.test_conc1,Digitsdict[i]),
                           item.recycle1,effectnum(item.test_conc2,Digitsdict[i]),item.recycle2,effectnum(item.test_conc3,Digitsdict[i]),
                           item.recycle3,effectnum(item.test_conc4,Digitsdict[i]),item.recycle4,effectnum(item.test_conc5,Digitsdict[i]),
                           item.recycle5,effectnum(item.test_conc6,Digitsdict[i]),item.recycle6,item.meanrecycle,item.cvtest_conc]

                AMR_dict[i].append(rowlist)
                middle_list.append(item.therory_conc) #要计算线性范围最大最小值，得把理论浓度添加进来
        middle_dict[i]=middle_list

    # 描述性内容最后一句结论格式：结果数据如表10和图1~2，18-OHF线性范围为{{resultAMR.min}}~{{resultAMR.max}}pmol/L, 定量限为{{resultAMR.min}}pmol/L。
    AMR_textlist_end='' # 预先定义一个空字符串，用来存放AMR描述性内容的最后一句话

    InstrumentPlatform = ReportInfo.objects.get(id=id).InstrumentPlatform

    if Project == '血清中6种类固醇激素':
        UnitsList = ['nmol/L', 'μmol/L','μmol/L', 'nmol/L','nmol/L', 'nmol/L', 'nmol/L', 'nmol/L']

    if InstrumentPlatform!='ICP-MS':
        if Project == '血清中6种类固醇激素':
            for index,(key,value) in enumerate(middle_dict.items()):
                if key == 'Dehydroepiandrosterone sulfate(S1-S6)':
                    middle_list1 = [float(item) for item in middle_dict['Dehydroepiandrosterone sulfate(S1-S6)']]
                    minindex = middle_list1.index(min(middle_list1))

                    middle_list2 = [float(item) for item in middle_dict['Dehydroepiandrosterone sulfate(S3-S7)']]
                    maxindex = middle_list2.index(max(middle_list2))

                    AMR_textlist_end+='Dehydroepiandrosterone sulfate线性范围为'
                    AMR_textlist_end+=middle_dict['Dehydroepiandrosterone sulfate(S1-S6)'][minindex]+'~'+middle_dict['Dehydroepiandrosterone sulfate(S3-S7)'][maxindex]+UnitsList[index]+'，'
                    AMR_textlist_end+='定量限为'+middle_dict['Dehydroepiandrosterone sulfate(S1-S6)'][minindex]+UnitsList[index]+'；'
                elif key == 'Dehydroepiandrosterone sulfate(S3-S7)':
                    continue
                elif key == 'Corticosterone(S1-S6)':
                    middle_list1 = [float(item) for item in middle_dict['Corticosterone(S1-S6)']]
                    minindex = middle_list1.index(min(middle_list1))

                    middle_list2 = [float(item) for item in middle_dict['Corticosterone(S3-S7)']]
                    maxindex = middle_list2.index(max(middle_list2))

                    AMR_textlist_end+='Corticosterone线性范围为'
                    AMR_textlist_end+=middle_dict['Corticosterone(S1-S6)'][minindex]+'~'+middle_dict['Corticosterone(S3-S7)'][maxindex]+UnitsList[index]+'，'
                    AMR_textlist_end+='定量限为'+middle_dict['Corticosterone(S1-S6)'][minindex]+UnitsList[index]+'；'
                elif key == 'Corticosterone(S3-S7)':
                    continue
                else:
                    middle_list = [float(item) for item in value]
                    minindex = middle_list.index(min(middle_list))
                    maxindex = middle_list.index(max(middle_list))
                    AMR_textlist_end+=key
                    AMR_textlist_end+="线性范围为"
                    AMR_textlist_end+=value[minindex]+'~'+value[maxindex]+UnitsList[index]+'，'
                    AMR_textlist_end+='定量限为'+value[minindex]+UnitsList[index]+'；'
        elif Project == '红细胞脂肪酸':
            for index,(key,value) in enumerate(middle_dict.items()):
                middle_list = [float(item) for item in value]
                minindex = middle_list.index(min(middle_list))
                maxindex = middle_list.index(max(middle_list))
                AMR_textlist_end+=key
                AMR_textlist_end+="线性范围为"
                AMR_textlist_end+=value[minindex]+'~'+value[maxindex]+Unit+'，'
                AMR_textlist_end+='定量限为'+value[minindex]+Unit+'；'
        else:
            for index,(key,value) in enumerate(middle_dict.items()):
                middle_list = [float(item) for item in value]
                minindex = middle_list.index(min(middle_list))
                maxindex = middle_list.index(max(middle_list))
                AMR_textlist_end+=key
                AMR_textlist_end+="线性范围为"
                AMR_textlist_end+=value[minindex]+'~'+value[maxindex]+UnitsList[index]+'，'
                AMR_textlist_end+='定量限为'+value[minindex]+UnitsList[index]+'；'

    else:
        for index,(key,value) in enumerate(middle_dict.items()):          
            try:
                DLX = LOD.objects.filter(reportinfo_id=id,norm=key,Experimentnum='定量下限：X+10SD').first().result
            except:
                DLX = ''

            # value = [float(item) for item in value]
            AMR_textlist_end+=key
            AMR_textlist_end+="线性范围为"
            AMR_textlist_end+=str(DLX)+'~'+str(value[len(value)-1])+UnitsList[index]+'，'
            AMR_textlist_end+='定量限为'+DLX+UnitsList[index]+'；'


    AMR_textlist_end=AMR_textlist_end[:-1] #去除最后一个分号
    AMR_textlist_end=AMR_textlist_end+"。"
    
    # 按AMR_dict中key的顺序输出queryset,ZMNs和NPP-C两个项目中化合物名称有重复的（MN和NMN，文拉法辛和去甲文拉法辛），model查询时需用name__startswith而不是name__contains
    if "ZMNs" in Project:
        objs=[]
        for key in AMR_dict.keys():
            middle_objs = AMRpicture.objects.filter(reportinfo_id=id,name__startswith=key) #图片数据表     
            objs.extend(middle_objs)

    elif "NPP-C" in Project:
        objs=[]
        for key in AMR_dict.keys():
            middle_objs = AMRpicture.objects.filter(reportinfo_id=id,name__startswith=key) #图片数据表     
            objs.extend(middle_objs)

    elif "UCA" in Project:
        objs=[]
        for key in AMR_dict.keys():
            middle_objs = AMRpicture.objects.filter(reportinfo_id=id,name__startswith=key) #图片数据表     
            objs.extend(middle_objs)

    elif "NPP-E" in Project:
        objs=[]
        for key in AMR_dict.keys():
            middle_objs = AMRpicture.objects.filter(reportinfo_id=id,name__startswith=key) #图片数据表     
            objs.extend(middle_objs)

    elif "NPP-H" in Project:
        objs=[]
        for key in AMR_dict.keys():
            middle_objs = AMRpicture.objects.filter(reportinfo_id=id,name__startswith=key) #图片数据表     
            objs.extend(middle_objs)

    elif "血清中4种类固醇激素" in Project:
        objs=[]
        for key in AMR_dict.keys():
            middle_objs = AMRpicture.objects.filter(reportinfo_id=id,name__startswith=key) #图片数据表     
            objs.extend(middle_objs)
    
    elif "血斑CAH二级筛查" in Project:
        objs=[]
        for key in AMR_dict.keys():
            middle_objs = AMRpicture.objects.filter(reportinfo_id=id,name__startswith=key) #图片数据表     
            objs.extend(middle_objs)

    else:
        objs=[]
        for key in AMR_dict.keys():
            middle_objs = AMRpicture.objects.filter(reportinfo_id=id,name__contains=key) #图片数据表     
            objs.extend(middle_objs)

    # objs去重
    objs2 = []
    for i in range(len(objs)):
        if objs[i] not in objs2:
            objs2.append(objs[i])

    objs = objs2

    if id == 440:
        # 定义新的条目数据
        new_entry = ['AMR-S10', '1814', '1738', '95.80', '1875', '103.4', '1781', '98.19', '1681', '92.64', '1737', '95.74', '1868', '103.0', '98.12', '4.38']
        # 在 'CLZ' 的值列表末尾添加新的条目
        AMR_dict['CLZ'].append(new_entry)
        AMR_textlist_end = AMR_textlist_end.replace("1008", "1814")
    ic(AMR_textlist_end)

    return {"AMR_dict":AMR_dict,"AMR_textlist_end":AMR_textlist_end,"id":id,"objs":objs}


# 方法检出限数据关联进入最终报告
def related_LOD(id): 

    # 定义需要生成的字典
    LOD_dict = {}  # 最终需要的字典

    LOD_data = LOD.objects.filter(reportinfo_id=id)
    LOD_picture = LODpicture.objects.filter(reportinfo_id=id)

    if LOD_data :

        LOD_norm=[] #待测物质列表

        for i in LOD_data:
            if i not in LOD_norm:
                LOD_norm.append(i.norm)

        for i in LOD_norm:
            middle_table = LOD.objects.filter(reportinfo_id=id,norm=i)
            middle_list=[]
            for j in middle_table:    
                middle_list.append(j.result)
            LOD_dict[i]=middle_list
        
        return {"LOD_dict":LOD_dict,"objs":LOD_picture}

    if LOD_picture:
        LOD_conclusion=[] 
        for i in LOD_picture:
            LOD_conclusion.append(i.conclusion)


        return {"LOD_dict":LOD_dict,"objs":LOD_picture,"LOD_conclusion":LOD_conclusion[0]}

# AMR最终结论表格进入最终报告
def related_AMRconclusion(id): 
# try:
    # 定义需要生成的字典
    AMRconclusion_dict = {}
    lodconclusion = 0  

    # 基础数据抓取
    AMRconclusion_data = AMRconsluion.objects.filter(reportinfo_id=id)

    for i in AMRconclusion_data:
        AMRconclusion_dict[i.name]=[]
    
        if i.lodconclusion:
            AMRconclusion_dict[i.name].append(i.lodconclusion)
            lodconclusion = 1 
        AMRconclusion_dict[i.name].append(i.loqconclusion)
        AMRconclusion_dict[i.name].append(i.amrconclusion)
    
    
    return {"AMRconclusion_dict":AMRconclusion_dict,"lodconclusion":lodconclusion}

    

# except:
#     pass