from ast import Pass
import xlrd
from report.models import *
from docx import Document
from report.effectnum import *
import re
from django.http import HttpResponse
import pandas as pd
from icecream import ic
from report.data_parser import *
import openpyxl

def PTfileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList,UnitList):

    # 后台数据抓取（待测物质,可接受标准，单位,...）
    PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
    PTnorm = PTAccept_Dict['norm']
    PTloq = PTAccept_Dict['LOQ']
    PTrange1 = PTAccept_Dict['Range1']
    PTstandard1 = PTAccept_Dict['Standard1']
    PTrange2 = PTAccept_Dict['Range2']
    PTstandard2 = PTAccept_Dict['Standard2']
    CompoundsNum = AdminInfo_dict['CompoundsNum']

    # 如果没在后台管理系统中设置化合物名称直接返回并提示
    if InstrumentPlatform != "UV":
        if all(i is None for i in PTnorm):
            error_message = "尚未在后台管理系统中设置PT的化合物名称,请设置后重新提交数据!"
            return {"error_message": error_message}

    # 初始化FinalDF(DHPR活性项目)
    FinalDF = pd.DataFrame()

    #  第二步:开始文件读取
    '''
    注释:csv,txt,xlsx,docx 4种格式数据读取完毕后,需要生成一个字典PT_dict,数据格式如下：
    print(PT_dict):
    {'MN': [['PT1', 0.49, '±0.075nmol/L'], ['PT10', 3.32, '±15.0%'], ['PT19', 3.31, '±15.0%'], ['PT28', 3.29, '±15.0%']],
    'NMN': [['PT4', 5.96, '±20.0%'], ['PT13', 4.37, '±20.0%'], ['PT22', 4.38, '±20.0%'], ['PT31', 4.25, '±20.0%']], 
    '3-MT': [['PT7', 8.78, '±30.0%'], ['PT16', 1.38, '±30.0%'], ['PT25', 1.38, '±30.0%'], ['PT34', 1.37, '±30.0%']]}
    '''

    # 头部定义相关需要提取生成的结果
    PT_dict = {}
    PT_DBSdict={}
    for i in range(len(PTnorm)):
        PT_dict[PTnorm[i]] = []
    
    # 各仪器平台及各仪器厂家数据读取
    for file in files:
        if InstrumentPlatform == "液质":
            
            if InstrumentFactory == "Agilent":
                # 1 读取csv文件
                file.seek(0)  # https://www.jianshu.com/p/0d15ed85df2b
                file_data = file.read().decode('utf-8')
                lines = file_data.split('\r\n')
                for i in range(len(lines)):
                    if len(lines[i]) != 0:
                        # 以逗号分隔字符串,但忽略双引号内的逗号
                        lines[i] = re.split(r',\s*(?![^"]*\"\,)', lines[i])
                        # lines[i]=lines[i].split(',') # 按逗号分隔后把每一行都变成一个列表
                    else:
                        lines[i] = re.split(r',\s*(?![^"]*\"\,)', lines[i])
                        del lines[i]  # 最后一行如为空行，则删除该元素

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
                    nameindex = 0  # 实验号索引
                    concindex = []  # 浓度索引列表（可能不止一个化合物，因此需要把索引放在一个列表里）
                    for j in range(len(lines[1])):  # 从第二行开始
                        if lines[1][j] == "Name":
                            nameindex = j
                        elif lines[1][j] == "Final Conc.":
                            concindex.append(j)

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
                        concindex=[concindex[i] for i in range(len(concindex)) if(i not in dxindex)]
                    else:
                        pass
                
                else:
                    # 从第一行确定化合物名称(含有"-Q Results"),并添加进入化合物列表
                    norm = []  # 化合物列表
                    for j in range(len(lines[0])):  # 从第一行开始
                        if "-Q Results" in lines[0][j]:
                            norm.append(lines[0][j].split("-Q")[0])

                    # 从第二行确定实验号（Sample Name）,浓度（Exp. Conc.）的索引
                    nameindex = 0  # 实验号索引
                    concindex = []  # 浓度索引列表（可能不止一个化合物，因此需要把索引放在一个列表里）
                    for j in range(len(lines[1])):  # 从第二行开始
                        if lines[1][j] == "Name":
                            nameindex = j
                        elif lines[1][j] == "Calc. Conc.":
                            concindex.append(j)

                # 未规范设置表格列名
                if concindex == []:
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                # 判断是否在后台管理系统中设置了可接受标准

                # 第一种情况，未设置，前端调用可接受区间模板
                if all(i is None for i in PTrange1) or PTrange1.count('') == CompoundsNum:
                    templates = 1
                    for j in range(len(concindex)):
                        for i in range(len(lines)):  # 循环原始数据中的每一行
                            if "PT" in lines[i][nameindex]:

                                # 第一种情况：未稀释，结果不需要除以稀释倍数
                                if "times" not in lines[i][nameindex]:
                                    PT_dict[PTnorm[j]].append([lines[i][nameindex], effectnum(lines[i][concindex[j]], DigitsList[j])])
                                

                                # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                else:
                                    dilute = int(lines[i][nameindex][3:4])
                                    actualconc = float(lines[i][concindex[j]])*dilute
                                    PT_dict[PTnorm[j]].append([lines[i][nameindex], effectnum(actualconc, DigitsList[j])])
            
                # 第二种情况，已设置，前端调用可接受标准模板
                else:
                    templates = 2
                    # 匹配原始数据中与PT相关(实验号前含有"PT")的行
                    for j in range(len(concindex)):
                        for i in range(len(lines)):  # 循环原始数据中的每一行
                            if "PT" in lines[i][nameindex]:

                                # 第一种情况：未稀释，结果不需要除以稀释倍数
                                if "times" not in lines[i][nameindex]:
                                    # 小于range1,添加第一个可接受标准
                                    if float(lines[i][concindex[j]]) < PTrange1[j]:
                                        PT_dict[PTnorm[j]].append([lines[i][nameindex], effectnum(lines[i][concindex[j]], DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                    # 大于range2,添加第二个可接受标准
                                    elif float(lines[i][concindex[j]]) >= PTrange2[j]:
                                        PT_dict[PTnorm[j]].append([lines[i][nameindex], effectnum(lines[i][concindex[j]], DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                                # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                else:
                                    dilute = int(lines[i][nameindex][3:4])
                                    actualconc = float(lines[i][concindex[j]])*dilute

                                    if float(actualconc) < PTrange1[j]:
                                        PT_dict[PTnorm[j]].append([lines[i][nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                    elif float(actualconc) >= PTrange2[j]:
                                        PT_dict[PTnorm[j]].append([lines[i][nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

            elif InstrumentFactory == "Waters":
                # 内标标识
                ISlist = ["D3", "D4", "D5", "D6", "D7", "D8", "dx", "d4", "d8"]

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

                # # 第一种情况，不含有内标
                # if len(Compound_row) == len(norm_row):
                #     pass

                # # 第二种情况，含有内标
                # else:
                #     nrows = Compound_row[len(norm_row)]

                nameindex = 0
                concindex = 0
                # 第一个化合物表格确定samplename和浓度所在列，norm_row[0]为第一个化合物所在行，+2是该化合物表格位于该化合物所在行的下两行
                for i in range(len(file_data.row_values(norm_row[0]+2))):
                    if file_data.row_values(norm_row[0]+2)[i] == "ID":
                        nameindex = i
                    elif "nmol/L" in file_data.row_values(norm_row[0]+2)[i]:
                        concindex = i

                # 未规范设置表格列名
                if nameindex == 0 or concindex == []:
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                # 判断是否在后台管理系统中设置了可接受标准

                # 第一种情况，未设置，前端调用可接受区间模板
                if all(i is None for i in PTrange1) or PTrange1.count('') == CompoundsNum:
                    templates = 1
                    for j in range(len(norm)):
                        if j < len(norm)-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                            for i in range(norm_row[j], norm_row[j+1]):
                                if "PT" in file_data.row_values(i)[nameindex]:

                                    # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "times" not in file_data.row_values(i)[nameindex]:
                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex], DigitsList[j])])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        dilute = int(file_data.row_values(i)[nameindex][3:4])
                                        actualconc = float(file_data.row_values(i)[concindex])*dilute
                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j])])

                        else:
                            for i in range(norm_row[j], nrows):
                                if "PT" in str(file_data.row_values(i)[nameindex]):

                                    # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "times" not in file_data.row_values(i)[nameindex]:
                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex], DigitsList[j])])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        dilute = int(file_data.row_values(i)[nameindex][3:4])
                                        actualconc = float(file_data.row_values(i)[concindex])*dilute
                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j])])

                # 第二种情况，已设置，前端调用可接受标准模板
                else:
                    templates = 2
                    for j in range(len(norm)):
                        if j < len(norm)-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                            for i in range(norm_row[j], norm_row[j+1]):
                                if "PT" in file_data.row_values(i)[nameindex]:

                                    # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "times" not in file_data.row_values(i)[nameindex]:
                                        # 小于range1,添加第一个可接受标准
                                        if float(file_data.row_values(i)[concindex]) < PTrange1[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex], DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                        # 大于range2,添加第二个可接受标准
                                        elif float(file_data.row_values(i)[concindex]) >= PTrange2[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex], DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        dilute = int(file_data.row_values(i)[nameindex][3:4])
                                        actualconc = float(file_data.row_values(i)[concindex])*dilute

                                        if float(actualconc) < PTrange1[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                        elif float(actualconc) >= PTrange2[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                        else:  # 如果是最后一个化合物，索引为该化合物所在行到总行数
                            for i in range(norm_row[j], nrows):
                                if "PT" in file_data.row_values(i)[nameindex]:

                                    # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "times" not in file_data.row_values(i)[nameindex]:
                                        # 小于range1,添加第一个可接受标准
                                        if float(file_data.row_values(i)[concindex]) < PTrange1[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex], DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                        # 大于range2,添加第二个可接受标准
                                        elif float(file_data.row_values(i)[concindex]) >= PTrange2[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex], DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        dilute = int(file_data.row_values(i)[nameindex][3:4])
                                        actualconc = float(file_data.row_values(i)[concindex])*dilute

                                        if float(actualconc) < PTrange1[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                        elif float(actualconc) >= PTrange2[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

            elif InstrumentFactory == "Thermo":
                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                norm = []  # Thermo的原始数据格式为一个化合物一个sheet,获取每个sheet的名字,与PTnorm相等的即为需要的sheet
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
                for j in range(len(sheetindex)):
                    file_data = data.sheets()[sheetindex[j]]
                    nrows = file_data.nrows
                    ncols = file_data.ncols

                    # 第一行确定samplename和浓度所在列
                    nameindex = 0
                    concindex = 0
                    if Project=='血清IGF-1' or Project=='末梢血IGF-1':
                        for i in range(len(file_data.row_values(0))):
                            if file_data.row_values(0)[i] == "Filename":
                                nameindex = i
                            elif file_data.row_values(0)[i] == "Calculated Amt":
                                concindex = i
                    else:
                        for i in range(len(file_data.row_values(8))):
                            if file_data.row_values(8)[i] == "Raw File Name":
                                nameindex = i
                            elif file_data.row_values(8)[i] == "Calculated Amount":
                                concindex = i

                    # 未规范设置表格列名
                    if concindex == 0:
                        error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                        return {"error_message": error_message}


                    # 判断一：是否设置了loq
                    if PTloq == [] or all(i is None for i in PTloq) or '' in PTloq: # 第一种情况，未设置loq
                    # 判断是否在后台管理系统中设置了可接受标准

                        # 第一种情况，未设置，前端调用可接受区间模板
                        if all(i is None for i in PTrange1) or PTrange1.count('') == CompoundsNum:
                            templates = 1
                            for i in range(nrows):
                                if "PT" in file_data.row_values(i)[nameindex]:

                                    # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "times" not in file_data.row_values(i)[nameindex]:
                                        if Project=='血清IGF-1':
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(float(file_data.row_values(i)[concindex])*1000/7648.74, DigitsList[j])])
                                        else:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex], DigitsList[j])])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        dilute = int(file_data.row_values(i)[nameindex][3:4])
                                        actualconc = float(file_data.row_values(i)[concindex])*dilute
                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j])])

                        # 第二种情况，已设置，前端调用可接受标准模板
                        else:
                            templates = 2
                            for i in range(nrows):
                                if "PT" in file_data.row_values(i)[nameindex]:

                                    # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "times" not in file_data.row_values(i)[nameindex]:
                                        if Project=='血清IGF-1':
                                            # 小于range1,添加第一个可接受标准
                                            if float(file_data.row_values(i)[concindex]*1000/7648.74) < PTrange1[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex]*1000/7648.74, DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                            # 大于range2,添加第二个可接受标准
                                            elif float(file_data.row_values(i)[concindex]) >= PTrange2[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex]*1000/7648.74, DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])
                                        else:
                                            # 小于range1,添加第一个可接受标准
                                            if float(file_data.row_values(i)[concindex]) < PTrange1[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex], DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                            # 大于range2,添加第二个可接受标准
                                            elif float(file_data.row_values(i)[concindex]) >= PTrange2[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex], DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        dilute = int(file_data.row_values(i)[nameindex][3:4])
                                        actualconc = float(file_data.row_values(i)[concindex])*dilute

                                        if float(actualconc) < PTrange1[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                        elif float(actualconc) >= PTrange2[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                    else: # 第二种情况，设置了loq
                        if len(PTloq)!=len(PTnorm):  # loq设置不全，返回错误提示信息
                            error_message = "loq信息设置不全，请检查并规范设置后重新提交数据!"
                            return {"error_message": error_message}
                        else:
                            print(PTloq)
                            PTloq = [0 if i == 0.0 or i is None else i for i in PTloq] # 替换0.0为0
                            # 第一种情况，未设置，前端调用可接受区间模板
                            if all(i is None for i in PTrange1):
                                templates = 1
                                for i in range(nrows):
                                    if "PT" in file_data.row_values(i)[nameindex]:

                                        # 第一种情况：未稀释，结果不需要除以稀释倍数
                                        if "times" not in file_data.row_values(i)[nameindex]:
                                            # 判断检测结果是否小于等于loq
                                            try:
                                                if float(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))<=PTloq[j]:
                                                    PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], "<"+str(PTloq[j])])
                                                else:
                                                    PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex], DigitsList[j])])
                                            except:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], "N/A"])

                                        # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                        else:
                                            try:
                                                dilute = int(file_data.row_values(i)[nameindex][3:4])
                                                actualconc = float(file_data.row_values(i)[concindex])*dilute

                                                # 判断检测结果是否小于等于loq
                                                if float(effectnum(actualconc, DigitsList[j]))<=PTloq[j]:
                                                    PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], "<"+str(PTloq[j])])
                                                else:
                                                    PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j])])
                                            except:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], "N/A"])

                            # 第二种情况，已设置，前端调用可接受标准模板
                            else:
                                templates = 2
                                for i in range(nrows):
                                    if "PT" in file_data.row_values(i)[nameindex]:

                                        # 第一种情况：未稀释，结果不需要除以稀释倍数
                                        if "times" not in file_data.row_values(i)[nameindex]:

                                             # 判断检测结果是否小于等于loq
                                            try:
                                                if float(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))<=PTloq[j]:
                                                    if float(effectnum(file_data.row_values(i)[concindex], DigitsList[j])) < PTrange1[j]:
                                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], "<"+str(PTloq[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                                    elif float(effectnum(file_data.row_values(i)[concindex], DigitsList[j])) >= PTrange2[j]:
                                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], "<"+str(PTloq[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                                                else:
                                                    if float(effectnum(file_data.row_values(i)[concindex], DigitsList[j])) < PTrange1[j]:
                                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex], DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                                    elif float(effectnum(file_data.row_values(i)[concindex], DigitsList[j])) >= PTrange2[j]:
                                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex], DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])
                                            except:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], "N/A"])

                                        # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                        else:
                                            dilute = int(file_data.row_values(i)[nameindex][3:4])
                                            actualconc = float(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))*dilute

                                            # 判断检测结果是否小于等于loq
                                            try:
                                                if float(actualconc)<=PTloq[j]:
                                                    if float(actualconc) < PTrange1[j]:
                                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], "<"+str(PTloq[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                                    elif float(actualconc) >= PTrange2[j]:
                                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], "<"+str(PTloq[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                                                else:
                                                    if float(actualconc) < PTrange1[j]:
                                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                                    elif float(actualconc) >= PTrange2[j]:
                                                        PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])
                                            except:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], "N/A"])

            elif InstrumentFactory == "岛津":
                content,nameindex,concindex,norm,filtered_row = shimadzu(file)

                # 判断是否在后台管理系统中设置了可接受标准

                # 第一种情况，未设置，前端调用可接受区间模板
                if all(i is None for i in PTrange1) or PTrange1.count('') == CompoundsNum:
                    templates = 1
                    for j in range(len(norm)):
                        # 处理每个有效化合物
                        start = filtered_row[j][0] + 1  # 数据开始行，从化合物名称下一行开始
                        end = filtered_row[j][1]        # 结束行，直到下一个化合物的开始

                        for i in range(start, end):
                            if len(content[i]) > nameindex:
                                sample_id = content[i][nameindex]
                                if "PT" in sample_id:

                                    # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "times" not in sample_id:
                                        PT_dict[PTnorm[j]].append([sample_id, effectnum(content[i][concindex], DigitsList[j])])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        dilute = int(sample_id[3:4])
                                        actualconc = float(content[i][concindex])*dilute
                                        PT_dict[PTnorm[j]].append([sample_id, effectnum(actualconc, DigitsList[j])])

                # 第二种情况，已设置，前端调用可接受标准模板
                else:
                    templates = 2
                    for j in range(len(norm)):
                        # 处理每个有效化合物
                        start = filtered_row[j][0] + 1  # 数据开始行，从化合物名称下一行开始
                        end = filtered_row[j][1]        # 结束行，直到下一个化合物的开始

                        for i in range(start, end):
                            if len(content[i]) > nameindex:
                                sample_id = content[i][nameindex]
                                if "PT" in sample_id:

                                    # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "times" not in sample_id:
                                        # 小于range1,添加第一个可接受标准
                                        if float(content[i][concindex]) < PTrange1[j]:
                                            PT_dict[PTnorm[j]].append([sample_id, effectnum(content[i][concindex], DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                        # 大于range2,添加第二个可接受标准
                                        elif float(content[i][concindex]) >= PTrange2[j]:
                                            PT_dict[PTnorm[j]].append([sample_id, effectnum(content[i][concindex], DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        dilute = int(sample_id[3:4])
                                        actualconc = float(content[i][concindex])*dilute

                                        if float(actualconc) < PTrange1[j]:
                                            PT_dict[PTnorm[j]].append([sample_id, effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                        elif float(actualconc) >= PTrange2[j]:
                                            PT_dict[PTnorm[j]].append([sample_id, effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

            elif InstrumentFactory == "AB":
                print(PTloq)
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

                # 判断一：是否设置了loq
                if PTloq == [] or all(i is None for i in PTloq) or '' in PTloq: # 第一种情况，未设置loq
                    # 循环定量表格的索引
                    for k in range(len(tableindex)):
                        tablequantify = tables[tableindex[k]]  # 获取文件中的相关表格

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

                        nameindex = 0
                        concindex = 0  # 浓度索引，AB的数据格式决定每个化合物的浓度所在列一定是同一列

                        # 读取表格的第一行的单元格,判断实验号和浓度索引
                        for i in range(len(rowdatagatherlist[0])):
                            if rowdatagatherlist[0][i] == "Sample Name":
                                nameindex = i
                            elif "Calculated Conc" in rowdatagatherlist[0][i]:
                                concindex = i

                        # 浓度一般不会为第一列，若concindex == 0，则未规范设置表格列名
                        if concindex == 0:
                            error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                            return {"error_message": error_message}

                        # 判断是否在后台管理系统中设置了可接受标准
                        # 第一种情况，未设置，前端调用可接受区间模板

                        if all(i is None for i in PTrange1) or PTrange1.count('') == CompoundsNum:
                            templates = 1
                            for i in range(len(rowdatagatherlist)):
                                if "PT" in rowdatagatherlist[i][nameindex]:

                                    # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "times" not in rowdatagatherlist[i][nameindex]:
                                        if Project == '血斑CAH二级筛查':
                                            try:
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], rowdatagatherlist[i][concindex]])
                                            except:
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "N/A"])
                                        else:
                                            try:
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], effectnum(rowdatagatherlist[i][concindex], DigitsList[k])])                                            
                                            except:
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "N/A"])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        if Project == '血斑CAH二级筛查':
                                            try:
                                                dilute = int(rowdatagatherlist[i][nameindex][3:4])
                                                actualconc = float(rowdatagatherlist[i][concindex])*dilute
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], actualconc])
                                                
                                            except:
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "N/A"])
                                        else:
                                            try:
                                                dilute = int(rowdatagatherlist[i][nameindex][3:4])
                                                actualconc = float(rowdatagatherlist[i][concindex])*dilute
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], effectnum(actualconc, DigitsList[k])])
                                            except:
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "N/A"])


                        # 第二种情况，已设置，前端调用可接受标准模板
                        else:
                            templates = 2
                            for i in range(len(rowdatagatherlist)):
                                if "PT" in rowdatagatherlist[i][nameindex]:

                                    # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "times" not in rowdatagatherlist[i][nameindex]:
                                        try:
                                            if float(rowdatagatherlist[i][concindex]) < PTrange1[k]:
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], effectnum(rowdatagatherlist[i][concindex], DigitsList[k]), "±"+" "+str(PTstandard1[k])+" "+UnitList[k]])
                                            elif float(rowdatagatherlist[i][concindex]) >= PTrange2[k]:
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], effectnum(rowdatagatherlist[i][concindex], DigitsList[k]), "±"+" "+str(PTstandard2[k])+" "+"%"])
                                        except:
                                            PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], rowdatagatherlist[i][concindex],"\\"])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        dilute = int(rowdatagatherlist[i][nameindex][3:4])
                                        actualconc = float(rowdatagatherlist[i][concindex])*dilute

                                        if float(actualconc) < PTrange1[k]:
                                            PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], effectnum(actualconc, DigitsList[k]), "±"+" "+str(PTstandard1[k])+" "+UnitList[k]])
                                        elif float(actualconc) >= PTrange2[k]:
                                            PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], effectnum(actualconc, DigitsList[k]), "±"+" "+str(PTstandard2[k])+" "+"%"])


                else: # 第二种情况，设置了loq
                    if len(PTloq)!=len(PTnorm):  # loq设置不全，返回错误提示信息
                        error_message = "loq信息设置不全，请检查并规范设置后重新提交数据!"
                        return {"error_message": error_message}
                    else:
                        # 循环定量表格的索引

                        PTloq = [0 if i == 0.0 else i for i in PTloq] # 替换0.0为0
                        for k in range(len(tableindex)):
                            tablequantify = tables[tableindex[k]]  # 获取文件中的相关表格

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

                            nameindex = 0
                            concindex = 0  # 浓度索引，AB的数据格式决定每个化合物的浓度所在列一定是同一列

                            # 读取表格的第一行的单元格,判断实验号和浓度索引
                            for i in range(len(rowdatagatherlist[0])):
                                if rowdatagatherlist[0][i] == "Sample Name":
                                    nameindex = i
                                elif "Calculated Conc" in rowdatagatherlist[0][i]:
                                    concindex = i

                            # 浓度一般不会为第一列，若concindex == 0，则未规范设置表格列名
                            if concindex == 0:
                                error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                                return {"error_message": error_message}

                            # 判断是否在后台管理系统中设置了可接受标准
                            # 第一种情况，未设置，前端调用可接受区间模板
                            if all(i is None for i in PTrange1) or '' in PTrange1:
                                templates = 1
                                for i in range(len(rowdatagatherlist)):
                                    if "PT" in rowdatagatherlist[i][nameindex]:

                                        # 第一种情况：未稀释，结果不需要除以稀释倍数
                                        if "times" not in rowdatagatherlist[i][nameindex]:

                                            # 判断检测结果是否小于等于loq
                                            try:
                                                if float(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))<=float(PTloq[k]):
                                                    PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "<"+str(PTloq[k])])
                                                else:
                                                    PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], effectnum(rowdatagatherlist[i][concindex], DigitsList[k])])
                                            except:
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "<"+str(PTloq[k])])

                                        # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                        else:
                                            try:
                                                dilute = int(rowdatagatherlist[i][nameindex][3:4])
                                                actualconc = float(rowdatagatherlist[i][concindex])*dilute

                                                # 判断检测结果是否小于等于loq
                                                if float(effectnum(actualconc, DigitsList[k]))<=PTloq[k]:
                                                    PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "<"+str(PTloq[k])])
                                                else:
                                                    PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], effectnum(actualconc, DigitsList[k])])
                                            except:
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "<"+str(PTloq[k])])

                            # 第二种情况，已设置，前端调用可接受标准模板
                            else:
                                templates = 2
                                for i in range(len(rowdatagatherlist)):
                                    if "PT" in rowdatagatherlist[i][nameindex]:

                                        # 第一种情况：未稀释，结果不需要除以稀释倍数
                                        if "times" not in rowdatagatherlist[i][nameindex]:

                                            # 判断检测结果是否小于等于loq
                                            try:
                                                if float(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))<=float(PTloq[k]):
                                                    if float(effectnum(rowdatagatherlist[i][concindex], DigitsList[k])) < PTrange1[k]:
                                                        PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "<"+str(PTloq[k]), "±"+" "+str(PTstandard1[k])+" "+UnitList[k]])
                                                    elif float(effectnum(rowdatagatherlist[i][concindex], DigitsList[k])) >= PTrange2[k]:
                                                        PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "<"+str(PTloq[k]), "±"+" "+str(PTstandard2[k])+" "+"%"])

                                                else:
                                                    if float(effectnum(rowdatagatherlist[i][concindex], DigitsList[k])) < PTrange1[k]:
                                                        PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], effectnum(rowdatagatherlist[i][concindex], DigitsList[k]), "±"+" "+str(PTstandard1[k])+" "+UnitList[k]])
                                                    elif float(effectnum(rowdatagatherlist[i][concindex], DigitsList[k])) >= PTrange2[k]:
                                                        PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], effectnum(rowdatagatherlist[i][concindex], DigitsList[k]), "±"+" "+str(PTstandard2[k])+" "+"%"])
                                            except:
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "<"+str(PTloq[k])])


                                        # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                        else:
                                            dilute = int(rowdatagatherlist[i][nameindex][3:4])
                                            actualconc = float(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))*dilute

                                            # 判断检测结果是否小于等于loq
                                            try:
                                                if float(actualconc)<=PTloq[k]:
                                                    if float(actualconc) < PTrange1[k]:
                                                        PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "<"+str(PTloq[k]), "±"+" "+str(PTstandard1[k])+" "+UnitList[k]])
                                                    elif float(actualconc) >= PTrange2[k]:
                                                        PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "<"+str(PTloq[k]), "±"+" "+str(PTstandard2[k])+" "+"%"])

                                                else:
                                                    if float(actualconc) < PTrange1[k]:
                                                        PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], effectnum(actualconc, DigitsList[k]), "±"+" "+str(PTstandard1[k])+" "+UnitList[k]])
                                                    elif float(actualconc) >= PTrange2[k]:
                                                        PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], effectnum(actualconc, DigitsList[k]), "±"+" "+str(PTstandard2[k])+" "+"%"])
                                            except:
                                                PT_dict[PTnorm[k]].append([rowdatagatherlist[i][nameindex], "<"+str(PTloq[k])])

        elif InstrumentPlatform == "液相":
            if InstrumentFactory == "Agilent":

                # .xlsx格式
                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                file_data = data.sheets()[0]
                nrows = file_data.nrows
                ncols = file_data.ncols

                norm = []  # 化合物列表
                norm_row = []  # 化合物所在行
                for j in range(nrows):
                    # 如果某一行的第一个元素为“化合物”，则添加第三个元素进入化合物列表
                    if file_data.row_values(j)[0] == "化合物:":
                        norm.append(file_data.row_values(j)[2])
                        norm_row.append(j)

                nameindex = 0
                concindex = 0

                # 第一个化合物表格确定samplename和浓度所在列，norm_row[0]为第一个化合物所在行，+1是该化合物表格位于该化合物所在行的下一行
                for i in range(len(file_data.row_values(norm_row[0]+1))):
                    if "样品名称" in file_data.row_values(norm_row[0]+1)[i]:
                        nameindex = i
                    elif "含量" in file_data.row_values(norm_row[0]+1)[i]:
                        concindex = i

                # 未规范设置表格列名
                if nameindex == 0 or concindex == []:
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                # 判断是否在后台管理系统中设置了可接受标准

                # 第一种情况，未设置，前端调用可接受区间模板
                if all(i is None for i in PTrange1) or '' in PTrange1:
                    templates = 1
                    for j in range(len(norm)):
                        if j < len(norm)-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                            for i in range(norm_row[j], norm_row[j+1]):
                                if 'VAE' in Project:                   
                                    if "PT" in file_data.row_values(i)[nameindex]:
                                        FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                        Result = float(FrontResult)
                                        # 第一种情况：未稀释，结果不需要除以稀释倍数
                                        if "times" not in file_data.row_values(i)[nameindex]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(Result, DigitsList[j])])

                                        # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                        else:
                                            dilute = int(file_data.row_values(i)[nameindex][3:4])
                                            actualconc = float(Result)*dilute
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j])])
                                else:
                                    if "PT" in file_data.row_values(i)[nameindex]:
                                        Result = float(file_data.row_values(i)[concindex])
                                        # 第一种情况：未稀释，结果不需要除以稀释倍数
                                        if "times" not in file_data.row_values(i)[nameindex]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(Result, DigitsList[j])])

                                        # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                        else:
                                            dilute = int(file_data.row_values(i)[nameindex][3:4])
                                            actualconc = float(Result)*dilute
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j])])

                        else:
                            for i in range(norm_row[j], nrows):
                                if 'VAE' in Project:                   
                                    if "PT" in file_data.row_values(i)[nameindex]:
                                        FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                        Result = float(FrontResult)
                                        # 第一种情况：未稀释，结果不需要除以稀释倍数
                                        if "times" not in file_data.row_values(i)[nameindex]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(Result, DigitsList[j])])

                                        # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                        else:
                                            dilute = int(file_data.row_values(i)[nameindex][3:4])
                                            actualconc = float(Result)*dilute
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j])])
                                else:
                                    if "PT" in file_data.row_values(i)[nameindex]:
                                        Result = float(file_data.row_values(i)[concindex])
                                        # 第一种情况：未稀释，结果不需要除以稀释倍数
                                        if "times" not in file_data.row_values(i)[nameindex]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(Result, DigitsList[j])])

                                        # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                        else:
                                            dilute = int(file_data.row_values(i)[nameindex][3:4])
                                            actualconc = float(Result)*dilute
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j])])

                # 第二种情况，已设置，前端调用可接受标准模板
                else:
                    templates = 2
                    for j in range(len(norm)):
                        if j < len(norm)-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                            for i in range(norm_row[j], norm_row[j+1]):
                                if 'VAE' in Project:                             
                                    if "PT" in file_data.row_values(i)[nameindex]:
                                        FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                        Result = float(FrontResult)
                                        # 第一种情况：未稀释，结果不需要除以稀释倍数
                                        if "times" not in file_data.row_values(i)[nameindex]:
                                            # 小于range1,添加第一个可接受标准
                                            if float(Result) < PTrange1[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(Result, DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                            # 大于range2,添加第二个可接受标准
                                            elif float(Result) >= PTrange2[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(Result, DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                                        # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                        else:
                                            dilute = int(file_data.row_values(i)[nameindex][3:4])
                                            actualconc = float(Result)*dilute

                                            if float(actualconc) < PTrange1[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard1[0])+" "+UnitList[j]])
                                            elif float(actualconc) >= PTrange2[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±" + " " + str(PTstandard2[0]) + " " + "%"])

                                else:
                                    if "PT" in file_data.row_values(i)[nameindex]:
                                        Result = float(file_data.row_values(i)[concindex])
                                        # 第一种情况：未稀释，结果不需要除以稀释倍数
                                        if "times" not in file_data.row_values(i)[nameindex]:
                                            # 小于range1,添加第一个可接受标准
                                            if float(Result) < PTrange1[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(Result, DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                            # 大于range2,添加第二个可接受标准
                                            elif float(Result) >= PTrange2[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(Result, DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                                        # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                        else:
                                            dilute = int(file_data.row_values(i)[nameindex][3:4])
                                            actualconc = float(Result)*dilute

                                            if float(actualconc) < PTrange1[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard1[0])+" "+UnitList[j]])
                                            elif float(actualconc) >= PTrange2[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±" + " " + str(PTstandard2[0]) + " " + "%"])
                        
                        else:  # 如果是最后一个化合物，索引为该化合物所在行到总行数
                            for i in range(norm_row[j], nrows):
                                if 'VAE' in Project:                             
                                    if "PT" in file_data.row_values(i)[nameindex]:
                                        FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                        Result = float(FrontResult)
                                        # 第一种情况：未稀释，结果不需要除以稀释倍数
                                        if "times" not in file_data.row_values(i)[nameindex]:
                                            # 小于range1,添加第一个可接受标准
                                            if float(Result) < PTrange1[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(Result, DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                            # 大于range2,添加第二个可接受标准
                                            elif float(Result) >= PTrange2[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(Result, DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                                        # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                        else:
                                            dilute = int(file_data.row_values(i)[nameindex][3:4])
                                            actualconc = float(Result)*dilute

                                            if float(actualconc) < PTrange1[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard1[0])+" "+UnitList[j]])
                                            elif float(actualconc) >= PTrange2[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±" + " " + str(PTstandard2[0]) + " " + "%"])

                                else:
                                    if "PT" in file_data.row_values(i)[nameindex]:
                                        Result = float(file_data.row_values(i)[concindex])
                                        # 第一种情况：未稀释，结果不需要除以稀释倍数
                                        if "times" not in file_data.row_values(i)[nameindex]:
                                            # 小于range1,添加第一个可接受标准
                                            if float(Result) < PTrange1[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(Result, DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                            # 大于range2,添加第二个可接受标准
                                            elif float(Result) >= PTrange2[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(Result, DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                                        # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                        else:
                                            dilute = int(file_data.row_values(i)[nameindex][3:4])
                                            actualconc = float(Result)*dilute

                                            if float(actualconc) < PTrange1[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard1[0])+" "+UnitList[j]])
                                            elif float(actualconc) >= PTrange2[j]:
                                                PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±" + " " + str(PTstandard2[0]) + " " + "%"])

        elif InstrumentPlatform == "ICP-MS":
            if InstrumentFactory == "Agilent":
                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                file_data = data.sheets()[0]
                nrows = file_data.nrows
                ncols = file_data.ncols

                # 从第一行确定化合物名称
                norm = []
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
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                # 判断是否在后台管理系统中设置了可接受标准

                # 第一种情况，未设置，前端调用可接受区间模板
                if all(i is None for i in PTrange1):
                    templates = 1
                    for j in range(len(concindex)):
                        for i in range(2, nrows):  # 循环原始数据中的每一行
                            if "PT" in file_data.row_values(i)[nameindex]:

                                # 第一种情况：未稀释，结果不需要除以稀释倍数
                                if "B" not in file_data.row_values(i)[nameindex]:
                                    PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex[j]], DigitsList[j])])
                                

                                # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                else:
                                    dilute = int(file_data.row_values(i)[nameindex][3:4])
                                    actualconc = float(file_data.row_values(i)[concindex[j]])*dilute
                                    PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j])])

                # 第二种情况，已设置，前端调用可接受标准模板
                else:
                    templates = 2
                    # 匹配原始数据中与PT相关(实验号前含有"PT")的行
                    for j in range(len(concindex)):
                        for i in range(2, nrows):  # 循环原始数据中的每一行
                            if "PT" in file_data.row_values(i)[nameindex]:

                                # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "B" not in file_data.row_values(i)[nameindex]:
                                        # 小于range1,添加第一个可接受标准
                                        if float(file_data.row_values(i)[concindex[j]]) < PTrange1[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex[j]], DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                        # 大于range2,添加第二个可接受标准
                                        elif float(file_data.row_values(i)[concindex[j]]) >= PTrange2[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(file_data.row_values(i)[concindex[j]], DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        dilute = int(file_data.row_values(i)[nameindex][3:4])
                                        actualconc = float(file_data.row_values(i)[concindex[j]])*dilute

                                        if float(actualconc) < PTrange1[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard1[j])+" "+UnitList[j]])
                                        elif float(actualconc) >= PTrange2[j]:
                                            PT_dict[PTnorm[j]].append([file_data.row_values(i)[nameindex], effectnum(actualconc, DigitsList[j]), "±"+" "+str(PTstandard2[j])+" "+"%"])


            PT_num = len(PT_dict[PTnorm[0]])

        elif InstrumentPlatform == "UV":
            # 读取txt文件
            content = []
            for line in file:
                try:
                    content.append(line.decode("UTF-8").replace("\r\n", "").split("\t"))  # windows下
                except:
                    content.append(line.decode("GB2312").replace("\r\n", "").split("\t")) # linux下

            # 创建数据帧
            MiddleDF = pd.DataFrame(content)

            # 将数据帧转置
            MiddleDF = MiddleDF.T

            # 重命名列名
            MiddleDF.columns = ['SampleName', 'Time', 'DHPR400', 'DHPR500']
            
            # 合并到FinalDF中
            FinalDF = pd.concat([FinalDF, MiddleDF], ignore_index=True)

    # 个性化需求
    # 1 DHPR项目
    if InstrumentPlatform == "UV":
        FinalDF['DHPR400'] = FinalDF['DHPR400'].str.split(',').str.get(1)
        FinalDF['DHPR500'] = FinalDF['DHPR500'].str.split(',').str.get(1)

        # 对 SampleName 列，用 '.kin' 进行切割，保留切割后的字符串
        FinalDF['SampleName'] = FinalDF['SampleName'].apply(lambda x: x.split('.kin')[0])

        # 将 'DHPR400' 和 'DHPR500' 列转换为数值类型
        FinalDF['DHPR400'] = pd.to_numeric(FinalDF['DHPR400'])
        FinalDF['DHPR500'] = pd.to_numeric(FinalDF['DHPR500'])

        # 增加一列新列 'result'
        FinalDF['result'] = (FinalDF['DHPR500'] - FinalDF['DHPR400']) * 142.86 * 0.67 / 100 * 60
        FinalDF['result'] = FinalDF['result'].apply(lambda y: effectnum(y, DigitsList[0]))
        FinalDF['result'] = pd.to_numeric(FinalDF['result'])

        # 删除 'Time'、'DHPR400' 和 'DHPR500' 列
        FinalDF.drop(['Time', 'DHPR400', 'DHPR500'], axis=1, inplace=True)
        ic(FinalDF)

        PT_num = len(FinalDF)
        templates = 2

        # 转换为所需的字典格式
        PT_dict = {'DHPR活性': FinalDF.apply(lambda row: [row['SampleName'], row['result'], '± 10.0 %'], axis=1).tolist()}

        return {"PT_dict": PT_dict, "PT_num": PT_num, "templates": templates}

    # 2 血斑CAH二级筛查项目需重构PT_dict
    if Project == '血斑CAH二级筛查':
        
        PT_DBSlist = []
    
        for key,value in PT_dict.items():
            if key == '17-OHP':
                for r in value:
                    PT_DBSdict[r[0]] = []
                    PT_DBSlist.append(r[0])

        for i in range(len(PT_DBSlist)):
            
            OHP17result = new_round(float(PT_dict['17-OHP'][i][1])*0.66,2)
            A4result = new_round(float(PT_dict['A4'][i][1])*0.57,2)
            Cortisolresult = new_round(float(PT_dict['Cortisol'][i][1])*0.72,2)

            try:
                DF11result = new_round(float(PT_dict['11-DF'][i][1])*0.69,2)
            except:
                DF11result = PT_dict['11-DF'][i][1]

            try:
                DF21result = new_round(float(PT_dict['21-DF'][i][1])*0.69,2)
            except:
                DF21result = PT_dict['21-DF'][i][1]

            PT_DBSdict[PT_DBSlist[i]].append(OHP17result)
            PT_DBSdict[PT_DBSlist[i]].append(A4result)
            PT_DBSdict[PT_DBSlist[i]].append(Cortisolresult)
            PT_DBSdict[PT_DBSlist[i]].append(DF11result)
            PT_DBSdict[PT_DBSlist[i]].append(DF21result)

            Ratio = (float(OHP17result)+float(A4result))/float(Cortisolresult)
            PT_DBSdict[PT_DBSlist[i]].append(new_round(Ratio,2))

            if Ratio>1.1:
                PT_DBSdict[PT_DBSlist[i]].append('Outside Normal Limits')
            elif Ratio<1.1:
                PT_DBSdict[PT_DBSlist[i]].append('Within Normal Limits')
            else:
                PT_DBSdict[PT_DBSlist[i]].append('Equal Normal Limits')

    if InstrumentPlatform != "UV":
        # 判断每个指标有几个样本
        PT_num = len(PT_dict[PTnorm[0]])

    return {"PT_dict": PT_dict, "PT_num": PT_num, "templates": templates,"PT_DBSdict": PT_DBSdict}


def PT_25OHD_fileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList,UnitList):

    # 后台数据抓取（待测物质,可接受标准，单位,...）
    PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
    PTnorm = PTAccept_Dict['norm']
    PTloq = PTAccept_Dict['LOQ']
    PTrange1 = PTAccept_Dict['Range1']
    PTstandard1 = PTAccept_Dict['Standard1']
    PTrange2 = PTAccept_Dict['Range2']
    PTstandard2 = PTAccept_Dict['Standard2']

    # 如果没在后台管理系统中设置化合物名称直接返回并提示
    if all(i is None for i in PTnorm):
        error_message = "尚未在后台管理系统中设置PT的化合物名称,请设置后重新提交数据!"
        return {"error_message": error_message}

    #  第二步:开始文件读取

    # 头部定义相关需要提取生成的结果
    PT_dict = {}

    # 判断是否在后台管理系统中设置了可接受标准

    # 第一种情况，未设置，前端调用可接受区间模板
    if all(i is None for i in PTrange1):
        templates = 1

    # 第二种情况，已设置，前端调用可接受标准模板
    else:
        templates = 2

    # 各仪器平台及各仪器厂家数据读取
    for file in files:
        if InstrumentPlatform == "液质":
            if InstrumentFactory == "AB":
                # 获取上传的文件
                file_data = Document(file)

                # 每个表格最上方的标题内容列表，含有母离子和子离子的信息。需依此及母离子和子离子列表判断table索引
                paragraphs = []

                # 若标题长度为0或为换行等，不添加进入标题内容列表
                for p in file_data.paragraphs:
                    if len(p.text) != 0 and p.text != "\n" and len(p.text.strip()) != 0:
                        paragraphs.append(p.text.strip())

                print(paragraphs)

                # 确定table索引，母离子和子离子都与后台管理系统中设置的数值相同才证明是需要读取的定量表格
                tableindex = []
                for i in range(len(paragraphs)):
                    for j in range(len(ZP_Method_precursor_ion)):
                        if ZP_Method_precursor_ion[j] in paragraphs[i] and ZP_Method_product_ion[j] in paragraphs[i]:
                            tableindex.append(2*i+1)

                print(tableindex)

                tables = file_data.tables  # 获取文件中的表格集

                # 循环定量表格的索引
                for k in range(len(tableindex)):
                    PT_dict[normAB[k]] = []
                    tablequantify = tables[tableindex[k]]  # 获取文件中的相关表格
                    # nameindex = 0
                    # conindex = 0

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

                    nameindex = 0
                    concindex = 0  # 浓度索引，AB的数据格式决定每个化合物的浓度所在列一定是同一列

                    # 读取表格的第一行的单元格,判断实验号和浓度索引
                    for i in range(len(rowdatagatherlist[0])):
                        if rowdatagatherlist[0][i] == "Sample Name":
                            nameindex = i
                        elif "Calculated Conc" in rowdatagatherlist[0][i]:
                            concindex = i
                    
                    # 未规范设置表格列名
                    if concindex == 0:
                        error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                        return {"error_message": error_message}

                    for i in range(len(rowdatagatherlist)):
                        if "PT" in rowdatagatherlist[i][nameindex]:

                            # 第一种情况：未稀释，结果不需要除以稀释倍数
                            if "times" not in rowdatagatherlist[i][nameindex]:
                                if "<" in rowdatagatherlist[i][concindex]:
                                    PT_dict[normAB[k]].append([rowdatagatherlist[i][nameindex], rowdatagatherlist[i][concindex].split("<")[1]])
                                else:
                                    PT_dict[normAB[k]].append([rowdatagatherlist[i][nameindex], rowdatagatherlist[i][concindex]])

                            # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                            else:
                                dilute = int(rowdatagatherlist[i][nameindex][3:4])
                                actualconc = float(rowdatagatherlist[i][concindex])*dilute
                                PT_dict[normAB[k]].append([rowdatagatherlist[i][nameindex], actualconc])

            elif InstrumentFactory == "Agilent":
                # 1 读取csv文件（Agilent）
                file.seek(0)  # https://www.jianshu.com/p/0d15ed85df2b
                file_data = file.read().decode('utf-8')
                lines = file_data.split('\r\n')
                for i in range(len(lines)):
                    if len(lines[i]) != 0:
                        # 以逗号分隔字符串,但忽略双引号内的逗号
                        lines[i] = re.split(r',\s*(?![^"]*\"\,)', lines[i])
                        # lines[i]=lines[i].split(',') # 按逗号分隔后把每一行都变成一个列表
                    else:
                        lines[i] = re.split(r',\s*(?![^"]*\"\,)', lines[i])
                        del lines[i]  # 最后一行如为空行，则删除该元素

                # 从第一行确定化合物名称(含有"-Q Results"),并添加进入化合物列表
                norm = []  # 化合物列表
                for j in range(len(lines[0])):  # 从第一行开始
                    if "-Q Results" in lines[0][j]:
                        # 若原始字符串中含有','，切割完后首位会多出一个'"',需去除
                        if lines[0][j].split("-Q")[0][0] != '"':
                            norm.append(lines[0][j].split("-Q")[0])
                        else:
                            norm.append(lines[0][j].split("-Q")[0][1:])

                # 从第二行确定实验号（Sample Name）,浓度（Exp. Conc.）的索引
                nameindex = 0  # 实验号索引
                concindex = []  # 浓度索引列表（可能不止一个化合物，因此需要把索引放在一个列表里）
                for j in range(len(lines[1])):  # 从第二行开始
                    if lines[1][j] == "Name":
                        nameindex = j
                    elif lines[1][j] == "Final Conc." or lines[1][j] == "Calc. Conc.":
                        concindex.append(j)
                
                # 未规范设置表格列名
                if concindex == []:
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                 # 匹配原始数据中与PT相关(实验号前含有"PT")的行
                for j in range(len(concindex)):
                    PT_dict[normAB[j]]=[]
                    for i in range(len(lines)):  # 循环原始数据中的每一行
                        if "PT" in lines[i][nameindex]:
                            # 第一种情况：未稀释，结果不需要除以稀释倍数
                            if "times" not in lines[i][nameindex]:
                                PT_dict[normAB[j]].append([lines[i][nameindex], lines[i][concindex[j]]])

                            # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                            else:
                                dilute = int(lines[i][nameindex][3:4])
                                actualconc = float(lines[i][concindex[j]])*dilute
                                PT_dict[normAB[j]].append([lines[i][nameindex], actualconc])

            elif InstrumentFactory == "岛津":
                # 3 读取txt
                content = []
                for line in file:
                    try:
                        content.append(line.decode("UTF-8").replace("\r\n", "").split("\t"))  # windows下
                    except:
                        content.append(line.decode("GB2312").replace("\r\n", "").split("\t")) # linux下

                nameindex = 0
                concindex = 0  # 浓度索引，岛津的数据格式决定每个化合物的浓度所在列一定是同一列
                norm = []  # 化合物列表
                norm_row = []  # 化合物所在行

                for i in range(len(content[2])):  # 第二行确定samplename和浓度所在列
                    if content[2][i] == "样品名":
                        nameindex = i
                    elif content[2][i] == "浓度":
                        concindex = i

                # 未规范设置表格列名
                if nameindex == 0 or concindex == []:
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                for i in range(len(content)):
                    if content[i][0] == "Name":  # 如果某一行第一列为"Name"，则该行第二列为化合物名称
                        # # 若化合物名称后含有“-”，需切除
                        # if "-" in content[i][1]:
                        #     norm.append(content[i][1].split("-")[0])
                        # else:
                        #     norm.append(content[i][1])
                        norm.append(content[i][1])
                        norm_row.append(i)

                for j in range(len(norm)):
                    PT_dict[normAB[j]]=[]
                    if j < len(norm)-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                        for i in range(norm_row[j], norm_row[j+1]):
                            if len(content[i]) > nameindex:
                                if "PT" in content[i][nameindex]:

                                    # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "times" not in content[i][nameindex]:
                                        PT_dict[normAB[j]].append([content[i][nameindex], content[i][concindex]])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        dilute = int(content[i][nameindex][3:4])
                                        actualconc = float(content[i][concindex])*dilute
                                        PT_dict[normAB[j]].append([content[i][nameindex], actualconc])

                    else:
                        for i in range(norm_row[j], len(content)-1):
                            if len(content[i]) > nameindex:
                                if "PT" in content[i][nameindex]:

                                    # 第一种情况：未稀释，结果不需要除以稀释倍数
                                    if "times" not in content[i][nameindex]:
                                        PT_dict[normAB[j]].append([content[i][nameindex], content[i][concindex]])

                                    # 第二种情况：进行稀释，结果需要除以稀释倍数(实验号命名规则：PT-2times-1）
                                    else:
                                        dilute = int(content[i][nameindex][3:4])
                                        actualconc = float(content[i][concindex])*dilute
                                        PT_dict[normAB[j]].append([content[i][nameindex], actualconc])
            
            # 判断每个指标有几个样本
            PT_num = len(PT_dict[normAB[0]])

            # Agilent需将PT_dict中key的顺序颠倒，value值不变
            if InstrumentFactory=="Agilent":
                try:
                    PT_dict_trans={}
                    PT_dict_trans["25-OH-D2"]=PT_dict[normAB[1]]
                    PT_dict_trans["25-OH-D3"]=PT_dict[normAB[0]]
                    PT_dict =  PT_dict_trans
                except:
                    error_message = "未规范设置仪器条件（D2需排在D3前），请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

        # 判断是血清25OHD还是末梢血25OHD
        if 'PTAD-25OHD2' in normAB:
            # 25OHD项目需计算总D，目前D2和D3的实验号顺序必须一致，否则计算会出错

            # 判断后台管理系统中设置了几个化合物
            # 第一种情况：只设置了25OHD，前端只显示一个化合物
            if len(PTnorm) == 1:
                PT_dict2 = {"PTAD-25OHD": []}
                for index, value in enumerate(PT_dict['PTAD-25OHD2']):
                    middle_list = []  # 每个实验号的列表

                    value_D2 = PT_dict['PTAD-25OHD2'][index][1]  # 每个实验号列表的第二位为结果
                    value_D3 = PT_dict['PTAD-25OHD3'][index][1]

                    # D2小于定量限(2.2)的值不需要加和
                    if float(value_D2) < 2.2:  # 定量限2.2，目前先写死
                        value_D2 = "<2.20"
                        value_D3 = effectnum(value_D3, DigitsList[0])
                        value_D = effectnum(value_D3, DigitsList[0])

                    else:
                        # 先再取有效位数，再加和，再取有效位数
                        value_D2 = effectnum(value_D2, DigitsList[0])
                        value_D3 = effectnum(value_D3, DigitsList[0])
                        value_D = effectnum((float(value_D2)+float(value_D3)), DigitsList[0])

                    middle_list.append(PT_dict['PTAD-25OHD2'][index][0])  # 添加实验号
                    middle_list.append(value_D2)  # 添加D2结果
                    middle_list.append(value_D3)  # 添加D3结果
                    middle_list.append(value_D)  # 添加总D结果

                    # 判断是否设置了可接受标准
                    if templates == 1:
                        pass
                    else:
                        # 添加可接受标准
                        if float(value_D) < PTrange1[0]:
                            middle_list.append("±"+" "+str(PTstandard1[0])+" "+PTunit)
                        elif float(value_D) >= PTrange2[0]:
                            middle_list.append("±"+" "+str(PTstandard2[0])+" "+"%")
                    PT_dict2['PTAD-25OHD'].append(middle_list)

            # 第二种情况：同时设置了D2,D3和总D，前端显示三个化合物
            elif len(PTnorm) == 3:
                pass

            PT_dict = PT_dict2


        else:
            # 25OHD项目需计算总D，目前D2和D3的实验号顺序必须一致，否则计算会出错

            # 判断后台管理系统中设置了几个化合物
            # 第一种情况：只设置了25OHD，前端只显示一个化合物
            if len(PTnorm) == 1:
                PT_dict2 = {"25-OH-D": []}
                try:
                    for index, value in enumerate(PT_dict['25-OH-D2']):
                        middle_list = []  # 每个实验号的列表

                        value_D2 = PT_dict['25-OH-D2'][index][1]  # 每个实验号列表的第二位为结果
                        value_D3 = PT_dict['25-OH-D3'][index][1]

                        # D2小于定量限(5.33)的值不需要加和
                        if float(value_D2) < 2.20:  # 定量限2.20，目前先写死
                            value_D2 = "<2.20"
                            value_D3 = effectnum(value_D3, DigitsList[0])
                            value_D = effectnum(value_D3, DigitsList[0])

                        else:
                            # 先再取有效位数，再加和，再取有效位数
                            value_D2 = effectnum(value_D2, DigitsList[0])
                            value_D3 = effectnum(value_D3, DigitsList[0])
                            value_D = effectnum((float(value_D2)+float(value_D3)), DigitsList[0])

                        middle_list.append(PT_dict['25-OH-D2'][index][0])  # 添加实验号
                        middle_list.append(value_D2)  # 添加D2结果
                        middle_list.append(value_D3)  # 添加D3结果
                        middle_list.append(value_D)  # 添加总D结果

                        # 判断是否设置了可接受标准
                        if templates == 1:
                            pass
                        else:
                            # 添加可接受标准
                            if float(value_D) < PTrange1[0]:
                                middle_list.append("±"+" "+str(PTstandard1[0])+" "+PTunit)
                            elif float(value_D) >= PTrange2[0]:
                                middle_list.append("±"+" "+str(PTstandard2[0])+" "+"%")
                        PT_dict2['25-OH-D'].append(middle_list)
                        
                except:
                    for index, value in enumerate(PT_dict['25OHD2']):
                        middle_list = []  # 每个实验号的列表

                        value_D2 = PT_dict['25OHD2'][index][1]  # 每个实验号列表的第二位为结果
                        value_D3 = PT_dict['25OHD3'][index][1]

                        # D2小于定量限(5.33)的值不需要加和
                        if float(value_D2) < 2.20:  # 定量限2.20，目前先写死
                            value_D2 = "<2.20"
                            value_D3 = effectnum(value_D3, DigitsList[0])
                            value_D = effectnum(value_D3, DigitsList[0])

                        else:
                            # 先再取有效位数，再加和，再取有效位数
                            value_D2 = effectnum(value_D2, DigitsList[0])
                            value_D3 = effectnum(value_D3, DigitsList[0])
                            value_D = effectnum((float(value_D2)+float(value_D3)), DigitsList[0])

                        middle_list.append(PT_dict['25OHD2'][index][0])  # 添加实验号
                        middle_list.append(value_D2)  # 添加D2结果
                        middle_list.append(value_D3)  # 添加D3结果
                        middle_list.append(value_D)  # 添加总D结果

                        # 判断是否设置了可接受标准
                        if templates == 1:
                            pass
                        else:
                            # 添加可接受标准
                            if float(value_D) < PTrange1[0]:
                                middle_list.append("±"+" "+str(PTstandard1[0])+" "+PTunit)
                            elif float(value_D) >= PTrange2[0]:
                                middle_list.append("±"+" "+str(PTstandard2[0])+" "+"%")
                        PT_dict2['25-OH-D'].append(middle_list)

            # 第二种情况：同时设置了D2,D3和总D，前端显示三个化合物
            elif len(PTnorm) == 3:
                pass

            PT_dict = PT_dict2

        return {"PT_dict": PT_dict, "PT_num": PT_num, "templates": templates}

# 定义一个函数来筛选列名
def select_columns(column_name):
    return column_name == 'Sample Name' or 'target' in column_name
    
# 修改列名，删除 '-N_target' 字段
def rename_column(column_name):
    if column_name != 'Sample Name':
        column_name = column_name.replace('-N_target', '')
        column_name = column_name.replace('_最终浓度', '')
    return column_name


# 定义一个函数，应用 effectnum 函数到数据框的每个元素
def apply_effectnum(df, n):
    # 仅对除第一列以外的列应用 effectnum
    df.iloc[:, 1:] = df.iloc[:, 1:].applymap(lambda x: effectnum(x, n))
    return df

def PT_AACC_fileread(files,reportinfo,Digits):

    for file in files:

        # 读取CSV文件并筛选指定列
        df = pd.read_csv(file, skiprows=2,usecols=select_columns)

        # 修改列名，删除 '-N_target' 字段
        df.columns = [rename_column(col) for col in df.columns]

        # 针对每一列的值，取有效位数
        df = apply_effectnum(df, Digits)

        data = {}
        for column in df.columns[1:]:
            compound_data = {}
            compound_data['lower_limit'] = df.iloc[0][column]
            compound_data['upper_limit'] = df.iloc[1][column]
            compound_data['samples'] = df[['Sample Name', column]].iloc[2:]

            if 'AA' in column:
                compound_data['samples'] = compound_data['samples'][~compound_data['samples']['Sample Name'].str.contains('AC')]
                data[column.split('AA')[0]] = compound_data
            else:
                compound_data['samples'] = compound_data['samples'][~compound_data['samples']['Sample Name'].str.contains('AA')]
                data[column.split('AC')[0]] = compound_data
            
        PT_num = len(compound_data['samples'])

        PT_dict = {key: value['samples'] for key, value in data.items()}
        PT_dict = {key: value.values.tolist() for key, value in PT_dict.items()}
        ic(PT_dict)

    return {'data': data,'PT_num': PT_num,'PT_dict': PT_dict}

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
    for merged_cell in merged_cells:
        min_col = merged_cell.min_col - 1
        max_col = merged_cell.max_col - 1
        min_row = merged_cell.min_row - 1
        max_row = merged_cell.max_row - 1
        
        merged_value = df.columns[min_col]
        
        for col in range(min_col, max_col + 1):
            current_value = df.iat[1, col]
            df.iat[1, col] = f"{merged_value}_{current_value}".strip('_')

    return df

def KeepSamplesForReview_VLCFA_fileread(files,reportinfo,Digits):
    mergedf = pd.DataFrame()
    for file in files:
        df = read_and_process_excel(file)
        ic(df)
        mergedf = pd.concat([mergedf, df], ignore_index=True)

    filtered_rows = mergedf[mergedf.apply(lambda row: row.astype(str).str.contains('PT').any(), axis=1)]

    # 筛选包含 '最终浓度' 关键词的列
    final_concentration_columns = [col for col in mergedf.columns if '最终浓度' in col or '样品_名称' in col]
    
    # 筛选对应的列
    filtered_df = filtered_rows[final_concentration_columns]
    ic(filtered_df)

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

    PT_num = len(df)
    templates = 2

    # 转换为指定格式的字典
    PT_dict = {}
    percentage = '± 10.0 %'

    for col in df.columns[1:]:
        PT_dict[col] = [[row['Sample Name'], row[col], percentage] for _, row in df.iterrows()]
    
    ic(PT_dict)

    return {"PT_dict": PT_dict, "PT_num": PT_num, "templates": templates}

def KeepSamplesForReview_RBC_fileread(files,reportinfo,Digits):
    mergedf = pd.DataFrame()

    for file in files:
        df = pd.read_excel(file)
        

        # 过滤列名包含指定关键词的列
        filtered_columns = [col for col in df.columns if 'PT' in col or '化合物方法' in col]
        df = df[filtered_columns]

        # 删除第一行
        df = df.drop(index=0)
        
        # 行列转置
        df_transposed = df.transpose()

        # 使用转置后的第一行作为列名，并删除第一行
        df_transposed.columns = df_transposed.iloc[0]
        df_transposed = df_transposed.drop(df_transposed.index[0])
        
        mergedf = pd.concat([mergedf, df_transposed])
    
    df = mergedf
    # 将列索引的名称转换为数据框的第一列
    df = df.rename_axis('Sample Name', axis=1).reset_index()
    df = df.rename(columns={'index': 'Sample Name'})

    # 仅对除第一列以外的列应用 effectnum
    df.iloc[:, 1:] = df.iloc[:, 1:].applymap(lambda x: effectnum(x, Digits))

    # 确保所有值都可以转换为 Decimal
    for col in df.columns[1:]:
        df[col] = pd.to_numeric(df[col], errors='coerce')
    
    df['Row_Sum'] = df.iloc[:, 1:].sum(axis=1)

    # 新增两列，分别计算'A'和'B'的商，以及'B'和'C'的商，并保留两位小数
    df['C20:5n3_Ratio'] = df.apply(lambda row: float_newround(row['C20:5n3'] / row['Row_Sum']*100, 2), axis=1)
    df['C22:6n3_Ratio'] = df.apply(lambda row: float_newround(row['C22:6n3'] / row['Row_Sum']*100, 2), axis=1)

    df['Omega-3指数'] = df.apply(lambda row: float_newround(row['C20:5n3_Ratio'] + row['C22:6n3_Ratio'], 2), axis=1)

    df = df[['Sample Name','Omega-3指数']]
    df.columns.name = None

    PT_num = len(df)
    templates = 2

    # 转换为指定格式的字典
    PT_dict = {}
    percentage = '± 10.0 %'

    for col in df.columns[1:]:
        PT_dict[col] = [[row['Sample Name'], row[col], percentage] for _, row in df.iterrows()]
    
    ic(PT_dict)
    
    return {"PT_dict": PT_dict, "PT_num": PT_num, "templates": templates}

def Recyclefileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList):

    # 后台数据抓取（最小样本数，最大允许CV,PT化合物名称,有效位数,单位）Reclist
    lowvalue = AdminInfo_dict["Recycle_Min"]
    upvalue = AdminInfo_dict["Recycle_Max"]

    # 后台管理系统-各项目参数设置-PT指标设置里找到是否设置了每个化合物的单位
    PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
    PTnorm = PTAccept_Dict['norm']

    #  第二步:开始文件读取

    '''
    数据读取完毕后,需要生成一个字典Recycle_enddict,数据格式如下：
        {'待测物质1':{'sam1': [1.08, 0.44, 0.7, 1.12, 0.72, 0.76, 0.74, 1.01, 0.96, 1.23, 1.28, 0.85], 
        'sam2': [7.57, 8.33, 9.05, 13.69, 14.45, 13.36, 20.06, 19.24, 19.97, 30.72, 31.01, 30.64], 
        'sam3': [6.3, 6.48, 6.4, 9.68, 10.13, 10.52,12.24, 13.37, 14.89, 19.76, 20.77, 20.63]},
        '待测物质2':{'sam1': [1.08, 0.44, 0.7, 1.12, 0.72, 0.76, 0.74, 1.01, 0.96, 1.23, 1.28, 0.85], 
        'sam2': [7.57, 8.33, 9.05, 13.69, 14.45, 13.36, 20.06, 19.24, 19.97, 30.72, 31.01, 30.64], 
        'sam3': [6.3, 6.48, 6.4, 9.68, 10.13, 10.52, 12.24, 13.37, 14.89, 19.76, 20.77, 20.63]} }
    '''

    # 1 抓取加标回收率加标数据

    # 头部定义相关需要提取生成的结果
    Rec_dict = {}  # 加标数据字典

    for file in files:
        if file.name == "加标回收率-加标数据.csv":
            # 读取csv文件
            file.seek(0)  # 此网址查找到的答案:https://www.jianshu.com/p/0d15ed85df2b
            # print(chardet.detect(file.read()))["encoding"]
            try:
                file_data = file.read().decode('utf-8')
            except:
                file_data = file.read().decode('GB2312')
            lines = file_data.split('\r\n')
            for i in range(len(lines)):
                if len(lines[i]) != 0:
                    # 以逗号分隔字符串,但忽略双引号内的逗号
                    lines[i] = re.split(r',\s*(?![^"]*\"\,)', lines[i])
                    # lines[i]=lines[i].split(',') # 按逗号分隔后把每一行都变成一个列表
                else:
                    lines[i] = re.split(r',\s*(?![^"]*\"\,)', lines[i])
                    del lines[i]  # 最后一行如为空行，则删除该元素
                    
            for i in range(len(Reclist)):
                middle_list = []  # 每个本底的加标数据列表
                for j in range(len(lines)):
                    if Reclist[i] in lines[j][0]:
                        middle_list.extend([lines[j][1], lines[j][2], lines[j][3]])

                Rec_dict[Reclist[i]] = middle_list

    # 2 抓取加标回收率原始数据

    # 头部定义相关需要提取生成的结果
    Recycle_enddict_show = {}  # 加班回收率最终字典(展示数据用,如用户上传了加标数据的文件,需要添加加标数据)
    # 加班回收率最终字典(保存数据用,如用户上传了加标数据的文件,不需要添加加标数据,在验证界面点击保存按钮后需要用到此字典)
    Recycle_enddict_savedata = {}

    for file in files:
        if file.name != "加标回收率-加标数据.csv":
            if InstrumentPlatform == "液质":
                if InstrumentFactory == "Agilent":
                    # 1 读取csv文件（Agilent）
                    # 此网址查找到的答案:https://www.jianshu.com/p/0d15ed85df2b
                    csv_file = file.seek(0)
                    file_data = file.read().decode('utf-8')
                    lines = file_data.split('\r\n')
                    for i in range(len(lines)):
                        if len(lines[i]) != 0:
                            # 以逗号分隔字符串,但忽略双引号内的逗号
                            lines[i] = re.split(r',\s*(?![^"]*\"\,)', lines[i])
                            # lines[i]=lines[i].split(',') # 按逗号分隔后把每一行都变成一个列表
                        else:
                            lines[i] = re.split(r',\s*(?![^"]*\"\,)', lines[i])
                            del lines[i]  # 最后一行如为空行，则删除该元素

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
                        nameindex = 0  # 实验号索引
                        concindex = []  # 浓度索引列表（可能不止一个化合物，因此需要把索引放在一个列表里）
                        for j in range(len(lines[1])):  # 从第二行开始
                            if lines[1][j] == "Name":
                                nameindex = j
                            elif lines[1][j] == "Final Conc.":
                                concindex.append(j)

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
                            concindex=[concindex[i] for i in range(len(concindex)) if(i not in dxindex)]
                        else:
                            pass

                    else:
                        # 从第一行确定化合物名称(含有"-Q Results"),并添加进入化合物列表
                        norm = []  # 化合物列表
                        for j in range(len(lines[0])):  # 从第一行开始
                            if "-Q Results" in lines[0][j]:
                                # 若原始字符串中含有','，切割完后首位会多出一个'"',需去除
                                if lines[0][j].split("-Q")[0][0] != '"':
                                    norm.append(lines[0][j].split("-Q")[0])
                                else:
                                    norm.append(lines[0][j].split("-Q")[0][1:])

                        # 从第二行确定实验号（Sample Name）,浓度（Exp. Conc.）的索引
                        nameindex = 0  # 实验号索引
                        concindex = []  # 浓度索引列表（可能不止一个化合物，因此需要把索引放在一个列表里）
                        for j in range(len(lines[1])):  # 从第二行开始
                            if lines[1][j] == "Name":
                                nameindex = j
                            elif lines[1][j] == "Calc. Conc.":
                                concindex.append(j)

                    # 未规范设置表格列名
                    if concindex == 0:
                        error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                        return {"error_message": error_message}

                    # 确定本底(含有"RecB")和加标后样本(含有"Rec"同时不含有"B")
                    RecBlist = []  # 本底列表,长度/3即为本底数
                    Reclist = []  # 加标后样本
                    for i in range(len(lines)):  # 循环原始数据中的每一行,并避免重复添加
                        # 加标回收率本底实验号命名“RecB-1-1”
                        if "RecB" in lines[i][nameindex][0:6] and lines[i][nameindex][0:6] not in RecBlist:
                            RecBlist.append(lines[i][nameindex][0:6])
                        # 加标后样本实验号命名“Rec-1-L-1”
                        elif "Rec" in lines[i][nameindex][0:5] and "B" not in lines[i][nameindex][0:5] and lines[i][nameindex][0:5] not in Reclist:
                            Reclist.append(lines[i][nameindex][0:5])   

                    # 匹配原始数据中与加标回收相关的行
                    for k in range(len(norm)):

                        Recycle_enddict_show[norm[k]] = {}  # 数据展示字典
                        Recycle_enddict_savedata[norm[k]] = {}  # 数据保存字典

                        for j in range(len(RecBlist)):  # 本底列表
                            RecB_conc = []  # 本底浓度列表
                            low = []  # 本底加标后低浓度列表
                            median = []  # 本底加标后中浓度列表
                            high = []  # 本底加标后高浓度列表
                            for i in range(len(lines)):  # 循环原始数据中的每一行
                                if RecBlist[j] in lines[i][nameindex]:
                                    RecB_conc.append(effectnum(lines[i][concindex[k]], DigitsList[k]))
                                elif "L" in lines[i][nameindex] and Reclist[j] in lines[i][nameindex]:
                                    low.append(effectnum(lines[i][concindex[k]], DigitsList[k]))
                                elif "M" in lines[i][nameindex] and Reclist[j] in lines[i][nameindex]:
                                    median.append(effectnum(lines[i][concindex[k]], DigitsList[k]))
                                elif "H" in lines[i][nameindex] and Reclist[j] in lines[i][nameindex]:
                                    high.append(effectnum(lines[i][concindex[k]], DigitsList[k]))

                            Recycle_enddict_show[norm[k]][RecBlist[j]] = []
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(RecB_conc)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(low)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(median)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(high)

                            if Rec_dict != {}:
                                Recycle_enddict_show[norm[k]][RecBlist[j]].extend(Rec_dict[Reclist[j]])
                            else:
                                Recycle_enddict_show[norm[k]][RecBlist[j]].extend(["", "", "", "", "", "", "", "", ""])

                            # 数据保存字典
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]] = []
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(RecB_conc)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(low)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(median)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(high)

                elif InstrumentFactory == "Waters":
                    # 内标标识
                    ISlist = ["D3", "D4", "D5", "D6", "D7", "D8", "dx", "d4", "d8"]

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

                    nameindex = 0
                    concindex = 0
                    # 第一个化合物表格确定samplename和浓度所在列，norm_row[0]为第一个化合物所在行，+2是该化合物表格位于该化合物所在行的下两行
                    for i in range(len(file_data.row_values(norm_row[0]+2))):
                        if file_data.row_values(norm_row[0]+2)[i] == "ID":
                            nameindex = i
                        elif "nmol/L" in file_data.row_values(norm_row[0]+2)[i]:
                            concindex = i

                    # 未规范设置表格列名
                    if nameindex == 0 or concindex == 0:
                        error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                        return {"error_message": error_message}

                    # 确定本底(含有"RecB")和加标后样本(含有"Rec"同时不含有"B")
                    RecBlist = []  # 本底列表,长度/3即为本底数
                    Reclist = []  # 加标后样本
                    if len(norm) == 1:  # 如果只有一个化合物,则循环第一个化合物所在行到最后一行
                        for i in range(norm_row[0], nrows):
                            if "RecB" in file_data.row_values(i)[nameindex][0:6] and file_data.row_values(i)[nameindex][0:6] not in RecBlist:
                                RecBlist.append(file_data.row_values(i)[nameindex][0:6])
                            # 加标后样本实验号命名“Rec-1-L-1”
                            elif "Rec" in file_data.row_values(i)[nameindex][0:5] and "B" not in file_data.row_values(i)[nameindex][0:5] and file_data.row_values(i)[nameindex][0:5] not in Reclist:
                                Reclist.append(file_data.row_values(i)[nameindex][0:5])  
                    else:  # 如果有多个化合物,则循环第一个化合物所在行到第二个化合物所在行
                        for i in range(norm_row[0], norm_row[1]):
                            if "RecB" in file_data.row_values(i)[nameindex][0:6] and file_data.row_values(i)[nameindex][0:6] not in RecBlist:
                                RecBlist.append(file_data.row_values(i)[nameindex][0:6])
                            # 加标后样本实验号命名“Rec-1-L-1”
                            elif "Rec" in file_data.row_values(i)[nameindex][0:5] and "B" not in file_data.row_values(i)[nameindex][0:5] and file_data.row_values(i)[nameindex][0:5] not in Reclist:
                                Reclist.append(file_data.row_values(i)[nameindex][0:5])  

                    for k in range(len(norm)):

                        Recycle_enddict_show[norm[k]] = {}  # 数据展示字典
                        Recycle_enddict_savedata[norm[k]] = {}  # 数据保存字典

                        for j in range(len(RecBlist)):  # 本底列表
                            RecB_conc = []  # 本底浓度列表
                            low = []  # 本底加标后低浓度列表
                            median = []  # 本底加标后中浓度列表
                            high = []  # 本底加标后高浓度列表
                            if k < len(norm)-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                                for i in range(norm_row[k], norm_row[k+1]):
                                    # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                                    if RecBlist[j] in file_data.row_values(i)[nameindex]:
                                        RecB_conc.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                                    elif "L" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                        low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                                    elif "M" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                        median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                                    elif "H" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                        high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                            else:
                                for i in range(norm_row[k], nrows):
                                    # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                                    if RecBlist[j] in file_data.row_values(i)[nameindex]:
                                        RecB_conc.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                                    elif "L" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                        low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                                    elif "M" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                        median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                                    elif "H" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                        high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))

                            # 数据展示字典
                            Recycle_enddict_show[norm[k]][RecBlist[j]] = []
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(RecB_conc)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(low)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(median)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(high)

                            if Rec_dict != {}:
                                Recycle_enddict_show[norm[k]][RecBlist[j]].extend(Rec_dict[Reclist[j]])
                            else:
                                Recycle_enddict_show[norm[k]][RecBlist[j]].extend(["", "", "", "", "", "", "", "", ""])

                            # 数据保存字典
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]] = []
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(RecB_conc)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(low)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(median)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(high)

                elif InstrumentFactory == "Thermo":
                    data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                    norm = []  # Thermo的原始数据格式为一个化合物一个sheet,获取每个sheet的名字,即为化合物名称
                    sheetindex = []  # 需要的化合物所在sheet索引列表
                    for index in range(len(data.sheet_names())):
                        norm.append(data.sheet_names()[index].split("Sheet1")[1])
                        sheetindex.append(index)

                    # 循环读取每个sheet工作表,即为每个化合物的表
                    for index in range(len(sheetindex)):
                        file_data = data.sheets()[sheetindex[index]]
                        nrows = file_data.nrows
                        ncols = file_data.ncols

                        # 第一行确定samplename和浓度所在列
                        nameindex = 0
                        concindex = 0
                        for i in range(len(file_data.row_values(8))):
                            if file_data.row_values(8)[i] == "Raw File Name":
                                nameindex = i
                            elif file_data.row_values(8)[i] == "Calculated Amount":
                                concindex = i

                        # 未规范设置表格列名
                        if concindex == 0:
                            error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                            return {"error_message": error_message}

                        # 确定本底(含有"RecB")和加标后样本(含有"Rec"同时不含有"B")
                        RecBlist = []  # 本底列表,长度/3即为本底数
                        Reclist = []  # 加标后样本
                        for i in range(nrows):
                            if "RecB" in file_data.row_values(i)[nameindex][0:6] and file_data.row_values(i)[nameindex][0:6] not in RecBlist:
                                RecBlist.append(file_data.row_values(i)[nameindex][0:6])
                            # 加标后样本实验号命名“Rec-1-L-1”
                            elif "Rec" in file_data.row_values(i)[nameindex][0:5] and "B" not in file_data.row_values(i)[nameindex][0:5] and file_data.row_values(i)[nameindex][0:5] not in Reclist:
                                Reclist.append(file_data.row_values(i)[nameindex][0:5])  
                        
                        # 匹配原始数据中与加标回收相关的行
                        Recycle_enddict_show[norm[index]] = {}  # 数据展示字典
                        Recycle_enddict_savedata[norm[index]] = {}  # 数据保存字典

                        for j in range(len(RecBlist)):  # 本底列表
                            RecB_conc = []  # 本底浓度列表
                            low = []  # 本底加标后低浓度列表
                            median = []  # 本底加标后中浓度列表
                            high = []  # 本底加标后高浓度列表
                            for i in range(nrows):
                                # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                                if RecBlist[j] in file_data.row_values(i)[nameindex]:
                                    RecB_conc.append(effectnum(file_data.row_values(i)[concindex], DigitsList[index]))
                                elif "L" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                    low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[index]))
                                elif "M" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                    median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[index]))
                                elif "H" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                    high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[index]))

                            # 数据展示字典
                            Recycle_enddict_show[norm[index]][RecBlist[j]] = []
                            Recycle_enddict_show[norm[index]][RecBlist[j]].extend(RecB_conc)
                            Recycle_enddict_show[norm[index]][RecBlist[j]].extend(low)
                            Recycle_enddict_show[norm[index]][RecBlist[j]].extend(median)
                            Recycle_enddict_show[norm[index]][RecBlist[j]].extend(high)

                            if Rec_dict != {}:
                                Recycle_enddict_show[norm[index]][RecBlist[j]].extend(Rec_dict[Reclist[j]])
                            else:
                                Recycle_enddict_show[norm[index]][RecBlist[j]].extend(["", "", "", "", "", "", "", "", ""])

                            # 数据保存字典
                            Recycle_enddict_savedata[norm[index]][RecBlist[j]] = []
                            Recycle_enddict_savedata[norm[index]][RecBlist[j]].extend(RecB_conc)
                            Recycle_enddict_savedata[norm[index]][RecBlist[j]].extend(low)
                            Recycle_enddict_savedata[norm[index]][RecBlist[j]].extend(median)
                            Recycle_enddict_savedata[norm[index]][RecBlist[j]].extend(high)

                elif InstrumentFactory == "岛津":
                    content,nameindex,concindex,norm,filtered_row = shimadzu(file)

                    # 确定本底(含有"RecB")和加标后样本(含有"Rec"同时不含有"B")
                    RecBlist = []  # 本底列表,长度/3即为本底数
                    Reclist = []  # 加标后样本

                    # 处理每个有效化合物
                    start = filtered_row[0][0] + 1  # 数据开始行，从化合物名称下一行开始
                    end = filtered_row[0][1]        # 结束行，直到下一个化合物的开始

                    for i in range(start, end):
                        if len(content[i]) > nameindex:
                            sample_id = content[i][nameindex]
                            if "RecB" in sample_id[0:6] and sample_id[0:6] not in RecBlist:
                                RecBlist.append(sample_id[0:6])
                            # 加标后样本实验号命名“Rec-1-L-1”
                            elif "Rec" in sample_id[0:5] and "B" not in sample_id[0:5] and sample_id[0:5] not in Reclist:
                                Reclist.append(sample_id[0:5])  
                        
                    # 匹配原始数据中与加标回收相关的行
                    for k in range(len(norm)):
                        Recycle_enddict_show[norm[k]] = {}  # 数据展示字典
                        Recycle_enddict_savedata[norm[k]] = {}  # 数据保存字典

                        # 处理每个有效化合物
                        start = filtered_row[k][0] + 1  # 数据开始行，从化合物名称下一行开始
                        end = filtered_row[k][1]        # 结束行，直到下一个化合物的开始

                        for j in range(len(RecBlist)):  # 本底列表
                            RecB_conc = []  # 本底浓度列表
                            low = []  # 本底加标后低浓度列表
                            median = []  # 本底加标后中浓度列表
                            high = []  # 本底加标后高浓度列表

                            for i in range(start, end):
                                if len(content[i]) > nameindex:
                                    sample_id = content[i][nameindex]
                                    # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                                    if RecBlist[j] in sample_id:
                                        RecB_conc.append(effectnum(content[i][concindex], DigitsList[k]))
                                    elif "L" in sample_id and Reclist[j] in sample_id:
                                        low.append(effectnum(content[i][concindex], DigitsList[k]))
                                    elif "M" in sample_id and Reclist[j] in sample_id:
                                        median.append(effectnum(content[i][concindex], DigitsList[k]))
                                    elif "H" in sample_id and Reclist[j] in sample_id:
                                        high.append(effectnum(content[i][concindex], DigitsList[k]))

                            # 数据展示字典
                            Recycle_enddict_show[norm[k]][RecBlist[j]] = []
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(RecB_conc)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(low)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(median)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(high)

                            if Rec_dict != {}:
                                Recycle_enddict_show[norm[k]][RecBlist[j]].extend(Rec_dict[Reclist[j]])
                            else:
                                Recycle_enddict_show[norm[k]][RecBlist[j]].extend(["", "", "", "", "", "", "", "", ""])

                            # 数据保存字典
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]] = []
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(RecB_conc)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(low)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(median)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(high)

                elif InstrumentFactory == "AB":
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

                    ic(tableindex)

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

                        nameindex = 0
                        concindex = 0  # 浓度索引，AB的数据格式决定每个化合物的浓度所在列一定是同一列

                        # 读取表格的第一行的单元格,判断实验号和浓度索引
                        for i in range(len(rowdatagatherlist[0])):
                            if rowdatagatherlist[0][i] == "Sample Name":
                                nameindex = i
                            elif "Calculated Conc" in rowdatagatherlist[0][i]:
                                concindex = i

                        # 确定本底(含有"RecB")和加标后样本(含有"Rec"同时不含有"B")
                        RecBlist = []  # 本底列表,长度/3即为本底数
                        Reclist = []  # 加标后样本
                        for i in range(len(rowdatagatherlist)):  # 循环原始数据中的每一行,并避免重复添加
                            # 本底实验号命名“RecB-1-1”
                            if "RecB" in rowdatagatherlist[i][nameindex][0:6] and rowdatagatherlist[i][nameindex][0:6] not in RecBlist:
                                RecBlist.append(rowdatagatherlist[i][nameindex][0:6])
                            # 加标后样本实验号命名“Rec-1-L-1”
                            elif "Rec" in rowdatagatherlist[i][nameindex][0:5] and "B" not in rowdatagatherlist[i][nameindex][0:5] and rowdatagatherlist[i][nameindex][0:5] not in Reclist:
                                Reclist.append(rowdatagatherlist[i][nameindex][0:5])   
                        
                        # 血清游离甲状腺素和游离三碘甲状腺原氨酸只有一个本底，为特殊情况
                        if Project == '血清游离甲状腺素和游离三碘甲状腺原氨酸' or Project == '血清游离睾酮':
                            RecBlist = ['RecB-1']

                        Recycle_enddict_show[norm[k]] = {}  # 数据展示字典
                        Recycle_enddict_savedata[norm[k]] = {}  # 数据保存字典

                        for j in range(len(RecBlist)):  # 本底列表
                            if Project == '血清游离甲状腺素和游离三碘甲状腺原氨酸' or Project == '血清游离睾酮':
                                RecB_conc = ['0','0','0']  # 本底浓度列表
                            else:
                                RecB_conc = []  # 本底浓度列表

                            low = []  # 本底加标后低浓度列表
                            median = []  # 本底加标后中浓度列表
                            high = []  # 本底加标后高浓度列表
                            for i in range(len(rowdatagatherlist)):  # 循环原始数据中的每一行
                                if RecBlist[j] in rowdatagatherlist[i][nameindex]:
                                    if DetectionPlatform=="治疗药物检测平台":
                                        RecB_conc.append("0")
                                    else:
                                        try:
                                            RecB_conc.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                                        except:
                                            RecB_conc.append("0")
                                elif "L" in rowdatagatherlist[i][nameindex] and Reclist[j] in rowdatagatherlist[i][nameindex]:
                                    try:
                                        RecB_conc.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                                    except:
                                        RecB_conc.append("0")
                                elif "M" in rowdatagatherlist[i][nameindex] and Reclist[j] in rowdatagatherlist[i][nameindex]:
                                    try:
                                        RecB_conc.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                                    except:
                                        RecB_conc.append("0")
                                elif "H" in rowdatagatherlist[i][nameindex] and Reclist[j] in rowdatagatherlist[i][nameindex]:
                                    try:
                                        RecB_conc.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                                    except:
                                        RecB_conc.append("0")

                            # 数据展示字典
                            Recycle_enddict_show[norm[k]][RecBlist[j]] = []
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(RecB_conc)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(low)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(median)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(high)

                            if Rec_dict != {}:
                                Recycle_enddict_show[norm[k]][RecBlist[j]].extend(Rec_dict[Reclist[j]])
                            else:
                                Recycle_enddict_show[norm[k]][RecBlist[j]].extend(["", "", "", "", "", "", "", "", ""])

                            # 数据保存字典
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]] = []
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(RecB_conc)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(low)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(median)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(high)
    

            elif InstrumentPlatform == "液相":
                if InstrumentFactory == "Agilent":
                    data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                    file_data = data.sheets()[0]
                    nrows = file_data.nrows
                    ncols = file_data.ncols

                    norm = []  # 化合物列表
                    norm_row = []  # 化合物所在行
                    for j in range(nrows):
                        # 如果某一行的第一个元素为“化合物”，则添加第三个元素进入化合物列表
                        if file_data.row_values(j)[0] == "化合物:":
                            norm.append(file_data.row_values(j)[2])
                            norm_row.append(j)

                    nameindex = 0
                    concindex = 0
                    # 第一个化合物表格确定samplename和浓度所在列，norm_row[0]为第一个化合物所在行，+1是该化合物表格位于该化合物所在行的下两行
                    for i in range(len(file_data.row_values(norm_row[0]+1))):
                        if file_data.row_values(norm_row[0]+1)[i] == "样品名称":
                            nameindex = i
                        elif "含量" in file_data.row_values(norm_row[0]+1)[i]:
                            concindex = i

                    # 未规范设置表格列名
                    if nameindex == 0 or concindex == 0:
                        error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                        return {"error_message": error_message}

                    # 确定本底(含有"RecB")和加标后样本(含有"Rec"同时不含有"B")
                    RecBlist = []  # 本底列表,长度/3即为本底数
                    Reclist = []  # 加标后样本
                    if len(norm) == 1:  # 如果只有一个化合物,则循环第一个化合物所在行到最后一行
                        for i in range(norm_row[0], nrows):
                            if "RecB" in file_data.row_values(i)[nameindex][0:6] and file_data.row_values(i)[nameindex][0:6] not in RecBlist:
                                RecBlist.append(file_data.row_values(i)[nameindex][0:6])
                            # 加标后样本实验号命名“Rec-1-L-1”
                            elif "Rec" in file_data.row_values(i)[nameindex][0:5] and "B" not in file_data.row_values(i)[nameindex][0:5] and file_data.row_values(i)[nameindex][0:5] not in Reclist:
                                Reclist.append(file_data.row_values(i)[nameindex][0:5])  
                    else:  # 如果有多个化合物,则循环第一个化合物所在行到第二个化合物所在行
                        for i in range(norm_row[0], norm_row[1]):
                            if "RecB" in file_data.row_values(i)[nameindex][0:6] and file_data.row_values(i)[nameindex][0:6] not in RecBlist:
                                RecBlist.append(file_data.row_values(i)[nameindex][0:6])
                            # 加标后样本实验号命名“Rec-1-L-1”
                            elif "Rec" in file_data.row_values(i)[nameindex][0:5] and "B" not in file_data.row_values(i)[nameindex][0:5] and file_data.row_values(i)[nameindex][0:5] not in Reclist:
                                Reclist.append(file_data.row_values(i)[nameindex][0:5])  

                    # 匹配原始数据中与加标回收相关的行
                    for k in range(len(norm)):

                        Recycle_enddict_show[norm[k]] = {}  # 数据展示字典
                        Recycle_enddict_savedata[norm[k]] = {}  # 数据保存字典

                        for j in range(len(RecBlist)):  # 本底列表
                            RecB_conc = []  # 本底浓度列表
                            low = []  # 本底加标后低浓度列表
                            median = []  # 本底加标后中浓度列表
                            high = []  # 本底加标后高浓度列表
                            if k < len(norm)-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                                for i in range(norm_row[k], norm_row[k+1]):
                                    if 'VAE' in Project:
                                        
                                        # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                                        if RecBlist[j] in file_data.row_values(i)[nameindex]:
                                            FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                            Result = float(FrontResult)
                                            RecB_conc.append(effectnum(Result, DigitsList[k]))
                                        elif "L" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                            FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                            Result = float(FrontResult)
                                            low.append(effectnum(Result, DigitsList[k]))
                                        elif "M" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                            FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                            Result = float(FrontResult)
                                            median.append(effectnum(Result, DigitsList[k]))
                                        elif "H" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                            FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                            Result = float(FrontResult)
                                            high.append(effectnum(Result, DigitsList[k]))
                                    else:
                                        if RecBlist[j] in file_data.row_values(i)[nameindex]:
                                            Result = float(file_data.row_values(i)[concindex])
                                            RecB_conc.append(effectnum(Result, DigitsList[k]))
                                        elif "L" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                            Result = float(file_data.row_values(i)[concindex])
                                            low.append(effectnum(Result, DigitsList[k]))
                                        elif "M" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                            Result = float(file_data.row_values(i)[concindex])
                                            median.append(effectnum(Result, DigitsList[k]))
                                        elif "H" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                            Result = float(file_data.row_values(i)[concindex])
                                            high.append(effectnum(Result, DigitsList[k]))
                            else:
                                for i in range(norm_row[k], nrows):
                                    if 'VAE' in Project:
                                        
                                        # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                                        if RecBlist[j] in file_data.row_values(i)[nameindex]:
                                            FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                            Result = float(FrontResult)
                                            RecB_conc.append(effectnum(Result, DigitsList[k]))
                                        elif "L" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                            FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                            Result = float(FrontResult)
                                            low.append(effectnum(Result, DigitsList[k]))
                                        elif "M" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                            FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                            Result = float(FrontResult)
                                            median.append(effectnum(Result, DigitsList[k]))
                                        elif "H" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                            FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                            Result = float(FrontResult)
                                            high.append(effectnum(Result, DigitsList[k]))
                                    else:
                                        if RecBlist[j] in file_data.row_values(i)[nameindex]:
                                            Result = float(file_data.row_values(i)[concindex])
                                            RecB_conc.append(effectnum(Result, DigitsList[k]))
                                        elif "L" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                            Result = float(file_data.row_values(i)[concindex])
                                            low.append(effectnum(Result, DigitsList[k]))
                                        elif "M" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                            Result = float(file_data.row_values(i)[concindex])
                                            median.append(effectnum(Result, DigitsList[k]))
                                        elif "H" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                            Result = float(file_data.row_values(i)[concindex])
                                            high.append(effectnum(Result, DigitsList[k]))

                            # 数据展示字典
                            Recycle_enddict_show[norm[k]][RecBlist[j]] = []
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(RecB_conc)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(low)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(median)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(high)

                            if Rec_dict != {}:
                                Recycle_enddict_show[norm[k]][RecBlist[j]].extend(Rec_dict[Reclist[j]])
                            else:
                                Recycle_enddict_show[norm[k]][RecBlist[j]].extend(["", "", "", "", "", "", "", "", ""])

                            # 数据保存字典
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]] = []
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(RecB_conc)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(low)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(median)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(high)

            elif InstrumentPlatform == "ICP-MS":
                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                file.seek(0, 0)  # 循环读取同一个文件两遍，需加此句代码移动文件读取指针到开头，否则会报错
                file_data = data.sheets()[0]
                nrows = file_data.nrows
                ncols = file_data.ncols

                # 从第一行确定化合物名称
                norm = []

                if PTnorm==[]:
                    error_message = "ICP-MS平台需先在后台管理系统中设置本项目的化合物名称，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                # 从第一行确定化合物名称
                for j in range(ncols):
                    for i in PTnorm:
                        if i in file_data.row_values(0)[j] and i not in norm:
                            norm.append(i)

                # 从第二行确定实验号和化合物浓度索引
                nameindex = 0  # 实验号索引
                concindex = []  # 浓度索引
                for j in range(ncols):
                    if file_data.row_values(1)[j] == "样品名称" or file_data.row_values(1)[j] == "Data File":
                        nameindex = j
                    elif "浓度 [" in file_data.row_values(1)[j] or "Conc. [" in file_data.row_values(1)[j]:
                        concindex.append(j)

                # 未规范设置表格列名
                if nameindex == 0 or concindex == []:
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                # 确定本底(含有"RecB")和加标后样本(含有"Rec"同时不含有"B")
                RecBlist = []  # 本底列表,长度/3即为本底数
                Reclist = []  # 加标后样本
                for i in range(nrows):
                    if "RecB" in file_data.row_values(i)[nameindex][0:6] and file_data.row_values(i)[nameindex][0:6] not in RecBlist:
                        RecBlist.append(file_data.row_values(i)[nameindex][0:6])
                    # 加标后样本实验号命名“Rec-1-L-1”
                    elif "Rec" in file_data.row_values(i)[nameindex][0:5] and "B" not in file_data.row_values(i)[nameindex][0:5] and file_data.row_values(i)[nameindex][0:5] not in Reclist:
                        Reclist.append(file_data.row_values(i)[nameindex][0:5])  

                for k in range(len(norm)):

                    Recycle_enddict_show[norm[k]] = {}  # 数据展示字典
                    Recycle_enddict_savedata[norm[k]] = {}  # 数据保存字典
                
                    for j in range(len(RecBlist)):  # 本底列表
                        RecB_conc = []  # 本底浓度列表
                        low = []  # 本底加标后低浓度列表
                        median = []  # 本底加标后中浓度列表
                        high = []  # 本底加标后高浓度列表
                        for i in range(nrows):
                            # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                            if RecBlist[j] in file_data.row_values(i)[nameindex]:
                                RecB_conc.append(effectnum(file_data.row_values(i)[concindex[k]], DigitsList[k]))
                            elif "L" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                low.append(effectnum(file_data.row_values(i)[concindex[k]], DigitsList[k]))
                            elif "M" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                median.append(effectnum(file_data.row_values(i)[concindex[k]], DigitsList[k]))
                            elif "H" in file_data.row_values(i)[nameindex] and Reclist[j] in file_data.row_values(i)[nameindex]:
                                high.append(effectnum(file_data.row_values(i)[concindex[k]], DigitsList[k]))

                        # 数据展示字典
                        Recycle_enddict_show[norm[k]][RecBlist[j]] = []
                        Recycle_enddict_show[norm[k]][RecBlist[j]].extend(RecB_conc)
                        Recycle_enddict_show[norm[k]][RecBlist[j]].extend(low)
                        Recycle_enddict_show[norm[k]][RecBlist[j]].extend(median)
                        Recycle_enddict_show[norm[k]][RecBlist[j]].extend(high)

                        if Rec_dict != {}:
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(Rec_dict[Reclist[j]])
                        else:
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(["", "", "", "", "", "", "", "", ""])

                        # 数据保存字典
                        Recycle_enddict_savedata[norm[k]][RecBlist[j]] = []
                        Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(RecB_conc)
                        Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(low)
                        Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(median)
                        Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(high)

    print(Recycle_enddict_show)
    return {"Recycle_enddict_show": Recycle_enddict_show, "Recycle_enddict_savedata": Recycle_enddict_savedata, "lowvalue": lowvalue, "upvalue": upvalue}


def Recyclefileread_new(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList):
    # 后台数据抓取（最小样本数，最大允许CV,PT化合物名称,有效位数,单位）
    lowvalue = AdminInfo_dict["Recycle_Min"]
    upvalue = AdminInfo_dict["Recycle_Max"]

    # 后台管理系统-各项目参数设置-PT指标设置里找到是否设置了每个化合物的单位
    PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
    PTnorm = PTAccept_Dict['norm']

    # 1 抓取加标回收率加标数据

    # 头部定义相关需要提取生成的结果
    Rec_dict = {}  # 加标数据字典

    for file in files:
        if file.name == "加标回收率-加标数据.csv":
            # 读取csv文件
            file.seek(0)  # 此网址查找到的答案:https://www.jianshu.com/p/0d15ed85df2b
            # print(chardet.detect(file.read()))["encoding"]
            try:
                file_data = file.read().decode('utf-8')
            except:
                file_data = file.read().decode('GB2312')
            lines = file_data.split('\r\n')
            for i in range(len(lines)):
                if len(lines[i]) != 0:
                    # 以逗号分隔字符串,但忽略双引号内的逗号
                    lines[i] = re.split(r',\s*(?![^"]*\"\,)', lines[i])
                    # lines[i]=lines[i].split(',') # 按逗号分隔后把每一行都变成一个列表
                else:
                    lines[i] = re.split(r',\s*(?![^"]*\"\,)', lines[i])
                    del lines[i]  # 最后一行如为空行，则删除该元素
                    
            for i in range(len(Reclist)):
                middle_list = []  # 每个本底的加标数据列表
                for j in range(len(lines)):
                    if Reclist[i] in lines[j][0]:
                        middle_list.extend([lines[j][1], lines[j][2], lines[j][3]])

                Rec_dict[Reclist[i]] = middle_list
    
    # 2 抓取加标回收率原始数据

    # 头部定义相关需要提取生成的结果
    Recycle_enddict_show = {}  # 加班回收率最终字典(展示数据用,如用户上传了加标数据的文件,需要添加加标数据)
    # 加班回收率最终字典(保存数据用,如用户上传了加标数据的文件,不需要添加加标数据,在验证界面点击保存按钮后需要用到此字典)
    Recycle_enddict_savedata = {}

    for file in files:
        if file.name != "加标回收率-加标数据.csv":
            if InstrumentPlatform == "液质":
                if InstrumentFactory == "AB":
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

                    ic(tableindex)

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

                        nameindex = 0
                        concindex = 0  # 浓度索引，AB的数据格式决定每个化合物的浓度所在列一定是同一列

                        # 读取表格的第一行的单元格,判断实验号和浓度索引
                        for i in range(len(rowdatagatherlist[0])):
                            if rowdatagatherlist[0][i] == "Sample Name":
                                nameindex = i
                            elif "Calculated Conc" in rowdatagatherlist[0][i]:
                                concindex = i

                        RecBlist = ['RecB-1'] # 只有一个本底
                        Reclist = []  # 加标后样本
                        for i in range(len(rowdatagatherlist)):  # 循环原始数据中的每一行,并避免重复添加
                            # 加标后样本实验号命名“Rec-1-L-1”
                            if "Rec" in rowdatagatherlist[i][nameindex][0:5] and "B" not in rowdatagatherlist[i][nameindex][0:5] and rowdatagatherlist[i][nameindex][0:5] not in Reclist:
                                Reclist.append(rowdatagatherlist[i][nameindex][0:5])   
                        
                        Recycle_enddict_show[norm[k]] = {}  # 数据展示字典
                        Recycle_enddict_savedata[norm[k]] = {}  # 数据保存字典

                        for j in range(len(RecBlist)):  # 本底列表
                            RecB_conc = []  # 本底浓度列表

                            ll = []  # 本底加标后低于定量限浓度列表    
                            low = []  # 本底加标后低浓度列表
                            median = []  # 本底加标后中浓度列表
                            high = []  # 本底加标后高浓度列表

                            temp_RecB_conc = []
                            temp_LL_conc = []
                            temp_L_conc = []
                            temp_M_conc = []
                            temp_H_conc = []

                            for i in range(len(rowdatagatherlist)):  # 循环原始数据中的每一行

                                # 添加本底值
                                if RecBlist[j] in rowdatagatherlist[i][nameindex]:
                                    try:
                                        temp_RecB_conc.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                                    except:
                                        temp_RecB_conc.append("0")
                                
                                # 添加低于定量限浓度结果
                                elif rowdatagatherlist[i][nameindex][0:6]=='Rec-LL':
                                    try:
                                        temp_LL_conc.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                                    except:
                                        temp_LL_conc.append("0")

                                # 添加低浓度结果
                                elif rowdatagatherlist[i][nameindex][0:6]=='Rec-L-':
                                    try:
                                        temp_L_conc.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                                    except:
                                        temp_L_conc.append("0")

                                # 添加中浓度结果
                                elif rowdatagatherlist[i][nameindex][0:6]=='Rec-M-':
                                    try:
                                        temp_M_conc.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                                    except:
                                        temp_M_conc.append("0")

                                # 添加高浓度结果
                                elif rowdatagatherlist[i][nameindex][0:6]=='Rec-H-':
                                    try:
                                        temp_H_conc.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                                    except:
                                        temp_H_conc.append("0")

                            # 数据展示字典
                            Recycle_enddict_show[norm[k]][RecBlist[j]] = []
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(temp_RecB_conc)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(temp_LL_conc)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(temp_L_conc)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(temp_M_conc)
                            Recycle_enddict_show[norm[k]][RecBlist[j]].extend(temp_H_conc)

                            if Rec_dict != {}:
                                Recycle_enddict_show[norm[k]][RecBlist[j]].extend(Rec_dict[Reclist[j]])
                            else:
                                Recycle_enddict_show[norm[k]][RecBlist[j]].extend([""] * 20)

                            # 数据保存字典
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]] = []
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(temp_RecB_conc)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(temp_LL_conc)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(temp_L_conc)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(temp_M_conc)
                            Recycle_enddict_savedata[norm[k]][RecBlist[j]].extend(temp_H_conc)

        print(Recycle_enddict_show)

    return {"Recycle_enddict_show": Recycle_enddict_show, "Recycle_enddict_savedata": Recycle_enddict_savedata, "lowvalue": lowvalue, "upvalue": upvalue}
                

def KeepSamplesForReviewfileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,AdminInfo_dict,DigitsList,KeepSamplesForReview_Dict,Digits):

    # 上传结果文件里的指标名称和后台参数设置中涉及的指标名称需保持严格一致，目前发现的问题有：
    # 甲基丙二酸-2 , 甲基丙二酸(名称不一致)；甲基丙二酸-2 , 甲基丙二酸 —— 2(破折号一边为英文一边为中文)

    # 疾病对应的指标，是否全部在高低值范围内，才算'无明显异常'?若其中部分指标在高低值范围内，部分指标不在，该如何给出建议与解释？
    # 报告中的描述性内容是否需要自定义？

    SettingDF = pd.DataFrame(KeepSamplesForReview_Dict)
    ic(SettingDF)
    
    for file in files:
        # 读取用户上传的文件
        workbook = xlrd.open_workbook(filename=None, file_contents=file.read())

        # 获取第一个sheet
        sheet = workbook.sheet_by_index(0)

        # 将sheet中的数据读取为二维数组
        workbook = []
        for i in range(sheet.nrows):
            workbook.append(sheet.row_values(i))

        # 将二维数组转换为DataFrame，指定第一行作为列名
        Origin_df = pd.DataFrame(workbook,columns=workbook[1])

        # df的第一行：序列号；第二行：有机酸名称（中文）；第三-四行（有机酸参考范围：下限-上限）
        
        # 1 找到实验号前缀为留样复查的样本（KSFR）
        KSFR_df = Origin_df[Origin_df['有机酸'].str.contains('KSFR')]

        # 2 找到实验号前缀为留样复查的样本及对应的上下限和序列号
        KSFR_RI_df = Origin_df[Origin_df['有机酸'].str.contains('KSFR|NORMAL|序列号')]

        # 3 初始化字典
        KSFR_dict = {key: None for key in KSFR_df['有机酸']}
        KSFR_Explanation_dict = {key: None for key in KSFR_df['有机酸']}

        # 4 处理数据以填充字典
        for key in KSFR_dict.keys():
            # 以'_'分割并取第二个元素作为疾病名称
            disease = key.split('_')[1]
            # 在SettingDF中查找对应的行
            row = SettingDF[SettingDF['疾病简称'] == disease]
            # 如果找到匹配的行，更新字典值
            if not row.empty:
                KSFR_dict[key] = row['化合物名称'].values[0]
                KSFR_Explanation_dict[key] = row['建议与解释'].values[0]

        # 针对 KSFR_dict 中的每个键对应的值进行处理
        for key, value in KSFR_dict.items():
            ic(key)
            ic(value)
            # 以 '、' 分割字符串，并将结果存储为列表
            if 'Normal' in key:
                KSFR_dict[key] = []
            else:
                compounds = value.split('、')
                # 替换原来的字符串值为列表
                KSFR_dict[key] = compounds
        
        ic(KSFR_dict)
        
        # 5 数据抓取
        KSFR_Enddict = {key: None for key in KSFR_dict}
        for key, values in KSFR_dict.items():
            middledict = {}
            for index, element in enumerate(values, start=1):
                # 新建字典 middledict
                middlelist = [''] * 6  # 包含6个空字符串的列表

                # 检查 element 是否为 KSFR_RI_df.columns 中任一元素的子字符串
                matching_columns = [col for col in KSFR_RI_df.columns if element in col]
                if matching_columns:
                    column_name = matching_columns[0]  # 使用匹配到的第一个列名

                    middledf = KSFR_RI_df[['有机酸', column_name]]

                    # 提取对应的值
                    middlelist[0] = int(middledf[middledf['有机酸'] == '序列号'][column_name].iloc[0])  # 序列号
                    middlelist[1] = column_name  # 循环元素本身的值
                    middlelist[2] = effectnum(middledf[middledf['有机酸'] == key][column_name].iloc[0],Digits)  # key值所在的行的值
                    middlelist[4] = effectnum(middledf[middledf['有机酸'] == 'NORMAL(low)'][column_name].iloc[0],Digits)  # NORMAL(low)
                    middlelist[5] = effectnum(middledf[middledf['有机酸'] == 'NORMAL(high)'][column_name].iloc[0],Digits)  # NORMAL(high)

                    # 判断第2位的结果是否在第4和第5位结果之间
                    middlelist[3] = float(middlelist[4]) <= float(middlelist[2]) <= float(middlelist[5])

                # 更新middledict
                middledict['ROW' + str(index)] = middlelist

            # 更新KSFR_Enddict
            KSFR_Enddict[key] = middledict
     
        ic(KSFR_Enddict)       
        ic(KSFR_Explanation_dict)  

    # 修改KSFR_Explanation_dict中value为None的值
    for key,value in KSFR_Explanation_dict.items():
        # 检查值是否为None
        if KSFR_Explanation_dict[key] is None:
            KSFR_Explanation_dict[key] = key.split("_")[0]+'结果：两次检测均显示无明显异常，临床符合性一致;'

    for key,value in KSFR_Explanation_dict.items():
        exists = KeepSamplesForReviewMainTable.objects.filter(reportinfo=reportinfo, Experimentnum=key, Explanation=value).exists()
        if exists:
            pass
        else:
            KeepSamplesForReviewMainTable.objects.create(reportinfo=reportinfo,Experimentnum=key,Explanation=value)

    for key,value in KSFR_Enddict.items():
        if 'Normal' in key:
            continue
        else:
            keepsamplesforreviewmaintable = KeepSamplesForReviewMainTable.objects.get(reportinfo=reportinfo, Experimentnum=key)
            for r,c in value.items():
                KeepSamplesForReviewDetailTable.objects.create(keepsamplesforreviewmaintable=keepsamplesforreviewmaintable,SerialNumber=c[0],CompoundName=c[1],Result=c[2],AbnormalFlag=c[3],NormalLowValue=c[4],NormalHighValue=c[5])


    return {'KSFR_Enddict': KSFR_Enddict,'KSFR_Explanation_dict': KSFR_Explanation_dict}

# PT数据关联进入最终报告
def related_PT(id,Digitsdict,Project):

    if Project != '血斑CAH二级筛查':
        # 定义需要生成的字典
        PT_dict = {}  # 最终需要的字典
        targetcolname = ""

        # 1 基础数据抓取
        PT_data = PT.objects.filter(reportinfo_id=id)

        PT_norm = []
        for i in PT_data:
            if i.norm not in PT_norm:
                PT_norm.append(i.norm)

        # 判断是模板1(可接受区间)还是模板2(可接受标准)
        PT_templates = []
        for i in PT_data:
            if int(i.templates) not in PT_templates:
                PT_templates.append(int(i.templates))

        for i in PT_norm:
            middle_list = []  # 每个化合物的数据列表
            middle_table = PT.objects.filter(reportinfo_id=id, norm=i)

            # 可接受区间模板
            if PT_templates[0] == 1 or PT_templates[0] == 0:

                # 1 非25OHD项目
                if "25OHD" not in Project:
                    for j in middle_table:
                        # 判断是否有不需要显示的数据
                        if j.accept1=="不显示":
                            pass
                        else:
                            try:
                                rowlist = []
                                rowlist.append(j.Experimentnum)
                                rowlist.append(effectnum(j.value, Digitsdict[i]))
                                rowlist.append(effectnum(j.accept1, Digitsdict[i]))
                                rowlist.append(effectnum(j.accept2, Digitsdict[i]))
                                rowlist.append(j.PT_pass)
                                middle_list.append(rowlist)
                            except:
                                rowlist = []  # 每一行的小列表
                                rowlist.append(j.Experimentnum)
                                rowlist.append(j.value)
                                rowlist.append(j.accept1)
                                rowlist.append(j.accept2)
                                rowlist.append(j.PT_pass)
                                middle_list.append(rowlist)
                    PT_dict[i] = middle_list

                else:
                    pass
            
            # 可接受标准模板
            else:
                # 1 非25OHD项目
                if "25OHD" not in Project:
                    for j in middle_table:
                        # 判断是否有不需要显示的数据
                        if j.target=="不显示":
                            pass
                        else:
                            # 没有为每个化合物单独设置有效位数，则调用通用性设置
                            if Digitsdict == {} or list(Digitsdict.values())[0] == None:
                                rowlist = []  # 每一行的小列表
                                rowlist.append(j.Experimentnum)
                                rowlist.append(j.value)

                                if "-" in j.target:
                                    middlevalue = j.target
                                    rowlist.append(middlevalue.split("-")[0])
                                    targetcolname = middlevalue.split("-")[1]
                                else:
                                    rowlist.append(j.target)
                                rowlist.append(j.received)
                                rowlist.append(j.bias)
                                rowlist.append(j.PT_pass)
                                middle_list.append(rowlist)
                            # 为每个化合物单独设置了有效位数，则调用每个化合物的设置
                            else:
                                rowlist = []
                                rowlist.append(j.Experimentnum)
                                rowlist.append(effectnum(j.value, Digitsdict[i]))
                                if "-" in j.target:
                                    middlevalue = j.target
                                    rowlist.append(middlevalue.split("-")[0])
                                    targetcolname = middlevalue.split("-")[1]
                                else:
                                    rowlist.append(j.target)
                                rowlist.append(j.received)
                                rowlist.append(j.bias)
                                rowlist.append(j.PT_pass)
                                middle_list.append(rowlist)
                    PT_dict[i] = middle_list

                else:
                    Digitsdict = {}
                    for j in middle_table:
                        # 判断是否有不需要显示的数据
                        if j.target=="不显示":
                            pass
                        else:
                            # 没有为每个化合物单独设置有效位数，则调用通用性设置
                            if Digitsdict == {} or list(Digitsdict.values())[0] == None:
                                rowlist = []  # 每一行的小列表
                                rowlist.append(j.Experimentnum)
                                rowlist.append(j.value.split("-")[0])  # 添加D2结果
                                rowlist.append(j.value.split("-")[1])  # 添加D3结果
                                rowlist.append(j.value.split("-")[2])  # 添加总D结果
                                rowlist.append(j.target)
                                rowlist.append(j.received)
                                rowlist.append(j.bias)
                                rowlist.append(j.PT_pass)
                                middle_list.append(rowlist)
                            # 为每个化合物单独设置了有效位数，则调用每个化合物的设置
                            else:
                                
                                rowlist = []
                                rowlist.append(j.Experimentnum)
                                rowlist.append(j.value.split("-")[0])  # 添加D2结果
                                rowlist.append(j.value.split("-")[1])  # 添加D3结果
                                rowlist.append(j.value.split("-")[2])  # 添加总D结果
                                rowlist.append(j.target)
                                rowlist.append(j.received)
                                rowlist.append(j.bias)
                                rowlist.append(j.PT_pass)
                                middle_list.append(rowlist)
                    PT_dict[i] = middle_list


        # 将PT_dict中列表为空的元素删除,并记录删除的个数，以便修改前端表格的索引
        delcount=0
        for key in list(PT_dict.keys()):
            if PT_dict[key]==[]:
                del PT_dict[key]
                delcount+=1

        return {"PT_dict": PT_dict, "PT_templates": PT_templates,"delcount":delcount,"targetcolname":targetcolname}
    
    else:
        # 定义需要生成的字典
        PTDBS_dict = {}  # 最终需要的字典

        PTDBS_data = PTDBS.objects.filter(reportinfo_id=id)

        for i in PTDBS_data:
            PTDBS_dict[i.Experimentnum] = []
            PTDBS_dict[i.Experimentnum].append(i.OHP17_1)
            PTDBS_dict[i.Experimentnum].append(i.A4_1)
            PTDBS_dict[i.Experimentnum].append(i.Cortisol_1)
            PTDBS_dict[i.Experimentnum].append(i.DF11_1)
            PTDBS_dict[i.Experimentnum].append(i.DF21_1)
            PTDBS_dict[i.Experimentnum].append(i.Ratio_1)
            PTDBS_dict[i.Experimentnum].append(i.CA_1)
            PTDBS_dict[i.Experimentnum].append(i.OHP17_2)
            PTDBS_dict[i.Experimentnum].append(i.A4_2)
            PTDBS_dict[i.Experimentnum].append(i.Cortisol_2)
            PTDBS_dict[i.Experimentnum].append(i.DF11_2)
            PTDBS_dict[i.Experimentnum].append(i.DF21_2)
            PTDBS_dict[i.Experimentnum].append(i.Ratio_2)
            PTDBS_dict[i.Experimentnum].append(i.CA_2)

            if i.CA_1==i.CA_2:
                PTDBS_dict[i.Experimentnum].append('Acceptable')
            else:
                PTDBS_dict[i.Experimentnum].append('Not Acceptable')
  
        return {"PT_dict": PTDBS_dict}

# 加标回收据关联进入最终报告
def related_recycle(id,Digitsdict):

    DetectionPlatform = ReportInfo.objects.get(id=id).DetectionPlatform
    ic(DetectionPlatform)

    if DetectionPlatform == '治疗药物检测平台':

        # 定义需要生成的字典
        Recycle_dict = {}  # 最终需要的字典

        # 1 基础数据抓取
        Recycle_data = RECYCLENEW.objects.filter(reportinfo_id=id)

        Recycle_norm = []  # 去重后的指标列表
        Recycle_sam = []  # 去重后的本底列表

        for item in Recycle_data:
            if item.norm not in Recycle_norm:
                Recycle_norm.append(item.norm)
            if item.Experimentnum not in Recycle_sam:
                Recycle_sam.append(item.Experimentnum)

        for i in Recycle_norm:
            middle_dict = {}  # 每个化合物的字典
            for j in Recycle_sam:
                middle_table = RECYCLENEW.objects.filter(reportinfo_id=id, norm=i, Experimentnum=j)
                sum = 0 # 计算平均检测浓度用
                middle_sam = []
                # 每个化合物的回收率列表，方便提取最大最小值  "maxrecycle":str(max(recycle_list))+"%","minrecycle":str(min(recycle_list))+"%"
                middle_list = []
                for item in middle_table:
                    # 判断是否有不需要显示的数据
                    if item.theory_conc=="不显示":
                        pass
                    
                    else:
                        # 没有为每个化合物单独设置有效位数，则调用通用性设置
                        if Digitsdict == {} or list(Digitsdict.values())[0] == None:

                            middle_sam.append(item.sam_conc)
                            middle_sam.append(item.level)
                            sum += float(item.sam_conc)
                            middle_sam.append(item.theory_conc)
                        
                            middle_sam.append(item.end_conc1)
                            middle_sam.append(item.end_conc2)
                            middle_sam.append(item.end_conc3)
                            middle_sam.append(item.end_conc4)
                            middle_sam.append(item.end_conc5)
                            
                            middle_sam.append(item.end_recycle1)
                            middle_sam.append(item.end_recycle2)
                            middle_sam.append(item.end_recycle3)
                            middle_sam.append(item.end_recycle4)
                            middle_sam.append(item.end_recycle5)

                        # 为每个化合物单独设置了有效位数，则调用每个化合物的设置
                        else:
                            middle_sam.append(effectnum(item.sam_conc, Digitsdict[i]))
                            sum += float(item.sam_conc)
                            middle_sam.append(item.theory_conc)
                            middle_sam.append(item.level)

                            middle_sam.append(effectnum(item.end_conc1, Digitsdict[i]))
                            middle_sam.append(effectnum(item.end_conc2, Digitsdict[i]))
                            middle_sam.append(effectnum(item.end_conc3, Digitsdict[i]))
                            middle_sam.append(effectnum(item.end_conc4, Digitsdict[i]))
                            middle_sam.append(effectnum(item.end_conc5, Digitsdict[i]))

                            middle_sam.append(item.end_recycle1)
                            middle_sam.append(item.end_recycle2)
                            middle_sam.append(item.end_recycle3)
                            middle_sam.append(item.end_recycle4)
                            middle_sam.append(item.end_recycle5)

                if middle_sam!=[]:
                    # middle_sam.append(new_round(sum/3, 2))
                    middle_dict[j] = middle_sam
            Recycle_dict[i] = middle_dict
        
        ic(Recycle_dict)

        # 将Recycle_dict中列表为空的元素删除,并记录删除的个数，以便修改前端表格的索引
        delcount=0
        for key in list(Recycle_dict.keys()):
            if Recycle_dict[key]=={}:
                del Recycle_dict[key]
                delcount+=1

        return {"Recycle_dict": Recycle_dict,"delcount":delcount}

    else:
    
        # 第二步：报告数据提取

        # 定义需要生成的字典
        Recycle_dict = {}  # 最终需要的字典

        # 1 基础数据抓取
        Recycle_data = RECYCLE.objects.filter(reportinfo_id=id)

        Recycle_norm = []  # 去重后的指标列表
        Recycle_sam = []  # 去重后的本底列表

        for item in Recycle_data:
            if item.norm not in Recycle_norm:
                Recycle_norm.append(item.norm)
            if item.Experimentnum not in Recycle_sam:
                Recycle_sam.append(item.Experimentnum)


        for i in Recycle_norm:
            middle_dict = {}  # 每个化合物的字典
            for j in Recycle_sam:
                middle_table = RECYCLE.objects.filter(reportinfo_id=id, norm=i, Experimentnum=j)
                sum = 0 # 计算平均检测浓度用
                middle_sam = []
                # 每个化合物的回收率列表，方便提取最大最小值  "maxrecycle":str(max(recycle_list))+"%","minrecycle":str(min(recycle_list))+"%"
                middle_list = []
                for item in middle_table:
                    # 判断是否有不需要显示的数据
                    if item.theory_conc=="不显示":
                        pass
                    
                    else:
                        # 没有为每个化合物单独设置有效位数，则调用通用性设置
                        if Digitsdict == {} or list(Digitsdict.values())[0] == None:
                            middle_sam.append(item.sam_conc)
                            sum += float(item.sam_conc)
                            middle_sam.append(item.theory_conc)
                            middle_sam.append(item.level)
                            middle_sam.append(item.end_conc1)
                            middle_sam.append(item.end_conc2)
                            middle_sam.append(item.end_conc3)
                            middle_sam.append(item.end_recycle1)
                            middle_sam.append(item.end_recycle2)
                            middle_sam.append(item.end_recycle3)
                        # 为每个化合物单独设置了有效位数，则调用每个化合物的设置
                        else:
                            middle_sam.append(effectnum(item.sam_conc, Digitsdict[i]))
                            sum += float(item.sam_conc)
                            middle_sam.append(item.theory_conc)
                            middle_sam.append(item.level)
                            middle_sam.append(effectnum(item.end_conc1, Digitsdict[i]))
                            middle_sam.append(effectnum(item.end_conc2, Digitsdict[i]))
                            middle_sam.append(effectnum(item.end_conc3, Digitsdict[i]))
                            middle_sam.append(item.end_recycle1)
                            middle_sam.append(item.end_recycle2)
                            middle_sam.append(item.end_recycle3)

                if middle_sam!=[]:
                    middle_sam.append(new_round(sum/3, 2))
                    middle_dict[j] = middle_sam
            Recycle_dict[i] = middle_dict

        # 将Recycle_dict中列表为空的元素删除,并记录删除的个数，以便修改前端表格的索引
        delcount=0
        for key in list(Recycle_dict.keys()):
            if Recycle_dict[key]=={}:
                del Recycle_dict[key]
                delcount+=1

        return {"Recycle_dict": Recycle_dict,"delcount":delcount}

