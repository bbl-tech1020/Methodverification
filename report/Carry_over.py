from random import SystemRandom
import numpy as np
import xlrd
from docx import Document
import math
from report.models import *
from report.effectnum import *
from datetime import datetime
from icecream import ic
from report.data_parser import *
import pandas as pd
import openpyxl
import sys

def Carryover_9sample_fileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList):

    # 后台数据抓取（最小样本数，最大允许CV,PT化合物名称,有效位数,单位）
    maxaccept = AdminInfo_dict["Carryover_Accept"]

    # 后台管理系统-各项目参数设置-PT指标设置里找到是否设置了每个化合物的单位
    PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
    PTnorm = PTAccept_Dict['norm']

    #  第二步:开始文件读取

    '''
    注释1:csv,txt,xlsx,docx 4种格式数据读取完毕后,需要生成一个字典Carryover_dict,数据格式如下：
    {"s1系统":{"化合物1":[C1,C2,C3,C1,C2,C3],"化合物2":[C1,C2,C3,C1,C2,C3]},
    "s2系统":{"化合物1":[C1,C2,C3,C1,C2,C3],"化合物2":[C1,C2,C3,C1,C2,C3]}}
    '''

    # 创建第二步需要生成的结果容器
    Carryover_dict = {}
    Systermlist = ["S1系统", "S2系统", "S3系统", "S4系统"]  # 目前最多支持4个系统

    # 调整文件顺序
    filelist=[]
    for file in files:
        if "S1" in file.name:
            filelist.append(file)

    for file in files:
        if "S2" in file.name:
            filelist.append(file)

    for file in files:
        if "S3" in file.name:
            filelist.append(file)

    for file in files:
        if "S4" in file.name:
            filelist.append(file)

    if filelist==[]:
        filelist=files

    for index, file in enumerate(filelist):
        Carryover_dict[Systermlist[index]] = {}
        if InstrumentPlatform == "液质":
            if InstrumentFactory == "Agilent":
                # 1 读取csv文件（Agilent）
                file.seek(0)  # https://www.jianshu.com/p/0d15ed85df2b
                file_data = file.read().decode('utf-8')
                lines = file_data.split('\r\n')
                for i in range(len(lines)):
                    if len(lines[i]) != 0:
                        lines[i] = lines[i].split(',')  # 按逗号分隔后把每一行都变成一个列表
                    else:
                        lines[i] = lines[i].split(',')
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

                for j in range(len(norm)):
                    normlist = []

                    for i in range(len(lines)):  # 循环原始数据中的每一行
                        # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                        if "Carryover-C1" in lines[i][nameindex]:
                            normlist.append(effectnum(lines[i][concindex[j]], DigitsList[j]))
                        elif "Carryover-C2" in lines[i][nameindex]:
                            normlist.append(effectnum(lines[i][concindex[j]], DigitsList[j]))
                        elif "Carryover-C3" in lines[i][nameindex]:
                            normlist.append(effectnum(lines[i][concindex[j]], DigitsList[j]))

                    Carryover_dict[Systermlist[index]][norm[j]] = normlist

            elif InstrumentFactory == "Waters":
                # 内标标识
                ISlist = ["D3", "D4", "D5", "D6", "D7", "D8", "dx", "d4", "d8"]

                data = xlrd.open_workbook(
                    filename=None, file_contents=file.read())  # 读取表格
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
                # 第一个化合物表格确定samplename和浓度所在列，norm_row[0]为第一个化合物所在行，+1是该化合物表格位于该化合物所在行的下一行
                for i in range(len(file_data.row_values(norm_row[0]+2))):
                    if file_data.row_values(norm_row[0]+2)[i] == "ID":
                        nameindex = i
                    elif "nmol/L" in file_data.row_values(norm_row[0]+2)[i]:
                        concindex = i

                # 未准确设置表头列名,直接返回并提示!
                if nameindex == 0 or concindex == 0:
                    error_message = "未准确设置表头列名!"
                    return {"error_message": error_message}

                for j in range(len(norm)):
                    normlist = []
                    if j < len(norm)-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                        for i in range(norm_row[j], norm_row[j+1]):
                            # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                            if "Carryover-C1" in file_data.row_values(i)[nameindex]:
                                normlist.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                            elif "Carryover-C2" in file_data.row_values(i)[nameindex]:
                                normlist.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                            elif "Carryover-C3" in file_data.row_values(i)[nameindex]:
                                normlist.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))

                    else:  # 如果是最后一个化合物，索引为该化合物所在行到总行数
                        for i in range(norm_row[j], nrows):
                            # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                            if "Carryover-C1" in file_data.row_values(i)[nameindex]:
                                normlist.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                            elif "Carryover-C2" in file_data.row_values(i)[nameindex]:
                                normlist.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                            elif "Carryover-C3" in file_data.row_values(i)[nameindex]:
                                normlist.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))

                    Carryover_dict[Systermlist[index]][norm[j]] = normlist

            elif InstrumentFactory == "Thermo":

                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                norm = []  # Thermo的原始数据格式为一个化合物一个sheet,获取每个sheet的名字即为norm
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
                for m in range(len(sheetindex)):
                    file_data = data.sheets()[sheetindex[m]]
                    nrows = file_data.nrows
                    ncols = file_data.ncols

                    # 第九行确定samplename和浓度所在列（Thermo的文件格式固定为第九行为字段列名）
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
                    
                    if Project=='血清IGF-1' or Project=='末梢血IGF-1':
                        Systermmark = ['ch1','ch2','ch3','ch4'] 
                        for index2 in range(len(Systermmark)):
                            Carryover_dict[Systermlist[index2]] = {}
                            normlist = []
                            for k in range(nrows):       
                                if Systermmark[index2] in file_data.row_values(k)[nameindex]:
                                    # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                                    if "Carryover-C1" in file_data.row_values(k)[nameindex]:
                                        normlist.append(effectnum(file_data.row_values(k)[concindex], DigitsList[m]))
                                    elif "Carryover-C2" in file_data.row_values(k)[nameindex]:
                                        normlist.append(effectnum(file_data.row_values(k)[concindex], DigitsList[m]))
                                    elif "Carryover-C3" in file_data.row_values(k)[nameindex]:
                                        normlist.append(effectnum(file_data.row_values(k)[concindex], DigitsList[m]))

                            Carryover_dict[Systermlist[index2]]['IGF-1'] = normlist

                    else:
                        normlist = []
                        for k in range(nrows):
                            # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                            if "Carryover-C1" in file_data.row_values(k)[nameindex]:
                                normlist.append(effectnum(file_data.row_values(k)[concindex], DigitsList[m]))
                            elif "Carryover-C2" in file_data.row_values(k)[nameindex]:
                                normlist.append(effectnum(file_data.row_values(k)[concindex], DigitsList[m]))
                            elif "Carryover-C3" in file_data.row_values(k)[nameindex]:
                                normlist.append(effectnum(file_data.row_values(k)[concindex], DigitsList[m]))

                        Carryover_dict["S1系统"][norm[m]] = normlist

            elif InstrumentFactory == "岛津":
                content,nameindex,concindex,norm,filtered_row = shimadzu(file)

                for j in range(len(norm)):
                    normlist = []

                    # 处理每个有效化合物
                    start = filtered_row[j][0] + 1  # 数据开始行，从化合物名称下一行开始
                    end = filtered_row[j][1]        # 结束行，直到下一个化合物的开始

                    for i in range(start, end):
                        if len(content[i]) > nameindex:
                            sample_id = content[i][nameindex]
                            # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                            if "Carryover-C1" in sample_id:
                                normlist.append(effectnum(content[i][concindex], DigitsList[j]))
                            elif "Carryover-C2" in sample_id:
                                normlist.append(effectnum(content[i][concindex], DigitsList[j]))
                            elif "Carryover-C3" in sample_id:
                                normlist.append(effectnum(content[i][concindex], DigitsList[j]))

                    Carryover_dict[Systermlist[index]][norm[j]] = normlist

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
                if "血浆氨基酸" in Project:
                    for i in range(len(paragraphs)):
                        for j in range(len(ZP_Method_precursor_ion)):
                            if ZP_Method_precursor_ion[j] in paragraphs[i] and ZP_Method_product_ion[j] in paragraphs[i]:
                                print(paragraphs[i]+" "+ZP_Method_precursor_ion[j]+" "+ZP_Method_product_ion[j])

                                # 血浆氨基酸48项第3个化合物定量表格的母离子和子离子“存在于”第18个化合物定性表格的母离子和子离子中，无需添加
                                if "18-Aad 2" not in paragraphs[i]:
                                    tableindex.append(2*i+1)
                            
                else:
                    for i in range(len(paragraphs)):
                        for j in range(len(ZP_Method_precursor_ion)):
                            if ZP_Method_precursor_ion[j] in paragraphs[i] and ZP_Method_product_ion[j] in paragraphs[i]:
                                tableindex.append(2*i+1)

                tables = file_data.tables  # 获取文件中的表格集

                for k in range(len(tableindex)):
                    ic(normAB[k])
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
                    
                    nameindex = 0  # 实验号索引
                    concindex = 0  # 浓度索引

                    # 读取表格的第一行的单元格,判断实验号和浓度索引
                    for i in range(len(rowdatagatherlist[0])):
                        if rowdatagatherlist[0][i] == "Sample Name":
                            nameindex = i
                        elif "Calculated Conc" in rowdatagatherlist[0][i]:
                            concindex = i

                    normlist = []
                    for i in range(len(rowdatagatherlist)):
                        if "Carryover-C1" in rowdatagatherlist[i][nameindex]:
                            normlist.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                        elif "Carryover-C2" in rowdatagatherlist[i][nameindex]:
                            normlist.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                        elif "Carryover-C3" in rowdatagatherlist[i][nameindex]:
                            normlist.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))

                    Carryover_dict[Systermlist[index]][norm[k]] = normlist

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

                # 第一个化合物表格确定samplename和浓度所在列，norm_row[0]为第一个化合物所在行，+1是该化合物表格位于该化合物所在行的下一行
                for i in range(len(file_data.row_values(norm_row[0]+1))):
                    if "样品名称" in file_data.row_values(norm_row[0]+1)[i]:
                        nameindex = i
                    elif "含量" in file_data.row_values(norm_row[0]+1)[i]:
                        concindex = i

                for j in range(len(norm)):
                    normlist = []
                    if j < len(norm)-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                        for i in range(norm_row[j], norm_row[j+1]):
                            if 'VAE' in Project:
                                if "Carryover-C1" in file_data.row_values(i)[nameindex]:
                                    FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                    Result = float(FrontResult)
                                    normlist.append(effectnum(Result, DigitsList[j]))
                                elif "Carryover-C2" in file_data.row_values(i)[nameindex]:
                                    FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                    Result = float(FrontResult)
                                    normlist.append(effectnum(Result, DigitsList[j]))
                                elif "Carryover-C3" in file_data.row_values(i)[nameindex]:
                                    FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                    Result = float(FrontResult)
                                    normlist.append(effectnum(Result, DigitsList[j]))
                            else:
                                # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                                if "Carryover-C1" in file_data.row_values(i)[nameindex]:
                                    normlist.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                                elif "Carryover-C2" in file_data.row_values(i)[nameindex]:
                                    normlist.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                                elif "Carryover-C3" in file_data.row_values(i)[nameindex]:
                                    normlist.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))

                    else:  # 如果是最后一个化合物，索引为该化合物所在行到总行数
                        for i in range(norm_row[j], nrows):
                            if 'VAE' in Project:
                                if "Carryover-C1" in file_data.row_values(i)[nameindex]:
                                    FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                    Result = float(FrontResult)
                                    normlist.append(effectnum(Result, DigitsList[j]))
                                elif "Carryover-C2" in file_data.row_values(i)[nameindex]:
                                    FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                    Result = float(FrontResult)
                                    normlist.append(effectnum(Result, DigitsList[j]))
                                elif "Carryover-C3" in file_data.row_values(i)[nameindex]:
                                    FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                    Result = float(FrontResult)
                                    normlist.append(effectnum(Result, DigitsList[j]))
                            else:
                                # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                                if "Carryover-C1" in file_data.row_values(i)[nameindex]:
                                    normlist.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                                elif "Carryover-C2" in file_data.row_values(i)[nameindex]:
                                    normlist.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                                elif "Carryover-C3" in file_data.row_values(i)[nameindex]:
                                    normlist.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))

                    Carryover_dict[Systermlist[index]][norm[j]] = normlist

    ########文件读取完毕#######

    #  第三步:文件读取完毕后的操作(添加:C1mean,C3mean,(C3mean-C1mean)/C1mean)
    '''
    注释2:第三步,需要生成一个字典Carryover_enddict,数据格式如下：
    {"化合物1":{"s1系统":[C1,C2,C3,C1,C2,C3],"s2系统":[C1,C2,C3,C1,C2,C3]},
    "化合物2":{"s1系统":[C1,C2,C3,C1,C2,C3],"s2系统":[C1,C2,C3,C1,C2,C3]}
    }
    '''

    print("Carryover_dict:",Carryover_dict)
    # 创建第三步需要生成的结果容器
    Carryover_enddict = {}

    # Carryover_dict格式转换
    for i in norm:
        Carryover_enddict[i] = {}
        for key, value in Carryover_dict.items():
            for r, c in value.items():
                if r == i:
                    Carryover_enddict[i][key] = c

    Carryover_judgenum = 0

    for key, value in Carryover_enddict.items():
        for r, c in value.items():
            c2 = list(map(float, c))  # 列表中的字符串转换为浮点数
            C1mean = new_round((c2[0]+c2[3]+c2[6])/3, 2)
            C3mean = new_round((c2[2]+c2[5]+c2[8])/3, 2)

            # bias = new_round(abs(float(C3mean)-float(C1mean))/float(C1mean)*100, 2) # 取绝对值
            bias = new_round((float(C3mean)-float(C1mean))/float(C1mean)*100, 2) # 不取绝对值
            value[r].append(C1mean)
            value[r].append(C3mean)
            value[r].append(bias)

            if float(bias) > maxaccept:
                Carryover_judgenum += 1

    #  第四步:数据存入数据库

    # 如果Carryover_judgenum的值等于0才将数据存入数据库中
    if Carryover_judgenum == 0:
        if len(files) == 1:
            insert_list = []
            for key, value in Carryover_enddict.items():
                for r, c in value.items():
                    insert_list.append(Carryover(reportinfo=reportinfo, norm=key, systermnum=r, C1_1=c[0], C2_1=c[1], C3_1=c[2], C1_2=c[3],
                                                 C2_2=c[4], C3_2=c[5], C1_3=c[6], C2_3=c[7], C3_3=c[8], C1mean=c[9], C3mean=c[10], bias=c[11]))

            Carryover.objects.bulk_create(insert_list)

        else:
            insert_list = []
            for key, value in Carryover_enddict.items():
                for r, c in value.items():
                    insert_list.append(Carryover(reportinfo=reportinfo, norm=key, systermnum=r, C1_1=c[0], C2_1=c[1], C3_1=c[2], C1_2=c[3],
                                                 C2_2=c[4], C3_2=c[5], C1_3=c[6], C2_3=c[7], C3_3=c[8], C1mean=c[9], C3mean=c[10], bias=c[11]))

            Carryover.objects.bulk_create(insert_list)
    
    else:
        if DetectionPlatform=="研发与创新平台":
            if len(files) == 1:
                insert_list = []
                for key, value in Carryover_enddict.items():
                    for r, c in value.items():
                        insert_list.append(Carryover(reportinfo=reportinfo, norm=key, systermnum=r, C1_1=c[0], C2_1=c[1], C3_1=c[2], C1_2=c[3],
                                                    C2_2=c[4], C3_2=c[5], C1_3=c[6], C2_3=c[7], C3_3=c[8], C1mean=c[9], C3mean=c[10], bias=c[11]))

                Carryover.objects.bulk_create(insert_list)

            else:
                insert_list = []
                for key, value in Carryover_enddict.items():
                    for r, c in value.items():
                        insert_list.append(Carryover(reportinfo=reportinfo, norm=key, systermnum=r, C1_1=c[0], C2_1=c[1], C3_1=c[2], C1_2=c[3],
                                                    C2_2=c[4], C3_2=c[5], C1_3=c[6], C2_3=c[7], C3_3=c[8], C1mean=c[9], C3mean=c[10], bias=c[11]))

                Carryover.objects.bulk_create(insert_list)

    return {"Carryover_dict": Carryover_enddict, "Systermnum": len(files), "maxaccept": maxaccept}


def Carryover_21sample_fileread(files,reportinfo,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList):

    # 后台数据抓取（最小样本数，最大允许CV,PT化合物名称,有效位数,单位）
    maxaccept = AdminInfo_dict["Carryover_Accept"]

    # 后台管理系统-各项目参数设置-PT指标设置里找到是否设置了每个化合物的单位
    PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
    PTnorm = PTAccept_Dict['norm']

    '''
    注释1:csv,txt,xlsx,docx 4种格式数据读取完毕后,需要生成一个字典Carryover_dict,数据格式如下：
    print(Carryover_dict):
    {化合物1:[L01-L21(21个原始数据),X1,X2,SD1],化合物2:[L01-L21(21个原始数据),X1,X2,SD1]}
    '''

    Carryover_dict = {}
    for file in files:
        if InstrumentPlatform == "液质":
            if InstrumentFactory == "Agilent":
                pass

            elif InstrumentFactory == "岛津":
                pass

            elif InstrumentFactory == "AB":
                pass

        elif InstrumentPlatform == "液相":
            pass

        elif InstrumentPlatform == "ICP-MS":
            data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
            file_data = data.sheets()[0]
            nrows = file_data.nrows
            ncols = file_data.ncols

            norm = []  # 化合物列表

            if PTnorm==[]:
                error_message = "ICP-MS平台需先在后台管理系统中设置本项目的化合物名称，请检查并规范设置后重新提交数据!"
                return {"error_message": error_message}

            for j in range(ncols):
                for i in PTnorm:
                    if i in file_data.row_values(0)[j] and 'STD' not in file_data.row_values(0)[j]:
                        norm.append(i)              

            # 从第二行确定实验号（Sample Name）的索引
            nameindex = 0  # 实验号索引
            concindex = []  # 浓度索引
            for j in range(ncols):
                if file_data.row_values(1)[j] == "样品名称" or file_data.row_values(1)[j] == "Data File":
                    nameindex = j
                elif "浓度 [" in file_data.row_values(1)[j] or "Conc. [" in file_data.row_values(1)[j]:
                        concindex.append(j)

            # 匹配原始数据中与携带效应相关(实验号前含有"XD-")的行
            for j in range(len(concindex)):
                Carryover_dict[norm[j]] = []
                for i in range(2,nrows):  # 循环原始数据中的每一行
                    print(file_data.row_values(i)[nameindex])
                    if "XD-" in str(file_data.row_values(i)[nameindex]):
                        Carryover_dict[norm[j]].append(effectnum(file_data.row_values(i)[concindex[j]], DigitsList[j]))

            Carryover_judgenum = 0
            for index,(key,value) in enumerate(Carryover_dict.items()):
                X1 = []  # 提前定义X1和X2两个列表,方便计算均值和SD
                X2 = []
                X1.append(float(value[1]))
                X1.append(float(value[2]))
                X1.append(float(value[9]))
                X1.append(float(value[10]))
                X1.append(float(value[11]))

                X2.append(float(value[5]))
                X2.append(float(value[8]))
                X2.append(float(value[14]))
                X2.append(float(value[17]))
                X2.append(float(value[20]))

                # 添加X1(2、3、10、11、12样品的均值)
                Carryover_dict[key].append(effectnum(np.mean(X1), DigitsList[index]))
                # 添加X2(6、9、15、18、21样品的均值)
                Carryover_dict[key].append(effectnum(np.mean(X2), DigitsList[index]))
                
                X1mean = effectnum(np.mean(X1), DigitsList[index])
                X2mean = effectnum(np.mean(X2), DigitsList[index])
                print(float(X2mean)-float(X1mean))
                Carryover_dict[key].append(effectnum(float(X2mean)-float(X1mean), DigitsList[index]))  # 添加X2-X1

                X1sd = effectnum(sd2(X1), DigitsList[index])
                # 添加SD1(2、3、10、11、12样品的标准差)
                Carryover_dict[key].append(X1sd)
                # 添加3SD1(2、3、10、11、12样品的标准差)
                Carryover_dict[key].append(effectnum(3*float(X1sd), DigitsList[index]))

                # 判断是否通过(X2-X1<3SD1)
                if float(X2mean)-float(X1mean) < 3*float(X1sd):
                    pass
                else:
                    Carryover_judgenum += 1

    # 如果Carryover_judgenum的值等于0才将数据存入数据库中
    print(Carryover_dict)
    ic(Carryover_judgenum)

    if Carryover_judgenum == 0:
        insert_list = []
        for key, value in Carryover_dict.items():
            insert_list.append(Carryover2(reportinfo=reportinfo, norm=key, L01=value[0], L02=value[1], L03=value[2], H04=value[3], H05=value[4],L06=value[5], H07=value[6], H08=value[7], L09=value[8], 
            L10=value[9], L11=value[10], L12=value[11], H13=value[12], H14=value[13], L15=value[14],H16=value[15], H17=value[16], L18=value[17], H19=value[18], H20=value[19], L21=value[20], X1=value[21], X2=value[22], SD1=value[24]))

        Carryover2.objects.bulk_create(insert_list)

    else:
        insert_list = []
        # for key, value in Carryover_dict.items():
        #     insert_list.append(Carryover2(reportinfo=reportinfo, norm=key, L01=value[0], L02=value[1], L03=value[2], H04=value[3], H05=value[4],
        #                                   L06=value[5], H07=value[6], H08=value[7], L09=value[8], L10=value[9], L11=value[10], L12=value[11], H13=value[12], H14=value[13], L15=value[14],
        #                                   H16=value[15], H17=value[16], L18=value[17], H19=value[18], H20=value[19], L21=value[20], X1=value[21], X2=value[22], SD1=value[24]))

        # Carryover2.objects.bulk_create(insert_list)

    return {"Carryover_dict": Carryover_dict}

# 定义一个函数来筛选列名
def select_columns(column_name):
    return column_name == 'Sample Name' or 'target' in column_name

# 修改列名，删除 '-N_target' 字段
def rename_column(column_name):
    if column_name != 'Sample Name':
        return column_name.replace('-N_target', '')
    return column_name

# 定义一个函数，应用 effectnum 函数到数据框的每个元素
def apply_effectnum(df, n):
    # 仅对除第一列以外的列应用 effectnum
    df.iloc[:, 1:] = df.iloc[:, 1:].applymap(lambda x: effectnum(x, n))
    return df

def apply_effectnum2(df, n):
    # 仅对除第一列以外的列应用 effectnum，且不包括这些列的最后三行
    df.iloc[:-3, 1:] = df.iloc[:-3, 1:].applymap(lambda x: effectnum(x, n))
    return df

def apply_new_round(df, n=2):
    # 仅对除第一列以外的列应用 new_round，且只包括这些列的最后三行
    df.iloc[-3:, 1:] = df.iloc[-3:, 1:].applymap(lambda x: new_round(x, n))
    return df

def store_dataframes_in_model(reportinfo, df):
    # 创建一个列表来存储要创建的 JMD 实例
    Carryover_instances = []

    for col in df.columns[1:]:  # 遍历除第一列以外的所有列
        Carryover_instances.append(Carryover2(
            reportinfo=reportinfo,
            norm=col,
            L01=str(df.iloc[0][col]),
            L02=str(df.iloc[1][col]),
            L03=str(df.iloc[2][col]),
            H04=str(df.iloc[3][col]),
            H05=str(df.iloc[4][col]),
            L06=str(df.iloc[5][col]),
            H07=str(df.iloc[6][col]),
            H08=str(df.iloc[7][col]),
            L09=str(df.iloc[8][col]),
            L10=str(df.iloc[9][col]),
            L11=str(df.iloc[10][col]),
            L12=str(df.iloc[11][col]),
            H13=str(df.iloc[12][col]),
            H14=str(df.iloc[13][col]),
            L15=str(df.iloc[14][col]),
            H16=str(df.iloc[15][col]),
            H17=str(df.iloc[16][col]),
            L18=str(df.iloc[17][col]),
            H19=str(df.iloc[18][col]),
            H20=str(df.iloc[19][col]),
            L21=str(df.iloc[20][col]),
            X1=str(df.iloc[21][col]),
            X2=str(df.iloc[22][col]),
            SD1=str(df.iloc[23][col])
        ))
    
    # 使用 bulk_create 方法批量插入数据
    Carryover2.objects.bulk_create(Carryover_instances)

def store_dataframes_in_model_UOA(reportinfo, df):
    # 创建一个列表来存储要创建的 JMD 实例
    Carryover_instances = []

    for col in df.columns[1:]:  # 遍历除第一列以外的所有列
        Carryover_instances.append(Carryover(
            reportinfo=reportinfo,
            norm=col,
            systermnum = '',
            C1_1=str(df.iloc[0][col]),
            C2_1=str(df.iloc[1][col]),
            C3_1=str(df.iloc[2][col]),
            C1_2=str(df.iloc[3][col]),
            C2_2=str(df.iloc[4][col]),
            C3_2=str(df.iloc[5][col]),
            C1_3=str(df.iloc[6][col]),
            C2_3=str(df.iloc[7][col]),
            C3_3=str(df.iloc[8][col]),
            C1mean=str(df.iloc[9][col]),
            C3mean=str(df.iloc[10][col]),
            bias=str(df.iloc[11][col])
        ))
    # 使用 bulk_create 方法批量插入数据
    Carryover.objects.bulk_create(Carryover_instances)

# 提取列名中的汉字
def extract_chinese(text):
    return ''.join(re.findall(r'[\u4e00-\u9fff]+', text))

def Carryover_AACC_fileread_9(files,reportinfo,Digits):

    for file in files:

        # 读取CSV文件并筛选指定列
        workbook = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格

        # 获取第一个工作表
        sheet = workbook.sheet_by_index(0)

        # 获取工作表中的所有行
        data = []
        for row_idx in range(1,sheet.nrows):
            row = sheet.row_values(row_idx)
            data.append(row)

        # 将数据转换为 Pandas DataFrame
        df = pd.DataFrame(data[1:], columns=data[0])  # 假设第一行为列名

        # 筛选指定列
        selected_columns = [col for col in df.columns if select_columns(col)]
        df = df[selected_columns]

        # 删除数据框前两行（上下限）
        df = df.drop([0, 1])
        df.reset_index(drop=True, inplace=True)

        # 查找包含“异戊酰甘氨酸”的列
        target_columns = [col for col in df.columns if '异戊酰甘氨酸' in col]

        # 对包含“异戊酰甘氨酸”的列进行求和，并添加到一个新列
        if len(target_columns) == 2:
            df['异戊酰甘氨酸'] = df[target_columns[0]] + df[target_columns[1]]

            # 删除原有的两列
            df.drop(columns=target_columns, inplace=True)
    
        else:
            print("找不到包含'异戊酰甘氨酸'的两列数据")

        # 更新列名(只取中文)
        df.columns = [extract_chinese(col) for col in df.columns]

        # 在最前面添加一列行索引
        sample_series = pd.Series(range(1, len(df) + 1), name="Sample Name")

        # 把这列和 df 拼起来
        df = pd.concat([sample_series, df], axis=1)

        # 针对每一列的值，取有效位数
        df = apply_effectnum(df, Digits)

        # 确保所有值都可以转换为 Decimal
        for col in df.columns[1:]:
            df[col] = pd.to_numeric(df[col], errors='coerce')

        # 计算C1mean（第1,4,7行组成的列表的均值）
        C1mean = df.iloc[[0,3,6], 1:].apply(lambda x: mean(x)).astype(float)

        # 计算C3mean（第3,6,9行组成的列表的均值）
        C3mean = df.iloc[[2,5,8], 1:].apply(lambda x: mean(x)).astype(float)

        # 计算SD1（第2、3、10、11、12行组成的列表的标准差）
        EndResult = (C3mean-C1mean)/C1mean*100

        C1mean_newround = [new_round(num, 2) for num in C1mean.tolist()]
        C3mean_newround = [new_round(num, 2) for num in C3mean.tolist()]
        EndResult_newround = [new_round(num, 2) for num in EndResult.tolist()]

        new_rows = pd.DataFrame([
            ['C1mean'] + C1mean_newround,
            ['C3mean'] + C3mean_newround,
            ['(C3mean-C1mean)/C1mean'] + EndResult_newround,
        ], columns=df.columns)

        # 将新行附加到数据框的末尾
        df = pd.concat([df, new_rows], ignore_index=True)

        # 针对每一列的值，取有效位数
        df = apply_effectnum2(df, Digits)

        # 将数据框转换为 HTML 表格
        df_html = df.to_html(index=False)
        df_title = "携带效应实验数据"

        verify_result = "通过!"
        verify_color = "green"

        last_row = df.iloc[-1, 1:].astype(float)
        result = all(last_row < 20)

        if result:
            verify_result = "通过!"
            verify_color = "green"
        else:
            verify_result = "不通过!"
            verify_color = "red"
        
        # 将数据存储到模型中
        store_dataframes_in_model_UOA(reportinfo, df)

    return {'df_html': df_html,'df_title': df_title,'verify_result': verify_result,'verify_color': verify_color}  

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

def Carryover_VLCFA_fileread_9(files,reportinfo,Digits):
    mergedf = pd.DataFrame()
    for file in files:
        df = read_and_process_excel(file)
        ic(df)
        mergedf = pd.concat([mergedf, df], ignore_index=True)
        
    ic(mergedf)

    filtered_rows = mergedf[mergedf.apply(lambda row: row.astype(str).str.contains('Carryover').any(), axis=1)]
    
    # 筛选包含 '最终浓度' 关键词的列
    final_concentration_columns = [col for col in mergedf.columns if '最终浓度' in col or '样品_名称' in col]
    
    # 筛选对应的列
    filtered_df = filtered_rows[final_concentration_columns]

    df = filtered_df

    df.rename(columns={'样品_名称': 'Sample Name'}, inplace=True)

    # 修改列名
    df.columns = [rename_column(col) for col in df.columns]

    # 修改列名，替换'_最终浓度'为''
    df.rename(columns=lambda x: x.replace('_最终浓度', ''), inplace=True)

    # 针对每一列的值，取有效位数
    df = apply_effectnum(df, Digits)

    # 确保所有值都可以转换为 Decimal
    for col in df.columns[1:]:
        df[col] = pd.to_numeric(df[col], errors='coerce')

    # 计算C1mean（第1,4,7行组成的列表的均值）
    C1mean = df.iloc[[0,3,6], 1:].apply(lambda x: mean(x)).astype(float)

    # 计算C3mean（第3,6,9行组成的列表的均值）
    C3mean = df.iloc[[2,5,8], 1:].apply(lambda x: mean(x)).astype(float)

    # 计算SD1（第2、3、10、11、12行组成的列表的标准差）
    EndResult = (C3mean-C1mean)/C1mean*100
    ic(EndResult)

    C1mean_newround = [new_round(num, 2) for num in C1mean.tolist()]
    C3mean_newround = [new_round(num, 2) for num in C3mean.tolist()]
    EndResult_newround = [new_round(num, 2) for num in EndResult.tolist()]

    new_rows = pd.DataFrame([
        ['C1mean'] + C1mean_newround,
        ['C3mean'] + C3mean_newround,
        ['(C3mean-C1mean)/C1mean'] + EndResult_newround,
    ], columns=df.columns)

    # 将新行附加到数据框的末尾
    df = pd.concat([df, new_rows], ignore_index=True)

    # 针对每一列的值，取有效位数
    df = apply_effectnum2(df, Digits)
    ic(df)

    # 将数据框转换为 HTML 表格
    df_html = df.to_html(index=False)
    df_title = "携带效应实验数据"

    verify_result = "通过!"
    verify_color = "green"

    last_row = df.iloc[-1, 1:].astype(float)
    result = all(last_row < 20)

    if result:
        verify_result = "通过!"
        verify_color = "green"
    else:
        verify_result = "不通过!"
        verify_color = "red"
    
    # 将数据存储到模型中
    store_dataframes_in_model_UOA(reportinfo, df)

    return {'df_html': df_html,'df_title': df_title,'verify_result': verify_result,'verify_color': verify_color}  


def Carryover_AACC_fileread_21(files,reportinfo,Digits):
    for file in files:

        # 读取CSV文件并筛选指定列
        df = pd.read_csv(file, skiprows=2,usecols=select_columns)

        # 删除数据框前两行（上下限）
        df = df.drop([0, 1])

        # 修改列名，删除 '-N_target' 字段
        df.columns = [rename_column(col) for col in df.columns]

        # 针对每一列的值，取有效位数
        df = apply_effectnum(df, Digits)

        # 确保所有值都可以转换为 Decimal
        for col in df.columns[1:]:
            df[col] = pd.to_numeric(df[col], errors='coerce')
        

        # 计算X1（第2、3、10、11、12行组成的列表的均值）
        x1 = df.iloc[[1, 2, 9, 10, 11], 1:].apply(lambda x: mean(x)).astype(float)

        # 计算X2（第6、9、15、18、21行组成的列表的均值）
        x2 = df.iloc[[5, 8, 14, 17, 20], 1:].apply(lambda x: mean(x)).astype(float)

        # 计算SD1（第2、3、10、11、12行组成的列表的标准差）
        sd1 = df.iloc[[1, 2, 9, 10, 11], 1:].apply(lambda x: sd(x)).astype(float)

        # 计算X2-X1-3*SD1
        x2_x1_3sd1 = x2 - x1 - 3 * sd1
        x2_x1_3sd1 = x2_x1_3sd1.apply(lambda x: float(new_round(x)))

        new_rows = pd.DataFrame([
            ['X1'] + x1.tolist(),
            ['X2'] + x2.tolist(),
            ['SD1'] + sd1.tolist(),
            ['X2-X1-3*SD1'] + x2_x1_3sd1.tolist()
        ], columns=df.columns)
        ic(df)

        # 将新行附加到数据框的末尾
        df = pd.concat([df, new_rows], ignore_index=True)
        ic(df)

        # 将数据框转换为 HTML 表格
        df_html = df.to_html(index=False)
        df_title = "携带效应实验数据"

        verify_result = "通过!"
        verify_color = "green"

        last_row = df.iloc[-1, 1:].astype(float)
        result = all(last_row < 0)

        if result:
            verify_result = "通过!"
            verify_color = "green"
        else:
            verify_result = "不通过!"
            verify_color = "red"

        # 将数据存储到模型中
        store_dataframes_in_model(reportinfo, df)

    return {'df_html': df_html,'df_title':df_title,'verify_result': verify_result,'verify_color': verify_color}

# 携带效应数据关联进入最终报告
def related_Carryover(id,Digitsdict,DigitsList,Digits,Project):

    # 1 9个样本的做法

    # 定义需要生成的字典
    Carryover_dict = {}  # 最终需要的字典
    Carryover_way = 0 # 携带效应做法
    
    try:
        # 1 基础数据抓取
        Carryover_data = Carryover.objects.filter(reportinfo_id=id)
        Carryover_data2 = Carryover2.objects.filter(reportinfo_id=id)

        if Carryover_data:
            Carryover_way = 9
            # 化合物列表
            Carryover_norm = []
            for i in Carryover_data:
                if i.norm not in Carryover_norm:
                    Carryover_norm.append(i.norm)

            # 携带效应系统编号列表
            Carryover_systermnum = []
            for i in Carryover_data:
                if i.systermnum not in Carryover_systermnum:
                    Carryover_systermnum.append(i.systermnum)

            for i in Carryover_norm:
                middle_dict = {}  # 每个化合物的数据字典
                for j in Carryover_systermnum:
                    middle_list = []  # 每个化合物下每个系统编号的数据列表
                    middle_table = Carryover.objects.filter(reportinfo_id=id, norm=i, systermnum=j)
                    for item in middle_table:
                        if Project == '尿液有机酸':
                            middle_list.append(effectnum(item.C1_1, Digits))
                            middle_list.append(effectnum(item.C2_1, Digits))
                            middle_list.append(effectnum(item.C3_1, Digits))
                            middle_list.append(effectnum(item.C1_2, Digits))
                            middle_list.append(effectnum(item.C2_2, Digits))
                            middle_list.append(effectnum(item.C3_2, Digits))
                            middle_list.append(effectnum(item.C1_3, Digits))
                            middle_list.append(effectnum(item.C2_3, Digits))
                            middle_list.append(effectnum(item.C3_3, Digits))
                            middle_list.append(item.C1mean)
                            middle_list.append(item.C3mean)
                            middle_list.append(new_round(item.bias, 2))
                        else:
                            # 没有为每个化合物单独设置有效位数，则调用通用性设置
                            if Digitsdict == {}:
                                middle_list.append(item.C1_1)
                                middle_list.append(item.C2_1)
                                middle_list.append(item.C3_1)
                                middle_list.append(item.C1_2)
                                middle_list.append(item.C2_2)
                                middle_list.append(item.C3_2)
                                middle_list.append(item.C1_3)
                                middle_list.append(item.C2_3)
                                middle_list.append(item.C3_3)
                                middle_list.append(item.C1mean)
                                middle_list.append(item.C3mean)
                                middle_list.append(new_round(item.bias, 2))

                            elif list(Digitsdict.values())[0] == None:
                                middle_list.append(item.C1_1)
                                middle_list.append(item.C2_1)
                                middle_list.append(item.C3_1)
                                middle_list.append(item.C1_2)
                                middle_list.append(item.C2_2)
                                middle_list.append(item.C3_2)
                                middle_list.append(item.C1_3)
                                middle_list.append(item.C2_3)
                                middle_list.append(item.C3_3)
                                middle_list.append(item.C1mean)
                                middle_list.append(item.C3mean)
                                middle_list.append(new_round(item.bias, 2))
                                
                            # 为每个化合物单独设置了有效位数，则调用每个化合物的设置
                            else:
                                middle_list.append(effectnum(item.C1_1, Digitsdict[i]))
                                middle_list.append(effectnum(item.C2_1, Digitsdict[i]))
                                middle_list.append(effectnum(item.C3_1, Digitsdict[i]))
                                middle_list.append(effectnum(item.C1_2, Digitsdict[i]))
                                middle_list.append(effectnum(item.C2_2, Digitsdict[i]))
                                middle_list.append(effectnum(item.C3_2, Digitsdict[i]))
                                middle_list.append(effectnum(item.C1_3, Digitsdict[i]))
                                middle_list.append(effectnum(item.C2_3, Digitsdict[i]))
                                middle_list.append(effectnum(item.C3_3, Digitsdict[i]))
                                middle_list.append(item.C1mean)
                                middle_list.append(item.C3mean)
                                middle_list.append(new_round(item.bias, 2))

                    middle_dict[j] = middle_list
                Carryover_dict[i] = middle_dict

            Carryover_conclusion = "(C3mean-C1mean)/C1mean均小于20%，说明系统无携带效应，满足检测要求。"

            # 单系统,每行最多排列7个化合物，如超过7个，需拆分表格
            if len(Carryover_systermnum) == 1:
                d = Carryover_dict
                if len(Carryover_norm) <= 7:
                    d_reshape = {}
                    d_reshape["table1"] = d

                elif len(d) > 7 and len(d) <= 14:  # 7-14，拆分为两个table
                    d_reshape = {}
                    if len(d) % 2 == 0:  # 如果是奇数，第一个表格多一个
                        d_reshape["table1"] = dict(list(d.items())[:len(d)//2+1])
                        d_reshape["table2"] = dict(list(d.items())[len(d)//2+1:])
                    else:  # 如果是偶数，两个表格平分
                        d_reshape["table1"] = dict(list(d.items())[:len(d)//2])
                        d_reshape["table2"] = dict(list(d.items())[len(d)//2:])

                elif len(d) > 14 and len(d) <= 21:  # 14-21，拆分为三个table
                    d_reshape = {}
                    if len(d) == 15 or len(d) == 18 or len(d) == 21:
                        d_reshape["table1"] = dict(list(d.items())[:len(d)//3])
                        d_reshape["table2"] = dict(list(d.items())[len(d)//3:len(d)//3*2])
                        d_reshape["table3"] = dict(list(d.items())[len(d)//3*2:])
                    elif len(d) == 16 or len(d) == 19:
                        d_reshape["table1"] = dict(list(d.items())[:len(d)//3+1])
                        d_reshape["table2"] = dict(list(d.items())[len(d)//3+1:len(d)//3*2+1])
                        d_reshape["table3"] = dict(list(d.items())[len(d)//3*2+1:])
                    elif len(d) == 17 or len(d) == 20:
                        d_reshape["table1"] = dict(list(d.items())[:len(d)//3+1])
                        d_reshape["table2"] = dict(list(d.items())[len(d)//3+1:len(d)//3*2+2])
                        d_reshape["table3"] = dict(list(d.items())[len(d)//3*2+2:])

                elif len(d) > 21 and len(d) <= 28:  # 21-28，拆分为四个table
                    d_reshape = {}
                    if len(d) == 24 or len(d) == 28:
                        d_reshape["table1"] = dict(list(d.items())[:len(d)//4])
                        d_reshape["table2"] = dict(list(d.items())[len(d)//4:len(d)//4*2])
                        d_reshape["table3"] = dict(list(d.items())[len(d)//4*2:len(d)//4*3])
                        d_reshape["table4"] = dict(list(d.items())[len(d)//4*3:])
                elif len(d) == 48:  # 48，拆分为七个table
                    d_reshape = {}
                    d_reshape["table1"] = dict(list(d.items())[:len(d)//7+1])
                    d_reshape["table2"] = dict(list(d.items())[len(d)//7+1:len(d)//7*2+2])
                    d_reshape["table3"] = dict(list(d.items())[len(d)//7*2+2:len(d)//7*3+3])
                    d_reshape["table4"] = dict(list(d.items())[len(d)//7*3+3:len(d)//7*4+4])
                    d_reshape["table5"] = dict(list(d.items())[len(d)//7*4+4:len(d)//7*5+5])
                    d_reshape["table6"] = dict(list(d.items())[len(d)//7*5+5:len(d)//7*6+6])
                    d_reshape["table7"] = dict(list(d.items())[len(d)//7*6+6:])

                colspan_num = []
                for key, value in d_reshape.items():
                    colspan_num.append(len(value))
                
                return {"Carryover_dict": Carryover_dict, "d_reshape": d_reshape, "Systermnum": len(Carryover_systermnum),"Carryover_conclusion": Carryover_conclusion, "colspan_num": colspan_num,"Carryover_way": Carryover_way}

            # 多系统,先不做判断
            else:

                return {"Carryover_dict": Carryover_dict, "normnum": len(Carryover_norm), "Systermnum": len(Carryover_systermnum),"Carryover_conclusion": Carryover_conclusion,"Carryover_way": Carryover_way}

        else:
            Carryover_way = 21

            # 化合物列表
            Carryover_norm = []
            for i in Carryover_data2:
                if i.norm not in Carryover_norm:
                    Carryover_norm.append(i.norm)

            ic(Carryover_norm)
            
            Carryover_dict={}  #最终需要的字典
   
            for i in Carryover_norm:
                middle_list = []  # 每个化合物下的数据列表
                middle_table = Carryover2.objects.filter(reportinfo_id=id, norm=i)
                for item in middle_table:
                    # 没有为每个化合物单独设置有效位数，则调用通用性设置
                    if Digitsdict == {} or list(Digitsdict.values())[0] == None:
                        middle_list.append(item.L01)
                        middle_list.append(item.L02)
                        middle_list.append(item.L03)
                        middle_list.append(item.H04)
                        middle_list.append(item.H05)
                        middle_list.append(item.L06)
                        middle_list.append(item.H07)
                        middle_list.append(item.H08)
                        middle_list.append(item.L09)
                        middle_list.append(item.L10)
                        middle_list.append(item.L11)
                        middle_list.append(item.L12)
                        middle_list.append(item.H13)
                        middle_list.append(item.H14)
                        middle_list.append(item.L15)
                        middle_list.append(item.H16)
                        middle_list.append(item.H17)
                        middle_list.append(item.L18)
                        middle_list.append(item.H19)
                        middle_list.append(item.H20)
                        middle_list.append(item.L21)
                        middle_list.append(item.X1)
                        middle_list.append(item.X2)
                        middle_list.append(effectnum(float(item.X2)-float(item.X1),Digitsdict[i]))
                        middle_list.append(effectnum(item.SD1,Digitsdict[i]))
                        middle_list.append(3*float(item.SD1))
                    # 为每个化合物单独设置了有效位数，则调用每个化合物的设置
                    else:
                        middle_list.append(item.L01)
                        middle_list.append(item.L02)
                        middle_list.append(item.L03)
                        middle_list.append(item.H04)
                        middle_list.append(item.H05)
                        middle_list.append(item.L06)
                        middle_list.append(item.H07)
                        middle_list.append(item.H08)
                        middle_list.append(item.L09)
                        middle_list.append(item.L10)
                        middle_list.append(item.L11)
                        middle_list.append(item.L12)
                        middle_list.append(item.H13)
                        middle_list.append(item.H14)
                        middle_list.append(item.L15)
                        middle_list.append(item.H16)
                        middle_list.append(item.H17)
                        middle_list.append(item.L18)
                        middle_list.append(item.H19)
                        middle_list.append(item.H20)
                        middle_list.append(item.L21)
                        middle_list.append(item.X1)
                        middle_list.append(item.X2)
                        middle_list.append(effectnum(float(item.X2)-float(item.X1),Digitsdict[i]))
                        middle_list.append(effectnum(item.SD1,Digitsdict[i]))
                        middle_list.append(effectnum(3*float(item.SD1),Digitsdict[i]))

                Carryover_dict[i] = middle_list 

            Carryover_conclusion="X2-X1均小于3SD1，说明系统无携带效应，满足检测要求。"

            return {"Carryover_dict":Carryover_dict,"Carryover_conclusion":Carryover_conclusion,"Carryover_way": Carryover_way}


    except:
        pass

def split_dataframe(df, min_cols=6, max_cols=8):
    """将数据框拆分为每个包含 min_cols 到 max_cols 列的小数据框，并确保 'Sample Name' 列始终存在"""
    n_cols = df.shape[1] - 1  # 不包括 'Sample Name' 列
    split_sizes = []

    # 计算拆分后的列数
    while n_cols > 0:
        if n_cols <= max_cols and n_cols >= min_cols:
            split_sizes.append(n_cols)
            break
        else:
            split_sizes.append(min(max_cols, n_cols))
            n_cols -= split_sizes[-1]
    
    cols = df.columns.tolist()
    df_list = []
    start_col = 1  # 从第二列开始，因为第一列是 'Sample Name'

    for size in split_sizes:
        subset_cols = ['实验号'] + cols[start_col:start_col + size]
        df_list.append(df[subset_cols])
        start_col += size
    
    return df_list

def add_classes_to_html(html, row_class, cell_class):
    """给 HTML 表格中的每个 <tr> 和 <td> 元素添加一个 class"""
    # 替换所有不带属性的 <tr>
    html = re.sub(r'<tr>', f'<tr class="{row_class}">', html)
    # 替换所有带 style="text-align: right;" 的 <tr>
    html = re.sub(r'<tr style="text-align: right;">', f'<tr class="{row_class}" style="text-align: right;">', html)
    # 替换所有 <td>
    html = re.sub(r'<td>', f'<td class="{cell_class}">', html)
    return html

def related_Carryover_AACC(id,Digits):
    # 从模型中抓取数据
    Carryover_records = Carryover2.objects.filter(reportinfo_id=id)
    
    data_Carryover = {'实验号': ['L','L','L','H','H','L','H','H','L','L','L','L','H','H','L','H','H','L','H','H','L','X1','X2','3SD1','X2-X1-3SD1']}

    # 初始化列名
    for record in Carryover_records:
        if record.norm not in data_Carryover:
            data_Carryover[record.norm] = [record.L01, record.L02, record.L03, record.H04, record.H05, record.L06, record.H07, record.H08, 
            record.L09, record.L10, record.L11, record.L12, record.H13, record.H14, record.L15, record.H16, 
            record.H17, record.L18, record.H19, record.H20, record.L21, record.X1, record.X2, 3*float(record.SD1),float(record.X2)-float(record.X1)-3*float(record.SD1)]

    df = pd.DataFrame(data_Carryover)

    # 应用 effectnum 函数到数据框的指定范围，排除第一列和最后四行
    for col in df.columns[1:]:
        df.loc[:20, col] = df.loc[:20, col].apply(lambda x: effectnum(x, Digits))
    
    # 将数据框拆分为每个包含6-8列的小数据框
    df_list = split_dataframe(df, 6, 8)

    tableclass = 'PJjmd_Table'
    row_class = "PJjmd_Tabletr"
    cell_class = "tablemaintext"

    # 将每个小数据框转换为 HTML 表格，并设置 class 和 <tr> 和 <td> 的 class
    df_html_list = [add_classes_to_html(df.to_html(index=False, classes=tableclass), row_class, cell_class) for df in df_list]

    if df.empty:
        Carryover_dict = 0
    else:
        Carryover_dict = 1

    return {'df_html_list': df_html_list,'Carryover_dict': Carryover_dict}