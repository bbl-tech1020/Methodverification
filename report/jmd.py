from django.http import HttpResponse, HttpResponseRedirect
import numpy as np
import pandas as pd
import xlrd
from docx import Document
import math
import re
from report.models import *
from report.layout import *
from datetime import datetime
from icecream import ic
from collections import OrderedDict

from report.effectnum import *
from report.data_parser import *
import openpyxl
import chardet

def at_least_two_different(a, b, c):
    if a != 0 and b != 0 and c != 0:
        return (a != b) + (a != c) + (b != c) >= 2
    elif a != 0 and b != 0:
        return a != b
    elif a != 0 and c != 0:
        return a != c
    elif b != 0 and c != 0:
        return b != c
    else:
        return False

# 重复性精密度数据读取
def IntraP_fileread(files,reportinfo,namejmd,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList):

    # 后台数据抓取（最小样本数，最大允许CV,PT化合物名称,有效位数,单位）
    lownumber = AdminInfo_dict["IntraP_MinSampleNum"]
    maxCV = AdminInfo_dict["IntraP_MaxCV"]

    # 后台管理系统-各项目参数设置-PT指标设置里找到是否设置了每个化合物的单位
    PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
    PTnorm = PTAccept_Dict['norm']

    #  第二步:开始文件读取
    '''
    数据读取完毕后,需要生成一个列表jmdone,数据格式如下：
    [ [[化合物1低浓度结果列表],[化合物1中浓度结果列表],[化合物1高浓度结果列表]], [[化合物2低浓度结果列表],[化合物2中浓度结果列表],[化合物2高浓度结果列表]] ]
    '''

    # 设定实验号1，2，3...
    indexone = []
    for i in range(1, 100):
        indexone.append(str(i))

    # 创新第二步需要生成的结果容器
    jmdone = []  # 需要生成的列表
    jmdnum = 0  # 确定一共有多少数据，方便后面判断数据量是否大于20(lownumber)个
    lownum = 0  # 如果低中高中的任一列表为空集，则数字加1，最后html中判断如果数字存在（不为0），则代表该浓度为空列表，无数据，则HTML中不显示
    mediannum = 0
    highnum = 0

    # 初始化FinalDF(DHPR活性项目)
    FinalDF = pd.DataFrame()

    # 各仪器平台及各仪器厂家数据读取
    for file in files:
        if InstrumentPlatform == "液质":
            if InstrumentFactory == "Agilent":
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
                if concindex == []:
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                # 匹配原始数据中与重复性精密度相关(实验号前含有"IntraP-)的行
                for j in range(len(norm)):
                    low = []  # 低浓度列表
                    median = []  # 中浓度列表
                    high = []  # 高浓度列表
                    normlist = []  # 一个化合物的低中高三个浓度合并列表
                    for i in range(len(lines)):  # 循环原始数据中的每一行
                        # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                        if "IntraP-L" in lines[i][nameindex]:
                            if j < 1:  # 如有多个化合物，只循环添加第一个化合物的样本量，否则样本量数目会重复添加
                                jmdnum += 1  # 样本量加1,最终需要将此数目与设定的最小样本数相比
                            low.append(
                                effectnum(lines[i][concindex[j]], DigitsList[j]))
                        elif "IntraP-M" in lines[i][nameindex]:
                            median.append(
                                effectnum(lines[i][concindex[j]], DigitsList[j]))
                        elif "IntraP-H" in lines[i][nameindex]:
                            high.append(
                                effectnum(lines[i][concindex[j]], DigitsList[j]))

                    normlist.append(low)
                    normlist.append(median)
                    normlist.append(high)
                    jmdone.append(normlist)

            elif InstrumentFactory == "岛津":
                content,nameindex,concindex,norm,filtered_row = shimadzu(file)

                for j in range(len(norm)):
                    low = []  # 低浓度列表
                    median = []  # 中浓度列表
                    high = []  # 高浓度列表
                    normlist = []  # 一个化合物的低中高三个浓度合并列表

                    # 处理每个有效化合物
                    start = filtered_row[j][0] + 1  # 数据开始行，从化合物名称下一行开始
                    end = filtered_row[j][1]        # 结束行，直到下一个化合物的开始

                    for i in range(start, end):
                        if len(content[i]) > nameindex:
                            sample_id = content[i][nameindex]

                            if "IntraP-L" in sample_id:
                                if j < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                        jmdnum += 1
                                low.append(effectnum(content[i][concindex], DigitsList[j]))
                            elif "IntraP-M" in sample_id:
                                median.append(effectnum(content[i][concindex], DigitsList[j]))
                            elif "IntraP-H" in sample_id:
                                high.append(effectnum(content[i][concindex], DigitsList[j]))

                    normlist.append(low)
                    normlist.append(median)
                    normlist.append(high)
                    jmdone.append(normlist)

            elif InstrumentFactory == "Waters":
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
                if nameindex == 0 or concindex == 0:
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                for j in range(len(norm)):
                    low = []
                    median = []
                    high = []
                    normlist = []
                    if j < len(norm)-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                        for i in range(norm_row[j], norm_row[j+1]):
                            if "IntraP-L" in file_data.row_values(i)[nameindex]:
                                if j < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                    jmdnum += 1
                                low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                            elif "IntraP-M" in file_data.row_values(i)[nameindex]:
                                median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                            elif "IntraP-H" in file_data.row_values(i)[nameindex]:
                                high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))

                    else:  # 如果是最后一个化合物，索引为该化合物所在行到总行数
                        for i in range(norm_row[j], nrows):
                            if "IntraP-L" in file_data.row_values(i)[nameindex]:
                                if j < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                    jmdnum += 1
                                low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                            elif "IntraP-M" in file_data.row_values(i)[nameindex]:
                                median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                            elif "IntraP-H" in file_data.row_values(i)[nameindex]:
                                high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))

                    normlist.append(low)
                    normlist.append(median)
                    normlist.append(high)
                    jmdone.append(normlist)

            # Thermo厂家需先在后台管理系统中设置本项目的化合物名称，以便查找上传文件中相应化合物的表格
            elif InstrumentFactory == "Thermo":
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

                    low = []
                    median = []
                    high = []
                    normlist = []
                    for i in range(nrows):
                        if "IntraP-L" in file_data.row_values(i)[nameindex]:
                            if index < 1:  # 如有多个化合物，只循环添加第一个化合物的样本量，否则样本量数目会重复添加
                                jmdnum += 1  # 样本量加1
                            low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[index]))
                        elif "IntraP-M" in file_data.row_values(i)[nameindex]:
                            median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[index]))
                        elif "IntraP-H" in file_data.row_values(i)[nameindex]:
                            high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[index]))

                    normlist.append(low)
                    normlist.append(median)
                    normlist.append(high)
                    jmdone.append(normlist)

            # AB厂家需先在后台设置化合物和相应离子对数值，以便判断需要读取的表格（定量表格）和不需要读取的表格(定性表格)
            # 后台管理系统中进行设置时，化合物的设置顺序需与文件中的化合物排列顺序一致，即从上向下进行设置
            # 需安装python-docx包（安装docx会显示无法导入excepions包），pip install python-docx
            elif InstrumentFactory == "AB":
                if normAB == []:
                    error_message = "尚未在后台管理系统中正确设置定量表格标识(如忘记添加“定量”关键词),请设置后重新提交数据!"
                    return {"error_message": error_message}

                # 测试文件中的三个化合物（1  Clozapine定性 (327.2 / 192.2)，Clozapine定量 (327.2 / 270.2);
                #                     2  Sertraline定性 (306.1 / 275.1)，Sertraline定量 (306.1 / 159.1)）
                #                     3  Aripiprazole定性 (448.1 / 176.2),Aripiprazole定量 (448.1 / 285.2)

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
                        ic(paragraphs[i])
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

                    # 浓度一般不会为第一列，若concindex == 0，则未规范设置表格列名
                    if concindex == 0:
                        error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                        return {"error_message": error_message}

                    low = []  # 低浓度列表
                    median = []  # 中浓度列表
                    high = []  # 高浓度列表
                    normlist = []  # 一个化合物的低中高三个浓度合并列表
                    for i in range(len(rowdatagatherlist)):
                        if "IntraP-L" in rowdatagatherlist[i][nameindex]:
                            if k < 1:
                                jmdnum += 1
                            low.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                        elif "IntraP-M" in rowdatagatherlist[i][nameindex]:
                            median.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                        elif "IntraP-H" in rowdatagatherlist[i][nameindex]:
                            high.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))

                    normlist.append(low)
                    normlist.append(median)
                    normlist.append(high)
                    jmdone.append(normlist)

        elif InstrumentPlatform == "液相":
            if InstrumentFactory == "Agilent":

                # .xlsx格式
                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                file_data = data.sheets()[0]  # 默认只读取第一个工作簿
                nrows = file_data.nrows
                ncols = file_data.ncols

                norm = []  # 化合物列表
                norm_row = []  # 化合物所在行
                for j in range(nrows):
                    # 如果某一行的第一个元素为'化合物'，则添加第三个元素进入化合物列表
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
                if nameindex == 0 or concindex == 0:
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                for j in range(len(norm)):
                    low = []  # 低浓度列表
                    median = []  # 中浓度列表
                    high = []  # 高浓度列表
                    normlist = []  # 一个化合物的低中高三个浓度合并列表
                    if j < len(norm)-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                        for i in range(norm_row[j], norm_row[j+1]):
                            if 'VAE' in Project:            
                                if "IntraP-L" in file_data.row_values(i)[nameindex]:
                                    if j < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                        jmdnum += 1
                                    FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                    Result = float(FrontResult)
                                    low.append(effectnum(Result, DigitsList[j]))
                                elif "IntraP-M" in file_data.row_values(i)[nameindex]:
                                    FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                    Result = float(FrontResult)
                                    median.append(effectnum(Result, DigitsList[j]))
                                elif "IntraP-H" in file_data.row_values(i)[nameindex]:
                                    FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                    Result = float(FrontResult)
                                    high.append(effectnum(Result, DigitsList[j]))
                            else:
                                if "IntraP-L" in file_data.row_values(i)[nameindex]:
                                    if j < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                        jmdnum += 1
                                    low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                                elif "IntraP-M" in file_data.row_values(i)[nameindex]:
                                    median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                                elif "IntraP-H" in file_data.row_values(i)[nameindex]:
                                    high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))

                    else:  # 如果是最后一个化合物，索引为该化合物所在行到总行数
                        for i in range(norm_row[j], nrows):
                            if 'VAE' in Project:            
                                if "IntraP-L" in file_data.row_values(i)[nameindex]:
                                    if j < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                        jmdnum += 1
                                    FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                    Result = float(FrontResult)
                                    low.append(effectnum(Result, DigitsList[j]))
                                elif "IntraP-M" in file_data.row_values(i)[nameindex]:
                                    FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                    Result = float(FrontResult)
                                    median.append(effectnum(Result, DigitsList[j]))
                                elif "IntraP-H" in file_data.row_values(i)[nameindex]:
                                    FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[j])
                                    Result = float(FrontResult)
                                    high.append(effectnum(Result, DigitsList[j]))
                            else:
                                if "IntraP-L" in file_data.row_values(i)[nameindex]:
                                    if j < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                        jmdnum += 1
                                    low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                                elif "IntraP-M" in file_data.row_values(i)[nameindex]:
                                    median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))
                                elif "IntraP-H" in file_data.row_values(i)[nameindex]:
                                    high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[j]))

                    normlist.append(low)
                    normlist.append(median)
                    normlist.append(high)
                    jmdone.append(normlist)

        elif InstrumentPlatform == "ICP-MS":
            # ICP-MS平台Agilent厂家需先在后台管理系统中设置本项目的化合物名称，以便查找上传文件中相应化合物的表格
            if InstrumentFactory == "Agilent":
                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                file_data = data.sheets()[0]
                nrows = file_data.nrows
                ncols = file_data.ncols

                # 从第一行确定化合物名称
                norm = []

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
                
                ic(concindex)

                # 未规范设置表格列名
                if nameindex == 0 or concindex == []:
                    error_message = "未规范设置文件列名，请检查并规范设置后重新提交数据!"
                    return {"error_message": error_message}

                # 匹配原始数据中与精密度相关(实验号前含有"IntraP-L-"或"IntraP-L-"或"IntraP-H")的行
                for j in range(len(concindex)):
                    low = []  # 低浓度列表
                    median = []  # 中浓度列表
                    high = []  # 高浓度列表
                    normlist = []  # 一个化合物的低中高三个浓度合并列表
                    for i in range(2, nrows):
                        if "PN-L" in file_data.row_values(i)[nameindex]:
                            if j < 1:
                                jmdnum += 1
                            low.append(effectnum(file_data.row_values(i)[concindex[j]], DigitsList[j]))
                        elif "PN-M" in file_data.row_values(i)[nameindex]:
                            median.append(effectnum(file_data.row_values(i)[concindex[j]], DigitsList[j]))
                        elif "PN-H" in file_data.row_values(i)[nameindex]:
                            high.append(effectnum(file_data.row_values(i)[concindex[j]], DigitsList[j]))

                    normlist.append(low)
                    normlist.append(median)
                    normlist.append(high)
                    jmdone.append(normlist)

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
            MiddleDF = MiddleDF.iloc[:, :4]

            ic(MiddleDF)

            # 重命名列名
            MiddleDF.columns = ['SampleName', 'Time', 'DHPR400', 'DHPR500']
            
            # 合并到FinalDF中
            FinalDF = pd.concat([FinalDF, MiddleDF], ignore_index=True)

    if InstrumentPlatform == "UV":
        # 转换数据框为所需格式的字典
        def convert_df_to_dict(df):
            # 初始化目标字典结构
            target_dict = {'DHPR活性': []}
            
            # 获取除了'ID'之外的所有列名
            columns_to_process = df.columns.difference(['ID'])
            
            # 遍历数据框的每一行
            for index, row in df.iterrows():
                # 动态构建每行的数据转换为列表，包含'ID'和其他所有列的值
                converted_row = [row['ID']] + [str(row[col]) for col in columns_to_process]
                
                # 添加到字典的列表中
                target_dict['DHPR活性'].append(converted_row)
            
            return target_dict

        ic(DigitsList)
        FinalDF['DHPR400'] = FinalDF['DHPR400'].str.split(',').str.get(1)
        FinalDF['DHPR500'] = FinalDF['DHPR500'].str.split(',').str.get(1)

        # 对 SampleName 列，用 '.kin' 进行切割，保留切割后的字符串
        FinalDF['SampleName'] = FinalDF['SampleName'].apply(lambda x: x.split('.kin')[0])

        # FinalDF['DHPR400'] = FinalDF['DHPR400'].apply(lambda x: effectnum(x, DigitsList[0]))
        # FinalDF['DHPR500'] = FinalDF['DHPR500'].apply(lambda x: effectnum(x, DigitsList[0]))

        # 将 'DHPR400' 和 'DHPR500' 列转换为数值类型
        FinalDF['DHPR400'] = pd.to_numeric(FinalDF['DHPR400'])
        FinalDF['DHPR500'] = pd.to_numeric(FinalDF['DHPR500'])

        # 增加一列新列 'result'
        FinalDF['result'] = (FinalDF['DHPR500'] - FinalDF['DHPR400']) * 142.86 * 0.67 / 100 * 60
        FinalDF['result'] = FinalDF['result'].apply(lambda y: effectnum(y, DigitsList[0]))
        FinalDF['result'] = pd.to_numeric(FinalDF['result'])

        # 删除 'Time'、'DHPR400' 和 'DHPR500' 列
        FinalDF.drop(['Time', 'DHPR400', 'DHPR500'], axis=1, inplace=True)

        # 统计含有 'IntraP-L' 和 'IntraP-M' 的行数
        if namejmd=="重复性精密度":
            count_L = FinalDF['SampleName'].str.contains('IntraP-L').sum()
            count_M = FinalDF['SampleName'].str.contains('IntraP-M').sum()
            count_H = FinalDF['SampleName'].str.contains('IntraP-H').sum()
        else:
            count_L = FinalDF['SampleName'].str.contains('InterP-L').sum()
            count_M = FinalDF['SampleName'].str.contains('InterP-M').sum()
            count_H = FinalDF['SampleName'].str.contains('InterP-H').sum()
        
        if at_least_two_different(count_L, count_M, count_H):
            error_message = "各浓度水平数样本数不相等，请检查后重新提交数据!"
            return {"error_message": error_message}
        else:
            # 提取ID和type
            FinalDF['ID'] = FinalDF['SampleName'].apply(lambda x: x[-2:] if len(x) == 11 else x[-1])
            FinalDF['Type'] = FinalDF['SampleName'].apply(lambda x: x[-4] if len(x) == 11 else x[-3])

            # 创建新的数据框
            new_FinalDF = pd.pivot_table(FinalDF, index='ID', columns='Type', values='result', aggfunc='first').reset_index()

            # 将'ID'列转换为整数
            new_FinalDF['ID'] = new_FinalDF['ID'].astype(int)

            # 按照'ID'列进行排序
            new_FinalDF.sort_values(by='ID', inplace=True)
            new_FinalDF.columns.name = None

            jmdnum = len(new_FinalDF)

            # 动态地从数据框中选择除 'ID' 之外的列
            columns_to_process = new_FinalDF.columns[new_FinalDF.columns != 'ID']

            # 对这些列应用自定义函数
            mean_values = [mean(new_FinalDF[col]) for col in columns_to_process]
            std_values = [sd(new_FinalDF[col]) for col in columns_to_process]
            cv_values = [cv(new_FinalDF[col]) for col in columns_to_process]

            # 准备添加到数据框的新行
            mean_row = ['均值'] + mean_values
            std_row = ['标准差'] + std_values
            cv_row = ['CV(%)'] + cv_values

            # 创建这些行的DataFrame，使用原始列名，首列直接使用'ID'作为列名
            summary_rows = pd.DataFrame([mean_row, std_row, cv_row], columns=['ID'] + list(columns_to_process))

            # 转换ID列为字符串类型
            new_FinalDF['ID'] = new_FinalDF['ID'].astype(str)

            # 应用effectnum函数到每一行的L和M列
            for col in columns_to_process:
                new_FinalDF[col] = new_FinalDF[col].apply(lambda x: effectnum(x, 3))

            # 将原数据框与汇总行合并
            JMD_FinalDF = pd.concat([new_FinalDF, summary_rows], ignore_index=True)

            # 执行转换
            jmd_dict = convert_df_to_dict(JMD_FinalDF)

            # 中间精密度不添加均值，标准差和CV
            PJjmd_dict = convert_df_to_dict(new_FinalDF)

            lownum = count_L==0
            mediannum = count_M==0
            highnum = count_H==0      

            insert_list = []
            
            if namejmd=="重复性精密度":
                for key, value in jmd_dict.items():
                    for i in value:
                        if lownum != 0 and mediannum == 0 and highnum == 0:  # 低浓度无数据，中高浓度有数据，只存中高浓度
                            insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], median=i[1], high=i[2]))
                        elif lownum == 0 and mediannum != 0 and highnum == 0:  # 中浓度无数据，低高浓度有数据，只存低高浓度
                            insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], high=i[2]))
                        elif lownum == 0 and mediannum == 0 and highnum != 0:  # 高浓度无数据，低中浓度有数据，只存低中浓度
                            insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], median=i[2]))
                        else:
                            insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], median=i[2], high=i[3]))

                JMD.objects.bulk_create(insert_list)

            else:
                for key, value in PJjmd_dict.items():
                    for i in value:
                        if lownum != 0 and mediannum == 0 and highnum == 0:  # 低浓度无数据，中高浓度有数据，只存中高浓度
                            insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], median=i[1], high=i[2]))
                        elif lownum == 0 and mediannum != 0 and highnum == 0:  # 中浓度无数据，低高浓度有数据，只存低高浓度
                            insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], high=i[2]))
                        elif lownum == 0 and mediannum == 0 and highnum != 0:  # 高浓度无数据，低中浓度有数据，只存低中浓度
                            insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], median=i[2]))
                        else:
                            insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], median=i[2], high=i[3]))

                JMD.objects.bulk_create(insert_list)

        return {"jmd_dict":jmd_dict,"lownumber": lownumber,"namejmd": namejmd, "jmdnum": jmdnum, "lownumber": lownumber, "maxCV": maxCV, "lownum": lownum, "mediannum": mediannum, "highnum": highnum}
        
        ########文件读取完毕#######


    #  第三步:计算平均值，标准差，CV

    '''
    注释2:最终需要生成一个字典jmd_dict,分别对应不同化合物的数据，数据格式如下：
    {化合物1:[[SAMPLE1结果列表],[SAMPLE2结果列表],[SAMPLE3结果列表]...],化合物2:[[SAMPLE1结果列表],[SAMPLE2结果列表],[SAMPLE3结果列表]...]}
    '''
    # 创新第三步需要生成的结果容器
    jmd_dict = {}

    # 先判断低中高三个浓度是否都有数据。如果低中高中的任一列表为空集，则数字加1，最后html中判断如果数字存在（不为0），则代表该浓度为空列表，无数据，则HTML中不显示
    for i in jmdone:
        if i[0] == []:  # 按第二步添加列表的顺序,i[0]为低浓度,i[1]为中浓度,i[2]为高浓度
            lownum += 1
        elif i[1] == []:
            mediannum += 1
        elif i[2] == []:
            highnum += 1

    # 在jmdone列表里添加实验号
    jmdtwo = []
    for i in jmdone:
        normlist2 = []
        for j in range(len(i[0])):
            group = []
            group.append(indexone[j])
            for k in i:
                if k != []:  # 可能没有低中高浓度的其中一个或几个,所以需要进行判断
                    group.append(k[j])
            normlist2.append(group)
        jmdtwo.append(normlist2)

    # 计算均值，标准差，CV
    meanlist = []  # 均值列表,可能不止一个化合物,格式为[ ["均值",低浓度均值,中浓度均值,高浓度均值], ["均值",低浓度均值,中浓度均值,高浓度均值] ]
    sdlist = []  # 标准差列表
    cvlist = []  # cv列表
    cvjudgenum = 0  # 判断超过cv上限的值有多少个，不管有几个化合物，只要此值大于1，都不将数据保存到数据库
    for i in jmdone:
        meangroup = ["均值"]
        sdgroup = ["标准差"]
        cvgroup = ["CV(%)"]
        for j in i:
            if j != []:
                j2 = list(map(float, j))  # 列表中的字符串转换为浮点数
                meangroup.append(mean(j2))
                sdgroup.append(sd(j2))
                cvgroup.append(cv(j2))
        meanlist.append(meangroup)
        sdlist.append(sdgroup)
        cvlist.append(cvgroup)

    # 列表末尾添加均值,标准差,CV
    for i in range(len(jmdtwo)):
        jmdtwo[i].append(meanlist[i])
        jmdtwo[i].append(sdlist[i])
        jmdtwo[i].append(cvlist[i])

    # 添加键到字典中
    for i in range(len(norm)):
        jmd_dict[norm[i]] = jmdtwo[i]

    #  第四步:数据存入数据库
    # 样本量大于最小样本量，并且超过cv上限的值等于0才将数据存入数据库中
    if cvjudgenum == 0 and jmdnum >= lownumber:
        insert_list = []
        for key, value in jmd_dict.items():
            for i in value:
                if lownum != 0 and mediannum == 0 and highnum == 0:  # 低浓度无数据，中高浓度有数据，只存中高浓度
                    insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], median=i[1], high=i[2]))
                elif lownum == 0 and mediannum != 0 and highnum == 0:  # 中浓度无数据，低高浓度有数据，只存低高浓度
                    insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], high=i[2]))
                elif lownum == 0 and mediannum == 0 and highnum != 0:  # 高浓度无数据，低中浓度有数据，只存低中浓度
                    insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], median=i[2]))
                else:
                    insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], median=i[2], high=i[3]))

        JMD.objects.bulk_create(insert_list)
    else:
        if DetectionPlatform=="研发与创新平台":
            insert_list = []
            for key, value in jmd_dict.items():
                for i in value:
                    if lownum != 0 and mediannum == 0 and highnum == 0:  # 低浓度无数据，中高浓度有数据，只存中高浓度
                        insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], median=i[1], high=i[2]))
                    elif lownum == 0 and mediannum != 0 and highnum == 0:  # 中浓度无数据，低高浓度有数据，只存低高浓度
                        insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], high=i[2]))
                    elif lownum == 0 and mediannum == 0 and highnum != 0:  # 高浓度无数据，低中浓度有数据，只存低中浓度
                        insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], median=i[2]))
                    else:
                        insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], median=i[2], high=i[3]))

            JMD.objects.bulk_create(insert_list)

    return {'jmd_dict': jmd_dict, "namejmd": namejmd, "jmdnum": jmdnum, "lownumber": lownumber, "maxCV": maxCV, "lownum": lownum, "mediannum": mediannum, "highnum": highnum}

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

def calculate_stats(df):
    means = df.iloc[:, 1:].apply(mean)
    stds = df.iloc[:, 1:].apply(sd)
    cvs = df.iloc[:, 1:].apply(cv)

    # 将统计结果添加到数据框
    stats = {
        'Sample Name': ['均值', '标准差', 'CV(%)'],
    }
    for col in df.columns[1:]:
        stats[col] = [means[col], stds[col], cvs[col]]

    stats_df = pd.DataFrame(stats)

    # 合并原始数据框和统计结果
    df = pd.concat([df, stats_df], ignore_index=True)
    return df, cvs

# 检查每列的 CV 值是否都在 20 以内
def check_cv(cvs):
    return all(float(value) < 25 for value in cvs.values)

def store_dataframes_in_model_AACC(reportinfo, namejmd, df_L, df_H):
    # 创建一个列表来存储要创建的 JMD 实例
    jmd_instances = []

    for idx, row in df_L.iterrows():
        experiment_num = row['Sample Name']
        if experiment_num in ['均值', '标准差', 'CV(%)']:
            experiment_num = row['Sample Name']
        else:
            experiment_num = str(idx + 1)

        for col in df_L.columns[1:]:
            jmd_instance = JMD(
                reportinfo=reportinfo,
                Experimentnum=experiment_num,
                norm=col,
                namejmd=namejmd,
                low=new_round(row[col],2),
                median='',  # 空数据框
                high=new_round(df_H.at[idx, col],2)
            )
            jmd_instances.append(jmd_instance)

    # 使用 bulk_create 方法批量创建实例
    JMD.objects.bulk_create(jmd_instances)

def store_dataframes_in_model_VLCFA(reportinfo, namejmd, df_L, df_H,Project,Digits):
    if namejmd=='中间精密度':
        # 使用drop方法删除最后三行
        df_L = df_L.drop(df_L.index[-3:])
        df_H = df_H.drop(df_H.index[-3:])

    # 创建一个列表来存储要创建的 JMD 实例
    jmd_instances = []

    if Project == '极长链脂肪酸':
        for idx, row in df_L.iterrows():
            experiment_num = row['Sample Name']
            if experiment_num in ['均值', '标准差', 'CV(%)']:
                experiment_num = row['Sample Name']
            else:
                experiment_num = str(idx + 1)

            for col in df_L.columns[1:]:
                jmd_instance = JMD(
                    reportinfo=reportinfo,
                    Experimentnum=experiment_num,
                    norm=col,
                    namejmd=namejmd,
                    low=effectnum(row[col],Digits),
                    median='',  # 空数据框
                    high=effectnum(df_H.at[idx, col],Digits)
                )
                jmd_instances.append(jmd_instance)
    
    else:
        for idx, row in df_L.iterrows():
            experiment_num = row['Sample Name']
            if experiment_num in ['均值', '标准差', 'CV(%)']:
                experiment_num = row['Sample Name']
            else:
                experiment_num = str(idx + 1)

            for col in df_L.columns[1:]:
                jmd_instance = JMD(
                    reportinfo=reportinfo,
                    Experimentnum=experiment_num,
                    norm=col,
                    namejmd=namejmd,
                    low=new_round(row[col],2),
                    median='',  # 空数据框
                    high=new_round(df_H.at[idx, col],2)
                )
                jmd_instances.append(jmd_instance)

    # 使用 bulk_create 方法批量创建实例
    JMD.objects.bulk_create(jmd_instances)

def store_dataframes_in_model_UOA(reportinfo, namejmd, df):
    # 创建一个列表来存储要创建的 JMD 实例
    jmd_instances = []

    for idx, row in df.iterrows():
        experiment_num = row['Sample Name']
        if experiment_num in ['均值', '标准差', 'CV(%)']:
            experiment_num = row['Sample Name']
        else:
            experiment_num = str(idx + 1)

        for col in df.columns[1:]:
            jmd_instance = JMD(
                reportinfo=reportinfo,
                Experimentnum=experiment_num,
                norm=col,
                namejmd=namejmd,
                low='',
                median=row[col],  # 空数据框
                high=''
            )
            jmd_instances.append(jmd_instance)

    # 使用 bulk_create 方法批量创建实例
    JMD.objects.bulk_create(jmd_instances)

# 氨基酸和酰基肉碱重复性精密度函数
def JMD_AAAC_fileread(files,reportinfo,namejmd,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,AdminInfo_dict,Digits):

    for file in files:

        # 读取CSV文件并筛选指定列
        df = pd.read_csv(file, skiprows=2,usecols=select_columns)
        ic(df)

        # 删除数据框前两行（上下限）
        df = df.drop([0, 1])

        # 修改列名
        df.columns = [rename_column(col) for col in df.columns]

        # 针对每一列的值，取有效位数
        df = apply_effectnum(df, Digits)

        # 确保所有值都可以转换为 Decimal
        for col in df.columns[1:]:
            df[col] = pd.to_numeric(df[col], errors='coerce')

        # 拆分低高浓度数据框
        if namejmd == "重复性精密度":
            df_L = df[df['Sample Name'].str.contains('IntraP-L')]
            df_H = df[df['Sample Name'].str.contains('IntraP-H')]
        else:
            df_L = df[df['Sample Name'].str.contains('InterP-L')]
            df_H = df[df['Sample Name'].str.contains('InterP-H')]

        # 计算并合并统计结果
        df_L, cvs_L = calculate_stats(df_L)
        df_H, cvs_H = calculate_stats(df_H)

        cv_result_L = check_cv(cvs_L)
        cv_result_H = check_cv(cvs_H)

        verify_result = "通过!"
        verify_color = "green"

        if not cv_result_L or not cv_result_H:
            verify_result = "不通过!"
            verify_color = "red"

        # 将数据框转换为 HTML 表格
        df_L_html = df_L.to_html(index=False)
        df_H_html = df_H.to_html(index=False)

        df_L_title = namejmd + "实验数据（低水平）"
        df_H_title = namejmd + "实验数据（高水平）"

        # 将数据存储到模型中
        store_dataframes_in_model_AACC(reportinfo, namejmd, df_L, df_H)
    return {'df_L_html': df_L_html,'df_H_html': df_H_html,'df_L_title': 'DataFrame with Statistics for IntraP-L','df_H_title': 'DataFrame with Statistics for IntraP-H','verify_result': verify_result,'verify_color': verify_color}

# 提取列名中的汉字
def extract_chinese(text):
    return ''.join(re.findall(r'[\u4e00-\u9fff]+', text))

def JMD_UOA_fileread(files,reportinfo,namejmd,Digits):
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
            # df['异戊酰甘氨酸'] = df[target_columns[0]] + df[target_columns[1]]

            # 1. 取出这两列为 Python 列表
            col_a = df[target_columns[0]].tolist()
            col_b = df[target_columns[1]].tolist()

            # 2. 逐行相加（用 float() 转换避免类型冲突）
            sum_vals = [float(a) + float(b) for a, b in zip(col_a, col_b)]

            # 3. 创建一个新 Series
            sum_series = pd.Series(sum_vals, name="异戊酰甘氨酸")

            # 4. 用 concat 横向拼接到原 DataFrame
            #    (这样不会调用 df[...] = ... 那条“插入列”的路径)
            df = pd.concat([df, sum_series], axis=1)

            # 删除原有的两列
            df.drop(columns=target_columns, inplace=True)
        else:
            print("找不到包含'异戊酰甘氨酸'的两列数据")

        # 更新列名(只取中文)
        df.columns = [extract_chinese(col) for col in df.columns]

        # 在最前面添加一列行索引
        # df.insert(0, 'Sample Name', range(1, len(df) + 1))

        # 在最前面添加一列行索引
        sample_series = pd.Series(range(1, len(df) + 1), name="Sample Name")

        # 把这列和 df 拼起来
        df = pd.concat([sample_series, df], axis=1)

        # 针对每一列的值，取有效位数
        df = apply_effectnum(df, Digits)

        # 确保所有值都可以转换为 Decimal
        for col in df.columns[1:]:
            df[col] = pd.to_numeric(df[col], errors='coerce')

        df, cvs = calculate_stats(df)

        cv_result = check_cv(cvs)

        verify_result = "通过!"
        verify_color = "green"

        if not cv_result:
            verify_result = "不通过!"
            verify_color = "red"
        
        # 将数据框转换为 HTML 表格
        df_html = df.to_html(index=False)
        df_title = 'UOA'+namejmd+'实验数据'
        
        store_dataframes_in_model_UOA(reportinfo, namejmd, df)
        ic(df)

    return {'df_html': df_html,'df_title': 'UOA重复性精密度实验数据','verify_result': verify_result,'verify_color': verify_color}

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

def JMD_VLCFA_fileread(files,reportinfo,Project,namejmd,Digits):
    mergedf = pd.DataFrame()
    for file in files:
        df = read_and_process_excel(file)
        ic(df)
        mergedf = pd.concat([mergedf, df], ignore_index=True)
        
    ic(mergedf)

    # 筛选包含 'IntraP' 或'InterP'关键词的行
    if namejmd == "重复性精密度":
        filtered_rows = mergedf[mergedf.apply(lambda row: row.astype(str).str.contains('IntraP').any(), axis=1)]
    else:
        filtered_rows = mergedf[mergedf.apply(lambda row: row.astype(str).str.contains('InterP').any(), axis=1)]
    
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

    # 拆分低高浓度数据框
    if namejmd == "重复性精密度":
        df_L = df[df['Sample Name'].str.contains('IntraP-L')]
        df_H = df[df['Sample Name'].str.contains('IntraP-H')]
    else:
        df_L = df[df['Sample Name'].str.contains('InterP-L')]
        df_H = df[df['Sample Name'].str.contains('InterP-H')]

    # 计算并合并统计结果
    df_L, cvs_L = calculate_stats(df_L)
    df_H, cvs_H = calculate_stats(df_H)

    cv_result_L = check_cv(cvs_L)
    cv_result_H = check_cv(cvs_H)

    verify_result = "通过!"
    verify_color = "green"

    if not cv_result_L or not cv_result_H:
        verify_result = "不通过!"
        verify_color = "red"

    # 将数据框转换为 HTML 表格
    df_L_html = df_L.to_html(index=False)
    df_H_html = df_H.to_html(index=False)

    df_L_title = namejmd + "实验数据（低水平）"
    df_H_title = namejmd + "实验数据（高水平）"

    # 将数据存储到模型中
    store_dataframes_in_model_VLCFA(reportinfo, namejmd, df_L, df_H,Project,Digits)
    return {'df_L_html': df_L_html,'df_H_html': df_H_html,'df_L_title': df_L_title,'df_H_title': df_H_title,'verify_result': verify_result,'verify_color': verify_color}


def JMD_RBC_fileread(files,reportinfo,Project,namejmd,Digits):
    mergedf = pd.DataFrame()

    for file in files:
        df = pd.read_excel(file)
        

        # 过滤列名包含指定关键词的列
        filtered_columns = [col for col in df.columns if 'IntraP' in col or 'InterP' in col or '化合物方法' in col]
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
    # df.iloc[:, 1:] = df.iloc[:, 1:].applymap(lambda x: effectnum(x, Digits))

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

    # 拆分低高浓度数据框
    if namejmd == "重复性精密度":
        df_L = df[df['Sample Name'].str.contains('IntraP-L')]
        df_H = df[df['Sample Name'].str.contains('IntraP-H')]
    else:
        df_L = df[df['Sample Name'].str.contains('InterP-L')]
        df_H = df[df['Sample Name'].str.contains('InterP-H')]
    
    # 计算并合并统计结果
    df_L, cvs_L = calculate_stats(df_L)
    df_H, cvs_H = calculate_stats(df_H)

    cv_result_L = check_cv(cvs_L)
    cv_result_H = check_cv(cvs_H)

    verify_result = "通过!"
    verify_color = "green"

    if not cv_result_L or not cv_result_H:
        verify_result = "不通过!"
        verify_color = "red"

    # 将数据框转换为 HTML 表格
    df_L_html = df_L.to_html(index=False)
    df_H_html = df_H.to_html(index=False)

    df_L_title = namejmd + "实验数据（低水平）"
    df_H_title = namejmd + "实验数据（高水平）"

    # 将数据存储到模型中
    if namejmd == '重复性精密度':
        store_dataframes_in_model_AACC(reportinfo, namejmd, df_L, df_H)
    else:
        store_dataframes_in_model_VLCFA(reportinfo, namejmd, df_L, df_H,Project,Digits)

    return {'df_L_html': df_L_html,'df_H_html': df_H_html,'df_L_title': 'DataFrame with Statistics for IntraP-L','df_H_title': 'DataFrame with Statistics for IntraP-H','verify_result': verify_result,'verify_color': verify_color}


# 中间精密度数据读取
def InterP_fileread(files,reportinfo,namejmd,DetectionPlatform,InstrumentPlatform,InstrumentFactory,Project,normAB,ZP_Method_precursor_ion,ZP_Method_product_ion,AdminInfo_dict,DigitsList):

    # 后台数据抓取（最小样本数，最大允许CV,PT化合物名称,有效位数,单位）
    lownumber = AdminInfo_dict["InterP_MinSampleNum"]
    maxCV = AdminInfo_dict["InterP_MaxCV"]
    CompoundsNum = AdminInfo_dict["CompoundsNum"]  # 化合物个数

    # 后台管理系统-各项目参数设置-PT指标设置里找到是否设置了每个化合物的单位
    PTAccept_Dict = AdminInfo_dict["PTAccept_Dict"]
    PTnorm = PTAccept_Dict['norm']

    #  第二步:开始文件读取
    '''
    注释1:csv,txt,xlsx,docx 4种格式数据读取完毕后,需要生成一个列表jmdone,数据格式如下：
    print(jmdone):
    [ [[D3low],[D3median],[D3high]], [[D2low],[D2median],[D2high]] ]
    '''

    # 自己设定实验号1，2，3...
    indexone = []
    for i in range(1, 100):
        indexone.append(str(i))

    # 头部定义相关需要提取生成的结果
    jmdone = []  # 定义需要生成的列表
    jmdnum = 0  # 确定一共有多少数据，方便后面判断数据量是否大于20(number)个
    lownum = 0  # 低浓度数据量，如果低浓度数据量为0，则在前端模板不显示，也不将数据存入数据库，下同
    mediannum = 0
    highnum = 0
    norm = []  # 指标列表


    for k in range(CompoundsNum):
        low = []  # 低浓度列表
        median = []  # 中浓度列表
        high = []  # 高浓度列表
        normlist = []  # 一个化合物的低中高三个浓度合并列表
        for index,file in enumerate(files):
            if InstrumentPlatform == "液质":
                if InstrumentFactory == "Agilent":
                    # 1 读取csv文件（Agilent）https://www.jianshu.com/p/0d15ed85df2b
                    file.seek(0)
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
                    if k < 1 and index < 1:   # 第一个循环即可确定，无需重复循环占用内存空间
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

                    # 匹配原始数据中与重复性精密度相关(实验号前含有"InterP-)的行
                    for i in range(len(lines)):  # 循环原始数据中的每一行
                        # 如果实验号命名方式匹配上，则在相应列表中添加相应数据
                        if "InterP-L" in lines[i][nameindex]:
                            if k < 1:  # 如有多个化合物，只循环添加第一个化合物的样本量，否则样本量数目会重复添加
                                jmdnum += 1  # 样本量加1,最终需要将此数目与设定的最小样本数相比
                            low.append(
                                effectnum(lines[i][concindex[k]], DigitsList[k]))
                        elif "InterP-M" in lines[i][nameindex]:
                            median.append(
                                effectnum(lines[i][concindex[k]], DigitsList[k]))
                        elif "InterP-H" in lines[i][nameindex]:
                            high.append(
                                effectnum(lines[i][concindex[k]], DigitsList[k]))

                elif InstrumentFactory == "Waters":
                    # 内标标识
                    ISlist = ["D3", "D4", "D5", "D6", "D7", "D8", "dx", "d4", "d8"]

                    data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                    file.seek(0, 0)  # 循环读取同一个文件两遍，需加此句代码移动文件读取指针到开头，否则会报错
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

                    # 未准确设置表头列名,直接返回并提示!
                    if nameindex == 0 or concindex == 0:
                        error_message = "未准确设置表头列名!"
                        return {"error_message": error_message}

                    if k < CompoundsNum-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                        for i in range(norm_row[k], norm_row[k+1]):
                            if "InterP-L" in str(file_data.row_values(i)[nameindex]):
                                if k < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                    jmdnum += 1
                                low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                            elif "InterP-M" in str(file_data.row_values(i)[nameindex]):
                                median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                            elif "InterP-H" in str(file_data.row_values(i)[nameindex]):
                                high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
            

                    else:  # 如果是最后一个化合物，索引为该化合物所在行到总行数
                        for i in range(norm_row[k], nrows):
                            if "InterP-L" in str(file_data.row_values(i)[nameindex]):
                                low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                            elif "InterP-M" in str(file_data.row_values(i)[nameindex]):
                                median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                            elif "InterP-H" in str(file_data.row_values(i)[nameindex]):
                                high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))

                elif InstrumentFactory == "Thermo":
                    data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                    file.seek(0, 0) # 循环读取同一个文件多遍，需加此句代码移动文件读取指针到开头，否则会报错

                    if k < 1 and index < 1:   # 第一个循环即可确定，无需重复循环占用内存空间
                        norm = []  # Thermo的原始数据格式为一个化合物一个sheet,获取每个sheet的名字即为norm
                        sheetindex = 0  # 需要的化合物所在sheet索引列表
                        if Project=='血清IGF-1' or Project=='末梢血IGF-1':
                            for index2 in range(len(data.sheet_names())):
                                if data.sheet_names()[index2] == 'IGF-1':
                                    norm.append(data.sheet_names()[index2])
                                    sheetindex = index2
                        else:
                            for i in range(len(data.sheet_names())):
                                norm.append(data.sheet_names()[i].split("Sheet1")[1])

                    if Project=='血清IGF-1' or Project=='末梢血IGF-1':
                        file_data = data.sheets()[sheetindex]
                    else:
                        file_data = data.sheets()[k]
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

                    for i in range(nrows):
                        ic(file_data.row_values(i)[concindex])

                        if "InterP-L" in file_data.row_values(i)[nameindex]:
                            if index < 1:  # 如有多个化合物，只循环添加第一个化合物的样本量，否则样本量数目会重复添加
                                jmdnum += 1  # 样本量加1
                            low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                        elif "InterP-M" in file_data.row_values(i)[nameindex]:
                            median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                        elif "InterP-H" in file_data.row_values(i)[nameindex]:
                            high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))

                elif InstrumentFactory == "岛津":
                    # 读取txt文件
                    content = []
                    for line in file:
                        try:
                            content.append(line.decode("UTF-8").replace("\r\n", "").split("\t"))  # windows下
                        except:
                            content.append(line.decode("GB2312").replace("\r\n", "").split("\t")) # linux下

                    # 确定样品名和浓度所在列的索引
                    nameindex, concindex = None, None
                    for i, header in enumerate(content[2]):
                        if header == "样品名":
                            nameindex = i if nameindex is None else min(nameindex, i)
                        # elif header == "数据文件名":
                        #     nameindex = i if nameindex is None else min(nameindex, i)
                        elif header == "浓度":
                            concindex = i
                    
                    # 未准确设置表头列名,直接返回并提示!
                    if concindex is None or nameindex is None:
                        error_message="未准确设置表头列名!"
                        return {"error_message":error_message}
                    
                    norm_row = []  # 化合物所在行

                    for i, row in enumerate(content):
                        if row[0] == "Name":
                            # 若化合物名称后含有“-”，需切除(仅添加第一个化合物)        
                            if k==0 and index==0:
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

                    # 处理每个有效化合物
                    start = filtered_row[k][0] + 1  # 数据开始行，从化合物名称下一行开始
                    end = filtered_row[k][1]        # 结束行，直到下一个化合物的开始

                    for i in range(start, end):
                        try:
                            sample_id = content[i][nameindex]
                            if "InterP-L" in sample_id:
                                if k < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                    jmdnum += 1
                                low.append(effectnum(content[i][concindex], DigitsList[k]))
                            elif "InterP-M" in sample_id:
                                median.append(effectnum(content[i][concindex], DigitsList[k]))
                            elif "InterP-H" in sample_id:
                                high.append(effectnum(content[i][concindex], DigitsList[k]))
                        except:
                            pass

                elif InstrumentFactory == "AB":
                    if k < 1 and index < 1:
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
                        tableindex = [1, 7, 9, 13, 17, 23, 25, 29, 35, 37, 43, 47, 49, 53, 57, 61, 65, 69, 73, 77, 81, 85, 89, 91, 97, 101, 103, 107, 113, 115, 119, 123, 129, 133, 135, 139, 145, 149, 151, 155, 159, 163, 167, 171, 173, 177, 181, 185]
                    else:
                        for i in range(len(paragraphs)):
                            for j in range(len(ZP_Method_precursor_ion)):
                                if ZP_Method_precursor_ion[j] in paragraphs[i] and ZP_Method_product_ion[j] in paragraphs[i]:
                                    tableindex.append(2*i+1)

                    tables = file_data.tables  # 获取文件中的表格集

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

                    for i in range(len(rowdatagatherlist)):
                        if "InterP-L" in rowdatagatherlist[i][nameindex]:
                            if k < 1:
                                jmdnum += 1
                            low.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                        elif "InterP-M" in rowdatagatherlist[i][nameindex]:
                            median.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))
                        elif "InterP-H" in rowdatagatherlist[i][nameindex]:
                            high.append(effectnum(rowdatagatherlist[i][concindex], DigitsList[k]))

            elif InstrumentPlatform == "液相":
                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                file.seek(0, 0)  # 循环读取同一个文件两遍，需加此句代码移动文件读取指针到开头，否则会报错
                file_data = data.sheets()[0]
                nrows = file_data.nrows
                ncols = file_data.ncols

                norm_row = []  # 化合物所在行
                for j in range(nrows):
                    # 如果某一行的第一个元素为“化合物”，则添加第三个元素进入化合物列表
                    if file_data.row_values(j)[0] == "化合物:":

                        # 中间精密度需循环多个文件，因此需避免重复添加
                        if file_data.row_values(j)[2] not in norm:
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

                # 未准确设置表头列名,直接返回并提示!
                if nameindex == 0 or concindex == 0:
                    error_message = "未准确设置表头列名!"
                    return {"error_message": error_message}

                if k < CompoundsNum-1:  # 如果不是最后一个化合物，索引为该化合物所在行到后一个化合物所在行
                    for i in range(norm_row[k], norm_row[k+1]):
                        if 'VAE' in Project:   
                            if "InterP-L" in file_data.row_values(i)[nameindex]:
                                if k < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                    jmdnum += 1
                                FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                Result = float(FrontResult)
                                low.append(effectnum(Result, DigitsList[k]))
                            elif "InterP-M" in file_data.row_values(i)[nameindex]:
                                FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                Result = float(FrontResult)
                                median.append(effectnum(Result, DigitsList[k]))
                            elif "InterP-H" in file_data.row_values(i)[nameindex]:
                                FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                Result = float(FrontResult)
                                high.append(effectnum(Result, DigitsList[k]))
                        else:
                            if "InterP-L" in file_data.row_values(i)[nameindex]:
                                if k < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                    jmdnum += 1
                                low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                            elif "InterP-M" in file_data.row_values(i)[nameindex]:
                                median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                            elif "InterP-H" in file_data.row_values(i)[nameindex]:
                                high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))

                else:  # 如果是最后一个化合物，索引为该化合物所在行到总行数
                    for i in range(norm_row[k], nrows):
                        if 'VAE' in Project:   
                            if "InterP-L" in file_data.row_values(i)[nameindex]:
                                if k < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                    jmdnum += 1
                                FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                Result = float(FrontResult)
                                low.append(effectnum(Result, DigitsList[k]))
                            elif "InterP-M" in file_data.row_values(i)[nameindex]:
                                FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                Result = float(FrontResult)
                                median.append(effectnum(Result, DigitsList[k]))
                            elif "InterP-H" in file_data.row_values(i)[nameindex]:
                                FrontResult = effectnum(file_data.row_values(i)[concindex], DigitsList[k])
                                Result = float(FrontResult)
                                high.append(effectnum(Result, DigitsList[k]))
                        else:
                            if "InterP-L" in file_data.row_values(i)[nameindex]:
                                if k < 1:  # 第一个化合物的样本量即为每个化合物的样本量
                                    jmdnum += 1
                                low.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                            elif "InterP-M" in file_data.row_values(i)[nameindex]:
                                median.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))
                            elif "InterP-H" in file_data.row_values(i)[nameindex]:
                                high.append(effectnum(file_data.row_values(i)[concindex], DigitsList[k]))

            elif InstrumentPlatform == "ICP-MS":
                data = xlrd.open_workbook(filename=None, file_contents=file.read())  # 读取表格
                file.seek(0, 0)  # 循环读取同一个文件两遍，需加此句代码移动文件读取指针到开头，否则会报错
                file_data = data.sheets()[0]
                nrows = file_data.nrows
                ncols = file_data.ncols

                if k==0:
                    if PTnorm==[]:
                        error_message = "ICP-MS平台需先在后台管理系统中设置本项目的化合物名称，请检查并规范设置后重新提交数据!"
                        return {"error_message": error_message}

                # 从第一行确定化合物名称
                if k==0:
                    for j in range(ncols):
                        for i in PTnorm:
                            if i in file_data.row_values(0)[j] and 'STD' not in file_data.row_values(0)[j]:
                                norm.append(i)

                # 从第二行确定实验号和化合物浓度索引
                nameindex = 0  # 实验号索引
                concindex = []  # 浓度索引
                for j in range(ncols):
                    if file_data.row_values(1)[j] == "样品名称" or file_data.row_values(1)[j] == "Data File":
                        nameindex = j
                    elif "浓度 [" in file_data.row_values(1)[j] or "Conc. [" in file_data.row_values(1)[j]:
                        concindex.append(j)
                
                ic(concindex)

                # 匹配原始数据中与精密度相关(实验号前含有"PJ-L"或"PJ-M"或"PJ-H")的行
                for i in range(2, nrows):
                    if "PJ-L" in file_data.row_values(i)[nameindex]:
                        if k < 1:
                            jmdnum += 1
                        low.append(effectnum(file_data.row_values(i)[concindex[k]], DigitsList[k]))
                    elif "PJ-M" in file_data.row_values(i)[nameindex]:
                        median.append(effectnum(file_data.row_values(i)[concindex[k]], DigitsList[k]))
                    elif "PJ-H" in file_data.row_values(i)[nameindex]:
                        high.append(effectnum(file_data.row_values(i)[concindex[k]], DigitsList[k]))


        normlist.append(low)
        normlist.append(median)
        normlist.append(high)

        jmdone.append(normlist)

    ic(jmdone)
    ####文件读写完毕####

    #  第三步:文件读取完毕后的操作
    # norm=PTnorm
    '''
    注释2:最终需要生成一个字典jmd_dict,数据格式如下：
    print(jmd_dict):
    {"D3":[[SAMPLE1],[SAMPLE2],[SAMPLE3]...],"D2":[[SAMPLE1],[SAMPLE2],[SAMPLE3]...]}
    '''

    # 创新第三步需要生成的结果容器
    jmd_dict = {}

    # 先判断低中高三个浓度是否都有数据。如果低中高中的任一列表为空集，则数字加1，最后html中判断如果数字存在（不为0），则代表该浓度为空列表，无数据，则HTML中不显示
    for i in jmdone:
        if i[0] == []:
            lownum += 1
        elif i[1] == []:
            mediannum += 1
        elif i[2] == []:
            highnum += 1

    # 查找数据库中已经提交的数据数量,以便递增实验号
    count = JMD.objects.filter(reportinfo=reportinfo, namejmd=namejmd, norm=norm[0]).count()

    # 在jmdone列表里添加实验号
    jmdtwo = []
    for i in jmdone:
        normlist2 = []  # 加入实验号后的临时列表
        for j in range(len(i[0])):  # 列表长度(也是样本量)
            group = []
            group.append(indexone[j+count])
            for k in i:
                if k != []:  # 可能没有低中高浓度的其中一个或几个，如果没有append会报错
                    group.append(k[j])
            normlist2.append(group)
        jmdtwo.append(normlist2)

    # 计算均值，标准差，CV
    meanlist = []  # 均值列表,可能不止一个化合物,格式为[ ["均值",低浓度均值,中浓度均值,高浓度均值], ["均值",低浓度均值,中浓度均值,高浓度均值] ]
    sdlist = []  # 标准差列表
    cvlist = []  # cv列表
    cvjudgenum = 0  # 判断超过cv上限的值有多少个，不管有几个化合物，只有此值大于1，都不将数据保存到数据库
    for i in jmdone:
        meangroup = ["均值"]
        sdgroup = ["标准差"]
        cvgroup = ["CV(%)"]
        for j in i:
            if j != []:
                j2 = list(map(float, j))  # 列表中的字符串转换为浮点数
                meangroup.append(mean(j2))
                sdgroup.append(sd(j2))
                cvgroup.append(cv(j2))
        meanlist.append(meangroup)
        sdlist.append(sdgroup)
        cvlist.append(cvgroup)

    # 列表末尾添加均值,标准差,CV
    for i in range(len(jmdtwo)):
        jmdtwo[i].append(meanlist[i])
        jmdtwo[i].append(sdlist[i])
        jmdtwo[i].append(cvlist[i])

    # 添加键到字典中
    for i in range(len(norm)):
        jmd_dict[norm[i]] = jmdtwo[i]

    #  第四步:数据存入数据库
    # 如果超过cv上限的值等于0才将数据存入数据库中
    if cvjudgenum == 0 and jmdnum >= lownumber:
        
        insert_list = []

        for key, value in jmd_dict.items():
            for i in value:
                if lownum != 0 and mediannum == 0 and highnum == 0:  # 低浓度无数据，中高浓度有数据，只存中高浓度
                    # 中间精密度不在数据库中保存计算结果，报告预览时重新计算
                    if i[0] != "均值" and i[0] != "标准差" and i[0] != "CV(%)":
                        insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd, norm=key, Experimentnum=i[0], median=i[1], high=i[2]))
                elif lownum == 0 and mediannum != 0 and highnum == 0:  # 中浓度无数据，低高浓度有数据，只存低高浓度
                    # 中间精密度不在数据库中保存计算结果，报告预览时重新计算
                    if i[0] != "均值" and i[0] != "标准差" and i[0] != "CV(%)":
                        insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd, norm=key, Experimentnum=i[0], low=i[1], high=i[2]))
                elif lownum == 0 and mediannum == 0 and highnum != 0:  # 高浓度无数据，低中浓度有数据，只存低中浓度
                    # 中间精密度不在数据库中保存计算结果，报告预览时重新计算
                    if i[0] != "均值" and i[0] != "标准差" and i[0] != "CV(%)":
                        insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd, norm=key, Experimentnum=i[0], low=i[1], median=i[2]))
                else:
                    # 中间精密度不在数据库中保存计算结果，报告预览时重新计算
                    if i[0] != "均值" and i[0] != "标准差" and i[0] != "CV(%)":
                        insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], median=i[2], high=i[3]))

        JMD.objects.bulk_create(insert_list)       

    else:
        if DetectionPlatform=="研发与创新平台":
            insert_list = []

            # for key, value in jmd_dict.items():
            #     for i in value:
            #         if lownum != 0 and mediannum == 0 and highnum == 0:  # 低浓度无数据，中高浓度有数据，只存中高浓度
            #             # 中间精密度不在数据库中保存计算结果，报告预览时重新计算
            #             if i[0] != "均值" and i[0] != "标准差" and i[0] != "CV(%)":
            #                 insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd, norm=key, Experimentnum=i[0], median=i[1], high=i[2]))
            #         elif lownum == 0 and mediannum != 0 and highnum == 0:  # 中浓度无数据，低高浓度有数据，只存低高浓度
            #             # 中间精密度不在数据库中保存计算结果，报告预览时重新计算
            #             if i[0] != "均值" and i[0] != "标准差" and i[0] != "CV(%)":
            #                 insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd, norm=key, Experimentnum=i[0], low=i[1], high=i[2]))
            #         elif lownum == 0 and mediannum == 0 and highnum != 0:  # 高浓度无数据，低中浓度有数据，只存低中浓度
            #             # 中间精密度不在数据库中保存计算结果，报告预览时重新计算
            #             if i[0] != "均值" and i[0] != "标准差" and i[0] != "CV(%)":
            #                 insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd, norm=key, Experimentnum=i[0], low=i[1], median=i[2]))
            #         else:
            #             # 中间精密度不在数据库中保存计算结果，报告预览时重新计算
            #             if i[0] != "均值" and i[0] != "标准差" and i[0] != "CV(%)":
            #                 insert_list.append(JMD(reportinfo=reportinfo, namejmd=namejmd,norm=key, Experimentnum=i[0], low=i[1], median=i[2], high=i[3]))
            # JMD.objects.bulk_create(insert_list)

    ic(jmd_dict)

    return {'jmd_dict': jmd_dict, "namejmd": namejmd, "jmdnum": jmdnum, "lownumber": int(lownumber), "maxCV": maxCV, "lownum": lownum, "mediannum": mediannum, "highnum": highnum}


# 重复性精密度数据抓取，关联到最终报告预览界面
def extractPNjmdData(id,Digitsdict,IntraP_MaxCV):

    Project = ReportInfo.objects.get(id=id).Project
    InstrumentFactory = ReportInfo.objects.get(id=id).InstrumentFactory

    # 最终需要生成的字典
    JMD_dict = {} 

    # 1 基础数据抓取
    PNJMD_data = JMD.objects.filter(reportinfo_id=id, namejmd="重复性精密度")

    # 抓取待测物质列表并去重
    JMD_norm = set()
    for i in PNJMD_data:
        JMD_norm.add(i.norm)
    JMD_norm = list(JMD_norm)

    JMD_CV = {}  # CV字典，方便提取CV范围到JMD_CONCLUSION中
    lownum, mediannum, highnum = 0, 0, 0
    
    for norm in JMD_norm:
        # 使用 Django ORM 查询数据库
        queryset = JMD.objects.filter(reportinfo_id=id, namejmd="重复性精密度", norm=norm).values('Experimentnum', 'norm', 'namejmd', 'low', 'median', 'high')
        
        # 将查询集转换为列表
        data_list = list(queryset)

        # 将数据列表转换为 pandas 数据框
        df = pd.DataFrame(data_list)
        lownum = df['low'].apply(lambda x: x == '').any()
        mediannum = df['median'].apply(lambda x: x == '').any()
        highnum = df['high'].apply(lambda x: x == '').any()

        # 删除包含空字符串或仅空白字符的列
        df = df.drop(columns=[col for col in df if df[col].astype(str).str.strip().eq('').any()])

        # 筛选出均值和标准差行，并去除不需要的列
        mean_values = df[df['Experimentnum'] == '均值'].drop(columns=['Experimentnum', 'norm', 'namejmd']).values.flatten()
        std_dev_values = df[df['Experimentnum'] == '标准差'].drop(columns=['Experimentnum', 'norm', 'namejmd']).values.flatten()
        cv_values = calculate_cv(mean_values, std_dev_values)
        JMD_CV[norm] = cv_values

        # 指定列的大致顺序
        specified_order = ['low','median','high']
        
        cols_to_update = [col for col in specified_order if col in df.columns and col not in ['Experimentnum', 'norm', 'namejmd']]
        df.loc[df['Experimentnum'] == 'CV(%)', cols_to_update] = cv_values

        excluded_columns = ['norm','namejmd']
        if highnum:
            specified_order = ['Experimentnum','low','median']
        elif mediannum:
            specified_order = ['Experimentnum','low','high']
        else:
            specified_order = ['Experimentnum','low','median','high']

        # 确保只包括DataFrame中实际存在的列，并且遵循指定顺序
        columns_to_use = [col for col in specified_order if col not in excluded_columns]

        JMD_dict[norm] = df.astype(str).apply(lambda row: row[columns_to_use].tolist(), axis=1).tolist()

    # 转换为有序字典
    if Project=="UCA" and InstrumentFactory == "Waters":
        key_order = ['Metanephrine', 'Normetanephrine', '3-methoxytyramine', 'Dopamine', 'Norepinephrine', 'Epinephrine']
        JMD_CV = OrderedDict(
            sorted(JMD_CV.items(), key=lambda item: key_order.index(item[0]))
        )
    elif Project=="ZMNs":
        key_order = ['MN', 'NMN', '3-MT']
        JMD_CV = OrderedDict(
            sorted(JMD_CV.items(), key=lambda item: key_order.index(item[0]))
        )
    else:
        JMD_CV = OrderedDict(sorted(JMD_CV.items()))

    # 结论
    JMD_CONCLUSION = "结果表明" + "、" .join(list(JMD_CV.keys()))+"的变异系数CV分别在 "  # 最终需要的结论
    JMD_CVrange = []

    for values in JMD_CV.values():
        # 将字符串列表转换为浮点数列表
        numeric_values = [float(value) for value in values]
        # 计算最小值和最大值，并转换为字符串，同时添加百分比符号
        min_value = str(min(numeric_values)) + "%"
        max_value = str(max(numeric_values)) + "%"
        # 将结果添加到列表
        JMD_CVrange.append(min_value + "~" + max_value)

    InstrumentPlatform = ReportInfo.objects.get(id=id).InstrumentPlatform

    if InstrumentPlatform!='ICP-MS':
        string = "，" .join(list(JMD_CVrange))+"范围内，均小于"+str(IntraP_MaxCV)+"%，满足检测要求。"
    else:
        string = "，" .join(list(JMD_CVrange))+"范围内，均小于1/4 ALE,满足检测要求。"

    for i in string:
        JMD_CONCLUSION = JMD_CONCLUSION + i

    # 转换为有序字典
    if Project=="UCA" and InstrumentFactory == "Waters":
        key_order = ['Metanephrine', 'Normetanephrine', '3-methoxytyramine', 'Dopamine', 'Norepinephrine', 'Epinephrine']
        JMD_dict = OrderedDict(
            sorted(JMD_dict.items(), key=lambda item: key_order.index(item[0]))
        )
    elif Project=="ZMNs":
        key_order = ['MN', 'NMN', '3-MT']
        JMD_dict = OrderedDict(
            sorted(JMD_dict.items(), key=lambda item: key_order.index(item[0]))
        )
    else:
        JMD_dict = OrderedDict(sorted(JMD_dict.items()))

    return {"JMD_dict": JMD_dict,"JMD_CONCLUSION": JMD_CONCLUSION, "lownum": lownum, "mediannum": mediannum, "highnum": highnum}

# 中间精密度数据抓取，关联到最终报告预览界面
def related_PJjmd(id,Digitsdict,InterP_MaxCV):

    # 定义需要生成的字典
    JMD_dict = {}  # 最终需要的字典
    Project = ReportInfo.objects.get(id=id).Project

    try:
        # 1 基础数据抓取
        PJJMD_data = JMD.objects.filter(reportinfo_id=id, namejmd="中间精密度")

        JMD_norm = []  # 待测物质列表
        for i in PJJMD_data:
            if i.norm not in JMD_norm:
                JMD_norm.append(i.norm)
        
        ic(JMD_norm)

        JMD_CV = {}  # CV字典，方便提取CV范围到JMD_CONCLUSION中
        lownum, mediannum, highnum = 0, 0, 0

        # 中间精密度进行数据抓取时，与重复性精密度不同的一点：需要重新计算均值，标准差和cv
        for i in JMD_norm:
            middle_list = []
            JMD_CV[i] = []

            # 低中高原始数据的单独数据列表，方便重新计算均值，标准差和cv。这里和重复性精密度不同，因此重复性精密度无需定义这三个列表
            lowdata = []
            mediandata = []
            highdata = []

            middle_table = JMD.objects.filter(reportinfo_id=id, namejmd="中间精密度", norm=i)
            for j in middle_table:
                rowlist = []  # 每一行的小列表
                rowlist.append(j.Experimentnum)

                # 没有为每个化合物单独设置有效位数，则调用通用性设置
                if Digitsdict == {} or list(Digitsdict.values())[0] == None:
                    # 判断低中高三个浓度是否都有数据，同文件读取步骤
                    if j.low == "" and j.median != '' and j.high != '':
                        lownum += 1
                        rowlist.append(j.median)
                        rowlist.append(j.high)

                        # 单独数据列表添加数据，因为后续要执行计算，因此需要转换为浮点数
                        mediandata.append(float(j.median))
                        highdata.append(float(j.high))
                    elif j.low != "" and j.median == '' and j.high != '':
                        mediannum += 1
                        rowlist.append(j.low)
                        rowlist.append(j.high)

                        # 单独数据列表添加数据，因为后续要执行计算，因此需要转换为浮点数
                        lowdata.append(float(j.low))
                        highdata.append(float(j.high))
                    elif j.low != "" and j.median != '' and j.high == '':
                        highnum += 1
                        rowlist.append(j.low)
                        rowlist.append(j.median)

                        # 单独数据列表添加数据，因为后续要执行计算，因此需要转换为浮点数
                        lowdata.append(float(j.low))
                        mediandata.append(float(j.median))
                    else:
                        rowlist.append(j.low)
                        rowlist.append(j.median)
                        rowlist.append(j.high)

                        # 单独数据列表添加数据，因为后续要执行计算，因此需要转换为浮点数
                        lowdata.append(float(j.low))
                        mediandata.append(float(j.median))
                        highdata.append(float(j.high))

                else:  # 为每个化合物单独设置了有效位数，则调用每个化合物的设置
                    # 判断低中高三个浓度是否都有数据，同文件读取步骤
                    if j.low == "" and j.median != '' and j.high != '':
                        lownum += 1
                        rowlist.append(effectnum(j.median, Digitsdict[i]))
                        rowlist.append(effectnum(j.high, Digitsdict[i]))

                        mediandata.append(floateffectnum(j.median, Digitsdict[i]))
                        highdata.append(floateffectnum(j.high, Digitsdict[i]))
                    elif j.low != "" and j.median == '' and j.high != '':
                        mediannum += 1
                        rowlist.append(effectnum(j.low, Digitsdict[i]))
                        rowlist.append(effectnum(j.high, Digitsdict[i]))

                        lowdata.append(floateffectnum(j.low, Digitsdict[i]))
                        highdata.append(floateffectnum(j.high, Digitsdict[i]))
                    elif j.low != "" and j.median != '' and j.high == '':
                        highnum += 1
                        rowlist.append(effectnum(j.low, Digitsdict[i]))
                        rowlist.append(effectnum(j.median, Digitsdict[i]))

                        lowdata.append(floateffectnum(j.low, Digitsdict[i]))
                        mediandata.append(floateffectnum(j.median, Digitsdict[i]))
                    else:
                        rowlist.append(effectnum(j.low, Digitsdict[i]))
                        rowlist.append(effectnum(j.median, Digitsdict[i]))
                        rowlist.append(effectnum(j.high, Digitsdict[i]))

                        lowdata.append(floateffectnum(j.low, Digitsdict[i]))
                        mediandata.append(floateffectnum(j.median, Digitsdict[i]))
                        highdata.append(floateffectnum(j.high, Digitsdict[i]))
                middle_list.append(rowlist)

            # 重新计算均值，标准差和cv

            # 1 三个浓度水平全覆盖
            if lownum == 0 and mediannum == 0 and highnum == 0:
                middle_list.append(['均值', mean(lowdata), mean(mediandata), mean(highdata)])
                middle_list.append(['标准差', sd(lowdata), sd(mediandata), sd(highdata)])
                middle_list.append(['CV(%)', cv(lowdata), cv(mediandata), cv(highdata)])

                JMD_CV[i] = [cv(lowdata), cv(mediandata), cv(highdata)]

            # 2 中高浓度
            elif lownum != 0 and mediannum == 0 and highnum == 0:
                middle_list.append(['均值', mean(mediandata), mean(highdata)])
                middle_list.append(['标准差', sd(mediandata), sd(highdata)])
                middle_list.append(['CV(%)', cv(mediandata), cv(highdata)])

                JMD_CV[i] = [cv(mediandata), cv(highdata)]

            # 3 低高浓度
            elif lownum == 0 and mediannum != 0 and highnum == 0:
                middle_list.append(['均值', mean(lowdata), mean(highdata)])
                middle_list.append(['标准差', sd(lowdata), sd(highdata)])
                middle_list.append(['CV(%)', cv(lowdata), cv(highdata)])

                JMD_CV[i] = [cv(lowdata), cv(highdata)]

            # 低中浓度
            elif lownum == 0 and mediannum == 0 and highnum != 0:
                middle_list.append(['均值', mean(lowdata), mean(mediandata)])
                middle_list.append(['标准差', sd(lowdata), sd(mediandata)])
                middle_list.append(['CV(%)', cv(lowdata), cv(mediandata)])

                JMD_CV[i] = [cv(lowdata), cv(mediandata)]

            JMD_dict[i] = middle_list

        # 转换为有序字典
        if Project=="UCA":
            key_order = ['Metanephrine', 'Normetanephrine', '3-methoxytyramine', 'Dopamine', 'Norepinephrine', 'Epinephrine']
            JMD_CV = OrderedDict(
                sorted(JMD_CV.items(), key=lambda item: key_order.index(item[0]))
            )
        elif Project=="ZMNs":
            key_order = ['MN', 'NMN', '3-MT']
            JMD_CV = OrderedDict(
                sorted(JMD_CV.items(), key=lambda item: key_order.index(item[0]))
            )
        else:
            JMD_CV = OrderedDict(sorted(JMD_CV.items()))
        
        JMD_CONCLUSION = "结果表明" + "、" .join(list(JMD_CV.keys()))+"的变异系数CV分别在 "  # 最终需要的结论

        JMD_CVrange = []
        for values in JMD_CV.values():
            # 将字符串列表转换为浮点数列表
            numeric_values = [float(value) for value in values]
            # 计算最小值和最大值，并转换为字符串，同时添加百分比符号
            min_value = str(min(numeric_values)) + "%"
            max_value = str(max(numeric_values)) + "%"
            # 将结果添加到列表
            JMD_CVrange.append(min_value + "~" + max_value)

        InstrumentPlatform = ReportInfo.objects.get(id=id).InstrumentPlatform

        if InstrumentPlatform!='ICP-MS':
            string = "，" .join(list(JMD_CVrange))+"范围内，均小于"+str(InterP_MaxCV)+"%，满足检测要求。"
        else:
            string = "，" .join(list(JMD_CVrange))+"范围内，均小于1/3 ALE，满足检测要求。"
        
        for i in string:
            JMD_CONCLUSION = JMD_CONCLUSION + i
        
        # 转换为有序字典
        if Project=="UCA":
            key_order = ['Metanephrine', 'Normetanephrine', '3-methoxytyramine', 'Dopamine', 'Norepinephrine', 'Epinephrine']
            JMD_dict = OrderedDict(
                sorted(JMD_dict.items(), key=lambda item: key_order.index(item[0]))
            )
        elif Project=="ZMNs":
            key_order = ['MN', 'NMN', '3-MT']
            JMD_dict = OrderedDict(
                sorted(JMD_dict.items(), key=lambda item: key_order.index(item[0]))
            )
        else:
            JMD_dict = OrderedDict(sorted(JMD_dict.items()))

        return {"JMD_dict": JMD_dict,"lownum": lownum, "mediannum": mediannum, "highnum": highnum, "JMD_CONCLUSION": JMD_CONCLUSION}

    except:
        pass


# 精密度最终结论数据提取，关联到最终报告预览界面
def related_jmdendconclusion(id):
    
    # 定义需要生成的字典
    JMD_dict = {}  # 最终需要的字典

    try:
        # 1 基础数据抓取
        JMD_data = JMD.objects.filter(reportinfo_id=id)

        JMD_norm = []  # 待测物质列表
        for i in JMD_data:
            if i.norm not in JMD_norm:
                JMD_norm.append(i.norm)

        for i in JMD_norm:
            middle_list = []  # 每个化合物的数据列表

            # 重复性精密度
            middle_table_PN = JMD.objects.filter(reportinfo_id=id, norm=i, namejmd="重复性精密度")
            if middle_table_PN:

                # 低中高浓度测定次数
                L_times = 0
                M_times = 0
                H_times = 0
                for j in middle_table_PN:
                    if j.Experimentnum != "均值" and j.Experimentnum != "标准差" and j.Experimentnum != "CV(%)" and j.low != "":
                        L_times += 1
                    if j.Experimentnum != "均值" and j.Experimentnum != "标准差" and j.Experimentnum != "CV(%)" and j.median != "":
                        M_times += 1
                    if j.Experimentnum != "均值" and j.Experimentnum != "标准差" and j.Experimentnum != "CV(%)" and j.high != "":
                        H_times += 1
                if L_times == 0:
                    middle_list.append("/")
                else:
                    middle_list.append(L_times)
                
                if M_times == 0:
                    middle_list.append("/")
                else:
                    middle_list.append(M_times)
                
                if H_times == 0:
                    middle_list.append("/")
                else:
                    middle_list.append(H_times)
                
                for k in middle_table_PN:
                    if k.Experimentnum == "均值":
                        if k.low=='':
                            k.low='/'
                        middle_list.append(k.low)              
                        if len(k.median)==0:
                            middle_list.append('/')
                        else:
                            middle_list.append(k.median)
                        if len(k.high)==0:
                            middle_list.append('/')
                        else:
                            middle_list.append(k.high)
                    elif k.Experimentnum == "CV(%)":
                        if k.low=='':
                            k.low='/'
                        middle_list.append(k.low)
                        if len(k.median)==0:
                            middle_list.append('/')
                        else:
                            middle_list.append(k.median)
                        if len(k.high)==0:
                            middle_list.append('/')
                        else:
                            middle_list.append(k.high)

            # 中间精密度
            middle_table_PJ = JMD.objects.filter(reportinfo_id=id, norm=i, namejmd="中间精密度")
            if middle_table_PJ:
                L_times = 0
                M_times = 0
                H_times = 0

                # 中间精密度需重新计算均值，标准差和cv
                lowdata = []
                mediandata = []
                highdata = []
                for j in middle_table_PJ:
                    if j.Experimentnum != "均值" and j.Experimentnum != "标准差" and j.Experimentnum != "CV(%)" and j.low != "":
                        L_times += 1
                        lowdata.append(float(j.low))
                    if j.Experimentnum != "均值" and j.Experimentnum != "标准差" and j.Experimentnum != "CV(%)" and j.median != "":
                        M_times += 1
                        mediandata.append(float(j.median))
                    if j.Experimentnum != "均值" and j.Experimentnum != "标准差" and j.Experimentnum != "CV(%)" and j.high != "":
                        H_times += 1
                        highdata.append(float(j.high))
                if L_times == 0:
                    middle_list.append("/")
                else:
                    middle_list.append(L_times)
                
                if M_times == 0:
                    middle_list.append("/")
                else:
                    middle_list.append(M_times)
                
                if H_times == 0:
                    middle_list.append("/")
                else:
                    middle_list.append(H_times)

                if lowdata != []:
                    lowmean = mean(lowdata)
                    lowsd = sd(lowdata)
                    lowcv = cv(lowdata)
                else:
                    lowmean = '/'
                    lowcv = '/'

                if mediandata != []:
                    medianmean = mean(mediandata)
                    mediansd = sd(mediandata)
                    mediancv = cv(mediandata)
                else:
                    medianmean = '/'
                    mediancv = '/'

                if highdata != []:
                    highmean = mean(highdata)
                    highsd = sd(highdata)
                    highcv = cv(highdata)
                else:
                    highmean = '/'
                    highcv = '/'

                middle_list.append(lowmean)
                middle_list.append(medianmean)
                middle_list.append(highmean)

                middle_list.append(lowcv)
                middle_list.append(mediancv)
                middle_list.append(highcv)

            JMD_dict[i] = middle_list
    

        JMD_CONCLUSION = "、" .join(list(JMD_dict.keys())) + "的重复性精密度与中间精密度的结果分析，CV均满足检测要求。"
        JMD_CONCLUSION = JMD_CONCLUSION.replace('羟基苯乳酸', '4-羟基苯乳酸')

    except:
        pass

    return {"JMD_dict": JMD_dict, "JMD_CONCLUSION": JMD_CONCLUSION}

def calculate_cv(mean_values, std_dev_values):
    cv_values = []
    for std, mean in zip(std_dev_values, mean_values):
        try:
            # 尝试将字符串转换为浮点数
            std_value = float(std)
            mean_value = float(mean)
            # 计算CV%并添加到列表
            cv = new_round((std_value / mean_value) * 100)
            cv_values.append(cv)
        except ValueError:
            # 如果转换失败，打印错误信息并继续处理下一个元素
            print(f"Error converting '{std}' or '{mean}' to float.")
            cv_values.append(None)  # 可以使用None表示无法计算的项

    return cv_values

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

def extractjmdData_AACC(id,Digits,namejmd):
    # 从模型中抓取数据
    jmd_records = JMD.objects.filter(reportinfo_id=id, namejmd=namejmd)

    # 创建一个字典来存储低浓度和高浓度数据
    data_low = {'实验号': []}
    data_high = {'实验号': []}

    # 初始化列名
    for record in jmd_records:
        if record.norm not in data_low:
            data_low[record.norm] = []
            data_high[record.norm] = []

    # 填充数据
    for record in jmd_records:
        if record.Experimentnum not in data_low['实验号']:
            data_low['实验号'].append(record.Experimentnum)
            data_high['实验号'].append(record.Experimentnum)

        if record.Experimentnum not in ['均值','标准差','CV(%)']:
            data_low[record.norm].append(effectnum(record.low,Digits))
            data_high[record.norm].append(effectnum(record.high,Digits))
        else:
            data_low[record.norm].append(record.low)
            data_high[record.norm].append(record.high)

    # 创建数据框
    df_L = pd.DataFrame(data_low)
    df_H = pd.DataFrame(data_high)

    ic(data_low)

    # 将数据框拆分为每个包含6-8列的小数据框
    df_L_list = split_dataframe(df_L, 6, 8)
    df_H_list = split_dataframe(df_H, 6, 8)

    if namejmd == '重复性精密度':
        tableclass = 'PNjmd_Table'
        row_class = "PNjmd_Tabletr"
        cell_class = "tablemaintext"
    else:
        tableclass = 'PJjmd_Table'
        row_class = "PJjmd_Tabletr"
        cell_class = "tablemaintext"

    # 将每个小数据框转换为 HTML 表格，并设置 class 和 <tr> 和 <td> 的 class
    df_L_html_list = [add_classes_to_html(df.to_html(index=False, classes=tableclass), row_class, cell_class) for df in df_L_list]
    df_H_html_list = [add_classes_to_html(df.to_html(index=False, classes=tableclass), row_class, cell_class) for df in df_H_list]


    if df_L.empty:
        JMD_dict = 0
    else:
        JMD_dict = 1

    return {'df_L_html_list': df_L_html_list,'df_H_html_list': df_H_html_list,"JMD_dict": JMD_dict}

def extractjmdData_UOA(id,namejmd):
    # 从模型中抓取数据
    jmd_records = JMD.objects.filter(reportinfo_id=id, namejmd=namejmd)

    # 创建一个字典来存储低浓度和高浓度数据
    data = {'实验号': []}

    # 初始化列名
    for record in jmd_records:
        if record.norm not in data:
            data[record.norm] = []

    # 填充数据
    for record in jmd_records:
        if record.Experimentnum not in data['实验号']:
            data['实验号'].append(record.Experimentnum)
        data[record.norm].append(record.median)

    # 创建数据框
    df = pd.DataFrame(data)
    df.columns = df.columns.str.replace('羟基苯乳酸', '4-羟基苯乳酸')

    # 将数据框拆分为每个包含6-8列的小数据框
    df_list = split_dataframe(df, 6, 8)

    if namejmd == '重复性精密度':
        tableclass = 'PNjmd_Table'
        row_class = "PNjmd_Tabletr"
        cell_class = "tablemaintext"
    else:
        tableclass = 'PJjmd_Table'
        row_class = "PJjmd_Tabletr"
        cell_class = "tablemaintext"

    # 将每个小数据框转换为 HTML 表格，并设置 class 和 <tr> 和 <td> 的 class
    df_html_list = [add_classes_to_html(df.to_html(index=False, classes=tableclass), row_class, cell_class) for df in df_list]


    if df.empty:
        JMD_dict = 0
    else:
        JMD_dict = 1

    return {'df_html_list': df_html_list,"JMD_dict": JMD_dict}