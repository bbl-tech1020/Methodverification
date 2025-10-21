
# 岛津数据提取模块（txt）
def shimadzu(file):

    content = []
    for line in file:
        try:
            content.append(line.decode("GB2312").replace("\r\n", "").split("\t"))  # windows下
        except:
            try:
                content.append(line.decode("UTF-8").replace("\r\n", "").split("\t")) # linux下
            except :
                content.append(line.decode("utf-16").replace("\r\n", "").split("\t"))

    # 确定样品名和浓度所在列的索引
    nameindex, concindex = None, None
    for i, header in enumerate(content[2]):
        if header == "样品名":
            nameindex = i if nameindex is None else min(nameindex, i)
        # elif header == "样品名":
        #     nameindex = i if nameindex is None else min(nameindex, i)
        elif header == "浓度":
            concindex = i
    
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
    filtered_row = indices
    # for name, row in zip(norm, indices):
    #     if all(sub not in name for sub in ['D3', 'D5', 'D7']):
    #         filtered_norm.append(name)
    #         filtered_row.append(row)
    
    # norm = filtered_norm

    return content,nameindex,concindex,norm, filtered_row