from django.http import HttpResponse
from django.http import HttpResponseRedirect
from report import models
from report.models import *

def MSfileread(files,reportinfo):
    for file in files:
        if '.png' in file.name or ".jpg" in file.name or ".JPG" in file.name or ".PNG" in file.name or ".jpeg" in file.name:   
            MS.objects.create(reportinfo = reportinfo,img = file,name="")

            objs_verify = MS.objects.filter(reportinfo = reportinfo)
            
    return {"objs_verify":objs_verify}

# 基质特异性数据关联进入最终报告
def related_MS(id): 

    MS_table = MS.objects.filter(reportinfo_id = id)
    conclusion=[]
    for item in MS_table:
        conclusion.append(item.conclusion)

    if MS_table:
        return {"MS_table":MS_table,"conclusion":conclusion[0],"obj_serial":len(conclusion)}