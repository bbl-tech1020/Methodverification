from django.contrib import admin
from .models import *
from django.shortcuts import redirect
from django.db.models import Q
from django.contrib.auth.models import User
from django.contrib.auth.admin import UserAdmin

admin.site.site_title = "方法学验证报告后台数据管理系统"
# admin.site.site_header = "方法学验证报告后台数据管理系统"
admin.site.index_title = ""


class OtherSetupAdmin(admin.ModelAdmin):
    # 各平台只能看到自己平台下的数据
    def get_queryset(self, request):
        """函数作用：使当前登录的用户只能看到自己负责的平台"""
        qs = super(OtherSetupAdmin, self).get_queryset(request)
        Usertable = User.objects.filter(first_name__endswith=request.user.first_name)
        currentid=""
        for i in Usertable:
            currentid = i.id

        Profiletable = Profile.objects.filter(user_id=currentid)
        currentDp=""
        for i in Profiletable:
            currentDp = i.DetectionPlatform
            print(currentDp)
            # print(currentDp.endswith("治疗药物检测平台"))

        if request.user.is_superuser:
            print('123')
            return qs
        else:
            if currentDp.endswith("临床服务二部"):
                return qs.filter(Q(DetectionPlatform="内分泌检测平台")|Q(DetectionPlatform="治疗药物检测平台")|Q(DetectionPlatform="微量营养素检测平台"))
            if currentDp.endswith("临床服务一部"):
                return qs.filter(Q(DetectionPlatform="微量营养素检测平台")|Q(DetectionPlatform="遗传代谢病检测平台"))
            elif currentDp.endswith("治疗药物检测平台"):
                return qs.filter(DetectionPlatform="治疗药物检测平台")
            elif currentDp.endswith("内分泌检测平台"):
                return qs.filter(DetectionPlatform="内分泌检测平台")
            elif currentDp.endswith("微量营养素检测平台"):
                return qs.filter(DetectionPlatform="微量营养素检测平台")
            elif currentDp.endswith("遗传代谢病检测平台"):
                return qs.filter(DetectionPlatform="遗传代谢病检测平台")
            elif currentDp.endswith("研发与创新平台"):
                return qs.filter(DetectionPlatform="研发与创新平台")
                
    list_display = ('DetectionPlatform', 'InstrumentPlatform','InstrumentFactory', 'InstrumentNum','Project','Upload')
    list_filter = ('DetectionPlatform', 'InstrumentPlatform','InstrumentFactory', 'InstrumentNum','Project')
    search_fields = ['DetectionPlatform', 'InstrumentPlatform','InstrumentFactory', 'InstrumentNum','Project']
    list_per_page = 10  # 每页显示10条记录

admin.site.register(OtherSetup,OtherSetupAdmin)  


# 用户模型扩展
admin.site.unregister(User)  

class ProfileInline(admin.StackedInline):
    model = Profile
 
class ProfileAdmin(UserAdmin):
    inlines = [ProfileInline, ]
 
 
admin.site.register(User,ProfileAdmin)
