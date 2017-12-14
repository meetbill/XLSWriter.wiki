## XLSWriter 功能
<!-- vim-markdown-toc GFM -->
* [1 创建excel文件](#1-创建excel文件)
* [2 添加标题](#2-添加标题)
* [3 添加注释框](#3-添加注释框)
* [4 设置每列的宽度(默认为11)](#4-设置每列的宽度默认为11)
* [5 依次添加行记录](#5-依次添加行记录)
* [6 保存excel文件](#6-保存excel文件)

<!-- vim-markdown-toc -->
## 1 创建excel文件
```
xlswriter = XLSWriter('ceshi.xls')
```
## 2 添加标题
```
xlswriter.add_big_head(True,0,0,4,title_name=u"测试",sheet_name=u"基本信息")
xlswriter.add_big_head(False,0,0,4,title_name=u"测试",sheet_name=u"基本信息1")
xlswriter.add_header(u"信息登记表",4,sheet_name=u"基本信息")
```
注:其中的4是合并单元格，将单行的4列合并为1个单元格
## 3 添加注释框
```
xlswriter.add_remark(u"信息登记表jkfdadaddddddddd\nddddddddddddddddddddddddddddddddddddddddddddddddddddddddddddddd",4,sheet_name=u"基本信息")
```
注:其中的4是合并单元格，将单行的4列合并为1个单元格
## 4 设置每列的宽度(默认为11)
```
xlswriter.setcol_width([20, 20, 20,20],sheet_name=u'基本信息')
```
## 5 依次添加行记录
```
xlswriter.writerow(['姓名','年龄','电话','QQ'],sheet_name=u'基本信息',border=True,pattern_n=22)
xlswriter.writerow(['张三', '30', '12345678910', '123456789'], sheet_name=u'基本信息',border=True)
xlswriter.writerow(['王五', '30', '13512345678', '123456789'],sheet_name=u'基本信息',border=True,pattern_n=2)
    
xlswriter.writerow(['检测项', '检测命令', '值','基准','状态'],sheet_name=u'服务器器状态')
xlswriter.writerow(["磁盘空间", "df -lP | grep -e '/$' | awk '{print $5}'","20%","%85","OK"], sheet_name=u'服务器器状态')
```
## 6 保存excel文件
```
xlswriter.save()
```
