import requests
import json
import jsonpath
import openpyxl


class first:
    def __init__(self,filenamepath,sheetname):
        global wb
        global ws
        wb = openpyxl.load_workbook(filenamepath)
        ws = wb[sheetname]

    def fetch_totalrows(self):
        r = ws.max_row
        return r

    def fetch_totalcols(self):
        c = ws.max_column
        return c

    def fetch_keynames(self):
        c = first.fetch_totalcols(self)
        li = []
        for i in range(1,c+1):
            cell = ws.cell(row=1,column=i)
            li.insert(i-1,cell.value)
        return li

    def update_jsonrequest(self,rownumber,jsonrequest,keylist):
        c = first.fetch_totalcols(self)
        for i in range(1,c+1):
            cell = ws.cell(row= rownumber, column=i)
            jsonrequest[keylist[i-1]] = cell.value
        return jsonrequest
