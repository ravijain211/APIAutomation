import requests
import json
import jsonpath
import openpyxl
from test_testCase import first

def test_addmultiplestudents():
    url = "http://thetestingworldapi.com/api/Students"
    f = open("D:\\Python Pycharm Practice\\APIAutomation\\StudentManagementSystem\\MultipleStudentAdd.json")
    json_request = json.loads(f.read())
    firstobj = first("D:\\Python Pycharm Practice\\APIAutomation\\StudentManagementSystem\\TestData.xlsx",'Sheet1')
    # wb = openpyxl.load_workbook("D:\\Python Pycharm Practice\\APIAutomation\\StudentManagementSystem\\TestData.xlsx")
    # ws = wb['Sheet1']
    rows = firstobj.fetch_totalrows()
    # rows = ws.max_row
    columns = firstobj.fetch_totalcols()
    keylist = firstobj.fetch_keynames()
    for i in range(2, rows+1):
        updated_jsonrequest = firstobj.update_jsonrequest(i,json_request,keylist)
        response = requests.post(url, updated_jsonrequest)
        print(response.text)
        print(response.status_code)
        # assert response.status_code == 200

