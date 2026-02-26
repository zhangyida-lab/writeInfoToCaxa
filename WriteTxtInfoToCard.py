import os
import sys
from comtypes.client import GetModule, CreateObject

# 获取当前目录
current_path = os.getcwd()

# 设置默认输入和输出路径
default_input_file = os.path.join(current_path, "input.cxp")

# 使用命令行参数（如果提供）
input_file_path = sys.argv[1] if len(sys.argv) > 1 else default_input_file

# 输出当前使用的路径
print(f"Input File: {input_file_path}")

# 导入 CaxaCappInfo.tlb 文件
tlb_path = os.path.join(current_path, "CaxaCappInfo.tlb")
GetModule(tlb_path)

# 从生成的模块中导入接口
import comtypes.gen.CAXACappInfoLib as CaxaCappInfo

def main():
    try:
        filepassword = ""
        cardname = "4毛料图表（A4)(0)"
        colInfo = "材料牌号^2026-022222211116"
        RowNum =  1
        # 创建 COM 对象实例
        capp_info = CreateObject(CaxaCappInfo.CAPPInfo, interface=CaxaCappInfo.ICAPPInfo)

        # 获取 ICAPPXmlInfo 接口
        WriteTxtInfoToCard = capp_info.QueryInterface(CaxaCappInfo.ICAPPXmlInfo)
        # 调用接口方法

        WriteTxtInfoToCard.OpenFile(input_file_path,filepassword)
        hr=WriteTxtInfoToCard.WriteTxtInfoToCard(cardname,colInfo, RowNum)
      
        WriteTxtInfoToCard.CloseFile()
        if hr:
            print("Operation succeeded!")
            
            
        else:
            print("Operation failed!")
            
    
    except Exception as e:
        print(f"COM Error: {e}")

if __name__ == "__main__":
    main()
