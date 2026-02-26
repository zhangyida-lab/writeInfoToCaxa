import os
import sys
from comtypes.client import GetModule, CreateObject

# 获取当前目录
current_path = os.getcwd()

# 设置默认输入和输出路径
default_input_file = os.path.join(current_path, "input.cxp")
default_output_file = os.path.join(current_path, "output.xml")
default_image_file = os.path.join(current_path, "张三.png")

# 使用命令行参数（如果提供）
input_file_path = sys.argv[1] if len(sys.argv) > 1 else default_input_file
output_file_path = sys.argv[2] if len(sys.argv) > 2 else default_output_file

# 输出当前使用的路径
print(f"Input File: {input_file_path}")
print(f"Output File: {output_file_path}")

# 导入 CaxaCappInfo.tlb 文件
tlb_path = os.path.join(current_path, "CaxaCappInfo.tlb")
GetModule(tlb_path)

# 从生成的模块中导入接口
import comtypes.gen.CAXACappInfoLib as CaxaCappInfo

def main():
    try:
        bstCol = "材料牌号^内容1" #如 ：列名1^内容1&列名2^内容2&列名3^内容3
        iRowNum = 2  #要写入的行数 
        AlignMode =  1 ;          #对齐方式，取值012345，分别对应左，中，右，垂直上，垂BOOL  
        bFillInMode = True;
              #填充方式，取值TRUE全部填充，否则原样填充

        filepassword = ""
        cardname = "4毛料图表（A4)(0)"
        colInfo = "编制"
        RowNum =  0
        # 创建 COM 对象实例
        capp_info = CreateObject(CaxaCappInfo.CAPPInfo, interface=CaxaCappInfo.ICAPPInfo)

        # 获取 ICAPPXmlInfo 接口
        WriteImageInfoToCard = capp_info.QueryInterface(CaxaCappInfo.ICAPPXmlInfo)
        # 调用接口方法

        WriteImageInfoToCard.OpenFile(input_file_path,filepassword)
        hr=WriteImageInfoToCard.WriteImgToCard(default_image_file,cardname,colInfo, RowNum,AlignMode,bFillInMode)
      
        WriteImageInfoToCard.CloseFile()
        if hr:
            print("Operation succeeded!")
            
            
        else:
            print("Operation failed!")
    
    except Exception as e:
        print(f"COM Error: {e}")

if __name__ == "__main__":
    main()
