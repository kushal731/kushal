
import os 
from openpyxl import Workbook,load_workbook
import pandas as pd
class main1():
    def __init__(self, pname, pproblem, pid, branch, phoneno):
        self.pname = pname
        self.pproblem = pproblem
        self.pid = pid
        self.branch = branch
        self.phoneno = phoneno
        self.dict={"name":[],"phno":[],"problem":[],"pid":[]}
        
    def dentail(self):
        if(self.pproblem=="dental problem"):
            print(f'''The patient name is: {self.pname}\nproblem is: {self.pproblem}\npatient id is: {self.pid}\nphno: {self.phoneno}''')
            print("The ticket as booked\n")
            self.dict["name"].append(self.pname)
            self.dict["phno"].append(self.phoneno)
            self.dict["problem"].append(self.pproblem)
            self.dict["pid"].append(self.pid)
            print(self.dict)
            print()
        
    # @staticmethod
    def dentaildata(self):
        file_name="dentaildata.xlsx"
        if os.path.exists(file_name): 
            wb = load_workbook(file_name) # load existing workbook ws = wb.active
        ws = wb.active
        obname=self.pname
        obphno=self.phoneno
        obppro=self.pproblem
        obpid=self.pid
        obbran=self.branch
        ws.append(["name","id","problem","phone no","brench"])
        ws.append([obname,obpid,obppro,obphno,obbran])
        wb.save("dentaildata.xlsx")
    
    def casualty(self):
        if(self.pproblem=="casualty"):
            print(f'''The patient name is: {self.pname}\nproblem is: {self.pproblem}\npatient id is: {self.pid}\nphno: {self.phoneno}''')
            print("The ticket as booked\n")
            self.dict["name"].append(self.pname)
            self.dict["phno"].append(self.phoneno)
            self.dict["problem"].append(self.pproblem)
            self.dict["pid"].append(self.pid)
            print(self.dict)
            print()
            self.df=pd.DataFrame(self.dict)
            print(self.df)
            print()
            
    def casualtydata(self):
        
        wb = Workbook()
        ws = wb.active
        obname=self.pname
        obphno=self.phoneno
        obppro=self.pproblem
        obpid=self.pid
        obbran=self.branch
        # ws.append(["name","id","problem","phone no","brench"])
        ws.append([obname,obpid,obppro,obphno,obbran])
        wb.save("casualtydata.xlsx")
                
    def Orthopedic(self):
        if(self.pproblem=="orthopedic"):
            print(f'''The patient name is: {self.pname}\nproblem is: {self.pproblem}\npatient id is: {self.pid}\nphno: {self.phoneno}''')
            print("The ticket as booked\n")
            self.dict["name"].append(self.pname)
            self.dict["phno"].append(self.phoneno)
            self.dict["problem"].append(self.pproblem)
            self.dict["pid"].append(self.pid)
            print(self.dict)
            print()
            self.df=pd.DataFrame(self.dict)
            print(self.df)
            print()
            self.df.to_csv('csv_ex.csv', index=False)
            self.dfcsv = pd.read_csv('csv_ex.csv')
            print(self.dfcsv)
            with open("dentaldatabase.txt","a") as self.file:
                self.file.write(f"{self.dfcsv}\n \n")
    def Cardiology(self):
        if(self.pproblem=="cardiology"):
            print(f'''The patient name is: {self.pname}\nproblem is: {self.pproblem}\npatient id is: {self.pid}\nphno: {self.phoneno}''')
            print("The ticket as booked\n")
            self.dict["name"].append(self.pname)
            self.dict["phno"].append(self.phoneno)
            self.dict["problem"].append(self.pproblem)
            self.dict["pid"].append(self.pid)
            print(self.dict)
            print()
            self.df=pd.DataFrame(self.dict)
            print(self.df)
            print()
            self.df.to_csv('csv_ex.csv', index=False)
            self.dfcsv = pd.read_csv('csv_ex.csv')
            print(self.dfcsv)
            with open("dentaldatabase.txt","a") as self.file:
                self.file.write(f"{self.dfcsv}\n \n")
    def Neurology (self):
        if(self.pproblem=="neurology "):
            print(f'''The patient name is: {self.pname}\nproblem is: {self.pproblem}\npatient id is: {self.pid}\nphno: {self.phoneno}''')
            print("The ticket as booked\n")
            self.dict["name"].append(self.pname)
            self.dict["phno"].append(self.phoneno)
            self.dict["problem"].append(self.pproblem)
            self.dict["pid"].append(self.pid)
            print(self.dict)
            print()
            self.df=pd.DataFrame(self.dict)
            print(self.df)
            print()
            self.df.to_csv('csv_ex.csv', index=False)
            self.dfcsv = pd.read_csv('csv_ex.csv')
            print(self.dfcsv)
            with open("dentaldatabase.txt","a") as self.file:
                self.file.write(f"{self.dfcsv}\n \n")
start =t()
pname = input("enter the name: ")
pproblem = input("enter your problem: ")
pid = input("enter the patient id: ")
branch = input(f"enter the branch based on your problem {pproblem}")
phno = input("enter the phno number")

if phno==10:
    phoneno=phno
else:
    print("invalid number\nso re enter the phone number\n")
    phno = int(input("enter the phno number"))
    print()
print()
a=main1(pname ,pproblem ,pid ,branch ,phno)
a.dentail()
a.dentaildata()
# option=int(input("Enter your option: "))
a.casualty()
a.casualtydata()
end=t()
et=(end-start)*1000000
print(f"execution time {et:.2f}")


