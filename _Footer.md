Function randamM(x, y, ByRef randX, ByRef randY)
randX = Int(Rnd * x) + 1
randY = Int(Rnd * y) + 1
End Function
Function GetP(ByRef Arry())
Dim Arry1(2)
Dim Arry2(2)
Dim Arry3(2)
Dim Arry4(2)
Dim Arry5(2)
Dim Arry6(2)
Dim Arry7(2)
Dim Arry8(2)

    Arry1(0) = 1
    Arry1(1) = 1
    
    Arry2(0) = 1
    Arry2(1) = 0
    
    Arry3(0) = 1
    Arry3(1) = -1
    
    Arry4(0) = 0
    Arry4(1) = 1
    
    Arry5(0) = 0
    Arry5(1) = -1
    
    Arry6(0) = -1
    Arry6(1) = 1
    
    Arry7(0) = -1
    Arry7(1) = 0
    
    Arry8(0) = -1
    Arry8(1) = -1

Dim PArry(8)
    
    PArry(0) = Arry1
    PArry(1) = Arry2
    PArry(2) = Arry3
    PArry(3) = Arry4
    PArry(4) = Arry5
    PArry(5) = Arry6
    PArry(6) = Arry7
    PArry(7) = Arry8
    
    Arry = PArry
End Function

Function GetCrossP(ByRef Arry())
Dim Arry1(2)
Dim Arry2(2)
Dim Arry3(2)
Dim Arry4(2)

   
    
    Arry1(0) = 1
    Arry1(1) = 0
    
   
    Arry2(0) = 0
    Arry2(1) = 1
    
    Arry3(0) = 0
    Arry3(1) = -1
    
    Arry4(0) = -1
    Arry4(1) = 0
    
   
Dim PArry(4)
    
    PArry(0) = Arry1
    PArry(1) = Arry2
    PArry(2) = Arry3
    PArry(3) = Arry4
    
    
    Arry = PArry
End Function