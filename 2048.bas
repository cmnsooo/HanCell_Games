Sub NewGame()
Set w = ActiveSheet
 	For r = 2 To 5
  		For c = 2 To 5
  			w.Cells(r, c).Value = ""
  		Next
  	Next
  	w.Cells(2, 7).Value = 0
  	Spawn w : Spawn w
End Sub

Sub GoUp()
    	Move 1
End Sub

Sub GoDown()
    	Move 2
End Sub

Sub GoLeft()
    	Move 3
End Sub

Sub GoRight()
    	Move 4
End Sub

Sub Move(d)
  	Dim b(3, 3), a(3), t(4), x(3)
  	Set w = ActiveSheet
  	mv = 0
  	sc = 0
  
  	For r = 0 To 3
  		For c = 0 To 3
	    	v = w.Cells(r + 2, c + 2).Value
	    	If IsNumeric(v) And v <> "" Then
	    		b(r, c) = CLng(v)
	    	Else
	    		b(r, c) = 0
	    	End If
  		Next
 	Next

  	For i = 0 To 3
    	For j = 0 To 3
      		If d = 1 Then a(j) = b(j, i)
      		If d = 2 Then a(j) = b(3 - j, i)
      		If d = 3 Then a(j) = b(i, j)
      		If d = 4 Then a(j) = b(i, 3 - j)
    	Next
    
    	k = 0
    	For j = 0 To 3
      		If a(j) > 0 Then
      			t(k) = a(j)
      			k = k + 1
      		End If
      		x(j) = 0
    	Next
    
	    t(k) = 0
	    p = 0
	    j = 0
	    Do While j < k
	      	If t(j) = t(j + 1) Then
	        	x(p) = t(j) * 2
	        	sc = sc + x(p)
	        	j = j + 2
	      	Else
	        	x(p) = t(j)
	        	j = j + 1
	      	End If
	      	p = p + 1
	    Loop
    
	    For j = 0 To 3
	      	If x(j) <> a(j) Then mv = 1
	      	If d = 1 Then b(j, i) = x(j)
	      	If d = 2 Then b(3 - j, i) = x(j)
	      	If d = 3 Then b(i, j) = x(j)
	      	If d = 4 Then b(i, 3 - j) = x(j)
	    Next
  	Next

	If mv = 1 Then
		For r = 0 To 3
	      	For c = 0 To 3
	        	If b(r, c) = 0 Then
	          		w.Cells(r + 2, c + 2).Value = ""
	        	Else
	          		w.Cells(r + 2, c + 2).Value = b(r, c)
	       		End If
	      	Next
	    Next
	    w.Cells(2, 7).Value = CLng(w.Cells(2, 7).Value) + sc
	    Spawn w
	End If
End Sub

Sub Spawn(w)
  	Dim e(15), f(15)
  	k = 0
	For r = 2 To 5 : For c = 2 To 5
		If w.Cells(r, c).Value = "" Then e(k) = r : f(k) = c : k = k + 1
	Next : Next
	
  	If k > 0 Then
    	Randomize : p = Int(Rnd * k)
    	v = 2
    	If Rnd > 0.9 Then v = 4
    	w.Cells(e(p), f(p)).Value = v
    	
    	If k = 1 Then
      		For r = 2 To 5
      			For c = 2 To 5
	        		u = w.Cells(r, c).Value
	        		If c < 5 Then
	          			If u = w.Cells(r, c + 1).Value Then Exit Sub
	        		End If
	        		If r < 5 Then
	          			If u = w.Cells(r + 1, c).Value Then Exit Sub
	        		End If
      			Next
      		Next
      		MsgBox "바보"
    	End If
  	End If
End Sub
