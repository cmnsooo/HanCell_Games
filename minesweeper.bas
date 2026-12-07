' 1. 새 게임 (보드 초기화)
Sub 새게임()
    Dim gameSheet
    Set gameSheet = Worksheets("Sheet1")
    gameSheet.Range("B2:J10").Value = "■"
End Sub

' 2. 선택한 칸 열기 (연쇄 오픈 포함)
Sub 칸열기()
    Dim gameSheet, mineSheet, cell
    Set gameSheet = Worksheets("Sheet1")
    Set mineSheet = Worksheets("Sheet2")
    Set cell = ActiveCell

    Dim r, c
    r = cell.Row
    c = cell.Column

    ' B2:J10 보드 밖이면 무시
    If r < 2 Or r > 10 Or c < 2 Or c > 10 Then Exit Sub
    ' 깃발(▲)이 꽂힌 칸은 실수 방지
    If gameSheet.Cells(r, c).Value = "▲" Then Exit Sub

    ' 지뢰를 밟았을 때
    If mineSheet.Cells(r, c).Value = "*" Then
        gameSheet.Cells(r, c).Value = "★"
        MsgBox "지뢰를 밟았습니다! 게임 오버"
        Exit Sub
    End If

    ' BFS 탐색으로 연쇄 오픈 실행
    Dim qR(100), qC(100), visited(11, 11)
    Dim head, tail
    head = 0
    tail = 0

    qR(tail) = r
    qC(tail) = c
    tail = tail + 1
    visited(r, c) = True

    Dim cr, cc, dr, dc, nr, nc, cnt
    Do While head < tail
        cr = qR(head)
        cc = qC(head)
        head = head + 1

        ' 주변 8칸 지뢰 개수 세기
        cnt = 0
        For dr = -1 To 1
            For dc = -1 To 1
                nr = cr + dr
                nc = cc + dc
                If nr >= 2 And nr <= 10 And nc >= 2 And nc <= 10 Then
                    If mineSheet.Cells(nr, nc).Value = "*" Then
                        cnt = cnt + 1
                    End If
                End If
            Next
        Next

        If cnt > 0 Then
            gameSheet.Cells(cr, cc).Value = cnt
        Else
            gameSheet.Cells(cr, cc).Value = ""
            For dr = -1 To 1
                For dc = -1 To 1
                    nr = cr + dr
                    nc = cc + dc
                    If nr >= 2 And nr <= 10 And nc >= 2 And nc <= 10 Then
                        If Not visited(nr, nc) And gameSheet.Cells(nr, nc).Value = "■" Then
                            visited(nr, nc) = True
                            qR(tail) = nr
                            qC(tail) = nc
                            tail = tail + 1
                        End If
                    End If
                Next
            Next
        End If
    Loop
End Sub

' 3. 깃발 꽂기 / 해제
Sub 깃발꽂기()
    Dim cell
    Set cell = ActiveCell
    If cell.Row < 2 Or cell.Row > 10 Or cell.Column < 2 Or cell.Column > 10 Then Exit Sub

    If cell.Value = "■" Then
        cell.Value = "▲"
    ElseIf cell.Value = "▲" Then
        cell.Value = "■"
    End If
End Sub
