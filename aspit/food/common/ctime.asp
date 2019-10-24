<!-- Revision 1.1.0 2002/01/22 cTime -->
<%
'************************************************************************
'*  モジュール名　: 時間関連関数
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  備考　　　　　:
'*  更新履歴　　　: 2001/09/05 Ver 001 版数を001とする  by 山村
'*  更新履歴　　　: 2002/01/22Ver 002 関数追加  by 山村
'************************************************************************


Sub cfSetTimeTbl(xFromTime,xToTime,xTimeTbl(),xMode,xRow) 
'************************************************************************
'*  関数名　　: Public Sub cfSetTimeTbl()
'*  版数　　　: 001
'*  機能概要　: ﾀｲﾑﾃｰﾌﾞﾙ作成
'*  引数　　　: 時間帯A xFromTime～xToTime,xMode:時間帯ﾓｰﾄﾞ,xRow:行
'*  戻り値　　:
'*  備考　　　: 行(0:単価,1:勤怠,2:応援,3～5:休憩)基本(自己設定)
'*  更新履歴　: 2001/09/05 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx 
Dim xIdx2 
Dim xTimeSpn 
Dim xTempTime 

    'ﾀｲﾑﾃｰﾌﾞﾙｸﾘｱ(xMode=99)
    If xMode = 99 Then
        For xIdx = 0 To UBound(xTimeTbl, 1)
            For xIdx2 = 0 To UBound(xTimeTbl, 2)
                xTimeTbl(xIdx, xIdx2) = 0
            Next
        Next
        Exit Sub
    End If
       
    If Trim(xFromTime) = "" Then Exit Sub
    If xMode >= 0 And (Trim(xFromTime) = "" Or Trim(xToTime) = "") Then Exit Sub
    xTimeSpn = 60 / ((UBound(xTimeTbl, 1) + 1) / 24)
    xTempTime = "00:00"
    For xIdx = 0 To UBound(xTimeTbl, 1)
        '開始時刻・終了時刻大小判定
        If xFromTime < xToTime Then
            If xTempTime >= Format(xFromTime, "hh:nn") And xTempTime < Format(xToTime, "hh:nn") Then
                xTimeTbl(xIdx, xRow) = Abs(xMode)
            End If
        Else
            If xTempTime >= Format(xFromTime, "hh:nn") Or xTempTime < Format(xToTime, "hh:nn") Then
                xTimeTbl(xIdx, xRow) = Abs(xMode)
            End If
        End If
        xTempTime = Format(DateAdd("n", xTimeSpn, xTempTime), "hh:nn")
    Next
    
End Sub
%>

<%
Sub cfSetTimeTbl2(xFromCol,xToCol,xTimeTbl(),xValue,xRow,xLeftCol) 
'************************************************************************
'*  関数名　　: Public Sub cfSetTimeTbl()
'*  版数　　　: 001
'*  機能概要　: ﾀｲﾑﾃｰﾌﾞﾙ作成
'*  引数　　　: xFromCol～xToCol:列,xValue:値,xRow:行,xLeftCol:最左列
'*  戻り値　　:
'*  備考　　　: xToColは含まない
'*  更新履歴　: 2002/01/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx 

    xIdx = cint(xFromCol) 
    if xFromCol = xToCol then
		for xIdx = cint(xLeftCol) to cint(xLeftCol) + 95
			xTimeTbl(xIdx, xRow) = xValue
		next
    else
		Do 
			xTimeTbl(xIdx, xRow) = xValue
			xIdx = xIdx + 1
			if xIdx > cint(xLeftCol) + 95 then
				xIdx = cint(xLeftCol)
			end if
		Loop until xIdx = cint(xToCol) 
    end if
End Sub
%>

<%
function cfGetCol(xTime,xLeftTime,xLeftCol) 
'************************************************************************
'*  関数名　　: Public Sub cfGetCol()
'*  版数　　　: 001
'*  機能概要　: 時間(hh:nn)からﾀｲﾑﾃｰﾌﾞﾙの列を求める
'*  引数　　　: xTime:求める時間(hh:nn),xLeftTime:開始時間(hh:nn),xLeftCol:最左列(ﾀｲﾑﾃｰﾌﾞﾙ)
'*  戻り値　　: 列番号
'*  備考　　　: 
'*  更新履歴　: 2002/01/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTempCol
Dim xLeftTimeCol 

	xLeftTimeCol=(cint(Left(xLeftTime,2))+cint(Right(xLeftTime,2))/60)*4
	xTempCol=(cint(Left(xTime,2))+cint(Right(xTime,2))/60)*4-xLeftTimeCol+xLeftCol
	if xTempCol<xLeftCol then
		cfGetCol = xTempCol + 96
	else
		cfGetCol = xTempCol
	end if
    
End function
%>

<%
function cfGetTime(xCol,xSTimeCol,xLeftCol) 
'************************************************************************
'*  関数名　　: cfGetTime()
'*  版数　　　: 001
'*  機能概要　: ﾀｲﾑﾃｰﾌﾞﾙの列から時間(hh:nn)を求める
'*  引数　　　: xCol:求める列,xSTimeCol:開始時間(99.99),xLeftCol:最左列(ﾀｲﾑﾃｰﾌﾞﾙ)
'*  戻り値　　: 列番号
'*  備考　　　: 
'*  更新履歴　: 2002/01/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTempCol
Dim xLeftTimeCol 

	xLeftTimeCol=xSTimeCol*4
	xTempCol=xCol+xLeftTimeCol-xLeftCol
	if xTempCol>95 then
		cfGetTime = afTime((xTempCol - 96)/4)
	else
		cfGetTime = afTime(xTempCol/4)
	end if
    
End function
%>

<%
function afTime(xTime)
'************************************************************************
'*  関数名　　: afTime
'*  版数　　　: 001
'*  機能概要　: 時間のフォーマット
'*  引数　　　: 時間（99.99）
'*  戻り値　　: 時間（99:99）
'*  備考　　　:
'*  更新履歴　: 2001/01/21 Ver 001 版数を001とする  by 山村
'************************************************************************
	afTime = right("00" & int(xTime),2) & ":" & right("00" & (xTime-int(xTime))*60,2)
	
end function
%>
