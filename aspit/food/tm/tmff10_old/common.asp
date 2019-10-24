<!-- common.asp -->
<%
'************************************************************************
'*	ファイル名　: common.asp
'*  機能概要　　: 共通関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>

<%
Sub asMakeDropBox_Time(xSelect,xDefTime,xFlg)
'************************************************************************
'*  関数名　　: Sub asMakeDropBox_Time()
'*  機能概要　: ドロップボックス作成(00:00～23:59)
'*  引数　　　: xSelect :種類[0:時間/1:分]
'*  　　　　　: xDefTime:デフォルト時刻[hh:mm形式]
'*  　　　　　: xFlg    :選択無しﾌﾗｸﾞ[True:選択無し表示/False:選択無し非表示]
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xIdx2

	Select Case CStr(xSelect)
	Case "0"
	'*** 時間 ***
		If CBool(xFlg) Then
			'選択無しを表示%>
			<option value=""></option>
<%		End If
		For xIdx=0 To 23
			xIdx2 = Right("0" & xIdx,2)
			If CStr(xIdx2) = Left(xDefTime,2) Then%>
				<option selected value="<%=xIdx2%>"><%=xIdx2%></option>
<%			Else%>
				<option value="<%=xIdx2%>"><%=xIdx2%></option>
<%			End If
		Next

	Case "1"
	'*** 分 ***
		If CBool(xFlg) Then
			'選択無しを表示%>
			<option value=""></option>
<%		End If
		For xIdx=0 To 45 step 15
			xIdx2 = Right("0" & xIdx,2)
			If CStr(xIdx2) = Right(xDefTime,2) Then%>
				<option SELECTED value="<%=xIdx2%>"><%=xIdx2%></option>
<%			Else%>
				<option value="<%=xIdx2%>"><%=xIdx2%></option>
<%			End If
		Next
	End Select

End Sub
%>