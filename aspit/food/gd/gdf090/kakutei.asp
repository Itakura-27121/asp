<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名	    : kakutei.asp
'*  版数			: 001
'*  機能概要		: 確定処理 / 処理中強制解除処理
'*  備考			:
'*  更新履歴　      : 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

</head>

<%
Dim apShimeYm

	Call Main
%>
<%
Sub Main()
'************************************************************************
'*  関数名		: Main
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  備考		:
'*  更新履歴　  : 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************

	Select Case Request("hidKakuteiPhase")
		Case "4"
			'★処理中強制解除
			Call afDeleteData()
			
		Case "9"
			'★確定処理
			Call afKakutei()
			
	End Select
%>
<%
End Sub
%>
<%
Function afDeleteData()
'************************************************************************
'*  関数名　　: afDeleteData() 
'*  版数　　　: 001
'*  機能概要　: WD_支払集計処理テーブルのクリア（処理中強制解除）
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt

	afDeleteData = False

	if Not(cfConnectDatabase) then
		Call asDisplayMsg(99)
		exit Function
	end if

	xSql = "delete from WD_支払集計処理 "

	objConn.Execute xSql, xCnt
	
	If Err.Number <> 0 Then
		Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
		Call csOutputLogTxt(err.number, "afDeleteData(kakutei.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")		
		objConn.RollbackTrans
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	Call cfCloseDatabase

	'結果HTML表示	
	Call asDisplayMsg(10)
	
	afDeleteData = True

End Function
%>

<%
Function afKakutei()
'************************************************************************
'*  関数名　　: afKakutei() 
'*  版数　　　: 001
'*  機能概要　: 確定処理を実行
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
	Dim xSql
	Dim xRecCount
	Dim xShiharaiYm
	Dim xTemp()
	Dim xCnt

	afKakutei = False

	if Not(cfConnectDatabase) then
		exit Function
	end if
	
	' 選択支払年月を取得
	xShiharaiYm = Request("hidYear") & "/" & Request("hidMonth") & "/01 00:00:00"
	
	xSql = "select 今回支払年月 from D_請求ｺﾝﾄﾛｰﾙ where id = 0"	
	
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)		
	Case SQL_DATA_NONE, SQL_DATA_DEL
		Call asDisplayMsg(2)
		Exit Function	
	Case SQL_NG
		Call asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "afKakutei(kakutei.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Exit Function
	End Select	
	
	' 確定対象年月チェック
	if  xTemp(0,0) <  Format(xShiharaiYm, "YYYY/MM") then
		apShimeYm = left(xTemp(0,0),4) & "年" & cint(mid(xTemp(0,0),6,2)) & "月"
		Call asDisplayMsg(3)
		Exit Function			
	end if
	if  xTemp(0,0) >  Format(xShiharaiYm, "YYYY/MM") then
		apShimeYm = Request("hidYear") & "年" & cint(Request("hidMonth")) & "月"
		Call asDisplayMsg(4)
		Exit Function			
	end if	

	' トランザクションを実行
	objConn.BeginTrans

	' D_請求ｺﾝﾄﾛｰﾙの今回支払年月を更新
	xSql = "update D_請求ｺﾝﾄﾛｰﾙ set "
	xSql = xSql & " 今回支払年月 = '" & Format(DateAdd("m", 1, xShiharaiYm), "YYYY/MM") & "' "
	xSql = xSql & " where id = 0"
	objConn.Execute xSql, xRecCount
	
	If Err.Number = 0 Then
		Call csInsLog(0, xSql, xRecCount, Err.Number, Err.Description, FALSE)
	Else
		Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
		Call csOutputLogTxt(err.number, "afKakutei(kakutei.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		objConn.RollbackTrans
		Exit Function
	End If

	' D_支払履歴を更新
	xSql = "update D_支払履歴 set "
	xSql = xSql & " 締実行日 = '" & Format(now, "YYYY/MM/DD") & "' "
	xSql = xSql & ",確定ﾌﾗｸﾞ=1"
	xSql = xSql & ",処理区分=1"
	xSql = xSql & " where 支払対象年月 = '" &  Format(xShiharaiYm, "YYYY/MM") & "' "

	objConn.Execute xSql, xRecCount
	If Err.Number = 0 Then
		Call csInsLog(0, xSql, xRecCount, Err.Number, Err.Description, FALSE)
	Else
		Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
		Call csOutputLogTxt(err.number, "afKakutei(kakutei.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		objConn.RollbackTrans
		Exit Function
	End If

	' コミット
	objConn.CommitTrans

	Call cfCloseDatabase

	'結果HTML表示
	Call asDisplayMsg(1)

	afKakutei = True
	
End Function
%>
<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
Dim xMsg

	select case pErr
	case 1
		xMsg = "支払集計確定処理が終了しました"	
	case 2
		xMsg = "請求ｺﾝﾄﾛｰﾙが設定されていません"
	case 3
		xMsg = apShimeYm & "の確定処理が行われていません"
	case 4
		xMsg = apShimeYm & "は確定処理済です"			
	Case 10
		xMsg = "支払集計処理を強制中断しました"
	case 99
		xMsg = "支払集計確定処理が失敗しました。管理者に確認をしてください"
	end select
	
%>
<body onload="parent.fraCommand.afCommandOK();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font>
			</center></td></tr>
	</table>
</body>
</html>

<%
end sub
%>
