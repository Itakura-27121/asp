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
'*  機能概要		: タイトル表示
'*  備考			:
'*  更新履歴　　	: 2006/01/24 Rev 6.1.23 by 安倍
'*          　      : 2009/05/08 Rev 9.5.8 請求対象にメーカーを追加 by 鈴木
'*                  : Rev 20.1.10 No.76【保守】請求処理操作ログ追加 by 西野
'*                  : Rev 22.11.15 V2A9-455【保守】WEB発行確定について (help-8579) by 松尾
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<script Language="JavaScript">
<!--

//-->
</script>

</head>

<%
	'メイン処理
	Call Main
%>

<%
Sub Main()
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not(cfConnectDatabase) Then
		'エラー
		Call asDisplayMsg(99)
		Exit Sub
	End If
	
	Select Case Request("hidKakuteiPhase")
		Case "4" '処理中強制解除
			If afDeleteData Then
				'処理成功
				asDisplayMsg(10)
			Else
				'エラー
				asDisplayMsg(99)
			End If
			
		Case "9" '確定
			If afSeikyuKakutei Then
				'処理成功
				Call asDisplayMsg(1)
			Else
				'エラー
				Call asDisplayMsg(99)
			End If
			
	End Select
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afDeleteData()
'************************************************************************
'*  関数名　　: afDeleteData() 
'*  版数　　　: 001
'*  機能概要　: WD_請求情報テーブルのクリア
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2006/06/22 Rev 6.6.22 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afDeleteData = False

	xSql = "DELETE FROM WD_請求処理 "

	' 削除処理を実行
	If Not cfExecSql(xSql) Then
		'エラー
		Exit Function
	End If
	
	afDeleteData = True
	
End Function
%>

<%
Function afSeikyuKakutei()
'************************************************************************
'*  関数名　　: afSeikyuKakutei() 
'*  版数　　　: 001
'*  機能概要　: 請求確定処理を実行
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2006/01/23 Rev 6.1.23 新規作成 by 安倍
'*          　: 2009/05/08 Rev 9.5.8 請求対象にメーカーを追加 by 鈴木
'*          　: 2010/10/14 Rev 10.10.14 D_請求書履歴のWEB発行済ﾌﾗｸﾞの更新追加　by東嶋
'*            : Rev 20.1.10 No.76【保守】請求処理操作ログ追加 by 西野
'************************************************************************
	Dim xSql
	Dim xRecCount
	Dim xNow

	afSeikyuKakutei = False

	' トランザクションを実行
	objConn.BeginTrans

	Call  csOutputLogTxt("【請求確定処理】afSeikyuKakutei(kakutei.asp)",  xSql, "Error", "gdf020_" & Session("LOGONID"))

	' 選択請求年月を取得
	xNow = Request("hidYear") & "/" & Request("hidMonth") & "/01 00:00:00"

	' 請求ｺﾝﾄﾛｰﾙテーブルの締年月を更新
	xSql = "UPDATE D_請求ｺﾝﾄﾛｰﾙ SET "
	Select Case CStr(Request("hidSeikyu"))
		Case "3" '企業請求
			xSql = xSql & " 企業今回締年月 = '" & Format(DateAdd("m", 1, xNow), "YYYY/MM") & "' "
		Case "2" '仕入先請求
			xSql = xSql & " 取引先今回締年月 = '" & Format(DateAdd("m", 1, xNow), "YYYY/MM") & "' "
		Case "6" 'メーカー請求
			xSql = xSql & " ﾒｰｶｰ今回締年月 = '" & Format(DateAdd("m", 1, xNow), "YYYY/MM") & "' "
	End Select

	objConn.Execute xSql, xRecCount

	If Err.Number = 0 Then
		Call csInsLog(0, xSql, xRecCount, Err.Number, Err.Description, False)
	Else
		'エラー
		Call csInsLog(0, xSql, 0, Err.Number, Err.Description, False)
		objConn.RollbackTrans
		Exit Function
	End If
	
	'請求書履歴の締実行日を更新
	xSql = ""
	xSql = xSql & "UPDATE D_請求書履歴"
	xSql = xSql & "   SET 締実行日      = '" & Format(Now(), "YYYY/MM/DD") & "' "
	xSql = xSql & " WHERE 企業区分      =  " & CStr(Request("hidSeikyu"))
	xSql = xSql & "   AND LEFT(締日, 7) = '" & Left(xNow, 5) & "' "
	objConn.Execute xSql, xRecCount
 
	Call  csOutputLogTxt(Err.number,  xSql, "Error", "gdf020_" & Session("LOGONID"))

	If Err.Number = 0 Then
		Call csInsLog(0, xSql, xRecCount, Err.Number, Err.Description, FALSE)
	Else
		'エラー
		Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
		objConn.RollbackTrans
		Exit Function
	End If

	
	'WEB発行ﾌﾗｸﾞの更新
	
	xSql = ""
	xSql = xSql & "UPDATE D_請求書履歴"
	xSql = xSql & "   SET WEB発行済ﾌﾗｸﾞ      = 1 "
	xSql = xSql & " FROM D_請求書履歴 "
	xSql = xSql & "   INNER JOIN D_請求 "
	xSql = xSql & "   ON  D_請求書履歴.企業区分 = D_請求.企業区分 "
	xSql = xSql & "   AND D_請求書履歴.企業CD = D_請求.企業CD "
	xSql = xSql & "   AND D_請求.契約開始日 <= '" & Left(xNow, 7) & "/99'"
	xSql = xSql & "   AND LEFT(D_請求.契約終了日,7) >= '" & Left(xNow, 7) & "'"
	xSql = xSql & "   AND LEFT(D_請求.停止日付,7) > '" & Left(xNow, 7) & "'"
	xSql = xSql & "   AND D_請求.Web発行 = 1 "
	xSql = xSql & "   AND (   D_請求.請求期間区分=0 "
	xSql = xSql & "        OR (    D_請求.請求期間区分=1"
	xSql = xSql & "            AND (   CASE D_請求.請求開始月 "
	xSql = xSql & "                    WHEN 1 THEN 7 WHEN 2 THEN 8 WHEN 3 THEN 9 WHEN 4 THEN 10 "
	xSql = xSql & "                    WHEN 5 THEN 11 WHEN 6 THEN 12 WHEN 7 THEN 1 WHEN 8 THEN 2 "
	xSql = xSql & "                    WHEN 9 THEN 3 WHEN 10 THEN 4 WHEN 11 THEN 5 WHEN 12 THEN 6 END = " & cint(right(Left(xNow, 7),2)) & " "
	xSql = xSql & "                 OR D_請求.請求開始月 = " & right(Left(xNow, 7),2)
	xSql = xSql & "                )"
	xSql = xSql & "           )"
	xSql = xSql & "        OR (    D_請求.請求期間区分 = 2"
	xSql = xSql & "            AND D_請求.請求開始月  = " & right(Left(xNow, 7),2)
	xSql = xSql & "           )"
	xSql = xSql & "       )"
    xSql = xSql & " WHERE SUBSTRING(CONVERT(varchar, D_請求書履歴.締ID), 2, 6) <= '" & Left(Format(xNow, "YYYY/MM"), 4) & Right(Format(xNow, "YYYY/MM"), 2) & "'" 
 
	Call  csOutputLogTxt("【WEB発行済ﾌﾗｸﾞの更新】" & Err.number,  xSql, "Error", "gdf020_" & Session("LOGONID"))
	
    objConn.Execute xSql, xRecCount
	If Err.Number = 0 Then
		Call csInsLog(0, xSql, xRecCount, Err.Number, Err.Description, FALSE)
	Else
		'エラー
		Call csOutputLogTxt(Err.number,  xSql, "Error", "gdf020")
		Call csInsLog(0, xSql, 0, Err.Number, Err.Description, FALSE)
		objConn.RollbackTrans
		Exit Function
	End If



	' コミット
	objConn.CommitTrans

	afSeikyuKakutei = True
	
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
'*  更新履歴　: 2004/12/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	Select Case pErr
		Case 1
			xMsg = "請求確定処理が終了しました"
		Case 10
			xMsg = "請求処理を強制中断しました"
		Case 99
			xMsg = "請求確定処理が失敗しました。管理者に確認をしてください"
	End Select
	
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
