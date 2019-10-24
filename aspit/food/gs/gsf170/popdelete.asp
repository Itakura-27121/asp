<%@ Language=VBScript %> 
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp" -->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名      : popdelete.asp
'*  版数            : 001
'*  機能概要        : ダウンロードパターン削除画面
'*  備考            :
'*  更新履歴        : 2007/04/10 Rev7.4.4 新規作成 by 安倍
'************************************************************************
	'変数宣言
	Dim aplngKigyoCd
	Dim apstrUserId
	Dim aplngDLPatternCnt
	Dim apstrDLPatternData()
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>ダウンロードパターン削除</title>
</head>

<script Language="JavaScript">
<!--
	history.forward();
-->
</script>

<%
	'主処理
	Call asMain()
%>

<%
Sub asMain()

	'引継値取得
	aplngKigyoCd = Request("hidPopKigyoCd")
	apstrUserId  = Request("hidPopUserId")
	
	'DB接続
	If cfConnectDatabase = false Then
		Call csOutputLogTxt(Err.Number, "asMain(popdelete.asp) データベースエラー：" & Err.Description, "Error", SESSION("PROCID"))
		Call asErrorHTML(99)
		Exit Sub
	End If

	Select Case CStr(Request("hidPopFlg"))
		Case "1"
			' 削除処理を実行
			objConn.BeginTrans
			If afDeleteDLPattern = False Then
				objConn.RollbackTrans
				Call asErrorHTML(2)
			End If
			objConn.CommitTrans
			Call asErrorHTML(3)
		Case Else
			' ダウンロード集計パターン一覧を取得
			If afGetDLPattern = False Then
				Call cfCloseDatabase()
				Exit Sub
			End If

			' HTML作成
			Call asEditHTML()
	End Select

	'DB接続解除
	Call cfCloseDatabase()
	
End Sub
%>

<%
Function afGetDLPattern()
'************************************************************************
'*  関数名      : Function afGetDLPattern
'*  版数        : 001
'*  機能概要    : ダウンロード集計パターンを取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2007/04/10 Rev7.4.4 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afGetDLPattern = False
	
	xSql = ""
	xSql = xSql & "SELECT ﾊﾟﾀｰﾝID"
	xSql = xSql & "     , ﾊﾟﾀｰﾝ名称"
	xSql = xSql & "  FROM M_仕入実績集計ﾊﾟﾀｰﾝ管理"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 更新ﾕｰｻﾞID = '" & apstrUserId & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       ﾊﾟﾀｰﾝ名称, ﾊﾟﾀｰﾝID"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngDLPatternCnt, apstrDLPatternData, False)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Call asErrorHTML(1)
			Exit Function
		Case Else
			Call csOutputLogTxt(Err.Number, "afGetDLPattern(popdelete.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			Call asErrorHTML(99)
			Exit Function
	End Select
	
	'正常終了
	afGetDLPattern = True
End Function
%>

<%
Function afDeleteDLPattern()
'************************************************************************
'*  関数名      : Function afDeleteDLPattern
'*  版数        : 001
'*  機能概要    : ダウンロードパターンを削除
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2007/04/10 Rev7.4.4 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xMaxIdx

	afDeleteDLPattern = False

	' ダウンロードパターンの数を取得
	xMaxIdx = Request("hidDLPatternCnt")
	If xMaxIdx = "" Then
		Exit Function
	End If

	For xIdx = 0 To xMaxIdx
		'選択されているダウンロードパターン情報を削除
		If Trim(Request("chkDelete" & xIdx)) = "on" Then
			'『M_仕入実績集計ﾊﾟﾀｰﾝ管理』のデータ削除
			xSql = ""
			xSql = xSql & "DELETE "
			xSql = xSql & "  FROM M_仕入実績集計ﾊﾟﾀｰﾝ管理"
			xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
			xSql = xSql & "   AND 更新ﾕｰｻﾞID = '" & apstrUserId & "'"
			xSql = xSql & "   AND ﾊﾟﾀｰﾝID = " & Request("hidDLPatternId" & xIdx)
			xSql = xSql & "   AND ﾊﾟﾀｰﾝ名称 = '" & Request("hidDLPatternNm" & xIdx) & "'"
			objConn.Execute xSql
			If Err <> 0 Then
				Call csOutputLogTxt(Err.Number, "afDeleteDLPattern(popdelete.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			End If
			'『M_仕入実績DLﾊﾟﾀｰﾝ管理』のデータ削除
			xSql = ""
			xSql = xSql & "DELETE "
			xSql = xSql & "  FROM M_仕入実績DLﾊﾟﾀｰﾝ管理"
			xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
			xSql = xSql & "   AND 更新ﾕｰｻﾞID = '" & apstrUserId & "' "
			xSql = xSql & "   AND ﾊﾟﾀｰﾝID = " & Request("hidDLPatternId" & xIdx)
			objConn.Execute xSql
			If Err <> 0 Then
				Call csOutputLogTxt(Err.Number, "afDeleteDLPattern(popdelete.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			End If
		End If
	Next
	
	'正常終了
	afDeleteDLPattern = True
End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML
'*  版数        : 001
'*  機能概要    : 画面作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/04/10 Rev7.4.4 新規作成 by 安倍
'************************************************************************
	Dim xIdx
%>
<script language="JavaScript">
<!--//
function afExeDelete() {
	var apDelFlg;
	apDelFlg = false;
	// 削除対象が選択されているか調べる
<%	For xIdx = 0 To UBound(apstrDLPatternData, 2) %>
		if(frmPopDelete.chkDelete<%=xIdx%>.checked == true) {
			apDelFlg = true;
		}
<%	Next %>
	
	// 削除対象が選択されていなければここで終了
	if(apDelFlg == false) {
		alert("削除対象を1件以上選択してください");
		return;
	} else {
		if(! confirm("選択されたダウンロードパターンを削除します。よろしいですか")) {
			return;
		}
	}
	frmPopDelete.hidPopFlg.value=1;
	frmPopDelete.submit();
}
//-->
</script>
<body>
<form name="frmPopDelete" action="popdelete.asp" method="POST" target="_self">
	<center>
		<input type="button" style="width:120px" name="btnDelete" value="削除" onclick="afExeDelete();">
		<input type="reset" style="width:120px" name="btnReset" value="リセット">
		<input type="button" style="width:120px" name="btnClose" value="閉じる" onclick="window.close();">
		<p></p>
		<table width="400px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
		<tr height="23px">
			<td nowrap align="center" width="40px" bgcolor="<%= PURCHASE_TABLE_TITLE %>"><font color="white">削除</font></td>
			<td nowrap align="center" width="350px" bgcolor="<%= PURCHASE_TABLE_TITLE %>"><font color="white">ダウンロードパターン名</font></td>
		</tr>
		<%For xIdx = 0 To UBound(apstrDLPatternData, 2)%>
		<tr height="23px">
			<td nowrap align="center" width="40px" bgcolor="<%= PURCHASE_TABLE_FIELD %>">
				<input type="checkbox" name="chkDelete<%=xIdx%>">
			</td>
			<td nowrap align="left" width="350px" bgcolor="<%= PURCHASE_TABLE_FIELD %>">
				<%= apstrDLPatternData(1, xIdx)%>
			</td>
			<input type="hidden" name="hidDLPatternId<%=xIdx%>" value="<%= apstrDLPatternData(0, xIdx)%>">
			<input type="hidden" name="hidDLPatternNm<%=xIdx%>" value="<%= apstrDLPatternData(1, xIdx)%>">
		</tr>
		<%Next%>
		</table>
	</center>
	<input type="hidden" name="hidPopKigyoCd" value="<%= aplngKigyoCd %>">
	<input type="hidden" name="hidPopUserId" value="<%= apstrUserId %>">
	<input type="hidden" name="hidPopFlg">
	<input type="hidden" name="hidDLPatternCnt" value="<%= UBound(apstrDLPatternData, 2)%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML(apVal)
'************************************************************************
'*  関数名      : Sub asErrorHTML
'*  版数        : 001
'*  機能概要    : エラー画面表示
'*  引数        : apVal
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/04/10 Rev7.4.4 新規作成 by 安倍
'************************************************************************
	Dim xMsg

	Select Case apVal
		Case 1
			xMsg = "ダウンロードパターンの登録がありません"
		Case 2
			xMsg = "ダウンロードパターンの削除処理に失敗しました"
		Case 3
			xMsg = "ダウンロードパターンを削除しました"
		Case Else
			xMsg = "処理がタイムアウトになりました<br>時間を置いて再度実行してください"
	End Select
%>
<script language="JavaScript">
<!--//
function afCloseWindow() {
	// 削除画面終了時に呼出側画面を更新
<%	If apVal = 3 Then %>
	opener.location.reload();
<%	Else %>
	// DLﾊﾟﾀｰﾝが削除されていない場合はウィンドウのクローズだけ
	window.close();
<%	End If %>
//	opener.frmReload.submit();
}
//-->
</script>
<body onunload="if(opener.frmReload != null){afCloseWindow();}">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr>
	<td nowrap align="center">
		<center>
			<p align="center"><font color="red"><strong><%= xMsg %></strong></font></p>
			<br>
			<input type="button" name="btnClose" value="閉じる" style="width:80px;" onclick="afCloseWindow();">
		</center>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>
