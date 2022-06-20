<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../fmf100/vbscriptConst.asp"-->
<%
'************************************************************************
'*  ファイル名　  : popWork.asp
'*  機能概要　　　: 必須項目のワークデータ作成用ポップアップウィンドウ
'*  備考　　　　　: 
'*  更新履歴　    : 2009/11/09 Rev 9.11.09 新規作成  by 鈴木 
'*                : Rev 22.6.10  V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<base target="_top">
</head>
<script language="JavaScript">
<!--
function winClose()
{
	top.window.close();
}
//-->
</script>

<%	
	'変数宣言
	Dim apintErrCd			'エラーコード
	Dim apstrSysDate		'作成日時
	
	Call asMain	
	
Sub asMain

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'----------------------------------------------
	'　引数取得
	'----------------------------------------------
	'ワーク作成日時
	apstrSysDate = Request("hidSysDate")
	
	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	If cfConnectDatabase() = False Then
		'エラー
		Call csOutputLogTxt(err.number, "asMain(popWork.asp):DB接続エラー(" & err.Description & ")", "Error","fmf050")
		apintErrCd = 99
		Call asErr_HTML()
		Exit Sub
	End If
	
	'----------------------------------------------
	'　ワークデータ作成
	'----------------------------------------------
	If Not afInsertWorkData Then
		'エラー
		Call cfCloseDatabase
		Call asErr_HTML()
		Exit Sub
	End If
	
	'HTML作成
	Call asCreate_HTML
	
	'DBクローズ
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afInsertWorkData()
'************************************************************************
'*  関数名　　: afInsertWorkData() 
'*  版数　　　: 001
'*  機能概要　: ワークデータ作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xstrDisplayItemNameCsv
	
On Error Resume Next
	
	afInsertWorkData = False
	
	'----------------------------------------------
	'　キー重複回避のためワークデータを削除
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_FDB商品情報条件設定_項目設定"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
		Response.Write(err.Description)
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWorkData(popWork.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	'----------------------------------------------
	'　常時表示項目名のCSVを作成
	'----------------------------------------------
	xstrDisplayItemNameCsv = ""
	For xIdx = 0 To UBound(agarrDiaplayItemName)
		If xIdx <> 0 Then
			xstrDisplayItemNameCsv = xstrDisplayItemNameCsv & ","
		End If
		xstrDisplayItemNameCsv = xstrDisplayItemNameCsv & "'" & agarrDiaplayItemName(xIdx) & "'"
	Next
	
	'----------------------------------------------
	'　必須項目設定のワークデータを作成
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO WM_FDB商品情報条件設定_項目設定"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 取引先CD"
	xSql = xSql & "     , 取引先区分"
	xSql = xSql & "     , ﾏｽﾀ識別CD"
	xSql = xSql & "     , 項目連番"
	xSql = xSql & "     , 表示順"
	xSql = xSql & "     , 項目名"
	xSql = xSql & "     , 表示ﾌﾗｸﾞ"
	xSql = xSql & "     , 常時表示ﾌﾗｸﾞ"
	xSql = xSql & "     , 選択ﾌﾗｸﾞ"
	xSql = xSql & "     , 注釈ﾎﾟｯﾌﾟｱｯﾌﾟﾌﾗｸﾞ"
	xSql = xSql & "     , 照会ﾌﾗｸﾞ"
	xSql = xSql & ") "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目連番"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.表示順"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目名"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , CASE WHEN M_FDB商品情報条件設定_必須項目.企業CD Is Not Null"
	xSql = xSql & "            THEN 1 ELSE 0 END"
	xSql = xSql & "     , CASE WHEN M_FDBﾏｽﾀ項目名管理.注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ Is Not Null AND M_FDBﾏｽﾀ項目名管理.注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ <> ''"
	xSql = xSql & "            THEN 1 ELSE 0 END"
	xSql = xSql & "     , 1"
    xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
	xSql = xSql & "         UNION ALL "
	xSql = xSql & "        SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	xSql = xSql & "               )"
	xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB商品情報条件設定_必須項目 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD = M_FDB商品情報条件設定_必須項目.ﾏｽﾀ識別CD"
	xSql = xSql & "   AND M_FDBﾏｽﾀ項目名管理.項目連番  = M_FDB商品情報条件設定_必須項目.項目連番"
	xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.企業区分 = " & Session("wk_ComType")
	xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.企業CD   = " & Session("wk_ComCd")
	xSql = xSql & " WHERE M_FDBﾏｽﾀ項目名管理.項目名 NOT IN (" & xstrDisplayItemNameCsv & ")"
	'             ↓常時表示項目は別途抽出
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目連番"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.表示順"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目名"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , CASE WHEN M_FDBﾏｽﾀ項目名管理.注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ Is Not Null AND M_FDBﾏｽﾀ項目名管理.注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ <> ''"
	xSql = xSql & "            THEN 1 ELSE 0 END"
	xSql = xSql & "     , 1"
    xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
	xSql = xSql & "         UNION ALL "
	xSql = xSql & "        SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	xSql = xSql & "               )"
	xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"
	xSql = xSql & " WHERE M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD = 0"
	xSql = xSql & "   AND M_FDBﾏｽﾀ項目名管理.項目名 IN (" & xstrDisplayItemNameCsv & ")"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWorkData(popWork.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	'正常終了
	afInsertWorkData = True
End Function
%>

<%
Sub asCreate_HTML()
'************************************************************************
'*  関数名　　: asCreate_HTML() 
'*  版数　　　: 001
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xIdx
%>
<body style="text-align:center;" onload="document.frmReload.submit();">
<form action="../fmf100/default.asp" method="POST" name="frmReload" action="_self">
	<input type="hidden" name="hidShokaiflg"  value="1">
	<input type="hidden" name="hidCreateData" value="<%= apstrSysDate%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asErr_HTML()
'************************************************************************
'*  関数名　　: asErr_HTML() 
'*  版数　　　: 001
'*  機能概要　: エラーメッセージ表示用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xstrMsg	'ﾒｯｾｰｼﾞ

	Select Case apintErrCd
		Case 99
			xstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select	
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center" height="60%">
	<td nowrap align="center">
		<center>
		<font color="red"><strong><%=xstrMsg%></strong></font></center>
	</td>
</tr>
<tr height="*">
	<td style="text-align:center; vertical-align:middle;">
		<input type="button" value="閉じる" style="width:120px;height:23px;background-color:tomato;color:white;" onclick="winClose();">
	</td>
</tr>
</table>
</body>
</html>
<% 
End Sub
%>