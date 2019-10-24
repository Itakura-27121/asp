<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : kekka.asp
'*  版数            : 001
'*  機能概要        : 前回取込結果画面を表示
'*  備考            :
'*  更新履歴        : 2009/11/18  新規作成　by 橋本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<title>取込結果</title>
</head>
<%
	'■ 変数宣言
	Dim apintKekkaCnt		'取込結果件数
	Dim aparrKekkaTbl()		'取込結果配列
	
	'ﾒｲﾝ処理
	Call asMain()


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: 明細画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/11/18 Rev 9.11.18 新規作成  by 橋本
'************************************************************************
	Dim xSql
	Dim xCount
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'初期化
	apintKekkaCnt = 0
	Erase aparrKekkaTbl
	
	'前回取込結果の一覧を取得
	xSql = ""
	xSql = xSql & "SELECT 作成日付"
	xSql = xSql & "     , ﾒｯｾｰｼﾞ"
	xSql = xSql & "  FROM L_FDB商品情報ｱｯﾌﾟﾛｰﾄﾞ結果"
	If (Trim(CStr(Request("KanrenKigyoCd"))) <> "") Then
		xSql = xSql & " WHERE 企業CD = " & Request("KanrenKigyoCd")
		xSql = xSql & "   AND ﾕｰｻﾞID = '" & Request("KanrenUserID") & "'"
	Else
		xSql = xSql & " WHERE 企業CD = " & Session("Wk_ComCd")
		xSql = xSql & "   AND ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	End If
	xSql = xSql & " ORDER BY 行番号"
	'SQL実行
	Select Case  cfMkArraySearchData(xSql, apintKekkaCnt, aparrKekkaTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asMain(kekka.asp)" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			Call asDispMsg(99)
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call asDispMsg(10)
		
		Case SQL_SUCCESS
			Call asDispKekka()
	
	End Select
	
End Sub
%>

<%
Sub asDispMsg(vMsgCd)
'************************************************************************
'*  関数名　　: asDispMsg() 
'*  版数　　　: 001
'*  機能概要　: メッセージ画面表示
'*  引数　　　: vMsgCd:メッセージコード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/18 Rev 9.11.18 新規作成  by 橋本
'************************************************************************
	Dim xMsg
	
	Select Case vMsgCd
		Case 10
			xMsg = "前回取込結果がありませんでした"
		Case 99
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select	

%>
<body>
<table style="height:100%; width:100%;">
<tr height="10%">
	<td style="width:100%; text-align:right;">
		<input type="button" value="閉じる" onclick="window.close();" style="width:80px">
	</td>
</tr>
<tr height="*">
	<td style="width:100%; text-align:center;">
		<font color="red"><strong><%=xMsg%></strong></font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>

<%
Sub asDispKekka()
'************************************************************************
'*  関数名　　: Sub asDispKekka() 
'*  版数　　　: 001
'*  機能概要　: 前回取込結果一覧表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/18 Rev 9.11.18 新規作成  by 橋本
'************************************************************************
	Dim xIdx
%>
<body>
<table align="right">
	<tr>
		<td><input type="button" value="閉じる" onclick="window.close();" style="width:80px"></td>
	</tr>
</table>
<br>
<br>
<br>
<br>
<table border="1" width="650px" align="center" cellspacing="1" cellpadding="1" bordercolor="black">
<tr>
	<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">前回取込日時</font></td>
	<td class="tdData" align="left" width="60%" height="26px"><%=aparrKekkaTbl(0,0)%></td>
</tr>
</table>
<br>
<table border="1" width="650px" align="center"  cellspacing="1" cellpadding="1" bordercolor="black">
<tr>
	<td class="tdHead" align="center" width="100%" height="26px"><font class="font01">取込結果</font></td>
</tr>
<%For xIdx = 0 To UBound(aparrKekkaTbl, 2)%>
<tr>
	<td class="tdData" align="left" width="60%" height="26px"><%=aparrKekkaTbl(1,xIdx)%></td>
</tr>
<%Next%>
</table>	
</body>
</html>
<%
End Sub
%>