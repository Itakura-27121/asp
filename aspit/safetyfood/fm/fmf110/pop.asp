<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　  : pop.asp
'*  機能概要　　　: 項目名ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳを表示
'*  備考　　　　　: 
'*  更新履歴　    : 2009.11.4 Rev 9.11.4 　　新規作成 by 池松
'*                : Rev 22.6.8   V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************
	Dim apRenban

	Call asMain
%>

<%
Sub asMain

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	apRenban = Request("hidRenban")

	'DB接続
	If Not cfConnectDatabase() Then 
		Call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(pop.asp):" & err.Description, "Error","fmf110")
		Call asDispHtml(99)
		Exit Sub
	End If
	
	'項目名表示
	Call asEditHTML()
	
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/04 Rev 8.11.04 新規作成  by 土井 
'************************************************************************
	Dim xSql		'SQL
	Dim xResult		'検索結果
	Dim xTemp		'Temp
	Dim xKomokuName
	Dim xKomokuException
	Dim xKomoku()
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 項目名"
	xSql = xSql & "     , 注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ"
    xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 "
	xSql = xSql & "         UNION ALL "
	xSql = xSql & "        SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 "
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ"
	xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	xSql = xSql & "               )"
	xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"
	xSql = xSql & " WHERE ﾏｽﾀ識別CD = " & CInt(Request("SelID"))
	xSql = xSql & "   AND 項目連番 = " & CInt(apRenban)
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xKomoku, True)
		Case SQL_NG, SQL_DATA_NONE
			xKomokuName = ""
			xKomokuException = ""
		Case SQL_SUCCESS
			xKomokuName = xKomoku(0,0)
			xKomokuException = xKomoku(1,0)
	End Select

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>項目説明</title>
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<body>
<form name="frmKomoku" action="pop.asp" method="post" target="_self">
	<table width="100%" ALIGN="center" >
	<tr>
		<td>
			<table  width="100%"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="Black">
			<tr height="30">
				<td class="tdHead" width="80px">
					<font class="font01">&nbsp;&nbsp;項目名</font>
				</td>
				<td class="tdData">
					<%=xKomokuName%>
				</td>
			</tr>
			<tr height="30">
				<td class="tdHead" width="80px">
					<font class="font01">&nbsp;&nbsp;項目説明</font>
				</td>
				<td class="tdData">
					<%=xKomokuException%>&nbsp;
				</td>
			</tr>
			</table>
			<table  width="90%"  ALIGN="center" height="50">
			<tr align="center">
				<td width="50%">
					<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:110px;">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidPhase">
</form>
</BODY>
</HTML>
<%
End Sub
%>