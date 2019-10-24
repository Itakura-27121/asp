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
'*  版数　　　　　: 001
'*  機能概要　　　: 項目名ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳを表示
'*  備考　　　　　: 
'*  更新履歴　    : 2008/12/18  新規作成  by 土井 
'************************************************************************
Dim apRenban
'Rev 9.11.4 hashimoto---s
Dim apSelectId
'Rev 9.11.4 hashimoto---e

	call asMain

sub asMain

	'セッションチェック
	if not cfSessionChk then exit sub
	
	apRenban = Request("hidRenban")
	'Rev 9.11.4 hashimoto---s
	apSelectId = Request("hidSelectID")
	'Rev 9.11.4 hashimoto---e

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if not cfConnectDatabase() then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(pop.asp):" & err.Description, "Error","fmf020")
		Call asDispHtml(99)
		exit sub
	end If
	
	'項目名表示
	call asEditHTML()
	
end sub

sub asEditHTML()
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

	xSql = "SELECT 項目名, 注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ "
	xSql = xSql & "FROM M_FDBﾏｽﾀ項目名管理 "
	'Rev 9.11.4 hashimoto---s
	'xSql = xSql & "WHERE ﾏｽﾀ識別CD = " & cint(SESSION("SelectID")) & " AND 項目連番 = " & cint(apRenban)
	xSql = xSql & "WHERE ﾏｽﾀ識別CD = " & cint(apSelectId) & " AND 項目連番 = " & cint(apRenban)
	'Rev 9.11.4 hashimoto---e

	xResult = cfMkArraySearchData(xSql,xTemp,xKomoku,true)
	select case xResult
	case SQL_NG, SQL_DATA_NONE
		xKomokuName = ""
		xKomokuException = ""
	case SQL_SUCCESS  '成功
		xKomokuName = xKomoku(0,0)
		xKomokuException = xKomoku(1,0)
	end select

%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>項目説明</title>
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</HEAD>
<BODY>
<form name="frmKomoku" action=pop.asp method="post" target="_self">
<table width="100%" ALIGN="center" ><tr><td>
<table  width="100%" ><tr><td>
</table></td></tr>
<table  width="100%"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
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
			<%=xKomokuException%>
		</td>
	</tr>
</table>
<table  width="90%"  ALIGN="center" height="50">
	<tr align="center"><td width="50%">
		<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:110px;">	</td>
	</tr>
</table>
	<input type="hidden" name="hidPhase">
</form>
</BODY>
</HTML>
<%end sub%>