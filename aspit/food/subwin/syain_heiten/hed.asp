<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</HEAD>

<%
	Dim aglngKigyoCd
	Dim agintTenpoCnt
	Dim agstrTenpoInf()
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Request.QueryString("aplngKigyo")
	
	if not asGetData then exit sub
	
	'HTML文作成
	%>
	<BODY bgcolor="papayawhip">

	<FORM action="body.asp" method="post" name="frmSearch" target="fraBody">
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="240px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>  align="center">
		<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<TD ALIGN="center"><FONT color=white>従業員選択</FONT>
			<INPUT type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
			<INPUT type="hidden" name="hidTenpoCd" value="<%= Request.QueryString("selTenpo")%>">
			<INPUT type="hidden" name="hidDate" value="<%= Request.QueryString("hidDate")%>">
			<INPUT type="hidden" name="hidstrId" value="<%= Request.QueryString("apstrId")%>">
			<INPUT type="hidden" name="hidstrCd" value="<%= Request.QueryString("apstrCd")%>">
			<INPUT type="hidden" name="hidBaseDate" value="<%= Request.QueryString("apstrBaseDate")%>"></TD>
		</TR>
	</TABLE>
			
	<table WIDTH="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %> align="center">
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor=<% = SUBWIN_TABLE_TITLE %> >
				<font color="white">表示件数</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>" >
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>件
			</td>
		</tr>
<%	if cint(Request("apKbn"))=1 then
%>		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
				<FONT color=white>店舗</FONT></TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				<select name="selTenpo" size="1" style="width:100%">
<%
		call csMakeList(agstrTenpoInf,0,1,Request("selTenpo"),true,agintTenpoCnt)
%>				</select></TD>
		</TR>
<%	end if
%>		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
				<FONT color=white>コード</FONT>
			</TD>
<!---upd Hayashida ここのMaxLengthを8に変更しました-->
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				<INPUT type="text" name="txtFrom" style="HEIGHT: 20px; WIDTH: 63px" maxlength=8 style="text-align:right">
				～
				<INPUT type="text" name="txtTo" style="HEIGHT: 20px; WIDTH: 63px" maxlength=8 style="text-align:right">
			</TD>
<!---upd Hayashida ここのMaxLengthを8に変更しました-->
		</TR>
		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>名称</FONT></TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊
<%	if cint(Request("apKbn"))<>1 then
%>				<input type="hidden" name="selTenpo" value="<%=Request("selTenpo")%>">
<%	end if				
%>			</TD>
		</TR>
	</TABLE>
	</FORM>
	</BODY>
	</HTML>
<%
end sub
%>

<%
function asGetData() 
'************************************************************************
'*  関数名　　: Sub asGetData() as Boolean
'*  版数　　　: 001
'*  機能概要　: マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
	
	asGetData = false	'初期化
	
	'店舗M検索
	apstrSQL = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCD
	apstrSQL = apstrSQL & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & Request.QueryString("apstrBaseDate") & "'"
	apstrSQL = apstrSQL & " ORDER BY M_店舗.店舗CD"
	select case cfMkArraySearchData(apstrSQL,agintTenpoCnt,agstrTenpoInf,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select

	asGetData = true	'戻値ｾｯﾄ
			
end function
%>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "店舗マスタが登録されていません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorMsg=<% = apstrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
end sub
%>