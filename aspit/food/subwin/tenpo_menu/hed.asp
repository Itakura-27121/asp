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
	Dim agintTenpoCd
	Dim agintTenpoCnt
	Dim agstrTenpoInf()
	Dim agintFlg
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Request.QueryString("aplngKigyo")
	agintTenpoCd = Request.QueryString("selTenpo")
	if not asGetData then exit sub
	
	'HTML文作成
	%>
	<BODY bgcolor="papayawhip">

	<FORM action="body.asp" method="post" name="frmSearch" target="fraBody">
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="280px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>  align="center">
		<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<TD ALIGN="center"><FONT color=white>店舗メニュー選択</FONT>
			<INPUT type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
			<INPUT type="hidden" name="hidTenpoCd" value="<%= Request.QueryString("selTenpo")%>">
			<input type="hidden" name="hidCtrl" value="<%=request("hidCtrl")%>">
			</TD>
		</TR>
	</TABLE>
			
	<table WIDTH="280px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %> align="center">
		<tr>
			<td NOWRAP WIDTH="75px" bgcolor=<% = SUBWIN_TABLE_TITLE %> >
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
		<TR>
			<TD NOWRAP WIDTH=75px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
				<FONT color=white>メニュー部門</FONT></TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				<select name="selBumon" size="1" style="width:100%">
<%if agintFlg = 0 then
		call csMakeList(agstrTenpoInf,0,1,null,true,agintTenpoCnt)
else%>
				<option value="NOSELECT">選択無し</option>
<%end if%>
				</select></TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=75px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
				<FONT color=white>メニューコード</FONT>
			</TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				<INPUT type="text" name="txtFrom" style="HEIGHT: 20px; WIDTH: 110px" maxlength=14 style="text-align:right">
				～<br>
				<INPUT type="text" name="txtTo" style="HEIGHT: 20px; WIDTH: 110px" maxlength=14 style="text-align:right">
			</TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=75px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>メニュー名称</FONT></TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊				
			</TD>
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
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by みやぎ
'************************************************************************
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
	
	asGetData = false	'初期化
	agintFlg = 0
	'店舗M検索
	apstrSQL = "SELECT ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称 FROM M_店舗ﾒﾆｭｰ部門 WHERE 企業CD = " & aglngKigyoCD & " and 店舗CD = " & agintTenpoCd
	select case cfMkArraySearchData(apstrSQL,agintTenpoCnt,agstrTenpoInf,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintFlg = 1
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
		apstrMsg = "店舗メニュー部門マスタが登録されていません"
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