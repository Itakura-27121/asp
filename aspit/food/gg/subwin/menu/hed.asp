<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--

-->
</SCRIPT>
</HEAD>
<%

	'変数宣言
	Dim	aglngMenuKbn				'ﾒﾆｭｰ区分
	Dim aglngTenpoCd				'店舗ｺｰﾄﾞ
    Dim agstrMenuBmnDataTbl()		'ﾒﾆｭｰ部門名保存配列
    Dim agintMenuBmnDataCnt		    'ﾒﾆｭｰ部門名保存配列・件数
    Dim aglngGyotaiCd				'業態CD
	
	'メイン
	call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
<%
	'パラメータ情報の取得
	aglngMenuKbn = Request.QueryString("cgstrMenuKbn")
	aglngTenpoCd = Request.QueryString("cgstrTenpoCd")
	aglngGyotaiCd = Request.QueryString("cgstrGyotaiCd")

	'メニュー・半製品区分がメニューの場合
	if aglngMenuKbn = "0" then
		'メニュー部門情報取得
		if afGetMenuBmn() = false then exit sub	
	end if

	'HTML文作成
	call asMk_Html

%>

<%
end sub
%>

<%
sub asMk_Html()
'************************************************************************
'*  関数名　　: Sub asMk_Html() 
'*  版数　　　: 001
'*  機能概要　: 検索部のHTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 中本
'*            : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>
	<BODY bgcolor="papayawhip">

	<FORM action="body.asp?cgstrMenuKbn=<%=aglngMenuKbn%>
						  &cgstrTenpoCd=<%=aglngTenpoCd%>
						  &cgstrGyotaiCd=<%=aglngGyotaiCd%>
						  &cgstrProc=<%=Request.QueryString("cgstrProc")%>" method="post" name="frmSearch" target="fraBody">
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="320px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>  align="center">
		<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<%if aglngMenuKbn = "0" then%>
			<TD ALIGN="center"><FONT color=white>メニュー選択</FONT></TD>
		<%else%>
			<TD ALIGN="center"><FONT color=white>食材選択</FONT></TD>
		<%end if%>
		</TR>
	</TABLE>
			
	<table WIDTH="320px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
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
		<%if aglngMenuKbn = "0" then%>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor=<% = SUBWIN_TABLE_TITLE %> >
					<font color="white">ﾒﾆｭｰ部門</font>
				</td>
				<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>" >
					<select size="1" id="SelMenuBmn" name="SelMenuBmn" style="WIDTH:120px">
					<% call csMakeList(agstrMenuBmnDataTbl,0,1,"NOSELECT",true,agintMenuBmnDataCnt) %>
					</select>
				</td>
			</tr>
		<%end if%>
		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
				<FONT color=white>コード</FONT>
			</TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 110px" maxlength=14>
				～
				<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 110px" maxlength=14>
			</TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>名称</FONT></TD>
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
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
function afGetMenuBmn()
'************************************************************************
'*  関数名　　: function afGetMenuBmn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のﾒﾆｭｰ部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetMenuBmn = false
	
	'ﾒﾆｭｰ部門ﾏｽﾀからﾃﾞｰﾀ取得
	apstrSQL = "SELECT ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称 "
	apstrSQL =  apstrSQL & " FROM M_店舗ﾒﾆｭｰ部門 "
	apstrSQL =  apstrSQL & " WHERE 企業CD = " & Session("wk_ComCD")
	apstrSQL =  apstrSQL & " AND 店舗CD = " & aglngTenpoCd
	apstrSQL =  apstrSQL & " ORDER BY ﾒﾆｭｰ部門CD"

	select case cfMkArraySearchData(apstrSQL,agintMenuBmnDataCnt,agstrMenuBmnDataTbl,True)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	case SQL_SUCCESS

	end select
	
	afGetMenuBmn = true
	
End function
%>
