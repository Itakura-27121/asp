<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 配送基本地区マスタの企業明細データ画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/02 Ver 001 版数を001とする  by 大谷
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

</head>

<%
	
Dim aglngGyoshaCd			'引継企業コード
dim agstrUserId				'引継ﾕｰｻﾞID
Dim aglngKigyoCd			'企業コード
Dim aglngKigyoNm			'企業名
Dim agintNohinbi(7)			'納品日1～7
Dim agintIndex	

	'メイン
	call Main

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************


	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納 
	aglngKigyoCd	= Request("hidKigyoCd")		'企業コード
	aglngKigyoNm	= Request("hidKigyoNm")		'企業名
	agintNohinbi(1) = Request("hidNohinbi1")	'納品日1
	agintNohinbi(2) = Request("hidNohinbi2")	'納品日2
	agintNohinbi(3) = Request("hidNohinbi3")	'納品日3
	agintNohinbi(4) = Request("hidNohinbi4")	'納品日4
	agintNohinbi(5) = Request("hidNohinbi5")	'納品日5
	agintNohinbi(6) = Request("hidNohinbi6")	'納品日6
	agintNohinbi(7) = Request("hidNohinbi7")	'納品日7


%>
	<body>

	<!--見出し・明細部-->
	<TABLE WIDTH="700px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
			<TD width="34%" height="14px" align=center>
				<FONT color=white>企業名</FONT>
			</TD>
			<TD width="10%" height="14px" align=center>
				<FONT color=white>納品曜日</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>日</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>月</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>火</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>水</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>木</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>金</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>土</FONT>
			</TD>
		</TR>
		

		<TR height=14px bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--企業名-->
			<TD width="34%" align=left><%=aglngKigyoNm %></TD>			
			<TD width="10%" height=10px align=center>
				<font color="SaddleBrown">発注曜日</font>
			</TD>
			<!--納品日1-->
			<TD width="8%" align=center><%=afSetNohinbi(agintNohinbi(1)) %></TD>			
			<!--納品日2-->
			<TD width="8%" align=center><%=afSetNohinbi(agintNohinbi(2)) %></TD>			
			<!--納品日3-->
			<TD width="8%" align=center><%=afSetNohinbi(agintNohinbi(3)) %></TD>			
			<!--納品日4-->
			<TD width="8%" align=center><%=afSetNohinbi(agintNohinbi(4)) %></TD>			
			<!--納品日5-->
			<TD width="8%" align=center><%=afSetNohinbi(agintNohinbi(5)) %></TD>			
			<!--納品日6-->
			<TD width="8%" align=center><%=afSetNohinbi(agintNohinbi(6)) %></TD>			
			<!--納品日7-->
			<TD width="8%" align=center><%=afSetNohinbi(agintNohinbi(7)) %></TD>			

		</TR>
				

	</TABLE>
	<form>
	    <input type="hidden" name="hidKigyoCd"  value=<%=aglngKigyoCd%> >
	    <input type="hidden" name="hidKigyoNm"  value=<%=aglngKigyoNm%> >
	    <input type="hidden" name="hidNohinbi1" value=<%=agintNohinbi(1)%> >
	    <input type="hidden" name="hidNohinbi2" value=<%=agintNohinbi(2)%> >
	    <input type="hidden" name="hidNohinbi3" value=<%=agintNohinbi(3)%> >
	    <input type="hidden" name="hidNohinbi4" value=<%=agintNohinbi(4)%> >
	    <input type="hidden" name="hidNohinbi5" value=<%=agintNohinbi(5)%> >
	    <input type="hidden" name="hidNohinbi6" value=<%=agintNohinbi(6)%> >
	    <input type="hidden" name="hidNohinbi7" value=<%=agintNohinbi(7)%> >

	</form>

	</body>
	</html>
<%
end sub
%>


<%
function afSetNohinbi(apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetNohinbi() 
'*  版数　　　: 001
'*  機能概要　: 曜日をセットする
'*  引数　　　: apintNohinbi
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	select case apintNohinbi
	case "1"
	    afSetNohinbi = "日"
	case "2"
	    afSetNohinbi = "月"
	case "3"
	    afSetNohinbi = "火"
	case "4"
	    afSetNohinbi = "水"
	case "5"
	    afSetNohinbi = "木"
	case "6"
	    afSetNohinbi = "金"
	case "7"
	    afSetNohinbi = "土"
	case else
	    afSetNohinbi = "　"
	end select



end function
%>


