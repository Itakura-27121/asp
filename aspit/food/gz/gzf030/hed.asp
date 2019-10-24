<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--
//検索内容のチェック
function ChkSearch()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% csIsNumeric "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% csIsNumeric "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtKana" %>
	return true;
}
-->
</SCRIPT>
</HEAD>

<%

	Dim apstrFileSelSQL		'SQL文
	Dim agstrFileData()		'検索結果データ(配置ファイル用)
	Dim aglngFileCnt		'検索データ総数(配置ファイル用)
	Dim agblnResultFlg      '検索結果フラグ
	Dim agstrSearchNm

	agstrSearchNm="検索条件"
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'データの取得
	apstrFileSelSQL = "SELECT 配置ﾌｧｲﾙCD,配置ﾌｧｲﾙ概要 "
	apstrFileSelSQL = apstrFileSelSQL & "FROM M_配置ﾌｧｲﾙ "
	apstrFileSelSQL = apstrFileSelSQL & "ORDER BY 配置ﾌｧｲﾙCD "
	agblnResultFlg = cfMkArraySearchData(apstrFileSelSQL,aglngFileCnt,agstrFileData,true)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'DBエラー時の処理
		call asDisplayMsg(9)		
		exit sub
	end select   

	'HTML文作成
	%>
	<BODY>

	<FORM action="body.asp" method="post" name="frmSearch" target="fraBody">
	<table WIDTH="350px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = PURCHASE_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = PURCHASE_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>  align="center">
		<TR bgcolor=<% = PURCHASE_TABLE_TITLE %>>
			<TD ALIGN="center"><FONT color=white><%=agstrSearchNm%></FONT></TD>
		</TR>
	</TABLE>
			
	<table WIDTH="350px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = PURCHASE_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = PURCHASE_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = PURCHASE_TABLE_BORDERCOLORLIGHT %> align="center">
		<TR>
			<TD NOWRAP WIDTH=80px bgcolor=<% = PURCHASE_TABLE_TITLE %>>
				<FONT color=white>企業コード</FONT>
			</TD>
			<TD NOWRAP bgcolor=<% = PURCHASE_TABLE_FIELD %> >
				<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
				～
				<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
			</TD>
			<TD ALIGN="center" NOWRAP bgcolor=<% = PURCHASE_TABLE_FIELD %> rowspan=3>
				<INPUT type="button" value="リセット" style="HEIGHT: 25px; WIDTH: 70px"
					onclick="document.frmSearch.reset();" id=button1 name=btnReset>
			</TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=80px bgcolor=<% = PURCHASE_TABLE_TITLE %>>
				<FONT color=white>企業名称</FONT></TD>
			<TD NOWRAP bgcolor=<% = PURCHASE_TABLE_FIELD %> >
				＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊
			</TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=80px bgcolor=<% = PURCHASE_TABLE_TITLE %>>
				<FONT color=white>配置ファイル</FONT></TD>
			<TD NOWRAP bgcolor=<% = PURCHASE_TABLE_FIELD %> >
			<select name="selFilCD" size="4" style="width:100%">
<%
			call csMakeList(agstrFileData,0,1,"NOSELECT",true,aglngFileCnt)
%>
		</TR>
	</TABLE>
	</FORM>

	</BODY>
	</HTML>
<%
end sub
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/31 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrMsg

	select case apintMsgCd
	'呼出元処理：企業・店舗選択
	case 1
		apstrMsg = "配置ファイルマスタにデータがありません。<br>システム管理者にご連絡下さい。"
	case 9
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<HTML>
	<HEAD>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<LINK rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
	</HEAD>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
