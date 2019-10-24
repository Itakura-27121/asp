<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%

'************************************************************************
'*  ファイル名　  : Shokuzai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 業者企業食材マスタから食材データ画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/29 Ver 001 版数を001とする  by 大谷
'*  更新履歴　　　: 2001/04/17 Ver 002 METAﾀｸﾞの位置変更  by 林田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
	
//-->
</script>

</head>

<%
	
Dim aglngKigyoCd		'引継企業コード
Dim aglngShiireCd		'仕入先コード
Dim agstrShimejikan		'締め時間
Dim aglngShokuzaiCd		'食材コード
Dim agstrShokuzaiNm		'食材名称
Dim agstrNohinbi		'納品日
Dim agstrKirikaeJikan	'発注日切替時間
Dim aglngGyoshokuCd		'業者食材コード
Dim apKamokuNm			'科目名称
Dim apHaisoCd			'配送部門CD

Dim agstrDataTbl()		'保存配列
Dim agintDataCnt		'保存配列・件数
Dim agstrSql			'SQL文
Dim agstrSysDate		'システム日付
Dim agstrMsg			'エラーメッセージ

	'メイン
	call Main
	call cfChgNumToStr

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
	aglngKigyoCd	= Session("Wk_ComCd")					'企業コード
	aglngShiireCd	= Request("hidShiireCd")				'仕入先コード
'	agstrShimejikan	= Request("hidShimejikan")				'締め時間
	aglngShokuzaiCd	= Request("hidShokuzaiCd")				'食材コード
	agstrShokuzaiNm	= Request("hidShokuzaiNm")				'食材名称
	agstrNohinbi	= cfFormatDate(Request("Taisho_Year"),Request("Taisho_Month"),Request("Taisho_Day"))'納品日
'	agstrKirikaeJikan=Request("hidKirikaejikan")			'発注日切替時間
	aglngGyoshokuCd	= Request("hidGyoshokuCd")				'業者食材コード
	if Request("selKamoku")<>"0" then
		apKamokuNm  = Request("hidKamokuNM")
	end if
	apHaisoCd       = Request("selHaiso")
'	if (afChkNohinbi()) then 
		call afGetShokuzai
'	end if
	
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
<body onLoad="frmShokuzai.submit();">
	
	<table align="center" height="100%" width="100%">
	<tr><td>
	<form action="meisai.asp" method="POST" name="frmShokuzai" target="fraMeisai" onsubmit="return false">

	<!--見出し・明細部-->
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="700px" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = ORDER_TABLE_TITLE %>" height="15px">
			<td width="14%" align="center">
				<font color="white">食材ｺｰﾄﾞ</font></td>
			<td width="40%" align="center">
				<font color="white">食材名称</font></td>
			<td width="26%" align="center">
				<font color="white">規格</font></td>
			<td width="10%" align="center">
				<font color="white">発注単位</font></td>
			<td width="10%" align="center">
				<font color="white">発注入数</font></td></tr>

		<tr height="20px" bgcolor="<% = ORDER_TABLE_FIELD %>">
			<!--食材CD-->
			<td align="right"><%=aglngShokuzaiCd %></td>			
			<!--食材名称-->
			<td align="left"><%=agstrShokuzaiNm %></td>			
			<!--規格-->
			<td align="left"><%=cfSetSpace(agstrDataTbl(0,0)) %></td>			
			<!--発注単位-->
			<td align="center"><%=cfSetSpace(agstrDataTbl(2,0)) %></td>			
			<!--発注入数-->
			<td align="right"><%=cfSetSpace(agstrDataTbl(1,0)) %></td></tr>
	</table>
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="700px" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = ORDER_TABLE_TITLE %>" height="15px">
			<td width="38%" align="center">
				<font color="white">配送部門</font></td>
			<td width="12%" align="center">
				<font color="white">納品日</font></td>	
			<td width="28%" align="center">
				<font color="white">科目指定</font></td>
			<td width="10%" align="center">
				<font color="white">発注量計</font></td>
			<td width="12%" align="center">
				<font color="white">発注金額計</font></td>
		</tr>

		<tr height="20px" bgcolor="<% = ORDER_TABLE_FIELD %>">
			<!--仕入先-->
			<td align="left"><%=cfSetSpace(agstrDataTbl(3,0)) %></td>			
			<!--納品日-->
			<td align="center"><%=agstrNohinbi %></td>
			<!--科目CD-->
			<td align="left"><font color="red"><b><%=apKamokuNm %></b></font>&nbsp;</td>			
			<!--発注量-->
			<td align="right" id="idSukei">&nbsp;</td>			
			<!--金額-->
			<td align="right" id="idKinkei">&nbsp;</td>			
		</tr>

	</table>	
	<input type="hidden" name="hidShiireCd" value="<%=aglngShiireCd%>">		<!--仕入先CD-->
	<input type="hidden" name="hidShokuzaiCd" value="<%=aglngShokuzaiCd%>">	<!--食材CD-->
	<input type="hidden" name="hidNohinbi" value="<%=agstrNohinbi%>">		<!--納品日-->
	<input type="hidden" name="hidGyoshokuCd" value="<%=aglngGyoshokuCd%>">	<!--食材CD-->
	<input type="hidden" name="selKamoku" value="<%=Request("selKamoku")%>"><!--科目CD-->
	<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">	<!--表示件数-->
	<input type="hidden" name="selHaiso" value="<%=Request("selHaiso")%>">	<!--配送部門-->
	<input type="hidden" name="hidIrisu" value="<%=agstrDataTbl(1,0)%>">	<!--発注入数-->
	<input type="hidden" name="radSort" value="<%=Request("radSort")%>">	<!--表示順-->
	<input type="hidden" name="hidPageHoukou" value="0">					<!--頁方向-->
	<input type="hidden" name="hidRecNum" value="0">
	
	</form>
	
	</td>
	</tr>
	</table>
	

	</body>
	</html>
<%
end sub
%>


<%
sub afGetShokuzai()
'************************************************************************
'*  関数名　　: sub afGetShokuzai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業者企業食材データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim xSql

	if aglngGyoshokuCd<>"" then
		xSql = " SELECT 規格,本部入数,M_単位.単位名称,店舗名称"
	else
		xSql = " SELECT '',本部入数,M_単位.単位名称,店舗名称"
	end if
	xSql = xSql & " FROM (SELECT * FROM M_企業食材 WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & "       AND 企業食材CD='" & aglngShokuzaiCd & "') WK_食材"
	xSql = xSql & " INNER JOIN M_単位 ON WK_食材.本部発注単位=M_単位.単位CD"
	xSql = xSql & " INNER JOIN (SELECT 企業CD,店舗名称 FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & "             AND 店舗CD=" & apHaisoCd & ") WK_配送"
	xSql = xSql & " ON WK_食材.企業CD=WK_配送.企業CD"
	if aglngGyoshokuCd<>"" then
		xSql = xSql	& " INNER JOIN (SELECT 企業CD,規格 FROM M_業者企業食材 "
		xSql = xSql	& " WHERE 業者CD=" & aglngShiireCd & " AND 業者食材CD='" & aglngGyoshokuCd & "'" 
		xSql = xSql	& " AND 企業CD = " & aglngKigyoCd & ") WK_規格 ON WK_食材.企業CD=WK_規格.企業CD"
	end if
	
	select case cfMkArraySearchData(xSql,agintDataCnt,agstrDataTbl,True)
	case SQL_NG
	'エラー
		agstrMsg = "データベースエラー(管理者に問い合わせてください)"
		call asNullHTML
	case SQL_DATA_NONE
	'検索データ無し
		agstrMsg = "指定した食材が削除されています"
		call asNullHTML
	case SQL_SUCCESS
	'検索データあり
		call asEditHTML
	end select
	
	
End sub
%>

<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: NULLHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

'HTML作成
%>
<body onload="frmShokuzai.submit();">
	<form action="meisai.asp" method="POST" name="frmShokuzai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidMsg" value="<%=agstrMsg%>">	<!--ｴﾗｰﾒｯｾｰｼﾞ-->	    
	</form>
</body>
</html>
<%
end sub
%>
