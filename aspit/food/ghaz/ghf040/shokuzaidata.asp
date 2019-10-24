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
Dim apKamokuNm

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
	aglngShiireCd	= Request("selShiire")					'仕入先コード
'	agstrShimejikan	= Request("hidShimejikan")				'締め時間
	aglngShokuzaiCd	= Request("hidShokuzaiCd")				'食材コード
	agstrShokuzaiNm	= Request("hidShokuzaiNm")				'食材名称
	agstrNohinbi	= cfFormatDate(Request("Taisho_Year"),Request("Taisho_Month"),Request("Taisho_Day"))'納品日
'	agstrKirikaeJikan=Request("hidKirikaejikan")			'発注日切替時間
	aglngGyoshokuCd	= Request("hidGyoshokuCd")				'業者食材コード
	if Request("selKamoku")<>"0" then
		apKamokuNm = Request("hidKamokuNM")
	end if
	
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
<BODY onLoad="frmShokuzai.submit();">
	
	<table align=center height="100%" width="100%">
	<tr><td>
	<form action="meisai.asp" method="POST" name="frmShokuzai" target="fraMeisai" onsubmit="return false">

	<!--見出し・明細部-->
	<TABLE ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="700px"
		   bordercolor		=<% = ORDER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = ORDER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = ORDER_TABLE_TITLE %> height="15px">
			<TD width="14%" align="center">
				<FONT color="white">食材ｺｰﾄﾞ</FONT></TD>
			<TD width="40%" align="center">
				<FONT color="white">食材名称</FONT></TD>
			<TD width="26%" align="center">
				<FONT color="white">規格</FONT></TD>
			<TD width="10%" align="center">
				<FONT color="white">発注単位</FONT></TD>
			<TD width="10%" align="center">
				<FONT color="white">発注入数</FONT></TD></TR>

		<TR height="20px" bgcolor=<% = ORDER_TABLE_FIELD %>>
			<!--食材CD-->
			<TD align="right"><%=aglngShokuzaiCd %></TD>			
			<!--食材名称-->
			<TD align="left"><%=agstrShokuzaiNm %></TD>			
			<!--規格-->
			<TD align="left"><%=cfSetSpace(agstrDataTbl(0,0)) %></TD>			
			<!--発注単位-->
			<TD align="center"><%=cfSetSpace(agstrDataTbl(2,0)) %></TD>			
			<!--発注入数-->
			<TD align="right"><%=cfSetSpace(agstrDataTbl(1,0)) %></TD></TR>
	</TABLE>
	<TABLE ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="700px"
		   bordercolor		=<% = ORDER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = ORDER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = ORDER_TABLE_TITLE %> height="15px">
			<TD width="38%" align="center">
				<FONT color="white">仕入先</FONT></TD>
			<TD width="12%" align="center">
				<FONT color=white>納品日</FONT></TD>	
			<TD width="28%" align="center">
				<FONT color="white">科目指定</FONT></TD>
			<TD width="10%" align="center">
				<FONT color="white">発注量計</FONT></TD>
			<TD width="12%" align="center">
				<FONT color="white">発注金額計</FONT></TD>
		</TR>

		<TR height="20px" bgcolor=<% = ORDER_TABLE_FIELD %>>
			<!--仕入先-->
			<TD align="left"><%=cfSetSpace(agstrDataTbl(3,0)) %></TD>			
			<!--納品日-->
			<TD align="center"><%=agstrNohinbi %></TD>
			<!--科目CD-->
			<TD align="left"><font color="red"><b><%=apKamokuNm %></b></font>&nbsp;</TD>			
			<!--発注量-->
			<TD align="right" id="idSukei">&nbsp;</TD>			
			<!--金額-->
			<TD align="right" id="idKinkei">&nbsp;</TD>			
		</TR>

	</TABLE>	
	<input type="hidden" name="hidShiireCd"	   value="<%=aglngShiireCd%>">		<!--仕入先CD-->
	<input type="hidden" name="hidShokuzaiCd"  value="<%=aglngShokuzaiCd%>">	<!--食材CD-->
	<input type="hidden" name="hidNohinbi"	   value="<%=agstrNohinbi%>">		<!--納品日-->
	<input type="hidden" name="hidGyoshokuCd"  value="<%=aglngGyoshokuCd%>">	<!--食材CD-->
	<input type="hidden" name="selKamoku"	   value="<%=Request("selKamoku")%>">	<!--科目CD-->
	<input type="hidden" name="selKensu"       value="<%=Request("selKensu")%>"><!--表示件数-->
	<input type="hidden" name="hidIrisu"       value="<%=agstrDataTbl(1,0)%>"><!--	発注入数-->
	<input type="hidden" name="radSort"        value="<%=Request("radSort")%>">	<!--表示順-->
	<input type="hidden" name="hidPageHoukou"  value="0">						<!--頁方向-->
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
function afChkNohinbi()
'************************************************************************
'*  関数名　　: function afChkNohinbi() 
'*  版数　　　: 001
'*  機能概要　: 納品日チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/09 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim apstrDate
Dim apstrTime

	afChkNohinbi = false
	
	'システム日付取得(yyyy/mm/dd hh:nn:ss)
	agstrSysDate = cfSetDatetime()
	apstrDate = left(agstrSysDate,10)
	apstrTime = mid(agstrSysDate,12,5)

	if (agstrShimejikan < agstrKirikaeJikan) then
		
		if (agstrNohinbi < apstrDate) and (agstrShimejikan <= apstrTime) then
			agstrMsg = "過去の納品日は入力できません"
			call asNullHTML
			exit function
		end if

		apstrDate = dateadd("d",-1,apstrDate)
		apstrDate = cfFormatDate(datepart("yyyy",apstrDate),datepart("m",apstrDate),datepart("d",apstrDate))
		if (agstrNohinbi < apstrDate) and (apstrTime < agstrShimejikan) then
			agstrMsg = "過去の納品日は入力できません"
			call asNullHTML
			exit function
		end if
	
	else
	
		if (agstrNohinbi < apstrDate) then
			agstrMsg = "過去の納品日は入力できません"
			call asNullHTML
			exit function
		end if
	
		if (agstrNohinbi = apstrDate) and (agstrShimejikan <= apstrTime) then
			agstrMsg = "仕入先の締時刻が過ぎたので発注入力できません"
			call asNullHTML
			exit function
		end if
	end if


	afChkNohinbi = true


end function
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

	
	'業者企業食材マスタからデータ取得 
	agstrSql ="SELECT M_業者企業食材.規格, M_業者企業食材.発注入数, M_単位.単位名称,仕入先略称 " _
			& "FROM M_業者企業食材 INNER JOIN M_単位 ON " _
			& "M_業者企業食材.発注単位 = M_単位.単位CD " _
			& "INNER JOIN M_企業仕入先 ON " _
			& "M_業者企業食材.企業CD = M_企業仕入先.企業CD " _
			& " AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD " _
			& "WHERE M_業者企業食材.業者CD = " & aglngShiireCd & " " _
			& "AND   M_業者企業食材.業者食材CD = '" & aglngGyoshokuCd & "' " _
			& "AND   M_業者企業食材.企業CD = " & aglngKigyoCd & ""

	agstrSql = agstrSql & " and (M_業者企業食材.取扱開始日 < '" & agstrNohinbi & "' and M_業者企業食材.取扱終了日 > '" & agstrNohinbi & "') "

''Response.Write "<br>" & agstrSql
''Response.End
	select case cfMkArraySearchData(agstrSql,agintDataCnt,agstrDataTbl,True)
	case SQL_NG
	'エラー
		agstrMsg = "データベースエラー(管理者に問い合わせてください)"
		call asErrorHTML()
	case SQL_DATA_NONE
	'検索データ無し
		agstrMsg = "指定した食材が削除されています"
		call asErrorHTML()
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
<BODY onload="frmShokuzai.submit();">
	<form action="meisai.asp" method="POST" name="frmShokuzai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidMsg"  value="<%=agstrMsg%>">	<!--ｴﾗｰﾒｯｾｰｼﾞ-->	   
	</form>
</BODY>
</HTML>
<%
end sub
%>

<script language="JavaScript">
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKoushin.disabled=true;
}
</script>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML()
'*  版数　　　: 001
'*  機能概要　: NULLHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

'HTML作成
%>
<BODY onload="CommandRedrawNone()">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = agstrMsg %><strong></font>
		</td>
	</tr>
	</table>
</BODY>
</HTML>
<%
end sub
%>
