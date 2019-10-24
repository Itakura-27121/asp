<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 店舗部屋マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/08 Ver 001 版数を001とする  by 東嶋
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************
%>
<%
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

//検索範囲From＆Toのチェック
function afChkFromTo()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% csIsCode "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% csIsCode "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtKana" %>
	return true;
}

//明細表示用
function afDataSend(xTenpoCd,xBumonCd)
{
	//明細表示用
	frmMeisai.hidTenpoCd.value = xTenpoCd;
	frmMeisai.hidBumonCd.value = xBumonCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
-->
</script>
</head>

<%

	call csSetCookie

	Dim agstrTenpoData()		'店舗検索結果データ
	Dim agstrTblData()			'部屋検索結果データ	
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim aglngFrom				'検索範囲From
	Dim aglngTo					'検索範囲To
	Dim agintHyoujiKensu		'検索データ表示件数
	Dim agstrKensakuNm			'検索条件名称
	Dim aglngTenpoCd			'部屋CD
	Dim aglngCnt_i				'カウンタ
	
'本部・店舗区分処理分岐用変数定義
	Dim agintKbn			'店舗区分
	Dim aglngTenpoCnt
	
	
	'メイン
	call asMain

Sub asMain()

'1)  本部・店舗区分処理分岐用変数定義
Dim xTempData()
Dim xTemp

	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
'2)  本部・店舗区分取得
	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & Session("WK_ComCD") & " AND 店舗CD = " & Session("WK_BrcCD")
	select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
	case SQL_SUCCESS
		agintKbn = xTempData(0,0)
	case SQL_DATA_NONE
		call asDelHTML
		exit sub
	case SQL_NG
		call asErrorHTML
		exit sub
	end select
	
	'(本部の場合)初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		
		'M_店舗検索
		'SQL文
		xStr = "select 店舗CD,店舗名称 from M_店舗 where 店舗区分=0 And 企業CD = " & Session("wk_ComCD")
	
		'検索データの取得
		agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTenpoData,True)
			
		select case agstrResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			 call asNullHTML_TenpoM
		case SQL_NG
		'Dbエラー時処理
			 call asErrorHTML_TenpoM
		case else	
		'HTML文作成
			call asEditHTML_HonbuM
		end select
		
		'HTML文作成
		%>
			<tr>
				<td nowrap width=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>コード</font>
				</td>
				<td nowrap width="160px" bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				</td>
			</tr>
			<tr>
				<td nowrap width=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>名称</font>
				</td>
				<td nowrap width="160px" bgcolor=<% = MASTER_TABLE_FIELD %> >
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊
				</td>
			</tr>
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
		 onclick=" if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSearch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
		
		</form>
		</center>

		</body>
		</html>
		<%
		exit sub
	end if
	
	'初期検索範囲設定
	
	'部屋検索
	if Request("selTenpoList")="NOSELECT" then
		aglngTenpoCd = ""
	else
		aglngTenpoCd = Request("selTenpoList")
	end if
		
	'部屋検索
	if Request("txtFrom")="" then
		aglngFrom = 0
	else
		aglngFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngTo = 9999
	else
		aglngTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if
	
	'Where条件分作成
	xWhere = ""
	if aglngTenpoCd <> "" then
		xWhere = " M_部屋.店舗CD = " & aglngTenpoCd 
	end if
	if xWhere <> "" then
		xWhere = xWhere & " AND M_部屋.部屋CD >= " & aglngFrom & " and M_部屋.部屋CD <= " & aglngTo
	else
		xWhere = " M_部屋.部屋CD >= " & aglngFrom & " and M_部屋.部屋CD <= " & aglngTo
	end if  
	if agstrKensakuNm <> "" then
		xWhere = xWhere & " AND M_部屋.部屋名称 like '%" & agstrKensakuNm & "%'" 
	end if
	
'3) 店舗の場合､抽出条件
	if cint(agintKbn)<>1 then
		xWhere = xWhere & " and M_部屋.店舗CD = " & Session("wk_BrcCD") & " "
	end if
	
	xStr = "Select M_部屋.店舗CD,M_部屋.部屋CD,M_部屋.部屋名称,M_店舗.店舗名称 " & _
	       "From M_部屋 inner join M_店舗 on M_部屋.店舗CD = M_店舗.店舗CD and M_部屋.企業CD = M_店舗.企業CD " & _
	       "where " & xWhere & " AND M_部屋.企業CD = " & Session("wk_ComCD") & _
	       "order by M_部屋.店舗CD,M_部屋.部屋CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML
	case else
	'HTML文作成
		call asEditHTML
	end select
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
	<% 
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	if agstrResultFlg <> BUTTON_NONE then
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick=frmBeforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick=frmNextdata.submit();></TD></TR>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<!--戻るボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=2>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="selTenpoList" value=<% = aglngTenpoCd %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>"></form>
		<input type="hidden" name="selTenpoList" value=<% = aglngTenpoCd %>></form>
	<!--次ボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmNextdata" target="fraList">
		<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=1>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="selTenpoList" value=<% = aglngTenpoCd %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>"></form>
		<input type="hidden" name="selTenpoList" value=<% = aglngTenpoCd %>></form>
</BODY>
</HTML>	
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim aplngTenpoCd
	'HTML文作成
	%>
	<table width="240px" height=20px align="center" border="1" cellspacing="1" cellpadding="2" 
		bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr align="center">
		<td nowrap bgcolor=<% = MASTER_TABLE_TITLE %>>
		<font color=white>件数：</font>
		<font color=white><strong><% = aglngTotalData %></strong></font>
		<font color=white>
		件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="240px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr>
	<td width=50px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>コード</font></td>
	<td width=190px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>部屋名</font></td>
	</tr>
	<%
	aglngCnt_i = 0
	aplngTenpoCd=99999
	Do until aglngCnt_i > ubound(agstrTblData,2) 
		if clng(aplngTenpoCd)<>clng(agstrTblData(0,aglngCnt_i)) then
			aplngTenpoCd=clng(agstrTblData(0,aglngCnt_i))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2><%=agstrTblData(3,aglngCnt_i)%></td>
		</tr>
		<% else %>	
		<tr bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--部屋CD-->
			<td width=50px align=right><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt_i) %>,<% = agstrTblData(1,aglngCnt_i) %>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt_i) %></a></td>
			<!--部屋名-->
			<td width=190px><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt_i) %>,<% = agstrTblData(1,aglngCnt_i) %>);frmMeisai.submit();"><% = agstrTblData(2,aglngCnt_i) %></a></td>
		</tr>
		<%
		aglngCnt_i = aglngCnt_i + 1
		end if
	Loop
	%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidTenpoCd">
			<input type="hidden" name="hidBumonCd"></form>
	</table>
	<%
end sub
%>

<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	</form>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	</form>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">ユーザによりデータが削除されています<br>
	検索をやり直してください</font></strong>
	<p>
	<FORM action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<INPUT type="submit" value="検索画面に戻る" id=button1 name=subBack>
	</FORM>	
	</center>
	</body>
	</html>
	<%
end sub
%>
	
<%
Sub asEditHTML_HonbuM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_HonbuM() 
'*  版数　　　: 001
'*  機能概要　: 部屋CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/07 Ver 001 版数を001とする  by 大原
'************************************************************************
	
	Dim apintIndx

	
	'検索結果データ表示
	%>
	<center>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();">
	<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
	<td align="center"><font color="white">部屋検索</font></td>
	</tr>
	</table>

	<table width="240px" height="20px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font>
			</td>
			<td nowrap width="140px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
				<%	
				for aglngCnt_i=5 to 25 step 5
					if aglngCnt_i=cint(agintHyoujiKensu) then	%>
					<option value="<%=aglngCnt_i%>" selected><%=aglngCnt_i%></option>
					<%else%>
					<option value="<%=aglngCnt_i%>"><%=aglngCnt_i%></option>
					<%end if
				next
				%>
				</select>件</td>	</tr>
		<tr>

			<%'4) 本部の場合のみ、リスト選択可能
			if cint(agintKbn) = 1 then
			%>
				<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" ><font color="white">店舗</font></td>
				<td nowrap align="center" width="140px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
					<select size="10" id="GinkoCdList" name="selTenpoList" style="WIDTH:160px" align="center">
					<%
						call csMakeList(agstrTenpoData,0,1,"NOSELECT",True,aglngTotalData)
					%>	
					</select>
				</td>
			<%	end if
			%>
			
		</tr>

<%
end sub
%>
		
<%
Sub asNullHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asNullHTML_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
	%>
	<script language="JavaScript">
	<!--
	function afTenpoM_NONE_HTML()
	{
		parent.location.href="TenpoMdata_none.asp?xMsg=店舗マスタに該当データがありませんでした";
	}
	-->
	</script>
	<body onload="afTenpoM_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asErrorHTML_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function afTenpoM_ERROR_HTML()
	{
		parent.location.href="TenpoMdata_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
	}
	-->
	</script>
	<body onload="afTenpoM_ERROR_HTML();">
	</body>
	</html>
<%	
end sub
%>

