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
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: パートナー支払情報マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2009/05/14 Ver 001 版数を001とする  by katahira
'*                : Rev 22.6.15　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
</head>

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

//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

//明細部にデータを送る
function asDataSend(apintKigyoCd)
{
	//明細表示用
	frmMeisai.txtKigyoCd.value = apintKigyoCd;
}
//-->
</script>

<%
	call csSetCookie
	
	Dim agstrTblData()		'検索結果データ	
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalCnt		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt		    'カウンタ
	Dim agintHyoujiKensu	'表示件数
	
	Dim aglngFrom			'企業検索範囲From
	Dim aglngTo				'企業検索範囲To
	Dim agstrKensakuNm		'検索条件名称
	
	'メイン
	call asMain

Sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
	<body>
		<center>
		<form action="list.asp" method="post" name="frmSearch" target="fraList">
			<input type="hidden" name="rdoKbn" value="0">		
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="hidRcdNumber" value="0">
		<table width="240px" height="25px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
			<tr>
			<td nowrap width="30%" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">表示件数</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">

<%		for aglngCnt=5 to 25 step 5
			if aglngCnt=cint(agintHyoujiKensu) then%>
					<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
<%			else	%>
					<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
<%			end if
		next%>

				</select>件</td>
			</tr>
			<tr>
			<td nowrap bgcolor="<%= GD_TABLE_TITLE %>" ALIGN="center" COLSPAN="2" height="20px">
				<font color="white">絞込検索</font></td>
			</tr>
			<tr>
			<td nowrap width="30%" bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">コード</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT:20px; WIDTH:63px" maxlength="8" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT:20px; WIDTH:63px" maxlength="8" style="text-align:right"></td>
			</tr><tr>
			<td nowrap width="30%" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">名称</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 20px; WIDTH: 140px">＊</td>
			</tr>
		</TABLE>
		<p>
			<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSearch">
			<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear"></form></center>
	</body>
	</html>
	<%
		exit sub
	end if
	
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
		
	'検索範囲設定
	if Request("txtFrom")="" then
		aglngFrom = 0
	else
		aglngFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngTo = 99999999
	else
		aglngTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if


	'SQL文
	xStr = " SELECT "
	xstr = xStr & " パートナーCD "
	xstr = xStr & ",パートナー社名 "
	xstr = xStr & " FROM "
	xstr = xStr & " D_パートナー支払情報 "
	xStr = xStr & " WHERE "
	xStr = xStr & " パートナーCD >= " & aglngFrom & " AND パートナーCD <= " & aglngTo

	if agstrKensakuNm <> "" then
		xStr = xStr & " AND ((パートナー社名 LIKE '%" & agstrKensakuNm & "%') OR (社名 LIKE '%" & agstrKensakuNm & "%'))"
	end if

	xStr = xStr & " ORDER BY パートナーCD"

	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalCnt,agstrTblData,true)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(1)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDisplayMsg(2)
	case SQL_NG
	'エラー時
		call asDisplayMsg(9)
	case else
	'HTML文作成
		call asEdithtml
	end select
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 001 版数を001とする  by katahira
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body>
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
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></td></tr>
		</table>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<%= aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<%= agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<%= aglngFrom %>">
		<input type="hidden" name="txtTo" value="<%= aglngTo %>">
		<input type="hidden" name="txtKana" value="<%= agstrKensakuNm %>">
		<input type="hidden" name="rdoKbn" value="<%= Request("rdoKbn") %>">
		<input type="hidden" name="rdoJtai" value="<%= Request("rdoJtai") %>"></form>
</body>
</html>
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
'*  更新履歴　: 2009/05/14 Ver 001 版数を001とする  by katahira
'************************************************************************
Dim xFont
%>
	<table width="260px" height="20px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td nowrap bgcolor="<% = GD_TABLE_TITLE %>">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngTotalCnt %></strong></font>
			<font color="white">
			件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalCnt+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="260px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="21%" height="15px" align="center" bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="62%" height="15px" align="center" bgcolor="<% = GD_TABLE_TITLE %>"><font color="white" style="word-break: break-all;">パートナー名称</font></td>
	</tr>
	<%
	aglngCnt = 0
	Do until aglngCnt > ubound(agstrTblData,2) 
	%>
	<tr bgcolor="<% = GD_TABLE_FIELD %>">
		<!--企業CD-->
		<td align="right" width="60px"><a href="javascript:asDataSend(<%= agstrTblData(0,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(0,aglngCnt) %></a></td>
		<!--企業名称-->
		<td width="180px">&nbsp;<a href="javascript:asDataSend(<%= agstrTblData(0,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></td>
	</tr>
	<%
		aglngCnt = aglngCnt + 1
	Loop
	%>
	</table>
	<!--明細表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="txtKigyoCd">  
		<input type="hidden" name="rdoKbn" value="<%= Request("rdoKbn") %>">
	</form>
	<%
end sub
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
'*  更新履歴　: 2009/05/14 Ver 001 版数を001とする  by katahira
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	

%>
<body>
	<center>
	<strong><font color="red"><%=apstrMsg%></font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList">
		<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
</body>
</html>
<%
	
end sub
%>

