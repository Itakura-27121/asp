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
'*  ファイル名　  : list_title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/07/04 Ver 001 版数を001とする  by 安倍
'************************************************************************
%>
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
function afDataSend(xDeliverCd, xKigyouCd)
{
	frmMeisai.hidDeliverCd.value = xDeliverCd;
	frmMeisai.hidKigyouCd.value = xKigyouCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//-->
</script>
</head>

<%

	call csSetCookie

	Dim agstrTblData()			'ﾀｲﾄﾙ検索結果データ	
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim aglngFrom				'検索範囲From
	Dim aglngTo					'検索範囲To
	Dim agintHyoujiKensu		'検索データ表示件数
	Dim agstrDeliverNm			'検索配送パターン名称
	Dim agstrKigyouNm			'検索企業名称
' add-sta 2005/07/15 by H.Abe 
	Dim agstrKigyouList()		' 対象企業検索結果リスト
	Dim aglngKigyouCount		' 対象企業検索結果件数
	Dim agintResultFlg			' 検索結果フラグ
' add-end 2005/07/15 by H.Abe 
	
	'メイン
	call asMain

Sub asMain()
Dim xIdx

	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
		
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
	
' add-sta 2005/07/15 by H.Abe
	' 企業セレクトボックス用データ取得
	Call asSelect_KigyoM
' add-end 2005/07/15 by H.Abe

	'HTML文作成cfSessionChk
%>
<body onload="document.frmSearch.selHyoujiKensuList.focus();">
	
	<center>
		<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		<table width="230px" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="23px">
			<td nowrap width="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td nowrap width="135px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
				<%	
					for xIdx=5 to 25 step 5
						if xIdx=cint(agintHyoujiKensu) then	%>
							<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%		else %>
							<option value="<%=xIdx%>"><%=xIdx%></option>
				<%		end if
					next
				%>
				</select>件
			</td>
		</tr>
		<tr height="23px">
			<td nowrap width="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">企業名</font>
			</td>
			<td nowrap width="135px" bgcolor="<% = MASTER_TABLE_FIELD %>">
<!-- upd-sta ここはセレクトボックスでした -->
				<select id="selKigyoNm" name="selKigyoNm" style="width:150px">
			<%		For xIdx = 0 To aglngKigyouCount - 1 %>
						<option value="<%= agstrKigyouList(0, xIdx) %>"><% = agstrKigyouList(1, xIdx) %></option>
			<%		Next %>
				</select>
<!--				＊<input type="text" name="txtKigyouNm" style="HEIGHT: 22px; WIDTH: 100px" maxlength="50" style="text-align:right">＊ -->
<!-- upd-end 2005/07/15 by H.Abe -->			
			</td>
		</tr>
		<tr height="23px">
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font>
			</td>
			<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 40px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 40px" maxlength="4" style="text-align:right">
			</td>
		</tr>
		<tr height="23px">
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">名称</font>
			</td>
			<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 100px">＊
			</td>
		</tr>
		</table>
	
		<p>
			<input type="button" value="検索" style="HEIGHT: 24px; WIDTH: 70px"
			onclick=" if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSearch">
			<input type="reset" value="クリア" style="HEIGHT: 24px; WIDTH: 70px" id="reset1" name="resClear">
		</form>
	</center>
	
</body>
</html>
<%
		exit sub
	end if
	
	'初期検索範囲設定
	' 配送ﾊﾟﾀｰﾝCD検索開始値
	if Request("txtFrom")="" then
		aglngFrom = 0
	else
		aglngFrom = Request("txtFrom")
	end if
	' 配送ﾊﾟﾀｰﾝCD検索開始値
	if Request("txtTo")="" then
		aglngTo = 9999
	else
		aglngTo = Request("txtTo")
	end if
	' 配送ﾊﾟﾀｰﾝ名称検索文字列
	if Request("txtKana")="" then
		agstrDeliverNm = ""
	else
		agstrDeliverNm = Request("txtKana")
	end if
' del-sta 2005/07/15 by H.Abe
''	' 企業名検索文字列
''	if Request("txtKigyouNm") = "" then
''		agstrKigyouNm = ""
''	else
''		agstrKigyouNm = Request("txtKigyouNm")
''	end if
' del-sta 2005/07/15 by H.Abe

	

	'Where条件分作成
	xWhere = " WHERE M_仕入先配送パターン.企業CD = M_企業.企業CD "
	xWhere = xWhere & " AND M_仕入先配送パターン.配送ﾊﾟﾀｰﾝCD >= " & aglngFrom & " AND M_仕入先配送パターン.配送ﾊﾟﾀｰﾝCD <= " & aglngTo
	xWhere = xWhere & " AND M_仕入先配送パターン.配送ﾊﾟﾀｰﾝ名称 like '%" & agstrDeliverNm & "%' "
	xWhere = xWhere & " AND M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD = " & Session("wk_ComCD") 
' upd-sta 2005/07/15 by H.Abe
	If Request("selKigyoNm") <> "0" And Request("selKigyoNm") <> "" Then
		xWhere = xWhere & " AND M_企業.企業CD = " & Request("selKigyoNm")
	End If
''	xWhere = xWhere & " AND M_企業.企業名称 LIKE '%" & agstrKigyouNm & "%'"
' upd-end 2005/07/15 by H.Abe

	' クエリ本体作成
	xStr = "SELECT M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD, M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称, "
	xStr = xStr & " M_仕入先配送ﾊﾟﾀｰﾝ.企業CD , M_企業.企業名称 "
	xStr = xStr & " FROM M_仕入先配送パターン, M_企業 "
	xStr = xStr & xWhere
	xStr = xStr & " ORDER BY M_仕入先配送パターン.企業CD ASC, M_仕入先配送パターン.配送パターンCD ASC "

	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agstrResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL,SQL_NG
			'データ無し処理
			call asDispHTML(agstrResultFlg)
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
'*  更新履歴　: 2005/07/04 Ver 001 版数を001とする  by 安倍
'************************************************************************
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
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmBeforedata.submit();">
				</td>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmNextdata.submit();">
				</td>
			</tr>
		</table>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<!--戻るボタン用フォーム-->
	<form action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrDeliverNm %>">
	</form>
	<!--次ボタン用フォーム-->
	<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrDeliverNm %>">
	</form>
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
'*  更新履歴　: 2005/07/04 Ver 001 版数を001とする  by 安倍
'************************************************************************
Dim xIdx
Dim xKigyoCd
	'HTML文作成
	%>
	<table width="230px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr align="center">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngTotalData %></strong></font>
			<font color="white">
			件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
			</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="230px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td width="50px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font>
		</td>
		<td width="180px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送パターン名称</font>
		</td>
	</tr>
<%
	' ループカウンタに初期値を設定
	xIdx = 0
	' 企業CD値に初期値を設定
	xKigyoCd = -1
	' 配送パターンコードリストを配列要素数分表示
	Do Until xIdx > UBound(agstrTblData,2)
		' 新しい企業CDが現れる毎に企業名をリストに表示
		if Clng(xKigyoCd) <> Clng(agstrTblData(2,xIdx)) Then
			' 新しい企業CDを保持しておく
			xKigyoCd = agstrTblData(2, xIdx)
%>
			<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
				<!-- 企業名称をリストのサブタイトルに表示 -->
				<td colspan=2><% = agstrTblData(3, xIdx) %></td>
			</tr>
<%
		else
%>
			<tr height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<!--配送ﾊﾟﾀｰﾝCD-->
				<td align="right">
					<a href="javascript:afDataSend(<% = agstrTblData(0,xIdx) %>, <% = agstrTblData(2,xIdx) %>);frmMeisai.submit();"><% = agstrTblData(0,xIdx) %></a>
				</td>
				<!--配送ﾊﾟﾀｰﾝ名称-->
				<td align="left">
					<a href="javascript:afDataSend(<% = agstrTblData(0,xIdx) %>, <% = agstrTblData(2,xIdx) %>);frmMeisai.submit();"><% = agstrTblData(1,xIdx) %></a>
				</td>
			</tr>
<%
			' ループカウンタをインクリメント
			xIdx = xIdx + 1
		end if
	Loop
%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidDeliverCd">
			<input type="hidden" name="hidKigyouCd">
		</form>
	</table>
	<%
end sub
%>

<%
Sub asDispHTML(pErr)
'************************************************************************
'*  関数名　　: asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/04 Ver 001 版数を001とする  by 安倍
'************************************************************************
Dim xMsg

	select case ccur(pErr)
	case SQL_DATA_NONE
		xMsg="検索データはありませんでした"
	case SQL_DATA_DEL
		xMsg="ユーザによりデータが削除されています<br>	検索をやり直してください"
	case else
		xMsg="データベースエラー(管理者に問い合わせてください)"
	end select	
	'HTML作成
%>
<body>

	<center>
		<strong><font color="red"><%=xMsg%></font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
		</form>
	</center>
	
</body>
</html>
<%
end sub
%>

<!-- add-sta 2005/07/15 by H.Abe -->
<%
Sub asSelect_KigyoM()
'************************************************************************
'*  関数名　　: Sub asSelect_KigyoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件 企業セレクトボックス設定項目取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/15 Rev5.7.15 版数を001とする  by 安倍
'************************************************************************
	Dim xSql

	xSql = "SELECT M_企業.企業CD "
	xSql = xSql & " ,M_企業.企業名称 "
	xSql = xSql & " FROM M_企業 "
	xSql = xSql & " INNER JOIN M_企業選択 ON "
	xSql = xSql & " M_企業.企業CD = M_企業選択.企業CD "
	xSql = xSql & " AND	M_企業選択.仕入先CD = " & Session("wk_ComCD")
	xSql = xSql & " UNION SELECT 0, '選択無し' FROM M_企業 "
	xSql = xSql & " ORDER BY M_企業.企業CD ASC "

	' クエリを実行して検索結果を取得
	agintResultFlg = cfMkArraySearchData(xSql, aglngKigyouCount, agstrKigyouList, true)
	Select Case agintResultFlg
		Case SQL_DATA_NONE, SQL_DATA_DEL
			' 対象データ未発見時処理
			Exit Sub
		Case SQL_NG
			' DBエラー発生時処理
			Exit Sub
	End Select
End Sub
%>
<!-- end-sta 2005/07/15 by H.Abe -->
