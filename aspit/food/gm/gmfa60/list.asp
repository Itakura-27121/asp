<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/02/18 Ver 001 版数を001とする  by toho大森
'*                : 2007/05/11 Rev7.5.11 発注条件指定へのボタン表示/非表示機能の追加対応
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//パラメータのセット
function ParamSet(Uid,RiyouKbn)
{	
	document.frmMeisai.hidUserID.value = Uid;
	document.frmMeisai.hidGPID.value = RiyouKbn;
	return true;
}
//検索内容のチェック
function ChkSearch()
{	
	//名称検索SQLチェック
	if (csFuncChkSQL(document.frmSearch.txtKana)==false){return false;}
	return true;
}

//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
<% call csFuncIsNumeric() %>
<% call csFuncToHankaku() %>
<% call csFuncNumcompare() %>
<% call csFuncChkSQL() %>
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<%
	call csSetCookie

	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt_i		    'カウンタ
	Dim agstrKensakuID		'検索条件ID
	Dim agstrKensakuNm		'検索条件名称
	Dim agintHyoujiKensu	'表示件数
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")

	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
		<body onload="document.frmSearch.txtID.focus();">
		<center>
		<form action="list.asp" method="post" name="frmSearch" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		<table WIDTH="200px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">ユーザ検索</font></td>
		</tr>
		</table>
		<table WIDTH="200px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td NOWRAP WIDTH="55px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">表示件数</font>
				</td>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
						<%
						for aglngCnt_i=5 to 25 step 5
							if aglngCnt_i=cint(agintHyoujiKensu) then
						%>
							<option value="<%=aglngCnt_i%>" selected><%=aglngCnt_i%></option>
						<%
							else
						%>
							<option value="<%=aglngCnt_i%>"><%=aglngCnt_i%></option>
						<%
							end if
						next
						%>
					</select>件</td></tr>
			<tr>
				<td NOWRAP WIDTH="55px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">ユーザID</font>
				</td>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtID" style="HEIGHT: 22px; WIDTH: 100px">＊
				</td>
			</tr>
			<tr>
				<td NOWRAP WIDTH="55px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">店舗名称</font>
				</td>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 100px">＊
				</td>
			</tr>
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (ChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="button1">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="reset1">
		</form>
		</center>
		</body>
		</html>
		<%
		exit sub
	end if
	

	if Request("txtID")="" then
		agstrKensakuID = ""
	else
		agstrKensakuID = Request("txtID")
	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if
	
	
	'SQL文
	'ユーザマスタ抽出：自分(ログオンユーザ自身)は対象外
	xStr = "SELECT ﾕｰｻﾞID,店舗名称,利用者区分 FROM M_ユーザ WHERE "
	xStr = xStr & " 企業CD = " & Session("wk_ComCD")
	if agstrKensakuID <> "" then
		xStr = xStr & " AND ﾕｰｻﾞID LIKE '%" & agstrKensakuID & "%'"
	end if
	if agstrKensakuNm <> "" then
		xStr = xStr & " AND 店舗名称 LIKE '%" & agstrKensakuNm & "%'"
	end if
	xStr = xStr & " AND ﾕｰｻﾞID <> '" & Session("LogonID") & "'"
	xStr = xStr & " ORDER BY ﾕｰｻﾞID"
	'Response.Write Session("wk_ComCD")
	'Response.Write xStr
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		call asDelHTML
	case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, "asMain(list.asp) : " & Err.Description & " : " & xStr, "Error", "gmfa60")
		call asErrorHTML
	case else
	'HTML文作成
		'検索データ総数設定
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
'*  更新履歴　: 2004/02/18 Ver 001 版数を001とする  by toho大森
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
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtID" value="<% = agstrKensakuID %>">
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>"></form>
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
'*  更新履歴　: 2004/02/18 Ver 001 版数を001とする  by toho大森
'************************************************************************

	%>
	<table WIDTH="200px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">
		件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="200px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
	<td width="60px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ユーザID</font></td>
	<td width="140px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
	<%if Session("WK_ComType") ="2" then %>
		<font color="white">営業所名称</font></td>
	<%else %>
		<font color="white">店舗名称</font></td>
	<%end if %>
	</tr>
	<%
	aglngCnt_i = 0
	Do until aglngCnt_i > ubound(agstrTblData,2) 
		%>
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--ユーザID-->
			<td width="60px" align="left"><a href="javascript:ParamSet('<% = agstrTblData(0,aglngCnt_i) %>','<% = agstrTblData(2,aglngCnt_i) %>');frmMeisai.submit()"><% = agstrTblData(0,aglngCnt_i) %></a></td>
			<!--店舗名称-->
			<td width="140px"><a href="javascript:ParamSet('<% = agstrTblData(0,aglngCnt_i) %>','<% = agstrTblData(2,aglngCnt_i) %>');frmMeisai.submit()"><% = agstrTblData(1,aglngCnt_i) %></a>&nbsp;</td>
		</tr>
		<%
		aglngCnt_i = aglngCnt_i + 1
	Loop
	%>
	<!--仕入先表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidKigyoCd" value="<% = Session("wk_ComCD") %>">  
		<input type="hidden" name="hidPageHoukou" value="0">
		<input type="hidden" name="hidRecNum" value="0">
		<input type="hidden" name="hidUserID">
		<input type="hidden" name="hidGPID">
	</form>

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
'*  更新履歴　: 2004/02/18 Ver 001 版数を001とする  by toho大森
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">検索データはありませんでした</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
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
'*  更新履歴　: 2004/02/18 Ver 001 版数を001とする  by toho大森
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">ユーザによりデータが削除されています。<br>
		検索をやり直してください。</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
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
'*  更新履歴　: 2004/02/18 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
	</body>
	</html>
	<%
end sub
%>

