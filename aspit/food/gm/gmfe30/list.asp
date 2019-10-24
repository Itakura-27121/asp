<%@ Language=VBScript %><% Option Explicit %>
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
'*  機能概要　　　: 検索条件,仕入先一覧表表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/04/25 Ver 001 新規作成  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//検索内容のチェック
function ChkSearch()
{	
	//全角から半角へ変更(From)
	if (csFuncToHankaku(document.frmSearch.txtFrom)==false){return false;}
	//数値チェック(From)
	if (csFuncIsNumeric(document.frmSearch.txtFrom)==false){return false;}
	//全角から半角へ変更(To)
	if (csFuncToHankaku(document.frmSearch.txtTo)==false){return false;}
	//数値チェック(To)
	if (csFuncIsNumeric(document.frmSearch.txtTo)==false){return false;}
	//大小比較チェック
	if (csFuncNumcompare(document.frmSearch.txtFrom,document.frmSearch.txtTo)==false){return false;}
	//名称検索SQLチェック
	if (csFuncChkSQL(document.frmSearch.txtKana)==false){return false;}
	return true;
}

//企業選択時に企業CDをコマンド画面のフォーム(hidKigyoCd)に送る
function afDataSend(xCd)
{
	//仕入先絞りこみ条件チェック
	if (csFuncToHankaku(parent.fraShiborikomi.document.frmShiborikomi.txtFrom)==false){return false;}
	if (csFuncToHankaku(parent.fraShiborikomi.document.frmShiborikomi.txtTo)==false){return false;}
	if (csFuncIsNumeric(parent.fraShiborikomi.document.frmShiborikomi.txtFrom)==false){return false;}
	if (csFuncIsNumeric(parent.fraShiborikomi.document.frmShiborikomi.txtTo)==false){return false;}
	if (csFuncNumcompare(parent.fraShiborikomi.document.frmShiborikomi.txtFrom,parent.fraShiborikomi.document.frmShiborikomi.txtTo)==false){return false;}
	if (csFuncChkSQL(parent.fraShiborikomi.document.frmShiborikomi.txtKana)==false){return false;}
	if (parent.fraShiborikomi.document.frmShiborikomi.txtFrom.value==""){
		frmMeisai.hidShiireCdFrom.value = 0;
	}else{
		frmMeisai.hidShiireCdFrom.value = parent.fraShiborikomi.document.frmShiborikomi.txtFrom.value;}
	if (parent.fraShiborikomi.document.frmShiborikomi.txtTo.value==""){
		frmMeisai.hidShiireCdTo.value = 99999999;
	}else{
		frmMeisai.hidShiireCdTo.value = parent.fraShiborikomi.document.frmShiborikomi.txtTo.value;}
	frmMeisai.hidShiireKana.value = parent.fraShiborikomi.document.frmShiborikomi.txtKana.value;
	//明細表示用
	frmMeisai.hidShiireCd.value = xCd;
	//選択済み検索用
	frmMeisai.radSentaku.value = parent.fraShiborikomi.frmShiborikomi.hidSentaku.value;
	return true;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//デフォルト表示件数の取得
function asSetKensu()
{
	var jCnt = csGetCookie("DefaultKensu");
	if (jCnt==""){jCnt=15;}
	
	frmSearch.selHyoujiKensuList.value=jCnt;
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
	call csGetCookie

Dim apstrShiireData()			'検索結果データ
Dim aplngRecNum					'レコードナンバー
Dim aplngShiireCdTotalData		'検索データ総数
Dim apResult					'検索結果
Dim apintDispCnt				'表示件数
	
	'メイン
	call asMain

Sub asMain()
Dim xLoopCnt
Dim xCnt
Dim xKigyoData()

	'セッションチェック
	if not cfSessionChk then exit sub

	'表示件数
	apintDispCnt = Request("selHyoujiKensuList")
	if apintDispCnt="" then
		apintDispCnt=15
	end if
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		xStr = "SELECT 企業CD,企業略称 FROM M_企業"
		xStr = xStr & " WHERE 企業CD IN (SELECT 企業CD FROM M_企業選択)"
		xStr = xStr & " ORDER BY 企業CD"
	
		'検索データの取得
		select case cfMkArraySearchData(xStr,xCnt,xKigyoData,true)
		case SQL_DATA_NONE
		'データ無し処理
			'検索データ総数設定
			call asDispMsg(1)
			exit sub
		case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			'検索データ総数設定
			call asDispMsg(2)
			exit sub
		case SQL_NG
		'エラー
			call asDispMsg(99)
			exit sub
		case else
		'HTML文作成
		end select

		'HTML文作成
%>
<body onload="asSetKensu();">

	<center>
	<form action="list.asp" method="post" name="frmSearch" target="fraList">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
	<td ALIGN="center"><font color="white">仕入先検索</font></td>
	</tr>
	</table>
	<table WIDTH="240px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="24px">
		<td NOWRAP WIDTH="55px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
<%
				for xLoopCnt=5 to 25 step 5
					if xLoopCnt=cint(apintDispCnt) then
%>
					<option value="<%=xLoopCnt%>" selected><%=xLoopCnt%></option>
<%
					else
%>
					<option value="<%=xLoopCnt%>"><%=xLoopCnt%></option>
<%
					end if
				next
%>
			</select>件</td></tr>
	<tr height="24px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">取引企業</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selKigyo" style="WIDTH:100%">
		<%call csMakeList(xKigyoData,0,1,0,true,xCnt)%>
			</select></td></tr>
	<tr height="23px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right">
			～
			<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right">
		</td></tr>
	<tr height="23px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">略称</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 140px">＊
			</td></tr>
	</table>
	
	<p>
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (ChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="button1">
	<input type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="reset1" onclick="reset();asSetKensu();">
	</form>
	</center>
	
</body>
</html>
<%
		exit sub
	end if
		
	'検索開始レコード位置設定
	aplngRecNum = Request("hidRcdNumber")
	
	'SQL文
	xStr = "SELECT M_仕入先.仕入先CD,仕入先略称 FROM M_仕入先"
	xStr = xStr & " WHERE M_仕入先.仕入先CD IN ("
	xStr = xStr & " SELECT 仕入先CD FROM M_企業選択"
	if Request("selKigyo")<>"NOSELECT" then
		xStr = xStr & " WHERE 企業CD =" & Request("selKigyo")
	end if
	xStr = xStr & ")"
	if Request("txtFrom")<>"" then
		xStr = xStr & " AND M_仕入先.仕入先CD >= " & Request("txtFrom") 
	end if
	if Request("txtTo")<>"" then
		xStr = xStr & " AND M_仕入先.仕入先CD <= " & Request("txtTo")
	end if
	if Request("txtKana") <> "" then
		xStr = xStr & " AND 仕入先略称 like '%" & Request("txtKana") & "%'"
	end if
	xStr = xStr & " ORDER BY M_仕入先.仕入先CD"
	
	'検索データの取得
	apResult=cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(apintDispCnt),aplngRecNum,aplngShiireCdTotalData,apstrShiireData,true)
	select case apResult
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		call asDispMsg(1)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		call asDispMsg(2)
	case SQL_NG
	'エラー
		call asDispMsg(99)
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
'*  更新履歴　: 2007/04/25 Ver 001 新規作成  by 山村
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim xRow			'ｶｳﾝﾀ
%>
<body>

<% 
	'ページ判定処理
	select case apResult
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
	
	if apResult <> BUTTON_NONE then
%>
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr height="23px">
			<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></td>
			<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></td></tr>
	</table>
<%
	end if	
%>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center" height="23px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aplngShiireCdTotalData %></strong></font>
		<font color="white">
		件（<% = aplngRecNum/CInt(apintDispCnt)+1%> / <% = (aplngShiireCdTotalData+CInt(apintDispCnt)-1)\CInt(apintDispCnt) %>ページ）
		</font></td></tr>
	</table>

	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td width="60px" align="center"><font color="white">コード</font></td>
		<td width="180px" align="center"><font color="white">仕入先略称</font></td></tr>
<%
	for xRow=0 to ubound(apstrShiireData,2) 
%>
	<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
		<!--企業CD-->
		<td width="60px" align="right"><a href="javascript:if (afDataSend(<% = apstrShiireData(0,xRow) %>)){frmMeisai.submit();}"><% = apstrShiireData(0,xRow) %></a></td>
		<!--仕入先略称-->
		<td width="180px"><a href="javascript:if (afDataSend(<% = apstrShiireData(0,xRow) %>)){frmMeisai.submit();}"><% = apstrShiireData(1,xRow) %></a></td>
	</tr>
<%
	next
%>
	<!--仕入先表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidShiireCd">  
		<input type="hidden" name="hidPageHoukou" value="0">
		<input type="hidden" name="hidRecNum" value="0">
		<input type="hidden" name="hidShiireCdFrom"> 
		<input type="hidden" name="hidShiireCdTo">  
		<input type="hidden" name="hidShiireKana">  
		<input type="hidden" name="radSentaku">  
	</form>

	</table>

	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% = aplngRecNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = apintDispCnt %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="selKigyo" value="<% = Request("selKigyo") %>">
	</form>
	
</body>
</html>
<%
end sub
%>


<%
Sub asDispMsg(pCd)
'************************************************************************
'*  関数名　　: Sub asDispMsg() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のﾒｯｾｰｼﾞ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/04/25 Ver 001 新規作成  by 山村
'************************************************************************
Dim xMsg

	select case cint(pCd)
	case 1
		xMsg="検索データはありませんでした"
	case 2
		xMsg="ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case else
		xMsg="データベースエラー<br>(管理者に問い合わせてください)"
	end select
	'HTML作成
%>
<body>
	<center>
	<strong><font color="red"><%=xMsg%></font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList">
		<input type="submit" value="検索画面に戻る" id="button1" name="button1">
		<input type="hidden" name="selHyoujiKensuList" value="<% = apintDispCnt %>"></form></center>
</body>
</html>
<%

end sub
%>

