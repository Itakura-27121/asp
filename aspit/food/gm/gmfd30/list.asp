<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 001
'*  機能概要        : 検索＆リスト表示画面（左上）を表示
'*  備考            :
'*  更新履歴        : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<%
	call csSetCookie
%>
<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<%
	Const TABLE_WIDTH = "265px"
	Dim aglngKigyoCd		'企業CD
	Dim agintHyoujiKensu	'表示件数
	Dim agstrShiteiType		'指定タイプ（"bunrui"(規定値) or "menu"）
	Dim agintKensakuPhase	'検索フェイズ（"0"(検索画面表示) or "1"(検索結果表示：規定値)）
	
	Dim agGyotaiCount	'業態マスタデータレコード数(OUT)
	Dim agGyotaiTbl()	'業態マスタデータ格納テーブル(OUT)
	Dim agTenpoCount	'店舗マスタデータレコード数(OUT)
	Dim agTenpoTbl()	'店舗マスタデータ格納テーブル(OUT)
	Dim agMenuGroupGyotaiCount	'メニューグループマスタデータレコード数(OUT)
	Dim agMenuGroupGyotaiTbl()	'メニューグループマスタデータ格納テーブル(OUT)
	Dim agMenuGroupTenpoCount	'メニューグループマスタデータレコード数(OUT)
	Dim agMenuGroupTenpoTbl()	'メニューグループマスタデータ格納テーブル(OUT)
	Dim agMenuBumonGyotaiCount	'メニュー部門マスタデータレコード数(OUT)
	Dim agMenuBumonGyotaiTbl()	'メニュー部門マスタデータ格納テーブル(OUT)
	Dim agMenuBumonTenpoCount	'メニュー部門マスタデータレコード数(OUT)
	Dim agMenuBumonTenpoTbl()	'メニュー部門マスタデータ格納テーブル(OUT)
	
	'メイン
	call asMain
	
Sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'企業CD
	aglngKigyoCd = Session("WK_ComCD")
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	if IsNumeric(agintHyoujiKensu) = False or agintHyoujiKensu < 5 then
		agintHyoujiKensu = 5
	end if
	'指定タイプ
	agstrShiteiType = Request("ShiteiType")
	if agstrShiteiType <> "menu" then
		agstrShiteiType = "bunrui"
	end if
	'検索フェイズ
	agintKensakuPhase = Request("KensakuPhase")
	
	select case agintKensakuPhase
	case "0"	' "0"(検索画面表示)
		if agstrShiteiType = "bunrui" then
			' 分類検索
			call asListkensakuBunruiHtml()
		else
			' メニュー検索
			call asListkensakuMenuHtml()
		end if
	case "1"	'"1"(検索結果表示)
		if agstrShiteiType = "bunrui" then
			' 分類リスト
			call asListBunruiHtml()
		else
			' メニューリスト
			call asListMenuHtml()
		end if
	case else	'(検索結果表示：規定値)
		if agstrShiteiType = "bunrui" then
			' 分類リスト
			call asListBunruiHtml()
		else
			' メニューリスト
			call asListMenuHtml()
		end if
	end select
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　分類指定時用の処理　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asListkensakuBunruiHtml()
'************************************************************************
'*  関数名      : Sub asListkensakuBunruiHtml()
'*  版数        : 001
'*  機能概要    : 分類検索フォーム表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xIdx
%>
<SCRIPT Language="JavaScript">
<!--
//検索入力値チェック
function checkParam() {
	//全角から半角へ変更(txtCodeFrom)
	<% csToHankaku "document.frmList.txtCodeFrom" %>
	//数値チェック(txtCodeFrom)
	<% csIsNumeric "document.frmList.txtCodeFrom" %>
	//全角から半角へ変更(txtCodeTo)
	<% csToHankaku "document.frmList.txtCodeTo" %>
	//数値チェック(txtCodeTo)
	<% csIsNumeric "document.frmList.txtCodeTo" %>
	//大小比較チェック
	<% csStrcompare "document.frmList.txtCodeFrom","document.frmList.txtCodeTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmList.txtName" %>
	
	//表示件数をクッキーに設定
	csSetCookie("DefaultbunruiListKensu",frmList.selHyoujiKensuList.value);
	return true;
}
-->
</SCRIPT>
<body>
	<center>
	
	<form name="frmList" method="post" action="list.asp" target="fraList" onsubmit="return false">
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">メニュー分類検索条件</font></td>
	</tr>
	</table>
	
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP>
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP>
			<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
<%
	for xIdx=5 to 25 step 5
		if xIdx=Cint(agintHyoujiKensu) then
%>				<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%
		else
%>				<option value="<%=xIdx%>"><%=xIdx%></option>
<%
		end if
	next
%>			</select>件
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">分類ｺｰﾄﾞ</font>
		</td>
		<td NOWRAP>
			<input type="text" name="txtCodeFrom" style="HEIGHT: 22px; WIDTH: 75px" maxlength="4" style="text-ALIGN:right">
			～
			<input type="text" name="txtCodeTo" style="HEIGHT: 22px; WIDTH: 75px" maxlength="4" style="text-ALIGN:right">
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">分類名称</font>
		</td>
		<td NOWRAP>
			＊<input type="text" name="txtName" style="HEIGHT: 22px; WIDTH: 145px">＊
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">分類区分</font>
		</td>
		<td NOWRAP>
			<input type="radio" name="rdoBunruiKbn" value="0" checked>全て
			<input type="radio" name="rdoBunruiKbn" value="1">分類1
			<input type="radio" name="rdoBunruiKbn" value="2">分類2
		</td>
	</tr>
	</table>
	<br>
	<input type="hidden" name="ShiteiType" value="bunrui">
	<input type="hidden" name="KensakuPhase" value="1">
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
	 onclick="if (checkParam()){submit();}" name="btnSearch">
	<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 70px"
	 name="resClear">
	</form>
	</center>
</body>
</html>

<%
end sub


sub asListBunruiHtml()
'************************************************************************
'*  関数名      : Sub asListBunruiHtml()
'*  版数        : 001
'*  機能概要    : 分類リスト表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim apintBunruiKbn	'分類区分
Dim aplngCodeFrom	'分類コードFrom
Dim aplngCodeTo		'分類コードTo
Dim apstrName		'分類名称
Dim xSql			'SQL文
Dim xPageHoukou		'ページ遷移方向
Dim xRcdNumber		'検索開始レコード位置(IN/OUT)
Dim xRcdCount		'検索結果レコード数(OUT)
Dim xResultTbl()	'検索結果格納配列(OUT)
Dim xResultValue	'検索結果戻り値
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
Dim xIdx			'一時INDEX
Dim xBunruiKbn		'一時分類区分
	
	' 分類区分
	select case Request("rdoBunruiKbn")
	case "0"	'全て
		apintBunruiKbn = 0
	case "1"	'分類1
		apintBunruiKbn = 1
	case "2"	'分類2
		apintBunruiKbn = 2
	case else	'全て：規定値
		apintBunruiKbn = 0
	end select
	' 分類コード
	if Request("txtCodeFrom")="" then
		aplngCodeFrom = 0
	else
		aplngCodeFrom = Request("txtCodeFrom")
	end if
	if Request("txtCodeTo")="" then
		aplngCodeTo = 9999
	else
		aplngCodeTo = Request("txtCodeTo")
	end if
	' 分類名称
	if Request("txtName")="" then
		apstrName = ""
	else
		apstrName = Request("txtName")
	end if
	
	'SQL文
	xSql = "SELECT [ﾒﾆｭｰ分類区分],[ﾒﾆｭｰ分類CD],[ﾒﾆｭｰ分類名称] FROM [M_ﾒﾆｭｰ分類]"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	if apintBunruiKbn <> 0 then
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = " & apintBunruiKbn
	end if
	xSql = xSql & " AND [ﾒﾆｭｰ分類CD] >= " & aplngCodeFrom & " AND [ﾒﾆｭｰ分類CD] <= " & aplngCodeTo
	if apstrName <> "" then
		xSql = xSql & " AND [ﾒﾆｭｰ分類名称] like '%" & apstrName & "%'"
	end if
	xSql = xSql & " ORDER BY [ﾒﾆｭｰ分類区分],[ﾒﾆｭｰ分類CD]"
	
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	'検索開始レコード位置設定
	xRcdNumber = Request("hidRcdNumber")
	
	'検索データの取得
	xResultValue = cfMkSearchTbl(xSql,xPageHoukou,CInt(agintHyoujiKensu),xRcdNumber,xRcdCount,xResultTbl,True)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(210)
		exit sub
	case SQL_DATA_NONE
	'データ無し処理
		'Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(211)
		exit sub
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(212)
		exit sub
	end select
	
	' 現在ページ
	xPage = xRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (xRcdCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
%>
<SCRIPT Language="JavaScript">
<!--
//明細表示
function showMeisai(bunruiKbn, bunruiCd) {
	if (!checkShiborikomi()) {
		return;
	}
	frmMeisai.BunruiKbn.value=bunruiKbn;
	frmMeisai.BunruiCode.value=bunruiCd;
	var hyoujiKensu = afGetListSelectedValue(window.top.fraShiborikomi.frmShiborikomi.selHyoujiKensuList);
	frmMeisai.HyoujiKensu.value=hyoujiKensu;
	// 表示ﾒﾆｭｰ
	frmMeisai.DispMenu.value=afGetRadioSelectedValue(window.top.fraShiborikomi.frmShiborikomi.rdoDispMenu, 0);
	// 分類設定区分
	frmMeisai.MenuKbn.value=afGetRadioSelectedValue(window.top.fraShiborikomi.frmShiborikomi.rdoMenuKbn, 0);
	// 業態店舗名称
	frmMeisai.TengyoCd.value=afGetListSelectedValue(window.top.fraShiborikomi.frmShiborikomi.selTenpoGyotai);
	// ﾒﾆｭｰｸﾞﾙｰﾌﾟ
	var menuGroupCd = afGetListSelectedValue(window.top.fraShiborikomi.frmShiborikomi.selMenuGroup);
	if (menuGroupCd=='NOSELECT') {menuGroupCd = 0}
	frmMeisai.MenuGroupCd.value=menuGroupCd
	// ﾒﾆｭｰ部門
	var menuBumonCd = afGetListSelectedValue(window.top.fraShiborikomi.frmShiborikomi.selMenuBumon);
	if (menuBumonCd=='NOSELECT') {menuBumonCd = 0}
	frmMeisai.MenuBumonCd.value=menuBumonCd;
	// 日付
	var hiduke = window.top.fraShiborikomi.frmShiborikomi.txtYear.value + "/"
				+ window.top.fraShiborikomi.frmShiborikomi.selMonth.value + "/"
				+ window.top.fraShiborikomi.frmShiborikomi.selDay.value;
	frmMeisai.Hiduke.value=hiduke
	// ﾒﾆｭｰｺｰﾄﾞ
	var menuCdFrom = window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom.value;
//	if (menuCdFrom=='') {menuCdFrom = 0}
	frmMeisai.MenuCdFrom.value=menuCdFrom;
	var menuCdTo = window.top.fraShiborikomi.frmShiborikomi.txtCodeTo.value;
//	if (menuCdTo=='') {menuCdTo = 99999999}
	frmMeisai.MenuCdTo.value=menuCdTo;
	// ﾒﾆｭｰ名称
	frmMeisai.MenuNm.value=window.top.fraShiborikomi.frmShiborikomi.txtName.value;
	// 選択
	frmMeisai.HyoujiSelect.value=afGetRadioSelectedValue(window.top.fraShiborikomi.frmShiborikomi.rdoSelect, 0);
	// クッキー設定
	csSetCookie("DefaultbunruiShiborikomiKensu",hyoujiKensu);
	frmMeisai.submit();
}
//window.top.fraShiborikomi.frmShiborikomiのチェック
function checkShiborikomi() {
	if (window.top.fraShiborikomi.frmShiborikomi.txtYear.value==''
		|| window.top.fraShiborikomi.frmShiborikomi.selMonth.value==0
		|| window.top.fraShiborikomi.frmShiborikomi.selDay.value==0) {
		window.top.fraShiborikomi.frmShiborikomi.txtYear.value='';
		window.top.fraShiborikomi.frmShiborikomi.selMonth.options[0].selected=true;
		window.top.fraShiborikomi.frmShiborikomi.selDay.options[0].selected=true;
	} else {
		//txtYearを全角から半角へ変換
		<% csToHankaku "window.top.fraShiborikomi.frmShiborikomi.txtYear" %>
		//txtYear数値チェック
		<% csIsCode "window.top.fraShiborikomi.frmShiborikomi.txtYear" %>
		//日付妥当性チェック
		<%csChkDate "window.top.fraShiborikomi.frmShiborikomi.txtYear","window.top.fraShiborikomi.frmShiborikomi.selMonth","window.top.fraShiborikomi.frmShiborikomi.selDay"%>
	}

	//全角から半角へ変更(txtCodeFrom)
	<% csToHankaku "window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom" %>
	if (window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom.value != ""){
		<% csChkMenuCd "window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom","ﾒﾆｭｰｺｰﾄﾞ検索(From)" %>
	}
	//全角から半角へ変更(txtCodeTo)
	<% csToHankaku "window.top.fraShiborikomi.frmShiborikomi.txtCodeTo" %>	
	if (window.top.fraShiborikomi.frmShiborikomi.txtCodeTo.value != ""){
		<% csChkMenuCd "window.top.fraShiborikomi.frmShiborikomi.txtCodeTo","ﾒﾆｭｰｺｰﾄﾞ検索(To)" %>
	}
	//大小比較チェック
	<% csStrcompare "window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom","window.top.fraShiborikomi.frmShiborikomi.txtCodeTo" %>
	return true;
}
//リストボックスの選択値取得
function afGetListSelectedValue(select) {
	return select.options[select.selectedIndex].value;
}
//ラジオボタンの選択値取得
function afGetRadioSelectedValue(radioButton, intDefault) {
	var apIdx;
	for (apIdx = 0; apIdx < radioButton.length; apIdx++) {
		if (radioButton[apIdx].checked) {
			return radioButton[apIdx].value;
		}
	}
	return intDefault;
}
//前のデータ
function movePrev() {
	frmPageMove.hidKensakuHoukou.value=2;
	frmPageMove.submit();
}
//次のデータ
function moveNext() {
	frmPageMove.hidKensakuHoukou.value=1;
	frmPageMove.submit();
}
//指定ページへ
function movePage(targetPage) {
	frmPageMove.hidKensakuHoukou.value=1;
	frmPageMove.hidRcdNumber.value=<% =agintHyoujiKensu %> * (targetPage - 2);
	frmPageMove.submit();
}
-->
</SCRIPT>
<body>
	<center>
<%
	if xResultValue <> BUTTON_NONE then
%>	<!-- ページ遷移 -->
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP height="27px" align="center" valign="top">
			<input type="button" value="前のデータ" name="button1"
			 onclick="movePrev();" <% = afIIf(xResultValue=BUTTON_NEXT,"disabled","") %>>
		</td>
		<td NOWRAP height="27px" align="center" valign="top">
			<input type="button" value="次のデータ" name="button1"
			 onclick="moveNext();" <% = afIIf(xResultValue=BUTTON_BACK,"disabled","") %>>
		</td>
	</tr>
	</table>
<%
	end if
%>	<!-- 件数 -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center">
			<font color="white">
				メニュー分類：<strong><% = xRcdCount %></strong>件（
				<select size="1" name="selPage" onchange="movePage(this.value);">
					<%
	for xIdx = 1 to xPageMax
		if xIdx = xPage then
			%><option value="<% = xIdx %>" selected><% = xIdx %></option><%
		else
			%><option value="<% = xIdx %>"><% = xIdx %></option><%
		end if
	next
%>
				</select>
				 / <% = xPageMax %>ページ）
			</font>
		</td>
	</tr>
	</table>
	<!-- リスト -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font>
		</td>
		<td NOWRAP ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">メニュー分類</font>
		</td>
	</tr>
<%
	xBunruiKbn = 0
	for xIdx = 0 to UBound(xResultTbl,2)
		if CInt(xResultTbl(0,xIdx)) <> xBunruiKbn then
			xBunruiKbn = CInt(xResultTbl(0,xIdx))
%>	<tr>
		<td NOWRAP colspan="2" ALIGN="left" BGCOLOR="<% = MASTER_TABLE_SUBFIELD %>">
			メニュー分類<% = xBunruiKbn %>
		</td>
	</tr>
<%
		end if
%>	<tr>
		<td>
			<a href="javascript:showMeisai(<% =xResultTbl(0,xIdx) %>,<% =xResultTbl(1,xIdx) %>);"><% =xResultTbl(1,xIdx) %></a>
		</td>
		<td>
			<a href="javascript:showMeisai(<% =xResultTbl(0,xIdx) %>,<% =xResultTbl(1,xIdx) %>);"><% =xResultTbl(2,xIdx) %></a>
		</td>
	</tr>
<%
	next
%>
	
	</table>
<%'	<br>
'	<input type="button" value="再検索" style="HEIGHT: 25px; WIDTH: 70px" onclick="frmList.submit();" name="btnSearch">
'	<!--再検索用フォーム-->
'	<form action="./list.asp" method="POST" name="frmList" target="fraList" onsubmit="return false">
'		<input type="hidden" name="selHyoujiKensuList" value="% = agintHyoujiKensu %">
'		<input type="hidden" name="ShiteiType" value="bunrui">
'		<input type="hidden" name="KensakuPhase" value="0">
'	</form>
%>	<!--ページ遷移ボタン用フォーム-->
	<form name="frmPageMove" method="post" action="list.asp" target="fraList" onsubmit="return false">
		<input type="hidden" name="selHyoujiKensuList" value="<% =agintHyoujiKensu %>">
		<input type="hidden" name="rdoBunruiKbn" value="<% =apintBunruiKbn %>">
		<input type="hidden" name="txtCodeFrom" value="<% =aplngCodeFrom %>">
		<input type="hidden" name="txtCodeTo" value="<% =aplngCodeTo %>">
		<input type="hidden" name="txtName" value="<% =apstrName %>">
		<input type="hidden" name="ShiteiType" value="bunrui">
		<input type="hidden" name="KensakuPhase" value="1">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% =xRcdNumber %>">
	</form>
	<!--明細画面遷移用フォーム-->
	<form action="./meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="ShiteiType" value="bunrui">
		<input type="hidden" name="BunruiKbn">
		<input type="hidden" name="BunruiCode">
		<input type="hidden" name="HyoujiKensu">
		<input type="hidden" name="DispMenu">
		<input type="hidden" name="MenuKbn">
		<input type="hidden" name="TengyoCd">
		<input type="hidden" name="MenuGroupCd">
		<input type="hidden" name="MenuBumonCd">
		<input type="hidden" name="Hiduke">
		<input type="hidden" name="MenuCdFrom">
		<input type="hidden" name="MenuCdTo">
		<input type="hidden" name="MenuNm">
		<input type="hidden" name="HyoujiSelect">
	</form>
	</center>
</body>
</html>

<%
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　メニュー指定時用の処理　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asListkensakuMenuHtml()
'************************************************************************
'*  関数名      : Sub asListkensakuMenuHtml()
'*  版数        : 001
'*  機能概要    : メニュー検索フォーム表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xIdx			'一時INDEX
	
	' DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(200)
		exit sub
	end if
	
	' 業態CD, 業態名称データを取得
	if Not(afGetGyotaiM(agGyotaiCount, agGyotaiTbl, False)) then
		call cfCloseDatabase
		exit sub
	end if
	' 店舗CD、店舗名称データを取得
	if Not(afGetTenpoM(agTenpoCount, agTenpoTbl, False)) then
		call cfCloseDatabase
		exit sub
	end if
	
	' 業態CD, [ﾒﾆｭｰｸﾞﾙｰﾌﾟCD], [ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称]データを取得
	if Not(afGetMenuGroupM4Gyotai(agMenuGroupGyotaiCount, agMenuGroupGyotaiTbl, False)) then
		call cfCloseDatabase
		exit sub
	end if
	' 店舗CD, [ﾒﾆｭｰｸﾞﾙｰﾌﾟCD], [ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称]データを取得
	if Not(afGetMenuGroupM4Tenpo(agMenuGroupTenpoCount, agMenuGroupTenpoTbl, False)) then
		call cfCloseDatabase
		exit sub
	end if
	
	' 業態CD, [ﾒﾆｭｰｸﾞﾙｰﾌﾟCD], [ﾒﾆｭｰ部門CD], [ﾒﾆｭｰ部門名称]データを取得
	if Not(afGetMenuBumonM4Gyotai(agMenuBumonGyotaiCount, agMenuBumonGyotaiTbl, False)) then
		call cfCloseDatabase
		exit sub
	end if
	' 店舗CD, [ﾒﾆｭｰｸﾞﾙｰﾌﾟCD], [ﾒﾆｭｰ部門CD], [ﾒﾆｭｰ部門名称]データを取得
	if Not(afGetMenuBumonM4Tenpo(agMenuBumonTenpoCount, agMenuBumonTenpoTbl, False)) then
		call cfCloseDatabase
		exit sub
	end if
	
	' DB接続解除
	call cfCloseDatabase
	
	' JavaScript生成
	call asEditMenuJavaScript()
%>
<body onload="changeListValues();">
	<center>
	
	<form name="frmList" method="post" action="list.asp" target="fraList" onsubmit="return false">
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">メニュー検索条件</font></td>
	</tr>
	</table>
	
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP>
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP>
			<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
<%
	for xIdx=5 to 25 step 5
		if xIdx=cint(agintHyoujiKensu) then
%>				<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%
		else
%>				<option value="<%=xIdx%>"><%=xIdx%></option>
<%
		end if
	next
%>			</select>件
		</td>
	</tr>
<%
	if cstr(SESSION("WK_COMTYPE")) = CON_TENPO then
%>	<tr style="display:none;visibility:hidden">
		<td NOWRAP>
			<font color="white">表示ﾒﾆｭｰ</font>
		</td>
		<td NOWRAP>
			<input type="radio" name="rdoDispMenu" value="1" onclick="changeListValues()" checked>店舗ﾒﾆｭｰ
		</td>
	</tr>
<%
	else
%>	<tr>
		<td NOWRAP>
			<font color="white">表示ﾒﾆｭｰ</font>
		</td>
		<td NOWRAP>
			<input type="radio" name="rdoDispMenu" value="0" onclick="changeListValues()" checked>業態ﾒﾆｭｰ
			<input type="radio" name="rdoDispMenu" value="1" onclick="changeListValues()">店舗ﾒﾆｭｰ
		</td>
	</tr>
<%
	end if
%>	<tr>
		<td NOWRAP>
			<font color="white" id="idLabelTenpoGyotai">店舗名称</font>
		</td>
		<td NOWRAP ALIGN="center">
			<select size="1" name="selTenpoGyotai" style="WIDTH:100%" ALIGN="center" onchange="changeListValues()">
			</select>
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ</font>
		</td>
		<td NOWRAP ALIGN="center">
			<select size="1" name="selMenuGroup" style="WIDTH:100%" ALIGN="center" onchange="changeListValues()">
			</select>
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">ﾒﾆｭｰ部門</font>
		</td>
		<td NOWRAP ALIGN="center">
			<select size="1" name="selMenuBumon" style="WIDTH:100%" ALIGN="center">
			</select>
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">日付</font>
		</td>
		<td NOWRAP colspan="2">
			<input type="text" name="txtYear" style="HEIGHT: 22px; WIDTH: 35px" maxlength="4" value="">年
			<select size="1" name="selMonth" style="WIDTH: 40px">
				<option value="00" selected>&nbsp;</option>
<%
	for xIdx=1 to 12
%>				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
<%
	next
%>			</select>月
			<select size="1" name="selDay" style="WIDTH: 40px">
				<option value="00" selected>&nbsp;</option>
<%
	for xIdx=1 to 31
%>				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
<%
	next
%>			</select>日
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">ﾒﾆｭｰｺｰﾄﾞ</font>
		</td>
		<td NOWRAP>
			<input type="text" name="txtCodeFrom" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14" style="text-ALIGN:right">
			～<br>
			<input type="text" name="txtCodeTo" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14" style="text-ALIGN:right">
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">ﾒﾆｭｰ名称</font>
		</td>
		<td NOWRAP>
			＊<input type="text" name="txtName" style="HEIGHT: 22px; WIDTH: 145px">＊
		</td>
	</tr>
	</table>
	<br>
	<input type="hidden" name="ShiteiType" value="menu">
	<input type="hidden" name="KensakuPhase" value="1">
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
	 onclick="if (checkParamMenu()){submit();}" name="btnSearch">
	<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 70px"
	 onclick="reset();changeListValues();" name="resClear">
	</form>
	</center>
</body>
</html>

<%
end sub


sub asEditMenuJavaScript()
'************************************************************************
'*  関数名      : Sub asEditMenuJavaScript()
'*  版数        : 001
'*  機能概要    : メニューリスト表示HTMLのJavaScript部分作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xIdx			'一時INDEX
	' Java配列作成（業態）
	call csMoveArray(agGyotaiTbl,cgintFirst)
	' メニューグループ用Java配列作成
	cgstrSecondValueNm	= "valMenuGroupGyotai"	'リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtMenuGroupGyotai"	'リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMenuGroupGyotai"	'リスト親毎カウント JAVA格納配列名
	if agMenuGroupGyotaiCount > 0 then
		call csMoveArray(agMenuGroupGyotaiTbl,cgintSecond)
		call csMakeSecondArray(SQL_SUCCESS,agGyotaiCount,0,0,1,2)
	else
		call csMakeSecondArray(SQL_DATA_NONE,agGyotaiCount,0,0,1,2)
	end if
	' メニュー部門用Java配列作成
	cgstrThirdValueNm	= "valMenuBumonGyotai"	'リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm	= "txtMenuBumonGyotai"	'リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm	= "cntMenuBumonGyotai"	'リスト親毎カウント JAVA格納配列名
	if agMenuBumonGyotaiCount > 0 then
		call csMoveArray(agMenuBumonGyotaiTbl,cgintThird)
		call csMakeThirdArray(SQL_SUCCESS,agGyotaiCount,0,0,1,0,1,2,3)
	else
		call csMakeThirdArray(SQL_DATA_NONE,agGyotaiCount,0,0,1,0,1,2,3)
	end if
	
	' Java配列作成（店舗）
	call csMoveArray(agTenpoTbl,cgintFirst)
	' メニューグループ用Java配列作成
	cgstrSecondValueNm	= "valMenuGroupTenpo"	'リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtMenuGroupTenpo"	'リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMenuGroupTenpo"	'リスト親毎カウント JAVA格納配列名
	if agMenuGroupTenpoCount > 0 then
		call csMoveArray(agMenuGroupTenpoTbl,cgintSecond)
		call csMakeSecondArray(SQL_SUCCESS,agTenpoCount,0,0,1,2)
	else
		call csMakeSecondArray(SQL_DATA_NONE,agTenpoCount,0,0,1,2)
	end if
	' メニュー部門用Java配列作成
	cgstrThirdValueNm	= "valMenuBumonTenpo"	'リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm	= "txtMenuBumonTenpo"	'リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm	= "cntMenuBumonTenpo"	'リスト親毎カウント JAVA格納配列名
	if agMenuBumonTenpoCount > 0 then
		call csMoveArray(agMenuBumonTenpoTbl,cgintThird)
		call csMakeThirdArray(SQL_SUCCESS,agTenpoCount,0,0,1,0,1,2,3)
	else
		call csMakeThirdArray(SQL_DATA_NONE,agTenpoCount,0,0,1,0,1,2,3)
	end if
	
	call csChgSecondListValue
	call csChgThirdListValue
%>
<SCRIPT Language="JavaScript">
<!--
var apDispMenuOld=-1;
var idxGyoTenOld=-1;
var idxMenuBmnOld=-1;
//変更時の処理
function changeListValues() {
	// 分類設定区分の項目切り替え
	var apDispMenu = afGetRadioSelectedValue(frmList.rdoDispMenu, 1);
	if (apDispMenuOld != apDispMenu) {
		if (apDispMenu == 0) {
			window.top.fraShiborikomi.frmShiborikomi.rdoMenuKbn[0].disabled=false;
			if (window.top.fraShiborikomi.frmShiborikomi.rdoMenuKbn[1].checked==true){
				window.top.fraShiborikomi.frmShiborikomi.rdoMenuKbn[0].checked=true;
			}
			window.top.fraShiborikomi.frmShiborikomi.rdoMenuKbn[1].disabled=true;
		} else {
			window.top.fraShiborikomi.frmShiborikomi.rdoMenuKbn[1].disabled=false;
			if (window.top.fraShiborikomi.frmShiborikomi.rdoMenuKbn[0].checked==true){
				window.top.fraShiborikomi.frmShiborikomi.rdoMenuKbn[1].checked=true;
			}
			window.top.fraShiborikomi.frmShiborikomi.rdoMenuKbn[0].disabled=true;
		}
	}
	// 業態名称／店舗名称の項目切り替え
	if (apDispMenuOld != apDispMenu) {
		if (apDispMenu == 0) {
			idLabelTenpoGyotai.innerText='業態名称';
			frmList.selTenpoGyotai.length = <% =agGyotaiCount %>;
<%	for xIdx = 0 to UBound(agGyotaiTbl,2)
%>			frmList.selTenpoGyotai[<% =xIdx %>].value = <% =agGyotaiTbl(0,xIdx) %>;
			frmList.selTenpoGyotai[<% =xIdx %>].text = '<% =agGyotaiTbl(1,xIdx) %>';
<%	next
%>		} else {
			idLabelTenpoGyotai.innerText='店舗名称';
			frmList.selTenpoGyotai.length = <% =agTenpoCount %>;
<%	for xIdx = 0 to UBound(agTenpoTbl,2)
%>			frmList.selTenpoGyotai[<% =xIdx %>].value = <% =agTenpoTbl(0,xIdx) %>;
			frmList.selTenpoGyotai[<% =xIdx %>].text = '<% =agTenpoTbl(1,xIdx) %>';
<%	next
%>		}
		frmList.selTenpoGyotai[0].selected = true;
	}
	// メニューグループの項目切り替え
	var idxGyoTen = frmList.selTenpoGyotai.selectedIndex;
	if (apDispMenuOld != apDispMenu || idxGyoTenOld != idxGyoTen) {
		if (apDispMenu == 0) {
			csChgSecondListValue(frmList.selMenuGroup,idxGyoTen,null,false,true
				,valMenuGroupGyotai,txtMenuGroupGyotai,cntMenuGroupGyotai);
		} else {
			csChgSecondListValue(frmList.selMenuGroup,idxGyoTen,null,false,true
				,valMenuGroupTenpo,txtMenuGroupTenpo,cntMenuGroupTenpo);
		}
	}
	var idxMenuBmn = frmList.selMenuGroup.selectedIndex;
	if (apDispMenuOld != apDispMenu || idxGyoTenOld != idxGyoTen || idxMenuBmnOld != idxMenuBmn) {
		if (apDispMenu == 0) {
			csChgThirdListValue(frmList.selMenuBumon,idxGyoTen,idxMenuBmn,null,false,true,true
				,valMenuBumonGyotai,txtMenuBumonGyotai,cntMenuBumonGyotai);
		} else {
			csChgThirdListValue(frmList.selMenuBumon,idxGyoTen,idxMenuBmn,null,false,true,true
				,valMenuBumonTenpo,txtMenuBumonTenpo,cntMenuBumonTenpo);
		}
	}
	idxGyoTenOld = idxGyoTen;
	idxMenuBmnOld = idxMenuBmn;
	apDispMenuOld = apDispMenu;
}
//ラジオボタンの選択値取得
function afGetRadioSelectedValue(radioButton, intDefault) {
	var apIdx;
	for (apIdx = 0; apIdx < radioButton.length; apIdx++) {
		if (radioButton[apIdx].checked) {
			return radioButton[apIdx].value;
		}
	}
	return intDefault;
}
//検索入力値チェック
function checkParamMenu() {
	if (document.frmList.txtYear.value!=''
		|| document.frmList.selMonth.value!=0
		|| document.frmList.selDay.value!=0) {
		//txtYearを全角から半角へ変換
		<% csToHankaku "document.frmList.txtYear" %>
		//txtYear数値チェック
		<% csIsCode "document.frmList.txtYear" %>
		//日付妥当性チェック
		<%csChkDate "document.frmList.txtYear","document.frmList.selMonth","document.frmList.selDay"%>
	}
	//全角から半角へ変更(txtCodeFrom)
	<% csToHankaku "window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom" %>
	if (window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom.value != ""){
		<% csChkMenuCd "window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom","ﾒﾆｭｰｺｰﾄﾞ検索(From)" %>
	}
	//全角から半角へ変更(txtCodeTo)
	<% csToHankaku "window.top.fraShiborikomi.frmShiborikomi.txtCodeTo" %>	
	if (window.top.fraShiborikomi.frmShiborikomi.txtCodeTo.value != ""){
		<% csChkMenuCd "window.top.fraShiborikomi.frmShiborikomi.txtCodeTo","ﾒﾆｭｰｺｰﾄﾞ検索(To)" %>
	}
	//大小比較チェック
	<% csNumcompare "window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom","window.top.fraShiborikomi.frmShiborikomi.txtCodeTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmList.txtName" %>
	
	//表示件数をクッキーに設定
	csSetCookie("DefaultmenuListKensu",frmList.selHyoujiKensuList.value);
	return true;
}
-->
</SCRIPT>
<%
end sub


sub asListMenuHtml()
'************************************************************************
'*  関数名      : Sub asListMenuHtml()
'*  版数        : 001
'*  機能概要    : メニューリスト表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'*          　　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apintDispMenu		'表示メニュー
Dim aplngTenpoGyotai	'店舗/業態CD
Dim aplngMenuGroupCd	'メニューグループ
Dim aplngMenuBumonCd	'メニュー部門
Dim apstrHiduke			'日付
Dim aplngCodeFrom		'分類コードFrom
Dim aplngCodeTo			'分類コードTo
Dim apstrName			'分類名称
Dim xSql			'SQL文
Dim xPageHoukou		'ページ遷移方向
Dim xRcdNumber		'検索開始レコード位置(IN/OUT)
Dim xRcdCount		'検索結果レコード数(OUT)
Dim xResultTbl()	'検索結果格納配列(OUT)
Dim xResultValue	'検索結果戻り値
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
Dim xIdx			'一時INDEX
Dim xTenpoGyotaiCd	'一時店舗業態CD
	
	' 表示メニュー
	select case Request("rdoDispMenu")
	case "0"	'業態
		apintDispMenu = 0
	case "1"	'店舗
		apintDispMenu = 1
	case else	'業態：規定値
		apintDispMenu = 0
	end select
	' 店舗/業態CD
	if Request("selTenpoGyotai")="" then
		aplngTenpoGyotai = 0
	else
		aplngTenpoGyotai = Request("selTenpoGyotai")
	end if
	' メニューグループ
	if IsNumeric(Request("selMenuGroup")) = False then
		aplngMenuGroupCd = 0
	else
		aplngMenuGroupCd = CLng(Request("selMenuGroup"))
	end if
	' メニュー部門
	if IsNumeric(Request("selMenuBumon")) = False then
		aplngMenuBumonCd = 0
	else
		aplngMenuBumonCd = CLng(Request("selMenuBumon"))
	end if
	' 日付
	apstrHiduke = Request("txtYear") & "/" & Request("selMonth") & "/" & Request("selDay")
	' メニューコード
	aplngCodeFrom = Request("txtCodeFrom")
	aplngCodeTo = Request("txtCodeTo")
	' メニュー名称
	if Request("txtName")="" then
		apstrName = ""
	else
		apstrName = Request("txtName")
	end if
	
	'SQL文
	if apintDispMenu = 1 then
		xSql = "SELECT [M_店舗ﾒﾆｭｰ].店舗CD,店舗名称,[ﾒﾆｭｰCD],[ﾒﾆｭｰ名称] FROM [M_店舗ﾒﾆｭｰ]"
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & " ON [M_店舗ﾒﾆｭｰ].企業CD = M_店舗.企業CD"
		xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].店舗CD = M_店舗.店舗CD"
		xSql = xSql & " LEFT JOIN [M_店舗ﾒﾆｭｰ部門]"
		xSql = xSql & " ON [M_店舗ﾒﾆｭｰ].企業CD = [M_店舗ﾒﾆｭｰ部門].企業CD"
		xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].店舗CD = [M_店舗ﾒﾆｭｰ部門].店舗CD"
		xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD] = [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
		xSql = xSql & " "
		xSql = xSql & "WHERE [M_店舗ﾒﾆｭｰ].企業CD = " & aglngKigyoCd
		xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].店舗CD = " & aplngTenpoGyotai
		if aplngMenuGroupCd <> 0 then
			xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = " & aplngMenuGroupCd
		end if
		if aplngMenuBumonCd <> 0 then
			xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD] = " & aplngMenuBumonCd
		end if
		if apstrHiduke <> "/00/00" then
			xSql = xSql & " AND 予約日 <= '" & apstrHiduke & "' AND 終了日 >= '" & apstrHiduke & "'"
		end if
		if aplngCodeFrom <> "" then
			xSql = xSql & " AND [ﾒﾆｭｰCD] >= '" & aplngCodeFrom & "'"
		end if
		if aplngCodeTo <> "" then
			xSql = xSql & " AND [ﾒﾆｭｰCD] <= '" & aplngCodeTo & "'"
		end if
		if apstrName <> "" then
			xSql = xSql & " AND ([ﾒﾆｭｰ名称] like '%" & apstrName & "%' OR [新ﾒﾆｭｰ名称] like '%" & apstrName & "%')"
		end if
		xSql = xSql & " ORDER BY [M_店舗ﾒﾆｭｰ].店舗CD,[ﾒﾆｭｰCD]"
	else
		xSql = "SELECT [M_ﾒﾆｭｰ].業態CD,業態名称,[ﾒﾆｭｰCD],[ﾒﾆｭｰ名称] FROM [M_ﾒﾆｭｰ]"
		xSql = xSql & " LEFT JOIN M_業態"
		xSql = xSql & " ON [M_ﾒﾆｭｰ].企業CD = M_業態.企業CD"
		xSql = xSql & " AND [M_ﾒﾆｭｰ].業態CD = M_業態.業態CD"
 		xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰ部門]"
		xSql = xSql & " ON [M_ﾒﾆｭｰ].企業CD = [M_ﾒﾆｭｰ部門].企業CD"
		xSql = xSql & " AND [M_ﾒﾆｭｰ].業態CD = [M_ﾒﾆｭｰ部門].業態CD"
		xSql = xSql & " AND [M_ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD] = [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
		xSql = xSql & " "
		xSql = xSql & "WHERE [M_ﾒﾆｭｰ].企業CD = " & aglngKigyoCd
		xSql = xSql & " AND [M_ﾒﾆｭｰ].業態CD = " & aplngTenpoGyotai
		if aplngMenuGroupCd <> 0 then
			xSql = xSql & " AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = " & aplngMenuGroupCd
		end if
		if aplngMenuBumonCd <> 0 then
			xSql = xSql & " AND [M_ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD] = " & aplngMenuBumonCd
		end if
		if apstrHiduke <> "/00/00" then
			xSql = xSql & " AND 予約日 <= '" & apstrHiduke & "' AND 終了日 >= '" & apstrHiduke & "'"
		end if
		if aplngCodeFrom <> "" then
			xSql = xSql & " AND [ﾒﾆｭｰCD] >= '" & aplngCodeFrom & "'"
		end if
		if  aplngCodeTo <> "" then
			xSql = xSql & " AND [ﾒﾆｭｰCD] <= '" & aplngCodeTo & "'"
		end if
		if apstrName <> "" then
			xSql = xSql & " AND ([ﾒﾆｭｰ名称] like '%" & apstrName & "%' OR [新ﾒﾆｭｰ名称] like '%" & apstrName & "%')"
		end if
		xSql = xSql & " ORDER BY [M_ﾒﾆｭｰ].業態CD,[ﾒﾆｭｰCD]"
	end if
	
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	'検索開始レコード位置設定
	xRcdNumber = Request("hidRcdNumber")
	
	'検索データの取得
	xResultValue = cfMkSearchTbl(xSql,xPageHoukou,CInt(agintHyoujiKensu),xRcdNumber,xRcdCount,xResultTbl,True)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(220)
		exit sub
	case SQL_DATA_NONE
	'データ無し処理
		'Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(221)
		exit sub
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(222)
		exit sub
	end select
	
	' 現在ページ
	xPage = xRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (xRcdCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
%>
<SCRIPT Language="JavaScript">
<!--
//検索入力値チェック
function showMeisaiMenu(tenpogyotaiCd,menuCd) {
	if (!checkShiborikomiMenu()) {
		return;
	}
	frmMeisai.TengyoCd.value=tenpogyotaiCd;
	frmMeisai.MenuCode.value=menuCd;
	var hyoujiKensu = afGetListSelectedValue(window.top.fraShiborikomi.frmShiborikomi.selHyoujiKensuList);
	frmMeisai.HyoujiKensu.value=hyoujiKensu;
	// 分類設定区分
	frmMeisai.MenuKbn.value=afGetRadioSelectedValue(window.top.fraShiborikomi.frmShiborikomi.rdoMenuKbn, 0);
	//分類区分
	frmMeisai.BunruiKbn.value=afGetRadioSelectedValue(window.top.fraShiborikomi.frmShiborikomi.rdoBunruiKbn, 0);
	// 分類ｺｰﾄﾞ 
	var bunruiCdFrom = window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom.value;
	if (bunruiCdFrom=='') {bunruiCdFrom = 0}
	frmMeisai.BunruiCdFrom.value=bunruiCdFrom;
	var bunruiCdTo = window.top.fraShiborikomi.frmShiborikomi.txtCodeTo.value;
	if (bunruiCdTo=='') {bunruiCdTo = 9999}
	frmMeisai.BunruiCdTo.value=bunruiCdTo;
	// ﾒﾆｭｰ名称
	frmMeisai.BunruiNm.value=window.top.fraShiborikomi.frmShiborikomi.txtName.value;
	// 選択
	frmMeisai.HyoujiSelect.value=afGetRadioSelectedValue(window.top.fraShiborikomi.frmShiborikomi.rdoSelect, 0);
	// クッキー設定
	csSetCookie("DefaultmenuShiborikomiKensu",hyoujiKensu);
	frmMeisai.submit();
}
//window.top.fraShiborikomi.frmShiborikomiのチェック
function checkShiborikomiMenu() {
	//全角から半角へ変更(txtCodeFrom)
	<% csToHankaku "window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom" %>
	//全角から半角へ変更(txtCodeTo)
	<% csToHankaku "window.top.fraShiborikomi.frmShiborikomi.txtCodeTo" %>
	//数値チェック(txtCodeFrom)
	<% csIsNumeric "window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom" %>
	//数値チェック(txtCodeTo)
	<% csIsNumeric "window.top.fraShiborikomi.frmShiborikomi.txtCodeTo" %>
	//大小比較チェック
	<% csNumcompare "window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom","window.top.fraShiborikomi.frmShiborikomi.txtCodeTo" %>
	return true;
}
//リストボックスの選択値取得
function afGetListSelectedValue(select) {
	return select.options[select.selectedIndex].value;
}
//ラジオボタンの選択値取得
function afGetRadioSelectedValue(radioButton, intDefault) {
	var apIdx;
	for (apIdx = 0; apIdx < radioButton.length; apIdx++) {
		if (radioButton[apIdx].checked) {
			return radioButton[apIdx].value;
		}
	}
	return intDefault;
}
//前のデータ
function movePrev() {
	frmPageMove.hidKensakuHoukou.value=2;
	frmPageMove.submit();
}
//次のデータ
function moveNext() {
	frmPageMove.hidKensakuHoukou.value=1;
	frmPageMove.submit();
}
//指定ページへ
function movePage(targetPage) {
	frmPageMove.hidKensakuHoukou.value=1;
	frmPageMove.hidRcdNumber.value=<% =agintHyoujiKensu %> * (targetPage - 2);
	frmPageMove.submit();
}
-->
</SCRIPT>
<body>
	<center>
<%
	if xResultValue <> BUTTON_NONE then
%>	<!-- ページ遷移 -->
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP height="27px" align="center" valign="top">
			<input type="button" value="前のデータ" name="button1"
			 onclick="movePrev();" <% = afIIf(xResultValue=BUTTON_NEXT,"disabled","") %>>
		</td>
		<td NOWRAP height="27px" align="center" valign="top">
			<input type="button" value="次のデータ" name="button1"
			 onclick="moveNext();" <% = afIIf(xResultValue=BUTTON_BACK,"disabled","") %>>
		</td>
	</tr>
	</table>
<%
	end if
%>	<!-- 件数 -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center">
			<font color="white">
				メニュー：<strong><% = xRcdCount %></strong>件（
				<select size="1" name="selPage" onchange="movePage(this.value);">
					<%
	for xIdx = 1 to xPageMax
		if xIdx = xPage then
			%><option value="<% = xIdx %>" selected><% = xIdx %></option><%
		else
			%><option value="<% = xIdx %>"><% = xIdx %></option><%
		end if
	next
%>
				</select>
				 / <% = xPageMax %>ページ）
			</font>
		</td>
	</tr>
	</table>
	<!-- リスト -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font>
		</td>
		<td NOWRAP ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">メニュー名称</font>
		</td>
	</tr>
<%
	xTenpoGyotaiCd = ""
	for xIdx = 0 to UBound(xResultTbl,2)
		if CInt(xResultTbl(0,xIdx)) <> xTenpoGyotaiCd then
			xTenpoGyotaiCd = CInt(xResultTbl(0,xIdx))
%>	<tr>
		<td NOWRAP colspan="2" ALIGN="left" BGCOLOR="<% = MASTER_TABLE_SUBFIELD %>">
			<% = xResultTbl(1,xIdx) %>
		</td>
	</tr>
<%
		end if
%>	<tr>
		<td>
			<a href="javascript:showMeisaiMenu(<% =xResultTbl(0,xIdx) %>,'<% =xResultTbl(2,xIdx) %>');"><% =xResultTbl(2,xIdx) %></a>
		</td>
		<td>
			<a href="javascript:showMeisaiMenu(<% =xResultTbl(0,xIdx) %>,'<% =xResultTbl(2,xIdx) %>');"><% =xResultTbl(3,xIdx) %></a>
		</td>
	</tr>
<%
	next
%>
	
	</table>
<%'	<br>
'	<input type="button" value="再検索" style="HEIGHT: 25px; WIDTH: 70px" onclick="frmList.submit();" name="btnSearch">
'	<!--再検索用フォーム-->
'	<form action="./list.asp" method="POST" name="frmList" target="fraList" onsubmit="return false">
'		<input type="hidden" name="selHyoujiKensuList" value="% = agintHyoujiKensu %">
'		<input type="hidden" name="ShiteiType" value="menu">
'		<input type="hidden" name="KensakuPhase" value="0">
'	</form>
%>	<!--ページ遷移ボタン用フォーム-->
	<form name="frmPageMove" method="post" action="list.asp" target="fraList" onsubmit="return false">
		<input type="hidden" name="selHyoujiKensuList" value="<% =agintHyoujiKensu %>">
		<input type="hidden" name="rdoDispMenu" value="<% =apintDispMenu %>">
		<input type="hidden" name="selTenpoGyotai" value="<% =aplngTenpoGyotai %>">
		<input type="hidden" name="selMenuGroup" value="<% =aplngMenuGroupCd %>">
		<input type="hidden" name="selMenuBumon" value="<% =aplngMenuBumonCd %>">
		<input type="hidden" name="txtYear" value="<% =Request("txtYear") %>">
		<input type="hidden" name="selMonth" value="<% =Request("selMonth") %>">
		<input type="hidden" name="selDay" value="<% =Request("selDay") %>">
		<input type="hidden" name="txtCodeFrom" value="<% =aplngCodeFrom %>">
		<input type="hidden" name="txtCodeTo" value="<% =aplngCodeTo %>">
		<input type="hidden" name="txtName" value="<% =apstrName %>">
		<input type="hidden" name="ShiteiType" value="menu">
		<input type="hidden" name="KensakuPhase" value="1">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% =xRcdNumber %>">
	</form>
	<!--明細画面遷移用フォーム-->
	<form action="./meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="ShiteiType" value="menu">
		<input type="hidden" name="DispMenu" value="<% =apintDispMenu %>">
		<input type="hidden" name="TengyoCd">
		<input type="hidden" name="MenuCode">
		<input type="hidden" name="HyoujiKensu">
		<input type="hidden" name="MenuKbn">
		<input type="hidden" name="BunruiKbn">
		<input type="hidden" name="BunruiCdFrom">
		<input type="hidden" name="BunruiCdTo">
		<input type="hidden" name="BunruiNm">
		<input type="hidden" name="HyoujiSelect">
	</form>
	</center>
</body>
</html>

<%
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　共通　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 100, 210, 220
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	case 101, 211, 221
		apstrMsg = "検索結果がありませんでした。"
	case 102, 212, 222
		apstrMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
	case 200
		apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
	case 230, 240
		apstrMsg = "データ更新エラー<br>(管理者に問い合わせてください)"
	case else
		if (apintMsgCd >= 1000 and apintMsgCd < 2000) then
			apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
		elseif  (apintMsgCd >= 2000 and apintMsgCd < 3000) then
			apstrMsg = "検索結果がありませんでした。"
		elseif  (apintMsgCd >= 3000 and apintMsgCd < 4000) then
			apstrMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		else
			apstrMsg = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		end if
	end select
	
%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
<%
	if apintMsgCd >= 100 then
%>	<tr>
		<td NOWRAP ALIGN="center">
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" name="btnBack">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
			<input type="hidden" name="ShiteiType" value="<% = agstrShiteiType %>">
			<input type="hidden" name="KensakuPhase" value="0">
		</form>
		</td>
	</tr>
<%
	end if
%>	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End sub
%>

