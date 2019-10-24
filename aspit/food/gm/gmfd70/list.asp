<%@ Language=VBScript %>
<% Option Explicit %>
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
	Call csGetCookie
%>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	Const TABLE_WIDTH = "265px"	'テーブル幅
	Const MENU_MODE="menu"		'処理モード(menu)
	Const TENPO_MODE="tenpo"	'処理モード(tenpo)
	Dim apShoriMode				'処理モード
	Dim aglngKigyoCd			'企業CD
	Dim apGyotaiCd				'業態CD
	Dim agintHyoujiKensu		'表示件数
	Dim agintKensakuPhase		'検索フェイズ（"0"(検索画面表示) or "1"(検索結果表示：規定値)）
	Dim apintResultFlg			'検索データフラグ
	Dim agGyotaiCount			'業態マスタデータレコード数(OUT)
	Dim agGyotaiTbl()			'業態マスタデータ格納テーブル(OUT)

'ﾘｽﾄ用
	Dim aplsGyotaiCd			'業態CD
	Dim aslsTenpoCd				'店舗CD
	Dim aslsTenpoNm				'店舗名称
	Dim aslsMenuCd				'ﾒﾆｭｰCD
	Dim aslsMenuNm				'ﾒﾆｭｰ名称

'検索条件用
	Dim apselGyotaiCd			'業態CD
	Dim apDate					'日付
	Dim apYear					'年
	Dim apmonth					'月
	dim apDay					'日
	Dim apMenuCdFrom			'ﾒﾆｭｰCD(From)
	Dim apMenuCdTo				'ﾒﾆｭｰCD(To)
	Dim apMenuNm				'ﾒﾆｭｰ名称
	Dim apMenuNewNm				'ﾒﾆｭｰ新名称
	Dim apTenpoCdFrom			'店舗CD(From)
	Dim apTenpoCdTo				'店舗CD(To)
	Dim asTenpoNm				'店舗名称

	'メイン
	call asMain

Sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データ取得
	call asGetDate
	
	'メイン処理
	select case apShoriMode
		' メニュー指定
		case MENU_MODE
			select case agintKensakuPhase
				case "0"
					'検索条件
					call asMenuKensakuHTML()
				case "1"
					'検索結果
					call asMenuKekkaHTML()
				case else
					'検索結果：規定値
					call asMenuKekkaHTML()
			end select
			
		' 店舗指定
		case TENPO_MODE
			select case agintKensakuPhase
				case "0"
					'検索条件
					call asTenpoKensakuHTML()
				case "1"
					'検索結果
					call asTenpoKekkaHTML()
				case else
					'検索結果：規定値
					call asTenpoKekkaHTML()
			end select
	end select
end sub

'データ取得
function asGetDate

	'企業CD
	aglngKigyoCd = Session("WK_ComCD")

	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	if IsNumeric(agintHyoujiKensu) = False or agintHyoujiKensu < 5 then
		agintHyoujiKensu = 5
	end if
	
	'処理モード
	apShoriMode = Request("ShoriMode")
	if apShoriMode <> TENPO_MODE then
		apShoriMode = MENU_MODE
	end if

	'検索フェイズ
	agintKensakuPhase = Request("KensakuPhase")

	'業態CDを配列に格納
	call asGetArrayGyotai

	select case apShoriMode
		
		case MENU_MODE
			'業態CD
			apselGyotaiCd = Request("selGyotaiNm")
			'日付
			if Request("txtYear") = "" then
				apDate = "9999/99/99"
			else
				apDate = Request("txtYear") & "/" & Request("selMonth") & "/" & Request("selDay")
			end if
			
			'ﾒﾆｭｰCD(From)
			apMenuCdFrom = Request("txtCodeFrom")
			'ﾒﾆｭｰCD(To)
			apMenuCdTo = Request("txtCodeTo")
			'ﾒﾆｭｰ名称
			apMenuNm = Request("txtName")
			'ﾒﾆｭｰ新名称
			apMenuNewNm = Request("txtNewName")
			
		case TENPO_MODE
			'業態CD
			apselGyotaiCd = Request("selGyotaiNm")
			'店舗CD(From)
			apTenpoCdFrom = Request("txtCodeFrom")
			'店舗CD(To)
			apTenpoCdTo	 = Request("txtCodeTo")
			'店舗名称
			asTenpoNm = Request("txtName")
	end select		
end function

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　店舗指定時用の処理　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asTenpoKensakuHTML()
'************************************************************************
'*  関数名      : Sub asTenpoKensakuHTML()
'*  版数        : 001
'*  機能概要    : 店舗検索フォーム表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by t.tanaka
'************************************************************************
Dim xIdx
%>
<script Language="JavaScript">
<!--
//検索入力値チェック(店舗指定)
function checkParamMenu() {
	//全角から半角へ変更(txtCodeFrom)
	<% csToHankaku "document.frmList.txtCodeFrom" %>
	//数値チェック(txtCodeFrom)
	<% csIsNumeric "document.frmList.txtCodeFrom" %>
	//全角から半角へ変更(txtCodeTo)
	<% csToHankaku "document.frmList.txtCodeTo" %>
	//数値チェック(txtCodeTo)
	<% csIsNumeric "document.frmList.txtCodeTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmList.txtCodeFrom","document.frmList.txtCodeTo" %>
	//名称検索SQLチェック
	<% 'csChkSQL "document.frmList.txtName" %>
	
	//表示件数をクッキーに設定
	csSetCookie("DefaulttenpoListKensu",frmList.selHyoujiKensuList.value);
	return true;
}
-->
</script>

<body>
	<center>
	<!--店舗指定-->
	<form name="frmList" method="post" action="list.asp" target="fraList" onsubmit="return false">
	<table ALIGN="center" WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">表示メニュー選択</font></td></tr></table>
	<table ALIGN="center" WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP>
			<font color="white">表示件数</font></td>
		<td NOWRAP>
			<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
				<%for xIdx=5 to 25 step 5
					if xIdx=Cint(agintHyoujiKensu) then%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<%end if
				next%>
			</select>件</td></tr>
	<tr>
		<td width="18%" NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業態名称</font>
		</td>
		<td width="67%" NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<select Multiple size="4" name="selGyotaiNm" style="WIDTH:100%" ALIGN="center">
<%
	call csMakeList(agGyotaiTbl, 0, 1, "NOSELECT", true, agGyotaiCount)
%>
		</select></td></tr>
	<tr>
		<td NOWRAP>
			<font color="white">コード</font></td>
		
		<td NOWRAP>
			<input type="text" name="txtCodeFrom" style="HEIGHT: 22px; WIDTH: 75px" maxlength="4" style="text-ALIGN:right">
			～
			<input type="text" name="txtCodeTo" style="HEIGHT: 22px; WIDTH: 75px" maxlength="4" style="text-ALIGN:right"></td></tr>
	<tr>
		<td NOWRAP>
			<font color="white">名称</font></td>
		<td NOWRAP>
			＊<input type="text" name="txtName" style="HEIGHT: 22px; WIDTH: 145px">＊</td></tr></table>
	<br>
		<input type="hidden" name="ShoriMode" value=<%=apShoriMode%>>
		<input type="hidden" name="KensakuPhase" value="1">
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick="if (checkParamMenu()){submit();}" name="btnSearch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" name="resClear">
	</form></center></body></html>
<%
end sub

sub asTenpoKekkaHTML()
'************************************************************************
'*  関数名      : Sub asTenpoKekkaHTML()
'*  版数        : 001
'*  機能概要    : 店舗リスト表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by t.tanaka
'************************************************************************
Dim xGyotaiCd		'業態CD
Dim xPageHoukou		'ページ遷移方向
Dim xRcdNumber		'検索開始レコード位置(IN/OUT)
Dim xRcdCount		'検索結果レコード数(OUT)
Dim xResultTbl()	'検索結果格納配列(OUT)
Dim xResultValue	'検索結果戻り値
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
Dim xIdx			'一時INDEX
Dim xTenpoKbn		'一時店舗区分
	
	xStr = ""
	xStr = xStr & " SELECT M_店舗.業態CD, M_業態.業態名称, M_店舗.店舗CD, M_店舗.店舗名称"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " INNER JOIN M_業態"
	xStr = xStr & " ON M_店舗.業態CD = M_業態.業態CD"
 	xStr = xStr & " AND M_店舗.企業CD = M_業態.企業CD"
	xStr = xStr & " WHERE M_店舗.企業CD=" & aglngKigyoCd
	
	'業態CD
	xGyotaiCd = split(apselGyotaiCd,",")
	if xGyotaiCd(0) <> "NOSELECT" then
 		xStr = xStr & " AND M_店舗.業態CD IN(" & apselGyotaiCd & ")"
	end if
	
	'ｺｰﾄﾞFROM
	if apTenpoCdFrom <> "" then
 		xStr = xStr & " AND M_店舗.店舗CD >= " & apTenpoCdFrom
	end if
	
	'ｺｰﾄﾞTo
	if apTenpoCdTo <> "" then
 		xStr = xStr & " AND M_店舗.店舗CD <= " & apTenpoCdTo
	end if
	
	'名称
	if asTenpoNm <> "" then
 		xStr = xStr & " AND M_店舗.店舗名称 LIKE '%" & asTenpoNm & "%'"
	end if
	
	xStr = xStr & " ORDER BY M_店舗.業態CD, M_店舗.店舗CD"
	
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	'検索開始レコード位置設定
	xRcdNumber = Request("hidRcdNumber")
	
	'検索データの取得
	xResultValue = cfMkSearchTbl(xStr,xPageHoukou,CInt(agintHyoujiKensu),xRcdNumber,xRcdCount,xResultTbl,True)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xStr & "-->"
		call asDisplayMsg(210)
		exit sub
	case SQL_DATA_NONE
	'データ無し処理
		'Response.Write "<!--" & xStr & "-->"
		call asDisplayMsg(211)
		exit sub
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'Response.Write "<!--" & xStr & "-->"
		call asDisplayMsg(212)
		exit sub
	end select
	
	' 現在ページ
	xPage = xRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (xRcdCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
%>
<script Language="JavaScript">
<!--
//明細表示(店舗指定)
function showMeisai(xTenpoCd, xTenpoNm){
	if (!checkShiborikomi()) {
		return;
	}
	frmMeisai.hidlsTenpoCd.value=xTenpoCd;
	frmMeisai.hidTenpoNm.value=xTenpoNm;
	//表示件数
	//var hyoujiKensu = afGetListSelectedValue(window.top.fraShiborikomi.frmShiborikomi.hidHyoujiKensu);
	var hyoujiKensu = window.top.fraShiborikomi.frmShiborikomi.hidHyoujiKensu.value;
	frmMeisai.hidHyoujiKensu.value=hyoujiKensu;

	//日付
	var hidDate = window.top.fraShiborikomi.frmShiborikomi.txtYear.value + "/"
				+ window.top.fraShiborikomi.frmShiborikomi.selMonth.value + "/"
				+ window.top.fraShiborikomi.frmShiborikomi.selDay.value;
	frmMeisai.hidDate.value=hidDate
	
	//ﾒﾆｭｰｺｰﾄﾞFrom
	frmMeisai.hidMenuCdFrom.value=window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom.value;
	
	//ﾒﾆｭｰｺｰﾄﾞTo
	frmMeisai.hidMenuCdTo.value=window.top.fraShiborikomi.frmShiborikomi.txtCodeTo.value;
	
	//ﾒﾆｭｰ名称
	frmMeisai.hidsbMenuNm.value=window.top.fraShiborikomi.frmShiborikomi.txtName.value;
	
	//新ﾒﾆｭｰ名称
	frmMeisai.hidNewMenuNm.value=window.top.fraShiborikomi.frmShiborikomi.txtNewName.value;

	// クッキー設定
	csSetCookie("DefaulttenpoShiborikomiKensu",hyoujiKensu);
	frmMeisai.submit();
}

//window.top.fraShiborikomi.frmShiborikomiのチェック
function checkShiborikomi() {

	if (window.top.fraShiborikomi.frmShiborikomi.txtYear.value==''
		|| window.top.fraShiborikomi.frmShiborikomi.selMonth.value=='00'
		|| window.top.fraShiborikomi.frmShiborikomi.selDay.value=='00') {
		
		window.top.fraShiborikomi.frmShiborikomi.txtYear.value='';
		window.top.fraShiborikomi.frmShiborikomi.selMonth.options[0].selected=true;
		window.top.fraShiborikomi.frmShiborikomi.selDay.options[0].selected=true;
	} else {
		//txtYearを全角から半角へ変換
		<% csToHankaku "window.top.fraShiborikomi.frmShiborikomi.txtYear" %>
		//txtYear数値チェック
		<% csIsCode "window.top.fraShiborikomi.frmShiborikomi.txtYear" %>
		//日付妥当性チェック
		<% csChkDate "window.top.fraShiborikomi.frmShiborikomi.txtYear","window.top.fraShiborikomi.frmShiborikomi.selMonth","window.top.fraShiborikomi.frmShiborikomi.selDay"%>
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
</script>
<body>
	<center>
<%
	if xResultValue <> BUTTON_NONE then
%>	<!-- ページ遷移 -->
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP height="27px" align="center" valign="top">
			<input type="button" value="前のデータ" name="button1" onclick="movePrev();" <% = afIIf(xResultValue=BUTTON_NEXT,"disabled","") %>>
		</td>
		<td NOWRAP height="27px" align="center" valign="top">
			<input type="button" value="次のデータ" name="button1" onclick="moveNext();" <% = afIIf(xResultValue=BUTTON_BACK,"disabled","") %>>
		</td>
	</tr>
	</table>
<%end if%>	<!-- 件数 -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center">
			<font color="white">
				件数：<strong><% = xRcdCount %></strong>件（
				<select size="1" name="selPage" onchange="movePage(this.value);">
					<%
	for xIdx = 1 to xPageMax
		if xIdx = xPage then
			%><option value="<% = xIdx %>" selected><% = xIdx %></option><%
		else
			%><option value="<% = xIdx %>"><% = xIdx %></option><%
		end if
	next
%></select> / <% = xPageMax %>ページ）
	</font></td></tr></table>
	<!-- リスト -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup ALIGN="right" WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup ALIGN="left" BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font></td>
		<td NOWRAP ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<font color="white">メニュー名称</font></td></tr>
<%
'店舗指定
	xTenpoKbn = 0
	for xIdx = 0 to UBound(xResultTbl,2)
		if CInt(xResultTbl(0,xIdx)) <> xTenpoKbn then
			xTenpoKbn = CInt(xResultTbl(0,xIdx))
%>	<tr>
		<td NOWRAP colspan="2" ALIGN="left" BGCOLOR="<% = MASTER_TABLE_SUBFIELD %>">
			<% = xResultTbl(1,xIdx) %></td></tr>
		<%end if%>
	<tr>
		<td>
			<a href="javascript:showMeisai(<% =xResultTbl(2,xIdx) %>,'<% = xResultTbl(3,xIdx) %>');"><% =xResultTbl(2,xIdx) %></a></td>
		<td>
			<a href="javascript:showMeisai(<% =xResultTbl(2,xIdx) %>,'<% = xResultTbl(3,xIdx) %>');"><% =xResultTbl(3,xIdx) %></a></td></tr>
	<%next%>
	</table>

	<!--店舗指定-->
	<!--ページ遷移ボタン用フォーム-->
	<form name="frmPageMove" method="post" action="list.asp" target="fraList" onsubmit="return false">

		<input type="hidden" name="hidlsTenpoCd" value="<% =aslsTenpoCd %>">
		<input type="hidden" name="hidTenpoNm" value="<% =aslsTenpoNm %>">
		<input type="hidden" name="txtCodeFrom" value="<% =apTenpoCdFrom %>">
		<input type="hidden" name="txtCodeTo" value="<% =apTenpoCdTo %>">
		<input type="hidden" name="txtName" value="<% =asTenpoNm %>">
		<input type="hidden" name="selGyotaiNm" value="<% =apselGyotaiCd %>">
		<input type="hidden" name="hidDate">
		<input type="hidden" name="hidMenuCdFrom">
		<input type="hidden" name="hidMenuCdTo">
		<input type="hidden" name="hidsbMenuNm">
		<input type="hidden" name="hidNewMenuNm">
		
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% =xRcdNumber %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% =agintHyoujiKensu %>">
		<input type="hidden" name="ShoriMode" value=<%=TENPO_MODE%>>
	</form>
	<!--明細画面遷移用フォーム-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidlsTenpoCd" value="<% =aslsTenpoCd %>">
		<input type="hidden" name="hidTenpoNm" value="<% =aslsTenpoNm %>">
		<input type="hidden" name="selGyotaiNm" value="<% =apselGyotaiCd %>">
		<input type="hidden" name="txtCodeFrom" value="<% =apTenpoCdFrom %>">
		<input type="hidden" name="txtCodeTo" value="<% =apTenpoCdTo %>">
		<input type="hidden" name="txtName" value="<% =asTenpoNm %>">

		<input type="hidden" name="hidDate">
		<input type="hidden" name="hidMenuCdFrom">
		<input type="hidden" name="hidMenuCdTo">
		<input type="hidden" name="hidsbMenuNm">
		<input type="hidden" name="hidNewMenuNm">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="<% =xRcdNumber %>">
		<input type="hidden" name="hidHyoujiKensu" value="<% =agintHyoujiKensu %>">
		<input type="hidden" name="ShoriMode" value=<%=TENPO_MODE%>>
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

sub asMenuKensakuHTML()
'************************************************************************
'*  関数名      : Sub asMenuKensakuHTML()
'*  版数        : 001
'*  機能概要    : メニュー検索フォーム表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by t.tanaka
'************************************************************************
Dim xIdx			'一時INDEX
		
	' JavaScript生成
	call asEditMenuJavaScript()
%>

<body>
	<center>
	<!--ﾒﾆｭｰ指定-->
	<form name="frmList" method="post" action="list.asp" target="fraList" onsubmit="return false">
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">表示店舗選択</font></td></tr></table>
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="75px" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP>
			<font color="white">表示件数</font></td>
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
%>			</select>件</td></tr>
	<tr>
<%
	'SQL文
	xStr = " SELECT 業態CD,業態名称 FROM M_業態" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " ORDER BY 業態CD"

	'検索データの取得
	apintResultFlg = cfMkArraySearchData(xStr,agGyotaiCount,agGyotaiTbl,true)
	select case apintResultFlg
		case SQL_NG
		'DBエラー時処理
			call asDisplayMsg(9)
			exit sub
	end select
%>
		<!--ﾒﾆｭｰ指定-->
		<td width="18%" NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業態名称</font></td>
		<td width="67%" NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<select Multiple size="4" name="selGyotaiNm" style="WIDTH:100%" ALIGN="center">
<%
	call csMakeList(agGyotaiTbl, 0, 1, "NOSELECT", true, agGyotaiCount)
%>
		</select></td></tr>
		<tr>
		<td NOWRAP>
			<font color="white">日付</font></td>
		<td NOWRAP colspan="2">
			<input type="text" name="txtYear" style="HEIGHT: 22px; WIDTH: 35px" maxlength="4" value>年
			<select size="1" name="selMonth" style="WIDTH: 40px">
				<option value="00" selected>&nbsp;</option>

		<%	for xIdx=1 to 12%>
				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>

		<%next%>
			</select>月
			<select size="1" name="selDay" style="WIDTH: 40px">
				<option value="00" selected>&nbsp;</option>

		<%for xIdx=1 to 31%>
				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
		<%next%>
			</select>日</td></tr>
	<tr>
		<td NOWRAP>
			<font color="white">コード</font></td>
		<td NOWRAP>
			<input type="text" name="txtCodeFrom" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14" style="text-ALIGN:right">
			～<br>
			<input type="text" name="txtCodeTo" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14" style="text-ALIGN:right"></td></tr>
	<tr>
		<td NOWRAP>
			<font color="white">名称</font></td>
		<td NOWRAP>
			＊<input type="text" name="txtName" style="HEIGHT: 22px; WIDTH: 145px">＊</td></tr>
	<TR>
			<td NOWRAP>
			<font color="white">新名称</font></td>
		<td NOWRAP>
			＊<input type="text" name="txtNewName" style="HEIGHT: 22px; WIDTH: 145px">＊</td></tr></table>
	<br>
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick="if (checkParam()){submit();}" name="btnSearch">
	<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" name="resClear">
	</form></center></body></html>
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
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by t.tanaka
'************************************************************************
Dim xIdx			'一時INDEX
%>
<!--xﾒﾆｭｰ指定-->
<script Language="JavaScript">
<!--
//検索入力値チェック
function checkParam() {
//	---ﾒﾆｭｰ指定---

	//業態名称・美選択ﾁｪｯｸ
	if (document.frmList.selGyotaiNm.value == "")
	{alert("業態名称を選択してください");
	document.frmList.selGyotaiNm.focus();
	return false;}

	if (document.frmList.txtYear.value!=''
		|| document.frmList.selMonth.value!=0
		|| document.frmList.selDay.value!=0) {
		//txtYearを全角から半角へ変換
		<% csToHankaku "document.frmList.txtYear" %>
		//txtYear数値チェック
		<% csIsCode "document.frmList.txtYear" %>
		//日付妥当性チェック
		<% csChkDate "document.frmList.txtYear","document.frmList.selMonth","document.frmList.selDay"%>
	}
	
	//全角から半角へ変更(txtCodeFrom)
	<% csToHankaku "document.frmList.txtCodeFrom" %>
	if (document.frmList.txtCodeFrom.value != ""){
		<% csChkMenuCd "document.frmList.txtCodeFrom","ﾒﾆｭｰｺｰﾄﾞ検索(From)" %>
	}
	//全角から半角へ変更(txtCodeTo)
	<% csToHankaku "document.frmList.txtCodeTo" %>	
	if (document.frmList.txtCodeTo.value != ""){
		<% csChkMenuCd "document.frmList.txtCodeTo","ﾒﾆｭｰｺｰﾄﾞ検索(To)" %>
	}
	//大小比較チェック
	<% csStrcompare "document.frmList.txtCodeFrom","document.frmList.txtCodeTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmList.txtName" %>
	
	//表示件数をクッキーに設定
	csSetCookie("DefaultmenuListKensu",frmList.selHyoujiKensuList.value);
	return true;
}
-->
</script>
<%
end sub

sub asMenuKekkaHTML()
'************************************************************************
'*  関数名      : Sub asMenuKekkaHTML()
'*  版数        : 001
'*  機能概要    : メニューリスト表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by t.tanaka
'*          　　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apintDispMenu		'表示メニュー
Dim aplngTenpoGyotai	'店舗/業態CD
Dim apstrHiduke			'日付
Dim xPageHoukou			'ページ遷移方向
Dim xRcdNumber			'検索開始レコード位置(IN/OUT)
Dim xRcdCount			'検索結果レコード数(OUT)
Dim xResultTbl()		'検索結果格納配列(OUT)
Dim xResultValue		'検索結果戻り値
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xIdx				'一時INDEX
Dim xTenpoGyotaiCd		'一時店舗業態CD
Dim xGyotaiCd			'業態CD

	'SQL文
	xStr = ""
	xStr = xStr & " SELECT M_ﾒﾆｭｰ.業態CD, M_業態.業態名称, M_ﾒﾆｭｰ.ﾒﾆｭｰCD, M_ﾒﾆｭｰ.ﾒﾆｭｰ名称"
	xStr = xStr & " FROM M_ﾒﾆｭｰ"
	xStr = xStr & " INNER JOIN M_業態"
	xStr = xStr & " ON M_ﾒﾆｭｰ.業態CD = M_業態.業態CD"
	xStr = xStr & " AND M_ﾒﾆｭｰ.企業CD = M_業態.企業CD"
	xStr = xStr & " WHERE M_ﾒﾆｭｰ.企業CD = " & aglngKigyoCd

	xGyotaiCd = split(apselGyotaiCd,",")
	if xGyotaiCd(0) <> "NOSELECT" then
		xStr = xStr & " AND M_ﾒﾆｭｰ.業態CD IN (" & apselGyotaiCd & ")"
	end if

	if apDate <> "9999/99/99" then
		xStr = xStr & " AND ( M_ﾒﾆｭｰ.終了日 = '" & apDate & "'"
		xStr = xStr & " OR M_ﾒﾆｭｰ.予約日 = '" & apDate & "'"
		xStr = xStr & " OR M_ﾒﾆｭｰ.新予約日 = '" & apDate & "')"
	end if	

	if apMenuCdFrom <> "" then
		xStr = xStr & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD >= '" & apMenuCdFrom & "'"
	end if
	
	if apMenuCdTo <> "" then		
		xStr = xStr & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD <= '" & apMenuCdTo & "'"
	end if

	if apMenuNm <> "" then
		xStr = xStr & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰ名称 LIKE '%" & apMenuNm & "%'" 
	end if
	
	if apMenuNewNm <> "" then
		xStr = xStr & " AND M_ﾒﾆｭｰ.新ﾒﾆｭｰ名称 LIKE '%" & apMenuNewNm & "%'" 
	end if
	
	xStr = xStr & " ORDER BY M_ﾒﾆｭｰ.業態CD, M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
	
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	'検索開始レコード位置設定
	xRcdNumber = Request("hidRcdNumber")
	
	'検索データの取得
	xResultValue = cfMkSearchTbl(xStr,xPageHoukou,CInt(agintHyoujiKensu),xRcdNumber,xRcdCount,xResultTbl,True)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xStr & "-->"
		call asDisplayMsg(220)
		exit sub
	case SQL_DATA_NONE
	'データ無し処理
		'Response.Write "<!--" & xStr & "-->"
		call asDisplayMsg(221)
		exit sub
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'Response.Write "<!--" & xStr & "-->"
		call asDisplayMsg(222)
		exit sub
	end select
	
	' 現在ページ
	xPage = xRcdNumber/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (xRcdCount + agintHyoujiKensu - 1) \ agintHyoujiKensu
%>
<script Language="JavaScript">
<!--
//検索入力値チェック(ﾒﾆｭｰ指定)
//ﾒﾆｭｰ指定
function showMeisaiMenu(xMenuCd,xMenuNm,xGyotaiCd) {
var index;

	if (!checkShiborikomiMenu()){
		return;
	}
	//ﾒﾆｭｰCD, ﾒﾆｭｰ名称,業態CD
	frmMeisai.hidlsMenuCd.value=xMenuCd
	frmMeisai.hidMenuNm.value=xMenuNm
	frmMeisai.hidlsGyotaiCd.value=xGyotaiCd

	//表示件数
//	var hyoujiKensu = afGetListSelectedValue(window.top.fraShiborikomi.frmShiborikomi.hidHyoujiKensu);
	var hyoujiKensu = window.top.fraShiborikomi.frmShiborikomi.hidHyoujiKensu.value;
	frmMeisai.hidHyoujiKensu.value=hyoujiKensu;
	
	//業態CD
	var GyotaiCD = window.top.fraShiborikomi.frmShiborikomi.selGyotaiCD.value;
	frmMeisai.hidGyotaiCD.value=GyotaiCD;

	//店舗CD
	//alert(window.top.fraShiborikomi.frmShiborikomi.selTenpoCd.value)
	var TenpoCD = window.top.fraShiborikomi.frmShiborikomi.selTenpoCd.value;
	frmMeisai.hidsbTenpoCd.value=TenpoCD;

	//店舗CD(From)
	var TenpoCDFrom = window.top.fraShiborikomi.frmShiborikomi.txtCodeFrom.value;
	if (TenpoCDFrom=='') {TenpoCDFrom = 0}
	frmMeisai.hidTenpoCDFrom.value=TenpoCDFrom;
	
	//店舗CD(To)
	var TenpoCDTo = window.top.fraShiborikomi.frmShiborikomi.txtCodeTo.value;
	if (TenpoCDTo=='') {TenpoCDTo = 9999}
	frmMeisai.hidTenpoCDTo.value=TenpoCDTo;

	//店舗名称
	var TenpoNm = window.top.fraShiborikomi.frmShiborikomi.txtTenpoNm.value;
	frmMeisai.hidTenpoNm.value=TenpoNm;

	// 選択状態
	for (index = 0; index < window.top.fraShiborikomi.frmShiborikomi.rdoSentaku.length; index++) {
		if (window.top.fraShiborikomi.frmShiborikomi.rdoSentaku[index].checked==true){
			var Sentaku=window.top.fraShiborikomi.frmShiborikomi.rdoSentaku[index].value;
			frmMeisai.hidHyoujiSelect.value=Sentaku;
		}
	}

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
//	return select.options[select.selectedIndex].value;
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
</script>
<body>
	<center>
<%
	if xResultValue <> BUTTON_NONE then
%>	<!-- ページ遷移 -->
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP height="27px" align="center" valign="top">
			<input type="button" value="前のデータ" name="button1" onclick="movePrev();" <% = afIIf(xResultValue=BUTTON_NEXT,"disabled","") %>>
		</td>
		<td NOWRAP height="27px" align="center" valign="top">
			<input type="button" value="次のデータ" name="button1" onclick="moveNext();" <% = afIIf(xResultValue=BUTTON_BACK,"disabled","") %>>
		</td>
	</tr>
	</table>
<%
	end if
%>	<!-- 件数 -->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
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
	<!--メニュー指定-->
	<!--検索結果-->
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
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
%>
	<tr>
		<td>
			<a href="javascript:showMeisaiMenu('<% =xResultTbl(2,xIdx) %>','<% =xResultTbl(3,xIdx)%>',<% =xResultTbl(0,xIdx)%>);"><% =xResultTbl(2,xIdx) %></a></td>
		<td>
			<a href="javascript:showMeisaiMenu('<% =xResultTbl(2,xIdx) %>','<% =xResultTbl(3,xIdx) %>',<% =xResultTbl(0,xIdx)%>);"><% =xResultTbl(3,xIdx) %></a></td>
	</tr>
<%
	next
%>
	</table>
	<!--ﾒﾆｭｰ指定-->
	<!--ページ遷移ボタン用フォーム-->
	<form name="frmPageMove" method="post" action="list.asp" target="fraList" onsubmit="return false">
		<input type="hidden" name="selHyoujiKensuList" value="<% =agintHyoujiKensu %>">
		<input type="hidden" name="rdoDispMenu" value="<% =apintDispMenu %>">
		<input type="hidden" name="selGyotaiNm" value="<% =apselGyotaiCd %>">
		<input type="hidden" name="txtYear" value="<% =Request("txtYear") %>">
		<input type="hidden" name="selMonth" value="<% =Request("selMonth") %>">
		<input type="hidden" name="selDay" value="<% =Request("selDay") %>">
		<input type="hidden" name="txtCodeFrom" value="<% =apMenuCdFrom %>">
		<input type="hidden" name="txtCodeTo" value="<% =apMenuCdTo %>">
		<input type="hidden" name="txtName" value="<% =apMenuNm %>">
		<input type="hidden" name="txtNewName" value="<% =apMenuNewNm %>">
		<input type="hidden" name="ShoriMode" value=<%=MENU_MODE%>>
		<input type="hidden" name="KensakuPhase" value="1">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% =xRcdNumber %>">
	</form>
	<!--明細画面遷移用フォーム-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="ShoriMode" value=<%=MENU_MODE%>>
		<input type="hidden" name="hidHyoujiKensu" value="<%=agintHyoujiKensu%>">
		<input type="hidden" name="hidGyotaiCD">
		<input type="hidden" name="hidsbTenpoCd">
		<input type="hidden" name="hidTenpoCDFrom">
		<input type="hidden" name="hidTenpoCDTo">
		<input type="hidden" name="hidTenpoNm">
		<input type="hidden" name="hidlsGyotaiCd">		
		<input type="hidden" name="hidHyoujiSelect">
	<!--バグ対応用-->
		<input type="hidden" name="hidlsMenuCd">
		<input type="hidden" name="hidMenuNm">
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
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by t.tanaka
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
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" <tr>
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
			<input type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
			<input type="hidden" name="ShoriMode" value="<% = apShoriMode %>">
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

'業態CDを配列に格納
sub asGetArrayGyotai

	xStr = " SELECT 業態CD,業態名称 FROM M_業態" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " ORDER BY 業態CD"

	'検索データの取得
	apintResultFlg = cfMkArraySearchData(xStr,agGyotaiCount,agGyotaiTbl,true)
	select case apintResultFlg
		case SQL_NG
		'DBエラー時処理
			call asDisplayMsg(9)
			exit sub
	end select

end sub
%>
