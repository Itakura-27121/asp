<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/01 Rev6.8.9 新規作成 by 安倍
'*                : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<%
	' チェック関数呼出
	Call csFuncChkDate()
	Call csFuncDatecompare()
%>
<!--//
	//ブラウザの戻るボタンを無効化
	history.forward();

function afOnKensaku() {
	if(document.imgKensaku.disabled == false) {
		document.imgKensaku.src = "../images/kensakukaishi_on.gif";
	}
}
function afOutKensaku() {
	if(document.imgKensaku.disabled == false) {
		document.imgKensaku.src = "../images/kensakukaishi.gif";
	}
}
function afOnKoushin() {
	if(document.imgKoushin.disabled == false) {
		document.imgKoushin.src = "../images/koushin_on.gif";
	}
}
function afOutKoushin() {
	if(document.imgKoushin.disabled == false) {
		document.imgKoushin.src = "../images/koushin.gif";
	}
}
function afOnMenu() {
	document.imgMenu.src = "../images/menu_on.gif";
}
function afOutMenu() {
	document.imgMenu.src = "../images/menu.gif";
}
function afOnTop() {
	document.imgTop.src = "../images/top_on.gif";
}
function afOutTop() {
	document.imgTop.src = "../images/top.gif";
}
function afDisable() {
	document.imgKensaku.disabled = true;
	document.imgKensaku.src = "../images/kensakukaishi_disable.gif";
	document.imgKoushin.disabled = true;
	document.imgKoushin.src = "../images/koushin_disable.gif";
}
function afAskEnd() {
	// プログラム終了確認
	<% csAskEnd "メニュー出数予測" %>
	return true;
}
function afCheckKenskuData() {
	// 店舗セレクトボックスの非選択状態チェック
	if(parent.fraList.document.frmList.selTenpo.selectedIndex < 0){
		alert("店舗名が何も選択されていません");
		return false;
	}
	// 期間FROMの日付妥当性チェック
	if(csFuncChkDate(parent.fraList.document.frmList.selKikanYearFrom
		, parent.fraList.document.frmList.selKikanMonthFrom
		, parent.fraList.document.frmList.selKikanDayFrom) == false){return false;}
	// 期間TOの日付妥当性チェック
	if(csFuncChkDate(parent.fraList.document.frmList.selKikanYearTo
		, parent.fraList.document.frmList.selKikanMonthTo
		, parent.fraList.document.frmList.selKikanDayTo) == false){return false;}
	// 期間FROMと期間TOの日付比較
	if(csFuncDatecompare(parent.fraList.document.frmList.selKikanYearFrom
		, parent.fraList.document.frmList.selKikanMonthFrom
		, parent.fraList.document.frmList.selKikanDayFrom
		, parent.fraList.document.frmList.selKikanYearTo
		, parent.fraList.document.frmList.selKikanMonthTo
		, parent.fraList.document.frmList.selKikanDayTo) == false){return false;}

	
	//全角から半角へ変更(txtMenuCodeFrom)
	<% csToHankaku "parent.fraList.document.frmList.txtMenuCodeFrom" %>
	if (parent.fraList.document.frmList.txtMenuCodeFrom.value != ""){
		<% csChkMenuCd "parent.fraList.document.frmList.txtMenuCodeFrom","コード検索(From)" %>
	}
	//全角から半角へ変更(txtMenuCodeTo)
	<% csToHankaku "parent.fraList.document.frmList.txtMenuCodeTo" %>	
	if (parent.fraList.document.frmList.txtMenuCodeTo.value != ""){
		<% csChkMenuCd "parent.fraList.document.frmList.txtMenuCodeTo","コード検索(To)" %>
	}

	//大小比較チェック
	<% csStrcompare "parent.fraList.document.frmList.txtMenuCodeFrom","parent.fraList.document.frmList.txtMenuCodeTo" %>

	// ﾒﾆｭｰ開始日FROM
	if(parent.fraList.document.frmList.selMenuKaishiYearFrom.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuKaishiMonthFrom.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuKaishiDayFrom.selectedIndex > 0){
		// 年月日の全てが選択されている場合のみ日付の妥当性チェックを実行
		if(csFuncChkDate(parent.fraList.document.frmList.selMenuKaishiYearFrom
						, parent.fraList.document.frmList.selMenuKaishiMonthFrom
						, parent.fraList.document.frmList.selMenuKaishiDayFrom) == false){return false;}
	}
	else if(parent.fraList.document.frmList.selMenuKaishiYearFrom.selectedIndex == 0
		&& parent.fraList.document.frmList.selMenuKaishiMonthFrom.selectedIndex == 0
		&& parent.fraList.document.frmList.selMenuKaishiDayFrom.selectedIndex == 0) {
		// 年月日全て選択されていない場合は無視して処理続行
	} else {
		// 年月日の中で選択されていない項目が有る場合
		alert("ﾒﾆｭｰ開始日を正しく選択してください");
		parent.fraList.document.frmList.selMenuKaishiYearFrom.focus();
		return false;
	}

	// ﾒﾆｭｰ開始日TO
	if(parent.fraList.document.frmList.selMenuKaishiYearTo.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuKaishiMonthTo.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuKaishiDayTo.selectedIndex > 0){
		// 年月日の全てが選択されている場合のみ日付の妥当性チェックを実行
		if(csFuncChkDate(parent.fraList.document.frmList.selMenuKaishiYearTo
						, parent.fraList.document.frmList.selMenuKaishiMonthTo
						, parent.fraList.document.frmList.selMenuKaishiDayTo) == false){return false;}
	}
	else if(parent.fraList.document.frmList.selMenuKaishiYearTo.selectedIndex == 0
		&& parent.fraList.document.frmList.selMenuKaishiMonthTo.selectedIndex == 0
		&& parent.fraList.document.frmList.selMenuKaishiDayTo.selectedIndex == 0) {
		// 年月日全て選択されていない場合は無視して処理続行
	} else {
		// 年月日の中で選択されていない項目が有る場合
		alert("ﾒﾆｭｰ開始日を正しく選択してください");
		parent.fraList.document.frmList.selMenuKaishiYearTo.focus();
		return false;
	}

	// ﾒﾆｭｰ終了日FROM
	if(parent.fraList.document.frmList.selMenuSyuryoYearFrom.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuSyuryoMonthFrom.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuSyuryoDayFrom.selectedIndex > 0){
		// 年月日の全てが選択されている場合のみ日付の妥当性チェックを実行
		if(csFuncChkDate(parent.fraList.document.frmList.selMenuSyuryoYearFrom
						, parent.fraList.document.frmList.selMenuSyuryoMonthFrom
						, parent.fraList.document.frmList.selMenuSyuryoDayFrom) == false){return false;}
	}
	else if(parent.fraList.document.frmList.selMenuSyuryoYearFrom.selectedIndex == 0
		&& parent.fraList.document.frmList.selMenuSyuryoMonthFrom.selectedIndex == 0
		&& parent.fraList.document.frmList.selMenuSyuryoDayFrom.selectedIndex == 0) {
		// 年月日全て選択されていない場合は無視して処理続行
	} else {
		// 年月日の中で選択されていない項目が有る場合
		alert("ﾒﾆｭｰ終了日を正しく選択してください");
		parent.fraList.document.frmList.selMenuSyuryoYearFrom.focus();
		return false;
	}

	// ﾒﾆｭｰ終了日TO
	if(parent.fraList.document.frmList.selMenuSyuryoYearTo.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuSyuryoMonthTo.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuSyuryoDayTo.selectedIndex > 0){
		// 年月日の全てが選択されている場合のみ日付の妥当性チェックを実行
		if(csFuncChkDate(parent.fraList.document.frmList.selMenuSyuryoYearTo
						, parent.fraList.document.frmList.selMenuSyuryoMonthTo
						, parent.fraList.document.frmList.selMenuSyuryoDayTo) == false){return false;}
	}
	else if(parent.fraList.document.frmList.selMenuSyuryoYearTo.selectedIndex == 0
		&& parent.fraList.document.frmList.selMenuSyuryoMonthTo.selectedIndex == 0
		&& parent.fraList.document.frmList.selMenuSyuryoDayTo.selectedIndex == 0) {
		// 年月日全て選択されていない場合は無視して処理続行
	} else {
		// 年月日の中で選択されていない項目が有る場合
		alert("ﾒﾆｭｰ終了日を正しく選択してください");
		parent.fraList.document.frmList.selMenuSyuryoYearTo.focus();
		return false;
	}

	if(parent.fraList.document.frmList.selMenuKaishiYearFrom.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuKaishiMonthFrom.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuKaishiDayFrom.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuKaishiYearTo.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuKaishiMonthTo.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuKaishiDayTo.selectedIndex > 0) {
		// ﾒﾆｭｰ開始日FROM-TOが選択されている場合はFROMとTOの日付を比較
		if(csFuncDatecompare(parent.fraList.document.frmList.selMenuKaishiYearFrom
							, parent.fraList.document.frmList.selMenuKaishiMonthFrom
							, parent.fraList.document.frmList.selMenuKaishiDayFrom
							, parent.fraList.document.frmList.selMenuKaishiYearTo
							, parent.fraList.document.frmList.selMenuKaishiMonthTo
							, parent.fraList.document.frmList.selMenuKaishiDayTo) == false){return false;}
	}

	if(parent.fraList.document.frmList.selMenuSyuryoYearFrom.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuSyuryoMonthFrom.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuSyuryoDayFrom.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuSyuryoYearTo.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuSyuryoMonthTo.selectedIndex > 0
	&& parent.fraList.document.frmList.selMenuSyuryoDayTo.selectedIndex > 0) {
		// ﾒﾆｭｰ終了日FROM-TOが選択されている場合はFROMとTOの日付を比較
		if(csFuncDatecompare(parent.fraList.document.frmList.selMenuSyuryoYearFrom
							, parent.fraList.document.frmList.selMenuSyuryoMonthFrom
							, parent.fraList.document.frmList.selMenuSyuryoDayFrom
							, parent.fraList.document.frmList.selMenuSyuryoYearTo
							, parent.fraList.document.frmList.selMenuSyuryoMonthTo
							, parent.fraList.document.frmList.selMenuSyuryoDayTo) == false){return false;}
	}

	return true;
}
function afKensaku() {
	if(afCheckKenskuData() == false){return false;}
	parent.fraList.afSetDefault();
	parent.fraList.document.frmList.submit();
}
function afCheckData() {
	// 更新処理実行前の入力データの妥当性チェック
	return parent.fraMeisai.afCheckData()
}
function afKoushin() {
	parent.fraMeisai.document.frmMeisai.hidCommandPhase.value = 1;
	afDisable();
	parent.fraMeisai.document.frmMeisai.submit();
}
//-->
</script>
</head>

<body>
	<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%" height="100%">
		<tr><td nowrap>
			<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
				<tr>
					<!-- 検索 -->
					<td nowrap>
						<a href="#" target="_self" onMouseOver="afOnKensaku();" onMouseOut="afOutKensaku();">
						<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" border="0" WIDTH="90" HEIGHT="18"
							onclick="afKensaku();"></a></td>
					<!-- 更新 -->
<%			Select Case Request("hidCommandPhase") %>
<%				Case "1" %>
					<!-- 更新可能の場合 -->
					<td nowrap>
						<a href="#" target="_self" onMouseOver="afOnKoushin();" onMouseOut="afOutKoushin();">
						<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" border="0" WIDTH="90" HEIGHT="18"
							onclick="if(afCheckData() == true){afKoushin();}"></a></td>
<%				Case Else %>
					<!-- 更新不可の場合 -->
					<td nowrap align="center">
						<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新" border="0" WIDTH="90" HEIGHT="18"></td>
<%			End Select %>
					<!-- メニューに戻る -->
					<td nowrap>
						<a href="#" target="_self" onMouseOver="afOnMenu();" onMouseOut="afOutMenu();">
						<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" border="0" WIDTH="90" HEIGHT="18"
							onclick="if(afAskEnd() == true){frmMenu.submit();}"></a></td>
					<!-- topに戻る -->
					<td nowrap>
						<a href="#" target="_self" onMouseOver="afOnTop();" onMouseOut="afOutTop();">
						<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" border="0" WIDTH="90" HEIGHT="18"
							onclick="if(afAskEnd() == true){frmLogin.submit();}"></a></td>
				</tr>
			</table>
		</td></tr>
	</table>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
</body>
</html>

