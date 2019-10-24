<%@ Language=VBScript %> <% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : search.asp
'*  版数            : 001
'*  機能概要        : 検索条件指定画面を表示
'*  備考            :
'*  更新履歴        : 2006/12/26 Rev6.12.27 新規作成 by 安倍
'*					: 2010/05/10 Rev10.5.10 SVF化対応 by 宮本
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp" -->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>オーダブック作成支援</title>
</head>

<script Language="JavaScript">
<!--
	history.forward();
-->
</script>

<%
	' グローバル変数定義
	Dim aglngKigyoCd
	Dim aglngTenpoCd
	Dim aglngTenpoKubun					' 店舗区分(0:店舗 1:本部 2:配送部門)
	Dim agstrSysDate
	Dim aglngSakuseiShienJyouken		' 作成支援条件 (0:入出庫実績 1:入出庫実績(理論在庫>0) 2:ﾚｼﾋﾟ登録食材 3:食材出数予測)
	Dim agstrKikanFromYear				' 期間FROM年 (yyyy)
	Dim agstrKikanToYear				' 期間TO年 (yyyy)
	Dim aglngMenuKubun					' ﾒﾆｭｰ区分 (0:業態 1:店舗)
	Dim aglngHyoujiKensu				' 表示件数 (5/10/15/20/25/50)
	Dim agstrMenuGroupTbl()				' メニュー情報: メニューグループ情報配列
	Dim aglngMenuGroupCount
	Dim aglngMenuGroupResult
	Dim agstrMenuBumonTbl()				' メニュー情報: メニュー部門情報配列
	Dim aglngMenuBumonCount	
	Dim aglngMenuBumonResult
	Dim agstrTenpoMenuBumonTbl()		' メニュー情報: 店舗メニュー部門配列
	Dim aglngTenpoMenuBumonCount
	Dim aglngTenpoMenuBumonResult
	Dim agstrMenuBunrui1Tbl()			' メニュー情報: メニュー分類1配列
	Dim aglngMenuBunrui1Count
	Dim aglngMenuBunrui1Result
	Dim agstrMenuBunrui2Tbl()			' メニュー情報: メニュー分類2配列
	Dim aglngMenuBunrui2Count
	Dim aglngMenuBunrui2Result
	Dim aglngMenuCodeFrom				' メニューコードFROM
	Dim aglngMenuCodeTo					' メニューコードTO
	Dim agstrMenuMeisyo					' メニュー名称
	Dim agstrBumonTbl()					' 実績情報: 部門情報配列
	Dim aglngBumonCount
	Dim aglngBumonResult
	Dim agstrShiiresakiTbl()			' 実績情報: 仕入先情報配列
	Dim aglngShiiresakiCount
	Dim aglngShiiresakiResult
	Dim agstrSyokuzaiDaibunruiTbl()		' 食材情報: 食材大分類情報配列
	Dim aglngSyokuzaiDaibunruiCount
	Dim aglngSyokuzaiDaibunruiResult
	Dim agstrSyokuzaiTyubunruiTbl()		' 食材情報: 食材中分類情報配列
	Dim aglngSyokuzaiTyubunruiCount
	Dim aglngSyokuzaiTyubunruiResult
	Dim aglngKensakuJyouken				' 設定対象発注分類指定: 検索条件 (0:業態 1:店舗)
	Dim agstrGyoutaiTbl()				' 設定対象発注分類指定: 業態名情報配列
	Dim aglngGyoutaiCount
	Dim aglngGyoutaiResult
	Dim agstrTenpoTbl()					' 設定対象発注分類指定: 店舗名情報配列
	Dim aglngTenpoCount
	Dim aglngTenpoResult
	Dim agstrGyotaiHattyuBunruiTbl()	' 設定対象発注分類指定: 業態発注分類情報配列
	Dim aglngGyotaiHattyuBunruiCount
	Dim aglngGyotaiHattyuBunruiResult
	Dim agstrHattyuBunruiTbl()			' 設定対象発注分類指定: 発注分類情報配列
	Dim aglngHattyuBunruiCount
	Dim aglngHattyuBunruiResult
	Dim astrReqSelKigyoTenpoCSV			'企業+店舗CSV(閉店店舗対応)

	Call csGetCookie()
	Call asMain()

Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	' セッションチェック
	If Not cfSessionChk Then Exit Sub

	aglngKigyoCd = Session("wk_ComCd")
	aglngTenpoCd = Session("wk_BrcCd")
	agstrSysDate = cfSetDateTime
	' システム年のプラスマイナス1年をそれぞれ期間FROMと期間TOに設定
	agstrKikanFromYear = Left(DateAdd("yyyy", -1, agstrSysDate), 4)
	agstrKikanToYear = Left(DateAdd("yyyy", 1, agstrSysDate), 4)

	aglngSakuseiShienJyouken = Request("rdoSakuseiShienJyouken")
	aglngMenuKubun = Request("hidMenuKubun")
	aglngKensakuJyouken = Request("rdoKensakuJyoken")
	aglngHyoujiKensu = Request("selHyoujiKensu")

	If Not cfConnectDatabase Then
		Call csOutputLogTxt(Err.Number, Err.Description, "Error", "gmfe00")
		Exit Sub
	End If

	' 店舗区分を取得
	If afGetTenpoKubun = False Then
		Call cfCloseDatabase()
		Exit Sub
	End If

	' データベースから各リストボックス用の情報を取得
	If afGetInfoForListbox = False Then
		Call cfCloseDatabase()
		Exit Sub
	End If

	' 検索条件指定画面HTML作成
	Call asEditHTML()

	Call cfCloseDatabase()
	Exit Sub
End Sub
%>

<%
Sub asEditHTML
'************************************************************************
'*  関数名      : Sub asEditHTML()
'*  版数        : 001
'*  機能概要    : HTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'*          　　: 2012/06/05 Rev 12.6.5 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	Dim xIdx
	Dim xChecked()
	Dim xValue
%>
<script language ="JavaScript">
<!--
// ﾒﾆｭｰ部門 or 店舗ﾒﾆｭｰ部門のセレクトボックスを作成
function afCreateMenuBumonListbox(apVal) {
	var agstrHTML;

	agstrHTML = "<select name='selMenuBumon' size='3' style='width:100%' multiple>";
	if(apVal == 1) {
		// 店舗ﾒﾆｭｰ部門
<%	For xIdx = 0 To aglngTenpoMenuBumonCount - 1 %>
		// valueに設定する値を作成
<%		xValue = Right("0000" & agstrTenpoMenuBumonTbl(0, xIdx), 4) & agstrTenpoMenuBumonTbl(1, xIdx) %>
<%		If CLng(agstrTenpoMenuBumonTbl(0, xIdx)) = 0 Then %>
		agstrHTML += "	<option value='<%=xValue%>' selected><%=agstrTenpoMenuBumonTbl(1, xIdx)%></option>";
<%		Else %>
		agstrHTML += "	<option value='<%=xValue%>'><%=agstrTenpoMenuBumonTbl(1, xIdx)%>(<%=agstrTenpoMenuBumonTbl(0, xIdx)%>)</option>";
<%		End If %>
<%	Next %>
	} else {
		// ﾒﾆｭｰ部門
<%	For xIdx = 0 To aglngMenuBumonCount - 1 %>
		// valueに設定する値を作成
<%		xValue = Right("0000" & agstrMenuBumonTbl(0, xIdx), 4) & agstrMenuBumonTbl(1, xIdx) %>
<%		If CLng(agstrMenuBumonTbl(0, xIdx)) = 0 Then %>
		agstrHTML += "	<option value='<%=xValue%>' selected><%=agstrMenuBumonTbl(1, xIdx)%></option>";
<%		Else %>
		agstrHTML += "	<option value='<%=xValue%>'><%=agstrMenuBumonTbl(1, xIdx)%>(<%=agstrMenuBumonTbl(0, xIdx)%>)</option>";
<%		End If %>
<%	Next %>
	}
	agstrHTML += "</select>";
	divMenuBumon.innerHTML = agstrHTML;
	return true;
}
// 画面表示状態に初期状態を設定
function afInitValues(apVal) {
	var agstrHTML;
	var apIdx;

	// 検索条件の選択状態を取得
	for(apIdx = 0 ; apIdx < 1 ; apIdx++){
		if(frmSearch.rdoKensakuJyoken[apIdx].checked == true){
			break;
		}
	}
	if(apIdx > 1){apIdx = 0;};
	// 設定対象発注分類指定の表示状態を設定
	afChangeGyotaiTenpo(apIdx);

	frmSearch.rdoSakuseiShienJyouken.value = apVal;
	if(apVal > 1) {
		// ﾚｼﾋﾟ登録食材もしくは食材出数予測が選ばれたとき
		agstrHTML = "<table width='736px' height='160px' border='1' cellspacing='1' cellpadding='1'";
		agstrHTML += "	bordercolor='<%= MASTER_TABLE_BORDERCOLOR %>'";
		agstrHTML += "	bordercolordark='<%= MASTER_TABLE_BORDERCOLORDARK %>'";
		agstrHTML += "	bordercolorlight='<%= MASTER_TABLE_BORDERCOLORLIGHT %>'>";
		// ﾒﾆｭｰ区分
		agstrHTML += "	<tr height='25px'>";
		agstrHTML += "		<td align='left' width='61px' bgcolor='<%= MASTER_TABLE_TITLE %>' nowrap><font color='white'>ﾒﾆｭｰ区分</font></td>";
		agstrHTML += "		<td colspan='4' width='630px' bgcolor='<%= MASTER_TABLE_FIELD %>'>";
<%	Redim xChecked(1) %>
<%	xChecked(aglngMenuKubun) = "checked" %>
		agstrHTML += "			<input type='radio' name='rdoMenuKubun' value='0' onclick='afChangeMenuKubun(this.value);' <%=xChecked(0)%>>業態";
		agstrHTML += "			<input type='radio' name='rdoMenuKubun' value='1' onclick='afChangeMenuKubun(this.value);' <%=xChecked(1)%>>店舗";
		agstrHTML += "			<input type='hidden' name='hidMenuKubun' value='<%=aglngMenuKubun%>'>";
		agstrHTML += "		</td>";
		agstrHTML += "	</tr>";
		// ﾒﾆｭｰ情報
		agstrHTML += "	<tr height='25px'>";
		agstrHTML += "		<td rowspan='4' align='left' width='63px' bgcolor='<%= MASTER_TABLE_TITLE %>' nowrap><font color='white'>ﾒﾆｭｰ情報</font></td>";
		// ﾒﾆｭｰｸﾞﾙｰﾌﾟ
		agstrHTML += "		<td align='left' width='72px' bgcolor='<%= MASTER_TABLE_TITLE %>' nowrap><font color='white'>ﾒﾆｭｰｸﾞﾙｰﾌﾟ</font></td>";
		agstrHTML += "		<td width='259px' bgcolor='<%= MASTER_TABLE_FIELD %>'>";
		agstrHTML += "			<select name='selMenuGroup' size='3' style='width:100%' multiple>";
<%	For xIdx = 0 To aglngMenuGroupCount - 1 %>
		// valueに設定する値を作成 
<%		xValue = Right("0000" & agstrMenuGroupTbl(0, xIdx), 4) & Right("0000" & agstrMenuGroupTbl(1, xIdx), 4) & agstrMenuGroupTbl(2, xIdx) %>
<%		If CLng(agstrMenuGroupTbl(0, xIdx)) = 0 Then %>
		agstrHTML += "				<option value='<%=xValue%>' selected><%=agstrMenuGroupTbl(2, xIdx)%></option>";
<%		Else %>
		agstrHTML += "				<option value='<%=xValue%>'><%=agstrMenuGroupTbl(2, xIdx)%>(<%=agstrMenuGroupTbl(1, xIdx)%>)</option>";
<%		End If %>
<%	Next %>
		agstrHTML += "			</select>";
		agstrHTML += "		</td>";
		// ﾒﾆｭｰ部門 or 店舗ﾒﾆｭｰ部門
		agstrHTML += "		<td align='left' width='72px' bgcolor='<%= MASTER_TABLE_TITLE %>' nowrap><font color='white'>ﾒﾆｭｰ部門</font></td>";
		agstrHTML += "		<td width='255px' bgcolor='<%= MASTER_TABLE_FIELD %>'>";
		agstrHTML += "			<font id='divMenuBumon'></font>";
		agstrHTML += "		</td>";
		agstrHTML += "	</tr>";
		agstrHTML += "	<tr height='25px'>";
		// ﾒﾆｭｰ分類1
		agstrHTML += "		<td align='left' width='72px' bgcolor='<%= MASTER_TABLE_TITLE %>' nowrap><font color='white'>ﾒﾆｭｰ分類1</font></td>";
		agstrHTML += "		<td width='259px' bgcolor='<%= MASTER_TABLE_FIELD %>'>";
		agstrHTML += "			<select name='selMenuBunrui1' size='3' style='width:100%' multiple>";
<%	For xIdx = 0 To aglngMenuBunrui1Count - 1 %>
		// valueに設定する値を作成
<%		xValue = Right("0000" & agstrMenuBunrui1Tbl(0, xIdx), 4) & agstrMenuBunrui1Tbl(1, xIdx) %>
<%		If CLng(agstrMenuBunrui1Tbl(0, xIdx)) = 0 Then %>
		agstrHTML += "				<option value='<%=xValue%>' selected><%=agstrMenuBunrui1Tbl(1, xIdx)%></option>";
<%		Else %>
		agstrHTML += "				<option value='<%=xValue%>'><%=agstrMenuBunrui1Tbl(1, xIdx)%></option>";
<%		End If %>
<%	Next %>
		agstrHTML += "			</select>";
		agstrHTML += "		</td>";
		// ﾒﾆｭｰ分類2
		agstrHTML += "		<td align='left' width='72px' bgcolor='<%= MASTER_TABLE_TITLE %>' nowrap><font color='white'>ﾒﾆｭｰ分類2</font></td>";
		agstrHTML += "		<td width='255px' bgcolor='<%= MASTER_TABLE_FIELD %>'>";
		agstrHTML += "			<select name='selMenuBunrui2' size='3' style='width:100%' multiple>";
<%	For xIdx = 0 To aglngMenuBunrui2Count - 1 %>
		// valueに設定する値を作成
<%		xValue = Right("0000" & agstrMenuBunrui2Tbl(0, xIdx), 4) & agstrMenuBunrui2Tbl(1, xIdx) %>
<%		If CLng(agstrMenuBunrui2Tbl(0, xIdx)) = 0 Then %>
		agstrHTML += "				<option value='<%=xValue%>' selected><%=agstrMenuBunrui2Tbl(1, xIdx)%></option>";
<%		Else %>
		agstrHTML += "				<option value='<%=xValue%>'><%=agstrMenuBunrui2Tbl(1, xIdx)%></option>";
<%		End If %>
<%	Next %>
		agstrHTML += "			</select>";
		agstrHTML += "		</td>";
		agstrHTML += "	</tr>";
		// ﾒﾆｭｰｺｰﾄﾞ
		agstrHTML += "	<tr height='25px'>";
		agstrHTML += "		<td align='left' width='72px' bgcolor='<%= MASTER_TABLE_TITLE %>' nowrap><font color='white'>ﾒﾆｭｰｺｰﾄﾞ</font></td>";
		agstrHTML += "		<td nowrap bgcolor='<%= MASTER_TABLE_FIELD %>'>";
		agstrHTML += "			<input type='text' name='txtMenuCodeFrom' style='width:116px; text-align:right' maxlength='14'>&nbsp;～";
		agstrHTML += "			<input type='text' name='txtMenuCodeTo' style='width:116px; text-align:right' maxlength='14'>";
		agstrHTML += "		</td>";
		agstrHTML += "		<td align='left' width='72px' bgcolor='<%= MASTER_TABLE_TITLE %>' nowrap><font color='white'>ﾒﾆｭｰ名称</font></td>";
		agstrHTML += "		<td bgcolor='<%= MASTER_TABLE_FIELD %>'>";
		agstrHTML += "			＊<input type='text' name='txtMenuMeisyo' style='width:85%' maxlength='50'>＊";
		agstrHTML += "		</td>";
		agstrHTML += "	</tr>";
		agstrHTML += "</table>";
	} else {
		// 入出庫実績を選んだ場合は「ﾒﾆｭｰ情報」の各項目は非表示
		agstrHTML = "<table width='736px' height='0px' border='0' cellspacing='0' cellpadding='0'>";
		agstrHTML += "		<input type='hidden' name='hidMenuKubun' value=''>";
		agstrHTML += "		<input type='hidden' name='selMenuGroup' value=''>";
		agstrHTML += "		<input type='hidden' name='selMenuBumon' value=''>";
		agstrHTML += "		<input type='hidden' name='selMenuBunrui1' value=''>";
		agstrHTML += "		<input type='hidden' name='selMenuBunrui2' value=''>";
		agstrHTML += "		<input type='hidden' name='txtMenuCodeFrom' value=''>";
		agstrHTML += "		<input type='hidden' name='txtMenuCodeTo' value=''>";
		agstrHTML += "		<input type='hidden' name='txtMenuMeisyo' value=''>";
		agstrHTML += "		<font id='divMenuBumon'></font>";
		agstrHTML += "</table>";
	}
	divMenuKbn.innerHTML = agstrHTML;

	return true;
}

// 業態(店舗)/発注分類親子リストの変更イベント
function afChangeListbox() {
	if(frmSearch.rdoKensakuJyoken[0].checked == true) {
		// 業態
		csChgSecondListValue(frmSearch.selHattyuBunrui, frmSearch.selGyotaiTenpo.selectedIndex, null, false, false, valGyotai, txtGyotai, cntGyotai);
	} else {
		// 店舗
		csChgSecondListValue(frmSearch.selHattyuBunrui, frmSearch.selGyotaiTenpo.selectedIndex, null, false, false, valTenpo, txtTenpo, cntTenpo);
	}
}

// 設定対象発注分類指定の対象を業態発注分類もしくは店舗発注分類に変更
function afChangeGyotaiTenpo(apVal) {
	var agstrHTML;

	if(apVal == 1) {
		divGyotaiTenpo.innerHTML = "<font color='white'>店舗</font>";
	} else {
		divGyotaiTenpo.innerHTML = "<font color='white'>業態</font>";
	}

	// セレクトボックスに表示する内容を設定
	agstrHTML = "<select name='selGyotaiTenpo' style='width:100%' onchange='afChangeListbox();'>";
	if(apVal == 1) {
		// 店舗情報を設定
<%	For xIdx = 0 To aglngTenpoCount - 1 %>
<%		If CLng(agstrTenpoTbl(0, xIdx)) = 0 Then %>
		agstrHTML += "<option value='<%=agstrTenpoTbl(0, xIdx)%>' selected><%=agstrTenpoTbl(1, xIdx)%></option>";
<%		Else %>
		agstrHTML += "<option value='<%=agstrTenpoTbl(0, xIdx)%>'><%=agstrTenpoTbl(1, xIdx)%></option>";
<%		End If %>
<%	Next %>
	} else {
<%	For xIdx = 0 To aglngGyoutaiCount - 1 %>
<%		If CLng(agstrGyoutaiTbl(0, xIdx)) = 0 Then %>
		agstrHTML += "<option value='<%=agstrGyoutaiTbl(0, xIdx)%>' selected><%=agstrGyoutaiTbl(1, xIdx)%></option>";
<%		Else %>
		agstrHTML += "<option value='<%=agstrGyoutaiTbl(0, xIdx)%>'><%=agstrGyoutaiTbl(1, xIdx)%></option>";
<%		End If %>
<%	Next %>
		// 業態情報を設定
	}
	agstrHTML += "</select>";
	divSelGyotaiTenpo.innerHTML = agstrHTML;

	// セレクトボックスに表示する内容を設定
	agstrHTML = "<select name='selHattyuBunrui' style='width:100%'>";
	if(apVal == 1) {
		// 発注分類情報を設定
<%	For xIdx = 0 To aglngHattyuBunruiCount - 1 %>
		agstrHTML += "<option value='<%=agstrHattyuBunruiTbl(1, xIdx)%>'><%=agstrHattyuBunruiTbl(2, xIdx)%></option>";
<%	Next %>
	} else {
		// 業態発注分類情報を設定
<%	For xIdx = 0 To aglngGyotaiHattyuBunruiCount - 1 %>
		agstrHTML += "<option value='<%=agstrGyotaiHattyuBunruiTbl(1, xIdx)%>'><%=agstrGyotaiHattyuBunruiTbl(2, xIdx)%></option>";
<%	Next %>
	}
	agstrHTML += "</select>";
	divSelHattyuBunrui.innerHTML = agstrHTML;

	csChgSecondListValue(frmSearch.selHattyuBunrui, frmSearch.selGyotaiTenpo.selectedIndex, null, false, false, valGyotai, txtGyotai, cntGyotai);
	csChgSecondListValue(frmSearch.selHattyuBunrui, frmSearch.selGyotaiTenpo.selectedIndex, null, false, false, valTenpo, txtTenpo, cntTenpo);

	afChangeListbox();
	return true;
}

// ﾒﾆｭｰ区分選択イベントハンドラ
function afChangeMenuKubun(apVal) {
	frmSearch.hidMenuKubun.value = apVal;

	// ﾒﾆｭｰ部門リストボックスの表示内容を変更
	afCreateMenuBumonListbox(apVal);

	return true;
}

// 期間の日付変更時の曜日設定
function afSetYoubi(apVal) {
	if(apVal == 0) {
		// FROM側
<%		csGetDayname "frmSearch.selYearFrom", "frmSearch.selMonthFrom", "frmSearch.selDayFrom", "divYoubiFrom" %>
	} else {
		// TO側
<%		csGetDayname "frmSearch.selYearTo", "frmSearch.selMonthTo", "frmSearch.selDayTo", "divYoubiTo" %>
	}

	return true;
}
// Cookieから初期値を取得
function asGetCookie() {
	var apTemp;
	var	apForm;
	var	apDmy;

	// フォームオブジェクトをコピー
	apForm = frmSearch;
//	apForm = parent.fraSearch.document.frmSearch;

	// 支援条件
	apTemp = csGetCookie("DefaultShienJyouken");
	if(apTemp == ""){apTemp = 0;};
	apForm.rdoSakuseiShienJyouken[apTemp].checked = true;
	afInitValues(apTemp);
	if(apTemp > 1) {
		afChangeMenuKubun(apForm.hidMenuKubun.value);
	}
	apDmy = apTemp;

	// ﾒﾆｭｰ区分
	apTemp = csGetCookie("DefaultMenuKubun");
	if(apTemp == ""){apTemp = 0;};
	apForm.hidMenuKubun.value = apTemp;
	if(apDmy > 1) {
		afChangeMenuKubun(apTemp);
	}

	// 検索条件
	apTemp = csGetCookie("DefaultKensakuJyouken");
	if(apTemp == ""){apTemp = 0;};
	apForm.rdoKensakuJyoken[apTemp].checked = true;
	afChangeGyotaiTenpo(apTemp);

	// 表示件数
	apTemp = csGetCookie("DefaultKensu");
	if(apTemp == ""){apTemp = 10;};
	apForm.selHyoujiKensu.value = apTemp;

//	apForm.submit();
	return true;
}
// リセットボタンハンドラ
function afReset() {
	var	apIdx;

	frmSearch.reset();
	asGetCookie();
//	parent.fraCommand.asGetCookie();
	for(apIdx = 0 ; apIdx < 4 ; apIdx++){
		if(frmSearch.rdoSakuseiShienJyouken[apIdx].checked == true){break;};
	}
//	if(apIdx > 3){apIdx = 0;};
//	afInitValues(apIdx);
	return true;
}
-->
</script>

<body onload="afInitValues(<%=aglngSakuseiShienJyouken%>);
<%	If aglngSakuseiShienJyouken > 1 Then %>
				afChangeMenuKubun(<%=aglngMenuKubun%>);
<%	End If %>
				afSetYoubi(0);afSetYoubi(1);">
<center>
	<form name="frmSearch" method="post" action="" target="" onsubmit="return false;">
	<table width="736px" height="50px" border="1" cellspacing="1" cellpadding="1"
		bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
		bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
		<!-- 支援条件 -->
		<tr height="25px">
			<td align="left" width="62px" bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font color="white">支援条件</font></td>
			<td bgcolor="<%= MASTER_TABLE_FIELD %>">
<%	Redim xChecked(3) %>
<%	xChecked(aglngSakuseiShienJyouken) = "checked" %>
				<input type="radio" name="rdoSakuseiShienJyouken" value="0" onclick="afInitValues(this.value);" <%=xChecked(0)%>>入出庫実績
				<input type="radio" name="rdoSakuseiShienJyouken" value="1" onclick="afInitValues(this.value);" <%=xChecked(1)%>>入出庫実績(理論在庫＞0)
				<input type="radio" name="rdoSakuseiShienJyouken" value="2" onclick="afInitValues(this.value);afChangeMenuKubun(frmSearch.hidMenuKubun.value);" <%=xChecked(2)%>>ﾚｼﾋﾟ登録食材
				<input type="radio" name="rdoSakuseiShienJyouken" value="3" onclick="afInitValues(this.value);afChangeMenuKubun(frmSearch.hidMenuKubun.value);" <%=xChecked(3)%>>食材出数予測
			</td>
			<td bgcolor="<%= MASTER_TABLE_FIELD %>" align="center">
				<input type="button" name="btnReset" value="入力リセット" onclick="afReset();">
			</td>
		</tr>
		<!-- 期間 -->
		<tr height="25px">
			<td align="left" bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font color="white">期間</font></td>
			<td colspan="2" bgcolor="<%= MASTER_TABLE_FIELD %>">
				<select name="selYearFrom" onchange="afSetYoubi(0);">
					<option value=<%=right("0000" & agstrKikanFromYear, 4)%>><%=agstrKikanFromYear%></option>
					<option value=<%=right("0000" & Left(agstrSysDate, 4), 4)%> selected><%=Left(agstrSysDate, 4)%></option>
					<option value=<%=right("0000" & agstrKikanToYear, 4)%>><%=agstrKikanToYear%></option>
				</select>年
				<select name="selMonthFrom" onchange="afSetYoubi(0);">
<%	For xIdx = 1 To 12 %>
<%		If CLng(xIdx) = CLng(Mid(agstrSysDate, 6, 2)) Then %>
					<option value="<%=right("00" & xIdx, 2)%>" selected><%=xIdx%></option>
<%		Else %>
					<option value="<%=right("00" & xIdx, 2)%>"><%=xIdx%></option>
<%		End If %>
<%	Next %>
				</select>月
				<select name="selDayFrom" onchange="afSetYoubi(0);">
<%	For xIdx = 1 To 31 %>
<%		If CLng(xIdx) = CLng(Mid(agstrSysDate, 9, 2)) Then %>
					<option value="<%=right("00" & xIdx, 2)%>" selected><%=xIdx%></option>
<%		Else %>
					<option value="<%=right("00" & xIdx, 2)%>"><%=xIdx%></option>
<%		End If %>
<%	Next %>
				</select>日
				<font id="divYoubiFrom"></font>&nbsp;～&nbsp;
				<select name="selYearTo" onchange="afSetYoubi(1);">
					<option value="<%=right("0000" & agstrKikanFromYear, 4)%>"><%=agstrKikanFromYear%></option>
					<option value="<%=right("0000" & Left(agstrSysDate, 4), 4)%>" selected><%=Left(agstrSysDate, 4)%></option>
					<option value="<%=right("0000" & agstrKikanToYear, 4)%>"><%=agstrKikanToYear%></option>
				</select>年
				<select name="selMonthTo" onchange="afSetYoubi(1);">
<%	For xIdx = 1 To 12 %>
<%		If CLng(xIdx) = CLng(Mid(agstrSysDate, 6, 2)) Then %>
					<option value="<%=right("00" & xIdx, 2)%>" selected><%=xIdx%></option>
<%		Else %>
					<option value="<%=right("00" & xIdx, 2)%>"><%=xIdx%></option>
<%		End If %>
<%	Next %>
				</select>月
				<select name="selDayTo" onchange="afSetYoubi(1);">
<%	For xIdx = 1 To 31 %>
<%		If CLng(xIdx) = CLng(Mid(agstrSysDate, 9, 2)) Then %>
					<option value="<%=right("00" & xIdx, 2)%>" selected><%=xIdx%></option>
<%		Else %>
					<option value="<%=right("00" & xIdx, 2)%>"><%=xIdx%></option>
<%		End If %>
<%	Next %>
				</select>日
				<font id="divYoubiTo"></font>
			</td>
		</tr>
	</table>
	<!-- メニュー区分/メニュー情報 -->
	<font id="divMenuKbn"></font>
	<!-- 実績情報 ～ 設定対象 発注分類指定 -->
	<table width="736px" height="160px" border="1" cellspacing="1" cellpadding="1"
		bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
		bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
		<!-- 実績情報 -->
		<tr height="25px">
			<td align="left" width="62px" bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font color="white">実績情報</font></td>
			<!-- 部門 -->
			<td align="left" width="72px" bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font color="white">部門</font></td>
			<td width="*" bgcolor="<%= MASTER_TABLE_FIELD %>">
				<select name="selBumon" size="3" style="width:100%" multiple>
<%	For xIdx = 0 To aglngBumonCount - 1 %>
		<!-- valueに設定する値を作成 -->
<%		xValue = Right("0000" & agstrBumonTbl(0, xIdx), 4) & agstrBumonTbl(1, xIdx) %>
<%		If CLng(agstrBumonTbl(0, xIdx)) = 0 Then %>
					<option value="<%=xValue%>" selected><%=agstrBumonTbl(1, xIdx)%></option>
<%		Else %>
					<option value="<%=xValue%>"><%=agstrBumonTbl(1, xIdx)%>(<%=agstrBumonTbl(0, xIdx)%>)</option>
<%		End If %>
<%	Next %>
				</select>
			</td>
			<!-- 仕入先 -->
			<td align="left" width="70px" bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font color="white">仕入先</font></td>
			<td width="245px" bgcolor="<%= MASTER_TABLE_FIELD %>">
				<select name="selShiiresaki" size="3" style="width:100%" multiple>
<%	For xIdx = 0 To aglngShiiresakiCount - 1 %>
<%		If CLng(agstrShiiresakiTbl(0, xIdx)) = 0 Then %>
					<option value="<%=agstrShiiresakiTbl(0, xIdx)%>" selected><%=agstrShiiresakiTbl(1, xIdx)%></option>
<%		Else %>
					<option value="<%=agstrShiiresakiTbl(0, xIdx)%>"><%=agstrShiiresakiTbl(1, xIdx)%></option>
<%		End If %>
<%	Next %>
				</select>
			</td>
		</tr>
		<!-- 食材情報 -->
		<tr height="25px">
			<td align="left" width="62px" bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font color="white">食材情報</font></td>
			<!-- 食材大分類 -->
			<td align="left" width="72px" bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font color="white">食材大分類</font></td>
			<td width="*" bgcolor="<%= MASTER_TABLE_FIELD %>">
				<select name="selSyokuzaiDaibunrui" size="3" style="width:100%" multiple>
<%	For xIdx = 0 To aglngSyokuzaiDaibunruiCount - 1 %>
<%		If CLng(agstrSyokuzaiDaibunruiTbl(0, xIdx)) = 0 Then %>
					<option value="<%=agstrSyokuzaiDaibunruiTbl(0, xIdx)%>" selected><%=agstrSyokuzaiDaibunruiTbl(1, xIdx)%></option>
<%		Else %>
					<option value="<%=agstrSyokuzaiDaibunruiTbl(0, xIdx)%>"><%=agstrSyokuzaiDaibunruiTbl(1, xIdx)%></option>
<%		End If %>
<%	Next %>
				</select>
			</td>
			<!-- 食材中分類 -->
			<td align="left" width="70px" bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font color="white">食材中分類</font></td>
			<td width="245px" bgcolor="<%= MASTER_TABLE_FIELD %>">
				<select name="selSyokuzaiTyubunrui" size="3" style="width:100%" multiple>
<%	For xIdx = 0 To aglngSyokuzaiTyubunruiCount - 1 %>
		<!-- valueに設定する値を作成 -->
<%		xValue = Right("0000" & agstrSyokuzaiTyubunruiTbl(0, xIdx), 4) & Right("0000" & agstrSyokuzaiTyubunruiTbl(1, xIdx), 4) %>
<%		If CLng(agstrSyokuzaiTyubunruiTbl(1, xIdx)) = 0 Then %>
					<option value="<%=xValue%>" selected><%=agstrSyokuzaiTyubunruiTbl(2, xIdx)%></option>
<%		Else %>
					<option value="<%=xValue%>"><%=agstrSyokuzaiTyubunruiTbl(2, xIdx)%></option>
<%		End If %>
<%	Next %>
				</select>
			</td>
		</tr>
		<!-- 設定対象 発注分類指定 -->
		<tr height="25px">
			<td rowspan="3" align="left" width="60px" bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font color="white">設定対象<br>発注分類<br>指定</font></td>
			<td bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font color="white">検索条件</font></td>
			<td bgcolor="<%= MASTER_TABLE_FIELD %>">
<%	Redim xChecked(1) %>
<%	xChecked(aglngKensakuJyouken) = "checked" %>
				<input type="radio" name="rdoKensakuJyoken" value="0" onclick="afChangeGyotaiTenpo(this.value);" <%=xChecked(0)%>>業態
				<input type="radio" name="rdoKensakuJyoken" value="1" onclick="afChangeGyotaiTenpo(this.value);" <%=xChecked(1)%>>店舗
			</td>
			<!-- 表示件数 -->
			<td align="left" bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font color="white">表示件数</font></td>
			<td bgcolor="<%= MASTER_TABLE_FIELD %>">
				<select name="selHyoujiKensu">
<%	For xIdx = 5 To 50 Step 5 %>
<%		Select Case xIdx %>
<%			Case 5, 10, 15, 20, 25, 50 %>
<%				If xIdx = CLng(aglngHyoujiKensu) Then %>
					<option value=<%=xIdx%> selected><%=xIdx%></option>
<%				Else %>
					<option value=<%=xIdx%>><%=xIdx%></option>
<%				End If %>
<%		End Select %>
<%	Next %>
				</select>件
			</td>
		</tr>
		<tr height="25px">
			<!-- 業態 / 店舗 -->
			<td bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font id="divGyotaiTenpo"></font></td>
			<td bgcolor="<%= MASTER_TABLE_FIELD %>">
				<div id="divSelGyotaiTenpo">
					<select name="selGyotaiTenpo" style="width:100%" onchange="afChangeListbox();">
<%	Call csMakeList(agstrGyoutaiTbl, 0, 1, null, false, aglngGyoutaiCount) %>
<%	'Call csMakeList(agstrTenpoTbl, 0, 1, null, false, aglngTenpoCount) %>
					</select>
				</div>
			</td>
			<!-- 業態発注分類 / 発注分類 -->
			<td bgcolor="<%= MASTER_TABLE_TITLE %>" nowrap><font color="white">発注分類</font></td>
			<td bgcolor="<%= MASTER_TABLE_FIELD %>">
				<div id="divSelHattyuBunrui">
					<select name="selHattyuBunrui" style="width:100%" onchange="">
<%	Call csMakeList(agstrGyotaiHattyuBunruiTbl, 1, 2, null, false, aglngGyotaiHattyuBunruiCount) %>
<%	'Call csMakeList(agstrHattyuBunruiTbl, 1, 2, null, false, aglngHattyuBunruiCount) %>
					</select>
				</div>
			</td>
		</tr>
	</table>
		<input type="hidden" name="hidKensakuHoukou" value="<%= Request("hidKensakuHoukou")%>">
	</form>
</center>
</body>
</html>
<%
End Sub
%>
<%
Function afGetTenpoKubun()
'************************************************************************
'*  関数名      : Function afTenpoKubun()
'*  版数        : 001
'*  機能概要    : 店舗区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetTenpoKubun = False

	xSql = "select 店舗区分 from M_店舗 where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
	Call cfGetSearchData(xSql, aglngTenpoKubun, false)

	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
		Exit Function
	End If

	afGetTenpoKubun = True
	Exit Function
End Function
%>
<%
Function afGetInfoForListbox()
'************************************************************************
'*  関数名      : Function afGetInfoForListbox()
'*  版数        : 001
'*  機能概要    : 各リストボックス用情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'*              : 2010/05/10 Rev10.5.10 SVF化対応 by 宮本
'************************************************************************
	afGetInfoForListbox = False

	'店舗CSVを取得(閉店店舗対応)
	if afGetTenpoCSV = False Then Exit Function
	' ﾒﾆｭｰｸﾞﾙｰﾌﾟ配列作成
	If afGetMenuGroup = False Then Exit Function
	' メニュー部門配列作成
	If afGetMenuBumon = False Then Exit Function
	' 店舗ﾒﾆｭｰ部門配列作成
	If afGetTenpoMenuBumon = False Then Exit Function
	' メニュー分類配列作成
	If afGetMenuBunrui = False Then Exit Function
	' 部門配列作成
	If afGetBumon = False Then Exit Function
	' 仕入先配列作成
	If afGetShiiresaki = False Then Exit Function
	' 食材大分類配列作成
	If afGetSyokuzaiDaibunrui = False Then Exit Function
	' 食材中分類配列作成
	If afGetSyokuzaiTyubunrui = False Then Exit Function
	' 業態名配列作成
	If afGetGyotai = False Then Exit Function
	' 店舗名配列作成
	If afGetTenpo = False Then Exit Function
	' 業態発注分類配列作成
	If afGetGyotaiHattyuBunrui = False Then Exit Function
	' 発注分類配列作成
	If afGetHattyuBunrui = False Then Exit Function

	If CLng(aglngHattyuBunruiCount) <= 0 And CLng(aglngGyotaiHattyuBunruiCount) <= 0 Then
		Call asErrorHTML(11)
		Exit Function
	End If

	' 親子リスト作成
	cgstrSecondValueNm = "valTenpo"
	cgstrSecondTextNm = "txtTenpo"
	cgstrSecondCountNm = "cntTenpo"
	Call csMoveArray(agstrTenpoTbl, cgintFirst)
	Call csMoveArray(agstrHattyuBunruiTbl, cgintSecond)
	Call csMakeSecondArray(aglngHattyuBunruiResult, aglngTenpoCount, 0, 0, 1, 2)
	Call csResetSel()

	cgstrSecondValueNm = "valGyotai"
	cgstrSecondTextNm = "txtGyotai"
	cgstrSecondCountNm = "cntGyotai"
	Call csMoveArray(agstrGyoutaiTbl, cgintFirst)
	Call csMoveArray(agstrGyotaiHattyuBunruiTbl, cgintSecond)
	Call csMakeSecondArray(aglngGyotaiHattyuBunruiResult, aglngGyoutaiCount, 0, 0, 1, 2)
	Call csResetSel()

	Call csChgSecondListValue()
	afGetInfoForListbox = True
	Exit Function
End Function
%>
<%
function afGetTenpoCSV()
'************************************************************************
'*  関数名　　: function afGetTenpoCSV() 
'*  版数　　　: 001
'*  機能概要　: 店舗CSVを取得(閉店店舗対応)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/05/10 Rev10.5.10 SVF化対応 by 宮本
'************************************************************************
	Dim 	xstrKitenbi

	afGetTenpoCSV= false
	
	'基準日の取得
	Select Case cfGetKijunbi(Session("wk_ComCD"), xstrKitenbi, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoCSV(search.asp):基準日取得エラー(" & err.Description & ")", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorHTML(0)
			Exit Function
	End Select

	'閉店店舗を含まない店舗データを取得：本部＋店舗＋配送
	If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), 99, Right(Session("PROCID"),1), astrReqSelKigyoTenpoCSV, True, false, xstrKitenbi, false) Then
		Call csOutputLogTxt(err.number, "afGetTenpoCSV(search.asp):店舗CSV取得ｴﾗｰ", "Error", "gmfe00")
		Call asErrorHTML(99)
		Exit Function
	End If
		
	afGetTenpoCSV= true
	
End function
%>
<%
Function afGetMenuGroup()
'************************************************************************
'*  関数名      : Function afGetMenuGroup()
'*  版数        : 001
'*  機能概要    : メニューグループマスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetMenuGroup = False

	xSql = "select M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD, M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & " from M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " left join M_店舗 on "
		xSql = xSql & " M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = M_店舗.企業CD and M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = M_店舗.業態CD "
	End If
	xSql = xSql & " where M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = " & aglngKigyoCd
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " and M_店舗.店舗CD = " & aglngTenpoCd
	End If
	xSql = xSql & " group by M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD, M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & " union select 0, 0, '選択なし' from M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	xSql = xSql & " order by M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD, M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "

	Select Case cfMkArraySearchData(xSql, aglngMenuGroupCount, agstrMenuGroupTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(1)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " : [" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetMenuGroup = True
	Exit Function
End Function
%>
<%
Function afGetMenuBumon()
'************************************************************************
'*  関数名      : Function afGetMenuBumon()
'*  版数        : 001
'*  機能概要    : メニュー部門マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetMenuBumon = False

	xSql = "select M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD, M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 "
	xSql = xSql & " from M_ﾒﾆｭｰ部門 "
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " left join M_店舗 on "
		xSql = xSql & " M_ﾒﾆｭｰ部門.企業CD = M_店舗.企業CD and M_ﾒﾆｭｰ部門.業態CD = M_店舗.業態CD "
	End If
	xSql = xSql & " where M_ﾒﾆｭｰ部門.企業CD = " & aglngKigyoCd
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " and M_店舗.店舗CD = " & aglngTenpoCd
	End If
	xSql = xSql & " group by M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD, M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 "
	xSql = xSql & " union select 0, '選択なし' from M_ﾒﾆｭｰ部門 "
	xSql = xSql & " order by M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "

	Select Case cfMkArraySearchData(xSql, aglngMenuBumonCount, agstrMenuBumonTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(2)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetMenuBumon = True
	Exit Function
End Function
%>
<%
Function afGetTenpoMenuBumon()
'************************************************************************
'*  関数名      : Function afGetTenpoMenuBumon()
'*  版数        : 001
'*  機能概要    : 店舗メニュー部門マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetTenpoMenuBumon = False

	xSql = "select M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD, M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 "
	xSql = xSql & " from M_店舗ﾒﾆｭｰ部門 "
	xSql = xSql & " where M_店舗ﾒﾆｭｰ部門.企業CD = " & aglngKigyoCd
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " and M_店舗ﾒﾆｭｰ部門.店舗CD = " & aglngTenpoCd
	End If
	xSql = xSql & " group by M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD, M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 "
	xSql = xSql & " union select 0, '選択なし' from M_店舗ﾒﾆｭｰ部門 "
	xSql = xSql & " order by M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "

	Select Case cfMkArraySearchData(xSql, aglngTenpoMenuBumonCount, agstrTenpoMenuBumonTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(3)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetTenpoMenuBumon = True
	Exit Function
End Function
%>
<%
Function afGetMenuBunrui()
'************************************************************************
'*  関数名      : Function afGetMenuBunrui()
'*  版数        : 001
'*  機能概要    : メニュー分類マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetMenuBunrui = False

	' メニュー分類区分が1の配列作成
	xSql = "select M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD, M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称, M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分 "
	xSql = xSql & " from M_ﾒﾆｭｰ分類 "
	xSql = xSql & " where M_ﾒﾆｭｰ分類.企業CD = " & aglngKigyoCd
	xSql = xSql & " and M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分 = 1 "
	xSql = xSql & " union select 0, '選択なし', 1 from M_ﾒﾆｭｰ分類 "
	xSql = xSql & " order by M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD, M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称 "

	Select Case cfMkArraySearchData(xSql, aglngMenuBunrui1Count, agstrMenuBunrui1Tbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(4)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	' メニュー分類区分が2の配列作成
	xSql = "select M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD, M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称, M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分 "
	xSql = xSql & " from M_ﾒﾆｭｰ分類 "
	xSql = xSql & " where M_ﾒﾆｭｰ分類.企業CD = " & aglngKigyoCd
	xSql = xSql & " and M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類区分 = 2 "
	xSql = xSql & " union select 0, '選択なし', 2 from M_ﾒﾆｭｰ分類 "
	xSql = xSql & " order by M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類CD, M_ﾒﾆｭｰ分類.ﾒﾆｭｰ分類名称 "

	Select Case cfMkArraySearchData(xSql, aglngMenuBunrui2Count, agstrMenuBunrui2Tbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(4)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetMenuBunrui = True
	Exit Function
End Function
%>
<%
Function afGetBumon()
'************************************************************************
'*  関数名      : Function afGetBumon()
'*  版数        : 001
'*  機能概要    : 部門マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetBumon = False

''	xSql = " select M_部門.店舗CD, M_部門.部門CD, M_部門.部門名称 from M_部門 "
	xSql = " select M_部門.部門CD, M_部門.部門名称 from M_部門 "
	xSql = xSql & " where M_部門.企業CD = " & aglngKigyoCd
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " and M_部門.店舗CD = " & aglngTenpoCd
	End If
''	xSql = xSql & " group by M_部門.店舗CD, M_部門.部門CD, M_部門.部門名称 "
	xSql = xSql & " group by M_部門.部門CD, M_部門.部門名称 "
''	xSql = xSql & " union select 0, 0, '選択なし' from M_部門 "
''	xSql = xSql & " order by M_部門.店舗CD, M_部門.部門CD "
	xSql = xSql & " union select 0, '選択なし' from M_部門 "
	xSql = xSql & " order by M_部門.部門CD "

	Select Case cfMkArraySearchData(xSql, aglngBumonCount, agstrBumonTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(5)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetBumon = True
	Exit Function
End Function
%>
<%
Function afGetShiiresaki()
'************************************************************************
'*  関数名      : Function afGetShiiresaki()
'*  版数        : 001
'*  機能概要    : 仕入先マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetShiiresaki = False

	xSql = " select M_店舗仕入先選択.仕入先CD, M_企業仕入先.仕入先略称 "
	xSql = xSql & " from M_店舗仕入先選択 inner join M_企業仕入先 on "
	xSql = xSql & " M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & " and M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD "
	xSql = xSql & " where M_店舗仕入先選択.企業CD = " & aglngKigyoCd
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " and M_店舗仕入先選択.店舗CD = " & aglngTenpoCd
	End If
	xSql = xSql & " group by M_店舗仕入先選択.仕入先CD, M_企業仕入先.仕入先略称 "
	xSql = xSql & " union select 0, '選択なし' from M_店舗仕入先選択 "
	xSql = xSql & " order by M_店舗仕入先選択.仕入先CD "

	Select Case cfMkArraySearchData(xSql, aglngShiiresakiCount, agstrShiiresakiTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(6)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetShiiresaki = True
	Exit Function
End Function
%>
<%
Function afGetSyokuzaiDaibunrui()
'************************************************************************
'*  関数名      : Function afGetSyokuzaiDaibunrui()
'*  版数        : 001
'*  機能概要    : 食材大分類マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetSyokuzaiDaibunrui = False

	xSql = "select M_大分類.大分類CD, M_大分類.大分類名称 from M_大分類 "
	xSql = xSql & " where M_大分類.企業CD = " & aglngKigyoCd
	xSql = xSql & " union select 0, '選択なし' from M_大分類 "
	xSql = xSql & " order by M_大分類.大分類CD "

	Select Case cfMkArraySearchData(xSql, aglngSyokuzaiDaibunruiCount, agstrSyokuzaiDaibunruiTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(7)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetSyokuzaiDaibunrui = True
	Exit Function
End Function
%>
<%
Function afGetSyokuzaiTyubunrui()
'************************************************************************
'*  関数名      : Function afGetSyokuzaiTyubunrui()
'*  版数        : 001
'*  機能概要    : 食材中分類マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetSyokuzaiTyubunrui = False

	xSql = "select M_中分類.大分類CD, M_中分類.中分類CD, M_中分類.中分類名称 from M_中分類 "
	xSql = xSql & " where M_中分類.企業CD = " & aglngKigyoCd
	xSql = xSql & " union select 0, 0, '選択なし' from M_中分類 "
	xSql = xSql & " order by M_中分類.大分類CD, M_中分類.中分類CD "

	Select Case cfMkArraySearchData(xSql, aglngSyokuzaiTyubunruiCount, agstrSyokuzaiTyubunruiTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(8)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetSyokuzaiTyubunrui = True
	Exit Function
End Function
%>
<%
Function afGetGyotai()
'************************************************************************
'*  関数名      : Function afGetGyotai()
'*  版数        : 001
'*  機能概要    : 業態マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetGyotai = False

	xSql = "select M_業態.業態CD, M_業態.業態名称 from M_業態 "
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " left join M_店舗 on "
		xSql = xSql & " M_業態.企業CD = M_店舗.企業CD and M_業態.業態CD = M_店舗.業態CD "
	End If
	xSql = xSql & " where M_業態.企業CD = " & aglngKigyoCd
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " and M_店舗.店舗CD = " & aglngTenpoCd
	Else
		xSql = xSql & " union select 0, '選択なし' from M_業態 "
		xSql = xSql & " order by M_業態.業態CD "
	End If

	Select Case cfMkArraySearchData(xSql, aglngGyoutaiCount, agstrGyoutaiTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(9)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetGyotai = True
	Exit Function
End Function
%>
<%
Function afGetTenpo()
'************************************************************************
'*  関数名      : Function afGetTenpo()
'*  版数        : 001
'*  機能概要    : 店舗マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'*				: 2010/05/10 Rev10.5.10 SVF化対応 by 宮本
'************************************************************************
	Dim xSql
	afGetTenpo = False

	xSql = "select M_店舗.店舗CD, M_店舗.店舗名称 from M_店舗 "
	xSql = xSql & " where M_店舗.企業CD = " & aglngKigyoCd
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " and M_店舗.店舗CD = " & aglngTenpoCd
	Else
		'閉店店舗対応
		xSql = xSql & " and M_店舗.店舗CD IN(" & astrReqSelKigyoTenpoCSV & ")"
		xSql = xSql & " union select 0, '選択なし' from M_店舗 "
		xSql = xSql & " order by M_店舗.店舗CD "
	End If

	Select Case cfMkArraySearchData(xSql, aglngTenpoCount, agstrTenpoTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(10)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetTenpo = True
	Exit Function
End Function
%>
<%
Function afGetGyotaiHattyuBunrui()
'************************************************************************
'*  関数名      : Function afGetGyotaiHattyuBunrui()
'*  版数        : 001
'*  機能概要    : 業態発注分類マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetGyotaiHattyuBunrui = False

	xSql = "select M_業態発注分類.業態CD, M_業態発注分類.発注分類CD, M_業態発注分類.発注分類名称 + '(' + convert(varchar, M_業態発注分類.発注分類CD) + ')' "
	xSql = xSql & " from M_業態発注分類 "
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " left join M_店舗 on "
		xSql = xSql & " M_業態発注分類.企業CD = M_店舗.企業CD and M_業態発注分類.業態CD = M_店舗.業態CD "
	End If
	xSql = xSql & " where M_業態発注分類.企業CD = " & aglngKigyoCd
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " and M_店舗.店舗CD = " & aglngTenpoCd
	End If
	xSql = xSql & " group by M_業態発注分類.業態CD, M_業態発注分類.発注分類CD, M_業態発注分類.発注分類名称 "
	xSql = xSql & " union select 0 as 業態CD, M_業態発注分類.発注分類CD, M_業態発注分類.発注分類名称 + '(' + convert(varchar, M_業態発注分類.発注分類CD) + ')' "
	xSql = xSql & " from M_業態発注分類 "
	xSql = xSql & " where M_業態発注分類.企業CD = " & aglngKigyoCd
	xSql = xSql & " order by M_業態発注分類.業態CD, M_業態発注分類.発注分類CD "

	Select Case cfMkArraySearchData(xSql, aglngGyotaiHattyuBunruiCount, agstrGyotaiHattyuBunruiTbl, false)
		Case SQL_DATA_NONE
			Redim agstrGyotaiHattyuBunruiTbl(3, 0)
''			Call asErrorHTML(11)
''			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetGyotaiHattyuBunrui = True
	Exit Function
End Function
%>
<%
Function afGetHattyuBunrui()
'************************************************************************
'*  関数名      : Function afGetHattyuBunrui()
'*  版数        : 001
'*  機能概要    : 発注分類マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetHattyuBunrui = False

	xSql = "select distinct M_発注分類.店舗CD, M_発注分類.発注分類CD, M_発注分類.発注分類名称 + '(' + convert(varchar, M_発注分類.発注分類CD) + ')' "
	xSql = xSql & " from M_発注分類 where M_発注分類.企業CD = " & aglngKigyoCd
	If CLng(aglngTenpoKubun) = 0 Then
		xSql = xSql & " and M_発注分類.店舗CD = " & aglngTenpoCd
	End If
	xSql = xSql & " group by M_発注分類.店舗CD, M_発注分類.発注分類CD, M_発注分類.発注分類名称 "
	xSql = xSql & " union select 0 as 店舗CD, M_発注分類.発注分類CD, M_発注分類.発注分類名称 + '(' + convert(varchar, M_発注分類.発注分類CD) + ')' "
	xSql = xSql & " from M_発注分類 where M_発注分類.企業CD = " & aglngKigyoCd
	xSql = xSql & " order by M_発注分類.店舗CD, M_発注分類.発注分類CD "

	Select Case cfMkArraySearchData(xSql, aglngHattyuBunruiCount, agstrHattyuBunruiTbl, false)
		Case SQL_DATA_NONE
			Redim agstrHattyuBunruiTbl(3, 0)
''			Call asErrorHTML(11)
''			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select


	afGetHattyuBunrui = True
	Exit Function
End Function
%>
<%
Sub asErrorHTML(aplngErrNo)
'************************************************************************
'*  関数名      : Function asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラー画面HTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = aplngErrNo %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>



