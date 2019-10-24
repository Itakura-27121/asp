<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : shiborikomi.asp
'*  版数            : 001
'*  機能概要        : 絞り込み画面（左下）を表示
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

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>
<%
	call csGetCookie
	
	Const TABLE_WIDTH = "265px"
	Const KOUMOKUMEI_WIDTH = "80px"
	Dim aglngKigyoCd		'企業CD
	Dim agintHyoujiKensu	'表示件数
	Dim agstrShiteiType		'指定タイプ（"bunrui"(規定値) or "menu"）
	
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
	
	'共通JavaScript記述
%>
<SCRIPT Language="JavaScript">
<!--
// 初期ロード時の処理
function afOnloadFunction()
{
	var apintListKensu = csGetCookie("Default<% =agstrShiteiType %>ListKensu");
	if (apintListKensu=="") {
		apintListKensu=5;
	}
	frmList.KensakuPhase.value='0';
	frmList.selHyoujiKensuList.value=apintListKensu;
	frmList.ShiteiType.value='<% =agstrShiteiType %>';
	frmList.submit();
}
-->
</SCRIPT>
<%
	
	if agstrShiteiType = "menu" then
		' メニュー指定時は分類絞り込み
		call asShiborikomiBunruiHtml()
	else
		' 分類指定時はメニュー絞り込み（"bunrui"(規定値)）
		call asShiborikomiMenuHtml()
	end if
	
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　分類指定時用の処理　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asShiborikomiMenuHtml()
'************************************************************************
'*  関数名      : Sub asShiborikomiMenuHtml()
'*  版数        : 001
'*  機能概要    : 分類指定時のメニュー絞り込みフォーム表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'*          　　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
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
<body onload="changeListValues();afOnloadFunction();">
	<center>
	
	<form name="frmShiborikomi" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="<% = KOUMOKUMEI_WIDTH %>" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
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
			<font color="white">分類設定区分</font>
		</td>
		<td NOWRAP>
<%
	if cstr(SESSION("WK_COMTYPE")) = CON_TENPO then
%>			<input type="radio" name="rdoMenuKbn" value="1" onclick="changeListValues()" checked>店舗
			<input type="radio" name="rdoMenuKbn" value="2" onclick="changeListValues()">共通
<%
	else
%>			<input type="radio" name="rdoMenuKbn" value="0" onclick="changeListValues()" checked>業態
			<input type="radio" name="rdoMenuKbn" value="1" onclick="changeListValues()">店舗
			<input type="radio" name="rdoMenuKbn" value="2" onclick="changeListValues()">共通
<%
	end if
%>		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white" id="idLabelTenpoGyotai">業態名称</font>
		</td>
		<td NOWRAP colspan="2" ALIGN="center">
			<select size="1" name="selTenpoGyotai" style="WIDTH:100%" ALIGN="center" onchange="changeListValues();">
			</select>
		</td>
	</tr>
	</table>
	
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">メニュー絞り込み条件</font></td>
	</tr>
	</table>
	
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="<% = KOUMOKUMEI_WIDTH %>" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP>
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP width="100px">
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
		<td ALIGN="right">
			<input type="button" value="入力リセット" style="HEIGHT: 20px; WIDTH: 70px" name="resClear"
			 onclick="afResetFunction()">
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ</font>
		</td>
		<td NOWRAP colspan="2" ALIGN="center">
			<select size="1" name="selMenuGroup" style="WIDTH:100%" ALIGN="center" onchange="changeListValues();">
			</select>
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">ﾒﾆｭｰ部門</font>
		</td>
		<td NOWRAP colspan="2" ALIGN="center">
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
		<td NOWRAP colspan="2">
			<input type="text" name="txtCodeFrom" maxlength="14" style="HEIGHT: 22px; WIDTH: 110px; text-ALIGN:right">
			～<br>
			<input type="text" name="txtCodeTo" maxlength="14" style="HEIGHT: 22px; WIDTH: 110px; text-ALIGN:right">
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">ﾒﾆｭｰ名称</font>
		</td>
		<td NOWRAP colspan="2">
			＊<input type="text" name="txtName" style="HEIGHT: 22px; WIDTH: 145px">＊
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">選択</font>
		</td>
		<td NOWRAP colspan="2">
			<input type="radio" name="rdoSelect" value="0" checked>全件
			<input type="radio" name="rdoSelect" value="1">選択分
			<input type="radio" name="rdoSelect" value="2">未選択
		</td>
	</tr>
	</table>
	<input type="hidden" name="ShiteiType" value="bunrui">
	</form>
<%
	call asWriteFrmListHtml
%>	</center>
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
// 入力リセットの処理
function afResetFunction()
{
	frmShiborikomi.reset();
	var apintShiborikomiKensu = csGetCookie("Default<% =agstrShiteiType %>ShiborikomiKensu");
	if (apintShiborikomiKensu=="") {
		apintShiborikomiKensu=5;
	}
	for (xIdx = 0; xIdx<frmShiborikomi.selHyoujiKensuList.length; xIdx++) {
		if (frmShiborikomi.selHyoujiKensuList.options[xIdx].value == apintShiborikomiKensu) {
			frmShiborikomi.selHyoujiKensuList.options[xIdx].selected = true;
			break;
		}
	}
	changeListValues();
}

var apDispMenuOld=-1;
var idxGyoTenOld=-1;
var idxMenuBmnOld=-1;
//変更時の処理
function changeListValues() {
	var apDispMenu = afGetRadioSelectedValue(frmShiborikomi.rdoDispMenu, 1);
<%
	if cstr(SESSION("WK_COMTYPE")) <> CON_TENPO then
%>	// 分類設定区分の項目切り替え
	if (apDispMenuOld != apDispMenu) {
		if (apDispMenu == 0) {
			frmShiborikomi.rdoMenuKbn[0].disabled=false;
			if (frmShiborikomi.rdoMenuKbn[1].checked==true){
				frmShiborikomi.rdoMenuKbn[0].checked=true;
			}
			frmShiborikomi.rdoMenuKbn[1].disabled=true;
		} else {
			frmShiborikomi.rdoMenuKbn[1].disabled=false;
			if (frmShiborikomi.rdoMenuKbn[0].checked==true){
				frmShiborikomi.rdoMenuKbn[1].checked=true;
			}
			frmShiborikomi.rdoMenuKbn[0].disabled=true;
		}
	}
<%
	end if
%>	// 業態名称／店舗名称の項目切り替え
	if (apDispMenuOld != apDispMenu) {
		if (apDispMenu == 0) {
			idLabelTenpoGyotai.innerText='業態名称';
			frmShiborikomi.selTenpoGyotai.length = <% =agGyotaiCount %>;
<%	for xIdx = 0 to UBound(agGyotaiTbl,2)
%>			frmShiborikomi.selTenpoGyotai[<% =xIdx %>].value = <% =agGyotaiTbl(0,xIdx) %>;
			frmShiborikomi.selTenpoGyotai[<% =xIdx %>].text = '<% =agGyotaiTbl(1,xIdx) %>';
<%	next
%>		} else {
			idLabelTenpoGyotai.innerText='店舗名称';
			frmShiborikomi.selTenpoGyotai.length = <% =agTenpoCount %>;
<%	for xIdx = 0 to UBound(agTenpoTbl,2)
%>			frmShiborikomi.selTenpoGyotai[<% =xIdx %>].value = <% =agTenpoTbl(0,xIdx) %>;
			frmShiborikomi.selTenpoGyotai[<% =xIdx %>].text = '<% =agTenpoTbl(1,xIdx) %>';
<%	next
%>		}
		frmShiborikomi.selTenpoGyotai[0].selected = true;
	}
	// メニューグループの項目切り替え
	var idxGyoTen = frmShiborikomi.selTenpoGyotai.selectedIndex;
	if (apDispMenuOld != apDispMenu || idxGyoTenOld != idxGyoTen) {
		if (apDispMenu == 0) {
			csChgSecondListValue(frmShiborikomi.selMenuGroup,idxGyoTen,null,false,true
				,valMenuGroupGyotai,txtMenuGroupGyotai,cntMenuGroupGyotai);
		} else {
			csChgSecondListValue(frmShiborikomi.selMenuGroup,idxGyoTen,null,false,true
				,valMenuGroupTenpo,txtMenuGroupTenpo,cntMenuGroupTenpo);
		}
	}
	// メニュー部門の項目切り替え
	var idxMenuBmn = frmShiborikomi.selMenuGroup.selectedIndex;
	if (apDispMenuOld != apDispMenu || idxGyoTenOld != idxGyoTen || idxMenuBmnOld != idxMenuBmn) {
		if (apDispMenu == 0) {
			csChgThirdListValue(frmShiborikomi.selMenuBumon,idxGyoTen,idxMenuBmn,null,false,true,true
				,valMenuBumonGyotai,txtMenuBumonGyotai,cntMenuBumonGyotai);
		} else {
			csChgThirdListValue(frmShiborikomi.selMenuBumon,idxGyoTen,idxMenuBmn,null,false,true,true
				,valMenuBumonTenpo,txtMenuBumonTenpo,cntMenuBumonTenpo);
		}
	}
	idxGyoTenOld = idxGyoTen;
	idxMenuBmnOld = idxMenuBmn;
	apDispMenuOld = apDispMenu;
}
//ラジオボタンの選択値取得
function afGetRadioSelectedValue(radioButton, intDefault)
{
	var apIdx;
	for (apIdx = 0; apIdx < radioButton.length; apIdx++) {
		if (radioButton[apIdx].checked) {
			return radioButton[apIdx].value;
		}
	}
	return intDefault;
}
-->
</SCRIPT>
<%
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　メニュー指定時用の処理　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asShiborikomiBunruiHtml()
'************************************************************************
'*  関数名      : Sub asShiborikomiBunruiHtml()
'*  版数        : 001
'*  機能概要    : メニュー指定時のメニュー分類絞り込みフォーム表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xIdx
%>
<SCRIPT Language="JavaScript">
<!--
// 入力リセットの処理
function afResetFunction()
{
	frmShiborikomi.reset();
	var apintShiborikomiKensu = csGetCookie("Default<% =agstrShiteiType %>ShiborikomiKensu");
	if (apintShiborikomiKensu=="") {
		apintShiborikomiKensu=5;
	}
	for (xIdx = 0; xIdx<frmShiborikomi.selHyoujiKensuList.length; xIdx++) {
		if (frmShiborikomi.selHyoujiKensuList.options[xIdx].value == apintShiborikomiKensu) {
			frmShiborikomi.selHyoujiKensuList.options[xIdx].selected = true;
			break;
		}
	}
	var flg = false;
	for (xIdx = 0; xIdx<frmShiborikomi.rdoMenuKbn.length; xIdx++) {
		if (flg) {
			if (frmShiborikomi.rdoMenuKbn[xIdx].disabled == false) {
				frmShiborikomi.rdoMenuKbn[xIdx].checked = true;
				break;
			}
		} else {
			if (frmShiborikomi.rdoMenuKbn[xIdx].checked) {
				if (frmShiborikomi.rdoMenuKbn[xIdx].disabled) {
					flg = true;
				} else {
					break;
				}
			}
		}
	}
}
-->
</SCRIPT>
<body onload="afOnloadFunction();">
	<center>
	
	<form name="frmShiborikomi" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="<% = KOUMOKUMEI_WIDTH %>" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP>
			<font color="white">分類設定区分</font>
		</td>
		<td NOWRAP>
			<input type="radio" name="rdoMenuKbn" value="0" checked>業態
			<input type="radio" name="rdoMenuKbn" value="1">店舗
			<input type="radio" name="rdoMenuKbn" value="2">共通
		</td>
	</tr>
	</table>
	
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">メニュー分類絞り込み</font></td>
	</tr>
	</table>
	
	<table WIDTH="<% = TABLE_WIDTH %>" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="<% = KOUMOKUMEI_WIDTH %>" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP>
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP width="100px">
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
		<td ALIGN="right">
			<input type="button" value="入力リセット" style="HEIGHT: 20px; WIDTH: 70px" name="resClear"
			 onclick="afResetFunction()">
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">分類区分</font>
		</td>
		<td NOWRAP colspan="2">
			<input type="radio" name="rdoBunruiKbn" value="0" checked>全て
			<input type="radio" name="rdoBunruiKbn" value="1">分類1
			<input type="radio" name="rdoBunruiKbn" value="2">分類2
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">分類ｺｰﾄﾞ</font>
		</td>
		<td NOWRAP colspan="2">
			<input type="text" name="txtCodeFrom" maxlength="4" style="HEIGHT: 22px; WIDTH: 75px; text-ALIGN:right">
			～
			<input type="text" name="txtCodeTo" maxlength="4" style="HEIGHT: 22px; WIDTH: 75px; text-ALIGN:right">
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">分類名称</font>
		</td>
		<td NOWRAP colspan="2">
			＊<input type="text" name="txtName" style="HEIGHT: 22px; WIDTH: 145px">＊
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">選択</font>
		</td>
		<td NOWRAP colspan="2">
			<input type="radio" name="rdoSelect" value="0" checked>全件
			<input type="radio" name="rdoSelect" value="1">選択分
			<input type="radio" name="rdoSelect" value="2">未選択
		</td>
	</tr>
	</table>
	<input type="hidden" name="ShiteiType" value="menu">
	</form>
<%
	call asWriteFrmListHtml
%>	</center>
</body>
</html>

<%
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　共通　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asWriteFrmListHtml()
'************************************************************************
'*  関数名      : Sub asWriteFrmListHtml()
'*  版数        : 001
'*  機能概要    : fraList表示切替の処理フォーム表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
%>	<!--fraList表示切替の処理（初期ロード時用）-->
	<form action="./list.asp" method="POST" name="frmList" target="fraList" onsubmit="return false">
		<input type="hidden" name="ShiteiType">
		<input type="hidden" name="KensakuPhase">
		<input type="hidden" name="selHyoujiKensuList">
	</form>
<%
end sub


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
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End sub
%>

