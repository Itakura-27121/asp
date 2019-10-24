<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メニュー出数予測条件指定画面
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/02 Rev6.8.9 新規作成 by 安倍
'*                : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--//
	// ブラウザの戻るボタンを無効化
	history.forward();

// 各初期値を取得
function afGetDefault() {
	if(csGetCookie("DefaultHyoujiKensu") == "") {
		document.frmList.selHyoujiKensu.value = 10;
	} else {
		document.frmList.selHyoujiKensu.value = csGetCookie("DefaultHyoujiKensu");
	}
<%	If Session("wk_ComType") = "3" Then %>
	// 店舗名セレクトボックスの内容を初期状態に戻す
	csChgSecondListValue(frmList.selTenpo, 0, 0, false, true, valPattern, txtPattern, cntPattern);
<%	End If %>
	// 各年月日セレクトボックスから曜日を変更
	afChangeKikanYoubiFrom();
	afChangeKikanYoubiTo();
	afSetKikanYoubi();
	afChangeMenuKaishiYoubiFrom();
	afChangeMenuKaishiYoubiTo();
	afChangeMenuSyuryoYoubiFrom();
	afChangeMenuSyuryoYoubiTo();

}
// 値をCookieに設定
function afSetDefault() {
	// 表示件数をCookieに保存
	csSetCookie("DefaultHyoujiKensu", document.frmList.selHyoujiKensu.value);
}
// 年月日から曜日を求める
// 期間(From)
function afChangeKikanYoubiFrom() {
<%	csGetDayname "document.frmList.idKikanYearFrom", "document.frmList.idKikanMonthFrom", "document.frmList.idKikanDayFrom", "idKikanYoubiFrom" %>
	return true;
}
// 期間(To)
function afChangeKikanYoubiTo() {
<%	csGetDayname "document.frmList.idKikanYearTo", "document.frmList.idKikanMonthTo", "document.frmList.idKikanDayTo", "idKikanYoubiTo" %>
	return true;
}
// メニュー開始日(From)
function afChangeMenuKaishiYoubiFrom() {
<%	csGetDayname "document.frmList.idMenuKaishiYearFrom", "document.frmList.idMenuKaishiMonthFrom", "document.frmList.idMenuKaishiDayFrom", "idMenuKaishiYoubiFrom" %>
	return true;
}
// メニュー開始日(To)
function afChangeMenuKaishiYoubiTo() {
<%	csGetDayname "document.frmList.idMenuKaishiYearTo", "document.frmList.idMenuKaishiMonthTo", "document.frmList.idMenuKaishiDayTo", "idMenuKaishiYoubiTo" %>
	return true;
}
// メニュー終了日(From)
function afChangeMenuSyuryoYoubiFrom() {
<%	csGetDayname "document.frmList.idMenuSyuryoYearFrom", "document.frmList.idMenuSyuryoMonthFrom", "document.frmList.idMenuSyuryoDayFrom", "idMenuSyuryoYoubiFrom" %>
	return true;
}
// メニュー終了日(To)
function afChangeMenuSyuryoYoubiTo() {
<%	csGetDayname "document.frmList.idMenuSyuryoYearTo", "document.frmList.idMenuSyuryoMonthTo", "document.frmList.idMenuSyuryoDayTo", "idMenuSyuryoYoubiTo" %>
	return true;
}
// 「期間」の曜日を保持用テキストボックスに設定
function afSetKikanYoubi() {
	document.frmList.hidKikanYoubiFrom.value = idKikanYoubiFrom.innerText;
	document.frmList.hidKikanYoubiTo.value = idKikanYoubiTo.innerText;
}
// リセットボタン押下時処理
function afReset() {
	document.frmList.reset();
	afGetDefault();
}
//-->
</script>

<%
	Dim agstrYear
	Dim agstrMonth
	Dim agstrDay
	Dim agstrKigyoCd
	Dim agstrTenpoCd

	' 業態セレクトボックス用変数
	Dim aglngGyotaiResult
	Dim aglngGyotaiCnt
	Dim agstrGyotaiTbl()
	' 店舗セレクトボックス用変数
	Dim aglngTenpoResult
	Dim aglngTenpoCnt
	Dim agstrTenpoTbl()
	' 部門セレクトボックス用変数
	Dim aglngBumonResult
	Dim aglngBumonCnt
	Dim agstrBumonTbl()
	' メニューグループセレクトボックス用変数
	Dim aglngMenuGroupResult
	Dim aglngMenuGroupCnt
	Dim agstrMenuGroupTbl()
	' メニュー部門セレクトボックス用変数
	Dim aglngMenuBumonResult
	Dim aglngMenuBumonCnt
	Dim agstrMenuBumonTbl()
	' メニュー分類1セレクトボックス用変数
	Dim aglngMenuBunrui1Result
	Dim aglngMenuBunrui1Cnt
	Dim agstrMenuBunrui1Tbl()
	' メニュー分類2セレクトボックス用変数
	Dim aglngMenuBunrui2Result
	Dim aglngMenuBunrui2Cnt
	Dim agstrMenuBunrui2Tbl()

	Call csGetCookie
	Call csSetCookie

	' 現在日付を取得
	agstrYear = Year(Date())
	agstrMonth = Month(Date())
	agstrDay = Day(Date())

	agstrKigyoCd = Session("wk_ComCd")
	agstrTenpoCd = Session("wk_BrcCd")

	Call asMain()
%>
<%
Sub asMain()
	Dim apIdx

	If Not cfSessionChk Then Exit Sub

	If Not cfConnectDatabase Then
		Call asDisplayError(99)
		Exit Sub
	End If

	' 検索条件データ取得
	If Not afGetData Then
		Call cfCloseDatabase()
		Exit Sub
	End If

	Call cfCloseDatabase()
%>
<body onload="afGetDefault();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%" height="100%"
			 bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>"
			 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>"
			 bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<form action="meisai.asp" method="post" name="frmList" onsubmit="return false;" target="fraMeisai">
		<table border="1" cellspacing="1" cellpadding="1" align="center">
			<!-- 表示件数 -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">表示件数</font>
				</td>
				<td nowrap width="150px" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<select id="selHyoujiKensu" name="selHyoujiKensu" style="width:40px">
<%				For apIdx = 5 To 25 Step 5 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>件
				</td>
				<td nowrap bgcolor="<%= ORDER_TABLE_FIELD %>">
					<input type="button" id="btnReset" value="入力リセット" onclick="afReset();">
				</td>
			</tr>
			<!-- 期間 -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">期間</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<select id="idKikanYearFrom" name="selKikanYearFrom" style="width:55px" onchange="afChangeKikanYoubiFrom();afSetKikanYoubi();">
<%				For apIdx = CLng(agstrYear) To CLng(agstrYear) + 1 %>
<%					If CLng(apIdx) = CLng(agstrYear) Then %>
						<option value="<%= apIdx %>" selected><%= apIdx %></option>
<%					Else %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%					End If %>
<%				Next %>
					</select>年
					<select id="idKikanMonthFrom" name="selKikanMonthFrom" style="width:40px" onchange="afChangeKikanYoubiFrom();afSetKikanYoubi();">
<%				For apIdx = 1 To 12 %>
<%					If CLng(apIdx) = CLng(agstrMonth) Then %>
						<option value="<%= apIdx %>" selected><%= apIdx %></option>
<%					Else %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%					End If %>
<%				Next %>
					</select>月
					<select id="idKikanDayFrom" name="selKikanDayFrom" style="width:40px" onchange="afChangeKikanYoubiFrom();afSetKikanYoubi();">
<%				For apIdx = 1 To 31 %>
<%					If CLng(apIdx) = CLng(agstrDay) Then %>
						<option value="<%= apIdx %>" selected><%= apIdx %></option>
<%					Else %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%					End If %>
<%				Next %>
					</select>日
					<font id="idKikanYoubiFrom"></font>&nbsp;～<br>
					<select id="idKikanYearTo" name="selKikanYearTo" style="width:55px" onchange="afChangeKikanYoubiTo();afSetKikanYoubi();">
<%				For apIdx = CLng(agstrYear) To CLng(agstrYear) + 1 %>
<%					If CLng(apIdx) = CLng(agstrYear) Then %>
						<option value="<%= apIdx %>" selected><%= apIdx %></option>
<%					Else %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%					End If %>
<%				Next %>
					</select>年
					<select id="idKikanMonthTo" name="selKikanMonthTo" style="width:40px" onchange="afChangeKikanYoubiTo();afSetKikanYoubi();">
<%				For apIdx = 1 To 12 %>
<%					If CLng(apIdx) = CLng(agstrMonth) Then %>
						<option value="<%= apIdx %>" selected><%= apIdx %></option>
<%					Else %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%					End If %>
<%				Next %>
					</select>月
					<select id="idKikanDayTo" name="selKikanDayTo" style="width:40px" onchange="afChangeKikanYoubiTo();afSetKikanYoubi();">
<%				For apIdx = 1 To 31 %>
<%					If CLng(apIdx) = CLng(agstrDay) Then %>
						<option value="<%= apIdx %>" selected><%= apIdx %></option>
<%					Else %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%					End If %>
<%				Next %>
					</select>日
					<font id="idKikanYoubiTo"></font>
					<input type="hidden" name="hidKikanYoubiFrom">
					<input type="hidden" name="hidKikanYoubiTo">
				</td>
			</tr>
<%		If Session("wk_ComType") = "3" Then %>
			<tr height="25px">
				<td nowrap colspan="3" bgcolor="<%= ORDER_TABLE_TITLE %>" align="center">
					<font color="white">メニュー表示</font>
				</td>
			</tr>
			<!-- 表示単位 -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">表示単位</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<input type="radio" name="rdoHyoujiTani" value="0" checked onclick="">メニュー
					<input type="radio" name="rdoHyoujiTani" value="1" onclick="">店舗
				</td>
			</tr>
			<!-- 業態名 -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">業態名</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<select id="idGyotai" name="selGyotai" style="width:100%"
						onchange="csChgSecondListValue(frmList.selTenpo,this.selectedIndex,0,false,true,valPattern,txtPattern,cntPattern);">
<%						Call csMakeList(agstrGyotaiTbl, 0, 1, 0, false, aglngGyotaiCnt) %>
					</select>
				</td>
			</tr>
			<!-- 店舗名 -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">店舗名</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<select id="idTenpo" name="selTenpo" style="width:100%;" multiple size="5">
<%						Call csMakeList(agstrTenpoTbl, 1, 2, "NOSELECT", true, aglngTenpoCnt) %>
					</select>
				</td>
			</tr>
<%		Else %>
			<input type="hidden" name="rdoHyoujiTani" value="1">
			<input type="hidden" name="selGyotai" value="<%= agstrGyotaiTbl(0, 0) %>">
			<input type="hidden" name="selTenpo" value="<%= agstrTenpoTbl(1, 0) %>">
<%		End If %>
			<!-- 検索条件 -->
			<tr height="25px">
				<td nowrap colspan="3" bgcolor="<%= ORDER_TABLE_TITLE %>" align="center">
					<font color="white">検索条件</font>
				</td>
			</tr>
			<!-- 部門名 -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">部門名</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<select id="idBumon" name="selBumon" style="width:100%">
<%						Call csMakeList(agstrBumonTbl, 0, 1, -1, true, aglngBumonCnt) %>
					</select>
				</td>
			</tr>
			<!-- メニューグループ -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<select id="idMenuGroup" name="selMenuGroup" style="width:100%" onchange="">
<%						Call csMakeList(agstrMenuGroupTbl, 0, 1, 0, true, aglngMenuGroupCnt) %>
					</select>
				</td>
			</tr>
			<!-- メニュー部門 -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ部門</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<select id="idMenuBumon" name="selMenuBumon" style="width:100%">
<%						Call csMakeList(agstrMenuBumonTbl, 0, 1, 0, true, aglngMenuBumonCnt) %>
					</select>
				</td>
			</tr>
			<!-- メニュー分類1 -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ分類1</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<select id="idMenuBunrui1" name="selMenuBunrui1" style="width:100%">
<%						Call csMakeList(agstrMenuBunrui1Tbl, 0, 1, -1, true, aglngMenuBunrui1Cnt) %>
					</select>
				</td>
			</tr>
			<!-- メニュー分類2 -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ分類2</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<select id="idMenuBunrui2" name="selMenuBunrui2" style="width:100%">
<%						Call csMakeList(agstrMenuBunrui2Tbl, 0, 1, -1, true, aglngMenuBunrui2Cnt) %>
					</select>
				</td>
			</tr>
			<!-- メニューコード -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰｺｰﾄﾞ</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<input type="text" name="txtMenuCodeFrom" style="width:42%; text-align:left;" maxlength="14">
					&nbsp;～&nbsp;
					<input type="text" name="txtMenuCodeTo" style="width:42%; text-align:left;" maxlength="14">
				</td>
			</tr>
			<!-- メニュー名称 -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ名称</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					＊<input type="text" name="txtMenuName" style="width:85%; text-align:left;" maxlength="50">＊
				</td>
			</tr>
			<!-- メニュー開始日 -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ開始日</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<select id="idMenuKaishiYearFrom" name="selMenuKaishiYearFrom" style="width:55px" onchange="afChangeMenuKaishiYoubiFrom();">
						<option value="0"></option>
<%				For apIdx = CLng(agstrYear) To CLng(agstrYear) + 1 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>年
					<select id="idMenuKaishiMonthFrom" name="selMenuKaishiMonthFrom" style="width:40px" onchange="afChangeMenuKaishiYoubiFrom();">
						<option value="0"></option>
<%				For apIdx = 1 To 12 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>月
					<select id="idMenuKaishiDayFrom" name="selMenuKaishiDayFrom" style="width:40px" onchange="afChangeMenuKaishiYoubiFrom();">
						<option value="0"></option>
<%				For apIdx = 1 To 31 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>日
					<font id="idMenuKaishiYoubiFrom"></font>&nbsp;～<br>
					<select id="idMenuKaishiYearTo" name="selMenuKaishiYearTo" style="width:55px" onchange="afChangeMenuKaishiYoubiTo();">
						<option value="0"></option>
<%				For apIdx = CLng(agstrYear) To CLng(agstrYear) + 1 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>年
					<select id="idMenuKaishiMonthTo" name="selMenuKaishiMonthTo" style="width:40px" onchange="afChangeMenuKaishiYoubiTo();">
						<option value="0"></option>
<%				For apIdx = 1 To 12 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>月
					<select id="idMenuKaishiDayTo" name="selMenuKaishiDayTo" style="width:40px" onchange="afChangeMenuKaishiYoubiTo();">
						<option value="0"></option>
<%				For apIdx = 1 To 31 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>日
					<font id="idMenuKaishiYoubiTo"></font>
				</td>
			</tr>
			<!-- メニュー終了日 -->
			<tr height="25px">
				<td nowrap width="100px" bgcolor="<%= ORDER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ終了日</font>
				</td>
				<td nowrap colspan="2" bgcolor="<%= ORDER_TABLE_FIELD %>">
					<select id="idMenuSyuryoYearFrom" name="selMenuSyuryoYearFrom" style="width:55px" onchange="afChangeMenuSyuryoYoubiFrom();">
						<option value="0"></option>
<%				For apIdx = CLng(agstrYear) To CLng(agstrYear) + 1 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>年
					<select id="idMenuSyuryoMonthFrom" name="selMenuSyuryoMonthFrom" style="width:40px" onchange="afChangeMenuSyuryoYoubiFrom();">
						<option value="0"></option>
<%				For apIdx = 1 To 12 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>月
					<select id="idMenuSyuryoDayFrom" name="selMenuSyuryoDayFrom" style="width:40px" onchange="afChangeMenuSyuryoYoubiFrom();">
						<option value="0"></option>
<%				For apIdx = 1 To 31 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>日
					<font id="idMenuSyuryoYoubiFrom"></font>&nbsp;～<br>
					<select id="idMenuSyuryoYearTo" name="selMenuSyuryoYearTo" style="width:55px" onchange="afChangeMenuSyuryoYoubiTo();">
						<option value="0"></option>
<%				For apIdx = CLng(agstrYear) To CLng(agstrYear) + 1 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>年
					<select id="idMenuSyuryoMonthTo" name="selMenuSyuryoMonthTo" style="width:40px" onchange="afChangeMenuSyuryoYoubiTo();">
						<option value="0"></option>
<%				For apIdx = 1 To 12 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>月
					<select id="idMenuSyuryoDayTo" name="selMenuSyuryoDayTo" style="width:40px" onchange="afChangeMenuSyuryoYoubiTo();">
						<option value="0"></option>
<%				For apIdx = 1 To 31 %>
						<option value="<%= apIdx %>"><%= apIdx %></option>
<%				Next %>
					</select>日
					<font id="idMenuSyuryoYoubiTo"></font>
				</td>
			</tr>
			<input type="hidden" name="hidCreateTime" value="<%= Format(now(),"yyyy/mm/dd") & " " & Format(now(),"hh:nn:ss") %>">
		</table>
		</form>
	</table>
</body>
<%
End Sub
%>
</html>

<script language="javascript">
<!--//

// 表示メニューラジオボタン押下時処理
function afChangeHyoujiMenu(apValue) {
	document.frmList.rdoHyoujiMenu.value = apValue;
}
//-->
</script>

<%
Function afGetData()
'************************************************************************
'*  関数名        : Function afGetData
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件取得
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/02 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	afGetData = False

	' 業態データ取得
	if Not afGetGyotaiData Then Exit Function
	' 店舗データ取得
	if Not afGetTenpoData Then Exit Function
	' 部門データ取得
	If Not afGetBumonData Then Exit Function
	' メニューグループデータ取得
	If Not afGetMenuGroupData Then Exit Function
	' メニュー部門データ取得
	If Not afGetMenuBumonData Then Exit Function
	' メニュー分類(1,2)データ取得
	If Not afGetMenuBunruiData Then Exit Function

	afGetData = True
	Exit Function
End Function
%>

<%
Function afGetGyotaiData()
'************************************************************************
'*  関数名        : Function afGetGyotaiData
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/02 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afGetGyotaiData = False

	' クエリを作成
	xSql = "select M_業態.業態CD, 業態名称 from M_業態 "
	If Session("wk_ComType") <> "3" Then
		xSql = xSql & " left join M_店舗 on "
		xSql = xSql & " M_業態.企業CD = M_店舗.企業CD and M_業態.業態CD = M_店舗.業態CD "
	End If
	xSql = xSql & " where M_業態.企業CD = " & agstrKigyoCd
	If Session("wk_ComType") <> "3" Then
		xSql = xSql & " and M_店舗.店舗CD = " & agstrTenpoCd
	End If
	xSql = xSql & " union select 0 as 業態CD, '選択なし' as 業態名称 from M_業態 "
	xSql = xSql & " order by M_業態.業態CD "

	aglngGyotaiResult = cfMkArraySearchData(xSql, aglngGyotaiCnt, agstrGyotaiTbl, false)
	Select Case aglngGyotaiResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Call asDisplayError(2)
			Exit Function
		Case Else
			Call asDisplayError(99)
			Exit Function
	End Select

	afGetGyotaiData = True
	Exit Function
End Function
%>

<%
Function afGetTenpoData()
'************************************************************************
'*  関数名        : Function afGetTenpoData
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/02 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afGetTenpoData = False

	xSql = "select 業態CD, 店舗CD, 店舗名称 from M_店舗 "
	xSql = xSql & " where 企業CD = " & agstrKigyoCd
	If Session("wk_ComType") <> "3" Then
		xSql = xSql & " and 店舗CD = " & agstrTenpoCd
		xSql = xSql & " and 店舗区分 <> 1 "
	Else
		xSql = xSql & " and 店舗区分 = 0 "
	End If
	xSql = xSql & " union select 0 as 業態CD, 店舗CD, 店舗名称 from M_店舗 "
	xSql = xSql & " where 企業CD = " & agstrKigyoCd
	If Session("wk_ComType") <> "3" Then
		xSql = xSql & " and 店舗CD = " & agstrTenpoCd
		xSql = xSql & " and 店舗区分 <> 1 "
	Else
		xSql = xSql & " and 店舗区分 = 0 "
	End If
	xSql = xSql & " order by 業態CD, 店舗CD "

	aglngTenpoResult = cfMkArraySearchData(xSql, aglngTenpoCnt, agstrTenpoTbl, false)
	Select Case aglngTenpoResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Call asDisplayError(1)
			Exit Function
		Case Else
			Call asDisplayError(99)
			Exit Function
	End Select

	' 業態セレクトボックスと親子関係を作成
	cgstrSecondValueNm = "valPattern"
	cgstrSecondTextNm  = "txtPattern"
	cgstrSecondCountNm = "cntPattern"
	Call csMoveArray(agstrGyotaiTbl, cgintFirst)
	Call csMoveArray(agstrTenpoTbl, cgintSecond)
	Call csMakeSecondArray(aglngTenpoResult, aglngGyotaiCnt, 0, 0, 1, 2)
	Call csChgSecondListValue()

	afGetTenpoData = True
	Exit Function
End Function
%>

<%
Function afGetBumonData()
'************************************************************************
'*  関数名        : Function afGetBumonData
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/02 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afGetBumonData = False

	xSql = "select distinct 部門CD, '(' + convert(varchar, 部門CD) + ')' + 部門名称 from M_部門 "
	xSql = xSql & " where 企業CD = " & agstrKigyoCd
	If Session("wk_ComType") <> "3" Then
		xSql = xSql & " and 店舗CD = " & agstrTenpoCd
	End If
	xSql = xSql & " union select 0, '指定なし' from M_部門 "
	xSql = xSql & " order by 部門CD "

	aglngBumonResult = cfMkArraySearchData(xSql, aglngBumonCnt, agstrBumonTbl, false)
	Select Case aglngBumonResult
		Case SQL_SUCCESS, SQL_DATA_NONE
		Case Else
			Call asDisplayError(99)
			Exit Function
	End Select

	afGetBumonData = True
	Exit Function
End Function
%>

<%
Function afGetMenuGroupData()
'************************************************************************
'*  関数名        : Function afGetMenuGroupData
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/02 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afGetMenuGroupData = False

	xSql = "select distinct ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, '(' + convert(varchar, ﾒﾆｭｰｸﾞﾙｰﾌﾟCD) + ')' + ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 from M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	If Session("wk_ComType") <> "3" Then
		xSql = xSql & " left join M_店舗 on "
		xSql = xSql & " M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = M_店舗.企業CD and M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = M_店舗.業態CD "
		xSql = xSql & " where M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = " & agstrKigyoCd
		xSql = xSql & " and M_店舗.店舗CD = " & agstrTenpoCd
		xSql = xSql & " order by ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
	Else
		xSql = xSql & " where M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = " & agstrKigyoCd
		xSql = xSql & " order by ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
	End If

''	xSql = "select ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 from M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
''	xSql = xSql & " where 企業CD = " & agstrKigyoCd
''	xSql = xSql & " order by ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "

	aglngMenuGroupResult = cfMkArraySearchData(xSql, aglngMenuGroupCnt, agstrMenuGroupTbl, false)
	Select Case aglngMenuGroupResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Call asDisplayError(3)
			Exit Function
		Case Else
			Call asDisplayError(99)
			Exit Function
	End Select

	afGetMenuGroupData = True
	Exit Function
End Function
%>

<%
Function afGetMenuBumonData()
'************************************************************************
'*  関数名        : Function afGetMenuBumonData
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/02 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afGetMenuBumonData = False

	xSql = "select distinct ﾒﾆｭｰ部門CD, '(' + convert(varchar, ﾒﾆｭｰ部門CD) + ')' + ﾒﾆｭｰ部門名称 from M_ﾒﾆｭｰ部門 "
	If Session("wk_ComType") <> "3" Then
		xSql = xSql & " left join M_店舗 on "
		xSql = xSql & " M_ﾒﾆｭｰ部門.企業CD = M_店舗.企業CD and M_ﾒﾆｭｰ部門.業態CD = M_店舗.業態CD "
	End If
	xSql = xSql & " where M_ﾒﾆｭｰ部門.企業CD = " & agstrKigyoCd
	If Session("wk_ComType") <> "3" Then
		xSql = xSql & " and M_店舗.店舗CD = " & agstrTenpoCd
	End If
	xSql = xSql & " union select ﾒﾆｭｰ部門CD, '(' + convert(varchar, ﾒﾆｭｰ部門CD) + ')' + ﾒﾆｭｰ部門名称 from M_店舗ﾒﾆｭｰ部門 "
	xSql = xSql & " where 企業CD = " & agstrKigyoCd
	If Session("wk_ComType") <> "3" Then
		xSql = xSql & " and 店舗CD = " & agstrTenpoCd
	End If
	xSql = xSql & " order by ﾒﾆｭｰ部門CD "

	aglngMenuBumonResult = cfMkArraySearchData(xSql, aglngMenuBumonCnt, agstrMenuBumonTbl, false)
	Select Case aglngMenuBumonResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Call asDisplayError(4)
			Exit Function
		Case Else
			Call asDisplayError(99)
			Exit Function
	End Select

	afGetMenuBumonData = True
	Exit Function
End Function
%>

<%
Function afGetMenuBunruiData()
'************************************************************************
'*  関数名        : Function afGetMenuBunruiData
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  引数          : なし
'*  戻値          : True:正常, False:異常
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/02 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	Dim xSql

		afGetMenuBunruiData = False

	xSql = "select ﾒﾆｭｰ分類CD, ﾒﾆｭｰ分類名称 from M_ﾒﾆｭｰ分類 "
	xSql = xSql & " where 企業CD = " & agstrKigyoCd
	xSql = xSql & " and ﾒﾆｭｰ分類区分 = 1 "
	xSql = xSql & " union select 0, '指定なし' from M_メニュー分類 "
	xSql = xSql & " order by ﾒﾆｭｰ分類CD "

	aglngMenuBunrui1Result = cfMkArraySearchData(xSql, aglngMenuBunrui1Cnt, agstrMenuBunrui1Tbl, false)
	Select Case aglngMenuBunrui1Result
		Case SQL_SUCCESS, SQL_DATA_NONE
			xSql = "select ﾒﾆｭｰ分類CD, ﾒﾆｭｰ分類名称 from M_ﾒﾆｭｰ分類 "
			xSql = xSql & " where 企業CD = " & agstrKigyoCd
			xSql = xSql & " and ﾒﾆｭｰ分類区分 = 2 "
			xSql = xSql & " union select 0, '指定なし' from M_ﾒﾆｭｰ分類 "
			xSql = xSql & " order by ﾒﾆｭｰ分類CD "

			aglngMenuBunrui2Result = cfMkArraySearchData(xSql, aglngMenuBunrui2Cnt, agstrMenuBunrui2Tbl, false)
			Select Case aglngMenuBunrui2Result
				Case SQL_SUCCESS, SQL_DATA_NONE
				Case Else
					Call asDisplayError(99)
					Exit Function
			End Select
		Case Else
			Call asDisplayError(99)
			Exit Function
	End Select

	afGetMenuBunruiData = True
	Exit Function
End Function
%>

<%
Sub asDisplayError(aplngError)
'************************************************************************
'*  関数名        : Sub asDisplayError()
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面表示
'*  引数          : aplngError: エラーナンバー
'*  戻値          : なし
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/02 Rev6.8.9 新規作成 by 安倍
'************************************************************************
	Dim apstrError

	Select Case aplngError
		Case 1
			apstrError = "店舗マスタの設定内容を確認してください"
		Case 2
			apstrError = "業態マスタの設定内容を確認してください"
		Case 3
			apstrError = "メニューグループマスタの設定内容を確認してください"
		Case 4
			apstrError = "メニュー部門マスタの設定内容を確認してください"
		Case 99
			apstrError = "データベースエラー(管理者に確認してください)"
	End Select
%>
<body>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center" height="100%">
			<td nowrap align="center" width="100%">
				<font color="red"><strong><%= apstrError %><br></strong></font>
				<p></td></tr>
	</table>
</body>
</html>
<%
End Sub
%>
