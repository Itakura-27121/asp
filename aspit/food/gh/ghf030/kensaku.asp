<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 引継ぎ情報画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/01 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2005/05/18 Ver 002 部門／科目対応  by toho大森
'*				  : 2011/04/27 Ver 11.4.27 検索条件「ﾒﾆｭｰ分類1・2」の追加 by 高木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>
<script Language="JavaScript">

//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.selKensu.value=jchkNo;	
}
//-->
</script>

<%
'変数宣言
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'店舗コード
Dim aglngTenpoNm						'店舗名称

Dim aglngBumonCd						'部門コード → 追加
Dim aglngBumonNm						'部門名称   → 追加
Dim aglngKamokuCd						'科目コード → 追加
Dim aglngKamokuNm						'科目名称   → 追加

Dim apintMenuBunruiHacchuKbn	'--- ﾒﾆｭｰ分類発注区分
Dim apstrSelMenuBunrui1Cd		'--- 引継ﾒﾆｭｰ分類1CD
Dim apstrSelMenuBunrui2Cd		'--- 引継ﾒﾆｭｰ分類2CD

'--- ﾒﾆｭｰ分類1選択用配列/件数
Dim aparrMenuBunrui1DataTbl()
Dim apintMenuBunrui1DataCnt
'--- ﾒﾆｭｰ分類2選択用配列/件数
Dim aparrMenuBunrui2DataTbl()
Dim apintMenuBunrui2DataCnt

'項目追加：週間発注入力(メニュー計算)用
Dim apstrHacchuKubun
Dim apstrTenpoHonbuFlg
Dim apintChangeYoubi
Dim apintBaseYoubi
Dim apstrSyokiHyoji

Dim aglngHBunruiCd						'--- 発注分類

Dim agstrHacchuDay						'発注日
Dim agstrUriageDay						'売上日
Dim agstrHacchuDayNm					'発注日曜日
Dim agstrUriageDayNm					'売上日曜日
Dim agintError							'エラー処理コード

Dim agstrTargetMstCd					'--- マスタ取得エラー対象番号

	call csGetCookie
	call csSetCookie
		
call asMain()
%>

<%
Sub asMain

Dim xIdx

	'表示データ取得
	aglngKigyoCd		= Session("wk_ComCD")			'所属企業コード
	agstrHacchuDay		= Request("hidHacchuDay")		'発注日
	aglngTenpoCd		= Request("hidTenpoCd")			'店舗コード

	aglngBumonCd		= Request("hidBumonCd")			'部門コード → 追加
	aglngKamokuCd		= Request("hidKamoku")			'科目コード → 追加
	
	'項目追加：週間発注入力(メニュー計算)用
	apstrHacchuKubun	= Request("hidZensyuRiyou")
	apstrTenpoHonbuFlg	= Request("hidTenpoHonbuFlg")
	apintChangeYoubi	= Request("hidChangeYoubi")
	apintBaseYoubi		= Request("hidBaseYoubi")
	apstrSyokiHyoji		= Request("hidSyokiHyoji")
	
	aglngHBunruiCd		= Request("hidHBunruiCd")		'--- 発注分類
	

	'引継ぎデータ取得チェック
	if agstrHacchuDay = "" or Isnull(agstrHacchuDay) then
		agintError = 96
		call asErrorHTML
		exit sub
	end if
	if aglngTenpoCd = "" or Isnull(aglngTenpoCd) then
		agintError = 96
		call asErrorHTML
		exit sub
	end if
	
	'店舗名取得
	xStr = "SELECT 店舗名称 FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
	select case cfGetSearchData(xStr,aglngTenpoNm,True)
	case SQL_DATA_NONE
	'データ存在なし
		agintError = 98
		agstrTargetMstCd = 1
		call asErrorHTML
		exit sub
	case SQL_NG
	'エラー
		agintError = 99
		call asErrorHTML
		exit sub
	end select	
	
	'部門名取得 → 追加
	if aglngBumonCd <> 0 then
		xStr = "SELECT 部門名称 FROM M_部門 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
		xStr = xStr & " AND 部門CD = " & aglngBumonCd
		select case cfGetSearchData(xStr,aglngBumonNm,True)
		case SQL_DATA_NONE
		'データ存在なし
			agintError = 98
			agstrTargetMstCd = 2
			call asErrorHTML
			exit sub
		case SQL_NG
		'エラー
			agintError = 99
			call asErrorHTML
			exit sub
		end select	
	else
		aglngBumonNm = "　"
	end if
	
	'科目名取得 → 追加
	if aglngKamokuCd <> 0 then
		xStr = "SELECT 科目名称 FROM M_科目 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 科目CD = " & aglngKamokuCd
		select case cfGetSearchData(xStr,aglngKamokuNm,True)
		case SQL_DATA_NONE
		'データ存在なし
			agintError = 98
			agstrTargetMstCd = 3
			call asErrorHTML
			exit sub
		case SQL_NG
		'エラー
			agintError = 99
			call asErrorHTML
			exit sub
		end select	
	else
		aglngKamokuNm = "　"
	end if
	
	'--- ﾒﾆｭｰ分類発注区分を取得
	If Not afGetMenuBunruiHacchuKbn() then
		call asErrorHTML
		Exit Sub
	End If
	
	'ﾒﾆｭｰ分類マスタを検索し、データを配列に格納（ﾒﾆｭｰ分類1・2）
	For xIdx = 1 to 2
		If Not afGetMenuBunrui(xIdx) Then
			call asErrorHTML
			Exit Sub
		End If
	Next

	'売上日取得
	agstrUriageDay = dateadd("d",1,agstrHacchuDay)
	'曜日名取得
	agstrHacchuDayNm = weekdayname(weekday(agstrHacchuDay),True)
	agstrUriageDayNm = weekdayname(weekday(agstrUriageDay),True)
	
	'HTML作成
	call asMakeHTML
End Sub
%>

<%
Function afGetMenuBunruiHacchuKbn()
'************************************************************************
'*  関数名　　: Function afGetMenuBunruiHacchuKbn()
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ分類別発注区分の設定を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2011/04/27 Ver 001 版数を001とする  by 高木
'************************************************************************
Dim xSql
Dim xFlg
	
	afGetMenuBunruiHacchuKbn = False
	
	'SQL作成
	xSql = ""
	xSql = xSql		& "SELECT ﾒﾆｭｰ分類別発注区分"
	xSql = xSql		&  " FROM M_発注入力項目設定"
	xSql = xSql		& " WHERE 企業CD = " & aglngKigyoCd

	'SQL実行
	xFlg = cfGetSearchData(xSql,apintMenuBunruiHacchuKbn,True)
	select case xFlg
		Case SQL_NG
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
''			agintError = 98
''			Exit Function
			apintMenuBunruiHacchuKbn = "0"
	end select
		
	afGetMenuBunruiHacchuKbn = True
	
End Function
%>


<%
Function afGetMenuBunrui(xKbn)
'************************************************************************
'*  関数名　　: Function afGetMenuBunrui()
'*  版数　　　: 001
'*  機能概要　: 検索条件部のメニュー分類名データセット
'*  引数　　　: xKbn:ﾒﾆｭｰ分類区分
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2011/04/27 Ver 001 版数を001とする  by 高木
'************************************************************************
Dim xSql
Dim xArray()
Dim xCnt
	
	afGetMenuBunrui = False
	
	'SQL作成
	xSql = ""
	xSql = xSql		& "SELECT ﾒﾆｭｰ分類CD"
	xSql = xSql		&     " , ﾒﾆｭｰ分類名称"
	xSql = xSql		&  " FROM M_ﾒﾆｭｰ分類"
	xSql = xSql		& " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql		&   " AND ﾒﾆｭｰ分類区分 = " & xKbn
	xSql = xSql		& " ORDER BY ﾒﾆｭｰ分類CD"
	
	'SQL実行
	If xKbn = "1" then
		Select Case cfMkArraySearchData(xSql, apintMenuBunrui1DataCnt, aparrMenuBunrui1DataTbl, True)
			Case SQL_NG
				agintError = 99
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				'--- ﾒﾆｭｰ分類別発注を行う場合、ﾒﾆｭｰ分類1の設定がなければｴﾗｰ
				if apintMenuBunruiHacchuKbn = "1" then
					agintError = 98
					agstrTargetMstCd = 4
					Exit Function
				else
					apintMenuBunrui1DataCnt = "0"
				end if
		End Select
	Else
		Select Case cfMkArraySearchData(xSql, apintMenuBunrui2DataCnt, aparrMenuBunrui2DataTbl, True)
			Case SQL_NG
				agintError = 99
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
''				agintError = 98
''				Exit Function
				apintMenuBunrui2DataCnt = "0"
		End Select
	End If
			
	afGetMenuBunrui = True
	
End Function
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2005/05/18 Ver 002 部門／科目対応  by toho大森
'*			  : 2011/04/27 Ver 11.4.27 検索条件「ﾒﾆｭｰ分類1・2」の追加 by 高木
'************************************************************************

Dim xListFlg	'--- ﾒﾆｭｰ分類1のﾘｽﾄに"選択なし"を表示するかの判断ﾌﾗｸﾞ

%>
<!--HTML本文開始-->
<body onload="asSetKensu();frmKensaku.submit();" onunload="ajCloseWin();">

	<TABLE WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<TR  HEIGHT="100%">
		<TD WIDTH="100%">
			<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai">
			<!--情報-->
			<table WIDTH="380px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="22px">
				<td width="80px" align="left" bgcolor="<% = ORDER_TABLE_TITLE %>"><font color="white">表示件数</font></td>
				<td align="left" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
					<select size="1" id="selKensu" name="selKensu" style="HEIGHT: 22px; WIDTH: 50x" onchange="asSetDispCnt(this.value)">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
					<option value="50">50</option>
					<option value="100">100</option>
					</select><font color="black">件</font>
				</td></tr>
			<tr height="22px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="80px" nowrap>
					<font color="white">発注想定日</font></td>
				<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
					<% = left(agstrHacchuDay,4) & "年" & mid(agstrHacchuDay,6,2) & "月" & right(agstrHacchuDay,2) & "日" %>(<% = agstrHacchuDayNm %>)</td></tr>
			<tr height="22px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
					<font color="white">売上日</font></td>
				<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
					<% = left(agstrUriageDay,4) & "年" & mid(agstrUriageDay,6,2) & "月" & right(agstrUriageDay,2) & "日" %>(<% = agstrUriageDayNm %>)</td></tr>
			<tr height="22px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
					<font color="white">店舗名</font></td>
				<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
					<% = aglngTenpoNm %></td></tr>
			<% '部門／科目追加 %>
			<tr height="22px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
					<font color="white">部門名</font></td>
				<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
					<% = aglngBumonNm %></td></tr>
			<tr height="22px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
					<font color="white">科目名</font></td>
				<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
					<font color="red"><b><% = aglngKamokuNm %></b></font></td></tr>
			<!--■ﾒﾆｭｰ分類1-->
			<tr height="22px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
					<font color="white">メニュー分類1</font></td>
				<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
					<select size="1" name="hidMenuBunrui1" style="WIDTH:100%" align="left">
					  <%
						'--- ﾒﾆｭｰ分類別発注区分によるﾘｽﾄ項目の違い（区分=1:"選択なし"を表示しない）
						If apintMenuBunruiHacchuKbn = "1" Then
							xListFlg = False
						Else
							xListFlg = True
						End If
						
						Call csMakeList(aparrMenuBunrui1DataTbl, 0, 1, apstrSelMenuBunrui1Cd, xListFlg, apintMenuBunrui1DataCnt)
					  %>	
					</select>
				</td>
			</tr>
			<!--■ﾒﾆｭｰ分類2-->
			<tr height="22px">
				<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
					<font color="white">メニュー分類2</font></td>
				<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
					<select size="1" name="hidMenuBunrui2" style="WIDTH:100%" align="left" >
						<%
						Call csMakeList(aparrMenuBunrui2DataTbl, 0, 1, apstrSelMenuBunrui2Cd, True, apintMenuBunrui2DataCnt)
						%>	
					</select>
				</td>
			</tr>
			</table>
				<input type="hidden" name="hidTenpoCd" value="<% = Request("hidTenpoCd") %>">
				<input type="hidden" name="hidBumonCd" value="<% = Request("hidBumonCd") %>">
				<input type="hidden" name="hidKamoku" value="<% = Request("hidKamoku") %>">
				<input type="hidden" name="hidHacchuDay" value="<% = Request("hidHacchuDay") %>">
				<input type="hidden" name="hidWkTime" value="<% = Request("hidWkTime") %>">
				
				<input type="hidden" name="hidMenuBunruiHacchuKbn" value="<% = apintMenuBunruiHacchuKbn %>">	<!-- ﾒﾆｭｰ分類別発注区分 -->
				<input type="hidden" name="hidHBumonCd" value="<% = Request("hidHBumonCd") %>">					<!-- 発注分類追加(発注条件設定から) -->
			</form>
			
			</TD></TR>
	</TABLE>
	
</body>
<SCRIPT Language="JavaScript">
<!--
//週間発注入力(メニュー計算)の起動 → 追加
var PrevWin;
function ajPopInput()
{
	ajCloseWin();

	x = (screen.width  - 970) / 2;
	y = (screen.height - 600) / 2;

	PrevWin = window.open("../ghf210/default.asp" + 
			"?hidHacchuDay=<% = agstrHacchuDay %>&hidTenpoCd=<% = aglngTenpoCd %>" + 
			"&hidTenpoNm=<% = aglngTenpoNm %>&hidBumonCd=<%= aglngBumonCd %>" + 
			"&hidHBunruiCd=<% = aglngHBunruiCd %>" +	//--- 発注分類追加
			"&hidKamoku=<%= aglngKamokuCd %>&hidZensyuRiyou=<%= apstrHacchuKubun %>" + 
			"&hidTenpoHonbuFlg=<%= apstrTenpoHonbuFlg %>&hidChangeYoubi=<%= apintChangeYoubi %>" + 
			"&hidBaseYoubi=<%= apintBaseYoubi %>&hidSyokiHyoji=<%= apstrSyokiHyoji %>",
			"InputWin","width=970,height=600,left=" + x + ",top=" + y + ",toolbar=no,menubar=no," +
			"scrollbars=no,status,locationbar=no,resizable=yes");
}
function ajPopPrev()
{
	ajCloseWin();

	x = (screen.width  - 800) / 2;
	y = (screen.height - 600) / 2;

	//---ﾒﾆｭｰ分類1
	var xSelIdx = document.frmKensaku.hidMenuBunrui1.selectedIndex
	var xMenuBunrui1Cd = document.frmKensaku.hidMenuBunrui1.options[xSelIdx].value
	//---ﾒﾆｭｰ分類2
	var xSelIdx = document.frmKensaku.hidMenuBunrui2.selectedIndex
	var xMenuBunrui2Cd = document.frmKensaku.hidMenuBunrui2.options[xSelIdx].value

	PrevWin = window.open("../ghr200/default.asp?hidPhase=1" + 
			"&hidHacchuDay=<% = agstrHacchuDay %>&hidTenpoCd=<% = aglngTenpoCd %>" + 
			"&hidBumonCd=<%= aglngBumonCd %>&hidKamoku=<%= aglngKamokuCd %>" + 
			"&hidMenuBunruiHacchuKbn=<%= apintMenuBunruiHacchuKbn %>" +
			"&hidMenuBunrui1=" + xMenuBunrui1Cd + "&hidMenuBunrui2=" + xMenuBunrui2Cd , +
			"PrevWin","width=800,height=600,left=" + x + ",top=" + y + ",toolbar=no,menubar=no," +
			"scrollbars=no,statusbar=no,locationbar=no,resizable=yes");
}
function ajCloseWin(){
	if (PrevWin==null){
		return true;}
	PrevWin.close();
}

history.forward();	//ブラウザの戻るボタンを無効化
//-->
</SCRIPT>
</html>
<%
End Sub
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = agintError %>&targetMstCd=<% = agstrTargetMstCd %>";
}
-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>