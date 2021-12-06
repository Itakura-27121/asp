<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2001/03/29 Ver 001 ?A???d001?A?・?e  by ???I
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2003/10/10 Rev 3.10.24 部門対応 By 山村
'*              : 2006/06/29 Rev 6.6.29 自社仕入先表示対応 by 安倍
'*              : 2009/02/17 Ver 9.2.17 イートアンド対応 by 北原
'*              : 2010/04/06 Ver 10.4.6 SVF帳票対応 by 樋野
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No32 by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//検索画面初期時のコマンド画面、明細画面の変更処理
function afCommandRedraw()
{
	parent.fraCommand.location.href="../gsr100/command.asp";
	parent.fraMeisai.location.href="../null.asp";
}

function afSetCookie() {
	// 検索条件をCookieに保存(出力単位, 明細単位, 地区計, 総合計, 優先出力ｺｰﾄﾞ
	csSetCookie("DefaultSyuturyokutTani", parent.fraCommand.document.frmMeisai.hidTani.value);
	csSetCookie("DefaultMeisaiTani", document.frmSearch.hidBumon.value);
	csSetCookie("DefaultChikuKei", document.frmSearch.hidChiku.value);
	csSetCookie("DefaultGokei", document.frmSearch.hidGokei.value);
	csSetCookie("DefaultYusen", document.frmSearch.hidYusen.value);
}

function afGetCookie() {
	var xIdx;
	// 出力単位
	var apintTani = csGetCookie("DefaultSyuturyokutTani");
	// 明細単位
	var apintMeisai = csGetCookie("DefaultMeisaiTani");
	// 地区計
	var apintChiku = csGetCookie("DefaultChikuKei");
	// 総合計
	var apintGokei = csGetCookie("DefaultGokei");
	// 優先出力ｺｰﾄﾞ
	var apintYusen = csGetCookie("DefaultYusen");

<%	If Session("WK_COMTYPE") = "3" Then %>
		// 本部ログイン時
		// 出力単位
		if(apintTani == ""){apintTani = 0;}
		for(xIdx = 0; xIdx < document.frmSearch.radTani_T.length; xIdx++) {
			if(document.frmSearch.radTani_T[xIdx].value == apintTani) {
				document.frmSearch.radTani_T[xIdx].checked = true;
				document.frmSearch.hidTani.value = apintTani;
			}
		}
		// 明細単位
		if(apintMeisai == ""){apintMeisai = 0;}
		for(xIdx = 0; xIdx < document.frmSearch.rdoMeisai.length; xIdx++) {
			if(document.frmSearch.rdoMeisai[xIdx].value == apintMeisai) {
				document.frmSearch.rdoMeisai[xIdx].checked = true;
				document.frmSearch.hidBumon.value = apintMeisai;
			}
		}
		// 地区計
		if(apintChiku == ""){apintChiku = 0;}
		for(xIdx = 0; xIdx < document.frmSearch.rdoChiku.length; xIdx++) {
			if(document.frmSearch.rdoChiku[xIdx].value == apintChiku) {
				document.frmSearch.rdoChiku[xIdx].checked = true;
				document.frmSearch.hidChiku.value = apintChiku;
			}
		}
		if(apintTani == 1){
			idChikukei.innerText='業態計'
		}
		else{
			idChikukei.innerText='地区計'
		}
		// 総合計
		if(apintGokei == ""){apintGokei = 0;}
		for(xIdx = 0; xIdx < document.frmSearch.rdoHyouji.length; xIdx++){
			if(document.frmSearch.rdoHyouji[xIdx].value == apintGokei) {
				document.frmSearch.rdoHyouji[xIdx].checked = true;
				document.frmSearch.hidGokei.value = apintGokei;
			}
		}
		// 優先出力ｺｰﾄﾞ
		if(apintYusen == ""){apintYusen = 0;}
		for(xIdx = 0; xIdx < document.frmSearch.rdoYusen.length; xIdx++) {
			if(document.frmSearch.rdoYusen[xIdx].value == apintYusen) {
				document.frmSearch.rdoYusen[xIdx].checked = true;
				document.frmSearch.hidYusen.value = apintYusen;
			}
		}
<%	Else %>
		// 店舗ログイン時
		// 明細単位
		if(apintMeisai == ""){apintMeisai = 0;}
		for(xIdx = 0; xIdx < document.frmSearch.rdoMeisai.length; xIdx++) {
			if(document.frmSearch.rdoMeisai[xIdx].value == apintMeisai) {
				document.frmSearch.rdoMeisai[xIdx].checked = true;
				document.frmSearch.hidBumon.value = apintMeisai;
			}
		}
		// 優先出力ｺｰﾄﾞ
		if(apintYusen == ""){apintYusen = 0;}
		for(xIdx = 0; xIdx < document.frmSearch.rdoYusen.length; xIdx++) {
			if(document.frmSearch.rdoYusen[xIdx].value == apintYusen) {
				document.frmSearch.rdoYusen[xIdx].checked = true;
				document.frmSearch.hidYusen.value = apintYusen;
			}
		}
<%	End If %>

}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}
-->
</script>
</head>

<%

	Dim aglngKigyoCd			'引継企業CD
	Dim aglngTenpoCd			'引継店舗CD
	Dim agintTenpoKbn			'店舗区分（0：店舗 1:本部）
	Dim agintError				'エラー処理コード
	Dim agintBumonFlg			'部門存在ﾌﾗｸﾞ
	Dim xIndex
	Dim apstrKitenbi			'基点日	

'店舗選択用データ
	Dim agstrTenpoDataTbl()		'店舗保存配列
	Dim agstrTenpoDataCnt		'店舗保存配列・件数
	Dim agstrTenpoData			'全店舗ｺｰﾄﾞ格納文字列

	
	Call csGetCookie()
	Call csSetCookie()
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	
	'ログイン情報からユーザが店舗の場合のみ店舗CDを変数に格納
	aglngTenpoCd = Session("wk_BrcCD")
	
	'M_部門より部門データ有無チェック
	if afGet_Bumon() = false then exit sub

	'店舗種別を取得
	if Not (afGetTenpoKbn()) then
		call asErrorHTML
		exit sub
	end if
%>
	<center>
<!--	<body onload="document.frmSearch.ShiireFrom_Year.focus();afCommandRedraw();"> -->
	<body onload="document.frmSearch.ShiireFrom_Year.focus();frmCommand.submit();afGetCookie();"  onunload="afjWinClose();">
	<table height=100%>
	<tr>
	<td align="center" valign="center">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai">
		<p>
		<tr><td>
		<table width="370px" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
			
<%				call asSet_Shiire
'			if agintTenpoKbn = "1" then
			if SESSION("WK_COMTYPE") = "3" then		'本部ﾛｸﾞｲﾝ	%>
			
			<tr height="25px">
			<td width="100px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
				<font color="white">出力単位</font>
			</td>
			<td nowrap width="190px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="2">
				<input type="radio" name="radTani_T" value="0" checked onclick="idChikukei.innerText='地区計'">地区別
				<input type="radio" name="radTani_T" value="1" onclick="idChikukei.innerText='業態計'">業態別
			</td>
			<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" width="80px">
				<input type="button" value="入力リセット" style="HEIGHT:23px; WIDTH:80px" id="reset1" name="btnReset" onclick="reset();idChikukei.innerText='地区計';afGetCookie();afjWinClose();">
			</td>
				<input type="hidden" name="hidHonbu" value="1">
<%				if agintBumonFlg=1 then%>			
					<tr height="25px">
						<td width="100px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
							<font color="white">明細単位</font></td>
						<td nowrap  bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan=3>
							<input type="radio" name="rdoMeisai" value="0" checked onclick="hidBumon.value=0">店舗
							<input type="radio" name="rdoMeisai" value="1" onclick="hidBumon.value=1">部門
							<input type="radio" name="rdoMeisai" value="2" onclick="hidBumon.value=2">店舗/部門
							<input type="radio" name="rdoMeisai" value="3" onclick="hidBumon.value=3">無</td></tr>
<%				else%>
					<tr height="25px">
						<td width="100px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
							<font color="white">明細</font></td>
						<td nowrap  bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan=3>
							<input type="radio" name="rdoMeisai" value="0" checked onclick="hidBumon.value=0">有
							<input type="radio" name="rdoMeisai" value="3" onclick="hidBumon.value=3">無</td></tr>
					
<%				end if%>
				<tr height="25px">
					<td nowrap width="100px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
						<font color="white" id="idChikukei">地区計</font></td>
					<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
						<input type="radio" name="rdoChiku" value="0" checked onclick="hidChiku.value=0">有
						<input type="radio" name="rdoChiku" value="1" onclick="hidChiku.value=1">無</td>
					<td nowrap width="100px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
						<font color="white">総合計</font></td>
					<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>">
						<input type="radio" name="rdoHyouji" value="0" checked onclick="hidGokei.value=0">有
						<input type="radio" name="rdoHyouji" value="1"  onclick="hidGokei.value=1">無</td>
				</tr>
				<tr height="25px">
					<td nowrap width="100px" bgcolor="<%= PURCHASE_TABLE_TITLE %>">
						<font color="white">優先出力コード</font>
					</td>
					<td nowrap bgcolor="<%= PURCHASE_TABLE_FIELD %>" colspan="3">
						<input type="radio" name="rdoYusen" value="0" checked onclick="hidYusen.value = 0;">仕入先コード
						<input type="radio" name="rdoYusen" value="1" onclick="hidYusen.value = 1;">自社仕入先コード
					</td>
				</tr>
<%				call asSet_DataTenpo()
			else
				if agintBumonFlg=1 then%>

					<tr height="25px">
						<td width="70px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
								<font color="white">明細単位</font></td>
						<td nowrap  bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan=2>
							<input type="radio" name="rdoMeisai" value="0" checked onclick="hidBumon.value=0">店舗
							<input type="radio" name="rdoMeisai" value="1" onclick="hidBumon.value=1">部門
							<input type="radio" name="rdoMeisai" value="2" onclick="hidBumon.value=2">店舗/部門
					</tr>
<%				else%>
						<input type="hidden" name="rdoMeisai" value="0">
<%				end if%>
				
				<tr height="25px">
					<td nowrap width="100px" bgcolor="<%= PURCHASE_TABLE_TITLE %>">
						<font color="white">優先出力コード</font>
					</td>
					<td nowrap bgcolor="<%= PURCHASE_TABLE_FIELD %>" colspan="1">
						<input type="radio" name="rdoYusen" value="0" checked onclick="hidYusen.value = 0;">仕入先コード
						<input type="radio" name="rdoYusen" value="1" onclick="hidYusen.value = 1;">自社仕入先コード
					</td>
					<td  nowrap width="80px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
						<input type="button" value="入力リセット" style="HEIGHT: 23px; WIDTH: 80px" id="reset1" name="resClear" onclick="reset();afGetCookie();">
					</td>
				</tr>
				<input type="hidden" name="hidHonbu" value="0">
				<input type="hidden" name="radTani_T" value="0">
				<input type="hidden" name="rdoChiku" value="1">
				<input type="hidden" name="rdoHyouji" value="1">
				<input type="hidden" name="selDataTenpo" value="<%=Session("wk_BrcCD")%>">
			
<%			end if%>
		</table></td>
	</td>
		</tr>

		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidTani">		<!--検索画面での出力単位からvalueが設定-->
		<input type="hidden" name="hidselTenpoCnt">	<!--指定店舗数-->
		<input type="hidden" name="hidselTenpoCd" value="0">
		<input type="hidden" name="hidBumon" value="0">
		<input type="hidden" name="hidChiku" value="0">
		<input type="hidden" name="hidGokei" value="0">
		<input type="hidden" name="hidYusen" value="0">
		<input type="hidden" name="selKigyo" value="<%= aglngKigyoCd %>">
	</form>
    </td></tr></table>
    <form action="command.asp" method="post" name="frmCommand" target="fraCommand">
    <input type="hidden" name="hidIndex" value ="<%=xIndex%>">
    </form>
    </body>
    </center>
    </html>
	
<%	call csOpenTenpoSubWinS_multiChk
end sub%>


<%
Sub asSet_Shiire()
'************************************************************************
'*  関数名　　    : Sub asSet_Shiire() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の仕入日データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：システム日付
'*  更新履歴　    : 2001/03/29 Ver 001 版数を001とする  by 白石
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-5,now))	'システム年 - 5年
	aplngYear_Last = DatePart("yyyy",now)		'システム年
%>	
	<tr height="25px">
	   <td nowrap width="80px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">仕入日</font>
	   </td>
	   <td nowrap width="270px" HEIGHT="20px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan=3>
	   <%'年セット%>
			<select size="1" id="ShiireFrom_Year" name="ShiireFrom_Year" style="HEIGHT: 20px; WIDTH: 55px">
			
<%			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then		'システム年%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
<%				else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
<%				end if			
			next %>
			</select>
			年
			
	   <%'月セット%>
			<select size="1" id="ShiireFrom_Month" name="ShiireFrom_Month" style="HEIGHT: 20px; WIDTH: 40px">
<%			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",now) then	'システム月%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
<%				else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
<%				end if			
			next %>
			</select>
			月より過去一年
		</td>
	</tr>
	
	<%
end sub

Sub asSet_DataTenpo()
'************************************************************************
'*  関数名　　    : Sub asSet_DataTenpo() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の店舗データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：選択なし
'*  更新履歴　    : 2001/04/06 Ver 001 版数を001とする by 白石
'*          　    : 2009/02/19 Ver 9.2.19 閉店店舗対応 by 北原
'*          　    : 2010/04/06 Ver 10.4.6 SVF帳票対応  by 樋野
'************************************************************************
	Dim Idx
	Dim xIdx
	Dim agintResultFlg		'検索結果フラグ
	Dim xTo
	Dim xToday
	Dim xGatsudo
	Dim xTemp
	Dim xTempData()
	
	'本日月度の最終日取得(決算日より求める)
	xToday = format(cfSetdatetime(),"yyyy/mm/dd")			'日付取得
	
	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & Session("wk_ComCD")
	select case cfMkArraySearchData(xStr,xTemp,xTempData,True)
	case SQL_NG
	'エラー
		agintError = 99
		call asErrorHTML()
		call csOutputLogTxt(err.number, "asSet_DataTenpo(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gsr100")
		exit sub
	end select

	call csGetGetudo(xToday,xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),apstrKitenbi,xTo)
	
	'店舗配列取得
	Select Case cfGetTenpo(aglngKigyoCd, apstrKitenbi, "", agstrTenpoDataCnt, agstrTenpoDataTbl, true)
		Case SQL_NG
			agintError = 99
			call asErrorHTML()
			Call csOutputLogTxt(err.number,"afGetTenpo(kensaku.asp):店舗配列取得エラー" & err.Description & ")", "Error", "gsr100")
			Exit Sub
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 99
			Exit Sub
	End Select
	
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	agstrTenpoData = ""
	For xIdx = 0 To UBound(agstrTenpoDataTbl,2)
		If agstrTenpoData <> "" Then
			agstrTenpoData = agstrTenpoData + ","
		End If
		agstrTenpoData = agstrTenpoData & agstrTenpoDataTbl(0,xIdx)
	Next
    xIndex = ubound(agstrTenpoDataTbl,2)		

%>	
	<tr height="25px">
	   <td nowrap width="80px" height="50px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">店舗名</font>
	   </td>
	   <td nowrap width="270px" HEIGHT="50px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan=2>
			<select size="3" multiple id="selDataTenpo" name="selDataTenpo" style="WIDTH: 100%">
				<option value="NOSELECT" selected>選択なし</option>
				<% for xIdx=0 to agstrTenpoDataCnt-1 %>
					<option value="<%= agstrTenpoDataTbl(0,xIdx) %>"><% = agstrTenpoDataTbl(1,xIdx) %></option>
				<% next %>
			</select>
		</td>
		<td nowrap HEIGHT="50px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
			<input type="button" name="btnTenpo" value="店舗検索" style="HEIGHT:22px; WIDTH:80px;" onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmSearch.selDataTenpo',<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',9,0);">
  	   </td>
	</tr>
	<input type="hidden" name="hidselTenpoCd" value="NOSELECT">
	</td>
	<%for xIdx=0 to agstrTenpoDataCnt-1 %>
		<input type="hidden" name="hidselTenpoCd" value="<%= agstrTenpoDataTbl(0,Idx)%>">
	<% next %>
<% 
'' del-sta 2006/07/05 by Abe
'''	ログ出力
''	call csInsLog(0,xStr,aglntTenpoCnt,ERR.NUMBER,ERR.DESCRIPTION,True)
'' del-end 2006/07/05 by Abe

end sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/23 Ver 001 版数を001とする  by 白石
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	xStr = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(xStr,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr100")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpoKbn = true
	
End function

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/23 Ver 001 版数を001とする  by 白石
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
function afGet_Bumon()
'************************************************************************
'*  関数名　　	 : function afGet_Bumon() 
'*  版数　　　	 : 001
'*  機能概要　	 : 部門取得
'*  引数　　　	 : 無し
'*  戻り値　　	 : 無し
'*  備考　　　	 :
'*  更新履歴　    : 2003/10/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 
Dim xTemp
Dim xResult

	afGet_Bumon = false
	
	'M_部門を取得
	'SQL文	
	xSql = "Select 部門CD from M_部門 "
	xSql = xSql & " LEFT JOIN M_店舗 ON M_部門.企業CD=M_店舗.企業CD AND M_部門.店舗CD=M_店舗.店舗CD "
	xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
	
	'検索データの取得
	xResult = cfGetSearchData(xSql,xTemp,True)
			 
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintBumonFlg=0
	case SQL_NG
	'Dbエラー時処理
		agintError=99
		call asErrorHTML()
		call csOutputLogTxt(err.number, "afGet_Bumon(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr100")
		exit function
	case else
		agintBumonFlg=1
	end select	
	
	afGet_Bumon = true
	
end function
%>
