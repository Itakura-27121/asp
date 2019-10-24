<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'*          　　　: 2009/06/08 Rev 9.6.8  PF2次フェーズ対応 by 北原
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//クッキー取得、ラジオボタンセット
function asjGetCookie()
{
	var xrdoSearch = csGetCookie("RdoSearch");
	if (xrdoSearch==""){xrdoSearch=2}
	frmKensaku.rdoSearch[xrdoSearch].checked = true
	frmKensaku.selSearch.value = xrdoSearch
	
	afInnerHTML(xrdoSearch);
}
//クッキー保存
function asjSetCookie()
{
	csSetCookie("RdoSearch",frmKensaku.selSearch.value);
}
//リセット処理
function afReset()
{
	frmKensaku.reset();
	var xrdoSearch = csGetCookie("RdoSearch");
	if (xrdoSearch==""){xrdoSearch=2}
	frmKensaku.rdoSearch[xrdoSearch].checked = true
	frmKensaku.selSearch.value = xrdoSearch
	afInnerHTML(xrdoSearch);
	frmKensaku.selTenpo.selected = false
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
'クッキー関数呼び出し
call csGetCookie
call csSetCookie

'変数宣言
Dim agstrJiKigyoNm				'ﾛｸﾞｲﾝ企業略称
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID
Dim agstrPrcID                  'プロシージャID（GIR270;通常 or GIR273;SVR）

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果件数

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim xstrYear					'年度
Dim xstrMonth					'月度
Dim xstrStartDate				'月度開始日
Dim xstrEndDate					'月度終了日
Dim agintTenpoKbn				'店舗区分（0:店舗 1:本部）
Dim apintFcKubun		        'FC区分
Dim apintLength		            '店舗ｺｰﾄﾞ長

Dim agstrAllTenpoCd

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/310 Rev 7.10.10 新規作成  by 田村
'************************************************************************

	
	'ログイン情報から変数に格納
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrPrcID	   = Session("PROCID")
	
	'システム日付取得
	agstrSysDate=cfSetDatetime
	
	'データベース接続
	if not cfConnectDatabase then
		'接続ｴﾗｰ
		agintError = 99
		call asErrorHTML
		exit sub
	end if

	'店舗区分取得（0:店舗 1:本部）
	if (agstrPrcID = "GIR270") then
		if Not (afGetTenpoKbn()) then
			call asErrorHTML
			exit sub
		end if
	end if

	'日付データ取得
	if Not (asGetDate()) then
		call asErrorHTML
		exit sub
	end if

	'本部またはSVRにてログイン時
	if  (agintTenpoKbn = "1") or (agstrPrcID = "GIR273")then
	'検索条件の店舗データ取得
		if Not (afGetTenpo()) then
			call asErrorHTML
			exit sub
		end if
	end if
		
	'対象日付部HTML作成
	call asMakeHizuke

	'HTML作成
	call asEditHTML
	
	'データベース接続解除
	call cfCloseDatabase
	
End Sub
%>

<%
Function asGetDate()
'************************************************************************
'*  関数名　　: Function asGetDate() 
'*  版数　　　: 001
'*  機能概要　: 対象日付の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'************************************************************************
Dim xIdx
Dim xSql 
Dim xstrTemp()
Dim xintTemp
Dim xstrTempDay
	
	asGetDate = false
	
	'決算日・月度ﾌﾗｸﾞ取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ,決算月 ,年度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xintTemp,xstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asEditHTML(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gir270")
		agintError = 99
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		call asErrorHTML
		exit function
	end select
	
	call csGetGetudo(agstrSysDate,xstrTemp(0,0),xstrTemp(1,0),xstrMonth)					'対象月度取得
	call csGetGetudoDate(xstrMonth,xstrTemp(0,0),xstrTemp(1,0),xstrStartDate,xstrEndDate)	'対象日取得
	xstrYear = cfGetNendo(xstrMonth,xstrTemp(2,0),xstrTemp(3,0))							'対象年度取得

	asGetDate = true
	
End Function
	
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'*          　: 2009/06/08 Rev 9.6.8   店舗検索ウィンドウの追加  by 北原
'************************************************************************	
	Dim xIdx
		
%>

<!--HTML本文開始-->
	<body onload="asjGetCookie();" onunload="afjWinClose();">
		<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
			<table ALIGN="center" WIDTH="470px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
				<tr height="22"  colspan="3">
					<td WIDTH="70px" bgcolor="<% = GI_TABLE_TITLE %>">
						<font color="white">検索条件</font>
					</td>
					<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
						<input type="radio" value="0" name="rdoSearch" onclick="afInnerHTML(0);selSearch.value=this.value;">年度&nbsp;
						<input type="radio" value="1" name="rdoSearch" onclick="afInnerHTML(1);selSearch.value=this.value;">月度&nbsp;
						<input type="radio" value="2" name="rdoSearch" checked onclick="afInnerHTML(2);selSearch.value=this.value;">日
						<input type="hidden" name="selSearch" value="2">			
					</td>
					<td width="100px" bgcolor="<% = GI_TABLE_FIELD %>">
						<input type="button" value="入力リセット" name="btnReset" align="center" style="HEIGHT: 20px; WIDTH: 100px" onclick="afReset();afjWinClose();" >
					</td>
				</tr>
				<tr height="50px" colspan="3">
					<td WIDTH="70px" nowrap bgcolor="<% = GI_TABLE_TITLE %>">
						<font color="white">対象期間</font>
						<input type="hidden" name="hidDate" value="<% =agstrSysDate %>">
						<input type="hidden" name="hidMonth" value="<% =xstrMonth %>">
						<input type="hidden" name="hidYear" value="<% =xstrYear%>">
					</td>
					<td colspan="2" nowrap bgcolor="<% = GI_TABLE_FIELD %>" id="idTaisyokikanField">
					</td>
				</tr>
			<% if  (agintTenpoKbn = "1") or (agstrPrcID = "GIR273")then	%>
				<tr  colspan="3">
					<td WIDTH="70px" nowrap bgcolor="<% = GI_TABLE_TITLE %>">
						<font color="white">店舗名</font>
					</td>
					<td nowrap bgcolor="<% = GI_TABLE_FIELD %>">
						<select name="selTenpo" style="width:100%" multiple size="3">
							<option selected value="NOSELECT">選択なし</option>
							<% for xIdx=0 to agvalTblCnt-1	%>
								<option  value="<%=agvalTblData(0,xIdx)%>"><%=agvalTblData(1,xIdx)%></option>
							<% next	%>
						</select>
					</td>
					<td nowrap bgcolor="<% = GI_TABLE_FIELD %>" align="center">
						<input align="center" type="button" name="btnTenpo" value="店舗検索" style="HEIGHT: 20px; WIDTH: 100px" 
						 onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=xstrStartDate%>',0,<%=apintFcKubun%>,'','undefined',<%=apintLength%>);"></td>
				</tr>
			<% else%>
				<input type="hidden" name="selTenpo" value="<% = session("wk_BrcCD") %>">
			<% end if	%>
			</table>
			<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
			<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
			<input type="hidden" name="selKigyoList" value="<%=aglngKigyoCd%>">
			<input type="hidden" name="hidAllTenpoCd" value="<%=agstrAllTenpoCd%>">
			<input type="hidden" name="hidJiKigyoNm" value="<%=agstrJiKigyoNm%>">
		</form>
	</body>
</html>
<%
	call csOpenTenpoSubWinS_multiChk	
End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: ログイン情報の店舗区分取得（0:店舗 1:本部 2:配送部門）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'************************************************************************
Dim xSql

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT M_店舗.店舗区分 FROM M_店舗" _
			 & " WHERE M_店舗.企業CD = " & aglngKigyoCd _
			 & " AND   M_店舗.店舗CD = " & aglngTenpoCd
			 
	select case cfGetSearchData(xSql,agintTenpoKbn,false)
	case SQL_NG
	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gir270")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpoKbn = true
	
End function
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
'*          　: 2009/06/08 Rev 9.6.8   閉店店舗対応・FC区分/店舗コード長追加 by 北原
'************************************************************************
Dim xSql	'SQL文
Dim xIdx
Dim xToday
Dim xTo
Dim xGatsudo
Dim xTemp
Dim xTempData()

	afGetTenpo = false
		
	'店舗マスタからデータ取得	
	select case agstrPrcID
	case "GIR270"           '通常
		xSql = "SELECT M_店舗.店舗CD, M_店舗.店舗名称 FROM M_店舗"
		xSql = xSql & " LEFT JOIN M_企業 ON M_企業.企業CD=M_店舗.企業CD"
	    xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	    xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd & " AND 店舗区分 = 0 "
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	    xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	    xSql = xSql & " ELSE '9999/99/99' END)>='" & xstrStartDate & "'"
		xSql = xSql & " ORDER BY M_店舗.店舗CD"
	case "GIR273"           'SVR
		xSql = "SELECT right('0000000' + convert(varchar,M_店舗.企業CD),8) +  right('0000' + convert(varchar,M_店舗.店舗CD),4)"
		xSql = xSql & ", CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD " 
		xSql = xSql & "   THEN M_店舗.店舗名称 "
		xSql = xSql & "   ELSE M_店舗.店舗名称 + '(' +M_企業.企業略称+')' end "
		xSql = xSql & ", CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD "
		xSql = xSql & "   THEN 0 "
		xSql = xSql & "   ELSE M_店舗.企業CD END  AS ORD企業CD " 
		xSql = xSql & ", M_企業.企業略称 " 
		xSql = xSql & " FROM M_店舗 "
		xSql = xSql & " INNER JOIN M_SVR担当店舗 "
		xSql = xSql & "   ON  M_店舗.企業CD = M_SVR担当店舗.企業CD AND "
		xSql = xSql & "       M_店舗.店舗CD = M_SVR担当店舗.店舗CD "
		xSql = xSql & " INNER JOIN M_企業 "
		xSql = xSql & "   ON  M_企業.企業CD = M_SVR担当店舗.企業CD "
	    xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	    xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " WHERE M_店舗.店舗区分 = 0 AND "
		xSql = xSql & "       M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " AND "
		xSql = xSql & "       M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") &"' "
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	    xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	    xSql = xSql & " ELSE '9999/99/99' END)>='" & xstrStartDate & "'"
		xSql = xSql & " ORDER BY ORD企業CD, M_店舗.店舗CD "
	end select
	
	select case cfMkArraySearchData(xSql,agvalTblCnt,agvalTblData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gir270")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	'全抽出店舗格納
	for xIdx = 0 to agvalTblCnt-1
		if xIdx = 0 then
			agstrAllTenpoCd = agvalTblData(0,xIdx)
		else
			agstrAllTenpoCd =  agstrAllTenpoCd &", "& agvalTblData(0,xIdx)
		end if		
	next
	
	'SV時自企業用企業略称
	if agstrPrcID="GIR273" then
		agstrJiKigyoNm = agvalTblData(3,0)
	end if
	
	'FC区分/店舗コード長のセット
	select case agstrPrcID	
	case "GIR270" 
		apintFcKubun = 0
		apintLength = 4
	case "GIR273"
		apintFcKubun = 3
		apintLength = 12
	end select
	
	afGetTenpo = true
	
End function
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
'*  更新履歴　: 2007/10/10 Rev 7.10.10 新規作成  by 田村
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

Sub asMakeHizuke()
'************************************************************************
'*  関数名    : Sub asMakeHizuke() 
'*  版数      : 001
'*  機能概要  : 日付HTML作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : 2007/10/10 Rev 7.10.10 新規作成  by 田村
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg){
var apstrHTML;
var apstrHTML_S;
var apstrHTML_E;
var apOnclick;
	if (apFlg==2) {
		apOnclick="onclick='afGetYoubi_S();afGetYoubi_E();'";
	}

//対象期間開始日付
	//年度
	if (apFlg==0){		
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		for apintIdx = cint(xstrYear) - 2 to cint(xstrYear)
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select>年度";
	}
	//月度	
	if (apFlg==1){
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		for apintIdx = cint(Datepart("yyyy",xstrMonth)) - 2 to cint(Datepart("yyyy",xstrMonth))
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select>年";
		apstrHTML_S = apstrHTML_S + "<select name='selMonth_S' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select>月度";
	}
	//日
	if (apFlg==2){
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		for apintIdx = cint(Datepart("yyyy",agstrSysDate)) - 2 to cint(Datepart("yyyy",agstrSysDate))
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select>年";
		apstrHTML_S = apstrHTML_S + "<select name='selMonth_S' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select>月";
		apstrHTML_S = apstrHTML_S + "<select name='selDay_S' size='1' onchange='afGetYoubi_S();'>";
<%		for apintIdx = 1 to 31
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select>日&nbsp;<font id='idYoubi_S'></font>";
	}
	
//対象期間終了日付(システム日付)	
	apstrHTML_E = "<select name='selYear_E' size='1' " + apOnclick + ">";
	if (apFlg==0){
<%		for apintIdx = cint(xstrYear) - 2 to cint(xstrYear)
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select>年度";
	}
	if (apFlg==1){
<%		for apintIdx = cint(Datepart("yyyy",xstrMonth)) - 2 to cint(Datepart("yyyy",xstrMonth))
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select>年";
		apstrHTML_E = apstrHTML_E + "<select name='selMonth_E' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select>月度";
	}
	if (apFlg==2){
<%		for apintIdx = cint(Datepart("yyyy",agstrSysDate)) - 2 to cint(Datepart("yyyy",agstrSysDate))
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select>年";
		apstrHTML_E = apstrHTML_E + "<select name='selMonth_E' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>			apstrHTML_E = apstrHTML_E + "</select>月";
			apstrHTML_E = apstrHTML_E + "<select name='selDay_E' size='1' onchange='afGetYoubi_E();'>";
<%			for apintIdx = 1 to 31
%>				apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%			next
%>			apstrHTML_E = apstrHTML_E + "</select>日&nbsp;<font id='idYoubi_E'></font>";
	}
	
		
	apstrHTML = apstrHTML_S + "    ～ <br>" + apstrHTML_E;
	idTaisyokikanField.innerHTML=apstrHTML;

//デフォルト値セット
	//対象期間開始日付
	if (apFlg==0){
		frmKensaku.selYear_S.value=<% = xstrYear %>;
	}
	if (apFlg==1){
		frmKensaku.selYear_S.value=<% = Datepart("yyyy",xstrMonth)%>;
		frmKensaku.selMonth_S.selectedIndex=<% = Datepart("m",xstrMonth)%>-1;
	}
	if (apFlg==2){
		frmKensaku.selYear_S.value=<% = Datepart("yyyy",xstrStartDate)%>;
		frmKensaku.selMonth_S.selectedIndex=<% = Datepart("m",xstrStartDate)%>-1;
		frmKensaku.selDay_S.selectedIndex=<% = Datepart("d",xstrStartDate)%>-1;
		afGetYoubi_S();
	}
	//対象期間終了日付(システム日付)
	if (apFlg==0){
		frmKensaku.selYear_E.value=<% = xstrYear%>;
	}
	if (apFlg==1){
		frmKensaku.selYear_E.value=<% = Datepart("yyyy",xstrMonth)%>;
		frmKensaku.selMonth_E.selectedIndex=<% = Datepart("m",xstrMonth)%>-1;
	}
	if (apFlg==2){
		frmKensaku.selYear_E.value=<% = Datepart("yyyy",agstrSysDate)%>;
		frmKensaku.selMonth_E.selectedIndex=<% = Datepart("m",agstrSysDate)%>-1;
		frmKensaku.selDay_E.selectedIndex=<% = Datepart("d",agstrSysDate)%>-1;
		afGetYoubi_E();
	}
}

//曜日名表示
function afGetYoubi_S(){
	<% csGetDayname "document.frmKensaku.selYear_S", _
					"document.frmKensaku.selMonth_S", _
					"document.frmKensaku.selDay_S","idYoubi_S" %>
	return true;
}
function afGetYoubi_E(){
	<% csGetDayname "document.frmKensaku.selYear_E", _
					"document.frmKensaku.selMonth_E", _
					"document.frmKensaku.selDay_E","idYoubi_E" %>
	return true;
}


//検索
function afNengapiChk(){
var xDate_S
var xDate_E
	
	switch (Number(frmKensaku.selSearch.value)){
		case 0:
			xDate_E = frmKensaku.selYear_E.value;
			if (frmKensaku.hidYear.value<xDate_E){
				alert("未来データの入力できません");
				return;
			}
			xDate_S = frmKensaku.selYear_S.value;
			if(xDate_S>xDate_E){
				alert("日付の範囲指定が誤っています");
				return false;
			}
			break;
		case 1:
			xDate_E = frmKensaku.selYear_E.value + '/' + frmKensaku.selMonth_E.value;
			if (frmKensaku.hidMonth.value<xDate_E){
				alert("未来データの入力できません");
				return;
			}
			xDate_S = frmKensaku.selYear_S.value + '/' + frmKensaku.selMonth_S.value;
			if(xDate_S>xDate_E){
				alert("日付の範囲指定が誤っています");
				return false;
			}
			break;
		case 2:
			//日付妥当性ﾁｪｯｸ
			<% csChkDate "frmKensaku.selYear_S","frmKensaku.selMonth_S","frmKensaku.selDay_S" %>
			<% csChkDate "frmKensaku.selYear_E","frmKensaku.selMonth_E","frmKensaku.selDay_E" %>
			//未来日付ﾁｪｯｸ		
			xDate_E = frmKensaku.selYear_E.value + '/' + frmKensaku.selMonth_E.value + '/' + frmKensaku.selDay_E.value;
			if (frmKensaku.hidDate.value<xDate_E){
				alert("未来データの入力できません");
				return;
			}
			//開始日<=終了日ﾁｪｯｸ
			<% csDatecompare "frmKensaku.selYear_S","frmKensaku.selMonth_S","frmKensaku.selDay_S","frmKensaku.selYear_E","frmKensaku.selMonth_E","frmKensaku.selDay_E" %>
			break;
		default:
	}
	return true;
}

//-->
</script>
<%
end sub
%>