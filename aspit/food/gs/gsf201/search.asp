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
'*  ファイル名　  : search.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2008/02/18 Rev 8.2.19 新規作成 by 安倍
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

function afChangeSelKigyo() {
	csChgSecondListValue(frmSearch.selTenpo, frmSearch.selKigyo.selectedIndex, null, true, true, valTenpo, txtTenpo, cntTenpo);
	csChgSecondListValue(frmSearch.selKamoku, frmSearch.selKigyo.selectedIndex, null, true, true, valKamoku, txtKamoku, cntKamoku);
}
function afReset(){
	frmSearch.selKigyo.selectedIndex = 'NOSELECT'
	csChgSecondListValue(frmSearch.selTenpo, 0, null, true, true, valTenpo, txtTenpo, cntTenpo);
	csChgSecondListValue(frmSearch.selKamoku, 0, null, true, true, valKamoku, txtKamoku, cntKamoku);
	afInnerHTML(frmSearch.hidKikanFlg.value);
}
//-->
</script>

</head>

<%

'変数宣言
Dim agstrJiKigyoNm				'ﾛｸﾞｲﾝ企業略称
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID
Dim agintComType				'(0:共通,1:管理者,2:業者,3:企業本部,4:店舗,5:SVR)
Dim agstrKigyoResult			'企業ﾃﾞｰﾀ結果
Dim agKigyoTotal				'企業ﾃﾞｰﾀ総数
Dim agKigyoTblData()			'企業ﾃﾞｰﾀ配列
Dim agstrTenpoResult			'店舗ﾃﾞｰﾀ結果
Dim agTenpoTotal				'店舗ﾃﾞｰﾀ総数
Dim agTenpoTblData()			'店舗ﾃﾞｰﾀ配列
Dim agstrKamokuResult			'科目ﾃﾞｰﾀ結果
Dim agKamokuTotal				'科目データ総数
Dim agKamokuTblData()			'科目データ配列
Dim agstrPrcID                  'プロシージャID（GSF200;通常 or GSF203;SVR）
Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果件数
Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim xstrYear					'年度
Dim xstrMonth					'月度
Dim xstrStartDate				'月度開始日
Dim xstrEndDate					'月度終了日
Dim agintTenpoKbn				'店舗区分（0:店舗 1:本部）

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
'*  更新履歴  : 2008/02/18 Rev 8.2.19 新規作成 by 安倍
'************************************************************************
	'セッションチェック
	if not cfSessionChk then exit sub

	'ログイン情報から変数に格納
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrPrcID	   = Session("PROCID")
	agintComType   = Session("wk_ComType")

	'システム日付取得
	agstrSysDate=cfSetDatetime

	if Not afGetKigyo() Then
		Exit Sub
	End If

	'店舗ﾃﾞｰﾀ取得
	if not (afGetTenpo()) then
		exit sub
	end if	

	' 科目データ取得
	If Not afGetKamoku() Then
		Exit Sub
	End If

	'日付データ取得
	if not (afGetGatudo()) then
		exit sub
	end if
					
	'対象日付部HTML作成
	call asTaisyoKikanSet

	'HTML作成
	call asEditHTML
End Sub
%>

<%
	
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/02/18 Rev 8.2.19 新規作成 by 安倍
'************************************************************************	
	Dim xIdx
	Dim xColSpan

	' 企業(R) - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm = "valTenpo"
	cgstrSecondTextNm  = "txtTenpo"
	cgstrSecondCountNm = "cntTenpo"
	Call csMoveArray(agKigyoTblData, cgintFirst)
	Call csMoveArray(agTenpoTblData, cgintSecond)
	Call csMakeSecondArray(agstrTenpoResult, agKigyoTotal, 2, 3, 1, 2)
	' 企業(R) - 科目セレクトボックスの関連を作成
	cgstrSecondValueNm = "valKamoku"
	cgstrSecondTextNm  = "txtKamoku"
	cgstrSecondCountNm = "cntKamoku"
	Call csMoveArray(agKigyoTblData, cgintFirst)
	Call csMoveArray(agKamokuTblData, cgintSecond)
	Call csMakeSecondArray(agstrKamokuResult, agKigyoTotal, 2, 3, 1, 2)

	Call csChgSecondListValue
%>
<!--HTML本文開始-->
	<body onload="afInnerHTML(0);parent.fraKensaku.location='../gsf200/kensaku.asp';">
		<form action="search.asp" method="POST" name="frmSearch" onsubmit="return false" target="fraSearch">
			<table ALIGN="center" WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = PURCHASE_TABLE_BORDERCOLOR %>"BORDERCOLORDARK="<% = PURCHASE_TABLE_BORDERCOLORDARK %>"BORDERCOLORLIGHT="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
				<colgroup width="10%"></colgroup>
				<colgroup width="38%"></colgroup>
				<colgroup width="10%"></colgroup>
				<colgroup width="38%"></colgroup>
				<colgroup width="4%"></colgroup>
				<tr>
					<td NOWRAP height="25px" align="center" bgcolor="<% = PURCHASE_TABLE_TITLE %>" colspan="5">
						<table width="100%" CELLSPACING="0" CELLPADDING="0">
							<tr>
								<td width="*" align="center">
									<font color="white">検索条件</font>						
								</td>
								<td width="80px" NOWRAP height="25px" align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" >
									<input type="button" align="right" value="入力リセット" style="HEIGHT: 20px; WIDTH: 80px" id="reset1" name="reset1" onclick="afReset();" >
								</td>
							</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td align="left" bgcolor="<%=PURCHASE_TABLE_TITLE%>">
						<font color="white">企業名(R)</font>
					</td>
					<td align="left" colspan="3" bgcolor="<%=PURCHASE_TABLE_FIELD%>">
						<select name="selKigyo" style="width:60%" onchange="afChangeSelKigyo();">
							<option value="NOSELECT" selected>選択なし</option>
<%					For xIdx = 0 To agKigyoTotal -1 %>
							<option value="<%=agKigyoTblData(0, xIdx)%>"><%=agKigyoTblData(1, xIdx)%></option>
<%					Next %>
						</select>
					</td>
				</tr>
				<tr height="68px">
					<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" >
						<font color="white">店舗名</font>
					</td>
					<td  align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
						<select name="selTenpo" size="7" multiple style="width:100%;height:100%;">
							<option value="NOSELECT" selected>選択なし</option>
						</select>
					</td>
<%					xColSpan = 1 %>
					<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>"  >
						<font color="white">科目名</font>
					</td>
					<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="<%=xColSpan%>" >
						<select name="selKamoku" size="3" multiple style="width:100%;height:100%;">
							<option value="NOSELECT" selected>選択なし</option>
						</select>
					</td>
				</tr>
				<tr height="25px">
					<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" >
						<font color="white">対象期間</font>
					</td>
					<td colspan="4" id="TaisyoKikan" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					</td>
				</tr>
				<input type="hidden" name="hidKikanFlg" value="0">
			</table>
		</form>
	</body>
</html>
<%	
End Sub
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　	: afGetKigyo() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: FCｼﾞｰ企業を検索
'*  更新履歴 	: 2008/03/11 Rev 8.2.19 新規作成 by 安倍
'************************************************************************
	Dim xStr 
	Dim xIdx

	afGetKigyo = false	'戻値初期化

	'SQL文作成
	xStr = "SELECT M_企業.企業CD,'(自企業)', 0,M_企業.企業略称 FROM M_企業" 
	xStr = xStr & " WHERE M_企業.企業CD = " & aglngKigyoCd
	xStr = xStr & " UNION "
	xStr = xStr & " SELECT M_企業.企業CD, M_企業.企業略称, M_企業.企業CD, M_企業.企業略称 FROM M_企業"
	xStr = xStr & " INNER JOIN "
	xStr = xStr & " (SELECT M_店舗.企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
	xStr = xStr & " ON M_企業.企業CD=FC_店舗.企業CD "
	xStr = xStr & " GROUP BY M_企業.企業CD,M_企業.企業略称 "
	xStr = xStr & " ORDER BY 3" 

	'検索データの取得
	agstrKigyoResult = cfMkArraySearchData(xStr,agKigyoTotal,agKigyoTblData,true)
	Select Case agstrKigyoResult
		case SQL_NG
			'Dbエラー時処理
			call csOutputLogTxt(err.number, "afGetKigyo(search.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			agintError = 99
			call asErrorHTML
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 2
			call asErrorHTML
			exit function
	end select
	
	afGetKigyo = true	'戻値セット

end function
%>
<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/02/18 Rev 8.2.19 新規作成 by 安倍
'************************************************************************
Dim xStr	'SQL文
Dim xIdx

	afGetTenpo = false

	'店舗マスタからデータ取得
	xStr = "select 企業CD, 店舗CD,店舗名称, 0 from M_店舗 "
	xStr = xStr & " where 企業CD=" & aglngKigyoCd
	xStr = xStr & " union select 企業CD, 店舗CD, 店舗名称, 企業CD from M_店舗 "
	xStr = xStr & " where FCｵｰﾅｰ企業CD = " & aglngKigyoCd 
	xStr = xStr & " order by 4, 2 "

	agstrTenpoResult = cfMkArraySearchData(xStr,agTenpoTotal,agTenpoTblData,True)
	Select Case agstrTenpoResult
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			agintError = 99
			Call asErrorHTML
			Exit Function
		Case SQL_DATA_NONE
			'検索データ無し
			agintError = 5
			Call asErrorHTML
			exit Function
		Case SQL_SUCCESS
	End Select
	
	afGetTenpo = True
End Function
%>
<%
function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/02/18 Rev 8.2.19 新規作成 by 安倍
'************************************************************************
	afGetKamoku = False

	'科目マスタからデータ取得
	xStr = "select 企業CD, 科目CD, 科目名称, 0 from M_科目 "
	xStr = xStr & " where 企業CD=" & aglngKigyoCd & " and 集計区分 = 0 "
	xStr = xStr & " union select M_店舗.企業CD, M_科目.科目CD, M_科目.科目名称, M_店舗.企業CD "
	xStr = xStr & " from M_店舗 inner join M_科目 on "
	xStr = xStr & " M_店舗.企業CD = M_科目.企業CD "
	xStr = xStr & " where FCｵｰﾅｰ企業CD = " & aglngKigyoCd & " and 集計区分 = 0 "
	xStr = xStr & " order by 4, 2 "

	agstrKamokuResult = cfMkArraySearchData(xStr,agKamokuTotal,agKamokuTblData,True)
	Select Case agstrKamokuResult
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "afGetKamoku(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			agintError = 99
			Call asErrorHTML
			Exit Function
		Case SQL_DATA_NONE
			'検索データ無し
			agintError = 5
			Call asErrorHTML
			exit Function
		Case SQL_SUCCESS
	End Select

	afGetKamoku = True
	Exit Function
End Function
%>

<%
function afGetGatudo()
'************************************************************************
'*  関数名　　: function afGetGatudo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の月度取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/02/18 Rev 8.2.19 新規作成 by 安倍
'************************************************************************
Dim xIdx
Dim xStr 
Dim xstrTemp()
Dim xintTemp
Dim xstrTempDay
	
	afGetGatudo = false
	
	'決算日・月度ﾌﾗｸﾞ取得
	xStr = "SELECT 決算日,月度ﾌﾗｸﾞ,決算月 ,年度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,xintTemp,xstrTemp,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetGatudo(search.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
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

	afGetGatudo = true
	

end function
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
'*  更新履歴  : 2008/02/18 Rev 8.2.19 新規作成 by 安倍
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gsf200/error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub

Sub asTaisyoKikanSet()
'************************************************************************
'*  関数名    : Sub asTaisyoKikanSet() 
'*  版数      : 001
'*  機能概要  : 日付HTML作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : 2008/02/18 Rev 8.2.19 新規作成 by 安倍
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


//対象期間開始日付
	//月度	
	if (apFlg==1){
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		For apintIdx = cint(Datepart("yyyy",xstrMonth)) - 2 to cint(Datepart("yyyy",xstrMonth)) %>
			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		Next %>
		apstrHTML_S = apstrHTML_S + "</select> 年 ";
		apstrHTML_S = apstrHTML_S + "<select name='selMonth_S' size='1' " + apOnclick + ">";
<%		For apintIdx = 1 To 12 %>
			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		Next %>
		apstrHTML_S = apstrHTML_S + "</select> 月度 ";
	}
	//日
	if (apFlg==0){
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		For apintIdx = cint(Datepart("yyyy",agstrSysDate)) - 2 to cint(Datepart("yyyy",agstrSysDate)) %>
			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		Next %>
		apstrHTML_S = apstrHTML_S + "</select> 年 ";
		apstrHTML_S = apstrHTML_S + "<select name='selMonth_S' size='1' " + apOnclick + ">";
<%		For apintIdx = 1 to 12 %>
			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		Next %>
		apstrHTML_S = apstrHTML_S + "</select> 月 ";
		apstrHTML_S = apstrHTML_S + "<select name='selDay_S' size='1'>";
<%		For apintIdx = 1 to 31 %>
			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		Next %>
		apstrHTML_S = apstrHTML_S + "</select> 日 &nbsp;";
	}
	
//対象期間終了日付(システム日付)	
	apstrHTML_E = "<select name='selYear_E' size='1' " + apOnclick + ">";
	if (apFlg==1){
<%		For apintIdx = cint(Datepart("yyyy",xstrMonth)) - 2 to cint(Datepart("yyyy",xstrMonth)) %>
			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		Next %>
		apstrHTML_E = apstrHTML_E + "</select> 年 ";
		apstrHTML_E = apstrHTML_E + "<select name='selMonth_E' size='1' " + apOnclick + ">";
<%		For apintIdx = 1 to 12 %>
			apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		Next %>
		apstrHTML_E = apstrHTML_E + "</select> 月度 ";
	}
	if (apFlg==0){
<%		for apintIdx = cint(Datepart("yyyy",agstrSysDate)) - 2 to cint(Datepart("yyyy",agstrSysDate)) %>
			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		Next %>
		apstrHTML_E = apstrHTML_E + "</select> 年 ";
		apstrHTML_E = apstrHTML_E + "<select name='selMonth_E' size='1' " + apOnclick + ">";
<%		For apintIdx = 1 to 12 %>
			apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		Next %>
			apstrHTML_E = apstrHTML_E + "</select> 月 ";
			apstrHTML_E = apstrHTML_E + "<select name='selDay_E' size='1'>";
<%			For apintIdx = 1 to 31 %>
				apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%			Next %>
			apstrHTML_E = apstrHTML_E + "</select> 日 &nbsp;";
	}
	
		
	apstrHTML = apstrHTML_S + "   ～ " + apstrHTML_E;
	TaisyoKikan.innerHTML=apstrHTML;

//デフォルト値セット
	//対象期間開始日付
	if (apFlg==1){
		frmSearch.selYear_S.value=<% = Datepart("yyyy",xstrMonth)%>;
		frmSearch.selMonth_S.selectedIndex=<% = Datepart("m",xstrMonth)%>-1;
	}
	if (apFlg==0){
		frmSearch.selYear_S.value=<% = Datepart("yyyy",xstrStartDate)%>;
		frmSearch.selMonth_S.selectedIndex=<% = Datepart("m",xstrStartDate)%>-1;
		frmSearch.selDay_S.selectedIndex=<% = Datepart("d",xstrStartDate)%>-1;
	}
	//対象期間終了日付(システム日付)
	if (apFlg==1){
		frmSearch.selYear_E.value=<% = Datepart("yyyy",xstrMonth)%>;
		frmSearch.selMonth_E.selectedIndex=<% = Datepart("m",xstrMonth)%>-1;
	}
	if (apFlg==0){
		frmSearch.selYear_E.value=<% = Datepart("yyyy",agstrSysDate)%>;
		frmSearch.selMonth_E.selectedIndex=<% = Datepart("m",agstrSysDate)%>-1;
		frmSearch.selDay_E.selectedIndex=<% = Datepart("d",agstrSysDate)%>-1;
	}
}

//-->
</script>
<%
end sub
%>
