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
'*  更新履歴      : 2008/06/24 Rev 8.6.24 仕入先絞込機能追加 by 大庭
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

function afReset(){
	if (frmSearch.selTenpo != null){
		frmSearch.selTenpo.selectedIndex='NOSELECT'
	}
	if (frmSearch.selKamoku != null){
		frmSearch.selKamoku.selectedIndex='NOSELECT'
	}
	if (frmSearch.selShiire != null){
		frmSearch.selShiire.selectedIndex='NOSELECT'
	}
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
Dim agTenpoTotal				'店舗ﾃﾞｰﾀ総数
Dim agTenpoTblData()			'店舗ﾃﾞｰﾀ配列
Dim agKamokuTotal				'科目データ総数
Dim agKamokuTblData()			'科目データ配列
Dim agShiireTotal				'仕入データ総数
Dim agShiireTblData()			'仕入データ配列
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
'*  更新履歴  : 2008/06/24 Rev 8.6.24 仕入先絞込機能追加 by 大庭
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

	if cint(agintComType)<>4 then
		'店舗ﾃﾞｰﾀ取得
		if not (afGetTenpo()) then
			exit sub
		end if	
	end if

	' 科目データ取得
	If Not afGetKamoku() Then
		Exit Sub
	End If

	'仕入れデータ取得
	if not afGetShiire() then
		exit sub
	end if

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
%>
<!--HTML本文開始-->
	<body onload="afInnerHTML(0);parent.fraKensaku.location='./kensaku.asp';">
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
				<tr height="68px">
<%				' 店舗ログイン時は店舗名選択は非表示 %>
<%				if cint(agintComType)<>4 then	%>
					<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" >
						<font color="white">店舗名</font>
					</td>
					<td  align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
						<select name="selTenpo" size="3" multiple style="width:100%;height:100%;">
							<option value="NOSELECT" selected>選択なし</option>
						<% for xIdx=0 to agTenpoTotal-1	%>
							<option value="<%=agTenpoTblData(0,xIdx)%>"><%=agTenpoTblData(1,xIdx)%></option>
						<% next	%>
						</select>
					</td>
<%					xColSpan = 1 %>
<%				Else %>
					<input type="hidden" name="selTenpo" value="<%= aglngTenpoCd %>">
<%					xColSpan = 3 %>
<%				End If %>
					<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>"  >
						<font color="white">科目名</font>
					</td>
					<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="<%=xColSpan%>" >
						<select name="selKamoku" size="3" multiple style="width:100%;height:100%;">
							<option value="NOSELECT" selected>選択なし</option>
						<% for xIdx=0 to agKamokuTotal-1	%>
							<option value="<%=agKamokuTblData(0,xIdx)%>"><%=agKamokuTblData(1,xIdx)%></option>
						<% next	%>
						</select>
					</td>
				</tr>
				<tr height="68px">
					<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" >
						<font color="white">対象期間</font>
					</td>
					<td colspan="1" id="TaisyoKikan" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					</td>
					<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>"  >
						<font color="white">仕入先名</font>
					</td>
					<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="1" >
						<select name="selShiire" size="3" multiple style="width:100%;height:100%;">
							<option value="NOSELECT" selected>選択なし</option>
						<% for xIdx=0 to agShiireTotal-1	%>
							<option value="'<%=agShiireTblData(0,xIdx)%>'"><%=agShiireTblData(1,xIdx)%></option>
						<% next	%>
						</select>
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
	If agstrPrcID <> "GSF203" Then
			xStr = "select 店舗CD,店舗名称 from M_店舗 "
			xStr = xStr & " where 企業CD=" & aglngKigyoCd
	Else	           'SVR
			xStr = "SELECT M_店舗.店舗CD"
			xStr = xStr & ", CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD " 
			xStr = xStr & "   THEN M_店舗.店舗名称 "
			xStr = xStr & "   ELSE M_店舗.店舗名称 + '(' +M_企業.企業略称+')' end "
			xStr = xStr & ", CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD "
			xStr = xStr & "   THEN 0 "
			xStr = xStr & "   ELSE M_店舗.企業CD END  AS ORD企業CD " 
			xStr = xStr & ", M_企業.企業略称 " 
			xStr = xStr & " FROM M_店舗 "
			xStr = xStr & " INNER JOIN M_SVR担当店舗 "
			xStr = xStr & "   ON  M_店舗.企業CD = M_SVR担当店舗.企業CD AND "
			xStr = xStr & "       M_店舗.店舗CD = M_SVR担当店舗.店舗CD "
			xStr = xStr & " INNER JOIN M_企業 "
			xStr = xStr & "   ON  M_企業.企業CD = M_SVR担当店舗.企業CD "
			xStr = xStr & " WHERE "
			xStr = xStr & "       M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " AND "
			xStr = xStr & "       M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") &"' "
			xStr = xStr & " ORDER BY ORD企業CD, M_店舗.店舗CD "
	End If

	Select Case cfMkArraySearchData(xStr,agTenpoTotal,agTenpoTblData,True)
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
	If agstrPrcID <> "GSF203" Then
		xStr = "select 科目CD, 科目名称 from M_科目 "
		xStr = xStr & " where 企業CD=" & aglngKigyoCd
		xStr = xStr & " and 集計区分 = 0 "
	Else	'SVR
		xStr = " select M_科目.科目CD, M_科目.科目名称 "
		xStr = xStr & " from M_科目 "
		xStr = xStr & " inner join ( "
		xStr = xStr & " 	select ログイン企業CD, ログインユーザID, 企業CD from M_SVR担当店舗 "
		xStr = xStr & " 	where ログイン企業CD = " & aglngKigyoCd
		xStr = xStr & " 	group by ログイン企業CD, ログインユーザID, 企業CD "
		xStr = xStr & " ) M_SVR担当店舗 on "
		xStr = xStr & " 	M_科目.企業CD = M_SVR担当店舗.企業CD "
		xStr = xStr & " where M_科目.集計区分 = 0 and "
		xStr = xStr & " 	M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " AND "
		xStr = xStr & " 	M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "' "
		xStr = xStr & " order by "
		xStr = xStr & " 	M_科目.科目CD, M_科目.科目名称 "
	End If

	Select Case cfMkArraySearchData(xStr,agKamokuTotal,agKamokuTblData,True)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "afGetKamoku(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
			agintError = 99
			Call asErrorHTML
			Exit Function
		Case SQL_DATA_NONE
			'検索データ無し
			agintError = 6
			Call asErrorHTML
			exit Function
		Case SQL_SUCCESS
	End Select

	afGetKamoku = True
	Exit Function
End Function
%>

<%
function afGetShiire()
'************************************************************************
'*  関数名　　: function afGetShiire() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/06/24 Rev 8.6.24 新規作成 by 大庭
'************************************************************************
Dim xSql

	afGetShiire = false

	if cint(agintComType)<>4 then
		'本部ﾛｸﾞｲﾝ時
		xSql = " SELECT case when 自社仕入先CD is null or 自社仕入先CD = '' "
		xSql = xSql & "   then convert(varchar,仕入先CD) "
		xSql = xSql & "   else case when isnumeric(自社仕入先CD)=0"
		xSql = xSql & "          then 自社仕入先CD "
		xSql = xSql & "          else convert(varchar, 自社仕入先CD) end end, 仕入先略称" 
	    xSql = xSql & " FROM M_企業仕入先" 
	    xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd 
		xSql = xSql & " order by case when 自社仕入先CD is null or 自社仕入先CD = '' "
		xSql = xSql & "   then right('0000000' + convert(varchar,仕入先CD),8) "
		xSql = xSql & "   else case when isnumeric(自社仕入先CD)=0"
		xSql = xSql & "          then 自社仕入先CD "
		xSql = xSql & "          else right('0000000' + convert(varchar, 自社仕入先CD),8) end end"
	
	else
		'店舗ﾛｸﾞｲﾝ時
		xSql = " SELECT case when M_企業仕入先.自社仕入先CD is null or M_企業仕入先.自社仕入先CD = '' "
		xSql = xSql & "   then convert(varchar,M_企業仕入先.仕入先CD) "
		xSql = xSql & "   else case when isnumeric(M_企業仕入先.自社仕入先CD)=0"
		xSql = xSql & "          then M_企業仕入先.自社仕入先CD "
		xSql = xSql & "          else convert(varchar, M_企業仕入先.自社仕入先CD) end end, M_企業仕入先.仕入先略称" 
		xSql = xSql & " from M_店舗仕入先選択"
		xSql = xSql & " left join M_企業仕入先"
		xSql = xSql & "   on  M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & "   and M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
	    xSql = xSql & " WHERE M_企業仕入先.企業CD = " & aglngKigyoCd 		
		xSql = xSql & "   and M_店舗仕入先選択.店舗CD = " & aglngTenpoCd	
		xSql = xSql & " order by case when M_企業仕入先.自社仕入先CD is null or M_企業仕入先.自社仕入先CD = '' "
		xSql = xSql & "   then convert(varchar,M_企業仕入先.仕入先CD) "
		xSql = xSql & "   else case when isnumeric(M_企業仕入先.自社仕入先CD)=0"
		xSql = xSql & "          then M_企業仕入先.自社仕入先CD "
		xSql = xSql & "          else convert(varchar, M_企業仕入先.自社仕入先CD) end end"
	
	end if

	Select Case cfMkArraySearchData(xSql,agShiireTotal,agShiireTblData,True)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "afGetShiire(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			agintError = 99
			Call asErrorHTML
			Exit Function
		Case SQL_DATA_NONE
			'検索データ無し
			agintError = 7
			Call asErrorHTML
			exit Function
		Case SQL_SUCCESS
	End Select

	afGetShiire = true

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
		top.location.href = "error.asp?errorCd=<% = agintError %>";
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
	
		
	apstrHTML = apstrHTML_S + "   ～ <br>" + apstrHTML_E;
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
