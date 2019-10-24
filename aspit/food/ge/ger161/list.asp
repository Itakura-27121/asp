<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2007/12/05 Rev7.12.10 新規作成 by 安倍 
'*                : 2010/04/05 Rev 10.4.5 FCｼﾞｰ/ｻﾞｰ/SVR機能対応、閉店店舗対応、SVF対応	by yumiyama
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% =  GE_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk() {
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}
//曜日名表示(開始日)
function afGetYoubiFrom() {
	<% csGetDayname "document.frmSearch.selYearFrom", _
					"document.frmSearch.selMonthFrom", _
					"document.frmSearch.selDayFrom","idYoubiFrom" %>
	return true;
}
//社員番号　全角⇒半角
function asToHankaku() {
	<% csToHankaku "frmSearch.txtSyainCd" %>
	<% csIsNumeric2 "frmSearch.txtSyainCd","12","0" %>
}
//検索
function afSearch() {
	var xDate
	if (asChkDateFrom()==false){return;}

	if (frmSearch.txtSyainCd.value == ""){
		idSyainNm.innerText=""
	}

	// 検索条件をCookieに保存(検索条件,従業員区分) 
	csSetCookie("DefaultJugyoinKubun", document.frmSearch.rdoJugyoin.value);

	//プレビューボタンdisabled
	parent.fraCommand.asDisablePreviewButton();
	
	frmSearch.action="../ger160/crw.asp";
	frmSearch.submit();
	frmSearch.action="javascript:void(0);";
}
//日付妥当性チェック
function asChkDateFrom() {
	//日付チェック
	<% csChkDate "frmSearch.selYearFrom","frmSearch.selMonthFrom","frmSearch.selDayFrom" %>
	return true;
}
function asChkDateTo() {
	//日付チェック
	<% csChkDate "frmSearch.selYearTo","frmSearch.selMonthTo","frmSearch.selDayTo" %>
	return true;
}
function asSetDate() {
	//従業員検索用（日付ﾌｫｰﾏｯﾄ）
	var xDate;
	
	xDate = frmSearch.selYearFrom.value + "/" + frmSearch.selMonthFrom.value + "/" + frmSearch.selDayFrom.value;
	if (asChkDateFrom() == true){
		frmSearch.hidDate1.value = xDate;
	}
}
//システム日付大小比較・範囲チェック
function afSysDateCompare() {
	var xDateFr;
	var xDateTo;
	var xDateHani;
	
	xDateFr = frmSearch.selYearFrom.value + frmSearch.selMonthFrom.value + frmSearch.selDayFrom.value;
	xDateTo = frmSearch.selYearTo.value  + frmSearch.selMonthTo.value +  frmSearch.selDayTo.value;
	//大小比較
	if (eval(xDateFr) > eval(xDateTo)){
		alert("日付の範囲指定が誤っています");
		frmSearch.selYearFrom.focus();
		return false;
	}
	//範囲チェック
	//１日～末日
	if (frmSearch.selDayFrom.value == "01"){
		if (frmSearch.selYearFrom.value + frmSearch.selMonthFrom.value !== frmSearch.selYearTo.value  + frmSearch.selMonthTo.value){
			alert("一ヶ月以内を指定できます");
			frmSearch.selYearTo.focus();
			return false;
		}
	}
	//１日以外はselDayFromの翌月の前日迄
	else
	{
		//12月
		if (frmSearch.selMonthFrom.value == "12"){
			xDateHani = eval(eval(xDateFr) + 10000 - 1100 - 1);
		}
		else{
			xDateHani = eval(eval(xDateFr) + 100 - 1);
		}
		if (eval(xDateTo) > eval(xDateHani)){
			alert("一ヶ月以内を指定できます");
			frmSearch.selYearTo.focus();
			return false;
		}
	}
	return true;
}
//
function afGetCookie() {
	var xIdx;
	// 従業員区分
	var apintJugyoinKubun = csGetCookie("DefaultJugyoinKubun");

//	alert(apintJugyoinKubun) 
	
	// 従業員区分
	if(apintJugyoinKubun == ""){apintJugyoinKubun = 0;}
	for(xIdx = 0; xIdx < document.frmSearch.cbxJugyoin.length; xIdx++) {
		if(document.frmSearch.cbxJugyoin(xIdx).value == apintJugyoinKubun) {
			document.frmSearch.cbxJugyoin(xIdx).checked = true;
			document.frmSearch.rdoJugyoin.value = apintJugyoinKubun;
		}
	}
}

//店舗検索
function asOnClickSearchTenpo(vKigyoCd, vKitenbi)
{
	asWindowChk();
	<% if Session("PROCID") = "GER161" or Session("PROCID") = "GER162" then %>
	var jKigyouCd = frmSearch.selKigyo.options[frmSearch.selKigyo.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	<% else	%>
		jKigyouCd = ''
	<% end if	%>
	csOpenTenpoSubWin_select('frmSearch.selTenpo', vKigyoCd, vKitenbi, '', <%=Right(Session("PROCID"),1)%>,jKigyouCd,undefined,12)
}
//-->
</script>
</head>

<%
	Dim aglngKigyoCd	'企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim agstrSvrUserId	'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
	Dim agstrKigyoData()'企業検索結果データ
	Dim aglngKigyoCnt	'企業検索データ総数
	Dim agstrKigyoResult'検索結果フラグ
	Dim apintTenpoDataCnt   '店舗数
	'Dim agstrTenpoInf()	'店舗M
	Dim aparrTenpoDataTbl()'店舗M
	Dim apstrTenpoData		'全店舗ｺｰﾄﾞ格納文字列
	Dim apstrTenpoResult'店舗検索結果
	Dim aglngBusyoCnt	' 部署数
	Dim agstrBusyoTbl()	' 部署配列
	Dim agintKbn        '店舗区分
	dim agstrSysDate    'システム日付
	Dim agstrKitenbi	'基点日
	
	Dim apblnFlgReload		'再読込みフラグ
	Dim aplngReloadKigyoCd	'再読込み企業CD
	Dim aplngReloadTenpoCd  '再読込み店舗CD

	Dim xNowDate		'初期値 - 年月日
	Dim xintKbn			'初期値 - 従業員区分
	
	Call csGetCookie()
	Call csSetCookie()
	Call csOpenTenpoSubWin_select

	Call Main()

Sub Main()
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	
	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	agstrSvrUserId = Session("LogonId")		'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
	
	aplngReloadKigyoCd = 0
	If Trim(CStr(Request("selKigyo"))) <> "" AND Trim(CStr(Request("selKigyo"))) <> "0" Then
		aplngReloadKigyoCd = CLng(Trim(CStr(Request("selKigyo"))))
		apblnFlgReload = True
	ELSE
		apblnFlgReload = False
	End If

	aplngReloadTenpoCd = 0
	If Trim(CStr(Request("selTenpo"))) <> "NOSELECT" and Trim(CStr(Request("selTenpo"))) <> "" Then
		aplngReloadTenpoCd = CStr(Request("selTenpo"))
		apblnFlgReload = True
	End If


	'初期値取得
	If apblnFlgReload = False Then
		'システム日付取得(yyyy/mm/dd)
		xNowDate=left(cfSetDatetime(),10)
		
	else
		xNowDate=Request("selYearFrom") & "/" & Request("selMonthFrom") & "/" & Request("selDayFrom")
		
	end if
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'店舗区分を取得
	if Session("PROCID") = "GER160" then		
		If (afGetTenpoKbn = False) Then
			call cfCloseDatabase
			Exit Sub
		End If
	else
		agintKbn =1
	end if
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call cfCloseDatabase
		exit sub
	end if
	
	'FC企業ﾏｽﾀの取得
	if Session("PROCID") <> "GER160" then			
		if Not(afGetKigyoM) then
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'M_部署を取得
	if Not(afGetBusyoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	' 基点日部分のHTMLを作成
	Call asMakeMonth

	If CInt(agintKbn)=1 Then
		' 本部起動時は店舗検索ボタン有り
		Call csOpenTenpoSubWin()
	End If

	Call csOpenSyainSubWin()

	Call asEdithtml()
	
	
End Sub
%>
<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/05 Ver 001 新規作成 by yumiyama
'************************************************************************
	Dim xSql		'SQL文

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	xSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(xSql,agintKbn,false)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			call asDisplayMsg(99)
			exit function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			call asDisplayMsg(2)
			exit function
		Case SQL_SUCCESS
	End Select

	afGetTenpoKbn = True

End Function
%>
<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 基点日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/05 Ver 001 新規作成 by yumiyama
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xTo
	Dim agstrKessanD			'決算日
	Dim apintNendoFlg			'年度ﾌﾗｸﾞ
	Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
	Dim agstrGetudo
	
	Select Case cfGetKijunbi(aglngKigyoCd,agstrKitenbi,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(list.asp):" & err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
	end select

	afGetHiduke = true

End function
%>
<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　: 2010/04/05 Ver 001 新規作成 by yumiyama
'************************************************************************
	Dim xSql 
	Dim aplngIndex
			
	afGetKigyoM = false	'戻値初期化
	
	'企業配列取得
	agstrKigyoResult = cfGetKigyoR(aglngKigyoCd, agstrKitenbi, 0, aglngKigyoCnt, agstrKigyoData, false)
	
	select case agstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
	end select
		
	afGetKigyoM = true	'戻値セット
	
end function
%>
<%
function afGetTenpoM()
'************************************************************************
'*  関数名　　	: afGetTenpoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　: 2010/04/05 Ver 001 新規作成 by yumiyama
'************************************************************************
	Dim xSql	
	Dim xIdx
	Dim xTempTbl()
	Dim xTempCnt
	Dim xResult
	
	afGetTenpoM = false		'戻り値初期化
	
	'検索データの取得
	apstrTenpoResult = cfGetTenpoR(aglngKigyoCd, agstrKitenbi,"", xTempCnt, xTempTbl, False)
'	apstrTenpoResult = cfGetTenpoR(aglngKigyoCd, agstrKitenbi, "", apintTenpoDataCnt, aparrTenpoDataTbl, True)
		
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	end select

	'選択企業CDに該当する企業CD+店舗CDのCSVを生成
	apstrTenpoData = ""
	Erase aparrTenpoDataTbl
	'選択無しを作成
	Redim Preserve aparrTenpoDataTbl(1, 0)
'	aparrTenpoDataTbl(0, 0) = "0"
'	aparrTenpoDataTbl(1, 0) = "選択なし"
	apintTenpoDataCnt = 0
	'以降の行を作成
	For xIdx = 0 To xTempCnt - 1
		If CLng(Trim(CStr(xTempTbl(0,xIdx)))) = aplngReloadKigyoCd Then
			Redim Preserve aparrTenpoDataTbl(1, apintTenpoDataCnt)
			aparrTenpoDataTbl(0, apintTenpoDataCnt) = Trim(CStr(xTempTbl(1,xIdx)))
			aparrTenpoDataTbl(1, apintTenpoDataCnt) = Trim(CStr(xTempTbl(2,xIdx)))
			apintTenpoDataCnt = apintTenpoDataCnt + 1
			If apstrTenpoData <> "" Then
				apstrTenpoData = apstrTenpoData & ","
			End If
			apstrTenpoData = apstrTenpoData & "'" & Trim(CStr(xTempTbl(1,xIdx))) & "'"
		End If
	Next
	
	'対象店舗が存在しない場合、エラー回避のため仮の値を入れておく
	If apstrTenpoData = "" Then
		apstrTenpoData = "'0'"
	End If
	
	afGetTenpoM = true		'戻り値セット
	
end function
%>
<%
Function afGetBusyoM()
'************************************************************************
'*  関数名　　: Function afGetBusyoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部署データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/05 Ver 001 新規作成 by yumiyama
'************************************************************************
	Dim xSql		'SQL文

	afGetBusyoM = False

	' 部署検索
	xSql = "select 部署CD, 部署名称 "
	xSql = xSql & " from M_部署 "
	If aplngReloadKigyoCd<>0 then
		xSql = xSql & " where 企業CD = " & aplngReloadKigyoCd
	else
		xSql = xSql & " where 企業CD = " & Clng(left(aplngReloadTenpoCd,8))
	end if
	xSql = xSql & " order by 部署CD "

	Select Case cfMkArraySearchData(xSql, aglngBusyoCnt, agstrBusyoTbl, true)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			call asDisplayMsg(99)
			exit function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			'call asDisplayMsg(2)
			'exit function
		Case SQL_SUCCESS
	End Select

	afGetBusyoM = True

End Function
%>
<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/05 Rev7.12.10 新規作成 by 安倍
'************************************************************************
	Dim apintIdx		'ﾙｰﾌﾟｶｳﾝﾀ

	'初期値取得
	If apblnFlgReload = False Then
		'初期表示の場合
		xintKbn      = 0
	Else
		'再読込みの場合
		xintKbn      = CInt(Trim(CStr(Request("rdoJugyoin"))))
	End If

%>
	<body onload="afInnerHTML(9);afGetCookie();"onunload="asWindowChk();">

	<table width="80%" height="100%" align="center" valign="center"><tr><td>
	<form name="frmSearch" method="post" action="javascript:void(0);" target="main">
	<table width="420px" BORDER="1" CELLSPACING="1" CELLPADDING="1" align="center" valign="center"
		bordercolor=<%=GE_TABLE_BORDERCOLOR %> bordercolordark=<%=GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<%=GE_TABLE_BORDERCOLORLIGHT %>>
	<tr height="22px"> 
		<td nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>年月日</font>
			<input type="hidden" name="hidDate1" value="<%=xNowDate%>">
		</td>
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> id="idDate"></td>
		<td nowrap width="80px" bgcolor="<% = GE_TABLE_FIELD %>">
			<input type="button" name="resBtn"style="WIDTH:100%" value="入力リセット" 
			onclick="reset();afInnerHTML(9);afGetCookie();frmSearch.selKigyo.selectedIndex=0;frmSearch.selTenpo.selectedIndex=0;frmSearch.action='list.asp';frmSearch.target='list';frmSearch.submit();">
		</td>
	</tr>

<!--企業名-->
	<tr height="21px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">企業名(R)</font>
		</td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="2">
			<select size="1" id="KigyoCdList" name="selKigyo" style="WIDTH:100%" align="left" onchange="frmSearch.action='list.asp';frmSearch.target='list';frmSearch.submit();
			hidKigyoCd.value=selKigyo.value">
			<%Call csMakeList(agstrKigyoData, 0, 1, aplngReloadKigyoCd, False, aglngKigyoCnt)%>
			</select>
		</td>
	</tr>
<!--店舗名-->	

	<tr height="22px">
		<td width="80px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>店舗</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %>>
			<select name="selTenpo" style="WIDTH:100%" size="1" 
<%	If aplngReloadKigyoCd=0 Then %>			
			onchange="frmSearch.action='list.asp';frmSearch.target='list';frmSearch.submit();"
<%	end if %>			
			>
<%		Call csMakeList(aparrTenpoDataTbl, 0, 1, aplngReloadTenpoCd, true, apintTenpoDataCnt) %>
			</select></td>
<!--店舗検索ボタン-->	
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="80px">
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
				   onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=agstrKitenbi%>')">
		</td>
	</tr>

	<tr height="22px">
		<td width="80px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>部署</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %>>
			<select name="selBusyo" style="width:100%" size="1">
<%			Call csMakeList(agstrBusyoTbl, 0, 1, null, true, aglngBusyoCnt) %>
			</select>
		</td>
		<td bgcolor=<%=GE_TABLE_FIELD%>>&nbsp;</td>
	</tr>
	<tr height="22px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
		<font color="white">従業員区分</font></td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan=2>
			<input type="radio" name="cbxJugyoin" value="0" onclick="rdoJugyoin.value=0"<%If xintKbn = 0 Then Response.Write("checked") End If%>>社員
			<input type="radio" name="cbxJugyoin" value="1" onclick="rdoJugyoin.value=1"<%If xintKbn = 1 Then Response.Write("checked") End If%>>ＰＡ
			<input type="radio" name="cbxJugyoin" value="2" onclick="rdoJugyoin.value=2"<%If xintKbn = 2 Then Response.Write("checked") End If%>>全員
			<input type="hidden" name="rdoJugyoin" value="<%= xintKbn%>"></td>
	</tr>
	<tr height="22px">
		<td width="80px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>従業員</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> colspan="2">
<%	If CInt(agintKbn) <> 1 Then %>
			<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<%	End If %>
		<input type=text name="txtSyainCd" style="width:80px;height:20px" maxlength=8 onblur="asToHankaku();" onfocus="this.focus();">
			<font id="idSyainNm"></font>
		</td>
		
	</tr>
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	</table>
	</form>
	</td></tr></table>
</body>
<%
End Sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/05 Rev7.12.10 新規作成 by 安倍
'************************************************************************
	Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg) {
	var apstrHTML;
	var apOnclickFrom;
	var apOnclickTo;
	var apintKensakuJoken = csGetCookie("DefaultKensakuJoken");

	if (apFlg==9){
		apFlg = apintKensakuJoken;
	}

	apOnclickFrom="onclick='afGetYoubiFrom()'";

	apstrHTML = "<select name='selYearFrom' size='1' " + apOnclickFrom + ">";
<%	For apintIdx = CInt(Datepart("yyyy",xNowDate)) - 2 to CInt(Datepart("yyyy",xNowDate)) + 2	%>
		apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%	Next	%>
	apstrHTML = apstrHTML + "</select>年";
	apstrHTML = apstrHTML + "<select name='selMonthFrom' size='1' " + apOnclickFrom + ">";
<%	For apintIdx = 1 to 12  %>
		apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%	Next	%>
	apstrHTML = apstrHTML + "</select>月";
	apstrHTML = apstrHTML + "<select name='selDayFrom' size='1' " + apOnclickFrom + "onchange='afGetYoubiFrom();'>";
<%	For apintIdx = 1 to 31  %>
		apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%	Next	%>
	apstrHTML = apstrHTML + "</select>日&nbsp;<font id='idYoubiFrom'></font>";

	idDate.innerHTML=apstrHTML;
	frmSearch.selYearFrom.value=<% = Datepart("yyyy",xNowDate)%>;
	frmSearch.selMonthFrom.selectedIndex=<% = Datepart("m",xNowDate)%>-1;
	frmSearch.selDayFrom.selectedIndex=<% = Datepart("d",xNowDate)%>-1;

	idSyainNm.innerText="";
	afGetYoubiFrom();
}
//-->
</script>
<%
End Sub
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: Sub asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: apintMsgCd:メッセージ番号
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/05 Rev7.12.10 新規作成 by 安倍
'************************************************************************
	Dim apstrMsg

	Select Case apintMsgCd
		Case 1
			apstrMsg = "店舗マスタが登録されていません"
		Case 2
			apstrMsg = "部署マスタが登録されていません"
		Case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
%>
	<script Language="JavaScript">
	<!--
	function GotoError() {
		top.location.href = "error.asp?errorMsg=<% = apstrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

