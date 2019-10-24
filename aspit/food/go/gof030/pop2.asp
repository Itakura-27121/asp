<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : pop2.asp
'*  版数            : 001
'*  機能概要        : 請求項目詳細ウィンドウの表示
'*  備考            :
'*  更新履歴        : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*                  : 2008/01/11 Ver 8.1.11 新環境バグ対応＊金額必須チェック追加 by 飯塚
'*                  : 2008/07/23 Ver 8.7.23 閉店店舗非表示機能追加 by 大庭
'*                  : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・軽減税率対応前が問題ないように修正 by 吉村
'*                  : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'デバッグログ用
agblnDebugMode = False
'agblnDebugMode = True
agstrLogName = "gof030"
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GO_STYLESHEET %>">
<title>請求項目詳細</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
Const FTABLE_WIDTH = "418px"
Const TABLE_WIDTH = "400px"
'agWorkData用のINDEX

Const IDX_SESSIONID		= 0		'SESSIONID
Const IDX_CREATEDATE	= 1		'作成日時
Const IDX_SEIKYUSHONO	= 2		'請求書番号
Const IDX_ZEEKIGYOCD	= 3		'請求先企業CD
Const IDX_ZEEKIGYONM	= 4		'請求先企業名称
Const IDX_SEIKYUNAME	= 5		'正式名称
Const IDX_KINGAKU		= 6		'請求額
Const IDX_ZEIGAKU		= 7		'消費税額
Const IDX_ZEIKOMIGAKU	= 8		'請求額合計
Const IDX_FCSIMEBI		= 9		'FC請求締日
Const IDX_GYONO			= 10	'行番号
Const IDX_TENPOKIGYOCD	= 11	'対象店舗企業CD
Const IDX_TENPOCD		= 12    '店舗CD
Const IDX_TENPONM		= 13	'店舗名称
Const IDX_SHIIRECD		= 14	'仕入先CD
Const IDX_HIDUKE		= 15	'日付
Const IDX_GOKEIKUBUN	= 16	'合計区分
Const IDX_SEIKYUKUBUN	= 17	'請求区分
Const IDX_KOUMOKU		= 18	'請求項目
Const IDX_MEISAIKINGAKU	= 19	'請求明細金額
Const IDX_MEISAIZEIGAKU	= 20	'明細消費税
Const IDX_MEISAIKUBUN	= 21	'明細区分
Const IDX_TAXRATEKUBUN	= 22	'税率区分


'Request変数
Dim agstrSystemDate		'システム日時
Dim agintSeikyushoNo	'請求書番号
Dim agintGyoNo			'行番号
Dim agintFCZeeCd		'請求先企業CD
Dim agintFCSimebi		'FC請求締日
Dim agstrYYYYMM			'請求年月
Dim apstrStartDay
Dim apstrEndDay	
Dim agstrDateReducedZei	'軽減税率開始日
Dim agstrDateSeikyuSime	'O_FC請求締日
	

'変数
Dim agWorkData()			'ワークテーブルデータ(OUT)
Dim agTenpoData()			'店舗情報格納テーブル(OUT)
Dim agSeikyuKobetuData()	'個別請求設定格納テーブル(OUT)
Dim agSeikyuKobetuCount		'個別請求設定件数
Dim agstrKoumoku	'請求項目
Dim agstrKingaku	'請求金額
Dim agstrHiduke		'日付
Dim agstrTenpoCd	'店舗CD
Dim agstrKigyoTenpoCd
Dim agintMeisaiKbn	'明細区分
Dim agintTaxRateKbn	'税率区分

	call asMain()
	
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆
	
	'Request変数取得
	agstrSystemDate = Request("hidSystemDate")
	agintSeikyushoNo = Request("hidSeikyushoNo")
	agintGyoNo = afGetRequestInt("hidGyoNo", 0, 99999999)
	agintFCZeeCd = Request("hidFCZeeCd")
	agintFCSimebi = Request("hidFCSimebi")
	agstrYYYYMM = Request("selYear") & "/" & Right("00" & Request("selMonth"),2)
	Call csGetGetudoDate(agstrYYYYMM, agintFCSimebi, 1, apstrStartDay, apstrEndDay)
    agstrDateReducedZei = Request("hidDateReducedZei")
    agstrDateSeikyuSime = Request("hidDateSeikyuSime")
    agintTaxRateKbn = 1
	
	if agstrSystemDate = "" then
		call asDisplayMsg(99)
	end if
	if Err.Number <> 0 then
		call asDisplayMsg(Err.Number)
		exit sub
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(200)
		exit sub
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	If agintGyoNo > 0 Then
		'ワーク取得
		if Not(afGetWkData) then
			call cfCloseDatabase
			exit sub
		end if
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'店舗情報を取得
	'（企業CD,店舗CD,店舗名称）
	if Not(afGetTenpoData) then
		call cfCloseDatabase
		exit sub
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'個別請求設定を取得
	'（請求内容,請求金額,発生区分,明細区分）
	if Not(afGetSeikyuKobetuData) then
		call cfCloseDatabase
		exit sub
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'DB接続解除
	call cfCloseDatabase
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	call asMakeHTML
	
End Sub


Sub asMakeHTML
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  機能概要    : HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・軽減税率対応前が問題ないように修正 by 吉村
'************************************************************************
Dim xIdx                    '一時INDEX
Dim xlastMonth              '一時値
Dim checkedKbn(2)           '明細区分選択用
Dim checkedTaxRateKbn(2)    '税率区分選択用
Dim xstrTaxRateKbn(2)	    '税率区分文字列
Dim xDateIdx
Dim xKoumokuPhase
Dim xDisabled
	If agstrKoumoku = "" Then
		xKoumokuPhase = 1
	Else
		xKoumokuPhase = 2
	End If
	xlastMonth = Left(DateAdd("m", -1, agstrYYYYMM),7)
	checkedKbn(0) = ""
	checkedKbn(1) = ""
	checkedKbn(2) = ""
	checkedKbn(agintMeisaiKbn) = " checked"
    checkedTaxRateKbn(0) = ""
    checkedTaxRateKbn(1) = ""
    checkedTaxRateKbn(2) = ""
    checkedTaxRateKbn(agintTaxRateKbn) = " checked"
    xstrTaxRateKbn(0) = "&nbsp;"
    xstrTaxRateKbn(1) = "標準税率"
    xstrTaxRateKbn(2) = "軽減税率"
	
	if clng(agintGyoNo) = 0 then
		xDisabled = ""
	else
		xDisabled = "disabled"
	end if
%>
<script Language="JavaScript">
<!--
// 初期化処理
function afInitialize()
{
<%
	If agstrKoumoku = "" Then
%>	frmKoumoku.txtKoumoku.focus();
<%
	Else
%>	frmKoumoku.selHiduke.focus();
    document.getElementById("rdoTaxRateKbnArea").style.display="none";
    document.getElementById("labelTaxRateKbnArea").style.display="";
    document.getElementById("rdoTaxRateKbn_0").disabled = false;
    document.getElementById("rdoTaxRateKbn_1").disabled = true;
    document.getElementById("rdoTaxRateKbn_2").disabled = true;
<%
	End If
%>	afChangeHiduke();
<%
	If agstrKoumoku = "" AND agSeikyuKobetuCount > 0 Then
%>
	afChangeKoumoku();
<%
    End If
%>
}
<%
	If agstrKoumoku = "" AND agSeikyuKobetuCount > 0 Then
%>//項目の選択
<%
		'請求内容
		Response.Write "valKoumoku = new Array;" & vbCrLf
		For xIdx = 0 to UBound(agSeikyuKobetuData,2)
			Response.Write "valKoumoku[" & xIdx & "]='" & agSeikyuKobetuData(0, xIdx)  & "';" & vbCrLf
		Next
		'請求金額
		Response.Write "valKingaku = new Array;" & vbCrLf
		For xIdx = 0 to UBound(agSeikyuKobetuData,2)
			Response.Write "valKingaku[" & xIdx & "]=" & agSeikyuKobetuData(1, xIdx)  & ";" & vbCrLf
		Next
		'発生区分
		Response.Write "valHasseiKbn = new Array;" & vbCrLf
		For xIdx = 0 to UBound(agSeikyuKobetuData,2)
			Response.Write "valHasseiKbn[" & xIdx & "]=" & agSeikyuKobetuData(2, xIdx)  & ";" & vbCrLf
		Next
		'明細区分
		Response.Write "valMeisaiKbn = new Array;" & vbCrLf
		For xIdx = 0 to UBound(agSeikyuKobetuData,2)
			Response.Write "valMeisaiKbn[" & xIdx & "]=" & agSeikyuKobetuData(3, xIdx)  & ";" & vbCrLf
		Next
        If agstrDateSeikyuSime >= agstrDateReducedZei Then '軽減税率対応後は税率区分を表示
            '税率区分
            Response.Write "valTaxRateKbn = new Array;" & vbCrLf
            For xIdx = 0 to UBound(agSeikyuKobetuData,2)
                Response.Write "valTaxRateKbn[" & xIdx & "]=" & agSeikyuKobetuData(4, xIdx)  & ";" & vbCrLf
            Next
        End If
%>
function afChangeKoumoku() {
	var xKoumoku = frmKoumoku.selKoumoku.options[frmKoumoku.selKoumoku.selectedIndex].value;
	if (xKoumoku == 'NOSELECT') {
        <%  If agstrDateSeikyuSime >= agstrDateReducedZei Then '軽減税率対応後は税率区分を表示 %>
        //税率区分をラジオボタン表示
        document.getElementById("labelTaxRateKbnArea").style.display="none";
        document.getElementById("rdoTaxRateKbnArea").style.display="";
        document.getElementById("rdoTaxRateKbn_0").disabled = true;
        document.getElementById("rdoTaxRateKbn_1").disabled = false;
        document.getElementById("rdoTaxRateKbn_2").disabled = false;
        <% End If %>
		return;
	}
	//請求項目(テキスト)に値を設定
	frmKoumoku.txtKoumoku.value = valKoumoku[xKoumoku];
	//請求金額に値を設定
	if (valKingaku[xKoumoku] != 0) {
		frmKoumoku.txtKingaku.value = valKingaku[xKoumoku];
	}
	//店舗名に値を設定
	if ((valHasseiKbn[xKoumoku] == 1) || (valHasseiKbn[xKoumoku] == 3)) {
		frmKoumoku.selTenpo.selectedIndex = 0;
	}
	//日付に値を設定
	if ((valHasseiKbn[xKoumoku] == 2) || (valHasseiKbn[xKoumoku] == 3)) {
		frmKoumoku.selHiduke.selectedIndex = frmKoumoku.selHiduke.length - 1;
	}
	//区分に値を設定
	frmKoumoku.rdoMeisaiKbn[valMeisaiKbn[xKoumoku]].checked = true;
    <%  If agstrDateSeikyuSime >= agstrDateReducedZei Then '軽減税率対応後は税率区分を表示 %>
    //税率区分をラベル表示
    document.getElementById("rdoTaxRateKbnArea").style.display="none";
    document.getElementById("labelTaxRateKbnArea").style.display="";
    document.getElementById("rdoTaxRateKbn_0").disabled = false;
    document.getElementById("rdoTaxRateKbn_1").disabled = true;
    document.getElementById("rdoTaxRateKbn_2").disabled = true;
    if (valTaxRateKbn[xKoumoku] == 1) {
        document.getElementById("labelTaxRateKbn").innerText = "標準税率";
        document.getElementById("rdoTaxRateKbn_0").value = 1;
    } else if (valTaxRateKbn[xKoumoku] == 2) {
        document.getElementById("labelTaxRateKbn").innerText = "軽減税率";
        document.getElementById("rdoTaxRateKbn_0").value = 2;
    } else {
        document.getElementById("labelTaxRateKbn").innerText = "";
        document.getElementById("rdoTaxRateKbn_0").value = 0;
    }
    <% End If %>
}
<%
	End If
%>
// 日付の変更
function afChangeHiduke()
{
	var xHiduke = frmKoumoku.selHiduke.options[frmKoumoku.selHiduke.selectedIndex].value;
	var xYear = xHiduke.substr(0, 4);
	var xMonth = xHiduke.substr(5, 2);
	var xDay = xHiduke.substr(8, 2);
	afGetDayname(xYear,xMonth,xDay,lblYoubi)
}
function afGetDayname(xYear,xMonth,xDay,idName)
{
	if(xYear=='' || xYear=='0' || xYear=='9999'){idName.innerText="　　";return false;}
	if(xMonth=='' || xMonth=='0' || xMonth=='99'){idName.innerText="　　";return false;}
	if(xDay=='' || xDay=='0' || xDay=='99'){idName.innerText="　　";return false;}
	
	var chkDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	var daynum
	
	chkMonth = chkDate.getMonth();
	if (xMonth - 1 != chkMonth){
		idName.innerText="　　";
		return false;
	}
	daynum = chkDate.getDay();
	if (daynum == 0){
		idName.innerText="(日)";
		return true;
	}
	if (daynum == 1){
		idName.innerText="(月)";
		return true;
	}
	if (daynum == 2){
		idName.innerText="(火)";
		return true;
	}
	if (daynum == 3){
		idName.innerText="(水)";
		return true;
	}
	if (daynum == 4){
		idName.innerText="(木)";
		return true;
	}
	if (daynum == 5){
		idName.innerText="(金)";
		return true;
	}
	if (daynum == 6){
		idName.innerText="(土)";
		return true;
	}
}
// 設定ボタンの処理
function afSettei()
{
	//全角から半角へ変更(txtKingaku)
	<% csToHankaku "document.frmKoumoku.txtKingaku" %>
	//ブランクチェック及びSQL文チェック(txtKoumoku)
	<% csIsBlank "document.frmKoumoku.txtKoumoku","請求項目" %>
	//文字数チェック(txtKoumoku)
	<% csChkLength "document.frmKoumoku.txtKoumoku",50 %>
	//ブランクチェック及びSQL文チェック(txtKingaku)
	<% csIsBlank "document.frmKoumoku.txtKingaku","請求金額" %>
	//数値チェック(txtKingaku)
	<% csIsNumeric2 "document.frmKoumoku.txtKingaku", 10, 0 %>
	var xIndex = frmKoumoku.selTenpo.selectedIndex;
	frmKoumoku.hidTenpoNm.value = frmKoumoku.selTenpo.options[xIndex].text;
	if (frmKoumoku.hidTenpoNm=='　') {
		frmKoumoku.hidTenpoNm=''
	}
	frmKoumoku.rdoMeisaiKbn[0].disabled=false;
	frmKoumoku.rdoMeisaiKbn[1].disabled=false;
	frmKoumoku.rdoMeisaiKbn[2].disabled=false;

	frmKoumoku.submit();
	window.opener.afCloseSubWin();
}
-->
</script>
<body onload="afInitialize()">
	<center>
	<form name="frmKoumoku" method="post" action="pop.asp" target="SeikyuFrame" onsubmit="return false">
	<table WIDTH="<% = FTABLE_WIDTH %>" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td>
		<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 BORDERCOLOR="<% = GO_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = GO_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = GO_TABLE_BORDERCOLORLIGHT %>">
		<colgroup ALIGN="left" BGCOLOR="<% = GO_TABLE_TITLE %>" WIDTH="90px"></colgroup>
		<colgroup ALIGN="left" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
		<colgroup ALIGN="right" BGCOLOR="<% = GO_TABLE_FIELD %>"></colgroup>
<%
	if agstrKoumoku = "" then
		If agSeikyuKobetuCount > 0 Then
%>		<tr>
			<td nowrap rowspan="2">
				<font color="white">請求項目</font>
			</td>
			<td>
				<select name="selKoumoku" style="WIDTH: 200px" onchange="afChangeKoumoku()">
					<option value="NOSELECT" selected>その他請求項目</option>
<%
		For xIdx = 0 to UBound(agSeikyuKobetuData,2)
			Response.Write vbTab & vbTab & vbTab & vbTab & vbTab & "<option value=""" & xIdx & """>"
			Response.Write agSeikyuKobetuData(0, xIdx) & "</option>" & vbCrLf
		Next
%>				</select>
			</td>
		</tr>
		<tr>
			<td>
				<input type="text" name="txtKoumoku" style="WIDTH: 100%" maxlength="50">
			</td>
		</tr>
<%
		Else
%>		<tr>
			<td nowrap>
				<font color="white">請求項目</font>
			</td>
			<td>
				<input type="text" name="txtKoumoku" style="WIDTH: 100%" maxlength="50">
			</td>
		</tr>
<%
		End If
	else
%>		<tr>
			<td nowrap>
				<font color="white">請求項目</font>
			</td>
			<td>
				<% =agstrKoumoku %>
				<input type="hidden" name="txtKoumoku" value="<% =agstrKoumoku %>">
			</td>
		</tr>
<%
	end if
%>		<tr>
			<td nowrap>
				<font color="white">日付</font>
			</td>
			<td>
				<select size="1" name="selHiduke" style="WIDTH: 200px" onchange="afChangeHiduke()">
<%
	If agstrHiduke = "" Then
		agstrHiduke = agstrYYYYMM & "/99"
	End If

	xDateIdx = apstrStartDay
	For xIdx = 1 to 31
		If CStr(agstrHiduke) = CStr(xDateIdx) Then
			Response.Write vbTab & vbTab & vbTab & vbTab & vbTab & "<option value=""" & xDateIdx & """ selected>"
		Else
			Response.Write vbTab & vbTab & vbTab & vbTab & vbTab & "<option value=""" & xDateIdx & """>"
		End If
		Response.Write Left(xDateIdx,4) & "年　" & Mid(xDateIdx,6,2) & "月　" & Right(xDateIdx,2) & "日</option>" & vbCrLf
		xDateIdx = DateAdd("d", 1, xDateIdx)
		If CDate(xDateIdx) > CDate(apstrEndDay) Then
			Exit For
		End If
	Next
	If CStr(agstrHiduke) = CStr(agstrYYYYMM & "/99") Then
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab & "<option value=""" & agstrYYYYMM & "/99"" selected>"
	Else
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab & "<option value=""" & agstrYYYYMM & "/99"">"
	End If
	Response.Write Left(agstrYYYYMM,4) & "年　" & Right(agstrYYYYMM,2) & "月</option>" & vbCrLf
%>				</select><label id="lblYoubi">　</label>
			</td>
		</tr>
		<tr>
			<td nowrap>
				<font color="white">店舗名</font>
			</td>
			<td>
				<select size="1" name="selTenpo" style="WIDTH:100%">
<%
	If agstrTenpoCd = "" or agstrTenpoCd = "0" or agstrTenpoCd = "99999" Then
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab & "<option value=""99999"" selected>　</option>" & vbCrLf
	Else
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab & "<option value=""99999"">　</option>" & vbCrLf
	End If
	For xIdx = 0 to UBound(agTenpoData,2)
		If CStr(agstrTenpoCd) = CStr(agTenpoData(1, xIdx)) and _
			cstr(agstrKigyoTenpoCd) = cstr(agTenpoData(0, xIdx))Then
			Response.Write vbTab & vbTab & vbTab & vbTab & vbTab & "<option value=""" & right("0000000" & agTenpoData(0, xIdx),8) & right("000" & agTenpoData(1, xIdx),4) & """ selected>"
		Else
			Response.Write vbTab & vbTab & vbTab & vbTab & vbTab & "<option value=""" & right("0000000" & agTenpoData(0, xIdx),8) & right("000" & agTenpoData(1, xIdx),4)  & """>"
		End If
		Response.Write agTenpoData(2, xIdx) & "</option>" & vbCrLf
	Next
%>				</select>
			</td>
		</tr>
		<tr>
			<td nowrap>
				<font color="white">請求金額</font>
			</td>
			<td>
				<input type="text" style="WIDTH:120px;text-align:right" name="txtKingaku" maxlength="8" value="<% =agstrKingaku %>">円
			</td>
		</tr>
		<tr>
			<td nowrap>
				<font color="white">区分</font>
			</td>
			<td>
				<input type="radio" name="rdoMeisaiKbn" <% =xDisabled%> value="0"<% =checkedKbn(0)%> >通常
				<input type="radio" name="rdoMeisaiKbn" <% =xDisabled%> value="1"<% =checkedKbn(1)%> >値引
				<input type="radio" name="rdoMeisaiKbn" <% =xDisabled%> value="2"<% =checkedKbn(2)%> >端数
			</td>
		</tr>
<%  If agstrDateSeikyuSime >= agstrDateReducedZei Then '軽減税率対応後は税率区分を表示 %>
        <tr>
			<td nowrap>
				<font color="white">税率区分</font>
			</td>
			<td id="rdoTaxRateKbnArea">
				<input type="radio" name="rdoTaxRateKbn" id="rdoTaxRateKbn_1" value="1" <% =checkedTaxRateKbn(1)%>>標準税率
				<input type="radio" name="rdoTaxRateKbn" id="rdoTaxRateKbn_2" value="2" <% =checkedTaxRateKbn(2)%>>軽減税率
			</td>
            <td id="labelTaxRateKbnArea">
				<label id ="labelTaxRateKbn"><% = xstrTaxRateKbn(agintTaxRateKbn) %></label>
				<input type="hidden" name="rdoTaxRateKbn" id="rdoTaxRateKbn_0" value="<%= agintTaxRateKbn %>" disabled="disabled">
			</td>
		</tr>
<% End If %>
		</table>
		</td>
	</tr>
	<tr>
		<td>
			&nbsp;
		</td>
	</tr>
	<tr>
		<td align="center">
		<table>
		<tr>
			<td width="20%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="button" value="設定" style="HEIGHT: 23px; WIDTH: 85px"
					onclick="afSettei();" id="btnSettei" name="btnSettei">
			</td>
			<td width="7%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="reset" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px" id="reset" name="reset">
			</td>
			<td width="7%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="button" value="閉じる" style="HEIGHT: 23px; WIDTH: 85px"
					onclick="window.opener.afCloseSubWin();" id="btnClose" name="btnClose">
			</td>
			<td width="20%">&nbsp;</td>
		</tr>
		</table>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidSystemDate" value="<% =agstrSystemDate %>">
	<input type="hidden" name="hidSeikyushoNo" value="<% =agintSeikyushoNo %>">
	<input type="hidden" name="hidGyoNo" value="<% =agintGyoNo %>">
	<input type="hidden" name="hidFCZeeCd" value="<% =agintFCZeeCd %>">
	<input type="hidden" name="hidKoumokuPhase" value="<% =xKoumokuPhase %>">
	<input type="hidden" name="selYear" value="<% =Request("selYear") %>">
	<input type="hidden" name="selMonth" value="<% =Request("selMonth") %>">
	<input type="hidden" name="hidTenpoNm">
    <input type="hidden" name="hidDateSeikyuSime" value="<% =agstrDateSeikyuSime %>">
	</form>
	</center>
</body>
</html>
<%
end sub


function afGetWkData
'************************************************************************
'*  関数名      : function afGetWkData()
'*  機能概要    : ワーク取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・軽減税率対応前が問題ないように修正 by 吉村
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
	
	afGetWkData = False
	
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SESSIONID]"        '0  IDX_SESSIONID
    xSql = xSql & ",[作成日時]"         '1  IDX_CREATEDATE
    xSql = xSql & ",[請求書番号]"       '2  IDX_SEIKYUSHONO
    xSql = xSql & ",[請求先企業CD]"     '3  IDX_ZEEKIGYOCD
    xSql = xSql & ",[請求先企業名称]"   '4  IDX_ZEEKIGYONM
    xSql = xSql & ",[正式名称]"         '5  IDX_SEIKYUNAME
    xSql = xSql & ",[請求額]"           '6  IDX_KINGAKU
    xSql = xSql & ",[消費税額]"         '7  IDX_ZEIGAKU
    xSql = xSql & ",[請求額合計]"       '8  IDX_ZEIKOMIGAKU
    xSql = xSql & ",[FC請求締日]"       '9  IDX_FCSIMEBI
    xSql = xSql & ",[行番号]"           '10 IDX_GYONO
    xSql = xSql & ",[対象店舗企業CD]"   '11 IDX_TENPOKIGYOCD
    xSql = xSql & ",[店舗CD]"           '12 IDX_TENPOCD
    xSql = xSql & ",[店舗名称]"         '13 IDX_TENPONM
    xSql = xSql & ",[仕入先CD]"         '14 IDX_SHIIRECD
    xSql = xSql & ",[日付]"             '15 IDX_HIDUKE
    xSql = xSql & ",[合計区分]"         '16 IDX_GOKEIKUBUN
    xSql = xSql & ",[請求区分]"         '17 IDX_SEIKYUKUBUN
    xSql = xSql & ",[請求項目]"         '18 IDX_KOUMOKU
    xSql = xSql & ",[請求明細金額]"     '19 IDX_MEISAIKINGAKU
    xSql = xSql & ",[明細消費税]"       '20 IDX_MEISAIZEIGAKU
    xSql = xSql & ",[明細区分]"         '21 IDX_MEISAIKUBUN
    xSql = xSql & ",[税率区分]"         '22 IDX_TAXRATEKUBUN
    xSql = xSql & " FROM [WO_FC請求書明細] WITH(NOLOCK)"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
	xSql = xSql & " AND 請求書番号=" & agintSeikyushoNo
	xSql = xSql & " AND 行番号=" & agintGyoNo
    Call csWriteDebugLog("afGetWkData(pop2.asp)", "【SQL】" & xSql)
	
	select case cfMkArraySearchData(xSql,xRecCont,agWorkData,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1081)
		call csOutputLogTxt(err.number, "afGetWkData(pop2.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		asHTMLComment(xSql)
		call asDisplayMsg(2081)
		exit function
	end select
	
	agstrKoumoku = agWorkData(IDX_KOUMOKU,0)
	agstrKingaku = agWorkData(IDX_MEISAIKINGAKU,0)
	agstrHiduke = agWorkData(IDX_HIDUKE,0)
	agstrKigyoTenpoCd = agWorkData(IDX_TENPOKIGYOCD,0)
	agstrTenpoCd = agWorkData(IDX_TENPOCD,0)
	agintMeisaiKbn = agWorkData(IDX_MEISAIKUBUN,0)
    agintTaxRateKbn = agWorkData(IDX_TAXRATEKUBUN,0)
    If IsNull(agintTaxRateKbn) Then
        agintTaxRateKbn = 1
    End If
	
	afGetWkData = True
	
end function


function afGetTenpoData
'************************************************************************
'*  関数名      : function afGetTenpoData()
'*  版数        : 001
'*  機能概要    : 店舗情報を取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
	
	afGetTenpoData = False
	
	xSql = "SELECT TBL_対象店舗.企業CD,TBL_対象店舗.店舗CD,TBL_対象店舗.店舗名称 FROM ("
	xSql = xSql & " SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗"
	xSql = xSql & " WHERE 企業CD=" & Session("wk_ComCD") & " AND FCｵｰﾅｰ企業CD = " & agintFCZeeCd
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & Session("wk_ComCD") & " AND 企業CD = " & agintFCZeeCd
	xSql = xSql & ") TBL_対象店舗  "
	xSql = xSql & " left join M_企業修正"
	xSql = xSql & "   on  TBL_対象店舗.企業CD=M_企業修正.企業CD"
	xSql = xSql & " left join M_店舗詳細 "
	xSql = xSql & "   on  TBL_対象店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   and TBL_対象店舗.店舗CD = M_店舗詳細.店舗CD "	
	xSql = xSql & " where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	xSql = xSql & "       then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "       else '9999/99/99' end)>='" & apstrStartDay & "'"	
	
	select case cfMkArraySearchData(xSql,xRecCont,agTenpoData,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1082)
		call csOutputLogTxt(err.number, "afGetTenpoData(pop2.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		call asDisplayMsg(2082)
		exit function
	end select
	
	afGetTenpoData = True
	
end function


function afGetSeikyuKobetuData
'************************************************************************
'*  関数名      : function afGetSeikyuKobetuData()
'*  機能概要    : 個別請求設定を取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'*              : Rev 19.9.26  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能・10月以降を軽減税率対応 by 吉村
'************************************************************************
Dim xSql		'SQL文
	
	afGetSeikyuKobetuData = False
	
	xSql = ""
	xSql = xSql & "SELECT 請求内容,請求金額,発生区分,明細区分"
	xSql = xSql & ",税率区分"
	xSql = xSql & " FROM M_FC個別請求設定"
	xSql = xSql & " WHERE 企業CD=" & Session("wk_ComCD") & " AND FCｵｰﾅｰ企業CD = " & agintFCZeeCd
	xSql = xSql & " ORDER BY 行番号"
    Call csWriteDebugLog("afGetSeikyuKobetuData(pop2.asp)", "【SQL】" & xSql)
	
	select case cfMkArraySearchData(xSql,agSeikyuKobetuCount,agSeikyuKobetuData,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1083)
		call csOutputLogTxt(err.number, "afGetSeikyuKobetuData(pop2.asp):" & err.Description & "【SQL】" & xSql, "Error","gof030")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		agSeikyuKobetuCount = 0
		'asHTMLComment(xSql)
		'call asDisplayMsg(2083)
		'exit function
	end select
	
	afGetSeikyuKobetuData = True
	
end function


function afGetRequestInt(xRequestKey, xMinInt, xMaxInt)
'************************************************************************
'*  関数名      : afGetRequestInt()
'*  版数        : 001
'*  機能概要    : RequestからのInt値返却
'*  引数        : xRequestKey:キー
'*              : xMinInt:最小値
'*              : xMaxInt:最大値
'*  戻り値      : RequestのInt値
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
Dim xInt
	if IsNumeric(Request(xRequestKey)) then
		xInt = CInt(Request(xRequestKey))
		if IsNumeric(Request(xMinInt)) then
			if xInt < xMinInt then
				Err.Number = 99
				Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
			end if
		end if
		if IsNumeric(Request(xMaxInt)) then
			if xInt > xMaxInt then
				Err.Number = 99
				Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
			end if
		end if
		afGetRequestInt = xInt
	else
		Err.Number = 99
		Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
	end if
end function

function afGetRequestLng(xRequestKey)
	if IsNumeric(Request(xRequestKey)) then
		afGetRequestLng = CLng(Request(xRequestKey))
	else
		Err.Number = 99
		Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
	end if
end function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/30 Ver 6.8.30 新規作成  by T.Yoshimura
'************************************************************************
Dim apstrMsg

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	select case apintMsgCd
	Case 1
		apstrMsg = "現在、他のユーザが請求締処理実行中です。終了までお待ちください<br>"
		apstrMsg = apstrMsg & "長時間終了しない場合は管理者にご連絡ください"
	Case 5
		apstrMsg = "請求処理対象が選択されていません"
	Case 6
		apstrMsg = "請求データが作成されました。請求金額の追加修正等ある場合は検索後入力してください"
	Case 7
		apstrMsg = "確定処理対象が選択されていません。"
	Case 60
		apstrMsg = "正常に登録が完了しました。"
	Case 99
		apstrMsg = "不正データです。"
	Case 200
		apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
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
			<br>
			<input type=button value="閉じる" style="WIDTH: 90px" onclick="parent.close()">
		</td>
	</tr>
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End sub


Sub asHTMLComment(xMsg)
	Response.Write vbCRLF & "<!--" & xMsg & "-->"
End sub
%>

