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
'*  ファイル名		: kensaku.asp
'*  版数			: 005
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴		: 2002/10/02 Rev1.0.0 新規作成 by 宮城
'*					: 2003/04/10 Rev1.1.0 分類別条件追加 by toho大森
'*					: 2010/04/02 Ver 003 ログ出力を追加 by 鈴木
'*					: 2010/06/02 Rev 10.6.2 画面選択項目「出力区分」追加 by 樋野
'*					: 2010/11/22 Rev 10.11.22 ロケーション対応 by 鈴木
'*					: 2010/12/27 Rev 10.12.27 年の期間を変更 by 土井
'*					: 2011/10/13 Rev 11.10.13 日付範囲指定、表示単位の追加 by 酒匂
'*					: Rev 12.6.11 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	'■ 変数宣言
	Dim apintErrCd
	Dim aplngShiireCd
	Dim aplngEigyoshoCd
	'企業一覧用配列
	Dim aparrKigyoDataTbl()
	Dim apintKigyoDataCnt
	'ロケーション一覧用配列
	Dim aparrLocationDataTbl()
	Dim apintLocationDataCnt
	
	Dim apstrLblNouhinbiDate	'納品日ラベル
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script src="../../common/javascript/calender.js"></script>
<script src="../../common/javascript/jquery.js"></script>
</head>
<%
	'主処理
    Call asMain

Sub asMain()
'************************************************************************
'*  関数名		: Sub asMain() 
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2002/10/02 Ver 001 新規作成 by 宮城
'*				: Rev 12.6.11 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	
	'ｾｯｼｮﾝ値のｾｯﾄ
	aplngShiireCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	If isnull(Session("wk_BrcCD")) Then
		aplngEigyoshoCd = 0
	Else
		aplngEigyoshoCd = Session("wk_BrcCD")
	End If
	
	'企業一覧データ取得
	If Not afGetKigyo() Then
		Call asErr_HTML()
		Exit Sub
	End If
	
	'ロケーション一覧データ取得
	If Not afGetLocation() Then
		Call asErr_HTML()
		Exit Sub
	End If
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate() Then
		Call asErr_HTML()
		Exit Sub
	End If
	
	'javascript書出
	Call asJavascript()
	
	'HTML作成
	Call asEditHtml
	
End Sub

Function afGetKigyo()
'************************************************************************
'*  関数名		: Function afGetKigyo() 
'*  版数		: 001
'*  機能概要	: 企業一覧取得処理
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: 2002/10/02 Ver 001 新規作成 by 宮城
'************************************************************************
	Dim xSql
	
	afGetKigyo = False
	
	xSql = ""
	xSql = xSql & "SELECT M_企業仕入先.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & "  FROM M_企業仕入先"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
	xSql = xSql & " WHERE 仕入先CD = " & aplngShiireCd
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業仕入先.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintKigyoDataCnt, aparrKigyoDataTbl, True)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr110")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	'正常終了
	afGetKigyo = True
End Function

Function afGetLocation()
'************************************************************************
'*  関数名		: Function afGetLocation() 
'*  版数		: 001
'*  機能概要	: ロケーション一覧取得処理
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: 2002/10/02 Ver 001 新規作成 by 宮城
'************************************************************************
	Dim xSql
	
	afGetLocation = False
	
	xSql = ""
	xSql = xSql & "SELECT 棚番"
	xSql = xSql & "     , ﾛｹｰｼｮﾝ名称"
	xSql = xSql & "     , 表示順"
	xSql = xSql & "  FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & " WHERE 仕入先CD = " & aplngShiireCd
	xSql = xSql & "   AND 営業所CD = " & aplngEigyoshoCd
	xSql = xSql & "  UNION "
	xSql = xSql & " SELECT 99999 AS 棚番"
	xSql = xSql & "	     , '未設定' AS ﾛｹｰｼｮﾝ名称"
	xSql = xSql & "	     , 99999 AS 表示順"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順, 棚番, ﾛｹｰｼｮﾝ名称"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintLocationDataCnt, aparrLocationDataTbl, True)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetLocation(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr110")
			Exit Function
	End Select
	
	'正常終了
	afGetLocation = True
End Function

Function afGetLblNouhinbiDate()
'************************************************************************
'*  関数名		: Function afGetLblNouhinbiDate()
'*  機能概要	: 納品日ラベル取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*	更新履歴	: Rev 12.6.11 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=2"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

Sub asJavascript()
'************************************************************************
'*  関数名		: Sub asJavascript()
'*  機能概要	: JavaScript関数呼び出し
'*  引数		: 無し
'*  備考		: 
'*	更新履歴	: Rev 12.6.11 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	'クッキー値操作JavaScriptを作成
	Call csGetCookie
	Call csSetCookie
%>
<script language="javascript">
<!--

history.forward();

// 日付変更時に曜日をセット
function afGetYoubi()
{
	<% csGetDayname "frmSearch.selYear", "frmSearch.selMonth", "frmSearch.selDay", "Youbi"%>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "frmSearch.selYearTo", "frmSearch.selMonthTo", "frmSearch.selDayTo", "YoubiTo"%>
	return true;
}

// 発注日妥当チェック(command.aspから呼び出し)
function afChkHattyuDate()
{
	<% csChkDate "frmSearch.selYear", "frmSearch.selMonth", "frmSearch.selDay" %>
	<% csChkDate "frmSearch.selYearTo", "frmSearch.selMonthTo", "frmSearch.selDayTo" %>	
	<% csDatecompare "frmSearch.selYear","frmSearch.selMonth","frmSearch.selDay","frmSearch.selYearTo","frmSearch.selMonthTo","frmSearch.selDayTo" %>	
	//指定期間が１ヶ月以内であること
	var xDateFr = frmSearch.selYear.value + frmSearch.selMonth.value + frmSearch.selDay.value;
	var xDateTo = frmSearch.selYearTo.value  + frmSearch.selMonthTo.value +  frmSearch.selDayTo.value;
	var xDateHani;	
	//１日～末日
	if (frmSearch.selDay.value == "01"){
		if (frmSearch.selYear.value + frmSearch.selMonth.value !== frmSearch.selYearTo.value  + frmSearch.selMonthTo.value){
			alert("一ヶ月以内を指定できます");
			frmSearch.selYearTo.focus();
			return false;
		}
	}
	//１日以外はselDayFromの翌月の前日迄
	else
	{
		//12月
		if (frmSearch.selMonth.value == "12"){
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


// 表示条件クリック時処理
function afOnClickRdoDisp(xValue)
{
	switch (parseInt(xValue)) {
		// 店舗別
		case 0:
			// 出力区分
			document.frmSearch.rdoOutput[2].checked = true;
			document.frmSearch.rdoOutput[0].disabled = true;
			document.frmSearch.rdoOutput[1].disabled = true;
			// ﾛｹｰｼｮﾝ
			if (document.frmSearch.rdoLocation[2].checked == true) {
				document.frmSearch.rdoLocation[0].checked = true;
			}
			document.frmSearch.rdoLocation[2].disabled = true;
			break;
		
		// 食材別、分類別
		case 1:
		case 2:
			// 出力区分
			document.frmSearch.rdoOutput[0].disabled = false;
			document.frmSearch.rdoOutput[1].disabled = false;
			// ﾛｹｰｼｮﾝ
			document.frmSearch.rdoLocation[2].disabled = false;
			break;
	}
}

//日付指定により、納品日と発注日の表示切替
function onClickRdoHizuke(xValue)
{
	var str
	if (parseInt(xValue) == 1) {
		str = "<% = apstrLblNouhinbiDate %>";
	} else {
		str = "発注日";
	}
	document.getElementById("hidukeName").innerHTML = str;
}

//クッキー保存
function asjSetCookie()
{
	var i
	var rdoDispValue
	var rdoOutputValue
	var rdoDateValue
	var rdoLocationValue
	var rdoTaniValue
	
	for (i = 0; i < document.frmSearch.rdoDisp.length; i++ ) {
		if (document.frmSearch.rdoDisp[i].checked) {
			rdoDispValue = document.frmSearch.rdoDisp[i].value;
		}
	}
	for (i = 0; i < document.frmSearch.rdoOutput.length; i++ ) {
		if (document.frmSearch.rdoOutput[i].checked) {
			rdoOutputValue = document.frmSearch.rdoOutput[i].value;
		}
	}
	for (i = 0; i < document.frmSearch.rdoHizuke.length; i++ ) {
		if (document.frmSearch.rdoHizuke[i].checked) {
			rdoDateValue = document.frmSearch.rdoHizuke[i].value;
		}
	}
	for (i = 0; i < document.frmSearch.rdoLocation.length; i++ ) {
		if (document.frmSearch.rdoLocation[i].checked) {
			rdoLocationValue = document.frmSearch.rdoLocation[i].value;
		}
	}
	for (i = 0; i < document.frmSearch.rdoTani.length; i++ ) {
		if (document.frmSearch.rdoTani[i].checked) {
			rdoTaniValue = document.frmSearch.rdoTani[i].value;
		}
	}	
	csSetCookie("gjr110rdoDisp"    , rdoDispValue);
	csSetCookie("gjr110rdoOutput"  , rdoOutputValue);
	csSetCookie("gjr110rdoData"    , rdoDateValue);
	csSetCookie("gjr110rdoLocation", rdoLocationValue);
	csSetCookie("gjr110rdoTani"    , rdoTaniValue);
}

//カレンダー表示
function asjSetCalender(vValue) {
	var vSelYear  = "selYear" + vValue;
	var vSelMonth = "selMonth" + vValue;
	var vSelDate  = "selDay" + vValue;
	if (vValue ==''){	
		var vTitle = hidukeName.innerHTML + 'FROM';
	}else{	
		var vTitle = hidukeName.innerHTML + 'TO';
	}
	var vDefaultDate = null;
	if (vValue ==''){
		var vCallBackFnc = afGetYoubi;
	}else{		
		var vCallBackFnc = afGetYoubiTo;
	}
	var vStartDate = <% = Year(Now) - 1 %>;
	var vEndDate = <% = Year(Now) + 1 %>;
	var vTop = "0px";
	var vLeft = "30px";
	csSetCalender(vSelYear, vSelMonth, vSelDate, vTitle, vDefaultDate, vCallBackFnc, vStartDate, vEndDate, vTop, vLeft);
}

//入力リセット処理
function asjResetKensaku() {
	frmSearch.reset();
	afGetCookie();
}
//初期化処理
function asjInitialize(xDispIgnore, xHidukeIgnore) {
var xDisp = $("input[name=rdoDisp]:checked").val();
var xHiduke = $("input[name=rdoHizuke]:checked").val();
	afOnClickRdoDisp(xDisp);
	onClickRdoHizuke(xHiduke);
	afGetYoubi();
	afGetYoubiTo();
}

// クッキー取得
function afGetCookie() {
	var i
	var rdoDispValue = csGetCookie("gjr110rdoDisp");
	var rdoOutputValue = csGetCookie("gjr110rdoOutput");
	var rdoDateValue = csGetCookie("gjr110rdoData");
	var rdoLocationValue = csGetCookie("gjr110rdoLocation");
	var rdoTaniValue = csGetCookie("gjr110rdoTani");

	for (i = 0; i < document.frmSearch.rdoDisp.length; i++ ) {
		if (document.frmSearch.rdoDisp[i].value == rdoDispValue) {
			document.frmSearch.rdoDisp[i].checked = true;
		}
	}
	for (i = 0; i < document.frmSearch.rdoOutput.length; i++ ) {
		if (document.frmSearch.rdoOutput[i].value == rdoOutputValue) {
			document.frmSearch.rdoOutput[i].checked = true;
		}
	}
	for (i = 0; i < document.frmSearch.rdoHizuke.length; i++ ) {
		if (document.frmSearch.rdoHizuke[i].value == rdoDateValue) {
			document.frmSearch.rdoHizuke[i].checked = true;
		}
	}
	for (i = 0; i < document.frmSearch.rdoLocation.length; i++ ) {
		if (document.frmSearch.rdoLocation[i].value == rdoLocationValue) {
			document.frmSearch.rdoLocation[i].checked = true;
		}
	}
	for (i = 0; i < document.frmSearch.rdoTani.length; i++ ) {
		if (document.frmSearch.rdoTani[i].value == rdoTaniValue) {
			document.frmSearch.rdoTani[i].checked = true;
		}
	}
	asjInitialize(rdoDispValue, rdoDateValue);

}

-->
</script>
<%
End Sub

Sub asEditHtml()
'************************************************************************
'*  関数名		: Sub asEditHtml() 
'*  版数		: 001
'*  機能概要	: HTML作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2002/10/02 Rev 1.0.0 新規作成 by 宮城
'*				: 2010/06/02 Rev 10.6.2 画面選択項目「出力区分」追加 by 樋野
'*				: 2011/10/13 Rev 11.10.13 日付範囲指定・カレンダー機能追加、表示単位の追加 by 酒匂
'************************************************************************
	Dim xIdx	'インデックス
	'システム年月日保持変数
	Dim xintY
	Dim xintM
	Dim xintD
	'Cookie値保持変数
	Dim xstrCookieRdoDisp		'表示条件
	Dim xstrCookieRdoOutput		'出力区分
	Dim xstrCookieRdoData		'日付指定
	Dim xstrCookieRdoLocation	'ロケーション
	Dim xstrCookieRdoTani	    '単位
	
	'現在のシステム年月日を取得
	xintY = CInt(DatePart("yyyy", Now()))
    xintM = CInt(DatePart("m", Now()))
    xintD = CInt(DatePart("d", Now()))
    
    'Cookie値取得
	'　表示条件
	xstrCookieRdoDisp = Request.Cookies("gjr110rdoDisp")
	If xstrCookieRdoDisp = "" Then
		xstrCookieRdoDisp = "0"
	End If
	'　出力区分
	xstrCookieRdoOutput = Request.Cookies("gjr110rdoOutput")
	If xstrCookieRdoOutput = "" Then
		xstrCookieRdoOutput = "2"
	End If
	'　日付指定
	xstrCookieRdoData = Request.Cookies("gjr110rdoData")
	If xstrCookieRdoData = "" Then
		xstrCookieRdoData = "1"
	End If
	'　ﾛｹｰｼｮﾝ
	xstrCookieRdoLocation = Request.Cookies("gjr110rdoLocation")
	If xstrCookieRdoLocation = "" Then
		xstrCookieRdoLocation = "0"
	End If	
	'　単位
	xstrCookieRdoTani = Request.Cookies("gjr110rdoTani")
	If xstrCookieRdoTani = "" Then
		xstrCookieRdoTani = "0"
	End If
	
%>
<body onload="asjInitialize(<%= xstrCookieRdoDisp%>,<%= xstrCookieRdoData%>);">
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px;left:400px; background-color:white;">
</div>
<form action="crw.asp" method="POST" name="frmSearch" target="fraCrw">
	<table width="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="center">
		<td>
			<table width="560px" BORDER="1" CELLSPACING="1" bordercolor="#808080" bordercolordark="#C0C0C0" bordercolorlight="#8DBC8F">
			<%'表示条件(rdoDisp) - 0:店舗別 1:食材別 2:分類別%>
			<tr>
				<td width="80px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">表示条件</font>
				</td>
	            <td width="400px" bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="rdoDisp_0">
						<input type="radio" value="0" name="rdoDisp" id="rdoDisp_0" onclick="afOnClickRdoDisp(this.value);"
						 <%If xstrCookieRdoDisp = "0" Then Response.Write("checked") End If%>>店舗別
					</label>
					<label for="rdoDisp_1">
						<input type="radio" value="1" name="rdoDisp" id="rdoDisp_1" onclick="afOnClickRdoDisp(this.value);"
						 <%If xstrCookieRdoDisp = "1" Then Response.Write("checked") End If%>>食材別
					</label>
					<label for="rdoDisp_2">
						<input type="radio" value="2" name="rdoDisp" id="rdoDisp_2" onclick="afOnClickRdoDisp(this.value);"
						 <%If xstrCookieRdoDisp = "2" Then Response.Write("checked") End If%>>分類別
					</label>
	            </td>
	            <!-- 入力リセットボタン追加 -->
	            <td width="80px" bgcolor="<% = REFER_TABLE_FIELD %>">
					<input type="button" name="btnReset" id="btnReset" value="入力リセット" style="width: 80px;" onclick="asjResetKensaku();" />
				</td>	            
			</tr>
			<%'出力区分(rdoOutput) - 0:企業単位 1:店舗単位 2:全企業%>
			<tr>
				<td width="80px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">出力区分</font>
				</td>
			    <td width="480px" bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2">
					<label for="rdoOutput_0">
						<input type="radio" value="0" name="rdoOutput" id="rdoOutput_0"
						 <%If xstrCookieRdoOutput = "0" Then Response.Write("checked") End If%>>企業単位
					</label>
					<label for="rdoOutput_1">
						<input type="radio" value="1" name="rdoOutput" id="rdoOutput_1"
						 <%If xstrCookieRdoOutput = "1" Then Response.Write("checked") End If%>>店舗単位
					</label>
					<label for="rdoOutput_2">
						<input type="radio" value="2" name="rdoOutput" id="rdoOutput_2"
						 <%If xstrCookieRdoOutput = "2" Then Response.Write("checked") End If%>>全企業
					</label>
				</td>
			</tr>
			<%'日付指定(rdoHizuke) - 1:納品日 0:発注日%>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">日付指定</font>
				</td>
	            <td bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2">
					<label for="rdoHizuke_1">
						<input type="radio" value="1" name="rdoHizuke" id="rdoHizuke_1" onclick="onClickRdoHizuke(this.value);"
						 <%If xstrCookieRdoData = "1" Then Response.Write("checked") End If%>><% = apstrLblNouhinbiDate %>指定
					</label>
					<label for="rdoHizuke_0">
						<input type="radio" value="0" name="rdoHizuke" id="rdoHizuke_0" onclick="onClickRdoHizuke(this.value);"
						 <%If xstrCookieRdoData = "0" Then Response.Write("checked") End If%>>発注日指定
					</label>
				</td>
			</tr>
			<%'納品/発注日(selYear, selMonth, selDay)%>
			<% 'Rev 11.10.13 単日指定→範囲指定に変更、カレンダー機能追加 %>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white"><label id="hidukeName"><% = apstrLblNouhinbiDate %></label></font>
				</td>
				<td bgcolor=<% = REFER_TABLE_FIELD %> colspan="2">
					<table width="480px"  height="26px" border="0" cellpadding="0" cellspacing="0" valign="middle">
					<tr>
						<td width="210px;">				
							<select size="1" name="selYear" id="selYear" style="width:55px;" onchange="afGetYoubi();">
								<% 'Rev 10.12.27 年の期間を「前年-ｼｽﾃﾑ年-翌年」に変更 %>
								<%For xIdx = (xintY - 1) To (xintY + 1)%>
								<option value="<%= xIdx%>" <%If xIdx = xintY Then Response.Write("selected") End If%>><%= xIdx%></option>
								<%Next%>
							</select>年
							<select size="1" name="selMonth" id="selMonth" style="width:40px" onchange="afGetYoubi();">
								<%For xIdx = 1 To 12%>
								<option value="<%= Right("00" & xIdx, 2)%>" <%If xIdx = xintM Then Response.Write("selected") End If%>><%= xIdx%></option>
								<%Next%>
							</select>月
							<select size="1" name="selDay" id="selDay"style="width:40px" onchange="afGetYoubi();">
								<%For xIdx = 1 To 31%>
								<option value="<%=  Right("00" & xIdx, 2)%>" <%If xIdx = xintD Then Response.Write("selected") End If%>><%= xIdx%></option>
								<%Next%>
							</select>日
							<font id="Youbi"></font>
						</td>
						<td width="40px;">							
							<img src="../images/calender.gif" id="imgCalender" style="width:15px;height:14px;cursor:hand" onclick="asjSetCalender('');" WIDTH="15" HEIGHT="14">　～　
						</td>
						<td width="210px;">		
							<select size="1" name="selYearTo" id="selYearTo" style="width:55px;" onchange="afGetYoubiTo();">
								<%For xIdx = (xintY - 1) To (xintY + 1)%>
								<option value="<%= xIdx%>" <%If xIdx = xintY Then Response.Write("selected") End If%>><%= xIdx%></option>
								<%Next%>
							</select>年
							<select size="1" name="selMonthTo" id="selMonthTo" style="width:40px" onchange="afGetYoubiTo();">
								<%For xIdx = 1 To 12%>
								<option value="<%= Right("00" & xIdx, 2)%>" <%If xIdx = xintM Then Response.Write("selected") End If%>><%= xIdx%></option>
								<%Next%>
							</select>月
							<select size="1" name="selDayTo" id="selDayTo" style="width:40px" onchange="afGetYoubiTo();">
								<%For xIdx = 1 To 31%>
								<option value="<%=  Right("00" & xIdx, 2)%>" <%If xIdx = xintD Then Response.Write("selected") End If%>><%= xIdx%></option>
								<%Next%>
							</select>日
							<font id="YoubiTo"></font>				
						</td>
						<td width="">							
							<img src="../images/calender.gif" id="imgCalender" style="width:15px;height:14px;cursor:hand" onclick="asjSetCalender('To');" WIDTH="15" HEIGHT="14">
						</td>
					</tr>
					</table>				
				</td>
			</tr>
			<%'企業選択(selKigyo) - NOSELECT:選択なし, その他:選択企業CD%>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">企業名称</font>
				</td>
	            <td bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2">
					<select name="selKigyo" style="width:100%">
						<%Call csMakeList(aparrKigyoDataTbl, 0, 1, Null, True, apintKigyoDataCnt)%>
					</select>
	            </td>
			</tr>
			<%'ロケーション - NOSELECT:選択なし, その他:選択棚番%>
			<tr>
				<td rowspan="2"  align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">ﾛｹｰｼｮﾝ</font>
				</td>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2">
					<select name="selLocation" style="width:100%">
						<%Call csMakeList(aparrLocationDataTbl, 0, 1, Null, True, apintLocationDataCnt)%>
					</select>
				</td>
			</tr>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2">
					<label for="rdoLocation_0">
						<input type="radio" name="rdoLocation" id="rdoLocation_0" value="0"
						 <%If xstrCookieRdoLocation = "0" Then Response.Write("checked") End If%>>非表示
					</label>
					<label for="rdoLocation_1">
						<input type="radio" name="rdoLocation" id="rdoLocation_1" value="1"
						 <%If xstrCookieRdoLocation = "1" Then Response.Write("checked") End If%>>表示(ﾍｯﾀﾞ)
					</label>
					<label for="rdoLocation_2">
						<input type="radio" name="rdoLocation" id="rdoLocation_2" value="2"
						 <%If xstrCookieRdoLocation = "2" Then Response.Write("checked") End If%>>表示(明細)
					</label>
				</td>
			</tr>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">表示単位</font>
				</td>			
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2">
					<label for="rdoTani_0">
						<input type="radio" name="rdoTani" id="rdoTani_0" value="0"
						 <%If xstrCookieRdoTani = "0" Then Response.Write("checked") End If%>>単価単位
					</label>
					<label for="rdoTani_1">
						<input type="radio" name="rdoTani" id="rdoTani_1" value="1"
						 <%If xstrCookieRdoTani = "1" Then Response.Write("checked") End If%>>発注単位
					</label>
				</td>
			</tr>			
			</table>
			<table width="560px">
			<tr>
				<td>※企業選択時は帳票には企業計は表示されません。</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
</form>
</body>
</html>
<%
End Sub
%>


<%
Sub asErr_HTML()
'************************************************************************
'*  関数名		: Sub asErr_HTML() 
'*  版数		: 001
'*  機能概要	: エラーのHTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2002/10/02 Rev1.0.0 新規作成 by 宮城
'************************************************************************
	Dim xMsg
	
	Select Case apintErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください"
	End Select
	
%>
<body>
<table width="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><strong><%= xMsg%></strong></font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>