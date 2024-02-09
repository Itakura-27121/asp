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
'*  ファイル名	: kensaku.asp
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴	: 2006/01/17 Ver 001 版数を001とする  by toho大森
'*				: 2007/04/03 Ver 7.3.16 アスピット請求対応  by 飯塚
'*				: 2009/04/24 Rev 9.4.24 アスピット請求改善 by 田中
'*              : Rev 15.7.22 No.15_024 請求業務改善対応 by 森川
'*				: Rev 15.8.19 No.15_024 請求業務改善(二次) 検索条件追加、請求マスタ履歴保持対応 by 森川
'*              : Rev 22.6.13  V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153）by 横尾
'*              : Rev 23.9.4  V2A9-467 アスピットからの請求書におけるレイアウト変更(s-1211) 適格請求書開始日取得 by 山下
'*              : Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	'変数宣言
	Dim apintErrCd	'エラー処理コード
	Dim apWkTime
	'請求コントロールマスタ
	Dim apstrMstSeiYM_Kigyo		      '企業請求対象年月
	Dim apstrMstSeiYM_Gyosya	      '業者請求対象年月
	Dim apstrMstSeiYM_Maker		      'メーカー請求対象年月
	Dim apstrInvoiceStartDate         '適格請求書開始日
	Dim apstrZeroSeikyuSyoStopMonth   'ゼロ円請求書発行停止年月
	
%>


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
    history.forward();

    //標準関数
<%
    call csFuncIsCode
%>

//表示件数セット
function asSetCookie(jKensu)
{		
	csSetCookie("DefaultKensu",jKensu);
}

//デフォルト表示件数の取得
function asSetKensu()
{
	var jKensu = csGetCookie("DefaultKensu");
	if (jKensu==""){jKensu=15;}
		
	frmKensaku.selHyoujiKensuList.value=jKensu;
}

var Win;

//出力用aspをオープンする
function asOpenRpt()
{	
	//RptWinは第3ｳｲﾝﾄﾞｳの名前
	Win = window.open("","RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	frmKensaku.submit();	
}

//対象期間チェック
function afTaisyobiChk()
{
	var ymf;
	var ymt;

	ymf = frmKensaku.TaishoFrom_Month.value;
	ymt = frmKensaku.TaishoTo_Month.value;
	if (frmKensaku.TaishoFrom_Year.value + ymf > 
		frmKensaku.TaishoTo_Year.value   + ymt){
		alert("日付の範囲指定が誤っています");
		return false;
	}

	//適格請求書開始日チェック
	if (frmKensaku.TaishoFrom_Year.value + ymf < frmKensaku.hidstrInvoiceStartDate.value) {
	    if(frmKensaku.hidstrInvoiceStartDate.value <= frmKensaku.TaishoTo_Year.value   + ymt){
	        alert("適格請求書開始前と後の帳票が指定されているため出力できません。再度条件を指定してください");
	        return false;}
	}
	
	//「コード」数値チェック
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmKensaku.txtFrom" %>
	//数値チェック(From)
	<% csIsCode "document.frmKensaku.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmKensaku.txtTo" %>
	//数値チェック(To)
	<% csIsCode "document.frmKensaku.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmKensaku.txtFrom","document.frmKensaku.txtTo" %>

    //「店舗/営業所コード」数値チェック(0は入力可)
    //全角から半角へ変更(From)
	<% csToHankaku "document.frmKensaku.txtTenpoEigyoshoCDFrom" %>
    //数値チェック(From)
	if (!csFuncIsCode(document.frmKensaku.txtTenpoEigyoshoCDFrom, 0)){return false};
    //全角から半角へ変更(To)
	<% csToHankaku "document.frmKensaku.txtTenpoEigyoshoCDTo" %>
    //数値チェック(To)
	if (!csFuncIsCode(document.frmKensaku.txtTenpoEigyoshoCDTo, 0)){return false};
    //大小比較チェック
	<% csNumcompare "document.frmKensaku.txtTenpoEigyoshoCDFrom","document.frmKensaku.txtTenpoEigyoshoCDTo" %>
	
	//「請求書番号」数値チェック
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmKensaku.txtSeiNoFrom" %>
	//数値チェック(From)
	<% csIsCode "document.frmKensaku.txtSeiNoFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmKensaku.txtSeiNoTo" %>
	//数値チェック(To)
	<% csIsCode "document.frmKensaku.txtSeiNoTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmKensaku.txtSeiNoFrom","document.frmKensaku.txtSeiNoTo" %>
	
	//「名称」チェック
	//名称検索SQLチェック
	<% csChkSQL "document.frmKensaku.txtKana" %>

    //「出力条件・日付」チェック
    var J_MAX_YEAR = 2999;  //最大年
    //日付妥当性チェック(FROM)
    <% csToHankaku "document.frmKensaku.MstChangeKikanFrom_Year" %>			//全角⇒半角
	<% csIsCode "document.frmKensaku.MstChangeKikanFrom_Year" %>		    //数値チェック
	<% csChkDate "document.frmKensaku.MstChangeKikanFrom_Year", _
	            "document.frmKensaku.MstChangeKikanFrom_Month", _
                "document.frmKensaku.MstChangeKikanFrom_Day" %>             //日付妥当性チェック
    if(document.frmKensaku.MstChangeKikanFrom_Year.value > J_MAX_YEAR ){
        alert("日付の設定が誤っています");
        document.frmKensaku.MstChangeKikanFrom_Year.focus();
        return false;
	}
    //日付妥当性チェック(TO)
    <% csToHankaku "document.frmKensaku.MstChangeKikanTo_Month" %>			//全角⇒半角
	<% csIsCode "document.frmKensaku.MstChangeKikanTo_Year" %>		    //数値チェック
	<% csChkDate "document.frmKensaku.MstChangeKikanTo_Year", _
                "document.frmKensaku.MstChangeKikanTo_Month", _
                "document.frmKensaku.MstChangeKikanTo_Day" %>             //日付妥当性チェック    
    if(document.frmKensaku.MstChangeKikanTo_Year.value > J_MAX_YEAR ){
        alert("日付の設定が誤っています");
        document.frmKensaku.MstChangeKikanTo_Year.focus();
        return false;
    }
    //日付大小チェック
    <% csDatecompare "document.frmKensaku.MstChangeKikanFrom_Year", _
                "document.frmKensaku.MstChangeKikanFrom_Month", _
                "document.frmKensaku.MstChangeKikanFrom_Day", _
                "document.frmKensaku.MstChangeKikanTo_Year", _
                "document.frmKensaku.MstChangeKikanTo_Month", _
                "document.frmKensaku.MstChangeKikanTo_Day" %>  




	return true;
}

//年月選択を指定値に変更
function asChgSelYM(vYear, vMonth)
{
	frmKensaku.TaishoFrom_Year.value  = vYear;
	frmKensaku.TaishoFrom_Month.value = vMonth;
	frmKensaku.TaishoTo_Year.value    = vYear;
	frmKensaku.TaishoTo_Month.value   = vMonth;
}

//曜日名表示(From)
function afGetYoubi_F()
{
	
    <% csGetDayname "document.frmKensaku.idMstChangeKikanFrom_Y", _
    "document.frmKensaku.idMstChangeKikanFrom_M", _
    "document.frmKensaku.idMstChangeKikanFrom_D","idMstChangeKikanFrom_W" %>
return true;
}
//曜日名表示(To)
function afGetYoubi_T()
{
	
    <% csGetDayname "document.frmKensaku.idMstChangeKikanTo_Y", _
    "document.frmKensaku.idMstChangeKikanTo_M", _
    "document.frmKensaku.idMstChangeKikanTo_D","idMstChangeKikanTo_W" %>
return true;
}

-->
</script>
</head>

<%
	'クッキー操作関数呼び出し
	Call csSetCookie
	Call csGetCookie
	
	'主処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2006/01/17 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'検索条件の業態データ取得
	If Not afGetSeiCtrl() Then
		Call asErrorHTML
		Exit Sub
	End If

	'M_コントロール.適格請求書開始日取得
	If Not afGetInvoiceStartDate() Then
		Call asErrorHTML
		Exit Sub
	End If
	

	'システム日付取得
	apWkTime = cfSetDatetime()
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Function afGetSeiCtrl()
'************************************************************************
'*  関数名　　: Function afGetSeiCtrl() 
'*  版数　　　: 001
'*  機能概要　: 請求コントロールマスタのデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/17 Ver 001 版数を001とする  by toho大森
'*            : 2007/03/16 Ver 7.3.16 エラーログ出力追加  by 飯塚
'*            : Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xSql
	Dim xintTempDataCnt
	Dim xarrTempDataTbl()
	
	afGetSeiCtrl = False
	
	'請求コントロールマスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT 企業今回締年月, 取引先今回締年月, ﾒｰｶｰ今回締年月, ゼロ円請求書発行停止年月"
	xSql = xSql & "  FROM D_請求ｺﾝﾄﾛｰﾙ "
	xSql = xSql & " WHERE ID = 0"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asGetData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gdr060")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	'変数にセット
	apstrMstSeiYM_Kigyo          = Trim(CStr(xarrTempDataTbl(0, 0)))
	apstrMstSeiYM_Gyosya         = Trim(CStr(xarrTempDataTbl(1, 0)))
	apstrMstSeiYM_Maker          = Trim(CStr(xarrTempDataTbl(2, 0)))
	apstrZeroSeikyuSyoStopMonth  = Trim(CStr(xarrTempDataTbl(3, 0)))
	
	afGetSeiCtrl = True
	
End Function
%>

<%
Function afGetInvoiceStartDate()
'************************************************************************
'*  関数名　　: Function afGetInvoiceStartDate() 
'*  版数　　　: 001
'*  機能概要　: M_コントロール.適格請求書開始日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2023/09/04 Ver 001 版数を001とする  by 山下
'************************************************************************
	Dim xSql
	Dim xintTempDataCnt
	Dim xarrTempDataTbl()
	
	afGetInvoiceStartDate = False
	
	'請求コントロールマスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT REPLACE(CONVERT(Varchar, DATEADD(Month, -1, 適格請求書開始日), 111), '/', '') "
	xSql = xSql & "  FROM M_ｺﾝﾄﾛｰﾙ "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetInvoiceStartDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gdr060")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	'変数にセット
	apstrInvoiceStartDate  = CStr(Left(xarrTempDataTbl(0, 0), 6))
	
	afGetInvoiceStartDate = True
	
End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/17 Ver 001 版数を001とする  by toho大森
'*            : Rev 15.7.22 請求業務改善対応 by 森川
'*            : Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Const X_CON_CALENDER_PATH = "../../common_t/images/calender/calender.gif"   'カレンダー画像パス
    Dim xintY
	Dim xintM
    Dim xstrMstChangeKikanF     '請求マスタ変更期間（From）
    Dim xstrMstChangeKikanT     '請求マスタ変更期間（To）
	Dim xIdx

	'請求対象年月の初期値を取得
	xintY = CInt(Left(apstrMstSeiYM_Kigyo, 4))
	xintM = CInt(Right(apstrMstSeiYM_Kigyo, 2))

    '請求マスタ変更期間の初期値を取得
    xstrMstChangeKikanF = afGetEigyoDate(DateAdd("m", -1, Left(Date(),7) & "/01"),5)    '前月の第5営業日
    xstrMstChangeKikanT = afGetEigyoDate(Left(Date(),7) & "/01",4)    '当月の第4営業日


%>
<body onload="asSetKensu();afGetYoubi_F();afGetYoubi_T();">
<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>

<form action method="POST" name="frmKensaku">
<table height="100%" width="100%" align="center">
<tr>
	<td>
		<table width="620px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="120px" bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td nowrap width="500px" bgcolor="<% = GD_TABLE_FIELD %>">
				<select size="1" name="selHyoujiKensuList" style="width:45px" onchange="asSetCookie(this.value)">
					<%For xIdx = 5 To 50 Step 5%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
					<%next%>
				</select>件
			</td>
		</tr>
		<tr>
			<td nowrap bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">表示区分</font>
			</td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input type="radio" name="rdoKbn" value="3" onclick="asChgSelYM('<%=Left(apstrMstSeiYM_Kigyo,  4)%>', '<%=Right(apstrMstSeiYM_Kigyo,  2)%>');" checked>企業
				<input type="radio" name="rdoKbn" value="2" onclick="asChgSelYM('<%=Left(apstrMstSeiYM_Gyosya, 4)%>', '<%=Right(apstrMstSeiYM_Gyosya, 2)%>');">取引先
				<input type="radio" name="rdoKbn" value="6" onclick="asChgSelYM('<%=Left(apstrMstSeiYM_Maker,  4)%>', '<%=Right(apstrMstSeiYM_Maker,  2)%>');">メーカー
			 </td>
		</tr>
		<tr>
			<td nowrap bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">請求年月</font>
			</td>
			<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">
				<select size="1" name="TaishoFrom_Year" style="width:55px">
					<%For xIdx = (xintY - 1) To  (xintY + 1)%>
					<option value="<%= xIdx%>" <%If xIdx = xintY Then Response.Write("selected") End If%>><%=xIdx%></option>		
					<%Next%>
				</select>
				年
				<select size="1" name="TaishoFrom_Month" style="width:40px">
					<%For xIdx = 1 To  12%>
					<option value="<%= Right("00" & xIdx, 2)%>" <%If xIdx = xintM Then Response.Write("selected") End If%>><%=xIdx%></option>
					<%Next%>
				</select>
				月&nbsp;～
				<select size="1" name="TaishoTo_Year" style="width:55px">
					<%For xIdx = (xintY - 1) To  (xintY + 1)%>
					<option value="<%= xIdx%>" <%If xIdx = xintY Then Response.Write("selected") End If%>><%=xIdx%></option>		
					<%Next%>
				</select>
				年
				<select size="1" name="TaishoTo_Month" style="width:40px">
					<%For xIdx = 1 To  12%>
					<option value="<%= Right("00" & xIdx, 2)%>" <%If xIdx = xintM Then Response.Write("selected") End If%>><%=xIdx%></option>
					<%Next%>
				</select>
				月
			</td>		
		</tr>
		<tr>
			<td nowrap bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">コード</font>
			</td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="width:70px;" maxlength="8" style="text-align:right">
				～
				<input type="text" name="txtTo" style="width:70px;" maxlength="8" style="text-align:right">
			</td>
		</tr>
		<tr>
			<td nowrap bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">名称</font>
			</td>
			<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="width:140px;">＊
			</td>
		</tr>
        <tr>
			<td nowrap bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">店舗/営業所コード</font>
			</td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input type="text" name="txtTenpoEigyoshoCDFrom" style="width:63px;text-align:right;ime-mode:disabled;" maxlength="4" >
				～
				<input type="text" name="txtTenpoEigyoshoCDTo" style="width:63px;text-align:right;ime-mode:disabled;" maxlength="4" >
			</td>
		</tr>
		<tr>
			<td nowrap bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">請求書番号</font>
			</td>
			<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">
				<input type="text" name="txtSeiNoFrom" style="width:100px;" maxlength="11" style="text-align:right">
				～
				<input type="text" name="txtSeiNoTo" style="width:100px;" maxlength="11" style="text-align:right">
			</td>
		</tr>
		<tr>
			<td nowrap bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">出力条件</font>
			</td>
			<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">

				<INPUT type="checkbox" name="chkZero">０円含む</INPUT>
				<INPUT type="checkbox" name="chkZeroNomi">０円のみ</INPUT>
				<INPUT type="checkbox" name="chkWebHakkouFukumu">WEB発行含む</INPUT>
				<INPUT type="checkbox" name="chkWebHakkouNomi">WEB発行のみ</INPUT>
                <br />
                
                <INPUT type="checkbox" name="chkChangeMst">以下期間内に請求マスタに変更有りのみ</INPUT>
                <br />
                
                &nbsp;
                <input type="text" id="idMstChangeKikanFrom_Y" name="MstChangeKikanFrom_Year" style="width:40px;text-align:right;ime-mode:disabled;" maxlength="4" value="<%=Left(xstrMstChangeKikanF,4) %>" onchange="afGetYoubi_F()">
				年
				<select size="1" id="idMstChangeKikanFrom_M" name="MstChangeKikanFrom_Month" style="width:40px" onchange="afGetYoubi_F()">
				    <%For xIdx = 1 To  12%>
				    <option value="<%= cfZeroFmt(xIdx,2)%>" <%If xIdx = CInt(Mid(xstrMstChangeKikanF,6,2)) Then Response.Write("selected") End If%>><%=xIdx%></option>
				    <%Next%>
				</select>
				月
                <select size="1" id="idMstChangeKikanFrom_D" name="MstChangeKikanFrom_Day" style="width:40px" onchange="afGetYoubi_F()">
				    <%For xIdx = 1 To  31%>
				    <option value="<%= cfZeroFmt(xIdx,2)%>" <%If xIdx = CInt(Right(xstrMstChangeKikanF,2)) Then Response.Write("selected") End If%>><%=xIdx%></option>
				    <%Next%>
				</select>
                日
                <span id="idMstChangeKikanFrom_W"></span>&nbsp;
                <img src="<%=X_CON_CALENDER_PATH %>" style="vertical-align:middle; width:15px; height:16px; cursor:pointer;"  alt="カレンダーを表示します"
                 onclick="csSetCalender('idMstChangeKikanFrom_Y','idMstChangeKikanFrom_M','idMstChangeKikanFrom_D','請求マスタ変更期間(From)',<%=xstrMstChangeKikanF %>,afGetYoubi_F,'1900','2999',0,200);">
                &nbsp;～
				<input type="text" id="idMstChangeKikanTo_Y" name="MstChangeKikanTo_Year" style="width:40px;text-align:right;ime-mode:disabled;" maxlength="4" value="<%=Left(xstrMstChangeKikanT,4) %>" onchange="afGetYoubi_T()">
				年
				<select size="1" id="idMstChangeKikanTo_M" name="MstChangeKikanTo_Month" style="width:40px" onchange="afGetYoubi_T()">
				    <%For xIdx = 1 To  12%>
				    <option value="<%= cfZeroFmt(xIdx,2)%>" <%If xIdx = CInt(Mid(xstrMstChangeKikanT,6,2)) Then Response.Write("selected") End If%>><%=xIdx%></option>
				    <%Next%>
				</select>
				月
                <select size="1" id="idMstChangeKikanTo_D" name="MstChangeKikanTo_Day" style="width:40px" onchange="afGetYoubi_T()">
				    <%For xIdx = 1 To  31%>
				    <option value="<%= cfZeroFmt(xIdx,2)%>" <%If xIdx = CInt(Right(xstrMstChangeKikanT,2)) Then Response.Write("selected") End If%>><%=xIdx%></option>
				    <%Next%>
				</select>
                日
                <span id="idMstChangeKikanTo_W"></span>&nbsp;
                <img src="<%=X_CON_CALENDER_PATH %>" style="vertical-align:middle; width:15px; height:16px; cursor:pointer;"  alt="カレンダーを表示します"
                 onclick="csSetCalender('idMstChangeKikanTo_Y','idMstChangeKikanTo_M','idMstChangeKikanTo_D','請求マスタ変更期間(To)',<%=xstrMstChangeKikanT %>,afGetYoubi_T,'1900','2999',0,200);">
                <br />

                <INPUT type="checkbox" name="chkDifferenceOfDeposit">入金差異ありのみ</INPUT>
                <INPUT type="checkbox" name="chkAutomaticWithdrawal">自動引落分のみ</INPUT>
                <INPUT type="checkbox" name="chkBankTransfer">振込のみ</INPUT>
                
			</td>
		</tr>
		<tr>
			<td nowrap bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">優先順位</font>
			</td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<INPUT type="radio" name="rdoYusenzyuni" value="3"checked>全て</INPUT>
				<INPUT type="radio" name="rdoYusenzyuni" value="2">高</INPUT>
				<INPUT type="radio" name="rdoYusenzyuni" value="1">中</INPUT>
				<INPUT type="radio" name="rdoYusenzyuni" value="0">低</INPUT>
			 </td>
		</tr>
		</table>
	</td>
</tr>
</table>
<input type="hidden" name="hidHakkoKbn" value="0">
<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
<input type="hidden" name="hidSessionId" value="<% = session.SessionID %>">
<input type="hidden" name="hidWkTime" value="<%=apWkTime%>">
<input type="hidden" name="hidstrInvoiceStartDate" value="<%=apstrInvoiceStartDate%>">
<input type="hidden" name="hidZeroSeikyuSyoStopMonth" value="<%=apstrZeroSeikyuSyoStopMonth%>">
</form>
</body>
</html>
<%
End Sub

Function afGetEigyoDate(ByVal vstrStartDate, ByVal vintCount)
'************************************************************************
'*  関数名　　: Sub afGetEigyoDate() 
'*  機能概要　: 指定営業日の取得
'*  引数　　　: ByVal vstrStartDate：カウント開始日(IN)
'*            : ByVal vintCount：第何営業日か(IN)
'*  戻り値　　: 指定営業日
'*  備考　　　: 土曜日、日曜日以外を営業日としてカウントする
'*  更新履歴　: Rev 15.7.22 請求業務改善対応 by 森川
'************************************************************************
    Dim xIdx
    Dim xTempDate
    
    '初期値セット
    xTempDate = vstrStartDate
    If afCheckHoliday(xTempDate) Then
        xIdx = 0
    Else
        xIdx = 1
    End If

    Do Until xIdx = vintCount
        xTempDate = DateAdd("d",1,xTempDate)

        If Not afCheckHoliday(xTempDate) Then
            '営業日の場合、ｶｳﾝﾄｱｯﾌﾟ
            xIdx = xIdx +1
        End If

    Loop

    afGetEigyoDate = xTempDate


End Function

Function afCheckHoliday(ByVal vstrDate)
'************************************************************************
'*  関数名　　: Sub afCheckHoliday() 
'*  機能概要　: 指定日が休日か否かをチェックする
'*  引数　　　: ByVal vstrDate：指定日付(IN)
'*  戻り値　　: True：休日,False：平日
'*  備考　　　: 
'*  更新履歴　: Rev 15.7.22 請求業務改善対応 by 森川
'************************************************************************
    Dim xYoubiKubun

    xYoubiKubun = WeekDay(vstrDate, 1)
    
    Select Case xYoubiKubun
    Case 1,7
        '土曜日、日曜日→休日
        afCheckHoliday = True
    Case Else
        'その他→平日
        afCheckHoliday = False
    End Select

End Function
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
'*  更新履歴　: 2006/01/17 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = apintErrCd %>";
}
-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>