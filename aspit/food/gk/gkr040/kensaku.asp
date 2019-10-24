<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ?t?@?C?????@  : kensaku.asp
'*  ?A???@?@?@?@?@: 003
'*  ?@?\?T?v?@?@?@: ???o?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/01/17 Ver 001 ?A???d001?A?・?e  by ?a?J
'*				  : 2001/03/28 Ver 002 ?a?E???C?A?E?g?I?I?X by ?R?o
'*				  : 2001/04/17 Ver 003 METAA，T?I?E?u?I?X?@by ?N?c
'*				  : 2005/06/24 Ver 5.6.24 科目集計追加,AR2化 By 山村
'*				  : 2010/07/28 Ver 10.7.28 金額表示区分追加 By 樋野
'*				  : 2010/07/28 Ver 10.12.24 部門単位表示対応 By 田中
'*			　    : 2011/10/17 Rev 11.10.17 店舗単位表示対応 by 酒匂
'*  　　　　　　　: Rev 12.1.7 店舗絞込機能追加 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<script src="../../common/javascript/calender.js"></script>
<script src="../../common/javascript/jquery.js"></script>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();


//曜日名表示
function afGetYoubiFrom(){

	<% csGetDayname "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo(){

	<% csGetDayname "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day","YoubiTo" %>
	return true;
}

var subWin;
//サブウィンドウClose処理
function asCloseSubwin()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//クッキー値をセット
function asGetCookie(){

	var jIdx;
	var jCheckVal;
	
	//金額表示区分
	jCheckVal = csGetCookie("DefaultRadio");
	if (frmKensaku.radKingakuHyojiKubn){
		for (jIdx = 0; jIdx < frmKensaku.radKingakuHyojiKubn.length; jIdx++) {
			if (frmKensaku.radKingakuHyojiKubn[jIdx].value == jCheckVal) {
				frmKensaku.radKingakuHyojiKubn[jIdx].checked = true;
			}
		}
	}

	//出力方法
	jCheckVal = csGetCookie("DefaultPopUp");
	if (String(jCheckVal)=='1'){
		frmKensaku.chkPopUp.checked = true;
	}
}

//クッキー値保存
function asSaveCookie(){

	var jIdx;
	var jVal;

	//金額表示区分
	if (frmKensaku.radKingakuHyojiKubn){
		for (jIdx = 0; jIdx < frmKensaku.radKingakuHyojiKubn.length; jIdx++) {
			if (frmKensaku.radKingakuHyojiKubn[jIdx].checked) {
				csSetCookie("DefaultRadio",frmKensaku.radKingakuHyojiKubn[jIdx].value);
			}
		}
	}

	//出力方法	
	if (frmKensaku.chkPopUp.checked) {
		jVal = 1;
	}else{
		jVal = 0;
	}
	csSetCookie("DefaultPopUp", jVal);
}

//カレンダー表示
function asjSetCalender(vValue) {
	var vSelYear  = "Taisho" + vValue + "_Year";
	var vSelMonth = "Taisho" + vValue + "_Month";
	var vSelDate  = "Taisho" + vValue + "_Day";
	if (vValue =='From'){	
		var vTitle = '仕入日FROM';
	}else{	
		var vTitle = '仕入日TO';
	}
	var vDefaultDate = null;
	if (vValue =='From'){
		var vCallBackFnc = afGetYoubiFrom;
	}else{		
		var vCallBackFnc = afGetYoubiTo;
	}
	var vStartDate = <% = Year(Now) - 2 %>;
	var vEndDate = <% = Year(Now) + 1 %>;
	var vTop = "0px";
	var vLeft = "30px";
	csSetCalender(vSelYear, vSelMonth, vSelDate, vTitle, vDefaultDate, vCallBackFnc, vStartDate, vEndDate, vTop, vLeft);
}

//入力チェック(プレビューボタン押下時)
function afKensakuCheck(){

	//日付の妥当性チェック
	<% csChkDate "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day" %>
	<% csChkDate "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>

	//大小比較チェック
	<% csDatecompare "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>

	//仕入先選択数のチェック
	if (afCheckShiireCount()==false){return false;}

	//店舗選択数のチェック
	if (document.frmKensaku.selTenpo.value == ''){
		alert('店舗を選択して下さい');
		return false;
	}

	return true;
}


//仕入先選択のチェック処理
function afCheckShiireCount(){

	//選択仕入先件数を取得
	var jCount
	jCount = 0
	if (frmKensaku.selShiire[0].selected){
		for(var i = 1;i<= frmKensaku.selShiire.length-1;i++){
			jCount = jCount + 1
		}
	}else{
		for(var i = 1;i<= frmKensaku.selShiire.length-1;i++){
			if (frmKensaku.selShiire[i].selected){
				jCount = jCount + 1
			}
		}
	}

	//選択仕入先件数をチェック
	if (jCount>500){
		alert("仕入先は500件以内で選択してください")
		return false;
	}else if (jCount==0) {
		alert("仕入先を選択してください")
		return false;
	}
	return true;
}

//-->
</script>
<%	'クッキー対応
	Call csGetCookie
	Call csSetCookie
	'仕入検索SubWindow作成関数
	Call csOpenSiireSubWin_multiChk()
	'店舗検索JavaScript関数
	Call csOpenTenpoSubWinS_multiChk()%>

</head>

<%
'変数宣言
Dim aplngKigyoCd		'所属企業コード
Dim aplngTenpoCd		'所属店舗コード
Dim apstrSessionID		'セッションID
Dim apstrShiireDataTbl()'仕入先保存配列
Dim apintShiireDataCnt	'仕入先保存配列・件数
Dim apstrTenpoDataTbl()	'店舗保存半列
Dim apstrTenpoDataCnt	'店舗保存配列・件数
Dim apintError			'エラー処理コード
Dim aplngKHKbnFlg		'金額表示区分表示フラグ
Dim apintShimeDate		'M_企業.締日




	'メイン処理
	Call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 002
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2010/07/28 Ver 002 金額表示区分追加  by 樋野
'************************************************************************

	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd   = Session("wk_BrcCD")
	apstrSessionID = session.SessionID

	'DB接続
	If Not cfConnectDatabase() Then
		apintError = 99
		Call asErrorHTML()
		Exit Sub
	End If

	'企業マスタ情報を取得
	If Not afGetMKigyo() Then
		Call cfCloseDatabase()
		Call asErrorHTML()
		Exit Sub
	End If

	'検索条件の仕入先データ取得
	If Not afGetShiire() Then
		Call cfCloseDatabase()
		Call asErrorHTML()
		Exit Sub
	End If

	'検索条件の店舗データ取得
	If Not afGetTenpo() Then
		Call cfCloseDatabase()
		Call asErrorHTML()
		Exit Sub
	End If

	'金額表示区分
	If Not asSet_KingakHyojiKbn() Then
		Call cfCloseDatabase()
		Call asErrorHTML()
		Exit Sub
	End If

	'DB接続解除
	Call cfCloseDatabase()

	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Function afGetMKigyo()
'************************************************************************
'*  関数名　　: Function afGetMKigyo() 
'*  機能概要　: 企業マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 13.1.7 asMakeHTML()に記載された処理を移動 by 神田
'************************************************************************
Dim xSql	'SQL文

	afGetMKigyo = False


	xSql =" SELECT 締日 FROM M_企業 WHERE 企業CD = " & aplngKigyoCd 
	Select Case cfGetSearchData(xSql, apintShimeDate, False)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetMKigyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintError=2
			Exit Function
		Case SQL_SUCCESS

	End Select

	
	afGetMKigyo = True

End Function
%>

<%
Function afGetShiire()
'************************************************************************
'*  関数名　　: Function afGetShiire() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の仕入先データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim xSql	'SQL文

	afGetShiire = False
	
	'企業選択マスタ・仕入先マスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT 仕入先CD "
	xSql = xSql & "     , 仕入先略称 "
	xSql = xSql & "     , 締日 "
	xSql = xSql & "  FROM M_企業仕入先 "
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & " ORDER BY 仕入先CD "
	Select Case cfMkArraySearchData(xSql, apintShiireDataCnt, apstrShiireDataTbl, False)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetShiire(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintError = 1
			Exit Function
		Case SQL_SUCCESS

	End Select
	
	afGetShiire = True

End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: Function afGetTenpo()
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 13.1.7 新規作成 by 神田
'************************************************************************
Dim xSql	'SQL文

	afGetTenpo = False

	xSql = ""
	xSql = xSql & "SELECT M_店舗.店舗CD "
	xSql = xSql & "     , M_店舗.店舗名称 "
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN M_企業修正 "
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & Left(cfSetDatetime(), 10) & "'"
	xSql = xSql & " ORDER BY M_店舗.店舗CD"
	Select Case cfMkArraySearchData(xSql, apstrTenpoDataCnt, apstrTenpoDataTbl, False)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintError = 3
			Exit Function
		Case SQL_SUCCESS

	End Select
	
	afGetTenpo = True

End Function
%>

<%
Function asSet_KingakHyojiKbn()
'************************************************************************
'*  関数名　　: Function asSet_KingakHyojiKbn() 
'*  版数　　　: 001
'*  機能概要　: 金額表示区分の表示判定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/07/28 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xSql
Dim xData	'検索データ

	asSet_KingakHyojiKbn = False
	
	xSql = ""
	xSql = xSql & " SELECT TOP 1 M_店舗.店舗CD "
	xSql = xSql & "   FROM M_店舗 "
	xSql = xSql & "  WHERE M_店舗.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND M_店舗.FC区分 = 1 "
	'検索データの取得
	Select Case cfGetSearchData(xSql, xData, False)
		Case SQL_NG
		'Dbエラー時処理
			aplngKHKbnFlg = 0
			Call csOutputLogTxt(err.number, "asSet_KingakHyojiKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			aplngKHKbnFlg = 0
		Case Else
		'データ有り処理
			aplngKHKbnFlg = 1
	End Select
	
	asSet_KingakHyojiKbn = True
	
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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*	　　　　　: 2001/03/28 Ver 002 初期日付の変更 By 山村
'*			　: 2011/10/17 Rev 11.10.17 店舗単位表示対応、メガネアイコン・カレンダ機能追加 by 酒匂
'************************************************************************
Dim xYear_Start			'年範囲(開始)
Dim xYear_End			'年範囲(終了)
Dim xIdx				'ループカウンタ
Dim xDefaultFrom_Year	'初期値(From)年
Dim xDefaultFrom_Month	'初期値(From)月
Dim xDefaultFrom_Date	'初期値(From)
Dim xDefaultTo_Year		'初期値(To)年
Dim xDefaultTo_Month	'初期値(To)月
Dim xDefaultTo_Date		'初期値(To)日
Dim xTempDate


	'年Select範囲をセット(システム-2～システム+1)
	xYear_Start = DatePart("yyyy",DateAdd("yyyy",-2,now))
	xYear_End   = DatePart("yyyy",DateAdd("yyyy",1,now))

	'To日付の初期値を設定
	If CInt(apintShimeDate) < CInt(DatePart("d",now)) Then
		xDefaultTo_Year  = DatePart("yyyy",DateAdd("m",1,now))
		xDefaultTo_Month = DatePart("m",DateAdd("m",1,now))
		xDefaultTo_Date  = CInt(apintShimeDate)
	Else
		xDefaultTo_Year  = DatePart("yyyy",now)	'当年
		xDefaultTo_Month = DatePart("m",now)	'当月
		If CInt(apintShimeDate) = 99 Then
			xDefaultTo_Date = CInt(Right(cfGetLastDate(Left(now,10)),2)) '月末日
		Else
			xDefaultTo_Date = CInt(apintShimeDate)
		End If
	End If

	'From日付初期値取得用にTo日付初期値をyyyy/mm/dd形式に
	xTempDate = CStr(xDefaultTo_Year) & "/" & CStr(cfZeroFmt(xDefaultTo_Month,2)) & "/" & CStr(cfZeroFmt(xDefaultTo_Date,2))

	'From日付の初期値を設定
	If CInt(apintShimeDate) = 99 Then
		xDefaultFrom_Year  = xDefaultTo_Year
		xDefaultFrom_Month = xDefaultTo_Month
		xDefaultFrom_Date  = 1
	Else
		xDefaultFrom_Year  = DatePart("yyyy",DateAdd("d",1,DateAdd("m",-1,CDate(xTempDate))))
		xDefaultFrom_Month = DatePart("m",DateAdd("d",1,DateAdd("m",-1,CDate(xTempDate))))
		xDefaultFrom_Date  = DatePart("d",DateAdd("d",1,DateAdd("m",-1,CDate(xTempDate))))
	End If
	
%>
<body onload="frmKensaku.selShiire.focus(); afGetYoubiFrom(); afGetYoubiTo(); asGetCookie();" onunload="asCloseSubwin();">

<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px;left:400px; background-color:white;">
</div>

	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">

	<table width="100%" style="margin:0; padding:0;" cellpadding="0">
	<tr><td align="center">

	<table align="center" width="800px" border="1" cellspacing="1" cellpadding="2"
	 bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
	<colgroup>
		<col height="23px" width="90px" nowrap>
		<col height="23px" width="auto" nowrap>
		<col height="23px" width="90px" nowrap>
		<col height="23px" width="80px" nowrap>
		<col height="23px" width="60px" nowrap>
		<col height="23px" width="50px" nowrap>
		<col height="23px" width="80px" nowrap>
	</colgroup>
	<tr>
		<%'★仕入先名★%>
		<td bgcolor="<% = GG_TABLE_TITLE_SEARCH %>" style="cursor:pointer;" valign="middle" nowrap
		 onclick="asCloseSubwin();csOpenSiireSubWin_multiChk('frmKensaku.selShiire', null)">
			<span style="float:left;"><font color="white">仕入先名</font></span>
			<img src="../images/megane.gif" width="17px" height="17px" style="float:right;">
			<div style="clear:both;height:0;display:none;"></div>
		</td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>">
			<select name="selShiire" style="width:100%;" size="5" multiple>
				<option selected value="0">選択無し</option>
				<%Call csMakeList(apstrShiireDataTbl,0,1,null,False,apintShiireDataCnt)	%>
			</select>
		</td>

		<%'★店舗名★%>
		<td bgcolor="<% = GG_TABLE_TITLE_SEARCH %>" style="cursor:pointer;" valign="middle" nowrap
		 onclick="asCloseSubwin();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', <%=aplngKigyoCd%>, '<%=Left(cfSetDatetime(), 10)%>', 9, 0, <%=aplngKigyoCd%>, 'undefined', 4);">
			<span style="float:left;"><font color="white">店舗名</font></span>
			<img src="../images/megane.gif" width="17px" height="17px" style="float:right;">
			<div style="clear:both;height:0;display:none;"></div>
		</td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="4">
			<select name="selTenpo" style="width:100%;" size="5" multiple>
				<option selected value="0">選択無し</option>
				<%Call csMakeList(apstrTenpoDataTbl, 0, 1, null, False, apstrTenpoDataCnt)	%>
			</select>
		</td>

	</tr>
	<tr>
		<%'★仕入日★%>
		<td bgcolor="<% = BUYING_TABLE_TITLE %>" nowrap rowspan="2">
			<font color="white">仕入日</font>
		</td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>" nowrap rowspan="2">
			<%'☆年From☆%>
			<select name="TaishoFrom_Year" id="TaishoFrom_Year" style="height:20px; width:55px;" onchange="afGetYoubiFrom();">
<%		For xIdx = xYear_Start To  xYear_End
			If xIdx = xDefaultFrom_Year Then	'システム年か？%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%			Else %>
				<option value="<%=xIdx%>"><%=xIdx%></option>
<%			End If			
		Next %>
			</select>年
			<%'☆月From☆%>
			<select name="TaishoFrom_Month" id="TaishoFrom_Month" style="height:20px; width:40px;" onchange="afGetYoubiFrom();">
<%		For xIdx = 1 To  12
			If xIdx = xDefaultFrom_Month Then	'システム月か？%>
				<option value="<%= Right("00" & xIdx, 2)%>" selected><%=xIdx%></option>
<%			Else %>
				<option value="<%= Right("00" & xIdx, 2)%>"><%=xIdx%></option>
<%			End If
		Next %>
			</select>月
			<%'☆日From☆%>
			<select size="1" name="TaishoFrom_Day" id="TaishoFrom_Day" style="height:20px; width:40px;" onchange="afGetYoubiFrom();">
<%		For xIdx = 1 To  31
			If xIdx = xDefaultFrom_Date Then	%>
				<option value="<%= Right("00" & xIdx, 2)%>" selected><%=xIdx%></option>
<%			Else %>
				<option value="<%= Right("00" & xIdx, 2)%>"><%=xIdx%></option>
<%			End If
		Next %>
			</select>日
			<font id="YoubiFrom"></font>&nbsp;
			<img src="../images/calender.gif" id="imgCalender" style="width:15px; height:14px; cursor:hand" onclick="asjSetCalender('From');" WIDTH="15" HEIGHT="14">
			&nbsp;～　<br>
			
			<%'☆年To☆%>
			<select size="1" name="TaishoTo_Year" id="TaishoTo_Year" style="height:20px; width:55px;" onchange="afGetYoubiTo();">
<%		For xIdx = xYear_Start To  xYear_End
			If xIdx = xDefaultTo_Year Then	'システム年か？%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%			Else %>
				<option value="<%=xIdx%>"><%=xIdx%></option>
<%			End If
		Next %>
			</select>年
			<%'☆月To☆%>
			<select name="TaishoTo_Month" id="TaishoTo_Month" style="height:20px; width:40px;" onchange="afGetYoubiTo();">
<%		For xIdx = 1 To  12
			If xIdx = xDefaultTo_Month Then	'システム月か？%>
				<option value="<%= Right("00" & xIdx, 2)%>" selected><%=xIdx%></option>
<%			Else %>
				<option value="<%= Right("00" & xIdx, 2)%>"><%=xIdx%></option>
<%			End If
		Next %>
			</select>月
			<%'☆日To☆%>
			<select name="TaishoTo_Day" id="TaishoTo_Day" style="height:20px; width:40px;" onchange="afGetYoubiTo();">
<%		For xIdx = 1 To  31
			If (xIdx = xDefaultTo_Date) Then %>
				<option value="<%= Right("00" & xIdx, 2)%>" selected><%=xIdx%></option>
<%			Else %>
				<option value="<%= Right("00" & xIdx, 2)%>"><%=xIdx%></option>
<%			End If
		Next %>
			</select>日
			<font id="YoubiTo"></font>&nbsp;
			<img src="../images/calender.gif" id="imgCalender" style="width:15px;height:14px;cursor:hand" onclick="asjSetCalender('To');" WIDTH="15" HEIGHT="14">
		</td>

		<%'★出力単位★%>
		<td bgcolor="<% = BUYING_TABLE_TITLE %>" nowrap>
			<font color="white">出力単位</font>
		</td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>">
			<select name="selMeisai" size="1">
				<option value="2">店舗合計</option>
				<option value="0" selected>伝票単位</option>
				<option value="1">伝票明細単位</option>
			</select>
		</td>
		<%'★科目★%>
		<td bgcolor="<% = BUYING_TABLE_TITLE %>" nowrap>
			<font color="white">科目</font>
		</td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>">
			<select name="selKamokuDsp" size="1">
				<option value="0" selected>無し</option>
				<option value="1">有り</option>
			</select>
		</td>
		<%'★入力リセット★%>
		<td rowspan="2" bgcolor="<% = BUYING_TABLE_FIELD %>">
			<input type="button" style="width:80px;" name="btnReset" value="入力リセット"
			 onclick="document.frmKensaku.reset(); afGetYoubiFrom(); afGetYoubiTo(); asGetCookie();">
		</td>
		
	</tr>
	<tr>
		<%'★部門★%>
		<td bgcolor="<% = BUYING_TABLE_TITLE %>" nowrap>
			<font color="white">部門</font>
		</td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="3">
			<select name="selBumonDsp">
				<option value="0" selected>無し</option>
				<option value="1">有り</option>
			</select>
		</td>
	</tr>
<%	'★金額表示区分★
	If aplngKHKbnFlg = 1 Then		'金額表示区分・表示あり%>
	<tr>
		<td bgcolor="<% = BUYING_TABLE_TITLE %>" nowrap>
			<font color="white">金額表示区分</font>
		</td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>" nowrap>
			<input type="radio" name="radKingakuHyojiKubn" id="radKingakuHyojiKubn_0" value="0" checked>
				<label for="radKingakuHyojiKubn_0">本部金額</label>
			<input type="radio" name="radKingakuHyojiKubn" id="radKingakuHyojiKubn_1" value="1">
				<label for="radKingakuHyojiKubn_1">店舗金額</label>
		</td>

		<td bgcolor="<% = BUYING_TABLE_TITLE %>" nowrap>
			<font color="white">出力方法</font>
		</td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>" nowrap colspan="4">
			<input type="checkbox" name="chkPopUp" id="idChkPopUp" value="1">
				<label for="idChkPopUp">ポップアップ</label>
		</td>
	</tr>
<%	Else%>
	<tr>
		<td bgcolor="<% = BUYING_TABLE_TITLE %>" nowrap>
			<font color="white">出力方法</font>
		</td>
		<td bgcolor="<% = BUYING_TABLE_FIELD %>" nowrap colspan="6">
			<input type="checkbox" name="chkPopUp" id="idChkPopUp" value="1">
				<label for="idChkPopUp">ポップアップ</label>
		</td>
	</tr>
<%	End If%>

	<input type="hidden" name="hidKigyoCd"   value="<% = aplngKigyoCd %>">
	<input type="hidden" name="hidTenpoCd"   value="<% = aplngTenpoCd %>">
	<input type="hidden" name="hidSessionId" value="<% = apstrSessionID %>">
	<input type="hidden" name="hidKHKbnFlg"  value="<% = aplngKHKbnFlg %>">

	</table>
	
	</td></tr>
	<tr><td align="right">
		<label><font color="red">※店舗選択時は、支払金額・残高金額は表示されません。</font></label>
	</td></tr>
	</table>

	</form>
</body>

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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>