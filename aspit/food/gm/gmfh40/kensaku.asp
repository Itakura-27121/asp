<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet%>">
<title>ロケーション設定マスタ</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<script Language="JavaScript">
<!--

// 表示件数の規定値取得処理
function afGetDefaultKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu=="") {
		apintKensu=10;
	}
	for (var apIdx = 0; apIdx < frmKensaku.selKensu.length; apIdx++) {
		if (frmKensaku.selKensu[apIdx].value == apintKensu) {
			frmKensaku.selKensu[apIdx].selected = true;
		} else {
			frmKensaku.selKensu[apIdx].selected = false;
		}
	}
}

// 表示件数の規定値設定処理
function afSetDefaultKensu()
{
	var apintKensu = frmKensaku.selKensu[frmKensaku.selKensu.selectedIndex].value;
	csSetCookie("DefaultKensu",apintKensu);
	return apintKensu;
}

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.selDateYear", _
					"document.frmKensaku.selDateMonth", _
					"document.frmKensaku.selDateDay","Youbi" %>
	return true;
}

//対象日チェック
function afTaisyobiChk()
{	
	//システム日付以降はエラー
	if (!afNengetuChk()){
		return false;
	}
	if (document.frmKensaku.selDateYear.value == 0) {
		if (document.frmKensaku.selDateMonth.value == 0) {
			if (document.frmKensaku.selDateDay.value == 0) {
				//日付指定無し
			} else {
				alert("日付の設定が誤っています");
				document.frmKensaku.selDateDay.focus();
				return false;
			}
		} else {
			alert("日付の設定が誤っています");
			document.frmKensaku.selDateMonth.focus();
			return false;
		}
	} else {
		if (document.frmKensaku.selDateMonth.value != 0) {
			if (document.frmKensaku.selDateDay.value != 0) {
				//日付妥当性チェック
				<%csChkDate "parent.fraKensaku.frmKensaku.selDateYear","parent.fraKensaku.frmKensaku.selDateMonth","parent.fraKensaku.frmKensaku.selDateDay"%>
			} else {
				alert("日付の設定が誤っています");
				document.frmKensaku.selDateDay.focus();
				return false;
			}
		} else {
			alert("日付の設定が誤っています");
			document.frmKensaku.selDateMonth.focus();
			return false;
		}
	}
	
	if (document.frmKensaku.selLocation.value == "") {	
		alert("選択された営業所にはロケーションが設定されていません");
		return false;
	}

	//SQLチェック
	<%csChkSQL "parent.fraKensaku.frmKensaku.txtShokuCdFrom"%>
	<%csChkSQL "parent.fraKensaku.frmKensaku.txtShokuCdTo"%>
	<%csChkSQL "parent.fraKensaku.frmKensaku.txtShokuNm"%>
	//文字数チェック
	<%csChkLength "parent.fraKensaku.frmKensaku.txtShokuCdFrom", 13%>
	<%csChkLength "parent.fraKensaku.frmKensaku.txtShokuCdTo", 13%>
	<%csChkLength "parent.fraKensaku.frmKensaku.txtShokuNm", 50%>
	return true;
}

//年月チェック(検索ボタン押下時)
function afNengetuChk()
{
var xDate;
var xMonth = document.frmKensaku.selDateMonth.value;
var xDay = document.frmKensaku.selDateDay.value;
	
	xDate = document.frmKensaku.selDateYear.value ;
	//月のフォーマット
	if (xMonth.length == 1){
		xDate = xDate + "0" + xMonth;
	}else{
		xDate = xDate + xMonth;
	}
	//日のフォーマット
	if (xDay.length == 1){
		xDate = xDate + "0" + xDay;
	}else{
		xDate = xDate + xDay;
	}
	//システム月以後はエラー
	if (frmKensaku.hidDate.value<xDate){
		alert("未来データの入力はできません");
		return false;
	}
	return true;
}

//-->
</script>

<%
'▼▼ 変数宣言 ▼▼
Dim apstrEigyoData()	'営業所ﾃﾞｰﾀ配列
Dim aplngEigyoCnt		'営業所ﾃﾞｰﾀ件数
Dim apstrLctnData()		'ﾛｹｰｼｮﾝﾃﾞｰﾀ配列
Dim apblnLctnResult		'ﾛｹｰｼｮﾝ検索結果ﾌﾗｸﾞ
Dim apstrLastUpdYear	'最終更新日(年)
Dim apstrLastUpdMonth	'最終更新日(月)
Dim apstrLastUpdDay		'最終更新日(日)
Dim apintError			'ｴﾗｰ処理ｺｰﾄﾞ
'▲▲▲▲▲▲▲▲▲


	Call csSetCookie
	Call csGetCookie
		
	'メイン処理
	Call asMain()

	'データベース接続解除
	Call cfCloseDatabase


Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	'DB接続
	Call cfConnectDatabase	
	
	'営業所ﾃﾞｰﾀ取得
	If Not (afGetEigyosho()) Then
		Call asErrorHTML
		exit Sub
	End If
	
	'ﾛｹｰｼｮﾝﾃﾞｰﾀの取得
	If Not (afGetLocate()) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'最終更新日を取得
	If Not (afGetLastUpdateDate()) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'***** ｺﾝﾎﾞﾎﾞｯｸｽ作成 *****
	Call csMoveArray(apstrEigyoData,cgintFirst)						'配列セット(営業所)
	cgstrSecondValueNm	= "valLocate"								'名称リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtLocate"								'名称リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntLocate"								'名称リスト店舗毎カウント JAVA格納配列名
	Call csMoveArray(apstrLctnData,cgintSecond)						'配列セット(ﾛｹｰｼｮﾝ)
	Call csMakeSecondArray(apblnLctnResult,aplngEigyoCnt,0,0,1,2)	'Java配列セット
	Call csResetSel
	'関数呼出
	Call csChgSecondListValue()
	Call csChgThirdListValue()
	
	'HTML文作成
	Call asEditHtml()
		
End Sub


Function afGetEigyosho()
'************************************************************************
'*  関数名      : Function afGetEigyosho()
'*  版数        : 001
'*  機能概要    : 営業所ﾃﾞｰﾀを取得
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        :
'*  更新履歴　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xResult

	afGetEigyosho = false
	
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 営業所CD"
	xSql = xSql & ",営業所略称"
	xSql = xSql & " FROM M_仕入先営業所"
	xSql = xSql & " WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
	If Session("Wk_BrcCd") <> 0 Then
		'営業所CDﾛｸﾞｲﾝ時は,自営業所CDで取得
		xSql = xSql & " AND 営業所CD = " & Session("Wk_BrcCd")
	Else
		'営業所選択無しﾛｸﾞｲﾝ時は,設定なしを追加
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT"
		xSql = xSql & " 0 AS 営業所CD"
		xSql = xSql & ",'設定なし' AS 営業所略称"
	End If
	xSql = xSql & " ORDER BY 営業所CD"
	'***** ﾃﾞｰﾀ取得 *****
	xResult = cfMkArraySearchData(xSql,aplngEigyoCnt,apstrEigyoData,false)
	Select Case xResult
		Case SQL_NG
		'エラー
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintError = 7
			Exit Function
		Case SQL_SUCCESS

	End Select
	
	afGetEigyosho = True
	
End Function
%>

<%
Function afGetLocate()
'************************************************************************
'*  関数名      : Function afGetLocate()
'*  版数        : 001
'*  機能概要    : ﾛｹｰｼｮﾝﾃﾞｰﾀの取得
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        :
'*  更新履歴　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xCnt

	afGetLocate = false
	
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " 営業所CD"
	xSql = xSql & ",棚番"
	xSql = xSql & ",ﾛｹｰｼｮﾝ名称"
	xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & " WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
	If Session("Wk_BrcCd") <> 0 Then
		'営業所CDﾛｸﾞｲﾝ時は,自営業所CDで取得
		xSql = xSql & " AND 営業所CD = " & Session("Wk_BrcCd")
	End If
	xSql = xSql & " ORDER BY 営業所CD,表示順,棚番"
	'***** ﾃﾞｰﾀ取得 *****
	apblnLctnResult = cfMkArraySearchData(xSql,xCnt,apstrLctnData,false)
	Select Case apblnLctnResult
		Case SQL_NG
		'エラー
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintError = 5
			Exit Function
		Case SQL_SUCCESS
		
	End Select
	
	afGetLocate = True
	
End Function
%>

<%
Function afGetLastUpdateDate()
'************************************************************************
'*  関数名      : Function afGetLastUpdateDate()
'*  版数        : 001
'*  機能概要    : 最終更新日の取得
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        :
'*  更新履歴　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetLastUpdateDate = false
	
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT ISNULL(MAX(更新日付),0)"
	xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & " WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
	If Session("Wk_BrcCd") <> 0 Then
		'営業所CDﾛｸﾞｲﾝ時
		xSql = xSql & " AND 営業所CD = " & Session("Wk_BrcCd")
	End If
	'***** ﾃﾞｰﾀ取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			apintError = 99
			Exit Function
		Case SQL_SUCCESS
		'検索ﾃﾞｰﾀ有
			If Cstr(xData(0,0)) = "0" Then
				apstrLastUpdYear  = ""
				apstrLastUpdMonth = ""
				apstrLastUpdDay   = ""
			Else
				apstrLastUpdYear  = Cint(Left(xData(0,0),4))
				apstrLastUpdMonth = Cint(Mid(xData(0,0),6,2))
				apstrLastUpdDay   = Cint(Mid(xData(0,0),9,2))
				If apstrLastUpdYear < Cint(year(now)) - SIWAKE_YEARRANGE Then
				'最終更新日が5年より前(ｾﾚｸﾄﾎﾞｯｸｽに表示できない時)、空白で表示
					apstrLastUpdYear  = ""
					apstrLastUpdMonth = ""
					apstrLastUpdDay   = ""
				End If
			End If

	End Select
	
	afGetLastUpdateDate = True
	
End Function
%>

<%
Sub asEditHtml
'************************************************************************
'*  関数名      : Sub asEditHtml()
'*  版数        : 001
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xIdx
%>
<!--HTML本文開始-->
<body onload="afGetDefaultKensu();afGetYoubi();
 csChgSecondListValue(frmKensaku.selLocation,frmKensaku.selEigyosho.selectedIndex,null,false,false,
 valLocate,txtLocate,cntLocate);">
	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
<!--検索条件ヘッダ-->
	<table  height="100%" width="100%" align=center>
	<tr><td>

<!--検索条件-->
	<table width="420px" border="1" cellspacing="1" cellpadding="0" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>"
	 bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>" align=center>

	<!--表示件数-->
	<tr>
		<td nowrap width="80px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">表示件数</font>
		</td>
		<td nowrap width="220px" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<select name="selKensu" style="width:45px">
			<%For xIdx = 5 To 25 Step 5%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
			<%Next%>
			</select>件
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
			<input type="button" value="入力リセット" style="width: 90px" name="resClear" 
			onclick="reset();afGetDefaultKensu();afGetYoubi();csChgSecondListValue(frmKensaku.selLocation,
					frmKensaku.selEigyosho.selectedIndex,null,false,false,valLocate,txtLocate,cntLocate);">
		</td>
	</tr>
	<!--営業所名-->
	<tr>
		<td nowrap bgcolor="<%=MASTER_TABLE_TITLE%>" width="60px" height="10px">
			<font color="white">営業所名</font>
		</td>
		<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" height="10px" colspan=2>
			<select name="selEigyosho" style="width:220px"
			 onchange="csChgSecondListValue(frmKensaku.selLocation,frmKensaku.selEigyosho.selectedIndex,
			null,false,false,valLocate,txtLocate,cntLocate);">
			<%For xIdx = 0 To Ubound(apstrEigyoData,2) %>
				<option value="<%=apstrEigyoData(0,xIdx) %>"><%=apstrEigyoData(1,xIdx)%></option>
			<%Next %>
			</select>
		</td>
	</tr>
	<!--名称-->
	<tr height="24px">
		<td nowrap bgcolor="<%=MASTER_TABLE_TITLE%>" style="width: 90px" width="60px">
			<font color="white">ロケーション</font>
		</td>
		<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" colspan=2>
			<select name="selLocation" style="width:220px"></select>
		</td>
	</tr>

	<tr>
		<td nowrap bgcolor="<%=MASTER_TABLE_TITLE%>" width="80px" height="10px">
			<font color="white">最終更新日</font>
		</td>
		<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" width="230px" height="10px">
		<select size="1" name="selDateYear" style="height: 15px; width: 55px" onclick="afGetYoubi();">
		<%If Cstr(apstrLastUpdYear) = "" Then%>
			<option value="0" selected>　</option>
		<%Else%>
			<option value="0">　</option>
		<%End If%>
		<%For xIdx = Cint(year(now)) - SIWAKE_YEARRANGE To year(now)%>	
			<%If Cstr(xIdx) = Cstr(apstrLastUpdYear) Then%>
			<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%Else%>
			<option value="<%=xIdx%>"><%=xIdx%></option>
			<%End If%>
		<%Next%>
		</select>年
		<select size="1" name="selDateMonth" style="height: 15px; width: 40px" onclick="afGetYoubi();">
		<%If Cstr(apstrLastUpdMonth) = "" Then%>
			<option value="0" selected>　</option>
		<%Else%>
			<option value="0">　</option>
		<%End If%>
		<%For xIdx = 1 To 12%>
			<%If Cstr(xIdx) = Cstr(apstrLastUpdMonth) Then%>
			<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%Else%>
			<option value="<%=xIdx%>"><%=xIdx%></option>
			<%End If%>
		<%Next%>
		</select>月
		<select size="1" name="selDateDay" style="height: 15px; width: 40px" onclick="afGetYoubi();">
		<%If Cstr(apstrLastUpdDay) = "" Then%>
			<option value="0" selected>　</option>
		<%Else%>
			<option value="0">　</option>
		<%End If%>
		<%For xIdx = 1 To 31%>
			<%If Cstr(xIdx) = Cstr(apstrLastUpdDay) Then%>
			<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%Else%>
			<option value="<%=xIdx%>"><%=xIdx%></option>
			<%End If%>
		<%Next%>
		</select>日<font id="Youbi"></font>
		</td>
		<td bgcolor="<%=MASTER_TABLE_FIELD%>" align=center>
			<input type="button" value="指定なし" name=btnSearchblank style="height: 22px; width: 90px" 
			 onclick="document.frmKensaku.selDateYear.value=0; document.frmKensaku.selDateMonth.value=0;document.frmKensaku.selDateDay.value=0;afGetYoubi();">
		</td>
	</tr>
	<!--取扱食材-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">取扱食材</font>
		</td>
		<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" height="10px" colspan="2">
			<input type="radio" value="0" name="rdoToriatukai" checked><label>取扱中</label>
			<input type="radio" value="1" name="rdoToriatukai"><label>全て</label>
			<input type="radio" value="2" name="rdoToriatukai"><label>取扱終了</label>
		</td>
	</tr>
	<!--食材コード-->
	<tr>
		<td nowrap bgcolor="<%=MASTER_TABLE_TITLE%>" width="60px" height="10px">
			<font color="white">食材コード</font>
		</td>
		<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" height="10px" colspan=2>
			<input type="text" name="txtShokuCdFrom" style="ime-mode:disabled;height: 18px; width: 100px;text-align:right" maxlength=13>
			～
			<input type="text" name="txtShokuCdTo" style="ime-mode:disabled;height: 18px; width: 100px;text-align:right" maxlength=13>
		</td>
	</tr>
	<!--食材名-->
	<tr>
		<td nowrap bgcolor="<%=MASTER_TABLE_TITLE%>" width="60px" height="10px">
			<font color="white">食材名</font>
		</td>
		<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" height="10px" colspan="2">
			＊
			<input type="text" name="txtShokuNm" style="height:18px; width:250px;" maxlength=50>
			＊
		</td>
	</tr>
	</table>	
	
	</td>
	</tr>
	</table>
		<input type="hidden" name="hidPhase"		value=3>
		<input type="hidden" name="hidKensakuHoukou"value=0>
		<input type="hidden" name="hidRcdNumber"	value=0>
		<input type="hidden" name="hidUpFlg"		value=0>
		<input type="hidden" name="hidBtnMode"		value="">
		<input type="hidden" name="hidBtnAllFlg">
		<input type="hidden" name="hidFirstFlg"		value="0">
		<input type="hidden" name="hidDate"			value="<%=Cstr(YEAR(NOW)) & Cstr(MONTH(NOW)) & Cstr(DAY(NOW))%>">
		<input type="hidden" name="hidEigyoCd">
		<input type="hidden" name="hidLocation">
	</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2010/11/24 Ver 001 版数を001とする  by 神田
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