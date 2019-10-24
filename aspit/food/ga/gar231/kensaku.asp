<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		    : kensaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考		　　: FCジー機能
'*  更新履歴　　　　: 2010/03/03 Rev 10.3.3 新規作成 by 宮本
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
<%

'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ

Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ

Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrDefYear				'システム日付-xTemp日(年)
Dim agstrDefMonth				'システム日付-xTemp日(月)
Dim agstrDefDay					'システム日付-xTemp日(日)

Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月
Dim agintSyuS					'週初曜日
Dim agintSyuY					'週初日
Dim agintIndex					'ｶｳﾝﾀ
DIm agintNendoFlg				'年度フラグ
Dim agintGetudoFlg				'月度フラグ
Dim agstrNendo					'年度
Dim agstrGetudo					'月度

Dim agintKBN					'店舗区分
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agstrTenpoDataCnt			'店舗保存配列・件数
Dim agstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列

Dim aplngOwnerKigyoCd	'FCオーナー企業コード(ﾛｸﾞｲﾝ企業)

'企業データ
Dim apstrGetudo
Dim apstrKitenbi
'企業選択用データ
Dim apstrKigyoData()			'企業データ配列
Dim aplngKigyoCnt				'企業データ件数
Dim apstrAllKigyoCd				'全抽出企業データ
'店舗選択用データ
Dim apstrTenpoData()			'店舗データ配列
Dim aplngTenpoCnt				'店舗データ件数
Dim apstrAllKigyoTenpoCd		'全抽出店舗データ

%>


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();

	//検索条件をクッキー保存
	function asjSetDef(){
	
		if (frmKensaku.rdoSort[0].checked == true){
			csSetCookie('DefSort',frmKensaku.rdoSort[0].value-1);
		}else{
			csSetCookie('DefSort',frmKensaku.rdoSort[1].value-1);
		}
		if (frmKensaku.rdoUriage[0].checked == true){
			csSetCookie('DefUriage',frmKensaku.rdoUriage[0].value-1);
		}else{
			csSetCookie('DefUriage',frmKensaku.rdoUriage[1].value-1);
		}	
		if (frmKensaku.rdoZennen[0].checked == true){
			csSetCookie('DefZennen',frmKensaku.rdoZennen[0].value-1);
		}else{
			csSetCookie('DefZennen',frmKensaku.rdoZennen[1].value-1);
		}	
		csSetCookie('DefJoken',frmKensaku.hidJoken.value-1);
		
	}
	
	//初期値をクッキーより取得
	function asjGetDef(){
		var xFlg = csGetCookie("DefSort");
		if (xFlg==""){xFlg=0;}
		frmKensaku.rdoSort[xFlg].checked=true;
		
		var xFlg = csGetCookie("DefUriage");
		if (xFlg==""){xFlg=0;}
		frmKensaku.rdoUriage[xFlg].checked=true;
		
		var xFlg = csGetCookie("DefZennen");
		if (xFlg==""){xFlg=1;}
		frmKensaku.rdoZennen[xFlg].checked=true;
		
		var xFlg = csGetCookie("DefJoken");
		if (xFlg==""){xFlg=0;}
		frmKensaku.rdoJyoken[xFlg].checked=true;			
		frmKensaku.hidJoken.value = parseInt(xFlg)+1;

	}
-->
</script>

</head>

<%

	call csGetCookie
	call csSetCookie

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　　　: 2010/03/03 Rev 10.3.3 新規作成 by 宮本
'************************************************************************
	
	aplngOwnerKigyoCd   = Session("wk_ComCD")
	agintKBN = "1" '本部のみ
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if
	
	call asMakeMonth

	'検索条件の企業データ取得
	If (afGetKigyo = False) Then
		Call asErrorHTML
		Exit Sub
	End If

	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　　　: 2010/03/03 Rev 10.3.3 新規作成 by 宮本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xTemp	
	Dim xCol
	Dim xTo
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初曜日,週初日,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aplngOwnerKigyoCd & "" 

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	'年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ
	agintNendoFlg = apstrData(2,0)
	agintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	agstrKessanM = right("00" & clng(apstrData(0,0)),2)
	agstrKessanD = right("00" & clng(apstrData(1,0)),2)
	agintSyuS = apstrData(5,0)
	agintSyuY = apstrData(4,0)
	
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	agstrNendo = cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	'apstrKitenbi：月度開始日（基点日）、xTo：終了日（使用しない）を返す
	Call csGetGetudoDate(agstrGetudo,agstrKessanD,agintGetudoFlg,apstrKitenbi,xTo)

	'初期表示日付を算出
	if agintKbn = "1" then
		xCol = 6
	else
		xCol = 7
	end if
	
	if apstrData(xCol,0)="" or isNull(apstrData(xCol,0)) then
		xTemp = 0
	else
		xTemp = apstrData(xCol,0)
	end if
	agstrDefDay = Format(DateAdd("d",-1*cint(xTemp),agstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(agstrDefDay,agstrKessanD,agintGetudoFlg,agstrDefMonth)
	'初期表示年度を検索
	agstrDefYear = cfGetTaisyoNendo(agstrDefMonth,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	afGetHiduke = true

End function
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名　　: afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　    : FCｼﾞｰ企業を検索
'*  更新履歴  : 2010/03/03 Rev 10.3.3 新規作成 by 宮本
'************************************************************************
	Dim xIdx
	
	afGetKigyo = False
	
	'企業配列取得
	Select Case cfGetKigyoR(aplngOwnerKigyoCd, apstrKitenbi, 0, aplngKigyoCnt, apstrKigyoData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):" & err.Description, "Error","gar231")
			apintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 1
			Exit Function
			
	End Select
	
	'全取得企業CDのCSVを生成
	apstrAllKigyoCd = ""
	For xIdx = 0 To aplngKigyoCnt-1
		If CLng(Trim(CStr(apstrKigyoData(0,xIdx)))) > 0 Then
			If apstrAllKigyoCd <> "" Then
				apstrAllKigyoCd = apstrAllKigyoCd & ","
			End If
			apstrAllKigyoCd = apstrAllKigyoCd & CStr(apstrKigyoData(0,xIdx))
		End If
	Next
	
	'正常終了
	afGetKigyo = True
End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 成功 ⇒ True、失敗 ⇒ False
'*  備考　　　:
'*  更新履歴  : 2010/03/03 Rev 10.3.3 新規作成 by 宮本
'************************************************************************
	Dim xSql
	Dim xIdx

	afGetTenpo = False
	
	'店舗配列取得
	Select Case cfGetTenpoR(aplngOwnerKigyoCd, apstrKitenbi, 0, aplngTenpoCnt, apstrTenpoData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error","gar231")
			agintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 2
			Exit Function
			
	End Select
	
	'全取得企業CD+店舗CDのCSVを生成
	apstrAllKigyoTenpoCd = ""
	For xIdx = 0 To aplngTenpoCnt-1
		If CLng(Trim(CStr(apstrTenpoData(0,xIdx)))) > 0 Then
			If apstrAllKigyoTenpoCd <> "" Then
				apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & ","
			End If
			apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & Right("0000000" & CStr(apstrTenpoData(0,xIdx)),8) & Right("000" & CStr(apstrTenpoData(1,xIdx)),4)
		End If
	Next
	
	'正常終了
	afGetTenpo = True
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
'*  更新履歴　: 2010/03/03 Rev 10.3.3 新規作成 by 宮本
'************************************************************************
	Dim xIdx
%>
	<!--HTML本文開始-->
	<body onload="asjGetDef();afInnerHTML(frmKensaku.hidJoken.value);afDisableZennen(frmKensaku.hidJoken.value);">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">

	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="4" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td width="210px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="1" name="rdoSort" checked>業態別
			<input type="radio" value="2" name="rdoSort">地区別
		</td>
		<!--リセットボタン-->
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
				onclick="reset();asjGetDef();afInnerHTML(frmKensaku.hidJoken.value);afDisableZennen(frmKensaku.hidJoken.value);">
		</td>	
    </tr>
    <tr>
    	<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="radio" value="1" name="rdoUriage" checked>純売上
			<input type="radio" value="2" name="rdoUriage">総売上
		</td>
	</tr>
    <tr>
    	<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="radio" value="1" name="rdoZennen">同日
			<input type="radio" value="2" name="rdoZennen" checked>同曜日
		</td>
	</tr>		
	<tr>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="radio" value="1" name="rdoJyoken" 
				onclick="hidJoken.value=1;afInnerHTML(1);afDisableZennen(1);">年度
			<input type="radio" value="2" name="rdoJyoken"
				onclick="hidJoken.value=2;afInnerHTML(2);afDisableZennen(2);">月度
			<input type="radio" value="3" name="rdoJyoken"
				onclick="hidJoken.value=3;afInnerHTML(3);afDisableZennen(3);" checked>日
		</td>
		<input type="hidden" name="hidJoken">
    </tr>

	<tr>
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<select size="1" id="KigyoCdList" name="selKigyo" style="width:100%" align="left">
				<%Call csMakeList(apstrKigyoData,0,1,Null,False,aplngKigyoCnt)%>
			</select>
		</td>
	</tr>

   <tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">対象期間</font>
		</td>

		<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" id="idTaisyo"></td>
	</tr>

	<tr>
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">グラフ表示</FONT>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			１頁&nbsp;
			<select size="1" name="selDayPerPage" style="width:50px">
				<%For xIdx = 1 To 50%>
				<option value="<%=xIdx%>" <%If xIdx = 40 Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>
			行
		</td>
	</tr>

	</table>

		<input type="hidden" name="hidKigyoCd" value="<% = aplngOwnerKigyoCd %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidSyuS" value="<% = agintSyuS %>">
		<input type="hidden" name="hidSyuY" value="<% = agintSyuY %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidFrom_year">
		<input type="hidden" name="hidTo_year">
		<input type="hidden" name="hidFrom_month">
		<input type="hidden" name="hidTo_month">
		<input type="hidden" name="hidFrom_day">
		<input type="hidden" name="hidTo_month">
		<input type="hidden" name="hidTo_day">
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidGatudo" value="<% = right(agstrGetudo,2) %>">
		<input type="hidden" name="hidRcdNumber" value="1">
		<input type="hidden" name="hidKensakuHoukou" value ="0">
		<input type="hidden" name="hidnextpage" value="0">
		<input type="hidden" name="hidAllKigyoCd" value="<% = apstrAllKigyoCd%>">
		<input type="hidden" name="hidAllKigyoTenpoCd" value="<% = apstrAllKigyoTenpoCd%>">
		<input type="hidden" name="hidPROCID"   value="<%= Right(Session("PROCID"),1) %>">
		<input type="hidden" name="hidKitenbi" value="<% = apstrKitenbi %>">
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
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　　　: 2010/03/03 Rev 10.3.3 新規作成 by 宮本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gar230/error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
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
'*  更新履歴　　　　: 2010/03/03 Rev 10.3.3 新規作成 by 宮本
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
var agstrSysDate = "" + <%=left(agstrSysDate,4)%> + <%=mid(agstrSysDate,6,2)%> + <%=right(agstrSysDate,2)%>;

function afInnerHTML(apFlg)
{
//apFlg=1･･･年
//apFlg=2･･･月
//apFlg=3･･･日
var apstrHTML;
var apOnclick;
	//対象日FROM
	if (apFlg==3) {
		apOnclick="onclick='afGetYoubiFrom();afGetYoubiTo();'";
	}
	apstrHTML = "<select size='1' name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	if (apFlg==1){
		<% for apintIdx = cint(agstrNendo) - URIAGE_YEARRANGE to cint(agstrNendo) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){
		<%	for apintIdx = cint(left(agstrGetudo,4)) - URIAGE_YEARRANGE to cint(left(agstrGetudo,4)) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
		apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%	for apintIdx = 1 to 12 %>
			apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next %>			
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
		}else{
			<%	for apintIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
			<%	next %>	
		
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
				apstrHTML = apstrHTML + "<select name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 31 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
		}
	}

	apstrHTML = apstrHTML + "&nbsp;～　<br>";
	
	//対象日TO
	apstrHTML = apstrHTML + "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";

	if (apFlg==1){
		<%	for apintIdx = cint(agstrNendo) - URIAGE_YEARRANGE to cint(agstrNendo) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){
		<%	for apintIdx = cint(left(agstrGetudo,4)) - URIAGE_YEARRANGE to cint(left(agstrGetudo,4)) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";

		apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%	for apintIdx = 1 to 12 %>
			apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next %>
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
		}else{
			<%	for apintIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
			<%	next %>	
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
				apstrHTML = apstrHTML + "<select name='TaisyoTo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 31 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiTo'></font>";
		}
	}

	idTaisyo.innerHTML=apstrHTML;
	if (apFlg==1){
		frmKensaku.TaisyoFrom_Year.value=<% = left(agstrDefYear,4) %>;
		frmKensaku.TaisyoTo_Year.value=<% = left(agstrDefYear,4) %>;
	}else{
		if (apFlg==2){
			frmKensaku.TaisyoFrom_Year.value="<% = left(agstrDefMonth,4) %>";
			frmKensaku.TaisyoFrom_Month.value="<% = right(agstrDefMonth,2) %>";
			frmKensaku.TaisyoTo_Year.value="<% = left(agstrDefMonth,4) %>";
			frmKensaku.TaisyoTo_Month.value="<% = right(agstrDefMonth,2) %>";
		}else{
			frmKensaku.TaisyoFrom_Year.value=<% = left(agstrDefDay,4) %>;
			frmKensaku.TaisyoFrom_Month.value="<% = mid(agstrDefDay,6,2) %>";
			frmKensaku.TaisyoFrom_Day.value="<% = right(agstrDefDay,2) %>";
			frmKensaku.TaisyoTo_Year.value=<% = left(agstrDefDay,4) %>;
			frmKensaku.TaisyoTo_Month.value="<% = mid(agstrDefDay,6,2) %>";
			frmKensaku.TaisyoTo_Day.value="<% = right(agstrDefDay,2) %>";
			afGetYoubiFrom();
			afGetYoubiTo();
		}
	}
}

//前年実績ラジオボタン　disable切り替え
function afDisableZennen(vVal){
	if (vVal == 3){
		frmKensaku.rdoZennen[0].disabled = false;
		frmKensaku.rdoZennen[1].disabled = false;
	}else{
		frmKensaku.rdoZennen[0].disabled = true;
		frmKensaku.rdoZennen[1].disabled = true;
	}
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaisyoFrom_Year", _
					"document.frmKensaku.TaisyoFrom_Month", _
					"document.frmKensaku.TaisyoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaisyoTo_Year", _
					"document.frmKensaku.TaisyoTo_Month", _
					"document.frmKensaku.TaisyoTo_Day","YoubiTo" %>
	return true;
}

//対象期間チェック
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
	var apstrDay;
	
	
	if (document.frmKensaku.rdoJyoken[0].checked==true){
	//年
		
		//対象年(From,To)大小比較チェック
		if (frmKensaku.TaisyoFrom_Year.value > frmKensaku.TaisyoTo_Year.value){
			alert("年の範囲指定が誤っています");
			return false;
		}
			
	//月	
	}else if (document.frmKensaku.rdoJyoken[1].checked==true){

		if (frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value > frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
			alert("月の範囲指定が誤っています");
			return false;
		}
				
	//日	
	}else{

		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
		<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>
				     		
	}
		return true;

}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysYear = document.frmKensaku.hidSysYear.value;
	var xSysMonth = document.frmKensaku.hidSysMonth.value;
	var xSysDay = document.frmKensaku.hidSysDay.value;
	var xSysDate;
	var xTaisyoTo;
	
	//システム月のフォーマット
	xSysDate = xSysYear;
	if (xSysMonth.length == 1){
		xSysDate = xSysDate + "0" + xSysMonth;
	}else{
		xSysDate = xSysDate + xSysMonth;
	}
	
	//システム日のフォーマット
	if (xSysDay.length == 1){
		xSysDate = xSysDate + "0" + xSysDay;
	}else{
		xSysDate = xSysDate + xSysDay;
	}
	
	//対象月TOのフォーマット
	xTaisyoTo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xMonth.value;
	}else{
		xTaisyoTo = xTaisyoTo + xMonth.value;
	}
	
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xDay.value;
	}else{
		xTaisyoTo = xTaisyoTo + xDay.value;
	}

	return true;
}
//-->
</script>
<%
end sub
%>
