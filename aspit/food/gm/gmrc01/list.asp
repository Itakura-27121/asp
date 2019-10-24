<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		    : list.asp
'*  機能概要		: 配送カレンダ（締時間）の画面を作成
'*  備考			: ｼﾞｰ機能
'*  更新履歴　　	: 2010/04/01 Rev10.4.1 新規作成 by 宮本
'*					: 2012/12/25 Rev 12.12.25 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>配送カレンダ　プレビュー</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajSearch(){
	
	//ポップアップのsetCookie
	var xintPop       = frmSearch.hidPop.value;
	csSetCookie("DefaultPop"       , xintPop);
	
	<% csChkDate "frmSearch.selYear","frmSearch.selMonth","frmSearch.selDay" %>
	if (frmSearch.hidPop.value==0){
		parent.fraCommand.imgPreview.disabled=true;
		parent.fraCommand.imgPreview.src="../images/preview_disable.gif";
		frmSearch.target = "fraMeisai";
		frmSearch.submit();
	} else {
		parent.fraCommand.imgPreview.disabled=false;
		Win = window.open("","RptFrame","width=789,height=545,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
		parent.fraCommand.imgPreview.src="../images/preview.gif";
		frmSearch.target = "RptFrame";
		frmSearch.submit();
	
	}
}

//プレビューボタン押下時
function afShiteiChk(intPhase)
{
	ajCloseWin();
	
	// クッキー値保存
	csSetCookie("DefaultHyoujiPattern", frmSearch.hidHyoujiPattern.value);
	csSetCookie("DefaultHyojiTani", frmSearch.hidTani.value);
	csSetCookie("DefaultSelKikann", frmSearch.selKikan.selectedIndex);
}

function afGetCookie() {
	var xIdx;
	var apintHyoujiPattern = csGetCookie("DefaultHyoujiPattern");// 表示パターン
	var apintHyojiTani = csGetCookie("DefaultHyojiTani");// 表示単位
	
	// 表示パターン
	if (apintHyoujiPattern == "") {apintHyoujiPattern = 0;}
	for(xIdx = 0; xIdx < document.frmSearch.rdoHyoujiPattern.length; xIdx++) {
		if(document.frmSearch.rdoHyoujiPattern(xIdx).value == apintHyoujiPattern) {
			document.frmSearch.rdoHyoujiPattern(xIdx).checked = true;
			document.frmSearch.hidHyoujiPattern.value = apintHyoujiPattern;
		}
	}
	// 表示単位
	if(apintHyojiTani == ""){apintHyojiTani = 0;}
	for(xIdx = 0; xIdx < document.frmSearch.rdoDisp.length; xIdx++) {
		if(document.frmSearch.rdoDisp(xIdx).value == apintHyojiTani) {
			document.frmSearch.rdoDisp(xIdx).checked = true;
			document.frmSearch.hidTani.value = apintHyojiTani;
		}
	}
}
// ｳｲﾝﾄﾞｳを閉じる
var Win
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}
//-->
</script>
</head>

<%
Dim aplngKigyo			'企業CD
Dim aplngTenpo			'店舗CD

Dim aplngKigyoCnt
Dim apintKigyoResult
Dim aplngTenpoCnt
Dim apintTenpoResult
Dim apstrComData()		'仕入先ﾃﾞｰﾀ
Dim aplngComCnt
Dim apintComResult
	
Dim agstrDateG_F					   '決算月
Dim astrReqSelKigyoTenpoCSV			   '企業+店舗CSV(閉店店舗対応)

Dim apblnFlgReload		'再読込みフラグ
Dim aplngReloadKigyoCd	'再読込み企業CD

'企業選択用配列/件数
Dim aparrKigyoDataTbl()
Dim apintKigyoDataCnt
Dim apstrAllKigyoCd		'全企業CD
'店舗選択用配列/件数
Dim aparrTenpoDataTbl()
Dim apintTenpoDataCnt
Dim apstrTenpoData		'全店舗ｺｰﾄﾞ格納文字列
Dim apstrKigyoData		'企業ｺｰﾄﾞ格納文字列
'仕入先選択用配列/件数
Dim aparrShiireDataTbl()
Dim apintShiireDataCnt

	'クッキー操作関数の呼出
	Call csGetCookie
	Call csSetCookie
	
	'メイン
	call Main
	'データベース接続解除
	call cfCloseDatabase
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	call cfConnectDatabase
				
	'企業ﾛｸﾞｲﾝ
	aplngKigyo = session("wk_comcd")	'企業CD
	aplngTenpo = session("wk_BrcCD")	'店舗CD
		
	aplngReloadKigyoCd = 0
	apblnFlgReload = False
	If Trim(CStr(Request("selKigyo"))) <> "" Then
		aplngReloadKigyoCd = CLng(Trim(CStr(Request("selKigyo"))))
		apblnFlgReload = True
	End If

	'決算月度取得
	if Not (afGetHiduke()) then
		exit sub
	end if

	'FC企業ﾏｽﾀの取得
	If Not afGetKigyoM() Then
		Call cfCloseDatabase
		Exit Sub
	End If

	'店舗マスタの情報取得
	If Not afGetTenpo() Then
		Call cfCloseDatabase
		Exit Sub
	End If

	'仕入先,店舗ﾃﾞｰﾀ取得
	if Not(afGetMst_Kigyo) then exit sub
	
	' 本部ログイン時は店舗-仕入先セレクトボックスを親子にする
	cgstrSecondValueNm	= "valTenpo"									'リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtTenpo"									'リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"									'リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(aparrTenpoDataTbl,cgintFirst)						'配列セット(店舗)
	call csMoveArray(apstrComData,cgintSecond)							'配列セット(仕入先)
	call csMakeSecondArray(apintComResult,apintTenpoDataCnt,0,3,0,1)	'Java配列セット

	call csChgSecondListValue()
	
	'HTML文作成
	call asEditHTML
	
end sub

Sub asEditHTML
Dim xOnload

	xOnload = "csChgSecondListValue(frmSearch.selGyosya,frmSearch.selTenpo.selectedIndex,0,false,true,valTenpo,txtTenpo,cntTenpo);"
	xOnload = xOnload & "afGetCookie();"
	xOnload = xOnload & "afGetCookie_Pop();"
	
%>
<script language="JavaScript">
<!--//
function afGetCookie() {
	var	apTemp;

	apTemp = csGetCookie("DefaultHyoujiTani");
	if(apTemp == ""){apTemp = 0;}

	if(apTemp == 0) {
		frmSearch.rdoDisp[0].checked = true;
	} else {
		frmSearch.rdoDisp[1].checked = true;
	}
		
}

function afGetCookie_Pop() {

	var xintPop       = csGetCookie("DefaultPop");
	if (xintPop       == "") {xintPop = 0};
	// ポップアップ確認
	if (frmSearch.chkPop != undefined) {
		if (xintPop == 0) {	
			frmSearch.chkPop.checked = false;
			frmSearch.chkPop.value = xintPop;
			frmSearch.hidPop.value=0;
		} else {
			frmSearch.chkPop.checked = true;
			frmSearch.chkPop.value = xintPop;
			frmSearch.hidPop.value=1;
		} 
	}	
	
}

//-->
</script>
<%

	Dim xintHyoujiPattern		'初期値 - 表示パターン
	Dim xintTani				'初期値 - 単位
	Dim xNowYear				'初期値 - 年
	Dim xNowMonth				'初期値 - 月
	Dim xNowDay					'初期値 - 日

	'初期値取得
	If apblnFlgReload = False Then
		'初期表示の場合
		xintHyoujiPattern      = 0
		xintTani			   = 0
	Else
		'再読込みの場合
		xintHyoujiPattern      = CInt(Trim(CStr(Request("hidHyoujiPattern"))))
		xintTani			   = CInt(Trim(CStr(Request("hidTani"))))
	End If

%>
	<body onload="<%=xOnload%><%If apblnFlgReload = False Then Response.Write("afGetCookie();") End If%>">
		<form action="../gmrc00/crw.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td nowrap bgcolor="<%= SELL_TABLE_TITLE %>" width="20%">
			<font color="white">表示パターン</font></td>
		<td nowrap bgcolor="<%= SELL_TABLE_FIELD %>">
			<input type="radio" name="rdoHyoujiPattern" value="0" onclick="hidHyoujiPattern.value=0" <%If xintHyoujiPattern = 0 Then Response.Write("checked") End If%>>配送情報
			<input type="radio" name="rdoHyoujiPattern" value="1" onclick="hidHyoujiPattern.value=1" <%If xintHyoujiPattern = 1 Then Response.Write("checked") End If%>>締情報
			<input type="hidden" name="hidHyoujiPattern" value="<%= xintHyoujiPattern%>" >
		</td>
	</tr>
	<tr HEIGHT="20px">
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>" width="20%">
			<font color="white">企業名(R)</font></td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<select name="selKigyo" style="WIDTH:100%"
			 onchange="frmSearch.action='list.asp';frmSearch.target='fraList';frmSearch.submit();" 　>
				<%call csMakeList(aparrKigyoDataTbl,0,1,aplngReloadKigyoCd,false,apintKigyoDataCnt)%>
			</select>
	<tr HEIGHT="20px">
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">店舗名</font></td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<select name="selTenpo" style="WIDTH:100%"
				 onchange="csChgSecondListValue(frmSearch.selGyosya,frmSearch.selTenpo.selectedIndex,0,false,true,valTenpo,txtTenpo,cntTenpo);">
<%					call csMakeList(aparrTenpoDataTbl,0,1,0,false,apintTenpoDataCnt)	%>
			</select>
	<tr HEIGHT="20px">
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">仕入先名</font></td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<select name="selGyosya" style="WIDTH:100%">
<%			''		call csMakeList(apstrComData,0,1,0,true,aplngComCnt)	%>
			</select>
	<tr HEIGHT="20px">
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">表示単位</font></td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="radio" name="rdoDisp" value="0" onclick="hidTani.value=0" <%If xintTani = 0 Then Response.Write("checked") End If%>>店舗単位
			<input type="radio" name="rdoDisp" value="1" onclick="hidTani.value=1" <%If xintTani = 1 Then Response.Write("checked") End If%>>仕入先単位</td></tr>
			<input type="hidden" name="hidTani" value="<%= xintTani%>" >
<%
	'対象年月
	call asSet_Taishokikan 
%>
	<%'----- 出力方法(hidPop = 0:通常 1:ポップアップ) -----%>	
	<input type="hidden" name="hidPop" value="0">
	<tr>
		<td nowrap WIDTH="90px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">出力方法</font>
		</td>
		<td nowrap WIDTH="250px" colspan="4" bgcolor="<% = SELL_TABLE_FIELD %>">
			<label for="chkPop_0">
				<input type="checkbox" name="chkPop" id="chkPop_0" onclick="if(chkPop.checked==true){frmSearch.hidPop.value=1}else{frmSearch.hidPop.value=0};">ポップアップ
			</label>
		</td>
	</tr>
	</table>
	</form>
	
</body>
</html>

<%
end sub
%>

<%
Sub asSet_Taishokikan()
'************************************************************************
'*  関数名　　: Sub asSet_Taishokikan() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の対象期間データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: デフォルト値：システム日付～システム日付の1ヶ月後
'*  更新履歴　: 2010/04/01 Rev10.4.1 新規作成 by 宮本
'************************************************************************
Dim xIdx			'ループカウンタ
Dim xNowYear		'初期値 - 年
Dim xNowMonth		'初期値 - 月
Dim xNowDay			'初期値 - 日

	'初期値取得
	If apblnFlgReload = False Then
		'初期表示の場合
		xNowYear			   = CLng(DatePart("yyyy",now))
		xNowMonth			   = CInt(DatePart("m",now))
		xNowDay				   = CInt(DatePart("d",now))
	Else
		'再読込みの場合
		xNowYear			   = CLng(Trim(CStr(Request("selYear"))))
		xNowMonth			   = CInt(Trim(CStr(Request("selMonth"))))
		xNowDay				   = CInt(Trim(CStr(Request("selDay"))))
	End If
%>	
	<tr HEIGHT="20px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">対象期間</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
		<%'年Fromセット%>
			<select id="TaishoFrom_Year" name="selYear" style="HEIGHT: 20px; WIDTH: 55px">
				<%for xIdx = (xNowYear) to (xNowYear + 1)%>
					<option value="<%=xIdx%>" <%If xIdx = xNowYear Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%next%>
			</select>年
			
		<%'月Fromセット%>
			<select id="TaishoFrom_Month" name="selMonth" style="HEIGHT: 20px; WIDTH: 40px">
				<%for xIdx = 1 to  12%>
					<option value="<%=xIdx%>" <%If xIdx = xNowMonth Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%next%>
			</select>月
		<%'日Fromセット%>
			<select id="TaishoFrom_Day" name="selDay" style="HEIGHT: 20px; WIDTH: 40px">
				<%for xIdx = 1 to  31%>
					<option value="<%=xIdx%>" <%If xIdx = xNowDay Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%next%>
			</select>日　～31日間
		</td>
	</tr>
<%
end sub
%>

<%
Function afGetKigyoM()
'************************************************************************
'*  関数名　　	: Function afGetKigyoM() 
'*  版数　　　	: 002
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True:成功 False:失敗
'*  備考　　　	: 
'*  更新履歴  　: 2010/04/01 Rev10.4.1 新規作成 by 宮本
'************************************************************************
	Dim xIdx
	Dim xSql
	
	afGetKigyoM = False
	
	'企業配列取得
	Select Case cfGetKigyoR(aplngKigyo, agstrDateG_F, "", apintKigyoDataCnt, aparrKigyoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):企業配列取得エラー(" & err.Description & ")", "Error","gmrc01")
			Call asDispHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call asDispHTML(1)
			Exit Function
	End Select
	
	'全取得企業CDのCSVを生成
	apstrAllKigyoCd = ""
	For xIdx = 0 To apintKigyoDataCnt - 1
		If CLng(Trim(CStr(aparrKigyoDataTbl(0,xIdx)))) > 0 Then
			If apstrAllKigyoCd <> "" Then
				apstrAllKigyoCd = apstrAllKigyoCd & ","
			End If
			apstrAllKigyoCd = apstrAllKigyoCd & CStr(aparrKigyoDataTbl(0,xIdx))
		End If
	Next
	
	If apstrAllKigyoCd = "" Then
		Call asDispHTML(0)
		Exit Function
	End If
	
	afGetKigyoM = True
End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名		: Function afGetTenpo() 
'*  版数		: 001
'*  機能概要	: 検索条件の店舗データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴  　: 2010/04/01 Rev10.4.1 新規作成 by 宮本
'************************************************************************
    Dim xSql
    Dim xIdx
	Dim xTempTbl()
	Dim xTempCnt
	
	afGetTenpo = False
	
	'店舗配列取得
	Select Case cfGetTenpoR(aplngKigyo, agstrDateG_F, "", xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):店舗配列取得エラー(" & err.Description & ")", "Error","gmrc01")
			Call asDispHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call asDispHTML(1)
			Exit Function
	End Select
	
	'選択企業CDに該当する企業CD+店舗CDのCSVを生成
	apstrTenpoData = ""
	'企業CDのCSVを生成
	apstrKigyoData = ""
	Erase aparrTenpoDataTbl
	'選択無しを作成
	Redim Preserve aparrTenpoDataTbl(1, 0)
	aparrTenpoDataTbl(0, 0) = "0"
	aparrTenpoDataTbl(1, 0) = "選択なし"
	apintTenpoDataCnt = 1
	'以降の行を作成
	For xIdx = 0 To xTempCnt - 1
		If CLng(Trim(CStr(xTempTbl(0,xIdx)))) = aplngReloadKigyoCd Then
			Redim Preserve aparrTenpoDataTbl(1, apintTenpoDataCnt)
			aparrTenpoDataTbl(0, apintTenpoDataCnt) = Trim(CStr(xTempTbl(1,xIdx)))
			aparrTenpoDataTbl(1, apintTenpoDataCnt) = Trim(CStr(xTempTbl(2,xIdx)))
			apintTenpoDataCnt = apintTenpoDataCnt + 1
			If apstrTenpoData <> "" Then
				apstrTenpoData = apstrTenpoData & ","
				apstrKigyoData = apstrKigyoData & ","
			End If
			apstrTenpoData = apstrTenpoData & "'" & Trim(CStr(xTempTbl(1,xIdx))) & "'"
			apstrKigyoData = apstrKigyoData & "'" & Trim(CStr(xTempTbl(0,xIdx))) & "'"
		End If
	Next
	
	'対象店舗が存在しない場合、エラー回避のため仮の値を入れておく（店舗、企業）
	If apstrTenpoData = "" Then
		apstrTenpoData = "'0'"
		apstrKigyoData = "'0'"
	End If
	
	afGetTenpo = True
End Function
%>

<%
function afGetMst_Kigyo()
'************************************************************************
'*  関数名　　: afGetMst_Kigyo() 
'*  版数　　　: 001
'*  機能概要　: 仕入先,店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/01 Rev10.4.1 新規作成 by 宮本
'************************************************************************
Dim xSql	'SQL文
Dim xTemp	'Temp

	afGetMst_Kigyo = false

	xSql = " SELECT M_店舗仕入先選択.仕入先CD, 仕入先略称, M_店舗仕入先選択.店舗CD "
	xSql = xSql & " ,Right('0000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8)"
	xSql = xSql & "  + Right('000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) AS 店舗CD2"
	xSql = xSql & " FROM M_企業仕入先"
	xSql = xSql & " INNER JOIN (SELECT * FROM M_店舗仕入先選択 WHERE 店舗CD<>0) M_店舗仕入先選択"
	xSql = xSql & "   ON M_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"
	xSql = xSql & "  AND M_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD"
	xSql = xSql & " WHERE (  RIGHT('0000000' + CONVERT(Varchar, M_店舗仕入先選択.企業CD), 8)"
	xSql = xSql & "        + RIGHT('000'     + CONVERT(Varchar, M_店舗仕入先選択.店舗CD), 4)) IN (" & apstrTenpoData & ")"
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT 100000000 + 配送部門CD,'(配送)' + 店舗名称, WK_配送.店舗CD "
	xSql = xSql & " ,Right('0000000' + Convert(Varchar, WK_配送.企業CD), 8)"
	xSql = xSql & "  + Right('000' + Convert(Varchar, WK_配送.店舗CD), 4) AS 店舗CD2"
	xSql = xSql & " FROM (SELECT 企業CD, 配送部門CD, 店舗CD FROM VM_企業店舗食材"
	xSql = xSql & "			WHERE (  RIGHT('0000000' + CONVERT(Varchar, 企業CD), 8)"
	xSql = xSql & "				+ RIGHT('000'     + CONVERT(Varchar, 店舗CD), 4)) IN (" & apstrTenpoData & ")"
	xSql = xSql & "         AND 配送部門CD<>0"
	xSql = xSql & "       GROUP BY 企業CD, 配送部門CD, 店舗CD) WK_配送"
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql & "   ON WK_配送.企業CD=M_店舗.企業CD"
	xSql = xSql & "  AND WK_配送.配送部門CD=M_店舗.店舗CD"
''
	xSql = xSql & " union select 仕入先CD, 仕入先略称, 0 as 店舗CD, '0' as 店舗CD2 from M_企業仕入先 where 企業CD IN(" & apstrKigyoData & ")"
''
	xSql = xSql & " ORDER BY 3, 1"
	
	apintComResult=cfMkArraySearchData(xSql,aplngComCnt,apstrComData,false)
	select case apintComResult
	case SQL_NG'ｴﾗｰ
		Call csOutputLogtxt(SQL_NG, "検索処理エラー：" & xSql, "Error", "gmrc01")
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_SUCCESS
	end select

	afGetMst_Kigyo = true

End function
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: true or false
'*  備考　　　:
'*  更新履歴　: 2010/04/01 Rev10.4.1 新規作成 by 宮本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xintGetudoFlg
	Dim xstrKessanM
	Dim xstrKessanD
	Dim xstrGetudo
	Dim xstrSysDate
	Dim xstrDateG_T
	Dim xstrDateG_F
	
	Dim xlngKigyoCd
	
	'企業起動の場合 -- ログイン企業CD
	xlngKigyoCd = aplngKigyo
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & xlngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(list.asp):" & err.Description & "【SQL】" & apstrSql, "Error","")
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asMessageHTML(1)
		exit function
	case SQL_SUCCESS
	end select

	'月度ﾌﾗｸﾞ
	xintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	xstrKessanM = right("00" & clng(apstrData(0,0)),2) '決算月
	xstrKessanD = right("00" & clng(apstrData(1,0)),2) '決算日
	
	'月度を検索
	call csGetGetudo(format(xstrSysDate,"yyyy/mm/dd"),xstrKessanD,xintGetudoFlg,xstrGetudo)
	'年度を検索
	call csGetGetudoDate(xstrGetudo,xstrKessanD,xintGetudoFlg,xstrDateG_F,xstrDateG_T)

	agstrDateG_F = xstrDateG_F
	afGetHiduke = true 

End function
%>

<%
sub asMessageHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: MsgCd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/01 Rev10.4.1 新規作成 by 宮本
'************************************************************************
Dim xMsg

	select case clng(pErr)
	case 1
		xMsg="対象となる企業が登録されていません"
	case 2
		xMsg="対象となる企業が登録されていません"
	case SQL_DATA_DEL
		xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case SQL_DATA_NONE
		xMsg = "検索データがありませんでした"
	case SQL_NG
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
	%>	
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= xMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</html>
<%
end sub
%>
