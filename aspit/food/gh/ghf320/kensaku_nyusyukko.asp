<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="ghf320common.asp"-->
<%
'************************************************************************
'*  ファイル名　	: kensaku_nyusyukko.asp
'*  版数　　　　	: 001
'*  機能概要　　	: 検索部表示（入出庫明細用）
'*  備考　　　　	:
'*  更新履歴		: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴		: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*                  : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ZAIKO_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();

//選択･入力値チェック
function afInputChk()
{
	//対象日チェック
	if (afTaishobiChk()==false) {
		return false;
	}
	
	/*ﾛｯﾄ番号*/
	//全角→半角
	csFuncToHankaku(document.frmKensaku.txtLotNoFrom);
	csFuncToHankaku(document.frmKensaku.txtLotNoTo);
	//SQL不正文字ﾁｪｯｸ
	csFuncChkSQL(document.frmKensaku.txtLotNoFrom);
	csFuncChkSQL(document.frmKensaku.txtLotNoTo);
	//英数値ﾁｪｯｸ
	if (csFuncChkSyokuzaiCd(document.frmKensaku.txtLotNoFrom,'ロット番号',true)==false){return false};
	if (csFuncChkSyokuzaiCd(document.frmKensaku.txtLotNoTo,'ロット番号',true)==false){return false};
	//桁数ﾁｪｯｸ
	if (csFuncChkLength(document.frmKensaku.txtLotNoFrom,20)==false){return false};
	if (csFuncChkLength(document.frmKensaku.txtLotNoTo,20)==false){return false};
	//大小ﾁｪｯｸ
	//if (csFuncNumcompare(document.frmKensaku.txtLotNoFrom,document.frmKensaku.txtLotNoTo)==false){return false;};
	if (document.frmKensaku.txtLotNoFrom.value!='' && document.frmKensaku.txtLotNoTo.value!=''){
		if (document.frmKensaku.txtLotNoFrom.value>document.frmKensaku.txtLotNoTo.value){
			alert("範囲指定が誤っています");
			document.frmKensaku.txtLotNoFrom.focus();
			return false;}
	}
	
	return true;
}

//対象日チェック
function afTaishobiChk()
{
	//日付の妥当性チェック
	<% csChkDate "document.frmKensaku.selYear_From1","document.frmKensaku.selMonth_From1","document.frmKensaku.selDay_From1" %>
	if (document.frmKensaku.selYear_To1.value!='' || document.frmKensaku.selMonth_To1.value!='' || document.frmKensaku.selDay_To1.value!='') {
		//日付の妥当性チェック
		<% csChkDate "document.frmKensaku.selYear_To1","document.frmKensaku.selMonth_To1","document.frmKensaku.selDay_To1" %>
		//大小比較チェック
		<% csDatecompare "document.frmKensaku.selYear_From1","document.frmKensaku.selMonth_From1","document.frmKensaku.selDay_From1","document.frmKensaku.selYear_To1","document.frmKensaku.selMonth_To1","document.frmKensaku.selDay_To1" %>	
	}
	if (document.frmKensaku.selYear_From2.value!='' || document.frmKensaku.selMonth_From2.value!='' || document.frmKensaku.selDay_From2.value!='') {
		//日付の妥当性チェック
		<% csChkDate "document.frmKensaku.selYear_From2","document.frmKensaku.selMonth_From2","document.frmKensaku.selDay_From2" %>
	}
	if (document.frmKensaku.selYear_To2.value!='' || document.frmKensaku.selMonth_To2.value!='' || document.frmKensaku.selDay_To2.value!='') {
		//日付の妥当性チェック
		<% csChkDate "document.frmKensaku.selYear_To2","document.frmKensaku.selMonth_To2","document.frmKensaku.selDay_To2" %>
	}
	if (document.frmKensaku.selYear_From2.value!='' && document.frmKensaku.selYear_To2.value!='') {
		//大小比較チェック
		<% csDatecompare "document.frmKensaku.selYear_From2","document.frmKensaku.selMonth_From2","document.frmKensaku.selDay_From2","document.frmKensaku.selYear_To2","document.frmKensaku.selMonth_To2","document.frmKensaku.selDay_To2" %>		
	}
	return true;
}

//クッキー取得
function asjGetCookie(intCookieFlg)
{
	
}

//クッキー保存
function asjSetCookie()
{
	var xSet = "";
	xSet = frmKensaku.selYear_From1.value + ',' + frmKensaku.selMonth_From1.value + ',' + frmKensaku.selDay_From1.value + ',' 
	xSet = xSet + frmKensaku.selYear_To1.value + ',' + frmKensaku.selMonth_To1.value + ',' + frmKensaku.selDay_To1.value + ','
	xSet = xSet + frmKensaku.selYear_From2.value + ',' + frmKensaku.selMonth_From2.value + ',' + frmKensaku.selDay_From2.value + ','
	xSet = xSet + frmKensaku.selYear_To2.value + ',' + frmKensaku.selMonth_To2.value + ',' + frmKensaku.selDay_To2.value + ','
	xSet = xSet + frmKensaku.txtLotNoFrom.value + ',' + frmKensaku.txtLotNoTo.value + ',' + frmKensaku.selNyusyukkoKubun.value
		if (frmKensaku.rdoHyojiTani[0].checked == true) {
			xSet = xSet + ',0';
		} else {
			xSet = xSet + ',1';
		}
	csSetCookie('gfh320nyusyukko', xSet);	
}

function asSetDisabled(intKubun)
{
	if (intKubun == 0) {
		document.frmKensaku.selNyusyukkoKubun.removeAttribute("disabled");
	} else {
		document.frmKensaku.selNyusyukkoKubun.setAttribute("disabled", true);
	}
}

//ｶﾚﾝﾀﾞｰ呼出時frame高さを変更する関数
function asSetParentFrameRow(vFlg){

	if (vFlg == true){
		//高さを変更
		parent.document.getElementById("fraNyushukkoParent").rows = "190px,*";
	}else{
		//高さを戻す
		parent.document.getElementById("fraNyushukkoParent").rows = "155px,*";
	}
}

//ｶﾚﾝﾀﾞｰ閉じた後処理
function asAfterCloseCalender(){

	asSetParentFrameRow(false);
}

<%
Call csFuncToHankaku()
Call csFuncChkSQL()
Call csFuncChkSyokuzaiCd()
Call csFuncChkLength()
Call csFuncNumcompare()
%>

//-->
</script>
</head>

<%
'変数宣言
Dim agstrSessionID					'セッションID
Dim agstrDateTime					'作成日時(引継ぎ内容)
Dim aglngLoginKigyoCd				'ログイン企業コード
Dim aglngLoginTenpoEigyosyoCd		'ログイン店舗営業所コード
Dim agintError						'エラー処理コード

'検索画面
Dim agstrNSFromY
Dim agstrNSFromM
Dim agstrNSFromD
Dim agstrNSToY
Dim agstrNSToM
Dim agstrNSToD
Dim agstrSyomiFromY
Dim agstrSyomiFromM
Dim agstrSyomiFromD
Dim agstrSyomiToY
Dim agstrSyomiToM
Dim agstrSyomiToD
Dim agstrLotFrom
Dim agstrLotTo
Dim agstrNSKubun
Dim agstrHyojiTani
	
	Call csSetCookie
	Call csGetCookie
	
	Call asMain()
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
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************

	agstrSessionID = Session.SessionID
	aglngLoginKigyoCd   = Session("wk_ComCD")
	aglngLoginTenpoEigyosyoCd   = Session("Wk_BrcCd")
	
	if Request("hidCookieFlg") = "1" then
		'クッキー値をカンマ区切りでセット
		Call asSetCookieData
	end if
	
	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Sub asSetCookieData()
'************************************************************************
'*  関数名　　: sub asSetCookieData() 
'*  版数　　　: 001
'*  機能概要　: 検索時のリクエスト値セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim xStr
	
	xStr = Split(Request("gfh320nyusyukko"), ",")

	agstrNSFromY	= xStr(0)
	agstrNSFromM	= xStr(1)
	agstrNSFromD	= xStr(2)
	agstrNSToY		= xStr(3)
	agstrNSToM		= xStr(4)
	agstrNSToD		= xStr(5)
	agstrSyomiFromY = xStr(6)
	agstrSyomiFromM = xStr(7)
	agstrSyomiFromD = xStr(8)
	agstrSyomiToY	= xStr(9)
	agstrSyomiToM	= xStr(10)
	agstrSyomiToD	= xStr(11)
	agstrLotFrom	= xStr(12)
	agstrLotTo		= xStr(13)
	agstrNSKubun	= xStr(14)
	agstrHyojiTani	= xStr(15)
	
End Sub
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
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim xIndex	
Dim xCommand

	if Request("hidKensakuFlg") = "1" then
		xCommand = "frmCommand.submit();"
	else
		xCommand = ""
	end if

	'選択値セット
	dim xChk1
	dim xChk2
	dim xDisabled
	if agstrHyojiTani = "0" then
		xChk1 = "checked"
		xChk2 = ""
		xDisabled = "asSetDisabled(0)"
	else
		xChk1 = ""				
		xChk2 = "checked"
		xDisabled = "asSetDisabled(1)"
	end if

%>
	
<!--HTML本文開始-->
<body onload="asjGetCookie(<%=Request("hidCookieFlg")%>);<%=xCommand%>;<%=xDisabled%>;" onunload="asjSetCookie(<%=Request("hidAlertKubun")%>);" style="margin:0px; padding:0px;">
<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>

<div id="divMain" style="margin:5px;">
<form action="meisai_nyusyukko.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="580px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ZAIKO_TABLE_BORDERCOLOR %>" bordercolordark="<% = ZAIKO_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ZAIKO_TABLE_BORDERCOLORLIGHT %>">
		<!--日付-->
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap>
				<font color="white">入出庫日</font>
			</td>
			<td width="480px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2">
			<%	Call asSetNyusyukkoDay	%>
			</td>
		</tr>

		<!--賞味期限-->
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap>
				<font color="white">賞味期限</font>
			</td>
			<td width="480px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2">
			<%	Call asSetSyomikigenDay	%>
			</td>
		</tr>

		<!--ロットNo-->
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap>
				<font color="white">ロット番号</font>
			</td>
			<td width="480px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2">
				<input type="text" name="txtLotNoFrom" style="width:190px; text-align:right; ime-mode:disabled;" maxlength="20" value="<%=agstrLotFrom%>">
				&nbsp;～&nbsp;
				<input type="text" name="txtLotNoTo" style="width:190px; text-align:right; ime-mode:disabled;" maxlength="20" value="<%=agstrLotTo%>">
			</td>
		</tr>		

		<!--入出庫区分-->
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap>
				<font color="white">入出庫区分</font>
			</td>
			<td width="480px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2">
			<%
				'選択値セット
				dim xSelect1
				dim xSelect2
				dim xSelect3
				dim xSelect4
				dim xSelect5
				dim xSelect6
				dim xSelect7
				dim xSelect8
				dim xSelect9
				dim xSelect10
				dim xSelect11
				dim xSelect12
				xSelect1 = ""
				xSelect2 = ""
				xSelect3 = ""
				xSelect4 = ""
				xSelect5 = ""
				xSelect6 = ""
				xSelect7 = ""
				xSelect8 = ""
				xSelect9 = ""
				xSelect10 = ""
				xSelect11 = ""
				xSelect12 = ""
				if agstrNSKubun = "-1" then
					xSelect1 = "selected"
				elseif agstrNSKubun = "0" then
					xSelect2 = "selected"
				elseif agstrNSKubun = "1" then
					xSelect3 = "selected"
				elseif agstrNSKubun = "2" then
					xSelect4 = "selected"
				elseif agstrNSKubun = "9" then
					xSelect6 = "selected"
				elseif agstrNSKubun = "10" then
					xSelect7 = "selected"
				elseif agstrNSKubun = "11" then
					xSelect8 = "selected"
				elseif agstrNSKubun = "12" then
					xSelect9 = "selected"
				elseif agstrNSKubun = "13" then
					xSelect10 = "selected"
				elseif agstrNSKubun = "19" then
					xSelect12 = "selected"
				elseif agstrNSKubun = "24" then
					xSelect5 = "selected"
				end if
			%>
				<select size="1" id="selNyusyukkoKubun" name="selNyusyukkoKubun" style="width:190px;">
					<option value="-1" <%=xSelect1%>>選択なし</option>
					<option value="0"  <%=xSelect2%>>通常入庫</option>
					<option value="1"  <%=xSelect3%>>引当変更入庫</option>
					<option value="2"  <%=xSelect4%>>返品入庫</option>
					<option value="9"  <%=xSelect6%>>その他入庫</option>
					<option value="10" <%=xSelect7%>>自動引当出庫</option>
					<option value="11" <%=xSelect8%>>引当変更出庫</option>
					<option value="12" <%=xSelect9%>>メーカー返品</option>
					<option value="13" <%=xSelect10%>>廃棄</option>
					<option value="19" <%=xSelect12%>>その他出庫</option>
					<option value="24" <%=xSelect5%>>帳残調整</option>
					</option>
				</select>
			</td>
		</tr>		

		<!--表示単位-->
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap>
				<font color="white">表示単位</font>
			</td>
			<td width="340px" bgcolor="<% = ZAIKO_TABLE_FIELD %>">
				<input name="rdoHyojiTani" id="rdoHyojiTani_1" type="radio" value="0" <%=xChk1%> onclick="asSetDisabled(0);">
					<label for="rdoHyojiTani_1">明細単位</label>&nbsp;&nbsp;&nbsp;&nbsp;
				<input name="rdoHyojiTani" id="rdoHyojiTani_2" type="radio" value="1" <%=xChk2%> onclick="asSetDisabled(1);">
					<label for="rdoHyojiTani_2">賞味期限単位</label>
			</td>
			<td bgcolor="<% = ZAIKO_TABLE_FIELD %>" align=center>
				<input type="button" style="WIDTH: 100px" name="btnReset" value="入力リセット" onclick="reset();<%=xDisabled%>;">
			</td>
		</tr>
		<input type="hidden" name="hidDefaultHyojiFlg" value="0">
		<input type="hidden" name="hidSessionID" value="<%=Request("hidSessionID")%>">
		<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">
		<input type="hidden" name="hidYear_From" value="<%=Request("hidYear_From")%>">	
		<input type="hidden" name="hidMonth_From" value="<%=Request("hidMonth_From")%>">	
		<input type="hidden" name="hidDay_From" value="<%=Request("hidDay_From")%>">	
		<input type="hidden" name="hidSiiresakiCd" value="<%=Request("hidSiiresakiCd")%>">	
		<input type="hidden" name="hidEigyosyoCd" value="<%=Request("hidEigyosyoCd")%>">	
		<input type="hidden" name="hidEigyosyoNm" value="<%=Request("hidEigyosyoNm")%>">	
		<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">	
		<input type="hidden" name="hidKigyoNm" value="<%=Request("hidKigyoNm")%>">	
		<input type="hidden" name="hidSyokuzaiCd" value="<%=Request("hidSyokuzaiCd")%>">	
		<input type="hidden" name="hidSyokuzaiNm" value="<%=Request("hidSyokuzaiNm")%>">	
		<input type="hidden" name="hidKigyoSyokuzaiCd" value="<%=Request("hidKigyoSyokuzaiCd")%>">	
		<input type="hidden" name="hidKigyoSyokuzaiNm" value="<%=Request("hidKigyoSyokuzaiNm")%>">	
		<input type="hidden" name="hidKikaku" value="<%=Request("hidKikaku")%>">	
		<input type="hidden" name="hidTani" value="<%=Request("hidTani")%>">	
		<input type="hidden" name="hidIrisu" value="<%=Request("hidIrisu")%>">
		<input type="hidden" name="hidZaikoTani" value="<%=Request("hidZaikoTani")%>">
		<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">			
		<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
		<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
		<input type="hidden" name="hidDispKensu" value="<%=Request("hidDispKensu")%>">
		<input type="hidden" name="hidUpdPhase" value="0">
		<input type="hidden" name="hidAlertKubun" value="<%=Request("hidAlertKubun")%>">
		<input type="hidden" name="hidUpFlg" value="<%=Request("hidUpFlg")%>">
	</table>
</form>

<!-- コマンド部呼び出し -->
<form name="frmCommand" action="command.asp" target="fraCommand" method="post">
	<input type="hidden" name="hidSessionID" value="<%=Request("hidSessionID")%>">
	<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">
	<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">
	<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
	<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
	<input type="hidden" name="hidYear_From" value="<%=Request("hidYear_From")%>">
	<input type="hidden" name="hidMonth_From" value="<%=Request("hidMonth_From")%>">
	<input type="hidden" name="hidDay_From" value="<%=Request("hidDay_From")%>">
	<input type="hidden" name="hidSiiresakiCd" value="<%=Request("hidSiiresakiCd")%>">
	<input type="hidden" name="hidEigyosyoCd" value="<%=Request("hidEigyosyoCd")%>">
	<input type="hidden" name="hidEigyosyoNm" value="<%=Request("hidEigyosyoNm")%>">
	<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">
	<input type="hidden" name="hidKigyoNm" value="<%=Request("hidKigyoNm")%>">
	<input type="hidden" name="hidSyokuzaiCd" value="<%=Request("hidSyokuzaiCd")%>">
	<input type="hidden" name="hidSyokuzaiNm" value="<%=Request("hidSyokuzaiNm")%>">
	<input type="hidden" name="hidKikaku" value="<%=Request("hidKikaku")%>">
	<input type="hidden" name="hidTani" value="<%=Request("hidTani")%>">
	<input type="hidden" name="hidIrisu" value="<%=Request("hidIrisu")%>">
	<input type="hidden" name="hidZaikoTani" value="<%=Request("hidZaikoTani")%>">
	<input type="hidden" name="rdoHyojiZaiko" value="<%=Request("rdoHyojiZaiko")%>">
	<input type="hidden" name="hidKigyoSyokuzaiCd" value="<%=Request("hidKigyoSyokuzaiCd")%>">
	<input type="hidden" name="hidKigyoSyokuzaiNm" value="<%=Request("hidKigyoSyokuzaiNm")%>">
	<input type="hidden" name="hidCommandHyojiFlg" value="<%=Request("hidCommandHyojiFlg")%>">
	<input type="hidden" name="hidKensakuFlg" value="<%=Request("hidKensakuFlg")%>">
	<input type="hidden" name="hidAlertKubun" value="<%=Request("hidAlertKubun")%>">
	<input type="hidden" name="hidUpFlg" value="<%=Request("hidUpFlg")%>">	
</form>
</div>

</body>

</html>
<%

End Sub
%>

<%
Sub asSetNyusyukkoDay()
'************************************************************************
'*  関数名　　: asSetNyusyukkoDay() 
'*  版数　　　: 001
'*  機能概要　: 入出庫日のｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xYear		'年
Dim xMonth		'月
Dim xDay		'日
Dim xIdx		'ｶｳﾝﾀ
Dim xYear_To
Dim xMonth_To
Dim xDay_To
	
	'年月日ｾｯﾄ
	xYear = Request("hidYear_From")
	xMonth = Request("hidMonth_From")
	xDay = Request("hidDay_From")
	if agstrNSFromY <> "" then
		xYear = agstrNSFromY
		xMonth = agstrNSFromM
		xDay = agstrNSFromD
	end if
	if agstrNSToY = "" then
		agstrNSToY = 0
		agstrNSToM = 0
		agstrNSToD = 0
	end if
	
	If Cstr(agstrNSToY) <> "" And Cstr(agstrNSToY) <> "0" Then
		xYear_To  = agstrNSToY
		xMonth_To = agstrNSToM
		xDay_To   = agstrNSToD
	Else
		If Trim(Request("hidSelKikanTo")) <> "" Then
			xYear_To  = Left(Trim(Request("hidSelKikanTo")),4)
			xMonth_To = Mid(Trim(Request("hidSelKikanTo")),6,2)
			xDay_To   = Right(Trim(Request("hidSelKikanTo")),2)
		Else
			xYear_To  = 0
			xMonth_To = 0
			xDay_To   = 0
		End If
	End If
%>	
	<!--開始年セット-->
	<select size="1" id="selYear_From1" name="selYear_From1" style="HEIGHT: 22px; WIDTH: 55px">
	<%	for xIdx = Year(Now)-1 to  Year(Now)+1
			if cint(xIdx) = cint(xYear) then %>
			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
		<%  else %>        
		        <option value="<%=xIdx%>"><%=xIdx%></option>
		<%  end if
		next %>
	</select>&nbsp;年
	<!--開始月セット-->
	<select size="1" id="selMonth_From1" name="selMonth_From1" style="HEIGHT: 22px; WIDTH: 40px">		
	<%	for xIdx = 1 to  12
			if cint(xIdx) = cint(xMonth) then %>
			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	else %>        
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  end if
		next %>
	</select>&nbsp;月		
	<!--開始日セット-->
	<select size="1" id="selDay_From1" name="selDay_From1" style="HEIGHT: 22px; WIDTH: 40px">		
	<%	for xIdx = 1 to  31
			if cint(xIdx) = cint(xDay) then %>
			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  else  %>        
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  end if
		next %>
	</select>&nbsp;日&nbsp;
	<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" width="15" height="14"
	 onclick="asSetParentFrameRow(true);
	          csSetCalender('selYear_From1','selMonth_From1','selDay_From1','入出庫日(From)',null,null,'<%= Year(Now)-1 %>','<%= Year(Now)+1 %>');
	          csSetCloseCalender(asAfterCloseCalender);">
	&nbsp;～&nbsp;

	<!--終了年セット-->
	<select size="1" id="selYear_To1" name="selYear_To1" style="HEIGHT: 22px; WIDTH: 55px">
		    <option value=""></option>
	<%	for xIdx = Year(Now)-1 to  Year(Now)+1
			if cint(xIdx) <> cint(xYear_To) then	%>
			<option value="<%=xIdx%>"><%=xIdx%></option>
		<%	else	%>
			<option selected value="<%=xIdx%>"><%=xIdx%></option>		
		<%	end if	%>
	<%	next	%>
	</select>&nbsp;年
	<!--終了月セット-->
	<select size="1" id="selMonth_To1" name="selMonth_To1" style="HEIGHT: 22px; WIDTH: 40px">	
		    <option value=""></option>
	<%	for xIdx = 1 to  12	
			if cint(xIdx) <> cint(xMonth_To) then	%>
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	else	%>
		        <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	end if	%>
	<%	next	%>
	</select>&nbsp;月		
	<!--終了日セット-->
	<select size="1" id="selDay_To1" name="selDay_To1" style="HEIGHT: 22px; WIDTH: 40px">		
		    <option value=""></option>
	<%	for xIdx = 1 to  31
			if cint(xIdx) <> cint(xDay_To) then	%>
			<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	else	%>
			<option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	end if	%>
	<%	next	%>
	</select>&nbsp;日&nbsp;
	<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" width="15" height="14"
	 onclick="asSetParentFrameRow(true);
	          csSetCalender('selYear_To1','selMonth_To1','selDay_To1','入出庫日(To)',null,null,'<%= Year(Now)-1 %>','<%= Year(Now)+1 %>');
	          csSetCloseCalender(asAfterCloseCalender);">
<%
End Sub
%>

<%
Sub asSetSyomikigenDay()
'************************************************************************
'*  関数名　　: asSetSyomikigenDay() 
'*  版数　　　: 001
'*  機能概要　: 賞味期限のｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xIdx		'ｶｳﾝﾀ
	
	if agstrSyomiFromY = "" then
		agstrSyomiFromY = 0
		agstrSyomiFromM = 0
		agstrSyomiFromD = 0
	end if
	if agstrSyomiToY = "" then
		agstrSyomiToY = 0
		agstrSyomiToM = 0
		agstrSyomiToD = 0
	end if
%>	
	<!--開始年セット-->
	<select size="1" id="selYear_From2" name="selYear_From2" style="HEIGHT: 22px; WIDTH: 55px">
		    <option selected value=""></option>
	<%	for xIdx = Year(Now)-1 to  Year(Now)+8
			if cint(xIdx) <> cint(agstrSyomiFromY) then	%>
			<option value="<%=xIdx%>"><%=xIdx%></option>
		<%	else	%>
			<option selected value="<%=xIdx%>"><%=xIdx%></option>
		<%	end if	%>
	<%	next	%>
	</select>&nbsp;年
	<!--開始月セット-->
	<select size="1" id="selMonth_From2" name="selMonth_From2" style="HEIGHT: 22px; WIDTH: 40px">		
		    <option selected value=""></option>
	<%	for xIdx = 1 to  12
			if cint(xIdx) <> cint(agstrSyomiFromM) then	%>
	        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	else	%>
	        <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	end if	%>
	<%	next	%>
	</select>&nbsp;月		
	<!--開始日セット-->
	<select size="1" id="selDay_From2" name="selDay_From2" style="HEIGHT: 22px; WIDTH: 40px">		
		    <option selected value=""></option>
	<%	for xIdx = 1 to  31
			if cint(xIdx) <> cint(agstrSyomiFromD) then	%>
			<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	else	%>
			<option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	end if	%>
	<%	next	%>
	</select>&nbsp;日&nbsp;
	<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" width="15" height="14"
	 onclick="asSetParentFrameRow(true);
	          csSetCalender('selYear_From2','selMonth_From2','selDay_From2','賞味期限(From)',null,null,'<%= Year(Now)-1 %>','<%= Year(Now)+8 %>');
	          csSetCloseCalender(asAfterCloseCalender);">
	&nbsp;～&nbsp;

	<!--終了年セット-->
	<select size="1" id="selYear_To2" name="selYear_To2" style="HEIGHT: 22px; WIDTH: 55px">
		    <option selected value=""></option>
	<%	for xIdx = Year(Now)-1 to  Year(Now)+8
			if cint(xIdx) <> cint(agstrSyomiToY) then	%>
			<option value="<%=xIdx%>"><%=xIdx%></option>
		<%	else	%>
			<option selected value="<%=xIdx%>"><%=xIdx%></option>
		<%	end if	%>
	<%	next	%>
	</select>&nbsp;年
	<!--終了月セット-->
	<select size="1" id="selMonth_To2" name="selMonth_To2" style="HEIGHT: 22px; WIDTH: 40px">	
		    <option selected value=""></option>
	<%	for xIdx = 1 to  12
			if cint(xIdx) <> cint(agstrSyomiToM) then	%>
	        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	else	%>
	        <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	end if	%>
	<%	next	%>
	</select>&nbsp;月		
	<!--終了日セット-->
	<select size="1" id="selDay_To2" name="selDay_To2" style="HEIGHT: 22px; WIDTH: 40px">		
		    <option selected value=""></option>
	<%	for xIdx = 1 to  31
			if cint(xIdx) = cint(agstrSyomiToD) then	%>
			<option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	else	%>
			<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	end if	%>
	<%	next	%>
	</select>&nbsp;日&nbsp;
	<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" width="15" height="14"
	 onclick="asSetParentFrameRow(true);
	          csSetCalender('selYear_To2','selMonth_To2','selDay_To2','賞味期限(To)',null,null,'<%= Year(Now)-1 %>','<%= Year(Now)+8 %>');
	          csSetCloseCalender(asAfterCloseCalender);">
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
'*  更新履歴　: 2010/10/05 Rev 10.10.5 新規作成  by 土井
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
%>

