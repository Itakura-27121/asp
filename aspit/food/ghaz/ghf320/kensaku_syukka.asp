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
'*  ファイル名　	: kensaku_syukka.asp
'*  版数　　　　	: 001
'*  機能概要　　	: 検索部表示（出荷確定予定明細用）
'*  備考　　　　	:
'*  更新履歴		: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴		: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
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
		
	return true;
}

//対象日チェック
function afTaishobiChk()
{
	if (document.frmKensaku.selYear_From3.value!='' || document.frmKensaku.selMonth_From3.value!='' || document.frmKensaku.selDay_From3.value!='') {
		//日付の妥当性チェック
		<% csChkDate "document.frmKensaku.selYear_From3","document.frmKensaku.selMonth_From3","document.frmKensaku.selDay_From3" %>
	}
	if (document.frmKensaku.selYear_To3.value!='' || document.frmKensaku.selMonth_To3.value!='' || document.frmKensaku.selDay_To3.value!='') {
		//日付の妥当性チェック
		<% csChkDate "document.frmKensaku.selYear_To3","document.frmKensaku.selMonth_To3","document.frmKensaku.selDay_To3" %>
	}
	if (document.frmKensaku.selYear_From3.value!='' && document.frmKensaku.selYear_To3.value!='') {
		//大小比較チェック
		<% csDatecompare "document.frmKensaku.selYear_From3","document.frmKensaku.selMonth_From3","document.frmKensaku.selDay_From3","document.frmKensaku.selYear_To3","document.frmKensaku.selMonth_To3","document.frmKensaku.selDay_To3" %>		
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

}

//ｶﾚﾝﾀﾞｰ呼出時frame高さを変更する関数
function asSetParentFrameRow(vFlg){

	if (vFlg == true){
		//高さを変更
		parent.document.getElementById("fraSyukkaParent").rows = "190px,*";
	}else{
		//高さを戻す
		parent.document.getElementById("fraSyukkaParent").rows = "130px,*";
	}
}

//ｶﾚﾝﾀﾞｰ閉じた後処理
function asAfterCloseCalender(){

	asSetParentFrameRow(false);
}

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
		
	'HTML作成
	Call asMakeHTML
	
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

%>
	
<!--HTML本文開始-->
<body onload="<%=xCommand%>;" style="margin:0px; padding:0px;">
<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>

<div id="divMain" style="margin:5px;">
<form action="meisai_syukka.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<br>
	<!--検索条件ヘッダ-->
	<table VALIGN="buttom" ALIGN="center" WIDTH="500px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ZAIKO_TABLE_BORDERCOLOR %>" bordercolordark="<% = ZAIKO_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ZAIKO_TABLE_BORDERCOLORLIGHT %>">
		<!--出荷期間-->
		<tr>
			<td width="100px" bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap>
				<font color="white">出荷期間</font>
			</td>
			<td width="300px" bgcolor="<% = ZAIKO_TABLE_FIELD %>">
			<%	Call asSetSyukkakikanDay	%>
			</td>
			<td width="100px" bgcolor="<% = ZAIKO_TABLE_FIELD %>">
				<input type="button" style="WIDTH: 100px" name="btnReset" value="入力リセット" onclick="reset();">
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
		<input type="hidden" name="hidRironZaikoSu" value="<%=Request("hidRironZaikoSu")%>">
		<input type="hidden" name="hidLotNo" value="<%=Request("hidLotNo")%>">
		<input type="hidden" name="hidNyusyukkobi" value="<%=Request("hidNyusyukkobi")%>">
		<input type="hidden" name="hidSyomikigen" value="<%=Request("hidSyomikigen")%>">
		<input type="hidden" name="hidNyukoSu" value="<%=Request("hidNyukoSu")%>">
		<input type="hidden" name="hidNyukoYoteiSu" value="<%=Request("hidNyukoYoteiSu")%>">
		<input type="hidden" name="hidSyukkoSu" value="<%=Request("hidSyukkoSu")%>">
		<input type="hidden" name="hidSyukkoYoteiSu" value="<%=Request("hidSyukkoYoteiSu")%>">
		<input type="hidden" name="hidMikakuteiSu" value="<%=Request("hidMikakuteiSu")%>">
		<input type="hidden" name="hidNSKubun" value="<%=Request("hidNSKubun")%>">
		<input type="hidden" name="hidKeiFlg" value="<%=Request("hidKeiFlg")%>">
		<input type="hidden" name="rdoHyojiZaiko" value="<%=Request("rdoHyojiZaiko")%>">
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
	<input type="hidden" name="hidRironZaikoSu" value="<%=Request("hidRironZaikoSu")%>">
	<input type="hidden" name="hidLotNo" value="<%=Request("hidLotNo")%>">
	<input type="hidden" name="hidNyusyukkobi" value="<%=Request("hidNyusyukkobi")%>">
	<input type="hidden" name="hidSyomikigen" value="<%=Request("hidSyomikigen")%>">
	<input type="hidden" name="hidNyukoSu" value="<%=Request("hidNyukoSu")%>">
	<input type="hidden" name="hidNyukoYoteiSu" value="<%=Request("hidNyukoYoteiSu")%>">
	<input type="hidden" name="hidSyukkoSu" value="<%=Request("hidSyukkoSu")%>">
	<input type="hidden" name="hidSyukkoYoteiSu" value="<%=Request("hidSyukkoYoteiSu")%>">
	<input type="hidden" name="hidMikakuteiSu" value="<%=Request("hidMikakuteiSu")%>">
	<input type="hidden" name="hidNSKubun" value="<%=Request("hidNSKubun")%>">
	<input type="hidden" name="hidKeiFlg" value="<%=Request("hidKeiFlg")%>">
	<input type="hidden" name="rdoHyojiZaiko" value="<%=Request("rdoHyojiZaiko")%>">
	<input type="hidden" name="hidKigyoSyokuzaiCd" value="<%=Request("hidKigyoSyokuzaiCd")%>">
	<input type="hidden" name="hidKigyoSyokuzaiNm" value="<%=Request("hidKigyoSyokuzaiNm")%>">
	<input type="hidden" name="hidCommandHyojiFlg" value="<%=Request("hidCommandHyojiFlg")%>">
	<input type="hidden" name="hidKensakuFlg" value="<%=Request("hidKensakuFlg")%>">
	<input type="hidden" name="hidAlertKubun" value="<%=Request("hidAlertKubun")%>">
</form>
</div>

</body>
</html>
<%

End Sub
%>

<%
Sub asSetSyukkakikanDay()
'************************************************************************
'*  関数名　　: asSetSyukkakikanDay() 
'*  版数　　　: 001
'*  機能概要　: 出荷期間のｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xIdx		'ｶｳﾝﾀ
Dim xYearFrom
Dim xMonthFrom
Dim xDayFrom
Dim xYearTo
Dim xMonthTo
Dim xDayTo

	'開始年月日
	If Trim(Request("hidSelNyushukkoFrom")) <> "" Then
		xYearFrom  = Left(Trim(Request("hidSelNyushukkoFrom")),4)
		xMonthFrom = Mid(Trim(Request("hidSelNyushukkoFrom")),6,2)
		xDayFrom   = Right(Trim(Request("hidSelNyushukkoFrom")),2)
	Else
		xYearFrom  = ""
		xMonthFrom = ""
		xDayFrom   = ""
	End If
	'終了年月日
	If Trim(Request("hidSelNyushukkoTo")) <> "" And Trim(Request("hidSelNyushukkoTo")) <> "9999/99/99" Then
		xYearTo  = Left(Trim(Request("hidSelNyushukkoTo")),4)
		xMonthTo = Mid(Trim(Request("hidSelNyushukkoTo")),6,2)
		xDayTo   = Right(Trim(Request("hidSelNyushukkoTo")),2)
	Else
		xYearTo  = ""
		xMonthTo = ""
		xDayTo   = ""
	End If	
%>	
	<!--開始年セット-->
	<select size="1" id="selYear_From3" name="selYear_From3" style="HEIGHT: 22px; WIDTH: 55px">
		    <option value=""></option>
	<%	for xIdx = Year(Now)-1 to  Year(Now)+1	
			If Cstr(xIdx) = Cstr(xYearFrom) Then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
	<%		Else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
	<%		End If
		next	%>
	</select>&nbsp;年
	<!--開始月セット-->
	<select size="1" id="selMonth_From3" name="selMonth_From3" style="HEIGHT: 22px; WIDTH: 40px">		
		    <option value=""></option>
	<%	for xIdx = 1 to  12	
			If Cstr(cfZeroFmt(xIdx,2)) = Cstr(xMonthFrom) Then%>
				<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
	<%		Else%>
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
	<%		End If
		next	%>
	</select>&nbsp;月		
	<!--開始日セット-->
	<select size="1" id="selDay_From3" name="selDay_From3" style="HEIGHT: 22px; WIDTH: 40px">		
		    <option value=""></option>
	<%	for xIdx = 1 to  31
			If Cstr(cfZeroFmt(xIdx,2)) = Cstr(xDayFrom) Then%>
				<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
	<%		Else%>
				<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
	<%		End If
		next	%>
	</select>&nbsp;日&nbsp;
	<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" width="15" height="14"
	 onclick="asSetParentFrameRow(true);
	          csSetCalender('selYear_From3','selMonth_From3','selDay_From3','出荷期間(From)',null,null,'<%= Year(Now)-1 %>','<%= Year(Now)+1 %>');
	          csSetCloseCalender(asAfterCloseCalender);">
	&nbsp;～<br>

	<!--終了年セット-->
	<select size="1" id="selYear_To3" name="selYear_To3" style="HEIGHT: 22px; WIDTH: 55px">
		    <option value=""></option>
	<%	for xIdx = Year(Now)-1 to  Year(Now)+1	
			If Cstr(xIdx) = Cstr(xYearTo) Then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
	<%		Else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
	<%		End If
		next	%>
	</select>&nbsp;年
	<!--終了月セット-->
	<select size="1" id="selMonth_To3" name="selMonth_To3" style="HEIGHT: 22px; WIDTH: 40px">	
		    <option value=""></option>
	<%	for xIdx = 1 to  12	
			If Cstr(cfZeroFmt(xIdx,2)) = Cstr(xMonthTo) Then%>
				<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
	<%		Else%>
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
	<%		End If
		next	%>
	</select>&nbsp;月		
	<!--終了日セット-->
	<select size="1" id="selDay_To3" name="selDay_To3" style="HEIGHT: 22px; WIDTH: 40px">		
		    <option value=""></option>
	<%	for xIdx = 1 to  31	
			If Cstr(cfZeroFmt(xIdx,2)) = Cstr(xDayTo) Then%>
				<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
	<%		Else%>
				<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
	<%		End If
		next	%>
	</select>&nbsp;日&nbsp;
	<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" width="15" height="14"
	 onclick="asSetParentFrameRow(true);
	          csSetCalender('selYear_To3','selMonth_To3','selDay_To3','出荷期間(To)',null,null,'<%= Year(Now)-1 %>','<%= Year(Now)+1 %>');
	          csSetCloseCalender(asAfterCloseCalender);">
<%
End Sub
%>
