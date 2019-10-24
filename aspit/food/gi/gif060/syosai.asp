<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : syosai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 詳細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************	
		 
	Dim agintPhase				'フェイズ
	Dim agstrKigyoCd			'企業コード
	Dim agstrTenpoCd			'店舗CD
	Dim agstrYoyakuDate			'予約日付
	Dim agstrYoyakuNum			'予約番号
	Dim agstrMenuFlg			'料理登録済フラグ
	Dim agstrHyojiTbl()
	Dim agstrTantosyaTbl()
	Dim agstrKokyakuNm
	Dim agstrKaisyaNm			'会社名
	
	Dim xTemp
	
	'メイン
	call asMain
	
sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub

	agintPhase = Request("hidPhase")				'フェイズ
	agstrKigyoCd = Session("wk_ComCD")				'企業コード
	agstrTenpoCd = Request("selTenpoList")			'店舗CD
	agstrYoyakuDate = Request("hidYoyakuDate")		'予約日付
	agstrYoyakuNum = Request("txtYoyakuNum")		'予約番号
	if cstr(agstrYoyakuNum) = "" then
		agstrYoyakuNum = "NONE"
	end if
	
	if afGetData()=false then exit sub
	
	if cstr(agstrYoyakuNum) = "NONE" then
	'新規登録
		redim agstrHyojiTbl(9,0)
		agstrHyojiTbl(0,0) = "NONE"
		agstrHyojiTbl(1,0) = ""
		agstrHyojiTbl(2,0) = "NONE"
		agstrHyojiTbl(3,0) = "NONE"
		agstrHyojiTbl(4,0) = ""
		agstrHyojiTbl(5,0) = "NONE"
		agstrHyojiTbl(6,0) = ""
		agstrHyojiTbl(7,0) = ""
		agstrHyojiTbl(8,0) = ""
		agstrHyojiTbl(9,0) = "0"
	else
	'更新
		if afGetData_Koushin()=false then exit sub
	end if
	
	call MakeHTML
	
End sub
%>

<%
Function afGetData
'************************************************************************
'*  関数名　　: afGetData
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************

	afGetData = false
	
	'受付担当者取得
	xStr = "SELECT 担当者CD,氏名 FROM M_受付担当者 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "ORDER BY 担当者CD"
	select case cfMkArraySearchData(xStr,xTemp,agstrTantosyaTbl,true)
	case SQL_SUCCESS

	case SQL_DATA_NONE
		call asGoToErrorHTML(2)
		exit function
	case SQL_NG
	'エラー
		call asGoToErrorHTML(99)
		exit function
	end select

	agstrMenuFlg = 0	'料理予約フラグ
	
	afGetData = true
End Function
%>

<%
Function afGetData_Koushin
'************************************************************************
'*  関数名　　: afGetData_Koushin
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
	Dim apKokyakuM()	

	afGetData_Koushin = false
	
	'予約データ取得
	xStr = "SELECT 担当者CD,人数,来店時間,利用時間,予算,予算確定,ｺﾒﾝﾄ,氏名,電話番号,顧客CD "
	xStr = xStr & "FROM I_予約 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND 予約番号 = " & agstrYoyakuNum & " "
	xStr = xStr & "AND 予約実績区分 = 0 "
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,true)
	case SQL_SUCCESS
		'顧客登録されている場合は顧客マスタの氏名を使用する
		agstrKokyakuNm = "　"
		agstrKaisyaNm = "　"
		if cstr(agstrHyojiTbl(9,0)) <> "0" then
			xStr = "SELECT 氏名,会社名 FROM I_顧客 "
			xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
			xStr = xStr & "AND 顧客CD = " & agstrHyojiTbl(9,0) & " "
			select case cfMkArraySearchData(xStr,xTemp,apKokyakuM,true)
			case SQL_SUCCESS
				agstrKokyakuNm = apKokyakuM(0,0)
				agstrKaisyaNm = apKokyakuM(1,0)
			case SQL_DATA_NONE
				agstrKokyakuNm = "　"
				agstrKaisyaNm = "　"
			case SQL_NG
			'エラー
				call asGoToErrorHTML(99)
				exit function
			end select
		end if
	case SQL_DATA_NONE
		redim agstrHyojiTbl(8,0)
		agstrHyojiTbl(0,0) = "NONE"
		agstrHyojiTbl(1,0) = ""
		agstrHyojiTbl(2,0) = "NONE"
		agstrHyojiTbl(3,0) = "NONE"
		agstrHyojiTbl(4,0) = ""
		agstrHyojiTbl(5,0) = "NONE"
		agstrHyojiTbl(6,0) = ""
		agstrHyojiTbl(7,0) = ""
		agstrHyojiTbl(8,0) = ""
	case SQL_NG
	'エラー
		call asGoToErrorHTML(99)
		exit function
	end select

	'料理予約済みかチェック
	xStr = "SELECT 企業CD FROM I_料理予約 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND 予約番号 = " & agstrYoyakuNum 
	select case cfGetSearchData(xStr,xTemp,true)
	case SQL_SUCCESS
		agstrMenuFlg = 1
	case SQL_DATA_NONE
		agstrMenuFlg = 0
	case SQL_NG
	'エラー
		call asGoToErrorHTML(99)
		exit function
	end select
	
	afGetData_Koushin = true
End Function
%>

<%
Sub MakeHTML()
'************************************************************************
'*  関数名　　: MakeHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//GIF080を開く
function OpenGIF080(){
	if(parent.fraCommand.AskNoKoushin()==false){return false;}
	top.location.href = "../gif080/default.asp?selTenpoList=<%=agstrTenpoCd%>&hidYoyakuDate=<%=agstrYoyakuDate%>&txtYoyakuNum=<%=agstrYoyakuNum%>&KetteiKokyakuCd=<%=agstrHyojiTbl(9,0)%>&gif090=<%=Request("gif090")%>"
}
//GIF070を開く
function OpenGIF070(){
	if(parent.fraCommand.AskNoKoushin()==false){return false;}
	top.location.href = "../gif070/default.asp?selTenpoList=<%=agstrTenpoCd%>&hidYoyakuDate=<%=agstrYoyakuDate%>&txtYoyakuNum=<%=agstrYoyakuNum%>&gif090=<%=Request("gif090")%>"
}
//選択時間列の色を変える
function DrawLine(){
	var xStart;
	var xTime;
	
	ChgKingaku(frmKoushin.txtKingaku,frmKoushin.hidKingaku);	//金額カンマ表示
	xStart = (eval(frmKoushin.selHour.value) - 9) * 2;
	if (frmKoushin.selMin.value == '30'){
		xStart = eval(xStart) + 1;}
	xTime =	eval(frmKoushin.selTime.value) * 2;
	parent.fraMeisai.ChgColColor_pre(xStart,xTime);
	
	parent.fraMeisai.location.href="meisai.asp#<%=left(agstrHyojiTbl(2,0),2)%>";
}
//金額変更
function ChgKingaku(xTxt,xHid){
	xHid.value = "";
	if (csFuncIsBlank_Blur(xTxt,'')==false){return false;}
	if (csFuncToHankaku(xTxt)==false){return false;}
	while(xTxt.value.search("[,]")!=-1){
		xTxt.value=xTxt.value.replace(",", "");
	}
	xHid.value = xTxt.value;
	if (csFuncIsNumeric2_Blur(xTxt,8,0)==false){return false;}
	if (eval(xTxt.value) < 0){return false;}
	cfFormatNumber(xTxt,9,0,1,true)	
}
//新規登録
function Touroku(){
	if (csFuncIsBlank(frmKoushin.txtNinzu,'人数')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtNinzu)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtNinzu,4,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtNinzu)==false){return false;}
	if (ChkTime()==false){return false;}
	if (frmKoushin.txtKingaku.value==''){frmKoushin.txtKingaku.value=0;}
	if (csFuncToHankaku(frmKoushin.txtKingaku)==false){return false;}
	if (csFuncIsNumeric2_kingaku(frmKoushin.txtKingaku,8,0,frmKoushin.hidKingaku)==false){return false;}
	if (ChkMinus_kingaku(frmKoushin.txtKingaku,frmKoushin.hidKingaku)==false){return false;}
	if (csFuncChkSQL(frmKoushin.txtComment)==false){return false;}
	if (csFuncChkLength(frmKoushin.txtComment,40)==false){return false;}
	if (csFuncChkSQL(frmKoushin.txtYoyakumei)==false){return false;}
	if (csFuncChkLength(frmKoushin.txtYoyakumei,20)==false){return false;}
	if (csFuncChkSQL(frmKoushin.txtTel)==false){return false;}
	if (csFuncChkLength(frmKoushin.txtTel,13)==false){return false;}
	if (parent.fraMeisai.ChkYoyakuBox()==false){return false;}
	if (parent.fraMeisai.ChkJyufukuTime()==false){return false;}
	if (confirm("登録しますか？")==false){return true;}
	SendData();
	parent.fraMeisai.frmChgPage.hidPhase.value = 1;
	parent.fraTitle.KakuninFlg=false;
	parent.fraMeisai.frmChgPage.submit();
}
//更新
function Koushin(){
	if (csFuncIsBlank(frmKoushin.txtNinzu,'人数')==false){return false;}
	if (csFuncToHankaku(frmKoushin.txtNinzu)==false){return false;}
	if (csFuncIsNumeric2(frmKoushin.txtNinzu,4,0)==false){return false;}
	if (ChkMinus(frmKoushin.txtNinzu)==false){return false;}
	if (ChkTime()==false){return false;}
	if (frmKoushin.txtKingaku.value==''){frmKoushin.txtKingaku.value=0;}
	if (csFuncToHankaku(frmKoushin.txtKingaku)==false){return false;}
	if (csFuncIsNumeric2_kingaku(frmKoushin.txtKingaku,8,0,frmKoushin.hidKingaku)==false){return false;}
	if (ChkMinus_kingaku(frmKoushin.txtKingaku,frmKoushin.hidKingaku)==false){return false;}
	if (csFuncChkSQL(frmKoushin.txtComment)==false){return false;}
	if (csFuncChkLength(frmKoushin.txtComment,40)==false){return false;}
	if (csFuncChkSQL(frmKoushin.txtYoyakumei)==false){return false;}
	if (csFuncChkLength(frmKoushin.txtYoyakumei,20)==false){return false;}
	if (csFuncChkSQL(frmKoushin.txtTel)==false){return false;}
	if (csFuncChkLength(frmKoushin.txtTel,13)==false){return false;}
	if (parent.fraMeisai.ChkYoyakuBox()==false){return false;}
	if (parent.fraMeisai.ChkJyufukuTime()==false){return false;}
	if (confirm("更新しますか？")==false){return true;}
	SendData();
	parent.fraMeisai.frmChgPage.hidPhase.value = 2;
	parent.fraTitle.KakuninFlg=false;
	parent.fraMeisai.frmChgPage.submit();
}
//削除
function Sakujo(){
	if (confirm("削除しますか？")==false){return true;}
	parent.fraMeisai.frmChgPage.hidPhase.value = 3;
	parent.fraTitle.KakuninFlg=false;
	parent.fraMeisai.frmChgPage.submit();
}
//時間チェック
function ChkTime(){
var xTime;
	if (frmKoushin.selTime.value == "0.0"){
		alert("予約時間範囲を指定してください");frmKoushin.selTime.focus();return false;}
	if (frmKoushin.selMin.value == "30"){
		xTime = eval(frmKoushin.selHour.value) + 0.5
	}else{
		xTime = eval(frmKoushin.selHour.value)}
	xTime = eval(xTime) + eval(frmKoushin.selTime.value) - 24;
	if (xTime <= 0){return true;}
	xTime = eval(frmKoushin.selTime.value) - eval(xTime);
	xTime = xTime + '';
	if (xTime.indexOf(".",0) == -1){xTime = xTime + '.0'}
	frmKoushin.selTime.value = xTime;
	return true;
}

//入力データを隣ウインドウに渡す
function SendData(){
	parent.fraMeisai.frmChgPage.hidTantou.value = frmKoushin.selTantosya.value;
	parent.fraMeisai.frmChgPage.hidNinzu.value = frmKoushin.txtNinzu.value;
	parent.fraMeisai.frmChgPage.hidStart.value = frmKoushin.selHour.value + ":" + frmKoushin.selMin.value;
	parent.fraMeisai.frmChgPage.hidTime.value = frmKoushin.selTime.value;
	parent.fraMeisai.frmChgPage.hidYosanKubun.value = frmKoushin.selYoyakuKubun.value;
	parent.fraMeisai.frmChgPage.hidKingaku.value = frmKoushin.hidKingaku.value;
	parent.fraMeisai.frmChgPage.hidKingakuKubun.value = frmKoushin.selKakutei.value;
	parent.fraMeisai.frmChgPage.hidComment.value = frmKoushin.txtComment.value;
	parent.fraMeisai.frmChgPage.hidName.value = frmKoushin.txtYoyakumei.value;
	parent.fraMeisai.frmChgPage.hidTel.value = frmKoushin.txtTel.value;
	parent.fraMeisai.frmChgPage.hidKensakuHoukou.value = 3;
}

function ChkMinus(xTxt){
	if (eval(xTxt.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}
function ChkMinus_kingaku(xTxt,xHid){
	if (eval(xHid.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}
function csFuncIsBlank_Blur(txtBox,xName)
{
	var xValue=txtBox.value;
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}
	while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}
	
	txtBox.value = xValue;
	if (xValue == "") {	
		return false;
	}
	return true;
}
function csFuncIsNumeric2_Blur(txtBox,xNumSeisu,xNumSyosu)
{
	var xValue=txtBox.value;
	var xFugou="";
	var xDotChk=0;
	var xSeisu=0;
	var xSyosu=0;
	
	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	<%'先頭に符号があるなら一時退避させる%>
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	<%'先頭が"0"なら取り除く%>
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && txtBox.value!=""){
		xValue = "0";
	}
	<%'先頭が"."なら0を先頭に加える%>
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	<%'最後が"."なら"."を取り除く%>
	if (xValue.charAt(xValue.length)=="."){
		xValue = xValue.slice(1,eval(xValue.length) - 1);
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			return false;
		}
	}
	if (xFugou=="-"){
		txtBox.value = xFugou + xValue;
	}else{
		txtBox.value = xValue;
	}
	
	xSeisu = Math.floor(xValue)
	if (("" + xSeisu).length>xNumSeisu){
		return false;
	}
	xSyosu = eval(xValue.length) - eval(("" + xSeisu).length) - 1
	if (xSyosu>xNumSyosu){
		return false;
	}
	return true;
}
function csFuncIsNumeric2_kingaku(txtBox,xNumSeisu,xNumSyosu,hidBox)
{
	var xValue=hidBox.value;
	var xFugou="";
	var xDotChk=0;
	var xSeisu=0;
	var xSyosu=0;
	
	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	<%'先頭に符号があるなら一時退避させる%>
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	<%'先頭が"0"なら取り除く%>
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && txtBox.value!=""){
		xValue = "0";
	}
	<%'先頭が"."なら0を先頭に加える%>
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	<%'最後が"."なら"."を取り除く%>
	if (xValue.charAt(xValue.length)=="."){
		xValue = xValue.slice(1,eval(xValue.length) - 1);
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			alert("正しい数値を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			alert("正しい数値を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
		}
	}
	if (xFugou=="-"){
		txtBox.value = xFugou + xValue;
	}else{
		txtBox.value = xValue;
	}
	
	xSeisu = Math.floor(xValue)
	if (("" + xSeisu).length>xNumSeisu){
		alert("規定以上の数値を入力しています");
		<%'ロックされていない場合のみセットフォーカス%>
		if(txtBox.disabled == false){
			txtBox.focus();
		}
		return false;
	}
	xSyosu = eval(xValue.length) - eval(("" + xSeisu).length) - 1
	if (xSyosu>xNumSyosu){
		if (xNumSyosu==0){
			alert("小数は入力できません");
		}else{
			alert("小数部分は" + xNumSyosu + "桁以内です");}
		<%'ロックされていない場合のみセットフォーカス%>
		if(txtBox.disabled == false){
			txtBox.focus();
		}
		return false;
	}
	hidBox.value = txtBox.value;
	cfFormatNumber(txtBox,9,0,1,true)
	return true;
}
<% call csFuncChkSQL%>
<% call csFuncChkLength%>
<% call csFuncIsBlank%>
<% call csFuncIsNumeric2%>
<% call csFuncToHankaku%>	
<% call csFuncGetDayname%>
<% call csFuncChkDate%>
//-->
</script>
<%cfFormatNumber()%>
<body Onload="DrawLine();">
<table WIDTH="230px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai" onsubmit="return false">
<input type="hidden" name="hidYoyakuDate">
<tr HEIGHT="24px">
	<td noWrap width="65px" bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">受付担当</font></td>
	<td noWrap width="165px" bgcolor="<% = GI_TABLE_FIELD %>" colspan=2>
	<select name="selTantosya" style="WIDTH:165px" onChange="parent.fraTitle.KakuninFlg=true;">
	<%for i=0 to ubound(agstrTantosyaTbl,2)
		if cstr(agstrTantosyaTbl(0,i)) = cstr(agstrHyojiTbl(0,0)) then%>
			<option value="<% = agstrTantosyaTbl(0,i) %>" selected><% = agstrTantosyaTbl(1,i) %></option>
		<%else%>
			<option value="<% = agstrTantosyaTbl(0,i) %>"><% = agstrTantosyaTbl(1,i) %></option>
		<%end if
	next%>
	</select></td></tr>
<tr HEIGHT="24px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">人数</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" colspan=2>
	<input name="txtNinzu" style="HEIGHT: 22px; WIDTH:45px; text-align:right" maxlength="4" onChange="parent.fraTitle.KakuninFlg=true;"
	value="<%= agstrHyojiTbl(1,0) %>">人</td></tr>
<tr HEIGHT="46px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">時間</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" colspan=2>
	<select name="selHour" style="WIDTH:40px" onchange="DrawLine();parent.fraTitle.KakuninFlg=true;">
	<%for i=9 to 23
		if left(agstrHyojiTbl(2,0),2) = right("0" & i,2) then%>
			<option value="<%= right("0" & i,2)%>" selected><% = i %></option>
		<%else%>
			<option value="<%= right("0" & i,2)%>"><% = i %></option>
		<%end if
	next%></select>時
	<select name="selMin" style="WIDTH:40px" onchange="DrawLine();parent.fraTitle.KakuninFlg=true;">
		<%if right(agstrHyojiTbl(2,0),2) = "30" then%>
			<option value="00">00</option><option value="30" selected>30</option>
		<%else%>
			<option value="00" selected>00</option><option value="30">30</option>
		<%end if%>
	</select>分～<br>
	<select name="selTime" style="WIDTH:50px" onchange="DrawLine();parent.fraTitle.KakuninFlg=true;">
	<%for i=0 to 15 step 0.5
		if cstr(agstrHyojiTbl(3,0)) = cstr(formatnumber(i,1,-1,0,0)) then%>
			<option value="<%= formatnumber(i,1,-1,0,0)%>" selected><% = formatnumber(i,1,-1,0,0) %></option>
		<%else%>
			<option value="<%= formatnumber(i,1,-1,0,0)%>"><% = formatnumber(i,1,-1,0,0) %></option>
		<%end if
	next%></select>時間</td></tr>
<tr HEIGHT="24px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">予約区分</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" colspan=2>	
	<select name="selYoyakuKubun" style="WIDTH:65px" onChange="parent.fraTitle.KakuninFlg=true;">
	<option value="0">個人</option>
	<option value="1">団体</option>
	</select></td></tr>
<tr HEIGHT="24px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">予算金額</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" colspan=2>		
	<input name="txtKingaku" style="HEIGHT: 22px; WIDTH:70px; text-align:right" maxlength="10"
	value="<%= agstrHyojiTbl(4,0) %>" 
	onchange="ChgKingaku(frmKoushin.txtKingaku,frmKoushin.hidKingaku);parent.fraTitle.KakuninFlg=true;">円
	<select name="selKakutei" style="WIDTH:55px" onChange="parent.fraTitle.KakuninFlg=true;">
		<%if cstr(agstrHyojiTbl(5,0)) = "1" then%>
			<option value="0">前後</option><option value="1" selected>確定</option>
		<%else%>	
			<option value="0" selected>前後</option><option value="1">確定</option>
		<%end if%>
	</select>/人
	<input type="hidden" name="hidKingaku"></td></tr>
<tr HEIGHT="40px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">コメント</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" colspan=2>		
	<TEXTAREA rows=2 cols=20 name=txtComment onChange="parent.fraTitle.KakuninFlg=true"><%= agstrHyojiTbl(6,0) %></TEXTAREA>
	</td></tr>
<tr HEIGHT="24px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">ご予約名</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" colspan=2>		
	<input name="txtYoyakumei" style="HEIGHT: 22px; WIDTH:165px; text-align:left" maxlength="20"
	value="<%= agstrHyojiTbl(7,0) %>" onChange="parent.fraTitle.KakuninFlg=true">
	</td></tr>
<tr HEIGHT="24px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">電話番号</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" colspan=2>			
	<input name="txtTel" style="HEIGHT: 22px; WIDTH:100px; text-align:left" maxlength="13"
	value="<%= agstrHyojiTbl(8,0) %>" onChange="parent.fraTitle.KakuninFlg=true">
	</td></tr>
<tr HEIGHT="24px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center" rowspan=2>
	<font color="white">顧客情報</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" WIDTH="105px">
	<%if agstrHyojiTbl(9,0) <> "0" then%>
		<%=agstrKokyakuNm%>
	<%else%>
		<font color="red">登録なし</font>
	<%end if%></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" WIDTH="60px">
	<%if cstr(agstrYoyakuNum) = "NONE" then%>
		<input type="button" value="顧客登録" style="HEIGHT: 23px; WIDTH: 60px" disabled>
	<%else%>
		<input type="button" value="顧客登録" style="HEIGHT: 23px; WIDTH: 60px"
		onClick="OpenGIF080();">
	<%end if%>
	</td></tr>
<tr HEIGHT="24px">
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" WIDTH="165px" colspan=2>
	<%if agstrHyojiTbl(9,0) <> "0" then%>
		<%=agstrKaisyaNm%>
	<%else%>
		&nbsp;
	<%end if%></td>
	</td></tr>

<tr HEIGHT="24px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">料理情報</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" WIDTH="105px">
	<%if agstrMenuFlg = 1 then%>
		登録あり
	<%else%>
		<font color="red">登録なし</font>
	<%end if%></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" WIDTH="60px">
	<%if cstr(agstrYoyakuNum) = "NONE" then%>
		<input type="button" value="料理登録" style="HEIGHT: 23px; WIDTH: 60px" disabled>
	<%else%>
		<input type="button" value="料理登録" style="HEIGHT: 23px; WIDTH: 60px"
		onClick="OpenGIF070();">
	<%end if%>
	</td></tr>	
</table><br>
<table WIDTH="237px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr><td ALIGN="center">
<%if agstrHyojiTbl(0,0) = "NONE" then%>
	<input type="button" value="日時・ﾃｰﾌﾞﾙ登録" style="HEIGHT: 25px; WIDTH: 110px" 
		onclick="Touroku();">
<%else%>
	<input type="button" value="日時・ﾃｰﾌﾞﾙ更新" style="HEIGHT: 25px; WIDTH: 110px" 
		onclick="Koushin();">
	<input type="button" value="日時・ﾃｰﾌﾞﾙ削除" style="HEIGHT: 25px; WIDTH: 110px" 
		onclick="Sakujo();">
	<%end if%>
</td></tr></table>
</form>
</body></html>
<%
End Sub
%>

<%
Sub asGoToErrorHTML(apErrorNum)
'************************************************************************
'*  関数名　　: Sub asGoToErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<%=apErrorNum%>"
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

