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
'*  ﾌｧｲﾙ名		    : nyuryoku_shime.asp
'*  版数			: 002
'*  機能概要		: 検索結果画面表示・更新処理
'*  備考			:
'*  更新履歴　　	: 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//明細更新(画面)
function afUpdMeisai()
{
	if (frmNyuryoku.hidUpdPhase.value!='3'){
		if (asChkNormalTime()==false){alert("締時間を入力してください");return false;}

		if (frmNyuryoku.hidUpdPhase.value=='2'){
			//締時間チェック
			if (document.frmNyuryoku.hidTodayUpdFlg.value=="1"){
				if (asChkNohinTime()==false){return false;}
			}
		}
	
		if (confirm("更新しますか？")==false){return false;}
		}else{
		if (confirm("削除しますか？")==false){return false;}
	}		
	frmNyuryoku.hidKensakuHoukou.value = 1; 
	frmNyuryoku.hidRcdNumber.value = parent.fraMeisai.frmMeisai.hidRcdNumber.value-parent.fraMeisai.frmMeisai.selKensu.value; 
	frmNyuryoku.txtFromCd.value = parent.fraMeisai.frmMeisai.txtFromCd.value; 
	frmNyuryoku.txtToCd.value = parent.fraMeisai.frmMeisai.txtToCd.value; 
	frmNyuryoku.txtName.value = parent.fraMeisai.frmMeisai.txtName.value; 
	frmNyuryoku.action = "meisai_shime.asp";
	frmNyuryoku.target = "fraMeisai";
	frmNyuryoku.submit();

}

//締時間チェック
function asChkNormalTime()
{
	var xIdx;
	
	for(xIdx=1;xIdx<8;xIdx++){
		if (document.frmNyuryoku.elements["selNohinbi_HH"+xIdx].value=="NN"){
			document.frmNyuryoku.elements["selNohinbi_HH"+xIdx].focus();
			return false;}
		if (document.frmNyuryoku.elements["selNohinbi_NN"+xIdx].value=="NN"){
			document.frmNyuryoku.elements["selNohinbi_NN"+xIdx].focus();
			return false;}
	}

	return true;

}

function asChkNohinTime()
{
	var xIdx;

	for(xIdx=1;xIdx<8;xIdx++){
		if (document.frmNyuryoku.elements["selTodayNohinbi_HH"+xIdx].disabled==false){
			var apvcrNohinTime =document.frmNyuryoku.elements["selNohinbi_HH"+xIdx].value + ":" + document.frmNyuryoku.elements["selNohinbi_NN"+xIdx].value;
			var apvcrTodayNohinTime =document.frmNyuryoku.elements["selTodayNohinbi_HH"+xIdx].value + ":" + document.frmNyuryoku.elements["selTodayNohinbi_NN"+xIdx].value;
			if (asChkTime(apvcrNohinTime,apvcrTodayNohinTime)==false){return false;}
		}
	}

	return true;

}

function asChkTime(apvcrNohinTime,apvcrTodayNohinTime)
{
	var apvcrKirikaeTime =document.frmNyuryoku.hidKirikaeTime.value;

	if (apvcrKirikaeTime >= apvcrNohinTime){	//日をまたぐとき
		if ((apvcrKirikaeTime < apvcrTodayNohinTime && apvcrTodayNohinTime < "24:00")||
			("00:00" <= apvcrTodayNohinTime && apvcrTodayNohinTime < apvcrNohinTime)){
			return true;
		}else{
			alert("当日締時間は、通常締時間より早い時間を設定してください");
			return false;
		}
	}else{ 
		if (apvcrKirikaeTime < apvcrTodayNohinTime && apvcrTodayNohinTime < apvcrNohinTime){
			return true;
		}else{
			alert("当日締時間は、通常締時間より早い時間を設定してください");
			return false;
		}
	}	
}

function afDefaultSet(){
	
	var xIdx;
	var apstrShimeTime = document.frmNyuryoku.hidShimeHH.value + ':' + document.frmNyuryoku.hidShimeNN.value;
	
	for(xIdx=1;xIdx<8;xIdx++){
		if (apstrShimeTime==document.frmNyuryoku.elements["selNohinbi_HH"+xIdx].value + ':' + document.frmNyuryoku.elements["selNohinbi_NN"+xIdx].value){
			document.frmNyuryoku.elements["selNohinbi_HH"+xIdx].selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
			document.frmNyuryoku.elements["selNohinbi_NN"+xIdx].selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
		}
	}

	if (document.frmNyuryoku.hidTodayUpdFlg.value=="1"){
	
		for(xIdx=1;xIdx<8;xIdx++){
			if ((document.frmNyuryoku.elements["selTodayNohinbi_HH"+xIdx].disabled==false) && apstrShimeTime==document.frmNyuryoku.elements["selTodayNohinbi_HH"+xIdx].value + ':' + document.frmNyuryoku.elements["selTodayNohinbi_NN"+xIdx].value){
				document.frmNyuryoku.elements["selTodayNohinbi_HH"+xIdx].selectedIndex=document.frmNyuryoku.selShime_HH.selectedIndex;
				document.frmNyuryoku.elements["selTodayNohinbi_NN"+xIdx].selectedIndex=document.frmNyuryoku.selShime_NN.selectedIndex;
			}
		}
	}
	
	document.frmNyuryoku.hidShimeHH.value = document.frmNyuryoku.selShime_HH.value;
	document.frmNyuryoku.hidShimeNN.value = document.frmNyuryoku.selShime_NN.value;
}

-->
</script>
</head>

<%

dim agintChangeMeisai		'更新明細行
	
Dim aglngKigyoCd			'企業コード
Dim aglngKigyoNm			'企業名
Dim agintNohinbi(7)			'納品日1～7
Dim agintTodayNohinbi(7)	'当日納品日1～7
Dim agstrSentaku			'営業所・店舗選択ﾌﾗｸﾞ
Dim aglngHyoujikensu		'明細部に表示件数
Dim	aglngRcdNum
Dim	agintKensakuHoko
Dim aglngTenpoCd			'店舗CD
Dim aglngTikuCd				'営業所CD
Dim aglngKbn				'更新区分
Dim agintTodayUpdFlg		'当日分更新ﾌﾗｸﾞ
Dim agintSetteiFlg			'配送設定(0:設定 1:未設定 2:全部）

Dim aglngCenterCd			'センターCD
Dim aglngPatternCd			'ﾊﾟﾀｰﾝCD

Dim agstrKirikaeTime		'発注日切替時間
Dim agstrShimeTime			'発注締時間
Dim agstrHaisoMTbl()

Dim agintI					'ﾙｰﾌﾟｶｳﾝﾀ

	'メイン
	call Main

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/03/02 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apintIdx

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	agintChangeMeisai= Request("hidIndex")		'更新明細行
	aglngKigyoCd	= Request("hidKigyoCd" & agintChangeMeisai)		'企業コード
	aglngKigyoNm	= Request("hidKigyoNm" & agintChangeMeisai)		'企業名
	aglngKbn		= Request("hidKBN" & agintChangeMeisai)			'更新区分
	
	agintNohinbi(1) = afSetNohinbi(Request("hidNohin1_" & agintChangeMeisai))	'締時間1
	agintNohinbi(2) = afSetNohinbi(Request("hidNohin2_" & agintChangeMeisai))	'締時間2
	agintNohinbi(3) = afSetNohinbi(Request("hidNohin3_" & agintChangeMeisai))	'締時間3
	agintNohinbi(4) = afSetNohinbi(Request("hidNohin4_" & agintChangeMeisai))	'締時間4
	agintNohinbi(5) = afSetNohinbi(Request("hidNohin5_" & agintChangeMeisai))	'締時間5
	agintNohinbi(6) = afSetNohinbi(Request("hidNohin6_" & agintChangeMeisai))	'締時間6
	agintNohinbi(7) = afSetNohinbi(Request("hidNohin7_" & agintChangeMeisai))	'締時間7	
	
	agintTodayNohinbi(1) = afSetNohinbi(Request("hidTodayNohin1_" & agintChangeMeisai))	'当日締時間1
	agintTodayNohinbi(2) = afSetNohinbi(Request("hidTodayNohin2_" & agintChangeMeisai))	'当日締時間2
	agintTodayNohinbi(3) = afSetNohinbi(Request("hidTodayNohin3_" & agintChangeMeisai))	'当日締時間3
	agintTodayNohinbi(4) = afSetNohinbi(Request("hidTodayNohin4_" & agintChangeMeisai))	'当日締時間4
	agintTodayNohinbi(5) = afSetNohinbi(Request("hidTodayNohin5_" & agintChangeMeisai))	'当日締時間5
	agintTodayNohinbi(6) = afSetNohinbi(Request("hidTodayNohin6_" & agintChangeMeisai))	'当日締時間6
	agintTodayNohinbi(7) = afSetNohinbi(Request("hidTodayNohin7_" & agintChangeMeisai))	'当日締時間7	
			
	aglngHyoujikensu = Request("selKensu") 
	aglngRcdNum = clng(Request("hidRcdNumber"))
	agintKensakuHoko = Request("hidKensakuHoukou")
				
'	agstrSentaku = Request("hidSentaku")
	
	aglngTikuCd = Request("hidTikuCd" & agintChangeMeisai)
	aglngTenpoCd = Request("hidTenpoCd" & agintChangeMeisai)
	agintSetteiFlg = Request("rdoSettei")
	aglngCenterCd = Request("selCenterList")
	aglngPatternCd = Request("selPatternList")
			
	'発注切替時間取得
	if afGetControlM() = false then exit sub
	
	'当日分更新可能チェック
	if afGetNohinbi() = false then exit sub
			
	'店舗または地区の場合、通常納品未設定時は上位の情報を取得
	if (aglngKbn = "2" or aglngKbn = "3") AND _
	   (isnull(Request("hidNohin1_" & agintChangeMeisai)) = true OR Request("hidNohin1_" & agintChangeMeisai)="" OR Request("hidNohin1_" & agintChangeMeisai)=" ") THEN 
		if afGetDfNohin() = false then exit sub
	end if

	call asEditHTML
	
end sub
%>


<%
Sub asEditHTML
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/02 Ver 001 版数を001とする  by 元野
'*            : 2013/07/22 Rev13.7.22 締時間の表示をIE9.0以上に対応 by 原田
'************************************************************************
Dim apintCnt
Dim apstrMeisyo
Dim apstrUnabled
Dim apstrDisabled

	Select Case Request("hidKBN" & agintChangeMeisai)
	'企業
	Case 1
		apstrMeisyo = "基本設定"
	'地区
	Case 2
		apstrMeisyo = "地区名"
	'店舗
	Case else
		apstrMeisyo = "店舗名"
	End Select

%>
	
	<body onload="frmNyuryoku.selNohinbi_HH1.focus();">
	<form action="nyuryoku.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
	<center>
	<!--見出し・明細部-->
	<table WIDTH="970px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
			<td width="19%" height="14px" align="center">
				<font color="white"><%=apstrMeisyo%></font>
			</td>
			<td width="4%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">締</font></td>			
			<td width="9%" align="center">
				<font color="white">日</font>
			</td>
			<td width="9%" align="center">
				<font color="white">月</font>
			</td>
			<td width="9%" align="center">
				<font color="white">火</font>
			</td>
			<td width="9%" align="center">
				<font color="white">水</font>
			</td>
			<td width="9%" align="center">
				<font color="white">木</font>
			</td>
			<td width="9%" align="center">
				<font color="white">金</font>
			</td>
			<td width="9%" align="center">
				<font color="white">土</font>
			</td>
			<td width="5%" align="center">
				<font color="white">更新</font>
			</td>
		</tr>
		

		<tr height="10px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--企業名-->
			<td align="left" rowspan="2"><% = aglngKigyoNm %></td>			

			<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">通常</font></td>			

			<!--納品日1～7-->
			<% for agintI = 1 to 7 %>
			<td align="center">
				<select name="selNohinbi_HH<%=agintI%>" style="WIDTH: 40px">
					<option value="NN"></option>
				<% for apintCnt = 0 to 23 
					if not(apintCnt = 5 or apintCnt = 6) then%>
					<% if (RIGHT("00" & apintCnt,2) = LEFT(agintNohinbi(agintI),2)) then %>
						<option value="<%=RIGHT("00" & apintCnt,2)%>" selected><%=RIGHT("00" & apintCnt,2)%></option>
					<% else %>
						<option value="<%=RIGHT("00" & apintCnt,2)%>"><%=RIGHT("00" & apintCnt,2)%></option>
					<% end if 
					end if%>
				<% next %>
				</select>：<select name="selNohinbi_NN<%=agintI%>" style="WIDTH: 40px">
				<% select case RIGHT(agintNohinbi(agintI),2)
				   case "00" %>
						<option value="NN"></option>
						<option value="00" selected>00</option>
						<option value="30">30</option>
				<% case "30"%>	
						<option value="NN"></option>
						<option value="00">00</option>
						<option value="30" selected>30</option>
				<% case else%>
						<option value="NN" selected></option>
						<option value="00">00</option>
						<option value="30">30</option>
				<% end select%>	
				</select>
			</td>
			<% next %>			
			
			<td align="center" rowspan="2">
				<input type="button" value="更新" name="btnTenpo" align="center" style="WIDTH: 50px; height:20px" width="50px" onclick="{frmNyuryoku.hidUpdPhase.value='2';afUpdMeisai();}">
				<input type="button" value="削除" name="btnTenpo" align="center" style="WIDTH: 50px; height:20px" width="50px" onclick="{frmNyuryoku.hidUpdPhase.value='3';afUpdMeisai();}">
			</td>
		</tr>

		<tr height="10px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">当日</font></td>			
			
			<!--納品日1～7-->
			<% for agintI = 1 to 7 %>
				<td align="center">
				<%if Cstr(agstrHaisoMTbl(agintI-1,0)) <> "0" then
						apstrDisabled = ""
					else
						apstrDisabled = "disabled"
					end if%>


					<select name="selTodayNohinbi_HH<%=agintI%>" style="WIDTH: 40px" <%=apstrDisabled%>>
						<option value selected></option>
					<% for apintCnt = 0 to 23 
						if not(apintCnt = 5 or apintCnt = 6) then%>
						<% if (RIGHT("00" & apintCnt,2) = LEFT(agintTodayNohinbi(agintI),2)) then %>
							<option value="<%=RIGHT("00" & apintCnt,2)%>" selected><%=RIGHT("00" & apintCnt,2)%></option>
						<% else %>
							<option value="<%=RIGHT("00" & apintCnt,2)%>"><%=RIGHT("00" & apintCnt,2)%></option>
						<% end if 
						end if%>
					<% next
'					if agstrHaisoMTbl(agintI-1,0) <> "0" then
'						apstrDisabled = ""
'					else
'						apstrDisabled = "disabled"
'					end if%>
					</select>：<select name="selTodayNohinbi_NN<%=agintI%>" style="WIDTH: 40px" <%=apstrDisabled%>>
					<% select case RIGHT(agintTodayNohinbi(agintI),2)
					   case "00" %>
							<option value></option>
							<option value="00" selected>00</option>
							<option value="30">30</option>
					<% case "30"%>	
							<option value="00">00</option>
							<option value="30" selected>30</option>
					<% case else%>
							<option value selected></option>
							<option value="00">00</option>
							<option value="30">30</option>
					<% end select%>	
					</select>
			</td>
			<% next %>		
		</tr>
	</table>
	<input type="hidden" name="hidUpFlg" value="1">
	<input type="hidden" name="hidUpdPhase" value>
	
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
	<input type="hidden" name="selCenterList" value="<%=aglngCenterCd%>">
	<input type="hidden" name="selPatternList" value="<%=aglngPatternCd%>">
	<input type="hidden" name="hidTikuCd" value="<% = aglngTikuCd %>">
	<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
	<input type="hidden" name="rdoSettei" value="<% = agintSetteiFlg %>">
	<input type="hidden" name="selKensu" value="<%=aglngHyoujikensu%>">
	<input type="hidden" name="hidSentaku" value="<%=agstrSentaku %>">
	<input type="hidden" name="hidKensakuHoukou" value="<%=agintKensakuHoko%>">
	<input type="hidden" name="hidRcdNumber" value="<%= aglngRcdNum %>">
	<input type="hidden" name="hidKBN" value="<% = aglngKbn %>">
	<INPUT type="hidden" name="hidTodayUpdFlg"	value="<% = agintTodayUpdFlg %>">
	<INPUT type="hidden" name="hidTodayUpdFlg_Yobi"	value="<% = agstrHaisoMTbl(0,0)%>,<%=agstrHaisoMTbl(1,0)%>,<%=agstrHaisoMTbl(2,0)%>,<%=agstrHaisoMTbl(3,0)%>,<%=agstrHaisoMTbl(4,0)%>,<%=agstrHaisoMTbl(5,0)%>,<%=agstrHaisoMTbl(6,0)%>">
	<INPUT type="hidden" name="hidKirikaeTime" value="<% = agstrKirikaeTime %>">
	<input type="hidden" name="txtName">
	<input type="hidden" name="txtToCd">
	<input type="hidden" name="txtFromCd">
	
	</form>
	</center>
	
	</body>
	</html>

<%
End Sub
%>

<%function afSetNohinbi(apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetNohinbi() 
'*  版数　　　: 001
'*  機能概要　: 曜日をセットする
'*  引数　　　: apintNohinbi
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/02 Ver 001 版数を001とする  by 元野
'************************************************************************

	if isnull(apintNohinbi) = true or apintNohinbi = "" or apintNohinbi = " " then
	    afSetNohinbi = ""
	else
	    afSetNohinbi = apintNohinbi
	end if 

end function%>

<%
function afGetControlM()
'************************************************************************
'*  関数名　　: function afGetControlM() 
'*  版数　　　: 001
'*  機能概要　: 発注日切替時間取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/02 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apstrSQL

	afGetControlM = false
	
	'M_企業選択からデータ取得

	apstrSQL = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
		   
    select case cfGetSearchData(apstrSQL,agstrKirikaeTime,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		call asMessageHTML(1)
		exit function
	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit function
    end select
	
	afGetControlM = true
	
End function
%>

<%
function afGetNohinbi()
'************************************************************************
'*  関数名　　: function afGetNohinbi() 
'*  版数　　　: 001
'*  機能概要　: 当日納品日存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: M_配送ﾊﾟﾀｰﾝ設定の当日発送分は、当日締時間は必須
'*  更新履歴　: 2005/03/02 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apstrSQL
	Dim apintIdx
	Dim apstrNm
	Dim aplngCd

	afGetNohinbi = false

	apstrSQL = " SELECT 納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7"
	apstrSQL = apstrSQL & "  FROM M_配送ﾊﾟﾀｰﾝ設定"
	apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
	apstrSQL = apstrSQL & "   AND 配送部門CD=" & aglngCenterCd
	apstrSQL = apstrSQL & "   AND 配送ﾊﾟﾀｰﾝCD=" & aglngPatternCd
	apstrSQL = apstrSQL & "   AND 店舗CD=" & aglngTenpoCd
	apstrSQL = apstrSQL & "   AND 地区CD=" & aglngTikuCd
	apstrSQL = apstrSQL & "   AND 当日納品区分 = 1"
	
	select case cfMkArraySearchData(apstrSQL,apintCnt,agstrHaisoMTbl,True)
	case SQL_SUCCESS
		agintTodayUpdFlg = 1
	case SQL_DATA_NONE
		redim agstrHaisoMTbl(6,0)
		agintTodayUpdFlg = 0
		agstrHaisoMTbl(0,0) = 0
		agstrHaisoMTbl(1,0) = 0
		agstrHaisoMTbl(2,0) = 0
		agstrHaisoMTbl(3,0) = 0
		agstrHaisoMTbl(4,0) = 0
		agstrHaisoMTbl(5,0) = 0
		agstrHaisoMTbl(6,0) = 0
	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit function
	end select

	afGetNohinbi = true
	
End function
%>

<%
function afGetDfNohin()
'************************************************************************
'*  関数名　　: function afGetDfNohin() 
'*  版数　　　: 001
'*  機能概要　: 上位の通常発注データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/02 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apintArray()
	Dim apstrSQL
	Dim xWhere
	Dim xIdx
	
	afGetDfNohin = false

'	apstrSQL = "PM_通常発注締時間取得 " _
'	         & aglngKigyoCd & "," & Session("wk_ComCD") & "," & aglngTenpoCd & "," & aglngTikuCd & "," & aglngKbn


	apstrSQL = "SELECT 地区店舗.区分,地区店舗.企業CD,締時間.配送部門CD,締時間.配送ﾊﾟﾀｰﾝCD,"
	apstrSQL = apstrSQL & " 地区店舗.地区CD,地区店舗.店舗CD,地区店舗.名称"
	For xIdx = 1 To 7
		apstrSQL = apstrSQL & ",MAX(発注曜日" & xIdx & ") as 発注曜日" & xIdx 
	Next
	For xIdx = 1 To 7
		apstrSQL = apstrSQL & ",MAX(当日発注曜日" & xIdx & ") as 当日発注曜日" & xIdx 
	Next
	apstrSQL = apstrSQL & " FROM (SELECT 1 区分,企業CD,0 地区CD,0 店舗CD,'基本設定' 名称,0 順位"
	apstrSQL = apstrSQL & "         FROM M_企業"
	apstrSQL = apstrSQL & "        WHERE 企業CD=" & aglngKigyoCd
	apstrSQL = apstrSQL & "    UNION"
    apstrSQL = apstrSQL & "       SELECT 2 区分,M_店舗.企業CD,M_店舗.地区CD,0 店舗CD,M_地区.地区名称 名称,M_店舗.地区CD 順位"
    apstrSQL = apstrSQL & "         FROM M_地区 INNER JOIN (SELECT * FROM M_店舗"
    apstrSQL = apstrSQL & "                                  WHERE 企業CD=" & aglngKigyoCd
    apstrSQL = apstrSQL & "                                    AND 店舗cd=" & aglngTenpoCd & ")M_店舗"
    apstrSQL = apstrSQL & "                             ON M_地区.地区CD=M_店舗.地区CD AND M_地区.企業CD=M_店舗.企業CD"
    apstrSQL = apstrSQL & "                            AND M_店舗.企業CD=" & aglngKigyoCd & " AND M_店舗.店舗区分<>2"
    apstrSQL = apstrSQL & "     GROUP BY M_店舗.企業CD,M_店舗.地区CD,M_地区.地区名称"
    apstrSQL = apstrSQL & "    UNION"
    apstrSQL = apstrSQL & "       SELECT 3 区分,M_店舗.企業CD,0 地区CD,M_店舗.店舗CD,M_店舗.店舗名称 名称,M_店舗.地区CD 順位"
    apstrSQL = apstrSQL & "         FROM M_地区 INNER JOIN M_店舗 INNER JOIN M_配送店舗設定"
    apstrSQL = apstrSQL & "                             ON M_店舗.企業CD=M_配送店舗設定.企業CD"
    apstrSQL = apstrSQL & "                            AND M_店舗.店舗CD=M_配送店舗設定.店舗CD"
    apstrSQL = apstrSQL & "                             ON M_地区.地区CD=M_店舗.地区CD"
    apstrSQL = apstrSQL & "                            AND M_地区.企業CD=M_店舗.企業CD"
    apstrSQL = apstrSQL & "                            AND M_店舗.企業CD=" & aglngKigyoCd 
    apstrSQL = apstrSQL & "                            AND M_配送店舗設定.店舗CD=" & aglngTenpoCd
    apstrSQL = apstrSQL & "                            AND M_店舗.店舗区分<>2"
	apstrSQL = apstrSQL & ") 地区店舗 LEFT JOIN (SELECT 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,地区CD,店舗CD,発注日"
	For xIdx = 1 To 7
		apstrSQL = apstrSQL & ",CASE WHEN 当日納品区分=0 AND 発注曜日=" & xIdx & " THEN 発注締時間 END 発注曜日" & xIdx
	Next
	For xIdx = 1 To 7
		apstrSQL = apstrSQL & ",CASE WHEN 当日納品区分=1 AND 発注曜日=" & xIdx & " THEN 発注締時間 END 当日発注曜日" & xIdx
	Next
	apstrSQL = apstrSQL & "             FROM M_発注締時間配送"
	apstrSQL = apstrSQL & "            WHERE 企業CD=" & aglngKigyoCd
	apstrSQL = apstrSQL & "              AND 配送部門CD=" & aglngCenterCd
	apstrSQL = apstrSQL & "              AND 配送ﾊﾟﾀｰﾝCD=" & aglngPatternCd
	apstrSQL = apstrSQL & "              AND 発注日='9999/99/99') 締時間"
    apstrSQL = apstrSQL & "        ON (地区店舗.店舗CD = 締時間.店舗CD)"
    apstrSQL = apstrSQL & "       AND (地区店舗.地区CD = 締時間.地区CD)"
    apstrSQL = apstrSQL & "       AND (地区店舗.企業CD = 締時間.企業CD)"
    apstrSQL = apstrSQL & "  GROUP BY 順位,地区店舗.区分,地区店舗.企業CD,締時間.配送部門CD,"
    apstrSQL = apstrSQL & "           締時間.配送ﾊﾟﾀｰﾝCD,地区店舗.地区CD,地区店舗.店舗CD,地区店舗.名称"
    apstrSQL = apstrSQL & "  ORDER BY 区分 desc"

	'検索データの取得
	select case cfMkArraySearchData(apstrSQL,apintCnt,apintArray,True)
	case SQL_DATA_NONE
		call asMessageHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit function
	case else
		For xIdx=0 to apintCnt -1
			If clng(cfSetZero(apintArray(2,xIdx)))<>0 or Clng(cfSetZero(apintArray(3,xIdx)))<>0 Then
				agintNohinbi(1) = afSetNohinbi(apintArray(7,xIdx))			'納品日1
				agintNohinbi(2) = afSetNohinbi(apintArray(8,xIdx))			'納品日2
				agintNohinbi(3) = afSetNohinbi(apintArray(9,xIdx))			'納品日3
				agintNohinbi(4) = afSetNohinbi(apintArray(10,xIdx))			'納品日4
				agintNohinbi(5) = afSetNohinbi(apintArray(11,xIdx))			'納品日5
				agintNohinbi(6) = afSetNohinbi(apintArray(12,xIdx))			'納品日6
				agintNohinbi(7) = afSetNohinbi(apintArray(13,xIdx))			'納品日7	
				agintTodayNohinbi(1)= afSetNohinbi(apintArray(14,xIdx))		'当日納品日7
				agintTodayNohinbi(2)= afSetNohinbi(apintArray(15,xIdx))		'当日納品日7
				agintTodayNohinbi(3)= afSetNohinbi(apintArray(16,xIdx))		'当日納品日7
				agintTodayNohinbi(4)= afSetNohinbi(apintArray(17,xIdx))	'当日納品日7
				agintTodayNohinbi(5)= afSetNohinbi(apintArray(18,xIdx))	'当日納品日7
				agintTodayNohinbi(6)= afSetNohinbi(apintArray(19,xIdx))	'当日納品日7
				agintTodayNohinbi(7)= afSetNohinbi(apintArray(20,xIdx))	'当日納品日7
				Exit For
			End If
		Next
	end select	
	
	afGetDfNohin = true
	
End function
%>

<%
sub asMessageHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: MsgCd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 1
			apstrMsg = "基本マスタが登録されていません"
		case SQL_DATA_NONE
			apstrMsg = "通常発注情報が設定されていません"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
	%>	
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</html>
<%
end sub
%>
