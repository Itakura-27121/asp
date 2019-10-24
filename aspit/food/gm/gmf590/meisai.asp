<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 2.1.0
'*  機能概要　　　: メイン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/11 Ver 001 版数を001とする  by 志藤
'*  更新履歴　	 : 2001/08/24 Ver 002 項目追加  by 山村
'*  更新履歴　	 : 2001/09/26 Ver 003 項目追加  by 大谷
'*  更新履歴　	 : 2001/12/25 Ver 004 項目追加(M_ｼﾌﾄ基本)、
'*  　　　　　	 :                    項目削除(単価開始時間)  by 田代
'*  　　　　　	 : 2002/02/22         項目追加(必要人数区分)  by 田代
'*  　　　　　	 : 2002/03/26 Rev 2.0.0 項目追加(修正区分)		by J.Yamaguchi
'*  　　　　　	 : 2002/06/18 Rev 2.1.0 項目追加(食事単価)		by J.Yamaguchi
'*  　　　　　	 : 2002/06/18 Rev 2.1.0 項目追加(退勤時間設定区分)	by MIYAGI
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->


<%
    Dim agDataTbl()		    'データ保存配列
    Dim agDataTbl_Shift()   'データ保存配列(シフト基本)
    Dim agPhase			    'フェイズフラグ
	Dim KintaiHyoujiKbn
	
	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	select case Request("hidPhase") 
	case "1"
	'更新・新規登録
		if asDataTouroku = false then exit sub
		call asDisplayMsg(1)
	case else
	'初期表示
'項目追加 2001/12/25 by tashiro----s
		'画面表示
		if afDataGet = false then exit sub
		if afDataGet_Shift = false then exit sub
		if afDataGet_Syusei = false then exit sub
		call asHTML
'項目追加 2001/12/25 by tashiro----e
	end select

End sub

%>

<%
function afDataGet()
'************************************************************************
'*  関数名　　: afDataGet() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2001/08/24 Ver 2.0.0 項目追加  by 山村
'*  更新履歴　: 2002/03/26 Ver 2.0.0 「修正区分」  by J.Yamaguchi
'************************************************************************
    Dim xTemp
    
    afDataGet = false

	'SQL文作成
	xStr = "SELECT 締日,日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間,金額計算端数,"
	xStr = xStr & "深夜残業率,休出残業率,出勤時間,出勤まるめ,遅刻時間,遅刻まるめ,早退時間,早退まるめ,"
	xStr = xStr & "休憩時間,休憩まるめ,普通残業上限,深夜残業上限,休出残業上限,普通残業端数,"
	xStr = xStr & "普通残業まるめ,深夜残業端数,深夜残業まるめ,休出残業端数,休出残業まるめ,"
'項目追加 2001/08/24 by yamamura----s
	xStr = xStr & "単価4開始時間,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA "
'項目追加 2001/08/24 by yamamura----e

'Rev 2.0.0 2002/03/26 By J.Yamaguchi---Begin
	xStr = xStr & ",WEB修正区分,EXE修正区分 "
'Rev 2.0.0 2002/03/26 By J.Yamaguchi---End

'Rev 2.1.0 2002/06/18 By J.Yamaguchi---Begin
	'xStr = xStr & ",食事単価 "
'Rev 2.1.0 2002/06/18 By J.Yamaguchi---End
	
	'02/09/10 MIYAGI---str
	xStr = xStr & ",退勤時間設定区分 "
	'------------------end
	
	xStr = xStr & "FROM M_勤怠基本 WHERE 企業CD = " & Session("wk_ComCD")
	
	'データ取得
	select case cfMkArraySearchData(xStr,xTemp,agDataTbl,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'新規画面表示
		ReDim agDataTbl(31,0)
		agDataTbl(2,0)="00:00"
		agDataTbl(29,0)=0
		agDataTbl(30,0)=0
	case SQL_NG
	'エラー
	    call asDisplayMsg(99)
	    exit function
	end select
	
	afDataGet = true
	
end function

function afDataGet_Shift()
'************************************************************************
'*  関数名　　: afDataGet_Shift() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得(シフト基本)
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
    Dim xTemp
    
    afDataGet_Shift = false

    xStr = "SELECT 出力時間区分,分析時間単位,開始時間,終了時間,必要人数区分"
    xStr = xStr & " FROM M_ｼﾌﾄ基本 WHERE 企業CD=" & Session("wk_ComCD")
    
	select case cfMkArraySearchData(xStr,xTemp,agDataTbl_Shift,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		ReDim agDataTbl_Shift(4,0)
		agDataTbl_Shift(4,0) = 0
	case SQL_NG
	'エラー
	    call asDisplayMsg(99)
	    exit function
	end select

    afDataGet_Shift = true

end function


function afDataGet_Syusei()
'************************************************************************
'*  関数名　　: afDataGet_Syusei() 
'*  版数　　　: 001
'*  機能概要　: 企業修正データの取得
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/10/15 Ver 1.0.0 版数を001とする  by 宮城
'************************************************************************
    Dim xTemp
    
    afDataGet_Syusei = false

    xStr = "SELECT 勤怠修正区分 FROM M_企業修正 WHERE 企業CD=" & Session("wk_ComCD")
    
	Select Case cfGetSearchData(xStr,KintaiHyoujiKbn,true)
	case SQL_DATA_NONE
		KintaiHyoujiKbn = 0
	case SQL_NG
	'エラー
	    call asDisplayMsg(99)
	    exit function
	end select

    afDataGet_Syusei = true

end function

Sub asHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
'HTML作成
Dim i

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//時刻設定
function SetTime(xHour,xMin){
	if (xHour=="" || xMin==""){return("")}
	return(xHour + ':' + xMin);
}
//未選択項目のデフォルト値設定
function DefaultSet(){
	if (frmKoushin.hidKintai.value == ''){frmKoushin.hidKintai.value = '1';}
	if (frmKoushin.hidKintaiPA.value == ''){frmKoushin.hidKintaiPA.value = '1';}
	if (frmKoushin.hidKirikae.value == ''){frmKoushin.hidKirikae.value = '00:00';}
	if (frmKoushin.hidSyukkinT.value == ''){frmKoushin.hidSyukkinT.value = '15';}
	if (frmKoushin.hidKyukeiT.value == ''){frmKoushin.hidKyukeiT.value = '15';}
//項目削除 2001/12/25 by tashiro
//	if (frmKoushin.hidJikyuTanka1.value == ''){frmKoushin.hidJikyuTanka1.value = '00:00';}
	if (frmKoushin.hidKingakuKeisan.value == ''){frmKoushin.hidKingakuKeisan.value = '0';}
}
//項目削除 2001/12/25 by tashiro----s
//項目追加 2002/02/28 by hayashida----s
function afChkTankaTime(){
var xIdx;
var xTan1 = frmKoushin.hidJikyuTanka1.value;
var xTan2 = frmKoushin.hidJikyuTanka2.value;
var xTan3 = frmKoushin.hidJikyuTanka3.value;
var xTan4 = frmKoushin.hidJikyuTanka4.value;

	if ((frmKoushin.selHour2.value!="" && frmKoushin.selMin2.value=="") ||
	   (frmKoushin.selHour2.value=="" && frmKoushin.selMin2.value!="")){
		alert("単価時刻2の設定が誤っています");
		return;}
	if ((frmKoushin.selHour3.value!="" && frmKoushin.selMin3.value=="") ||
	   (frmKoushin.selHour3.value=="" && frmKoushin.selMin3.value!="")){
		alert("単価時刻3の設定が誤っています");
		return;}
	if ((frmKoushin.selHour4.value!="" && frmKoushin.selMin4.value=="") ||
	   (frmKoushin.selHour4.value=="" && frmKoushin.selMin4.value!="")){
		alert("単価時刻4の設定が誤っています");
		return;}
	if (xTan2==""){
		if (xTan3!="" || xTan4!=""){
			alert("単価時刻は1から順に入力してください");
			frmKoushin.selHour2.focus();
			return false;}}
	else{
		if (xTan3=="" && xTan4!=""){
			alert("単価時刻は1から順に入力してください");
			frmKoushin.selHour3.focus();
			return false;}}
	
	if (xTan4==""){
		if (xTan1<xTan3 && xTan3<xTan2){
			alert("単価時刻の設定が誤っています");
			frmKoushin.selHour1.focus();
			return false;}}
		else{
			if (((xTan1<xTan2 && xTan2<xTan3 && xTan3<xTan4) || 
				 (xTan2<xTan3 && xTan3<xTan4 && xTan4<xTan1) ||
				 (xTan3<xTan4 && xTan4<xTan1 && xTan1<xTan2) ||
				 (xTan4<xTan1 && xTan1<xTan2 && xTan2<xTan3))==false){
			alert("単価時刻の設定が誤っています");
			frmKoushin.selHour1.focus();
			return false;}}

		if(afChkTanka()==false){return false};

	return true;		
}
//項目追加 2002/02/28 by hayashida----e
//項目削除 2001/12/25 by tashiro----e


function afFmtTanka(){
	//全角数値は半角数値に変換
	//<% csToHankaku "document.frmKoushin.txtSyokujiTanka" %>
		
	//空白時はＺＥＲＯ表示
	//if (document.frmKoushin.txtSyokujiTanka.value ==''){
	//	document.frmKoushin.txtSyokujiTanka.value=0;
	//}
		
	//カンマ編集を行う
	//cfFormatNumber(document.frmKoushin.txtSyokujiTanka,6,0,1);
}

function afChkTanka(){
	var tanka
	
	//カンマ編集を外す
	//tanka = cfChgStrToNum(document.frmKoushin.txtSyokujiTanka.value)

	//if (tanka > 99999){
	//	alert('金額が入力可能範囲を超えています。');
	//	return false;
	//}
	
	//数値チェック
	//if (tanka == null){
	//	alert('正しい数値を入力して下さい');
	//	document.frmKoushin.txtSyokujiTanka.focus();
	//	return false;
	//}
			
	return true;
}
<% call csFuncIsCode %>

//-->
</script>
<% call cfFormatNumber %>
<% call cfChgStrToNum %>
</head>

<body OnLoad=" afChgBunsekiTanni();frmKoushin.selKintai.focus();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">			
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="1">
			<table WIDTH="400px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">勤怠締日</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selKintai style="HEIGHT: 22px; WIDTH: 75px;"
				onchange="frmKoushin.hidKintai.value=frmKoushin.selKintai.value;">
				<%if agDataTbl(0,0) <> "" and isnull(agDataTbl(0,0))=false then
					for i=1 to 27
						if cstr(i) = cstr(agDataTbl(0,0)) then%>
							<OPTION SELECTED value="<%=i%>"><%=i%></OPTION>
						<%else%>
							<OPTION value="<%=i%>"><%=i%></OPTION>
						<%end if
					next
					if cstr(agDataTbl(0,0)) = "99" then%>
						<OPTION SELECTED value="<%=99%>">月末</OPTION>
					<%else%>
						<OPTION value="<%=99%>">月末</OPTION>
					<%end if%>
				<%else
					for i=1 to 27%>
						<OPTION value="<%=i%>"><%=i%></OPTION>
					<%next%>
						<OPTION value="<%=99%>">月末</OPTION>
				<%end if%></SELECT>&nbsp;&nbsp;
				<% if (cint(agDataTbl(26,0)) <> 1) then %>
					<input type="radio" name="radGetudo" value="0" checked>開始月
					<input type="radio" name="radGetudo" value="1">終了月
				<% else %>
					<input type="radio" name="radGetudo" value="0">開始月
					<input type="radio" name="radGetudo" value="1" checked>終了月
				<% end if %>
				<input type="hidden" name="hidKintai" value="<% =agDataTbl(0,0) %>"></td></tr>

<% '項目追加 2001/09/26 Otani s %>
			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">勤怠締日PA</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selKintaiPA style="HEIGHT: 22px; WIDTH: 75px;"
				onchange="frmKoushin.hidKintaiPA.value=frmKoushin.selKintaiPA.value;">
				<%if agDataTbl(27,0) <> "" and isnull(agDataTbl(27,0))=false then
					for i=1 to 27
						if cstr(i) = cstr(agDataTbl(27,0)) then%>
							<OPTION SELECTED value="<%=i%>"><%=i%></OPTION>
						<%else%>
							<OPTION value="<%=i%>"><%=i%></OPTION>
						<%end if
					next
					if cstr(agDataTbl(27,0)) = "99" then%>
						<OPTION SELECTED value="<%=99%>">月末</OPTION>
					<%else%>
						<OPTION value="<%=99%>">月末</OPTION>
					<%end if%>
				<%else
					for i=1 to 27%>
						<OPTION value="<%=i%>"><%=i%></OPTION>
					<%next%>
						<OPTION value="<%=99%>">月末</OPTION>
				<%end if%></SELECT>&nbsp;&nbsp;
				<% if (cint(agDataTbl(28,0)) <> 1) then %>
					<input type="radio" name="radGetudoPA" value="0" checked>開始月
					<input type="radio" name="radGetudoPA" value="1">終了月
				<% else %>
					<input type="radio" name="radGetudoPA" value="0">開始月
					<input type="radio" name="radGetudoPA" value="1" checked>終了月
				<% end if %>
				<input type="hidden" name="hidKintaiPA" value="<% =agDataTbl(27,0) %>"></td></tr>

<% '項目追加 2001/09/26 Otani e %>

			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">日付切替時刻</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selHour0 style="HEIGHT: 22px;WIDTH: 40px;" 
				onchange="frmKoushin.hidKirikae.value=SetTime(frmKoushin.selHour0.value,frmKoushin.selMin0.value);">
				<%call asDropbox_time(0,agDataTbl(1,0),false)%>
				</SELECT>時
				<SELECT name=selMin0 style="HEIGHT: 22px;WIDTH: 40px;" 
				onchange="frmKoushin.hidKirikae.value=SetTime(frmKoushin.selHour0.value,frmKoushin.selMin0.value);">
				<%call asDropbox_time(1,agDataTbl(1,0),false)%>
				</SELECT>分
				<input type="hidden" name="hidKirikae" value="<% =agDataTbl(1,0) %>">
				</td></tr>   
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2" align="center" height="22">
				<font color="white">時間端数処理</font></td>
				</tr>    
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出勤時間</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selSyukkinT style="HEIGHT: 22px;WIDTH: 50px;"
				onchange="frmKoushin.hidSyukkinT.value=frmKoushin.selSyukkinT.value;">
				<%call asDropbox_min(agDataTbl(8,0))%>
				</SELECT>
				<input type="hidden" name="hidSyukkinT" value="<% =agDataTbl(8,0) %>"></td></tr>    
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">休憩時間</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selKyukeiT style="HEIGHT: 22px;WIDTH: 50px;"
				onchange="frmKoushin.hidKyukeiT.value=frmKoushin.selKyukeiT.value;">
				<%call asDropbox_min(agDataTbl(14,0))%>
				</SELECT>
				<input type="hidden" name="hidKyukeiT" value="<% =agDataTbl(14,0) %>"></td></tr>      
<%'項目削除 2001/12/25 by tashiro----s %>
<%'項目復旧 2002/02/28 by hayashida----s %>

			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2" align="center" height="22">
				<font color="white">時給単価処理</font></td>
				</tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">時給単価時刻1</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selHour1 style="HEIGHT: 22px;WIDTH: 40px;" 
				onchange="frmKoushin.hidJikyuTanka1.value=SetTime(frmKoushin.selHour1.value,frmKoushin.selMin1.value);">
				<%call asDropbox_time(0,agDataTbl(2,0),false)%>
				</SELECT>時
				<SELECT name=selMin1 style="HEIGHT: 22px;WIDTH: 40px;" 
				onchange="frmKoushin.hidJikyuTanka1.value=SetTime(frmKoushin.selHour1.value,frmKoushin.selMin1.value);">
				<%call asDropbox_time(1,agDataTbl(2,0),false)%>
				</SELECT>分
				<input type="hidden" name="hidJikyuTanka1" value="<% =agDataTbl(2,0) %>"></td></tr>  
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">時給単価時刻2</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selHour2 style="HEIGHT: 22px;WIDTH: 40px;" 
				onchange="frmKoushin.hidJikyuTanka2.value=SetTime(frmKoushin.selHour2.value,frmKoushin.selMin2.value);">
				<%call asDropbox_time(0,agDataTbl(3,0),true)%>
				</SELECT>時
				<SELECT name=selMin2 style="HEIGHT: 22px;WIDTH: 40px;" 
				onchange="frmKoushin.hidJikyuTanka2.value=SetTime(frmKoushin.selHour2.value,frmKoushin.selMin2.value);">
				<%call asDropbox_time(1,agDataTbl(3,0),true)%>
				</SELECT>分
				<input type="hidden" name="hidJikyuTanka2" value="<% =agDataTbl(3,0) %>"></td></tr>  
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">時給単価時刻3</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selHour3 style="HEIGHT: 22px;WIDTH: 40px;" 
				onchange="frmKoushin.hidJikyuTanka3.value=SetTime(frmKoushin.selHour3.value,frmKoushin.selMin3.value);">
				<%call asDropbox_time(0,agDataTbl(4,0),true)%>
				</SELECT>時
				<SELECT name=selMin3 style="HEIGHT: 22px;WIDTH: 40px;" 
				onchange="frmKoushin.hidJikyuTanka3.value=SetTime(frmKoushin.selHour3.value,frmKoushin.selMin3.value);">
				<%call asDropbox_time(1,agDataTbl(4,0),true)%>
				</SELECT>分
				<input type="hidden" name="hidJikyuTanka3" value="<% =agDataTbl(4,0) %>"></td></tr>  
<%'項目追加 2001/08/23 by yamamura----s%>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">時給単価時刻4</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selHour4 style="HEIGHT: 22px;WIDTH: 40px;" 
				onchange="frmKoushin.hidJikyuTanka4.value=SetTime(frmKoushin.selHour4.value,frmKoushin.selMin4.value);">
				<%call asDropbox_time(0,agDataTbl(25,0),true)%>
				</SELECT>時
				<SELECT name=selMin4 style="HEIGHT: 22px;WIDTH: 40px;" 
				onchange="frmKoushin.hidJikyuTanka4.value=SetTime(frmKoushin.selHour4.value,frmKoushin.selMin4.value);">
				<%call asDropbox_time(1,agDataTbl(25,0),true)%>
				</SELECT>分
				<input type="hidden" name="hidJikyuTanka4" value="<% =agDataTbl(25,0) %>"></td></tr>  
<%'項目追加 2001/08/23 by yamamura----e%>
<%'項目削除 2001/12/25 by tashiro----e%>
<%'項目復旧 2002/02/28 by hayashida----s %>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">金額計算端数処理</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=selKingakuKeisan style="HEIGHT: 22px;WIDTH: 90px;"
				onchange="frmKoushin.hidKingakuKeisan.value=frmKoushin.selKingakuKeisan.value;">
				<%call asDropbox_3(agDataTbl(5,0))%>
				</SELECT>
				<input type="hidden" name="hidKingakuKeisan" value="<% =agDataTbl(5,0) %>"></td></tr> 
<% 'Rev 2.0.0 2002/03/26 By J.Yamaguchi Begin%>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">WEB修正区分</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
				<%select case agDataTbl(29,0)%>
				<%case "1"%>
					<input type="radio" name="radWEBSyuseiKbn" Value=0 onclick="hidWEBSyuseikbn.value=0">修正可</input>
					<input type="radio" name="radWEBSyuseiKbn" Value=1 onclick="hidWEBSyuseikbn.value=1" checked>P/Aのみ修正可</input>
					<input type="radio" name="radWEBSyuseiKbn" Value=2 onclick="hidWEBSyuseikbn.value=2">修正不可</input>
				<%case "2"%>
					<input type="radio" name="radWEBSyuseiKbn" Value=0 onclick="hidWEBSyuseikbn.value=0">修正可</input>
					<input type="radio" name="radWEBSyuseiKbn" Value=1 onclick="hidWEBSyuseikbn.value=1">P/Aのみ修正可</input>
					<input type="radio" name="radWEBSyuseiKbn" Value=2 onclick="hidWEBSyuseikbn.value=2" checked>修正不可</inpu>
				<%case else%>
					<input type="radio" name="radWEBSyuseiKbn" Value=0 onclick="hidWEBSyuseikbn.value=0" checked>修正可</input>
					<input type="radio" name="radWEBSyuseiKbn" Value=1 onclick="hidWEBSyuseikbn.value=1">P/Aのみ修正可</input>
					<input type="radio" name="radWEBSyuseiKbn" Value=2 onclick="hidWEBSyuseikbn.value=2">修正不可</input>
				<%end select%>
				<input type="hidden" name="hidWEBSyuseikbn" value="<% =agDataTbl(29,0) %>">
				</td>
			</tr> 
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">EXE修正区分</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
				<%select case agDataTbl(30,0)%>
				<%case "1"%>
					<input type="radio" name="radEXESyuseiKbn" Value=0 onclick="hidEXESyuseikbn.value=0">修正可</input>
					<input type="radio" name="radEXESyuseiKbn" Value=1 onclick="hidEXESyuseikbn.value=1" checked>P/Aのみ修正可</input>
					<input type="radio" name="radEXESyuseiKbn" Value=2 onclick="hidEXESyuseikbn.value=2">修正不可</input>
				<%case "2"%>
					<input type="radio" name="radEXESyuseiKbn" Value=0 onclick="hidEXESyuseikbn.value=0">修正可</input>
					<input type="radio" name="radEXESyuseiKbn" Value=1 onclick="hidEXESyuseikbn.value=1">P/Aのみ修正可</input>
					<input type="radio" name="radEXESyuseiKbn" Value=2 onclick="hidEXESyuseikbn.value=2" checked>修正不可</inpu>
				<%case else%>
					<input type="radio" name="radEXESyuseiKbn" Value=0 onclick="hidEXESyuseikbn.value=0" checked>修正可</input>
					<input type="radio" name="radEXESyuseiKbn" Value=1 onclick="hidEXESyuseikbn.value=1">P/Aのみ修正可</input>
					<input type="radio" name="radEXESyuseiKbn" Value=2 onclick="hidEXESyuseikbn.value=2">修正不可</input>
				<%end select%>
				<input type="hidden" name="hidEXESyuseikbn" value="<% =agDataTbl(30,0) %>">
				</td>
			</tr>

<% 'Rev 2.0.0 2002/03/26 By J.Yamaguchi End%>
   
<% 'Rev 2.1.0 2002/06/18 By J.Yamaguchi Begin%>
			<!--<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食事単価</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
					<input name="txtSyokujiTanka" style="HEIGHT: 22px; WIDTH: 60px;text-align:right" 
							maxlength="6" onblur="javascript:afFmtTanka();" value=<% =formatnumber(agDataTbl(31,0),0,true) %>></input>
				</td>
			</tr> -->
<% 'Rev 2.1.0 2002/06/18 By J.Yamaguchi End%>
			 <tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">退勤時間設定区分</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="radio" name="radTaikinkbn" value="0" 
					<%
					if agDataTbl(31,0) = "0" then
						Response.Write "checked"
					end if
					%>
					>設定なし
					<input type="radio" name="radTaikinkbn" value="1" 
					<%
					if agDataTbl(31,0) = "1" then
						Response.Write "checked"
					end if
					%>				
					>従業員
					<input type="radio" name="radTaikinkbn" value="2" 
					<%
					if agDataTbl(31,0) = "2" then
						Response.Write "checked"
					end if
					%>				
					>シフト
				</td>
			</tr>
						 <tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">社員表示区分</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="radio" name="radSyainkbn" value="0" 
					<%
					if KintaiHyoujiKbn = "0" then
						Response.Write "checked"
					end if
					%>
					>表示
					<input type="radio" name="radSyainkbn" value="1" 
					<%
					if KintaiHyoujiKbn = "1" then
						Response.Write "checked"
					end if
					%>				
					>非表示　　　　　＊店舗起動時
				</td>
			</tr>
<%'項目追加 2001/12/25 by tashiro----s%>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2" align="center" height="22">
				<font color="white">シフト項目</font></td>
				</tr>    
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出力時間単位</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <SELECT name="selShutsuryokuTanni" style="HEIGHT: 22px;WIDTH: 90px;">
                    <%if agDataTbl_Shift(0,0)<>"1" then%>
				        <OPTION value="0" selected>精算時間</OPTION>
				        <OPTION value="1">ｵｰﾀﾞｰ時間</OPTION>
                    <%else %>
				        <OPTION value="0">精算時間</OPTION>
				        <OPTION value="1" selected>ｵｰﾀﾞｰ時間</OPTION>
                    <%end if%>
				    </SELECT></td></tr>      
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">分析時間単位</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <SELECT name="selBunsekiTanni" style="HEIGHT: 22px;WIDTH: 90px;" onchange="afChgBunsekiTanni();">
                    <%if agDataTbl_Shift(1,0)<>"1" then%>
				        <OPTION value="0" selected>時間単位</OPTION>
				        <OPTION value="1">時分単位</OPTION>
                    <%else %>
				        <OPTION value="0">時間単位</OPTION>
				        <OPTION value="1" selected>時分単位</OPTION>
                    <%end if%>
				    </SELECT></td></tr>      
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <SELECT name="selKaishiHH" style="HEIGHT: 22px;WIDTH: 40px;" 
				    onchange="frmKoushin.hidKaishi.value=SetTime(frmKoushin.selKaishiHH.value,frmKoushin.selKaishiMM.value);">
				    <%call asDropbox_time(0,agDataTbl_Shift(2,0),false)%>
				    </SELECT>時
				    <SELECT name="selKaishiMM" style="HEIGHT: 22px;WIDTH: 40px;" 
				    onchange="frmKoushin.hidKaishi.value=SetTime(frmKoushin.selKaishiHH.value,frmKoushin.selKaishiMM.value);">
					<%if agDataTbl_Shift(2,0)="" or agDataTbl_Shift(2,0)=null then%>
						<option value="00" selected>00</option><option value="30">30</option>		
					<%else%>
						<%if right(agDataTbl_Shift(2,0),2) <> 30 then%>
							<option value="00" selected>00</option><option value="30">30</option>		
						<%else%>
							<option value="00">00</option><option value="30" selected>30</option>
						<%end if%>
					<%end if%>
<!--				    <%call asDropbox_time(1,agDataTbl_Shift(2,0),false)%>-->
				    </SELECT>分</td></tr>      
				    <input type="hidden" name="hidKaishi" value="<% =agDataTbl_Shift(2,0) %>">
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <SELECT name="selShuuryouHH" style="HEIGHT: 22px;WIDTH: 40px;" 
				    onchange="frmKoushin.hidShuuryou.value=SetTime(frmKoushin.selShuuryouHH.value,frmKoushin.selShuuryouMM.value);">
				    <%call asDropbox_time(0,agDataTbl_Shift(3,0),false)%>
				    </SELECT>時
				    <SELECT name="selShuuryouMM" style="HEIGHT: 22px;WIDTH: 40px;" 
				    onchange="frmKoushin.hidShuuryou.value=SetTime(frmKoushin.selShuuryouHH.value,frmKoushin.selShuuryouMM.value);">
					<%if agDataTbl_Shift(3,0)="" or agDataTbl_Shift(3,0)=null then%>
						<option value="00" selected>00</option><option value="30">30</option>		
					<%else%>
						<%if right(agDataTbl_Shift(3,0),2) <> 30 then%>
							<option value="00" selected>00</option><option value="30">30</option>		
						<%else%>
							<option value="00">00</option><option value="30" selected>30</option>
						<%end if%>
					<%end if%>
<!--				    <%call asDropbox_time(1,agDataTbl_Shift(3,0),false)%>-->
				    </SELECT>分</td></tr>
				    <input type="hidden" name="hidShuuryou" value="<% =agDataTbl_Shift(3,0) %>">
<%'項目追加 2001/12/25 by tashiro----e%>
<% 'Rev2.0.0 Start %>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">必要人数計算区分</font></td>
				<td noWrap width="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" name="radNinzu" value="0" 
				<%
				if agDataTbl_Shift(4,0) = "0" then
					Response.Write "checked"
				end if
				%>
				>標準生産性
				<input type="radio" name="radNinzu" value="1" 
				<%
				if agDataTbl_Shift(4,0) = "1" then
					Response.Write "checked"
				end if
				%>				
				>勤怠実績
				<input type="radio" name="radNinzu" value="2" 
				<%
				if agDataTbl_Shift(4,0) = "2" then
					Response.Write "checked"
				end if
				%>				
				>確定人数
				</td>
			</tr>
<% 'Rev2.0.0 End %>

			</table>
		</form></td></tr>
	</table>
</body>
</html>

<%
End sub
%>

<%
Sub asDropbox_time(xSelect,xDefTime,xFlg)
'************************************************************************
'*  関数名　　: asDropbox_time() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(00:00～23:59)
'*  引数　　　: xSelect:時間(=0)or分(=1)選択フラグ,xDefTime:デフォルト時刻,xFlg:選択有無
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2001/08/24 Ver 2.0.0 選択無を追加 by 山村
'************************************************************************
Dim i
Dim j

	select case xSelect
	case 0
		if (xFlg) then
%>				<OPTION value=""></OPTION><%
		end if
		for i=0 to 23
			if len(i) = 1 then
				j = "0" & i
			else
				j = i
			end if
			if cstr(j) = left(xDefTime,2) then%>
				<OPTION SELECTED value="<%=j%>"><%=j%></OPTION>
			<%else%>
				<OPTION value="<%=j%>"><%=j%></OPTION>
			<%end if
		next
	case 1
		if (xFlg) then
%>				<OPTION value=""></OPTION><%
		end if
		for i=0 to 45 step 15
			if len(i) = 1 then
				j = "0" & i
			else
				j = i
			end if
			if cstr(j) = right(xDefTime,2) then%>
				<OPTION SELECTED value="<%=j%>"><%=j%></OPTION>
			<%else%>
				<OPTION value="<%=j%>"><%=j%></OPTION>
			<%end if
		next
	end select
End sub
%>

<%
Sub asDropbox_min(xDefTime)
'************************************************************************
'*  関数名　　: asDropbox_min() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(15 or 30 or 60)
'*  引数　　　: xDefTime:デフォルト値
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2001/08/23 Ver 2.0.0 45の削除  by 山村
'************************************************************************
	
	select case xDefTime
	case "15"
		%><OPTION SELECTED value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION value="60">60</OPTION><%
	case "30"
		%><OPTION value="15">15</OPTION><OPTION value="30" SELECTED>30</OPTION><OPTION value="60">60</OPTION><%
	case "60"
		%><OPTION value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION SELECTED value="60">60</OPTION><%
	case else
		%><OPTION value="15">15</OPTION><OPTION value="30">30</OPTION><OPTION value="60">60</OPTION><%
	end select

End sub
%>

<%
Sub asDropbox_3(xDef)
'************************************************************************
'*  関数名　　: asDropbox_3() 
'*  版数　　　: 001
'*  機能概要　: ドロップボックス作成(0 or 1 or 2)
'*  引数　　　: xDef:デフォルト値
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
	
	select case xDef
	case "0"
		%><OPTION SELECTED value="0">切上げ</OPTION><OPTION value="1">切捨て</OPTION><OPTION value="2">四捨五入</OPTION><%
	case "1"
		%><OPTION value="0">切上げ</OPTION><OPTION SELECTED value="1">切捨て</OPTION><OPTION value="2">四捨五入</OPTION><%
	case "2"
		%><OPTION value="0">切上げ</OPTION><OPTION value="1">切捨て</OPTION><OPTION SELECTED value="2">四捨五入</OPTION><%
	case else
		%><OPTION value="0">切上げ</OPTION><OPTION value="1">切捨て</OPTION><OPTION value="2">四捨五入</OPTION><%
	end select

End sub
%>

<%
function asDataTouroku()
'************************************************************************
'*  関数名　　: asDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
    Dim apintRecCont
    Dim apintMsgCd
    
    asDataTouroku = false

	'データベース接続
	call cfConnectDatabase

    objConn.BeginTrans

    '勤怠基本マスタ更新
    if asDataTouroku_Kintai = false then
        objConn.RollbackTrans
        exit function
    end if    
	
	'シフト基本マスタ更新
	if asDataTouroku_Shift = false then
        objConn.RollbackTrans
        exit function
    end if    
	
	'企業修正マスタ更新
	if afDataTouroku_Syusei = false then
        objConn.RollbackTrans
        exit function
    end if   
    
    objConn.CommitTrans

	'データベース接続解除
	call cfCloseDatabase
	 
	asDataTouroku = true 
	
end function

function asDataTouroku_Kintai()
'************************************************************************
'*  関数名　　: function asDataTouroku_Kintai() 
'*  版数　　　: 001
'*  機能概要　: データ更新(勤怠基本)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
    Dim apintRecCont
    
    asDataTouroku_Kintai = false
    
on error resume next    

	'SQL文作成
	xStr = "SELECT 企業CD "
	xStr = xStr & "FROM M_勤怠基本 WHERE 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'新規登録
		xStr = "INSERT INTO M_勤怠基本 ("
		xStr = xStr & "企業CD,締日,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA,日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間,金額計算端数,"
		xStr = xStr & "深夜残業率,休出残業率,出勤時間,出勤まるめ,遅刻時間,遅刻まるめ,早退時間,早退まるめ,"
		xStr = xStr & "休憩時間,休憩まるめ,普通残業上限,深夜残業上限,休出残業上限,普通残業端数,"
		xStr = xStr & "普通残業まるめ,深夜残業端数,深夜残業まるめ,休出残業端数,休出残業まるめ,WEB修正区分,EXE修正区分,"
		'xStr = xStr & "食事単価,"
		xStr = xStr & "退勤時間設定区分,"
		xStr = xStr & "ﾕｰｻﾞID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & Session("wk_ComCD") & ","
		xStr = xStr & Request("hidKintai") & ","
		xStr = xStr & Request("radGetudo") & ","
		xStr = xStr & Request("hidKintaiPA") & ","
		xStr = xStr & Request("radGetudoPA") & ","
		xStr = xStr & "'" & Request("hidKirikae") & "',"
'項目削除(画面上) 2001/12/25 by tashiro----s
'画面上項目復旧 2002/02/28 by hayashida----s
		xStr = xStr & "'" & Request("hidJikyuTanka1") & "',"
		xStr = xStr & "'" & Request("hidJikyuTanka2") & "',"
		xStr = xStr & "'" & Request("hidJikyuTanka3") & "',"
		xStr = xStr & "'" & Request("hidJikyuTanka4") & "',"
'		xStr = xStr & "'','','','',"
'項目削除(画面上) 2001/12/25 by tashiro----e
'画面上項目復旧 2002/02/28 by hayashida----s
		xStr = xStr & Request("hidKingakuKeisan") & ","
		xStr = xStr & "0,0,"
		xStr = xStr & Request("hidSyukkinT") & ","
		xStr = xStr & "0,15,0,15,0,"
		xStr = xStr & Request("hidKyukeiT") & ","
		xStr = xStr & "0,0,0,0,0,0,0,0,0,0,"
		xStr = xStr & Request("hidWEBSyuseiKbn") & ","		
		xStr = xStr & Request("hidEXESyuseiKbn") & ","		
		'食事コメント＆退勤時間設定区分追加 02/09/10 miyagi
		'xStr = xStr & clng(Request("txtSyokujiTanka")) & ","		
		xStr = xStr & clng(Request("radTaikinkbn")) & ","	
		
		xStr = xStr & "'" & Session("LogonID") & "',"
		xStr = xStr & "'" & cfSetDateTime() & "')"
	else
	'更新
		xStr = "UPDATE M_勤怠基本 SET "
		xStr = xStr & "締日 = " & Request("hidKintai") & ","
		xStr = xStr & "月度ﾌﾗｸﾞ = " & Request("radGetudo") & ","
		xStr = xStr & "締日PA = " & Request("hidKintaiPA") & ","
		xStr = xStr & "月度ﾌﾗｸﾞPA = " & Request("radGetudoPA") & ","
		xStr = xStr & "日付切替時刻 = '" & Request("hidKirikae") & "',"
'画面上項目復旧 2002/02/28 by hayashida----s
'項目削除(画面上) 2001/12/25 by tashiro----s
		xStr = xStr & "単価1開始時間 = '" & Request("hidJikyuTanka1") & "',"
		xStr = xStr & "単価2開始時間 = '" & Request("hidJikyuTanka2") & "',"
		xStr = xStr & "単価3開始時間 = '" & Request("hidJikyuTanka3") & "',"
		xStr = xStr & "単価4開始時間 = '" & Request("hidJikyuTanka4") & "',"
'		xStr = xStr & "単価1開始時間 = '',"
'		xStr = xStr & "単価2開始時間 = '',"
'		xStr = xStr & "単価3開始時間 = '',"
'		xStr = xStr & "単価4開始時間 = '',"
'項目削除(画面上) 2001/12/25 by tashiro----e
'画面上項目復旧 2002/02/28 by hayashida----s
		xStr = xStr & "金額計算端数 = " & Request("hidKingakuKeisan") & ","
		xStr = xStr & "出勤時間 = " & Request("hidSyukkinT") & ","
		xStr = xStr & "休憩時間 = " & Request("hidKyukeiT") & ","
		xStr = xStr & "WEB修正区分 = " & Request("hidWEBSyuseiKbn") & ","
		xStr = xStr & "EXE修正区分 = " & Request("hidEXESyuseiKbn") & ","
		
		'xStr = xStr & "食事単価 = " & clng(Request("txtSyokujiTanka")) & ","
		xStr = xStr & "退勤時間設定区分 = " & clng(Request("radTaikinkbn")) & ","	
		xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")	
	end if
	
	objConn.EXECUTE xStr,apintRecCont
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	objRS.Close
	
	asDataTouroku_Kintai = true
	
end function

function asDataTouroku_Shift()
'************************************************************************
'*  関数名　　: function asDataTouroku_Shift() 
'*  版数　　　: 001
'*  機能概要　: データ更新(シフト基本)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
    Dim apintRecCont
    
    asDataTouroku_Shift = false
    
on error resume next    

	'SQL文作成
	xStr = "SELECT 企業CD "
	xStr = xStr & "FROM M_ｼﾌﾄ基本 WHERE 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'新規登録
		xStr = "INSERT INTO M_ｼﾌﾄ基本 ("
		xStr = xStr & "企業CD,出力時間区分,分析時間単位,開始時間,終了時間,必要人数区分,ﾕｰｻﾞID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & Session("wk_ComCD") & ","
		xStr = xStr & Request("selShutsuryokuTanni") & ","
		xStr = xStr & Request("selBunsekiTanni") & ","
		xStr = xStr & "'" & Request("hidKaishi") & "',"
		xStr = xStr & "'" & Request("hidShuuryou") & "',"
		xStr = xStr & Request("radNinzu") & ","
		xStr = xStr & "'" & Session("LogonID") & "',"
		xStr = xStr & "'" & cfSetDateTime() & "')"
	else
	'更新
		xStr = "UPDATE M_ｼﾌﾄ基本 SET "
		xStr = xStr & "出力時間区分 = " & Request("selShutsuryokuTanni") & ","
		xStr = xStr & "分析時間単位 = " & Request("selBunsekiTanni") & ","
		xStr = xStr & "開始時間 = '" & Request("hidKaishi") & "',"
		xStr = xStr & "終了時間 = '" & Request("hidShuuryou") & "',"
		xStr = xStr & "必要人数区分 = " & Request("radNinzu") & ","
		xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")	
	end if
	
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	objRS.Close
	
	asDataTouroku_Shift = true

end function

function afDataTouroku_Syusei
'************************************************************************
'*  関数名　　: function afDataTouroku_Syusei() 
'*  版数　　　: 001
'*  機能概要　: データ更新(企業修正)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/10/15 Ver 1.0.0 版数を001とする  by 宮城
'************************************************************************
    Dim apintRecCont
    
    afDataTouroku_Syusei = false
    
on error resume next
	
	xStr = "SELECT 企業CD FROM M_企業修正 WHERE 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		xStr = "insert into M_企業修正 (企業CD,勤怠修正区分) values(" & Session("wk_ComCD") & "," & cint(request("radSyainkbn")) & ")"	
	else
		xStr = "update M_企業修正 set 勤怠修正区分 = " & cint(request("radSyainkbn")) & " where 企業CD = " & Session("wk_ComCD")
	end if
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	afDataTouroku_Syusei = true
	
end function

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
    Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	<script Language="JavaScript">
	<!--
	function CommandRedrawKoushinNG(){
		parent.fraCommand.location.href="command.asp?hidCommandPhase=1";}
	history.forward();
	-->
	</script>
	</head>
	<body onLoad="CommandRedrawKoushinNG();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
<script language="JavaScript">
<!--
function afChgBunsekiTanni()
{
    //分の入力制御
    if (frmKoushin.selBunsekiTanni.value == "0"){
        frmKoushin.selKaishiMM.disabled = true;
        frmKoushin.selKaishiMM.selectedIndex = 0;
        frmKoushin.hidKaishi.value = frmKoushin.selKaishiHH.value + ":00";
        frmKoushin.selShuuryouMM.disabled = true;
        frmKoushin.selShuuryouMM.selectedIndex = 0;
        frmKoushin.hidShuuryou.value = frmKoushin.selShuuryouHH.value + ":00";
    }else{
        frmKoushin.selShuuryouMM.disabled = false;
        frmKoushin.selKaishiMM.disabled = false;
    }
}
-->
</script>




