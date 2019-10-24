<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai_top.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/18 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
Dim agintError				'エラーCD
Dim agstrKigyoCd			'企業CD
Dim agstrTenpoCd			'店舗CD
Dim agstrTokuisakiCd		'得意先CD
Dim agstrHyojiTbl()			'表示用配列
Dim agstrShimebi			'請求締日(消込時使用)
Dim xTemp					'Temp変数
Dim i						'カウンタ
Dim j						'カウンタ

'メイン
call asMain
%>

<%	
Sub asMain()

	'null.aspを同時呼出するとエラーが起こる場合があるのでnull.aspを使用しない
	if Request("firstflg") = "1" then%>
		<HTML><HEAD>
		<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<LINK rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
		<SCRIPT Language="JavaScript">
		<!--
		history.forward();
		-->
		</SCRIPT></HEAD><BODY></BODY></HTML><%
		exit sub
	end if
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrKigyoCd = Session("wk_ComCD")					'企業CD
	agstrTenpoCd = Session("wk_BrcCD")
	agstrTokuisakiCd = Request("hidTokuisakiCd")
	agintError = 0										'エラーコード(初期化)
	
	select case Request("hidKensaku")
	case "0"
	'消込
		'表示データ取得
		if afGetData = false then 
			'エラー
			call asErrorHTML
			exit sub
		end if
		'HTML出力
		call asMakeHTML	
	case "1"
	'取消
		'表示データ取得
		if afGetData_Torikeshi = false then 
			if agintError <> 0 then
				'エラー
				call asErrorHTML
			end if
			exit sub
		end if
		'HTML出力
		call asMakeHTML_Torikeshi	
	end select
End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得(消込)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xTempTbl()

	afGetData = false

	'名称,入金方法の取得
	xStr = "SELECT 得意先名称,入金方法,締日 FROM M_得意先 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 得意先CD = " & agstrTokuisakiCd
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,true)	
	case SQL_SUCCESS
		
	case SQL_DATA_NONE
		agintError = 95
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select

	'得意先の締日が指定日付の時は入金日チェックをする
	if agstrHyojiTbl(2,0) <> "0" then
		'C_請求締Fから最新の締日を取得
		xStr = "SELECT Max(締日) FROM C_請求締F "
		xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
		xStr = xStr & "AND 得意先CD = " & agstrTokuisakiCd & " "
		select case cfMkArraySearchData(xStr,xTemp,xTempTbl,true)	
		case SQL_SUCCESS
			if Isnull(xTempTbl(0,0)) = false then
				agstrShimebi = xTempTbl(0,0)
			else
				agstrShimebi = "1000/00/00"
				err.clear
			end if
		case SQL_DATA_NONE
			agstrShimebi = "1000/00/00"
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		end select
	else
		agstrShimebi = "1000/00/00"
	end if

	afGetData = true
End function
%>

<%
function afGetData_Torikeshi()
'************************************************************************
'*  関数名　　: function afGetData_Torikeshi() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得(取消)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xTempTbl()
dim xTempTbl2()
dim xChkFlg
dim xCnt
dim xHonbuFlg
	
	xHonbuFlg = Request("hidHonbuFlg")	'店舗OR本部
	
	afGetData_Torikeshi = false

	'C_入金Fより取得
	xStr = "SELECT C_入金F.入金伝票番号,C_入金F.入金日,C_入金F.入金方法,Sum(C_入金F.入金額) - Avg(C_入金F.値引額) - Avg(C_入金F.振込手数料),"
	xStr = xStr & "C_入金F.値引額,C_入金F.振込手数料 "
	xStr = xStr & "FROM C_入金F "
	xStr = xStr & "WHERE C_入金F.請求番号 = 0 "
	xStr = xStr & "GROUP BY C_入金F.企業CD,C_入金F.店舗CD,C_入金F.得意先CD,C_入金F.入金伝票番号,"
	xStr = xStr & "C_入金F.入金日,C_入金F.入金方法,C_入金F.値引額,C_入金F.振込手数料 "
	xStr = xStr & "HAVING C_入金F.得意先CD = " & agstrTokuisakiCd & " "
	xStr = xStr & "AND C_入金F.企業CD = " & agstrKigyoCd & " "
	if xHonbuFlg = "0" then
		xStr = xStr & "AND C_入金F.店舗CD = " & agstrTenpoCd & " "
	end if
	xTemp = Request("hidNyukinbi")
	if xTemp <> "" then
		xStr = xStr & "AND C_入金F.入金日 = '" & xTemp & "' "
	end if
	xTemp = Request("txtDenpyoNo")
	if xTemp <> "" then
		xStr = xStr & "AND C_入金F.入金伝票番号 = " & xTemp & " "
	end if
	xTemp = Request("hidNyukinHouhou")
	if xTemp <> "" then
		xStr = xStr & "AND C_入金F.入金方法 = " & xTemp & " "
	end if
	xStr = xStr & "ORDER BY C_入金F.入金伝票番号"
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,true)	
	case SQL_SUCCESS
		
	case SQL_DATA_NONE
		call asKoushinHTML(99)
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select

	afGetData_Torikeshi = true
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成(消込)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xTempTbl()
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//曜日名取得
function csGetDayname(){
<% csGetDayname "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay","WeekName" %>
}
//下フレームに移動前チェック
function ChkGotoMeisai(){
var xNowDate=<%=left(cfSetDatetime(),4) & mid(cfSetDatetime(),6,2) & mid(cfSetDatetime(),9,2)%>;
var xShimebi=<%=left(agstrShimebi,4) & mid(agstrShimebi,6,2) & right(agstrShimebi,2)%>;
var xShimebiMsg='<%=left(agstrShimebi,4) & "年" & mid(agstrShimebi,6,2) & "月" & right(agstrShimebi,2) & "日"%>';

<% csChkDate "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay" %>
	if (eval(xNowDate) < eval(frmKoushin.selYear.value + frmKoushin.selMonth.value + frmKoushin.selDay.value)){
		alert("本日以降の日付は入力できません");
		frmKoushin.selYear.focus();
		return false;}
	if (eval(xShimebi) >= eval(frmKoushin.selYear.value + frmKoushin.selMonth.value + frmKoushin.selDay.value)){
		alert("最終締日" + xShimebiMsg + "以前は入力できません");
		frmKoushin.selYear.focus();
		return false;}
	//入金額
	if (frmKoushin.txtNyukingaku.value == ''){frmKoushin.txtNyukingaku.value = 0;}
	csFuncToHankaku(frmKoushin.txtNyukingaku);
	frmKoushin.hidNyukingaku.value = frmKoushin.txtNyukingaku.value;
	while(frmKoushin.hidNyukingaku.value.search("[,]")!=-1){
		frmKoushin.hidNyukingaku.value=frmKoushin.hidNyukingaku.value.replace(",", "");}
	if (cfIsNumeric(frmKoushin.hidNyukingaku,frmKoushin.txtNyukingaku)==false){return false;}
	//値引額
	if (frmKoushin.txtNebikigaku.value == ''){frmKoushin.txtNebikigaku.value = 0;}
	csFuncToHankaku(frmKoushin.txtNebikigaku);
	frmKoushin.hidNebikigaku.value = frmKoushin.txtNebikigaku.value;
	while(frmKoushin.hidNebikigaku.value.search("[,]")!=-1){
		frmKoushin.hidNebikigaku.value=frmKoushin.hidNebikigaku.value.replace(",", "");}
	if (cfIsNumeric(frmKoushin.hidNebikigaku,frmKoushin.txtNebikigaku)==false){return false;}
	//振込手数料
	if (frmKoushin.txtFurikomiTesuryo.value == ''){frmKoushin.txtFurikomiTesuryo.value = 0;}
	csFuncToHankaku(frmKoushin.txtFurikomiTesuryo);
	frmKoushin.hidFurikomiTesuryo.value = frmKoushin.txtFurikomiTesuryo.value;
	while(frmKoushin.hidFurikomiTesuryo.value.search("[,]")!=-1){
		frmKoushin.hidFurikomiTesuryo.value=frmKoushin.hidFurikomiTesuryo.value.replace(",", "");}
	if (cfIsNumeric(frmKoushin.hidFurikomiTesuryo,frmKoushin.txtFurikomiTesuryo)==false){return false;}
	parent.fraMeisai.xGokei = eval(frmKoushin.hidNyukingaku.value) + eval(frmKoushin.hidNebikigaku.value) + eval(frmKoushin.hidFurikomiTesuryo.value);
	if (parent.fraMeisai.xGokei == 0){
		alert("入金額合計が0円は登録できません");frmKoushin.txtNyukingaku.focus();return false;}
	return true;
}
//下フレームに移動
function GotoMeisai(){
	parent.fraMeisai.frmKoushin.hidNyukinbi.value = frmKoushin.selYear.value + '/' + frmKoushin.selMonth.value + '/' + frmKoushin.selDay.value;
	parent.fraMeisai.frmKoushin.hidNyukinhouhou.value = frmKoushin.hidNyukinHouhou.value;
	parent.fraMeisai.frmKoushin.hidNyukingaku.value = frmKoushin.hidNyukingaku.value;
	parent.fraMeisai.frmKoushin.hidNebikigaku.value = frmKoushin.hidNebikigaku.value;
	parent.fraMeisai.frmKoushin.hidFurikomitesuryo.value = frmKoushin.hidFurikomiTesuryo.value;
	frmKoushin.selYear.disabled = true;
	frmKoushin.selMonth.disabled = true;
	frmKoushin.selDay.disabled = true;
	frmKoushin.hidNyukinHouhou.disabled = true;
	frmKoushin.txtFurikomiTesuryo.disabled = true;
	frmKoushin.txtNebikigaku.disabled = true;
	frmKoushin.txtNyukingaku.disabled = true;
	frmKoushin.btnKeshikomi.disabled = true;
	tdColor1.style.backgroundColor = 'DarkGray';tdColor2.style.backgroundColor = 'DarkGray';
	tdColor3.style.backgroundColor = 'DarkGray';tdColor4.style.backgroundColor = 'DarkGray';
	tdColor5.style.backgroundColor = 'DarkGray';tdColor6.style.backgroundColor = 'DarkGray';
	tdColor7.style.backgroundColor = 'DarkGray';
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
	parent.fraMeisai.txtOK();
}
//下フレームからのキャンセル
function CancelBack(){
	frmKoushin.selYear.disabled = false;
	frmKoushin.selMonth.disabled = false;
	frmKoushin.selDay.disabled = false;
	frmKoushin.hidNyukinHouhou.disabled = false;
	frmKoushin.txtFurikomiTesuryo.disabled = false;
	frmKoushin.txtNebikigaku.disabled = false;
	frmKoushin.txtNyukingaku.disabled = false;
	frmKoushin.btnKeshikomi.disabled = false;
	tdColor1.style.backgroundColor = '<% = GC_TABLE_TITLE %>';tdColor2.style.backgroundColor = '<% = GC_TABLE_TITLE %>';
	tdColor3.style.backgroundColor = '<% = GC_TABLE_TITLE %>';tdColor4.style.backgroundColor = '<% = GC_TABLE_TITLE %>';
	tdColor5.style.backgroundColor = '<% = GC_TABLE_TITLE %>';tdColor6.style.backgroundColor = '<% = GC_TABLE_TITLE %>';
	tdColor7.style.backgroundColor = '<% = GC_TABLE_TITLE %>';
	parent.fraCommand.location.href="command.asp?hidCommandPhase=0";
}
function ChkKingaku(txtBox){
	var xValue=txtBox.value;
	var xFugou="";
	var xDotChk=0;
	
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	if (xValue==""){return true;}
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && txtBox.value!=""){
		xValue = "0";
	}
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	if (xValue.charAt(xValue.length - 1)=="."){
		xValue = xValue.slice(0,eval(xValue.length) - 1);
	}
	if (xValue.search("[.]")!=-1){
		return false;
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
	if (xValue.length > 9){
			return false;
	}
	if (xFugou=="-"){
		txtBox.value = xFugou + xValue;
	}else{
		txtBox.value = xValue;
	}
	cfFormatNumber(txtBox,9,0,1,true)	
}

//数値チェック
function cfIsNumeric(txtBox,FocusBox)
{
	var xValue=txtBox.value;
	var xFugou="";
	var xDotChk=0;
	
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && txtBox.value!=""){
		xValue = "0";
	}
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	if (xValue.charAt(xValue.length - 1)=="."){
		xValue = xValue.slice(0,eval(xValue.length) - 1);
	}
	if (xValue.search("[.]")!=-1){
		alert("小数は入力できません");
		if(FocusBox.disabled == false){
			FocusBox.focus();
		}
		return false;
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			alert("正しい数値を入力してください");
			if(FocusBox.disabled == false){
				FocusBox.focus();
			}
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			alert("正しい数値を入力してください");
			if(FocusBox.disabled == false){
				FocusBox.focus();
			}
			return false;
		}
	}
	if (xValue.length > 9){
		alert("入力可能桁数を超えています");
			if(FocusBox.disabled == false){
				FocusBox.focus();
			}
			return false;
	}
	if (xFugou=="-"){
		txtBox.value = xFugou + xValue;
	}else{
		txtBox.value = xValue;
	}
	return true;
}
<% call csFuncToHankaku %>
-->
</script>
<%cfFormatNumber()%>
</head>
<body onLoad="frmKensaku_meisai.submit();csGetDayname();frmKoushin.txtNyukingaku.focus();frmKoushin.selYear.focus();">
<table  HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr align="center"><td align="center" width="620px">
<form action="meisai.asp" method="post" name="frmKensaku_meisai" target="fraMeisai">
<input type="hidden" name="hidTokuisakiCd" value="<%=agstrTokuisakiCd%>">
<input type="hidden" name="hidPhase" value="<%=Request("hidPhase")%>">
<input type="hidden" name="hidHonbuFlg" value="<%=Request("hidHonbuFlg")%>"></form>
<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GC_TABLE_BORDERCOLOR %>" 
bordercolordark="<% = GC_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GC_TABLE_BORDERCOLORLIGHT %>">
<tr height="23px">
	<td id="tdColor6" bgcolor="<% = GC_TABLE_TITLE %>" width="85px" nowrap>
	<font color="white">入金伝票番号</font></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" width="240px" nowrap colspan=3>
	********</td>
	<td id="tdColor7" bgcolor="<% = GC_TABLE_TITLE %>" width="80px" nowrap>
	<font color="white">得意先名</font></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" width="200px" nowrap>
	<%=agstrHyojiTbl(0,0)%></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap width="70px" rowspan=3 valign=middle>
	<INPUT type="button" value="消込" name="btnKeshikomi" style="HEIGHT: 23px; WIDTH: 70px" 
	onclick="if(ChkGotoMeisai()){GotoMeisai();}" disabled></td>
</tr><tr height="23px">
	<td id="tdColor1" bgcolor="<% = GC_TABLE_TITLE %>" nowrap>
	<font color="white">入金日</font></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap align="left" colspan=3>
	<select name="selYear" style="WIDTH: 50px" onchange="csGetDayname();">
	<option value="<% = cint(left(cfSetDatetime(),4))-2 %>"><% = cint(left(cfSetDatetime(),4))-2 %></option>
	<option value="<% = cint(left(cfSetDatetime(),4))-1 %>"><% = cint(left(cfSetDatetime(),4))-1 %></option>
	<option selected value="<% = cint(left(cfSetDatetime(),4)) %>"><% = cint(left(cfSetDatetime(),4)) %></option>
	</select>年
	<select name="selMonth" style="WIDTH: 40px" onchange="csGetDayname();">
	<%for i=1 to 12
	if cint(i) = cint(mid(cfSetDatetime(),6,2)) then%>
			<option selected value="<% = right("0" & i,2) %>"><% = i %></option>
		<%else%>
			<option value="<% = right("0" & i,2) %>"><% = i %></option>
		<%end if
	next%></select>月
	<select name="selDay" style="WIDTH: 40px" onchange="csGetDayname();">
	<%for i=1 to 31
		if cint(i) = cint(mid(cfSetDatetime(),9,2)) then%>
			<option selected value="<% = right("0" & i,2) %>"><% = i %></option>
		<%else%>
			<option value="<% = right("0" & i,2) %>"><% = i %></option>
		<%end if
	next%></select>日<font id="WeekName"></font></td>
	<td id="tdColor2" bgcolor="<% = GC_TABLE_TITLE %>" nowrap>
	<font color="white">入金方法</font></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap>
	<select name="hidNyukinHouhou" style="WIDTH: 80px"><%
	redim xTempTbl(4)
	if agstrHyojiTbl(1,0) <> "" then
		xTempTbl(cint(agstrHyojiTbl(1,0))) = "selected"
	else
		xTempTbl(0) = "selected"
	end if%>
	<option value="0" <%=xTempTbl(0)%>>振込</option>
	<option value="1" <%=xTempTbl(1)%>>現金</option>
	<option value="2" <%=xTempTbl(2)%>>小切手</option>
	<option value="3" <%=xTempTbl(3)%>>手形</option>
	<option value="4" <%=xTempTbl(4)%>>相殺</option>
	</select></td>
</tr><tr>
	<td id="tdColor3" bgcolor="<% = GC_TABLE_TITLE %>" nowrap>
	<font color="white">入金額</font></td>	
	<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap>
	<INPUT type=text name="txtNyukingaku" style="WIDTH:85px;text-align:right" maxlength=11
	onchange="ChkKingaku(frmKoushin.txtNyukingaku);"></td>
	<td id="tdColor4" bgcolor="<% = GC_TABLE_TITLE %>" nowrap width="55px">
	<font color="white">値引額</font></td>	
	<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap>
	<INPUT type=text name="txtNebikigaku" style="WIDTH:85px;text-align:right" maxlength=11
	onchange="ChkKingaku(frmKoushin.txtNebikigaku)"></td>
	<td id="tdColor5" bgcolor="<% = GC_TABLE_TITLE %>" nowrap>
	<font color="white">振込手数料</font></td>	
	<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap>
	<INPUT type=text name="txtFurikomiTesuryo" style="WIDTH:85px;text-align:right" maxlength=11
	onchange="ChkKingaku(frmKoushin.txtFurikomiTesuryo)"></td>
</tr></table>
</tr></table>
<input type="hidden" name="hidTokuisakiCd" value="<% = agstrTokuisakiCd %>">
<input type="hidden" name="hidNyukingaku">
<input type="hidden" name="hidNebikigaku">
<input type="hidden" name="hidFurikomiTesuryo">	
</form>
</body></html>
<%
End Sub
%>

<%
Sub asMakeHTML_Torikeshi()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_Torikeshi() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成(取消)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xTempTbl()
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
var i;
var xDenpyoTbl = new Array();
var xDateTbl = new Array();
<%for i=0 to ubound(agstrHyojiTbl,2)%>
xDenpyoTbl[<%=i%>] = '<%=agstrHyojiTbl(0,i)%>';
xDateTbl[<%=i%>] = '<%=agstrHyojiTbl(1,i)%>';
<%next%>
//ラジオボタン
function ChgRadio(xRadioIdx){
	for (i=0; i<=<%=ubound(agstrHyojiTbl,2)%>; i++){
		frmKoushin.elements['radGyo' + i].checked = false;}
	frmKoushin.elements['radGyo' + xRadioIdx].checked = true;
	frmKoushin.hidNyukinDenpyo.value = xDenpyoTbl[xRadioIdx];
	frmKoushin.hidNyukinbi.value = xDateTbl[xRadioIdx];
	frmKoushin.submit();
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp"
	parent.fraMeisai.location.href="../null.asp";
}
-->
</script>
</head>
<body onLoad="CommandRedrawNone();">
<table  HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr align="center"><td align="center" width="620px">

<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GC_TABLE_BORDERCOLOR %>" 
bordercolordark="<% = GC_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GC_TABLE_BORDERCOLORLIGHT %>">
<tr height="23px"  align="center">
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="20px" nowrap>
	　</td>
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="90px" nowrap>
	<font color="white">入金伝票番号</font></td>
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="200px" nowrap>
	<font color="white">得意先名</font></td>
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="80px" nowrap>
	<font color="white">入金日</font></td>
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="60px" nowrap>
	<font color="white">入金方法</font></td>
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="80px" nowrap>
	<font color="white">入金額</font></td>
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="80px" nowrap>
	<font color="white">値引額</font></td>
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="80px" nowrap>
	<font color="white">振込手数料</font></td>
</tr><%
for i=0 to ubound(agstrHyojiTbl,2)%>
	<tr height="23px">
		<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap align="center">
		<INPUT type="radio" name=radGyo<%=i%> onClick="ChgRadio(<%=i%>)"></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap align="right">
		<%=agstrHyojiTbl(0,i)%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap>
		<%=Request("hidTokuisakiNm")%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap align="center">
		<%=agstrHyojiTbl(1,i)%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap><%
		select case agstrHyojiTbl(2,i)
		case "0"
			xTemp = "振込"
		case "1"
			xTemp = "現金"
		case "2"
			xTemp = "小切手"
		case "3"
			xTemp = "手形"
		case "4"
			xTemp = "相殺"
		end select%>
		<%=xTemp%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap align="right">
		<%=afChgKingaku(agstrHyojiTbl(3,i))%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap align="right">
		<%=afChgKingaku(agstrHyojiTbl(4,i))%></td>
		<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap align="right">
		<%=afChgKingaku(agstrHyojiTbl(5,i))%></td>
	</tr><%
next%>
</table>
</td></tr></table>
<input type="hidden" name="hidPhase" value="4">
<input type="hidden" name="hidTokuisakiCd" value="<% = agstrTokuisakiCd %>">
<input type="hidden" name="hidNyukinDenpyo">
<input type="hidden" name="hidNyukinbi">
</form>
</body></html>
<%
End Sub
%>

<%
Sub asKoushinHTML(apintErr)
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新不可HTML文作成
'*  引数　　　: apintErr HTML選択コード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraMeisai.location.href="meisai.asp?hidPhase=5";
}
-->
</script>
</head>
<%
select case apintErr 
case 99
'表示データ無し
%>
	<body onLoad="CommandRedrawNone();">
	</body>
	</html>
<%
end select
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
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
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

<%
function afChgKingaku(xNum)
'************************************************************************
'*  関数名　　: function afChgKingaku() 
'*  版数　　　: 001
'*  機能概要　: 金額表示文字列に変換(カンマをつける)
'*  引数　　　: 数値
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/10/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim xInt
dim xCnt
dim xMinus
dim Result
	
	'マイナスチェック
	if left(xNum,1) = "-" then
		xMinus = "-"
		xNum = right(xNum,len(xNum)-1)
	else
		xMinus = ""
	end if
	xCnt = 0
	for xInt=len(xNum) to 1 step -1
		Result = mid(xNum,xInt,1) & Result
		xCnt = xCnt + 1
		if xInt <> 1 and xCnt mod 3 = 0 then
			Result = "," & Result
		end if
	next
	afChgKingaku = xMinus & Result
end function
%>