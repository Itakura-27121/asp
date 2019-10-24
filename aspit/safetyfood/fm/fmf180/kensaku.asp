<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　: kensaku.asp
'*  版数　　　　: 002
'*  機能概要　　: 検索画面表示
'*  備考　　　　:
'*  更新履歴　　: 2010/10/14 Ver 001 新規作成  by 神田
'*              : 2014/06/27 Ver 002 カレンダー追加  by 樋野
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css"/>
<link rel="StyleSheet" type="text/css" href="../../common/calender.css"/>
<script src="../../../food/common/javascript/jquery.js"></script>
<script src="../../../safetyfood/common/calender.js"></script>

<%
Dim apstrSysDate            'ｼｽﾃﾑ日付
Dim apstrShiireData()		'仕入先ﾏｽﾀﾃﾞｰﾀ
Dim aplngShiireCnt			'仕入先ﾃﾞｰﾀ総数
Dim aplngKigyoCd			'引継企業ｺｰﾄﾞ	
			
	'ﾒｲﾝ
	Call Main()

Sub Main()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'DB接続
	If Not cfConnectDatabase Then 
		Call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(kensaku.asp)" & err.Description, "Error","fmf180")
		Exit Sub
	End If
    
	'引継情報を変数に格納
	aplngKigyoCd = Session("wk_ComCD")
	apstrSysDate=cfSetDatetime

	'仕入先情報を検索し、ﾃﾞｰﾀを配列に格納
	If afGetShiireM() = False Then Exit Sub
	
	Call asEditHTML
	
	'javascript書出
	Call asJavascript()
	
	'DB接続解除
	Call cfCloseDatabase

End Sub
%>

<%
Function afGetShiireM()
'************************************************************************
'*  関数名　　: Sub afGetShiireM() 
'*  版数　　　: 001
'*  機能概要　: 仕入先名を取得
'*  引数　　　: True:取得成功　False:取得失敗
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'************************************************************************
Dim xSql

	afGetShiireM = false

	'SQL作成
	xSql = ""
	xSql = xSql & " SELECT 仕入先CD, 仕入先略称"
	xSql = xSql & " FROM M_企業仕入先"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd

	'検索ﾃﾞｰﾀの取得
	Select Case cfMkArraySearchData(xSql,aplngShiireCnt,apstrShiireData,False)
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		Call asErr_HTML(1)
		Exit Function
	Case SQL_NG
	'Dbｴﾗｰ時処理
		Call csOutputLogTxt(err.number, "afGetShiireM(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf180")
		Call asErr_HTML(99)
		Exit Function
	End Select

	afGetShiireM = true

End Function	
%>

<%
Sub asEditHTML
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 002
'*  機能概要　: 検索ﾃﾞｰﾀ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'*            : 2014/06/27 Ver 002 カレンダー追加  by 樋野
'************************************************************************
Dim xIdx
Dim xYear_First			  'セレクトボックス・年最小値
Dim xYear_Last			  'セレクトボックス・年最大値
Dim xDate_Default

xYear_First = DatePart("yyyy",dateadd("yyyy",-1,Date()))	'システム年 - 1年
xYear_Last  = DatePart("yyyy",dateadd("yyyy", 1,Date()))	'システム年   1年
xDate_Default = "9999/99/99"

%>


<body onload="asSetKensu();" onunload="ajShiireSubWinChk();">
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>
<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
<center>
	<table class="tblTitle" cellspacing="1" cellpadding="2" border="1">
<%	'検索結果表示件数%>
		<tr height="25px">
			<td nowrap width="100px" class="tdHead font01">
				表示件数
			</td>
			<td nowrap width="200px" class="tdData">
				<select name="selKensu">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
				</select>件
			</td>
			<td nowrap class="tdData" align="center">
				<input type="button" value="入力リセット" style="width: 90px" onclick="reset();asSetKensu();ajShiireSubWinChk();" id=button1 name=button1>
			</td>
		</tr>
	<%	'仕入先名%>
		<tr height="25px" id="idKigyoCd">		
			<td nowrap  class="tdHead">
				<font color="white">仕入先名</font>
			</td>
			<td class="tdData" width="345px">
				<select name="selShiire" style="width:100%" multiple size="3">
					<option selected value="NOSELECT">選択無し</option>
					<%For xIdx=0 To aplngShiireCnt-1%>
					<option value="<%=apstrShiireData(0,xIdx)%>"><%=apstrShiireData(1,xIdx)%></option>
					<%Next%>
				</select>
			</td>
			<td nowrap class="tdData" align="center">                            
				<input type="button" value="仕入先検索" style="width: 90px" id="search" name="resSearch" onclick="ajShiireSubWinChk();asjOpenSiireSubWin('frmSearch.selShiire');">
			</td>
		</tr>
	<%	'企業食材ｺｰﾄﾞ%>		
		<tr height="25px">
			<td nowrap class="tdHead font01">
				企業食材コード
			</td>
			<td nowrap class="tdData" colspan="2">
				<input type="text" name="txtShokuzaiCdFrom" style="width:100px; text-align:right; ime-mode:disabled;" maxlength="13">　～　
				<input type="text" name="txtShokuzaiCdTo" style="width:100px; text-align:right; ime-mode:disabled;" maxlength="13">
			</td>
		</tr>
	<%	'企業食材名称%>
		<tr height="25px">
			<td nowrap  class="tdHead font01">
				企業食材名称
			</td>
			<td nowrap class="tdData" colspan="2">
				＊<input type="TEXT" name="txtShokuzaiNm" style="width:350px; text-align:left" maxlength="50">＊
			</td>
		</tr>
	<%	'食材更新%>
		<tr height="25px">
		   	<td nowrap class="tdHead font01">
				食材更新
			</td>
			<td nowrap class="tdData" colspan="2">	
			<span class ="left">
				<select size="1" name="selDateY" id="selDateY" style="WIDTH:55px" onChange="afGetYoubi();">
					<option value="99" selected>  </option>
			        <%For xIdx = datepart("yyyy",apstrSysDate)-1 To datepart("yyyy",apstrSysDate)+1%>
				        <%If ( xIdx = datepart("yyyy",apstrSysDate)) Then%>
					        <option value="<%=xIdx%>"><%=xIdx%></option>
				        <%Else%>
					        <option value="<%=xIdx%>"><%=xIdx%></option>
				        <%End If%>		
			        <%Next%>
				</select>年 
				<select size="1" name="selDateM" id="selDateM" style="WIDTH:40px" onChange="afGetYoubi();">
					<option value="99" selected>  </option>
			        <%For xIdx = 1 To 12%>
				        <%If (xIdx = datepart("m",apstrSysDate) ) Then%>
					        <option value="<%=xIdx%>"><%=xIdx%></option>
				        <%Else%>
					        <option value="<%=xIdx%>"><%=xIdx%></option>
				        <%End If%>		
			        <%Next%>
				</select>月 	
				<select size="1" name="selDateD" id="selDateD" style="WIDTH:40px" onChange="afGetYoubi();">
					<option value="99" selected>  </option>
			        <%For xIdx = 1 To 31%>
				        <%If (xIdx = datepart("d",apstrSysDate) ) Then%>
					        <option value="<%=xIdx%>"><%=xIdx%></option>
				        <%Else%>
					        <option value="<%=xIdx%>"><%=xIdx%></option>
				        <%End If%>		
			        <%Next%>
			    </select>
	 	        日
	 	        <font id="selDateWeekDay"></font>
	 	        以降	 	        
			    <img src="../images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
			     onclick="cfSetCalender('selDateY','selDateM','selDateD','食材更新日', null, afGetYoubi, '<%= xYear_First %>', '<%= xYear_Last %>', 20, 100); csSetCloseCalender();" />	 	        
            </span>
            	<input type="button" class="right" value="指定無し" style="cursor: pointer;" id="btnKikanNoSelect" onclick="asClearKousinbi();" />
			</td>
		</tr>
	<%	'関連商品有無%>
		<tr height="25px">
			<td nowrap class="tdHead font01">
				関連商品有無
			</td>
			<td nowrap class="tdData" colspan="2">
				<input type="radio" name="rdoFdbumu" value="9" checked>全て
				<input type="radio" name="rdoFdbumu" value="0">無
				<input type="radio" name="rdoFdbumu" value="1">有
			</td>
		</tr>
		
		<%'関連削除時 meisai.aspから渡ってくる値%>
		<input type="hidden" name="hidUpFlg"><%'%>
		<input type="hidden" name="hidBeforeID"><%'WK前回SESSIONID%>
		<input type="hidden" name="hidBeforeDate"><%'WK前回作成日時%>
		<input type="hidden" name="hidDelGShokuCd"><%'削除業者食材CD%>
		<input type="hidden" name="hidDelGyoshaCd"><%'削除業者CD%>
		<input type="hidden" name="hidDelKigyoCd"><%'削除企業CD%>
		<input type="hidden" name="hidDelFDBFLG"><%'削除FDBFLG%>
		
	</table>
</center>
</form>
</body>
</html>
<%
End sub
%>

<%
Sub asErr_HTML(xErrCd)
'************************************************************************
'*  関数名　　: Sub asErr_HTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	    function GotoError() {
	        top.location.href = "error.asp?errCd=<% = xErrCd %>"
	    }
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
Sub asJavascript()
'************************************************************************
'*  関数名　　: Sub asJavascript() 
'*  版数　　　: 002
'*  機能概要　: JavaScript関数呼び出し
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'*            : 2014/06/27 Ver 002 カレンダー追加  by 樋野
'************************************************************************
	
	Call csGetCookie
	Call csSetCookie


%>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//表示件数セット
function asSetDispCnt()
{
	csSetCookie("DefaultKensu",frmSearch.selKensu.value);
}

//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu==""){
		apintKensu=10;
		}		
	frmSearch.selKensu.value=apintKensu;
}

//検索実行前、入力チェック
function afjNyuryokuChk(){

	//企業食材コード
	if (frmSearch.txtShokuzaiCdFrom.value != ''){
	    csFuncChkSQL(frmSearch.txtShokuzaiCdFrom);
		if (csFuncChkSyokuzaiCd(frmSearch.txtShokuzaiCdFrom,'企業食材コード',true)==false){return false;}
		if (csFuncChkLength(frmSearch.txtShokuzaiCdFrom,13)==false){return false;}
	}
	
	if (frmSearch.txtShokuzaiCdTo.value != ''){
		csFuncChkSQL(frmSearch.txtShokuzaiCdTo);
		if (csFuncChkSyokuzaiCd(frmSearch.txtShokuzaiCdTo,'企業食材コード',true)==false){return false;}
		if (csFuncChkLength(frmSearch.txtShokuzaiCdTo,13)==false){return false;}
	}
	if (frmSearch.txtShokuzaiCdFrom.value != '' && frmSearch.txtShokuzaiCdTo.value != ''){
		if (frmSearch.txtShokuzaiCdFrom.value > frmSearch.txtShokuzaiCdTo.value){
			alert("企業食材コードの範囲指定が誤っています");
			return false;
		}
	}

    //仕入先
	if (frmSearch.selShiire.value == '' ){		
		alert("仕入先が選択されていません");
		return false;		
	}
	
	//企業食材名称
	if (frmSearch.txtShokuzaiNm.value != ''){
		csFuncChkSQL(frmSearch.txtShokuzaiNm);
		//cfReplaceFunc(frmSearch.txtShokuzaiNm);
		if (csFuncChkLength(frmSearch.txtShokuzaiNm,50)==false){return false};
	}
		
	//企業食材更新
	if ((frmSearch.selDateY.value == "99" && frmSearch.selDateM.value == "99" && frmSearch.selDateD.value == "99")==false){
		<%csChkDate "frmSearch.selDateY","frmSearch.selDateM","frmSearch.selDateD"%>
    }	
	return true;
}

function cfReplaceFunc(txtBox)
{
	var xValue=txtBox.value;
	//&  →  ＆
	while(xValue.search("[&]")!=-1){
		xValue=xValue.replace("&", "＆");
	}

	txtBox.value = xValue;
	return true;
}

<%
	Call csFuncChkSQL 
	Call csFuncChkLength
	Call csFuncChkSyokuzaiCd
%>

var subWin
//仕入先検索ｻﾌﾞｳｨﾝﾄﾞｳを開く
function asjOpenSiireSubWin(apstrSiire,apstrTenpoCd){

	var url
	var option
	
	url = '../../subwin/siiremulti/siiremulti_search.asp?selSiire=' + apstrSiire + '&cgintTenpoCd=' + apstrTenpoCd;

	option = 'width=350,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	option = option + 'left=0,top=0'

	subWin = window.open(url,'subWindow',option)

}

//仕入先検索ｻﾌﾞｳｨﾝﾄﾞｳを閉じる
function ajShiireSubWinChk()
{
	if (subWin==null){
		return true;	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();}
}

function asClearKousinbi(){
    //日付をクリア
    frmSearch.selDateY.value = "99"
    frmSearch.selDateM.value = "99"
    frmSearch.selDateD.value = "99"
	$("#selDateWeekDay").text("");	
}

//曜日取得関数
function afGetYoubi(){ 
    if (frmSearch.selDateY.value !="99" && frmSearch.selDateM.value !="99" && frmSearch.selDateD.value != "99"){
	    <% csGetDayname "frmSearch.selDateY", "frmSearch.selDateM", "frmSearch.selDateD","selDateWeekDay" %>
    }else{
        $("#selDateWeekDay").text("");	
    }
}

function cfSetCalender(vSelYear,vSelMonth,vSelDate,vTitle,vDefaultDate,vCallBackFnc,vStartDate,vEndDate,vTop,vLeft)
/************************************************************************
  関数名    : function cfSetCalender()
  版数      : 001
  機能概要  : カレンダーの初期値を設定
  引数      : vSelYear     : 出力するセレクトボックスID名(年)
            : vSelMonth    : 出力するセレクトボックスID名(月)
            : vSelDate     : 出力するセレクトボックスID名(日)
            : vTitle       : タイトル名(項目名)
            : vDefaultDate : 初期値の日付(yyyy/mm/dd形式で表記すること)
                             入力されてない場合はシステム日付が初期値。
            : vCallBackFnc : 日付選択時に実行する関数
            : vStartDate   : 指定範囲日付(始まりの年)
            : vEndDate     : 指定範囲日付(終わりの年)
  戻り値    : 無し
  備考      :
  更新履歴  : 2014/06/24 Ver001 新規作成 by 樋野
'************************************************************************/
{
	//コールバック関数セット
	agCallBackFunc = vCallBackFnc

	//出力セレクトボックス設定
	agIdSelYear  = vSelYear
	agIdSelMonth = vSelMonth
	agIdSelDate  = vSelDate
	
	//ポジションセット
	agTopPosition  = 0;
	agLeftPosition = 0;
	if (vTop){
		agTopPosition = vTop
	}
	if (vLeft){
		agLeftPosition = vLeft
	}

	//値の初期化
	agCloseCallBackFnc = null;
	agStartFullDate = null;
	agStartYear = null;
	agStartMonth= null;
	agStartDate = null;
	agEndFullDate = null;
	agEndYear   = null;
	agEndMonth  = null;
	agEndDate   = null;

	//指定範囲日付のセット
	if (vStartDate){
		agStartFullDate = new Date(vStartDate,0,1)
		agStartDate  = agStartFullDate.getDate()
		agStartMonth = agStartFullDate.getMonth() + 1
		agStartYear  = agStartFullDate.getFullYear()
	}
	if (vEndDate){
		var jNextYear  = parseInt(vEndDate,10) + 1
		agEndFullDate = new Date(jNextYear,0,0)
		agEndDate  = agEndFullDate.getDate()
		agEndMonth = agEndFullDate.getMonth() + 1
		agEndYear  = agEndFullDate.getFullYear()
	}

	//初期日付の設定
	agnowyear  = $("#" + agIdSelYear).val()
	agnowmonth = $("#" + agIdSelMonth).val()
	agnowdate  = $("#" + agIdSelDate).val()

	agNullErrFlg = true;
	if (parseInt(agnowyear,10) != 0 && parseInt(agnowmonth,10) != 0 && parseInt(agnowdate,10) != 0){
		agnow = new Date(agnowyear,agnowmonth-1,agnowdate)
		//日付妥当性ﾁｪｯｸ
		agSpanErrFlg = true;
		var jChkFlg = true
		if (agnowmonth-1 != agnow.getMonth()){jChkFlg = false}
		if (jChkFlg == true){
			//selectbox入力値
			agnowdate  = agnow.getDate()
			agnowmonth = agnow.getMonth() + 1
			agnowyear  = agnow.getFullYear()
			if (agStartFullDate){
				if (agnow < agStartFullDate){
					//指定範囲日付外の場合、システム日付
					agnow    = new Date()
					agnowdate  = agnow.getDate()
					agnowmonth = agnow.getMonth() + 1
					agnowyear  = agnow.getFullYear()
					agSpanErrFlg = false;
				}
			}
			if (agEndFullDate){
				if (agEndFullDate < agnow){
					//指定範囲日付外の場合、システム日付
					agnow    = new Date()
					agnowdate  = agnow.getDate()
					agnowmonth = agnow.getMonth() + 1
					agnowyear  = agnow.getFullYear()
					agSpanErrFlg = false;
				}
			}
		}else{
			//日付が妥当でない場合、システム日付
			agNullErrFlg = false;
			agnow    = new Date()
			agnowdate  = agnow.getDate()
			agnowmonth = agnow.getMonth() + 1
			agnowyear  = agnow.getFullYear()
		}
	}else{
	agNullErrFlg = false;
		if (vDefaultDate){
			var array = vDefaultDate.split('/')
			agnowyear  = array[0]
			agnowmonth = array[1]
			agnowdate  = array[2]
			agnow    = new Date(agnowyear,agnowmonth-1,agnowdate)
			agnowdate  = agnow.getDate()
			agnowmonth = agnow.getMonth() + 1
			agnowyear  = agnow.getFullYear()
		}else{
			agnow    = new Date()
			agnowdate  = agnow.getDate()
			agnowmonth = agnow.getMonth() + 1
			agnowyear  = agnow.getFullYear()
		}
	}

	//Title名の設定
	agTitle = vTitle

	//CalenderHtmlの作成
	cfCalender();

}

function cfCalender()
/************************************************************************
  関数名    : function cfCalender()
  版数      : 001
  機能概要  : カレンダーを表示する
  引数      : 無し
  戻り値    : 無し
  備考      :
  更新履歴  : 2014/06/24 Ver001 新規作成 by 樋野
'************************************************************************/
{
var jIdx
var jDateIdx
var jEndFlg

var html
var firstdate = new Date(agnowyear, agnowmonth-1, 1);
var firstday = firstdate.getDay();
var lastdate = new Date(agnowyear, agnowmonth, 0);
var lastdate = lastdate.getDate()

	//祝日を取得
	asjHoliday(agnowyear,agnowmonth);

// カレンダー構築用HTML
	html = '';
	html += '<center>'
	html += '<table width="95%" height="100%" border="0" align="center" cellpadding="0" cellspacint="0">'

	//** CloseButton ***
	html += '<tr>'
	html += '<td align="center">'
	html += '  <table width="100%">'
	html += '  <tr>'
	html += '  <td nowrap align="left">'
	html += '    <table height="100%"><tr><td class="titleBgColor">'
	html += '    &nbsp;&nbsp;' + agTitle + '&nbsp;&nbsp;'
	html += '    </td></tr></table>'
	html += '  </td>'
	html += '  <td align="right" width="*">'
	html += '    <img src="../../../food/common_t/images/calender/mark_close.gif" class="CalenderClose point" onclick="csCloseCalender();">'
	html += '  </td>'
	html += '  </tr>'
	html += '  </table>'
	html += '</td>'
	html += '</tr>'

	//** Calender ***
	html += '<tr><td align="center">'
	html += '<table width="100%" class="TblCalender">';

	//Year & Month & ResetButton
	html += '  <tr style="font-size:9pt;">';
	html += '    <td nowrap colspan=7 align="center" class="TrBody">';
	html += '    <table width="90%" align="center">'
	html += '    <tr>'
	//Year
	html += '      <td align="center">'
	html += '      <table>'
	html += '        <tr>'
	if (agnowyear == agStartYear || (agnowyear == agStartYear+1 && agnowmonth < agStartMonth)){
		//前へボタン押下不可
		html += '        <td align="left">'
		html += '          <img src="../../../food/common_t/images/calender/mark_dblback.gif" style="visibility: hidden;" class="CalenderNext">'
		html += '        </td>'
	}else{
		html += '        <td align="left" class="btnColor point" onclick="csYearSet(0);">'
		html += '          <img src="../../../food/common_t/images/calender/mark_dblback.gif" class="CalenderNext">'
		html += '        </td>'
	}
	html += '        <td align="center" style="font-weight:bold;">&nbsp;'
	html +=            agnowyear + '年&nbsp;';
	html += '        </td>'
	if (agnowyear == agEndYear || (agnowyear == agEndYear-1 && agEndMonth < agnowmonth)){
		//次へボタン押下不可
		html += '        <td align="right">'
		html += '          <img src="../../../food/common_t/images/calender/mark_dblnext.gif" style="visibility: hidden;" class="CalenderNext">'
		html += '        </td>'
	}else{
		html += '        <td align="right" class="btnColor point" onclick="csYearSet(1);">'
		html += '          <img src="../../../food/common_t/images/calender/mark_dblnext.gif" class="CalenderNext">'
		html += '        </td>'
	}
	html += '        </tr>'
	html += '      </table>'
	html += '      </td>'
	//Month
	html += '      <td align="center">'
	html += '      <table>'
	html += '        <tr>'
	if (agnowyear == agStartYear && agnowmonth == agStartMonth){
		//前へボタン押下不可
		html += '        <td align="left">'
		html += '          <img src="../../../food/common_t/images/calender/mark_back.gif" style="visibility: hidden;" class="CalenderNext">'
		html += '        </td>'
	}else{
		html += '        <td align="left" class="btnColor point" onclick="csMonthSet(0);">'
		html += '          <img src="../../../food/common_t/images/calender/mark_back.gif" class="CalenderNext">'
		html += '        </td>'
	}
	html += '        <td align="center" style="font-weight:bold;">&nbsp;'
	html +=            agnowmonth + '月&nbsp;';
	html += '        </td>'
	if (agnowyear == agEndYear && agnowmonth == agEndMonth){
		//次へボタン押下不可
		html += '        <td align="right">'
		html += '          <img src="../../../food/common_t/images/calender/mark_next.gif" style="visibility: hidden;" class="CalenderNext">'
		html += '        </td>'
	}else{
		html += '        <td align="right" class="btnColor point" onclick="csMonthSet(1);">'
		html += '          <img src="../../../food/common_t/images/calender/mark_next.gif" class="CalenderNext">'
		html += '        </td>'
	}
	html += '        </tr>'
	html += '      </table>'
	html += '      </td>'
	//ResetButton
	html += '      <td nowrap align="center" class="btnColor point">';
	html += '        <font color="white" onclick="csDefaultDay();">';
	html +=            'リセット';
	html += '        </font>';
	html += '      </td>';
	html += '    </tr>'
	html += '    </table>'
	html += '    </td>';
	html += '  </tr>';

	// Week
	html += '  <tr style="font-size:9pt;">';
	for (jIdx=0; jIdx<7; jIdx++){
		switch (jIdx){
			case 0:
				html += '    <td align="center" class="sunday">';
				break;
			case 6:
				html += '    <td align="center" class="saturday">';
				break;
			default:
				html += '    <td align="center" class="weekday">';
		}
		html += '      <font style="font-size:8pt;">';
		html +=          agweek[jIdx];
		html += '      </font>';
		html += '    </td>';
	}
	html += '  </tr>';

	// Date
	html += '  <tr>';
	jDateIdx = 1;
	jEndFlg = 0;
	for (jIdx=1; jIdx<43; jIdx++){
		if (jEndFlg == 0){
			if (jIdx < firstday+1 || jDateIdx >  lastdate){
				//空白列の作成
				html += '<td class="noneday">&nbsp;</td>';
			}else{
				if (agnowyear == agnow.getFullYear() && agnowmonth == agnow.getMonth() + 1 && jDateIdx == agnow.getDate() && agNullErrFlg == true && agSpanErrFlg == true){
					//今日(選択日)
					html += '<td align="center" class="today point" onclick="cfSetDateToDocument(' + jDateIdx + ')">';
					html += '<font style="font-size:9pt;">' + jDateIdx + '</font></td>';
				}else{
					//祝日判定
					if (csIndexOf(agholiday,jDateIdx) == true){
						html += '<td align="center" class="holiday point" onclick="cfSetDateToDocument(' + jDateIdx + ')">';
						html += '<font style="font-size:9pt;">' + jDateIdx + '</font></td>';
					}else{
						switch (jIdx % 7){
							case 0:
								//土曜
								html += '<td align="center" class="saturday point" onclick="cfSetDateToDocument(' + jDateIdx + ')">';
								html += '<font style="font-size:9pt;">' + jDateIdx + '</font></td>';
								break;
							case 1:
								//日曜
								html += '<td align="center" class="sunday point" onclick="cfSetDateToDocument(' + jDateIdx + ')">';
								html += '<font style="font-size:9pt;">' + jDateIdx + '</font></td>';
								break;
							default:
								//平日
								html += '<td align="center" class="weekday point" onclick="cfSetDateToDocument(' + jDateIdx + ')" style="font-size:9pt;">';
								html += jDateIdx + '</td>';
						}
					}
				}
				//日にちｶｳﾝﾄ
				jDateIdx = jDateIdx + 1;
			}
					
			if (jIdx % 7 == 0){
				//改行
				if (jDateIdx <= lastdate){
					html += '</tr><tr align="center" class="TrDate">';
				}else{
					html += '</tr>';
					jEndFlg = 1;
				}
			}
		}
	}
	html += '</table>';
	html += '</td></tr>'
	html += '</table>'
	html += '</center>'

	document.getElementById('divCalender').innerHTML = html;
	
	csSetPosition();

}

function cfSetDateToDocument(vDate)
/************************************************************************
  関数名    : function cfSetDateToDocument()
  版数      : 001
  機能概要  : 選択した日付をセレクトボックスに入力
  引数      : vDate : 選択した日付
  戻り値    : 無し
  備考      :
  更新履歴  : 2014/06/24 Ver001 新規作成 by 樋野
'************************************************************************/
{

	document.getElementById(agIdSelYear).value  = cfRight("000" + agnowyear,4);
	document.getElementById(agIdSelMonth).value = agnowmonth;
	document.getElementById(agIdSelDate).value  = vDate;

	// コールバック関数呼出
	if (agCallBackFunc != null) {
		agCallBackFunc();
	}
	
	csCloseCalender();

}

//-->
</script>

<%
End Sub
%>

