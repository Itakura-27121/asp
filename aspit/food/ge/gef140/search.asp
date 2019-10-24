<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : search.asp
'*  版数　　　　　: 001 
'*  機能概要　　　: シフト変更申請入力の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>
<%
	'◆ 変数宣言 ◆
	Dim aglngKigyoCd			'引継企業CD
	Dim aglngTenpoCd			'引継店舗CD(ﾛｸﾞｲﾝ店舗)
	Dim agintTenpoKbn			'店舗区分【0：店舗 1：本部】
	
	Dim agstrTenpoData()		'店舗検索結果データ
	Dim aglngTenpoCnt			'店舗検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim agstrBusyoData()		'部署検索結果データ
	Dim aglngBusyoCnt			'部署検索データ総数
	
	Dim apstrSysDate			'システム日付
	Dim apstrSysDate_Year		'システム日付(年)
	Dim apstrSysDate_Month		'システム日付(月)
	Dim apstrSysDate_Day		'システム日付(日)
	
	'システム日付を初期値とする
	apstrSysDate = now
	apstrSysDate_Year = DatePart("yyyy",apstrSysDate)
	apstrSysDate_Month = Right("00" & DatePart("m",apstrSysDate),2)
	apstrSysDate_Day =  Right("00" & DatePart("d",apstrSysDate),2)
	apstrSysDate = apstrSysDate_Year & "/" & apstrSysDate_Month & "/" & apstrSysDate_Day
	
	'メイン
	call asMain
	
	'店舗検索ウインドウの関数を作成
	if cint(agintTenpoKbn)=1 then
		call csOpenTenpoOnlySubWin()
	end if
	
	'社員検索ウインドウの関数を作成
	call csOpenSyainSubWin()

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim aplngIdx				'カウンタ
Dim apTemp()
Dim xTemp
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")	
	
	'M_店舗より店舗区分を取得【0：店舗 1：本部】
	if afGet_Kbn() = false then exit sub
	
	'M_店舗を検索し、データを配列に格納
	if afGet_TenpoM() = false then exit sub
	'M_部署を検索し、データを配列に格納
	if afGet_BusyoM() = false then exit sub
	
'	xStr = "PB_時間帯 " & aglngKigyoCd & ",'" & Format(now,"yyyy/mm/dd") & "',0,',M_企業勤務ﾊﾟﾀｰﾝ.開始時間'"
'	select case cfMkArraySearchData(xStr,xTemp,apTemp,True)	
'	case SQL_DATA_NONE
'		call asDispHTML(2)
'		exit sub	
'	case SQL_NG
	'エラー時
'		call asDispHTML(99)
'		exit sub	
'	end select
	
	'HTML文作成
%>
<body onload="afInnerHtml_Date();" onunload="asWindowChk();">
	
	<table width="410px" border="1" cellspacing="1" cellpadding="1" 
		bordercolor	="<% = GE_TABLE_BORDERCOLOR %>" bordercolordark	="<% = GE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
	<form action="javascript:void(0);" method="post" name="frmSearch" target="fraMeisai">
	<!--検索条件-->
	<tr height="20px">
		<td nowrap width="100px" bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">検索条件</font></td>
		<td nowrap width="230px" bgcolor="<% = GE_TABLE_FIELD %>">
			<input type="radio" name="radKensakuJyouken" value="1" checked onclick="frmSearch.radKensakuJyouken.value=this.value;afInnerHtml_Date();">年月日
			<input type="radio" name="radKensakuJyouken" value="2" onclick="frmSearch.radKensakuJyouken.value=this.value;afInnerHtml_Date();">従業員
		<td nowrap width="80px" bgcolor="<% = GE_TABLE_FIELD %>" rowspan="3">
		<!--リセットボタン-->
			<input type="button" value="入力リセット" style="HEIGHT: 26px; WIDTH: 80px"
				id="reset1" name="btnReset" onclick="reset();afInnerHtml_Date();idSyainNm.innerText=''"></td></tr>
	<!--ソート順-->
	<tr height="23px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">ソート順</font></td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" valign="top">
			<input type="radio" name="rdoSort" value="0" checked onclick="frmSearch.hidSort.value=this.value;">入力順
			<input type="radio" name="rdoSort" value="1" onclick="frmSearch.hidSort.value=this.value;">部署順
			<input type="hidden" name="hidSort" value = "0"></td></tr>
	<!--年月-->
	<tr height="45px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">年月日</font></td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" valign="top">
        <span id="spnDate"><br>&nbsp;</span></tr>
<% if cint(agintTenpoKbn) = 1 then %>
	<!--店舗-->
	<tr height="22px"> 
		<td width="100px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>店舗</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %>>
			<select name="selTenpo" style="WIDTH:230px" size="1">
<% call csMakeList(agstrTenpoData,0,1,0,false,aglngTenpoCnt) %>
			</select></td>
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="80px">
			<input type="button" name="btnTenpo" onclick="csOpenTenpoOnlySubWin('frmSearch.selTenpo',<%=aglngKigyoCd%>)" style="WIDTH:100%" value="店舗検索"></td></tr>
<% else %>
            <input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<% end if %>
	<!--部署-->
	<tr height="22px"> 
		<td width="100px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>部署</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> colspan="2">
			<select name="selBusyo" style="WIDTH:230px" size="1">
<% call csMakeList(agstrBusyoData,0,1,0,true,aglngBusyoCnt) %>
			</select></td></tr>
	<!--従業員-->
	<tr height="22px"> 
		<td nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>従業員</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %>>
			<input type=text name="txtSyainCd" style="width:80px;height:20px" maxlength=8 onblur="asToHankaku(txtSyainCd);" onfocus="this.focus();">
			&nbsp;<font id="idSyainNm"></font></td>
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="80px">
			<input type="button" name="btnSyain"  style="WIDTH:100%" value="従業員検索" onclick="afSearchSyain();"></td></tr>
		<input type="hidden" name="hidKbn" value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidSysDate" value="<% = Format(now,"yyyy/mm/dd") %>">		
		<input type="hidden" name="hidDateFrom" value="<% = Format(now,"yyyy/mm/dd") %>">		
		<input type="hidden" name="hidDateTo" value="<% = Format(now,"yyyy/mm/dd") %>">		
	</form></table>

</body>
</html>
<%
end sub

function afCrtHtml_InputDate(ByVal apstrYear,ByVal apstrMounth,ByVal apstrDate _
							,ByVal apstrYoubi,Byval apstrGetYoubi)
'************************************************************************
'*  関数名　　: function afCrtHtml_InputDate()
'*  版数　　　: 001
'*  機能概要　: 日付入力部のHtml作成
'*  引数　　　: ByVal apstrYear 年のオブジェクト名
'*  　　　　　: ByVal apstrMounth 月のオブジェクト名
'*  　　　　　: ByVal apstrDate 日のオブジェクト名
'*  　　　　　: ByVal apstrYoubi 曜日のオブジェクト名
'*  　　　　　: ByVal apstrGetYoubi 曜日取得関数名
'*  戻り値　　: 日付入力部のHtml
'*  備考　　　: デフォルトをシステム日付とする
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim aplngNow            'システム日付
Dim aplngNow_Year       'システム日付(年)
Dim aplngNow_Month      'システム日付(月)
Dim aplngNow_Day        'システム日付(日)
Dim aplngNow_Week       'システム日付(曜日)
Dim aplngIdx            'ループカウンタ
Dim apstrHtml           'HTML
    
    'システム日付の取得
    aplngNow = now
    aplngNow_Year = DatePart("yyyy",aplngNow) 
    aplngNow_Month = DatePart("m",aplngNow) 
    aplngNow_Day = DatePart("d",aplngNow) 
    aplngNow_Week = "(" & Format(now,"aaa") & ")"
    
	'年:システム日付-2～システム日付+2で表示
    apstrHtml = "<select name='" & apstrYear & "' size='1' style='HEIGHT: 20px; WIDTH: 55px' onchange='" & apstrGetYoubi & ";'>"
    for aplngIdx = aplngNow_Year - 2 to  aplngNow_Year + 2
        if aplngIdx = aplngNow_Year then
		    apstrHtml = apstrHtml & "    <option value=" & aplngIdx & " selected>" & aplngIdx & "</option>"
        else
		    apstrHtml = apstrHtml & "    <option value=" & aplngIdx & ">" & aplngIdx & "</option>"
        end if
    next
    apstrHtml = apstrHtml & "</select>年"
    '月
    apstrHtml = apstrHtml & "<select name='" & apstrMounth & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>"
    for aplngIdx = 1 to 12
        if aplngIdx = aplngNow_Month then
		    apstrHtml = apstrHtml & "    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>"
        else
		    apstrHtml = apstrHtml & "    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>"
        end if
    next
    apstrHtml = apstrHtml & "</select>月"
    '日
    apstrHtml = apstrHtml & "<select name='" & apstrDate & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>"
    for aplngIdx = 1 to 31
        if aplngIdx = aplngNow_Day then
		    apstrHtml = apstrHtml & "    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>"
        else
		    apstrHtml = apstrHtml & "    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>"
        end if
    next
    apstrHtml = apstrHtml & "</select>日"
    '曜日
    apstrHtml = apstrHtml & "<font id='" & apstrYoubi & "'>" & aplngNow_Week & "</font>"

	afCrtHtml_InputDate = apstrHtml

end function

function afGet_Kbn()
'************************************************************************
'*  関数名　　: function afGet_Kbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*          　: 2007/02/08 Ver 7.2.6 エラーログ出力追加  by 飯塚
'************************************************************************

	afGet_Kbn = false
	
	'M_店舗より店舗区分を取得
	'SQL文	
	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " " & _
		   "AND 店舗CD=" & aglngTenpoCd
	
	'検索データの取得
	agstrResultFlg = cfGetSearchData(xStr,agintTenpoKbn,True)
			 
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDispHTML(0)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "asGetData(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gef140")
		call asDispHTML(99)
		exit function
	end select	
	
	afGet_Kbn = true
	
end function

function afGet_TenpoM()
'************************************************************************
'*  関数名　　: Sub asGet_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*          　: 2007/02/08 Ver 7.2.6 エラーログ出力追加  by 飯塚
'************************************************************************
	
	afGet_TenpoM = false
	
	'M_店舗検索
	'SQL文
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " " & _
		   "AND 店舗区分=0 ORDER BY 店舗CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTenpoCnt,agstrTenpoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		call asDispHTML(0)
		exit function
	case SQL_NG
	'Dbエラー時処理
	'検索データ総数設定
		call csOutputLogTxt(err.number, "asGetData(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gef140")
		call asDispHTML(99)
		exit function
	end select
	
	afGet_TenpoM = true
	
end function

function afGet_BusyoM()
'************************************************************************
'*  関数名　　: Sub afGet_BusyoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*          　: 2007/02/08 Ver 7.2.6 エラーログ出力追加  by 飯塚
'************************************************************************
	
	afGet_BusyoM = false
	
	'M_店舗検索
	'SQL文
	xStr = "SELECT 部署CD,部署名称 FROM M_部署 WHERE 企業CD=" & aglngKigyoCd & " " & _
		   "ORDER BY 部署CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngBusyoCnt,agstrBusyoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		call asDispHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
	'検索データ総数設定
		call csOutputLogTxt(err.number, "asGetData(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gef140")
		call asDispHTML(99)
		exit function
	end select
	
	afGet_BusyoM = true
	
end function

Sub asDispHTML(apintError)
'************************************************************************
'*  関数名　　: asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*            : 2007/02/09 Ver 7.2.6 ボタンdisabled制御追加  by 飯塚
'************************************************************************
%>
	<script language="JavaScript">
	<!--
	function afDATA_NONE_HTML()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body onload="afDATA_NONE_HTML();">
	</body>
	</html>
<%	
end sub
%>

<script language="JavaScript">
<!--
//サブウインドウを閉じる
var subWin;
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}	

function afInnerHtml_Date()
{
	if (document.frmSearch.radKensakuJyouken[0].checked==true){
        spnDate.innerHTML = "<%=afCrtHtml_InputDate("selYearFrom","selMonthFrom","selDayFrom","lblFromYoubi","afGetYoubi_From()")%>"
            + "<br>&nbsp;<input type='hidden' name='selYearTo'><input type='hidden' name='selMonthTo'><input type='hidden' name='selDayTo'>";
	}else{
        spnDate.innerHTML = "<%=afCrtHtml_InputDate("selYearFrom","selMonthFrom","selDayFrom","lblFromYoubi","afGetYoubi_From()")%>"
            + "～<br><%=afCrtHtml_InputDate("selYearTo","selMonthTo","selDayTo","lblToYoubi","afGetYoubi_To()")%>";
    }
}

//対象年月日(From)の曜日取得
function afGetYoubi_From()
{
	<% csGetDayname "document.frmSearch.selYearFrom", _
					"document.frmSearch.selMonthFrom", _
					"document.frmSearch.selDayFrom","lblFromYoubi" %>
	return true;
}

//対象年月日(To)の曜日取得
function afGetYoubi_To()
{
	frmSearch.hidDateTo.value=frmSearch.selYearTo.value + '/' + frmSearch.selMonthTo.value + '/' + frmSearch.selDayTo.value
	<% csGetDayname "document.frmSearch.selYearTo", _
					"document.frmSearch.selMonthTo", _
					"document.frmSearch.selDayTo","lblToYoubi" %>
	return true;
}

//社員検索
function afSearchSyain()
{
    var xDate;
    
    xDate = document.frmSearch.selYearFrom.value;
    xDate = xDate + "/" + document.frmSearch.selMonthFrom.value;
    xDate = xDate + "/" + document.frmSearch.selDayFrom.value;
    
	csOpenSyainSubWin('idSyainNm','frmSearch.txtSyainCd',<%=aglngKigyoCd%>,frmSearch.selTenpo.value
		,xDate,<%=agintTenpoKbn%>);
}

//検索実行
function afSearch()
{
	frmSearch.hidDateFrom.value=frmSearch.selYearFrom.value+'/'+frmSearch.selMonthFrom.value+'/'+frmSearch.selDayFrom.value
	frmSearch.hidDateTo.value=frmSearch.selYearTo.value+'/'+frmSearch.selMonthTo.value+'/'+frmSearch.selDayTo.value
	//対象日付(From)の妥当性チェック
	if (asChkDate(frmSearch.selYearFrom,frmSearch.selMonthFrom,frmSearch.selDayFrom)==false){return;}
/*	if (frmSearch.hidDateFrom.value<frmSearch.hidSysDate.value){
		alert("過去日付は入力できません");
		return false;}
*/
	//検索条件が従業員か
	if (frmSearch.radKensakuJyouken[1].checked==true){
		//対象日付(To)の妥当性チェック
		if (asChkDate(frmSearch.selYearTo,frmSearch.selMonthTo,frmSearch.selDayTo)==false){return;}
		//指定範囲のチェック(範囲は1ヶ月以内)
		if (afSysDateCompare()==false){return;}
	}
	
	//従業員をクリア
	if (frmSearch.txtSyainCd.value == ""){
		idSyainNm.innerText="";
	}

	//従業員コードの属性チェック
	if (asIsNumeric(frmSearch.txtSyainCd)==false){return;}
	
	if (frmSearch.radKensakuJyouken[0].checked==true){
	//検索条件が年月日の場合、店舗コードの入力チェック
		if (frmSearch.selTenpo.value=="NOSELECT"){
			alert("店舗を選択してください");
			frmSearch.selTenpo.focus();
			return;}
	}else{
	//検索条件が従業員の場合、従業員コードの入力チェック
		if (frmSearch.txtSyainCd.value==""){
			alert("従業員コードを入力してください");
			frmSearch.txtSyainCd.focus();
			return;}
	}
	
	parent.fraCommand.imgKensaku.disabled=true;
	parent.fraCommand.imgKoushin.disabled=true;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	
	parent.fraTitle.ShowWaitWindow(0);
	frmSearch.action="meisai.asp";
	frmSearch.submit();
	frmSearch.action="javascript:void(0);";
	
}

//対象年月日大小比較・範囲チェック
function afSysDateCompare()
{
	var xDateFr;
	var xDateTo;
	var xDateHani;
	
	xDateFr = frmSearch.selYearFrom.value + frmSearch.selMonthFrom.value + frmSearch.selDayFrom.value;
	xDateTo = frmSearch.selYearTo.value  + frmSearch.selMonthTo.value +  frmSearch.selDayTo.value;
	//大小比較
	if (eval(xDateFr) > eval(xDateTo)){
		alert("日付の範囲指定が誤っています");
		frmSearch.selYearFrom.focus();
		return false;
	}
	//範囲チェック
	//１日～末日
	if (frmSearch.selDayFrom.value == "01"){
		if (frmSearch.selYearFrom.value + frmSearch.selMonthFrom.value !== frmSearch.selYearTo.value  + frmSearch.selMonthTo.value){
			alert("一ヶ月以内を指定できます");
			frmSearch.selYearTo.focus();
			return false;
		}
	}
	//１日以外はselDayFromの翌月の前日迄
	else
	{
		//12月
		if (frmSearch.selMonthFrom.value == "12"){
			xDateHani = eval(eval(xDateFr) + 10000 - 1100 - 1);
		}
		else{
			xDateHani = eval(eval(xDateFr) + 100 - 1);
		}
		if (eval(xDateTo) > eval(xDateHani)){
			alert("一ヶ月以内を指定できます");
			frmSearch.selYearTo.focus();
			return false;
		}
	}
	
	return true;
}

// 半角文字に変換
function asToHankaku(obj)
{	
	<% csToHankaku "obj" %>
}

// 数値かどうかチェック
function asIsNumeric(obj)
{
	<% csIsNumeric "obj" %>
}

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}


//-->
</script>




