<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001 
'*  機能概要　　　: シフト変更申請入力の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/06 Ver 001 版数を001とする  by 田代
'*  　　　　      : Rev 22.1.5 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 川上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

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
	Dim aglngLoginTenpoCd		'引継店舗CD(ﾛｸﾞｲﾝ店舗)
	Dim agintKbn				'店舗区分【0：店舗 1：本部】
	
	Dim agstrTenpoData()		'店舗検索結果データ
	Dim aglngTenpoTotalData		'店舗検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	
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
	if cint(agintKbn)=1 then
		call csOpenTenpoSubWin()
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
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
	Dim aplngIdx				'カウンタ

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	aglngLoginTenpoCd = Session("wk_BrcCD")	
	
	'M_店舗より店舗区分を取得【0：店舗 1：本部】
	if afGet_Kbn() = false then exit sub
	
	'M_店舗を検索し、データを配列に格納
	if afGet_TenpoM() = false then exit sub
	
	'HTML文作成
%>
<body onload="afInnerHtml_Date();" onunload="asWindowChk();">
	<table>
	<tr><td align="center">
	
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<p>
		<table width="390px" border="1" cellspacing="1" cellpadding="2" 
			bordercolor		="<% = GE_TABLE_BORDERCOLOR %>" 
			bordercolordark	="<% = GE_TABLE_BORDERCOLORDARK %>" 
			bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
			
			<!--表示件数-->
			<tr>
			<td nowrap width="80px" height="20px" bgcolor="<% = GE_TABLE_TITLE %>">
				<font color="white">表示件数</font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = GE_TABLE_FIELD %>">
				<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
				<%				
					for aplngIdx = 5 to 25 step 5
						if aplngIdx = 10 then
							%><option value="<% = aplngIdx %>" selected><% = aplngIdx %></option><%
						else
							%><option value="<% = aplngIdx %>"><% = aplngIdx %></option><%
						end if
					next	
				%>
				</select>件&nbsp;
			<td nowrap width="80px" bgcolor="<% = GE_TABLE_FIELD %>" rowspan="2">
			<!--リセットボタン-->
				<input type="button" value="入力リセット" style="HEIGHT: 26px; WIDTH: 80px"
					id="reset1" name="btnReset" onclick="reset();afInnerHtml_Date();idSyainNm.innerText=''"></td></tr>
			<!--検索条件-->
<!-- Del Hayashida 検索条件の削除 2002/03/04
			<tr>
			<td nowrap width="80px" height="20px" bgcolor="<% = GE_TABLE_TITLE %>">
				<font color="white">検索条件</font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = GE_TABLE_FIELD %>">
				<input type="radio" name="radKensakuJyouken" value="0" checked onclick="frmSearch.radKensakuJyouken.value=this.value;afInnerHtml_Date();">年月日
				<input type="radio" name="radKensakuJyouken" value="1" onclick="frmSearch.radKensakuJyouken.value=this.value;afInnerHtml_Date();">従業員-->
			<!--年月-->
			<tr>
			<td nowrap width="80px" height="40px" bgcolor="<% = GE_TABLE_TITLE %>">
				<font color="white">年月日</font></td>
			<td nowrap width="230px" height="40px" bgcolor="<% = GE_TABLE_FIELD %>" valign="top">
            <span id="spnDate">&nbsp;</span></tr>
			<!--店舗-->
<% if cint(agintKbn) = 1 then %>
			<tr height="22"> 
			<td width="100px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>店舗</font></td> 
			<td nowrap bgcolor=<% = GE_TABLE_FIELD %>>
				<select name="selTenpo" style="WIDTH:100%" size="1">
<% call csMakeList(agstrTenpoData,0,1,0,true,aglngTenpoTotalData) %>
				</select></td>
			<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="80px">
				<input type="button" name="btnTenpo" onclick="csOpenTenpoSubWin('frmSearch.selTenpo',<%=aglngKigyoCd%>)" style="WIDTH:100%" value="店舗検索"></td></tr>
<% else %>
            <input type="hidden" name="selTenpo" value="<%=aglngLoginTenpoCd%>">
<% end if %>
			<!--従業員区分-->
	        <tr height="22px">
	        	<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
	        	<font color="white">従業員区分</font></td>
	        	<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan=2>
	        		<input type="radio" name="radSyainKbn" value="0" onclick="radSyainKbn.value=this.value">社員
	        		<input type="radio" name="radSyainKbn" value="1" onclick="radSyainKbn.value=this.value">ＰＡ
	        		<input type="radio" name="radSyainKbn" value="2" checked onclick="radSyainKbn.value=this.value">全員
			<!--従業員-->
			<tr height="22"> 
			<td width="100px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>従業員</font></td> 
			<td nowrap bgcolor=<% = GE_TABLE_FIELD %>>
				<input type=text name="txtSyainCd" style="width:80px;height:20px" maxlength=8 onblur="asToHankaku(txtSyainCd);" onfocus="this.focus();">
				&nbsp;<font id="idSyainNm"></font></td>
			<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="80px">
				<input type="button" name="btnSyain"  style="WIDTH:100%" value="従業員検索"
				onclick="afSearchSyain();"></td></tr>
		</table>
		<input type="hidden" name="hidKbn" value="<% = agintKbn %>">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">			
		<input type="hidden" name="hidSysYear">		
		<input type="hidden" name="hidSysMonth">	
		<!--入力部への引継情報-->
		<input type="hidden" name="hidNengappi">										<!--年-->
		<input type="hidden" name="selSyainCd">											<!--従業員コード-->
		<input type="hidden" name="hidSyainNm">											<!--従業員名-->
		<input type="hidden" name="selKinmuKbn">										<!--勤務区分-->
		<input type="hidden" name="selTenpoCd">										    <!--店舗コード-->
		<input type="hidden" name="selBusyoCd">										    <!--部署コード-->
		<input type="hidden" name="selSyukkinHH">										<!--出勤時間HH-->
		<input type="hidden" name="selSyukkinNN">										<!--出勤時間NN-->
		<input type="hidden" name="selTaikinHH">										<!--退勤時間HH-->
		<input type="hidden" name="selTaikinNN">										<!--退勤時間NN-->
		<input type="hidden" name="txtRiyuu">											<!--理由-->
		<input type="hidden" name="hidKensakuJyouken">	                                <!--検索条件-->
		<input type="hidden" name="hidPhase" value="0">								    <!--フェイズ(1：更新)-->
		<input type="hidden" name="hidExeFlg" value="99">							    <!--実行フラグ(99：未実行)-->
		<input type="hidden" name="radKensakuJyouken" value="0">
	</td></tr></form>
	</table>			
</script>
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
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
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
    for aplngIdx = aplngNow_Year to  aplngNow_Year + 2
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
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************

	afGet_Kbn = false
	
	'M_店舗より店舗区分を取得
	'SQL文	
	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & " AND 店舗CD=" & aglngLoginTenpoCd
	
	'検索データの取得
	agstrResultFlg = cfGetSearchData(xStr,agintKbn,True)
			 
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(9)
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
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
'************************************************************************
	
	afGet_TenpoM = false
	
	'M_店舗検索
	'SQL文
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd 
	xStr = xStr & " ORDER BY 店舗CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTenpoTotalData,agstrTenpoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'Dbエラー時処理
	'検索データ総数設定
		call asErrorHTML(99)
		exit function
	end select
	
	afGet_TenpoM = true
	
end function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 田代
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
/* Del Hayashida 検索条件の削除 2002/03/04
	if (document.frmSearch.radKensakuJyouken[0].checked==true){
        spnDate.innerHTML = "<%=afCrtHtml_InputDate("selYearFrom","selMonthFrom","selDayFrom","lblFromYoubi","afGetYoubi_From()")%>"
            + "<br>&nbsp;<input type='hidden' name='selYearTo'><input type='hidden' name='selMonthTo'><input type='hidden' name='selDayTo'>";
	}else{*/
        spnDate.innerHTML = "<%=afCrtHtml_InputDate("selYearFrom","selMonthFrom","selDayFrom","lblFromYoubi","afGetYoubi_From()")%>"
            + "～<br><%=afCrtHtml_InputDate("selYearTo","selMonthTo","selDayTo","lblToYoubi","afGetYoubi_To()")%>";
 /* }*/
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
		,xDate,<%=agintKbn%>);
}

//検索実行
function afSearch()
{
    if (parent.fraCommand.afIsEnabled(parent.fraCommand.document.imgKensaku)) {
        var xDateFr;
	
        xDateFr = frmSearch.selYearFrom.value + frmSearch.selMonthFrom.value + frmSearch.selDayFrom.value;

        //対象日付(From)の妥当性チェック
        if (asChkDate(frmSearch.selYearFrom,frmSearch.selMonthFrom,frmSearch.selDayFrom)==false){return;}

        //過去日は入力できない
        /*    if (eval(xDateFr) < eval(<%=Format(now,"yyyymmdd")%>)){
                alert("過去日は指定出来ません");
                frmSearch.selYearFrom.focus();
                return false;
            }
        */
        //検索条件が従業員か
        /* Del Hayashida 検索条件の削除 2002/03/04
            if (frmSearch.radKensakuJyouken[1].checked==true){*/
        //対象日付(To)の妥当性チェック
        if (asChkDate(frmSearch.selYearTo,frmSearch.selMonthTo,frmSearch.selDayTo)==false){return;}
        //指定範囲のチェック(範囲は1ヶ月以内)
        if (afSysDateCompare()==false){return;}
        /*	}*/
	
        //従業員をクリア
        if (frmSearch.txtSyainCd.value == ""){
            idSyainNm.innerText="";
        }

        //従業員コードの属性チェック
        if (asIsNumeric(frmSearch.txtSyainCd)==false){return;}
        
        //検索ボタンをdisabled
        parent.fraCommand.document.imgKensaku.setAttribute("disabled", true);
	
        /* Del Hayashida 検索条件の削除 2002/03/04
            if (frmSearch.radKensakuJyouken[1].checked==true){
            //検索条件が従業員の場合、従業員コードの入力チェック
                if (frmSearch.txtSyainCd.value==""){
                    alert("従業員コードを入力してください");
                    frmSearch.txtSyainCd.focus();
                    return;}
            }*/

        //年月日
        frmSearch.hidNengappi.value = frmSearch.selYearFrom.value 
            + "/" + frmSearch.selMonthFrom.value+ "/" + frmSearch.selDayFrom.value;	
        //従業員コード
        frmSearch.selSyainCd.value = frmSearch.txtSyainCd.value;											
        //店舗コード
        frmSearch.selTenpo.value = frmSearch.selTenpo.value;	
        //従業員名
        frmSearch.hidSyainNm.value = "";							
        //勤務区分
        /* 勤務区分の変更にともなう修正 Hayashida 2002/03/04 
        frmSearch.selKinmuKbn.value = "3";*/							
        frmSearch.selKinmuKbn.value = "2";							
        //店舗コード
        frmSearch.selTenpoCd.value = frmSearch.selTenpo.value;							
        //部署コード
        frmSearch.selBusyoCd.value = "";							
        //出勤時間
        frmSearch.selSyukkinHH.value = "";						
        frmSearch.selSyukkinNN.value = "";						
        //退勤時間
        frmSearch.selTaikinHH.value = "";						
        frmSearch.selTaikinNN.value = "";						
        //理由
        frmSearch.txtRiyuu.value = "";								
        /* Del Hayashida 検索条件の削除 2002/03/04
            //検索条件
            if (frmSearch.radKensakuJyouken[0].checked == true){
                frmSearch.hidKensakuJyouken.value="0";
            }else{
                frmSearch.hidKensakuJyouken.value="1";
            }*/
        parent.fraList.frmSearch.action="meisai.asp";
        parent.fraList.frmSearch.target="fraMeisai";
        parent.fraList.frmSearch.submit();
        parent.fraList.frmSearch.action="update.asp";
        parent.fraList.frmSearch.target="fraUpdate";
        parent.fraList.frmSearch.submit();
    }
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
-->
</script>




