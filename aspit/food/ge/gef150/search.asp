<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : search.asp
'*  機能概要    : 検索画面を作成
'*  備考        :
'*  更新履歴    : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
'*              : 2009/04/17 Ver 9.4.17  合計シフト時間（ｈ）表示
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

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
'*  関数名      : asMain
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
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
%>
<script language="JavaScript">


function csOpenTenpoOnlySubWinS(apstrTenpo,apstrKigyo,apstrBaseDate,apstrFunc,apstrTenpoFlg){
	var url
	var option

	url = '../../subwin/tenpo_heiten/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrBaseDate=' + apstrBaseDate + '&apstrFunc=undefined&apstrTenpoFlg=' + apstrTenpoFlg ;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}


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

//基点日の曜日取得
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.selYear", _
					"document.frmSearch.selMonth", _
					"document.frmSearch.selDay","lblYoubi" %>
	return true;
}

//社員検索
function afSearchSyain()
{
    var xDate;
    
    xDate = document.frmSearch.selYear.value;
    xDate = xDate + "/" + document.frmSearch.selMonth.value;
    xDate = xDate + "/" + document.frmSearch.selDay.value;
    
	csOpenSyainSubWin('idSyainNm','frmSearch.txtSyainCd',<%=aglngKigyoCd%>,frmSearch.selTenpo.value
		,xDate,<%=agintTenpoKbn%>);
}

//検索実行
function afSearch()
{
	frmSearch.hidDate.value=frmSearch.selYear.value+'/'+frmSearch.selMonth.value+'/'+frmSearch.selDay.value
	//基点日の妥当性チェック
	if (asChkDate(frmSearch.selYear,frmSearch.selMonth,frmSearch.selDay)==false) {
		parent.fraCommand.asDisable(2);
		return;
	}
	
	//従業員をクリア
	if (frmSearch.txtSyainCd.value == ""){
		idSyainNm.innerText="";
	}

	//従業員コードの属性チェック
	if (asIsNumeric(frmSearch.txtSyainCd)==false){
		parent.fraCommand.asDisable(2);
		return;
	}
	
	//parent.fraTitle.ShowWaitWindow(0);
	frmSearch.action="meisai.asp";
	frmSearch.submit();
	frmSearch.action="javascript:void(0);";
	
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
<%
'HTML文作成
%>
<body onunload="asWindowChk();">
	
	<table width="410px" border="1" cellspacing="1" cellpadding="1" 
		bordercolor	="<% = GE_TABLE_BORDERCOLOR %>" bordercolordark	="<% = GE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
	<form action="javascript:void(0);" method="post" name="frmSearch" target="fraMeisai">
	<%'↓↓↓のちのち追加されるかも↓↓↓とりあえず今は10件固定%>
	<!--表示件数-->
		<input type="hidden" name="selKensu" value="10">
	<%'↑↑↑のちのち追加されるかも↑↑↑%>
	<!--ソート順-->
	<tr height="22px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">ソート順</font></td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" valign="top">
			<input type="radio" name="rdoSort" value="0" checked onclick="frmSearch.hidSort.value=this.value;">入力順
			<input type="radio" name="rdoSort" value="1" onclick="frmSearch.hidSort.value=this.value;">部署順
			<input type="hidden" name="hidSort" value = "0"></td>
		<td nowrap width="80px" bgcolor="<% = GE_TABLE_FIELD %>" rowspan="2">
		<!--リセットボタン-->
			<input type="button" value="入力リセット" style="HEIGHT: 26px; WIDTH: 80px"
				id="reset1" name="btnReset" onclick="reset();afGetYoubi();idSyainNm.innerText=''"></td></tr>
	<!--年月-->
	<tr height="22px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">基点日</font></td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" valign="top">
		<%=afCrtHtml_InputDate("selYear","selMonth","selDay","lblYoubi","afGetYoubi()")%></td></tr>
<% if cint(agintTenpoKbn) = 1 then %>
	<!--店舗-->
	<tr height="22px"> 
		<td width="60px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>店舗</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %>>
			<select name="selTenpo" style="WIDTH:270px" size="1">
<% call csMakeList(agstrTenpoData,0,1,0,false,aglngTenpoCnt) %>
			</select></td>
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="80px">
			<input type="button" name="btnTenpo" onclick="csOpenTenpoOnlySubWinS('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=apstrSysDate%>','','0')" style="WIDTH:100%" value="店舗検索"></td></tr>
<% else %>
            <input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<% end if %>
	<!--部署-->
	<tr height="22px"> 
		<td width="60px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>部署</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> colspan="2">
			<select name="selBusyo" style="WIDTH:270px" size="1">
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
		<input type="hidden" name="hidDate" value="<% = Format(now,"yyyy/mm/dd") %>">
		<input type="hidden" name="hidPhase" value="0">	
	</form></table>

</body>
</html>
<%
end sub

function afCrtHtml_InputDate(ByVal apstrYear,ByVal apstrMounth,ByVal apstrDate _
							,ByVal apstrYoubi,Byval apstrGetYoubi)
'************************************************************************
'*  関数名          : afCrtHtml_InputDate
'*  版数            : 001
'*  機能概要        : 日付入力部のHtml作成
'*  引数　　　      : ByVal apstrYear 年のオブジェクト名
'*  　　　　　      : ByVal apstrMounth 月のオブジェクト名
'*  　　　　　      : ByVal apstrDate 日のオブジェクト名
'*  　　　　　      : ByVal apstrYoubi 曜日のオブジェクト名
'*  　　　　　      : ByVal apstrGetYoubi 曜日取得関数名
'*  戻り値　　      : 日付入力部のHtml
'*  備考            : デフォルトをシステム日付とする
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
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
'*  関数名          : afGet_Kbn
'*  版数            : 001
'*  機能概要        : 店舗区分取得
'*  引数　　　      : 無し
'*  戻り値　　      : True : 成功  False : 失敗
'*  備考            :
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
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
		Call asDispHTML(0)
		exit function
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "afGet_Kbn(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gef150")
		Call asDispHTML(99)
		exit function
	end select	
	
	afGet_Kbn = true
	
end function

function afGet_TenpoM()
'************************************************************************
'*  関数名          : asGet_TenpoM
'*  版数            : 001
'*  機能概要        : 検索条件の店舗データ取得
'*  引数　　　      : 無し
'*  戻り値　　      : True : 成功  False : 失敗
'*  備考            :
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
'*  更新履歴        : 2009/04/17 Ver 9.4.17  閉店店舗対応
'************************************************************************
	afGet_TenpoM = false
	
	'M_店舗検索
	'SQL文

'2009/04/17:UPD-start by katahira
'	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd
'	xStr = xStr & " AND 店舗区分=0 ORDER BY 店舗CD"

	'閉店対応
	xStr = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗 "

	xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	
	xStr = xStr & " WHERE M_店舗.企業CD= " & aglngKigyoCd
	xStr = xStr & " AND M_店舗.店舗区分 = 0 "
	xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " ELSE '9999/99/99' END)>='" & format(now(),"yyyy/mm/dd") & "'"
	xStr = xStr & "  ORDER BY M_店舗.店舗CD"				
'2009/04/17:UPD-end by katahira	

	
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
		Call csOutputLogTxt(err.number, "afGet_TenpoM(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gef150")
		Call asDispHTML(99)
		exit function
	end select
	
	afGet_TenpoM = true
	
end function

function afGet_BusyoM()
'************************************************************************
'*  関数名          : afGet_BusyoM
'*  版数            : 001
'*  機能概要        : 検索条件の部署データ取得
'*  引数　　　      : 無し
'*  戻り値　　      : True : 成功  False : 失敗
'*  備考            :
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
'************************************************************************
	afGet_BusyoM = false
	
	'M_店舗検索
	'SQL文
	xStr = "SELECT 部署CD,部署名称 FROM M_部署 WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & " ORDER BY 部署CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngBusyoCnt,agstrBusyoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
		Call asDispHTML(1)
		exit function
	case SQL_NG
	'DBエラー時処理
	'検索データ総数設定
		Call csOutputLogTxt(err.number, "afGet_BusyoM(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gef150")
		Call asDispHTML(99)
		exit function
	end select
	
	afGet_BusyoM = true
	
end function

Sub asDispHTML(apintError)
'************************************************************************
'*  関数名          : asDispHTML
'*  版数            : 001
'*  機能概要        : DBエラー時のHTML文作成
'*  引数　　　      : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/30 Ver 7.11.30 新規作成  by Iiduka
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




