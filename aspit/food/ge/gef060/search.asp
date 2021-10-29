<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
' ※Calender画像を取得するためcommon_t/include.aspに変更※
' ※common_t配下の関数は使用していない※
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : search.asp
'*  機能概要    : シフト変更申請入力の検索画面を作成
'*  備考        :
'*  更新履歴    : 2001/01/16 Ver 001 版数を001とする  by 山村
'*              : 2007/02/15 Rev6.2.16 新勤怠対応 by 安倍
'*              : Rev 11.10.4 警告条件・休憩などを追加 by 神田
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ修正 by 吉村
'************************************************************************
%>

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
	Dim apstrKanriKubunData()	'管理区分検索結果データ
	Dim aplngKanriKubunCnt		'管理区分検索データ総数
	Dim apstrShiftStartTime		'ｼﾌﾄ開始時間
	Dim apstrKitenbi			'基点日
	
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
	
	'店舗区分を設定
	If Cstr(SESSION("wk_ComType")) = CON_HONBU Then
		agintTenpoKbn = 1
	Else
		agintTenpoKbn = 0
	End If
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
<style type="text/css">
<!-- 
.PopupBackgroundIFrame {
	z-index:10;
	position:absolute;
	top:0px; left:0px;
	width:100%;
	height:100%;
	display:none;
	background-color:black;
	-ms-filter:'alpha( opacity=0 )';	/*IE8以降用*/
	filter:alpha( opacity=0 );			/*IE7以前用*/
	opacity:0;							/*IE以外用*/
}
-->
</style>

<%'JavaScript関数の書出し
'Call asMakeJavaScript()
'共通関数JavaScript
Call csIncludeCommonJavascriptHtmlHeader()

'店舗検索ウインドウの関数を作成
If Cint(agintTenpoKbn) = 1 Then
	Call csOpenTenpoSubWin_select()
End If

'社員検索ウインドウの関数を作成
'call csOpenSyainSubWin()
Call csOpenSyainSubWin()
%>
</head>
<%
	
	'メイン
	Call asMain
	
	Call asMakeJavaScript()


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

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")

	'基点日取得
	If cfGetKijunbi(aglngKigyoCd,apstrKitenbi,True) = SQL_NG Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "asMain(search.asp):" & err.Description & "【基点日取得(cfGetKijunbi)】", "Error",SESSION("PROCID"))
		Call asDispHTML(99)
		Exit Sub
	End If

	'店舗ﾃﾞｰﾀ取得
	Select Case cfGetTenpo(aglngKigyoCd, apstrKitenbi, 9, aglngTenpoCnt, agstrTenpoData, True)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "asMain(search.asp):" & err.Description & "【店舗ﾃﾞｰﾀ取得(cfGetTenpo)】", "Error", SESSION("PROCID"))
			Call asDispHTML(99)
			Exit Sub
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Call asDispHTML(0)
			Exit Sub
	End Select

	'部署ﾃﾞｰﾀ取得
	If Not afGet_BusyoM() Then Exit Sub

	'管理区分ﾃﾞｰﾀ取得
	If Not afGet_KanriKubunM() Then Exit Sub

	'ｼﾌﾄ基本ﾃﾞｰﾀ取得
	If Not afGet_ShiftKihonM() Then Exit Sub

	'HTML文作成
	Call asMakeHtml()

End Sub
%>

<%
Sub asMakeHtml()
'************************************************************************
'*  関数名　　: Sub asMakeHtml() 
'*  機能概要　: 検索画面html表示
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.4 ﾃﾞｰﾀ取得処理とHTML書出し処理を分割 by 神田
'************************************************************************
Const CON_SHUKKIN  = 1	'出勤時間まるめ(1分)
Const CON_REST     = 1	'休憩時間まるめ(1分)
Const CON_KIRIAGE  = 0	'Fromは切上げ
Const CON_KIRISUTE = 1	'Toは切捨て
%>

<body onload="afInnerHtml_Date();" onunload="asWindowChk();parent.fraTitle.asWinClose();asCloseSyainWindow();">

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" class="PopupBackgroundWrapper" style="z-index:11; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;">&nbsp;
</div>
<div id="divCalender" height="100%" class="PopupWrapper" align="center" style="display:none; width:350px; z-index:12;position:absolute; top:0px; background-color:white;">
</div>
<iframe src="../..../food/common_t/vbs_null.asp" id="idPopupBackgroundIFrame" class="PopupBackgroundIFrame">
</iframe>

	<table width="410px" border="1" cellspacing="1" cellpadding="1" 
		bordercolor	="<% = GE_TABLE_BORDERCOLOR %>" bordercolordark	="<% = GE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
	<form action="javascript:void(0);" method="post" name="frmSearch" target="fraMeisai">
	
	<tr height="22px">
	<!--検索条件-->
		<td nowrap width="60px" bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">検索条件</font>
		</td>
		<td nowrap width="200px" bgcolor="<% = GE_TABLE_FIELD %>">
			<input type="radio" name="radKensakuJyouken" value="1" id="radKensakuJyouken1" checked onclick="frmSearch.radKensakuJyouken.value=this.value;afInnerHtml_Date();">
				<label for="radKensakuJyouken1">年月日</label>
			<input type="radio" name="radKensakuJyouken" value="2" id="radKensakuJyouken2" onclick="frmSearch.radKensakuJyouken.value=this.value;afInnerHtml_Date();">
				<label for="radKensakuJyouken2">従業員</label>
		</td>
	<!--ソート順-->
		<td nowrap width="60px" bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">ソート順</font>
		</td>
		<td nowrap width="200px" bgcolor="<% = GE_TABLE_FIELD %>" valign="top">
			<input type="radio" name="rdoSort" value="0" id="rdoSort0" checked onclick="frmSearch.hidSort.value=this.value;">
				<label for="rdoSort0">入力順</label>
			<input type="radio" name="rdoSort" value="1" id="rdoSort1" onclick="frmSearch.hidSort.value=this.value;">
				<label for="rdoSort1">部署順</label>
			<input type="hidden" name="hidSort" value = "0">
		</td>
	<!--リセットボタン-->
		<td nowrap width="*" bgcolor="<% = GE_TABLE_FIELD %>" valign="middle" align="center">
			<input type="button" value="入力リセット" style="height: 22px; width: 80px"
				id="reset1" name="btnReset" onclick="reset();afInnerHtml_Date();idSyainNm.innerText='';asWindowChk();">
		</td>
	</tr>
	<tr height="22px">
	<!--年月-->
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">年月日</font>
		</td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="4" valign="top">
			<span id="spnDate"><br>&nbsp;</span>
		</td>
	</tr>
<% if cint(agintTenpoKbn) = 1 then %>
	<!--店舗-->
	<tr height="22px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>" style="cursor:pointer;"
		 onclick="asWindowChk();csOpenTenpoSubWin_select('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',9,0,'',undefined,4);">
			<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
			<tr>
				<td align="left">
					<font color="white">店舗</font>
				</td align="right">
				<td align="right">
					<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="17px" height="17px">
				</td>
				<td width="10px"></td>
			</tr>
			</table>
		</td> 
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="4">
			<select name="selTenpo" style="width:100%" size="1">
				<%Call csMakeList(agstrTenpoData,0,1,0,false,aglngTenpoCnt)%>
			</select>
		</td>
	</tr>
<% else %>
            <input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<% end if %>
	<!--部署-->
	<tr height="22px"> 
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">部署</font>
		</td> 
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="4">
			<select name="selBusyo" style="width:100%" size="1">
				<%Call csMakeList(agstrBusyoData,0,1,0,true,aglngBusyoCnt)%>
			</select>
		</td>
	</tr>
	<!--従業員-->
	<tr height="22px"> 
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>" style="cursor:pointer;" onclick="afSearchSyain();">
			<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
			<tr>
				<td align="left">
					<font color=white>従業員</font>
				</td align="right">
				<td align="right">
					<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="17px" height="17px">
				</td>
			</tr>
			</table>
		</td> 
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="4">
			<input type=text name="txtSyainCd" style="width:80px;height:20px; ime-mode:disabled;" maxlength=8 onblur="asToHankaku(txtSyainCd);" onfocus="this.focus();">
			&nbsp;<font id="idSyainNm"></font>
		</td>
	</tr>
	<!--管理区分-->
	<tr height="22px"> 
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color=white>管理区分</font>
		</td> 
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="4">
			<select name="selKanriKubun" id="idKanriKubunSelector" style="width:100%" size="3" multiple>
				<%Call csMakeList(apstrKanriKubunData,0,1,"NOSELECT",True,aplngKanriKubunCnt)%>
			</select>
		</td>
	</tr>
	<!--シフト可能時間-->
	<%'ｼﾌﾄ可能時間は、"休憩加味する"に固定%>
	<input type="hidden" name="hidShiftRestCheck" value="1">
<!--
	<tr height="22px"> 
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color=white>シフト可能時間</font>
		</td> 
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="4">
			<input type="checkbox" name="chkShiftRest" id="idchkShiftRest" value="1">
				<label for="idchkShiftRest">休憩加味</label>
		</td>
	</tr>
-->
	<tr height="22px"> 
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color=white>警告条件</font>
		</td> 
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="4">
			<b>「</b>時間指定
			<input type="text" name="txtTimeFrom" style="width:40px; ime-mode:disabled; text-align:right;" maxlength="5"
			 onblur="afTimeRound(this,<%=CON_SHUKKIN%>,<%=CON_KIRIAGE%>)">
			～
			<input type="text" name="txtTimeTo" style="width:40px; ime-mode:disabled; text-align:right;" maxlength="5"
			 onblur="afTimeRound(this,<%=CON_SHUKKIN%>,<%=CON_KIRISUTE%>)"><b>」</b>&nbsp;または&nbsp;<b>「</b>労働時間
			<input type="text" name="txtWorkTimeFrom" style="width:40px; ime-mode:disabled; text-align:right;" maxlength="5">時間超
			<input type="text" name="txtWorkTimeTo" style="width:40px; ime-mode:disabled; text-align:right;" maxlength="5">時間以下、休憩時間
			<input type="text" name="txtRestTime" style="width:40px; ime-mode:disabled; text-align:right;" maxlength="4">分未満<b>」</b>
		</td>
	</tr>
		<input type="hidden" name="hidKbn"      value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidSysDate"  value="<% = Format(now,"yyyy/mm/dd") %>">		
		<input type="hidden" name="hidDateFrom" value="<% = Format(now,"yyyy/mm/dd") %>">		
		<input type="hidden" name="hidDateTo"   value="<% = Format(now,"yyyy/mm/dd") %>">
		<input type="hidden" name="hidKitenbi"  value="<%=apstrKitenbi%>">	
	</form>
	</table>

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
Dim xIdName				'ID名(From Or To)
    
    'システム日付の取得
    aplngNow = now
    aplngNow_Year = DatePart("yyyy",aplngNow) 
    aplngNow_Month = DatePart("m",aplngNow) 
    aplngNow_Day = DatePart("d",aplngNow) 
    aplngNow_Week = "(" & Format(now,"aaa") & ")"
    
    'From日付かTo日付か判断
    If InStr(1,apstrYear,"From") > 0 Then
		'From日付
		xIdName = "From"
	Else
		'To日付
		xIdName = "To"
	End If
    
	'年:システム日付-2～システム日付+2で表示
    apstrHtml = "<select name='" & apstrYear & "' id='idYear" & xIdName & "' size='1' style='HEIGHT: 20px; WIDTH: 55px' onchange='" & apstrGetYoubi & ";'>"
    for aplngIdx = aplngNow_Year - 2 to  aplngNow_Year + 2
        if aplngIdx = aplngNow_Year then
		    apstrHtml = apstrHtml & "    <option value=" & aplngIdx & " selected>" & aplngIdx & "</option>"
        else
		    apstrHtml = apstrHtml & "    <option value=" & aplngIdx & ">" & aplngIdx & "</option>"
        end if
    next
    apstrHtml = apstrHtml & "</select>年"
    '月
    apstrHtml = apstrHtml & "<select name='" & apstrMounth & "' id='idMonth" & xIdName & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>"
    for aplngIdx = 1 to 12
        if aplngIdx = aplngNow_Month then
		    apstrHtml = apstrHtml & "    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>"
        else
		    apstrHtml = apstrHtml & "    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>"
        end if
    next
    apstrHtml = apstrHtml & "</select>月"
    '日
    apstrHtml = apstrHtml & "<select name='" & apstrDate & "' id='idDate" & xIdName & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>"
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
    apstrHtml = apstrHtml & "&nbsp;&nbsp;"
    apstrHtml = apstrHtml & "<img id='idCalender' src='" & G_CON_IMG_CALENDER & "' class='point imgCalender' alt='カレンダーを表示します'"
    apstrHtml = apstrHtml & " onclick=csSetCalender('idYear" & xIdName & "','idMonth" & xIdName & "','idDate" & xIdName & "','年月日" & xIdName & "',''," & Replace(apstrGetYoubi,"()","") & ",'" & aplngNow_Year - 2 & "','" & aplngNow_Year + 2 & "');>"

	afCrtHtml_InputDate = apstrHtml

end function

function afGet_Kbn()
'************************************************************************
'*  関数名　　: function afGet_Kbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 使用廃止 Rev 11.10.4
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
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
		call asDispHTML(99)
		exit function
	end select	
	
	afGet_Kbn = true
	
end function

function afGet_TenpoM()
'************************************************************************
'*  関数名　　: Sub afGet_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 使用廃止 Rev 11.10.4
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	afGet_TenpoM = false
	
	'M_店舗検索
	'SQL文
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & " AND 店舗区分=0 ORDER BY 店舗CD"
	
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
		Call csOutputLogTxt("afGet_TenpoM", Err.Description & ":" & xStr, "Error", "err_gef060")
		call asDispHTML(99)
		exit function
	end select
	
	afGet_TenpoM = true
	
end function

function afGet_BusyoM()
'************************************************************************
'*  関数名　　: Sub afGet_BusyoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部署データ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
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
		call asDispHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
	'検索データ総数設定
		Call csOutputLogTxt(err.number, "afGet_BusyoM(search.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asDispHTML(99)
		exit function
	end select
	
	afGet_BusyoM = true
	
end function

Function afGet_KanriKubunM()
'************************************************************************
'*  関数名　　: Function afGet_KanriKubunM() 
'*  機能概要　: 検索条件の管理区分データ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xSql

	afGet_KanriKubunM = False

	xSql = ""
	xSql = xSql & " SELECT 管理区分CD,管理区分名称"
	xSql = xSql & "   FROM M_管理区分"
	xSql = xSql & "  WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "  ORDER BY 管理区分CD"
	Select Case cfMkArraySearchData(xSql,aplngKanriKubunCnt,apstrKanriKubunData,True)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afGet_KanriKubunM(search.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無しの場合も、処理を続行
	End Select

	afGet_KanriKubunM = True

End Function

Function afGet_ShiftKihonM()
'************************************************************************
'*  関数名　　: Function afGet_ShiftKihonM() 
'*  機能概要　: 時間設定チェック用にシフト基本マスタ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xSql

	afGet_ShiftKihonM = False

	xSql = ""
	xSql = xSql & " SELECT 開始時間"
	xSql = xSql & "   FROM M_ｼﾌﾄ基本"
	xSql = xSql & "  WHERE 企業CD = " & aglngKigyoCd
	Select Case cfGetSearchData(xSql,apstrShiftStartTime,True)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afGet_ShiftKihonM(search.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Call asDispHTML(3)
			Exit Function
	End Select

	afGet_ShiftKihonM = True

End Function

Sub asDispHTML(apintError)
'************************************************************************
'*  関数名      : asDispHTML() 
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/01/16 Ver 001 版数を001とする  by 山村
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ修正 by 吉村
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

<%
Sub asMakeJavaScript()
'************************************************************************
'*  関数名　　: Sub asMakeJavaScript() 
'*  機能概要　: JavaScript関数
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.4 JavaScript関数化 by 神田
'************************************************************************
%>
<script language="JavaScript">
<!--

<%Call csFuncIsCode()
  Call csFuncIsNumeric2()
  Call csFuncNumcompare()%>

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
            + "&nbsp;<input type='hidden' name='selYearTo'><input type='hidden' name='selMonthTo'><input type='hidden' name='selDayTo'>";
	}else{
        spnDate.innerHTML = "<%=afCrtHtml_InputDate("selYearFrom","selMonthFrom","selDayFrom","lblFromYoubi","afGetYoubi_From()")%>"
            + "～<%=afCrtHtml_InputDate("selYearTo","selMonthTo","selDayTo","lblToYoubi","afGetYoubi_To()")%>";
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
    
    asWindowChk();
    
    xDate = document.frmSearch.selYearFrom.value;
    xDate = xDate + "/" + document.frmSearch.selMonthFrom.value;
    xDate = xDate + "/" + document.frmSearch.selDayFrom.value;

	csOpenSyainSubWinS('idSyainNm','frmSearch.txtSyainCd',<%=aglngKigyoCd%>,frmSearch.selTenpo.value
		,xDate,<%=agintTenpoKbn%>,'<%=apstrKitenbi%>')
}

//検索実行
function afSearch()
{
	//従業員追加ﾎﾟｯﾌﾟｱｯﾌﾟClose
	asCloseSyainWindow();

	//入力ﾁｪｯｸ処理
	if (afKensakuCheck()==false){
		parent.fraCommand.asDisable(2);
		return false;
	}
	
	parent.fraTitle.ShowWaitWindow(0);
	frmSearch.action="meisai.asp";
	frmSearch.submit();
	frmSearch.action="javascript:void(0);";
	
}

//入力ﾁｪｯｸ処理
function afKensakuCheck(){

	frmSearch.hidDateFrom.value=frmSearch.selYearFrom.value+'/'+frmSearch.selMonthFrom.value+'/'+frmSearch.selDayFrom.value
	frmSearch.hidDateTo.value=frmSearch.selYearTo.value+'/'+frmSearch.selMonthTo.value+'/'+frmSearch.selDayTo.value
	//対象日付(From)の妥当性チェック
	if (asChkDate(frmSearch.selYearFrom,frmSearch.selMonthFrom,frmSearch.selDayFrom)==false) {return false;}
/*	if (frmSearch.hidDateFrom.value<frmSearch.hidSysDate.value){
		alert("過去日付は入力できません");
		return false;}
*/
	//検索条件が従業員か
	if (frmSearch.radKensakuJyouken[1].checked==true){
		//対象日付(To)の妥当性チェック
		if (asChkDate(frmSearch.selYearTo,frmSearch.selMonthTo,frmSearch.selDayTo)==false){return false;}
		//指定範囲のチェック(範囲は1ヶ月以内)
		if (afSysDateCompare()==false) {return false;}
	}
	
	//従業員をクリア
	if (frmSearch.txtSyainCd.value == ""){
		idSyainNm.innerText="";
	}

	//従業員コードの属性チェック
	if (csFuncIsCode(document.frmSearch.txtSyainCd)==false){return false;}

	if (frmSearch.radKensakuJyouken[0].checked==true){
	//検索条件が年月日の場合、店舗コードの入力チェック
		if (frmSearch.selTenpo.value=="NOSELECT"){
			alert("店舗を選択してください");
			frmSearch.selTenpo.focus();
			return false;
		}
	} else {
	//検索条件が従業員の場合、従業員コードの入力チェック
		if (frmSearch.txtSyainCd.value==""){
			alert("従業員コードを入力してください");
			frmSearch.txtSyainCd.focus();
			return false;
		}
	}

	//管理区分の選択数は最大3つまで
	//ただし選択無しが含まれる場合はﾁｪｯｸOK、選択無しは数に含まれない
	var jObject = document.getElementById("idKanriKubunSelector")
	var jLength = jObject.length;
	var jIdx
	var jCount = 0
	var jNoSelect = false;
	for (jIdx = 0; jIdx < jLength; jIdx++){
		if (jObject.options[jIdx].selected == true){
			if (jObject.options[jIdx].value != 'NOSELECT'){
				jCount = jCount + 1
			}else{
				jNoSelect = true;
			}
		}
	}
	if (jCount > 3 && jNoSelect == false){
		alert(cfReplaceMessage(MSG_ERR011, '管理区分','3'));
		frmSearch.selKanriKubun.focus();
		return false;
	}

	//時間指定のチェック
	if (document.frmSearch.txtTimeFrom.value != ''){
		if (afCheckTime(document.frmSearch.txtTimeFrom.value)==false){
			alert('正しい時間を入力してください');
			document.frmSearch.txtTimeFrom.focus();
			return false;
		}
	}
	if (document.frmSearch.txtTimeTo.value != ''){
		if (afCheckTime(document.frmSearch.txtTimeTo.value)==false){
			alert('正しい時間を入力してください');
			document.frmSearch.txtTimeTo.focus();
			return false;
		}
	}
	if (afCheckShiftStartOver(document.frmSearch.txtTimeFrom.value,document.frmSearch.txtTimeTo.value,'<%=apstrShiftStartTime%>')==false){
		alert('時間設定は、シフト開始時間(<%=apstrShiftStartTime%>)をまたがない範囲を入力してください');
		document.frmSearch.txtTimeFrom.focus();
		return false;
	}

	//労働時間のチェック
	if (csFuncIsNumeric2(document.frmSearch.txtWorkTimeFrom,2,2)==false){return false;}
	if (afCheckPlus(document.frmSearch.txtWorkTimeFrom)==false){return false;}
	if (csFuncIsNumeric2(document.frmSearch.txtWorkTimeTo,2,2)==false){return false;}
	if (afCheckPlus(document.frmSearch.txtWorkTimeTo)==false){return false;}
	if (csFuncNumcompare(document.frmSearch.txtWorkTimeFrom,document.frmSearch.txtWorkTimeTo)==false){return false;}

	//休憩時間のチェック
	if (csFuncIsCode(document.frmSearch.txtRestTime)==false){return false;}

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

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}

//時間丸め
function afTimeRound(vControl,vRoundTime,vRoundFlg)
{
var xCnt;
var xMin;
var xHour;
var xFlg;
var xTmpH;
var xTmpM;

	//時・分の設定
	if (vControl.value.substr(0,1)=="."){
		vControl.value= "0" + vControl.value;
	}

	if (vControl.value.search(":")!=-1){
		var tmpTime = vControl.value.split(":");
		xTmpH=tmpTime[0];
		xTmpM=tmpTime[1];
	}else{
		switch (vControl.value.length){
		case 1:
			xTmpH=vControl.value;
			xTmpM=0;
			break;
		case 2:
			xTmpH=vControl.value;
			xTmpM=0;
			break;
		case 3:
			xTmpH=vControl.value.substr(0,1);
			xTmpM=vControl.value.substr(1,2);
			break;
		case 4:
			xTmpH=vControl.value.substr(0,2);
			xTmpM=vControl.value.substr(2,2);
			break;
		default :
			xTmpH=99;
			xTmpM=99;
		}
	}

	//時間の妥当性チェック
	xFlg=false;
	
	if (vControl.value==""){return true}
	if (isNaN(xTmpH) || isNaN(xTmpM)){xFlg=true}
	if (Number(xTmpH)<0 || Number(xTmpH)>23){xFlg=true}
	if (Number(xTmpM)<0 || Number(xTmpM)>59){xFlg=true}
	if (xFlg){
		alert("正しい時間を入力してください")
		vControl.value="";
		vControl.focus();
		return false;
	}

	//時：分に設定
	xHour = Number(xTmpH);
	xCnt = 60 / vRoundTime;
	
	for (i=0;i<xCnt;i++){

		if (vRoundFlg==1){
			if (Number(xTmpM)>=i*vRoundTime && Number(xTmpM)<(i+1)*vRoundTime){
				xMin = i*vRoundTime;
				break;
			}
		}else{
			xMin=0;
			if (Number(xTmpM)>i*vRoundTime && Number(xTmpM)<=(i+1)*vRoundTime){
				xMin = (i+1)*vRoundTime;
				if (Number(xMin)==60){
					xHour = xHour + 1;
					xMin = 0;
					if (Number(xHour)==24){xHour=0}
				}
				break;
			}
		}
	}
	xHour = "0" + String(xHour);
	xMin  = "0" + String(xMin);
	vControl.value = xHour.substr(xHour.length-2,2) + ":" + xMin.substr(xMin.length-2,2);
	return true;
}

//時刻の妥当性ﾁｪｯｸ
function afCheckTime(vValue) {

	if (vValue.indexOf(':',0) == -1){return false;}

	var jHour    = vValue.substr(0, 2);
	var jMinutes = vValue.substr(3, 2);

	//数値ﾁｪｯｸ	
	if (isNaN(jHour)){return false;}
	if (isNaN(jMinutes)){return false;}

	//時間ﾁｪｯｸ
	if(Number(jHour) >= 0 && Number(jHour) <= 24 && Number(jMinutes) >= 0 && Number(jMinutes) <= 59){
		return true;
	}else{
		return false;
	}
}

//ｼﾌﾄ開始時間をまたいでないかのﾁｪｯｸ処理
function afCheckShiftStartOver(vStartValue,vEndValue,vStartTime){

	if (vStartValue != '' && vEndValue != '' && vStartTime != ''){

		var jStart = afFormatTimeToMinute(vStartValue);
		var jEnd   = afFormatTimeToMinute(vEndValue);
		var jTime  = afFormatTimeToMinute(vStartTime);

		if (jStart <= jEnd){
			if (jStart < jTime && jTime < jEnd){return false;}
		}else{
			var jDefault = afFormatTimeToMinute('23:59');
			if (jStart < jTime && jTime < jDefault){return false;}
			if (0 <= jTime && jTime < jEnd){return false;}
		}
	}
	return true;
}

//HH:MMを○分に変換
//※vTimeはHH:MM形式であること
function afFormatTimeToMinute(vTime){

	var jHour    = vTime.substr(0, 2);
	var jMinutes = vTime.substr(3, 2);
	var jReturn  = Number(jHour) * 60 + Number(jMinutes);
	
	return jReturn
}

//正数ﾁｪｯｸ
function afCheckPlus(vObject){

	if (vObject.value < 0){
		alert('マイナスは入力できません');
		vObject.focus();
		return false;
	}
	return true;
}


/*****明細用関数(従業員追加処理)*****/

var SubWinAdd
//従業員検索ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳ開く
function afOpneSyainSubWin_Add(){

var option

	asCloseSyainWindow();

	option = 'width=520,height=550,';
	option = option + 'toolbar=no,menubar=no,scrollbar=no,';
	option = option + 'status=no,location=no,resizable=yes';

	SubWinAdd = window.open('','SubWinAdd',option);
	parent.fraMeisai.document.frmSubShainAdd.submit();
}

//従業員検索ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳを最前面に
function asSetSyainSubWin_Top(){

	if (SubWinAdd != null){
		if (SubWinAdd.closed){
		}else{
			SubWinAdd.focus();
		}
	}
}

//従業員検索ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳ閉じる
function asCloseSyainWindow()
{
	if (SubWinAdd==null){
		return true;
	}
	if (SubWinAdd.closed){
		return true;
	}else{
		SubWinAdd.close();
	}
}

/************************************/

//-->
</script>
<%
End Sub
%>



