<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索部を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/15 Ver 001 版数を001とする  by 田代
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
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
    '変数宣言
    Dim aglngKigyoCd			        '所属企業コード
    Dim aglngTenpoCd			        '所属店舗コード
    Dim agstrTenpoNm			        '所属店舗名
    Dim agintTenpoKbn			        '店舗区分【0：店舗 1：本部】

	Dim agstrSessionID                  'セッションID   
	Dim agstrSysDate                    'システム日付

    Dim agstrTenpoDataTbl()		        '店舗名保存配列
    Dim agintTenpoDataCnt		        '店舗名保存配列・件数
    Dim agstrBumonDataTbl()             '部門名保存配列
    Dim agintBumonDataCnt               '部門名保存配列・件数
    
    Dim agstrShimeNengetsu              '在庫締年月
    Dim agstrKessanbi                   '決算日
    Dim agintGetsudoFlg                 '月度フラグ
    Dim agstrTaisyoubiFrom              '対象日(From)
    Dim agstrTaisyoubiTo                '対象日(To)

	call asMain()
%>
    
<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    agstrTenpoNm = Session("wk_BrcName")    '店舗名
    
	agstrSessionID	= session.SessionID     'セッションID   
	agstrSysDate = left(cfSetDatetime(),10) 'システム日付

	'店舗区分を取得
	if afGetTenpoKbn() = false then exit sub

	'本部の場合のみ店舗マスタの情報取得
	if (agintTenpoKbn = "1") then
	    if afGetTenpo() = false then exit sub
	else
	    Redim agstrTenpoDataTbl(1,0)		'店舗名保存配列
	    agstrTenpoDataTbl(0,0) = aglngTenpoCd
	    agstrTenpoDataTbl(1,0) = agstrTenpoNm
        agintTenpoDataCnt = 1		        '店舗名保存配列・件数
	end if
	
	'部門マスタの情報取得
	if afGetBumon() = false then exit sub
	
	'決算日の取得
    if afGetKessanbi() = false then exit sub
	
	'在庫コントロールの存在チェック
	if afChkZaikoControl() = false then exit sub
	
	'対象範囲の取得
    Call afSetTaisyouHanni()
	
    'HTML作成
	call asMakeHTML
	
End Sub

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
%>
	<!--HTML本文開始-->
	<body onload="frmSearch.selHyojiKensuList.focus();
<% if agintTenpoKbn = "1" then %>	    
	csChgSecondListValue(frmSearch.selBumon,'0',null,true,true,valBumon,txtBumon,cntBumon);">
<% else %>
	csChgSecondListValue(frmSearch.selBumon,'0',null,false,true,valBumon,txtBumon,cntBumon);">
<% end if %>	
    <form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件-->
	<table width="420px" border="1" cellspacing="1" cellpadding="2" align="center" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<!--検索結果表示件数-->
		<tr>
			<td nowrap width="60px" bgcolor="<% = GG_TABLE_TITLE %>">
			    <font color="white">表示件数</font></td>
			<td nowrap width="185px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<select id="selHyojiKensuList" name="selHyojiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>
				<font color="black">件</font></td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="80px">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" name="btnReset" 
				onclick="reset();afSetDefault();"></td></tr>
		<!--出庫日-->
	    <tr>
		    <td nowrap width="60px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">出庫日</font></td>
		    <td nowrap width="230px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
<% call afCrtHtml_InputDate("selYearFrom","selMonthFrom","selDayFrom","lblFromYoubi","afGetYoubi_From()")%>
                ～<br>
<% call afCrtHtml_InputDate("selYearTo","selMonthTo","selDayTo","lblToYoubi","afGetYoubi_To()")%>
	    <!--店舗データ-->
		<tr> 
			<td width="60px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">店舗名</font></td> 
			<td width="170px" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
<% if agintTenpoKbn = "1" then %>	    
				<select name="selTenpo" style="WIDTH:100%" size="1" onchange="
				 csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,null
				 ,true,true,valBumon,txtBumon,cntBumon);
				 ">
<% call csMakeList(agstrTenpoDataTbl,0,1,"NOSELECT",true,agintTenpoDataCnt) %>
				</select>
<% else %>
                <%=agstrTenpoNm%>
                <input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">    
<% end if %>
            </td>    
        <!--部門名-->
			<td width="60px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">部門名</font></td>
			<td width="170px" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selBumon" style="WIDTH:100%" size="1">
				</select></td></tr>
	</table>	

	<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
    <input type="hidden" name="hidSysDate" value="<%= Format(now,"yyyy/mm/dd")%>">
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidUpFlg" value="0">
	<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidSysDate" value="<% = agstrSysDate %>">				
	</form>
	</body>
	</html>
<%
End Sub

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND	M_店舗.店舗CD = " & aglngTenpoCd
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,True)
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpo = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,店舗名称 "
	apstrSQL = apstrSQL & " FROM M_店舗 "
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 店舗CD"

	select case cfMkArraySearchData(apstrSQL,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo = true
End function

function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetBumon = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,部門CD,部門名称"
	apstrSQL = apstrSQL & " FROM M_部門"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " UNION SELECT 店舗CD,0 AS 部門CD,'未設定' AS 部門名称"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 店舗CD,部門CD"

	select case cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valBumon"								        '部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBumon"									        '部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBumon"								        '部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoDataTbl,cgintFirst)					        '配列セット(店舗)
	call csMoveArray(agstrBumonDataTbl,cgintSecond)					        '配列セット(部門)
	call csMakeSecondArray(SQL_SUCCESS,agintTenpoDataCnt,0,0,1,2)	        'Java配列セット
	call csChgSecondListValue
	
	afGetBumon = true

End function

function afGetKessanbi()
'************************************************************************
'*  関数名　　: function afGetKessanbi()
'*  版数　　　: 001
'*  機能概要　: 決算日の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL                'SQL文
    Dim apintTempDataCnt        'データ件数
    Dim apstrTempDataTbl()      'データ

    afGetKessanbi = false

    '店舗マスタからデータ取得
    apstrSQL = "SELECT 決算日,月度ﾌﾗｸﾞ"
    apstrSQL = apstrSQL & " FROM M_企業"
    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd

    select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,True)
    case SQL_DATA_NONE
    '検索データ無し
        call asErrorHTML(2)
        exit function
    case SQL_NG
    'エラー
        call asErrorHTML(99)
        exit function
    end select

    agstrKessanbi = Right("00" & apstrTempDataTbl(0,0),2)       '決算日
    agintGetsudoFlg = apstrTempDataTbl(1,0)                     '月度ﾌﾗｸﾞ

    afGetKessanbi = true

end function

function afChkZaikoControl()
'************************************************************************
'*  関数名　　: function afChkZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

    afChkZaikoControl = false
    
    apstrSQL = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd
    
    select case cfGetSearchData(apstrSQL,agstrShimeNengetsu,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		call asErrorHTML(3)
		exit function
	case SQL_NG
		call asErrorHTML(99)
		exit function
    end select
    
    afChkZaikoControl = true
    
end function

sub afSetTaisyouHanni()
'************************************************************************
'*  関数名　　: sub afSetTaisyouHanni()
'*  版数　　　: 001
'*  機能概要　: 対象範囲の設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrShimebi        '締日
    Dim apstrGetsudo        '月度
    Dim apstrWork           'ワーク

    if agstrShimeNengetsu <> "" then
    '在庫締が行われている
        '対象範囲From(締年月の翌月度の開始日)
        Call csGetGetudoDate(LEFT(DATEADD("m",1,agstrShimeNengetsu & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,agstrTaisyoubiFrom,apstrWork)
        '対象範囲To(締年月の翌々月度の終了日)
        Call csGetGetudoDate(LEFT(DATEADD("m",2,agstrShimeNengetsu & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,apstrWork,agstrTaisyoubiTo)
    else
    '在庫締が行われてない
        'システム日付の月度を取得
        Call csGetGetudo(Format(now,"yyyy/mm/dd"),agstrKessanbi,agintGetsudoFlg,apstrGetsudo)
        '対象範囲From(システム日付の前月度の開始日)
        Call csGetGetudoDate(LEFT(DATEADD("m",-1,apstrGetsudo & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,agstrTaisyoubiFrom,apstrWork)
        '対象範囲To(システム日付の月度の終了日)
        Call csGetGetudoDate(apstrGetsudo,agstrKessanbi,agintGetsudoFlg,apstrWork,agstrTaisyoubiTo)
    end if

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
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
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
    Response.Write("<select name='" & apstrYear & "' size='1' style='HEIGHT: 20px; WIDTH: 55px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf) 
    for aplngIdx = aplngNow_Year - ZAIKO_YEARRANGE to  aplngNow_Year
        if aplngIdx = aplngNow_Year then
		    Response.Write("    <option value=" & aplngIdx & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & aplngIdx & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>年" & vbCrLf)
    '月
    Response.Write("<select name='" & apstrMounth & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf)
    for aplngIdx = 1 to 12
        if aplngIdx = aplngNow_Month then
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>月" & vbCrLf)
    '日
    Response.Write("<select name='" & apstrDate & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf)
    for aplngIdx = 1 to 31
        if aplngIdx = aplngNow_Day then
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>日" & vbCrLf)
    '曜日
    Response.Write("<font id='" & apstrYoubi & "'>" & aplngNow_Week & "</font>" & vbCrLf)

	afCrtHtml_InputDate = apstrHtml

end function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<script language="JavaScript">
<!--
//検索実行
function afSearch()
{
    if (afErrorChk() == false){return;}
	parent.fraList.frmSearch.submit();
}

//初期値設定
function afSetDefault()
{
    afGetYoubi_From();
    afGetYoubi_To();
<% if agintTenpoKbn = "1" then %>	    
	csChgSecondListValue(frmSearch.selBumon,'0',null,true,true,valBumon,txtBumon,cntBumon);
<% else %>
	csChgSecondListValue(frmSearch.selBumon,'0',null,false,true,valBumon,txtBumon,cntBumon);
<% end if %>	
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

//検索実行
function afErrorChk()
{
    var apstrDate;

	//対象日付(From)の妥当性チェック
	if (asChkDate(frmSearch.selYearFrom,frmSearch.selMonthFrom,frmSearch.selDayFrom)==false){return false;}

	//対象日付(To)の妥当性チェック
	if (asChkDate(frmSearch.selYearTo,frmSearch.selMonthTo,frmSearch.selDayTo)==false){return false;}

	//指定範囲のチェック
	if (afSysDateCompare()==false){return false;}

    //未来日付は指定できない
    apstrDate = frmSearch.selYearFrom.value + "/" + frmSearch.selMonthFrom.value + "/" + frmSearch.selDayFrom.value;
    if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
        alert("未来日付は指定できません");
        frmSearch.selYearFrom.focus();
        return false;
    }
    
    //在庫管理日付範囲以外は指定できない
    if (apstrDate > "<%=agstrTaisyoubiTo%>"){
        alert("在庫管理日付範囲以外の入力はできません");
        frmSearch.selYearFrom.focus();
        return false;
    }
    
    //未来日付は指定できない
    apstrDate = frmSearch.selYearTo.value + "/" + frmSearch.selMonthTo.value + "/" + frmSearch.selDayTo.value;
    if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
        alert("未来日付は指定できません");
        frmSearch.selYearTo.focus();
        return false;
    }
    
    //在庫管理日付範囲以外は指定できない
    if (apstrDate > "<%=agstrTaisyoubiTo%>"){
        alert("在庫管理日付範囲以外の入力はできません");
        frmSearch.selYearTo.focus();
        return false;
    }
}

//検索実行（新規ボタン押下時）
function afErrorChk_From()
{
    var apstrDate;

	//対象日付(From)の妥当性チェック
	if (asChkDate(frmSearch.selYearFrom,frmSearch.selMonthFrom,frmSearch.selDayFrom)==false){return false;}

    //未来日付は指定できない
    apstrDate = frmSearch.selYearFrom.value + "/" + frmSearch.selMonthFrom.value + "/" + frmSearch.selDayFrom.value;
    if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
        alert("未来日付は指定できません");
        frmSearch.selYearFrom.focus();
        return false;
    }
    
    return true;

}

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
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
	
	return true;
}
-->
</script>