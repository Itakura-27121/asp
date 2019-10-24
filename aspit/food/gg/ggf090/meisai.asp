<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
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
<!--#include FILE="../../common/CfxIE.inc"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
    Dim aglngKigyoCd                    '企業コード
    Dim agintKensu                      '表示件数
    Dim agintRcdNumber                  '表示データ先頭
    Dim agintKensakuHoukou              '検索方向
	Dim agstrYearFrom			        '対象年(From)		
	Dim agstrMonthFrom			        '対象月(From)		
	Dim agstrDayFrom			        '対象日(From)
	Dim agstrDateFrom                   '対象年月日(From)		
	Dim agstrYearTo				        '対象年(To)				
	Dim agstrMonthTo			        '対象月(To)		
	Dim agstrDayTo				        '対象日(To)			
	Dim agstrDateTo                     '対象年月日(To)		
    Dim aglngTenpoCd                    '店舗コード
    Dim aglngBumonCd                    '部門コード
    Dim agstrKessanbi                   '決算日
    Dim agintGetsudoFlg                 '月度フラグ

    Dim agstrShimeNengetsu              '在庫締年月
    Dim agintTankaKeisanKbn             '単価計算区分
    Dim agstrSessionID                  'セッションID
    Dim agstrSysDate                    'システム日付

    Dim agstrDataTbl()                  '検索結果データ
    Dim aglngDataCnt                    '検索データ総数
    Dim agstrResultFlg                  '検索結果フラグ
    Dim agEditFlg                       '編集フラグ

    Const COLIDX_SYUKKOBI = 0           '出庫日
    Const COLIDX_TENPOCD = 1            '店舗CD
    Const COLIDX_TENPONM = 2            '店舗名称
    Const COLIDX_BUMONCD = 3            '部門CD
    Const COLIDX_BUMONNM = 4            '部門名称
    Const COLIDX_SYUKKOKINGAKU = 5      '出庫金額

    call asMain

    'JavaScript関数作成
    call cfFormatNumber()
    call csRoundNumber()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain()
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************

    'セッションチェック
    if not cfSessionChk then exit sub

    '情報取得
    call asGetParams

    '単価計算区分の取得
    if afGetShimeNengatsu = false then exit sub
    
    '決算日の取得
    if afGetKessanbi = false then exit sub
    
    'データ取得
    if afGetData = false then exit sub

    'HTML編集
    call asEditHTML

end sub

Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams()
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrWork           'ワーク
    Dim aplngIdx            'ループカウンタ

    '企業コード
    aglngKigyoCd = Session("wk_ComCD")
    'セッションID
    agstrSessionID  = Request("hidSessionID")
    '作成日付
    agstrSysDate = Request("hidSysDate")
    '表示件数
    agintKensu = Request("selHyojiKensuList")
    '検索方向
    agintKensakuHoukou = Request("hidKensakuHoukou")
    '表示データ先頭
    agintRcdNumber = Request("hidRcdNumber")
	'対象年(From)
	agstrYearFrom = Request("selYearFrom")				
	'対象月(From)
	agstrMonthFrom = Request("selMonthFrom")			
	'対象日(From)
	agstrDayFrom = Request("selDayFrom")
	'対象年月日(From)
	agstrDateFrom = agstrYearFrom & "/" & agstrMonthFrom & "/" & agstrDayFrom
	'対象年(To)
	agstrYearTo = Request("selYearTo")					
	'対象月(To)
	agstrMonthTo = Request("selMonthTo")			
	'対象日(To)
	agstrDayTo = Request("selDayTo")					
	'対象年月日(To)
	agstrDateTo = agstrYearTo & "/" & agstrMonthTo & "/" & agstrDayTo
    '店舗コード
    aglngTenpoCd = Request("selTenpo")
    '部門コード
    aglngBumonCd = Request("selBumon")
end sub

function afGetData()
'************************************************************************
'*  関数名　　: function afGetData()
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL                'SQL文
    Dim apstrFrom               '検索範囲(From)
    Dim apstrTo                 '検索範囲(To)
    Dim apstrGetsudo            '検索月度
    Dim apstrShimebi            '締日
    Dim apblnUnionFlg           'UNION判定フラグ
    Dim apstrWork               'ワーク

    afGetData = false

    '指定範囲初期化（画面指定範囲）
    apstrFrom = agstrDateFrom
    
    '締日の取得
    apstrSQL = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd
    select case cfGetSearchData(apstrSQL,apstrShimebi,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		apstrShimebi = ""
	case SQL_NG
		call asErrorHTML(99)
		exit function
    end select

    if apstrShimebi <> "" then
        '締日の算出
        Call csGetGetudoDate(agstrShimeNengetsu,agstrKessanbi,agintGetsudoFlg,apstrWork,apstrShimebi)
        '月度を取得
        Call csGetGetudo(apstrFrom,agstrKessanbi,agintGetsudoFlg,apstrGetsudo)
        '月度の締日を取得
        Call csGetGetudoDate(apstrGetsudo,agstrKessanbi,agintGetsudoFlg,apstrWork,apstrTo)
        if apstrTo > agstrDateTo then
            apstrTo = agstrDateTo
        end if
    end if
       
    apblnUnionFlg = false
    apstrSQL = ""
    Do
        if apstrFrom <= apstrShimebi and apstrShimebi <> "" then
        '指定開始日が締日以前であれば在庫履歴Fの単価を使用
            if apblnUnionFlg = true then
                apstrSQL = apstrSQL & " UNION "
            end if
            'SQL作成
            apstrSQL = apstrSQL & "SELECT G_出庫F.出庫日,G_出庫F.店舗CD,M_店舗.店舗名称,G_出庫F.部門CD"
            apstrSQL = apstrSQL & ",ISNULL(M_部門.部門名称,'未設定')"
            apstrSQL = apstrSQL & ",SUM(G_出庫F.出庫数量 * G_在庫履歴F.単価)"
            apstrSQL = apstrSQL & " FROM ((G_出庫F LEFT JOIN M_部門"
            apstrSQL = apstrSQL & " ON (G_出庫F.企業CD = M_部門.企業CD"
            apstrSQL = apstrSQL & " AND G_出庫F.店舗CD = M_部門.店舗CD"
            apstrSQL = apstrSQL & " AND G_出庫F.部門CD = M_部門.部門CD))"
            apstrSQL = apstrSQL & " LEFT JOIN M_店舗"
            apstrSQL = apstrSQL & " ON (G_出庫F.企業CD = M_店舗.企業CD"
            apstrSQL = apstrSQL & " AND G_出庫F.店舗CD = M_店舗.店舗CD))"
            apstrSQL = apstrSQL & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,企業食材CD"
            if agintTankaKeisanKbn = "0" then
                apstrSQL = apstrSQL & ",当月末最終仕入出庫単価"
            else
                apstrSQL = apstrSQL & ",当月末月別総平均単価"
            end if
            apstrSQL = apstrSQL & " as 単価"
            apstrSQL = apstrSQL & " FROM G_在庫履歴F WHERE 年月 = '" & apstrGetsudo & "')"
            apstrSQL = apstrSQL & " AS G_在庫履歴F"
            apstrSQL = apstrSQL & " ON (G_出庫F.企業CD = G_在庫履歴F.企業CD"
            apstrSQL = apstrSQL & " AND G_出庫F.店舗CD = G_在庫履歴F.店舗CD"
            apstrSQL = apstrSQL & " AND G_出庫F.部門CD = G_在庫履歴F.部門CD"
            apstrSQL = apstrSQL & " AND G_出庫F.企業食材CD = G_在庫履歴F.企業食材CD)"
            apstrSQL = apstrSQL & " WHERE G_出庫F.企業CD = " & aglngKigyoCd
            if aglngTenpoCd <> "NOSELECT" then
                apstrSQL = apstrSQL & " AND G_出庫F.店舗CD = " & aglngTenpoCd
            else
				apstrSQL = apstrSQL & " AND G_出庫F.店舗CD >= 0"
            end if
            if aglngBumonCd <> "NOSELECT" then 
                apstrSQL = apstrSQL & " AND G_出庫F.部門CD = " & aglngBumonCd
            else
				apstrSQL = apstrSQL & " AND G_出庫F.部門CD >= 0"
            end if
            apstrSQL = apstrSQL & " AND G_出庫F.出庫区分 = 1"
            apstrSQL = apstrSQL & " AND G_出庫F.出庫日 BETWEEN '" & apstrFrom & "'"
            apstrSQL = apstrSQL & " AND '" & apstrTo & "'"
            apstrSQL = apstrSQL & " GROUP BY G_出庫F.企業CD,G_出庫F.店舗CD,M_店舗.店舗名称"
            apstrSQL = apstrSQL & ",G_出庫F.部門CD,M_部門.部門名称,G_出庫F.出庫日"
            
            '検索範囲終了
            if apstrTo >= agstrDateTo then
                exit do
            end if
            
            '翌月度開始日を取得
            apstrFrom = Format(DateAdd("d",1,apstrTo),"yyyy/mm/dd")
            '月度を取得
            Call csGetGetudo(apstrFrom,agstrKessanbi,agintGetsudoFlg,apstrGetsudo)
            '月度の締日を取得
            Call csGetGetudoDate(apstrGetsudo,agstrKessanbi,agintGetsudoFlg,apstrWork,apstrTo)
            if apstrTo > agstrDateTo then
                apstrTo = agstrDateTo
            end if
            apblnUnionFlg = true
        else
        '指定開始日が締日を過ぎていれば出庫Fの単価を使用
            if apblnUnionFlg = true then
                apstrSQL = apstrSQL & " UNION "
            end if
            apstrSQL = apstrSQL & "SELECT G_出庫F.出庫日,G_出庫F.店舗CD,M_店舗.店舗名称,G_出庫F.部門CD"
            apstrSQL = apstrSQL & ",ISNULL(M_部門.部門名称,'未設定'),SUM(G_出庫F.出庫金額)"
            apstrSQL = apstrSQL & " FROM ((G_出庫F LEFT JOIN M_部門"
            apstrSQL = apstrSQL & " ON (G_出庫F.企業CD = M_部門.企業CD"
            apstrSQL = apstrSQL & " AND G_出庫F.店舗CD = M_部門.店舗CD"
            apstrSQL = apstrSQL & " AND G_出庫F.部門CD = M_部門.部門CD))"
            apstrSQL = apstrSQL & " LEFT JOIN M_店舗"
            apstrSQL = apstrSQL & " ON (G_出庫F.企業CD = M_店舗.企業CD"
            apstrSQL = apstrSQL & " AND G_出庫F.店舗CD = M_店舗.店舗CD))"
            apstrSQL = apstrSQL & " WHERE G_出庫F.企業CD = " & aglngKigyoCd
            if aglngTenpoCd <> "NOSELECT" then
                apstrSQL = apstrSQL & " AND G_出庫F.店舗CD = " & aglngTenpoCd
            else
				apstrSQL = apstrSQL & " AND G_出庫F.店舗CD >= 0"
            end if
            if aglngBumonCd <> "NOSELECT" then 
                apstrSQL = apstrSQL & " AND G_出庫F.部門CD = " & aglngBumonCd
            else
				apstrSQL = apstrSQL & " AND G_出庫F.部門CD >= 0"
            end if
            apstrSQL = apstrSQL & " AND G_出庫F.出庫区分 = 1"
            apstrSQL = apstrSQL & " AND G_出庫F.出庫日 BETWEEN '" & apstrFrom & "'"
            apstrSQL = apstrSQL & " AND '" & agstrDateTo & "'"
            apstrSQL = apstrSQL & " GROUP BY G_出庫F.企業CD,G_出庫F.店舗CD,M_店舗.店舗名称"
            apstrSQL = apstrSQL & ",G_出庫F.部門CD,M_部門.部門名称,G_出庫F.出庫日"
            exit do
        end if
    Loop
    apstrSQL = apstrSQL & " ORDER BY 1,2,4"
    
    agstrResultFlg = cfMkSearchTbl(apstrSQL,agintKensakuHoukou,agintKensu,agintRcdNumber,aglngDataCnt,agstrDataTbl,true)

    select case agstrResultFlg
    case SQL_SUCCESS
    case SQL_DATA_NONE
    'データ無し処理
        call asErrorHTML(1)
        exit function
    case SQL_NG
    '異常終了
        call asErrorHTML(99)
        exit function
    end select

    afGetData = true

end function

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML()
'*  版数　　　: 001
'*  機能概要　: HTML編集
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim aplngIdx        'ループカウンタ

    agEditFlg = true

    'HTML文作成
%>
    <body>
    <center>
    <form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<!--ボタン・件数部-->
	<%
	'ページ判定処理
	select case agstrResultFlg
	'初回検索時,残りデータ無しの処理
	case BUTTON_NONE
	%>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%">　
					<label style="WIDTH: 75px" width="75px"></label></td>
	<%
	'最後のページのときの処理
	case BUTTON_BACK
	%>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<input type="button" value="前のデータ" name="btnBefore" style="HEIGHT: 23px; WIDTH: 75px" width="75px" 
						onclick="afMeisaiChange(2);"></td>
	<%
	'途中のページのときの処理
	case BUTTON_BOTH
	%>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<input type="button" value="前のデータ" name="btnBefore" style="HEIGHT: 23px; WIDTH: 75px" width="75px" 
						onclick="afMeisaiChange(2);"></td>
	<%
	'最初のページのときの処理
	case BUTTON_NEXT
	%>
		<center>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<label style="WIDTH: 75px" width="75px">
					</label></td>
	<%
	end select
	%>
				<td width="50%" align="center">
					<table width="200px" border="1" cellspacing="0" cellpadding="0"
						   bordercolor		="<% = GG_TABLE_BORDERCOLOR %>" 
						   bordercolordark	="<% = GG_TABLE_BORDERCOLORDARK %>" 
						   bordercolorlight	="<% = GG_TABLE_BORDERCOLORLIGHT %>">
							<tr height="23px">		
							<td nowrap align="center" bgcolor="<% = GG_TABLE_TITLE %>">
								<font color="white">件数：</font>
								<font color="white"><strong><% = aglngDataCnt %></strong></font>
								<font color="white">件（<% = agintRcdNumber/agintKensu+1%> / <% = (Clng(aglngDataCnt)+agintKensu-1)\agintKensu %>ページ）</font></td></tr>	
					</table></td>
				<td width="25%" align="left">

	<%if (agstrResultFlg = BUTTON_BOTH) or (agstrResultFlg = BUTTON_NEXT) then%>
				<input type="button" value="次のデータ" name="btnAfter" style="HEIGHT: 23px; WIDTH: 75px" width="75px" 
					onclick="afMeisaiChange(1);">
				</td></tr>
		</table>			
	<%else%>
				</td></tr>
		</table>			
	<%end if%>

    <table width="750px" border="1" cellspacing="0" cellpadding="0"
           bordercolor      ="<% = GG_TABLE_BORDERCOLOR %>"
           bordercolordark  ="<% = GG_TABLE_BORDERCOLORDARK %>"
           bordercolorlight ="<% = GG_TABLE_BORDERCOLORLIGHT %>">
        <!--見出し部-->
        <tr>
            <td width="20%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                <font color="white">出庫日</font></td>
            <td width="35%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                <font color="white">店舗名</font></td>
            <td width="30%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                <font color="white">部門名</font></td>
            <td width="15%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                <font color="white">出庫金額</font></td>
        <tr>
<%
for aplngIdx = 0 to Ubound(agstrDataTbl,2)
%>
                <!--出庫日-->
                <td height="20px" align="center" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <a href="JavaScript:parent.fraTitle.asOpenWin('<%=agstrDataTbl(COLIDX_SYUKKOBI,aplngIdx)%>'
                    ,<%=agstrDataTbl(COLIDX_TENPOCD,aplngIdx)%>,'<%=agstrDataTbl(COLIDX_TENPONM,aplngIdx)%>'
                    ,<%=agstrDataTbl(COLIDX_BUMONCD,aplngIdx)%>,'<%=agstrDataTbl(COLIDX_BUMONNM,aplngIdx)%>');">
                    <%=agstrDataTbl(COLIDX_SYUKKOBI,aplngIdx)%></a></td>
                <!--店舗CD-->
                <td height="20px" align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_TENPONM,aplngIdx)%><br></td>
                <!--部門CD-->
                <td height="20px" align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_BUMONNM,aplngIdx)%><br></td>
                <!--出庫金額-->
                <td height="20px" align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=FormatNumber(agstrDataTbl(COLIDX_SYUKKOKINGAKU,aplngIdx),0,,,-1)%></td></tr>
<%
next
%>
        </table>
        <!--検索部-->
        <input type="hidden" name="selHyojiKensuList" value="<%=agintKensu%>">              <!--表示件数-->
		<input type="hidden" name="selYearFrom"value="<%=agstrYearFrom%>">				    <!--対象年(From)-->
		<input type="hidden" name="selMonthFrom"value="<%=agstrMonthFrom%>">			    <!--対象月(From)-->
		<input type="hidden" name="selDayFrom"value="<%=agstrDayFrom%>">				    <!--対象日(From)-->
		<input type="hidden" name="selYearTo"value="<%=agstrYearTo%>">					    <!--対象年(To)-->
		<input type="hidden" name="selMonthTo"value="<%=agstrMonthTo%>">				    <!--対象月(To)-->
		<input type="hidden" name="selDayTo"value="<%=agstrDayTo%>">					    <!--対象日(To)-->
        <input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">                     <!--店舗コード-->
        <input type="hidden" name="selBumon" value="<%=aglngBumonCd%>">                     <!--部門コード-->
        <input type="hidden" name="hidKensakuHoukou">                                       <!--検索方向-->
        <input type="hidden" name="hidRcdNumber" value="<%= agintRcdNumber %>">             <!--開始ﾚｺｰﾄﾞ位置-->
        <input type="hidden" name="hidSessionID" value="<%= agstrSessionID %>">             <!--ｾｯｼｮﾝID-->
        <input type="hidden" name="hidSysDate" value="<%= agstrSysDate %>">                 <!--作成日付-->
    </form>
    </center>
    </body>
    </html>
<%
end sub

function afGetShimeNengatsu()
'************************************************************************
'*  関数名　　: function afGetShimeNengatsu() 
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim apstrDataTbl()          '取得データ
    Dim aplngDataCnt            'データ件数

    afGetShimeNengatsu = false
    
    apstrSQL = "SELECT 締年月,単価計算区分 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd
    
	select case cfMkArraySearchData(apstrSQL,aplngDataCnt,apstrDataTbl,True)
    case SQL_SUCCESS
        agstrShimeNengetsu = apstrDataTbl(0,0)
        agintTankaKeisanKbn = apstrDataTbl(1,0)
	case SQL_DATA_NONE
		agstrShimeNengetsu = ""
		agintTankaKeisanKbn = 0
	case SQL_NG
		call asErrorHTML(99)
		exit function
    end select
    
    afGetShimeNengatsu = true
    
end function        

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
    Dim apstrSQL				'SQL文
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

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML()
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrMsg  'エラーメッセージ

    'エラー分別
    select case apintError
    case 1
        apstrMsg = "検索データはありませんでした"
    case 11
        apstrMsg = "更新が終了しました"
    case 99
        apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
    end select

    agEditFlg = false

    'HTML作成
%>
    <body>
    <center>
    <table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
    <tr align="center">
        <td nowrap align="center"><font color="red"><strong><%=apstrMsg%></strong></font>
    </td></tr>
    </table>
    </center>

    </body>
    </html>
<%
end sub
%>
<script language="JavaScript">
<!--
//ページめくり
function afMeisaiChange(apIdx)
{
    //ページめくり
    frmMeisai.action="meisai.asp";
    frmMeisai.target="fraMeisai";
    frmMeisai.hidKensakuHoukou.value=apIdx;
    frmMeisai.submit();
}
-->
</script>