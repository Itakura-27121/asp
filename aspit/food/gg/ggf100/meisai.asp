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
    Dim agintKensakuHoukou              '検索方向
    Dim agintRcdNumber                  '表示データ先頭
    Dim agintKensakuJyouken             '検索条件
    Dim agintKensakuJyouken2            '検索条件2
    Dim agstrYear                       '年
    Dim agstrMonth                      '月
    Dim agstrDay                        '日
    Dim agstrSyukkobi                   '出庫日
    Dim aglngTenpoCd                    '店舗コード
    Dim aglngBumonCd                    '部門コード
    Dim aglngHattyuuBunruiCd            '発注分類コード
    Dim aglngHattyuuBunruiKbn           '発注分類登録区分
    Dim aglngDaiBunruiCd                '大分類コード
    Dim aglngTyuuBunruiCd               '中分類コード
    Dim agblnReadOnly                   '読込専用
    
    Dim agstrSessionID                  'セッションID
    Dim agstrSysDate                    'システム日付

    Dim agstrProcID                     'プログラムID

    Dim agstrShimeNengetsu              '在庫締年月
    Dim agstrKessanbi                   '決算日
    Dim agintGetsudoFlg                 '月度フラグ
    Dim agstrTaisyoubiFrom              '対象日(From)
    Dim agstrTaisyoubiTo                '対象日(To)
    Dim agstrErrMsg                     'エラーメッセージ

    Dim agstrDataTbl()                  '検索結果データ
    Dim aglngDataCnt                    '検索データ総数
    Dim aglngMeisaiCnt                  '明細行数
    Dim agstrResultFlg                  '検索結果フラグ
    Dim agEditFlg                       '編集フラグ

    Const COLIDX_SYOKUZAICD = 0         '食材CD
    Const COLIDX_SYOKUZAINM = 1         '食材名称
    Const COLIDX_SUURYOU = 2            '出庫数量
    Const COLIDX_TANNI = 3              '単位
    Const COLIDX_TANKA = 4              '単価
    Const COLIDX_KINGAKU = 5            '金額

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

    '検索実行時はワーク作成
    if (agintKensakuHoukou = "0") then
        '決算日の取得
        if afGetKessanbi() = false then exit sub
        '締年月の取得
        if afGetShimeNengatsu() = false then exit sub
        '対象範囲の取得
        Call afSetTaisyouHanni()
        'ワークファイル作成
        if afCreateWkData() = false then exit sub
    end if

    select case Request("hidUpFlg")
    case "0"
        'データ取得
        if afGetData = false then exit sub
        'HTML編集
        call asEditHTML
    case "1"
        'ワーク更新
        if afWkUpdate = false then exit sub
        'データ取得
        if afGetData = false then exit sub
        'HTML編集
        call asEditHTML
    case "2"
        'ワーク更新
        if afWkUpdate = false then exit sub
        'データ更新
        if afUpdate = false then exit sub
        '結果表示
        asErrorHTML(11)
    end select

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
    agintKensu = 10
    '検索方向
    agintKensakuHoukou = Request("hidKensakuHoukou")
    '表示データ先頭
    agintRcdNumber = Request("hidRcdNumber")
    '検索条件
    agintKensakuJyouken = Request("radKensakuJyouken")
    agintKensakuJyouken2 = Request("radKensakuJyouken2")
    '出庫日
    agstrYear = Request("selYear")
    agstrMonth = Request("selMonth")
    agstrDay = Request("selDay")
    agstrSyukkobi = agstrYear & "/" & agstrMonth & "/" & agstrDay
    '店舗コード
    aglngTenpoCd = Request("selTenpo")
    '部門コード
    aglngBumonCd = Request("selBumon")
    '発注分類コード
    aglngHattyuuBunruiCd = Request("selHattyuuBunrui")
    if Left(aglngHattyuuBunruiCd,1) = "G" then
        aglngHattyuuBunruiCd = Mid(aglngHattyuuBunruiCd,2)
        aglngHattyuuBunruiKbn = 1
    else
        aglngHattyuuBunruiKbn = 0
    end if
    '大分類コード
    aglngDaiBunruiCd = Request("selDaiBunrui")
    if aglngDaiBunruiCd = "" or aglngDaiBunruiCd = "NOSELECT" then
        aglngDaiBunruiCd = -1
    end if
    '中分類コード
    aglngTyuuBunruiCd = Request("selTyuuBunrui")
    if aglngTyuuBunruiCd = "" or aglngTyuuBunruiCd = "NOSELECT" then
        aglngTyuuBunruiCd = -1
    end if
    'プログラムID
    agstrProcID = Request("hidProcID")          
    '読込専用
    agblnReadOnly = Request("hidReadOnly")
    '明細件数
    aglngMeisaiCnt = Request("hidMeisaiCnt")
    '決算日
    agstrKessanbi = Request("hidKessanbi")
    '月度フラグ
    agintGetsudoFlg = Request("hidGetsudoFlg")
end sub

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

function afGetShimeNengatsu()
'************************************************************************
'*  関数名　　: function afGetShimeNengatsu()
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL                'SQL文

    afGetShimeNengatsu = false

    apstrSQL = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd

    select case cfGetSearchData(apstrSQL,agstrShimeNengetsu,true)
    case SQL_SUCCESS
    case SQL_DATA_NONE
        agstrShimeNengetsu = ""
    case SQL_NG
        call asErrorHTML(99)
        exit function
    end select

    afGetShimeNengatsu = true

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

    agblnReadOnly = 0
    '一覧から起動された場合、更新可能かどうかをチェック
    if (agstrTaisyoubiTo < agstrSyukkobi) OR (agstrTaisyoubiFrom > agstrSyukkobi) then
        agblnReadOnly = 1
    end if

end sub

function afCreateWkData()
'************************************************************************
'*  関数名　　: function afCreateWkData()
'*  版数　　　: 001
'*  機能概要　: ワーク作成
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apobjCommand            'ｺﾏﾝﾄﾞ
    Dim apstrSQL                'SQL文
    Dim apstrSyoriGetsudoFrom   '処理月度
    Dim apstrMinGetsudo         '年月

    afCreateWkData=false

    'システム日付・セッションID取得
    agstrSysDate = cfSetDatetime()

    'DB接続
    call cfConnectDatabase

    'オブジェクト生成
    Set apobjCommand = Server.CreateObject ("ADODB.Command")

    'ワーク作成
    With apobjCommand
        'ｺﾈｸﾄ
        Set .ActiveConnection = objConn
        'TimeOut時間の設定
        .CommandTimeout = SQL_TIMEOUT
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = 4
        'ｽﾄｱﾄﾞ名設定
        .CommandText = "PG_出庫入力取得"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("Return_Value",3,4)                             '結果戻り値
        .Parameters.Append .CreateParameter("KigyouCd",3,1,,aglngKigyoCd)                   '企業CD
        .Parameters.Append .CreateParameter("Syukkobi",200,1,10,agstrSyukkobi)              '出庫日
        .Parameters.Append .CreateParameter("TenpoCd",3,1,,aglngTenpoCd)                    '店舗CD
        .Parameters.Append .CreateParameter("BumonCd",3,1,,aglngBumonCd)                    '部門CD
        .Parameters.Append .CreateParameter("HattyuuBunruiCd",3,1,,aglngHattyuuBunruiCd)    '発注分類CD
        .Parameters.Append .CreateParameter("TourokuKbn",3,1,,aglngHattyuuBunruiKbn)        '発注分類区分
        .Parameters.Append .CreateParameter("DaibunruiCd",3,1,,aglngDaiBunruiCd)            '大分類CD
        .Parameters.Append .CreateParameter("TyuubunruiCd",3,1,,aglngTyuuBunruiCd)          '中分類CD
        .Parameters.Append .CreateParameter("SessionID",200,1,20,agstrSessionID)            'ｾｯｼｮﾝID
        .Parameters.Append .CreateParameter("SysDate",200,1,19,agstrSysDate)                '作成日時
        .Parameters.Append .CreateParameter("KensakuJyouken",3,1,,agintKensakuJyouken)      '検索条件
        .Parameters.Append .CreateParameter("KensakuJyouken2",3,1,,agintKensakuJyouken2)    '検索条件2

        Err.number = 0

        '実行
        .Execute

        If Err.number <> 0 Then
            call asErrorHTML(99)
            exit function
        End If

    End With

    'ｵﾌﾞｼﾞｪｸﾄ解放
    Set apobjCommand = Nothing

    '締が行われていないデータの存在チェック
    apstrSQL = "SELECT MIN(年月) FROM WG_出庫入力"
    apstrSQL = apstrSQL & " WHERE SESSIONID ='" & agstrSessionID & "'"
    apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
    apstrSQL = apstrSQL & " AND 年月 <> ''"
    select case cfGetSearchData(apstrSQL,apstrMinGetsudo,true)
    case SQL_SUCCESS
        Call csGetGetudo(agstrSyukkobi,agstrKessanbi,agintGetsudoFlg,apstrSyoriGetsudoFrom)
        apstrSyoriGetsudoFrom = Left(Format(DateAdd("m",-1,apstrSyoriGetsudoFrom & "/01"),"yyyy/mm/dd"),7)
        if apstrMinGetsudo < apstrSyoriGetsudoFrom then
            agstrErrMsg = Left(apstrMinGetsudo,4) & "年" & Right(apstrMinGetsudo,2) & "月度"
		    call asErrorHTML(2)
		    exit function
        end if
	case SQL_DATA_NONE
	case SQL_NG
		call asErrorHTML(99)
		exit function
    end select

    afCreateWkData = true

end function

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
    Dim apintResultFlg          '戻り値

    afGetData = false

    apstrSQL = "SELECT 企業食材CD,企業食材名称,出庫数量"
    apstrSQL = apstrSQL & ",単位名称,出庫単価,出庫金額"
    apstrSQL = apstrSQL & " FROM WG_出庫入力"
    apstrSQL = apstrSQL & " WHERE SESSIONID ='" & agstrSessionID & "'"
    apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
    if agintKensakuJyouken = "0" then
        apstrSQL = apstrSQL & " ORDER BY 優先順位,企業食材CD"
    else
        apstrSQL = apstrSQL & " ORDER BY 大分類CD,中分類CD,企業食材CD"
    end if    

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
    <body
<% if agblnReadOnly = "0" then %>
     onload="asReloadCommandAsp('1');frmMeisai.txtSyukkoSuu[0].focus();frmMeisai.txtSyukkoSuu[0].select();"
<% end if %>     
     >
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

        <table width="780px" border="1" cellspacing="0" cellpadding="0"
               bordercolor      ="<% = GG_TABLE_BORDERCOLOR %>"
               bordercolordark  ="<% = GG_TABLE_BORDERCOLORDARK %>"
               bordercolorlight ="<% = GG_TABLE_BORDERCOLORLIGHT %>">
            <!--見出し部-->
            <tr>
                <td width="15%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">食材コード</font></td>
                <td width="36%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">食材名</font></td>
                <td width="15%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">出庫数量</font></td>
                <td width="7%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">単位</font></td>
                <td width="15%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">単価</font></td>
                <td width="12%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                    <font color="white">金額</font></td></tr>
<%
aglngMeisaiCnt = 0
for aplngIdx = 0 to Ubound(agstrDataTbl,2)
%>
            <tr height="25px">
                <!--食材CD-->
                <td align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_SYOKUZAICD,aplngIdx)%></td>
                <!--食材名-->
                <td align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_SYOKUZAINM,aplngIdx)%></td>
                <!--出庫数量-->
                <td align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
<% if agblnReadOnly = "1" then %>
                    <%=FormatNumber(agstrDataTbl(COLIDX_SUURYOU,aplngIdx),3)%>
<% else %>                
                    <input name="txtSyukkoSuu" style="text-align:right" style="WIDTH:100%"
                    maxlength="15" value="<%=FormatNumber(agstrDataTbl(COLIDX_SUURYOU,aplngIdx),3)%>"
                    onchange="asChgSyukkoSuu(<%=aglngMeisaiCnt%>,false);
                    hidUpFlg_Row[<%=aglngMeisaiCnt%>].value='1';hidUpFlg.value='1'">
<% end if %>
                </td>
                <!--単位-->
                <td align="center" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=cfSetSpace(agstrDataTbl(COLIDX_TANNI,aplngIdx))%></td>
                <!--単価-->
                <td align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=FormatNumber(agstrDataTbl(COLIDX_TANKA,aplngIdx),2)%></td>
                <input type="hidden" name="hidSyukkoTanka" value="<%=agstrDataTbl(COLIDX_TANKA,aplngIdx)%>">
                <!--金額-->
                <td align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <span id="spnSyukkoKingaku">
                        <%=FormatNumber(agstrDataTbl(COLIDX_KINGAKU,aplngIdx),0)%></span></td></tr>
                <input type="hidden" name="hidSyukkoKingaku" value="<%=FormatNumber(agstrDataTbl(COLIDX_KINGAKU,aplngIdx),0)%>">
                <!--食材CD-->
                <input type="hidden" name="hidSyokuzaiCd" value="<%=agstrDataTbl(COLIDX_SYOKUZAICD,aplngIdx)%>">
                <!--更新フラグ-->
                <input type="hidden" name="hidUpFlg_Row" value="0">
<%
        aglngMeisaiCnt = aglngMeisaiCnt + 1
next
%>
            <!--ダミー-->
            <!--出庫数量-->
            <input type="hidden" name="txtSyukkoSuu">
            <!--単価-->
            <input type="hidden" name="hidSyukkoTanka">
            <!--金額-->
            <span id="spnSyukkoKingaku"></span>
            <input type="hidden" name="hidSyukkoKingaku">
            <!--食材CD-->
            <input type="hidden" name="hidSyokuzaiCd">
            <!--更新フラグ-->
            <input type="hidden" name="hidUpFlg_Row" value="0">
        </table>
        <!--検索部-->
        <input type="hidden" name="radKensakuJyouken" value="<%=agintKensakuJyouken%>">     <!--検索条件-->
        <input type="hidden" name="selYear" value="<%=agstrYear%>">                         <!--出庫日(年)-->
        <input type="hidden" name="selMonth" value="<%=agstrMonth%>">                       <!--出庫日(月)-->
        <input type="hidden" name="selDay" value="<%=agstrDay%>">                           <!--出庫日(日)-->
        <input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">                     <!--店舗コード-->
        <input type="hidden" name="selBumon" value="<%=aglngBumonCd%>">                     <!--部門コード-->
        <input type="hidden" name="selDaiBunrui" value="<%=aglngDaiBunruiCd%>">             <!--大分類コード-->
        <input type="hidden" name="selTyuuBunrui" value="<%=aglngTyuuBunruiCd%>">           <!--中分類コード-->
        <input type="hidden" name="hidKensakuHoukou">                                       <!--検索方向-->
        <input type="hidden" name="hidRcdNumber" value="<%= agintRcdNumber %>">             <!--開始ﾚｺｰﾄﾞ位置-->
        <input type="hidden" name="hidUpFlg" value="0">                                     <!--更新フラグ-->
        <input type="hidden" name="hidSessionID" value="<%= agstrSessionID %>">             <!--ｾｯｼｮﾝID-->
        <input type="hidden" name="hidSysDate" value="<%= agstrSysDate %>">                 <!--作成日付-->
        <input type="hidden" name="hidMeisaiCnt" value="<%=aglngMeisaiCnt%>">               <!--表示明細行数-->
	    <input type="hidden" name="hidReadOnly" value="<% = agblnReadOnly %>">              <!--読込専用フラグ-->
	    <input type="hidden" name="hidProcID" value="<% = agstrProcID %>">                  <!--プログラムID-->
    </form> 
    </center>
    </body>
    </html>
<%
end sub

function afWkUpdate()
'************************************************************************
'*  関数名　　: function afWkUpdate()
'*  版数　　　: 001
'*  機能概要　: ワークファイル更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL            'SQL
    Dim aplngIdx            'ループカウンタ
    Dim apintRecCont        '更新レコード件数

    On Error Resume Next

    afWkUpdate = false
    
	'データベース接続
	call cfConnectDatabase

    for aplngIdx = 1 to aglngMeisaiCnt
        '変更された行のみ更新
        if Request("hidUpFlg_Row")(aplngIdx) = "1" then
            'SQL作成
            apstrSQL = "UPDATE WG_出庫入力 SET"
            apstrSQL = apstrSQL & " 処理区分=1"
            apstrSQL = apstrSQL & ",出庫数量=" & CCur(Request("txtSyukkoSuu")(aplngIdx))
            apstrSQL = apstrSQL & ",出庫金額=" & CCur(Request("hidSyukkoKingaku")(aplngIdx))
            apstrSQL = apstrSQL & " WHERE SESSIONID ='" & agstrSessionID & "'"
            apstrSQL = apstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
            apstrSQL = apstrSQL & " AND 企業食材CD = '" & Request("hidSyokuzaiCd")(aplngIdx) & "'"
            '実行
    	    objConn.EXECUTE apstrSQL,apintRecCont
    	    'エラー
    	    if err<>0 then
    	        call asErrorHTML(99)
    	        exit function
    	    end if
    	end if
	next    
	
	'データベース接続解除
	call cfCloseDatabase

    afWkUpdate = true
    
end function

function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apobjCommand            'ｺﾏﾝﾄﾞ
    Dim apstrSQL                'SQL文

    afUpdate=false

    'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
    On Error Resume Next

    'DB接続
    call cfConnectDatabase

    'オブジェクト生成
    Set apobjCommand = Server.CreateObject ("ADODB.Command")

    'ワーク作成
    With apobjCommand
        'ｺﾈｸﾄ
        Set .ActiveConnection = objConn
        'TimeOut時間の設定
        .CommandTimeout = SQL_TIMEOUT
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = 4
        'ｽﾄｱﾄﾞ名設定
        .CommandText = "PG_出庫入力更新"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("Return_Value",3,4)                         '結果戻り値
        .Parameters.Append .CreateParameter("KigyouCd",3,1,,aglngKigyoCd)               '企業CD
        .Parameters.Append .CreateParameter("Syukkobi",200,1,10,agstrSyukkobi)          '出庫日
        .Parameters.Append .CreateParameter("TenpoCd",3,1,,aglngTenpoCd)                '店舗CD
        .Parameters.Append .CreateParameter("BumonCd",3,1,,aglngBumonCd)                '部門CD
        .Parameters.Append .CreateParameter("SessionID",200,1,20,agstrSessionID)        'ｾｯｼｮﾝID
        .Parameters.Append .CreateParameter("SysDate",200,1,19,agstrSysDate)            '作成日時
        .Parameters.Append .CreateParameter("UserID",200,1,8,Session("LogonID"))        'ﾕｰｻﾞID
        .Parameters.Append .CreateParameter("Update",200,1,19,cfSetDatetime())          '更新日付

        Err.number = 0

        '実行
        .Execute

        If Err.number <> 0 OR .Parameters("Return_Value").value = -1 Then
            call asErrorHTML(99)
            exit function
        End If

    End With

    'ｵﾌﾞｼﾞｪｸﾄ解放
    Set apobjCommand = Nothing

    afUpdate = true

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
    case 2
        apstrMsg = agstrErrMsg & "の在庫締処理が行われていません"
    case 11
        apstrMsg = "更新が終了しました"
    case 99
        apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
    end select

    agEditFlg = false

    'HTML作成
%>
    <body onload="asReloadCommandAsp('');">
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
//更新ボタンの活性・非活性制御
function asReloadCommandAsp(apintParam)
{
    parent.fraCommand.location.href="command.asp?hidCommandPhase=" + apintParam + "&hidProcID=<%=agstrProcID%>";
}
//ページめくり
function afMeisaiChange(apIdx)
{
    //エラーチェック
    if (afChkError() == false){return;}
    //ページめくり
    frmMeisai.action="meisai.asp";
    frmMeisai.target="fraMeisai";
    frmMeisai.hidKensakuHoukou.value=apIdx;
    frmMeisai.submit();
}
<% if agEditFlg = true then %>
//更新
function afUpdate()
{
    //エラーチェック
    if (afChkError() == false){return;}
	//更新確認
	<% csAskEdit "document.frmMeisai.txtSyukkoSuu[0]" %>
    //更新
    frmMeisai.hidUpFlg.value = "2";
    frmMeisai.action="meisai.asp";
    frmMeisai.target="fraMeisai";
    frmMeisai.submit();
}
//エラーチェック
function afChkError()
{
<% if agblnReadOnly = "0" then %>
    for (aplngIdx=0;aplngIdx<<%=aglngMeisaiCnt%>;aplngIdx++)
    {
        //出庫数量チェック
        if(asChgSyukkoSuu(aplngIdx,true)==false){return false;};
    }
<% end if %>
    return true;
}
//出庫数量チェック
function asChgSyukkoSuu(aplngIdx,aplngMsgFlg)
{
    var aplngSyukkoSuu;

    //数値チェック
    if (afIsNumeric(frmMeisai.txtSyukkoSuu[aplngIdx],9,3,true,aplngMsgFlg)==false){
        frmMeisai.hidSyukkoKingaku[aplngIdx].value = "0";
        spnSyukkoKingaku[aplngIdx].innerText = "0";
        return false;
    }
    aplngSyukkoSuu = frmMeisai.txtSyukkoSuu[aplngIdx].value;
    
    //フォーマット
    cfFormatNumber(frmMeisai.txtSyukkoSuu[aplngIdx],9,3)
    
    //金額の計算
    frmMeisai.hidSyukkoKingaku[aplngIdx].value
        = eval(aplngSyukkoSuu) * eval(frmMeisai.hidSyukkoTanka[aplngIdx].value);
    frmMeisai.hidSyukkoKingaku[aplngIdx].value 
        = csRoundNumber(frmMeisai.hidSyukkoKingaku[aplngIdx].value,1,1);
        
    //金額の数値チェック
    if (frmMeisai.hidSyukkoKingaku[aplngIdx].value > 99999999){
        if (aplngMsgFlg == true){
            alert("規定以上の数値を入力しています");
		    frmMeisai.txtSyukkoSuu[aplngIdx].focus();
		}
		frmMeisai.hidSyukkoKingaku[aplngIdx].value = "0";
        spnSyukkoKingaku[aplngIdx].innerText = "0";
        return false;
    }    

    //フォーマット
    frmMeisai.hidSyukkoKingaku[aplngIdx].value =
        cfChgNumToStr(frmMeisai.hidSyukkoKingaku[aplngIdx].value);

    //金額の表示
    spnSyukkoKingaku[aplngIdx].innerText = frmMeisai.hidSyukkoKingaku[aplngIdx].value;
    
    return true;
}

//数値チェック
function afIsNumeric(obj,aplngSeisuuKeta,aplngSyousuuKeta,apblnMinusFlg,apblnMsgFlg)
{
    var aplngValue;         //チェック値
    var aplngSeisu;         //整数部
    var aplngSyosu;         //小数部
    var apstrFugou;         //符号
    var aplngDotCnt=0;      //ドット数

    //全角→半角
    asToHankaku(obj);

    //オブジェクトより値を取得
    aplngValue = obj.value;

    //数値チェック
    if (aplngValue == "") {
        aplngValue = "0";
    }else{
        //カンマをいったん削除
        aplngValue = obj.value;
        while(aplngValue.search(",") != -1){
            aplngValue = aplngValue.replace(",", "");
        }

        //半角全角スペースを削除
        while(aplngValue.search("[ 　]") != -1){
            aplngValue = aplngValue.replace(" ", "").replace("　", "");
        }

        //先頭に符号があるなら一時退避させる
        if (aplngValue.charAt(0) == "+" || aplngValue.charAt(0) == "-"){
            apstrFugou = aplngValue.charAt(0);
            aplngValue = aplngValue.slice(1,99);
        }

        //先頭が"0"なら取り除く
        while (aplngValue.charAt(0) == "0"){
            aplngValue = aplngValue.slice(1,99)
        }
        if (aplngValue == ""){
            aplngValue = "0";
        }

        //先頭が"."なら0を先頭に加える
        if (aplngValue.charAt(0) == "."){
            aplngValue = "0" + aplngValue;
        }

        //最後が"."なら"."を取り除く
        if (aplngValue.charAt(aplngValue.length) == "."){
            aplngValue = aplngValue.slice(1,eval(aplngValue.length) - 1);
        }

        for (i=0; i<aplngValue.length; i++){
            if ("0123456789.".indexOf(aplngValue.charAt(i),0) < 0){
                if(apblnMsgFlg == true){
                    alert("正しい数値を入力してください");
                    obj.focus();
                    obj.select();
                }
                return false;
            }
            if (aplngValue.charAt(i) == "."){
                aplngDotCnt = aplngDotCnt + 1;
            }
            if (aplngDotCnt == 2){
                if(apblnMsgFlg == true){
                    alert("正しい数値を入力してください");
                    obj.focus();
                    obj.select();
                }
                return false;
            }
        }

        //整数部桁数チェック
        aplngSeisu = Math.floor(aplngValue)
        if (("" + aplngSeisu).length > aplngSeisuuKeta){
            if(apblnMsgFlg == true){
                alert("規定以上の数値を入力しています");
                obj.focus();
                obj.select();
            }
            return false;
        }

        //小数部桁数チェック
        aplngSyosu = eval(aplngValue.length) - eval(("" + aplngSeisu).length) - 1;
        if (aplngSyosu > aplngSyousuuKeta){
            if(apblnMsgFlg == true){
                alert("規定以上の数値を入力しています");
                obj.focus();
                obj.select();
            }
            return false;
        }

        //符号の付加
        if (apstrFugou == "-"){
            aplngValue = apstrFugou + aplngValue;
            if (apblnMinusFlg == false){
                alert("マイナス値は入力できません");
                obj.focus();
                obj.select();
                return false;
            }
        }

    }

    //オブジェクトに値をセット
    obj.value = aplngValue;

    return true;

}

//全角から半角へ変換
function asToHankaku(obj)
{
    <% csToHankaku "obj" %>
}
<% end if %>
-->
</script>