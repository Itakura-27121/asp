<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*                : 2005/10/11 Rev 5.10.14 客注対応 by 安倍
'*                : 2009/11/02 Rev 9.11.2 "&"をエスケープ by 山村
'*                : Rev 22.1.21 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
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
    Dim aglngTenpoCd			        '所属店舗コード
    Dim agintTenpoKbn			        '店舗区分【0：店舗 1：本部】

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
    Dim aglngSakiTenpoCd                '振替先店舗コード
    Dim aglngSakiBumonCd                '振替先部門コード
    Dim aglngMotoTenpoCd                '振替元店舗コード
    Dim aglngMotoBumonCd                '振替元部門コード
'' add-sta 2005/10/11 by H.Abe
	Dim aglngKanriNumber				'管理番号
	Dim aglngKanriNumberSel				'管理番号検索条件
'' add-end 2005/10/11 by H.Abe

    Dim aglngKamokuCd					'科目CD

    Dim aglngFurikaeKbn                 '振替区分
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

    Const COLIDX_SYUKKOBI = 0           '振替日
    Const COLIDX_TENPOCD_MOTO = 1       '振替先店舗CD
    Const COLIDX_TENPONM_MOTO = 2       '振替先店舗名称
    Const COLIDX_BUMONCD_MOTO = 3       '振替先部門CD
    Const COLIDX_BUMONNM_MOTO = 4       '振替先部門名称
    Const COLIDX_TENPOCD_SAKI = 5       '振替元店舗CD
    Const COLIDX_TENPONM_SAKI = 6       '振替元店舗名称
    Const COLIDX_BUMONCD_SAKI = 7       '振替元部門CD
    Const COLIDX_BUMONNM_SAKI = 8       '振替元部門名称
    Const COLIDX_KAMOKUCD = 10			'科目CD
    Const COLIDX_KAMOKUNM = 11			'科目名称
    Const COLIDX_FURIKAEKINGAKU = 9		'振替金額
'' add-sta 2005/10/11 by H.Abe
	Const COLIDX_KANRINUMBER = 12		' 管理番号
'' add-end 2005/10/11 by H.Abe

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
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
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
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*            * 2005/10/11 Rev 5.10.14 客注対応 by 安倍
'************************************************************************
    Dim apstrWork           'ワーク
    Dim aplngIdx            'ループカウンタ

    '企業コード
    aglngKigyoCd = Session("wk_ComCD")
    '店舗コード
    aglngTenpoCd = Session("wk_BrcCD")
    'セッションID
    agstrSessionID  = Request("hidSessionID")
    '作成日付
    agstrSysDate = Request("hidSysDate")
    '店舗区分
    agintTenpoKbn = Request("hidTenpoKbn")    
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
    '振替先店舗コード
    aglngSakiTenpoCd = Request("selSakiTenpo")
    '振替先部門コード
    aglngSakiBumonCd = Request("selSakiBumon")
    '振替元店舗コード
    aglngMotoTenpoCd = Request("selMotoTenpo")
    '振替元部門コード
    aglngMotoBumonCd = Request("selMotoBumon")
    '科目コード
	aglngKamokuCd = Request("selKamoku")
    '振替区分
    aglngFurikaeKbn = Request("radFurikaeKbn")
'' add-sta 2005/10/11 by H.Abe
	aglngKanriNumber = cfSetZero(Request("txtKanriNumber"))
	aglngKanriNumberSel = cfSetZero(Request("radKanriNumberSel"))
'' add-end 2005/10/11 by H.Abe
end sub

function afGetData()
'************************************************************************
'*  関数名　　: function afGetData()
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*            : 2005/10/11 Rev 5.10.11 客注対応 by 安倍
'************************************************************************
    Dim apstrSQL                'SQL文

    afGetData = false

    apstrSQL = apstrSQL & "SELECT G_振替F.振替日"
    apstrSQL = apstrSQL & ",G_振替F.振替元店舗CD,M_店舗b.店舗名称"
    apstrSQL = apstrSQL & ",G_振替F.振替元部門CD,ISNULL(M_部門b.部門名称,'未設定')"
    apstrSQL = apstrSQL & ",G_振替F.振替先店舗CD,M_店舗a.店舗名称"
    apstrSQL = apstrSQL & ",G_振替F.振替先部門CD,ISNULL(M_部門a.部門名称,'未設定')"
    apstrSQL = apstrSQL & ",SUM(G_振替F.振替金額)"
	'科目追加
    apstrSQL = apstrSQL & ",G_振替F.科目CD"
    apstrSQL = apstrSQL & ",M_科目.科目名称"
'' add-sta 2005/10/11 by H.Abe
	apstrSQL = apstrSQL & ", ISNULL(G_振替F.管理番号, 0)"
'' add-end 2005/10/11 by H.Abe

    apstrSQL = apstrSQL & " FROM (((G_振替F "
    apstrSQL = apstrSQL & "   LEFT JOIN M_部門 as M_部門a"
    apstrSQL = apstrSQL & "    ON (G_振替F.企業CD = M_部門a.企業CD"
    apstrSQL = apstrSQL & "    AND G_振替F.振替先店舗CD = M_部門a.店舗CD"
    apstrSQL = apstrSQL & "    AND G_振替F.振替先部門CD = M_部門a.部門CD))"
    apstrSQL = apstrSQL & "   LEFT JOIN M_店舗 as M_店舗a"
    apstrSQL = apstrSQL & "    ON (G_振替F.企業CD = M_店舗a.企業CD"
    apstrSQL = apstrSQL & "    AND G_振替F.振替先店舗CD = M_店舗a.店舗CD))"
    apstrSQL = apstrSQL & "   LEFT JOIN M_部門 as M_部門b"
    apstrSQL = apstrSQL & "    ON (G_振替F.企業CD = M_部門b.企業CD"
    apstrSQL = apstrSQL & "    AND G_振替F.振替元店舗CD = M_部門b.店舗CD"
    apstrSQL = apstrSQL & "    AND G_振替F.振替元部門CD = M_部門b.部門CD))"
    apstrSQL = apstrSQL & "   LEFT JOIN M_店舗 as M_店舗b"
    apstrSQL = apstrSQL & "    ON (G_振替F.企業CD = M_店舗b.企業CD"
    apstrSQL = apstrSQL & "    AND G_振替F.振替元店舗CD = M_店舗b.店舗CD)"
	'科目追加
	apstrSQL = apstrSQL & "   LEFT JOIN M_科目"
	apstrSQL = apstrSQL & "    ON (G_振替F.企業CD = M_科目.企業CD"
	apstrSQL = apstrSQL & "    AND G_振替F.科目CD = M_科目.科目CD)"

    apstrSQL = apstrSQL & " WHERE G_振替F.企業CD = " & aglngKigyoCd
    if aglngSakiTenpoCd <> "NOSELECT" then
        apstrSQL = apstrSQL & " AND G_振替F.振替先店舗CD = " & aglngSakiTenpoCd
    else
		apstrSQL = apstrSQL & " AND G_振替F.振替先店舗CD >= 0"
    end if
    if aglngSakiBumonCd <> "NOSELECT" then
        apstrSQL = apstrSQL & " AND G_振替F.振替先部門CD = " & aglngSakiBumonCd
    else
		apstrSQL = apstrSQL & " AND G_振替F.振替先部門CD >= 0"
    end if    
    if aglngMotoTenpoCd <> "NOSELECT" then
        apstrSQL = apstrSQL & " AND G_振替F.振替元店舗CD = " & aglngMotoTenpoCd
    else
		apstrSQL = apstrSQL & " AND G_振替F.振替元店舗CD >= 0"
    end if    
    if aglngMotoBumonCd <> "NOSELECT" then
        apstrSQL = apstrSQL & " AND G_振替F.振替元部門CD = " & aglngMotoBumonCd
    else
		apstrSQL = apstrSQL & " AND G_振替F.振替元部門CD >= 0"
    end if  
	'科目追加
    if aglngKamokuCd <> "NOSELECT" then
        apstrSQL = apstrSQL & " AND G_振替F.科目CD = " & aglngKamokuCd
    end if  
    if aglngFurikaeKbn <> 2 then
        apstrSQL = apstrSQL & " AND G_振替F.振替区分 = " & aglngFurikaeKbn
    else
		apstrSQL = apstrSQL & " AND G_振替F.振替区分 >= 0"
    end if
    if agintTenpoKbn <> "1" then
        apstrSQL = apstrSQL & " AND (G_振替F.振替元店舗CD = " & aglngTenpoCd
        apstrSQL = apstrSQL & " OR G_振替F.振替先店舗CD = " & aglngTenpoCd & ")"
    end if
    apstrSQL = apstrSQL & " AND G_振替F.振替日 BETWEEN '" & agstrDateFrom & "'"
    apstrSQL = apstrSQL & " AND '" & agstrDateTo & "'"
'' add-sta 2005/10/11 by H.Abe 
	If CStr(aglngKanriNumberSel) = "1" Then
		' 管理番号が設定されているもののみ
		apstrSQL = apstrSQL & " AND G_振替F.管理番号 <> 0 "
	ElseIf CStr(aglngKanriNumberSel) = "2" Then
		' 管理番号が設定されていないもののみ
			apstrSQL = apstrSQL & " AND G_振替F.管理番号 = 0 "
	End If

	' 管理番号
	If CStr(aglngKanriNumber) <> "0" And ((Not IsNull(aglngKanriNumber)) And aglngKanriNumber <> "") Then
		apstrSQL = apstrSQL & " AND G_振替F.管理番号 = " & aglngKanriNumber
	End If
'' add-end 2005/10/11 by H.Abe 
    apstrSQL = apstrSQL & " GROUP BY G_振替F.企業CD,G_振替F.振替先店舗CD,M_店舗a.店舗名称"
    apstrSQL = apstrSQL & ",G_振替F.振替先部門CD,M_部門a.部門名称"
    apstrSQL = apstrSQL & ",G_振替F.振替元店舗CD,M_店舗b.店舗名称"
    apstrSQL = apstrSQL & ",G_振替F.振替元部門CD,M_部門b.部門名称,G_振替F.振替日"
    apstrSQL = apstrSQL & ",G_振替F.科目CD,M_科目.科目名称"
'' add-sta 2005/10/11 by H.Abe
	apstrSQL = apstrSQL & ",G_振替F.管理番号 "
'' add-end 2005/10/11 by H.Abe
    apstrSQL = apstrSQL & " ORDER BY G_振替F.振替日,G_振替F.振替元店舗CD"
    apstrSQL = apstrSQL & ",G_振替F.振替元部門CD,G_振替F.振替先店舗CD,G_振替F.振替先部門CD"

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
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*            : 2005/10/11 Rev 5.10.14 客注対応 by 安倍
'************************************************************************
    Dim aplngIdx        'ループカウンタ

    agEditFlg = true

    'HTML文作成
%>
    <body onload="afRedrawCommand();">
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
						onclick="afMeisaiChange(2);afRedrawCommand();"></td>
	<%
	'途中のページのときの処理
	case BUTTON_BOTH
	%>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<input type="button" value="前のデータ" name="btnBefore" style="HEIGHT: 23px; WIDTH: 75px" width="75px" 
						onclick="afMeisaiChange(2);afRedrawCommand();"></td>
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
								<font color="white">件</font>
								<select name="selPage" onChange="afMovePage(<%=agintKensu%>, this.value);afRedrawCommand();">
								<%	For aplngIdx = 1 To CLng((CLng(aglngDataCnt) + agintKensu - 1) \ agintKensu)
										If aplngIdx = CLng(agintRcdNumber / agintKensu + 1) Then
								%>	<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
								<%		Else %>
									<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
								<%		End If
									Next %>
								</select>
								<font color="white">（<% = agintRcdNumber/agintKensu+1%> / <% = (Clng(aglngDataCnt)+agintKensu-1)\agintKensu %>ページ）</font></td></tr>	
					</table></td>
				<td width="25%" align="left">

	<%if (agstrResultFlg = BUTTON_BOTH) or (agstrResultFlg = BUTTON_NEXT) then%>
				<input type="button" value="次のデータ" name="btnAfter" style="HEIGHT: 23px; WIDTH: 75px" width="75px" 
					onclick="afMeisaiChange(1);afRedrawCommand();">
	<%end if%>
				</td></tr>
		</table>			

    <table width="980px" align="center" border="1" cellspacing="1" cellpadding="2"
           bordercolor      ="<% = GG_TABLE_BORDERCOLOR %>"
           bordercolordark  ="<% = GG_TABLE_BORDERCOLORDARK %>"
           bordercolorlight ="<% = GG_TABLE_BORDERCOLORLIGHT %>">
        <!--見出し部-->
        <tr>
            <td width="9%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                <font color="white">振替日</font></td>
            <td width="18%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                <font color="white">振替元店舗名</font></td>
            <td width="15%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                <font color="white">振替元部門名</font></td>
            <td width="18%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                <font color="white">振替先店舗名</font></td>
            <td width="15%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                <font color="white">振替先部門名</font></td>
            <td width="6%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                <font color="white">科目</font></td>
            <td width="9%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">管理番号</font></td>
            <td width="10%" height="20px" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
                <font color="white">振替金額</font></td>

        <tr>
<%
for aplngIdx = 0 to Ubound(agstrDataTbl,2)
%>
                <!--振替日-->
                <td height="20px" align="center" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <a href="JavaScript:parent.fraTitle.asOpenWin('<%=agstrDataTbl(COLIDX_SYUKKOBI,aplngIdx)%>',0
                    ,<%=agstrDataTbl(COLIDX_TENPOCD_MOTO,aplngIdx)%>,'<%=replace(agstrDataTbl(COLIDX_TENPONM_MOTO,aplngIdx),"&","＆")%>'
                    ,<%=agstrDataTbl(COLIDX_BUMONCD_MOTO,aplngIdx)%>,'<%=agstrDataTbl(COLIDX_BUMONNM_MOTO,aplngIdx)%>'
                    ,<%=agstrDataTbl(COLIDX_TENPOCD_SAKI,aplngIdx)%>,'<%=replace(agstrDataTbl(COLIDX_TENPONM_SAKI,aplngIdx),"&","＆")%>'
                    ,<%=agstrDataTbl(COLIDX_BUMONCD_SAKI,aplngIdx)%>,'<%=agstrDataTbl(COLIDX_BUMONNM_SAKI,aplngIdx)%>'
                    ,<%=aglngFurikaeKbn%>
                    ,<%=agstrDataTbl(COLIDX_KAMOKUCD,aplngIdx)%>,'<%=agstrDataTbl(COLIDX_KAMOKUNM,aplngIdx)%>'
					,<%=agstrDataTbl(COLIDX_KANRINUMBER,aplngIdx)%>);">
                    <%=agstrDataTbl(COLIDX_SYUKKOBI,aplngIdx)%></a></td>
                <!--振替元店舗名-->
                <td height="20px" align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_TENPONM_MOTO,aplngIdx)%><br></td>
                <!--振替元部門名-->
                <td height="20px" align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_BUMONNM_MOTO,aplngIdx)%><br></td>
                <!--振替先店舗名-->
                <td height="20px" align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_TENPONM_SAKI,aplngIdx)%><br></td>
                <!--振替先部門名-->
                <td height="20px" align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_BUMONNM_SAKI,aplngIdx)%><br></td>
                <!--科目-->
                <td height="20px" align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=agstrDataTbl(COLIDX_KAMOKUNM,aplngIdx)%><br></td>
				<!--管理番号-->
                <td height="20px" align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
				<% If IsNull(agstrDataTbl(COLIDX_KANRINUMBER,aplngIdx)) _
				   Or CStr(agstrDataTbl(COLIDX_KANRINUMBER, aplngIdx)) = "" _
				   Or CStr(agstrDataTbl(COLIDX_KANRINUMBER, aplngIdx)) = "0" Then %>
					&nbsp;
				<% Else %>
                    <%=agstrDataTbl(COLIDX_KANRINUMBER,aplngIdx)%>
				<% End If %>
				</td>
                <!--振替金額-->
                <td height="20px" align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
                    <%=FormatNumber(agstrDataTbl(COLIDX_FURIKAEKINGAKU,aplngIdx),0,,,-1)%></td>
			</tr>
<%
next
%>
            <!--検索部-->
            <input type="hidden" name="selHyojiKensuList" value="<%=agintKensu%>">              <!--表示件数-->
		    <input type="hidden" name="selYearFrom"value="<%=agstrYearFrom%>">				    <!--対象年(From)-->
		    <input type="hidden" name="selMonthFrom"value="<%=agstrMonthFrom%>">			    <!--対象月(From)-->
		    <input type="hidden" name="selDayFrom"value="<%=agstrDayFrom%>">				    <!--対象日(From)-->
		    <input type="hidden" name="selYearTo"value="<%=agstrYearTo%>">					    <!--対象年(To)-->
		    <input type="hidden" name="selMonthTo"value="<%=agstrMonthTo%>">				    <!--対象月(To)-->
		    <input type="hidden" name="selDayTo"value="<%=agstrDayTo%>">					    <!--対象日(To)-->
            <input type="hidden" name="selSakiTenpo" value="<%=aglngSakiTenpoCd%>">             <!--店舗コード-->
            <input type="hidden" name="selSakiBumon" value="<%=aglngSakiBumonCd%>">             <!--部門コード-->
            <input type="hidden" name="selMotoTenpo" value="<%=aglngMotoTenpoCd%>">             <!--店舗コード-->
            <input type="hidden" name="selMotoBumon" value="<%=aglngMotoBumonCd%>">             <!--部門コード-->
            <input type="hidden" name="selKamoku" value="<%=aglngKamokuCd%>">					<!--科目コード-->
            <input type="hidden" name="radFurikaeKbn" value="<%=aglngFurikaeKbn%>">             <!--振替区分-->
            <input type="hidden" name="hidKensakuHoukou">                                       <!--検索方向-->
            <input type="hidden" name="hidRcdNumber" value="<%= agintRcdNumber %>">             <!--開始ﾚｺｰﾄﾞ位置-->
            <input type="hidden" name="hidSessionID" value="<%= agstrSessionID %>">             <!--ｾｯｼｮﾝID-->
            <input type="hidden" name="hidSysDate" value="<%= agstrSysDate %>">                 <!--作成日付-->
            <input type="hidden" name="hidTenpoKbn" value="<%= agintTenpoKbn %>">               <!--店舗区分-->
<!-- add-sta 2005/10/11 by H.Abe -->
			<input type="hidden" name="txtKanriNumber" value="<%= cfSetZero(aglngKanriNumber) %>">			<!-- 管理番号 -->
			<input type="hidden" name="radKanriNumberSel" value="<%= cfSetZero(aglngKanriNumberSel) %>">	<!-- 管理番号検索条件 -->
<!-- add-end 2005/10/11 by H.Abe -->
        </table>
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
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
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
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*  　　　　　: Rev 22.1.21 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
    <body onload="afRedrawCommand();">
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
	afDisable(true);
    //ページめくり
    frmMeisai.action="meisai.asp";
    frmMeisai.target="fraMeisai";
    frmMeisai.hidKensakuHoukou.value=apIdx;
    frmMeisai.submit();
}

// 表次ページ選択セレクトボックス変更イベントハンドラ
function afMovePage(apHyoujiKensu, apintPage)
{
	afDisable(true);
	document.frmMeisai.hidKensakuHoukou.value = 1;
	document.frmMeisai.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
	document.frmMeisai.submit();
}

// ボタン表示状態制御
function afDisable(bMode)
{
    if (bMode) {
        // ページ移動ボタン表示状態を変更
        <%	Select Case agstrResultFlg
                Case BUTTON_BACK
        %> 			document.frmMeisai.btnBefore.setAttribute("disabled", true);
        <%		Case BUTTON_BOTH
        %>			document.frmMeisai.btnAfter.setAttribute("disabled", true);
        document.frmMeisai.btnBefore.setAttribute("disabled", true);
        <%		Case BUTTON_NEXT
        %>			document.frmMeisai.btnAfter.setAttribute("disabled", true);
        <%	End Select
        %>
        document.frmMeisai.selPage.setAttribute("disabled", true);
        parent.fraCommand.imgKensaku.setAttribute("disabled", true);
        parent.fraCommand.imgKensaku.src = "../images/kensakukaishi_disable.gif";
        parent.fraCommand.imgShinki.setAttribute("disabled", true);
        parent.fraCommand.imgShinki.src = "../images/shinki_disable.gif";
    } else {
        // ページ移動ボタン表示状態を変更
        <%	Select Case agstrResultFlg
                Case BUTTON_BACK
        %>			document.frmMeisai.btnBefore.removeAttribute("disabled");
        <%		Case BUTTON_BOTH
        %>			document.frmMeisai.btnAfter.removeAttribute("disabled");
        document.frmMeisai.btnBefore.removeAttribute("disabled");
        <%		Case BUTTON_NEXT
        %>			document.frmMeisai.btnAfter.removeAttribute("disabled");
        <%	End Select
        %>
        document.frmMeisai.selPage.removeAttribute("disabled");
        parent.fraCommand.imgKensaku.removeAttribute("disabled");
        parent.fraCommand.imgKensaku.src = "../images/kensakukaishi_disable.gif";
        parent.fraCommand.imgShinki.removeAttribute("disabled");
        parent.fraCommand.imgShinki.src = "../images/shinki_disable.gif";
    }
}

// 明細画面表示時のコマンドフレーム部分の再描画処理
function afRedrawCommand()
{
	parent.fraCommand.location.href = "command.asp"
}
-->
</script>
