<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/05/07 Ver 001 版数を001とする by oisi
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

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
    Dim aglngKigyoCd			    '所属企業コード
    Dim aglngTenpoCd			    '所属店舗コード
    Dim agstrTenpoNm			    '所属店舗名
    Dim agintTenpoKbn			    '店舗区分【0：店舗 1：本部】
    Dim agstrUserId

    Dim agstrKigyoDataTbl()		    '企業名保存配列
    Dim agintKigyoDataCnt		    '企業名保存配列・件数
    Dim agstrTenpoDataTbl()		    '店舗名保存配列
    Dim agintTenpoDataCnt		    '店舗名保存配列・件数
    Dim agstrBumonDataTbl()         '部門名保存配列
    Dim agintBumonDataCnt           '部門名保存配列・件数
    Dim agstrDaiBunruiDataTbl()     '大分類保存配列
    Dim agintDaiBunruiDataCnt       '大分類保存配列・件数
    Dim agstrTyuuBunruiDataTbl()     '中分類保存配列
    Dim agintTyuuBunruiDataCnt       '中分類保存配列・件数
    Dim agstrAllKigyoCSV
    Dim agstrAllTenpoCSV

	Dim agstrSysDate				'ｼｽﾃﾑ日付
    Dim agstrNendo					'ｼｽﾃﾑ年度
	Dim agstrGetudo					'ｼｽﾃﾑ月度
    Dim agstrShimeYM_Last			'前回締処理年月
    Dim agstrShimeYM_Next			'次回締処理年月
	
	Dim agstrKessanD				'決算日
    Dim agstrKessanM				'決算月
    Dim agintNendoFlg				'年度ﾌﾗｸﾞ
    Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
 	Dim agstrMZaikoFlg				'在庫ｺﾝﾄﾛｰﾙﾏｽﾀ有り無し
	Dim agstrKitenbi
	Dim apintError
 	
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
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    agstrTenpoNm = Session("wk_BrcName")    '店舗名
    agstrUserId = Session("LogonId")

	Call csChgSecondListValue
	Call csChgThirdListValue
	
	'入出庫年度の情報取得
	If Not afGetHiduke() Then Exit Sub

	'店舗区分を取得
	'If Not afGetTenpoKbn() Then Exit Sub
	agintTenpoKbn = "1"
	
	'企業マスタの情報取得
	If Not afGetKigyo Then Exit Sub
	
	'店舗マスタの情報取得
	If Not afGetTenpo() Then Exit Sub
	
	'部門マスタの情報取得
	If Not afGetBumon() Then Exit Sub
	
	'大分類マスタの情報取得
    If Not afGetDaiBunrui() Then Exit Sub

	'中分類マスタの情報取得
    If Not afGetTyuuBunrui() Then Exit Sub
	
	'在庫の締情報取得
	if Not afGetShime() Then Exit Sub
    
    'HTML作成
	Call asMakeHTML
	
End Sub

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintIdx
	Dim xChgSelTenpo
	Dim xChgSelBumon
	Dim xChgSelDaiBunrui
	Dim xChgSelTyuuBunrui

	'店舗セレクトボックスの生成処理
	xChgSelTenpo = "csChgSecondListValue(frmSearch.selTenpo, frmSearch.selKigyo.selectedIndex, null, false, true, valTenpo, txtTenpo, cntTenpo);"
	xChgSelBumon = "csChgThirdListValue(frmSearch.selBumon, frmSearch.selKigyo.selectedIndex, frmSearch.selTenpo.selectedIndex, null, false, true, true, valBumon, txtBumon, cntBumon);"
	xChgSelDaiBunrui = "csChgSecondListValue(frmSearch.selDaiBunrui, frmSearch.selKigyo.selectedIndex, null, false, true, valDaiBunrui, txtDaiBunrui, cntDaiBunrui);"
	xChgSelTyuuBunrui = "csChgThirdListValue(frmSearch.selTyuuBunrui, frmSearch.selKigyo.selectedIndex, frmSearch.selDaiBunrui.selectedIndex, null, false, true, true, valTyuuBunrui, txtTyuuBunrui, cntTyuuBunrui);"

%>
	<!--HTML本文開始-->
	<body onload="frmSearch.radKensakuJyouken[0].onclick();
		<%=xChgSelTenpo%>;<%=xChgSelBumon%>;<%=xChgSelDaiBunrui%>;<%=xChgSelTyuuBunrui%>;
		">
    <form action="../ggf140/meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件-->
	<table width="440px" border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<% = GG_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		
		<!--検索結果表示件数-->
		<tr>
			<td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
			    <font color="white">表示件数</font></td>
			<td NOWRAP WIDTH="185px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<select id="selHyojiKensuList" name="selHyojiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>
				<font color="black">件</font></td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="80px">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" 
					name="btnReset" 
					onclick="reset();<%=xChgSelTyuuBunrui%>;"></td></tr>
		<!--入出庫年度-->
		<tr>
		    <td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">対象年月度</font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
				<select size='1' name='TaisyoYear' style='HEIGHT: 20px; WIDTH: 55px'>
				<%	for apintIdx = cint(agstrNendo) - ZAIKO_YEARRANGE to cint(agstrNendo) %>
				<%		if apintIdx = cint(agstrNendo) then	'ｼｽﾃﾑ年か？%>
							<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
				<%		else%>	
							<option value='<% = apintIdx %>'><%=apintIdx%></option>
				<%		end if%>			
				<%	next%>
				</select>&nbsp;年&nbsp;
				<select name='TaisyoMonth' size='1' style='HEIGHT: 20px; WIDTH: 40px'>
				<%	for apintIdx = 1 to 12 
						if apintIdx = cint(right(agstrGetudo,2)) then%>
							<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>
				<%		else%>									
							<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>
				<%		end if%>	 	
				<%	next%>
				</select>&nbsp;月度&nbsp;</td></tr>
		<!--検索条件-->
		<tr>
		    <td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">検索条件</font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
				<input type="radio" name="radKensakuJyouken" value="0" checked 
				    onclick="frmSearch.radKensakuJyouken.value=0;
				    document.getElementById('idBumon').style.visibility='hidden';">店舗別
				<input type="radio" name="radKensakuJyouken" value="1" 
				    onclick="frmSearch.radKensakuJyouken.value=1;
				    document.getElementById('idBumon').style.visibility='visible';">部門別
			</td>
		</tr>
		<tr>
			<td width="60px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>企業名(E)</font></td>
		    <td nowrap bgcolor=<% = GG_TABLE_FIELD %> colspan='3'>
		        <select name='selKigyo' style='WIDTH:300px' align="left" 
		        onchange="<%=xChgSelTenpo%>;<%=xChgSelBumon%>;<%=xChgSelDaiBunrui%>;<%=xChgSelTyuuBunrui%>;">
					<%Call csMakeList(agstrKigyoDataTbl, 0, 1, "NOSELECT", False, agintKigyoDataCnt)%>	
		        </select>
		    </td>
		</tr>
	    <!--店舗データ-->
		<tr> 
			<td width="80px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>店舗名</font></td> 
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %> height="26px">
				<select name='selTenpo' style='WIDTH:180px' size='1' onchange="<%=xChgSelBumon%>;">
					<option value='NOSELECT'>選択なし</option>
				</select>
			</td>
        <!--部門名-->
			<td width="80px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>部門名</font></td>
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %>><div id="idBumon">
				<select name='selBumon' style='WIDTH:130px' size='1'>
					<option value='NOSELECT'>選択なし</option>
				</select>
			</div></td>
		</tr>
        <!--食材大分類-->
		<tr> 
			<td width="80px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>食材大分類</font></td> 
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %>>
		        <select name='selDaiBunrui' style='WIDTH:180px' size='1' onchange='<%=xChgSelTyuuBunrui%>;'>
					<option value='NOSELECT'>選択なし</option>
		        </select></td>
        <!--食材中分類-->
			<td width="80px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>食材中分類</font></td>
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %>>
		        <select name='selTyuuBunrui' style='WIDTH:130px' size='1'>
                    <option value="NOSELECT">選択なし</option>
		        </select>
			</td>
		</tr>
	</table>	

	<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
    <input type="hidden" name="hidYM_Getsudo" value="<%= agstrGetudo%>">
    <input type="hidden" name="hidYM_Shime_Last" value="<%= agstrShimeYM_Last%>">
    <input type="hidden" name="hidYM_Shime_Next" value="<%= agstrShimeYM_Next%>">
	<input type="hidden" name="hidKensakuJoken">
    <input type="hidden" name="hidKessanD" value="<%= agstrKessanD%>">
    <input type="hidden" name="hidKessanM" value="<%= agstrKessanM%>">
    <input type="hidden" name="hidNendoFlg" value="<%= agintNendoFlg%>">
    <input type="hidden" name="hidGetudoFlg" value="<%= agintGetudoFlg%>">
    <input type="hidden" name="hidKitenbi" value="<%=agstrKitenbi%>">
    <input type="hidden" name="hidEditFlg">
    <input type="hidden" name="hidMZaikoFlg" value="<%=agstrMZaikoFlg%>">
    <input type="hidden" name="AllKigyoCSV" value="<%=agstrAllKigyoCSV%>">
    <input type="hidden" name="AllTenpoCSV" value="<%=agstrAllTenpoCSV%>">
	</form>
	</body>
	</html>
<%
End Sub

Function afGetKigyo()
'************************************************************************
'*  関数名		: Function afGetKigyo() 
'*  版数　　	: 001
'*  機能概要	: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　	: 無し
'*  戻り値　	: True:成功、False:失敗
'*  備考		: FCｻﾞｰ企業を検索
'*  更新履歴	: 2010/02/10 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	
	afGetKigyo = False
	
	'企業配列取得
	Select Case cfGetKigyoE(aglngKigyoCd, agstrKitenbi, 0, agintKigyoDataCnt, agstrKigyoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):企業配列取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
			asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			asErrorHTML(0)
			Exit Function
	End Select
	
	call csMoveArray(agstrKigyoDataTbl,cgintFirst)							'配列セット(企業)
	
	'正常終了
	afGetKigyo = True
End Function

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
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
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文
	Dim xIdx

	afGetTenpo = false
	
	'店舗配列取得
	Select Case cfGetTenpoE(aglngKigyoCd, agstrKitenbi, 0, agintTenpoDataCnt, agstrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
			asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			asErrorHTML(1)
			Exit Function
	End Select
	
	cgstrSecondValueNm	= "valTenpo"										'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtTenpo"										'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"										'店舗リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoDataTbl,cgintSecond)							'配列セット(店舗)
	call csMakeSecondArray(SQL_SUCCESS,agintKigyoDataCnt,2,3,1,2)			'Java配列セット
	
	'選択なし用店舗ｺｰﾄﾞCSV
	agstrAllKigyoCSV = ""
	agstrAllTenpoCSV = ""
	For xIdx = 0 To Ubound(agstrTenpoDataTbl,2)
		If agstrTenpoDataTbl(0,xIdx) = "0" Then
			If agstrAllKigyoCSV = "" Then
				agstrAllKigyoCSV = agstrAllKigyoCSV & "'" & CLng(Left(agstrTenpoDataTbl(1,xIdx),8)) & "'"
			ElseIf Left(agstrTenpoDataTbl(1,xIdx-1),8) <> Left(agstrTenpoDataTbl(1,xIdx),8) Then
				agstrAllKigyoCSV = agstrAllKigyoCSV & ",'" & CLng(Left(agstrTenpoDataTbl(1,xIdx),8)) & "'"
			End If
		End If
		If agstrAllTenpoCSV = "" Then
			agstrAllTenpoCSV = agstrAllTenpoCSV & "'" & agstrTenpoDataTbl(1,xIdx) & "'"
		Else
			agstrAllTenpoCSV = agstrAllTenpoCSV & ",'" & agstrTenpoDataTbl(1,xIdx) & "'"
		End If
	Next
	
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
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetBumon = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT"
	apstrSQL = apstrSQL & " 企業CD"
	apstrSQL = apstrSQL & ",right('000000'+convert(varchar,企業CD),8)"
	apstrSQL = apstrSQL & " +right('000'+convert(varchar,店舗CD),4) AS 店舗CD"
	apstrSQL = apstrSQL & ",部門CD,部門名称"
	apstrSQL = apstrSQL & ",CASE WHEN 企業CD = '" & aglngKigyoCd & "' THEN '0'"
	apstrSQL = apstrSQL & " ELSE 企業CD END AS 表示順"
	apstrSQL = apstrSQL & " FROM M_部門"
	apstrSQL = apstrSQL & " WHERE right('000000'+convert(varchar,企業CD),8)"
	apstrSQL = apstrSQL & " +right('000'+convert(varchar,店舗CD),4) IN (" & agstrAllTenpoCSV & ")"
	apstrSQL = apstrSQL & " UNION SELECT"
	apstrSQL = apstrSQL & " 企業CD"
	apstrSQL = apstrSQL & ",right('000000'+convert(varchar,企業CD),8)"
	apstrSQL = apstrSQL & " +right('000'+convert(varchar,店舗CD),4) AS 店舗CD"
	apstrSQL = apstrSQL & ",0 AS 部門CD,'未設定' AS 部門名称"
	apstrSQL = apstrSQL & ",CASE WHEN 企業CD = '" & aglngKigyoCd & "' THEN '0'"
	apstrSQL = apstrSQL & " ELSE 企業CD END AS 表示順"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE right('000000'+convert(varchar,企業CD),8)"
	apstrSQL = apstrSQL & " +right('000'+convert(varchar,店舗CD),4) IN (" & agstrAllTenpoCSV & ")"
	apstrSQL = apstrSQL & " ORDER BY 表示順,店舗CD,部門CD"

	select case cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,True)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		asErrorHTML(SQL_NG)
		exit function
	'case SQL_DATA_NONE
	'検索データ無し
		'call asErrorHTML(2)
		'exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrThirdValueNm	= "valBumon"										'部門リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm	= "txtBumon"										'部門リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm	= "cntBumon"										'部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrBumonDataTbl,cgintThird)							'配列セット(部門)
	call csMakeThirdArray(SQL_SUCCESS,agintKigyoDataCnt,2,3,1,4,1,2,3)		'Java配列セット
	
	afGetBumon = true

End function

function afGetDaiBunrui()
'************************************************************************
'*  関数名　　: function afGetDaiBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文
	Dim apstrKekka

	afGetDaiBunrui = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT"
	apstrSQL = apstrSQL & " 企業CD"
	apstrSQL = apstrSQL & ",大分類CD,大分類名称"
	apstrSQL = apstrSQL & ",CASE WHEN 企業CD = '" & aglngKigyoCd & "' THEN '0'"
	apstrSQL = apstrSQL & " ELSE 企業CD END AS 表示順"
	apstrSQL = apstrSQL & " FROM M_大分類"
	apstrSQL = apstrSQL & " WHERE 企業CD IN (" & agstrAllKigyoCSV & ")"
	apstrSQL = apstrSQL & " UNION SELECT"
	apstrSQL = apstrSQL & " '0' AS 企業CD"
	apstrSQL = apstrSQL & ",大分類CD,大分類名称"
	apstrSQL = apstrSQL & ",'-99' AS 表示順"
	apstrSQL = apstrSQL & " FROM M_大分類"
	apstrSQL = apstrSQL & " WHERE 企業CD IN (" & agstrAllKigyoCSV & ")"
	apstrSQL = apstrSQL & " ORDER BY 表示順,大分類CD"

	select case cfMkArraySearchData(apstrSQL,agintDaiBunruiDataCnt,agstrDaiBunruiDataTbl,True)
	case SQL_SUCCESS
			apstrKekka = SQL_SUCCESS
	case SQL_DATA_NONE
			apstrKekka = SQL_DATA_NONE
	case SQL_NG
	'エラー
		asErrorHTML(SQL_NG)
		exit function
	end select
	
    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valDaiBunrui"									'大分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtDaiBunrui"									'大分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntDaiBunrui"									'大分類リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrDaiBunruiDataTbl,cgintSecond)						'配列セット(大分類)
	call csMakeSecondArray(apstrKekka,agintKigyoDataCnt,2,3,1,2)			'Java配列セット
	
	afGetDaiBunrui = true
	
End function

function afGetTyuuBunrui()
'************************************************************************
'*  関数名　　: function afGetTyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の中分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2002/04/17 Ver 002 中分類がなくてもOK  by みやぎ
'************************************************************************
    Dim apstrSQL				'SQL文
	Dim apTemp
	Dim apstrKekka
	afGetTyuuBunrui = false

	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT"
	apstrSQL = apstrSQL & " 企業CD,大分類CD"
	apstrSQL = apstrSQL & ",中分類CD,中分類名称"
	apstrSQL = apstrSQL & ",CASE WHEN 企業CD = '" & aglngKigyoCd & "' THEN '0'"
	apstrSQL = apstrSQL & " ELSE 企業CD END AS 表示順"
	apstrSQL = apstrSQL & " FROM M_中分類"
	apstrSQL = apstrSQL & " WHERE 企業CD IN (" & agstrAllKigyoCSV & ")"
	apstrSQL = apstrSQL & " ORDER BY 表示順,大分類CD,中分類CD"
	
	select case cfMkArraySearchData(apstrSQL,apTemp,agstrTyuuBunruiDataTbl,True)
	case SQL_SUCCESS
		apstrKekka = SQL_SUCCESS
	case SQL_DATA_NONE
		apstrKekka = SQL_DATA_NONE
	case SQL_NG
	'エラー
		asErrorHTML(SQL_NG)
		exit function
	end select
	
    '親子ドロップダウンリスト用配列作成
	cgstrThirdValueNm	= "valTyuuBunrui"									'中分類リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm	= "txtTyuuBunrui"									'中分類リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm	= "cntTyuuBunrui"									'中分類リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTyuuBunruiDataTbl,cgintThird)						'配列セット(中分類)
	call csMakeThirdArray(apstrKekka,agintKigyoDataCnt,2,3,1,4,1,2,3)		'Java配列セット

	afGetTyuuBunrui = true
	
End function
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim i
	Dim xintDefDay		'初期日付
	Dim xintGetsudo
    Dim xTemp
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
'	'決算月・決算日を抽出
'	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
'			   " WHERE 企業CD=" & aglngKigyoCd

	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,締日"
	If agintTenpoKbn = "1" Then
		apstrSql = apstrSql & ",ISNULL(M_企業修正.売上初期日付, 0)"
	Else
		apstrSql = apstrSql & ",ISNULL(M_企業修正.店舗売上初期日付, 0)"
	End If
	apstrSql = apstrSql & "  FROM M_企業"
	apstrSql = apstrSql & "  LEFT JOIN"
	apstrSql = apstrSql & "       M_企業修正"
	apstrSql = apstrSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	apstrSql = apstrSql & " WHERE M_企業.企業CD = " & aglngKigyoCd
	
	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(2)
		exit function
	end select
	
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2)	'決算日
	agstrKessanM = right("00" & apstrData(0,0),2)	'決算月
	agintNendoFlg = apstrData(2,0)					'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)					'月度ﾌﾗｸﾞ
	
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, agstrKessanD, agintGetudoFlg, agstrKitenbi, xTemp)
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	agstrNendo= left(agstrGetudo,4)

	afGetHiduke = true

End function
%>

<%
function afGetShime()
'************************************************************************
'*  関数名　　: function afGetShime() 
'*  版数　　　: 001
'*  機能概要　: 締情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/17 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSQL				'SQL文字列
	
	agstrMZaikoFlg = 0
	'締年月を抽出
	apstrSQL = " SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD IN ( "
	apstrSQL = apstrSQL & "  SELECT M_店舗.企業CD FROM M_店舗 "
	apstrSQL = apstrSQL & "  LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & "  LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & "  WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd 
	apstrSQL = apstrSQL & "  AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & "  THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & "  ELSE '9999/99/99' END)>='" & agstrKitenbi & "'"
	apstrSQL = apstrSQL & "  GROUP BY M_店舗.企業CD) "	
	apstrSQL = apstrSQL & "  OR 企業CD = " & aglngKigyoCd & " "
	
	Select Case cfGetSearchData(apstrSQL,agstrShimeYM_Last,True)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		'agstrShimeYM_Last = format(dateadd("m",-2,agstrGetudo),"yyyy/mm")
		'agstrMZaikoFlg = 1
		call asErrorHTML(5)
		exit function
	case SQL_SUCCESS
		'締年月がNULLの場合はシステム年月から
		if isnull(agstrShimeYM_Last) = true or agstrShimeYM_Last = "" then
			agstrShimeYM_Last = format(dateadd("m",-2,agstrGetudo),"yyyy/mm")
			agstrMZaikoFlg = 1
		end if
	end select
	
	'if IsDate(agstrShimeYM_Last + "/01") = false then
	'	agstrShimeYM_Last = "0000/00"
	'	agstrShimeYM_Next = "0000/00"
	'else
		agstrShimeYM_Next = format(dateadd("m",2,agstrShimeYM_Last),"yyyy/mm")
	'end if
		
	afGetShime = true
	
End function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../ggf140/error.asp?errorCd=<% = apintError %>";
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
	parent.fraList.frmSearch.submit();
}

function afSetBumonHTML()
{

	//部門別のとき
	if (frmSearch.hidKensakuJoken.value=='1'){ 	
		apstrHTML = "<select name='selBumon' style='WIDTH:130px' size='1'></select>";
	}else{
		apstrHTML = "&nbsp;";
	}

	parent.fraList.idBumon.innerHTML=apstrHTML;

}

function afChangeTenpo()
{
	//部門別のとき
	if(frmSearch.hidKensakuJoken.value=='1'){
		csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,null,true,true,valBumon,txtBumon,cntBumon);
	}	
}

//照会対象範囲チェック
function afErrChk(xFlg)
{
	var apstrSYS_GETSUDO;
	var apstrSHIMEYM_NEXT;

	var apstrYear;
	var apstrMonth;
	var apstrNENGETSUDO;

	apstrYear = frmSearch.TaisyoYear.value;
	if (frmSearch.TaisyoMonth.value.length == 1){
		apstrMonth = "0" + frmSearch.TaisyoMonth.value;
	}else{
		apstrMonth = frmSearch.TaisyoMonth.value;
	}
	
	//次回締処理年月
	if (frmSearch.hidYM_Shime_Next.value == "0000/00"){
		//ｼｽﾃﾑ月度
		apstrNENGETSUDO  = frmSearch.hidYM_Getsudo.value;
	}else{
		//締処理年月+2ヶ月
		if (frmSearch.hidYM_Getsudo.value<frmSearch.hidYM_Shime_Next.value){
			apstrNENGETSUDO  = frmSearch.hidYM_Getsudo.value;
		}else{
			apstrNENGETSUDO  = frmSearch.hidYM_Shime_Next.value;
		}	
	}
	
	//未来年月度チェック
	if (apstrYear + "/" + apstrMonth > apstrNENGETSUDO) {
		alert("在庫管理期間より未来月度は入力できません");
		return false;
	}
	if ((document.frmSearch.selTenpo.value=='NOSELECT'&&xFlg==1)==true){
		alert("店舗を選択して下さい");
		return false;
	}
	return true;

}

-->
</script>

