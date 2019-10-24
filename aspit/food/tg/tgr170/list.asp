<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 検索部表示
'*  備考        : 
'*  更新履歴    : Rev 13.7.12 アイビー向け開発のためggr170より分割し作成 by 江崎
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

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}	

-->
</script>
</head>

<%
    '変数宣言
    Dim aglngKigyoCd			    '所属企業コード
    Dim aglngTenpoCd			    '所属店舗コード
    Dim agstrTenpoNm			    '所属店舗名
    Dim agintTenpoKbn			    '店舗区分【0：店舗 1：本部
    Dim agstrShime					'在庫締年月

    Dim agstrTenpoDataTbl()		    '店舗名保存配列
    Dim agintTenpoDataCnt		    '店舗名保存配列・件数
    Dim agstrBumonDataTbl()         '部門名保存配列
    Dim agintBumonDataCnt           '部門名保存配列・件数
    Dim agstrHattyuuBunruiDataTbl() '発注分類保存配列
    Dim agintHattyuuBunruiDataCnt   '発注分類保存配列・件数
    Dim agstrDaiBunruiDataTbl()     '大分類保存配列
    Dim agintDaiBunruiDataCnt       '大分類保存配列・件数
    Dim agstrTyuuBunruiDataTbl()    '中分類保存配列
    Dim agintTyuuBunruiDataCnt      '中分類保存配列・件数
    Dim agstrAllKigyoCSV
    Dim agstrAllTenpoCSV
    
    Dim agintNendoFlg				'年度ﾌﾗｸﾞ
	Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
	Dim agstrNendo
	Dim agstrGetudo
	Dim agstrKessanD				'決算日
	Dim agstrKessanM				'決算月
	Dim agstrSysDate
	Dim agstrShimebi
	Dim agstrKitenbi
	Dim agstrMZaikoFlg				'M_在庫ｺﾝﾄﾛｰﾙ
	Dim agintError
	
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
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    agstrTenpoNm = Session("wk_BrcName")    '店舗名
    
	'店舗区分を取得
	if afGetTenpoKbn() = false then exit sub
	
    '年月取得
    if afGetHiduke() = false then exit sub
	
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
	
	'大分類マスタの情報取得
    if afGetDaiBunrui() = false then exit sub

	'中分類マスタの情報取得
    if afGetTyuuBunrui() = false then exit sub
    
    '在庫ｺﾝﾄﾛｰﾙﾏｽﾀの情報取得
	if afGetZaikoShime() = false then exit sub
	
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
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintYear
Dim apintMonth
Dim aplngIdx
Dim apstrCompare
Dim apstrTenpotitle

	apintYear = left(agstrGetudo,4)
	apintMonth = mid(agstrGetudo,6,2)
	if agstrShime <> "" then
		apstrCompare = format(dateadd("m",2,agstrShime),"yyyymm")
	else
		apstrCompare = "999999"
	end if
	
	'店舗サブウインドウ呼出関数
	call csOpenTenpoSubWin
	
%>	<%call asJava%>
	<!--HTML本文開始-->
	<body onload="frmSearch.radKensakuJyouken[0].onclick();
<% if agintDaiBunruiDataCnt <> 0 then %>
	csChgSecondListValue(frmSearch.selTyuuBunrui,frmSearch.selDaiBunrui.selectedIndex
    ,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);
<% end if %>
    " onunload="afjWinClose();">
    
    <form action="crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
	<!--検索条件--><table><tr><td></td></tr></table>
	<table width="420px" border="1" cellspacing="1" cellpadding="2" align="center" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<!--対象年月-->
		<tr>
			<td nowrap width="60px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">検索年月</font></td>
		    <td noWrap HEIGHT="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<!--年-->
			<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px">
			<%
			for aplngIdx = cint(apintYear) - cint(ZAIKO_YEARRANGE) to  cint(apintYear)
				if (CINT(aplngIdx) = cint(apintYear)) then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月-->
			<select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px">
			<%
			for aplngIdx = 1 to  12
		
				if (cint(aplngIdx) = cint(apintMonth)) then	'システム月度か？%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月度
			
		</td>
		<td nowrap width="206px" align="center" bgcolor="<% = GG_TABLE_FIELD %>">
		    <input type="button" value="入力リセット" style="WIDTH: 100px;" id="reset1" name="btnReset" onclick="frmSearch.radKensakuJyouken.value=0;afChgKensakuJyouken();reset();
					<% if agintDaiBunruiDataCnt <> 0 then %>
						csChgSecondListValue(frmSearch.selTyuuBunrui,frmSearch.selDaiBunrui.selectedIndex
					    ,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);
					<% end if %>afjWinClose();">
		</td>
		</tr>
		<!--検索条件-->
		<tr>
		    <td nowrap width="60px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">検索条件</font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
				<input type="radio" name="radKensakuJyouken" value="0" checked onclick="frmSearch.radKensakuJyouken.value=this.value;afChgKensakuJyouken();">店舗別
				<input type="radio" name="radKensakuJyouken" value="1" onclick="frmSearch.radKensakuJyouken.value=this.value;afChgKensakuJyouken();">部門別
		<tr height="27px"> 
		<%
			if agintTenpoKbn = "1" then
				apstrTenpotitle = GG_TABLE_TITLE_SEARCH
			else
				apstrTenpotitle = GG_TABLE_TITLE
			end if
		%>
			<td nowrap width="100px" bgcolor="<%= apstrTenpotitle%>">
				<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
				<tr>
					<td align="left">
						<font color="white">店舗名</font>
					</td>
					<%if agintTenpoKbn = "1" then %>
					<td align="right" style="cursor:pointer;"
					  onclick="csOpenTenpoOnlySubWinS('frmSearch.selTenpo','<%= aglngKigyoCd %>','<%= agstrKitenbi %>',undefined,'');"
					  onblur="if (frmSearch.radKensakuJyouken.value != '0') {
								csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,null,true,true,valBumon,txtBumon,cntBumon);
							  }">
						<img src="../images/megane.gif" width="17px" height="17px">
					</td>
					<% end if %>
					<td width="30px"></td>
				</tr>
				</table>
			</td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>"><div id="divTenpoHTML"></div></td>
			<td nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">部門名</font></td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>"><div id="divBumonHTML"></div></td>
		</tr>
        <!--食材大分類-->
		    <td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材大分類</font></td>
		    <td nowrap valign="top" bgcolor="<% = GG_TABLE_FIELD %>">
		        <select name="selDaiBunrui" style="WIDTH:250px" size="1" onchange="csChgSecondListValue(frmSearch.selTyuuBunrui,frmSearch.selDaiBunrui.selectedIndex,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);">
				<% call csMakeList(agstrDaibunruiDataTbl,0,1,"NOSELECT",true,agintDaibunruiDataCnt) %>
		        </select></td>
        <!--食材中分類-->
		    <td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材中分類</font></td>
		    <td nowrap valign="top" bgcolor="<% = GG_TABLE_FIELD %>">
		        <select name="selTyuuBunrui" style="WIDTH:200px" size="1">
<% if agintDaiBunruiDataCnt = 0 then %>
                    <option value="NOSELECT">選択なし</option>
<% end if %>
		        </select></td></tr>
	</table>	

	<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
    <input type="hidden" name="hidSysDate" value="<%= cstr(apintYear) & cstr(apintMonth)%>">
    <input type="hidden" name="hidShime" value="<%=agstrShime%>">
    <input type="hidden" name="hidKessanM" value="<%=agstrKessanM%>">
    <input type="hidden" name="hidKessanD" value="<%=agstrKessanD%>">
    <input type="hidden" name="hidNendoFlg" value="<%=agintNendoFlg%>">
    <input type="hidden" name="hidGetudoFlg" value="<%=agintGetudoFlg%>">
    <input type="hidden" name="hidCompDate" value="<%=apstrCompare%>">
    <input type="hidden" name="hidSelTenpoInd" value="0">
    <input type="hidden" name="hidShimebi" value="<%=agstrShimebi%>">
    <input type="hidden" name="hidMZaikoFlg" value="<%=agstrMZaikoFlg%>">
    <input type="hidden" name="selKigyo" value="<%=aglngKigyoCd%>">
    <input type="hidden" name="AllKigyoCSV" value="<%=aglngKigyoCd%>">
    <input type="hidden" name="AllTenpoCSV" value="<%=agstrAllTenpoCSV%>">
	</form>
	</body>
	</html>

<%
End Sub

function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    dim i
	Dim xintDefDay		'初期日付
	Dim xintGetsudo
    Dim xTemp
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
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
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(0)
		exit function
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2) '決算日
	agstrKessanM = right("00" & apstrData(0,0),2) '決算月
	agintNendoFlg = apstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ
	agstrShimebi = apstrData(1,0)
	'基点日の算出
	Call csGetGetudo(agstrSysDate, agstrKessanD ,agintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, agstrKessanD, agintGetudoFlg, agstrKitenbi, xTemp)
	
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	
	afGetHiduke = true

End function

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND	M_店舗.店舗CD = " & aglngTenpoCd
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function

Function afGetTenpo()
'************************************************************************
'*  関数名		: Function afGetTenpo() 
'*  版数		: 001
'*  機能概要	: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考　		:
'*  更新履歴	: 2010/04/20 Ver 001 版数を001とする by oisi
'************************************************************************
	Dim xIdx

	afGetTenpo = False
	
	'本部ﾛｸﾞｵﾝ時のみ店舗検索を実行
	If agintTenpoKbn <> "1" Then
		afGetTenpo = True
		Exit Function
	End If
	
	'店舗検索実行
	Select Case cfGetTenpo(aglngKigyoCd, agstrKitenbi, "", agintTenpoDataCnt, agstrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error", "ggr170")
			call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			call asErrorHTML(1)
			Exit Function
	End Select
	
	'選択なし用店舗ｺｰﾄﾞCSV
	agstrAllTenpoCSV = ""
	For xIdx = 0 To Ubound(agstrTenpoDataTbl,2)
		If agstrAllTenpoCSV = "" Then
			agstrAllTenpoCSV = agstrAllTenpoCSV & "'" & agstrTenpoDataTbl(0,xIdx) & "'"
		Else
			agstrAllTenpoCSV = agstrAllTenpoCSV & ",'" & agstrTenpoDataTbl(0,xIdx) & "'"
		End If
	Next
	
	'正常終了
	afGetTenpo = True
End Function

function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetBumon = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,部門CD,部門名称"
	apstrSQL = apstrSQL & " FROM M_部門"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	if agintTenpoKbn <> "1" then
		apstrSQL = apstrSQL & " and 店舗CD = " & aglngTenpoCd
	end if
	apstrSQL = apstrSQL & " UNION SELECT 店舗CD,0 AS 部門CD,'未設定' AS 部門名称"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	if agintTenpoKbn <> "1" then
		apstrSQL = apstrSQL & " and 店舗CD = " & aglngTenpoCd
	end if
	apstrSQL = apstrSQL & " ORDER BY 店舗CD,部門CD"

	select case cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,True)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	'case SQL_DATA_NONE
	'検索データ無し
		'call asErrorHTML(1)
		'exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valBumon"								        '部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBumon"									        '部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBumon"								        '部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoDataTbl,cgintFirst)					        '配列セット(店舗)
	call csMoveArray(agstrBumonDataTbl,cgintSecond)					        '配列セット(部門)
	call csMakeSecondArray(SQL_SUCCESS,agintTenpoDataCnt,0,0,1,2)	        'Java配列セット
	call csChgSecondListValue
	
	if agintTenpoKbn = "0" then

	end if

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
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetDaiBunrui = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 大分類CD,大分類名称"
	apstrSQL = apstrSQL & " FROM M_大分類"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 大分類CD"

	select case cfMkArraySearchData(apstrSQL,agintDaiBunruiDataCnt,agstrDaiBunruiDataTbl,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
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
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2002/04/17 Ver 002 中分類がなくてもOK  by みやぎ
'************************************************************************
    Dim apstrSQL				'SQL文
	Dim apTemp
	Dim apstrKekka
	
	afGetTyuuBunrui = false

    '企業仕入先マスタからデータ取得
    apstrSQL = "SELECT 大分類CD,中分類CD,中分類名称"
    apstrSQL = apstrSQL & " FROM M_中分類"
    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
    apstrSQL = apstrSQL & " ORDER BY 大分類CD,中分類CD"

    select case cfMkArraySearchData(apstrSQL,apTemp,agstrTyuuBunruiDataTbl,True)
    case SQL_SUCCESS
		apstrKekka = SQL_SUCCESS
    case SQL_DATA_NONE
		apstrKekka = SQL_DATA_NONE
    case SQL_NG
    'エラー
    	call asErrorHTML(SQL_NG)
    	exit function
    end select
	
    '親子ドロップダウンリスト用配列作成
    cgstrSecondValueNm	= "valTyuuBunrui"								        '中分類リストボックスVALUE JAVA格納配列名
    cgstrSecondTextNm = "txtTyuuBunrui"									        '中分類リストボックスTEXT JAVA格納配列名
    cgstrSecondCountNm	= "cntTyuuBunrui"								        '中分類リスト組織上位毎カウント JAVA格納配列名
    call csMoveArray(agstrDaiBunruiDataTbl,cgintFirst)					        '配列セット(大分類)
    call csMoveArray(agstrTyuuBunruiDataTbl,cgintSecond)					    '配列セット(中分類)
    call csMakeSecondArray(apstrKekka,agintDaiBunruiDataCnt,0,0,1,2)	        'Java配列セット
    call csChgSecondListValue
    
	afGetTyuuBunrui = true
	
End function

function afGetZaikoShime()
'************************************************************************
'*  関数名　　: function afGetZaikoShime() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の在庫ｺﾝﾄﾛｰﾙﾏｽﾀデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrSQL				'SQL文
	
	afGetZaikoShime = false 
	agstrMZaikoFlg = 0
	
	apstrSQL = "select 締年月 from M_在庫ｺﾝﾄﾛｰﾙ where 企業CD = " & aglngKigyoCd
	select case cfGetSearchData(apstrSQL,agstrShime,True)
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_SUCCESS
		'締年月がNULLの場合はシステム年月から
		if isnull(agstrShime) = true or agstrShime = "" then
			agstrShime = format(dateadd("m",-2,agstrGetudo),"yyyy/mm")
			agstrMZaikoFlg = 1
		end if
	case SQL_DATA_NONE
		'agstrShime = format(dateadd("m",-2,agstrGetudo),"yyyy/mm")
		'agstrMZaikoFlg = 1
		call asErrorHTML(3)
		exit function
	end select
	
	afGetZaikoShime = true
	
end function

Sub asErrorHTML(agintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
<%
sub asJava()
'************************************************************************
'*  関数名　　: Sub asJava() 
'*  版数　　　: 001
'*  機能概要　: java文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintidx 
%>
<script language="JavaScript">
<!--
//検索実行
function afSearch()
{
	if (afComDate()){
	parent.fraList.frmSearch.submit();
	}
}

//検索条件変更時、部門の表示・非表示を切り替える
function afChgKensakuJyouken()
{
    var apstrHtml="";

    if (frmSearch.radKensakuJyouken.value == "0") {
		apstrHtml="";
		<% if agintTenpoKbn = "1" then %>
				apstrHtml = apstrHtml + "<select id='idTenpo' name='selTenpo' style='WIDTH:250px' size='1' "
				apstrHtml = apstrHtml + "onchange='document.frmSearch.hidSelTenpoInd.value=this.selectedIndex;' onblur='document.frmSearch.hidSelTenpoInd.value=this.selectedIndex;'>"
				apstrHtml = apstrHtml + "<option value='NOSELECT'>選択なし</option>"
				<%for apintidx = 0 to cint(agintTenpoDataCnt) - 1%>
					apstrHtml = apstrHtml + "<option value='<%=agstrTenpoDataTbl(0,apintidx)%>'><%=agstrTenpoDataTbl(1,apintidx)%></option>"
				<%next%>
				apstrHtml = apstrHtml + "</select>"
				apstrHtml = apstrHtml + "<input type='hidden' name='selBumon' value='NOSELECT'>"
		<% else %>
		       apstrHtml = apstrHtml + "<%=agstrTenpoNm%>"
		       apstrHtml = apstrHtml + "<input type='hidden' name='selTenpo' value=<%=aglngTenpoCd%>>"
		       apstrHtml = apstrHtml + "<input type='hidden' name='selBumon' value='NOSELECT'>"
		<% end if %>
		divTenpoHTML.innerHTML = apstrHtml;
		divBumonHTML.innerHTML = "　";
    }else{
		apstrHtml="";
		<% if agintTenpoKbn = "1" then %>
			apstrHtml = apstrHtml + "<select id='idTenpo' name='selTenpo' style='WIDTH:250px' size='1'"
			apstrHtml = apstrHtml + "onchange='document.frmSearch.hidSelTenpoInd.value=this.selectedIndex;csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,null"
			apstrHtml = apstrHtml + ",true,true,valBumon,txtBumon,cntBumon);' onblur='document.frmSearch.hidSelTenpoInd.value=this.selectedIndex;'>"
			apstrHtml = apstrHtml + "<option value='NOSELECT'>選択なし</option>"
			<%for apintidx = 0 to cint(agintTenpoDataCnt) - 1%>
				apstrHtml = apstrHtml + "<option value='<%=agstrTenpoDataTbl(0,apintidx)%>'><%=agstrTenpoDataTbl(1,apintidx)%></option>"
			<%next%>
			apstrHtml = apstrHtml + "</select>"
		<% else %>
			apstrHtml = apstrHtml + "<%=agstrTenpoNm%>"
			apstrHtml = apstrHtml + "<input type='hidden' name='selTenpo' value=<%=aglngTenpoCd%>>"
		<% end if %>
		divTenpoHTML.innerHTML = apstrHtml;
		
		apstrHtml =	"<select name='selBumon' style='WIDTH:200px' size='1'>"
		apstrHtml = apstrHtml + "</select></td>"
		divBumonHTML.innerHTML = apstrHtml;
		<% if agintTenpoKbn = "1" then %>
		csChgSecondListValue(frmSearch.selBumon,'NOSELECT',null,true,true,valBumon,txtBumon,cntBumon);
		<% else %>
		csChgSecondListValue(frmSearch.selBumon,0,null,false,true,valBumon,txtBumon,cntBumon);
		<%end if%>
		
    }

    <% if agintTenpoKbn = "1" then %>
		document.frmSearch.selTenpo.selectedIndex=document.frmSearch.hidSelTenpoInd.value;
		document.frmSearch.selTenpo.onchange();
	<%end if%>

}

function afComDate(){
	var Shime = document.frmSearch.hidCompDate.value;
	var KensakuYY = document.frmSearch.Taisho_Year;
	var KensakuMM = document.frmSearch.Taisho_Month
	var SysDate = document.frmSearch.hidSysDate.value;
	var xTaisyoTo;
	
	//対象年月のフォーマット
	xTaisyoTo = KensakuYY.value;
	if (KensakuMM.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + KensakuMM.value;
	}else{
		xTaisyoTo = xTaisyoTo + KensakuMM.value;
	}
	//if ((Shime=="")==true){	
		//大小比較
		if (eval(xTaisyoTo) > eval(SysDate)){
			alert("未来データは入力できません");
			return false;
		}
	//	return true;
	//}else{
		//大小比較
		if (eval(xTaisyoTo) > eval(Shime)){
			alert("在庫管理日付より未来日付は入力できません");
			return false;
		}
		return true;		
	//}
}

window.onload = function() {
document.getElementById("idTenpo").onselect = function(){
alert("テスト");
}
}

-->
</script>
<%end sub%>