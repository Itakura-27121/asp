<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 検索部表示
'*  備考        : 
'*  更新履歴    : Rev 13.7.29 アイビー向け開発のためggf140より分割し作成 by 江崎
'*  更新履歴    : Rev 13.11.29 絞込条件追加、実棚卸数表示 by 酒匂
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
    Dim agintTenpoKbn			    '店舗区分【0：店舗 1：本部】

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
	Dim agstrKitenbi
 	Dim agstrMZaikoFlg				'在庫ｺﾝﾄﾛｰﾙﾏｽﾀ有り無し
 	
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
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    agstrTenpoNm = Session("wk_BrcName")    '店舗名

	'入出庫年度の情報取得
	if afGetHiduke() = false then exit sub
	
	'在庫の締情報取得
	if afGetShime() = false then exit sub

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
	
	'大分類マスタの情報取得
    if afGetDaiBunrui() = false then exit sub

	'中分類マスタの情報取得
    if afGetTyuuBunrui() = false then exit sub
    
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
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'*  更新履歴    : Rev 13.11.29 絞込条件追加、実棚卸数表示 by 酒匂
'************************************************************************
	Dim apintIdx
	Dim apstrTenpotitle

	'店舗サブウインドウ呼出関数
	call csOpenTenpoSubWin

%>
	<!--HTML本文開始-->
	<body onload="
	parent.fraList.idBumon.innerHTML='&nbsp;'
    csChgSecondListValue(frmSearch.selTyuuBunrui,frmSearch.selDaiBunrui.selectedIndex,
    null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);"
    onunload="afjWinClose();">
    <form action="../tgf140/meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件-->
	<table width="440px" border="1" cellspacing="1" cellpadding="2" align="center" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		
		<!--検索結果表示件数-->
		<tr>
			<td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
			    <font color="white">表示件数</font></td>
			<td NOWRAP WIDTH="185px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<select id="selHyojiKensuList" name="selHyojiKensuList" style="WIDTH:45px">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
				</select>
				<font color="black">件</font></td>
			<td nowrap width="206px" align="center" bgcolor="<% = GG_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH: 100px;" id="reset1" name="btnReset" onclick="reset();afSetBumonHTML();
					csChgSecondListValue(frmSearch.selTyuuBunrui,frmSearch.selDaiBunrui.selectedIndex,
					null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);afjWinClose();"></td></tr>
		<!--入出庫年度-->
		<tr>
		    <td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">対象年月度</font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
				<select size="1" name="TaisyoYear" style="HEIGHT: 20px; WIDTH: 55px">
				<%	for apintIdx = cint(agstrNendo) - ZAIKO_YEARRANGE to cint(agstrNendo) %>
				<%		if apintIdx = cint(agstrNendo) then	'ｼｽﾃﾑ年か？%>
							<option value="<% = apintIdx %>" selected><%=apintIdx%></option>
				<%		else%>	
							<option value="<% = apintIdx %>"><%=apintIdx%></option>
				<%		end if%>			
				<%	next%>
				</select>&nbsp;年&nbsp;
				<select name="TaisyoMonth" size="1" style="HEIGHT: 20px; WIDTH: 40px">
				<%	for apintIdx = 1 to 12 
						if apintIdx = cint(right(agstrGetudo,2)) then%>
							<option value="<% = right("00" & apintIdx,2) %>" selected><%=apintIdx%></option>
				<%		else%>									
							<option value="<% = right("00" & apintIdx,2) %>"><%=apintIdx%></option>
				<%		end if%>	 	
				<%	next%>
				</select>&nbsp;月度&nbsp;</td></tr>
		<!--検索条件-->
		<tr>
		    <td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">検索条件</font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
				<input type="radio" name="radKensakuJyouken" value="0" checked onclick="frmSearch.hidKensakuJoken.value=this.value;afSetBumonHTML();">店舗別
<% if agintTenpoKbn = "1" then '本部の場合%>	    
				<input type="radio" name="radKensakuJyouken" value="1" onclick="frmSearch.hidKensakuJoken.value=this.value;afSetBumonHTML();
						 csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,null,true,true,valBumon,txtBumon,cntBumon);">
<% else %>
				<input type="radio" name="radKensakuJyouken" value="1" onclick="frmSearch.hidKensakuJoken.value=this.value;afSetBumonHTML();
						 csChgSecondListValue(frmSearch.selBumon,'0',null,false,true,valBumon,txtBumon,cntBumon);">
<% end if %>
			部門別</td></tr>
	    <!--店舗データ-->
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
					<td align="right" style="cursor:pointer;" onclick="csOpenTenpoOnlySubWinS('frmSearch.selTenpo','<%= aglngKigyoCd %>','<%= agstrKitenbi %>',undefined,'');" <% if agintTenpoKbn = "1" then '本部の場合%> onblur="afChangeTenpo();" <% end if %>>
						<img src="../images/megane.gif" width="17px" height="17px">
					</td>
					<% end if %>
					<td width="30px"></td>
				</tr>
				</table>
			</td>
			<td bgcolor="<% = GG_TABLE_FIELD %>">
<% if agintTenpoKbn = "1" then '本部の場合%>	    
				<select name="selTenpo" style="WIDTH:250px" size="1" onchange="afChangeTenpo();">
<% call csMakeList(agstrTenpoDataTbl,0,1,"NOSELECT",true,agintTenpoDataCnt) %>
				</select>
<% else %>
        <%=agstrTenpoNm%>
        <input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">   
<% end if %>
		</td>
        <!--部門名-->
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">部門名</font></td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" id="idBumon"></td></tr>
        <!--食材大分類-->
		<tr> 
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材大分類</font></td> 
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selDaiBunrui" style="WIDTH:250px" size="1" onchange="csChgSecondListValue
				 (frmSearch.selTyuuBunrui,frmSearch.selDaiBunrui.selectedIndex,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);">
<% call csMakeList(agstrDaiBunruiDataTbl,0,1,"NOSELECT",true,agintDaiBunruiDataCnt) %>
				</select></td>
        <!--食材中分類-->
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材中分類</font></td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selTyuuBunrui" style="WIDTH:200px" size="1">
				</select></td></tr>
		<!--絞込み条件-->
		<tr>
		    <td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>" rowspan="2">
		    	<font color="white">出力条件</font></td>
			<td nowrap width="" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
			    <input type="checkbox" name="chkZanAri" value="1">当月残有りのみ　　</td></tr>
	        <tr>
			<td nowrap width="" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
			    <input type="checkbox" name="chkTanaoroshiZumi" checked value="1">棚卸実施済み　　
			    <input type="checkbox" name="chkTanaoroshiMi" checked value="1">棚卸未実施
			</td></tr>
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
    <input type="hidden" name="hidEditFlg">
    <input type="hidden" name="hidMZaikoFlg" value="<%=agstrMZaikoFlg%>">
    <input type="hidden" name="selKigyo" value="<%=aglngKigyoCd%>">
    <input type="hidden" name="AllKigyoCSV" value="<%=aglngKigyoCd%>">
    <input type="hidden" name="AllTenpoCSV" value="<%=agstrAllTenpoCSV%>">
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
	Dim xIdx
    Dim apstrSQL				'SQL文

	afGetTenpo = false
	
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
	
	'部門マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,部門CD,部門名称"
	apstrSQL = apstrSQL & " FROM M_部門"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	'"未設定"をセット
	apstrSQL = apstrSQL & " UNION "
	apstrSQL = apstrSQL & "SELECT 店舗CD,0 as 部門CD,'未設定' as 部門名称"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 店舗CD,部門CD"

	select case cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,True)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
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

	afGetDaiBunrui = false
	
	'大分類マスタからデータ取得
	apstrSQL = "SELECT 大分類CD,大分類名称"
	apstrSQL = apstrSQL & " FROM M_大分類"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 大分類CD"

	select case cfMkArraySearchData(apstrSQL,agintDaiBunruiDataCnt,agstrDaiBunruiDataTbl,True)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(3)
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
'*  更新履歴　: 2002/01/09 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2002/04/17 Ver 002 中分類がなくてもOK  by みやぎ
'************************************************************************
    Dim apstrSQL				'SQL文
	Dim apstrKekka
	afGetTyuuBunrui = false
	
	'中分類マスタからデータ取得
	apstrSQL = "SELECT 大分類CD,中分類CD,中分類名称"
	apstrSQL = apstrSQL & " FROM M_中分類"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 大分類CD,中分類CD"

	select case cfMkArraySearchData(apstrSQL,agintTyuuBunruiDataCnt,agstrTyuuBunruiDataTbl,True)
	case SQL_SUCCESS
		apstrKekka = SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		apstrKekka = SQL_DATA_NONE
		'call asErrorHTML(4)
		'exit function
	end select
	
    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valTyuuBunrui"								        '中分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTyuuBunrui"									        '中分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTyuuBunrui"								        '中分類リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrDaiBunruiDataTbl,cgintFirst)					        '配列セット(大分類)
	call csMoveArray(agstrTyuuBunruiDataTbl,cgintSecond)							'配列セット(中分類)
	call csMakeSecondArray(apstrKekka,agintDaiBunruiDataCnt,0,0,1,2)	        'Java配列セット
	call csChgSecondListValue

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
	
	'基点日の算出
	Call csGetGetudo(agstrSysDate, agstrKessanD ,agintGetudoFlg, xintGetsudo)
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
	apstrSql = " SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ" & _
			   " WHERE 企業CD=" & aglngKigyoCd
	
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
	parent.fraList.frmSearch.submit();
}

function afSetBumonHTML()
{

	//部門別のとき
	if (frmSearch.hidKensakuJoken.value=='1'){ 	
		apstrHTML = "<select name='selBumon' style='WIDTH:200px' size='1'></select>";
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

	if (frmSearch.chkTanaoroshiZumi.checked == false && frmSearch.chkTanaoroshiMi.checked == false) {
	    alert("「棚卸実施済み」「棚卸未実施」どちらかひとつ以上チェックしてください");
	    return false;

	}
	return true;

}

-->
</script>

