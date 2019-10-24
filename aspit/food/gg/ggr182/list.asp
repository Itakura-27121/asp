<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/04/26 Ver 001 版数を001とする by oisi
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
    Dim agintTenpoKbn			    '店舗区分【0：店舗 1：本部
    Dim agstrShime					'在庫締年月

    Dim agstrKigyoDataTbl()		    '企業名保存配列
    Dim agintKigyoDataCnt		    '企業名保存配列・件数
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
	Dim agstrMZaikoFlg				'M_在庫ｺﾝﾄﾛｰﾙ
	Dim agstrKitenbi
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
	if not cfSessionChk Then
		Call asErrorHTML()
		Exit Sub
	End If

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    agstrTenpoNm = Session("wk_BrcName")    '店舗名
    
	call csChgSecondListValue
	call csChgThirdListValue
	
	'店舗区分を取得
	If Not afGetTenpoKbn() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
    '年月取得
    If Not afGetHiduke() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'企業マスタの情報取得
	If Not afGetKigyo Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'店舗マスタの情報取得
	If Not afGetTenpo() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'部門マスタの情報取得
	If Not afGetBumon() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'大分類マスタの情報取得
    If Not afGetDaiBunrui() Then
		Call asErrorHTML()
		Exit Sub
	End If

	'中分類マスタの情報取得
    If Not afGetTyuuBunrui() Then
		Call asErrorHTML()
		Exit Sub
	End If
    
    '在庫ｺﾝﾄﾛｰﾙﾏｽﾀの情報取得
	If Not afGetZaikoShime() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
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
Dim xChgSelTenpo
Dim xChgSelBumon
Dim xChgSelDaiBunrui
Dim xChgSelTyuuBunrui

	'店舗セレクトボックスの生成処理
	xChgSelTenpo = "csChgSecondListValue(frmSearch.selTenpo, frmSearch.selKigyo.selectedIndex, null, false, true, valTenpo, txtTenpo, cntTenpo);"
	xChgSelBumon = "csChgThirdListValue(frmSearch.selBumon, frmSearch.selKigyo.selectedIndex, frmSearch.selTenpo.selectedIndex, null, false, true, true, valBumon, txtBumon, cntBumon);"
	xChgSelDaiBunrui = "csChgSecondListValue(frmSearch.selDaiBunrui, frmSearch.selKigyo.selectedIndex, null, false, true, valDaiBunrui, txtDaiBunrui, cntDaiBunrui);"
	xChgSelTyuuBunrui = "csChgThirdListValue(frmSearch.selTyuuBunrui, frmSearch.selKigyo.selectedIndex, frmSearch.selDaiBunrui.selectedIndex, null, false, true, true, valTyuuBunrui, txtTyuuBunrui, cntTyuuBunrui);"
	
	apintYear = left(agstrGetudo,4)
	apintMonth = mid(agstrGetudo,6,2)
	if agstrShime <> "" then
		apstrCompare = format(dateadd("m",2,agstrShime),"yyyymm")
	else
		apstrCompare = "999999"
	end if
	
	call asJava
%>

	<!--HTML本文開始-->
	<body onload="frmSearch.radKensakuJyouken[0].onclick();
		<%=xChgSelTenpo%>;<%=xChgSelBumon%>;
	<% if agintDaiBunruiDataCnt <> 0 then %>
		<%=xChgSelDaiBunrui%>;<%=xChgSelTyuuBunrui%>;
	<% end if %>
		">
    
    <form action="../ggr180/crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
	<!--検索条件--><table><tr><td></td></tr></table>
	<table width="420px" border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<% = GG_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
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
		<td nowrap width="150px" align="center" bgcolor="<% = GG_TABLE_FIELD %>">
		    <input type="button" value="入力リセット" style="WIDTH: 100px;" id="reset1" name="btnReset" 
					onclick="frmSearch.radKensakuJyouken.value=0;reset();
						document.getElementById('divBumonHTML').style.visibility='hidden';
						frmSearch.selKigyo.selectedIndex=0;
						<%=xChgSelTenpo%>;
						<%=xChgSelBumon%>;
					<% if agintDaiBunruiDataCnt <> 0 then %>
						<%=xChgSelDaiBunrui%>;
						<%=xChgSelTyuuBunrui%>;
					<% end if %>
						">
		</td>
		</tr>
		<!--検索条件-->
		<tr>
		    <td nowrap width="60px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">検索条件</font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
				<input type="radio" name="radKensakuJyouken" value="0" checked 
				    onclick="frmSearch.radKensakuJyouken.value=0;
				    document.getElementById('divBumonHTML').style.visibility='hidden';">店舗別
				<input type="radio" name="radKensakuJyouken" value="1" 
				    onclick="frmSearch.radKensakuJyouken.value=1;
				    document.getElementById('divBumonHTML').style.visibility='visible';">部門別
		<tr height="27px">
			<td width="60px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>企業名(E)</font></td>
		    <td nowrap bgcolor=<% = GG_TABLE_FIELD %> colspan='3'>
		        <select name='selKigyo' style='WIDTH:300px' align="left" 
		        onchange="<%=xChgSelTenpo%>;<%=xChgSelBumon%>;<%=xChgSelDaiBunrui%>;<%=xChgSelTyuuBunrui%>;">
					<%Call csMakeList(agstrKigyoDataTbl, 0, 1, "NOSELECT", False, agintKigyoDataCnt)%>	
		        </select>
		    </td>
		</tr>
		<tr height="27px">
			<td width="60px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>店舗名</font></td>
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %>><div id="divTenpoHTML">
				<select name='selTenpo' style='WIDTH:150px' size='1' onchange="<%=xChgSelBumon%>;">
					<option value='NOSELECT'>選択なし</option>
				</select>
			</div></td>
			<td nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>部門名</font></td>
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %>><div id="divBumonHTML">
				<select name='selBumon' style='WIDTH:150px' size='1'>
					<option value='NOSELECT'>選択なし</option>
				</select>
			</div></td>
		</tr>
        <!--食材大分類-->
		    <td width='80px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>食材大分類</font></td>
		    <td nowrap valign='top' bgcolor=<% = GG_TABLE_FIELD %>>
		        <select name='selDaiBunrui' style='WIDTH:150px' size='1' onchange='<%=xChgSelTyuuBunrui%>;'>
					<option value='NOSELECT'>選択なし</option>
		        </select></td>
        <!--食材中分類-->
		    <td width='80px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>食材中分類</font></td>
		    <td nowrap valign='top' bgcolor=<% = GG_TABLE_FIELD %>>
		        <select name='selTyuuBunrui' style='WIDTH:150px' size='1'>
                    <option value="NOSELECT">選択なし</option>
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
    <input type="hidden" name="AllKigyoCSV" value="<%=agstrAllKigyoCSV%>">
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
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 0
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
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function

Function afGetKigyo()
'************************************************************************
'*  関数名		: Function afGetKigyo()
'*  版数　　	: 001
'*  機能概要	: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　	: 無し
'*  戻り値　	: True:成功、False:失敗
'*  備考		: FCｼﾞｰ企業を検索
'*  更新履歴	: 2010/02/10 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	
	afGetKigyo = False
	
	'企業配列取得
	Select Case cfGetKigyoE(aglngKigyoCd, agstrKitenbi, 0, agintKigyoDataCnt, agstrKigyoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):企業配列取得エラー(" & err.Description & ")", "Error","ggr182")
			agintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 0
			Exit Function
	End Select
	
	call csMoveArray(agstrKigyoDataTbl,cgintFirst)							'配列セット(企業)
	
	'正常終了
	afGetKigyo = True
End Function

Function afGetTenpo()
'************************************************************************
'*  関数名　	: Function afGetTenpo() 
'*  版数　　	: 001
'*  機能概要	: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　	: 無し
'*  戻り値　	: True:成功、False:失敗
'*  備考　　	:
'*  更新履歴	: 2010/02/10 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx

	afGetTenpo = False
	
	'店舗配列取得
	Select Case cfGetTenpoE(aglngKigyoCd, agstrKitenbi, 0, agintTenpoDataCnt, agstrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error","ggr182")
			agintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 1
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
	
	'正常終了
	afGetTenpo = True
End Function

function afGetBumon()
'************************************************************************
'*  関数名		: function afGetBumon() 
'*  版数		: 001
'*  機能概要	: 検索条件の部門データ取得
'*  引数		: 無し
'*  戻り値		: True:正常終了、False:異常終了
'*  備考		:
'*  更新履歴	: 2010/04/20 Ver 001 版数を001とする by oisi
'*              : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応(バグ修正) by tamura
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetBumon = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT"
	apstrSQL = apstrSQL & " 企業CD"
	apstrSQL = apstrSQL & ",right('0000000'+convert(varchar,企業CD),8)"
	apstrSQL = apstrSQL & " +right('000'+convert(varchar,店舗CD),4) AS 店舗CD"
	apstrSQL = apstrSQL & ",部門CD,部門名称"
	apstrSQL = apstrSQL & ",CASE WHEN 企業CD = '" & aglngKigyoCd & "' THEN '0'"
	apstrSQL = apstrSQL & " ELSE 企業CD END AS 表示順"
	apstrSQL = apstrSQL & " FROM M_部門"
	apstrSQL = apstrSQL & " WHERE right('0000000'+convert(varchar,企業CD),8)"
	apstrSQL = apstrSQL & " +right('000'+convert(varchar,店舗CD),4) IN (" & agstrAllTenpoCSV & ")"
	apstrSQL = apstrSQL & " UNION SELECT"
	apstrSQL = apstrSQL & " 企業CD"
	apstrSQL = apstrSQL & ",right('0000000'+convert(varchar,企業CD),8)"
	apstrSQL = apstrSQL & " +right('000'+convert(varchar,店舗CD),4) AS 店舗CD"
	apstrSQL = apstrSQL & ",0 AS 部門CD,'未設定' AS 部門名称"
	apstrSQL = apstrSQL & ",CASE WHEN 企業CD = '" & aglngKigyoCd & "' THEN '0'"
	apstrSQL = apstrSQL & " ELSE 企業CD END AS 表示順"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE right('0000000'+convert(varchar,企業CD),8)"
	apstrSQL = apstrSQL & " +right('000'+convert(varchar,店舗CD),4) IN (" & agstrAllTenpoCSV & ")"
	apstrSQL = apstrSQL & " ORDER BY 表示順,店舗CD,部門CD"

	select case cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,True)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		agintError = SQL_NG
		exit function
	'case SQL_DATA_NONE
	'検索データ無し
		'call asErrorHTML(1)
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
'*  関数名		: function afGetDaiBunrui() 
'*  版数		: 001
'*  機能概要	: 検索条件の大分類データ取得
'*  引数		: 無し
'*  戻り値		: True:正常終了、False:異常終了
'*  備考		:
'*  更新履歴	: 2010/04/20 Ver 001 版数を001とする by oisi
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
		agintError = SQL_NG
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
'*  関数名		: function afGetTyuuBunrui() 
'*  版数		: 001
'*  機能概要	: 検索条件の中分類データ取得
'*  引数		: 無し
'*  戻り値		: True:正常終了、False:異常終了
'*  備考		:
'*  更新履歴	: 2010/04/20 Ver 001 版数を001とする by oisi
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
		agintError = SQL_NG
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
	
	select case cfGetSearchData(apstrSQL,agstrShime,True)
	case SQL_NG
	'エラー
		agintError = SQL_NG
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
		agintError = 3
		exit function
	end select
	
	afGetZaikoShime = true
	
end function

Sub asErrorHTML()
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
		top.location.href = "../ggr180/error.asp?errorCd=<% = agintError %>";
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

//検索条件変更時、大分類と中分類の表示・非表示を切り替える
function afChgKensakuJyouken()
{
    var apstrHtml="";

    if (frmSearch.radKensakuJyouken.value == "0") {
		apstrHtml="";
		<% if agintTenpoKbn = "1" then %>
				apstrHtml = apstrHtml + "<select name='selTenpo' style='WIDTH:150px' size='1' onchange='document.frmSearch.hidSelTenpoInd.value=this.selectedIndex;'>"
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
			apstrHtml = apstrHtml + "<select name='selTenpo' style='WIDTH:150px' size='1'"
			apstrHtml = apstrHtml + "onchange='document.frmSearch.hidSelTenpoInd.value=this.selectedIndex;csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,null"
			apstrHtml = apstrHtml + ",true,true,valBumon,txtBumon,cntBumon);'>"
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
		
		apstrHtml =	"<select name='selBumon' style='WIDTH:150px' size='1'>"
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
-->
</script>
<%end sub%>