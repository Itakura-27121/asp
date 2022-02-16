<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : search.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/12/07 Rev 7.12.10 新規作成 by 山村
'*                : Rev 22.1.25 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）・No1 by 川上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajReset(){
	var jFlg =frmSearch.hidKikanFlg.value
	frmSearch.reset();
	ajSetHTML(jFlg);
}

function ajChkSearch(){
	
	parent.fraCommand.ajOpenWin(500,130);
	
}
function ajDLSubmit(){
	
	//alert();
	frmSearch.submit();
	
}
//-->
</script>

</head>

<%

'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim apintComType				'(0:共通,1:管理者,2:業者,3:企業本部,4:店舗,5:SVR)
Dim apstrPrcID                  'ﾌﾟﾛｸﾞﾗﾑID
Dim apstrLogonID				'ﾛｸﾞｲﾝID
Dim apstrSysDate				'システム日付
Dim apintGyotaiCnt				'業態ﾃﾞｰﾀ総数
Dim apstrGyotaiTblData()		'業態ﾃﾞｰﾀ配列
Dim apintChikuCnt				'地区ﾃﾞｰﾀ総数
Dim apstrChikuTblData()			'地区ﾃﾞｰﾀ配列
Dim apintTenpoCnt				'店舗ﾃﾞｰﾀ総数
Dim apstrTenpoTblData()			'店舗ﾃﾞｰﾀ配列
Dim apintKyakusoCnt				'客層ﾃﾞｰﾀ総数
Dim apstrKyakusoTblData()		'客層ﾃﾞｰﾀ配列
Dim apintBunsekiCnt				'顧客分析設定ﾃﾞｰﾀ総数
Dim apstrBunsekiTblData()		'顧客分析設定ﾃﾞｰﾀ配列
Dim apintKigyoCnt				'企業ﾃﾞｰﾀ総数
Dim apstrKigyoTblData()			'企業ﾃﾞｰﾀ配列
Dim apstrDateFrom
Dim apstrDateTo
Dim apstrMonth

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/06 Rev 7.12.6 新規作成 by 山村
'************************************************************************

	
	'ログイン情報から変数に格納
	aplngKigyoCd   = Session("wk_ComCD")
	apstrPrcID	   = Session("PROCID")
	apintComType   = Session("wk_ComType")
	apstrLogonID   = Session("LogonID")
	
	'システム日付取得
	apstrSysDate=cfSetDatetime

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if not(cfConnectDatabase) then 
		call csOutputLogTxt(err.number, "cfConnectDatabase(search.asp):" & err.Description ,"Error",apstrPrcID)
		exit sub
	end if
	
	if apstrPrcID="GIF292" or apstrPrcID="GIF291" then
	'FCｼﾞｰ、FCｻﾞｰ起動
		'企業ﾃﾞｰﾀ取得
		if not(afGetKigyo()) then exit sub
	end if
	
	if cint(apintComType)<>4 then
	'本部,SVRﾛｸﾞｲﾝ時
		'店舗ﾃﾞｰﾀ取得
		if not(afGetTenpo()) then exit sub
		
		'業態ﾃﾞｰﾀ取得
		if not(afGetMst("業態",apintGyotaiCnt,apstrGyotaiTblData,1)) then exit sub
			
		'地区ﾃﾞｰﾀ取得
		if not(afGetMst("地区",apintChikuCnt,apstrChikuTblData,2)) then exit sub
			
	end if
	
	'客層ﾃﾞｰﾀ取得
	if not(afGetKyakuso()) then exit sub

	'個別設定ﾃﾞｰﾀ取得
	if not(afGetKobetu()) then exit sub
	
	'日付データ取得
	if not(afGetGatudo()) then	exit sub
	'対象日付部HTML作成
	call asTaisyoKikanSet

	call asEditHTML
	
End Sub
%>

<%
function afGetMst(vTblNm,rCnt,rDataSet,vErrFlg)
'************************************************************************
'*  関数名　　: function afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態,地区データ取得
'*  引数　　　: vTblNm 業態 or 地区
'*  戻り値　　: rCnt 検索件数, rDataSet 検索結果
'*  備考　　　:
'*  更新履歴　: 2007/12/07 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql	'SQL文
Dim xIdx
Dim xResult
Dim xKomoku

	afGetMst=false
	
	xSql = " SELECT"
	xSql = xSql & " M_" & vTblNm & "." & vTblNm & "CD"
	xSql = xSql & ",M_" & vTblNm & "." & vTblNm & "名称"
	if apstrPrcID="GIF292" then
		xSql = xSql & ",CASE WHEN M_" & vTblNm & ".企業CD=" & Session("WK_ComCD") & " THEN 0 ELSE M_" & vTblNm & ".企業CD END"
	else
		xSql = xSql & ",M_" & vTblNm & ".企業CD"
	end if
	xSql = xSql & " FROM M_" & vTblNm 
	select case apstrPrcID
	case "GIF290"
	'本部
		xSql = xSql & " WHERE M_" & vTblNm & ".企業CD=" & aplngKigyoCd
	case "GIF291"
	'FCｼﾞｰ
		xSql = xSql & " INNER JOIN (SELECT M_店舗.企業CD,M_店舗." & vTblNm & "CD FROM M_店舗"
		xSql = xSql &	          " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aplngKigyoCd & ") TMP_店舗"
		xSql = xSql &    " ON M_" & vTblNm & ".企業CD=TMP_店舗.企業CD"
		xSql = xSql &   " AND M_" & vTblNm & "." & vTblNm & "CD=TMP_店舗." & vTblNm & "CD"
	case "GIF292"
	'FCｼﾞｰ
		xSql = xSql & " INNER JOIN (SELECT M_店舗.企業CD,M_店舗." & vTblNm & "CD FROM M_店舗"
		xSql = xSql &	          " WHERE M_店舗.FCｻﾞｰ企業CD=" & aplngKigyoCd & " OR 企業CD=" & aplngKigyoCd & ") TMP_店舗"
		xSql = xSql &    " ON M_" & vTblNm & ".企業CD=TMP_店舗.企業CD"
		xSql = xSql &   " AND M_" & vTblNm & "." & vTblNm & "CD=TMP_店舗." & vTblNm & "CD"
	case "GIF293" 
	'SVR
		xSql = xSql & " INNER JOIN ("
		xSql = xSql &               " SELECT M_店舗.企業CD,M_店舗." & vTblNm & "CD FROM M_店舗"
		xSql = xSql &									 " INNER JOIN M_SVR担当店舗"
		xSql = xSql &									    " ON M_店舗.企業CD=M_SVR担当店舗.企業CD"
		xSql = xSql &									   " AND M_店舗.店舗CD=M_SVR担当店舗.店舗CD"
		xSql = xSql &	            " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD=" & aplngKigyoCd
		xSql = xSql &	              " AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrLogonID & "') TMP_担当店舗"
		xSql = xSql &    " ON M_" & vTblNm & ".企業CD=TMP_担当店舗.企業CD"
		xSql = xSql &   " AND M_" & vTblNm & "." & vTblNm & "CD=TMP_担当店舗." & vTblNm & "CD"
	end select
	xSql = xSql & " GROUP BY M_" & vTblNm & "." & vTblNm & "CD,M_" & vTblNm & "." & vTblNm & "名称,M_" & vTblNm & ".企業CD"
	xSql = xSql & " ORDER BY 3,1"
	
	xResult = cfMkArraySearchData(xSql,rCnt,rDataSet,false)
	select case xResult
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetMst(search.asp)" & vTblNm & ":" & err.Description & "【SQL】" & xSql, "Error",apstrPrcID)
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(vErrFlg)
		exit function
	end select
	
	if apstrPrcID="GIF292" or apstrPrcID="GIF291" then
	'FCｼﾞｰ、FCｻﾞｰ起動
		if vTblNm="業態" then
			cgstrSecondValueNm	= "valGyotai"						'業態リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm = "txtGyotai"							'業態リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntGyotai"						'業態リスト業態カウント JAVA格納配列名
			call csMoveArray(apstrGyotaiTblData,cgintSecond)		'配列セット(業態)
			call csMakeSecondArray(xResult,apintKigyoCnt,0,2,0,1)	'Java配列セット
		else
			cgstrSecondValueNm	= "valChiku"						'地区リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm = "txtChiku"							'地区リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntChiku"						'地区リスト地区カウント JAVA格納配列名
			call csMoveArray(apstrChikuTblData,cgintSecond)			'配列セット(地区)
			call csMakeSecondArray(xResult,apintKigyoCnt,0,2,0,1)	'Java配列セット
		end if
	end if
		
	afGetMst=true

end function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/07 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql	'SQL文
Dim xResult

	afGetTenpo = false


	xSql = " SELECT"
	xSql = xSql & " M_店舗.店舗CD"
	xSql = xSql & ",M_店舗.店舗名称"
	if apstrPrcID="GIF292" then
		xSql = xSql & ",CASE WHEN M_店舗.企業CD=" & aplngKigyoCd & " THEN 0 ELSE M_店舗.企業CD END"
	else
		xSql = xSql & ",M_店舗.企業CD"
	end if
	xSql = xSql & " FROM M_店舗"
	select case apstrPrcID
	case "GIF290"
	'本部
		xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
	case "GIF291"
	'FCｼﾞｰ
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aplngKigyoCd
	case "GIF292"
	'FCｼﾞｰ
		xSql = xSql & " WHERE M_店舗.FCｻﾞｰ企業CD=" & aplngKigyoCd & " OR 企業CD=" & aplngKigyoCd
	case "GIF293" 
	'SVR
		xSql = xSql & " INNER JOIN M_SVR担当店舗"
		xSql = xSql &    " ON M_店舗.企業CD=M_SVR担当店舗.企業CD"
		xSql = xSql &   " AND M_店舗.店舗CD=M_SVR担当店舗.店舗CD"
		xSql = xSql &   " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD=" & aplngKigyoCd
		xSql = xSql &     " AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrLogonID & "'"
	end select
	xSql = xSql & " GROUP BY M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称"
	xSql = xSql & " ORDER BY 3,1"
	
	xResult = cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoTblData,false)
	select case xResult
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetMst(search.asp)" & vTblNm & ":" & err.Description & "【SQL】" & xSql, "Error",apstrPrcID)
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(4)
		exit function
	end select

	if apstrPrcID="GIF292" or apstrPrcID="GIF291" then
	'FCｼﾞｰ、FCｻﾞｰ起動
		cgstrSecondValueNm	= "valTenpo"						'店舗リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTenpo"							'店舗リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"						'店舗リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(apstrKigyoTblData,cgintFirst)			'配列セット(企業)
		call csMoveArray(apstrTenpoTblData,cgintSecond)			'配列セット(店舗)
		call csMakeSecondArray(xResult,apintKigyoCnt,0,2,0,1)	'Java配列セット
	end if
			
	afGetTenpo = true
	
End function
%>

<%
function afGetKyakuso()
'************************************************************************
'*  関数名　　: function afGetKyakuso() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の客層データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/07 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql	'SQL文
Dim xResult

	afGetKyakuso = false

	xSql = " SELECT"
	xSql = xSql & " M_客層.客層CD"
	xSql = xSql & ",M_客層.客層名称"
	if apstrPrcID="GIF292" then
		xSql = xSql & ",CASE WHEN M_客層.企業CD=" & Session("WK_ComCD") & " THEN 0 ELSE M_客層.企業CD END"
	else
		xSql = xSql & ",M_客層.企業CD"
	end if
	xSql = xSql & " FROM M_客層"
	select case apstrPrcID
	case "GIF290"
	'本部、店舗
		xSql = xSql & " WHERE M_客層.企業CD=" & aplngKigyoCd
	case "GIF291"
	'FCｼﾞｰ
		xSql = xSql & " WHERE M_客層.企業CD IN (SELECT 企業CD FROM M_店舗 WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aplngKigyoCd & ")"
	case "GIF292"
	'FCｼﾞｰ
		xSql = xSql & " WHERE M_客層.企業CD IN (SELECT 企業CD FROM M_店舗 WHERE M_店舗.FCｻﾞｰ企業CD=" & aplngKigyoCd & " OR 企業CD=" & aplngKigyoCd & ")"
	case "GIF293" 
	'SVR
		xSql = xSql & " WHERE M_客層.企業CD IN (SELECT 企業CD FROM M_SVR担当店舗"
		xSql = xSql &						  " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD=" & aplngKigyoCd
		xSql = xSql &					      " AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrLogonID & "')"
	end select
	xSql = xSql & " GROUP BY M_客層.企業CD,M_客層.客層CD,M_客層.客層名称"
	xSql = xSql & " ORDER BY M_客層.企業CD,M_客層.客層CD"
	
	xResult=cfMkArraySearchData(xSql,apintKyakusoCnt,apstrKyakusoTblData,false)	
	select case xResult
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKyakuso(search.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcID)
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
'		call asErrorHTML(3)
'		exit function
	end select
	
	if apstrPrcID="GIF292" or apstrPrcID="GIF291" then
	'FCｼﾞｰ、FCｻﾞｰ起動
		cgstrSecondValueNm	= "valKyakuso"						'客層リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtKyakuso"						'客層リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntKyakuso"						'客層リスト客層カウント JAVA格納配列名
		call csMoveArray(apstrKyakusoTblData,cgintSecond)		'配列セット(客層)
		call csMakeSecondArray(xResult,apintKigyoCnt,0,2,0,1)	'Java配列セット
	end if
			
	afGetKyakuso = true
	
End function
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/07 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql	'SQL文
Dim xResult

	afGetKigyo = false
	
	select case apstrPrcID
	case "GIF291"
		xSql = "SELECT"
	case "GIF292"
		xSql = "SELECT 0, '(自企業)'"
		xSql = xSql & " UNION SELECT"
	end select
	xSql = xSql & " M_企業.企業CD"
	xSql = xSql & ",M_企業.企業略称"
	xSql = xSql & " FROM M_企業" 
	select case apstrPrcID
	case "GIF291"
	'FCｼﾞｰ
		xSql = xSql & " WHERE M_企業.企業CD IN (SELECT 企業CD FROM M_店舗 WHERE M_店舗.FCｵｰﾅｰ企業CD=" & aplngKigyoCd & ")"
	case "GIF292"
	'FCｻﾞｰ
		xSql = xSql & " WHERE M_企業.企業CD IN (SELECT 企業CD FROM M_店舗 WHERE M_店舗.FCｻﾞｰ企業CD=" & aplngKigyoCd & ")"
	end select
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称 "
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	xResult = cfMkArraySearchData(xSql,apintKigyoCnt,apstrKigyoTblData,false)
	Select Case xResult
	case SQL_NG
		'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyo(search.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcID)
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(4)
		exit function
	end select
			
	afGetKigyo = true
	
End function
%>

<%
function afGetKobetu()
'************************************************************************
'*  関数名　　: function afGetKobetu() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の顧客分析個別設定データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/07 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql	'SQL文
Dim xResult

	afGetKobetu = false

	xResult=-1
	
	if Session("Wk_ComType")="4" then
		xSql = " SELECT"
		xSql = xSql & " VM_顧客分析個別設定.設定番号"
		xSql = xSql & ",VM_顧客分析個別設定.分析設定名称"
		xSql = xSql & ",VM_顧客分析個別設定.企業CD"
		xSql = xSql & " FROM VM_顧客分析個別設定"
		xSql = xSql & " WHERE VM_顧客分析個別設定.企業CD=" & aplngKigyoCd
		xSql = xSql & " AND VM_顧客分析個別設定.店舗CD=" & Session("wk_BrcCD")
		xSql = xSql & " ORDER BY VM_顧客分析個別設定.設定番号"
		
		xResult = cfMkArraySearchData(xSql,apintBunsekiCnt,apstrBunsekiTblData,false)
		select case xResult
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afGetKobetu(search.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcID)
			call asErrorHTML(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
		end select
	else
		xSql = " SELECT"
		xSql = xSql & " M_顧客分析個別設定.設定番号"
	'	xSql = xSql & ",M_顧客分析個別設定.分析設定名称"
		xSql = xSql & ",CASE WHEN M_店舗.店舗区分=1 THEN M_顧客分析個別設定.分析設定名称 ELSE M_顧客分析個別設定.分析設定名称 + '(' + M_店舗.店舗名称 + ')' END"
		if apstrPrcID="GIF292" then
			xSql = xSql & ",CASE WHEN M_顧客分析個別設定.企業CD=" & aplngKigyoCd & " THEN 0 ELSE M_顧客分析個別設定.企業CD END"
		else
			xSql = xSql & ",M_顧客分析個別設定.企業CD"
		end if
		xSql = xSql & ",M_顧客分析個別設定.店舗CD"
		xSql = xSql & " FROM M_顧客分析個別設定"
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & "  ON M_顧客分析個別設定.企業CD=M_店舗.企業CD"
		xSql = xSql & " AND M_顧客分析個別設定.店舗CD=M_店舗.店舗CD"
		select case apstrPrcID
		case "GIF293"
		'SVR
			xSql = xSql & " WHERE RIGHT('0000000'+CONVERT(VARCHAR,M_顧客分析個別設定.企業CD),8)+RIGHT('000'+CONVERT(VARCHAR,M_顧客分析個別設定.店舗CD),4)"
			xSql = xSql & " IN (SELECT RIGHT('0000000'+CONVERT(VARCHAR,企業CD),8)+RIGHT('000'+CONVERT(VARCHAR,店舗CD),4)"
			xSql = xSql &     " FROM M_SVR担当店舗 WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD=" & aplngKigyoCd & " AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrLogonID & "')"
		case "GIF291"
		'FCジー
			xSql = xSql & " WHERE RIGHT('0000000'+CONVERT(VARCHAR,M_顧客分析個別設定.企業CD),8)+RIGHT('000'+CONVERT(VARCHAR,M_顧客分析個別設定.店舗CD),4)"
			xSql = xSql & " IN (SELECT RIGHT('0000000'+CONVERT(VARCHAR,企業CD),8)+RIGHT('000'+CONVERT(VARCHAR,店舗CD),4)"
			xSql = xSql &     " FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd & ")"
		case "GIF292"
		'FCｻﾞｰ
			xSql = xSql & " WHERE RIGHT('0000000'+CONVERT(VARCHAR,M_顧客分析個別設定.企業CD),8)+RIGHT('000'+CONVERT(VARCHAR,M_顧客分析個別設定.店舗CD),4)"
			xSql = xSql & " IN (SELECT RIGHT('0000000'+CONVERT(VARCHAR,企業CD),8)+RIGHT('000'+CONVERT(VARCHAR,店舗CD),4)"
			xSql = xSql &     " FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd & " OR 企業CD=" & aplngKigyoCd & ")"
		case else
		'本部
			xSql = xSql & " WHERE M_顧客分析個別設定.企業CD=" & aplngKigyoCd
		end select
		if apstrPrcID<>"GIF290" then
			xSql = xSql & " UNION SELECT"
			xSql = xSql & " M_顧客分析個別設定.設定番号"
			xSql = xSql & ",M_顧客分析個別設定.分析設定名称"
			if apstrPrcID="GIF292" then
				xSql = xSql & ",CASE WHEN M_顧客分析個別設定.企業CD=" & aplngKigyoCd & " THEN 0 ELSE M_顧客分析個別設定.企業CD END"
			else
				xSql = xSql & ",M_顧客分析個別設定.企業CD"
			end if
			xSql = xSql & ",M_顧客分析個別設定.店舗CD"
			xSql = xSql & " FROM M_顧客分析個別設定"
			select case apstrPrcID
			case "GIF293"
			'SVR
				xSql = xSql & " WHERE RIGHT('0000000'+CONVERT(VARCHAR,M_顧客分析個別設定.企業CD),8)+RIGHT('000'+CONVERT(VARCHAR,M_顧客分析個別設定.店舗CD),4)"
				xSql = xSql & " IN (SELECT RIGHT('0000000'+CONVERT(VARCHAR,企業CD),8)+RIGHT('000'+CONVERT(VARCHAR,店舗CD),4)"
				xSql = xSql &     " FROM M_店舗 WHERE 企業CD IN (SELECT 企業CD FROM M_SVR担当店舗 WHERE ﾛｸﾞｲﾝ企業CD=" & aplngKigyoCd & " AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrLogonID & "') AND 店舗区分=1)"
				xSql = xSql & " AND 企業CD IN (SELECT M_店舗.企業CD FROM M_店舗 LEFT JOIN M_顧客分析個別設定"
				xSql = xSql &                                           "  ON M_店舗.企業CD=M_顧客分析個別設定.企業CD AND M_店舗.店舗CD=M_顧客分析個別設定.店舗CD"
				xSql = xSql &                " WHERE M_店舗.企業CD IN (SELECT 企業CD FROM M_SVR担当店舗 WHERE ﾛｸﾞｲﾝ企業CD=" & aplngKigyoCd & " AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrLogonID & "') AND M_顧客分析個別設定.企業CD IS NULL)"
			case "GIF291"
			'FCジー
				xSql = xSql & " WHERE RIGHT('0000000'+CONVERT(VARCHAR,M_顧客分析個別設定.企業CD),8)+RIGHT('000'+CONVERT(VARCHAR,M_顧客分析個別設定.店舗CD),4)"
				xSql = xSql & " IN (SELECT RIGHT('0000000'+CONVERT(VARCHAR,企業CD),8)+RIGHT('000'+CONVERT(VARCHAR,店舗CD),4)"
				xSql = xSql &     " FROM M_店舗 WHERE 企業CD IN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd & ") AND 店舗区分=1)"
				xSql = xSql & " AND 企業CD IN (SELECT M_店舗.企業CD FROM M_店舗 LEFT JOIN M_顧客分析個別設定"
				xSql = xSql &                                           "  ON M_店舗.企業CD=M_顧客分析個別設定.企業CD AND M_店舗.店舗CD=M_顧客分析個別設定.店舗CD"
				xSql = xSql &                " WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd & " AND M_顧客分析個別設定.企業CD IS NULL)"
			case "GIF292"
			'FCｻﾞｰ
				xSql = xSql & " WHERE RIGHT('0000000'+CONVERT(VARCHAR,M_顧客分析個別設定.企業CD),8)+RIGHT('000'+CONVERT(VARCHAR,M_顧客分析個別設定.店舗CD),4)"
				xSql = xSql & " IN (SELECT RIGHT('0000000'+CONVERT(VARCHAR,企業CD),8)+RIGHT('000'+CONVERT(VARCHAR,店舗CD),4)"
				xSql = xSql &     " FROM M_店舗 WHERE 企業CD IN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd & ") AND 店舗区分=1)"
				xSql = xSql & " AND 企業CD IN (SELECT M_店舗.企業CD FROM M_店舗 LEFT JOIN M_顧客分析個別設定"
				xSql = xSql &                                           "  ON M_店舗.企業CD=M_顧客分析個別設定.企業CD AND M_店舗.店舗CD=M_顧客分析個別設定.店舗CD"
				xSql = xSql &                " WHERE (FCｻﾞｰ企業CD=" & aplngKigyoCd & " OR M_店舗.企業CD=" & aplngKigyoCd & ") AND M_顧客分析個別設定.企業CD IS NULL)"
			end select
		else
			xSql = xSql & " GROUP BY M_顧客分析個別設定.企業CD,M_顧客分析個別設定.店舗CD,M_顧客分析個別設定.設定番号,M_顧客分析個別設定.分析設定名称,M_店舗.店舗名称,M_店舗.店舗区分"
		end if
		xSql = xSql & " ORDER BY 3,4,1,2"
		
'		Response.Write xSql
'	Response.End
		xResult = cfMkArraySearchData(xSql,apintBunsekiCnt,apstrBunsekiTblData,false)
		select case xResult
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afGetKobetu(search.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcID)
			call asErrorHTML(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
		end select
	end if
	
	if apstrPrcID="GIF292" or apstrPrcID="GIF291" then
	'FCｼﾞｰ、FCｻﾞｰ起動
		cgstrSecondValueNm	= "valKobetsu"						'個別分析リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtKobetsu"						'個別分析リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntKobetsu"						'個別分析リスト客層カウント JAVA格納配列名
		call csMoveArray(apstrBunsekiTblData,cgintSecond)		'配列セット(個別分析)
		call csMakeSecondArray(xResult,apintKigyoCnt,0,2,0,1)	'Java配列セット
	end if
			
	afGetKobetu = true
	
End function
%>

<%
function afGetGatudo()
'************************************************************************
'*  関数名　　: function afGetGatudo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の月度取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/07 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql 
Dim xstrTemp()
Dim xintTemp
Dim xstrTempDay
	
	afGetGatudo = false
	
	'決算日・月度ﾌﾗｸﾞ取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aplngKigyoCd
	select case cfMkArraySearchData(xSql,xintTemp,xstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetGatudo(search.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcID)
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(5)
		exit function
	end select
	
	call csGetGetudo(apstrSysDate,xstrTemp(0,0),xstrTemp(1,0),apstrMonth)					'対象月度取得
	call csGetGetudoDate(apstrMonth,xstrTemp(0,0),xstrTemp(1,0),apstrDateFrom,apstrDateTo)	'対象日取得

	if apstrDateTo>apstrSysDate then
		apstrDateTo = apstrSysDate
	end if

	afGetGatudo = true

end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/07 Rev 7.12.10 新規作成 by 山村
'************************************************************************	
Dim xIdx
Dim xJavascript
	
	call csChgSecondListValue
	
	if apstrPrcID="GIF292" or apstrPrcID="GIF291" then
		xJavascript="csChgSecondListValue(frmSearch.selGyotai,frmSearch.selKigyo.selectedIndex,'NOSELECT',true,true,valGyotai,txtGyotai,cntGyotai);"
		xJavascript=xJavascript & "csChgSecondListValue(frmSearch.selTiku,frmSearch.selKigyo.selectedIndex,'NOSELECT',true,true,valChiku,txtChiku,cntChiku);"
		xJavascript=xJavascript & "csChgSecondListValue(frmSearch.selTenpo,frmSearch.selKigyo.selectedIndex,'NOSELECT',true,true,valTenpo,txtTenpo,cntTenpo);"
		xJavascript=xJavascript & "csChgSecondListValue(frmSearch.selKyakuso,frmSearch.selKigyo.selectedIndex,'NOSELECT',true,true,valKyakuso,txtKyakuso,cntKyakuso);"
		xJavascript=xJavascript & "csChgSecondListValue(frmSearch.selKobetsu,frmSearch.selKigyo.selectedIndex,'NOSELECT',true,true,valKobetsu,txtKobetsu,cntKobetsu);"
	end if
%>

<!--HTML本文開始-->
<body onload="ajSetHTML(0);<%=xJavascript%>">
	<form action="download.asp" method="POST" name="frmSearch" onsubmit="return false" target="StatusWin">
	<table ALIGN="center" WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = GI_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = GI_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = GI_TABLE_BORDERCOLORLIGHT %>">
	<colgroup width="70px"></colgroup>
	<colgroup width="200px"></colgroup>
	<colgroup width="70px"></colgroup>
	<colgroup width="40%"></colgroup>
	<tr height="25px">
		<td NOWRAP width="100%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" colspan="4">
		<table width="100%" CELLSPACING="0" CELLPADDING="0"><tr>
			<td width="*" align="center">
				<font color="white">検索条件</font></td>
			<td width="100px" align="center">
			<input type="button" align="center" value="入力リセット" style="HEIGHT: 23px; WIDTH: 80px" name="reset1" onclick="ajReset();<%=xJavascript%>"></td></tr></table>
		</td></tr>
<%
	if apstrPrcID="GIF292" or apstrPrcID="GIF291" then
%>
	<tr height="23px">
		<td width="10%" align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<font color="white">企業名</font></td>
		<td width="40%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" colspan="3">
			<select name="selKigyo" size="1" style="width:70%;height:100%;" onchange="<%=xJavascript%>">
<%				call csMakeList(apstrKigyoTblData,0,1,"NOSELECT",true,apintKigyoCnt) %>
			</select></td>
<%
	end if
	if cint(apintComType)<>4 then
%>
	<tr height="68px">
		<td width="10%" align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<font color="white">業態名</font></td>
		<td width="40%" align="center" bgcolor="<% = GI_TABLE_FIELD %>">
			<select name="selGyotai" size="3" multiple style="width:100%;height:100%;">
<%				call csMakeList(apstrGyotaiTblData,0,1,"NOSELECT",true,apintGyotaiCnt) %>
			</select></td>
		<td width="10%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" rowspan="2">
			<font color="white">店舗名</font></td>
		<td align="center" bgcolor="<% = GI_TABLE_FIELD %>" rowspan="2" >
			<select name="selTenpo" size="7" multiple style="width:100%;height:100%;">
<%				call csMakeList(apstrTenpoTblData,0,1,"NOSELECT",true,apintTenpoCnt) %>
			</select></td></tr>
	<tr height="68px">
		<td align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<font color="white">地区名</font></td>
		<td align="center" bgcolor="<% = GI_TABLE_FIELD %>">
			<select name="selTiku" size="3" multiple style="width:100%;height:100%;">
<%				call csMakeList(apstrChikuTblData,0,1,"NOSELECT",true,apintChikuCnt) %>
			</select></td></tr>
<%
	end if
%>
	<tr height="66px">
		<td align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<font color="white">個別設定</font></td>
		<td align="center" bgcolor="<% = GI_TABLE_FIELD %>">
			<select name="selKobetsu" size="3" multiple style="width:100%;height:100%;">
<%				call csMakeList(apstrBunsekiTblData,0,1,"NOSELECT",true,apintBunsekiCnt) %>
			</select></td>
		<td align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<font color="white">客層</font></td>
		<td align="center" bgcolor="<% = GI_TABLE_FIELD %>" >
			<select name="selKyakuso" size="3" multiple style="width:100%;height:100%;">
<%				call csMakeList(apstrKyakusoTblData,0,1,"NOSELECT",true,apintKyakusoCnt) %>
			</select></td></tr>
	<tr height="25px">
		<td align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<font color="white">Rﾗﾝｸ</font></td>
		<td align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap>
			<select name="selRrankF" style="width:50px">
				<option value="" selected></option>
<%	for xIdx=1 to 5	%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
<%  next	%>
			</select>～
			<select name="selRrankT" style="width:50px">
				<option value="" selected></option>
<%	for xIdx=1 to 5	%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
<%  next	%>
			</select></td>
		<td align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<font color="white">Fﾗﾝｸ</font></td>
		<td align="left" bgcolor="<% = GI_TABLE_FIELD %>">
			<select name="selFrankF" style="width:50px">
				<option value="" selected></option>
<%	for xIdx=1 to 5	%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
<%  next	%>
			</select>～
			<select name="selFrankT" style="width:50px">
				<option value="" selected></option>
<%	for xIdx=1 to 5	%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
<%  next	%>
			</select></td></tr>
	<tr height="25px">
		<td align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<font color="white">Mﾗﾝｸ</font></td>
		<td align="left" bgcolor="<% = GI_TABLE_FIELD %>">
			<select name="selMrankF" style="width:50px">
				<option value="" selected></option>
<%	for xIdx=1 to 5	%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
<%  next	%>
			</select>～
			<select name="selMrankT" style="width:50px">
				<option value="" selected></option>
<%	for xIdx=1 to 5	%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
<%  next	%>
			</select></td>
		<td align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<font color="white">総合ﾗﾝｸ</font></td>
		<td align="left" bgcolor="<% = GI_TABLE_FIELD %>">
			<select name="selTotalrankF" style="width:50px">
				<option value="" selected></option>
<%	for xIdx=1 to 5	%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
<%  next	%>
			</select>～
			<select name="selTotalrankT" style="width:50px">
				<option value="" selected></option>
<%	for xIdx=1 to 5	%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
<%  next	%>
			</select></td></tr>
	<tr height="25px">
		<td align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<font color="white">対象期間</font></td>
		<td colspan="3" bgcolor="<% = GI_TABLE_FIELD %>">
			<span id="idTaisyoKikan" ></span></td>
		<input type="hidden" name="hidKikanFlg" value="2">
		<input type="hidden" name="txtDLFileNm">
		<input type="hidden" name="hidSysDateTime">
		<input type="hidden" name="txtPatternNm">
		<input type="hidden" name="hidPatternID">
		<input type="hidden" name="hidDLTblID">
		<input type="hidden" name="hidRiyoKbn">
		<input type="hidden" name="hidDLKigyoCd">
		<input type="hidden" name="chkInsert">
		<input type="hidden" name="hidSearchKey">
		<input type="hidden" name="rdoFormat"></tr>
	</table>
	</form>
</body>
</html>
<%	
End Sub
%>



<%
Sub asTaisyoKikanSet()
'************************************************************************
'*  関数名    : Sub asTaisyoKikanSet() 
'*  版数      : 001
'*  機能概要  : 日付HTML作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴　: 2007/12/07 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xIdx
%>
<script Language="JavaScript">
<!--
function ajSetHTML(jvFlg){
    var jHTML;
    var xYearS, xMonthS, xDayS;
    var xYearE, xMonthE, xDayE;

    if (frmSearch.hidKikanFlg.value==jvFlg){return}

    if (jvFlg==1){
        xYearS = <%= Datepart("yyyy",apstrMonth) %>;
        xMonthS = <%= Datepart("m",apstrMonth) %>;
        xYearE = <%= Datepart("yyyy",apstrMonth) %>;
        xMonthE = <%= Datepart("m",apstrMonth) %>;
    } else {
        xYearS = <%= Datepart("yyyy",apstrDateFrom) %>;
        xMonthS = <%= Datepart("m",apstrDateFrom) %>;
        xDayS = <%= Datepart("d",apstrDateFrom) %>;
        xYearE = <%= Datepart("yyyy",apstrSysDate) %>;
        xMonthE = <%= Datepart("m",apstrSysDate) %>;
        xDayE = <%= Datepart("d",apstrSysDate) %>;
    }
//対象期間開始日付  
    //月度
    jHTML = "<select name=selYear_S size=1>";
<%	
	for xIdx = cint(Datepart("yyyy",apstrDateFrom)) - 2 to cint(Datepart("yyyy",apstrDateFrom))
%>
        jHTML = jHTML + "<option value=<% = xIdx %>" + (xYearS == <% = xIdx %> ? " selected" : "") + "><%=xIdx%></option>";
<%		
	next
%>
	jHTML = jHTML + "</select> 年 ";
    jHTML = jHTML + "<select name=selMonth_S size=1>";
<%
	for xIdx = 1 to 12
%>
		jHTML = jHTML + "<option value=<% = cfZeroFmt(xIdx,2) %>" + (xMonthS == <% = xIdx %> ? " selected" : "") + "><%=xIdx%></option>";
<%
	next
%>
	if (jvFlg==1){
		jHTML = jHTML + "</select> 月度 ～&nbsp;";
	}else{
		jHTML = jHTML + "</select> 月 ";
		jHTML = jHTML + "<select name=selDay_S size=1>";
<%
	for xIdx = 1 to 31
%>
		jHTML = jHTML + "<option value=<% = cfZeroFmt(xIdx,2) %>" + (xDayS == <% = xIdx %> ? " selected" : "") + "><%=xIdx%></option>";
<%
	next
%>
		jHTML = jHTML + "</select> 日 ～&nbsp;";
	}
		jHTML = jHTML + "<select name=selYear_E size=1>";
<%	'To月度
    for xIdx = cint(Datepart("yyyy",apstrDateFrom)) - 2 to cint(Datepart("yyyy",apstrDateFrom))  
%>
		jHTML = jHTML + "<option value=<% = xIdx %>" + (xYearE == <% = xIdx %> ? " selected" : "") + "><%=xIdx%></option>";
<%		
	next
%>
		jHTML = jHTML + "</select> 年 ";
		jHTML = jHTML + "<select name=selMonth_E size=1>";
<%
	for xIdx = 1 to 12  
%>
		jHTML = jHTML + "<option value=<% = cfZeroFmt(xIdx,2) %>" + (xMonthE == <% = xIdx %> ? " selected" : "") + "><%=xIdx%></option>";
<%
	next
%>
	if (jvFlg==1){
		jHTML = jHTML + "</select> 月度 ";
	}else{
		jHTML = jHTML + "</select> 月 ";
		jHTML = jHTML + "<select name=selDay_E size=1>";
<%
	for xIdx = 1 to 31
%>
		jHTML = jHTML + "<option value=<% = cfZeroFmt(xIdx,2) %>" + (xDayE == <% = xIdx %> ? " selected" : "") + "><%=xIdx%></option>";
<%
	next
%>
		jHTML = jHTML + "</select> 日 &nbsp;";
	}
		
	idTaisyoKikan.innerHTML=jHTML;
	frmSearch.hidKikanFlg.value=jvFlg;
//デフォルト値セット
	//対象期間開始日付
	if (jvFlg==1){
		frmSearch.selYear_S.value=<% = Datepart("yyyy",apstrMonth)%>;
		frmSearch.selMonth_S.selectedIndex=<% = Datepart("m",apstrMonth)%>-1;
		frmSearch.selYear_E.value=<% = Datepart("yyyy",apstrMonth)%>;
		frmSearch.selMonth_E.selectedIndex=<% = Datepart("m",apstrMonth)%>-1;
	}else{
		frmSearch.selYear_S.value=<% = Datepart("yyyy",apstrDateFrom)%>;
		frmSearch.selMonth_S.selectedIndex=<% = Datepart("m",apstrDateFrom)%>-1;
		frmSearch.selDay_S.selectedIndex=<% = Datepart("d",apstrDateFrom)%>-1;
		frmSearch.selYear_E.value=<% = Datepart("yyyy",apstrSysDate)%>;
		frmSearch.selMonth_E.selectedIndex=<% = Datepart("m",apstrSysDate)%>-1;
		frmSearch.selDay_E.selectedIndex=<% = Datepart("d",apstrSysDate)%>-1;
	}
}


//検索
function afNengapiChk(){
var xDate_S
var xDate_E
	
	switch (Number(frmSearch.hidKikanFlg.value)){
		case 1:
			xDate_E = frmSearch.selYear_E.value + '/' + frmSearch.selMonth_E.value;
			if (frmSearch.hidSysDateTime.value<xDate_E){
				alert("未来データの入力できません");
				return;
			}
			xDate_S = frmSearch.selYear_S.value + '/' + frmSearch.selMonth_S.value;
			if(xDate_S>xDate_E){
				alert("日付の範囲指定が誤っています");
				return false;
			}
			break;
		case 0:
			//日付妥当性ﾁｪｯｸ
			<% csChkDate "frmSearch.selYear_S","frmSearch.selMonth_S","frmSearch.selDay_S" %>
			<% csChkDate "frmSearch.selYear_E","frmSearch.selMonth_E","frmSearch.selDay_E" %>
			//未来日付ﾁｪｯｸ		
			xDate_E = frmSearch.selYear_E.value + '/' + frmSearch.selMonth_E.value + '/' + frmSearch.selDay_E.value;
			if (frmSearch.hidSysDateTime.value<xDate_E){
				alert("未来データの入力できません");
				return;
			}
			//開始日<=終了日ﾁｪｯｸ
			<% csDatecompare "frmSearch.selYear_S","frmSearch.selMonth_S","frmSearch.selDay_S","frmSearch.selYear_E","frmSearch.selMonth_E","frmSearch.selDay_E" %>
			break;
		default:
	}
	return true;
}

//-->
</script>
<%
end sub
%>


<%
Sub asErrorHTML(vErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: vErr ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/06 Rev 7.12.6 新規作成 by やまむら
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError(){
	top.location.href = "error.asp?errorCd=<% = vErr %>";
}
//-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>
