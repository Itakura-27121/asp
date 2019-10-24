<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../portal/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../food/common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 会員情報検索結果画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/08/31 Rev 9.8.27 新規作成  by M.Iiduka
'*  更新履歴      : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'************************************************************************
Dim agStrSessionId         'SessionId
Dim agStrCreateDate        '作成日時
Dim agStrTourokutaishou    '投稿対象(2:利用者選択、3:企業選択、4:ﾒﾆｭｰ選択、5:ﾕｰｻﾞ選択)
Dim agstrPhase             'フェーズ(1:登録)
Dim agstrWkDataLeftResult  'WKデータ検索結果
Dim agstrWkDataLeft()	   'WKデータ
Dim agintWkDataLeftCnt	   'WKデータ総数
Dim agstrWkDataRightResult 'WKデータ検索結果
Dim agstrWkDataRight()	   'WKデータ
Dim agintWkDataRightCnt	   'WKデータ総数
Dim agstrSql               '保持ＳＱＬ
Dim agstrShokiFlg          '初期ﾌﾗｸﾞ
Dim agintKensu             '投稿先データ件数
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../<% = PORTAL_STYLESHEET %>">
</head>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%
	'メイン処理
	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfPortalSessionChk then exit sub

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(pop/meisai.asp):データベース接続エラー " &  err.Description, "Error",Request("hidProc"))
		asErrorHTML(999)
		exit sub
	end if
	
	'Request変数セット
	agStrSessionId = Request("hidSessionId")
	agStrCreateDate = Request("hidCreateDate")
	agStrTourokutaishou = Request("hidToukoutaishou")
	agstrPhase = Request("hidPhase")
	agstrShokiFlg = Request("hidShokiFlg")
	
	select case CStr(agstrPhase)
	case "0" '初期表示時
		agstrShokiFlg = 1
	
		'仮設定用ワークの作成
		if not afInsertWkKari() then exit sub
	
		'ワーク情報取得
		select case CStr(agStrTourokutaishou)
		case "2" '利用者選択
			if not afGetWKDataRiyousha() then exit sub
		case "3" '企業選択
			if not afGetWKDataKigyo() then exit sub
		case "4" 'ﾒﾆｭｰ選択
			if not afGetWKDataMenu() then exit sub
		case "5" 'ﾕｰｻﾞ選択
			if not afGetWKDataUser() then exit sub
		end select
	case "1"
		'登録処理
		select case CStr(agStrTourokutaishou)
		case "2" '利用者選択
			if not afInsertWkRiyousha() then exit sub
			call asErrorHTML(1)
			exit sub
		case "3","4","5" '企業選択/ﾒﾆｭｰ選択/ﾕｰｻﾞ選択
			if not afInsertWk() then exit sub
			call asErrorHTML(1)
			exit sub
		end select
	case "2" '検索時
		'ワーク情報取得
		select case CStr(agStrTourokutaishou)
		case "2" '利用者選択
			if not afGetWKDataRiyousha() then exit sub
		case "3" '企業選択
			if not afGetWKDataKigyoSQL() then exit sub '検索データ取得ＳＱＬ作成
			if not afGetWKDataKigyo() then exit sub    'ワーク情報取得・右
			if not afGetWKDataKigyo2() then exit sub   'ワーク情報取得・左
		case "4" 'ﾒﾆｭｰ選択
			if not afGetWKDataMenuSQL() then exit sub  '検索データ取得ＳＱＬ作成
			if not afGetWKDataMenu() then exit sub     'ワーク情報取得・右
			if not afGetWKDataMenu2() then exit sub    'ワーク情報取得・左
		case "5" 'ﾕｰｻﾞ選択
			if not afGetWKDataUserSQL() then exit sub  '検索データ取得ＳＱＬ作成
			if not afGetWKDataUser() then exit sub     'ワーク情報取得・右
			if not afGetWKDataUser2() then exit sub    'ワーク情報取得・左
		end select
	case "10","20","11","21" '全削除/全選択/削除/選択
		'ワーク情報取得
		select case CStr(agStrTourokutaishou)
		case "3" '企業選択
			if not afGetWKDataKigyoSQL() then exit sub '検索データ取得ＳＱＬ作成
			if not afInsDelWkKigyo() then exit sub     '設定データ登録/削除
			if not afGetWKDataKigyo() then exit sub    'ワーク情報取得・右
			if not afGetWKDataKigyo2() then exit sub   'ワーク情報取得・左
		case "4" 'ﾒﾆｭｰ選択
			if not afGetWKDataMenuSQL() then exit sub  '検索データ取得ＳＱＬ作成
			if not afInsDelWkMenu() then exit sub      '設定データ登録/削除
			if not afGetWKDataMenu() then exit sub     'ワーク情報取得・右
			if not afGetWKDataMenu2() then exit sub    'ワーク情報取得・左
		case "5" 'ﾕｰｻﾞ選択
			if not afGetWKDataUserSQL() then exit sub  '検索データ取得ＳＱＬ作成
			if not afInsDelWkUser() then exit sub      '設定データ登録/削除
			if not afGetWKDataUser() then exit sub     'ワーク情報取得・右
			if not afGetWKDataUser2() then exit sub    'ワーク情報取得・左
		end select
	end select
	
	'検索画面表示
	call asHTML()

End Sub
%>
<%
Function afInsertWkKari()
'************************************************************************
'*  関数名　　: Function afInsertWkKari() 
'*  版数　　　: 001
'*  機能概要　: WKポータル投稿先の登録（仮設定用）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/29 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx

on error resume next

	afInsertWkKari = false
	
	objConn.BeginTrans	'トランザクション開始
	
	'ワーク削除
	xSql = "DELETE FROM WM_ポータル投稿先 "
	xSql = xSql & " WHERE SESSIONID = '" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"
	xSql = xSql & " AND 確定ﾌﾗｸﾞ = 0 AND 投稿対象区分 = " & agStrTourokutaishou
	
	objConn.execute xSql
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsertWkKari(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	end if
	
	'ワーク登録
	xSql = "INSERT INTO WM_ポータル投稿先 ("
	xSql = xSql & "SESSIONID,作成日時,確定ﾌﾗｸﾞ,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID) "
	xSql = xSql & "SELECT SESSIONID,作成日時,0,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID "
	xSql = xSql & "FROM WM_ポータル投稿先 "
	xSql = xSql & "WHERE SESSIONID = '" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
	xSql = xSql & "AND 確定ﾌﾗｸﾞ = 1 AND 投稿対象区分 = " & agStrTourokutaishou
	
	objConn.EXECUTE xSql,agintKensu

	'HTML作成
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsertWkKari(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	end if
	
	objConn.CommitTrans 'コミット
	
	afInsertWkKari = true

End Function
%>
<%
Function afGetWKDataKigyo()
'************************************************************************
'*  関数名　　: Function afGetWKDataKigyo() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得（企業選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetWKDataKigyo = false
	
	'【SQL】HTML右部分◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	xSql = "SELECT 企業区分,CD,名称,FLG FROM ("
		
	'企業データ
	xSql = xSql & "SELECT 3 企業区分,M_企業.企業CD CD,M_企業.企業名称 名称,1 FLG "
	xSql = xSql & "FROM (SELECT * FROM WM_ポータル投稿先 "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' AND 投稿対象区分=3 AND 企業区分=3 AND 確定ﾌﾗｸﾞ=0) WM_ポータル投稿先 "
	xSql = xSql & "LEFT JOIN M_企業 ON WM_ポータル投稿先.企業CD = M_企業.企業CD "
	'仕入先データ
	xSql = xSql & "UNION "
	xSql = xSql & "SELECT 2 企業区分,M_仕入先.仕入先CD CD,M_仕入先.仕入先名称 名称,2 FLG "
	xSql = xSql & "FROM (SELECT * FROM WM_ポータル投稿先 "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' AND 投稿対象区分=3 AND 企業区分=2 AND 確定ﾌﾗｸﾞ=0) WM_ポータル投稿先 "
	xSql = xSql & "LEFT JOIN M_仕入先 ON WM_ポータル投稿先.企業CD = M_仕入先.仕入先CD "
	'メーカーデータ
	xSql = xSql & "UNION "
	xSql = xSql & "SELECT 6 企業区分,M_メーカー.ASPITメーカーCD CD,M_メーカー.メーカー名称 名称,3 FLG "
	xSql = xSql & "FROM (SELECT * FROM WM_ポータル投稿先 "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' AND 投稿対象区分=3 AND 企業区分=6 AND 確定ﾌﾗｸﾞ=0) WM_ポータル投稿先 "
	xSql = xSql & "LEFT JOIN M_メーカー ON WM_ポータル投稿先.企業CD = M_メーカー.ASPITメーカーCD "

	xSql = xSql & ") WK "
	xSql = xSql & "ORDER BY WK.FLG,WK.CD"

	agstrWkDataLeftResult = cfMkArraySearchData(xSql,agintWkDataRightCnt,agstrWkDataRight,false)
	select case agstrWkDataRightResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetWKDataKigyo(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
		exit function
	end select

	afGetWKDataKigyo = true

End Function
%>
<%
Function afGetWKDataKigyo2()
'************************************************************************
'*  関数名　　: Function afGetWKDataKigyo2() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得（企業選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

	afGetWKDataKigyo2 = false
	
	'HTML左部分データ取得◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	xSql = agstrSql & "ORDER BY WK.FLG,WK.企業CD "
	agstrWkDataLeftResult = cfMkArraySearchData(xSql,agintWkDataLeftCnt,agstrWkDataLeft,false)
	select case agstrWkDataLeftResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetWKDataKigyo2(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
		exit function
	end select
	
	afGetWKDataKigyo2 = true

End Function
%>
<%
Function afGetWKDataKigyoSQL()
'************************************************************************
'*  関数名　　: Function afGetWKDataKigyoSQL() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得用ＳＱＬ作成（企業選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/30 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xIdx
Dim apstrKeyword
Dim xShokiFlg
	
	afGetWKDataKigyoSQL = false
	
	apstrKeyword = replace(Request("txtKeyword"),"　"," ")
	apstrKeyword = Trim(apstrKeyword)
	apstrKeyword = Split(apstrKeyword," ")
	
	'【SQL】HTML左部分◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	agstrSql = "SELECT 企業CD,名称,企業区分,FLG,0 利用区分,0 店舗CD,0 ﾒﾆｭｰ番号,'' ﾕｰｻﾞID FROM ("

	if CStr(Request("chkGaishoku"))="1" then
		'企業データ
		agstrSql = agstrSql & "SELECT 企業CD 企業CD,企業名称 名称,3 企業区分,1 FLG FROM M_企業 "
		agstrSql = agstrSql & "WHERE M_企業.企業CD NOT IN "
		agstrSql = agstrSql & "(SELECT 企業CD FROM WM_ポータル投稿先 WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
		agstrSql = agstrSql & " AND 投稿対象区分=3 AND 企業区分=3 AND 確定ﾌﾗｸﾞ=0) "
		xShokiFlg = 0
		for xIdx=0 to Ubound(apstrKeyword)
			if CStr(apstrKeyword(xIdx)) <> "" then
				if xShokiFlg = 0 then
					agstrSql = agstrSql & "AND ((M_企業.企業名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					xShokiFlg = 1
				else
					if CStr(Request("rdoAndOr")) = "1" then
						agstrSql = agstrSql & "OR (M_企業.企業名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					else
						agstrSql = agstrSql & "AND (M_企業.企業名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					end if
				end if
			end if
		next
		if CInt(Ubound(apstrKeyword)) >= 0 then
			agstrSql = agstrSql & ") "
		end if
	end if

	if CStr(Request("chkTorihikisaki"))="1" then
		'仕入先データ
		if CStr(Request("chkGaishoku"))="1" then agstrSql = agstrSql & "UNION "
		agstrSql = agstrSql & "SELECT M_仕入先.仕入先CD 企業CD,M_仕入先.仕入先名称 名称,2 企業区分,2 FLG FROM M_仕入先 "
		agstrSql = agstrSql & "WHERE M_仕入先.仕入先CD NOT IN "
		agstrSql = agstrSql & "(SELECT 企業CD FROM WM_ポータル投稿先 WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
		agstrSql = agstrSql & " AND 投稿対象区分=3 AND 企業区分=2 AND 確定ﾌﾗｸﾞ=0) "
		xShokiFlg = 0
		for xIdx=0 to Ubound(apstrKeyword)
			if CStr(apstrKeyword(xIdx)) <> "" then
				if xShokiFlg = 0 then
					agstrSql = agstrSql & "AND ((M_仕入先.仕入先名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					xShokiFlg = 1
				else
					if CStr(Request("rdoAndOr")) = "1" then
						agstrSql = agstrSql & "OR (M_仕入先.仕入先名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					else
						agstrSql = agstrSql & "AND (M_仕入先.仕入先名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					end if
				end if
			end if
		next
		if CInt(Ubound(apstrKeyword)) >= 0 then
			agstrSql = agstrSql & ") "
		end if
	end if
		
	if CStr(Request("chkMaker"))="1" then
		'メーカーデータ
		if CStr(Request("chkGaishoku"))="1" or CStr(Request("chkTorihikisaki"))="1" then agstrSql = agstrSql & "UNION "
		agstrSql = agstrSql & "SELECT M_メーカー.ASPITメーカーCD 企業CD,M_メーカー.メーカー名称 名称,6 企業区分,3 FLG FROM M_メーカー "
		agstrSql = agstrSql & "WHERE M_メーカー.ASPITメーカーCD NOT IN "
		agstrSql = agstrSql & "(SELECT 企業CD FROM WM_ポータル投稿先 WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
		agstrSql = agstrSql & " AND 投稿対象区分=3 AND 企業区分=6 AND 確定ﾌﾗｸﾞ=0) "
		xShokiFlg = 0
		for xIdx=0 to Ubound(apstrKeyword)
			if CStr(apstrKeyword(xIdx)) <> "" then
				if xShokiFlg = 0 then
					agstrSql = agstrSql & "AND ((M_メーカー.メーカー名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					xShokiFlg = 1
				else
					if CStr(Request("rdoAndOr")) = "1" then
						agstrSql = agstrSql & "OR (M_メーカー.メーカー名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					else
						agstrSql = agstrSql & "AND (M_メーカー.メーカー名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					end if
				end if
			end if
		next
		if CInt(Ubound(apstrKeyword)) >= 0 then
			agstrSql = agstrSql & ") "
		end if
	end if

	agstrSql = agstrSql & ") WK "

	afGetWKDataKigyoSQL = true

End Function
%>
<%
Function afInsDelWkKigyo()
'************************************************************************
'*  関数名　　: Function afInsDelWkKigyo() 
'*  版数　　　: 001
'*  機能概要　: 選択削除時ワーク登録削除（企業選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/30 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx

on error resume next

	afInsDelWkKigyo = false
	
	objConn.BeginTrans	'トランザクション開始
	
	'■■■■■全削除■■■■■■■■■■■■■■■■
	if CStr(agstrPhase) = "10" then
		'ワーク削除
		xSql = "DELETE FROM WM_ポータル投稿先 "
		xSql = xSql & " WHERE SESSIONID = '" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"
		xSql = xSql & " AND 確定ﾌﾗｸﾞ = 0 AND 投稿対象区分 = " & agStrTourokutaishou
	
		objConn.execute xSql
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsDelWkKigyo(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	end if
	'■■■■■全選択■■■■■■■■■■■■■■■■
	if CStr(agstrPhase) = "20" then
		'ワーク登録
		xSql = "INSERT INTO WM_ポータル投稿先 ("
		xSql = xSql & "SESSIONID,作成日時,確定ﾌﾗｸﾞ,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID) "
		xSql = xSql & "SELECT '" & agStrSessionId & "','" & agStrCreateDate & "',0," & agStrTourokutaishou
		xSql = xSql & ",利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID "
		xSql = xSql & "FROM (" & agstrSql & ") WK"
	
		objConn.EXECUTE xSql

		'HTML作成
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsertWkKari(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	end if
	'■■■■■削除■■■■■■■■■■■■■■■■
	if CStr(agstrPhase) = "11" then
		'ワーク削除
		xSql = "DELETE FROM WM_ポータル投稿先 "
		xSql = xSql & " WHERE SESSIONID = '" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"
		xSql = xSql & " AND 確定ﾌﾗｸﾞ = 0 "
		xSql = xSql & " AND 企業区分 = " & Request("hidTaishouKigyouKbn")
		xSql = xSql & " AND 企業CD = " & Request("hidTaishouKigyouCd")
		xSql = xSql & " AND 投稿対象区分 = " & agStrTourokutaishou
		
		objConn.execute xSql
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsDelWkKigyo(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	end if
	'■■■■■選択■■■■■■■■■■■■■■■■
	if CStr(agstrPhase) = "21" then
		'ワーク登録
		xSql = "INSERT INTO WM_ポータル投稿先 ("
		xSql = xSql & "SESSIONID,作成日時,確定ﾌﾗｸﾞ,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID) VALUES ( "
		xSql = xSql & "'" & agStrSessionId & "','" & agStrCreateDate & "',0," & agStrTourokutaishou
		xSql = xSql & ",0," & Request("hidTaishouKigyouKbn") & "," & Request("hidTaishouKigyouCd") & ",0,0,'')"
	
		objConn.EXECUTE xSql

		'HTML作成
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsertWkKari(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	end if
	
	objConn.CommitTrans 'コミット
	
	afInsDelWkKigyo = true

End Function
%>
<%
Function afInsertWk()
'************************************************************************
'*  関数名　　: Function afInsertWk() 
'*  版数　　　: 001
'*  機能概要　: WKポータル投稿先の登録（企業選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/03 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx

on error resume next

	afInsertWk = false
	
	objConn.BeginTrans	'トランザクション開始
	
	'ワーク削除
	xSql = "DELETE FROM WM_ポータル投稿先 "
	xSql = xSql & " WHERE SESSIONID = '" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"
	xSql = xSql & " AND 確定ﾌﾗｸﾞ=1 AND 投稿対象区分 = " & agStrTourokutaishou
	
	objConn.execute xSql
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsertWk(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	end if
	
	'ワーク登録
	xSql = "INSERT INTO WM_ポータル投稿先 ("
	xSql = xSql & "SESSIONID,作成日時,確定ﾌﾗｸﾞ,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID) "
	xSql = xSql & "SELECT SESSIONID,作成日時,1,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID FROM WM_ポータル投稿先 "
	xSql = xSql & "WHERE SESSIONID = '" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
	xSql = xSql & "AND 確定ﾌﾗｸﾞ=0 AND 投稿対象区分 = " & agStrTourokutaishou
	
	objConn.EXECUTE xSql,agintKensu

	'HTML作成
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsertWk(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	end if

	objConn.CommitTrans 'コミット
	
	afInsertWk = true

End Function
%>
<%
Function afGetWKDataRiyousha()
'************************************************************************
'*  関数名　　: Function afGetWKDataRiyousha() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得（利用者選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetWKDataRiyousha = false

	'【SQL】
	xSql = "SELECT 利用区分 FROM WM_ポータル投稿先 "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' AND 投稿対象区分=2 AND 確定ﾌﾗｸﾞ=1"

	agstrWkDataLeftResult = cfMkArraySearchData(xSql,agintWkDataRightCnt,agstrWkDataRight,false)
	select case agstrWkDataLeftResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetWKDataRiyousha(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
		exit function
	end select

	afGetWKDataRiyousha = true

End Function
%>
<%
Function afInsertWkRiyousha()
'************************************************************************
'*  関数名　　: Function afInsertWkRiyousha() 
'*  版数　　　: 001
'*  機能概要　: WKポータル投稿先の登録（利用者選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
Dim apstrRiyouKbn

on error resume next

	afInsertWkRiyousha = false
	
	objConn.BeginTrans	'トランザクション開始
	
	apstrRiyouKbn=Split(Request("hidRiyouKbn"),",")
	
	'ワーク削除
	xSql = "DELETE FROM WM_ポータル投稿先 "
	xSql = xSql & " WHERE SESSIONID = '" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"
	xSql = xSql & " AND 投稿対象区分 = " & agStrTourokutaishou
	
	objConn.execute xSql
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsertWkRiyousha(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	end if
	
	for xIdx=0 to Ubound(apstrRiyouKbn)
		'ワーク登録
		xSql = "INSERT INTO WM_ポータル投稿先 ("
		xSql = xSql & "SESSIONID,作成日時,確定ﾌﾗｸﾞ,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID"
		xSql = xSql & ") VALUES ("
		xSql = xSql & "'" & agStrSessionId & "'," 
		xSql = xSql & "'" & agStrCreateDate & "',1,"
		xSql = xSql & agStrTourokutaishou & ","
		xSql = xSql & apstrRiyouKbn(xIdx) & ","
		xSql = xSql & "0,0,0,0,''"
		xSql = xSql & ")"
	
		objConn.EXECUTE xSql,agintKensu

		'HTML作成
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsertWkRiyousha(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	next
	
	objConn.CommitTrans 'コミット
	
	afInsertWkRiyousha = true

End Function
%>
<%
Function afGetWKDataUser()
'************************************************************************
'*  関数名　　: Function afGetWKDataUser() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得（ﾕｰｻﾞ選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetWKDataUser = false
	
	'【SQL】HTML右部分◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	xSql = "SELECT ﾕｰｻﾞID,CASE WHEN isnull(ﾕｰｻﾞ名,'') = '' THEN isnull(企業名称,'') + ' ' + isnull(店舗名称,'') ELSE ﾕｰｻﾞ名 END"
	xSql = xSql & ",企業名称,店舗名称,DATA,企業CD,店舗CD FROM ("
	xSql = xSql & "SELECT M_ﾕｰｻﾞ.ﾕｰｻﾞID,M_ﾕｰｻﾞ.ﾕｰｻﾞ名,M_ﾕｰｻﾞ.企業名称,M_ﾕｰｻﾞ.店舗名称 "
	xSql = xSql & ",CASE WHEN WM_ポータル投稿先.ﾕｰｻﾞID IS NULL THEN 0 ELSE 1 END DATA,M_ﾕｰｻﾞ.企業CD,M_ﾕｰｻﾞ.店舗CD "
	xSql = xSql & "FROM (SELECT * FROM WM_ポータル投稿先 "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' AND 投稿対象区分=5 AND 確定ﾌﾗｸﾞ=0) WM_ポータル投稿先 "
	xSql = xSql & "LEFT JOIN M_ﾕｰｻﾞ "
	xSql = xSql & "ON M_ﾕｰｻﾞ.ﾕｰｻﾞID = WM_ﾎﾟｰﾀﾙ投稿先.ﾕｰｻﾞID "
	xSql = xSql & "AND M_ﾕｰｻﾞ.企業CD = WM_ﾎﾟｰﾀﾙ投稿先.企業CD "
	xSql = xSql & "AND M_ﾕｰｻﾞ.店舗CD = WM_ﾎﾟｰﾀﾙ投稿先.店舗CD "	
	xSql = xSql & ") WK "	
	xSql = xSql & "ORDER BY WK.企業名称,WK.店舗名称,WK.DATA,WK.ﾕｰｻﾞID"
	
	agstrWkDataRightResult = cfMkArraySearchData(xSql,agintWkDataRightCnt,agstrWkDataRight,false)
	select case agstrWkDataRightResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetWKDataUser(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
		exit function
	end select

	afGetWKDataUser = true

End Function
%>
<%
Function afInsDelWkUser()
'************************************************************************
'*  関数名　　: Function afInsDelWkUser() 
'*  版数　　　: 001
'*  機能概要　: 選択削除時ワーク登録削除（ﾕｰｻﾞ選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/30 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx

on error resume next

	afInsDelWkUser = false
	
	objConn.BeginTrans	'トランザクション開始
	
	'■■■■■全削除■■■■■■■■■■■■■■■■
	if CStr(agstrPhase) = "10" then
		'ワーク削除
		xSql = "DELETE FROM WM_ポータル投稿先 "
		xSql = xSql & " WHERE SESSIONID = '" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"
		xSql = xSql & " AND 確定ﾌﾗｸﾞ = 0 AND 投稿対象区分 = " & agStrTourokutaishou
	
		objConn.execute xSql
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsDelWkKigyo(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	end if
	'■■■■■全選択■■■■■■■■■■■■■■■■
	if CStr(agstrPhase) = "20" then
		'ワーク登録
		xSql = "INSERT INTO WM_ポータル投稿先 ("
		xSql = xSql & "SESSIONID,作成日時,確定ﾌﾗｸﾞ,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID) "
		xSql = xSql & "SELECT '" & agStrSessionId & "','" & agStrCreateDate & "',0," & agStrTourokutaishou
		xSql = xSql & ",利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID "
		xSql = xSql & "FROM (" & agstrSql & ") WK"
	
		objConn.EXECUTE xSql

		'HTML作成
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsertWkKari(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	end if
	'■■■■■削除■■■■■■■■■■■■■■■■
	if CStr(agstrPhase) = "11" then
		'ワーク削除
		xSql = "DELETE FROM WM_ポータル投稿先 "
		xSql = xSql & " WHERE SESSIONID = '" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"
		xSql = xSql & " AND 確定ﾌﾗｸﾞ = 0 "
		xSql = xSql & " AND ﾕｰｻﾞID = '" & Request("hidTaishouUserId") & "'"
		xSql = xSql & " AND 企業CD = " & Request("hidTaishouKigyouCd")
		xSql = xSql & " AND 店舗CD = " & Request("hidTaishouTenpoCd")
		xSql = xSql & " AND 投稿対象区分 = " & agStrTourokutaishou
		
		objConn.execute xSql
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsDelWkKigyo(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	end if
	'■■■■■選択■■■■■■■■■■■■■■■■
	if CStr(agstrPhase) = "21" then
		'ワーク登録
		xSql = "INSERT INTO WM_ポータル投稿先 ("
		xSql = xSql & "SESSIONID,作成日時,確定ﾌﾗｸﾞ,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID) VALUES ( "
		xSql = xSql & "'" & agStrSessionId & "','" & agStrCreateDate & "',0," & agStrTourokutaishou
		xSql = xSql & ",0," & Request("hidTaishouKigyouKbn") & "," & Request("hidTaishouKigyouCd")
		xSql = xSql & "," & Request("hidTaishouTenpoCd") & ",0,'" & Request("hidTaishouUserId") & "')"
	
		objConn.EXECUTE xSql

		'HTML作成
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsertWkKari(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	end if
	
	objConn.CommitTrans 'コミット
	
	afInsDelWkUser = true

End Function
%>
<%
Function afGetWKDataUser2()
'************************************************************************
'*  関数名　　: Function afGetWKDataUser2() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得（ﾕｰｻﾞ選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetWKDataUser2 = false
	

	'HTML左部分データ取得◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	xSql = agstrSql & "ORDER BY WK.企業名称,WK.店舗名称,WK.DATA,WK.ﾕｰｻﾞID"
	agstrWkDataLeftResult = cfMkArraySearchData(xSql,agintWkDataLeftCnt,agstrWkDataLeft,false)
	select case agstrWkDataLeftResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetWKDataUser2(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
		exit function
	end select
		
	afGetWKDataUser2 = true

End Function
%>
<%
Function afGetWKDataUserSQL()
'************************************************************************
'*  関数名　　: Function afGetWKDataUserSQL() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得用ＳＱＬ作成（ﾕｰｻﾞ選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/30 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
Dim apstrKeyword
Dim apstrKensaku
Dim xUnion
Dim xShokiFlg
Dim xKensakuFlg
	
	afGetWKDataUserSQL = false
	
	apstrKeyword = replace(Request("txtKeyword"),"　"," ")
	apstrKeyword = Trim(apstrKeyword)
	apstrKeyword = Split(apstrKeyword," ")
	
	xKensakuFlg = 0
	for xIdx=0 to Ubound(apstrKeyword)
		if CStr(apstrKeyword(xIdx)) <> "" then
			xKensakuFlg = 1
		end if
	next
	
	xUnion=0
	if xKensakuFlg = 1 then
		'【WHERE】
		xWhere = xWhere & "WHERE ("
			
		if CStr(Request("chkKeyGaishoku"))="1" then
			xWhere = xWhere & "( "
			xShokiFlg = 0
			for xIdx=0 to Ubound(apstrKeyword)
				if CStr(apstrKeyword(xIdx)) <> "" then
					'外食企業/取引先/ﾒｰｶｰ名称検索
					if xShokiFlg = 0 then
						xWhere = xWhere & "(M_ﾕｰｻﾞ.企業名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						xShokiFlg = 1
					else
						if CStr(Request("rdoAndOr")) = "1" then
							xWhere = xWhere & "OR (M_ﾕｰｻﾞ.企業名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						else
							xWhere = xWhere & "AND (M_ﾕｰｻﾞ.企業名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						end if
					end if
				end if
			next
			xWhere = xWhere & ") "
			xUnion=1
		end if
		
		if CStr(Request("chkKeyTenpo"))="1" then
			if CStr(xUnion)="1" then
				xWhere = xWhere & " OR ("
			else
				xWhere = xWhere & "("
			end if
			xShokiFlg = 0
			for xIdx=0 to Ubound(apstrKeyword)
				if CStr(apstrKeyword(xIdx)) <> "" then
					'店舗/営業所名称検索
					if xShokiFlg = 0 then
						xWhere = xWhere & "(M_ﾕｰｻﾞ.店舗名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						xShokiFlg = 1
					else
						if CStr(Request("rdoAndOr")) = "1" then
							xWhere = xWhere & "OR (M_ﾕｰｻﾞ.店舗名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						else
							xWhere = xWhere & "AND (M_ﾕｰｻﾞ.店舗名称 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						end if
					end if
				end if
			next
			xWhere = xWhere & ") "
			xUnion=1
		end if
			
		if CStr(Request("chkKeyUser"))="1" then
			if CStr(xUnion)="1" then
				xWhere = xWhere & " OR ("
			else
				xWhere = xWhere & "("
			end if
			xShokiFlg = 0
			for xIdx=0 to Ubound(apstrKeyword)
				if CStr(apstrKeyword(xIdx)) <> "" then
					'ﾕｰｻﾞID検索
					if xShokiFlg = 0 then
						xWhere = xWhere & "(M_ﾕｰｻﾞ.ﾕｰｻﾞID LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						xShokiFlg = 1
					else
						if CStr(Request("rdoAndOr")) = "1" then
							xWhere = xWhere & "OR (M_ﾕｰｻﾞ.ﾕｰｻﾞID LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						else
							xWhere = xWhere & "AND (M_ﾕｰｻﾞ.ﾕｰｻﾞID LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						end if
					end if
				end if
			next
			
			xWhere = xWhere & ") OR ("
			
			xShokiFlg = 0
			for xIdx=0 to Ubound(apstrKeyword)
				if CStr(apstrKeyword(xIdx)) <> "" then
					'ﾕｰｻﾞ名検索
					if xShokiFlg = 0 then
						xWhere = xWhere & "(M_ﾕｰｻﾞ.ﾕｰｻﾞ名 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						xShokiFlg = 1
					else
						if CStr(Request("rdoAndOr")) = "1" then
							xWhere = xWhere & "OR (M_ﾕｰｻﾞ.ﾕｰｻﾞ名 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						else
							xWhere = xWhere & "AND (M_ﾕｰｻﾞ.ﾕｰｻﾞ名 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						end if
					end if
				end if
			next
			
			xWhere = xWhere & ") "
		end if
		xWhere = xWhere & ") "
	end if	
	
	'【SQL】HTML左部分◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	xUnion=0
	'【SQL】
	agstrSql = "SELECT ﾕｰｻﾞID,ﾕｰｻﾞ名,企業名称,店舗名称,DATA,企業CD,店舗CD,利用区分,企業区分,ﾒﾆｭｰ番号 FROM ("
	'企業本部データ
	if CStr(Request("chkGaishokuHonbu"))="1" then
		agstrSql = agstrSql & "SELECT M_ﾕｰｻﾞ.ﾕｰｻﾞID,M_ﾕｰｻﾞ.ﾕｰｻﾞ名,M_ﾕｰｻﾞ.企業名称,M_ﾕｰｻﾞ.店舗名称 "
		agstrSql = agstrSql & ",CASE WHEN WM_ポータル投稿先.ﾕｰｻﾞID IS NULL THEN 0 ELSE 1 END DATA,M_ﾕｰｻﾞ.企業CD,M_ﾕｰｻﾞ.店舗CD "
		agstrSql = agstrSql & ",0 利用区分,3 企業区分,0 ﾒﾆｭｰ番号 "
		agstrSql = agstrSql & "FROM (SELECT * FROM M_ﾕｰｻﾞ WHERE 利用者区分=3) M_ﾕｰｻﾞ "	
		agstrSql = agstrSql & "LEFT JOIN (SELECT * FROM WM_ポータル投稿先 "
		agstrSql = agstrSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' AND 投稿対象区分=5 AND 確定ﾌﾗｸﾞ=0) WM_ポータル投稿先 "
		agstrSql = agstrSql & "ON M_ﾕｰｻﾞ.ﾕｰｻﾞID = WM_ﾎﾟｰﾀﾙ投稿先.ﾕｰｻﾞID "
		agstrSql = agstrSql & "AND M_ﾕｰｻﾞ.企業CD = WM_ﾎﾟｰﾀﾙ投稿先.企業CD "
		agstrSql = agstrSql & "AND M_ﾕｰｻﾞ.店舗CD = WM_ﾎﾟｰﾀﾙ投稿先.店舗CD "
		agstrSql = agstrSql & xWhere 
		xUnion=1
	end if
	'企業店舗データ
	if CStr(Request("chkGaishokuTenpo"))="1" then
		if CStr(xUnion)="1" then agstrSql = agstrSql & "UNION "
		agstrSql = agstrSql & "SELECT M_ﾕｰｻﾞ.ﾕｰｻﾞID,M_ﾕｰｻﾞ.ﾕｰｻﾞ名,M_ﾕｰｻﾞ.企業名称,M_ﾕｰｻﾞ.店舗名称 "
		agstrSql = agstrSql & ",CASE WHEN WM_ポータル投稿先.ﾕｰｻﾞID IS NULL THEN 0 ELSE 1 END DATA,M_ﾕｰｻﾞ.企業CD,M_ﾕｰｻﾞ.店舗CD "
		agstrSql = agstrSql & ",0 利用区分,4 企業区分,0 ﾒﾆｭｰ番号 "
		agstrSql = agstrSql & "FROM (SELECT * FROM M_ﾕｰｻﾞ WHERE 利用者区分=4) M_ﾕｰｻﾞ "
		agstrSql = agstrSql & "LEFT JOIN (SELECT * FROM WM_ポータル投稿先 "
		agstrSql = agstrSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' AND 投稿対象区分=5 AND 確定ﾌﾗｸﾞ=0) WM_ポータル投稿先 "
		agstrSql = agstrSql & "ON M_ﾕｰｻﾞ.ﾕｰｻﾞID = WM_ﾎﾟｰﾀﾙ投稿先.ﾕｰｻﾞID "
		agstrSql = agstrSql & "AND M_ﾕｰｻﾞ.企業CD = WM_ﾎﾟｰﾀﾙ投稿先.企業CD "
		agstrSql = agstrSql & "AND M_ﾕｰｻﾞ.店舗CD = WM_ﾎﾟｰﾀﾙ投稿先.店舗CD "
		agstrSql = agstrSql & xWhere 
		xUnion=1
	end if
	'取引先データ
	if CStr(Request("chkTorihikisaki"))="1" then
		if CStr(xUnion)="1" then agstrSql = agstrSql & "UNION "
		agstrSql = agstrSql & "SELECT M_ﾕｰｻﾞ.ﾕｰｻﾞID,M_ﾕｰｻﾞ.ﾕｰｻﾞ名,M_ﾕｰｻﾞ.企業名称,M_ﾕｰｻﾞ.店舗名称 "
		agstrSql = agstrSql & ",CASE WHEN WM_ポータル投稿先.ﾕｰｻﾞID IS NULL THEN 0 ELSE 1 END DATA,M_ﾕｰｻﾞ.企業CD,M_ﾕｰｻﾞ.店舗CD "
		agstrSql = agstrSql & ",0 利用区分,2 企業区分,0 ﾒﾆｭｰ番号 "
		agstrSql = agstrSql & "FROM (SELECT * FROM M_ﾕｰｻﾞ WHERE 利用者区分=2 AND 店舗CD=0) M_ﾕｰｻﾞ "
		agstrSql = agstrSql & "LEFT JOIN (SELECT * FROM WM_ポータル投稿先 "
		agstrSql = agstrSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' AND 投稿対象区分=5 AND 確定ﾌﾗｸﾞ=0) WM_ポータル投稿先 "
		agstrSql = agstrSql & "ON M_ﾕｰｻﾞ.ﾕｰｻﾞID = WM_ﾎﾟｰﾀﾙ投稿先.ﾕｰｻﾞID "
		agstrSql = agstrSql & "AND M_ﾕｰｻﾞ.企業CD = WM_ﾎﾟｰﾀﾙ投稿先.企業CD "
		agstrSql = agstrSql & "AND M_ﾕｰｻﾞ.店舗CD = WM_ﾎﾟｰﾀﾙ投稿先.店舗CD "
		agstrSql = agstrSql & xWhere 
		xUnion=1
	end if
	'取引先営業所データ
	if CStr(Request("chkTorihikisakiEigyo"))="1" then
		if CStr(xUnion)="1" then agstrSql = agstrSql & "UNION "
		agstrSql = agstrSql & "SELECT M_ﾕｰｻﾞ.ﾕｰｻﾞID,M_ﾕｰｻﾞ.ﾕｰｻﾞ名,M_ﾕｰｻﾞ.企業名称,M_ﾕｰｻﾞ.店舗名称 "
		agstrSql = agstrSql & ",CASE WHEN WM_ポータル投稿先.ﾕｰｻﾞID IS NULL THEN 0 ELSE 1 END DATA,M_ﾕｰｻﾞ.企業CD,M_ﾕｰｻﾞ.店舗CD "
		agstrSql = agstrSql & ",0 利用区分,2 企業区分,0 ﾒﾆｭｰ番号 "
		agstrSql = agstrSql & "FROM (SELECT * FROM M_ﾕｰｻﾞ WHERE 利用者区分=2 AND 店舗CD<>0) M_ﾕｰｻﾞ "
		agstrSql = agstrSql & "LEFT JOIN (SELECT * FROM WM_ポータル投稿先 "
		agstrSql = agstrSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' AND 投稿対象区分=5 AND 確定ﾌﾗｸﾞ=0) WM_ポータル投稿先 "
		agstrSql = agstrSql & "ON M_ﾕｰｻﾞ.ﾕｰｻﾞID = WM_ﾎﾟｰﾀﾙ投稿先.ﾕｰｻﾞID "
		agstrSql = agstrSql & "AND M_ﾕｰｻﾞ.企業CD = WM_ﾎﾟｰﾀﾙ投稿先.企業CD "
		agstrSql = agstrSql & "AND M_ﾕｰｻﾞ.店舗CD = WM_ﾎﾟｰﾀﾙ投稿先.店舗CD "
		agstrSql = agstrSql & xWhere 
		xUnion=1
	end if
	'メーカーデータ
	if CStr(Request("chkMaker"))="1" then
		if CStr(xUnion)="1" then agstrSql = agstrSql & "UNION "
		agstrSql = agstrSql & "SELECT M_ﾕｰｻﾞ.ﾕｰｻﾞID,M_ﾕｰｻﾞ.ﾕｰｻﾞ名,M_ﾕｰｻﾞ.企業名称,M_ﾕｰｻﾞ.店舗名称 "
		agstrSql = agstrSql & ",CASE WHEN WM_ポータル投稿先.ﾕｰｻﾞID IS NULL THEN 0 ELSE 1 END DATA,M_ﾕｰｻﾞ.企業CD,M_ﾕｰｻﾞ.店舗CD "
		agstrSql = agstrSql & ",0 利用区分,6 企業区分,0 ﾒﾆｭｰ番号 "
		agstrSql = agstrSql & "FROM (SELECT * FROM M_ﾕｰｻﾞ WHERE 利用者区分=6) M_ﾕｰｻﾞ "
		agstrSql = agstrSql & "LEFT JOIN (SELECT * FROM WM_ポータル投稿先 "
		agstrSql = agstrSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' AND 投稿対象区分=5 AND 確定ﾌﾗｸﾞ=0) WM_ポータル投稿先 "
		agstrSql = agstrSql & "ON M_ﾕｰｻﾞ.ﾕｰｻﾞID = WM_ﾎﾟｰﾀﾙ投稿先.ﾕｰｻﾞID "
		agstrSql = agstrSql & "AND M_ﾕｰｻﾞ.企業CD = WM_ﾎﾟｰﾀﾙ投稿先.企業CD "
		agstrSql = agstrSql & "AND M_ﾕｰｻﾞ.店舗CD = WM_ﾎﾟｰﾀﾙ投稿先.店舗CD "
		agstrSql = agstrSql & xWhere 
		xUnion=1
	end if
	
	agstrSql = agstrSql & ") WK "	
	agstrSql = agstrSql & "WHERE WK.DATA = 0 "

	afGetWKDataUserSQL = true

End Function
%>
<%
Function afGetWKDataMenu()
'************************************************************************
'*  関数名　　: Function afGetWKDataMenu() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得（ﾒﾆｭｰ選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetWKDataMenu = false
	
	'【SQL】HTML右部分◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	xSql = "SELECT 0,CD,名称,FLG,isnull(ｺﾒﾝﾄ,'') FROM ("
	xSql = "SELECT FLG,CD,名称,DATA,isnull(ｺﾒﾝﾄ,'') FROM ("
	xSql = xSql & "SELECT 0 FLG,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 CD,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名 名称,CASE WHEN WM_ポータル投稿先.ﾒﾆｭｰ番号 IS NULL THEN 0 ELSE 1 END DATA,ｺﾒﾝﾄ "
	xSql = xSql & "FROM (SELECT * FROM WM_ポータル投稿先 "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' AND 投稿対象区分=4 AND 確定ﾌﾗｸﾞ=0) WM_ポータル投稿先 "
	xSql = xSql & "LEFT JOIN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ "
	xSql = xSql & "ON WM_ポータル投稿先.ﾒﾆｭｰ番号=M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 "	
	xSql = xSql & ") WK "
	xSql = xSql & "GROUP BY WK.FLG,WK.CD,WK.名称,WK.DATA,WK.ｺﾒﾝﾄ "
	xSql = xSql & "ORDER BY WK.FLG,WK.CD"
	
	agstrWkDataRightResult = cfMkArraySearchData(xSql,agintWkDataRightCnt,agstrWkDataRight,false)
	select case agstrWkDataRightResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetWKDataMenu(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
		exit function
	end select

	afGetWKDataMenu = true

End Function
%>
<%
Function afGetWKDataMenu2()
'************************************************************************
'*  関数名　　: Function afGetWKDataMenu2() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得（ﾒﾆｭｰ選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

	afGetWKDataMenu2 = false
	
	'HTML左部分データ取得◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	xSql = agstrSql & "ORDER BY WK.ﾒﾆｭｰ番号"
	agstrWkDataLeftResult = cfMkArraySearchData(xSql,agintWkDataLeftCnt,agstrWkDataLeft,false)
	select case agstrWkDataLeftResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetWKDataMenu2(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
		exit function
	end select
	
	afGetWKDataMenu2 = true

End Function
%>
<%
Function afGetWKDataMenuSQL()
'************************************************************************
'*  関数名　　: Function afGetWKDataMenuSQL() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得用ＳＱＬ作成（企業選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/30 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
Dim apstrKeyword
Dim xWhere
Dim xShokiFlg
	
	afGetWKDataMenuSQL = false
	
	apstrKeyword = replace(Request("txtKeyword"),"　"," ")
	apstrKeyword = Trim(apstrKeyword)
	apstrKeyword = Split(apstrKeyword," ")
	
	xWhere = ""
	'検索対象変数セット
	if CStr(Request("chkGaishokuHonbu")) = "1" then
		xWhere = " WHERE 企業本部使用ﾌﾗｸﾞ=1 "
	end if
	if CStr(Request("chkGaishokuTenpo")) = "1" then
		if CStr(xWhere) = "" then
			xWhere = " WHERE 企業店舗使用ﾌﾗｸﾞ=1 "
		else
			xWhere = xWhere & " OR 企業店舗使用ﾌﾗｸﾞ=1 "
		end if
	end if
	if CStr(Request("chkTorihikisaki")) = "1" then
		if CStr(xWhere) = "" then
			xWhere = " WHERE 仕入先使用ﾌﾗｸﾞ=1 "
		else
			xWhere = xWhere & " OR 仕入先使用ﾌﾗｸﾞ=1 "
		end if
	end if
	if CStr(Request("chkMaker")) = "1" then
		if CStr(xWhere) = "" then
			xWhere = " WHERE ﾒｰｶｰ使用ﾌﾗｸﾞ=1 "
		else
			xWhere = xWhere & " OR ﾒｰｶｰ使用ﾌﾗｸﾞ=1 "
		end if
	end if
	
	'【SQL】HTML左部分◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	agstrSql = "SELECT ﾒﾆｭｰ番号,名称,0 企業区分,0 企業CD,0 利用区分,0 店舗CD,'' ﾕｰｻﾞID,isnull(ｺﾒﾝﾄ,'') ｺﾒﾝﾄ FROM ("
	agstrSql = agstrSql & "SELECT ﾒﾆｭｰ番号,ﾒﾆｭｰ名 名称,ｺﾒﾝﾄ "
	agstrSql = agstrSql & "FROM (SELECT ﾒﾆｭｰ番号,ﾒﾆｭｰ名,ｺﾒﾝﾄ FROM M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ " & xWhere & ")M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ "
	agstrSql = agstrSql & "WHERE M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 NOT IN "
	agstrSql = agstrSql & "(SELECT ﾒﾆｭｰ番号 FROM WM_ポータル投稿先 WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
	agstrSql = agstrSql & " AND 投稿対象区分=4 AND 確定ﾌﾗｸﾞ=0) "
	
	xShokiFlg = 0
	for xIdx=0 to Ubound(apstrKeyword)
		if CStr(apstrKeyword(xIdx)) <> "" then
			if xShokiFlg = 0 then
				agstrSql = agstrSql & "AND ((M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
				xShokiFlg = 1
			else
				if CStr(Request("rdoAndOr")) = "1" then
					agstrSql = agstrSql & "OR (M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
				else
					agstrSql = agstrSql & "AND (M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
				end if
			end if
		end if
	next
	if CInt(Ubound(apstrKeyword)) >= 0 then
		agstrSql = agstrSql & ") "
	end if
	
	agstrSql = agstrSql & ") WK "
	
	afGetWKDataMenuSQL = true

End Function
%>
<%
Function afInsDelWkMenu()
'************************************************************************
'*  関数名　　: Function afInsDelWkMenu() 
'*  版数　　　: 001
'*  機能概要　: 選択削除時ワーク登録削除（ﾒﾆｭｰ選択）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/30 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx

on error resume next

	afInsDelWkMenu = false
	
	objConn.BeginTrans	'トランザクション開始
	
	'■■■■■全削除■■■■■■■■■■■■■■■■
	if CStr(agstrPhase) = "10" then
		'ワーク削除
		xSql = "DELETE FROM WM_ポータル投稿先 "
		xSql = xSql & " WHERE SESSIONID = '" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"
		xSql = xSql & " AND 確定ﾌﾗｸﾞ = 0 AND 投稿対象区分 = " & agStrTourokutaishou
	
		objConn.execute xSql
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsDelWkKigyo(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	end if
	'■■■■■全選択■■■■■■■■■■■■■■■■
	if CStr(agstrPhase) = "20" then
		'ワーク登録
		xSql = "INSERT INTO WM_ポータル投稿先 ("
		xSql = xSql & "SESSIONID,作成日時,確定ﾌﾗｸﾞ,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID) "
		xSql = xSql & "SELECT '" & agStrSessionId & "','" & agStrCreateDate & "',0," & agStrTourokutaishou
		xSql = xSql & ",利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID "
		xSql = xSql & "FROM (" & agstrSql & ") WK"
	
		objConn.EXECUTE xSql

		'HTML作成
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsertWkKari(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	end if
	'■■■■■削除■■■■■■■■■■■■■■■■
	if CStr(agstrPhase) = "11" then
		'ワーク削除
		xSql = "DELETE FROM WM_ポータル投稿先 "
		xSql = xSql & " WHERE SESSIONID = '" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"
		xSql = xSql & " AND 確定ﾌﾗｸﾞ = 0 "
		xSql = xSql & " AND ﾒﾆｭｰ番号 = " & Request("hidTaishouMenuId")
		xSql = xSql & " AND 投稿対象区分 = " & agStrTourokutaishou
		
		objConn.execute xSql
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsDelWkKigyo(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	end if
	'■■■■■選択■■■■■■■■■■■■■■■■
	if CStr(agstrPhase) = "21" then
		'ワーク登録
		xSql = "INSERT INTO WM_ポータル投稿先 ("
		xSql = xSql & "SESSIONID,作成日時,確定ﾌﾗｸﾞ,投稿対象区分,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID) VALUES ( "
		xSql = xSql & "'" & agStrSessionId & "','" & agStrCreateDate & "',0," & agStrTourokutaishou
		xSql = xSql & ",0,0,0,0,'" & Request("hidTaishouMenuId") & "','')"
	
		objConn.EXECUTE xSql

		'HTML作成
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsertWkKari(pop/meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Request("hidProc"))
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
	end if
	
	objConn.CommitTrans 'コミット
	
	afInsDelWkMenu = true

End Function
%>
<%
Sub asHTML()
'************************************************************************
'*  関数名　　: asHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim aplngCnt
Dim xIdx
Dim xFlg
Dim xMidashiNm1
Dim xMidashiNm2
Dim xColumnNm
Dim xDisplay
Dim xChecked1
Dim xChecked2
Dim xChecked3
Dim xChecked4
Dim xChecked6
Dim xData
Dim xDisabled
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//利用者データ件数
function afSetRiyouCnt(xFlg){
	var xCount;
	
	if(xFlg==9){//初期表示時
		xCount = 0;
		if(frmMeisai.chk1checked.checked==true){xCount = xCount + 1}
		if(frmMeisai.chk2checked.checked==true){xCount = xCount + 1}
		if(frmMeisai.chk3checked.checked==true){xCount = xCount + 1}
		if(frmMeisai.chk4checked.checked==true){xCount = xCount + 1}
		if(frmMeisai.chk6checked.checked==true){xCount = xCount + 1}
	}
	if(xFlg==1){//chk1checkedクリック時
		xCount = Number(frmMeisai.hidSetteiCnt.value);
		if(frmMeisai.chk1checked.checked==true){
			xCount = xCount + 1
		}else{
			xCount = xCount - 1
		}
	}
	if(xFlg==2){//chk2checkedクリック時
		xCount = Number(frmMeisai.hidSetteiCnt.value);
		if(frmMeisai.chk2checked.checked==true){
			xCount = xCount + 1
		}else{
			xCount = xCount - 1
		}
	}
	if(xFlg==3){//chk3checkedクリック時
		xCount = Number(frmMeisai.hidSetteiCnt.value);
		if(frmMeisai.chk3checked.checked==true){
			xCount = xCount + 1
		}else{
			xCount = xCount - 1
		}
	}
	if(xFlg==4){//chk4checkedクリック時
		xCount = Number(frmMeisai.hidSetteiCnt.value);
		if(frmMeisai.chk4checked.checked==true){
			xCount = xCount + 1
		}else{
			xCount = xCount - 1
		}
	}
	if(xFlg==6){//chk6checkedクリック時
		xCount = Number(frmMeisai.hidSetteiCnt.value);
		if(frmMeisai.chk6checked.checked==true){
			xCount = xCount + 1
		}else{
			xCount = xCount - 1
		}
	}
	
	frmMeisai.hidSetteiCnt.value = xCount;
}
//利用区分設定(hidden)
function afSetRiyouKbn()
{
	var xRiyouKbn
	xRiyouKbn="";

	if(frmMeisai.chk1checked.checked == true){
		xRiyouKbn = "1";
	}
	if(frmMeisai.chk2checked.checked == true){
		if(xRiyouKbn!=""){
			xRiyouKbn = xRiyouKbn + ",2";
		}else{
			xRiyouKbn = "2";
		}
	}
	if(frmMeisai.chk3checked.checked == true){
		if(xRiyouKbn!=""){
			xRiyouKbn = xRiyouKbn + ",3";
		}else{
			xRiyouKbn = "3";
		}
	}
	if(frmMeisai.chk4checked.checked == true){
		if(xRiyouKbn!=""){
			xRiyouKbn = xRiyouKbn + ",4";
		}else{
			xRiyouKbn = "4";
		}
	}
	if(frmMeisai.chk6checked.checked == true){
		if(xRiyouKbn!=""){
			xRiyouKbn = xRiyouKbn + ",6";
		}else{
			xRiyouKbn = "6";
		}
	}
	
	//設定されているか否か
	if(xRiyouKbn == ""){
		parent.fraKensaku.frmKensaku.hidSetteiFlg.value=0;
	}else{
		parent.fraKensaku.frmKensaku.hidSetteiFlg.value=1;
	}
	
	frmMeisai.hidRiyouKbn.value=xRiyouKbn;
}
//-->
</script>
<%
select case CStr(agStrTourokutaishou)
case "2" '利用者選択◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	for xIdx = 0 to agintWkDataRightCnt - 1
		select case CStr(agstrWkDataRight(0,xIdx))
		case "1"
			xChecked1 = "checked"
		case "2"
			xChecked2 = "checked"		
		case "3"
			xChecked3 = "checked"
		case "4"
			xChecked4 = "checked"
		case "6"
			xChecked6 = "checked"		
		end select
	next
%>
<body onload="afSetRiyouKbn();afSetRiyouCnt(9);">
<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
<table width="300px">
	<tr width="280px" align="center"><td>
		<table BORDER="1" cellspacing="0" cellpadding="0" width="280px" bordercolor="DarkOrange" bordercolordark="DarkGray" bordercolorlight="Burlywood">
			<tr>
				<td bgcolor="Coral">
					&nbsp;
				</td>
				<td bgcolor="Coral" align="center">
					利用者
				</td>
			</tr>
			<tr>
				<td bgcolor="Moccasin" align="center">
					<input type="checkbox" name="chk1checked" <%=xChecked1%> 
					onclick="afSetRiyouKbn();afSetRiyouCnt(1);parent.fraKensaku.frmKensaku.hidChangeFlg.value=1;">
				</td>
				<td bgcolor="Moccasin">
					&nbsp;ASPIT管理者
				</td>
			</tr>
			<tr>
				<td bgcolor="Moccasin" align="center">
					<input type="checkbox" name="chk2checked" <%=xChecked2%> 
					onclick="afSetRiyouKbn();afSetRiyouCnt(2);parent.fraKensaku.frmKensaku.hidChangeFlg.value=1;">
				</td>
				<td bgcolor="Moccasin">
					&nbsp;取引先
				</td>
			</tr>
			<tr>
				<td bgcolor="Moccasin" align="center">
					<input type="checkbox" name="chk3checked" <%=xChecked3%> 
					onclick="afSetRiyouKbn();afSetRiyouCnt(3);parent.fraKensaku.frmKensaku.hidChangeFlg.value=1;">
				</td>
				<td bgcolor="Moccasin">
					&nbsp;外食企業本部
				</td>
			</tr>
			<tr>
				<td bgcolor="Moccasin" align="center">
					<input type="checkbox" name="chk4checked" <%=xChecked4%> 
					onclick="afSetRiyouKbn();afSetRiyouCnt(4);parent.fraKensaku.frmKensaku.hidChangeFlg.value=1;">
				</td>
				<td bgcolor="Moccasin">
					&nbsp;外食企業店舗
				</td>
			</tr>
			<tr>
				<td bgcolor="Moccasin" align="center">
					<input type="checkbox" name="chk6checked" <%=xChecked6%> 
					onclick="afSetRiyouKbn();afSetRiyouCnt(6);parent.fraKensaku.frmKensaku.hidChangeFlg.value=1;">
				</td>
				<td bgcolor="Moccasin">
					&nbsp;メーカー
				</td>
			</tr>
		</table>
	</td></tr>
</table>
<%
case "3","4" '企業選択'ﾒﾆｭｰ選択◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	if CStr(agStrTourokutaishou) = "3" then
		xMidashiNm1 = "企業CD"
		xMidashiNm2 = "企業名"
	else
		xMidashiNm1 = "ﾒﾆｭｰ番号"
		xMidashiNm2 = "ﾒﾆｭｰ名称"
	end if
%>
<body>
<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
<div id="divList" style="position:absolute; width:890px; height:95%; z-index:1; top: 25px;">
<%if CStr(agstrPhase) <> "0" and CStr(agstrShokiFlg) = "0" then%>
<table height="7%">
<tr width="420px" align="left">
	<td width="400px">
	<div id="divTop" style="position:absolute; width:100%; height:20px; z-index:1; top: 18px;">
		＜＜検索対象一覧＞＞&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
		<input type="button" value="全選択" name="btnSentaku" 
		onclick="this.disabled=true;frmMeisai.hidPhase.value=20;frmMeisai.submit();">
	</div>
	</td>
<tr>
</table>
<table height="93%">
	<tr><td>
	<div id="divTitle" style="position:absolute; width:420px; height:20px; z-index:4; top: 40px;">
	<table BORDER="1" cellspacing="0" cellpadding="0" width="400px" bordercolor="DarkOrange" bordercolordark="DarkGray" bordercolorlight="Burlywood">
		<tr>
			<th bgcolor="Coral" align="center" width="60px" height="20px"><%=xMidashiNm1%></th>
			<th bgcolor="Coral" align="center" width="340px" height="20px"><%=xMidashiNm2%></th>
		</tr>
	</table>
	</div>
	</td></tr>
	
	<tr><td>
<%If Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPAD And Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPHONE Then%>
	<div id="divList" style="position:absolute; width:420px; height:180%; overflow: auto;z-index:2; top: 60px;">
<%Else%>
	<div id="divList" style="position:absolute; width:420px; height:180%; z-index:2; top: 60px;">
<%End If%>
		<table BORDER="1" cellspacing="0" cellpadding="0" width="400px" bordercolor="DarkOrange" bordercolordark="DarkGray" bordercolorlight="Burlywood">
<%
	xFlg = 0
	xColumnNm = ""
	for xIdx = 0 to agintWkDataLeftCnt - 1
		if CStr(agStrTourokutaishou) = "3" then
			if CStr(xFlg) <> CStr(agstrWkDataLeft(3,xIdx)) then
				xFlg = agstrWkDataLeft(3,xIdx)
				xColumnNm = ""
				select case Cstr(xFlg)
				case 1
					xColumnNm = "外食企業"
				case 2
					xColumnNm = "取引先企業"
				case 3
					xColumnNm = "メーカー"
				end select %>
				<tr>
					<td bgcolor="orange" align="left" colspan=3 height="20px">
						<%=xColumnNm%>
					</td>
				</tr>
<%			
			end if
		end if
		
		xData = ""
		'ﾒﾆｭｰの場合、ﾒﾆｭｰの説明文を入れる
		if CStr(agStrTourokutaishou) = "4" then
			xData = agstrWkDataLeft(7,xIdx)
			xData = replace(xData,"<font color=red>","")
			xData = replace(xData,"</font>","")
			xData = replace(xData,"<br>","")
		end if
%>
			<tr id="idLeft<%=xIdx%>">
				<td bgcolor="Moccasin" align="right" width="60px">
					<%=agstrWkDataLeft(0,xIdx)%>
				</td>
				<td bgcolor="Moccasin" width="310px" title="<%=xData%>">
					<%=agstrWkDataLeft(1,xIdx)%>
				</td>
				<td bgcolor="Moccasin" width="30px">
					<input type="button" name="btnSentaku" value="選択" 
					onclick="this.disabled=true;frmMeisai.hidTaishouKigyouCd.value=<%=agstrWkDataLeft(0,xIdx)%>;frmMeisai.hidTaishouKigyouKbn.value=<%=agstrWkDataLeft(2,xIdx)%>;
							frmMeisai.hidTaishouMenuId.value=<%=agstrWkDataLeft(0,xIdx)%>;frmMeisai.hidPhase.value=21;frmMeisai.submit();">
				</td>
			</tr>
<%
	next
%>
		</table>
	</div>
	</td></tr>
</table>
<%end if%>
</div>
<div id="divList" style="position:absolute; width:420px; height:95%; z-index:1; top: 25px; left: 460px;">
<table height="7%">
<tr width="420px" align="left">
	<td width="400px">
	<div id="divTop2" style="position:absolute; width:420px; height:20px; z-index:1; top: 18px;">
	＜＜投稿先＞＞&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
		<input type="button" value="全削除" name="btnSakujo" onclick="this.disabled=true;frmMeisai.hidPhase.value=10;frmMeisai.submit();">
	</div>
	</td>
</tr>
</table>
<table height="93%">
	<tr><td>
	<div id="divTitle2" style="position:absolute; width:420px; height:20px; z-index:3; top: 40px;">
	<table BORDER="1" cellspacing="0" cellpadding="0" width="400px" bordercolor="DarkOrange" bordercolordark="DarkGray" bordercolorlight="Burlywood">
		<tr>
			<th bgcolor="Coral" align="center" width="60px" height="20px"><%=xMidashiNm1%></th>
			<th bgcolor="Coral" align="center" width="340px" height="20px"><%=xMidashiNm2%></th>
		</tr>
	</table>
	</div>
	</td></tr>
		
	<tr><td>
	<div id="divList" style="position:absolute; width:420px; height:180%; overflow: auto;z-index:2; top: 60px;">
		<table BORDER="1" cellspacing="0" cellpadding="0" width=400px" bordercolor="DarkOrange" bordercolordark="DarkGray" bordercolorlight="Burlywood">
<%
	xFlg = 0
	xColumnNm = ""
	xDisplay = "none"
	for xIdx = 0 to agintWkDataRightCnt - 1
		if CStr(agStrTourokutaishou) = "3" then
			if CStr(xFlg) <> CStr(agstrWkDataRight(3,xIdx)) then
				xFlg = agstrWkDataRight(3,xIdx)
				xColumnNm = ""
				select case Cstr(xFlg)
				case 1
					xColumnNm = "外食企業"
				case 2
					xColumnNm = "取引先企業"
				case 3
					xColumnNm = "メーカー"
				end select %>
				<tr>
					<td bgcolor="orange" align="left" colspan=3 height="20px">
						<%=xColumnNm%>
					</td>
				</tr>
<%			
			end if
		end if
		
		xData = ""
		'ﾒﾆｭｰの場合、ﾒﾆｭｰの説明文を入れる
		if CStr(agStrTourokutaishou) = "4" then
			xData = agstrWkDataRight(4,xIdx)
			xData = replace(xData,"<font color=red>","")
			xData = replace(xData,"</font>","")
			xData = replace(xData,"<br>","")
		end if
%>
			<tr id="idRight<%=xIdx%>">
				<td bgcolor="Moccasin" align="right" width="60px">
					<%=agstrWkDataRight(1,xIdx)%>
				</td>
				<td bgcolor="Moccasin" width="295px" title="<%=xData%>">
					<%=agstrWkDataRight(2,xIdx)%>
				</td>
				<td bgcolor="Moccasin" width="30px">
					<input type="button" name="btnSakujo" value="削除" 
					onclick="this.disabled=true;frmMeisai.hidTaishouKigyouCd.value=<%=agstrWkDataRight(1,xIdx)%>;frmMeisai.hidTaishouKigyouKbn.value=<%=agstrWkDataRight(0,xIdx)%>;
							frmMeisai.hidTaishouMenuId.value=<%=agstrWkDataRight(1,xIdx)%>;frmMeisai.hidPhase.value=11;frmMeisai.submit();">
				</td>
			</tr>
<%
	next
%>
		</table>
		</div>
	</td></tr>
</table>
</div>
<%
case "5" 'ﾕｰｻﾞ選択◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
%>
<body>
<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
<div id="divList" style="position:absolute; width:890px; height:95%; z-index:1; top: 25px;">
<%if CStr(agstrPhase) <> "0" and CStr(agstrShokiFlg) = "0" then%>
<table height="7%">
<tr width="470px" align="left">
	<td width="450px">
	<div id="divTop" style="position:absolute; width:100%; height:20px; z-index:1; top: 18px;">
		＜＜検索対象一覧＞＞&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
		<input type="button" value="全選択" name="btnSentaku" onclick="this.disabled=true;frmMeisai.hidPhase.value=20;frmMeisai.submit();">
	</div>
	</td>
<tr>
</table>
<table height="93%">
	<tr><td>
	<div id="divTitle" style="position:absolute; width:470; height:20px; z-index:4; top: 40px;">
	<table BORDER="1" cellspacing="0" cellpadding="0" width="450px" bordercolor="DarkOrange" bordercolordark="DarkGray" bordercolorlight="Burlywood">
		<tr>
			<th bgcolor="Coral" align="center" width="155px" height="20px">企業名称</th>
			<th bgcolor="Coral" align="center" width="155px" height="20px">店舗名称</th>
			<th bgcolor="Coral" align="center" width="140px" height="20px">会員コード</th>
		</tr>
	</table>
	</div>
	</td></tr>
	
	<tr><td>
	<div id="divList" style="position:absolute; width:470px; height:180%; overflow: auto;z-index:2; top: 60px;">
		<table BORDER="1" cellspacing="0" cellpadding="0" width="450px" bordercolor="DarkOrange" bordercolordark="DarkGray" bordercolorlight="Burlywood">
<%
	for xIdx = 0 to agintWkDataLeftCnt - 1
%>
		<tr id="idLeft<%=xIdx%>">
			<td bgcolor="Moccasin" align="left" width="155px">
				<%=agstrWkDataLeft(2,xIdx)%>
			</td>
			<td bgcolor="Moccasin" align="left" width="155px">
				<%=cfSetSpace(agstrWkDataLeft(3,xIdx))%>
			</td>
			<td bgcolor="Moccasin" align="left" width="96px">
				<%=agstrWkDataLeft(0,xIdx)%>
			</td>
			<td bgcolor="Moccasin" width="40px">
				<input type="button" name="btnSentaku" value="選択" 
				onclick="this.disabled=true;frmMeisai.hidTaishouKigyouCd.value=<%=agstrWkDataLeft(5,xIdx)%>;frmMeisai.hidTaishouKigyouKbn.value=<%=agstrWkDataLeft(8,xIdx)%>;
				frmMeisai.hidTaishouTenpoCd.value=<%=agstrWkDataLeft(6,xIdx)%>;frmMeisai.hidTaishouUserId.value='<%=agstrWkDataLeft(0,xIdx)%>';
				frmMeisai.hidPhase.value=21;frmMeisai.submit();">
			</td>
		</tr>
<%
	next
%>
		</table>
	</div>
	</td></tr>
</table>
<%end if%>
</div>
<div id="divList" style="position:absolute; width:400px; height:95%; z-index:1; top: 25px; left: 490px;">
<table height="7%">
<tr width="400px" align="left">
	<td width="380px">
	<div id="divTop2" style="position:absolute; width:400px; height:20px; z-index:1; top: 18px;">
		＜＜投稿先＞＞&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="button" value="全削除" name="btnSakujo" onclick="this.disabled=true;frmMeisai.hidPhase.value=10;frmMeisai.submit();">
	</div>
	</td>
</tr>
</table>

<table height="93%">
	<tr><td>
	<div id="divTitle2" style="position:absolute; width:400px; height:20px; z-index:3; top: 40px;">
	<table BORDER="1" cellspacing="0" cellpadding="0" width="380px" bordercolor="DarkOrange" bordercolordark="DarkGray" bordercolorlight="Burlywood">
		<tr>
			<th bgcolor="Coral" align="center" width="80px" height="20px">
				会員コード
			</th>
			<th bgcolor="Coral" align="center" width="300px" height="20px">
				ユーザ名
			</th>
		</tr>
	</table>
	</div>
	</td></tr>
	
	<tr><td>
	<div id="divList2" style="position:absolute; width:400px; height:180%; overflow: auto;z-index:2; top: 60px;">
		<table BORDER="1" cellspacing="0" cellpadding="0" width="380px" bordercolor="DarkOrange" bordercolordark="DarkGray" bordercolorlight="Burlywood">
<%
	xFlg = 0
	xColumnNm = ""
	for xIdx = 0 to agintWkDataRightCnt - 1
%>
		<tr id="idRight<%=xIdx%>">
			<td bgcolor="Moccasin" align="right" width="80px">
				<%=agstrWkDataRight(0,xIdx)%>
			</td>
			<td bgcolor="Moccasin" width="267px">
				<%=cfSetSpace(agstrWkDataRight(1,xIdx))%>
			</td>
			<td bgcolor="Moccasin" width="30px">
				<input type="button" name="btnSentaku" value="削除" 
				onclick="this.disabled=true;frmMeisai.hidTaishouKigyouCd.value=<%=agstrWkDataRight(5,xIdx)%>;frmMeisai.hidTaishouTenpoCd.value=<%=agstrWkDataRight(6,xIdx)%>;frmMeisai.hidTaishouUserId.value='<%=agstrWkDataRight(0,xIdx)%>';
				frmMeisai.hidPhase.value=11;frmMeisai.submit();">
			</td>
		</tr>
<%
	next
%>
		</table>
		</div>
	</td></tr>
</table>
<%
end select
%>
	<!--hidden-->
	<input type="hidden" name="hidSessionId" value=<%=agStrSessionId%>>
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
	<input type="hidden" name="hidToukoutaishou" value=<%=agStrTourokutaishou%>>
	<input type="hidden" name="hidPhase" value=0>
	<input type="hidden" name="hidRiyouKbn" value=""> <%'利用者選択時%>
	<input type="hidden" name="hidKigyoKbn" value=""> <%'企業選択時%>
	<input type="hidden" name="hidMenuId" value="">   <%'ﾒﾆｭｰ選択時%>
	<input type="hidden" name="hidUserId" value="">   <%'ﾕｰｻﾞ選択時%>
	<input type="hidden" name="hidKigyoCd" value="">  <%'企業選択時/ﾕｰｻﾞ選択時%>
	<input type="hidden" name="hidTenpoCd" value="">  <%'ﾕｰｻﾞ選択時%>

	<!--検索条件引継ぎ用-->
	<input type="hidden" name="rdoAndOr" value=<%=Request("rdoAndOr")%>>
	<input type="hidden" name="txtKeyword" value="<%=Request("txtKeyword")%>">
	<input type="hidden" name="chkGaishoku" value=<%=Request("chkGaishoku")%>>
	<input type="hidden" name="chkTorihikisaki" value=<%=Request("chkTorihikisaki")%>>
	<input type="hidden" name="chkMaker" value=<%=Request("chkMaker")%>>
	<input type="hidden" name="chkKeyGaishoku" value=<%=Request("chkKeyGaishoku")%>>
	<input type="hidden" name="chkKeyTenpo" value=<%=Request("chkKeyTenpo")%>>
	<input type="hidden" name="chkKeyUser" value=<%=Request("chkKeyUser")%>>
	<input type="hidden" name="chkGaishokuHonbu" value=<%=Request("chkGaishokuHonbu")%>>
	<input type="hidden" name="chkGaishokuTenpo" value=<%=Request("chkGaishokuTenpo")%>>
	<input type="hidden" name="chkTorihikisakiEigyo" value=<%=Request("chkTorihikisakiEigyo")%>>
	
	<input type="hidden" name="hidTaishouKigyouCd" value=0>  <%'選択/削除対象企業CD%>
	<input type="hidden" name="hidTaishouKigyouKbn" value=0> <%'選択/削除対象企業区分%>
	<input type="hidden" name="hidTaishouTenpoCd" value=0>   <%'選択/削除対象企業区分%>
	<input type="hidden" name="hidTaishouUserId" value=0>    <%'選択/削除対象企業区分%>
	<input type="hidden" name="hidTaishouMenuId" value=0>    <%'選択/削除対象企業区分%>
	<input type="hidden" name="hidSetteiCnt" value=<%=agintWkDataRightCnt%>> <%'設定件数%>
	<input type="hidden" name="hidShokiFlg" value=<%=agstrShokiFlg%>> <%'初期ﾌﾗｸﾞ(1:未検索)%>
</form>
</body>
</html>
<%
End Sub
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
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//処理終了時処理
function afShoriEnd()
{
	<%select case CStr(agStrTourokutaishou)%>
	<%case "2" '利用者選択%>
		parent.opener.document.frmCheck.hidToukousakiRiyou.value=<%=agintKensu%>;
	<%case "3" '企業選択%>
		parent.opener.document.frmCheck.hidToukousakiKigyou.value=<%=agintKensu%>;
	<%case "4" 'ﾒﾆｭｰ選択%>
		parent.opener.document.frmCheck.hidToukousakiMenu.value=<%=agintKensu%>;
	<%case "5" 'ﾕｰｻﾞ選択%>
		parent.opener.document.frmCheck.hidToukousakiUser.value=<%=agintKensu%>;
	<%end select%>
	
	top.window.close();
}
//-->
</script>
<%
Dim apstrMsg

	select case apintError
	case 1
		apstrMsg = "設定完了"
	case 999
		apstrMsg = "データベース接続に失敗しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="../../ichiran.css">
	</head>
	<body onload="<%if apintError = 1 then%>afShoriEnd();<%end if%>">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
