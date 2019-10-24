<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  機能概要　　　: 新規投稿処理
'*  備考　　　　　: 
'*  更新履歴      : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>アップロード</title>
</head>

<%
Dim agStrSessionId          'セッションID
Dim agStrCreateDate         'システム日付
Dim agStrToukoutaishou      '投稿対象
Dim agstrToukousaki()		'投稿先選択配列
Dim agintToukousakiCnt		'投稿先選択配列数
Dim agstrToukousakiResult   '投稿先選択結果
Dim agstrUploadFile()		'ファイル情報配列
Dim agintUploadFileCnt		'ファイル情報数

	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	'Request変数セット
	agStrSessionId = Request("hidSessionId")
	agStrCreateDate = Request("hidCreateDate")
	agStrToukoutaishou = Request("selToukoutaishou")
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(kakunin.asp):データベース接続エラー " &  err.Description, "Error","pdl")
		call asErrorHTML(99)
		exit sub
	end if

	'ワークデータ取得
	if not afGetWKDataToukousaki() then exit sub
	if not afGetWKDataFileUpload() then exit sub

	select case CStr(Request("hidPhase"))
	case "2","4"
		'登録処理
		if not afInsert() then exit sub
		'登録完了画面表示
		call asErrorHTML(1)
		exit sub
	case "3","5"
		'更新処理
		if not afInsert() then exit sub
		'更新完了画面表示
		call asErrorHTML(2)
		exit sub
	end select
	
	'確認画面表示
	call asHTML()

End Sub
%>
<%
Function afGetWKDataToukousaki()
'************************************************************************
'*  関数名　　: Function afGetWKDataToukousaki() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetWKDataToukousaki = false

	'【SQL】
	select case CStr(agStrToukoutaishou) 
	case "2"
		xSql = "SELECT WM_ポータル投稿先.利用区分 FROM WM_ポータル投稿先 "
	case "3"
		xSql = "SELECT convert(varchar,WM_ポータル投稿先.企業CD) + ':'"
		xSql = xSql & " + CASE WHEN WM_ポータル投稿先.企業区分=3 THEN convert(varchar,M_企業.企業名称) ELSE "
		xSql = xSql & " (CASE WHEN WM_ポータル投稿先.企業区分=2 THEN convert(varchar,M_仕入先.仕入先名称) ELSE convert(varchar,M_メーカー.メーカー名称) END) END "
		xSql = xSql & "FROM WM_ポータル投稿先 "
		xSql = xSql & "LEFT JOIN M_企業 ON WM_ポータル投稿先.企業CD = M_企業.企業CD "
		xSql = xSql & "LEFT JOIN M_仕入先 ON WM_ポータル投稿先.企業CD = M_仕入先.仕入先CD "
		xSql = xSql & "LEFT JOIN M_メーカー ON WM_ポータル投稿先.企業CD = M_メーカー.ASPITメーカーCD "
	case "4"
		xSql = "SELECT convert(varchar,WM_ポータル投稿先.ﾒﾆｭｰ番号) + ':' + convert(varchar,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名) FROM WM_ポータル投稿先 "
		xSql = xSql & "LEFT JOIN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ ON WM_ポータル投稿先.ﾒﾆｭｰ番号 = M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 "
	case "5"
		xSql = "SELECT convert(varchar,WM_ポータル投稿先.企業CD) + ':' + convert(varchar,WM_ポータル投稿先.店舗CD) + ':'"
		xSql = xSql & "+ convert(varchar,CASE WHEN isnull(M_ユーザ.ユーザ名,'') = '' THEN isnull(M_ユーザ.企業名称,'') + ' ' + isnull(M_ユーザ.店舗名称,'') ELSE M_ユーザ.ユーザ名 END) "
		xSql = xSql & "FROM WM_ポータル投稿先 "
		xSql = xSql & "LEFT JOIN M_ユーザ ON WM_ポータル投稿先.ユーザID = M_ユーザ.ユーザID "
		xSql = xSql & "AND WM_ポータル投稿先.企業CD = M_ユーザ.企業CD "
		xSql = xSql & "AND WM_ポータル投稿先.店舗CD = M_ユーザ.店舗CD "
	case else
		xSql = "SELECT 利用区分 FROM WM_ポータル投稿先 "
	end select
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
	xSql = xSql & "AND 投稿対象区分=" & agStrToukoutaishou & " AND 確定ﾌﾗｸﾞ = 1 "
	select case CStr(agStrToukoutaishou) 
	case "2"
		xSql = xSql & "ORDER BY WM_ポータル投稿先.利用区分"
	case "3"
		xSql = xSql & "ORDER BY WM_ポータル投稿先.企業区分,WM_ポータル投稿先.企業CD"
	case "4"
		xSql = xSql & "ORDER BY WM_ポータル投稿先.ﾒﾆｭｰ番号 "	
	case "5"
		xSql = xSql & "ORDER BY WM_ポータル投稿先.企業CD,WM_ポータル投稿先.店舗CD"
	end select

	agstrToukousakiResult = cfMkArraySearchData(xSql,agintToukousakiCnt,agstrToukousaki,false)
	select case agstrToukousakiResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetWKDataToukousaki(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		exit function
	end select

	afGetWKDataToukousaki = true

End Function
%>
<%
Function afGetWKDataFileUpload()
'************************************************************************
'*  関数名　　: Function afGetWKDataFileUpload() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

	afGetWKDataFileUpload = false

	'【SQL】
	xSql = "SELECT ファイル名 "
	xSql = xSql & "FROM WM_ファイルアップロード "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"
	select case cfMkArraySearchData(xSql,agintUploadFileCnt,agstrUploadFile,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetWKUploadFileData(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agintUploadFileCnt = 0
	end select

	afGetWKDataFileUpload = true

End Function
%>
<%
Function afInsert()
'************************************************************************
'*  関数名　　: Function afInsert() 
'*  版数　　　: 001
'*  機能概要　: データ登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
Dim aplngRecCnt
Dim xDateFrom
Dim xDateTo
Dim xTemp()
Dim xKensu
Dim xToukouNo
Dim xHyouzijun
Dim xHyouzijunBefore
CONST CON_DOWNLOAD_MSG = "ダウンロードファイル追加のお知らせ"

on error resume next

	afInsert = false
	
	objConn.BeginTrans	'トランザクション開始
	
	xHyouzijunBefore = 999
	'◆◆◆ﾀﾞｳﾝﾛｰﾄﾞの登録・更新◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	if CStr(Request("hidPhase")) = "3" or CStr(Request("hidPhase")) = "5" then '更新時
	
		'【取得】修正前表示順
		xSql = "SELECT 表示順 FROM M_ﾀﾞｳﾝﾛｰﾄﾞ WHERE 投稿番号 = '" & Request("hidToukouNo") & "'" 
		select case cfMkArraySearchData(xSql,xKensu,xTemp,false)
		case SQL_NG
		'DBエラー時の処理
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			exit function
		case SQL_SUCCESS
			xHyouzijunBefore=xTemp(0,0)
		end select
		
		'【削除】M_ﾀﾞｳﾝﾛｰﾄﾞ
		xSql = "DELETE FROM M_ﾀﾞｳﾝﾛｰﾄﾞ WHERE 投稿番号 = '" & Request("hidToukouNo") & "'" 

		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if
		
		'【削除】M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 
		xSql = "DELETE FROM M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 WHERE 投稿番号 = '" & Request("hidToukouNo") & "'" 

		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if
		
		'【削除】M_ダウンロードファイル
		xSql = "DELETE FROM M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ WHERE 投稿番号 = '" & Request("hidToukouNo") & "'" 

		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if
		
	else '登録時

		'投稿番号取得
		xSql = "SELECT Right('000000' + Convert(Varchar, 最新番号 + 1), 6) "
		xSql = xSql & "FROM M_投稿用採番 WHERE ｺﾝﾃﾝﾂID = 'PDL' "
		select case cfMkArraySearchData(xSql,xKensu,xTemp,false)
		case SQL_NG
		'DBエラー時の処理
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			exit function
		case SQL_DATA_NONE
			call asErrorHTML(1)
			exit function
		case SQL_SUCCESS
			xToukouNo=xTemp(0,0)
		end select
		
		'【更新】M_投稿用採番
		xSql = "UPDATE M_投稿用採番 "
		xSql = xSql & "SET 最新番号 = '" & xToukouNo & "' "
		xSql = xSql & ",更新日付 = '" & cfSetDateTime() & "' "
		xSql = xSql & "WHERE ｺﾝﾃﾝﾂID = 'PDL' "
	
		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if
		
	end if

	'掲載開始日
	if CStr(Request("hidKeisaiKikanYFrom")) <> "" then
		xDateFrom = Request("hidKeisaiKikanYFrom") & "/" & Request("hidKeisaiKikanMFrom") & "/" & Request("hidKeisaiKikanDFrom")
	else
		xDateFrom = "0000/00/00"
	end if

	'掲載終了日
	if CStr(Request("hidKeisaiKikanYTo")) <> "" then
		xDateTo = Request("hidKeisaiKikanYTo") & "/" & Request("hidKeisaiKikanMTo") & "/" & Request("hidKeisaiKikanDTo")
	else
		xDateTo = "9999/99/99"
	end if
	
'表示順関連↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓
	'■■■ファイル区分の変更なし
	if CStr(Request("selFileKbn")) = CStr(Request("hidBeforeFileKbn")) then
		'【更新】M_ダウンロード（他データの表示順調整）
		'999を超えている場合、エラー
		xSql = "SELECT 表示順 "
		xSql = xSql & "FROM M_ﾀﾞｳﾝﾛｰﾄﾞ "
		xSql = xSql & "WHERE 表示順=999 "
		xSql = xSql & "AND ﾌｧｲﾙ区分 = " & Request("selFileKbn")
		select case cfMkArraySearchData(xSql,xKensu,xTemp,false)
		case SQL_NG
		'DBエラー時の処理
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			objConn.RollbackTrans 'ロールバック
			exit function
		case SQL_SUCCESS
			call asErrorHTML(3)
			objConn.RollbackTrans 'ロールバック
			exit function
		end select
	
		if CStr(Request("hidPhase")) = "3" or CStr(Request("hidPhase")) = "5" then '更新時
			'変更前値＜変更値
			if CInt(xHyouzijunBefore)<CInt(Request("hidHyouzijun")) then
				xSql = "UPDATE M_ﾀﾞｳﾝﾛｰﾄﾞ "
				xSql = xSql & "SET 表示順 = (表示順 - 1) "
				xSql = xSql & "WHERE 表示順 > " & xHyouzijunBefore & " "
				xSql = xSql & "  AND 表示順 <= " & Request("hidHyouzijun") & " "
				xSql = xSql & "  AND ﾌｧｲﾙ区分 = " & Request("selFileKbn")
				
				objConn.EXECUTE xSql,aplngRecCnt
			end if
			'変更前値＞変更値
			if CInt(xHyouzijunBefore)>CInt(Request("hidHyouzijun")) then
				xSql = "UPDATE M_ﾀﾞｳﾝﾛｰﾄﾞ "
				xSql = xSql & "SET 表示順 = (表示順 + 1) "
				xSql = xSql & "WHERE 表示順 < " & xHyouzijunBefore & " "
				xSql = xSql & "  AND 表示順 >= " & Request("hidHyouzijun") & " "
				xSql = xSql & "  AND ﾌｧｲﾙ区分 = " & Request("selFileKbn")
				
				objConn.EXECUTE xSql,aplngRecCnt
			end if
		else
			xSql = "UPDATE M_ﾀﾞｳﾝﾛｰﾄﾞ "
			xSql = xSql & "SET 表示順 = (表示順 + 1) "
			xSql = xSql & "WHERE 表示順 >= " & Request("hidHyouzijun") & " "
			xSql = xSql & "  AND ﾌｧｲﾙ区分 = " & Request("selFileKbn")
			
			objConn.EXECUTE xSql,aplngRecCnt
		end if
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if
			
		'表示順を取得（設定した表示順が最大値よりも大きい場合）
		xHyouzijun = Request("hidHyouzijun")
		if CInt(xHyouzijunBefore)<>CInt(Request("hidHyouzijun")) then
			xSql = "SELECT ISNULL(MAX(表示順),0) + 1 "
			xSql = xSql & "FROM M_ﾀﾞｳﾝﾛｰﾄﾞ "
			xSql = xSql & "WHERE ﾌｧｲﾙ区分 = " & Request("selFileKbn")
			select case cfMkArraySearchData(xSql,xKensu,xTemp,false)
			case SQL_NG
			'DBエラー時の処理
				call asErrorHTML(99)
				call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
				objConn.RollbackTrans 'ロールバック
				exit function
			case SQL_SUCCESS
				if CInt(xTemp(0,0)) < CInt(Request("hidHyouzijun")) then
					xHyouzijun=xTemp(0,0)
				end if
			end select
		end if
		
	'■■■ファイル区分の変更あり
	else
	'①旧区分の表示順調整
		'【更新】M_ダウンロード（他データの表示順調整）
		xSql = "UPDATE M_ﾀﾞｳﾝﾛｰﾄﾞ "
		xSql = xSql & "SET 表示順 = (表示順 - 1) "
		xSql = xSql & "WHERE 表示順 > " & xHyouzijunBefore & " "
		xSql = xSql & "AND ﾌｧｲﾙ区分 = " & Request("hidBeforeFileKbn")
	
		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afDeleteDownloadData(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if
	
	'②新区分の表示順調整
		'【更新】M_ダウンロード（他データの表示順調整）
		'999を超えている場合、エラー
		xSql = "SELECT 表示順 "
		xSql = xSql & "FROM M_ﾀﾞｳﾝﾛｰﾄﾞ "
		xSql = xSql & "WHERE 表示順=999 "
		xSql = xSql & "AND ﾌｧｲﾙ区分 = " & Request("selFileKbn")
		select case cfMkArraySearchData(xSql,xKensu,xTemp,false)
		case SQL_NG
		'DBエラー時の処理
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			objConn.RollbackTrans 'ロールバック
			exit function
		case SQL_SUCCESS
			call asErrorHTML(3)
			objConn.RollbackTrans 'ロールバック
			exit function
		end select
		
		xSql = "UPDATE M_ﾀﾞｳﾝﾛｰﾄﾞ "
		xSql = xSql & "SET 表示順 = (表示順 + 1) "
		xSql = xSql & "WHERE 表示順 >= " & Request("hidHyouzijun") & " "
		xSql = xSql & "  AND ﾌｧｲﾙ区分 = " & Request("selFileKbn")
			
		objConn.EXECUTE xSql,aplngRecCnt
		
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if
		
		'表示順を取得（設定した表示順が最大値よりも大きい場合）
		xHyouzijun = Request("hidHyouzijun")
		xSql = "SELECT ISNULL(MAX(表示順),0) + 1 "
		xSql = xSql & "FROM M_ﾀﾞｳﾝﾛｰﾄﾞ "
		xSql = xSql & "WHERE ﾌｧｲﾙ区分 = " & Request("selFileKbn")
		select case cfMkArraySearchData(xSql,xKensu,xTemp,false)
		case SQL_NG
		'DBエラー時の処理
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			objConn.RollbackTrans 'ロールバック
			exit function
		case SQL_SUCCESS
			if CInt(xTemp(0,0)) < CInt(Request("hidHyouzijun")) then
				xHyouzijun=xTemp(0,0)
			end if
		end select
		
	end if
'表示順関連↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑
	
	'【登録】M_ダウンロード
	xSql = "INSERT INTO M_ﾀﾞｳﾝﾛｰﾄﾞ ("
	xSql = xSql & "投稿番号,ﾌｧｲﾙ区分,表示順,項目名,掲載開始日,掲載終了日,投稿対象区分,概要"
	xSql = xSql & ",更新履歴,お知らせ投稿ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付"
	xSql = xSql & ") VALUES ( "
	if CStr(Request("hidPhase")) = "3" or CStr(Request("hidPhase")) = "5" then '更新時
		xSql = xSql & "'" & Request("hidToukouNo") & "'"
	else
		xSql = xSql & "'PDL" & xToukouNo & "'"
	end if
	xSql = xSql & "," & Request("selFileKbn") & "," & xHyouzijun & ",'" & Request("hidKoumokuNm") & "'"
	xSql = xSql & ",'" & xDateFrom & "','" & xDateTo  & "'"
	
	xSql = xSql & "," & agStrToukoutaishou & ",'" & Request("hidGaiyou") & "'"
	xSql = xSql & ",'" & Request("hidKousinrireki") & "'," & Request("hidToukou")
	xSql = xSql & ",'" & Session("LogonID") & "','" & cfSetDateTime() & "')"
	
	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if
		
	'【登録】M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先
	xSql = "INSERT INTO M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 ("
	xSql = xSql & "投稿番号,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID,更新ﾕｰｻﾞID,更新日付) "
	if CStr(Request("hidPhase")) = "3" or CStr(Request("hidPhase")) = "5" then '更新時
		xSql = xSql & "SELECT '" & Request("hidToukouNo") & "',利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID"
	else
		xSql = xSql & "SELECT 'PDL" & xToukouNo & "',利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID"
	end if
	xSql = xSql & ",'" & Session("LogonID") & "','" & cfSetDateTime() & "' "
	xSql = xSql & "FROM WM_ポータル投稿先 "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
	xSql = xSql & "AND 投稿対象区分=" & agStrToukoutaishou & " AND 確定ﾌﾗｸﾞ = 1 "
	
	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if

	'【登録】M_ダウンロードファイル
	xSql = "INSERT INTO M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ ("
	xSql = xSql & "投稿番号,ﾌｧｲﾙ名,ﾌｧｲﾙ,ﾕｰｻﾞID,更新日付) "
	if CStr(Request("hidPhase")) = "3" or CStr(Request("hidPhase")) = "5" then '更新時
		xSql = xSql & "SELECT '" & Request("hidToukouNo") & "',ﾌｧｲﾙ名,ﾌｧｲﾙ"
	else
		xSql = xSql & "SELECT 'PDL" & xToukouNo & "',ﾌｧｲﾙ名,ﾌｧｲﾙ"
	end if
	xSql = xSql & ",'" & Session("LogonID") & "','" & cfSetDateTime() & "' "
	xSql = xSql & "FROM WM_ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
	
	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if
	
	'◆◆◆お知らせの登録・更新◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	if CStr(Request("hidToukou")) = "1" then '●●●お知らせ投稿あり●●●
	
		'投稿番号取得
		xSql = "SELECT Right('000000' + Convert(Varchar, 最新番号 + 1), 6) "
		xSql = xSql & "FROM M_投稿用採番 WHERE ｺﾝﾃﾝﾂID = 'OSI' "
		select case cfMkArraySearchData(xSql,xKensu,xTemp,false)
		case SQL_NG
		'DBエラー時の処理
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","odl")
			objConn.RollbackTrans 'ロールバック
			exit function
		case SQL_DATA_NONE
			call asErrorHTML(1)
			objConn.RollbackTrans 'ロールバック
			exit function
		case SQL_SUCCESS
			xToukouNo=xTemp(0,0)
		end select
		
		'【更新】M_投稿用採番
		xSql = "UPDATE M_投稿用採番 "
		xSql = xSql & "SET 最新番号 = '" & xToukouNo & "' "
		xSql = xSql & ",更新日付 = '" & cfSetDateTime() & "' "
		xSql = xSql & "WHERE ｺﾝﾃﾝﾂID = 'OSI' "
	
		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if
		
		'掲載開始日/掲載終了日
		if CStr(Request("hidKeisaiKikanYFrom")) <> "" then
			xDateFrom = Request("hidKeisaiKikanYFrom") & "-" & Request("hidKeisaiKikanMFrom")
			xDateFrom = xDateFrom & "-" & Request("hidKeisaiKikanDFrom") & " 00:00:00.000"
			'From + 1月 - 1日
			xDateTo = DateAdd("d", -1, (DateAdd("m", 1, Request("hidKeisaiKikanYFrom") & "/" & Request("hidKeisaiKikanMFrom") & "/" & Request("hidKeisaiKikanDFrom"))))
			xDateTo = Left(xDateTo,4) & "-" & Mid(xDateTo,6,2) & "-" & Mid(xDateTo,9,2) & " 00:00:00.000"
		else
			xDateFrom = "0000-00-00 00:00:00.000"
			xDateTo = "9999-99-99 00:00:00.000"
		end if
	
		'【登録】MP_お知らせ
		xSql = "INSERT INTO MP_お知らせ ("
		xSql = xSql & "投稿番号,利用者区分,対象区分,企業CD,店舗CD,投稿者名称,掲載開始日,掲載終了日"
		xSql = xSql & ",ﾀｲﾄﾙ,ｻﾌﾞﾀｲﾄﾙ,内容,ｶﾃｺﾞﾘCD,投稿対象区分,ﾕｰｻﾞID,更新日付"
		xSql = xSql & ") VALUES ( "
		xSql = xSql & "'OSI" & xToukouNo & "'" & ",NULL,NULL "
		xSql = xSql & "," & Session("ComCD") & "," & Session("BrcCd")
		xSql = xSql & ",'" & Session("ComName") & "  " & Session("BrcName") & "'"
		xSql = xSql & ",'" & xDateFrom & "','" & xDateTo  & "'"
		xSql = xSql & ",'" & CON_DOWNLOAD_MSG & "','" & Request("hidGaiyou") & "','" & Request("hidKousinrireki") & "'"
		xSql = xSql & ",9," & agStrToukoutaishou
		xSql = xSql & ",'" & Session("LogonID") & "','" & cfSetDateTime() & "')"
	
		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if
	
		'【登録】M_お知らせ投稿先
		xSql = "INSERT INTO M_お知らせ投稿先 ("
		xSql = xSql & "投稿番号,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID,更新ﾕｰｻﾞID,更新日付) "
		xSql = xSql & "SELECT 'OSI" & xToukouNo & "',利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID"
		xSql = xSql & ",'" & Session("LogonID") & "','" & cfSetDateTime() & "' "
		xSql = xSql & "FROM WM_ポータル投稿先 "
		xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
		xSql = xSql & "AND 投稿対象区分=" & agStrToukoutaishou & " AND 確定ﾌﾗｸﾞ = 1 "
	
		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if

	end if 
	
	objConn.CommitTrans 'コミット
	
	afInsert = true

End Function
%>
<%
Sub asHTML()
'************************************************************************
'*  関数名　　: asHTML() 
'*  版数　　　: 001
'*  機能概要　: お知らせ情報表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xIdx
Dim xChecked
Dim xData

%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "アップロード" %>
	return true;
}
//-->
</script>

<body style="margin:0px;">
<!-- 処理ﾎﾞﾀﾝ -->
<table width="750px" cellspacing="0"><tr><td>
<table cellspacing="0" cellpadding="0" border="0" width="500px">
	<tr><td>
	<img Src="../image/header/all-kn.gif" WIDTH="776" HEIGHT="55">
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
	<table width="500px" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<form action="../../<%= PORTAL_TOP_URL%>" method="post" name="frmTop" target="_parent">
			<td width="5%">&nbsp;</td>
			<td width="15%" align="center">	
				<img Src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85" 
				onclick="if(afAskEnd()){frmTop.submit();}" style="cursor:pointer;">
			</td>
			<td width="80%">&nbsp;</td>
			</form>
		</tr>
	</table>
	</td></tr>
</table>

	<% call asHTMLSub() %>

<form action="upload.asp" method="post" id="frmKakunin" name="frmKakunin" target="_parent">
<table width="600px" cellspacing="1" border="0" align="center">
	<tr bgcolor="#ffe4b5" height="22px">
        <td width="120px" align="left">ファイル区分</td>
		<td width="480px">
			<%=Request("hidFileKbnNm")%>
		</td>
	</tr>
	<tr bgcolor="#fafad2" height="22px">
    <td width="120px" align="left">表示順</td>
	<td width="480px">
		<%=Request("txtHyouzijun")%>
	</td>
    </tr>    
 	<tr bgcolor="#ffe4b5" height="22px">
    <td width="120px" align="left">項目名</td>
   	<td width="480px">
 		<%=Request("txtKoumokuNm")%>
   	</td>
    </tr>
 	<tr bgcolor="#fafad2" height="22px">
    <td width="120px" align="left">添付ファイル</td>
 	<td width="480px">
 	<% for xIdx = 0 to agintUploadFileCnt - 1 %>
		<a href="javascript:frmDownLoad.hidFileNm.value='<%=agstrUploadFile(0,xIdx)%>';frmDownLoad.submit();">
		<%=agstrUploadFile(0,xIdx)%></a><br>
	<% next %>
 	</td>
    </tr>
 	<tr bgcolor="#ffe4b5" height="22px">
    <td width="120px" align="left">掲載開始日</td>
 	<td width="480px">
 		<%=Request("selKeisaiKikanYFrom")%>年<%=Request("selKeisaiKikanMFrom")%>月<%=Request("selKeisaiKikanDFrom")%>日
 	</td>
    </tr>
 	<tr bgcolor="#fafad2" height="22px">
    <td width="120px" align="left">掲載終了日</td>
 	<td width="480px">
		<% if CStr(Request("selKeisaiKikanYTo")) = "9999" then %>
			&nbsp;
		<% else %>
			<%=Request("selKeisaiKikanYTo")%>年<%=Request("selKeisaiKikanMTo")%>月<%=Request("selKeisaiKikanDTo")%>日
		<% end if %>
 	</td>
    </tr>
	<tr bgcolor="#ffe4b5" height="22px">
    <td width="120px" align="left">概要</td>
	<td width="480px">
 		<% 
 		Dim xGaiyou
 		xGaiyou=Replace(Request("txtGaiyou"),vbCrLf,"<br>")%>
 		<%=xGaiyou%>
	</td>
    </tr> 
	<tr bgcolor="#fafad2" height="22px">
    <td width="120px" align="left">更新履歴</td>
	<td width="480px">
		<textarea name="txtKousinrireki" rows="7" align="left" wrap="soft" style="WIDTH: 500px" readonly><%=Request("txtKousinrireki")%>
		</textarea>
	</td>
    </tr> 
 	<tr bgcolor="#ffe4b5" height="22px">
     <td width="120px" align="left">投稿対象</td>
 	<td width="480px">
 	<% select case CStr(agStrToukoutaishou) %>
 	<% case "1" %>
 		全利用者
 	<% case "2" %>
 		利用区分選択投稿
 	<% case "3" %>
 		企業選択投稿
 	<% case "4" %>
 		メニュー選択投稿
 	<% case "5" %>
 		ユーザ選択投稿
 	<% end select %>
 	</td>
     </tr>

 <% if CInt(agintToukousakiCnt) <> 0 then %>
 	<tr height="22px">
     <td width="120px" align="left">&nbsp;</td>
 	<td width="480px" bgcolor="#fafad2">
 		<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
 			<tr>
 				<td>
 					<select name="selColumn" style="WIDTH: 500px" multiple size="3">,
 					<%	for xIdx=0 to agintToukousakiCnt-1 %>
 							<% if CStr(agStrToukoutaishou) = "2" then
 									select case CStr(agstrToukousaki(0,xIdx))
 									case "1"
 										xData = agstrToukousaki(0,xIdx) & ":ASPIT管理者"
 									case "2"
 										xData = agstrToukousaki(0,xIdx) & ":取引先"
 									case "3"
 										xData = agstrToukousaki(0,xIdx) & ":外食企業本部"
 									case "4"
 										xData = agstrToukousaki(0,xIdx) & ":外食企業本部・店舗"
 									case "6"
 										xData = agstrToukousaki(0,xIdx) & ":メーカー"
 									end select
 							   else
 									xData = agstrToukousaki(0,xIdx)
 							   end if%>
 						<option value="<% = agstrToukousaki(0,xIdx)%>"><% = xData%></option>
 					<%	next%>
 					</select>
 				</td>
 			</tr>
 		</table>
 	</td>
     </tr>
<% end if %>

<% if CStr(Request("hidToukou"))="1" then
 		xChecked="checked"
   end if%>
 	<tr height="22px">
    <td width="120px" align="left">&nbsp;</td>
 	<td width="480px">
 		<input type="checkbox" name="chkToukou" value="<%=Request("hidToukou")%>" <%=xChecked%> disabled>アスピットからのお知らせに投稿する
 	</td>
    </tr>
    <input type="hidden" name="hidSessionId" value="<%=agStrSessionId%>">           <%'SESSIONID%>
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">         <%'作成日時%>
	<input type="hidden" name="hidPhase" value="<%=Request("hidPhase")%>">          <%'フェーズ%>
	<input type="hidden" name="selToukoutaishou" value="<%=agStrToukoutaishou%>">   <%'投稿対象%>
	<input type="hidden" name="selFileKbn" value="<%=Request("selFileKbn")%>">      <%'ファイル区分%>
	<input type="hidden" name="hidBeforeFileKbn" value="<%=Request("hidBeforeFileKbn")%>"><%'ファイル区分(変更前)%>
	<input type="hidden" name="hidHyouzijun" value="<%=Request("txtHyouzijun")%>">  <%'表示順%>
	<input type="hidden" name="hidKoumokuNm" value="<%=Request("txtKoumokuNm")%>">  <%'項目名%>
	<input type="hidden" name="hidKeisaiKikanYFrom" value="<%=Request("selKeisaiKikanYFrom")%>">  <%'掲載開始日%>
	<input type="hidden" name="hidKeisaiKikanMFrom" value="<%=Request("selKeisaiKikanMFrom")%>">
	<input type="hidden" name="hidKeisaiKikanDFrom" value="<%=Request("selKeisaiKikanDFrom")%>">
	<input type="hidden" name="hidKeisaiKikanYTo" value="<%=Request("selKeisaiKikanYTo")%>">      <%'掲載終了日%>
	<input type="hidden" name="hidKeisaiKikanMTo" value="<%=Request("selKeisaiKikanMTo")%>">
	<input type="hidden" name="hidKeisaiKikanDTo" value="<%=Request("selKeisaiKikanDTo")%>">
	<input type="hidden" name="hidGaiyou" value="<%=Request("txtGaiyou")%>">        <%'概要%>
	<input type="hidden" name="hidKousinrireki" value="<%=Request("txtKousinrireki")%>"><%'更新履歴%>
	<input type="hidden" name="hidToukou" value="<%=Request("hidToukou")%>">        <%'ASPITお知らせ投稿フラグ%>
	<input type="hidden" name="hidToukouNo" value="<%=Request("hidToukouNo")%>">    <%'投稿番号%>
	<input type="hidden" name="hidFileKbnNm" value="<%=Request("hidFileKbnNm")%>">  <%'ファイル区分名%>
	<input type="hidden" name="hidHoziJouken" value="<%=Replace(Request("hidHoziJouken"),"%","％")%>">
	<!--遷移からの戻り時、検索条件項目にセットする値↓-->
	<input type="hidden" name="hidHoziFileKbn" value="<%=Request("hidHoziFileKbn")%>">
	<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
	<input type="hidden" name="hidHoziKeywordKoumoku" value="<%=Request("hidHoziKeywordKoumoku")%>">
	<input type="hidden" name="hidHoziKeywordGaiyou" value="<%=Request("hidHoziKeywordGaiyou")%>">
	<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
	<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
	<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
	<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
	<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
	<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
	<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
	<input type="hidden" name="hidHoziNew" value="<%=Request("hidHoziNew")%>">
	<input type="hidden" name="hidHoziTaishou" value="<%=Request("hidHoziTaishou")%>">
	<input type="hidden" name="hidSentaku" value="<%=Request("hidSentaku")%>">
	<!--遷移からの戻り時、検索条件項目にセットする値↑-->
</table>
</form>
<%'ファイルダウンロード用FORM%>
<form action="filedownload.asp" method="POST" name="frmDownLoad" target="_self" onsubmit="return false">
	<input type="hidden" name="hidSessionId" value="<%=agStrSessionId%>">         <%'SESSIONID%>
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">       <%'作成日時%>
	<input type="hidden" name="hidToukouNo" value="<%=Request("hidToukouNo")%>">  <%'投稿番号%>
	<input type="hidden" name="hidGamenFlg" value=1>                              <%'確認画面%>
	<input type="hidden" name="hidFileNm">                                        <%'ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ名%>
</form>
<!-- 処理ﾎﾞﾀﾝ -->
	<% call asHTMLSub() %>
</td></tr></table>
</body>
</html>
<%
End Sub
%>
<%
Sub asHTMLSub()
'************************************************************************
'*  関数名　　: asHTMLSub() 
'*  版数　　　: 001
'*  機能概要　: 遷移ボタン情報表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
%>
<br>
<table width="500px" border="0" cellspacing="0" cellpadding="0" align="center"> 
	<tr>
		<td align="right" width="47%">
            <img Src="../Image/button/kakiko.gif" name="Send" value="書き込む" alt="書き込む"
            onclick="frmKakunin.action='kakunin.asp';<%if CStr(Request("hidPhase"))="1" then%>frmKakunin.hidPhase.value=3;<%else%>frmKakunin.hidPhase.value=2;<%end if%>frmKakunin.submit();" WIDTH="85" HEIGHT="27" style="cursor:pointer;">
		</td>
		<td width="6%"></td>
		<td align="left" width="47%">				
            <img Src="../Image/button/modoru.gif" name="Return" value="戻る"  WIDTH="85" HEIGHT="27" style="cursor:pointer;" alt="戻る"
            onclick="<%if CStr(Request("hidPhase"))="1" then%>frmKakunin.hidPhase.value=5;<%else%>frmKakunin.hidPhase.value=4;<%end if%>frmKakunin.submit();">
		</td>
	</tr>
</table>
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
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim apstrMsg

	select case apintError
	case 1
		apstrMsg = "アップロードが正常に完了しました"
	case 2
		apstrMsg = "アップロードが正常に完了しました"
	case 3
		apstrMsg = "アップロード可能な項目数を超えています。"
	case 999
		apstrMsg = "データベース接続に失敗しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<body style="margin:0px;">
	<table width="750px" cellspacing="0" cellpadding="0" border="0"><tr><td>
		<table cellspacing="0" cellpadding="0" border="0" width="500px">
			<tr><td>
			<img Src="../image/header/all-kn.gif" WIDTH="776" HEIGHT="55">
			</td></tr>
			<tr><td width="100%">&nbsp;</td></tr>
			<tr><td>
			<table width="500px" border="0" cellspacing="0" cellpadding="0"> 
				<tr>
					<td width="10px">&nbsp;</td>
					<form action="../../<%= PORTAL_TOP_URL%>" method="post" name="frmTop" target="_parent">
					<td width="490px" align="left">	
						<img Src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85" onclick="frmTop.submit();" style="cursor:pointer;">
					</td>
					</form>
				</tr>
			</table>
			</td></tr>
		</table>
		</td></tr>
		<tr><td>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		<tr><td>&nbsp;</td></tr>
		<tr>
			<form action="default.asp" method="post" name="frmBack2" target="_parent">
			<td align="center">				
				<img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="frmBack2.submit();" WIDTH="85" HEIGHT="27" style="cursor:pointer;" alt="一覧へ">
			</td>
			<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
			<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
			<input type="hidden" name="hidHoziJouken" value="<%=Replace(Request("hidHoziJouken"),"%","％")%>">
			<!--遷移からの戻り時、検索条件項目にセットする値↓-->
			<input type="hidden" name="hidHoziFileKbn" value="<%=Request("hidHoziFileKbn")%>">
			<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
			<input type="hidden" name="hidHoziKeywordKoumoku" value="<%=Request("hidHoziKeywordKoumoku")%>">
			<input type="hidden" name="hidHoziKeywordGaiyou" value="<%=Request("hidHoziKeywordGaiyou")%>">
			<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
			<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
			<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
			<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
			<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
			<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
			<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
			<input type="hidden" name="hidHoziNew" value="<%=Request("hidHoziNew")%>">
			<input type="hidden" name="hidHoziTaishou" value="<%=Request("hidHoziTaishou")%>">
			<input type="hidden" name="hidSentaku" value="<%=Request("hidSentaku")%>">
			<!--遷移からの戻り時、検索条件項目にセットする値↑-->

			</form>
		</tr>
		</table>
		</td></tr>
	</body>
	
	</html>
	<% 

End sub
%>
