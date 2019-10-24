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
'*  版数　　　　　: 001
'*  機能概要　　　: 新規投稿処理
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
'*  更新履歴      : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>ＡＳＰＩＴからのお知らせ</title>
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
Dim agstrImageFlg           '画像ファイルフラグ(1:画像ファイル)
Dim agstrPdfFlg             'PDFファイルフラグ(1:PDFファイル)
Dim agStrAddressSql         'ｱﾄﾞﾚｽ取得SQL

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
		call csOutputLogTxt(err.number, "asMain(kakunin.asp):データベース接続エラー " &  err.Description, "Error","inf")
		call asErrorHTML(99)
		exit sub
	end if

	'ワークデータ取得
	if not afGetWKDataToukousaki() then exit sub
	
	if Trim(CStr(Request("hidFileRealOld"))) = "" then '新ファイル形式の場合
		if not afGetWKDataFileUpload() then exit sub
	end if

	select case CStr(Request("hidPhase"))
	case "2","4"
		'メール送信処理
		if CStr(Request("hidSoushin")) = "1" then
			if not afMailSend() then exit sub
		end if
		'登録処理
		if not afInsert() then exit sub
		'登録完了画面表示
		call asErrorHTML(1)
		exit sub
	case "3","5"
		'メール送信処理
		if CStr(Request("hidSoushin")) = "1" then
			if not afMailSend() then exit sub
		end if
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
'*  更新履歴　: 2009/09/04 Rev 9.8.27 新規作成  by M.Iiduka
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
	xSql = xSql & "AND 投稿対象区分=" & agStrToukoutaishou & "AND 確定ﾌﾗｸﾞ = 1 "
	select case CStr(agStrToukoutaishou) 
	case 2
		xSql = xSql & "ORDER BY WM_ポータル投稿先.利用区分"
	case 3
		xSql = xSql & "ORDER BY WM_ポータル投稿先.企業区分,WM_ポータル投稿先.企業CD"
	case 4
		xSql = xSql & "ORDER BY WM_ポータル投稿先.ﾒﾆｭｰ番号 "	
	case 5
		xSql = xSql & "ORDER BY WM_ポータル投稿先.企業CD,WM_ポータル投稿先.店舗CD"
	end select

	agstrToukousakiResult = cfMkArraySearchData(xSql,agintToukousakiCnt,agstrToukousaki,false)
	select case agstrToukousakiResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetWKDataToukousaki(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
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
Function afMailSend()
'************************************************************************
'*  関数名　　: Function afMailSend() 
'*  版数　　　: 001
'*  機能概要　: メール送信処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/18 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xTemp()
Dim xTemp2()
Dim xCount
Dim xCount2

	afMailSend = false

	agStrAddressSql = ""
	'①送信対象ｱﾄﾞﾚｽを取得□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
	select case CStr(agStrToukoutaishou) 
	case "1" '全利用者
		'◆◆◆ｱﾄﾞﾚｽ取得SQL
		agStrAddressSql = "SELECT ﾒｰﾙｱﾄﾞﾚｽ FROM ("
		agStrAddressSql = agStrAddressSql & "SELECT ﾒｰﾙｱﾄﾞﾚｽ FROM M_緊急連絡先_企業 WHERE isnull(ﾒｰﾙｱﾄﾞﾚｽ,'') <> '' "
		agStrAddressSql = agStrAddressSql & "UNION "
		agStrAddressSql = agStrAddressSql & "SELECT Eﾒｰﾙｱﾄﾞﾚｽ1 ﾒｰﾙｱﾄﾞﾚｽ FROM M_緊急連絡先_取引先 WHERE isnull(Eﾒｰﾙｱﾄﾞﾚｽ1,'') <> '' "
		agStrAddressSql = agStrAddressSql & "UNION "
		agStrAddressSql = agStrAddressSql & "SELECT Eﾒｰﾙｱﾄﾞﾚｽ2 ﾒｰﾙｱﾄﾞﾚｽ FROM M_緊急連絡先_取引先 WHERE isnull(Eﾒｰﾙｱﾄﾞﾚｽ2,'') <> '' "	
		agStrAddressSql = agStrAddressSql & ") M_ｱﾄﾞﾚｽ GROUP BY ﾒｰﾙｱﾄﾞﾚｽ "
	case "2" '利用区分選択投稿
		'企業が対象となっているか？
		xSql = "SELECT 投稿対象区分 FROM WM_ポータル投稿先 WHERE 投稿対象区分 = 2 AND 利用区分 IN (3,4) "
		xSql = xSql & "AND SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
		select case cfMkArraySearchData(xSql,xCount,xTemp,false)
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afMailSend(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
			call asErrorHTML(99)
			exit function
		end select
		'仕入先が対象となっているか？
		xSql = "SELECT 投稿対象区分 FROM WM_ポータル投稿先 WHERE 投稿対象区分 = 2 AND 利用区分 = 2 "
		xSql = xSql & "AND SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
		select case cfMkArraySearchData(xSql,xCount2,xTemp2,false)
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afMailSend(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
			call asErrorHTML(99)
			exit function
		end select
		
		'企業・仕入先対象
		if xCount > 0 and xCount2 > 0 then
			'◆◆◆ｱﾄﾞﾚｽ取得SQL
			agStrAddressSql = "SELECT ﾒｰﾙｱﾄﾞﾚｽ FROM ("
			agStrAddressSql = agStrAddressSql & "SELECT ﾒｰﾙｱﾄﾞﾚｽ FROM M_緊急連絡先_企業 WHERE isnull(ﾒｰﾙｱﾄﾞﾚｽ,'') <> '' "
			agStrAddressSql = agStrAddressSql & "UNION "
			agStrAddressSql = agStrAddressSql & "SELECT Eﾒｰﾙｱﾄﾞﾚｽ1 ﾒｰﾙｱﾄﾞﾚｽ FROM M_緊急連絡先_取引先 WHERE isnull(Eﾒｰﾙｱﾄﾞﾚｽ1,'') <> '' "
			agStrAddressSql = agStrAddressSql & "UNION "
			agStrAddressSql = agStrAddressSql & "SELECT Eﾒｰﾙｱﾄﾞﾚｽ2 ﾒｰﾙｱﾄﾞﾚｽ FROM M_緊急連絡先_取引先 WHERE isnull(Eﾒｰﾙｱﾄﾞﾚｽ2,'') <> '' "	
			agStrAddressSql = agStrAddressSql & ") M_ｱﾄﾞﾚｽ GROUP BY ﾒｰﾙｱﾄﾞﾚｽ "
		end if
		'企業対象
		if xCount > 0 and xCount2 = 0 then
			'◆◆◆ｱﾄﾞﾚｽ取得SQL
			agStrAddressSql = "SELECT ﾒｰﾙｱﾄﾞﾚｽ FROM M_緊急連絡先_企業 WHERE isnull(ﾒｰﾙｱﾄﾞﾚｽ,'') <> '' GROUP BY ﾒｰﾙｱﾄﾞﾚｽ "
		end if
		'仕入先対象
		if xCount = 0 and xCount2 > 0 then
			'◆◆◆ｱﾄﾞﾚｽ取得SQL
			agStrAddressSql = "SELECT ﾒｰﾙｱﾄﾞﾚｽ FROM ("
			agStrAddressSql = agStrAddressSql & "SELECT Eﾒｰﾙｱﾄﾞﾚｽ1 ﾒｰﾙｱﾄﾞﾚｽ FROM M_緊急連絡先_取引先 WHERE isnull(Eﾒｰﾙｱﾄﾞﾚｽ1,'') <> '' "
			agStrAddressSql = agStrAddressSql & "UNION "
			agStrAddressSql = agStrAddressSql & "SELECT Eﾒｰﾙｱﾄﾞﾚｽ2 ﾒｰﾙｱﾄﾞﾚｽ FROM M_緊急連絡先_取引先 WHERE isnull(Eﾒｰﾙｱﾄﾞﾚｽ2,'') <> '' "	
			agStrAddressSql = agStrAddressSql & ") M_ｱﾄﾞﾚｽ GROUP BY ﾒｰﾙｱﾄﾞﾚｽ "
		end if
	case else
		afMailSend = true
		exit function
	end select
	
	
	'②送信ﾒｰﾙ内容をWKに登録□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
on error resume next

	objConn.BeginTrans	'トランザクション開始
	
	'【SQL】
	xSql = "DELETE FROM WM_緊急連絡先_ﾒｰﾙ "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
	
	objConn.EXECUTE xSql	

	'HTML作成
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afMailSend(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
       objConn.RollbackTrans 'ロールバック
		exit function
	end if
	
	'１行目　タイトル
	xSql = "INSERT INTO WM_緊急連絡先_ﾒｰﾙ (SESSIONID,作成日時,行番号,ﾒｯｾｰｼﾞ) "
	xSql = xSql & "VALUES('" & agStrSessionId & "','" & agStrCreateDate & "',0,'" & Request("hidTitle") & "') "
	
	objConn.EXECUTE xSql

	'HTML作成
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afMailSend(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
       objConn.RollbackTrans 'ロールバック
		exit function
	end if
	
	'２行目　内容
	xSql = "INSERT INTO WM_緊急連絡先_ﾒｰﾙ (SESSIONID,作成日時,行番号,ﾒｯｾｰｼﾞ) "
	xSql = xSql & "VALUES('" & agStrSessionId & "','" & agStrCreateDate & "',99999,'" & Request("hidNaiyou") & "') "
	
	objConn.EXECUTE xSql
	
	'HTML作成
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afMailSend(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
       objConn.RollbackTrans 'ロールバック
		exit function
	end if

	objConn.CommitTrans 'コミット

	afMailSend = true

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
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xFileNm
Dim xIdx

	afGetWKDataFileUpload = false

	'【SQL】
	xSql = "SELECT ファイル名 "
	xSql = xSql & "FROM WM_ファイルアップロード "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "'"
	select case cfMkArraySearchData(xSql,agintUploadFileCnt,agstrUploadFile,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetWKUploadFileData(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agintUploadFileCnt = 0
	case SQL_SUCCESS
		for xIdx = 0 to Len(agstrUploadFile(0,0)) - 1 
			if CStr(mid(agstrUploadFile(0,0),Len(agstrUploadFile(0,0))-xIdx,1))="." then
				exit for
			end if
			xFileNm = mid(agstrUploadFile(0,0),Len(agstrUploadFile(0,0))-xIdx,1) & xFileNm
		next
		agstrImageFlg = 0
		agstrPdfFlg = 0
		for xIdx = 0 to UBound(agarrPouUpFileExtentionsImage)
			if LCase(agarrPouUpFileExtentionsImage(xIdx))=LCase(xFileNm) then 
				agstrImageFlg = 1 '画像ファイル
				exit for
			end if
		next
		for xIdx = 0 to UBound(agarrPouUpFileExtentionsPdf)
			if LCase(agarrPouUpFileExtentionsPdf(xIdx))=LCase(xFileNm) then 
				agstrPdfFlg = 1 'PDFファイル
				exit for
			end if
		next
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
'*  更新履歴　: 2009/09/07 Rev 9.9.7 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
Dim apstrRiyouKbn
Dim aplngRecCnt
Dim xDateFrom
Dim xDateTo
Dim xTemp()
Dim xKensu
Dim xToukouNo

on error resume next

	afInsert = false
	
	objConn.BeginTrans	'トランザクション開始
	
	if CStr(Request("hidPhase")) = "3" or CStr(Request("hidPhase")) = "5" then '更新時
	
		'【削除】MP_お知らせ
		xSql = "DELETE FROM MP_お知らせ WHERE 投稿番号 = '" & Request("hidToukouNo") & "'" 

		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if
		
		'【削除】M_お知らせ投稿先
		xSql = "DELETE FROM M_お知らせ投稿先 WHERE 投稿番号 = '" & Request("hidToukouNo") & "'" 

		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if
		
		'【削除】M_お知らせ表示済ﾕｰｻﾞ
		xSql = "DELETE FROM M_お知らせ表示済ﾕｰｻﾞ WHERE 投稿番号 = '" & Request("hidToukouNo") & "'" 

		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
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
		xSql = xSql & "FROM M_投稿用採番 WHERE ｺﾝﾃﾝﾂID = 'OSI' "
		select case cfMkArraySearchData(xSql,xKensu,xTemp,false)
		case SQL_NG
		'DBエラー時の処理
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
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
		xSql = xSql & "WHERE ｺﾝﾃﾝﾂID = 'OSI' "
		
		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if
		
	end if

	'掲載開始日
	if CStr(Request("hidToukouKikanYFrom")) <> "" then
		xDateFrom = Request("hidToukouKikanYFrom") & "-" & Request("hidToukouKikanMFrom")
		xDateFrom = xDateFrom & "-" & Request("hidToukouKikanDFrom") & " 00:00:00.000"
	else
		xDateFrom = "0000-00-00 00:00:00.000"
	end if

	'掲載終了日
	if CStr(Request("hidToukouKikanYTo")) <> "" then
		xDateTo = Request("hidToukouKikanYTo") & "-" & Request("hidToukouKikanMTo")
		xDateTo = xDateTo & "-" & Request("hidToukouKikanDTo") & " 00:00:00.000"
	else
		xDateTo = "9999-99-99 00:00:00.000"
	end if	
	
	'【登録】MP_お知らせ
	xSql = "INSERT INTO MP_お知らせ ("
	xSql = xSql & "投稿番号,利用者区分,対象区分,企業CD,店舗CD,投稿者名称,掲載開始日,掲載終了日"
	xSql = xSql & ",ﾀｲﾄﾙ,ｻﾌﾞﾀｲﾄﾙ,内容,ﾒｰﾙｱﾄﾞﾚｽ,ｶﾃｺﾞﾘCD,重要ﾌﾗｸﾞ,ﾎﾟｯﾌﾟｱｯﾌﾟﾌﾗｸﾞ,ﾒｰﾙ送信ﾌﾗｸﾞ,投稿対象区分"
	if CStr(Request("hidFileRealOld")) <> "" then '旧ファイル形式の場合
		xSql = xSql & ",ファイル名1,ファイル名1K"
	end if
	xSql = xSql & ",ﾕｰｻﾞID,更新日付) VALUES ( "
	if CStr(Request("hidPhase")) = "3" or CStr(Request("hidPhase")) = "5" then '更新時
		xSql = xSql & "'" & Request("hidToukouNo") & "'" & ",NULL,NULL "
	else
		xSql = xSql & "'OSI" & xToukouNo & "'" & ",NULL,NULL "
	end if
	xSql = xSql & "," & Session("ComCD") & "," & Session("BrcCd")
	xSql = xSql & ",'" & Session("ComName") & "  " & Session("BrcName") & "'"
	xSql = xSql & ",'" & xDateFrom & "','" & xDateTo  & "'"
	xSql = xSql & ",'" & Request("hidTitle") & "','" & Request("hidGaiyou") & "','" & Request("hidNaiyou") & "'"
	xSql = xSql & ",'" & Request("hidEMail") & "'," & Request("hidCategoryCd") & "," & Request("hidJuyo")
	xSql = xSql & "," & Request("hidPopupDisp") & "," & Request("hidSoushin") & "," & agStrToukoutaishou
	if CStr(Request("hidFileRealOld")) <> "" then '旧ファイル形式の場合
		xSql = xSql & ",'" & Request("hidFileRealOld") & "','" & Request("hidFileNmOld") & "'"
	end if
	xSql = xSql & ",'" & Session("LogonID") & "','" & cfSetDateTime() & "')"
	
	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if
	
	if CStr(Request("hidFileRealOld")) = "" then '新ファイル形式の場合
		'【更新】MP_お知らせ（ファイルデータ）
		xSql = "UPDATE MP_お知らせ SET "
		xSql = xSql & " ファイル名1K = WM.ファイル名 "
		xSql = xSql & ",添付ファイル = WM.ファイル "
		xSql = xSql & "FROM (SELECT ファイル名,ファイル FROM WM_ファイルアップロード "
		xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "') WM "
		if CStr(Request("hidPhase")) = "3" or CStr(Request("hidPhase")) = "5" then '更新時
			xSql = xSql & "WHERE 投稿番号 = '" & Request("hidToukouNo") & "'"
		else
			xSql = xSql & "WHERE 投稿番号 = 'OSI" & xToukouNo & "'"
		end if
	
		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		end if	
	end if
	
	'【登録】M_お知らせ投稿先
	xSql = "INSERT INTO M_お知らせ投稿先 ("
	xSql = xSql & "投稿番号,利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID,更新ﾕｰｻﾞID,更新日付) "
	if CStr(Request("hidPhase")) = "3" or CStr(Request("hidPhase")) = "5" then '更新時
		xSql = xSql & "SELECT '" & Request("hidToukouNo") & "',利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID"
	else
		xSql = xSql & "SELECT 'OSI" & xToukouNo & "',利用区分,企業区分,企業CD,店舗CD,ﾒﾆｭｰ番号,ﾕｰｻﾞID"
	end if
	xSql = xSql & ",'" & Session("LogonID") & "','" & cfSetDateTime() & "' "
	xSql = xSql & "FROM WM_ポータル投稿先 "
	xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "' "
	xSql = xSql & "AND 投稿対象区分=" & agStrToukoutaishou  & " AND 確定ﾌﾗｸﾞ = 1 "
	
	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if

	'【登録】L_ﾒｰﾙF
	if CStr(Request("hidSoushin")) = "1" and CStr(agStrAddressSql)<>"" then
	
		xSql = "INSERT INTO L_ﾒｰﾙF (ProgramId,ﾒｰﾙｱﾄﾞﾚｽ,行番号,ﾒｯｾｰｼﾞ) "
		xSql = xSql & "SELECT 'inf',WK_ｱﾄﾞﾚｽ.ﾒｰﾙｱﾄﾞﾚｽ,WM_緊急.行番号,WM_緊急.ﾒｯｾｰｼﾞ "
		xSql = xSql & "FROM (" & agStrAddressSql & ") WK_ｱﾄﾞﾚｽ, "
		xSql = xSql & "(SELECT * FROM WM_緊急連絡先_ﾒｰﾙ "	
		xSql = xSql & "WHERE SESSIONID='" & agStrSessionId & "' AND 作成日時 = '" & agStrCreateDate & "') WM_緊急 "
		xSql = xSql & "ORDER BY WK_ｱﾄﾞﾚｽ.ﾒｰﾙｱﾄﾞﾚｽ,WM_緊急.行番号"

		objConn.EXECUTE xSql,aplngRecCnt
	
		if err<>0 then
		'エラー
			call csOutputLogTxt(err.number, "afInsert(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
			call asErrorHTML(99)
			objConn.RollbackTrans 'ロールバック
			exit function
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
'*  更新履歴　: 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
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
	<% csAskEnd "ASPITからのお知らせ" %>
	return true;
}
var subWin;
//詳細画面ﾎﾟｯﾌﾟｱｯﾌﾟ
function afjDetailPopUp(){	
	if (frmDownLoad.hidImageFlg.value=='1' || frmDownLoad.hidPdfFlg.value=='1'){
		//画像系ﾎﾟｯﾌﾟｱｯﾌﾟ
		asjCloseWindow();	
		var option
		option = 'width=850,status=0,resizable=1';
		option = option + ',toolbar=0,scrollbars=1';
		option = option + ',location=0,menubar=0,directories=0';

		subWin = window.open('','subWin',option);
		frmDownLoad.target="subWin"
	}else{
		//画像以外ダウンロード
		frmDownLoad.target="_self"
	}
	frmDownLoad.submit();
}

//サブウィンドウクローズ
function asjCloseWindow(){
	if (subWin!=null) {
		if (!subWin.closed) {
			subWin.close();
		}
		subWin = null;
	}	
}
//-->
</script>

<body onunload="asjCloseWindow();" style="margin:0px;">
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
			<form action="../portal/default.asp" method="post" name="frmTop" target="_parent">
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

<form action="toukou.asp" method="post" id="frmKakunin" name="frmKakunin" target="_parent">
<table width="600px" cellspacing="1" border="0" align="center">
	<tr bgcolor="#ffe4b5" height="22px">
        <td width="120px" align="left" nowrap>カテゴリー</td>
		<td width="480px">
			<%=Request("hidCategoryNm")%>
		</td>
	</tr>
	<tr bgcolor="#fafad2" height="22px">
    <td width="120px" align="left" nowrap>タイトル</td>
	<td width="480px">
		<%=Request("txtTitle")%>
	</td>
    </tr>    
 	<tr bgcolor="#ffe4b5" height="22px">
     <td width="120px" align="left" nowrap>種別</td>
 	<td width="380px">
 		<% if CStr(Request("hidJuyo")) = "1" then %>
 			重要
 		<% else %>
 			通常
 		<% end if %>
 	</td>
     </tr>
 	<tr bgcolor="#fafad2" height="22px">
     <td width="120px" align="left" nowrap>ポップアップ表示</td>
 	<td width="480px">
 		<% if CStr(Request("hidPopupDisp")) = "1" then %>
 			する
 		<% else %>
 			しない
 		<% end if %>
 	</td>
     </tr>
 	<tr bgcolor="#ffe4b5" height="22px">
     <td width="120px" align="left" nowrap>概要</td>
   	<td width="480px">
 		<% 
 		Dim xGaiyou
 		xGaiyou=Replace(Request("txtGaiyou"),vbCrLf,"<br>")%>
 		<%=xGaiyou%>
   	</td>
     </tr>
 	<tr bgcolor="#fafad2" height="22px">
     <td width="120px" align="left" nowrap>内容</td>
 	<td width="480px">
 		<% 
 		Dim xNaiyou
 		xNaiyou=Replace(Request("txtNaiyou"),vbCrLf,"<br>")%>
 		<%=xNaiyou%>
 	</td>
     </tr>
 	<tr bgcolor="#ffe4b5" height="22px">
     <td width="120px" align="left" nowrap>掲載開始日</td>
 	<td width="480px">
 		<%=Request("selToukouKikanYFrom")%>年<%=Request("selToukouKikanMFrom")%>月<%=Request("selToukouKikanDFrom")%>日
 	</td>
     </tr>
 	<tr bgcolor="#fafad2" height="22px">
     <td width="120px" align="left" nowrap>掲載終了日</td>
 	<td width="480px">
 		<%=Request("selToukouKikanYTo")%>年<%=Request("selToukouKikanMTo")%>月<%=Request("selToukouKikanDTo")%>日
 	</td>
     </tr>
 	<tr bgcolor="#ffe4b5" height="22px">
     <td width="120px" align="left" nowrap>添付ファイル</td>
     <% if Trim(CStr(Request("hidFileRealOld"))) = "" then '新ファイル形式の場合 %>
 		<% if CInt(agintUploadFileCnt) > 0 then %>
 			<td width="480px">
 				<a href="javascript:afjDetailPopUp();"><%=agstrUploadFile(0,0)%></a>
 			</td>
 		<% else %>
 			<td width="480px">&nbsp;</td>
 		<% end if %>        
     <% else %>
 		<td width="480px">
 			<a href="javascript:frmDownLoad.hidOldFlg.value=1;afjDetailPopUp();"><%=Request("hidFileNmOld")%></a>
 		</td>
 	<% end if %>
     </tr>
 	<tr bgcolor="#fafad2" height="22px">
     <td width="120px" align="left" nowrap>メールアドレス</td>
 	<td width="480px">
 		<%=Request("txtEMail")%>
 	</td>
     </tr>
 	<tr bgcolor="#ffe4b5" height="22px">
     <td width="120px" align="left" nowrap>投稿対象</td>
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
 					<select name="selColumn" style="WIDTH: 480px" multiple size="3">,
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

 <% if CStr(Request("hidSoushin"))="1" then
 		xChecked="checked"
    end if%>
 	<tr height="22px">
     <td width="120px" align="left">&nbsp;</td>
 	<td width="480px">
 		<input type="checkbox" name="chkSoushin" value="0" <%=xChecked%> disabled>投稿先の緊急連絡先へメールを送信する
 	</td>
     </tr>
	<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
	<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
    <input type="hidden" name="hidSessionId" value="<%=agStrSessionId%>">           <%'SESSIONID%>
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">         <%'作成日時%>
	<input type="hidden" name="hidPhase" value="<%=Request("hidPhase")%>">          <%'フェーズ%>
	<input type="hidden" name="selToukoutaishou" value="<%=agStrToukoutaishou%>">   <%'投稿対象%>
	<input type="hidden" name="hidCategoryCd" value="<%=Request("selCategory")%>">  <%'カテゴリー%>
	<input type="hidden" name="hidTitle" value="<%=Request("txtTitle")%>">          <%'タイトル%>
	<input type="hidden" name="hidJuyo" value="<%=Request("hidJuyo")%>">            <%'種別%>
	<input type="hidden" name="hidPopupDisp" value="<%=Request("hidPopupDisp")%>">  <%'ポップアップ表示%>
	<input type="hidden" name="hidGaiyou" value="<%=Request("txtGaiyou")%>">        <%'概要%>
	<input type="hidden" name="hidNaiyou" value="<%=Request("txtNaiyou")%>">        <%'内容%>
	<input type="hidden" name="hidToukouKikanYFrom" value="<%=Request("selToukouKikanYFrom")%>">  <%'掲載開始日%>
	<input type="hidden" name="hidToukouKikanMFrom" value="<%=Request("selToukouKikanMFrom")%>">
	<input type="hidden" name="hidToukouKikanDFrom" value="<%=Request("selToukouKikanDFrom")%>">
	<input type="hidden" name="hidToukouKikanYTo" value="<%=Request("selToukouKikanYTo")%>">      <%'掲載終了日%>
	<input type="hidden" name="hidToukouKikanMTo" value="<%=Request("selToukouKikanMTo")%>">
	<input type="hidden" name="hidToukouKikanDTo" value="<%=Request("selToukouKikanDTo")%>">
	<input type="hidden" name="hidEMail" value="<%=Request("txtEMail")%>">          <%'メールアドレス%>
	<input type="hidden" name="hidSoushin" value="<%=Request("hidSoushin")%>">      <%'メール送信フラグ%>
	<input type="hidden" name="hidToukouNo" value="<%=Request("hidToukouNo")%>">    <%'投稿番号%>
	<input type="hidden" name="hidCategoryNm" value="<%=Request("hidCategoryNm")%>"><%'カテゴリー名%>
	<input type="hidden" name="hidFileNmOld" value="<%=Request("hidFileNmOld")%>">  <%'旧ファイル名%>
	<input type="hidden" name="hidFileRealOld" value="<%=Request("hidFileRealOld")%>"><%'旧ファイル名(実体)%>
	<input type="hidden" name="hidHoziJouken" value="<%=Replace(Request("hidHoziJouken"),"%","％")%>">
	<input type="hidden" name="hidListPhase" value="<%=Request("hidListPhase")%>">
	<!--遷移からの戻り時、検索条件項目にセットする値↓-->
	<input type="hidden" name="hidHoziKensu" value="<%=Request("hidHoziKensu")%>">
	<input type="hidden" name="hidHoziCategory" value="<%=Request("hidHoziCategory")%>">
	<input type="hidden" name="hidHoziToukouTaishou" value="<%=Request("hidHoziToukouTaishou")%>">
	<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
	<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
	<input type="hidden" name="hidHoziKeywordTitle" value="<%=Request("hidHoziKeywordTitle")%>">
	<input type="hidden" name="hidHoziKeywordNaiyou" value="<%=Request("hidHoziKeywordNaiyou")%>">
	<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
	<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
	<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
	<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
	<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
	<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
	<input type="hidden" name="hidHoziTemp" value="<%=Request("hidHoziTemp")%>">
	<input type="hidden" name="hidHoziJuyo" value="<%=Request("hidHoziJuyo")%>">
	<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
	<!--遷移からの戻り時、検索条件項目にセットする値↑-->
</table>
</form>
<%'ファイルダウンロード用FORM%>
<form action="filedownload.asp" method="POST" name="frmDownLoad" target="subWin" onsubmit="return false">
	<input type="hidden" name="hidImageFlg" value=<%=agstrImageFlg%>>
	<input type="hidden" name="hidPdfFlg" value=<%=agstrPdfFlg%>>
	<input type="hidden" name="hidSessionId" value="<%=agStrSessionId%>">
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
	<input type="hidden" name="hidToukouNo" value="<%=Request("hidToukouNo")%>">
	<input type="hidden" name="hidFileNm" value="<%=Request("hidFileNm")%>">
	<input type="hidden" name="hidFileNmOld" value="<%=Request("hidFileNmOld")%>">
	<input type="hidden" name="hidFileRealOld" value="<%=Request("hidFileRealOld")%>">
	<input type="hidden" name="hidGamenFlg" value=1><%'確認画面%>
	<input type="hidden" name="hidOldFlg" value=0>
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
'*  更新履歴　: 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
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
'*  更新履歴　: 2009/09/07 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim apstrMsg

	select case apintError
	case 1
		apstrMsg = "新規登録が正常に完了しました"
	case 2
		apstrMsg = "更新が正常に完了しました"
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
			<img Src="../image/header/OSI-AS-I.gif" WIDTH="776" HEIGHT="55">
			</td></tr>
			<tr><td width="100%">&nbsp;</td></tr>
			<tr><td>
			<table width="500px" border="0" cellspacing="0" cellpadding="0"> 
				<tr>
					<td width="10px">&nbsp;</td>
					<form action="../portal/default.asp" method="post" name="frmTop" target="_parent">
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
			<input type="hidden" name="hidListPhase" value="<%=Request("hidListPhase")%>">
			<!--遷移からの戻り時、検索条件項目にセットする値↓-->
			<input type="hidden" name="hidHoziKensu" value="<%=Request("hidHoziKensu")%>">
			<input type="hidden" name="hidHoziCategory" value="<%=Request("hidHoziCategory")%>">
			<input type="hidden" name="hidHoziToukouTaishou" value="<%=Request("hidHoziToukouTaishou")%>">
			<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
			<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
			<input type="hidden" name="hidHoziKeywordTitle" value="<%=Request("hidHoziKeywordTitle")%>">
			<input type="hidden" name="hidHoziKeywordNaiyou" value="<%=Request("hidHoziKeywordNaiyou")%>">
			<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
			<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
			<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
			<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
			<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
			<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
			<input type="hidden" name="hidHoziTemp" value="<%=Request("hidHoziTemp")%>">
			<input type="hidden" name="hidHoziJuyo" value="<%=Request("hidHoziJuyo")%>">
			<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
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
