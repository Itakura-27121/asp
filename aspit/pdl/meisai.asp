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
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 明細処理
'*  備考　　　　　: 
'*  更新履歴      : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>ダウンロード</title>
</head>

<%
Dim agstrYear               'システム日付(年)
Dim agstrMonth              'システム日付(月)
Dim agstrDay                'システム日付(日)
Dim agstrYear2              'システム日付(年)2
Dim agstrMonth2             'システム日付(月)2
Dim agstrDay2               'システム日付(日)2

Dim agstrDownload()		    'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ配列
Dim agintDownloadCnt		'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ数

Dim agstrKeisaisaki()		'掲載先選択配列
Dim agintKeisaisakiCnt		'掲載先選択配列数
Dim agstrKeisaisakiResult   '掲載先選択結果

Dim agstrToukouNo()		    '投稿番号配列
Dim agintToukouNoCnt		'投稿番号配列数
Dim agstrToukouNoResult     '投稿番号結果

Dim agstrUploadFile()		'ファイル情報配列
Dim agintUploadFileCnt		'ファイル情報数

Dim agstrPhase              'フェーズ
Dim agstrToukouNumber       '投稿番号
Dim agstrHoziJouken         '保持条件

	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	agstrPhase = Request("hidPhase")
	agstrToukouNumber = Request("hidToukouNo")
	agstrHoziJouken = Replace(Request("hidHoziJouken"),"％","%")

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(meisai.asp):データベース接続エラー " &  err.Description, "Error","pdl")
		call asErrorHTML(99)
		exit sub
	end if
	
	select case CStr(agstrPhase)
	case "1","3" '一覧からの遷移、次へ・前へ
		'ダウンロードマスタ情報取得
		if not afGetDownloadData() then exit sub
		'ダウンロードマスタ情報取得（ファイル）
		if not afGetDownloadFileData() then exit sub
		'掲載先情報取得
		if not afGetDataKeisaisaki() then exit sub
		'投稿番号配列取得
		if not afGetToukouNo() then exit sub	
	case "2" '削除
		'ダウンロードデータ削除
		if not afDeleteDownloadData() then exit sub
		'結果画面表示
		call asErrorHTML(2)
		exit sub
	end select
	
	'登録画面表示
	call asHTML()
	
End Sub
%>
<%
Function afGetDownloadData()
'************************************************************************
'*  関数名　　: Function afGetDownloadData() 
'*  版数　　　: 001
'*  機能概要　: ダウンロードマスタ情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetDownloadData = false
	
	xSql = "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ.ﾌｧｲﾙ区分,表示順,項目名,掲載開始日,掲載終了日,投稿対象区分,概要 "
	xSql = xSql & ",更新履歴,ﾒｰﾙ送信ﾌﾗｸﾞ,お知らせ投稿ﾌﾗｸﾞ,M_ﾀﾞｳﾝﾛｰﾄﾞ.更新日付,M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ区分.ﾌｧｲﾙ区分名称 "
	xSql = xSql & " FROM M_ﾀﾞｳﾝﾛｰﾄﾞ LEFT JOIN M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ区分 "
	xSql = xSql & " ON M_ﾀﾞｳﾝﾛｰﾄﾞ.ﾌｧｲﾙ区分 = M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ区分.ﾌｧｲﾙ区分  "
	xSql = xSql & " WHERE 投稿番号='" & agstrToukouNumber & "' "
	
	select case cfMkArraySearchData(xSql,agintDownloadCnt,agstrDownload,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetDownloadData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		call asErrorHTML(1)
		exit function
	end select
	
	agstrYear = left(agstrDownload(3,0),4)
	agstrMonth = mid(agstrDownload(3,0),6,2)
	agstrDay = mid(agstrDownload(3,0),9,2)
	agstrYear2 = left(agstrDownload(4,0),4)
	agstrMonth2 = mid(agstrDownload(4,0),6,2)
	agstrDay2 = mid(agstrDownload(4,0),9,2)

	afGetDownloadData = true

End Function
%>
<%
Function afGetDataKeisaisaki()
'************************************************************************
'*  関数名　　: Function afGetDataKeisaisaki() 
'*  版数　　　: 001
'*  機能概要　: 掲載先情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetDataKeisaisaki = false

	'【SQL】
	select case CStr(agstrDownload(5,0))
	case 2
		xSql = "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.利用区分 FROM M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 "
	case 3
		xSql = "SELECT convert(varchar,M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD) + ':'"
		xSql = xSql & " + CASE WHEN M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業区分=3 THEN convert(varchar,M_企業.企業名称) ELSE "
		xSql = xSql & " (CASE WHEN M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業区分=2 THEN convert(varchar,M_仕入先.仕入先名称) ELSE convert(varchar,M_メーカー.メーカー名称) END) END "
		xSql = xSql & "FROM M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 "
		xSql = xSql & "LEFT JOIN M_企業 ON M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD = M_企業.企業CD "
		xSql = xSql & "LEFT JOIN M_仕入先 ON M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD = M_仕入先.仕入先CD "
		xSql = xSql & "LEFT JOIN M_メーカー ON M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD = M_メーカー.ASPITメーカーCD "
	case 4
		xSql = "SELECT convert(varchar,M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.ﾒﾆｭｰ番号) + ':' + convert(varchar,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名) FROM M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 "
		xSql = xSql & "LEFT JOIN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ ON M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.ﾒﾆｭｰ番号 = M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 "
	case 5
		xSql = "SELECT convert(varchar,M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD) + ':' + convert(varchar,M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.店舗CD) + ':'"
		xSql = xSql & "+ convert(varchar,CASE WHEN isnull(M_ユーザ.ユーザ名,'') = '' THEN isnull(M_ユーザ.企業名称,'') + ' ' + isnull(M_ユーザ.店舗名称,'') ELSE M_ユーザ.ユーザ名 END) "
		xSql = xSql & "FROM M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 "
		xSql = xSql & "LEFT JOIN M_ユーザ ON M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.ユーザID = M_ユーザ.ユーザID "
		xSql = xSql & "AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD = M_ユーザ.企業CD "
		xSql = xSql & "AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.店舗CD = M_ユーザ.店舗CD "
	case else
		xSql = "SELECT * FROM M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 "
	end select
	xSql = xSql & "WHERE 投稿番号='" & agstrToukouNumber & "' "
	select case CStr(agstrDownload(5,0))
	case 2
		xSql = xSql & "ORDER BY M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.利用区分"
	case 3
		xSql = xSql & "ORDER BY M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業区分,M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD"
	case 4
		xSql = xSql & "ORDER BY M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.ﾒﾆｭｰ番号 "	
	case 5
		xSql = xSql & "ORDER BY M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD,M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.店舗CD"
	end select

	agstrKeisaisakiResult = cfMkArraySearchData(xSql,agintKeisaisakiCnt,agstrKeisaisaki,false)
	select case agstrKeisaisakiResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetDataKeisaisaki(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		exit function
	end select

	afGetDataKeisaisaki = true

End Function
%>
<%
Function afGetDownloadFileData()
'************************************************************************
'*  関数名　　: Function afGetDownloadFileData() 
'*  版数　　　: 001
'*  機能概要　: ワーク情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

	afGetDownloadFileData = false

	'【SQL】
	xSql = "SELECT ﾌｧｲﾙ名 "
	xSql = xSql & "FROM M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ "
	xSql = xSql & "WHERE 投稿番号='" & agstrToukouNumber & "' "
	select case cfMkArraySearchData(xSql,agintUploadFileCnt,agstrUploadFile,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetDownloadFileData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agintUploadFileCnt = 0
	end select

	afGetDownloadFileData = true

End Function
%>
<%
Function afGetToukouNo()
'************************************************************************
'*  関数名　　: Function afGetToukouNo() 
'*  版数　　　: 001
'*  機能概要　: 投稿番号取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
	
	afGetToukouNo = false

	'【SQL】
	xSql = "SELECT row_number() over(order by M_ﾀﾞｳﾝﾛｰﾄﾞ.ﾌｧｲﾙ区分 desc ,M_ﾀﾞｳﾝﾛｰﾄﾞ.表示順 desc,M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号 desc),M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号 "
	xSql = xSql & " FROM M_ﾀﾞｳﾝﾛｰﾄﾞ "
	xSql = xSql & " WHERE LEFT(投稿番号,3) = 'PDL'"
	'管理者でない場合
	if Session("ComType") <> 1 then
		xSql = xSql & " AND 投稿番号 IN ("
		xSql = xSql & "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号 FROM M_ﾀﾞｳﾝﾛｰﾄﾞ WHERE 投稿対象区分 = 1 "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 FROM M_ﾀﾞｳﾝﾛｰﾄﾞ LEFT JOIN M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 ON M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号= M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 "
		xSql = xSql & "WHERE M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿対象区分=2 AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.利用区分 = " & Session("ComType") & " "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 FROM M_ﾀﾞｳﾝﾛｰﾄﾞ LEFT JOIN M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 ON M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号= M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 "
		if CStr(Session("ComType")) = "4" then '店舗ログイン時は企業区分=3として検索
			xSql = xSql & "WHERE M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿対象区分=3 AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業区分 = 3 "
		else
			xSql = xSql & "WHERE M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿対象区分=3 AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業区分 = " & Session("ComType") & " "
		end if
		xSql = xSql & "AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD = " & Session("ComCD") & " "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 FROM M_ﾀﾞｳﾝﾛｰﾄﾞ LEFT JOIN M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 ON M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号= M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 "
		xSql = xSql & "LEFT JOIN M_ﾒﾆｭｰ管理 ON M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 "
		xSql = xSql & "WHERE M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿対象区分=4 AND M_ﾒﾆｭｰ管理.企業CD = " & Session("ComCD") & " "
		xSql = xSql & "AND M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "' "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 FROM M_ﾀﾞｳﾝﾛｰﾄﾞ LEFT JOIN M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 ON M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号= M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 "
		xSql = xSql & "WHERE M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿対象区分 = 5 AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD = " & Session("ComCD") & " "
		xSql = xSql & "AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.店舗CD = " & Session("BrcCD") & " "
		xSql = xSql & ") "
	end if
	
	xSql = xSql & agstrHoziJouken

	agstrToukouNoResult = cfMkArraySearchData(xSql,agintToukouNoCnt,agstrToukouNo,false)
	select case agstrToukouNoResult
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetToukouNo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		exit function
	end select

	afGetToukouNo = true

End Function
%>
<%
Function afDeleteDownloadData()
'************************************************************************
'*  関数名　　: Function afDeleteDownloadData() 
'*  版数　　　: 001
'*  機能概要　: ダウンロードデータ削除
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim aplngRecCnt

on error resume next

	afDeleteDownloadData = false
	
	objConn.BeginTrans	'トランザクション開始
	
	'【更新】M_ダウンロード（他データの表示順調整）
	xSql = "UPDATE M_ﾀﾞｳﾝﾛｰﾄﾞ "
	xSql = xSql & "SET 表示順 = (表示順 - 1)"
	xSql = xSql & "WHERE 表示順 > " & Request("hidHyouzijun") & " "
	xSql = xSql & "AND ﾌｧｲﾙ区分 = " & Request("hidFileKbn")
	
	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afDeleteDownloadData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if
	
	'【削除】M_ダウンロード
	xSql = "DELETE FROM M_ﾀﾞｳﾝﾛｰﾄﾞ WHERE 投稿番号 = '" & agstrToukouNumber & "'" 

	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afDeleteDownloadData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if
	
	'【削除】M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先
	xSql = "DELETE FROM M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 WHERE 投稿番号 = '" & agstrToukouNumber & "'" 

	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afDeleteDownloadData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if

	'【削除】M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先
	xSql = "DELETE FROM M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ WHERE 投稿番号 = '" & agstrToukouNumber & "'" 

	objConn.EXECUTE xSql,aplngRecCnt
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afDeleteDownloadData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	else
		call csInsLog(1,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if
	
	objConn.CommitTrans 'コミット

	afDeleteDownloadData = true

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
'*  更新履歴  : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xIdx
Dim xData
Dim xChecked
Dim xChecked2()
Dim xTsugiToukouNo '次投稿番号
Dim xMaeToukouNo   '前投稿番号

'前、次データ（投稿番号セット）
for xIdx=0 to agintToukouNoCnt-1 
	if CStr(agstrToukouNo(1,xIdx)) = CStr(agstrToukouNumber) then
		if CStr(agstrToukouNo(0,xIdx)) = 1 then
			xMaeToukouNo = "なし"
		else
			xMaeToukouNo = agstrToukouNo(1,CInt(agstrToukouNo(0,xIdx))-2)
		end if
		if CStr(xIdx) = CStr(agintToukouNoCnt-1) then
			xTsugiToukouNo = "なし"
		else
			xTsugiToukouNo = agstrToukouNo(1,agstrToukouNo(0,xIdx))
		end if
		exit for
	end if
next
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//削除処理実行
function afDelete()
{
	if (confirm("削除してもよろしいですか？")==true) {
		frmMeisai.hidPhase.value=2;
		frmMeisai.action="meisai.asp";
		frmMeisai.submit();
	}
}
//修正処理実行
function afUpdate()
{
	frmMeisai.hidPhase.value=1;
	frmMeisai.action="upload.asp";
	frmMeisai.submit();
}
//次へ前へ
function afSenni(xToukouNo)
{
	frmMeisai.hidPhase.value=3;
	frmMeisai.hidToukouNo.value=xToukouNo;
	frmMeisai.action="meisai.asp";
	frmMeisai.submit();
}
//-->
</script>

<body style="margin:0px;">
<!-- 処理ﾎﾞﾀﾝ -->
<table cellspacing="0" cellpadding="0" border="0" width="750px">
	<tr><td>
	<img Src="../image/header/download.gif" WIDTH="776" HEIGHT="55">
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
	<table width="750px" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<td width="20px">&nbsp;</td>
			<form action="../../<%= PORTAL_TOP_URL%>" method="post" name="frmTop" target="_parent">
			<td width="730px" align="left">	
				<img src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85" onclick="frmTop.submit();" style="cursor:pointer;">
			</td>
			</form>
		</tr>
	</table>
	</td></tr>
</table>
<table width="750px" border="0" cellspacing="0" cellpadding="0"> 
	<tr>
		<td width="20px"></td>
		<form action="default.asp" method="post" name="frmBack" target="_parent">
			<input type="hidden" name="hidMeisaiFlg" value="1"> <% '明細、登録画面からの戻り（一覧画面用）%>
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
			<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
			<!--遷移からの戻り時、検索条件項目にセットする値↑-->
		</form>
		<td align="left" width="280px">				
            <img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="frmBack.submit();" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="一覧へ">
		</td>
		<td align="left" width="100px">
			<% if CStr(xMaeToukouNo) = "なし" then %>
				&nbsp;
			<% else %>	
				<img src="../Image/button/front.gif" name="Return" value="前へ" onclick="afSenni('<%=xMaeToukouNo%>');" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="前へ">
			<% end if %>	
		</td>
		<td align="left" width="150px">
			<% if CStr(xTsugiToukouNo) = "なし" then %>
				&nbsp;
			<% else %>				
				<img src="../Image/button/next.gif" name="Return" value="次へ" onclick="afSenni('<%=xTsugiToukouNo%>');" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="次へ">
			<% end if %>	
		</td>
		<% if Session("ComType") = 1 then '管理者のみ表示 %>
		<td align="left" width="100px">				
            <img src="../Image/button/shuusei.gif" name="Return" value="修正" onclick="afUpdate();" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="修正">
		</td>
		<td align="left" width="100px">				
            <img src="../Image/button/delete.gif" name="Return" value="削除" onclick="afDelete();" style="cursor:pointer;" WIDTH="85" HEIGHT="27" alt="削除">
		</td>
		<% else %>
		<td align="left" width="200px">&nbsp;</td>
		<% end if %>
	</tr>
</table>
<br>
<table width="780px" cellspacing="20" border="0">
<form action="meisai.asp" method="post" id="frmMeisai" name="frmMeisai" target="_parent">
	<!-- ﾌｧｲﾙ区分 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="115px" align="right"><img Src="../image/midashi/file-kubun.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="630px" align="left"><%=agstrDownload(11,0)%></td>
        </tr>
    </table>
    </td></tr>
    <% if Session("ComType") = 1 then '管理者のみ表示 %>
	<!-- 表示順 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="115px" align="right"><img Src="../image/midashi/hyouzijun.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="630px" align="left">
			<%=agstrDownload(1,0)%>
		</td>
		</td></tr>
    </table>
    </td></tr>
    <% end if %>
	<!-- 項目名 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="115px" align="right"><img Src="../image/midashi/koumokumei.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="630px" align="left">
			<%=agstrDownload(2,0)%>
		</td>
		</td></tr>
    </table>
    </td></tr>
	<!-- 添付ファイル -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="115px" align="right"><img Src="../image/midashi/tempfile.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="630px" align="left">
 		<% for xIdx = 0 to agintUploadFileCnt - 1 %>
			<a href="javascript:frmDownLoad.hidFileNm.value='<%=agstrUploadFile(0,xIdx)%>';frmDownLoad.submit();">
			<%=agstrUploadFile(0,xIdx)%></a><br>
		<% next %>
		</td>
		</td></tr>
    </table>
    </td></tr>
	<!-- 登録日 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="115px" align="right" valign="top"><img Src="../image/midashi/tourokubi.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="630px" align="left">
		<%=left(agstrDownload(10,0),4)%>年<%=mid(agstrDownload(10,0),6,2)%>月<%=mid(agstrDownload(10,0),9,2)%>日
		<%=mid(agstrDownload(10,0),12,2)%>時<%=mid(agstrDownload(10,0),15,2)%>分</td>
        </tr>
    </table>
    </td></tr>
	<!-- 掲載期間 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="115px" align="right" valign="top"><img Src="../image/midashi/keisai_kikan.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
	  	<td width="630px" align="left">
	  	<%=agstrYear%>年<%=agstrMonth%>月<%=agstrDay%>日 ～ 
		<% if CStr(agstrYear2) = "9999" then %>
			&nbsp;
		<% else %>
			<%=agstrYear2%>年<%=agstrMonth2%>月<%=agstrDay2%>日
		<% end if %>
	  	</td>
	    </tr>
    </table>
    </td></tr>
	<!-- 概要 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="115px" align="right" valign="top"><img Src="../image/midashi/gaiyou.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="630px" align="left">
 		<% 
 		Dim xGaiyou
 		xGaiyou=Replace(agstrDownload(6,0),vbCrLf,"<br>")%>
 		<%=xGaiyou%>
		</td>
        </tr>
    </table>
    </td></tr>
	<!-- 更新履歴 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="115px" align="right" valign="top"><img Src="../image/midashi/kousinrireki.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="610px" align="left">
		<textarea name="txtKousinrireki" rows="7" align="left" wrap="soft" style="WIDTH: 500px" readonly><%=agstrDownload(7,0)%>
		</textarea></td>
        </tr>
    </table>
    </td></tr>
    <% if Session("ComType") = 1 then '管理者のみ表示 %>
	<!-- 掲載対象 -->
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
        <td width="115px" align="right"><img Src="../image/midashi/keisai_taishou.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="5px"></td>
		<td width="610px" align="left">
		<% select case CStr(agstrDownload(5,0)) %>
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
        <tr>
  		<% if CInt(agintKeisaisakiCnt) <> 0 then %>
			<td align="left" colspan="2">&nbsp;</td>
			<td width="610px">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr>
						<td>
							<select name="selColumn" style="WIDTH: 380px" multiple size="3">,
							<%	for xIdx=0 to agintKeisaisakiCnt-1 %>
								<% if CStr(agstrDownload(5,0)) = "2" then
										select case CStr(agstrKeisaisaki(0,xIdx))
										case "1"
											xData = agstrKeisaisaki(0,xIdx) & ":ASPIT管理者"
										case "2"
											xData = agstrKeisaisaki(0,xIdx) & ":取引先"
										case "3"
											xData = agstrKeisaisaki(0,xIdx) & ":外食企業本部"
										case "4"
											xData = agstrKeisaisaki(0,xIdx) & ":外食企業本部・店舗"
										case "6"
											xData = agstrKeisaisaki(0,xIdx) & ":メーカー"
										end select
								   else
										xData = agstrKeisaisaki(0,xIdx)
								   end if%>
								<option value="<% = agstrKeisaisaki(0,xIdx)%>"><% = xData%></option>
							<%	next%>
							</select>
						</td>
					</tr>
				</table>
			</td>
	     </tr>
		<% end if %>
    </table>
    </td></tr>
    <% end if %>
	<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
	<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
	<input type="hidden" name="hidPhase" value="<%=agstrPhase%>">
	<input type="hidden" name="hidToukouNo" value="<%=agstrToukouNumber%>">
	<input type="hidden" name="hidHoziJouken" value="<%=Replace(Request("hidHoziJouken"),"%","％")%>">
	<input type="hidden" name="hidHyouzijun" value=<%=agstrDownload(1,0)%>>
	<input type="hidden" name="hidFileKbn" value=<%=agstrDownload(0,0)%>>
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
	<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
	<!--遷移からの戻り時、検索条件項目にセットする値↑-->
</form>
<%'ファイルダウンロード用FORM%>
<form action="filedownload.asp" method="POST" name="frmDownLoad" target="_self" onsubmit="return false">
	<input type="hidden" name="hidToukouNo" value="<%=Request("hidToukouNo")%>">  <%'投稿番号%>
	<input type="hidden" name="hidGamenFlg" value=0>                              <%'明細画面%>
	<input type="hidden" name="hidFileNm">                                        <%'ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ名%>
</form>
</table>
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
'*  更新履歴  : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim apstrMsg

	select case apintError
	case 1
		apstrMsg = "他ユーザによりデータが削除されています<br>条件指定からやり直してください"
	case 2
		apstrMsg = "削除が正常に完了しました"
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
			<form action="default.asp" method="post" name="frmBack" target="_parent">
			<td align="center">				
				<img src="../Image/button/Back.gif" name="Return" value="一覧" onclick="frmBack.submit();" WIDTH="85" HEIGHT="27" style="cursor:pointer;" alt="一覧へ">
			</td>
			<input type="hidden" name="hidHoziJouken" value="<%=Replace(Request("hidHoziJouken"),"%","％")%>">
			</form>
		</tr>
		</table>
		</td></tr>
	</body>
	
	</html>
	<% 

End sub
%>

