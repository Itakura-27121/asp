<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名	: popDownload.asp
'*  機能概要	: ダウンロードパターン指定画面ポップアップウィンドウ
'*  備考		: 
'*  更新履歴	: Rev 9.11.09 新規作成  by 鈴木
'*  更新履歴	: Rev 12.3.21 DL可能最大商品数の設定に対応 by 鈴木 
'*              : Rev 14.7.10 食の安心２次対応 by 土井
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902)ｱﾚﾙｹﾞﾝ情報に*:後日登録を追加 by 酒匂
'*              : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta HTTP-EQUIV="PRAGMA" Content="NO-CACHE">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<base target="_top">
<title>ダウンロードパターン指定</title>
</head>
<script language="JavaScript">
<!--

function winClose()
{
	top.window.close();
}

//-->
</script>

<%
	
	'■ 定数宣言
	Const P_CON_WIDTH_TABLE  = 650	'履歴明細表示表の横幅
	Const P_CON_WIDTH_DATE   = 22	'項目:日時の横幅(%)
	Const P_CON_WIDTH_OUTKBN = 10	'項目:出力方法の横幅(%)
	Const P_CON_WIDTH_DOWN   = 10	'項目:ダウンロードの横幅(%)
	Const P_CON_MAX_AUTO_DL_NUM = 2	'自動ﾀﾞｳﾝﾛｰﾄﾞの最大設定数
	'バッチ処理状況
	Const P_CON_STATUS_SUCCESS = 100	'正常終了
	Const P_CON_STATUS_NODATA = 500		'検索結果が存在しない
	Const P_CON_STATUS_LIMIT_OVER = 600	'DL可能最大商品数オーバー
	Const P_CON_STATUS_MST_DEL = 800	'他ユーザによるマスタ削除
	Const P_CON_STATUS_ERR = 999		'処理エラー
	
	'■変数宣言
	Dim apstrPhase			'モード変数
							'   0:初期表示
							'   1:ﾀﾞｳﾝﾛｰﾄﾞ押下後処理
							'   2:手動ﾀﾞｳﾝﾛｰﾄﾞ処理の実行中
	Dim apstrKigyoCd		'企業CD
	Dim apstrSysDate		'取得ワークの作成日時
	Dim apstrNewSysDate		'新規ワークの作成日時
	Dim apintErrCd			'メッセージコード
	Dim apintPatternCnt		'DLパターン件数
	Dim aparrPatternTbl()	'DLパターン配列
	Dim apstrAutoDLTime		'自動ダウンロード実行時間
	Dim apstrOutType		'ﾀﾞｳﾝﾛｰﾄﾞ出力形式
	
	Call asMain	
	
Sub asMain

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'----------------------------------------------
	'　引数取得
	'----------------------------------------------
	'モード変数
	apstrPhase   = Trim(CStr(Request("hidFlgPhase")))
	If apstrPhase = "" Then
		apstrPhase = "0"
	End If
	'企業CD
	apstrKigyoCd = Session("wk_ComCd")
	'ワーク作成日時
	apstrSysDate    = Trim(CStr(Request("hidSysDate")))
	'新規ワーク作成日時
	apstrNewSysDate = Trim(CStr(Request("hidNewSysDate")))
	If apstrNewSysDate = "" Then
		apstrNewSysDate = cfSetDatetime()
	End If
	
	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	If cfConnectDatabase() = False Then
		'エラー
		Call csOutputLogTxt(err.number, "asMain(popDownload.asp):DB接続エラー(" & err.Description & ")", "Error","fmf050")
		apintErrCd = 99
		Call asMsg_HTML()
		Exit Sub
	End If
	
	'----------------------------------------------
	'　モード別処理
	'----------------------------------------------
	Select Case apstrPhase
		Case "0"
			'★☆★ 初期表示時 ★☆★
			
			'ダウンロードパターン一覧取得
			If Not afSelectDownloadPatterList() Then
				'エラー
				Call cfCloseDatabase
				Call asMsg_HTML()
				Exit Sub
			End If
			
			'HTML作成
			Call asCreate_HTML
			
			
		Case "1"
			'★☆★ ﾀﾞｳﾝﾛｰﾄﾞ押下時処理 ★☆★
			
			'呼び出し元画面に入力された検索情報をワークテーブルに挿入する
			If Not afInsertSearchInfo() Then
				'エラー
				Call cfCloseDatabase
				Call asMsg_HTML()
				Exit Sub
			End If
			
			'出力形式に応じて処理を分岐
			Select Case apstrOutType
				Case "0"	'手動の場合
					'バッチを起動
					Call asCreate_HTML2()
					
				Case "1"	'自動の場合
					'メッセージ画面を表示
					apintErrCd = 200
					Call asMsg_HTML()
			End Select
			
			
		Case "2"
			'★☆★ ﾌｧｲﾙ作成処理終了 ★☆★
			
			apintErrCd = CInt(Request("hidPercent"))
			Call asMsg_HTML()
			
			
		Case "3"
			'★☆★ ﾀﾞｳﾝﾛｰﾄﾞ処理 ★☆★
			
			If Not afDownloadFile() Then
				'DLｴﾗｰ
				Call asMsg_HTML()
			End If
			
	End Select
	
	'DBクローズ
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afSelectDownloadPatterList()
'************************************************************************
'*  関数名		: afSelectDownloadPatterList() 
'*  版数		: 002
'*  機能概要	: ダウンロードパターン一覧取得
'*  引数		: 無し
'*  戻り値		: True:処理成功、False:処理失敗
'*  備考		:
'*  更新履歴	        : 2009/11/09 Ver 001 新規作成  by 鈴木
'*			: 2010/11/11 Ver 002 店舗ユーザの場合、手動DLのみ表示するように修正 by 鈴木
'*                      :Rev 14.7.10  食の安心２次対応 by 鶴田
'************************************************************************
	Dim xSql
	Dim xintComType
	Dim xChkPattern

	afSelectDownloadPatterList = False
	
	'企業区分を取得
	If Trim(CStr(Session("wk_ComType"))) <> "4" Then
		xintComType = CInt(Session("wk_ComType"))
	Else
		xintComType = 3
	End If
	
	'ﾀﾞｳﾝﾛｰﾄﾞ履歴情報を取得
	'Rev 14.7.10 edit start
	If Trim(CStr(Request("rdoDlPattern"))) = "" Then
	    xChkPattern = P_CON_SEARCH_KUBUN_JISYA
	Else
	    xChkPattern = Trim(CStr(Request("rdoDlPattern")))
	End If
    	Select case xChkPattern
        Case P_CON_SEARCH_KUBUN_JISYA                           '自社登録パターン選択時
	        xSql = ""
	        xSql = xSql & "SELECT ﾊﾟﾀｰﾝ名"
	        xSql = xSql & "     , ﾊﾟﾀｰﾝID"
	        xSql = xSql & "  FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ"
	        xSql = xSql & " WHERE (  (    企業区分 = " & xintComType
	        xSql = xSql & "            AND 企業CD   = " & apstrKigyoCd
	        xSql = xSql & "           )"
	        xSql = xSql & "       )"
	        If Trim(CStr(Session("wk_ComType"))) = "4" Then
		        xSql = xSql & "   AND 出力形式 = 0"
	        Else
		        xSql = xSql & "   AND 出力形式 IN (0,1)"
	        End If
        Case P_CON_SEARCH_KUBUN_PUBLIC                          '共通パターン選択時
	        xSql = ""
	        xSql = xSql & "SELECT '（' + 企業略称 + '）' + A.ﾊﾟﾀｰﾝ名 AS ﾊﾟﾀｰﾝ名"
	        xSql = xSql & "      ,A.ﾊﾟﾀｰﾝID" 
	        xSql = xSql & "  FROM ( SELECT M_企業.企業CD 企業CD, 企業略称, ﾊﾟﾀｰﾝID, ﾊﾟﾀｰﾝ名, 企業区分, 出力形式"
	        xSql = xSql & "         FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ" 
	        xSql = xSql & "        INNER JOIN M_企業"
	        xSql = xSql & "           ON M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.企業CD = M_企業.企業CD"
	        xSql = xSql & "          AND M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ.企業区分 = 3"
			xSql = xSql & "      ) A"
	        xSql = xSql & "  INNER JOIN ("
	        xSql = xSql & "              SELECT M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定.ﾊﾟﾀｰﾝID ﾊﾟﾀｰﾝID"
	        xSql = xSql & "                     ,業者CD"
	        xSql = xSql & "                FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定"
	        xSql = xSql & "               WHERE 業者CD IN (0," & apstrKigyoCd & ")" 
	        xSql = xSql & "                 AND ﾊﾟﾀｰﾝID IN("
	        xSql = xSql & "                                SELECT ﾊﾟﾀｰﾝID"
	        xSql = xSql & "                                  FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ"
	        xSql = xSql & "                                 WHERE 企業CD IN("
	        xSql = xSql & "                                                 SELECT 企業CD"
	        xSql = xSql & "                                                   FROM M_企業仕入先" 
	        xSql = xSql & "                                                  WHERE 仕入先CD=" & apstrKigyoCd
	        xSql = xSql & "                                                )"
	        xSql = xSql & "                               )"
	        xSql = xSql & "             ) B"
	        xSql = xSql & "     ON A.ﾊﾟﾀｰﾝID=B.ﾊﾟﾀｰﾝID"
	        If Trim(CStr(Session("wk_ComType"))) = "4" Then
		        xSql = xSql & "   AND 出力形式 = 0"
	        Else
		        xSql = xSql & "   AND 出力形式 IN (0,1)"
	        End If
        Case Else                                               '基本パターン選択時
	'Rev 14.7.10 end
	        xSql = ""
	        xSql = xSql & "SELECT ﾊﾟﾀｰﾝ名"
	        xSql = xSql & "     , ﾊﾟﾀｰﾝID"
	        xSql = xSql & "  FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ"
	        xSql = xSql & " WHERE (   (    企業区分 = 0"
	        xSql = xSql & "            AND 企業CD   = 0"
	        xSql = xSql & "           )"
	        xSql = xSql & "        OR (    企業区分 = " & xintComType
	        xSql = xSql & "            AND 企業CD   = 0"
	        xSql = xSql & "           )"
'	        xSql = xSql & "        OR (    企業区分 = " & xintComType
'	        xSql = xSql & "            AND 企業CD   = " & apstrKigyoCd
'	        xSql = xSql & "           )"
	        xSql = xSql & "       )"
	        If Trim(CStr(Session("wk_ComType"))) = "4" Then
		        xSql = xSql & "   AND 出力形式 = 0"
	        Else
		        xSql = xSql & "   AND 出力形式 IN (0,1)"
	        End If
    'Rev 14.7.10
    End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業CD, 企業区分, ﾊﾟﾀｰﾝ名"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintPatternCnt, aparrPatternTbl, False)
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afSelectDownloadPatterList(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
		Case SQL_DATA_NONE
			'データ無しの場合
			apintErrCd = 50
'			Exit Function
	End Select
	
	'正常終了
	afSelectDownloadPatterList = True
End Function
%>


<%
Function afInsertSearchInfo()
'************************************************************************
'*  関数名　　: afInsertSearchInfo() 
'*  機能概要　: 検索情報をワークに登録する
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功、False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'*　　　　　  : 2010/09/09 Ver 002 原材料条件追加、商品関連有無リンク生成 by樋野
'*            : Rev 14.7.10  食の安心２次対応 by 土井
'*            : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902)ｱﾚﾙｹﾞﾝ情報に*:後日登録を追加 by 酒匂
'*            : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xstrPatternId	'ﾊﾟﾀｰﾝID
	
	Dim xlngTempDataCnt
	Dim xarrTempDataTbl()

On Error Resume Next
	
	afInsertSearchInfo = False
	
	'----------------------------------------------
	'　準備① 登録先ワークのデータを削除
	'----------------------------------------------
	For xIdx = 0 To 9
		xSql = ""
		xSql = xSql & "DELETE "
		Select Case xIdx
			Case 0
				xSql = xSql & "  FROM WM_FDB商品情報出力条件"
			Case 1
				xSql = xSql & "  FROM WM_FDB商品情報出力条件_JICFS"
			Case 2
				xSql = xSql & "  FROM WM_FDB商品情報出力条件_ﾒｰｶｰ"
			Case 3
				xSql = xSql & "  FROM WM_FDB商品情報出力条件_ｱﾚﾙｹﾞﾝ"
			Case 4
				xSql = xSql & "  FROM WM_FDB商品情報条件設定_項目設定_DL用"
			Case 5
				xSql = xSql & "  FROM WM_商品情報出力処理対象"
			Case 6
				xSql = xSql & "  FROM WM_FDB商品情報出力条件_地区"
			Case 7
				xSql = xSql & "  FROM WM_FDB商品情報出力条件_業態"
			Case 8
				xSql = xSql & "  FROM WM_FDB商品情報出力条件_店舗"
			Case 9
				xSql = xSql & "  FROM WM_FDB商品情報出力条件_部門"
		End Select
		xSql = xSql & " WHERE SESSIONID ='" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時  ='" & apstrNewSysDate & "'"
		'SQL実行	
		objConn.EXECUTE xSql
		If err <> 0 Then
			'エラー
		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
		End If
	Next
	
	'----------------------------------------------
	'　準備② 登録対象ﾊﾟﾀｰﾝの情報を取得
	'----------------------------------------------
	xstrPatternId = Trim(CStr(Request("hidDownloadPtID")))
	xSql = ""
	xSql = xSql & "SELECT 出力形式"
	xSql = xSql & "     , 出力時刻"
	xSql = xSql & "  FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE ﾊﾟﾀｰﾝID = " & xstrPatternId
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
		Case SQL_DATA_NONE
			'データ無しの場合
			apintErrCd = 60
			Exit Function
		Case SQL_SUCCESS
			apstrOutType =  Trim(CStr(xarrTempDataTbl(0, 0)))
			apstrAutoDLTime = Trim(CStr(xarrTempDataTbl(1, 0)))
	End Select
	
	'----------------------------------------------
	'　準備③ 自動ﾀﾞｳﾝﾛｰﾄﾞの場合、設定数が最大値を超えていないかチェック
	'----------------------------------------------
	If apstrOutType = "1" Then
	
		'自動ﾀﾞｳﾝﾛｰﾄﾞの設定数が最大値を超えていないかチェック
		xSql = ""
		xSql = xSql & "SELECT COUNT(*)"
		xSql = xSql & "  FROM WM_商品情報出力処理対象 WITH(NOLOCK)"
		xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時     = '" & apstrNewSysDate & "'"
		xSql = xSql & "   AND DL者企業区分 =  " & Session("wk_ComType")
		xSql = xSql & "   AND DL者企業CD   =  " & apstrKigyoCd
		xSql = xSql & "   AND 出力形式     = 1"
		Select Case cfMkArraySearchData(xSql, xlngTempDataCnt, xarrTempDataTbl, False)
			Case SQL_NG, SQL_DATA_NONE
				'エラー、データ無しの場合
				apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
				Exit Function
			Case SQL_SUCCESS
				If CInt(Trim(CStr(xarrTempDataTbl(0, 0)))) >= P_CON_MAX_AUTO_DL_NUM Then
					'最大値を超えているため登録不可
					apintErrCd = 80
					Exit Function
				End If
		End Select
	
	End If
	
	'----------------------------------------------
	'　処理① WM_商品情報出力処理対象へ登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO WM_商品情報出力処理対象 ("
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業区分"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , ﾊﾟﾀｰﾝID"
	xSql = xSql & "     , ﾊﾟﾀｰﾝ名"
	xSql = xSql & "     , ﾌｧｲﾙ形式"
	xSql = xSql & "     , 出力形式"
	xSql = xSql & "     , 出力時刻"
	xSql = xSql & "     , DL者企業区分"
	xSql = xSql & "     , DL者企業CD"
	xSql = xSql & "     , DL者店舗CD"
	xSql = xSql & "     , DL者ﾕｰｻﾞID"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrNewSysDate & "'"
	xSql = xSql & "     , 企業区分"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , ﾊﾟﾀｰﾝID"
	xSql = xSql & "     , ﾊﾟﾀｰﾝ名"
	xSql = xSql & "     , ﾌｧｲﾙ形式"
	xSql = xSql & "     , 出力形式"
	xSql = xSql & "     , 出力時刻"
	xSql = xSql & "     , " & Session("wk_ComType")
	xSql = xSql & "     , " & Session("wk_ComCd")
	xSql = xSql & "     , " & Session("wk_BrcCd")
	xSql = xSql & "     , '" & Session("LogonID") & "'"
	xSql = xSql & "  FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ WITH(NOLOCK)"
	xSql = xSql & " WHERE ﾊﾟﾀｰﾝID = " & xstrPatternId
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	'----------------------------------------------
	'　処理② WM_FDB商品情報出力条件へ登録
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO WM_FDB商品情報出力条件 ("
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 業者食材CDFROM"
	xSql = xSql & "     , 業者食材CDTO"
	xSql = xSql & "     , 業者食材名称"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , 大分類CD"
	xSql = xSql & "     , 企業食材CDFROM"
	xSql = xSql & "     , 企業食材CDTO"
	xSql = xSql & "     , 企業食材名称"
	xSql = xSql & "     , 商品関連付"
	xSql = xSql & "     , 自社登録商品"
	xSql = xSql & "     , 取扱終了食材"
	xSql = xSql & "     , ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞFROM"
	xSql = xSql & "     , ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞTO"
	xSql = xSql & "     , 共通商品ｺｰﾄﾞFROM"
	xSql = xSql & "     , 共通商品ｺｰﾄﾞTO"
	xSql = xSql & "     , 商品名称"
	xSql = xSql & "     , 商品名称条件"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 規格条件"
	xSql = xSql & "     , ｱﾚﾙｹﾞﾝ情報"
	xSql = xSql & "     , ｱﾚﾙｹﾞﾝｺﾝﾀﾐ"
	xSql = xSql & "     , 原産国ｺｰﾄﾞ"
	xSql = xSql & "     , 原産国_曖昧"
	xSql = xSql & "     , 原産国条件"
	xSql = xSql & "     , 原材料"
	xSql = xSql & "     , 原材料条件"
	xSql = xSql & "     , 原材料原産地"
	xSql = xSql & "     , 原材料原産地条件"
	xSql = xSql & "     , 主原料の遺伝子組換"
	xSql = xSql & "     , 最終更新日付"
	xSql = xSql & "     , 必須項目_全て"
	xSql = xSql & "     , 必須項目_一部"
	xSql = xSql & "     , 必須項目_取引先"
	xSql = xSql & "     , 店舗区分"
	xSql = xSql & "     , 参照対象"
	xSql = xSql & "     , 取扱食材基準日"
	xSql = xSql & "     , 商品情報登録元_企業"
	xSql = xSql & "     , 商品情報登録元_仕入先"
	xSql = xSql & "     , 商品情報登録元_ﾒｰｶｰ"
	xSql = xSql & "     , 仕入実績期間区分"
	xSql = xSql & "     , 仕入実績期間From"
	xSql = xSql & "     , 仕入実績期間To"
	xSql = xSql & ") VALUES ("
	xSql = xSql & "       '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrNewSysDate & "'"
	'企業CD(0:全て その他:選択企業CD)
	If (Trim(CStr(Request("selKigyo"))) = "") Or (Trim(CStr(Request("selKigyo"))) = "NOSELECT") Then
		xSql = xSql & "     , 0"
	Else
		xSql = xSql & "     , " & Request("selKigyo")
	End If
	'業者食材CDFROM
	xSql = xSql & "     , '" & Request("txtGFoodCDFr") & "'"
	'業者食材CDTO
	xSql = xSql & "     , '" & Request("txtGFoodCDTo") & "'"
	'業者食材名称
	xSql = xSql & "     , '" & Request("txtGFoodName") & "'"
	'仕入先CD(0:全て その他:選択仕入先CD)
	If (Trim(CStr(Request("selSiire"))) = "") Or (Trim(CStr(Request("selSiire"))) = "NOSELECT") Then
		xSql = xSql & "     , 0"
	Else
		xSql = xSql & "     , " & Request("selSiire")
	End If
	'大分類CD(0:全て その他:選択大分類CD)
	If (Trim(CStr(Request("selMacroTax"))) = "") Or (Trim(CStr(Request("selMacroTax"))) = "NOSELECT") Then
		xSql = xSql & "     , 0"
	Else
		xSql = xSql & "     , " & Request("selMacroTax")
	End If
	'企業食材CDFROM
	xSql = xSql & "     , '" & Request("txtKFoodCDFr") & "'"
	'企業食材CDTO
	xSql = xSql & "     , '" & Request("txtKFoodCDTo") & "'"
	'企業食材名称
	xSql = xSql & "     , '" & Request("txtKFoodName") & "'"
	'商品関連付(0:有 1:無 2:全て)
	If Trim(CStr(Request("rdoShohinExist"))) <> "" Then
		xSql = xSql & "     ,  " & Request("rdoShohinExist")
	Else
		xSql = xSql & "     ,  2"
	End If
	'Rev 14.7.10 edit 常にOFFで登録（別項目を設けたため）
	''自社登録商品(0:off 1:on(自社登録商品のみ))
	'If Trim(CStr(Request("chkOnlySelfRegist"))) = "ON" Then
	'	xSql = xSql & "     , 1"
	'Else
	'	xSql = xSql & "     , 0"
	'End If
	xSql = xSql & "     , 0"
	'Rev 14.7.10 edit 常に含まないで登録（別項目を設けたため）
	'取扱終了食材(0:含まない 1:含む)
	'If Trim(CStr(Request("chkAddNotHandling"))) = "ON" Then
	'	xSql = xSql & "     , 1"
	'Else
	'	xSql = xSql & "     , 0"
	'End If
	xSql = xSql & "     , 0"
	'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞFROM
	xSql = xSql & "     , '" & Request("txtMakerPrivateCDFr") & "'"
	'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞTO
	'Rev 14.7.10 edit 値指定の場合はFROMと同じ値をセット（0：値指定、1：範囲指定）
	If Trim(CStr(Request("rdoMakerPrivateCD"))) = "0" Then
		xSql = xSql & "     , '" & Request("txtMakerPrivateCDFr") & "'"
        Else
	    	xSql = xSql & "     , '" & Request("txtMakerPrivateCDTo") & "'"
	End IF
	'共通商品ｺｰﾄﾞFROM
	xSql = xSql & "     , '" & Request("txtCommonGoodsCDFr") & "'"
	'共通商品ｺｰﾄﾞTO
	'Rev 14.7.10 edit 値指定の場合はFROMと同じ値をセット（0：値指定、1：範囲指定）
	If Trim(CStr(Request("rdoCommonGoodsCD"))) = "0" Then
		xSql = xSql & "     , '" & Request("txtCommonGoodsCDFr") & "'"
	Else
		xSql = xSql & "     , '" & Request("txtCommonGoodsCDTo") & "'"
	End If
	'商品名称
	xSql = xSql & "     , '" & Request("txtShohinName") & "'"
	'商品名称条件(0:AND 1:OR 2:含まない)
	xSql = xSql & "     ,  " & Request("rdoShohinName")
	'規格
	xSql = xSql & "     , '" & Request("txtKikaku") & "'"
	'規格条件(0:AND 1:OR 2:含まない)
	xSql = xSql & "     ,  " & Request("rdoKikaku")
	'ｱﾚﾙｹﾞﾝ情報(0:未入力 1:含む 2:含まない *:後日登録 9:全て)
	If Trim(CStr(Request("selAllergen"))) <> "" Then
		xSql = xSql & "     ,  '" & Request("selAllergen") & "'"
	Else
		xSql = xSql & "     ,  '9'"
	End If
	'ｱﾚﾙｹﾞﾝｺﾝﾀﾐ(0:off 1:on)
	If Trim(CStr(Request("chkContami"))) = "ON" Then
		xSql = xSql & "     , 1"
	Else
		xSql = xSql & "     , 0"
	End If
	'原産国ｺｰﾄﾞ(-1:未入力 0:未選択 その他:選択国ｺｰﾄﾞ)
	Select Case UCase(Trim(CStr(Request("selGensanCu"))))
		Case "","NOSELECT"
			xSql = xSql & "     , 0"
		Case "NULL"
			xSql = xSql & "     , -1"
		Case Else
			xSql = xSql & "     , " & Request("selGensanCu")
	End Select
	'原産国_曖昧
	xSql = xSql & "     , '" & Request("txtGensanCu") & "'"
	'原産国条件_含まない(0:off 1:on)
	If Trim(CStr(Request("chkGensanCu"))) = "ON" Then
		xSql = xSql & "     , 1"
	Else
		xSql = xSql & "     , 0"
	End If
	'原材料
	xSql = xSql & "     , '" & Request("txtGenzairyo") & "'"
	'原材料条件(0:AND 1:OR 2:含まない)
	xSql = xSql & "     ,  " & Request("rdoGenzairyo")
	'原材料原産地
	xSql = xSql & "     , '" & Request("txtGenzairyoGensanCu") & "'"
	'原材料原産地条件(0:AND 1:OR 2:含まない)
	xSql = xSql & "     ,  " & Request("rdoGenzairyoGensanCu")
	'主原料の遺伝子組換(-1:未入力 0:全て その他:選択値)
	Select Case UCase(Trim(CStr(Request("selShgenryo"))))
		Case ""
			xSql = xSql & "     ,  0"
		Case "NULL"
			xSql = xSql & "     ,  -1"
		Case Else
			xSql = xSql & "     ,  " & Request("selShgenryo")
	End Select
	'最終更新日付
	If IsDate(Trim(CStr(Request("txtLastUpdateYear"))) & "/" & Trim(CStr(Request("selLastUpdateMonth"))) & "/" & Trim(CStr(Request("selLastUpdateDay")))) Then
		xSql = xSql & "     , '" & Trim(CStr(Request("txtLastUpdateYear"))) & "/" _
								& Right("0" & Trim(CStr(Request("selLastUpdateMonth"))), 2) & "/" _
								& Right("0" & Trim(CStr(Request("selLastUpdateDay"))), 2) _
								& "'"
	Else
		xSql = xSql & "     , ''"
	End If
	'必須項目_全て(0:off 1:on)
	If Trim(CStr(Request("chkMustItemInputed"))) = "ON" Then
		xSql = xSql & "     , 1"
	Else
		xSql = xSql & "     , 0"
	End If
	'必須項目_一部(0:off 1:on)
	If Trim(CStr(Request("chkMustItemUnInputed"))) = "ON" Then
		xSql = xSql & "     , 1"
	Else
		xSql = xSql & "     , 0"
	End If
	'必須項目_取引先(0:off 1:on)
	If Trim(CStr(Request("chkMustItemAnother"))) = "ON" Then
		xSql = xSql & "     , 1"
	Else
		xSql = xSql & "     , 0"
	End If
	'店舗区分
	xSql = xSql & "     , " & Session("wk_ComType")
	'参照対象(0：商品情報、1：食材）
	If Trim(CStr(Request("rdoSansyou"))) = "" Then
		xSql = xSql & "     , 0"
	Else
		xSql = xSql & "     , " & Trim(CStr(Request("rdoSansyou")))
	End If
	'取扱食材基準日
	'商品登録元（店舗区分に応じて処理分岐）
	Select Case CStr(Session("wk_ComType"))
		Case CON_HONBU, CON_TENPO
			If IsDate(Trim(CStr(Request("K_KijunDay_Year"))) & "/" & Trim(CStr(Request("K_KijunDay_Month"))) & "/" & Trim(CStr(Request("K_KijunDay_Day")))) Then
				xSql = xSql & "     , '" & Trim(CStr(Request("K_KijunDay_Year"))) & "/" _
									& Right("0" & Trim(CStr(Request("K_KijunDay_Month"))), 2) & "/" _
									& Right("0" & Trim(CStr(Request("K_KijunDay_Day"))), 2) _
									& "'"
			Else
				xSql = xSql & "     , ''"
			End If
		Case Else
			If IsDate(Trim(CStr(Request("G_Kijyun_Year"))) & "/" & Trim(CStr(Request("G_Kijyun_Month"))) & "/" & Trim(CStr(Request("G_Kijyun_Day")))) Then
				xSql = xSql & "     , '" & Trim(CStr(Request("G_Kijyun_Year"))) & "/" _
									& Right("0" & Trim(CStr(Request("G_Kijyun_Month"))), 2) & "/" _
									& Right("0" & Trim(CStr(Request("G_Kijyun_Day"))), 2) _
									& "'"
			Else
				xSql = xSql & "     , ''"
			End If
	End Select
	
	'商品登録元（店舗区分に応じて処理分岐）
	Select Case CStr(Session("wk_ComType"))
		Case CON_HONBU, CON_TENPO
		    If Trim(CStr(Request("chkOnlySelfRegist1"))) <> "on" AND Trim(CStr(Request("chkOnlySelfRegist2"))) <> "on" AND Trim(CStr(Request("chkOnlySelfRegist3"))) <> "on" THEN
			xSql = xSql & "     , 1"
			xSql = xSql & "     , 1"
			xSql = xSql & "     , 1"
		    Else
			If Trim(CStr(Request("chkOnlySelfRegist1"))) = "on" Then
			    xSql = xSql & "     , 1"
			Else
			    xSql = xSql & "     , 0"
			End If
			If Trim(CStr(Request("chkOnlySelfRegist2"))) = "on" Then
			    xSql = xSql & "     , 1"
			Else
			    xSql = xSql & "     , 0"
			End If
			If Trim(CStr(Request("chkOnlySelfRegist3"))) = "on" Then
			    xSql = xSql & "     , 1"
			Else
			    xSql = xSql & "     , 0"
			End If
		    End If
		Case CON_SIIRE
			xSql = xSql & "     , 0"
		    If Trim(CStr(Request("chkOnlySelfRegist1"))) <> "on" AND Trim(CStr(Request("chkOnlySelfRegist3"))) <> "on" THEN
			xSql = xSql & "     , 1"
			xSql = xSql & "     , 1"
		    Else
			If Trim(CStr(Request("chkOnlySelfRegist1"))) = "on" Then
			    xSql = xSql & "     , 1"
			Else
			    xSql = xSql & "     , 0"
			End If
			If Trim(CStr(Request("chkOnlySelfRegist3"))) = "on" Then
			    xSql = xSql & "     , 1"
			Else
			    xSql = xSql & "     , 0"
			End If
		    End If
		Case CON_MAKERKBN
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 1"
		Case Else
	End Select
	If Trim(CStr(Request("hidKikanKbn"))) = "" Then
		'仕入実績での絞り込み無し
		xSql = xSql & "     , null"
		xSql = xSql & "     , null"
		xSql = xSql & "     , null"
	Else
		xSql = xSql & "     , " & Trim(CStr(Request("hidKikanKbn")))
		xSql = xSql & "     , '" & Trim(CStr(Request("hidKikanFrom_Year"))) & "/" & Trim(CStr(Request("hidKikanFrom_Month"))) & "/" & Trim(CStr(Request("hidKikanFrom_Day"))) & "'"
		xSql = xSql & "     , '" & Trim(CStr(Request("hidKikanTo_Year"))) & "/" & Trim(CStr(Request("hidKikanTo_Month"))) & "/" & Trim(CStr(Request("hidKikanTo_Day"))) & "'"
	End If
	xSql = xSql & ")"
	'SQL実行	
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	'----------------------------------------------
	'　処理③ WM_FDB商品情報出力条件_JICFSへ登録
	'----------------------------------------------
	Dim xarrJICFS
	Dim xstrJICFS
	If Trim(CStr(Request("hidJICFS"))) <> "" Then
		'JICFS選択がある場合のみ実行
		xarrJICFS = Split(Trim(CStr(Request("hidJICFS"))), ",")
		For xIdx = 0 To UBound(xarrJICFS)
			xstrJICFS = Left(Trim(xarrJICFS(xIdx)) & "000000", 6)
			xSql = ""
			xSql = xSql & "INSERT INTO WM_FDB商品情報出力条件_JICFS ("
			xSql = xSql & "       SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , JICFS大分類CD"
			xSql = xSql & "     , JICFS中分類CD"
			xSql = xSql & "     , JICFS小分類CD"
			xSql = xSql & "     , JICFS細分類CD"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & apstrNewSysDate & "'"
			xSql = xSql & "     , '" & Left(xstrJICFS, 1) & "'"
			xSql = xSql & "     , '" & Mid(xstrJICFS, 2, 1) & "'"
			xSql = xSql & "     , '" & Mid(xstrJICFS, 3, 2) & "'"
			xSql = xSql & "     , '" & Right(xstrJICFS, 2) & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
				If err <> -2147217873 Then
					apintErrCd = 99
					Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
					Exit Function
				Else
					'重複エラーの場合エラー無視
					err.Clear
				End If
			End If
		Next
	End If
	
	'----------------------------------------------
	'　処理④ WM_FDB商品情報出力条件_ﾒｰｶｰへ登録
	'----------------------------------------------
	Dim xarrMaker
	If Trim(CStr(Request("hidMakerName"))) <> "" Then
		'ﾒｰｶｰ選択がある場合のみ実行
		xarrMaker = Split(Trim(CStr(Request("hidMakerName"))), ",")
		For xIdx = 0 To UBound(xarrMaker)
			xSql = ""
			xSql = xSql & "INSERT INTO WM_FDB商品情報出力条件_ﾒｰｶｰ ("
			xSql = xSql & "       SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , ﾒｰｶｰ名"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & apstrNewSysDate & "'"
			xSql = xSql & "     , '" & xarrMaker(xIdx) & "'"
			xSql = xSql & ")"
			'SQL実行	
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
				Exit Function
			End If
		Next
	End If
	
	'----------------------------------------------
	'　処理⑤ WM_FDB商品情報出力条件_ｱﾚﾙｹﾞﾝへ登録
	'----------------------------------------------
	Dim xarrAllergen
	If Trim(CStr(Request("checkAllergen"))) <> "" Then
		'ﾒｰｶｰ選択がある場合のみ実行
		xarrAllergen = Split(Trim(CStr(Request("checkAllergen"))), ",")
		For xIdx = 0 To UBound(xarrAllergen)
			xSql = ""
			xSql = xSql & "INSERT INTO WM_FDB商品情報出力条件_ｱﾚﾙｹﾞﾝ ("
			xSql = xSql & "       SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , ｱﾚﾙｹﾞﾝ名"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & apstrNewSysDate & "'"
			xSql = xSql & "     , '" & xarrAllergen(xIdx) & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
				Exit Function
			End If
		Next
	End If
	
	'----------------------------------------------
	'　処理⑥ WM_FDB商品情報条件設定_項目設定_DL用へ登録
	'----------------------------------------------
	If ((Trim(CStr(Request("chkMustItemInputed"))) = "ON") And (Trim(CStr(Request("chkMustItemUnInputed"))) <> "ON")) _
			Or ((Trim(CStr(Request("chkMustItemInputed"))) <> "ON") And (Trim(CStr(Request("chkMustItemUnInputed"))) = "ON")) Then
		'『全て入力済み』、『一部未入力』のどちらか一方にチェックがある場合のみ
		
		Dim xlngMustItemCnt
		Dim xarrMustItemTbl()
		If Not afGetMustItemList(apstrSysDate, xlngMustItemCnt, xarrMustItemTbl) Then
			Exit Function
		End If
		If xlngMustItemCnt > 0 Then
			'必須項目が存在する場合、ワークへ取得した項目を登録
			For xIdx = 0 To UBound(xarrMustItemTbl, 2)
				xSql = ""
				xSql = xSql & "INSERT INTO WM_FDB商品情報条件設定_項目設定_DL用 ("
				xSql = xSql & "       SESSIONID"
				xSql = xSql & "     , 作成日時"
				xSql = xSql & "     , 取引先CD"
				xSql = xSql & "     , 取引先区分"
				xSql = xSql & "     , ﾏｽﾀ識別CD"
				xSql = xSql & "     , 項目連番"
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       '" & Session.SessionID & "'"
				xSql = xSql & "     , '" & apstrNewSysDate & "'"
				If (Trim(CStr(Request("selKigyo"))) = "") Or (Trim(CStr(Request("selKigyo"))) = "NOSELECT") Then
					xSql = xSql & "     , 0"
				Else
					xSql = xSql & "     , " & Request("selKigyo")
				End If
				Select Case Trim(CStr(Session("wk_ComType")))
					Case "2"
						xSql = xSql & "     , 3"
					Case "6"
						xSql = xSql & "     , 2"
					Case Else
						xSql = xSql & "     , 0"
				End Select
				xSql = xSql & "     , " & xarrMustItemTbl(1, xIdx)
				xSql = xSql & "     , " & xarrMustItemTbl(2, xIdx)
				xSql = xSql & ")"
				'SQL実行
				objConn.EXECUTE xSql
				If err <> 0 Then
					'エラー
				    apintErrCd = 99
					Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
					Exit Function
				End If
			Next
		End If
	
	End If
	
	'----------------------------------------------
	'　処理⑦ WM_FDB商品情報出力条件_地区 へ登録
	'----------------------------------------------
	If Trim(CStr(Request("hidChiku"))) <> "" Then
		'地区選択がある場合のみ実行
		Dim xarrChiku
		xarrChiku = Split(Trim(CStr(Request("hidChiku"))), ",")
		For xIdx = 0 To UBound(xarrChiku)
			xSql = ""
			xSql = xSql & "INSERT INTO WM_FDB商品情報出力条件_地区 ("
			xSql = xSql & "       作成日時"
			xSql = xSql & "     , SESSIONID"
			xSql = xSql & "     , 地区CD"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & apstrNewSysDate & "'"
			xSql = xSql & "     , '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & xarrChiku(xIdx) & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
				Exit Function
			End If
		Next
	End If
	
	'----------------------------------------------
	'　処理⑧ WM_FDB商品情報出力条件_業態 へ登録
	'----------------------------------------------
	If Trim(CStr(Request("hidGyotai"))) <> "" Then
		'業態選択がある場合のみ実行
		Dim xarrGyotai
		xarrGyotai = Split(Trim(CStr(Request("hidGyotai"))), ",")
		For xIdx = 0 To UBound(xarrGyotai)
			xSql = ""
			xSql = xSql & "INSERT INTO WM_FDB商品情報出力条件_業態 ("
			xSql = xSql & "       作成日時"
			xSql = xSql & "     , SESSIONID"
			xSql = xSql & "     , 業態CD"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & apstrNewSysDate & "'"
			xSql = xSql & "     , '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & xarrGyotai(xIdx) & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
				Exit Function
			End If
		Next
	End If
	
	'----------------------------------------------
	'　処理⑨ WM_FDB商品情報出力条件_店舗 へ登録
	'----------------------------------------------
	If Trim(CStr(Request("hidTenpo"))) <> "" Then
		'店舗選択がある場合のみ実行
		Dim xarrTenpo
		xarrTenpo = Split(Trim(CStr(Request("hidTenpo"))), ",")
		For xIdx = 0 To UBound(xarrTenpo)
			xSql = ""
			xSql = xSql & "INSERT INTO WM_FDB商品情報出力条件_店舗 ("
			xSql = xSql & "       作成日時"
			xSql = xSql & "     , SESSIONID"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & apstrNewSysDate & "'"
			xSql = xSql & "     , '" & Session.SessionID & "'"
			xSql = xSql & "     , '" & xarrTenpo(xIdx) & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
				Exit Function
			End If
		Next
	End If
	
	'----------------------------------------------
	'　処理⑩ WM_FDB商品情報出力条件_部門 へ登録
	'----------------------------------------------
	If Trim(CStr(Request("hidBumon"))) <> "" Then
		'部門選択がある場合のみ実行
		Dim xarrBumon
		xarrBumon = Split(Trim(CStr(Request("hidBumon"))), ",")
		For xIdx = 0 To UBound(xarrBumon)
			xSql = ""
			xSql = xSql & "INSERT INTO WM_FDB商品情報出力条件_部門 ("
			xSql = xSql & "       作成日時"
			xSql = xSql & "     , SESSIONID"
			xSql = xSql & "     , 部門CD"
			xSql = xSql & "     , 部門名称"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "       '" & apstrNewSysDate & "'"
			xSql = xSql & "     , '" & Session.SessionID & "'"
			xSql = xSql & "     ,  " & CInt(Left(xarrBumon(xIdx), 4))
			xSql = xSql & "     , '" & Mid(xarrBumon(xIdx), 5) & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSearchInfo(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
				Exit Function
			End If
		Next
	End If
	
	'正常終了
	afInsertSearchInfo = True
End Function
%>

<%
Function afDownloadFile()
'************************************************************************
'*  関数名      : Function afDownloadFile()
'*  版数        : 001
'*  機能概要    : バッチ作成ファイルのダウンロード
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2009/11/09 Ver 001 新規登録 by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xlngTempDataCnt
	Dim xarrTempDataTbl()
	Dim xarrTemp
	Dim xstrFilePath
	Dim xstrFileName
	Dim xstrWkPath
	Dim xobjBASP
	Dim xBuffer
	Dim xFSO				'FileSystemObject
	
On Error Resume Next
	
	afDownloadFile = False
	
	'----------------------------------------------
	' ﾀﾞｳﾝﾛｰﾄﾞ対象ﾌｧｲﾙの保存先ﾊﾟｽを取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 出力ﾌｧｲﾙ名"
	xSql = xSql & "  FROM FD_FDB商品情報ﾀﾞｳﾝﾛｰﾄﾞ履歴"
	xSql = xSql & " WHERE 企業区分     =  " & Session("wk_ComType")
	xSql = xSql & "   AND 企業CD       =  " & Session("wk_ComCd")
	xSql = xSql & "   AND 出力指示日時 = '" & apstrNewSysDate & "'"
	xSql = xSql & "   AND ﾕｰｻﾞID       = '" & Session("LogonId") & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afDownloadFile(popDownload.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
		Case SQL_DATA_NONE
			'データ無しの場合
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afDownloadFile(popDownload.asp):" & "ﾀﾞｳﾝﾛｰﾄﾞ履歴ﾃﾞｰﾀが存在しません【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	
	'----------------------------------------------
	' 取得ﾌｧｲﾙﾊﾟｽをﾃﾞｨﾚｸﾄﾘﾊﾟｽとﾌｧｲﾙ名に分離
	'----------------------------------------------
	xstrFilePath = Trim(CStr(xarrTempDataTbl(0, 0)))
	xstrFileName = ""
	xstrWkPath   = ""
	xarrTemp     = Split(xstrFilePath, "\")
	For xIdx = 0 To UBound(xarrTemp)
		If xIdx <> UBound(xarrTemp) Then
			If xIdx <> 0 Then
				xstrWkPath = xstrWkPath & "\"
			End If
			xstrWkPath = xstrWkPath & xarrTemp(xIdx)
		Else
			xstrFileName = xarrTemp(xIdx)
		End If
	Next
	
	'----------------------------------------------
	' ﾌｧｲﾙの存在ﾁｪｯｸ
	'----------------------------------------------
	Set xFSO = CreateObject("Scripting.FileSystemObject")
	If Not xFSO.FileExists(xstrFilePath) Then
		'作成ファイルが存在しない
		apintErrCd = 9
		Set xFSO = Nothing
		Exit Function
	End If
	
	'----------------------------------------------
	' ﾀﾞｳﾝﾛｰﾄﾞ処理実行
	'----------------------------------------------
	Set xobjBASP = Server.CreateObject("BASP21")
	xBuffer = xobjBASP.BinaryRead(xstrFilePath)
	
	Response.Buffer = True
	Response.Clear
	
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	Response.AddHeader "content-disposition", "inline;filename=" & xstrFileName
	Response.BinaryWrite xBuffer
	
	Response.Flush 
	Response.Clear
	Response.Buffer = False
	
	'----------------------------------------------
	' ｻｰﾊﾞｰ上のﾌｧｲﾙ削除
	'----------------------------------------------
	xFSO.DeleteFolder xstrWkPath
	
	Set xobjBASP = Nothing
	Set xFSO = Nothing
	
	'正常終了
	afDownloadFile = True
End Function
%>

<%
Sub asCreate_HTML()
'************************************************************************
'*  関数名　　: asCreate_HTML() 
'*  版数　　　: 001
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xIdx
%>
<body style="text-align:center;">
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center" height="70%">
	<td nowrap align="center">
		<table align="center" width="90%" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
<% '2014/07/10 Add Start%>
		<tr>
			<td nowrap width="160px" align="left" class="tdHead">
				<font class="font01">ダウンロードパターン</font>
			</td>
			<td nowrap align="left">


				<input type="radio" name="rdoDlPattern" style="width:30px;" value="<%=P_CON_SEARCH_KUBUN_BASIC %>" onClick="javascript:rdoDlPatternChange()" <%If Trim(CStr(Request("rdoDlPattern"))) = P_CON_SEARCH_KUBUN_BASIC Then Response.Write("checked") End If%>>基本パターン
				<input type="radio" name="rdoDlPattern" style="width:30px;" value="<%=P_CON_SEARCH_KUBUN_JISYA %>" onClick="javascript:rdoDlPatternChange()"  <%If (Trim(CStr(Request("rdoDlPattern"))) = P_CON_SEARCH_KUBUN_JISYA OR Trim(CStr(Request("rdoDlPattern"))) = "") Then Response.Write("checked") End If%>>自社登録パターン&nbsp;	
<% If Trim(CStr(Session("wk_ComType"))) = CON_SIIRE Then %>
				<input type="radio" name="rdoDlPattern" style="width:30px;" value="<%=P_CON_SEARCH_KUBUN_PUBLIC %>" onClick="javascript:rdoDlPatternChange()" <%If Trim(CStr(Request("rdoDlPattern"))) = P_CON_SEARCH_KUBUN_PUBLIC Then Response.Write("checked") End If%>>共通パターン&nbsp;	
<% End If  %>
			</td>
		</tr>
<% '2014/07/10 Add End%>
		<tr>
			<td nowrap width="160px" align="left" class="tdHead">
				<font class="font01">ダウンロードパターン指定</font>
			</td>
			<td nowrap align="left">
				<select name="selPatter" id="selPatter" style="width:100%">
					<%For xIdx = 0 To apintPatternCnt-1%>
					<option value="<%= aparrPatternTbl(1,xIdx)%>"><%= aparrPatternTbl(0,xIdx)%></option>
					<%Next%>
				</select>
			</td>
		</tr>
		</table>
<% '2014/07/10 Add Start%>
<table align="center" width="90%" border="0" cellspacing="0" cellpadding="0">
<tr><td height="15px"></td></tr>
<tr>
<td>
        <font color="red">
        ※基本パターン：ASPITで設定した基本のダウンロードパターン<BR>
        ※自社登録パターン：自社で登録したダウンロードパターン<BR>
<% If Trim(CStr(Session("wk_ComType"))) = CON_SIIRE Then %>
        ※共通パターン：外食企業が登録した共通のダウンロードパターン<BR>
<% End If  %>
        </font>
</td>
</tr>
</table>
<% '2014/07/10 Add End%>        
	</td>
</tr>
<tr height="*">
	<td style="text-align:center; vertical-align:middle;">
		<input type="button" value="ﾀﾞｳﾝﾛｰﾄﾞ" style="width:120px;height:23px;background-color:tomato;color:white;" onclick="afOnClickDownload();">
	</td>
</tr>
<%'********** 呼び出し元画面に入力された検索条件を保持 **********%>
<form action="popDownload.asp" method="POST" name="frmReload" action="_self">
	<input type="hidden" name="hidFlgPhase"          value="1">
	<input type="hidden" name="hidDownloadPtID"      value="">
	<input type="hidden" name="hidDownloadPtName"    value="">
	<input type="hidden" name="hidSysDate"           value="<%= apstrSysDate%>">
	<input type="hidden" name="hidNewSysDate"        value="<%= apstrNewSysDate%>">
	<input type="hidden" name="selKigyo"             value="<%= Trim(CStr(Request("selKigyo")))%>">
	<input type="hidden" name="txtGFoodCDFr"         value="<%= Trim(CStr(Request("txtGFoodCDFr")))%>">
	<input type="hidden" name="txtGFoodCDTo"         value="<%= Trim(CStr(Request("txtGFoodCDTo")))%>">
	<input type="hidden" name="txtGFoodName"         value="<%= Trim(CStr(Request("txtGFoodName")))%>">
	<input type="hidden" name="txtKFoodCDFr"         value="<%= Trim(CStr(Request("txtKFoodCDFr")))%>">
	<input type="hidden" name="txtKFoodCDTo"         value="<%= Trim(CStr(Request("txtKFoodCDTo")))%>">
	<input type="hidden" name="txtKFoodName"         value="<%= Trim(CStr(Request("txtKFoodName")))%>">
	<input type="hidden" name="selSiire"             value="<%= Trim(CStr(Request("selSiire")))%>">
	<input type="hidden" name="selMacroTax"          value="<%= Trim(CStr(Request("selMacroTax")))%>">
	<input type="hidden" name="rdoShohinExist"       value="<%= Trim(CStr(Request("rdoShohinExist")))%>">
	<input type="hidden" name="chkOnlySelfRegist"    value="<%= Trim(CStr(Request("chkOnlySelfRegist")))%>">
	<input type="hidden" name="chkAddNotHandling"    value="<%= Trim(CStr(Request("chkAddNotHandling")))%>">
	<input type="hidden" name="txtMakerPrivateCDFr"  value="<%= Trim(CStr(Request("txtMakerPrivateCDFr")))%>">
	<input type="hidden" name="txtMakerPrivateCDTo"  value="<%= Trim(CStr(Request("txtMakerPrivateCDTo")))%>">
	<input type="hidden" name="txtCommonGoodsCDFr"   value="<%= Trim(CStr(Request("txtCommonGoodsCDFr")))%>">
	<input type="hidden" name="txtCommonGoodsCDTo"   value="<%= Trim(CStr(Request("txtCommonGoodsCDTo")))%>">
	<input type="hidden" name="txtShohinName"        value="<%= Trim(CStr(Request("txtShohinName")))%>">
	<input type="hidden" name="rdoShohinName"        value="<%= Trim(CStr(Request("rdoShohinName")))%>">
	<input type="hidden" name="txtKikaku"            value="<%= Trim(CStr(Request("txtKikaku")))%>">
	<input type="hidden" name="rdoKikaku"            value="<%= Trim(CStr(Request("rdoKikaku")))%>">
	<input type="hidden" name="hidMakerName"         value="<%= Trim(CStr(Request("hidMakerName")))%>">
	<input type="hidden" name="hidJICFS"             value="<%= Trim(CStr(Request("hidJICFS")))%>">
	<input type="hidden" name="hidJICFSName"         value="<%= Trim(CStr(Request("hidJICFSName")))%>">
	<input type="hidden" name="selAllergen"          value="<%= Trim(CStr(Request("selAllergen")))%>">
	<input type="hidden" name="chkAllergen"          value="<%= Trim(CStr(Request("chkAllergen")))%>">
	<input type="hidden" name="chkContami"           value="<%= Trim(CStr(Request("chkContami")))%>">
	<input type="hidden" name="checkAllergen"        value="<%= Trim(CStr(Request("checkAllergen")))%>">
	<input type="hidden" name="selGensanCu"          value="<%= Trim(CStr(Request("selGensanCu")))%>">
	<input type="hidden" name="txtGensanCu"          value="<%= Trim(CStr(Request("txtGensanCu")))%>">
	<input type="hidden" name="chkGensanCu"          value="<%= Trim(CStr(Request("chkGensanCu")))%>">
	<input type="hidden" name="txtGenzairyo"         value="<%= Trim(CStr(Request("txtGenzairyo")))%>">
	<input type="hidden" name="rdoGenzairyo"         value="<%= Trim(CStr(Request("rdoGenzairyo")))%>">
	<input type="hidden" name="txtGenzairyoGensanCu" value="<%= Trim(CStr(Request("txtGenzairyoGensanCu")))%>">
	<input type="hidden" name="rdoGenzairyoGensanCu" value="<%= Trim(CStr(Request("rdoGenzairyoGensanCu")))%>">
	<input type="hidden" name="selShgenryo"          value="<%= Trim(CStr(Request("selShgenryo")))%>">
	<input type="hidden" name="txtLastUpdateYear"    value="<%= Trim(CStr(Request("txtLastUpdateYear")))%>">
	<input type="hidden" name="selLastUpdateMonth"   value="<%= Trim(CStr(Request("selLastUpdateMonth")))%>">
	<input type="hidden" name="selLastUpdateDay"     value="<%= Trim(CStr(Request("selLastUpdateDay")))%>">
	<input type="hidden" name="chkMustItemInputed"   value="<%= Trim(CStr(Request("chkMustItemInputed")))%>">
	<input type="hidden" name="chkMustItemUnInputed" value="<%= Trim(CStr(Request("chkMustItemUnInputed")))%>">
	<input type="hidden" name="chkMustItemAnother"   value="<%= Trim(CStr(Request("chkMustItemAnother")))%>">
	<input type="hidden" name="rdoDlPattern"         value="<%= Trim(CStr(Request("rdoDlPattern")))%>">
	<input type="hidden" name="rdoSansyou"         	 value="<%= Trim(CStr(Request("rdoSansyou")))%>">
	<input type="hidden" name="K_KijunDay_Year"      value="<%= Trim(CStr(Request("K_KijunDay_Year")))%>">
	<input type="hidden" name="K_KijunDay_Month"     value="<%= Trim(CStr(Request("K_KijunDay_Month")))%>">
	<input type="hidden" name="K_KijunDay_Day"       value="<%= Trim(CStr(Request("K_KijunDay_Day")))%>">
	<input type="hidden" name="chkOnlySelfRegist1"   value="<%= Trim(CStr(Request("chkOnlySelfRegist1")))%>">
	<input type="hidden" name="chkOnlySelfRegist2"   value="<%= Trim(CStr(Request("chkOnlySelfRegist2")))%>">
	<input type="hidden" name="chkOnlySelfRegist3"   value="<%= Trim(CStr(Request("chkOnlySelfRegist3")))%>">
	<input type="hidden" name="G_Kijyun_Year"        value="<%= Trim(CStr(Request("G_Kijyun_Year")))%>">
	<input type="hidden" name="G_Kijyun_Month"       value="<%= Trim(CStr(Request("G_Kijyun_Month")))%>">
	<input type="hidden" name="G_Kijyun_Day"         value="<%= Trim(CStr(Request("G_Kijyun_Day")))%>">
	<input type="hidden" name="rdoMakerPrivateCD"    value="<%= Trim(CStr(Request("rdoMakerPrivateCD")))%>">
	<input type="hidden" name="rdoCommonGoodsCD"     value="<%= Trim(CStr(Request("rdoCommonGoodsCD")))%>">
	<input type="hidden" name="hidKikanKbn"          value="<%= Trim(CStr(Request("hidKikanKbn")))%>">
	<input type="hidden" name="hidKikanFrom_Year"    value="<%= Trim(CStr(Request("hidKikanFrom_Year")))%>">
	<input type="hidden" name="hidKikanFrom_Month"   value="<%= Trim(CStr(Request("hidKikanFrom_Month")))%>">
	<input type="hidden" name="hidKikanFrom_Day"     value="<%= Trim(CStr(Request("hidKikanFrom_Day")))%>">
	<input type="hidden" name="hidKikanTo_Year"      value="<%= Trim(CStr(Request("hidKikanTo_Year")))%>">
	<input type="hidden" name="hidKikanTo_Month"     value="<%= Trim(CStr(Request("hidKikanTo_Month")))%>">
	<input type="hidden" name="hidKikanTo_Day"       value="<%= Trim(CStr(Request("hidKikanTo_Day")))%>">
	<input type="hidden" name="hidChiku"             value="<%= Trim(CStr(Request("hidChiku")))%>">
	<input type="hidden" name="hidGyotai"            value="<%= Trim(CStr(Request("hidGyotai")))%>">
	<input type="hidden" name="hidTenpo"             value="<%= Trim(CStr(Request("hidTenpo")))%>">
	<input type="hidden" name="hidBumon"             value="<%= Trim(CStr(Request("hidBumon")))%>">
</form>
</table>
</body>
</html>
<%'↓↓↓↓↓ Java Script ↓↓↓↓↓%>
<script language="javascript">
<!--

// 『ﾀﾞｳﾝﾛｰﾄﾞ』押下時処理
function afOnClickDownload()
{
    // 選択パターンのIDをフォームにセット
    var xObj = document.getElementById('selPatter');
    //入力チェック
    if (xObj.selectedIndex < '0')
    {
	alert('ダウンロードパターンが指定されていません');
	return false;
    }
    document.frmReload.hidDownloadPtID.value = xObj[xObj.selectedIndex].value;	
    // フォームをサブミット
    document.frmReload.submit();
}
<%'2014/07/10 Add Start %>
// ｽﾃｰﾀｽｳｨﾝﾄﾞｳから進捗ﾊﾟｰｾﾝﾄを渡す
function rdoDlPatternChange()
{

    var DlPattern = document.getElementsByName("rdoDlPattern")
    var i
    for(i=0;i<DlPattern.length;i++)
    {
        if(DlPattern[i].checked){
            break;
        }
    }
    frmReload.hidFlgPhase.value=0
    frmReload.rdoDlPattern.value=DlPattern[i].value
	document.frmReload.submit();
}
<%'2014/07/10 Add End %>

-->
</script>
<%
End Sub
%>


<%
Sub asCreate_HTML2()
'************************************************************************
'*  関数名　　: asCreate_HTML2() 
'*  版数　　　: 001
'*  機能概要　: 画面表示(ダウンロード処理中)
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
%>
<body style="text-align:center;" <%If apstrPhase = "1" Then Response.Write("onload=""csOpenStatusWin();""") End If%>>
<form action="popDownload.asp" method="POST" name="frmReload" action="_self">
	<input type="hidden" name="hidFlgPhase"          value="2">
	<input type="hidden" name="hidPercent"           value="0">
	<input type="hidden" name="hidSysDate"           value="<%= apstrSysDate%>">
	<input type="hidden" name="hidNewSysDate"        value="<%= apstrNewSysDate%>">
</form>
</body>
</html>
<%'↓↓↓↓↓ Java Script ↓↓↓↓↓%>
<script language="javascript">
<!--

// ﾀﾞｳﾝﾛｰﾄﾞ押下時、ｽﾃｰﾀｽｳｨﾝﾄﾞｳをﾎﾟｯﾌﾟｱｯﾌﾟ表示
function csOpenStatusWin()
{
	var url
	var option
	var intLeft
	var intTop

	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0) intTop = 0;
	
	url = '../../../food/common/status.asp';
	url = url + '?int_SessionID=' + '<%= Session.SessionID%>';
	url = url + '&str_creDate=' + '<%= apstrNewSysDate%>';
	url = url + '&int_count=5';
	url = url + '&str_exe=fmp080 <%= Session.SessionID%>,<%= apstrNewSysDate%>,<%= ASPIT_TYPE%>';
	url = url + '&str_style=../../Safetyfood/common/ss_fm.css';
	
	option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ',';
	option = option + 'toolbar=no,menubar=no,scrollbar=no,';
	option = option + 'status=no,location=no,resizable=yes';

	subWin = window.open(url,'subWindowDownload',option);

}

// ｽﾃｰﾀｽｳｨﾝﾄﾞｳから進捗ﾊﾟｰｾﾝﾄを渡す
function csExecute(xPercent)
{
	document.frmReload.hidPercent.value = xPercent;
	document.frmReload.submit();	
}
-->
</script>
<%
End Sub
%>

<%
Sub asMsg_HTML()
'************************************************************************
'*  関数名　　: asMsg_HTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージ表示用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xstrMsg	'ﾒｯｾｰｼﾞ
	Dim xblnDownload
	xblnDownload = False
	
	Select Case apintErrCd
		Case 1
			xstrMsg = "正常にファイルが作成されました"
		Case 9
			xstrMsg = "抽出対象データが存在しません"
		Case 50
			xstrMsg = "表示可能なダウンロードパターンが設定されていません"
		Case 60
			xstrMsg = "選択したダウンロードパターンは既に他ユーザによって削除されています。"
		Case 80
			xstrMsg = "自動ダウンロードの登録可能数を超えています"
		Case 99
			xstrMsg = "データベースエラー(管理者に問い合わせてください)"
		Case 200
			xstrMsg = ""
			xstrMsg = xstrMsg & apstrAutoDLTime & "に自動で処理されます"
			xstrMsg = xstrMsg & "<br><br><br>"
			xstrMsg = xstrMsg & "上記時間以降、ﾀﾞｳﾝﾛｰﾄﾞ履歴画面よりﾀﾞｳﾝﾛｰﾄﾞしてください<br><br>"
			xstrMsg = xstrMsg & "※上記時間は処理開始時間です。完了時間では<br>"
			xstrMsg = xstrMsg & "ございませんので御注意ください。<br>"
		'↓バッチ処理結果
		Case P_CON_STATUS_SUCCESS
			xstrMsg = "正常にファイルが作成されました"
			xblnDownload = True
			
		Case P_CON_STATUS_NODATA
			xstrMsg = "検索データはありませんでした"
		Case P_CON_STATUS_MST_DEL
			xstrMsg = "選択したダウンロードパターンは既に他ユーザによって削除されています。"
		Case P_CON_STATUS_LIMIT_OVER
			xstrMsg = "検索結果がダウンロード可能数をオーバーしています。<br>絞り込み条件を変更し、再度ダウンロードしてください。"
		Case P_CON_STATUS_ERR
			xstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select	
%>
<body <%If xblnDownload Then%> onload="document.frmDownload.submit();"<%End If%>>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center" height="60%">
	<td nowrap align="center">
		<center>
		<font color="red"><strong><%=xstrMsg%></strong></font></center>
	</td>
</tr>
<tr height="*">
	<td style="text-align:center; vertical-align:middle;">
		<input type="button" value="閉じる" style="width:120px;height:23px;background-color:tomato;color:white;" onclick="winClose();">
	</td>
</tr>
</table>
<form action="popDownload.asp" method="POST" name="frmDownload" action="_self">
	<input type="hidden" name="hidFlgPhase"   value="3">
	<input type="hidden" name="hidSysDate"    value="<%= apstrSysDate%>">
	<input type="hidden" name="hidNewSysDate" value="<%= apstrNewSysDate%>">
</form>
</body>
</html>
<% 
End Sub
%>