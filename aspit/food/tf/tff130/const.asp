<!-- const.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tff130/error.asp"-->
<%
'************************************************************************
'*  ファイル名　　: const.asp
'*  機能概要　　　: 共通定数変数の設定
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
%>

<%
'◆◆定数宣言◆◆
Const P_CON_TITLE_1 = "小口現金伝票一覧"
Const P_CON_TITLE_2 = "小口現金伝票入力"

Const P_CON_HONBU = "TFF130" 'プログラムID(本部、店舗)
Const P_CON_SEE   = "TFF131" 'プログラムID(ジー)
Const P_CON_SOR   = "TFF132" 'プログラムID(ザー)
Const P_CON_SVR   = "TFF133" 'プログラムID(SVR)

'Phaseの定数
Const P_CON_PHASE_SEARCH    = "1"	'検索実行
Const P_CON_PHASE_PREVIEW   = "2"	'プレビュー
Const P_CON_PHASE_MEISAI    = "3"	'明細表示
Const P_CON_PHASE_PDFALL    = "4"	'PDF全表示
Const P_CON_PHASE_PDFSELECT = "5"	'PDF選択表示
Const P_CON_PHASE_NEW       = "6"	'新規作成画面表示
Const P_CON_PHASE_UPDATE    = "7"	'伝票更新画面表示
Const P_CON_PHASE_BACK      = "8"	'戻るボタン押下処理
Const P_CON_PHASE_KAKUTEI   = "9"	'確定ボタン押下処理
Const P_CON_PHASE_KOUSHIN   = "10"	'更新ボタン押下処理

'エラーコード定数
Const P_CON_ERR_M_KOGUCHI_NONE = "1"	'M_小口現金基本が無し
Const P_CON_ERR_M_TENPO_NONE   = "2"	'M_店舗が無し
Const P_CON_ERR_M_KAMOKU_NONE  = "3"	'M_小口現金科目が無し
Const P_CON_ERR_DENPYO_NONE    = "4"	'対象伝票が存在しない
Const P_CON_ERR_DATA_NONE      = "10"	'データ無し
Const P_CON_ERR_DATA_KAKUTEI   = "11"	'確定処理が正常終了
Const P_CON_ERR_DATA_KOUSHIN   = "12"	'更新処理が正常終了
Const P_CON_ERR_SHIME_ZUMI     = "13"	'既に締済み
Const P_CON_ERR_KAKUTEI_ZUMI   = "14"	'既に確定済み
Const P_CON_ERR_DB_ERROR       = "99"	'DBエラー

'タイトル
Dim apstrTitle

'SESSION情報
Dim aplngLogonKigyoCd	'ログイン企業CD
Dim aplngTenpoCd		'ログイン店舗CD
Dim apstrLogonUserId	'ログインユーザID
Dim apintFcMode			'FCモード[0:本部・店舗 / 1:ジー / 2:ザー / 3:SVR]
Dim apintTenpoKbn		'9:全て

'検索・明細共通
Dim apstrPhase		'フェーズ
Dim apintErrCd		'エラーコード
Dim apstrErrMsg		'エラーメッセージ(個別に設定したい場合)
Dim apstrKitenbi	'基点日(閉店店舗用)
%>

<%
Function afGetTenpoCd(ByVal vKigyoCode, ByVal vTenpoIndx, ByRef rTenpoCode)
'************************************************************************
'*  関数名　　　: Function afGetTenpoCd()
'*  機能概要　　: 店舗INDEXから店舗CDを取得
'*  引数　　　　: vKigyoCode : 選択企業CD
'*  　　　　　　: vTenpoIndx : 選択店舗Index
'*  　　　　　　: rTenpoCode : 店舗CD
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetTenpoCd = False

	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", vKigyoCode, vTenpoIndx)
	xSql = xSql & "       ) WK_選択店舗"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTenpoCd(const.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DENPYO_NONE
			Exit Function
		Case SQL_SUCCESS
			rTenpoCode = xData(1,0)
	End Select

	afGetTenpoCd = True

End Function
%>

<%
Function afGetLastShimeDate(ByVal vKigyoCode, ByVal vTenpoCode, ByRef rShimeDate)
'************************************************************************
'*  関数名　　　: Function afGetLastShimeDate()
'*  機能概要　　: 最終締日の取得処理
'*  引数　　　　: vKigyoCode : 企業CD
'*  　　　　　　: vTenpoCode : 店舗CD
'*  　　　　　　: rShimeDate : 締日
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetLastShimeDate = False

	xSql = ""
	xSql = xSql & " SELECT ISNULL(MAX(F_小口現金締F.締年月日),'0000/00/00') "
	xSql = xSql & "   FROM F_小口現金締F "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "    AND 店舗CD = " & vTenpoCode
	Select Case cfGetSearchData(xSql, rShimeDate, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetLastShimeDate(const.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			rShimeDate = "0000/00/00"
		Case SQL_SUCCESS
	End Select

	afGetLastShimeDate = True

End Function
%>

<%
Function afGetZandaka(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vDenpyoNo, ByVal vDate, ByRef rZandaka)
'************************************************************************
'*  関数名　　　: Function afGetZandaka()
'*  機能概要　　: 残高データ取得処理(※画面上に表示されている値は含まない計算結果)
'*  引数　　　　: vKigyoCd  : 企業CD
'*  　　　　　　: vTenpoCd  : 店舗CD
'*  　　　　　　: vDenpyoNo : 伝票番号
'*  　　　　　　: vDate     : 年月日
'*  　　　　　　: rZandaka  : 取得した残高金額
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetZandaka = False

	xSql = ""
	xSql = xSql & "SELECT ISNULL(SUM(残高), 0) "
	xSql = xSql & "  FROM ( "
	'＋前回締時の当月残高
	xSql = xSql & "SELECT ISNULL(当月残高,0) AS 残高 "
	xSql = xSql & "  FROM F_小口現金締F "
	xSql = xSql & " WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "   AND 店舗CD = " & vTenpoCd
	xSql = xSql & "   AND 締年月日 = (SELECT ISNULL(MAX(締年月日), '0000/00/00') "
	xSql = xSql & "                     FROM F_小口現金締F "
	xSql = xSql & "                    WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "                      AND 店舗CD = " & vTenpoCd & ") "
	'＋前回締後、入金額
	xSql = xSql & "UNION ALL "
	xSql = xSql & "SELECT ISNULL(SUM(CONVERT(money,金額)), 0) AS 残高 "
	xSql = xSql & "  FROM F_小口現金入金F "
	xSql = xSql & " WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "   AND 店舗CD = " & vTenpoCd
	xSql = xSql & "   AND 年月日 > (SELECT ISNULL(MAX(締年月日), '0000/00/00') "
	xSql = xSql & "                   FROM F_小口現金締F "
	xSql = xSql & "                  WHERE 企業CD = " & vKigyoCd 
	xSql = xSql & "                    AND 店舗CD = " & vTenpoCd & ") "
	'－前回締後、出金額
	xSql = xSql & "UNION ALL "
	xSql = xSql & "SELECT -ISNULL(SUM(金額), 0) AS 残高 "
	xSql = xSql & "  FROM F_小口現金出金F "
	xSql = xSql & " WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "   AND 店舗CD = " & vTenpoCd
	xSql = xSql & "   AND 年月日 > (SELECT ISNULL(MAX(締年月日), '0000/00/00') "
	xSql = xSql & "                   FROM F_小口現金締F "
	xSql = xSql & "                  WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "                    AND 店舗CD = " & vTenpoCd & ") "
	If vDenpyoNo <> "" Then
		xSql = xSql & " AND NOT (    企業CD = " & vKigyoCd
		xSql = xSql & "          AND 店舗CD = " & vTenpoCd
		xSql = xSql & "          AND 伝票番号 = " & vDenpyoNo
		xSql = xSql & "          AND 年月日   = '" & vDate & "' ) "
	End If
	xSql = xSql & "       ) AS WF_残高"
	Select Case cfGetSearchData(xSql, rZandaka, false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetZandaka(const.asp):"& err.description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			rZandaka = 0
		Case SQL_SUCCESS
	End Select

	afGetZandaka = True

End Function
%>