<%@ Language=VBScript %>
<% Option Explicit %>
<!-- meisai.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tff130/const.asp"-->
<!--#INCLUDE FILE="../tff130/meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'*                : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*                : Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"

'【帳票関連の変数】
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'【検索部の引継】
Dim apstrDateKubun		'購入日区分[0:単日指定 /1:範囲指定]
Dim apstrDateFrom		'購入日(From)
Dim apstrDateTo			'購入日(To)
Dim apstrSelKigyoCd		'選択企業CD
Dim apstrSelTenpoIdx	'選択店舗INDEX
Dim apstrKounyuNm		'購入先名
Dim apstrDenpyoNumFrom	'伝票番号(From)
Dim apstrDenpyoNumTo	'伝票番号(To)
Dim apstrKakunin		'確認
Dim apstrJigyosha		'事業者情報

'【明細部の変数】
Dim apstrSessionId	'SESSIONID
Dim apstrCreateDate	'作成日時
Dim aplngMeisaiTenpoCnt		'明細店舗リスト件数
Dim apstrMeisaiTenpoList()	'明細店舗リスト
Dim apstrMeisaiTenpoCd		'選択店舗リスト値[企業CD＋店舗CD]
Dim apstrMeisaiCnt			'明細データ件数
Dim apstrMeisaiData()		'明細データ
Const P_CON_DATA_KIGYO_CD     = 0	'企業CD
Const P_CON_DATA_KIGYO_NM     = 1	'企業名称L or 企業名称R
Const P_CON_DATA_TENPO_CD     = 2	'店舗CD
Const P_CON_DATA_TENPO_NM     = 3	'店舗名称
Const P_CON_DATA_DISP_FLG     = 4	'表示ﾌﾗｸﾞ
Const P_CON_DATA_KOUNYU_DATE  = 5	'購入日
Const P_CON_DATA_DENPYO_NM    = 6	'伝票番号
Const P_CON_DATA_ROW_NUM      = 7	'行番号
Const P_CON_DATA_KOUNYU_NM    = 8	'購入先名
Const P_CON_DATA_SUM_KINGAKU  = 9	'購入金額計
Const P_CON_DATA_KAKUNIN      = 10	'確認状態
Const P_CON_DATA_KAMOKU_NM    = 11	'科目名
Const P_CON_DATA_ITEM_NM      = 12	'品目
Const P_CON_DATA_KINGAKU      = 13	'購入金額
Const P_CON_DATA_AMOUNT       = 14	'数量
Const P_CON_DATA_SHIME_FLG    = 15	'締ﾌﾗｸﾞ
Const P_CON_DATA_MOTO_KAKUNIN = 16	'元確認状態
Const P_CON_DATA_JIGYOSHA     = 17	'事業者情報
Dim apstrMeisaiHenkouFlag	'変更フラグ
Dim apstrSystemDate			'システム日付
Dim aplngZandaka			'残高金額


	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	If apintErrCd <> 0 Then
		'エラー画面表示
		Select Case apstrPhase
			Case P_CON_PHASE_PDFALL, P_CON_PHASE_PDFSELECT
				Call asMakeErrorHtmlForOnlyMessage()
			Case Else
				Call asMakeErrorHtml()
		End Select
	End If


Sub asMain()

Dim objBASP

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Exit Sub
	End If


	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")
	
	'フェーズ決定
	apstrPhase = CStr(Trim(Request("processing")))

	'引継項目(検索部)
	Set objBASP = Server.CreateObject("BASP21")
	apstrDateKubun     = CStr(Trim(Request("rdoKounyuDateKubun")))	'購入日区分[0:単日指定 /1:範囲指定]
	apstrDateFrom      = CStr(Trim(Request("KounyuDateFrom")))	'購入日(From)
	apstrDateTo        = CStr(Trim(Request("KounyuDateTo")))	'購入日(To)
	apstrSelKigyoCd    = CStr(Trim(Request("selKigyo")))	'選択企業CD
	apstrSelTenpoIdx   = CStr(Trim(Request("selTenpo")))	'選択店舗INDEX
	apstrKounyuNm      = objBASP.Base64(Trim(CStr(Request("txtKounyuSaki"))), 5)	'購入先名
	apstrDenpyoNumFrom = CStr(Trim(Request("txtDenpyoFr")))	'伝票番号(From)
	apstrDenpyoNumTo   = CStr(Trim(Request("txtDenpyoTo")))	'伝票番号(To)
	apstrKakunin       = CStr(Trim(Request("rdoKakunin")))	'確認
	apstrJigyosha      = CStr(Trim(Request("rdoJigyosha")))	'事業者情報
	apstrKitenbi       = CStr(Trim(Request("KitenDay")))
	If apstrSelTenpoIdx = "0" Or CStr(Session("wk_ComType")) = CON_TENPO Then
		'選択無し時または店舗ログイン時は、閉店店舗も見るように、基点日をクリア
		apstrKitenbi = ""
	End If
	Set objBASP = Nothing

	'引継項目(明細部)
	apstrSessionId  = CStr(Trim(Request("hidSessionId")))
	apstrCreateDate = CStr(Trim(Request("hidCreateDate")))
	If apstrSessionId = "" Then
		apstrSessionId  = Session.SessionID		'SESSIONID
	End If
	If apstrCreateDate = "" Then
		apstrCreateDate = cfSetDatetime()		'作成日時
	End If
	apstrMeisaiTenpoCd = CStr(Trim(Request("selMeisaiTenpo")))	'選択店舗リスト

	'システム日付
	apstrSystemDate = cfSetDatetime()


	'◆◆ワークデータ作成・更新◆◆
	Select Case apstrPhase
		Case P_CON_PHASE_SEARCH, P_CON_PHASE_PREVIEW
			'操作監視履歴(検索開始)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteLog(False, apstrSystemDate)
			End If
			'ワーク作成
			If Not afInsertWorkTable() Then
				Exit Sub
			End If

		Case P_CON_PHASE_MEISAI, P_CON_PHASE_KAKUTEI
			'ワーク更新
			If Not afUpdateWorkTable() Then
				Exit Sub
			End If
	End Select

	'◆◆データ更新◆◆
	Select Case apstrPhase
		Case P_CON_PHASE_KAKUTEI
			'確認フラグの登録
			If Not afUpdateKakuteiFlag() Then
				Exit Sub
			End If
			apintErrCd = P_CON_ERR_DATA_KAKUTEI
	End Select

	'◆◆データ取得◆◆
	Select Case apstrPhase
		Case P_CON_PHASE_SEARCH
			'店舗リストを取得
			If Not afGetMeisaiTenpoList() Then
				Exit Sub
			End If

		Case P_CON_PHASE_MEISAI
			'残高データを取得
			If Not afGetZandaka(CLng(Left(apstrMeisaiTenpoCd, 8)), CLng(Right(apstrMeisaiTenpoCd, 4)), "", "", aplngZandaka) Then
				Exit Sub
			End If
			'明細画面データを取得
			If Not afGetMeisaiData() Then
				Exit Sub
			End If
			'変更フラグ取得
			If Not afGetMeisaiHenkouFlag() Then
				Exit Sub
			End If
	End Select

	'◆◆データ表示◆◆
	Select Case apstrPhase
		Case P_CON_PHASE_SEARCH
			'HTML(店舗リスト)作成
			Call asCreateHtml_Jouken()
			'JavaScript関数作成
			Call asJavaScript_MeisaiJoken()

		Case P_CON_PHASE_MEISAI
			'HTML(明細画面)作成
			If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
				Call asMakeHtml_MeisaiData_PCTablet()
			Else
				Call asMakeHtml_MeisaiData_SmartPhone()
			End If
			'JavaScript関数作成
			Call asJavaScript_MeisaiMeisai()

		Case P_CON_PHASE_PREVIEW, P_CON_PHASE_PDFALL, P_CON_PHASE_PDFSELECT
			'PDF出力
			If Not afReportHTML() Then
				Exit Sub
			End If
	End Select

End Sub
%>

<%
Function afInsertWorkTable()
'************************************************************************
'*  関数名　　: Function afInsertWorkTable()
'*  機能概要　: 対象の小口現金伝票をワークに登録
'*  引数　　　: 無し
'*  戻り値　　: True 成功 / False 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xSql
Dim xCnt

Dim xJoinSql
Dim xItemKigyoCD_L
Dim xItemKigyoNM_L
Dim xItemKigyoNM_R
Dim xItemTenpoNM

On Error Resume Next

	afInsertWorkTable = False

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(Session("wk_ComCD")), Trim(Session("wk_BrcCD")), Trim(Session("wk_ComType")), "F_小口現金出金F", "企業CD", "店舗CD" _
						, xJoinSql, xItemKigyoCD_L, xItemKigyoNM_L, xItemKigyoNM_R, xItemTenpoNM, False) Then
		Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	'----------------------------------------------
	'　ワーク作成
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO SVF_小口現金伝票一覧"
	xSql = xSql & "     ( SESSIONID "
	xSql = xSql & "     , 作成日時 "
	xSql = xSql & "     , 企業CD "
	xSql = xSql & "     , 企業CDL "
	xSql = xSql & "     , 企業名称L "
	xSql = xSql & "     , 企業名称R "
	xSql = xSql & "     , 店舗CD "
	xSql = xSql & "     , 店舗名称 "
	xSql = xSql & "     , 表示ﾌﾗｸﾞ "
	xSql = xSql & "     , 購入日 "
	xSql = xSql & "     , 伝票番号 "
	xSql = xSql & "     , 行番号 "
	xSql = xSql & "     , 購入先名 "
	xSql = xSql & "     , 購入金額計 "
	xSql = xSql & "     , 確認状態 "
	xSql = xSql & "     , 科目名 "
	xSql = xSql & "     , 品目 "
	xSql = xSql & "     , 購入金額 "
	xSql = xSql & "     , 数量 "
	xSql = xSql & "     , 締ﾌﾗｸﾞ "
	xSql = xSql & "     , 変更ﾌﾗｸﾞ "
	xSql = xSql & "     , 事業者情報区分 "
	xSql = xSql & "     , 消費税率区分 "
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & apstrSessionId & "' AS SESSIONID "
	xSql = xSql & "     , '" & apstrCreateDate & "' AS 作成日時 "
	xSql = xSql & "     , F_小口現金出金F.企業CD "
	xSql = xSql & "     ," & xItemKigyoCD_L & " AS 企業CDL"
	xSql = xSql & "     ," & xItemKigyoNM_L & " AS 企業名称L"
	xSql = xSql & "     ," & xItemKigyoNM_R & " AS 企業名称R"
	xSql = xSql & "     , F_小口現金出金F.店舗CD "
	xSql = xSql & "     ," & xItemTenpoNM   & " AS 店舗名称 "
	xSql = xSql & "     , F_小口現金出金F.表示ﾌﾗｸﾞ "
	xSql = xSql & "     , F_小口現金出金F.年月日 "
	xSql = xSql & "     , F_小口現金出金F.伝票番号 "
	xSql = xSql & "     , F_小口現金出金F.行番号 "
	xSql = xSql & "     , ISNULL(F_小口現金出金F.購入先名, '') AS 購入先名 "
	xSql = xSql & "     , ISNULL(F_小口現金出金F.金額, 0) AS 購入金額計 "
	xSql = xSql & "     , ISNULL(F_小口現金出金F.確定ﾌﾗｸﾞ, 0) AS 確定ﾌﾗｸﾞ "
	xSql = xSql & "     , ISNULL(M_小口現金科目.科目名称, '') AS 科目名称 "
	xSql = xSql & "     , ISNULL(F_小口現金出金F.品目, '') AS 品目 "
	xSql = xSql & "     , F_小口現金出金F.金額 "
	xSql = xSql & "     , F_小口現金出金F.数量 "
	xSql = xSql & "     , CASE WHEN F_小口現金出金F.年月日 <= ISNULL(F_小口現金締F.締年月日,'0000/00/00') "
	xSql = xSql & "            THEN 1 ELSE 0 END AS 締済ﾌﾗｸﾞ "
	xSql = xSql & "     , 0 AS 変更ﾌﾗｸﾞ "
	xSql = xSql & "     , ISNULL(WK_小口現金出金明細.事業者情報区分, WK_小口現金出金ヘッダー.事業者情報区分) AS 事業者情報区分 "
	xSql = xSql & "     , ISNULL(WK_小口現金出金明細.消費税率区分, 0) AS 消費税率区分 "
	xSql = xSql & "  FROM (SELECT 企業CD "
	xSql = xSql & "             , 店舗CD "
	xSql = xSql & "             , 年月日 "
	xSql = xSql & "             , 伝票番号 "
	xSql = xSql & "             , 0 AS 行番号 "
	xSql = xSql & "             , '' AS 品目 "
	xSql = xSql & "             , ISNULL(購入先名, '') AS 購入先名 "
	xSql = xSql & "             , 0 AS 科目CD "
	xSql = xSql & "             , 0 AS 数量 "
	xSql = xSql & "             , SUM(金額) AS 金額 "
	xSql = xSql & "             , ISNULL(確定ﾌﾗｸﾞ,0) AS 確定ﾌﾗｸﾞ "
	xSql = xSql & "             , 1 AS 表示ﾌﾗｸﾞ "
	xSql = xSql & "         FROM F_小口現金出金F "
	If CStr(apstrSelKigyoCd) <> "0" Then
		xSql = xSql & "    WHERE 企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & "        GROUP BY 企業CD "
	xSql = xSql & "               , 店舗CD "
	xSql = xSql & "               , 年月日 "
	xSql = xSql & "               , 伝票番号 "
	xSql = xSql & "               , ISNULL(購入先名, '') "
	xSql = xSql & "               , ISNULL(確定ﾌﾗｸﾞ,0) "
	xSql = xSql & "         UNION  "
	xSql = xSql & "        SELECT 企業CD "
	xSql = xSql & "             , 店舗CD "
	xSql = xSql & "             , 年月日 "
	xSql = xSql & "             , 伝票番号 "
	xSql = xSql & "             , 行番号 "
	xSql = xSql & "             , ISNULL(品目, '') AS 品目 "
	xSql = xSql & "             , ISNULL(購入先名, '') AS 購入先名 "
	xSql = xSql & "             , 科目CD "
	xSql = xSql & "             , 数量 "
	xSql = xSql & "             , 金額 "
	xSql = xSql & "             , ISNULL(確定ﾌﾗｸﾞ,0) AS 確定ﾌﾗｸﾞ "
	xSql = xSql & "             , 2 AS 表示ﾌﾗｸﾞ "
	xSql = xSql & "         FROM F_小口現金出金F "
	xSql = xSql & "        WHERE 科目CD <> 0 "
	If CStr(apstrSelKigyoCd) <> "0" Then
		xSql = xSql & "      AND 企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & "       ) AS F_小口現金出金F "
	'店舗絞込
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql &         cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, apstrSelKigyoCd, apstrSelTenpoIdx)
	xSql = xSql &              ") WK_SubQuery "
	xSql = xSql & "    ON F_小口現金出金F.企業CD = WK_SubQuery.企業CD "
	xSql = xSql & "   AND F_小口現金出金F.店舗CD = WK_SubQuery.店舗CD "
	xSql = xSql & "  LEFT JOIN (SELECT 企業CD, 店舗CD, MAX(締年月日) AS 締年月日"
	xSql = xSql & "               FROM F_小口現金締F"
	If CStr(apstrSelKigyoCd) <> "0" Then
		xSql = xSql & "          WHERE 企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & "              GROUP BY 企業CD, 店舗CD"
	xSql = xSql & "            ) AS F_小口現金締F"
	xSql = xSql & "    ON F_小口現金出金F.企業CD = F_小口現金締F.企業CD "
	xSql = xSql & "   AND F_小口現金出金F.店舗CD = F_小口現金締F.店舗CD "
	xSql = xSql & "  LEFT JOIN M_小口現金科目"
	xSql = xSql & "    ON F_小口現金出金F.企業CD = M_小口現金科目.企業CD"
	xSql = xSql & "   AND F_小口現金出金F.科目CD = M_小口現金科目.科目CD "
	xSql = xSql & "  LEFT JOIN F_小口現金出金F AS WK_小口現金出金明細 "
	xSql = xSql & "    ON WK_小口現金出金明細.企業CD = F_小口現金出金F.企業CD "
	xSql = xSql & "   AND WK_小口現金出金明細.店舗CD = F_小口現金出金F.店舗CD "
	xSql = xSql & "   AND WK_小口現金出金明細.年月日 = F_小口現金出金F.年月日 "
	xSql = xSql & "   AND WK_小口現金出金明細.伝票番号 = F_小口現金出金F.伝票番号 "
	xSql = xSql & "   AND WK_小口現金出金明細.行番号 = F_小口現金出金F.行番号 "
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "        SELECT "
	xSql = xSql & "            企業CD "
	xSql = xSql & "            ,店舗CD "
	xSql = xSql & "            ,年月日 "
	xSql = xSql & "            ,伝票番号 "
	xSql = xSql & "            ,事業者情報区分 "
	xSql = xSql & "        FROM "
	xSql = xSql & "            F_小口現金出金F "
	xSql = xSql & "        GROUP BY "
	xSql = xSql & "            企業CD "
	xSql = xSql & "            , 店舗CD "
	xSql = xSql & "            , 年月日 "
	xSql = xSql & "            , 伝票番号 "
	xSql = xSql & "            , 事業者情報区分 "
	xSql = xSql & "    ) AS WK_小口現金出金ヘッダー "
	xSql = xSql & "        ON WK_小口現金出金ヘッダー.企業CD = F_小口現金出金F.企業CD "
	xSql = xSql & "        AND WK_小口現金出金ヘッダー.店舗CD = F_小口現金出金F.店舗CD "
	xSql = xSql & "        AND WK_小口現金出金ヘッダー.年月日 = F_小口現金出金F.年月日 "
	xSql = xSql & "        AND WK_小口現金出金ヘッダー.伝票番号 = F_小口現金出金F.伝票番号 "

	'帳票表示設定
	xSql = xSql & xJoinSql
	'絞込み
	xSql = xSql & " WHERE 1 = 1 "
	If CStr(apstrSelKigyoCd) <> "0" Then
		xSql = xSql & " AND F_小口現金出金F.企業CD = " & apstrSelKigyoCd
	End If
	
	'購入日
	Select Case CStr(apstrDateKubun)
		Case "0"
			xSql = xSql & " AND F_小口現金出金F.年月日 = '" & apstrDateFrom & "'"
		Case "1"
			xSql = xSql & " AND F_小口現金出金F.年月日 BETWEEN '" & apstrDateFrom & "' AND '" & apstrDateTo & "'"
	End Select
	'購入先名（部分一致）
	If apstrKounyuNm <> "" Then
		xSql = xSql & " AND F_小口現金出金F.購入先名 LIKE '%" & apstrKounyuNm & "%'"
	End If
	'伝票番号
	If apstrDenpyoNumFrom <> "" Then
		xSql = xSql & " AND F_小口現金出金F.伝票番号 >= " & apstrDenpyoNumFrom
	End If
	If apstrDenpyoNumTo <> "" Then
		xSql = xSql & " AND F_小口現金出金F.伝票番号 <= " & apstrDenpyoNumTo
	End If
	'確認
	Select Case apstrKakunin
		Case "0"
			xSql = xSql & " AND F_小口現金出金F.確定ﾌﾗｸﾞ = 0 "
		Case "1"
			xSql = xSql & " AND F_小口現金出金F.確定ﾌﾗｸﾞ = 1 "
	End Select
	'事業者情報
	Select Case apstrJigyosha
		Case "0"
			xSql = xSql & " AND WK_小口現金出金ヘッダー.事業者情報区分 = 0 "
		Case "1"
			xSql = xSql & " AND WK_小口現金出金ヘッダー.事業者情報区分 = 1 "
		Case "2"
			xSql = xSql & " AND WK_小口現金出金ヘッダー.事業者情報区分 = 2 "
	End Select
	xSql = xSql & " ORDER BY F_小口現金出金F.店舗CD "
	xSql = xSql & "        , F_小口現金出金F.年月日 "
	xSql = xSql & "        , F_小口現金出金F.伝票番号 "
	'SQL実行
	objConn.execute xSql,xCnt
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If
	'検索データ無し
	If xCnt = 0 Then
		apintErrCd = P_CON_ERR_DATA_NONE
		Exit Function
	End If


	afInsertWorkTable = True

End Function
%>

<%
Function afUpdateWorkTable()
'************************************************************************
'*  関数名　　: Function afUpdateWorkTable()
'*  機能概要　: ワークテーブルの更新処理
'*  引数　　　: 無し
'*  戻り値　　: True 成功 / False 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xKigyo
Dim xTenpo
Dim xDenpyo
Dim xCheck
Dim xChange

On Error Resume Next

	afUpdateWorkTable = False

	If CStr(Trim(Request("hidChangeKubun"))) <> "" Then
		'変数のセット
		xKigyo  = CStr(Trim(Request("hidCsvKigyoCode")))
		xTenpo  = CStr(Trim(Request("hidCsvTenpoCode")))
		xDenpyo = CStr(Trim(Request("hidCsvDenpyoNum")))
		xCheck  = CStr(Trim(Request("hidCheckKakunin")))
		xChange = CStr(Trim(Request("hidChangeKubun")))
		'配列化
		xKigyo  = Split(xKigyo, ",")
		xTenpo  = Split(xTenpo, ",")
		xDenpyo = Split(xDenpyo, ",")
		xCheck  = Split(xCheck, ",")
		xChange = Split(xChange, ",")
		For xIdx = 0 To Ubound(xKigyo)
			'----------------------------------------------
			'　ワーク更新
			'----------------------------------------------
			xSql = ""
			xSql = xSql & " UPDATE SVF_小口現金伝票一覧"
			xSql = xSql & "    SET 確認状態 = " & xCheck(xIdx)
			xSql = xSql & "      , 変更ﾌﾗｸﾞ = " & xChange(xIdx)
			xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "' "
			xSql = xSql & "    AND 作成日時  = '" & apstrCreateDate & "' "
			xSql = xSql & "    AND 企業CD    = " & xKigyo(xIdx)
			xSql = xSql & "    AND 店舗CD    = " & xTenpo(xIdx)
			xSql = xSql & "    AND 伝票番号  = " & xDenpyo(xIdx)
			'SQL実行
			objConn.execute xSql,xCnt
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afUpdateWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			End If
		Next
	End If

	afUpdateWorkTable = True

End Function
%>

<%
Function afUpdateKakuteiFlag()
'************************************************************************
'*  関数名　　: Function afUpdateKakuteiFlag()
'*  機能概要　: ワークの確定フラグをテーブルに登録
'*  引数　　　: 無し
'*  戻り値　　: True 成功 / False 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx
Const CON_KIGYO   = 0
Const CON_TENPO   = 1
Const CON_DATE    = 2
Const CON_NUMBER  = 3
Const CON_KAKUTEI = 4

On Error Resume Next

	afUpdateKakuteiFlag = False


	'----------------------------------------------
	'　更新対象データを取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT SVF_小口現金伝票一覧.企業CD "
	xSql = xSql & "     , SVF_小口現金伝票一覧.店舗CD "
	xSql = xSql & "     , SVF_小口現金伝票一覧.購入日 "
	xSql = xSql & "     , SVF_小口現金伝票一覧.伝票番号 "
	xSql = xSql & "     , SVF_小口現金伝票一覧.確認状態 "
	xSql = xSql & "  FROM SVF_小口現金伝票一覧 "
	xSql = xSql & " INNER JOIN F_小口現金出金F "
	xSql = xSql & "    ON SVF_小口現金伝票一覧.企業CD = F_小口現金出金F.企業CD "
	xSql = xSql & "   AND SVF_小口現金伝票一覧.店舗CD = F_小口現金出金F.店舗CD "
	xSql = xSql & "   AND SVF_小口現金伝票一覧.購入日 = F_小口現金出金F.年月日 "
	xSql = xSql & "   AND SVF_小口現金伝票一覧.伝票番号 = F_小口現金出金F.伝票番号 "
	xSql = xSql & " WHERE SVF_小口現金伝票一覧.SESSIONID = '" & apstrSessionId & "' "
	xSql = xSql & "   AND SVF_小口現金伝票一覧.作成日時  = '" & apstrCreateDate & "' "
	xSql = xSql & "   AND SVF_小口現金伝票一覧.確認状態 <> ISNULL(F_小口現金出金F.確定ﾌﾗｸﾞ,9) "
	xSql = xSql & " GROUP BY SVF_小口現金伝票一覧.企業CD "
	xSql = xSql & "        , SVF_小口現金伝票一覧.店舗CD "
	xSql = xSql & "        , SVF_小口現金伝票一覧.購入日 "
	xSql = xSql & "        , SVF_小口現金伝票一覧.伝票番号 "
	xSql = xSql & "        , SVF_小口現金伝票一覧.確認状態 "
	xSql = xSql & " ORDER BY SVF_小口現金伝票一覧.企業CD "
	xSql = xSql & "        , SVF_小口現金伝票一覧.店舗CD "
	xSql = xSql & "        , SVF_小口現金伝票一覧.購入日 "
	xSql = xSql & "        , SVF_小口現金伝票一覧.伝票番号 "
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdateKakuteiFlag(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し⇒更新処理無し
			afUpdateKakuteiFlag = True
			Exit Function
	End Select


	'トランザクション開始
	objConn.BeginTrans

	'----------------------------------------------
	'　更新処理
	'----------------------------------------------
	For xIdx = 0 To Ubound(xData, 2)
		xSql = ""
		xSql = xSql & " UPDATE F_小口現金出金F "
		xSql = xSql & "    SET F_小口現金出金F.確定ﾌﾗｸﾞ   = " & xData(CON_KAKUTEI, xIdx)
		xSql = xSql & "      , F_小口現金出金F.確定企業CD = '" & aplngLogonKigyoCd & "' "
		xSql = xSql & "      , F_小口現金出金F.確定ﾕｰｻﾞID = '" & apstrLogonUserId & "' "
		xSql = xSql & "      , F_小口現金出金F.更新日付   = '" & cfSetDatetime() & "' "
		xSql = xSql & " WHERE F_小口現金出金F.企業CD   = "  & xData(CON_KIGYO, xIdx)
		xSql = xSql & "   AND F_小口現金出金F.店舗CD   = "  & xData(CON_TENPO, xIdx)
		xSql = xSql & "   AND F_小口現金出金F.年月日   = '" & xData(CON_DATE, xIdx) & "'"
		xSql = xSql & "   AND F_小口現金出金F.伝票番号 = "  & xData(CON_NUMBER, xIdx)
		'SQL実行
		objConn.execute xSql
		If err<>0 Then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afUpdateKakuteiFlag(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		End If
		'アクションログ作成
		Call csPutActionLog("action_asp", "更新", xSql, Session("PROCID"), "K", aplngLogonKigyoCd)
	Next

	'コミット
	objConn.CommitTrans


	afUpdateKakuteiFlag = True

End Function
%>

<%
Function afGetMeisaiTenpoList()
'************************************************************************
'*  関数名　　: Function afGetMeisaiTenpoList()
'*  機能概要　: ワークから店舗リストを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功 / False 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetMeisaiTenpoList = False

	xSql = ""
	xSql = xSql & " SELECT RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 店舗CD "
	xSql = xSql & "      , 店舗名称 "
	xSql = xSql & "      , CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD "
	xSql = xSql & "   FROM SVF_小口現金伝票一覧 "
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND 作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & "  GROUP BY 企業CD, 店舗CD, 店舗名称"
	xSql = xSql & "  ORDER BY SORT企業CD "
	Select Case cfMkArraySearchData(xSql, aplngMeisaiTenpoCnt, apstrMeisaiTenpoList, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetMeisaiTenpoList(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
	End Select

	afGetMeisaiTenpoList = True

End Function
%>

<%
Function afGetMeisaiData()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiData()
'*  機能概要　　: 明細画面データ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xSql

	afGetMeisaiData = False

	xSql = ""
	xSql = xSql & " SELECT 企業CD "
	Select Case CStr(Session("PROCID"))
		Case P_CON_SEE
			xSql = xSql & "  , Replace(Replace(Replace(Replace(企業名称R, '企業(R)', ''), ':', ''), 企業CD, ''), ' ', '') AS 企業名称 "
		Case P_CON_SOR
			xSql = xSql & "  , CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN '(自企業)'"
			xSql = xSql & "         ELSE Replace(Replace(Replace(Replace(企業名称R, '企業(E)', ''), ':', ''), 企業CD, ''), ' ', '') "
			xSql = xSql & "    END AS 企業名称 "
		Case Else
			xSql = xSql & "  , 企業名称L AS 企業名称 "
	End Select
	xSql = xSql & "      , 店舗CD "
	xSql = xSql & "      , 店舗名称 "
	xSql = xSql & "      , 表示ﾌﾗｸﾞ "
	xSql = xSql & "      , 購入日 "
	xSql = xSql & "      , 伝票番号 "
	xSql = xSql & "      , 行番号 "
	xSql = xSql & "      , 購入先名 "
	xSql = xSql & "      , 購入金額計 "
	xSql = xSql & "      , 確認状態 "
	xSql = xSql & "      , 科目名 "
	xSql = xSql & "      , 品目 "
	xSql = xSql & "      , 購入金額 "
	xSql = xSql & "      , 数量 "
	xSql = xSql & "      , 締ﾌﾗｸﾞ "
	xSql = xSql & "      , CASE WHEN 変更ﾌﾗｸﾞ = 1 "
	xSql = xSql & "             THEN CASE WHEN 確認状態 = 0 THEN 1 ELSE 0 END "
	xSql = xSql & "             ELSE 確認状態 "
	xSql = xSql & "        END AS 元確認状態 "
	xSql = xSql & "      , CASE WHEN 事業者情報区分 = 0"
	xSql = xSql & "             THEN '選択無し'"
	xSql = xSql & "             WHEN 事業者情報区分 = 1"
	xSql = xSql & "             THEN '登録番号あり'"
	xSql = xSql & "             WHEN 事業者情報区分 = 2"
	xSql = xSql & "             THEN '登録番号なし'"
	xSql = xSql & "             ELSE ''"
	xSql = xSql & "        END AS 事業者情報 "
	xSql = xSql & "   FROM SVF_小口現金伝票一覧 "
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND 作成日時  = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND 企業CD    = " & CLng(Left(apstrMeisaiTenpoCd, 8))
	xSql = xSql & "    AND 店舗CD    = " & CLng(Right(apstrMeisaiTenpoCd, 4))
	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xSql = xSql & " AND 表示ﾌﾗｸﾞ = 1 "
	End If
	xSql = xSql & "  ORDER BY 伝票番号 "
	xSql = xSql & "         , 表示ﾌﾗｸﾞ "
	xSql = xSql & "         , 行番号 "
	Select Case cfMkArraySearchData(xSql, apstrMeisaiCnt, apstrMeisaiData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetMeisaiData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
	End Select

	afGetMeisaiData = True

End Function
%>

<%
Function afGetMeisaiHenkouFlag()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiHenkouFlag()
'*  機能概要　　: 変更フラグ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetMeisaiHenkouFlag = False

	xSql = ""
	xSql = xSql & " SELECT MAX(ISNULL(変更ﾌﾗｸﾞ ,0)) AS 変更ﾌﾗｸﾞ "
	xSql = xSql & "   FROM SVF_小口現金伝票一覧 "
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND 作成日時  = '" & apstrCreateDate & "'"
	Select Case cfGetSearchData(xSql, apstrMeisaiHenkouFlag, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetMeisaiHenkouFlag(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
	End Select

	afGetMeisaiHenkouFlag = True

End Function
%>

<%
Sub asCreateHtml_Jouken()
'************************************************************************
'*  関数名　　　: Function asCreateHtml_Jouken()
'*  機能概要　　: 検索条件HTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'*  　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xKounyuDate
Dim xKakunin
Dim xKigyoTitle
Dim xJigyosha

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrSystemDate)
	End If

	'購入日
	xKounyuDate = Left(apstrDateFrom, 4) & "年" & Mid(apstrDateFrom, 6, 2) & "月" & Right(apstrDateFrom, 2) & "日"
	xKounyuDate = xKounyuDate & "(" & WeekDayName(Weekday(apstrDateFrom), True) & ")"
	If apstrDateKubun = "1" Then
		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
			xKounyuDate = xKounyuDate & "<br>"
		End If
		xKounyuDate = xKounyuDate & "～"
		xKounyuDate = xKounyuDate & Left(apstrDateTo, 4) & "年" & Mid(apstrDateTo, 6, 2) & "月" & Right(apstrDateTo, 2) & "日"
		xKounyuDate = xKounyuDate & "(" & WeekDayName(Weekday(apstrDateTo), True) & ")"
	End If

	'確認
	xKakunin = "全て"
	Select Case apstrKakunin
		Case "0"
			xKakunin = "未確認"
		Case "1"
			xKakunin = "確認済"
	End Select

	'事業者情報
	xJigyosha = "全て"
	Select Case apstrJigyosha
		Case "0"
			xJigyosha = "選択無し"
		Case "1"
			xJigyosha = "登録番号あり"
		Case "2"
			xJigyosha = "登録番号なし"
	End Select

	'ﾀｲﾄﾙ設定(企業)
	xKigyoTitle = ""
	Select Case CStr(Session("PROCID"))
		Case P_CON_SEE
		'ｼﾞｰ
			xKigyoTitle = "企業名(R)"
		Case P_CON_SOR
		'ｻﾞｰ
			xKigyoTitle = "企業名(E)"
	End Select
%>
<%' 前へ/次へ ボタン %>
<br>
<%	If CStr(Session("wk_ComType")) <> CON_TENPO Then
		If aplngMeisaiTenpoCnt > 1 Then%>
<table>
	<tr>
		<td width="100px">
			<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" id="btnPrevData" alt="前のデータ" />
		</td>
		<td width="100px">
			<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" id="btnNextData" alt="次のデータ" />
		</td>
		<input type="hidden" id="idhidPrevDataFlg" value="">
	</tr>
</table>
<%		End If
	End If%>

<%' 検索条件 %>
<div class="divMeisaiFrame" style="height:auto;">
<table>
<%	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	<colgroup>
		<col width="40px" nowrap>
		<col width="5px" nowrap>
		<col width="auto" nowrap>
	</colgroup>
<%	Else%>
	<colgroup>
		<col width="60px" nowrap>
		<col width="5px" nowrap>
		<col width="300px" nowrap>
		<col width="50px" nowrap>
		<col width="5px" nowrap>
		<col width="auto" nowrap>
	</colgroup>
<%	End If%>
	<tr>
		<td nowrap>購入日</td>
		<td>：&nbsp;&nbsp;</td>
		<td id="idtdKounyuDate"><%= xKounyuDate %></td>
<%	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	</tr>
	<tr>
<%	End If%>
		<td nowrap>確認</td>
		<td>：&nbsp;&nbsp;</td>
		<td><%= xKakunin %></td>
	</tr>
<%	If CStr(xKigyoTitle) <> "" Then%>
	<tr>
		<td nowrap><%= xKigyoTitle %></td>
		<td>：&nbsp;&nbsp;</td>
		<td id="kigyoumei"></td>
<%	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	</tr>
	<tr>
<%	End If%>
		<td nowrap>事業者情報</td>
		<td>：&nbsp;&nbsp;</td>
		<td><%= xJigyosha %></td>
	</tr>
<%	End If%>

<%	If CStr(Session("wk_ComType")) <> CON_TENPO Then%>
	<tr>
		<td>店舗名</td>
		<td>：&nbsp;&nbsp;</td>
<%		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
		<td><%=apstrMeisaiTenpoList(1, 0)%></td>
		<input type="hidden" id="selTenpo_meisai" value="<%= apstrMeisaiTenpoList(0, 0) %>">
<%		Else%>
		<td>
			<select id="selTenpo_meisai" class="sel_MeisaiTenpo">
				<%Call csMakeList(apstrMeisaiTenpoList, 0, 1, apstrMeisaiTenpoCd, False, aplngMeisaiTenpoCnt)%>
			</select>
		</td>
<%		End If%>
<%	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	</tr>
	<tr>
<%	End If%>
<%	    If CStr(xKigyoTitle) = "" Then%>
        <td nowrap>事業者情報</td>
		<td>：&nbsp;&nbsp;</td>
		<td><%= xJigyosha %></td>
<%	    End If%>
	</tr>
<%	Else%>
		<input type="hidden" id="selTenpo_meisai" value="<%= cfZeroFmt(Clng(aplngLogonKigyoCd),8) & cfZeroFmt(Clng(aplngTenpoCd),5) %>">
<%	End If%>
	<tr>
		<td nowrap>現在残高</td>
		<td>：&nbsp;&nbsp;</td>
		<td id="meisaiZandaka"></td>
<%	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	</tr>
	<tr>
<%	End If%>
		<% If CStr(Session("wk_ComType")) = CON_TENPO Then%>
		<td nowrap>事業者情報</td>
		<td>：&nbsp;&nbsp;</td>
		<td><%= xJigyosha %></td>
		<% End If%>
	</tr>
</table>
</div>
<%	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット%>
<br>
<table style="margin-bottom:5px;">
	<tr>
		<td>
			<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnPDFAll" alt="全データ出力"/>
		</td>
		<td>
			<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnPDFSELECT" alt="選択データ出力"/>
		</td>
		<td>
			<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnPDFOutPut" alt="データ出力"/>
		</td>
	</tr>
</table>
<%	End If%>
<%
End Sub
%>

<%
Sub asMakeHtml_MeisaiData_PCTablet()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_MeisaiData_PCTablet()
'*  機能概要　　: 明細画面(データ画面 PC・タブレット版)のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xIdx
Dim xClass
Dim xChkDisabled
Dim xChecked
Dim xSumKingaku
Dim xCsvKigyo
Dim xCsvTenpo
Dim xCsvDenpyo

	xSumKingaku = 0
%>
<form name="frmMeisai" onsubmit="return false;">
<table width="100%">
	<colgroup>
		<col width="80px" nowrap><%'伝票番号%>
		<col width="60px" nowrap><%'購入日%>
		<col width="auto" nowrap><%'購入先名%>
		<col width="100px" nowrap><%'事業者情報%>
		<col width="80px" nowrap><%'購入金額計（税込）%>
		<col width="40px" nowrap><%'確認%>
	</colgroup>
	<tr>
		<td class="cell_header cell_center" nowrap>伝票番号</td>
		<td class="cell_header cell_center" nowrap>購入日</td>
		<td class="cell_header cell_center" nowrap>購入先名</td>
		<td class="cell_header cell_center" nowrap>事業者情報</td>
		<td class="cell_header cell_center" nowrap>購入金額計（税込）</td>
		<td class="cell_header cell_center" nowrap>確認</td>
	</tr>
<%	For xIdx = 0 To Ubound(apstrMeisaiData, 2)
		xClass = "cell_field"
		xChkDisabled = ""
		xChecked     = ""
		If CStr(apstrMeisaiData(P_CON_DATA_SHIME_FLG, xIdx)) = "1" Or CStr(Session("wk_ComType")) = CON_TENPO Then
			xChkDisabled = "disabled"
		End If
		If CStr(apstrMeisaiData(P_CON_DATA_SHIME_FLG, xIdx)) = "1" Then
			xClass = "cell_field cell_Shime_End"
		End If
		If CStr(apstrMeisaiData(P_CON_DATA_KAKUNIN, xIdx)) = "1" Then
			xChecked = "checked"
		End If%>
	<tr>
		<td class="<%=xClass%> cell_right" nowrap>
<%		If CStr(Session("PROCID")) = P_CON_HONBU Then%>
			<span class="forLinkText" onclick="asClickDenpyouNumber('<%=xIdx%>');"><%= apstrMeisaiData(P_CON_DATA_DENPYO_NM, xIdx) %></span>
			<input type="hidden" id="hidLinkKigyo_<%=xIdx%>"      value="<%= apstrMeisaiData(P_CON_DATA_KIGYO_CD, xIdx) %>">
			<input type="hidden" id="hidLinkTenpo_<%=xIdx%>"      value="<%= apstrMeisaiData(P_CON_DATA_TENPO_CD, xIdx) %>">
			<input type="hidden" id="hidLinkDenpyoNum_<%=xIdx%>"  value="<%= apstrMeisaiData(P_CON_DATA_DENPYO_NM, xIdx) %>">
			<input type="hidden" id="hidLinkKounyuDate_<%=xIdx%>" value="<%= apstrMeisaiData(P_CON_DATA_KOUNYU_DATE, xIdx) %>">
<%		Else%>
			<%= apstrMeisaiData(P_CON_DATA_DENPYO_NM, xIdx) %>
<%		End If%>
		</td>
		<td class="<%=xClass%> cell_center" nowrap><%= apstrMeisaiData(P_CON_DATA_KOUNYU_DATE, xIdx) %></td>
		<td class="<%=xClass%> cell_left"  ><%= apstrMeisaiData(P_CON_DATA_KOUNYU_NM, xIdx) %></td>
		<td class="<%=xClass%> cell_left"  ><%= apstrMeisaiData(P_CON_DATA_JIGYOSHA, xIdx) %></td>
		<td class="<%=xClass%> cell_right"  nowrap><%= FormatNumber(apstrMeisaiData(P_CON_DATA_SUM_KINGAKU, xIdx), 0, -1, 0, -1) %></td>
		<td class="<%=xClass%> cell_center">
			<input type="checkbox" name="chkKakunin" id="chkKakunin_<%=xIdx%>" <%= xChkDisabled %> value="1" <%= xChecked %>>
			<input type="hidden" id="hidDispKakunin_<%=xIdx%>" value="<%= apstrMeisaiData(P_CON_DATA_KAKUNIN, xIdx) %>">     <%'画面表示の確認データ%>
			<input type="hidden" id="hidMotoKakunin_<%=xIdx%>" value="<%= apstrMeisaiData(P_CON_DATA_MOTO_KAKUNIN, xIdx) %>"><%'元テーブルの確認データ%>
		</td>
	</tr>
<%		xSumKingaku = xSumKingaku + CCur(apstrMeisaiData(P_CON_DATA_SUM_KINGAKU, xIdx))
		If xIdx > 0 Then
			xCsvKigyo  = xCsvKigyo & ","
			xCsvTenpo  = xCsvTenpo & ","
			xCsvDenpyo = xCsvDenpyo & ","
		End If
		xCsvKigyo  = xCsvKigyo  & apstrMeisaiData(P_CON_DATA_KIGYO_CD, xIdx)
		xCsvTenpo  = xCsvTenpo  & apstrMeisaiData(P_CON_DATA_TENPO_CD, xIdx)
		xCsvDenpyo = xCsvDenpyo & apstrMeisaiData(P_CON_DATA_DENPYO_NM, xIdx)
	Next%>
	<tr>
		<td class="cell_field cell_field_sum2 cell_right" colspan="4">合計</td>
		<td class="cell_field cell_field_sum2 cell_right"><%= FormatNumber(xSumKingaku, 0, -1, 0, -1) %></td>
		<td class="cell_field cell_field_sum2">&nbsp;</td>
	</tr>
	<input type="hidden" id="hidCheckKakunin"><%'ワーク登録用の確認状況(JavaScriptにて値設定)[CSV形式]%>
	<input type="hidden" id="hidChangeKubun"> <%'ワーク登録用の変更フラグ(JavaScriptにて値設定)[CSV形式]%>
	<input type="hidden" id="hidCsvKigyoCode" value="<%=xCsvKigyo%>"> <%'ワーク登録用の企業CD[CSV形式]%>
	<input type="hidden" id="hidCsvTenpoCode" value="<%=xCsvTenpo%>"> <%'ワーク登録用の店舗CD[CSV形式]%>
	<input type="hidden" id="hidCsvDenpyoNum" value="<%=xCsvDenpyo%>"><%'ワーク登録用の伝票番号[CSV形式]%>
	<%'ジー・ザーの企業名をセット%>
	<input type="hidden" id="hidJokenKigyoName" value="<%=apstrMeisaiData(P_CON_DATA_KIGYO_NM, 0)%>">
</table>
</form>
<%
End Sub
%>

<%
Sub asMakeHtml_MeisaiData_SmartPhone()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_MeisaiData_SmartPhone()
'*  機能概要　　: 明細画面(データ画面 スマホ版)のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xIdx
Dim xClass
Dim xKakunin
Dim xSumKingaku
Dim xButtonIdx
Dim xMeisaiStartFlag

	xSumKingaku = 0
	xButtonIdx  = -1
%>
<div class="divMeisaiSmartPhoneMeisai">
<table width="100%">
	<tr>
		<td class="cell_header cell_center" width="65px" nowrap rowspan="2">伝票番号</td>
		<td class="cell_header cell_center" width="85px" nowrap>購入日</td>
		<td class="cell_header cell_center" width="85px" nowrap>事業者情報</td>
		<td class="cell_header cell_center" width="auto" nowrap>購入金額計（税込）</td>
		<td class="cell_header cell_center" width="40px" nowrap>確認</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap colspan="4">購入先名</td>
	</tr>
<%	For xIdx = 0 To Ubound(apstrMeisaiData, 2)

		If CStr(apstrMeisaiData(P_CON_DATA_DISP_FLG, xIdx)) = "1" Then
		'★★伝票★★★★★★★★★★★★

			xClass = "cell_field_sum1"
			If CStr(apstrMeisaiData(P_CON_DATA_SHIME_FLG, xIdx)) = "1" Then
				xClass = "cell_Shime_End"
			End If

			xKakunin = "未"
			If CStr(apstrMeisaiData(P_CON_DATA_KAKUNIN, xIdx)) = "1" Then
				xKakunin = "済"
			End If
			
			xButtonIdx = xButtonIdx + 1
			xMeisaiStartFlag = True
		%>
	<tr>
		<td class="cell_field <%=xClass%> cell_right"  nowrap><%= apstrMeisaiData(P_CON_DATA_DENPYO_NM, xIdx) %></td>
		<td class="cell_field <%=xClass%> cell_center" nowrap><%= apstrMeisaiData(P_CON_DATA_KOUNYU_DATE, xIdx) %></td>
		<td class="cell_field <%=xClass%> cell_center" nowrap><%= apstrMeisaiData(P_CON_DATA_JIGYOSHA, xIdx) %></td>
		<td class="cell_field <%=xClass%> cell_right"  nowrap><%= FormatNumber(apstrMeisaiData(P_CON_DATA_SUM_KINGAKU, xIdx), 0, 0, 0, -1) %></td>
		<td class="cell_field <%=xClass%> cell_center" nowrap><%= xKakunin %></td>
	</tr>
	<tr>
		<td class="cell_field <%=xClass%> cell_right">
			<button class="disabledSwitchBtn" onclick="asDisabledSwitch(<%=xButtonIdx%>);" id="btnYajirushi_<%=xButtonIdx%>">
				<font id="fontYajirushi_<%=xButtonIdx%>" class="disabledSwitchFont">▼</font>
			</button>
		</td>
		<td class="cell_field <%=xClass%> cell_left" colspan="4" style="word-break:break-all;"><%= apstrMeisaiData(P_CON_DATA_KOUNYU_NM, xIdx) %></td>
	</tr>
<%			xSumKingaku = xSumKingaku + CCur(apstrMeisaiData(P_CON_DATA_SUM_KINGAKU, xIdx))
		Else
		'★★明細★★★★★★★★★★★★%>

	<tr class="trDisabledSwitch trDisabledSwitch_<%=xButtonIdx%>">
		<td class="cell_field cell_left" style="padding:0px; margin:0px;" colspan="5">
			<table width="100%">
<%''		End If%>
			<tr>
				<td class="cell_left" valign="top" nowrap>科目名</td>
				<td class="cell_left" valign="top" nowrap width="5px">：</td>
				<td class="cell_left" style="word-break:break-all;" colspan="5"><%= apstrMeisaiData(P_CON_DATA_KAMOKU_NM, xIdx) %></td>
			</tr>
			<tr>
				<td class="cell_left" valign="top" nowrap>品目</td>
				<td class="cell_left" valign="top" nowrap width="5px">：</td>
				<td class="cell_left" style="word-break:break-all;" colspan="5"><%= apstrMeisaiData(P_CON_DATA_ITEM_NM, xIdx) %></td>
			</tr>
			<tr>
				<td class="cell_left" nowrap width="60px">購入金額</td>
				<td class="cell_left" nowrap width="5px">：</td>
				<td class="cell_left"><%= FormatNumber(apstrMeisaiData(P_CON_DATA_KINGAKU, xIdx), 0, 0, 0, -1) %></td>
				<td class="cell_left" nowrap width="30px">数量</td>
				<td class="cell_left" nowrap width="5px">：</td>
				<td class="cell_left" nowrap width="50px"><%= FormatNumber(apstrMeisaiData(P_CON_DATA_AMOUNT, xIdx), 0, 0, 0, -1) %></td>
			</tr>
			</table>
		</td>
	</tr>
<%''		End If
		End If
	Next%>
	<tr>
		<td class="cell_field cell_field_sum2 cell_right" colspan="3">合計</td>
		<td class="cell_field cell_field_sum2 cell_right"><%= FormatNumber(xSumKingaku, 0, 0, 0, -1) %></td>
		<td class="cell_field cell_field_sum2">&nbsp;</td>
	</tr>
	<%'ジー・ザーの企業名をセット%>
	<input type="hidden" id="hidJokenKigyoName" value="<%=apstrMeisaiData(P_CON_DATA_KIGYO_NM, 0)%>">
</table>
</div>
<%
End Sub
%>

<%
Function afReportHTML()
'************************************************************************
'*  関数名　　　: Function afReportHTML()
'*  機能概要　　: 帳票表示
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xobjSvf		'帳票エンジン
Dim xIdx
Dim objBASP
Dim xKikanTxt

On Error Resume Next

	afReportHTML = False

	'購入日
	Set objBASP = Server.CreateObject("BASP21")
	xKikanTxt = objBASP.Base64(Trim(CStr(Request("KounyuDateText"))), 5)
	Set objBASP = Nothing
	If xKikanTxt = "" Then
		xKikanTxt = Left(apstrDateFrom, 4) & "年" & Mid(apstrDateFrom, 6, 2) & "月" & Right(apstrDateFrom, 2) & "日"
		xKikanTxt = xKikanTxt & "(" & WeekDayName(Weekday(apstrDateFrom), True) & ")"
		If apstrDateKubun = "1" Then
			xKikanTxt = xKikanTxt & "～"
			xKikanTxt = xKikanTxt & Left(apstrDateTo, 4) & "年" & Mid(apstrDateTo, 6, 2) & "月" & Right(apstrDateTo, 2) & "日"
			xKikanTxt = xKikanTxt & "(" & WeekDayName(Weekday(apstrDateTo), True) & ")"
		End If
	End If

	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & "      , Right('0000000' + convert(varchar, 企業CD), 8) + Right('000' + convert(varchar, 店舗CD), 4) AS 改ページキー"
	xSql = xSql & "      , '" & xKikanTxt & "' AS 対象期間 "
	xSql = xSql & "   FROM SVF_小口現金伝票一覧 "
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND 作成日時  = '" & apstrCreateDate & "'"
	If apstrMeisaiTenpoCd <> "" Then
		xSql = xSql & " AND 企業CD    = " & CLng(Left(apstrMeisaiTenpoCd, 8))
		xSql = xSql & " AND 店舗CD    = " & CLng(Right(apstrMeisaiTenpoCd, 4))
	End If
	xSql = xSql & " ORDER BY CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END "
	xSql = xSql & "        , 店舗CD "
	xSql = xSql & "        , 伝票番号 "
	xSql = xSql & "        , 購入日 "
	xSql = xSql & "        , 表示ﾌﾗｸﾞ "
	xSql = xSql & "        , 行番号 "
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
	End Select


	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tff130.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))

	'オブジェクトの破棄
	Set xobjSvf = Nothing

	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSystemDate)
	End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script type="text/javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption +  'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tff130/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=0','',jOption)
		//-->
		</script>
<%
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

	afReportHTML = True

End Function
%>