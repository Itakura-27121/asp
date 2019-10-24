<%@ Language=VBScript %>
<% Option Explicit %>
<!-- meisai.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tbr180/const.asp"-->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.7.20 新規作成 by 神田
'*                : Rev 15.12.14  部署条件判断不具合修正 明細出力レスポンス改善 by tamura
'*                : Rev 16.3.28  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
%>

<%
Response.Buffer = TRUE

Response.Charset = "Shift_JIS"

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

Dim aplngWk_KigyoCd
Dim aplngWk_KigyoCdL
Dim apstrWk_KigyoNmL
Dim apstrWk_KigyoNmR
Dim aplngWk_ShainCd
Dim apstrWk_ShainNm
Dim apstrWk_Date
Dim apstrWk_Date_Fr
Dim apstrWk_Date_To
Dim aplngWk_TenpoCd
Dim apstrWk_TenpoNm
Dim apintWk_ShainKbn
Dim apstrWk_ShainKbnNm
Dim aplngWk_BushoCd
Dim apstrWk_BushoNm
Dim aplngWk_KanriKbnCd
Dim apstrWk_KanriKbnNm


	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	If apintErrCd <> 0 Then
		'エラー画面表示
		Call asMakeErrorHtml()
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
	apstrKensakuJouken   = CStr(Trim(Request("rdoKensakuType")))		'検索条件[1:実績/2:打刻詳細]
	apstrHidukeShitei    = CStr(Trim(Request("rdoSearch")))				'日付指定[1:月度指定/2:日付範囲指定]
	apstrTaishoGatsudo   = CStr(Trim(Request("hidDateGatsudo")))		'対象期間(月度)[yyyy/mm]
	apstrTaishoDateFrom  = CStr(Trim(Request("hidDateFrom")))			'対象期間(年月日From)[yyyy/mm/dd]
	apstrTaishoDateTo    = CStr(Trim(Request("hidDateTo")))				'対象期間(年月日To)[yyyy/mm/dd]
	apstrKensakuKigyoCD  = CStr(Trim(Request("selKigyo")))				'検索企業CD
	apstrKensakuTenpoIdx = CStr(Trim(Request("selTenpo")))				'検索店舗CDのINDEX
	apstrKensakuBushoCd  = CStr(Trim(Request("selBusho")))				'検索部署CD
	apstrJugyouinKubun   = CStr(Trim(Request("rdoJugyoinKbn")))			'従業員区分
	apstrJugyouinCode    = CStr(Trim(Request("txtJyugyoin")))			'従業員CD
	apstrKanriKubunType  = CStr(Trim(Request("rdoKanriKbnType")))		'管理区分条件[0:OR/1:AND]
	apstrKanriKubunCSV   = CStr(Trim(Request("KanriKubun2Selector")))	'管理区分(カンマ編集)
	apstrKanriKubun1     = CStr(Trim(Request("KanriKubun2Selector1")))	'管理区分1
	apstrKanriKubun2     = CStr(Trim(Request("KanriKubun2Selector2")))	'管理区分2
	apstrKanriKubun3     = CStr(Trim(Request("KanriKubun2Selector3")))	'管理区分3
	apstrTaishoType      = CStr(Trim(Request("rdoTaishou")))			'表示対象データ[0:所属/1:実績]
	If apstrKensakuJouken = "2" Then
		'検索条件:打刻詳細の場合は、所属とみなして検索
		apstrTaishoType = "0"
	End If
	apstrKintaiShuseiKbn = CStr(Trim(Request("hidKintaiShuseiKbn")))	'勤怠修正区分
	Set objBASP = Server.CreateObject("BASP21")
	apstrKanriKubunName  = objBASP.Base64(Trim(CStr(Request("KanriKubunName"))), 5)	'管理区分名称
	Set objBASP = Nothing

	'明細部引継項目
	apstrSessionId  = CStr(Trim(Request("SessionId")))		'SESSIONID
	apstrCreateDate = CStr(Trim(Request("CreateDate")))		'作成日時
	If apstrSessionId = "" Then
		apstrSessionId  = Session.SessionID		'SESSIONID
	End If
	If apstrCreateDate = "" Then
		apstrCreateDate = cfSetDatetime()		'作成日時
	End If
	apstrMeisaiTenpoCd    = CStr(Trim(Request("selMeisaiTenpo")))	'明細選択店舗リスト
	apstrMeisaiJugyouinCd = CStr(Trim(Request("selJugyouinCd")))	'明細選択従業員リスト

	apstrSystemDate = cfSetDatetime()	'システム日付



	'◆◆ワーク作成◆◆
	Select Case apstrPhase
		Case P_CON_PHASE_PREVIEW, P_CON_PHASE_SEARCH
		'プレビュー・検索実行

            'データ取得時アクセスログの出力
            If apstrPhase = P_CON_PHASE_SEARCH Then
                Call csWriteAccessLog("タイムカード")
            Else
                Call csWriteAccessLog("タイムカード（帳票）")
            End If

			'操作監視履歴(検索開始)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteLog(false,apstrSystemDate)
			End If

			If apstrJugyouinCode <> "" Then
			'指定社員データを取得
				If Not afGetShainData() Then Exit Sub
			End If

			'ワーク作成
			If Not afInsertWork() Then Exit Sub
            
            'データ取得成功時アクセスログの出力
            If apstrPhase = P_CON_PHASE_SEARCH Then
                Call csWriteAccessLogSuccess("タイムカード")
            Else
                Call csWriteAccessLogSuccess("タイムカード（帳票）")
            End If

	End Select


	'◆◆ワークデータ取得◆◆
	Select Case apstrPhase
		Case P_CON_PHASE_SEARCH
		'検索実行
			'明細店舗リストを取得
			If Not afGetMeisaiTenpoList() Then Exit Sub

		Case P_CON_PHASE_CHANGEPAGE
		'ページ遷移
			'明細データを取得
			If Not afGetMeisaiData() Then Exit Sub

	End Select


	'◆◆データ表示◆◆
	Select Case apstrPhase
		Case P_CON_PHASE_SEARCH
		'検索実行
			'明細店舗リストを表示させる
			Call asCreateHtml_Jouken()

		Case P_CON_PHASE_CHANGEPAGE
		'ページ遷移
			'明細画面を表示
			If apstrKensakuJouken = "1" Then
				Call asCreateHtml_MeisaiJisseki()
			Else
				Call asCreateHtml_MeisaiDakoku()
			End If

		Case P_CON_PHASE_PREVIEW, P_CON_PHASE_PDFALL, P_CON_PHASE_PDFSELECT
		'プレビュー・全データ出力・選択データ出力
			'帳票表示
			If Not afReportHTML() Then Exit Sub

	End Select

	
End Sub
%>

<%
Function afGetShainData()
'************************************************************************
'*  関数名　　　: Function afGetShainData()
'*  機能概要　　: 指定社員データを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:データ無しor失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetShainData = False

	xSql = ""
	xSql = xSql & " SELECT 氏名, 社員区分 "
	xSql = xSql & "   FROM M_社員 "
	xSql = xSql & "  WHERE 企業CD = " & apstrKensakuKigyoCD
	xSql = xSql & "    AND 社員CD = " & apstrJugyouinCode
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(Err.Number,"afGetShainData(meisai.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
		'データ有り
			'氏名をセット
			apstrJugyouinName = CStr(xData(0,0))
			If CStr(Session("wk_ComType")) = CON_TENPO And apstrKintaiShuseiKbn = "1" Then
			'店舗ログインで、勤怠修正フラグ = 1(社員は非表示)の場合
				If CStr(xData(1,0)) = "0" Then
				'社員の場合、エラーメッセージ表示
					apintErrCd = P_CON_ERR_SHAIN_NONE
					Exit Function
				End If
			End If
	End Select


	afGetShainData = True

End Function
%>

<%
Function afInsertWork()
'************************************************************************
'*  関数名　　　: Function afInsertWork()
'*  機能概要　　: データ抽出
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'*              : Rev 15.12.14  部署条件判断不具合修正 レスポンス改善 by tamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xCount      'WK取得データカウント
Dim xKinmu()    'WK取得データ配列
Dim xSqlYMD

Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoNM_R
Dim xstrItemTenpoNM

On Error Resume Next

	afInsertWork = False


	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(Session("wk_ComCD")), Trim(Session("wk_BrcCD")), Trim(Session("wk_ComType")), "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsertWork(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		Call asErrorHTML(99)
		Exit Function
	End If


	'--------------------------------------------------------------------
	'①B_勤怠F B_ﾀｲﾑﾚｺｰﾀﾞｰFから対象月度データを抽出しワークに挿入
	'--------------------------------------------------------------------
	If apstrKensakuJouken = "1" Then
	'★★実績　B_勤怠F★★
		xSql = "INSERT INTO SVB_ﾀｲﾑｶｰﾄﾞ "
		xSql = xSql & " ([SESSIONID] "
		xSql = xSql & " , [作成日時] "
		xSql = xSql & " , [企業CD] "
		xSql = xSql & " , [企業CDL] "
		xSql = xSql & " , [企業名称L] "
		xSql = xSql & " , [企業名称R] "
		xSql = xSql & " , [店舗CD] "
		xSql = xSql & " , [店舗名称] "
		xSql = xSql & " , [社員CD] "
		xSql = xSql & " , [氏名] "
		xSql = xSql & " , [月度] "
		xSql = xSql & " , [期間] "
		xSql = xSql & " , [年月日] "
		xSql = xSql & " , [曜日区分] "
		xSql = xSql & " , [曜日] "
		xSql = xSql & " , [社員区分] "
		xSql = xSql & " , [社員区分名] "
		xSql = xSql & " , [出勤区分] "
		xSql = xSql & " , [出勤区分名] "
		xSql = xSql & " , [打刻出勤時間] "
		xSql = xSql & " , [打刻退勤時間] "
		xSql = xSql & " , [打刻休憩1開始時間] "
		xSql = xSql & " , [打刻休憩1終了時間] "
		xSql = xSql & " , [打刻休憩2開始時間] "
		xSql = xSql & " , [打刻休憩2終了時間] "
		xSql = xSql & " , [打刻休憩3開始時間] "
		xSql = xSql & " , [打刻休憩3終了時間] "
		xSql = xSql & " , [部署CD] "
		xSql = xSql & " , [部署名称] "
		xSql = xSql & " , [管理区分CD] "
		xSql = xSql & " , [管理区分名称]) "
		xSql = xSql & "SELECT "
		xSql = xSql &  "'" & apstrSessionId & "'"
		xSql = xSql & ",'" & apstrCreateDate & "'"
		xSql = xSql & ",WK_勤怠.企業CD "
		xSql = xSql & "," & xstrItemKigyoCD_L & " AS 企業CDL"
		xSql = xSql & "," & xstrItemKigyoNM_L & " AS 企業名称L"
		If CStr(apintFcMode) = "2" Then
			xSql = xSql & ",CASE WHEN WK_勤怠.企業CD = " & aplngLogonKigyoCd & " THEN '' ELSE "	 & xstrItemKigyoNM_R & " END AS 企業名称R"
		Else
			xSql = xSql & "," & xstrItemKigyoNM_R & " AS 企業名称R"
		End If
		xSql = xSql & ",M_店舗.店舗CD "
		xSql = xSql & "," & xstrItemTenpoNM   & " AS 店舗名称 "
		xSql = xSql & ",WK_勤怠.社員CD "
		xSql = xSql & ",M_社員.氏名 "
		If apstrKensakuJouken = "1" Then
		'実績
			If apstrHidukeShitei = "1" Then
			'月度指定
				xSql = xSql & ",'" & apstrTaishoGatsudo & "' AS 月度"
				xSql = xSql & ",CASE WHEN M_社員.社員区分 = 0 THEN "
				xSql = xSql & " dbo.fn_GetGetsudoHanni2( '" & apstrTaishoGatsudo & "', VM_店舗別勤怠設定.締日, VM_店舗別勤怠設定.月度ﾌﾗｸﾞ) ELSE "
				xSql = xSql & " dbo.fn_GetGetsudoHanni2( '" & apstrTaishoGatsudo & "', VM_店舗別勤怠設定.締日PA, VM_店舗別勤怠設定.月度ﾌﾗｸﾞPA) END AS 期間"
			Else
			'日付範囲指定
				xSql = xSql & ",'' AS 月度"
				xSql = xSql & ",'" & apstrTaishoDateFrom & apstrTaishoDateTo & "' AS 期間"
			End If
		Else
		'打刻詳細(エラー含む)
			xSql = xSql & ",'' AS 月度"
			xSql = xSql & ",'" & apstrTaishoDateFrom & apstrTaishoDateFrom & "' AS 期間"
		End If
		xSql = xSql & ",WK_勤怠.年月日"
		xSql = xSql & ",DATEPART(WEEKDAY,WK_勤怠.年月日) AS 曜日区分"
		xSql = xSql & ",LEFT(DATENAME(WEEKDAY,WK_勤怠.年月日),1) AS 曜日"
		xSql = xSql & ",M_社員.社員区分"
		xSql = xSql & ",CASE WHEN M_社員.社員区分 = 0 THEN '社' ELSE"
		xSql = xSql & " CASE WHEN M_社員.社員区分 = 1 THEN 'Ｐ' ELSE 'Ａ' END END AS 社員区分名"
		xSql = xSql & ",WK_勤怠.勤務区分"
		xSql = xSql & ",VM_勤怠基本勤務区分設定.名称 AS 勤務区分名"
		xSql = xSql & ",RIGHT(WK_勤怠.打刻出勤時間,5)"
		xSql = xSql & ",RIGHT(WK_勤怠.打刻退勤時間,5)"
		xSql = xSql & ",ISNULL(RIGHT(WK_勤怠.打刻休憩1開始時間,5),'')"
		xSql = xSql & ",ISNULL(RIGHT(WK_勤怠.打刻休憩1終了時間,5),'')"
		xSql = xSql & ",ISNULL(RIGHT(WK_勤怠.打刻休憩2開始時間,5),'')"
		xSql = xSql & ",ISNULL(RIGHT(WK_勤怠.打刻休憩2終了時間,5),'')"
		xSql = xSql & ",ISNULL(RIGHT(WK_勤怠.打刻休憩3開始時間,5),'')"
		xSql = xSql & ",ISNULL(RIGHT(WK_勤怠.打刻休憩3終了時間,5),'')"
		xSql = xSql & ",M_部署.部署CD"
		xSql = xSql & ",M_部署.部署名称"
		xSql = xSql & ",ISNULL(TMP管理区分1.管理区分CD,0) AS 管理区分CD"
		xSql = xSql & ",ISNULL(TMP管理区分1.管理区分名称,'') AS 管理区分名称"
		'** FROM **
		xSql = xSql & "  FROM B_勤怠F AS WK_勤怠 "
		'** JOIN **
		xSql = xSql & "  LEFT JOIN VM_勤怠基本勤務区分設定"
		xSql = xSql & "    ON WK_勤怠.企業CD = VM_勤怠基本勤務区分設定.企業CD"
		xSql = xSql & "   AND WK_勤怠.店舗CD = VM_勤怠基本勤務区分設定.店舗CD"
		xSql = xSql & "   AND WK_勤怠.勤務区分 = VM_勤怠基本勤務区分設定.区分"
	Else
	'★★打刻詳細(エラー含む)　B_ﾀｲﾑﾚｺｰﾀﾞｰF★★
		xSql = "INSERT INTO SVB_ﾀｲﾑｶｰﾄﾞ2 "
		xSql = xSql & " ([SESSIONID] "
		xSql = xSql & " , [作成日時] "
		xSql = xSql & " , [企業CD] "
		xSql = xSql & " , [企業CDL] "
		xSql = xSql & " , [企業名称L] "
		xSql = xSql & " , [企業名称R] "
		xSql = xSql & " , [店舗CD] "
		xSql = xSql & " , [店舗名称] "
		xSql = xSql & " , [社員CD] "
		xSql = xSql & " , [氏名] "
		xSql = xSql & " , [年月日] "
		xSql = xSql & " , [打刻区分] "
		xSql = xSql & " , [打刻区分名称] "
		xSql = xSql & " , [打刻日時] "
		xSql = xSql & " , [入力店舗CD] "
		xSql = xSql & " , [入力店舗名称] "
		xSql = xSql & " , [部署CD] "
		xSql = xSql & " , [部署名称] "
		xSql = xSql & " ) "
		xSql = xSql & "SELECT "
		xSql = xSql &  "'" & apstrSessionId & "'"
		xSql = xSql & ",'" & apstrCreateDate & "'"
		xSql = xSql & ",WK_勤怠.企業CD "
		xSql = xSql & "," & xstrItemKigyoCD_L & " AS 企業CDL"
		xSql = xSql & "," & xstrItemKigyoNM_L & " AS 企業名称L"
		If CStr(apintFcMode) = "2" Then
			xSql = xSql & ",CASE WHEN WK_勤怠.企業CD = " & aplngLogonKigyoCd & " THEN '' ELSE "	 & xstrItemKigyoNM_R & " END AS 企業名称R"
		Else
			xSql = xSql & "," & xstrItemKigyoNM_R & " AS 企業名称R"
		End If
		xSql = xSql & ",M_店舗.店舗CD "
		xSql = xSql & "," & xstrItemTenpoNM   & " AS 店舗名称 "
		xSql = xSql & ",WK_勤怠.社員CD "
		xSql = xSql & ",M_社員.氏名 "
		xSql = xSql & ",WK_勤怠.年月日 "
		xSql = xSql & ",WK_勤怠.打刻区分 "
		xSql = xSql & ",CASE WHEN WK_勤怠.打刻区分 = 1 THEN '出勤' "
		xSql = xSql & "      WHEN WK_勤怠.打刻区分 = 2 THEN '退勤' "
		xSql = xSql & "      WHEN WK_勤怠.打刻区分 = 3 THEN "
		xSql = xSql & "                  CASE WHEN ISNULL(VM_ﾀｲﾑﾚｺｰﾀﾞｰ.入店ﾎﾞﾀﾝ名称,'') = '' THEN '入店' "
		xSql = xSql & "                       ELSE VM_ﾀｲﾑﾚｺｰﾀﾞｰ.入店ﾎﾞﾀﾝ名称 END "
		xSql = xSql & "      WHEN WK_勤怠.打刻区分 = 4 THEN "
		xSql = xSql & "                  CASE WHEN ISNULL(VM_ﾀｲﾑﾚｺｰﾀﾞｰ.退店ﾎﾞﾀﾝ名称,'') = '' THEN '退店' "
		xSql = xSql & "                       ELSE VM_ﾀｲﾑﾚｺｰﾀﾞｰ.退店ﾎﾞﾀﾝ名称 END "
		xSql = xSql & "      WHEN WK_勤怠.打刻区分 = 5 THEN '休憩開始' "
		xSql = xSql & "      WHEN WK_勤怠.打刻区分 = 6 THEN '休憩終了' "
		xSql = xSql & "      WHEN WK_勤怠.打刻区分 = 7 THEN CONVERT(Varchar,WK_勤怠.ｶｳﾝﾄ数) + '分休憩' "
		xSql = xSql & "      WHEN WK_勤怠.打刻区分 = 8 THEN VM_店舗別勤怠設定.ｶｳﾝﾄ1名称 "
		xSql = xSql & "      WHEN WK_勤怠.打刻区分 = 9 THEN VM_店舗別勤怠設定.ｶｳﾝﾄ2名称 "
		xSql = xSql & "      WHEN WK_勤怠.打刻区分 = 10 THEN VM_店舗別勤怠設定.ｶｳﾝﾄ3名称 "
		xSql = xSql & "  END AS 打刻区分名称 "
		xSql = xSql & ",WK_勤怠.打刻日時 "
		xSql = xSql & ",WK_勤怠.店舗CD "
		xSql = xSql & ",WM_入力店舗.店舗名称 "
		xSql = xSql & ",M_部署.部署CD "
		xSql = xSql & ",M_部署.部署名称 "
		'** FROM **
		xSql = xSql & "  FROM (SELECT 企業CD,社員CD,年月日,打刻日時,打刻区分,入力店舗CD AS 店舗CD,ｶｳﾝﾄ数 FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF) AS WK_勤怠 "
		'** JOIN **
		xSql = xSql & "  LEFT JOIN M_店舗 AS WM_入力店舗 "
		xSql = xSql & "    ON WK_勤怠.企業CD = WM_入力店舗.企業CD"
		xSql = xSql & "   AND WK_勤怠.店舗CD = WM_入力店舗.店舗CD"
		xSql = xSql & "   LEFT JOIN VM_ﾀｲﾑﾚｺｰﾀﾞｰ "
		xSql = xSql & "     ON WK_勤怠.企業CD = VM_ﾀｲﾑﾚｺｰﾀﾞｰ.企業CD "
		xSql = xSql & "    AND WK_勤怠.店舗CD = VM_ﾀｲﾑﾚｺｰﾀﾞｰ.店舗CD "
	End If
	'** JOIN **
	xSql = xSql & "  LEFT JOIN VM_店舗別勤怠設定"
	xSql = xSql & "    ON WK_勤怠.企業CD = VM_店舗別勤怠設定.企業CD"
	xSql = xSql & "   AND WK_勤怠.店舗CD = VM_店舗別勤怠設定.店舗CD"
	xSql = xSql & "  INNER JOIN M_社員"
	xSql = xSql & "    ON WK_勤怠.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND WK_勤怠.社員CD = M_社員.社員CD"
	xSql = xSql & "  INNER JOIN M_企業"
	xSql = xSql & "    ON WK_勤怠.企業CD = M_企業.企業CD"
	xSql = xSql & "  INNER JOIN M_店舗"
	xSql = xSql & "    ON WK_勤怠.企業CD = M_店舗.企業CD"
	If apstrTaishoType = "0" Then
		'所属
		xSql = xSql & " AND (CASE WHEN (CASE WHEN 新店舗開始日 = '9999/99/99'"
		xSql = xSql & "                      THEN 1 ELSE DATEDIFF(day,GETDATE(),新店舗開始日)"
		xSql = xSql & "                 END) > 0"
		xSql = xSql & "           THEN M_社員.店舗CD ELSE M_社員.新店舗CD"
		xSql = xSql & "      END) = M_店舗.店舗CD"
	Else
		'実績
		xSql = xSql & " AND WK_勤怠.店舗CD = M_店舗.店舗CD"
	End If
	xSql = xSql & "  LEFT JOIN M_部署"
	xSql = xSql & "    ON WK_勤怠.企業CD = M_部署.企業CD"
	If apstrTaishoType = "0" Then
		'所属
		xSql = xSql & " AND (CASE WHEN (CASE WHEN 新店舗開始日 = '9999/99/99'"
		xSql = xSql & "                      THEN 1 ELSE DATEDIFF(day,GETDATE(),新店舗開始日)"
		xSql = xSql & "                 END) > 0"
		xSql = xSql & "           THEN M_社員.部署CD ELSE M_社員.新部署CD"
		xSql = xSql & "      END) = M_部署.部署CD"
	Else
		'実績
		xSql = xSql & " AND WK_勤怠.部署CD = M_部署.部署CD"
	End If
	xSql = xSql & " LEFT JOIN M_管理区分 AS TMP管理区分1 "
	xSql = xSql & "   ON TMP管理区分1.企業CD = M_社員.企業CD "
	xSql = xSql & "  AND TMP管理区分1.管理区分CD = M_社員.管理区分 "
	xSql = xSql & " LEFT JOIN M_管理区分 AS TMP管理区分2 "
	xSql = xSql & "   ON TMP管理区分2.企業CD = M_社員.企業CD "
	xSql = xSql & "  AND TMP管理区分2.管理区分CD = M_社員.管理区分2 "
	xSql = xSql & " LEFT JOIN M_管理区分 AS TMP管理区分3 "
	xSql = xSql & "   ON TMP管理区分3.企業CD = M_社員.企業CD "
	xSql = xSql & "  AND TMP管理区分3.管理区分CD = M_社員.管理区分3 "
	'帳票表示設定
	xSql = xSql & xstrJoinSql

	'** WHERE **
	xSql = xSql & " WHERE EXISTS ( "
	xSql = xSql & "       SELECT * "
	xSql = xSql & "         FROM (" & cfGetTenpoSelectSqlSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId) & ") TMP_店舗"
	xSql = xSql & "        WHERE TMP_店舗.企業CD = M_店舗.企業CD "
	xSql = xSql & "          AND TMP_店舗.店舗CD = M_店舗.店舗CD "
	'企業CD
	If apstrKensakuKigyoCD <> "0" Then
		xSql = xSql & "      AND TMP_店舗.企業CD = " & apstrKensakuKigyoCD
	End If
	'店舗CD
	If apstrKensakuTenpoIdx <> "0" Then
		xSql = xSql & "  AND TMP_店舗.表示順 IN (" & apstrKensakuTenpoIdx & ")"
	End If
	xSql = xSql & ")"
	'対象期間
	If apstrKensakuJouken = "1" Then
		'実績
		If apstrHidukeShitei = "1" Then
			'月度指定
			xSql = xSql  & " AND CASE WHEN M_社員.社員区分 = 0 THEN "
			xSql = xSql  & " dbo.fn_GetGetsudo(CONVERT(VARCHAR,CONVERT(DATETIME,WK_勤怠.年月日),111), VM_店舗別勤怠設定.締日, VM_店舗別勤怠設定.月度ﾌﾗｸﾞ) ELSE "
			xSql = xSql  & " dbo.fn_GetGetsudo(CONVERT(VARCHAR,CONVERT(DATETIME,WK_勤怠.年月日),111), VM_店舗別勤怠設定.締日PA, VM_店舗別勤怠設定.月度ﾌﾗｸﾞPA) END = '" & apstrTaishoGatsudo & "'"
		Else
			'日付範囲指定
			xSql = xSql  & " AND WK_勤怠.年月日 BETWEEN '" & apstrTaishoDateFrom & "' AND '" & apstrTaishoDateTo & "'"
		End If
	Else
		'打刻詳細(エラー含む)
		xSql = xSql  & " AND WK_勤怠.年月日 = '" & apstrTaishoDateFrom & "'"
	End If
	'部署CD
	If apstrKensakuBushoCd <> "0" Then
		xSql = xSql & " AND RIGHT('00000000' + CAST(M_部署.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(M_部署.部署CD AS VARCHAR), 4) IN (" & apstrKensakuBushoCd & ")"
	End If
	'管理区分CD
	Select Case apstrKanriKubunType
	Case "0"
		'OR
		If apstrKanriKubunCSV <> "0" Then
			xSql = xSql & " AND (RIGHT('00' + CAST(TMP管理区分1.管理区分CD AS VARCHAR), 2) IN (" & apstrKanriKubunCSV & ")"
			xSql = xSql & "  OR  RIGHT('00' + CAST(TMP管理区分2.管理区分CD AS VARCHAR), 2) IN (" & apstrKanriKubunCSV & ")"
			xSql = xSql & "  OR  RIGHT('00' + CAST(TMP管理区分3.管理区分CD AS VARCHAR), 2) IN (" & apstrKanriKubunCSV & ")"
			xSql = xSql & ")"
		End If
	Case "1"
		'AND
		If apstrKanriKubun1 <> "0" Then
			xSql = xSql & " AND (RIGHT('00' + CAST(TMP管理区分1.管理区分CD AS VARCHAR), 2) = " & apstrKanriKubun1
			xSql = xSql & "  OR  RIGHT('00' + CAST(TMP管理区分2.管理区分CD AS VARCHAR), 2) = " & apstrKanriKubun1
			xSql = xSql & "  OR  RIGHT('00' + CAST(TMP管理区分3.管理区分CD AS VARCHAR), 2) = " & apstrKanriKubun1
			xSql = xSql & ")"
		End If
		If apstrKanriKubun2 <> "0" Then
			xSql = xSql & " AND (RIGHT('00' + CAST(TMP管理区分1.管理区分CD AS VARCHAR), 2) = " & apstrKanriKubun2
			xSql = xSql & "  OR  RIGHT('00' + CAST(TMP管理区分2.管理区分CD AS VARCHAR), 2) = " & apstrKanriKubun2
			xSql = xSql & "  OR  RIGHT('00' + CAST(TMP管理区分3.管理区分CD AS VARCHAR), 2) = " & apstrKanriKubun2
			xSql = xSql & ")"
		End If
		If apstrKanriKubun3 <> "0" Then
			xSql = xSql & " AND (RIGHT('00' + CAST(TMP管理区分1.管理区分CD AS VARCHAR), 2) = " & apstrKanriKubun3
			xSql = xSql & "  OR  RIGHT('00' + CAST(TMP管理区分2.管理区分CD AS VARCHAR), 2) = " & apstrKanriKubun3
			xSql = xSql & "  OR  RIGHT('00' + CAST(TMP管理区分3.管理区分CD AS VARCHAR), 2) = " & apstrKanriKubun3
			xSql = xSql & ")"
		End If
	End Select
	'社員区分
	Select Case apstrJugyouinKubun
	Case "0"
		xSql = xSql & " AND M_社員.社員区分 = 0"
	Case "1"
		xSql = xSql & " AND M_社員.社員区分 <> 0"
	End Select
	'従業員CD
	If apstrJugyouinCode <> "" Then
		xSql = xSql & " AND WK_勤怠.社員CD = " & apstrJugyouinCode
	End If
	If apstrKensakuJouken = "1" Then
		'B_勤怠F条件
		xSql = xSql & "  AND ((WK_勤怠.打刻出勤時間 IS NOT NULL AND WK_勤怠.打刻出勤時間 <> '')"
		xSql = xSql & "       OR (WK_勤怠.打刻退勤時間 IS NOT NULL AND WK_勤怠.打刻退勤時間 <> '')"
		xSql = xSql & "       OR (WK_勤怠.打刻休憩1開始時間 IS NOT NULL AND WK_勤怠.打刻休憩1開始時間 <> '')"
		xSql = xSql & "       OR (WK_勤怠.打刻休憩1終了時間 IS NOT NULL AND WK_勤怠.打刻休憩1終了時間 <> '')"
		xSql = xSql & "       OR (WK_勤怠.打刻休憩2開始時間 IS NOT NULL AND WK_勤怠.打刻休憩2開始時間 <> '')"
		xSql = xSql & "       OR (WK_勤怠.打刻休憩2終了時間 IS NOT NULL AND WK_勤怠.打刻休憩2終了時間 <> '')"
		xSql = xSql & "       OR (WK_勤怠.打刻休憩3開始時間 IS NOT NULL AND WK_勤怠.打刻休憩3開始時間 <> '')"
		xSql = xSql & "       OR (WK_勤怠.打刻休憩3終了時間 IS NOT NULL AND WK_勤怠.打刻休憩3終了時間 <> '')"
		xSql = xSql & "      ) "
	End If

	objConn.execute xSql,xCnt
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsertWork(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If
	'検索データ無し
	If xCnt = 0 Then
		apintErrCd = P_CON_ERR_DATA_NONE
		Exit Function
	End If



	'--------------------------------------------------------------------
	'②月度の空行作成　検索条件:実績の場合のみ
	'--------------------------------------------------------------------
	If apstrKensakuJouken = "1" Then
		'ワーク抽出
		xSql = ""
		xSql = xSql & " SELECT "
		xSql = xSql & "   企業CD "
		xSql = xSql & " , 企業名称L "
		xSql = xSql & " , 社員CD "
		xSql = xSql & " , 氏名 "
		xSql = xSql & " , 期間 "
		xSql = xSql & " , 店舗CD "
		xSql = xSql & " , 店舗名称 "
		xSql = xSql & " , ISNULL(社員区分,0) 社員区分 "
		xSql = xSql & " , 社員区分名 "
		xSql = xSql & " , 部署CD "
		xSql = xSql & " , 部署名称 "
		xSql = xSql & " , 管理区分CD "
		xSql = xSql & " , 管理区分名称 "
		xSql = xSql & " , 年月日 "
		xSql = xSql & " , ISNULL(CONVERT(varchar,企業CDL),'null') 企業CDL "
		xSql = xSql & " , 企業名称R "
		xSql = xSql & "   FROM SVB_ﾀｲﾑｶｰﾄﾞ "
		xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
		xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "  ORDER BY 企業CD, 店舗CD,社員CD, 年月日 "
		Select Case cfMkArraySearchData(xSql, xCount, xKinmu, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afInsertWork(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
		End Select

		'変数に格納
		aplngWk_KigyoCd    = xKinmu(0,0)
		aplngWk_KigyoCdL   = xKinmu(14,0)
		apstrWk_KigyoNmL   = xKinmu(1,0)
		apstrWk_KigyoNmR   = xKinmu(15,0)
		aplngWk_ShainCd    = xKinmu(2,0)
		apstrWk_ShainNm    = xKinmu(3,0)
		apstrWk_Date_Fr    = CDate(Left(xKinmu(4,0),10))
		apstrWk_Date_To    = CDate(Mid(xKinmu(4,0),11,10))
		aplngWk_TenpoCd    = xKinmu(5,0)
		apstrWk_TenpoNm    = xKinmu(6,0)
		apintWk_ShainKbn   = xKinmu(7,0)
		apstrWk_ShainKbnNm = xKinmu(8,0)
		aplngWk_BushoCd    = xKinmu(9,0)
		apstrWk_BushoNm    = xKinmu(10,0)
		aplngWk_KanriKbnCd = xKinmu(11,0)
		apstrWk_KanriKbnNm = xKinmu(12,0)
		apstrWk_Date       = apstrWk_Date_Fr
		xSqlYMD = ""

		For xIdx = 0 To xCount - 1

			'企業or店舗or社員ブレイク
			If CStr(aplngWk_KigyoCd) <> CStr(xKinmu(0,xIdx)) _
			   Or _
			   CStr(aplngWk_TenpoCd) <> CStr(xKinmu(5,xIdx)) _
			   Or _
			   CStr(aplngWk_ShainCd) <> CStr(xKinmu(2,xIdx)) Then

				Do Until Format(apstrWk_Date,"yyyymmdd") > Format(apstrWk_Date_To,"yyyymmdd")
					If xSqlYMD = "" Then 
						xSqlYMD = "SELECT '" & Format(apstrWk_Date,"yyyy/mm/dd") & "' 年月日"
					Else
						xSqlYMD = xSqlYMD & " UNION SELECT '" & Format(apstrWk_Date,"yyyy/mm/dd") & "'"
					End If
					'1日加算
					apstrWk_Date = DateAdd("d",1,apstrWk_Date)
				Loop

				'空行一括作成
				If Not afInsertWork_Karagyo_ALL(xSqlYMD) Then
					Exit Function
				End If
				
				'変数に格納
				aplngWk_KigyoCd    = xKinmu(0,xIdx)
				aplngWk_KigyoCdL   = xKinmu(14,xIdx)
				apstrWk_KigyoNmL   = xKinmu(1,xIdx)
				apstrWk_KigyoNmR   = xKinmu(15,xIdx)
				aplngWk_ShainCd    = xKinmu(2,xIdx)
				apstrWk_ShainNm    = xKinmu(3,xIdx)
				apstrWk_Date_Fr    = CDate(left(xKinmu(4,xIdx),10))
				apstrWk_Date_To    = CDate(mid(xKinmu(4,xIdx),11,10))
				aplngWk_TenpoCd    = xKinmu(5,xIdx)
				apstrWk_TenpoNm    = xKinmu(6,xIdx)
				apintWk_ShainKbn   = xKinmu(7,xIdx)
				apstrWk_ShainKbnNm = xKinmu(8,xIdx)
				aplngWk_BushoCd    = xKinmu(9,xIdx)
				apstrWk_BushoNm    = xKinmu(10,xIdx)
				aplngWk_KanriKbnCd = xKinmu(11,xIdx)
				apstrWk_KanriKbnNm = xKinmu(12,xIdx)
				apstrWk_Date       = apstrWk_Date_Fr
				xSqlYMD = ""
			End If
				
			'日付ブレイク
			Do Until Format(apstrWk_Date,"yyyymmdd") = Format(xKinmu(13,xIdx),"yyyymmdd")
				If xSqlYMD = "" Then
					xSqlYMD = "SELECT '" & Format(apstrWk_Date,"yyyy/mm/dd") & "' 年月日"
				Else
					xSqlYMD = xSqlYMD & " UNION SELECT '" & Format(apstrWk_Date,"yyyy/mm/dd") & "'"
				End If
				'1日加算
				apstrWk_Date = DateAdd("d",1,apstrWk_Date)
			Loop
			'1日加算
			apstrWk_Date = DateAdd("d",1,apstrWk_Date)
		Next

		'終了処理
		Do Until Format(apstrWk_Date,"yyyymmdd") > Format(apstrWk_Date_To,"yyyymmdd")
			If xSqlYMD = "" Then
				xSqlYMD = "SELECT '" & Format(apstrWk_Date,"yyyy/mm/dd") & "' 年月日"
			Else
				xSqlYMD = xSqlYMD & " UNION SELECT '" & Format(apstrWk_Date,"yyyy/mm/dd") & "'"
			End If
			'1日加算
			apstrWk_Date = DateAdd("d",1,apstrWk_Date)
		Loop
	
		'空行一括作成
		If Not afInsertWork_Karagyo_ALL(xSqlYMD) Then
			Exit Function
		End If
	End If
	
	afInsertWork = True
	
End Function
%>

<%
Function afInsertWork_Karagyo_ALL(vSqlYMD)
'************************************************************************
'*  関数名　　　: Function afInsWork_Karagyo_ALL(vSqlYMD)
'*  機能概要　　: ワーク作成（空行）
'*  引数　　　　: vSqlYMD : 空行登録対象の日付抽出用SQL
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt


On Error Resume Next

	afInsertWork_Karagyo_ALL = False


	If vSqlYMD <> "" Then
		xSql = "INSERT INTO SVB_ﾀｲﾑｶｰﾄﾞ "
		xSql = xSql & " ([SESSIONID] "
		xSql = xSql & " , [作成日時] "
		xSql = xSql & " , [企業CD] "
		xSql = xSql & " , [企業CDL] "
		xSql = xSql & " , [企業名称L] "
		xSql = xSql & " , [企業名称R] "
		xSql = xSql & " , [社員CD] "
		xSql = xSql & " , [氏名] "
		xSql = xSql & " , [月度] "
		xSql = xSql & " , [期間] "
		xSql = xSql & " , [年月日] "
		xSql = xSql & " , [曜日区分] "
		xSql = xSql & " , [曜日] "
		xSql = xSql & " , [店舗CD] "
		xSql = xSql & " , [店舗名称] "
		xSql = xSql & " , [社員区分] "
		xSql = xSql & " , [社員区分名] "
		xSql = xSql & " , [出勤区分] "
		xSql = xSql & " , [出勤区分名] "
		xSql = xSql & " , [打刻出勤時間] "
		xSql = xSql & " , [打刻退勤時間] "
		xSql = xSql & " , [打刻休憩1開始時間] "
		xSql = xSql & " , [打刻休憩1終了時間] "
		xSql = xSql & " , [打刻休憩2開始時間] "
		xSql = xSql & " , [打刻休憩2終了時間] "
		xSql = xSql & " , [打刻休憩3開始時間] "
		xSql = xSql & " , [打刻休憩3終了時間] "
		xSql = xSql & " , [部署CD] "
		xSql = xSql & " , [部署名称] "
		xSql = xSql & " , [管理区分CD] "
		xSql = xSql & " , [管理区分名称]) "
		xSql = xSql & " SELECT "
		xSql = xSql &  "'" & apstrSessionId & "'"
		xSql = xSql & ",'" & apstrCreateDate & "'"
		xSql = xSql & ","  & aplngWk_KigyoCd
		xSql = xSql & ","  & aplngWk_KigyoCdL
		xSql = xSql & ",'" & apstrWk_KigyoNmL & "'"
		xSql = xSql & ",'" & apstrWk_KigyoNmR & "'"
		xSql = xSql & ","  & aplngWk_ShainCd
		xSql = xSql & ",'" & apstrWk_ShainNm & "'"

		If apstrKensakuJouken = "1" Then
		'実績
			If apstrHidukeShitei = "1" Then
			'月度指定
				xSql = xSql  & ",'" & apstrTaishoGatsudo & "'"
			Else
			'日付範囲指定
				xSql = xSql  & ",''"
			End If
		Else
		'打刻詳細(エラー含む)
			xSql = xSql  & ",''"
		End If
		xSql = xSql & ",'" & apstrWk_Date_Fr & apstrWk_Date_To & "'"
		xSql = xSql & ", WK空行年月日.年月日"
		xSql = xSql & ", DATEPART(WEEKDAY,WK空行年月日.年月日)"
		xSql = xSql & ", LEFT(DATENAME(WEEKDAY,WK空行年月日.年月日),1)"
		xSql = xSql & ","  & aplngWk_TenpoCd
		xSql = xSql & ",'" & apstrWk_TenpoNm & "'"
		xSql = xSql & ","  & apintWk_ShainKbn
		xSql = xSql & ",'" & apstrWk_ShainKbnNm & "'"
		xSql = xSql & ", ISNULL(勤務区分,2)"
		xSql = xSql & ", CASE ISNULL(勤務区分,2)"
		xSql = xSql & "  when 0 Then '通常' when 1 Then '休出' when 2 Then '公休' when 3 Then '有給'"
		xSql = xSql & "  when 4 Then '代休' when 5 Then '欠勤' when 6 Then '忌引' End "
		xSql = xSql & ",'','','','','','','',''"
		xSql = xSql & ","  & aplngWk_BushoCd
		xSql = xSql & ",'" & apstrWk_BushoNm & "'"
		xSql = xSql & ","  & aplngWk_KanriKbnCd
		xSql = xSql & ",'" & apstrWk_KanriKbnNm & "'"
		xSql = xSql & " FROM (" & vSqlYMD & ") AS WK空行年月日"
		xSql = xSql & " LEFT JOIN ( SELECT B_勤怠F.年月日,B_勤怠F.勤務区分 "
		xSql = xSql & "               FROM B_勤怠F "
		xSql = xSql & "               LEFT JOIN M_社員 "
		xSql = xSql & "                 ON B_勤怠F.企業CD = M_社員.企業CD "
		xSql = xSql & "                AND B_勤怠F.社員CD = M_社員.社員CD "
		xSql = xSql & "               LEFT JOIN M_店舗 "
		xSql = xSql & "                 ON B_勤怠F.企業CD = M_店舗.企業CD "
		If apstrTaishoType = "0" Then
			'所属
			xSql = xSql & "            AND (CASE WHEN (CASE WHEN 新店舗開始日 = '9999/99/99'"
			xSql = xSql & "                                 THEN 1 ELSE DATEDIFF(day,GETDATE(),新店舗開始日) "
			xSql = xSql & "                            END) > 0 "
			xSql = xSql & "                      THEN M_社員.店舗CD ELSE M_社員.新店舗CD "
			xSql = xSql & "                 END) = M_店舗.店舗CD "
		Else
			'実績
			xSql = xSql & "            AND B_勤怠F.店舗CD = M_店舗.店舗CD "
		End If
		xSql = xSql & "               LEFT JOIN M_部署 "
		xSql = xSql & "                 ON B_勤怠F.企業CD = M_部署.企業CD "
		If apstrTaishoType = "0" Then
			'所属
			xSql = xSql & "            AND (CASE WHEN (CASE WHEN 新店舗開始日 = '9999/99/99'"
			xSql = xSql & "                                 THEN 1 ELSE DATEDIFF(day,GETDATE(),新店舗開始日) "
			xSql = xSql & "                            END) > 0 "
			xSql = xSql & "                      THEN M_社員.部署CD ELSE M_社員.新部署CD "
			xSql = xSql & "                 END) = M_部署.部署CD "
		Else
			'実績
			xSql = xSql & "            AND B_勤怠F.部署CD = M_部署.部署CD "
		End If
		xSql = xSql & "              WHERE B_勤怠F.企業CD = " & aplngWk_KigyoCd
		xSql = xSql & "                AND B_勤怠F.社員CD = " & aplngWk_ShainCd
		xSql = xSql & "                AND M_店舗.店舗CD = " & aplngWk_TenpoCd
		xSql = xSql & "                AND M_部署.部署CD = " & aplngWk_BushoCd
		xSql = xSql & "           ) WK勤務区分 "
		xSql = xSql & "   ON WK空行年月日.年月日 = WK勤務区分.年月日 "

		objConn.execute xSql,xCnt
		If err<>0 Then
			'エラー
			Call csOutputLogTxt(err.number, "afInsertWork_Karagyo_ALL(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		End If
	End If
	
	
	afInsertWork_Karagyo_ALL = True
	
End Function
%>

<%
Function afGetMeisaiTenpoList()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiTenpoList()
'*  機能概要　　: 検索条件(店舗リスト)取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xTableName

	afGetMeisaiTenpoList = False

	If apstrKensakuJouken = "1" Then
		xTableName = "SVB_ﾀｲﾑｶｰﾄﾞ"
	Else
		xTableName = "SVB_ﾀｲﾑｶｰﾄﾞ2"
	End If

	xSql = ""
	xSql = xSql & " SELECT RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 5) AS 店舗CD "
	xSql = xSql & "      , 店舗名称 "
	xSql = xSql & "        ,CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD "
	xSql = xSql & "   FROM " & xTableName
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "  GROUP BY 企業CD,店舗CD,店舗名称"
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
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetMeisaiData = False

	If apstrKensakuJouken = "1" Then
		xSql = ""
		xSql = xSql & " SELECT 企業CD "
		xSql = xSql & "      , 企業CDL "
		xSql = xSql & "      , 企業名称L "
		xSql = xSql & "      , ISNULL(企業名称R,'') "
		xSql = xSql & "      , 月度 "
		xSql = xSql & "      , 期間 "
		xSql = xSql & "      , 部署CD "
		xSql = xSql & "      , 部署名称 "
		xSql = xSql & "      , SVB_ﾀｲﾑｶｰﾄﾞ.年月日 "
		xSql = xSql & "      , CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 1 ELSE 曜日区分 END AS 曜日区分 "
		xSql = xSql & "      , 曜日 "
		xSql = xSql & "      , 出勤区分名 "
		xSql = xSql & "      , 打刻出勤時間 "
		xSql = xSql & "      , 打刻退勤時間 "
		xSql = xSql & "      , 打刻休憩1開始時間 "
		xSql = xSql & "      , 打刻休憩1終了時間 "
		xSql = xSql & "      , 打刻休憩2開始時間 "
		xSql = xSql & "      , 打刻休憩2終了時間 "
		xSql = xSql & "      , 打刻休憩3開始時間 "
		xSql = xSql & "      , 打刻休憩3終了時間 "
		xSql = xSql & "      , CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD "
		xSql = xSql & "   FROM SVB_ﾀｲﾑｶｰﾄﾞ "
		xSql = xSql & "   LEFT JOIN M_祝祭日 "
		xSql = xSql & "     ON SVB_ﾀｲﾑｶｰﾄﾞ.年月日 = M_祝祭日.年月日 "
		xSql = xSql & "  WHERE SVB_ﾀｲﾑｶｰﾄﾞ.SESSIONID = '" & apstrSessionId & "'"
		xSql = xSql & "    AND SVB_ﾀｲﾑｶｰﾄﾞ.作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "    AND SVB_ﾀｲﾑｶｰﾄﾞ.企業CD = " & CLng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND SVB_ﾀｲﾑｶｰﾄﾞ.店舗CD = " & CLng(Right(apstrMeisaiTenpoCd,4))
		xSql = xSql & "    AND SVB_ﾀｲﾑｶｰﾄﾞ.社員CD = " & CLng(apstrMeisaiJugyouinCd)
		xSql = xSql & "  ORDER BY SORT企業CD,SVB_ﾀｲﾑｶｰﾄﾞ.店舗CD,SVB_ﾀｲﾑｶｰﾄﾞ.社員CD,SVB_ﾀｲﾑｶｰﾄﾞ.年月日"
	Else
		xSql = ""
		xSql = xSql & " SELECT 企業CD "
		xSql = xSql & "      , 企業CDL "
		xSql = xSql & "      , 企業名称L "
		xSql = xSql & "      , ISNULL(企業名称R,'') "
		xSql = xSql & "      , 部署CD "
		xSql = xSql & "      , 部署名称 "
		xSql = xSql & "      , 年月日 "
		xSql = xSql & "      , 入力店舗CD "
		xSql = xSql & "      , 入力店舗名称 "
		xSql = xSql & "      , 打刻日時 "
		xSql = xSql & "      , 打刻区分名称 "
		xSql = xSql & "      , CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END AS SORT企業CD "
		xSql = xSql & "   FROM SVB_ﾀｲﾑｶｰﾄﾞ2 "
		xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
		xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "    AND 企業CD = " & CLng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & CLng(Right(apstrMeisaiTenpoCd,4))
		xSql = xSql & "    AND 社員CD = " & CLng(apstrMeisaiJugyouinCd)
		xSql = xSql & "  ORDER BY SORT企業CD,店舗CD,社員CD,年月日,打刻日時"
	End If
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
Sub asCreateHtml_Jouken()
'************************************************************************
'*  関数名　　　: Function asCreateHtml_Jouken()
'*  機能概要　　: 検索条件HTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
Dim xTaishoKikan
Dim xKikanCol
Dim xKigyoTitle
Dim xTaishou
Dim xJugyouinKubun
Dim xTenpoCol
Dim xKanriKubunArr
Dim xKanriKubunTxt
Dim xKanriKubunAlt
Dim xKanriCount
Dim xIdx


	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrSystemDate)
	End If

	'ﾀｲﾄﾙ設定(対象期間)
	If apstrKensakuJouken = "1" Then
		xTaishoKikan = "対象期間"
	Else
		xTaishoKikan = "年月日"
	End If
	xKikanCol = 3
	If Cstr(Session("wk_ComType")) = CON_TENPO Then
		'店舗ログイン
		If apstrKensakuJouken = "1" Then
			xKikanCol = 1
		End If
	End If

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

	'表示対象データ
	If CStr(apstrTaishoType) = "0" Then
		xTaishou = "現在の所属の店舗で集約して表示"
	Else
		xTaishou = "入力実績の店舗で表示"
	End If
	If apstrKensakuJouken = "1" Then
		xTenpoCol = 1
	Else
		xTenpoCol = 3
	End If


	'従業員区分
	xJugyouinKubun = "全員"
	If CStr(apstrJugyouinKubun) = "0" Then
		xJugyouinKubun = "社員"
	ElseIf CStr(apstrJugyouinKubun) = "1" Then
		xJugyouinKubun = "ＰＡ"
	End If

	'管理区分
	apstrKanriKubunName = Replace(apstrKanriKubunName,"選択無し","")
	xKanriKubunArr = Split(apstrKanriKubunName,",")
	xKanriKubunTxt = ""
	xKanriKubunAlt = ""
	xKanriCount = 0
	For xIdx = 0 To Ubound(xKanriKubunArr)
		If Trim(xKanriKubunArr(xIdx)) <> "" Then
			If xKanriKubunTxt = "" Then
				xKanriKubunTxt = Trim(xKanriKubunArr(xIdx))
			End If
			If xKanriKubunAlt = "" Then
				xKanriKubunAlt = Trim(xKanriKubunArr(xIdx))
			Else
				xKanriKubunAlt = xKanriKubunAlt & vbCrLf & Trim(xKanriKubunArr(xIdx))
			End If
			xKanriCount = xKanriCount + 1
		End If
	Next
	If xKanriCount > 1 Then
		xKanriKubunTxt = xKanriKubunTxt & "、その他" & (xKanriCount - 1) & "項目"
	Else
		xKanriKubunAlt = ""
	End If
%>
<!-- 前へ / 次へ ボタン -->
<br>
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

<!-- 検索条件 -->
<div class="divMeisaiFrame">
<table>
	<tr>
		<td width="100px"><%= xTaishoKikan %></td>
		<td>：&nbsp;&nbsp;</td>
		<td id="taishoubi" colspan="<%= xKikanCol %>" nowrap></td>
<%	If xKikanCol <> 3 Then%>
		<td width="130px">表示対象データ</td>
		<td>：&nbsp;&nbsp;</td>
		<td><%= xTaishou %></td>
<%	End If%>
	</tr>
<%	If Cstr(xKigyoTitle) <> "" Then%>
	<tr>
		<td width="100px"><%= xKigyoTitle %></td>
		<td>：&nbsp;&nbsp;</td>
		<td id="kigyoumei" colspan="3"></td>
	</tr>
<%	End If%>

<%	If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
	<tr>
		<td>店舗名</td>
		<td>：&nbsp;&nbsp;</td>
		<td width="350px" colspan="<%=xTenpoCol%>">
			<select id="selTenpo_meisai" class="sel_MeisaiTenpo">
				<%Call csMakeList(apstrMeisaiTenpoList, 0, 1, Null, False, aplngMeisaiTenpoCnt)%>
			</select>
		</td>
<%		If xTenpoCol <> 3 Then%>
		<td width="130px">表示対象データ</td>
		<td>：&nbsp;&nbsp;</td>
		<td><%= xTaishou %></td>
<%		End If%>
	</tr>
<%	Else%>
		<input type="hidden" id="selTenpo_meisai" value="<%= cfZeroFmt(Clng(aplngLogonKigyoCd),8) & cfZeroFmt(Clng(aplngTenpoCd),5) %>">
<%	End If%>
	<tr>
		<td width="100px">部署名</td>
		<td>：&nbsp;&nbsp;</td>
		<td id="bushomei" width="350px"></td>
		<td width="130px">管理区分</td>
		<td>：&nbsp;&nbsp;</td>
		<td><span title="<% = xKanriKubunAlt %>"><%= xKanriKubunTxt %></span></td>
	</tr>
	<tr>
		<td width="100px">従業員区分</td>
		<td>：&nbsp;&nbsp;</td>
		<td><%= xJugyouinKubun %></td>
		<td width="130px">従業員</td>
		<td>：&nbsp;&nbsp;</td>
		<td>
			<select id="selJugyouin_meisai" class="sel_MeisaiTenpo"></select>
		</td>
	</tr>
</table>
</div>

<!-- PDF出力ﾎﾞﾀﾝ表示 -->
<br>
<%	If apstrKensakuJouken = "1" Then%>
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
'JavaScript関数読込
Call asJavaScript_MeisaiTenpo()
%>

<%
End Sub
%>

<%
Sub asCreateHtml_MeisaiJisseki()
'************************************************************************
'*  関数名　　　: Sub asCreateHtml_MeisaiJisseki()
'*  機能概要　　: 明細画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xTaishoubi
Dim xFromTo
Dim xFrom
Dim xTo
Dim xKigyoName

Const CON_KIGYO_CD  = 0		'企業CD
Const CON_KIGYOL_CD = 1		'企業CDL
Const CON_KIGYOL_NM = 2		'企業名称L
Const CON_KIGYOR_NM = 3		'企業名称R
Const CON_GATSUDO   = 4		'月度
Const CON_KIKAN     = 5		'期間
Const CON_BUSHO_CD  = 6		'部署CD
Const CON_BUSHO_NM  = 7		'部署名称
Const CON_DATE      = 8		'年月日
Const CON_DAY_KBN   = 9		'曜日区分
Const CON_DAY_NM    = 10	'曜日
Const CON_KBN_NM    = 11	'出勤区分名
Const CON_SHUKKIN   = 12	'打刻出勤時間
Const CON_TAIKIN    = 13	'打刻退勤時間
Const CON_REST_1_S  = 14	'打刻休憩1開始時間
Const CON_REST_1_E  = 15	'打刻休憩1終了時間
Const CON_REST_2_S  = 16	'打刻休憩2開始時間
Const CON_REST_2_E  = 17	'打刻休憩2終了時間
Const CON_REST_3_S  = 18	'打刻休憩3開始時間
Const CON_REST_3_E  = 19	'打刻休憩3終了時間


	'対象日のｾｯﾄ
	xTaishoubi = ""
	xFrom = Left(apstrMeisaiData(CON_KIKAN,0),10)
	xTo   = Right(apstrMeisaiData(CON_KIKAN,0),10)
	xFromTo = ""
	xFromTo = xFromTo & Left(xFrom,4) & "年" & Mid(xFrom,6,2) & "月" & Right(xFrom,2) & "日"
	xFromTo = xFromTo & "～"
	xFromTo = xFromTo & Left(xTo,4) & "年" & Mid(xTo,6,2) & "月" & Right(xTo,2) & "日"
	If apstrHidukeShitei = "1" Then
		'月度
		xTaishoubi = xTaishoubi & Left(apstrMeisaiData(CON_GATSUDO,0),4) & "年"
		xTaishoubi = xTaishoubi & Right(apstrMeisaiData(CON_GATSUDO,0),2) & "月度"
		xTaishoubi = xTaishoubi & "["
		xTaishoubi = xTaishoubi & xFromTo
		xTaishoubi = xTaishoubi & "]"
	Else
		'日付範囲
		xTaishoubi = xTaishoubi & xFromTo
	End If

	xKigyoName = ""
	xKigyoName = apstrMeisaiData(CON_KIGYOR_NM,0)
	xKigyoName = Replace(xKigyoName,"企業(R)","")
	xKigyoName = Replace(xKigyoName,"企業(E)","")
	xKigyoName = Replace(xKigyoName,":","")
	xKigyoName = Replace(xKigyoName,apstrMeisaiData(CON_KIGYO_CD,0),"")
	xKigyoName = Trim(xKigyoName)
%>
<!-- 明細 -->
<table class="tbl_radius tbl_shadow tbl_center" width="680px" style="margin:5px;">
<colgroup>
	<col width="25px" nowrap><%'日付%>
	<col width="25px" nowrap><%'曜日%>
	<col width="70px" nowrap><%'勤務区分%>
	<col width="70px" nowrap><%'出勤%>
	<col width="70px" nowrap><%'退勤%>
	<!-- 休憩 -->
	<col width="70px" nowrap><%'休憩1開始%>
	<col width="70px" nowrap><%'休憩1終了%>
	<col width="70px" nowrap><%'休憩2開始%>
	<col width="70px" nowrap><%'休憩2終了%>
	<col width="70px" nowrap><%'休憩3開始%>
	<col width="70px" nowrap><%'休憩3終了%>
</colgroup>
	<thead>
		<tr>
			<td class="cell_header cell_center" rowspan="2">日付</td>
			<td class="cell_header cell_center" rowspan="2">曜日</td>
			<td class="cell_header cell_center" rowspan="2">勤務区分</td>
			<td class="cell_header cell_center" rowspan="2">出勤</td>
			<td class="cell_header cell_center" rowspan="2">退勤</td>
			<td class="cell_header cell_center" colspan="2">休憩1</td>
			<td class="cell_header cell_center" colspan="2">休憩2</td>
			<td class="cell_header cell_center" colspan="2">休憩3</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">開始</td>
			<td class="cell_header cell_center">終了</td>
			<td class="cell_header cell_center">開始</td>
			<td class="cell_header cell_center">終了</td>
			<td class="cell_header cell_center">開始</td>
			<td class="cell_header cell_center">終了</td>
		</tr>
	</thead>
	<tbody>
<%	For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
		<tr>
			<td class="cell_field cell_center">
				<font class="colorWeekday<%=apstrMeisaiData(CON_DAY_KBN,xIdx)%>"><%= Right(apstrMeisaiData(CON_DATE,xIdx),2) %></font>
			</td>
			<td class="cell_field cell_center">
				<font class="colorWeekday<%=apstrMeisaiData(CON_DAY_KBN,xIdx)%>"><%= apstrMeisaiData(CON_DAY_NM,xIdx) %></font>
			</td>
			<td class="cell_field cell_center"><%= apstrMeisaiData(CON_KBN_NM,xIdx) %></td>
			<td class="cell_field cell_center"><%= apstrMeisaiData(CON_SHUKKIN,xIdx) %></td>
			<td class="cell_field cell_center"><%= apstrMeisaiData(CON_TAIKIN,xIdx) %></td>
			<td class="cell_field cell_center"><%= apstrMeisaiData(CON_REST_1_S,xIdx) %></td>
			<td class="cell_field cell_center"><%= apstrMeisaiData(CON_REST_1_E,xIdx) %></td>
			<td class="cell_field cell_center"><%= apstrMeisaiData(CON_REST_2_S,xIdx) %></td>
			<td class="cell_field cell_center"><%= apstrMeisaiData(CON_REST_2_E,xIdx) %></td>
			<td class="cell_field cell_center"><%= apstrMeisaiData(CON_REST_3_S,xIdx) %></td>
			<td class="cell_field cell_center"><%= apstrMeisaiData(CON_REST_3_E,xIdx) %></td>
		</tr>
<%	Next%>
	</tbody>
</table>

<script Language="JavaScript">
<!--
    $(function () {
		//ヘッダー情報のセット
		$("#taishoubi").text('<%= xTaishoubi %>');
		$("#kigyoumei").text('<%= xKigyoName %>');
		$("#bushomei").text('<%= apstrMeisaiData(CON_BUSHO_NM,0) %>');

		//ｽｸﾛｰﾙされないﾊﾞｸﾞ対応
		$("#divMeisai_meisai").hide();
		$("#divMeisai_meisai").show();
	})

//-->
</script>
<%
End Sub
%>

<%
Sub asCreateHtml_MeisaiDakoku()
'************************************************************************
'*  関数名　　　: Sub asCreateHtml_MeisaiDakoku()
'*  機能概要　　: 明細画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xTaishoubi
Dim xFromTo
Dim xFrom
Dim xTo
Dim xKigyoName

Const CON_KIGYO_CD     = 0	'企業CD
Const CON_KIGYOL_CD    = 1	'企業CDL
Const CON_KIGYOL_NM    = 2	'企業名称L
Const CON_KIGYOR_NM    = 3	'企業名称R
Const CON_BUSHO_CD     = 4	'部署CD
Const CON_BUSHO_NM     = 5	'部署名称
Const CON_DATE         = 6	'年月日
Const CON_TENPO_CD     = 7	'入力店舗CD
Const CON_TENPO_NM     = 8	'入力店舗名称
Const CON_DAKOKU_TIME  = 9	'打刻日時
Const CON_DAKOKU_KBNNM = 10	'打刻区分名称

	'対象日のｾｯﾄ
	xTaishoubi = ""
	xFrom = Left(apstrMeisaiData(CON_DATE,0),10)
	'打刻詳細
	xTaishoubi = xTaishoubi & xFromTo & Left(xFrom,4) & "年" & Mid(xFrom,6,2) & "月" & Right(xFrom,2) & "日"

	xKigyoName = ""
	xKigyoName = apstrMeisaiData(CON_KIGYOR_NM,0)
	xKigyoName = Replace(xKigyoName,"企業(R)","")
	xKigyoName = Replace(xKigyoName,"企業(E)","")
	xKigyoName = Replace(xKigyoName,":","")
	xKigyoName = Replace(xKigyoName,apstrMeisaiData(CON_KIGYO_CD,0),"")
	xKigyoName = Trim(xKigyoName)
%>
<!-- 明細 -->
<table class="tbl_radius tbl_shadow tbl_center" width="500px" style="margin:5px;">
<colgroup>
	<col width="250px" nowrap><%'入力店舗CD 入力店舗名称%>
	<col width="150px" nowrap><%'打刻日時%>
	<col width="100px" nowrap><%'打刻区分%>
</colgroup>
	<thead>
		<tr>
			<td class="cell_header cell_center">入力店舗</td>
			<td class="cell_header cell_center">打刻日時</td>
			<td class="cell_header cell_center">打刻区分</td>
		</tr>
	</thead>
	<tbody>
<%	For xIdx = 0 To Ubound(apstrMeisaiData,2)%>
		<tr>
			<td class="cell_field cell_left"   nowrap>(<%= apstrMeisaiData(CON_TENPO_CD,xIdx) %>)<%= apstrMeisaiData(CON_TENPO_NM,xIdx) %></td>
			<td class="cell_field cell_left"   nowrap><%= apstrMeisaiData(CON_DAKOKU_TIME,xIdx) %></td>
			<td class="cell_field cell_center" nowrap><%= apstrMeisaiData(CON_DAKOKU_KBNNM,xIdx) %></td>
		</tr>
<%	Next%>
	</tbody>
</table>

<script Language="JavaScript">
<!--
    $(function () {
		//ヘッダー情報のセット
		$("#taishoubi").text('<%= xTaishoubi %>');
		$("#kigyoumei").text('<%= xKigyoName %>');
		$("#bushomei").text('<%= apstrMeisaiData(CON_BUSHO_NM,0) %>');

		//ｽｸﾛｰﾙされないﾊﾞｸﾞ対応
		$("#divMeisai_meisai").hide();
		$("#divMeisai_meisai").show();
	})

//-->
</script>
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
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xobjSvf		'帳票エンジン
Dim xIdx

On Error Resume Next

	afReportHTML = False

	'帳票データ抽出用SQL
	xSql = " SELECT * , Right('0000000' + convert(varchar, 企業CD), 8) + Right('000' + convert(varchar, 店舗CD), 4) + Right('0000000' + convert(varchar, 社員CD), 8) AS 改ページキー"
	If apstrHidukeShitei = "1" Then
		xSql = xSql & ",Left(月度,4)+'年'+ SUBSTRING(月度,6,2)+'月度　　' "
		xSql = xSql & " +'[' +left(期間,4) + '年' + SUBSTRING(期間,6,2) + '月' + SUBSTRING(期間,9,2) + '日～'"
		xSql = xSql & " +SUBSTRING(期間,11,4) + '年' + SUBSTRING(期間,16,2) + '月' + SUBSTRING(期間,19,2) + '日]' as 年月度"
	Else
		xSql = xSql & ",Left(期間,4) + '年' + SUBSTRING(期間,6,2) + '月' + SUBSTRING(期間,9,2) + '日～'"
		xSql = xSql & " +SUBSTRING(期間,11,4) + '年' + SUBSTRING(期間,16,2) + '月' + SUBSTRING(期間,19,2) + '日' as 年月度"
	End If
	xSql = xSql & "  FROM SVB_ﾀｲﾑｶｰﾄﾞ "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
	If apstrMeisaiTenpoCd <> "" Then
		xSql = xSql & "    AND 企業CD = " & CLng(Left(apstrMeisaiTenpoCd,8))
		xSql = xSql & "    AND 店舗CD = " & CLng(Right(apstrMeisaiTenpoCd,4))
	End If
	If apstrMeisaiJugyouinCd <> "" Then
		xSql = xSql & "    AND 社員CD = " & CLng(apstrMeisaiJugyouinCd)
	End If
	xSql = xSql & " ORDER BY CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END,店舗CD,社員CD,年月日"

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
	xobjSvf.pLayoutFileName = "gbr180.xml"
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
			SubPdfWin = window.open('../tbr180/pop_pdf.asp?hidPdfName=<%=fName%>&hidType=1','',jOption)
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