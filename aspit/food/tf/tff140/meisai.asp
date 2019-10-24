<%@ Language=VBScript %>
<% Option Explicit %>
<!-- meisai.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tff140/const.asp"-->
<!--#INCLUDE FILE="../tff140/meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>

<%
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"


'【検索部の引継】
Dim apstrKensakuShimeDate	'締年月
Dim apstrKensakuShimeKubun	'処理区分[0:締処理/1:締解除]
Dim apstrKensakuTenpoCdFrom	'店舗CDFrom
Dim apstrKensakuTenpoCdTo	'店舗CDTo
Dim apstrKensakuTenpoKubun	'店舗検索対象[0:値指定/1:範囲指定]
Dim apstrKensakuTenpoName	'店舗名称

'【明細部の変数】
Dim apstrGatsudoStart		'選択月度の開始日
Dim apstrGatsudoEnd			'選択月度の終了日
Dim apstrBackGatsudo		'選択月度の前月度
Dim apstrBackGatsudoStart	'選択月度の前月度の開始日
Dim apstrBackGatsudoEnd		'選択月度の前月度の終了日
Dim apstrMeisaiData()		'明細表示するデータ
Dim apstrMeisaiCount		'明細表示するデータ数
Const P_CON_MEISAI_TENPO_CD   = 0	'店舗CD
Const P_CON_MEISAI_TENPO_NM   = 1	'店舗名称
Const P_CON_MEISAI_TYPE       = 2	'状態[0:処理対象/1:前無(締時)/2:締済(締時)/3:未来締済(解除時)/4:未締(解除時)]
Const P_CON_MEISAI_CHECK_FLG  = 3	'チェックボックス表示フラグ[0:非表示/1:表示]
Const P_CON_MEISAI_KIND_TEXT  = 4	'種類のテキスト
Const P_CON_MEISAI_SHIME_DATE = 5	'締日時のテキスト
Const P_CON_MEISAI_BIKOU_TEXT = 6	'備考のテキスト
Const P_CON_MEISAI_MAX        = 6	'列の最大数

'登録用変数
Dim apstrCheckTenpoCd	'チェックした店舗(CSV形式⇒配列化)
Dim apstrSessionId		'SESSIONID
Dim apstrSystemDate		'システム日付[yyyy/mm/dd hh:nn:ss]



	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	If apintErrCd <> 0 Then
		'エラー画面表示
		Select Case apstrPhase
			Case P_CON_PHASE_SHIME_EXE, P_CON_PHASE_EXE_RUNNING
				Call asMakeErrorHtmlForOnlyMessage()
			Case Else
				Call asMakeErrorHtml()
		End Select
	End If


Sub asMain()
'************************************************************************
'*  関数名　　　: Sub asMain()
'*  機能概要　　: 明細表示メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim objBASP
Dim xData()
Dim xCount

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

	'引継項目(マスタ情報)
	apstrShimebi     = CStr(Trim(Request("hidShimebi")))	'締日
	apstrGatsudoFlag = CStr(Trim(Request("hidGatsudoFlag")))'月度フラグ

	'引継項目(検索部)
	Set objBASP = Server.CreateObject("BASP21")
	apstrKensakuShimeDate   = CStr(Trim(Request("selGatsudo")))			'締年月
	apstrKensakuShimeKubun  = CStr(Trim(Request("rdoShime")))			'処理区分[0:締処理/1:締解除]
	apstrKensakuTenpoCdFrom = CStr(Trim(Request("txtTenpoCodeFrom")))	'店舗CDFrom
	apstrKensakuTenpoCdTo   = CStr(Trim(Request("txtTenpoCodeTo")))		'店舗CDTo
	apstrKensakuTenpoKubun  = CStr(Trim(Request("rdoTenpoCodeKubun")))	'店舗検索対象[0:値指定/1:範囲指定]
	apstrKensakuTenpoName   = objBASP.Base64(Trim(CStr(Request("txtTenpoName"))), 5)	'店舗名称
	Set objBASP = Nothing

	'引継項目(明細部)
	apstrCheckTenpoCd = CStr(Trim(Request("hidCheckTenpoCd")))

	'明細部変数
	apstrSessionId  = CStr(Trim(Request("hidSessionId")))
	apstrSystemDate = CStr(Trim(Request("hidSystemDate")))
	If apstrSessionId = "" Then
		apstrSessionId  = Session.SessionID
	End If
	If apstrSystemDate = "" Then
		apstrSystemDate = cfSetDatetime()
	End If


	'◆◆選択月度から月度開始日・終了日を取得◆◆
	Call csGetGetudoDate(apstrKensakuShimeDate, apstrShimebi, apstrGatsudoFlag, apstrGatsudoStart, apstrGatsudoEnd)

	'◆◆選択月度から前月度を取得◆◆
	apstrBackGatsudo = DateAdd("m", -1, apstrKensakuShimeDate & "/01")
	apstrBackGatsudo = DatePart("yyyy", apstrBackGatsudo) & "/" & Right("0" & DatePart("m", apstrBackGatsudo), 2)
	Call csGetGetudoDate(apstrBackGatsudo, apstrShimebi, apstrGatsudoFlag, apstrBackGatsudoStart, apstrBackGatsudoEnd)


	Select Case apstrPhase
		Case P_CON_PHASE_SEARCH
		'◆◆検索実行処理◆◆
			'データ取得処理
			If Not afGetTaishouTenpoShime(xData, xCount) Then
				Exit Sub
			End If
			'取得データ配列化処理
			If apstrKensakuShimeKubun = "0" Then
				'締処理データ
				Call asSetArrayShimeData(xData, xCount)
			Else
				'締解除データ
				Call asSetArrayShimeCancelData(xData, xCount)
			End If

			'データ表示
			Call asCreateHtml_Meisai()
			'JavaScript関数作成
			Call asJavaScript_Meisai()

		Case P_CON_PHASE_SHIME_EXE
		'◆◆締実行処理◆◆
			'データ実行処理
			If Not afExecuteShime() Then
				Exit Sub
			End If

		Case P_CON_PHASE_EXE_RUNNING
		'◆◆再読込処理◆◆
			If Not afGetStatus() Then
				Exit Sub
			End If

	End Select


End Sub
%>

<%
Function afGetTaishouTenpoShime(ByRef rData(), ByRef rCount)
'************************************************************************
'*  関数名　　: Function afGetTaishouTenpoShime()
'*  機能概要　: 対象店舗・締情報・入金/出金情報を取得
'*  引数　　　: rData  : 取得データ
'*  　　　　　: rCount : 取得データ数
'*  戻り値　　: True 成功 / False 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetTaishouTenpoShime = False


	'対象店舗(および締/入金/出金データの最大年月日)を取得
	xSql = ""
	xSql = xSql & "SELECT M_店舗.店舗CD "
	xSql = xSql & "     , M_店舗.店舗名称 "
	xSql = xSql & "     , ISNULL(WK_小口現金締.締年月日, '') AS 締年月日 "
	If apstrKensakuShimeKubun = "0" Then
		xSql = xSql & " , ISNULL(WK_小口現金入金.年月日, '') AS 入金年月日 "
		xSql = xSql & " , ISNULL(WK_小口現金出金.年月日, '') AS 出金年月日 "
	End If
	xSql = xSql & "     , WF_小口現金締管理.処理ﾒｯｾｰｼﾞ "
	xSql = xSql & "     , ISNULL(F_小口現金締F.更新日付, '') AS 更新日付 "
	If apstrCheckTenpoCd = "" Then
		xSql = xSql & " , 0 AS 実行店舗フラグ "
	Else
		xSql = xSql & " , CASE WHEN 実行店舗.店舗CD IS NULL THEN 0 ELSE 1 END AS 実行店舗フラグ "
	End If
	xSql = xSql & "  FROM M_店舗 "
	'JOIN(F_小口現金締F)
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       (SELECT 企業CD "
	xSql = xSql & "             , 店舗CD "
	xSql = xSql & "             , MAX(締年月日) AS 締年月日 "
	xSql = xSql & "          FROM F_小口現金締F "
	xSql = xSql & "         WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "         GROUP BY 企業CD "
	xSql = xSql & "                , 店舗CD "
	xSql = xSql & "       ) AS WK_小口現金締 "
	xSql = xSql & "    ON M_店舗.企業CD = WK_小口現金締.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD = WK_小口現金締.店舗CD "
	'JOIN(F_小口現金締F ⇒更新日付取得用)
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       F_小口現金締F "
	xSql = xSql & "    ON WK_小口現金締.企業CD = F_小口現金締F.企業CD "
	xSql = xSql & "   AND WK_小口現金締.店舗CD = F_小口現金締F.店舗CD "
	xSql = xSql & "   AND WK_小口現金締.締年月日 = F_小口現金締F.締年月日 "
	If apstrKensakuShimeKubun = "0" Then
		'JOIN(F_小口現金入金F)
		xSql = xSql & "  LEFT JOIN "
		xSql = xSql & "       (SELECT 企業CD "
		xSql = xSql & "             , 店舗CD "
		xSql = xSql & "             , MIN(年月日) AS 年月日 "
		xSql = xSql & "          FROM F_小口現金入金F "
		xSql = xSql & "         WHERE 企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "         GROUP BY 企業CD "
		xSql = xSql & "                , 店舗CD "
		xSql = xSql & "       ) AS WK_小口現金入金 "
		xSql = xSql & "    ON M_店舗.企業CD = WK_小口現金入金.企業CD "
		xSql = xSql & "   AND M_店舗.店舗CD = WK_小口現金入金.店舗CD "
		'JOIN(F_小口現金出金F)
		xSql = xSql & "  LEFT JOIN "
		xSql = xSql & "       (SELECT 企業CD "
		xSql = xSql & "             , 店舗CD "
		xSql = xSql & "             , MIN(年月日) AS 年月日 "
		xSql = xSql & "          FROM F_小口現金出金F "
		xSql = xSql & "         WHERE 企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "         GROUP BY 企業CD "
		xSql = xSql & "                , 店舗CD "
		xSql = xSql & "       ) AS WK_小口現金出金 "
		xSql = xSql & "    ON M_店舗.企業CD = WK_小口現金出金.企業CD "
		xSql = xSql & "   AND M_店舗.店舗CD = WK_小口現金出金.店舗CD "
	End If
	'JOIN(WF_小口現金締管理)
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       WF_小口現金締管理 "
	xSql = xSql & "    ON M_店舗.企業CD = WF_小口現金締管理.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD = WF_小口現金締管理.店舗CD "
	xSql = xSql & "   AND WF_小口現金締管理.締年月日 = '" & apstrGatsudoEnd & "'"
	If apstrCheckTenpoCd <> "" Then
		'JOIN(実行した店舗かそうでないか)
		xSql = xSql & "  LEFT JOIN "
		xSql = xSql & "       M_店舗 AS 実行店舗 "
		xSql = xSql & "    ON M_店舗.企業CD = 実行店舗.企業CD "
		xSql = xSql & "   AND M_店舗.店舗CD = 実行店舗.店舗CD "
		xSql = xSql & "   AND 実行店舗.店舗CD IN (" & apstrCheckTenpoCd & ")"
	End If
	'WHERE(基本条件)
	xSql = xSql & " WHERE M_店舗.企業CD = " & aplngLogonKigyoCd
	If apstrKensakuShimeKubun = "0" Then
		'締/入金/出金 全てのデータが存在しない店舗は、明細に出さない
		xSql = xSql & "   AND NOT ( WK_小口現金締.企業CD IS NULL "
		xSql = xSql & "             AND "
		xSql = xSql & "             WK_小口現金入金.企業CD IS NULL "
		xSql = xSql & "             AND "
		xSql = xSql & "             WK_小口現金出金.企業CD IS NULL "
		xSql = xSql & "           )"
	Else
		'締解除の場合、締データが存在しない場合、明細に出さない
		xSql = xSql & "   AND (    WK_小口現金締.企業CD IS NOT NULL "
		If apstrCheckTenpoCd <> "" Then
			'締データが存在しなくても、締解除後直後の店舗は表示する
			xSql = xSql & " OR M_店舗.店舗CD IN (" & apstrCheckTenpoCd & ")"
		End If
		xSql = xSql & "       ) "
	End If
	'WHERE(検索条件で指定した条件)
	If apstrKensakuTenpoKubun = "0" Then
		'値指定
		If apstrKensakuTenpoCdFrom <> "" Then
			xSql = xSql & " AND M_店舗.店舗CD = " & apstrKensakuTenpoCdFrom
		End If
	Else
		'範囲指定
		If apstrKensakuTenpoCdFrom <> "" Then
			xSql = xSql & " AND M_店舗.店舗CD >= " & apstrKensakuTenpoCdFrom
		End If
		If apstrKensakuTenpoCdTo <> "" Then
			xSql = xSql & " AND M_店舗.店舗CD <= " & apstrKensakuTenpoCdTo
		End If
	End If
	If apstrKensakuTenpoName <> "" Then
		xSql = xSql & " AND M_店舗.店舗名称 LIKE '%" & apstrKensakuTenpoName & "%'"
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, rCount, rData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTaishouTenpoShime(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
	End Select


	afGetTaishouTenpoShime = True

End Function
%>

<%
Sub asSetArrayShimeData(ByVal vData(), ByVal vCount)
'************************************************************************
'*  関数名　　: Sub asSetArrayShimeData()
'*  機能概要　: 取得データから明細表示配列を作成(締処理用)
'*  引数　　　: vData  : 取得データ
'*  　　　　　: vCount : 取得データ数
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Const CON_TENPO_CD   = 0
Const CON_TENPO_NM   = 1
Const CON_SHIME_DATE = 2
Const CON_IN_DATE    = 3
Const CON_OUT_DATE   = 4
Const CON_MESSAGE    = 5
Const CON_SHIME_TIME = 6
Const CON_EXE_TENPO  = 7
Dim xSql
Dim xIdx
Dim xType
Dim xMinDate
Dim xGatsudo


	'明細表示するデータの編集
	apstrMeisaiCount = 0
	For xIdx = 0 To Ubound(vData, 2)

		'■1.状態[0:締OK/1:前無/2:締済]の設定
		'締データ締年月日と月度終了日の比較(※締データの締年月日には、月度終了日を登録するため)
		If CStr(vData(CON_SHIME_DATE, xIdx)) <> "" Then
			'締データが存在
			If CStr(vData(CON_SHIME_DATE, xIdx)) = CStr(apstrGatsudoEnd) Then
				'選択月度で締済み
				xType = "2"
			ElseIf CStr(vData(CON_SHIME_DATE, xIdx)) = CStr(apstrBackGatsudoEnd) Then
				'前月まで締済み⇒選択月度で締OK
				xType = "0"
			Else
				'前無し
				xType = "1"
				'締めてほしい月度をセット
				Call csGetGetudo(vData(CON_SHIME_DATE, xIdx), apstrShimebi, apstrGatsudoFlag, xGatsudo)
				xGatsudo = DateAdd("m", 1, xGatsudo)
				xGatsudo = DatePart("yyyy", xGatsudo) & "/" & Right("0" & DatePart("m", xGatsudo), 2)
			End If
		Else
			'締データが存在しない
			'出金・入金データの最小年月日をセット
			If vData(CON_IN_DATE, xIdx) = "" Then
				xMinDate = vData(CON_OUT_DATE, xIdx)
			ElseIf vData(CON_OUT_DATE, xIdx) = "" Then
				xMinDate = vData(CON_IN_DATE, xIdx)
			Else
				If vData(CON_IN_DATE, xIdx) <= vData(CON_OUT_DATE, xIdx) Then
					xMinDate = vData(CON_IN_DATE, xIdx)
				Else
					xMinDate = vData(CON_OUT_DATE, xIdx)
				End If
			End If
			'取得した最小入金(出金)年月日と選択月度を比較
			If apstrGatsudoStart <= xMinDate And xMinDate <= apstrGatsudoEnd Then
				'最小入金(出金)年月日が選択月度の範囲内の場合、締OK
				xType = "0"
			Else
				'上記以外の場合、前無し
				xType = "1"
				'締めてほしい月度をセット
				Call csGetGetudo(xMinDate, apstrShimebi, apstrGatsudoFlag, xGatsudo)
			End If
		End If

		'■2.各値を設定
		ReDim Preserve apstrMeisaiData(P_CON_MEISAI_MAX, apstrMeisaiCount)
		apstrMeisaiData(P_CON_MEISAI_TENPO_CD, apstrMeisaiCount)   = vData(CON_TENPO_CD, xIdx)	'店舗CD
		apstrMeisaiData(P_CON_MEISAI_TENPO_NM, apstrMeisaiCount)   = vData(CON_TENPO_NM, xIdx)	'店舗名称
		apstrMeisaiData(P_CON_MEISAI_TYPE, apstrMeisaiCount)       = CStr(xType)				'状態

		'■3.状態[0:締OK/1:前無/2:締済]から各値の設定
		If CStr(xType) = "0" Then
			'締OK
			apstrMeisaiData(P_CON_MEISAI_CHECK_FLG, apstrMeisaiCount)  = "1"
			apstrMeisaiData(P_CON_MEISAI_KIND_TEXT, apstrMeisaiCount)  = ""
			apstrMeisaiData(P_CON_MEISAI_SHIME_DATE, apstrMeisaiCount) = ""
			If CStr(vData(CON_EXE_TENPO, xIdx)) = "0" Then
				apstrMeisaiData(P_CON_MEISAI_BIKOU_TEXT, apstrMeisaiCount) = ""	'備考
			Else
				apstrMeisaiData(P_CON_MEISAI_BIKOU_TEXT, apstrMeisaiCount) = vData(CON_MESSAGE, xIdx)	'備考
			End If
		ElseIf CStr(xType) = "1" Then
			'前無
			apstrMeisaiData(P_CON_MEISAI_CHECK_FLG, apstrMeisaiCount)  = "0"
			apstrMeisaiData(P_CON_MEISAI_KIND_TEXT, apstrMeisaiCount)  = "前月無"
			apstrMeisaiData(P_CON_MEISAI_SHIME_DATE, apstrMeisaiCount) = ""
			If xGatsudo <> "" Then
				apstrMeisaiData(P_CON_MEISAI_BIKOU_TEXT, apstrMeisaiCount) = Left(xGatsudo, 4) & "年" & Right(xGatsudo, 2) & "月度の締め処理から行ってください。"
			End If
		Else
			'締済
			apstrMeisaiData(P_CON_MEISAI_CHECK_FLG, apstrMeisaiCount)  = "0"
			apstrMeisaiData(P_CON_MEISAI_KIND_TEXT, apstrMeisaiCount)  = "締済"
			apstrMeisaiData(P_CON_MEISAI_SHIME_DATE, apstrMeisaiCount) = vData(CON_SHIME_TIME, xIdx)
			apstrMeisaiData(P_CON_MEISAI_BIKOU_TEXT, apstrMeisaiCount) = vData(CON_MESSAGE, xIdx)	'備考
		End If

		'カウントアップ
		apstrMeisaiCount = apstrMeisaiCount + 1
	Next

End Sub
%>

<%
Sub asSetArrayShimeCancelData(ByVal vData(), ByVal vCount)
'************************************************************************
'*  関数名　　: Sub asSetArrayShimeCancelData()
'*  機能概要　: 取得データから明細表示配列を作成(締解除用)
'*  引数　　　: vData  : 取得データ
'*  　　　　　: vCount : 取得データ数
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Const CON_TENPO_CD   = 0
Const CON_TENPO_NM   = 1
Const CON_SHIME_DATE = 2
Const CON_MESSAGE    = 3
Const CON_SHIME_TIME = 4
Const CON_EXE_TENPO  = 5
Dim xIdx
Dim xType

	'明細表示するデータの編集
	apstrMeisaiCount = 0
	For xIdx = 0 To Ubound(vData, 2)

		'■1.状態[0:締OK/1:前無/2:締済]の設定
		'締データ締年月日と月度終了日の比較(※締データの締年月日には、月度終了日を登録するため)
		If CStr(vData(CON_SHIME_DATE, xIdx)) = CStr(apstrGatsudoEnd) Then
			'選択月度で締済み
			xType = "0"
		ElseIf CStr(vData(CON_SHIME_DATE, xIdx)) > CStr(apstrBackGatsudoEnd) Then
			'選択月度より未来に締済み
			xType = "3"
		Else
			'選択月度未満に締済み
			xType = "4"
		End If

		'■2.各値を設定
		ReDim Preserve apstrMeisaiData(P_CON_MEISAI_MAX, apstrMeisaiCount)
		apstrMeisaiData(P_CON_MEISAI_TENPO_CD, apstrMeisaiCount)   = vData(CON_TENPO_CD, xIdx)	'店舗CD
		apstrMeisaiData(P_CON_MEISAI_TENPO_NM, apstrMeisaiCount)   = vData(CON_TENPO_NM, xIdx)	'店舗名称
		apstrMeisaiData(P_CON_MEISAI_TYPE, apstrMeisaiCount)       = CStr(xType)				'状態

		'■3.状態[0:締OK/1:前無/2:締済]から各値の設定
		If CStr(xType) = "0" Then
			'選択月度で締済み
			apstrMeisaiData(P_CON_MEISAI_CHECK_FLG, apstrMeisaiCount)  = "1"
			apstrMeisaiData(P_CON_MEISAI_KIND_TEXT, apstrMeisaiCount)  = "締済"
			apstrMeisaiData(P_CON_MEISAI_SHIME_DATE, apstrMeisaiCount) = vData(CON_SHIME_TIME, xIdx)
			apstrMeisaiData(P_CON_MEISAI_BIKOU_TEXT, apstrMeisaiCount) = ""	'備考
		ElseIf CStr(xType) = "3" Then
			'選択月度以降に締済み
			apstrMeisaiData(P_CON_MEISAI_CHECK_FLG, apstrMeisaiCount)  = "0"
			apstrMeisaiData(P_CON_MEISAI_KIND_TEXT, apstrMeisaiCount)  = ""
			apstrMeisaiData(P_CON_MEISAI_SHIME_DATE, apstrMeisaiCount) = ""
			apstrMeisaiData(P_CON_MEISAI_BIKOU_TEXT, apstrMeisaiCount) = "翌月以降の締データが存在します。"
		Else
			'選択月度以前に締済み
			apstrMeisaiData(P_CON_MEISAI_CHECK_FLG, apstrMeisaiCount)  = "0"
			apstrMeisaiData(P_CON_MEISAI_KIND_TEXT, apstrMeisaiCount)  = ""
			apstrMeisaiData(P_CON_MEISAI_SHIME_DATE, apstrMeisaiCount) = ""
			If CStr(vData(CON_EXE_TENPO, xIdx)) = "0" Then
				apstrMeisaiData(P_CON_MEISAI_BIKOU_TEXT, apstrMeisaiCount) = "締処理は行われていません。"	'備考
			Else
				apstrMeisaiData(P_CON_MEISAI_BIKOU_TEXT, apstrMeisaiCount) = vData(CON_MESSAGE, xIdx)		'備考
			End If
		End If

		'カウントアップ
		apstrMeisaiCount = apstrMeisaiCount + 1
	Next

End Sub
%>

<%
Function afExecuteShime()
'************************************************************************
'*  関数名　　: Function afExecuteShime()
'*  機能概要　: 締処理・締解除処理の実行
'*  引数　　　: 無し
'*  戻り値　　: True 成功 / False 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xCommand
Dim xEXE
Dim wshShell

On Error Resume Next

	afExecuteShime = False


	'選択店舗を配列化
	If apstrCheckTenpoCd = "" Then
		'選択した店舗が存在しない
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	Else
		'選択店舗を配列化
		apstrCheckTenpoCd = Split(apstrCheckTenpoCd, ",")
	End If

	'ワークの登録・更新処理(店舗ごと)
	For xIdx = 0 To Ubound(apstrCheckTenpoCd)
		Select Case afSelectWorkTable(apstrCheckTenpoCd(xIdx), apstrGatsudoEnd)
			Case SQL_NG
				Exit Function
			Case SQL_DATA_NONE
				'データ無し時、ワーク新規登録
				If Not afInsertWorkTable(apstrCheckTenpoCd(xIdx), apstrGatsudoEnd) Then
					Exit Function
				End If
			Case Else
				'データ有り時、ワーク更新
				If Not afUpdateWorkTable(apstrCheckTenpoCd(xIdx), apstrGatsudoEnd) Then
					Exit Function
				End If
		End Select
	Next


	'EXE実行処理
	xCommand = ""
	xCommand = xCommand & CStr(Right("0000000000000000000" & apstrSessionId, 20))	'ｾｯｼｮﾝID
	xCommand = xCommand & Right("00000000" & CStr(aplngLogonKigyoCd), 8)			'企業CD
	xCommand = xCommand & apstrSystemDate											'システム日付
	xCommand = xCommand & CStr(apstrKensakuShimeDate)								'選択締年月[yyyy/mm]
	xCommand = xCommand & CStr(apstrShimebi)										'締日(マスタ情報)
	xCommand = xCommand & RIGHT("        " & CStr(apstrLogonUserId), 8)				'ユーザID
	xCommand = xCommand & CInt(apstrKensakuShimeKubun)								'処理区分[0:締処理/1:締解除]
	xCommand = xCommand & ASPIT_TYPE
	xEXE = "TFP170.exe " & xCommand
	'EXEの実行
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & xEXE
	Set wshShell = Nothing
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number,"afExecuteShime(meisai.asp):" & err.Description & " EXE実行時エラー【Command】" & xEXE, "Error", SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	afExecuteShime = True

End Function
%>

<%
Function afSelectWorkTable(ByVal vTenpoCd, ByVal vShimeDate)
'************************************************************************
'*  関数名　　: Function afSelectWorkTable()
'*  機能概要　: ワークテーブルの存在チェック処理
'*  引数　　　: vTenpoCd   : 店舗CD
'*  　　　　　: vShimeDate : 締年月日
'*  戻り値　　: SQL_NG:失敗 / SQL_DATA_NONE:データ無 / SQL_SUCCESS:データ有
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xData
Dim xReturn

	afSelectWorkTable = SQL_NG


	xSql = ""
	xSql = xSql & " SELECT TOP 1 * "
	xSql = xSql & "   FROM WF_小口現金締管理 "
	xSql = xSql & "  WHERE 企業CD   = "  & aplngLogonKigyoCd
	xSql = xSql & "    AND 店舗CD   = "  & vTenpoCd
	xSql = xSql & "    AND 締年月日 = '" & vShimeDate & "'"
	'SQL実行
	xReturn = cfGetSearchData(xSql, xData, False)
	Select Case xReturn
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afSelectWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
	End Select


	afSelectWorkTable = xReturn

End Function
%>

<%
Function afInsertWorkTable(ByVal vTenpoCd, ByVal vShimeDate)
'************************************************************************
'*  関数名　　: Function afInsertWorkTable()
'*  機能概要　: ワークテーブルの新規登録処理
'*  引数　　　: vTenpoCd   : 店舗CD
'*  　　　　　: vShimeDate : 締年月日
'*  戻り値　　: True 成功 / False 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xSql

On Error Resume Next

	afInsertWorkTable = False


	xSql = ""
	xSql = xSql & " INSERT INTO WF_小口現金締管理 "
	xSql = xSql & " (  企業CD "
	xSql = xSql & "  , 店舗CD "
	xSql = xSql & "  , 締年月日 "
	xSql = xSql & "  , 処理ｽﾃｰﾀｽ "
	xSql = xSql & "  , 処理ﾒｯｾｰｼﾞ "
	xSql = xSql & "  , 処理開始日 "
	xSql = xSql & "  , 処理終了日 "
	xSql = xSql & " ) VALUES ( "
	xSql = xSql &          aplngLogonKigyoCd
	xSql = xSql & "  ,  " & vTenpoCd
	xSql = xSql & "  , '" & vShimeDate & "'"
	xSql = xSql & "  , 1 "
	xSql = xSql & "  , '' "
	xSql = xSql & "  , '" & apstrSystemDate & "'"
	xSql = xSql & "  , '' "
	xSql = xSql & " ) "
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If


	afInsertWorkTable = True

End Function
%>

<%
Function afUpdateWorkTable(ByVal vTenpoCd, ByVal vShimeDate)
'************************************************************************
'*  関数名　　: Function afUpdateWorkTable()
'*  機能概要　: ワークテーブルの更新処理
'*  引数　　　: vTenpoCd   : 店舗CD
'*  　　　　　: vShimeDate : 締年月日
'*  戻り値　　: True 成功 / False 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xSql

On Error Resume Next

	afUpdateWorkTable = False


	xSql = ""
	xSql = xSql & " UPDATE WF_小口現金締管理 "
	xSql = xSql & "    SET 処理ｽﾃｰﾀｽ  = 1 "
	xSql = xSql & "      , 処理開始日 = '" & apstrSystemDate & "'"
	xSql = xSql & "      , 処理終了日 = ''"
	xSql = xSql & "  WHERE 企業CD    = "  & aplngLogonKigyoCd
	xSql = xSql & "    AND 店舗CD    = "  & vTenpoCd
	xSql = xSql & "    AND 締年月日  = '" & vShimeDate & "'"
	'SQL実行
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If


	afUpdateWorkTable = True

End Function
%>

<%
Function afGetStatus()
'************************************************************************
'*  関数名　　: Function afGetStatus()
'*  機能概要　: 処理率の取得処理
'*  引数　　　: 無し
'*  戻り値　　: True 成功 / False 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xValue

	afGetStatus = False


	xSql = ""
	xSql = xSql & " SELECT 処理率 "
	xSql = xSql & "   FROM W_処理状況 "
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND 作成日時  = '" & apstrSystemDate & "'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xValue, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetStatus(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			xValue = 0
		Case SQL_SUCCESS
	End Select
	If CStr(xValue) = "999" Then
		Call csOutputLogTxt(Err.Number,"afGetStatus(meisai.asp):W_処理状況.処理率=999で終了", "Error", SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	Response.Write xValue


	afGetStatus = True

End Function
%>

<%
Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名　　　: Function asCreateHtml_Meisai()
'*  機能概要　　: 明細HTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
Dim xShimeDate
Dim xShoriKubun
Dim xIdx
Dim xClass

	'購入日
	xShimeDate = ""
	xShimeDate = xShimeDate & Left(apstrKensakuShimeDate, 4) & "年" & Right(apstrKensakuShimeDate, 2) & "月度"
	xShimeDate = xShimeDate & "　"
	xShimeDate = xShimeDate & Left(apstrGatsudoStart, 4) & "年" & Mid(apstrGatsudoStart, 6, 2) & "月" & Right(apstrGatsudoStart, 2) & "日"
	xShimeDate = xShimeDate & "～"
	xShimeDate = xShimeDate & Left(apstrGatsudoEnd, 4) & "年" & Mid(apstrGatsudoEnd, 6, 2) & "月" & Right(apstrGatsudoEnd, 2) & "日"

	'処理区分
	xShoriKubun = "締処理"
	If apstrKensakuShimeKubun <> "0" Then
		xShoriKubun = "締処理解除"
	End If
%>
<br>
<%' 検索条件 %>
<div class="divMeisaiFrame" style="height:auto;">
<table width="100%">
	<colgroup>
		<col width="50px"  nowrap>
		<col width="5px"   nowrap>
		<col width="350px" nowrap>
		<col width="60px"  nowrap>
		<col width="5px"   nowrap>
		<col width="auto"  nowrap>
	</colgroup>
	<tr>
		<td nowrap>締年月</td>
		<td>：&nbsp;&nbsp;</td>
		<td nowrap><%= xShimeDate %></td>
		<td nowrap>処理区分</td>
		<td>：&nbsp;&nbsp;</td>
		<td nowrap><%= xShoriKubun %></td>
	</tr>
</table>
</div>
<br>
<table style="margin-bottom:5px;">
	<tr>
		<td>
			<img src="<%=G_CON_IMG_BTN_SUB_SELECT_ALL%>"        class="img_button nodisp" id="btnSelectAll"    alt="全選択"/>
		</td>
		<td>
			<img src="<%=G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>" class="img_button nodisp" id="btnSelectCancel" alt="全選択解除"/>
		</td>
	</tr>
</table>

<table width="100%">
	<colgroup>
		<col width="30px" nowrap>
		<col width="60px" nowrap>
		<col width="190px" nowrap>
		<col width="50px" nowrap>
		<col width="130px" nowrap>
		<col width="auto" nowrap>
	</colgroup>
	<tr>
		<td class="cell_header cell_center" nowrap>選択</td>
		<td class="cell_header cell_center" nowrap>店舗CD</td>
		<td class="cell_header cell_center" nowrap>店舗名</td>
		<td class="cell_header cell_center" nowrap>種類</td>
		<td class="cell_header cell_center" nowrap>締日時</td>
		<td class="cell_header cell_center" nowrap>備考</td>
	</tr>
<%	For xIdx = 0 To Ubound(apstrMeisaiData, 2)
		xClass = "cell_field"
		Select Case CStr(apstrMeisaiData(P_CON_MEISAI_TYPE, xIdx))
			Case "0"
				xClass = "cell_field"
			Case "1"
				xClass = "cell_field cell_BackNone"
			Case "2", "3", "4"
				xClass = "cell_field cell_Shime_End"
		End Select%>
	<tr>
		<td class="<%=xClass%> cell_center" nowrap>
<%		If CStr(apstrMeisaiData(P_CON_MEISAI_CHECK_FLG, xIdx)) = "1" Then%>
			<input type="checkbox" name="chkSelect" id="idchkSelect_<%=xIdx%>" value="1">
<%		Else%>
			&nbsp;
<%		End If%>
		</td>
		<td class="<%=xClass%> cell_right"  nowrap><%= apstrMeisaiData(P_CON_MEISAI_TENPO_CD, xIdx) %></td>
		<td class="<%=xClass%> cell_left"   nowrap><%= apstrMeisaiData(P_CON_MEISAI_TENPO_NM, xIdx) %></td>
		<td class="<%=xClass%> cell_center" nowrap><%= apstrMeisaiData(P_CON_MEISAI_KIND_TEXT, xIdx) %></td>
		<td class="<%=xClass%> cell_center" nowrap><%= apstrMeisaiData(P_CON_MEISAI_SHIME_DATE, xIdx) %></td>
		<td class="<%=xClass%> cell_left"   nowrap id="idtdBikou_<%=xIdx%>"><%= apstrMeisaiData(P_CON_MEISAI_BIKOU_TEXT, xIdx) %></td>
		<%'hidden項目%>
		<input type="hidden" id="idhidCheckTenpoCd_<%=xIdx%>" value="<%= apstrMeisaiData(P_CON_MEISAI_TENPO_CD, xIdx) %>">
	</tr>
<%	Next%>
</table>
<%
End Sub
%>
