<!-- report_default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tbr100/report_Control.asp"-->
<!--#INCLUDE FILE="../tbr100/report_View.asp"-->
<!--#INCLUDE FILE="../tbr100/report_View1.asp"-->
<!--#INCLUDE FILE="../tbr100/report_View2.asp"-->
<!--#INCLUDE FILE="../tbr100/report_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_default.asp
'*	機能概要		: 勤怠集計表(部署)：メイン制御処理asp
'*	備考			: 
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim apintPageMove		'画面遷移（0:メニューからの遷移、1:別画面からの遷移、2:戻るボタンによる遷移）
Dim apintPhase			'処理フェーズ（1:初期画面、2:検索実行）
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apShimeDay			'締日
Dim apGatsudoFlg		'月度ﾌﾗｸﾞ
Dim apstrGatsudo		'月度
Dim apstrGatsudoF		'月度開始日
Dim apstrGatsudoT		'月度終了日
Dim apPageInfomation	'ページ情報
'検索条件
Dim apintKikanJyoken		'日付指定(0:月度指定、1:日付範囲指定)
Dim apstrFromY				'対象期間(From・年)
Dim apstrFromM				'対象期間(From・月)
Dim apstrFromD				'対象期間(From・日)
Dim apstrKikanFrom			'対象期間(From)
Dim apstrToY				'対象期間(To・年)
Dim apstrToM				'対象期間(To・月)
Dim apstrToD				'対象期間(To・日)
Dim apstrKikanTo			'対象期間(To)
Dim apstrKigyo				'企業名
Dim apstrTenpo				'店舗名
Dim apintShowShainKbn		'従業員区分(0:社員、1:PA、9:全員)
Dim apintTenpoPageBreakKbn	'店舗改頁区分(0:改頁なし、1:改頁あり)
'検索条件情報
Dim apblnSearchSuccess		'検索成功時True
Dim apstrKikanName			'対象期間
Dim apstrKigyoName			'企業名
Dim apTenpoNameListCnt		'店舗名データ数
Dim apTenpoNameListTbl()	'店舗名データリスト
Dim apTenpoNameSelectVal	'店舗名データ選択値
Dim apstrShainKbnName		'従業員区分名
Dim apblnOutDataSelectable	'出力データ選択可否（True:全データ出力ボタン,選択データ出力ボタンを表示、False:データ出力ボタンを表示）

Sub asReportMain()
'************************************************************************
'*	関数名			: Sub asReportMain
'*	機能概要		: 勤怠集計表(部署)メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
	
	Set apPageInfomation = New PageInfomation
	
	'変数初期化
	apintPageMove		 = cfTryCLng(Trim(CStr(Request("hidPageMove"))), 0)
	apintPhase			 = cfTryCLng(Trim(CStr(Request("hidPhase"))), 1)
	apintTenpoKbn		 = 9
	apblnSearchSuccess	 = False
	
	'DB接続
	If cfConnectDatabase = False Then
		apstrMessage = MSG_ERR001
		Exit Sub
	End If
	
	'共通処理（検索条件表示用）
	Call asReportMainLogic_Common()
	
	'処理毎分岐
	Select Case apintPhase
	Case 2
		'ステップ2：検索実行
		Call asReportMainLogic_SearchExecute()
	Case Else
		'ステップ1：検索条件表示（初期画面）
		apintPhase = 1
	End Select
	
	'DB接続解除
	Call cfCloseDatabase
	
	'HTMLを作成
	Call asCreateReportHtml()
	
	Set apPageInfomation = Nothing
	
End Sub

Sub asReportMainLogic_Common()
'************************************************************************
'*	関数名			: Sub asReportMainLogic_Common
'*	機能概要		: 勤怠集計表メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xKigyoDataCnt			'企業マスタデータ数
Dim xKigyoDataTbl()		'企業マスタデータ
Dim xDateF
Dim xDateT
	
	'企業マスタ取得
	If Not(afGetKigyoData(apstrLogonKigyoCd, xKigyoDataTbl, xKigyoDataCnt)) Then
		Exit Sub
	End If
	apShimeDay	= Right("00" & xKigyoDataTbl(0,0),2)	'締日
	apGatsudoFlg	= CLng(xKigyoDataTbl(1,0))			'月度ﾌﾗｸﾞ
	'月度の取得
	Call csGetGetudo(apstrSysDate, apShimeDay ,apGatsudoFlg, apstrGatsudo)
	'月度開始日、終了日の取得
	Call csGetGetudoDate(apstrGatsudo, apShimeDay, apGatsudoFlg, apstrGatsudoF, apstrGatsudoT)
	xDateF = apstrGatsudoF
	xDateT = apstrGatsudoT
	'Call asOutputDebugModeLogMessage("asReportMainLogic_Common(report_default.asp):apstrGatsudo=" & apstrGatsudo & ",xDateF=" & xDateF & ",xDateT=" & xDateT)
	
	'検索条件
	If apintPageMove = 2 Then
		'戻るボタンによる遷移
		apintPhase = 2
		Call apPageInfomation.SetStringPageInfo(Request("hidBackInfo"))
		apintKikanJyoken		 = cfTryCLng(cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("KikanJyoken"))), cfNullToDefault(Trim(Request.Cookies("rdoKikanJyoken")), "0")), 0)
		apstrFromY				 = cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("FromY"))), Left(xDateF, 4))
		apstrFromM				 = cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("FromM"))), Mid(xDateF, 6, 2))
		apstrFromD				 = cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("FromD"))), Right(xDateF, 2))
		apstrToY				 = cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("ToY"))), Left(xDateT, 4))
		apstrToM				 = cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("ToM"))), Mid(xDateT, 6, 2))
		apstrToD				 = cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("ToD"))), Right(xDateT, 2))
		apstrKigyo				 = cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("Kigyo"))), "0")
		apstrTenpo				 = cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("Tenpo"))), "0")
		apintShowShainKbn		 = cfTryCLng(Trim(CStr(apPageInfomation.GetItem("ShowShainKbn"))), 9)
		apintTenpoPageBreakKbn	 = cfTryCLng(Trim(CStr(apPageInfomation.GetItem("TenpoPageBreakKbn"))), 0)
		apTenpoNameSelectVal	 = cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("TenpoName"))), "")
		apstrKikanFrom = apstrFromY & "/" & apstrFromM & "/" & apstrFromD
		apstrKikanTo = apstrToY & "/" & apstrToM & "/" & apstrToD
	Else
		apintKikanJyoken		 = cfTryCLng(cfNullToDefault(Trim(CStr(Request("rdoKikanJyoken"))), cfNullToDefault(Trim(Request.Cookies("rdoKikanJyoken")), "0")), 0)
		Select Case apintKikanJyoken
		Case 0
			'月度指定
			apstrFromY				 = cfNullToDefault(Trim(CStr(Request("selFromY"))), Left(apstrGatsudo, 4))
			apstrFromM				 = cfNullToDefault(Trim(CStr(Request("selFromM"))), Mid(apstrGatsudo, 6, 2))
			Call csGetGetudoDate(apstrFromY & "/" & apstrFromM, apShimeDay, apGatsudoFlg, apstrKikanFrom, apstrKikanTo)
			apstrFromY = Left(apstrKikanFrom, 4)
			apstrFromM = Mid(apstrKikanFrom, 6, 2)
			apstrFromD = Right(apstrKikanFrom, 2)
			apstrToY = Left(apstrKikanTo, 4)
			apstrToM = Mid(apstrKikanTo, 6, 2)
			apstrToD = Right(apstrKikanTo, 2)
		Case 1
			'日付範囲指定
			apstrFromY				 = cfNullToDefault(Trim(CStr(Request("selFromY"))), Left(xDateF, 4))
			apstrFromM				 = cfNullToDefault(Trim(CStr(Request("selFromM"))), Mid(xDateF, 6, 2))
			apstrFromD				 = cfNullToDefault(Trim(CStr(Request("selFromD"))), Right(xDateF, 2))
			apstrToY				 = cfNullToDefault(Trim(CStr(Request("selToY"))), Left(xDateT, 4))
			apstrToM				 = cfNullToDefault(Trim(CStr(Request("selToM"))), Mid(xDateT, 6, 2))
			apstrToD				 = cfNullToDefault(Trim(CStr(Request("selToD"))), Right(xDateT, 2))
			apstrKikanFrom = apstrFromY & "/" & apstrFromM & "/" & apstrFromD
			apstrKikanTo = apstrToY & "/" & apstrToM & "/" & apstrToD
		End Select
		apstrKigyo				 = cfNullToDefault(Trim(CStr(Request("selKigyo"))), "0")
		apstrTenpo				 = cfNullToDefault(Trim(CStr(Request("selTenpo"))), "0")
		apintShowShainKbn		 = cfTryCLng(Trim(CStr(Request("rdoShowShainKbn"))), 9)
		apintTenpoPageBreakKbn	 = cfTryCLng(Trim(CStr(Request("rdoTenpoPageBreakKbn"))), 0)
		apTenpoNameSelectVal	 = ""
	End If
	'必要に応じて変数の変換
	apstrTenpo = Replace(apstrTenpo, " ", "")
	If apintFcMode = 0 And apstrKigyo = "0" Then
		apstrKigyo = apstrLogonKigyoCd
	End If
	'未選択チェック
	Call asCheckNoSelect(apstrTenpo)
	'ページ情報設定
	Call apPageInfomation.SetItem("KikanJyoken", apintKikanJyoken)
	Call apPageInfomation.SetItem("FromY", apstrFromY)
	Call apPageInfomation.SetItem("FromM", apstrFromM)
	Call apPageInfomation.SetItem("FromD", apstrFromD)
	Call apPageInfomation.SetItem("ToY", apstrToY)
	Call apPageInfomation.SetItem("ToM", apstrToM)
	Call apPageInfomation.SetItem("ToD", apstrToD)
	Call apPageInfomation.SetItem("Kigyo", apstrKigyo)
	Call apPageInfomation.SetItem("Tenpo", apstrTenpo)
	Call apPageInfomation.SetItem("ShowShainKbn", apintShowShainKbn)
	Call apPageInfomation.SetItem("TenpoPageBreakKbn", apintTenpoPageBreakKbn)
	Call asOutputDebugModeLogMessage("asReportMainLogic_Common(report_default.asp)" & vbCrLf & _
									":apintKikanJyoken=" & apintKikanJyoken & vbCrLf & _
									",apstrFromY=" & apstrFromY & vbCrLf & _
									",apstrFromM=" & apstrFromM & vbCrLf & _
									",apstrFromD=" & apstrFromD & vbCrLf & _
									",apstrToY=" & apstrToY & vbCrLf & _
									",apstrToM=" & apstrToM & vbCrLf & _
									",apstrToD=" & apstrToD & vbCrLf & _
									",apstrKigyo=" & apstrKigyo & vbCrLf & _
									",apstrTenpo=" & apstrTenpo & vbCrLf & _
									",apintShowShainKbn=" & apintShowShainKbn & vbCrLf & _
									",apintTenpoPageBreakKbn=" & apintTenpoPageBreakKbn)
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, False) Then
		apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Exit sub
	End If
	If apintFcMode = 1 Or apintFcMode = 2 Then
		'企業リストの存在チェック
		If Not cfIsExsistKigyoList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrGatsudoF, False) Then
			apstrMessage = Replace(MSG_INF005, "{0}", "企業")
			Exit sub
		End If
	End If
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrGatsudoF, False) Then
		apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Exit sub
	End If
	
	apblnShowActionBtn = True
	
End Sub

Sub asReportMainLogic_SearchExecute()
'************************************************************************
'*	関数名			: Sub asReportMainLogic_SearchExecute
'*	機能概要		: 検索実行
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	　　　　		: Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim xintShainKbn	'社員区分(0:全て 1:社員 2:PA)
	
	'社員区分をワーク格納用にコード変換
	Select Case apintShowShainKbn
	Case 0	'社員
		xintShainKbn = 1
	Case 1	'PA
		xintShainKbn = 2
	Case 9	'全員
		xintShainKbn = 0
	End Select
	
	'ワーク作成
	If Not(afInsertWorkLogic(apstrSessionId, apstrCreateDate, apstrServerName, apintKikanJyoken, apstrKikanFrom, apstrKikanTo, apstrGatsudoF, apstrKigyo, apstrTenpo, xintShainKbn)) Then
		Exit Sub
	End If
	
	'検索条件取得
	If Not(afGetSearchInfoLogic()) Then
		Exit Sub
	End If
	
	apblnSearchSuccess = True
End Sub

Function afGetSearchInfoLogic()
'************************************************************************
'*	関数名			: Function afGetSearchInfoLogic
'*	機能概要		: 検索条件取得ロジック
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	　　　　		: Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
	
	afGetSearchInfoLogic = False
	
	'年月日取得
	Select Case apintKikanJyoken
	Case 0
		'apstrKikanName = apstrFromY & "年" & apstrFromM & "月度"
		apstrKikanName = afFormatNengappiName(Mid(apstrKikanFrom, 1, 4), Mid(apstrKikanFrom, 6, 2), Mid(apstrKikanFrom, 9, 2)) & "～"
		apstrKikanName = apstrKikanName & afFormatNengappiName(Mid(apstrKikanTo, 1, 4), Mid(apstrKikanTo, 6, 2), Mid(apstrKikanTo, 9, 2))
	Case 1
		apstrKikanName = afFormatNengappiName(apstrFromY, apstrFromM, apstrFromD) & "～" & afFormatNengappiName(apstrToY, apstrToM, apstrToD)
	End Select
	If apintFcMode = 1 Or apintFcMode = 2 Then
		'企業略称取得
		If Not(afGetKigyoAbbr(apstrKigyo, apstrKigyoName)) Then
			Exit Function
		End If
	End If
	
	'店舗名取得
	If Not(apblnIsTenpo) And apintTenpoPageBreakKbn = 1 Then
		If Not(afGetWorkTenpoNameList(apstrSessionId, apstrCreateDate, apstrServerName, apTenpoNameListTbl, apTenpoNameListCnt)) Then
			Exit Function
		End If
		If apintPageMove <> 2 Then
			apTenpoNameSelectVal = apTenpoNameListTbl(0, 0)
		End If
	End If
	'従業員区分取得
	apstrShainKbnName = cfIIF(apintShowShainKbn = 0, "社員", cfIIF(apintShowShainKbn = 1, "PA", "全員"))
	'選択プルダウンがあるか？
	apblnOutDataSelectable = (apTenpoNameListCnt > 1)
	
	afGetSearchInfoLogic = True
	
End Function
%>
