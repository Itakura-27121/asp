<!-- report_default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tbr020/report_Control.asp"-->
<!--#INCLUDE FILE="../tbr020/report_View.asp"-->
<!--#INCLUDE FILE="../tbr020/report_View1.asp"-->
<!--#INCLUDE FILE="../tbr020/report_View2.asp"-->
<!--#INCLUDE FILE="../tbr020/report_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_default.asp
'*	機能概要		: 勤怠一覧表：メイン制御処理asp
'*	備考			: 
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*                  : Rev 16.3.25  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim apintPageMove		'画面遷移（0:メニューからの遷移、1:別画面からの遷移、2:戻るボタンによる遷移）
Dim apintPhase			'処理フェーズ（1:初期画面、2:検索実行）
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apstrGatsudo		'月度
Dim apstrGatsudoF		'月度開始日
Dim apstrGatsudoT		'月度終了日
Dim apPageInfomation	'ページ情報
'検索条件
Dim apintSearchJyoken		'検索条件(0:日別、1:従業員別(月度)、2:従業員別(範囲指定)、3:警告者)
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
Dim apstrBusho				'部署名
Dim apintKanriKbnType		'管理区分条件(0:OR、1:AND)
Dim apstrKanriKbn			'管理区分(OR用)
Dim apstrKanriKbn1			'管理区分1(AND用)
Dim apstrKanriKbn2			'管理区分2(AND用)
Dim apstrKanriKbn3			'管理区分3(AND用)
Dim apintShowShainKbn		'従業員区分(0:社員、1:PA、9:全員)
Dim apintHyojiShozoku		'表示所属(0:現所属、1:入力実績)
Dim apintOutTani_Busho		'出力単位・部署(0:False、1:True)
Dim apintOutTani_KanriKbn	'出力単位・管理区分(0:False、1:True)
Dim apintDakokuSaiHyoji		'打刻差異表示(0:しない、1:する)
Dim apintDakokuNashiHyoji	'自動生成データ/打刻なしデータを含む(0:False、1:True)
Dim apintMeisaiDakokuHyoji	'明細打刻表示(0:しない、1:する)
Dim apintJissekiZeroHyoji	'実績「0」を表示(0:しない、1:する)
Dim apstrJyugyoin			'社員CD
Dim apstrJyugyoinLbl		'社員名
Dim apblnOnlyKigyoBusho     '全ての店舗で部署管理単位が企業単位で管理の場合にTrue
Dim apintKintaiShuseiKbn	'勤怠修正区分
Dim apintShiborikomiKbn	    '絞込み区分


'検索条件情報
Dim apblnSearchSuccess		'検索成功時True
Dim apstrNengappiName		'年月日
Dim apstrKigyoName			'企業名
Dim apTenpoNameListCnt		'店舗名データ数
Dim apTenpoNameListTbl()	'店舗名データリスト
Dim apTenpoNameSelectVal	'店舗名データ選択値
Dim apstrHyojiShozokuLabel	'表示所属ラベル
Dim apstrHyojiShozokuName	'表示所属名
Dim apBushoNameListCnt		'部署名データ数
Dim apBushoNameListTbl()	'部署名データリスト
Dim apBushoNameSelectVal	'部署名データ選択値
Dim apstrKanriKbnName		'管理区分名
Dim apstrKanriKbnNameAll	'管理区分名全部
Dim apstrShainKbnName		'従業員区分名
Dim apblnJyugyoinList		'従業員プルダウン表示フラグ(True:プルダウン,False:ラベル)
Dim apstrJyugyoinName		'従業員データ
Dim apJyugyoinSelectVal		'従業員データ選択値
Dim apblnOutDataSelectable	'出力データ選択可否（True:全データ出力ボタン,選択データ出力ボタンを表示、False:データ出力ボタンを表示）
Dim apblnShowDetailKintai	'詳細折りたたみフラグ(勤怠)
Dim apblnShowDetailOuenIn	'詳細折りたたみフラグ(応援(入))
Dim apblnShowDetailOuenOut	'詳細折りたたみフラグ(応援(出))

Sub asReportMain()
'************************************************************************
'*	関数名			: Sub asReportMain
'*	機能概要		: 勤怠一覧表メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 16.3.25  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
	
	Set apPageInfomation = New PageInfomation
	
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
	
	'HTMLを作成
	Call asCreateReportHtml()
	
	Set apPageInfomation = Nothing
	
End Sub

Sub asReportMainLogic_Common()
'************************************************************************
'*	関数名			: Sub asReportMainLogic_Common
'*	機能概要		: 共通処理（検索条件表示用）
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xKintaiKihonCnt			'勤怠基本データ数
Dim xKintaiKihonTbl()		'勤怠基本データ
Dim xShimeDay				'締日
Dim xGatsudoFlg				'月度ﾌﾗｸﾞ
Dim xDateF
Dim xDateT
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
	'勤怠基本マスタ取得
	If Not(afGetKintaiKihon(apstrLogonKigyoCd, 0, xKintaiKihonTbl, xKintaiKihonCnt)) Then
		Exit Sub
	End If
	xShimeDay	= Right("00" & xKintaiKihonTbl(0,0),2)	'締日
	xGatsudoFlg	= CLng(xKintaiKihonTbl(1,0))			'月度ﾌﾗｸﾞ
	'月度の取得
	Call csGetGetudo(apstrSysDate, xShimeDay ,xGatsudoFlg, apstrGatsudo)
	'月度開始日、終了日の取得
	Call csGetGetudoDate(apstrGatsudo, xShimeDay, xGatsudoFlg, apstrGatsudoF, apstrGatsudoT)
	
	'検索条件
	apintSearchJyoken		 = cfTryCLng(Trim(CStr(csLoadCookie("rdoSearchJyoken","0"))),0)
	Select Case apintSearchJyoken
	Case 0
		xDateF = apstrSysDate
		xDateT = apstrSysDate
	Case 1
		xDateF = apstrGatsudo + "/01"
		xDateT = apstrGatsudoT
	Case 2, 3
		xDateF = apstrGatsudoF
		xDateT = apstrGatsudoT
	End Select
	apstrFromY				 = cfNullToDefault(Trim(CStr(Request("selFromY"))), Left(xDateF, 4))
	apstrFromM				 = cfNullToDefault(Trim(CStr(Request("selFromM"))), Mid(xDateF, 6, 2))
	apstrFromD				 = cfNullToDefault(Trim(CStr(Request("selFromD"))), Right(xDateF, 2))
	apstrToY				 = cfNullToDefault(Trim(CStr(Request("selToY"))), Left(xDateT, 4))
	apstrToM				 = cfNullToDefault(Trim(CStr(Request("selToM"))), Mid(xDateT, 6, 2))
	apstrToD				 = cfNullToDefault(Trim(CStr(Request("selToD"))), Right(xDateT, 2))
	apstrKigyo				 = cfNullToDefault(Trim(CStr(Request("selKigyo"))), "0")
	apstrTenpo				 = cfNullToDefault(Trim(CStr(Request("selTenpo"))), "0")
	apstrBusho				 = cfNullToDefault(Trim(CStr(Request("selBusho"))), "0")
	apintKanriKbnType		 = cfTryCLng(Trim(CStr(Request("rdoKanriKbnType"))), 0)
	apstrKanriKbn			 = cfNullToDefault(Trim(CStr(Request("selKanriKbn"))), "0")
	apstrKanriKbn1			 = cfNullToDefault(Trim(CStr(Request("selKanriKbn1"))), "0")
	apstrKanriKbn2			 = cfNullToDefault(Trim(CStr(Request("selKanriKbn2"))), "0")
	apstrKanriKbn3			 = cfNullToDefault(Trim(CStr(Request("selKanriKbn3"))), "0")
	apintShowShainKbn		 = cfTryCLng(Trim(CStr(Request("rdoShowShainKbn"))), 9)
	apintHyojiShozoku		 = cfTryCLng(Trim(CStr(Request("rdoHyojiShozoku"))), 1)
	apintOutTani_Busho		 = cfTryCLng(Trim(CStr(Request("chkOutTani_Busho"))), 0)
	apintOutTani_KanriKbn	 = cfTryCLng(Trim(CStr(Request("chkOutTani_KanriKbn"))), 0)
	apintDakokuSaiHyoji		 = cfTryCLng(Trim(CStr(Request("rdoDakokuSaiHyoji"))), 0)
	apintDakokuNashiHyoji	 = cfTryCLng(Trim(CStr(Request("chkDakokuNashiHyoji"))), cfIIf(apintDakokuSaiHyoji=0, 1, 0))
	apintMeisaiDakokuHyoji	 = cfTryCLng(Trim(CStr(Request("rdoMeisaiDakokuHyoji"))), 0)
	apintJissekiZeroHyoji	 = cfTryCLng(Trim(CStr(Request("rdoJissekiZeroHyoji"))), Trim(CStr(csLoadCookie("rdoJissekiZeroHyoji","1"))))
	apstrJyugyoin			 = cfNullToDefault(Trim(CStr(Request("txtJyugyoin"))), "")
	apintShiborikomiKbn	     = cfTryCLng(Trim(CStr(Request("idBushoSelector_ShiborikomiKbn"))), 0)

	If apintPageMove = 1 Then
		apblnShowBackToPreUrlBtn = True
	End If
	If apintPhase <> 2 Then
		Select Case apintPageMove
		Case 1
			'遷移前画面の情報で上書き
			apintPhase = 2
			apintSearchJyoken	 = cfTryCLng(cfNullToDefault(Request("hidSearchJyoken"), apintSearchJyoken), apintSearchJyoken)
			apstrFromY			 = cfNullToDefault(Request("hidFromY"), apstrFromY)
			apstrFromM			 = cfNullToDefault(Request("hidFromM"), apstrFromM)
			If apintSearchJyoken = 0 Or apintSearchJyoken = 2 Or apintSearchJyoken = 3 Then
				apstrFromD			 = cfNullToDefault(Request("hidFromD"), apstrFromD)
			End If
			If apintSearchJyoken = 2 Or apintSearchJyoken = 3 Then
				apstrToY			 = cfNullToDefault(Request("hidToY"), apstrToY)
				apstrToM			 = cfNullToDefault(Request("hidToM"), apstrToM)
				apstrToD			 = cfNullToDefault(Request("hidToD"), apstrToD)
			End If
			If apintFcMode = 1 Or apintFcMode = 2 Then
				apstrKigyo			 = cfNullToDefault(Request("hidKigyoCd"), apstrKigyo)
			End If
			If Not(apblnIsTenpo) Then
				apstrTenpo			 = cfNullToDefault(Request("hidTenpo"), apstrTenpo)
			End If
			apstrBusho			 = cfNullToDefault(Request("hidBusho"), apstrBusho)
			apintKanriKbnType	 = cfTryCLng(cfNullToDefault(Request("hidKanriKbnType"), apintKanriKbnType), apintKanriKbnType)
			apstrKanriKbn		 = cfNullToDefault(Trim(CStr(Request("hidKanriKbn"))), apstrKanriKbn)
			apstrKanriKbn1		 = cfNullToDefault(Trim(CStr(Request("hidKanriKbn1"))), apstrKanriKbn1)
			apstrKanriKbn2		 = cfNullToDefault(Trim(CStr(Request("hidKanriKbn2"))), apstrKanriKbn2)
			apstrKanriKbn3		 = cfNullToDefault(Trim(CStr(Request("hidKanriKbn3"))), apstrKanriKbn3)
			apintShowShainKbn	 = cfTryCLng(cfNullToDefault(Request("hidShainKbn"), apintShowShainKbn), apintShowShainKbn)
			apintHyojiShozoku	 = cfTryCLng(cfNullToDefault(Request("hidHyojiShozoku"), apintHyojiShozoku), apintHyojiShozoku)
			apstrJyugyoin		 = cfNullToDefault(Request("hidShainCd"), apstrJyugyoin)
		Case 2
			'戻るボタンによる遷移
			apintPhase = 2
			Call apPageInfomation.SetStringPageInfo(Request("hidBackInfo"))
			apintSearchJyoken		 = cfTryCLng(apPageInfomation.GetItem("SearchJyoken"), apintSearchJyoken)
			apstrFromY				 = cfNullToDefault(apPageInfomation.GetItem("FromY"), apstrFromY)
			apstrFromM				 = cfNullToDefault(apPageInfomation.GetItem("FromM"), apstrFromM)
			apstrFromD				 = cfNullToDefault(apPageInfomation.GetItem("FromD"), apstrFromD)
			apstrToY				 = cfNullToDefault(apPageInfomation.GetItem("ToY"), apstrToY)
			apstrToM				 = cfNullToDefault(apPageInfomation.GetItem("ToM"), apstrToM)
			apstrToD				 = cfNullToDefault(apPageInfomation.GetItem("ToD"), apstrToD)
			apstrKigyo				 = cfNullToDefault(apPageInfomation.GetItem("Kigyo"), apstrKigyo)
			apstrTenpo				 = cfNullToDefault(apPageInfomation.GetItem("Tenpo"), apstrTenpo)
			apstrBusho				 = cfNullToDefault(apPageInfomation.GetItem("Busho"), apstrBusho)
			apintKanriKbnType		 = cfTryCLng(apPageInfomation.GetItem("KanriKbnType"), apintKanriKbnType)
			apstrKanriKbn			 = cfNullToDefault(apPageInfomation.GetItem("KanriKbn"), apstrKanriKbn)
			apstrKanriKbn1			 = cfNullToDefault(apPageInfomation.GetItem("KanriKbn1"), apstrKanriKbn1)
			apstrKanriKbn2			 = cfNullToDefault(apPageInfomation.GetItem("KanriKbn2"), apstrKanriKbn2)
			apstrKanriKbn3			 = cfNullToDefault(apPageInfomation.GetItem("KanriKbn3"), apstrKanriKbn3)
			apintShowShainKbn		 = cfTryCLng(apPageInfomation.GetItem("ShowShainKbn"), apintShowShainKbn)
			apintHyojiShozoku		 = cfTryCLng(apPageInfomation.GetItem("HyojiShozoku"), apintHyojiShozoku)
			apintOutTani_Busho		 = cfTryCLng(apPageInfomation.GetItem("OutTani_Busho"), apintOutTani_Busho)
			apintOutTani_KanriKbn	 = cfTryCLng(apPageInfomation.GetItem("OutTani_KanriKbn"), apintOutTani_KanriKbn)
			apintDakokuSaiHyoji		 = cfTryCLng(apPageInfomation.GetItem("DakokuSaiHyoji"), apintDakokuSaiHyoji)
			apintDakokuNashiHyoji	 = cfTryCLng(apPageInfomation.GetItem("DakokuNashiHyoji"), apintDakokuNashiHyoji)
			apintMeisaiDakokuHyoji	 = cfTryCLng(apPageInfomation.GetItem("MeisaiDakokuHyoji"), apintMeisaiDakokuHyoji)
			apintJissekiZeroHyoji	 = cfTryCLng(apPageInfomation.GetItem("JissekiZeroHyoji"), apintJissekiZeroHyoji)
			apstrJyugyoin			 = cfNullToDefault(apPageInfomation.GetItem("Jyugyoin"), apstrJyugyoin)
		End Select
	End If
	apstrTenpo = Replace(apstrTenpo, " ", "")
	apstrBusho = Replace(apstrBusho, " ", "")
	apstrKanriKbn = Replace(apstrKanriKbn, " ", "")
	If apintFcMode = 0 And apstrKigyo = "0" Then
		apstrKigyo = apstrLogonKigyoCd
	End If
	'ページ情報設定
	Call apPageInfomation.SetItem("SearchJyoken", apintSearchJyoken)
	Call apPageInfomation.SetItem("FromY", apstrFromY)
	Call apPageInfomation.SetItem("FromM", apstrFromM)
	Call apPageInfomation.SetItem("FromD", apstrFromD)
	Call apPageInfomation.SetItem("ToY", apstrToY)
	Call apPageInfomation.SetItem("ToM", apstrToM)
	Call apPageInfomation.SetItem("ToD", apstrToD)
	Call apPageInfomation.SetItem("Kigyo", apstrKigyo)
	Call apPageInfomation.SetItem("Tenpo", apstrTenpo)
	Call apPageInfomation.SetItem("Busho", apstrBusho)
	Call apPageInfomation.SetItem("KanriKbnType", apintKanriKbnType)
	Call apPageInfomation.SetItem("KanriKbn", apstrKanriKbn)
	Call apPageInfomation.SetItem("KanriKbn1", apstrKanriKbn1)
	Call apPageInfomation.SetItem("KanriKbn2", apstrKanriKbn2)
	Call apPageInfomation.SetItem("KanriKbn3", apstrKanriKbn3)
	Call apPageInfomation.SetItem("ShowShainKbn", apintShowShainKbn)
	Call apPageInfomation.SetItem("HyojiShozoku", apintHyojiShozoku)
	Call apPageInfomation.SetItem("OutTani_Busho", apintOutTani_Busho)
	Call apPageInfomation.SetItem("OutTani_KanriKbn", apintOutTani_KanriKbn)
	Call apPageInfomation.SetItem("DakokuSaiHyoji", apintDakokuSaiHyoji)
	Call apPageInfomation.SetItem("DakokuNashiHyoji", apintDakokuNashiHyoji)
	Call apPageInfomation.SetItem("MeisaiDakokuHyoji", apintMeisaiDakokuHyoji)
	Call apPageInfomation.SetItem("JissekiZeroHyoji", apintJissekiZeroHyoji)
	Call apPageInfomation.SetItem("Jyugyoin", apstrJyugyoin)
	'必要に応じて変数の変換
	If (apstrKigyo <> "0" Or apintFcMode = 3) And apstrJyugyoin <> "" Then
		If Not afGetJyugyoinName(apstrKigyo, apstrJyugyoin, apstrJyugyoinLbl) Then
			Call cfCloseDatabase
			Exit sub
		End If
	End If
	apblnShowDetailKintai	 = (Trim(CStr(csLoadCookie("ShowDetailKintai","1"))) = "1")
	apblnShowDetailOuenIn	 = (Trim(CStr(csLoadCookie("ShowDetailOuenIn","1"))) = "1")
	apblnShowDetailOuenOut	 = (Trim(CStr(csLoadCookie("ShowDetailOuenOut","1"))) = "1")
	Call asCheckNoSelect(apstrTenpo)
	Call asCheckNoSelect(apstrBusho)
	Call asCheckNoSelect(apstrKanriKbn)
	Select Case apintSearchJyoken
	Case 0
		apstrKikanFrom = apstrFromY & "/" & apstrFromM & "/" & apstrFromD
		apstrKikanTo = apstrFromY & "/" & apstrFromM & "/" & apstrFromD
	Case 1
		apstrKikanFrom = apstrFromY & "/" & apstrFromM
		apstrKikanTo = apstrFromY & "/" & apstrFromM
	Case 2, 3
		apstrKikanFrom = apstrFromY & "/" & apstrFromM & "/" & apstrFromD
		apstrKikanTo = apstrToY & "/" & apstrToM & "/" & apstrToD
	End Select
	Call asOutputDebugModeLogMessage("asReportMainLogic_Common(report_default.asp)" & vbCrLf & _
									":apintSearchJyoken=" & apintSearchJyoken & vbCrLf & _
									",apstrFromY=" & apstrFromY & vbCrLf & _
									",apstrFromM=" & apstrFromM & vbCrLf & _
									",apstrFromD=" & apstrFromD & vbCrLf & _
									",apstrToY=" & apstrToY & vbCrLf & _
									",apstrToM=" & apstrToM & vbCrLf & _
									",apstrToD=" & apstrToD & vbCrLf & _
									",apstrKigyo=" & apstrKigyo & vbCrLf & _
									",apstrTenpo=" & apstrTenpo & vbCrLf & _
									",apstrBusho=" & apstrBusho & vbCrLf & _
									",apintKanriKbnType=" & apintKanriKbnType & vbCrLf & _
									",apstrKanriKbn=" & apstrKanriKbn & vbCrLf & _
									",apstrKanriKbn1=" & apstrKanriKbn1 & vbCrLf & _
									",apstrKanriKbn2=" & apstrKanriKbn2 & vbCrLf & _
									",apstrKanriKbn3=" & apstrKanriKbn3 & vbCrLf & _
									",apintShowShainKbn=" & apintShowShainKbn & vbCrLf & _
									",apintHyojiShozoku=" & apintHyojiShozoku & vbCrLf & _
									",apstrJyugyoin=" & apstrJyugyoin)
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, False) Then
		apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Call cfCloseDatabase
		Exit sub
	End If
	
	If apintFcMode = 1 Or apintFcMode = 2 Then
		'企業リストの存在チェック
		If Not cfIsExsistKigyoList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrGatsudoF, False) Then
			apstrMessage = Replace(MSG_INF005, "{0}", "企業")
			Call cfCloseDatabase
			Exit sub
		End If
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrGatsudoF, False) Then
		apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Call cfCloseDatabase
		Exit sub
	End If
	If apblnIsTenpo Then
		If Not(afGetKintaiShuseiKbn(apstrLogonKigyoCd, apstrLogonTenpoCd, apintKintaiShuseiKbn)) Then
			Call cfCloseDatabase
			Exit sub
		End If
		If apintKintaiShuseiKbn = 1 Then
			apintShowShainKbn = 1
		End If
	Else
		apintKintaiShuseiKbn = 0
	End If
	
	apblnShowActionBtn = True
	
    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apintTenpoKbn, apstrGatsudoF, apblnDegugMode, apblnOnlyKigyoBusho) Then
        apstrMessage = MSG_ERR001
        Call cfCloseDatabase
        Exit Sub
    End If
	
	'DB接続解除
	Call cfCloseDatabase
End Sub

Sub asReportMainLogic_SearchExecute()
'************************************************************************
'*	関数名			: Sub asReportMainLogic_SearchExecute
'*	機能概要		: 検索実行
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*                  : Rev 16.3.25  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim xShainCnt			'社員マスタデータ数
Dim xShainTbl()			'社員マスタデータ
	
    'アクセスログの出力
    Call csWriteAccessLog("勤怠一覧表")

	'DB接続
	If cfConnectDatabase = False Then
		apstrMessage = MSG_ERR001
		Exit Sub
	End If
	
	'従業員情報の取得
	If apstrJyugyoin <> "" Then
		If Not(afGetJyugyoinInfo(apstrKigyo, apstrJyugyoin, xShainTbl, xShainCnt)) Then
			Exit Sub
		End If
		If xShainCnt = 0 Then
			apstrMessage = MSG_INF007
			Exit Sub
		End IF
		If apblnIsTenpo Then
			'店舗ログインの場合、勤怠修正区分=1（修正不可）ならば、社員を指定させない
			If CLng(apintKintaiShuseiKbn) = 1 And CLng(xShainTbl(1,0)) = 0 Then
				apstrMessage = "対象となる社員がいません。"
				Exit Sub
			End If
		End If
	End If
	
	'ワーク作成
	Select Case apintSearchJyoken
	Case 0
		If Not(afInsertWorkLogic_Day(apstrSessionId, apstrCreateDate, apstrKikanFrom, apstrKigyo, apstrTenpo, apstrBusho, _
				apintKanriKbnType, apstrKanriKbn, apstrKanriKbn1, apstrKanriKbn2, apstrKanriKbn3, apstrJyugyoin, apintShowShainKbn, apintDakokuSaiHyoji, (apintOutTani_Busho=1), (apintOutTani_KanriKbn=1))) Then
			Exit Sub
		End If
	Case 1, 2
		If Not(afInsertWorkLogic_Jyugyoin(apstrSessionId, apstrCreateDate, (apintSearchJyoken = 1), apstrKikanFrom, apstrKikanTo, apstrGatsudoF, _
				apstrKigyo, apstrTenpo, apstrBusho, apintHyojiShozoku, _
				apintKanriKbnType, apstrKanriKbn, apstrKanriKbn1, apstrKanriKbn2, apstrKanriKbn3, _
				apstrJyugyoin, apintShowShainKbn, apintDakokuSaiHyoji)) Then
			Exit Sub
		End If
	Case 3
		If Not(afInsertWorkLogic_Warning(apstrSessionId, apstrCreateDate, False, apstrKikanFrom, apstrKikanTo, apstrGatsudoF, _
				apstrKigyo, apstrTenpo, apstrBusho, apintHyojiShozoku, _
				apintKanriKbnType, apstrKanriKbn, apstrKanriKbn1, apstrKanriKbn2, apstrKanriKbn3, _
				apstrJyugyoin, apintShowShainKbn, apintDakokuSaiHyoji)) Then
			Exit Sub
		End If
	End Select

	'検索条件取得
	If Not(afGetSearchInfoLogic()) Then
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
    'データ取得成功時アクセスログの出力
    Call csWriteAccessLogSuccess("勤怠一覧表")
	
	apblnSearchSuccess = True
End Sub

Function afGetSearchInfoLogic()
'************************************************************************
'*	関数名			: Function afGetSearchInfoLogic
'*	機能概要		: 検索条件取得ロジック
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xstrKanriKbn
Dim xKanriKbnListTbl()
Dim xKanriKbnListCnt
Dim xTempTbl()
Dim xTemp
	
	afGetSearchInfoLogic = False
	
	'年月日取得
	Select Case apintSearchJyoken
	Case 0
		apstrNengappiName = afFormatNengappiName(apstrFromY, apstrFromM, apstrFromD)
	Case 1
		apstrNengappiName = apstrFromY & "年" & apstrFromM & "月度"
	Case 2, 3
		apstrNengappiName = afFormatNengappiName(apstrFromY, apstrFromM, apstrFromD) & "～" & afFormatNengappiName(apstrToY, apstrToM, apstrToD)
	End Select
	If Not(apblnIsTenpo) Then
		If apintFcMode = 1 Or apintFcMode = 2 Then
			'企業名称取得
			If Not(afGetKigyoName(apstrKigyo, apstrKigyoName)) Then
				Exit Function
			End If
		End If
		'店舗名取得
		If Not(afGetTenpoName(apstrTenpo, apstrGatsudoF, apTenpoNameListTbl, apTenpoNameListCnt)) Then
			Exit Function
		End If
		apTenpoNameSelectVal = ""
		Select Case apintPageMove
		Case 1
			apTenpoNameSelectVal = cfNullToDefault(Request("hidCurrentTenpo"), apTenpoNameSelectVal)
		Case 2
			apTenpoNameSelectVal = cfNullToDefault(apPageInfomation.GetItem("TenpoName"), apTenpoNameSelectVal)
		End Select
		If Not(afGetTenpoNameDefault(apstrSessionId, apstrCreateDate, apTenpoNameSelectVal)) Then
			Exit Function
		End If
	End If
	'表示所属取得
	If apintSearchJyoken = 0 Then
		apstrHyojiShozokuLabel = "出力単位"
		Redim xTempTbl(1)
		xTempTbl(0) = cfIIF(apintOutTani_Busho = 1, "部署", "")
		xTempTbl(1) = cfIIF(apintOutTani_KanriKbn = 1, "管理区分", "")
		apstrHyojiShozokuName = afFormatListToString(xTempTbl, "、", 0)
	Else
		apstrHyojiShozokuLabel = "表示所属"
		apstrHyojiShozokuName = cfIIF(apintHyojiShozoku = 1, "入力実績", "現所属")
	End If
	'部署名取得
	If apintSearchJyoken = 0 Then
		If Not(afGetBushoName(apstrBusho, apBushoNameListTbl, apBushoNameListCnt)) Then
			Exit Function
		End If
		apBushoNameSelectVal = ""
	Else
		ReDim apBushoNameListTbl(1, 1)
		apBushoNameListTbl(1, 1) = ""
		apBushoNameListCnt = 1
		apBushoNameSelectVal = ""
	End If
	'If Not(afGetBushoNameDefault(apstrSessionId, apstrCreateDate, apBushoNameSelectVal)) Then
	'	Exit Function
	'End If
	Select Case apintPageMove
	Case 1
		apBushoNameSelectVal = cfNullToDefault(Request("hidCurrentBushoCd"), apBushoNameSelectVal)
	Case 2
		apBushoNameSelectVal = cfNullToDefault(apPageInfomation.GetItem("BushoName"), apBushoNameSelectVal)
	End Select
	'管理区分取得
	If apintKanriKbnType = 0 Then
		xstrKanriKbn = apstrKanriKbn
	Else
		Redim xTempTbl(2)
		xTempTbl(0) = cfIIF(apstrKanriKbn1 = "0", "", apstrKanriKbn1)
		xTempTbl(1) = cfIIF(apstrKanriKbn2 = "0", "", apstrKanriKbn2)
		xTempTbl(2) = cfIIF(apstrKanriKbn3 = "0", "", apstrKanriKbn3)
		xstrKanriKbn = afFormatListToString(xTempTbl, ",", 0)
		If xstrKanriKbn = "" Then
			xstrKanriKbn = "0"
		End If
	End If
	If xstrKanriKbn = "0" Then
		apstrKanriKbnName = ""
		apstrKanriKbnNameAll = ""
	Else
		If Not(afGetKanriKbnName(xstrKanriKbn, xKanriKbnListTbl, xKanriKbnListCnt)) Then
			Exit Function
		End If
		apstrKanriKbnName = afFormatListToString(xKanriKbnListTbl, "、", 1)
		apstrKanriKbnNameAll = afFormatListToString(xKanriKbnListTbl, vbCrLf, 0)
	End If
	'従業員区分取得
	apstrShainKbnName = cfIIF(apintShowShainKbn = 0, "社員", cfIIF(apintShowShainKbn = 1, "PA", "全員"))
	'従業員取得
	If apstrJyugyoin <> "" Then
		If Not(afGetJyugyoinName(apstrKigyo, apstrJyugyoin, xTemp)) Then
			Exit Function
		End If
		apblnJyugyoinList = False
		apstrJyugyoinName = "（" & apstrJyugyoin & "）" & xTemp
	Else
		If apintSearchJyoken = 0 Then
			apblnJyugyoinList = False
			apstrJyugyoinName = ""
		Else
			'Ajaxで取得
			apblnJyugyoinList = True
			apJyugyoinSelectVal = ""
			Select Case apintPageMove
			Case 1
				apJyugyoinSelectVal = cfNullToDefault(Request("hidCurrentShainCd"), apJyugyoinSelectVal)
			Case 2
				apJyugyoinSelectVal = cfNullToDefault(apPageInfomation.GetItem("JyugyoinName"), apJyugyoinSelectVal)
			End Select
		End If
	End If
	'選択プルダウンがあるか？
	apblnOutDataSelectable = (apTenpoNameListCnt > 1 Or apBushoNameListCnt > 2 Or apblnJyugyoinList)
	
	afGetSearchInfoLogic = True
	
End Function
%>
