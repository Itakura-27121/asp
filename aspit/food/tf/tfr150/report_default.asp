<!-- report_default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tfr150/report_Control.asp"-->
<!--#INCLUDE FILE="../tfr150/report_View.asp"-->
<!--#INCLUDE FILE="../tfr150/report_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_default.asp
'*	機能概要		: 小口現金支出一覧表：メイン制御処理asp
'*	備考			: 
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
Const P_CON_DEFAULT_KIKAN_JYOKEN = 1			'日付指定の規定値
Const P_CON_DEFAULT_MEISAISHUTSU_RYOKU = 1		'明細出力の規定値
Const P_CON_DEFAULT_SHUTSURYOKU_NAIYOU = 3		'出力内容の規定値
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apShimeDay			'締日
Dim apGatsudoFlg		'月度ﾌﾗｸﾞ
Dim apstrGatsudo		'月度
Dim apstrGatsudoF		'月度開始日
Dim apstrGatsudoT		'月度終了日
Dim apblnIsError		'エラーモード（致命的エラーの場合にTrue）
'検索条件の初期値
Dim apintKikanJyoken		'日付指定(0:単日指定、1:範囲指定)
Dim apstrFromY				'対象期間(From・年)
Dim apstrFromM				'対象期間(From・月)
Dim apstrFromD				'対象期間(From・日)
Dim apstrToY				'対象期間(To・年)
Dim apstrToM				'対象期間(To・月)
Dim apstrToD				'対象期間(To・日)
Dim apstrKigyo				'企業CD
Dim apstrTenpo				'店舗INDEX(カンマ区切り)
Dim apstrKamoku				'科目CD(カンマ区切り)
Dim apintMeisaiShutsuryoku	'明細出力(0:無、1:有)
Dim apintShutsuryokuNaiyou	'出力内容(1:店舗明細、2:総合計、3:店舗明細＋総合計)
Dim apKamokuListCnt			'科目データ数
Dim apKamokuListTbl()		'科目データリスト

Sub asReportMain()
'************************************************************************
'*	関数名			: Sub asReportMain
'*	機能概要		: 小口現金支出一覧表メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
	
	'DB接続
	If cfConnectDatabase = False Then
		apstrMessage = MSG_ERR001
		Exit Sub
	End If
	
	'共通処理（検索条件表示用）
	Call asReportMainLogic()
	
	'DB接続解除
	Call cfCloseDatabase
	
	'HTMLを作成
	Call asCreateReportHtml()
	
	
End Sub

Sub asReportMainLogic()
'************************************************************************
'*	関数名			: Sub asReportMainLogic
'*	機能概要		: 小口現金支出一覧表メイン処理(共通)
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
Dim xKihonMasterCnt		'小口現金基本マスタデータ数
Dim xKihonMasterTbl()	'小口現金基本マスタデータ
	
	'変数初期化
	apintTenpoKbn		 = 9
	'基本マスタ取得
	If Not(afGetKihonMaster(apstrLogonKigyoCd, xKihonMasterTbl, xKihonMasterCnt)) Then
		apblnIsError = True
		Exit Sub
	End If
	apShimeDay		= Right("00" & xKihonMasterTbl(0,0),2)	'締日
	apGatsudoFlg	= CInt(xKihonMasterTbl(1,0))			'月度ﾌﾗｸﾞ
	'月度の取得
	Call csGetGetudo(apstrSysDate, apShimeDay ,apGatsudoFlg, apstrGatsudo)
	'月度開始日、終了日の取得
	Call csGetGetudoDate(apstrGatsudo, apShimeDay, apGatsudoFlg, apstrGatsudoF, apstrGatsudoT)
	'Call asOutputDebugModeLogMessage("asReportMainLogic(report_default.asp):apstrGatsudo=" & apstrGatsudo & ",apstrGatsudoF=" & apstrGatsudoF & ",apstrGatsudoT=" & apstrGatsudoT)
	
	'検索条件の初期値
	apintKikanJyoken		 = cfTryCInt(Trim(Request.Cookies("rdoKikanJyoken")), P_CON_DEFAULT_KIKAN_JYOKEN)
	Select Case apintKikanJyoken
	Case 0
		'単日指定
		apstrFromY			 = Left(apstrSysDate, 4)
		apstrFromM			 = Mid(apstrSysDate, 6, 2)
		apstrFromD			 = Right(apstrSysDate, 2)
	Case 1
		'範囲指定
		apstrFromY			 = Left(apstrGatsudoF, 4)
		apstrFromM			 = Mid(apstrGatsudoF, 6, 2)
		apstrFromD			 = Right(apstrGatsudoF, 2)
	End Select
	apstrToY				 = Left(apstrSysDate, 4)
	apstrToM				 = Mid(apstrSysDate, 6, 2)
	apstrToD				 = Right(apstrSysDate, 2)
	apstrKigyo				 = "0"
	apstrTenpo				 = "0"
	apstrKamoku				 = "0"
	apintMeisaiShutsuryoku	 = cfTryCInt(Trim(Request.Cookies("rdoMeisaiShutsuryoku")), P_CON_DEFAULT_MEISAISHUTSU_RYOKU)
	apintShutsuryokuNaiyou	 = cfTryCInt(Trim(Request.Cookies("rdoShutsuryokuNaiyou")), P_CON_DEFAULT_SHUTSURYOKU_NAIYOU)
	'ページ情報設定
	Call asOutputDebugModeLogMessage("asReportMainLogic(report_default.asp)" & vbCrLf & _
									":apintKikanJyoken=" & apintKikanJyoken & vbCrLf & _
									",apstrFromY=" & apstrFromY & ",apstrFromM=" & apstrFromM & ",apstrFromD=" & apstrFromD & vbCrLf & _
									",apstrToY=" & apstrToY & ",apstrToM=" & apstrToM & ",apstrToD=" & apstrToD & vbCrLf & _
									",apstrKigyo=" & apstrKigyo & ",apstrTenpo=" & apstrTenpo & ",apstrKamoku=" & apstrKamoku & vbCrLf & _
									",apintMeisaiShutsuryoku=" & apintMeisaiShutsuryoku & ",apintShutsuryokuNaiyou=" & apintShutsuryokuNaiyou)
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, False) Then
		apblnIsError = True
		apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Exit sub
	End If
	If apintFcMode = 1 Or apintFcMode = 2 Then
		'企業リストの存在チェック
		If Not cfIsExsistKigyoList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrGatsudoF, False) Then
			apblnIsError = True
			apstrMessage = Replace(MSG_INF006, "{0}", "店舗マスタ")
			Exit sub
		End If
	End If
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrGatsudoF, False) Then
		apblnIsError = True
		apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Exit sub
	End If
	'小口現金科目リストの存在チェック
	If Not cfIsExsistKoguchiGenkinKamokuList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrGatsudoF, False) Then
		apblnIsError = True
		apstrMessage = Replace(MSG_INF005, "{0}", "科目")
		Exit sub
	End If
	If Not(afGetKamokuList(apstrKigyo, apKamokuListTbl, apKamokuListCnt)) Then
		apblnIsError = True
		Exit sub
	End If
	If apKamokuListCnt = 0 Then
		apblnIsError = True
		Exit sub
	End If
	
	apblnShowActionBtn = True
	
End Sub
%>
