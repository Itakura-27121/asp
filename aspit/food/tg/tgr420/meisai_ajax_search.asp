<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfaccessor.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../tgr420/const.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 佐藤
'*              : Rev 13.10.11 棚卸未入力の場合、単価に未入力と表示 by 田坂
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'*              : Rev 14.10.20 ログインユーザーがアメイズの場合、月別総平均単価の計算方法をアメイズ仕様に変更 by 佐藤
'*              : Rev 14.11.07 ログインユーザーがアメイズの場合、翌月棚卸単価計算時の不具合を修正 by 佐藤
'*              : Rev 22.2.21  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 23.4.13  V2A9-419 iOS16-Android12対応(s-1161) by メーダーヴィ
'************************************************************************

Dim apintErrCd				'エラーコード
Dim aplngTenpoCd			'ﾛｸﾞｵﾝ店舗CD
Dim apstrAspitID			'ASPITID
Dim apstrSysDate			'システム日付(帳票作成日付)
Dim apintTenpoKbn			'店舗区分(0:店舗ログイン,1:本部ログイン)
Dim apstrKitenDay			'基点日


'■前画面入力値
'対象期間
Dim apintRdoKikan		'対象期間(0:月度, 1:日付範囲)
Dim apstrGatsudo		'月度
Dim apstrZenTanaDate	'前回棚卸日
Dim apstrKonTanaDate	'今回棚卸日
Dim apstrKikanFr		'対象期間FROM
Dim apstrKikanTo		'対象期間TO（※今回棚卸日に等しい）
Dim apstrTaishoKikan	'対象期間(表示用)

'企業・店舗
Dim aplngSelKigyo		'選択企業CD(0:選択無し その他:選択企業CD)
Dim apstrDispKigyoNm	'企業名称表示用
Dim apstrSelTenpo		'選択店舗INDEXのカンマ区切り文字列
Dim apstrArrTenpo		'選択店舗INDEX配列

'仕入先・大分類・中分類・食材コード・食材名称
Dim aplngSelShiire		'選択仕入先CD(0:選択無し その他:選択仕入先CD)
Dim aplngSelDaibunrui	'選択大分類CD(0:選択無し その他:選択大分類CD)
Dim aplngSelChubunrui	'選択中分類CD(0:選択無し その他:選択中分類CD)
Dim apintRdoShokuzai	'食材(0:値指定, 1:複数指定, 2:前方一致, 3:範囲指定)
Dim aplngShokuzaiCdF	'食材コードFROM
Dim aplngShokuzaiCdT	'食材コードTO
Dim aplngShokuzaiNm		'食材名称

'絞込条件・出力条件・出力明細・表示順
Dim apblnShowOnlyNotInput	'絞込条件（今回棚卸未入力の食材のみ表示）
Dim apblnShowOnlyNumMinus	'絞込条件（使用数量がマイナスの食材のみ表示）
Dim apblnShowOnlyDiffTanka	'絞込条件（前回単価と今回単価の差が？？％より大きい食材のみ表示）
Dim apintDiffRate			'絞込条件（単価差の基準パーセンテージ）
Dim apblnChkHaiki			'出力条件（入出庫数量から廃棄数量を差し引く）
Dim apblnOutputBumon		'出力明細（部門計を出力）
Dim apblnOutputDaiBunrui	'出力明細（大分類計を出力）
Dim apblnOutputChuBunrui	'出力明細（中分類計を出力）
Dim apblnOutputMeisai		'出力明細（食材明細を出力）
Dim apintRdoOrder			'表示順(0:食材コード(昇順), 1:使用量(金額降順), 2:回転数(降順))

'■処理判断フラグ関連
Dim apintDispMode		'表示モード【1:検索実行 2:プレビュー】
Dim apintWkCreate		'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
Dim apintAddJyoken		'検索条件追加【0:店舗CDを追加しない/1:店舗CDを追加する】
Dim apintBumonMode		'検索条件追加【0:部門CDを追加しない/1:部門CDを追加する】

'■ページ遷移時Wk抽出条件
Dim apstrSelectSysDate		'Wk作成日時
Dim apstrSelectTenpoCd		'明細表示対象店舗CD
Dim apstrSelectBumonCd		'明細表示対象部門CD


'■在庫コントロールマスタ値
Dim apintTankaTani				'単価単位使用区分(1:使用、2:使用(棚卸単位優先))
Dim apintKeihiKbn				'経費科目在庫計上区分(0:計上しない、1:計上する)
Dim apintTankaCalcKbn			'単価計算区分(0:最終仕入単価、1:月別総平均単価)
Dim apintTankaCalcKbn_Hanseihin	'単価計算区分_半製品(1:食材の設定に準拠する、2:マスタ単価)
Dim apstrShimeYM				'締年月
Dim apblnIsShimeZumi			'True:在庫締済、False:在庫締前
Dim apblnIsShimeZumiZen			'True:在庫締済、False:在庫締前（前回棚卸日）

Dim apstrZaikoShimeYM_next_end   '在庫締め年月の翌月の月度終了日

'■明細データ
Dim apintResult
Dim aplngMeisaiCnt			'検索データ総数
Dim apstrMeisaiData()		'検索データ


'ループ処理用変数
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoLoopDataTbl		'企業CDﾙｰﾌﾟで処理対象となる店舗CDの配列
Dim aparrKigyoLoopDataTbl_Flg	'企業CDﾙｰﾌﾟの配列(決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞの情報)
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数


'■明細店舗セレクト
Dim apintTenpoCnt			'店舗件数
Dim apstrSelTenpoData()     '店舗セレクトボックス用データ

'■明細部門セレクト
Dim apintBumonCnt			'部門件数
Dim apstrSelBumonData()     '部門セレクトボックス用データ


'■帳票
Dim bHeaderAdded		'SendHTMLHeader内で使用するグローバル変数・
Dim bRunSuccess			'結果成否
Dim apstrPdfName		'PDFファイル名
'帳票表示設定取得関数用
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
Dim apstrSql			'データ抽出SQL

	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Call csOutputLogTxt(err.number, "(meisai_ajax_search.asp):セッションチェックエラー", "Error", SESSION("PROCID"))
		Response.End
	End If
	
	
	'----------------------------------------------
	' セッション/システム値を取得、変数初期化
	'----------------------------------------------
	'
	apstrAspitID      = SESSION("AspitID")
	apstrSysDate      = cfSetDatetime()
	aplngTenpoCd      = Trim(CStr(Session("wk_BrcCD")))			'店舗CD
	
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Call asGetParameters_MeisaiSearch()
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Call csOutputLogTxt(err.number, "(meisai_ajax_search.asp):DB接続エラー", "Error", xstrPGID)
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateResponse()
	
	
Sub asGetParameters_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asGetParameters_MeisaiSearch()
'*  機能概要    : パラメータ取得処理処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
Dim objBASP
	
	apstrLogName  = cfRequestToCStr("strLogName")
	
	'--------------------------------------------------------
	' 検索時条件
	'--------------------------------------------------------
	'対象期間
	apintRdoKikan = cfRequestToCInt("hidrdoKikan",0)
	Select Case apintRdoKikan
	Case P_CON_KIKAN_GATSUDO
		'月度
		apstrGatsudo = cfRequestToCStr("hidselYearF") & "/" & cfRequestToCStr("hidselMonthF")
	Case P_CON_KIKAN_DATE_RANGE
		'日付範囲
		apstrZenTanaDate = cfRequestToCStr("hidselYearF") & "/" & cfRequestToCStr("hidselMonthF") & "/" & cfRequestToCStr("hidselDayF")
		apstrKonTanaDate = cfRequestToCStr("hidselYearT") & "/" & cfRequestToCStr("hidselMonthT") & "/" & cfRequestToCStr("hidselDayT")
	End Select
	
	'企業・店舗
	aplngSelKigyo		 = cfRequestToCLng("hidSelKigyo",0)						'選択企業CD
	apstrSelTenpo		 = cfRequestToCStr("hidSelTenpo")						'選択店舗INDEXのカンマ区切り文字列
	apstrArrTenpo		 = Split(apstrSelTenpo, ",")							'選択店舗INDEX配列
	
	'仕入先・大分類・中分類・食材コード・食材名称
	aplngSelShiire		 = cfRequestToCLng("hidSelSiire",0)						'選択仕入先CD
	aplngSelDaibunrui	 = Cint(right(cfRequestToCStr("hidSelDaibunrui"),4))	'選択大分類CD
	aplngSelChubunrui	 = Cint(right(cfRequestToCStr("hidSelChubunrui"),4))	'選択中分類CD
	apintRdoShokuzai	 = cfRequestToCInt("hidrdoShokuzai",0)					'食材(0:値指定, 1:複数指定, 2:前方一致, 3:範囲指定)
	aplngShokuzaiCdF	 = cfRequestToCStr("hidShokuzaiCdF")					'食材コードFROM
	aplngShokuzaiCdT	 = cfRequestToCStr("hidShokuzaiCdT")					'食材コードTO
On Error Resume Next
	Set objBASP  = Server.CreateObject("BASP21")
	aplngShokuzaiNm		 = cfRequestToCStrWithBASP("hidShokuzaiNm", objBASP)	'食材名称
	Set objBASP  = Nothing
On Error GoTo 0
	
	'絞込条件・出力条件・出力明細・表示順
	apblnShowOnlyNotInput	 = (cfRequestToCInt("blnShowOnlyNotInput", 0) = 1)	'絞込条件（今回棚卸未入力の食材のみ表示）
	apblnShowOnlyNumMinus	 = (cfRequestToCInt("blnShowOnlyNumMinus", 0) = 1)	'絞込条件（使用数量がマイナスの食材のみ表示）
	apblnShowOnlyDiffTanka	 = (cfRequestToCInt("blnShowOnlyDiffTanka", 0) = 1)	'絞込条件（前回単価と今回単価の差が？？％より大きい食材のみ表示）
	apintDiffRate			 = cfRequestToCInt("intDiffRate", 0)				'絞込条件（単価差の基準パーセンテージ）
	apblnChkHaiki			 = (cfRequestToCInt("hidchkHaiki", 0) = 1)			'出力条件（入出庫数量から廃棄数量を差し引く）
	apblnOutputBumon		 = (cfRequestToCInt("blnOutputBumon", 0) = 1)		'出力明細（部門計を出力）
	apblnOutputDaiBunrui	 = (cfRequestToCInt("blnOutputDaiBunrui", 0) = 1)	'出力明細（大分類計を出力）
	apblnOutputChuBunrui	 = (cfRequestToCInt("blnOutputChuBunrui", 0) = 1)	'出力明細（中分類計を出力）
	apblnOutputMeisai		 = (cfRequestToCInt("blnOutputMeisai", 0) = 1)		'出力明細（食材明細を出力）
	apintRdoOrder			 = cfRequestToCInt("hidrdoOrder", 0)				'表示順(0:食材コード(昇順), 1:使用量(金額降順), 2:回転数(降順))
	If Not apblnOutputDaiBunrui Then
		apblnOutputChuBunrui = False
	End If
	
	'--------------------------------------------------------
	' 処理判断フラグ関連
	'--------------------------------------------------------
	apintDispMode		 = cfRequestToCInt("hidDispMode",0)			'表示モード【1:明細表示 2:プレビュー】
	apintWkCreate		 = cfRequestToCInt("hidwkCreateFlg",0)		'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
	apintAddJyoken		 = cfRequestToCInt("hidAddJyokenTenpo",0)	'検索条件追加(店舗CD)【0:追加しない/1:追加する】
	apintBumonMode		 = cfRequestToCInt("hidBumonMode",0)		'検索条件追加(部門CD)【0:追加しない/1:追加する】
	
	'--------------------------------------------------------
	' 明細画面からのパラメータ
	'--------------------------------------------------------
	apstrSelectSysDate	 = cfRequestToCStr("hidwkCreateDate")		'Wk作成日付
	apstrSelectTenpoCd	 = cfRequestToCStr("hidsearchTenpoCd")		'検索対象店舗CD(明細HTML表示時のみ)
	apstrSelectBumonCd	 = cfRequestToCStr("hidsearchBumonCd")		'検索対象部門CD(明細HTML表示時のみ)
	
	If apstrSelectSysDate <> "" Then
		'引継時は引継日付を入れる
		apstrSysDate = apstrSelectSysDate
	End If
	
	apintFcMode = cfRequestToCInt("intFcMode", G_CON_FC_MODE_NORMAL)	'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
	apintTenpoKbn = cfRequestToCInt("hidTenpoKbn",0)	'0:店舗ログイン,1:本部ログイン
	If (apstrSelTenpo = "0") Or apintTenpoKbn = 0 Then
		'店舗選択なしまたは店舗ログインの場合は基点日は条件に入れない（閉店店舗も表示できるように）
		apstrKitenDay = ""
	Else
		apstrKitenDay = cfRequestToCStr("hidKitenDay")
	End If
	
End Sub


Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
Dim xCreateDateTime		'操作監視履歴用日時
Dim xlngLoopKigyoCd		'企業CD
Dim xstrLoopTenpoCd		'店舗CD
Dim xstrKessanM
Dim xstrKessanD
Dim xintNendoFlg
Dim xintGetudoFlg
Dim xstrGatsudoZen
Dim xIdx
Dim xTempDate

	If apblnConst_DebugMode Then
		Dim xTemp
		xTemp = ""
		xTemp = xTemp & "apintDispMode=" & apintDispMode
		xTemp = xTemp & ",apintWkCreate=" & apintWkCreate
		xTemp = xTemp & ",apintAddJyoken=" & apintAddJyoken
		xTemp = xTemp & ",apintBumonMode=" & apintBumonMode
		Call csOutputLogDebug("asMain_MeisaiSearch(meisai_ajax_search.asp)", xTemp, apblnConst_DebugMode)
	End If
	xCreateDateTime = cfFormatDateTime(Now)
	
	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog_Param(xCreateDateTime)
	End If
	
	
	'Wk作成ﾌﾗｸﾞがONの場合のみWk作成処理を実施
	If apintWkCreate = 1 Then
		'----------------------------------------------
		' 処理対象企業、店舗の設定
		'----------------------------------------------
		If Not afSetOutputKigyoTenpo() Then
			Call asErrEnd()
		End If
		
		For xIdx = 0 To (apintKigyoCdLoopCnt - 1)
			
			'処理対象企業CD、店舗CDのセット
			xlngLoopKigyoCd = aparrKigyoLoopDataTbl(xIdx)
			xstrLoopTenpoCd = aparrTenpoLoopDataTbl(xIdx)
			xstrKessanM = aparrKigyoLoopDataTbl_Flg(xIdx,0)
			xstrKessanD = aparrKigyoLoopDataTbl_Flg(xIdx,1)
			xintNendoFlg = aparrKigyoLoopDataTbl_Flg(xIdx,2)
			xintGetudoFlg = aparrKigyoLoopDataTbl_Flg(xIdx,3)
			
			'----------------------------------------------
			' 在庫コントロールマスタのデータ取得
			'----------------------------------------------
			If Not(afGetZaikoCtlM(xlngLoopKigyoCd)) Then
				Call asErrEnd()
			End If
			
			'----------------------------------------------
			' 帳票表示設定を取得
			'----------------------------------------------
			If Not cfGetRptDispConf( Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "GZ", "企業CD", "店舗CD" _
								, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
								, xstrItemTenpoNM, False) Then
				Call asErrEnd()
			End If
			
			'企業単位で日付情報取得
			apstrTaishoKikan = ""
			Select Case apintRdoKikan
			Case P_CON_KIKAN_GATSUDO	'月度
				'月度指定の場合は、月度から対象期間FROM～TO、前回棚卸日、今回棚卸日を求める
				Call csGetGetudoDate(apstrGatsudo, xstrKessanD, xintGetudoFlg, apstrKikanFr, apstrKikanTo)
				apstrZenTanaDate = cfFormatDateYMD(DateAdd("d", -1, apstrKikanFr))
				apstrKonTanaDate = apstrKikanTo
				apstrTaishoKikan = apstrTaishoKikan & cfRequestToCStr("hidselYearF") & "年" & cfRequestToCStr("hidselMonthF") & "月度 ("
			Case P_CON_KIKAN_DATE_RANGE	'日付範囲
				'日付範囲指定の場合は、前回棚卸日、今回棚卸日からから月度、対象期間FROM～TOを求める
				Call csGetGetudo(apstrZenTanaDate, xstrKessanD, xintGetudoFlg, xstrGatsudoZen)
				Call csGetGetudo(apstrKonTanaDate, xstrKessanD, xintGetudoFlg, apstrGatsudo)
				apstrKikanFr = cfFormatDateYMD(DateAdd("d", 1, apstrZenTanaDate))
				apstrKikanTo = apstrKonTanaDate
			End Select

			'対象期間
			apstrTaishoKikan = apstrTaishoKikan & Left(apstrKikanFr,4) & "年" & Mid(apstrKikanFr,6,2) & "月" & Right(apstrKikanFr,2) & "日(" & WeekDayName(Weekday(apstrKikanFr), True) & ")"
			apstrTaishoKikan = apstrTaishoKikan & " ～ "
			apstrTaishoKikan = apstrTaishoKikan & Left(apstrKikanTo,4) & "年" & Mid(apstrKikanTo,6,2) & "月" & Right(apstrKikanTo,2) & "日(" & WeekDayName(Weekday(apstrKikanTo), True) & ")"
			If apintRdoKikan = P_CON_KIKAN_GATSUDO Then
			End If
			'締済判定
			apblnIsShimeZumi = (apstrShimeYM >= apstrGatsudo)
			Select Case apintRdoKikan
			Case P_CON_KIKAN_GATSUDO	'月度
				apstrTaishoKikan = apstrTaishoKikan & ")"
				apblnIsShimeZumiZen = apblnIsShimeZumi
			Case P_CON_KIKAN_DATE_RANGE	'日付範囲
				apblnIsShimeZumiZen = (apstrShimeYM >= xstrGatsudoZen)
			End Select
			

		    '締め年月の翌月の月度終了日を取得（棚卸日が在庫締め年月の翌月以降の場合に使用）
		    Call csGetGetudoDate(Left(cfFormatDateYMD(DateAdd("m", 1, apstrShimeYM & "/01")), 7), xstrKessanD, xintGetudoFlg, xTempDate, apstrZaikoShimeYM_next_end)
			
			'----------------------------------------------
			' ワークテーブルのデータ作成
			'----------------------------------------------
			If apintTankaCalcKbn <> "2" And apintTankaCalcKbn_Hanseihin = "2" Then
				'通常食材と半製品で単価計算区分を変更
				'①通常食材
				If Not afMakeWk_Meisai(xlngLoopKigyoCd, xstrLoopTenpoCd, xstrKessanD, xintGetudoFlg, apintTankaCalcKbn, "0") Then
					Call asErrEnd()
				End If
				'②半製品
				If Not afMakeWk_Meisai(xlngLoopKigyoCd, xstrLoopTenpoCd, xstrKessanD, xintGetudoFlg, "2", "1") Then
					Call asErrEnd()
				End If
			Else
				'通常食材と半製品で単価計算区分は同一
				If Not afMakeWk_Meisai(xlngLoopKigyoCd, xstrLoopTenpoCd, xstrKessanD, xintGetudoFlg, apintTankaCalcKbn, "") Then
					Call asErrEnd()
				End If
			End If
			
		Next
		
		If apblnOutputChuBunrui Then
			'----------------------------------------------
			' 中分類計のデータ作成
			'----------------------------------------------
			If Not(afMakeWk_Chubunrui()) Then
				Call asErrEnd()
			End If
		End If
		
		If apblnOutputDaiBunrui Then
			'----------------------------------------------
			' 大分類計のデータ作成
			'----------------------------------------------
			If Not(afMakeWk_Daibunrui()) Then
				Call asErrEnd()
			End If
		End If
		
		
		'----------------------------------------------
		' 合計のデータ作成
		'----------------------------------------------
		If Not(afMakeWk_Gokei()) Then
			Call asErrEnd()
		End If
	End If
	
	'--------------------------------------------------------
	' 主処理
	'--------------------------------------------------------
	Select Case apintDispMode
	Case 1 '明細表示
		Select Case apintTenpoKbn
		Case 0	'店舗ログイン時
			apstrSelectTenpoCd = Right("00000000" & aplngLogonKigyoCd, 8) & Right("0000" & aplngTenpoCd, 4)
		Case 1	'本部ログイン時
			'セレクトボックス用店舗データ取得
			If Not(afGetTenpoData) Then
				Call asErrEnd()
			End If
		End Select
		If apblnOutputBumon Then		'部門計を出力
			If Not(afGetBumonData()) Then
				Call asErrEnd()
			End If
		End If
		
		'ＦＣジー・ＦＣザーの場合は表示企業名称を取得
		If (apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER) Then
			If Not(afGetKigyoNm(Left(apstrSelectTenpoCd, 8))) Then
				Call asErrEnd()
			End If
		End If
		'明細データ取得処理
		If Not afGetWorkDataList() Then
			Call asErrEnd()
		End If
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog_Param(xCreateDateTime)
		End If
	Case 2 '帳票出力
		'存在チェック
		apstrSql = afCreateReportSql()
		apintResult = cfIsExistData_Param(apstrSql, Nothing, "asMain_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
		Select Case apintResult
		Case SQL_NG, SQL_DATA_NONE
			Call asErrEnd()
		Case Else
			'SQL_SUCCESS
			'帳票出力処理
			Call asCreateReportPdf()
		End Select
		
		'操作監視履歴(検索終了)
		If (bRunSuccess And PG_KANSHI="ON") Then
			Call cfSrchWriteEndLog_Param(xCreateDateTime)
		End If
	End Select
	
End Sub


Sub asCreateResponse()
'************************************************************************
'*  関数名      : Sub asCreateResponse()
'*  機能概要    : 返却データ作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If apintDispMode = 1 Then
		'【1：明細表示】
		'部門セレクト変更時は、検索部は再表示なし
		If apintBumonMode = 0 Then
			'検索表示部作成
			Call asCreateHtml_Kensaku()
		End If
		
		'明細作成
		Call asCreateHtml_Table()
	Else
		'【2：帳票表示】
		Call asCreateHtml_Pdf()
	End If
	
End Sub


Sub asErrEnd()
'************************************************************************
'*  関数名      : Sub asErrEnd()
'*  機能概要    : エラー時の後処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 佐藤
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	Call csOutputLogDebug("asErrEnd(meisai_ajax_search.asp)", "apintResult=" & apintResult, apblnConst_DebugMode)
On Error Resume Next
	
	Call cfCloseDatabase
	
	Select Case apintResult
	Case SQL_NG 'エラー発生
		Response.Clear()
		Response.Write("err")
		Response.End
	Case SQL_DATA_NONE,SQL_DATA_DEL  '検索結果無し
		Response.Clear()
		Response.Write("data_none")
		Response.End
	End Select
	
End Sub



'******
'*----- メイン処理用サブルーチン
'******

Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名      : Function afSetOutputKigyoTenpo()
'*  機能概要    : 出力対象企業/店舗の設定
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xSelectListCnt
	Dim xSelectListTbl()
	Dim xIndex
	Dim xIdx
	
    afSetOutputKigyoTenpo = False
	Set xParameterList = New ParameterList
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT WK_選択店舗.企業CD"
	xSql = xSql & "     , WK_選択店舗.店舗CD"
	xSql = xSql & "     , M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  INNER JOIN M_店舗 ON M_企業.企業CD = M_店舗.企業CD "
	'店舗絞り込みSQL
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, aplngSelKigyo, apstrSelTenpo, xParameterList)
	xSql = xSql & " ) WK_選択店舗 "
	xSql = xSql & "ON "
	xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & " GROUP BY WK_選択店舗.企業CD,WK_選択店舗.店舗CD,M_企業.決算月, M_企業.決算日, M_企業.年度ﾌﾗｸﾞ, M_企業.月度ﾌﾗｸﾞ "
	xSql = xSql & " ORDER BY WK_選択店舗.企業CD"
	
	
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xSelectListCnt, xSelectListTbl, "afSetOutputKigyoTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
	
	If (apintResult = SQL_SUCCESS) Then
		'取得データを企業別に分類しながら配列にセット
		apintKigyoCdLoopCnt = 0
		Redim aparrKigyoLoopDataTbl_Flg(xSelectListCnt - 1, 3)
		For xIdx = 0 To (xSelectListCnt - 1)
			If xIdx = 0 Then
				'初回時、データセット
				ReDim aparrKigyoLoopDataTbl(0)
				ReDim aparrTenpoLoopDataTbl(0)
				
				
				apintKigyoCdLoopCnt = 1
				aparrKigyoLoopDataTbl(0) = Trim(CStr(xSelectListTbl(0, 0)))
				aparrTenpoLoopDataTbl(0) = Trim(CStr(xSelectListTbl(1, 0)))
				
				aparrKigyoLoopDataTbl_Flg(0,0) = Trim(CStr(xSelectListTbl(2, 0))) '決算月
				aparrKigyoLoopDataTbl_Flg(0,1) = Trim(CStr(xSelectListTbl(3, 0))) '決算日
				aparrKigyoLoopDataTbl_Flg(0,2) = Trim(CStr(xSelectListTbl(4, 0))) '年度ﾌﾗｸﾞ
				aparrKigyoLoopDataTbl_Flg(0,3) = Trim(CStr(xSelectListTbl(5, 0))) '月度ﾌﾗｸﾞ
				
			Else
				'２回目以降、企業ブレイクを監視
				If Trim(CStr(xSelectListTbl(0, xIdx - 1))) <> Trim(CStr(xSelectListTbl(0, xIdx))) Then
					'企業か業態のブレイク時、新たな配列を確保
					ReDim Preserve aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)
					ReDim Preserve aparrTenpoLoopDataTbl(apintKigyoCdLoopCnt)
					
					aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(xSelectListTbl(0, xIdx)))
					aparrTenpoLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(xSelectListTbl(1, xIdx)))
					
					aparrKigyoLoopDataTbl_Flg(apintKigyoCdLoopCnt,0) = Trim(CStr(xSelectListTbl(2, xIdx)))
					aparrKigyoLoopDataTbl_Flg(apintKigyoCdLoopCnt,1) = Trim(CStr(xSelectListTbl(3, xIdx)))
					aparrKigyoLoopDataTbl_Flg(apintKigyoCdLoopCnt,2) = Trim(CStr(xSelectListTbl(4, xIdx)))
					aparrKigyoLoopDataTbl_Flg(apintKigyoCdLoopCnt,3) = Trim(CStr(xSelectListTbl(5, xIdx)))
					
					apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
				Else
					'同一企業の場合、店舗CDを追加
					aparrTenpoLoopDataTbl(apintKigyoCdLoopCnt - 1) = aparrTenpoLoopDataTbl(apintKigyoCdLoopCnt - 1) & "," & Trim(CStr(xSelectListTbl(1, xIdx)))
				End If
			End If
		Next
		afSetOutputKigyoTenpo = True
	End If
	
End Function


Function afGetZaikoCtlM(pKigyoCd)
'************************************************************************
'*  関数名      : Function afGetZaikoCtlM
'*  機能概要    : 在庫コントロールマスタからデータを取得する
'*  引数        : pKigyoCd:企業コード
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xSelectListCnt
Dim xSelectList()

Dim xParameterList

	afGetZaikoCtlM = False
	
	'SQL作成
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 単価単位使用区分"
	xSql = xSql & ",経費科目在庫計上区分"
	xSql = xSql & ",単価計算区分"
	xSql = xSql & ",締年月"
	xSql = xSql & ",単価計算区分_半製品"
	xSql = xSql & " FROM M_在庫ｺﾝﾄﾛｰﾙ "
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(pKigyoCd, 8, 0)
	
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xSelectListCnt, xSelectList, "afGetZaikoCtlM(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
	If (apintResult = SQL_SUCCESS) Then
		apintTankaTani				= Cint(xSelectList(0,0))	'単価単位使用区分(1:使用、2:使用(棚卸単位優先))
		apintKeihiKbn				= Cint(xSelectList(1,0))	'経費科目在庫計上区分(0:計上しない、1:計上する)
		apintTankaCalcKbn			= Cint(xSelectList(2,0))	'単価計算区分(0:最終仕入単価、1:月別総平均単価)
		apstrShimeYM				= CStr(xSelectList(3,0))	'締年月
		apintTankaCalcKbn_Hanseihin	= Cint(xSelectList(4,0))	'単価計算区分_半製品(1:食材の設定に準拠する、2:マスタ単価)
		afGetZaikoCtlM = True
	End If
	
End Function


Function afMakeWk_Meisai(ByVal pKigyoCd, ByVal pTenpoCd, ByVal vstrKessanD, ByVal vintGetudoFlg, ByVal vintTankaCalcKbn, ByVal vstrHanseihinKbn)
'************************************************************************
'*  関数名      : Function afMakeWk_Meisai()
'*  機能概要    : ワークテーブル作成
'*  引数        : ByVal pKigyoCd:企業コード
'*              : ByVal pTenpoCd:店舗コード
'*              : ByVal vstrKessanD:決算日
'*              : ByVal vintGetudoFlg:月度フラグ
'*              : ByVal vintTankaCalcKbn:単価計算区分
'*              : ByVal vstrHanseihinKbn:半製品区分
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'************************************************************************
Dim xZenTanaYM		'前回棚卸日の年月
Dim xKonTanaYM		'今回棚卸日の年月
Dim xZenTanaZenYM	'前回棚卸日の年月の前月
Dim xKonTanaZenYM	'今回棚卸日の年月の前月
Dim xSql
Dim xParameterList
Dim xRcdCount
Dim xTmpArray
Dim xTmpSql
Dim xIdx
Dim xSql_MstTanka
Dim xSql_TogetsuTanka
Dim xSql_YokugetsuTanka
Dim xSql_MstTanka_Chk
Dim xSql_TogetsuTanka_Chk
Dim xSql_YokugetsuTanka_Chk
'共通SQL関数用
Dim xObjArgument

    
	afMakeWk_Meisai = false
	
	'前回棚卸日・今回棚卸日およびこれらの前月の年月
	Call csGetGetudo(apstrZenTanaDate, vstrKessanD, vintGetudoFlg, xZenTanaYM)
	Call csGetGetudo(apstrKonTanaDate, vstrKessanD, vintGetudoFlg, xKonTanaYM)
	xZenTanaZenYM = Left(cfFormatDateYMD(DateAdd("m", -1, xZenTanaYM & "/01")), 7)
	xKonTanaZenYM = Left(cfFormatDateYMD(DateAdd("m", -1, xKonTanaYM & "/01")), 7)
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "INSERT INTO SVG_棚卸分析比較表 "
	xSql = xSql & "(AspitID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業CDL"
	xSql = xSql & ",企業名称L"
	xSql = xSql & ",企業名称R"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",対象期間"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",前回棚卸日"
	xSql = xSql & ",今回棚卸日"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",中分類CD"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",部門名称"
	xSql = xSql & ",大分類名称"
	xSql = xSql & ",中分類名称"
	xSql = xSql & ",企業食材名称"
	xSql = xSql & ",前回単価"
	xSql = xSql & ",前回棚卸金額"
	xSql = xSql & ",今回単価"
	xSql = xSql & ",今回棚卸金額"
	xSql = xSql & ",単位名称"
	xSql = xSql & ",前回棚卸数"
	xSql = xSql & ",対象期間入荷"
	xSql = xSql & ",対象期間入荷金額"
	xSql = xSql & ",今回棚卸数"
	xSql = xSql & ",実際使用量"
	xSql = xSql & ",実際使用金額"
	xSql = xSql & ",回転数"
	xSql = xSql & ",実績"
	xSql = xSql & ",中分類計フラグ"
	xSql = xSql & ",大分類計フラグ"
	xSql = xSql & ",合計フラグ"
	xSql = xSql & ",在庫締表示"
	xSql = xSql & ",前回棚卸未入力"
	xSql = xSql & ",今回棚卸未入力"
	
	'◆ログイン企業がアメイズ and 単価計算区分＝月別総平均単価の場合
    If (aplngLogonKigyoCd = P_CON_KIGYOCD_AMAZE) and (vintTankaCalcKbn <> 0) Then
	    xSql = xSql & ",前回単価マスタ単価フラグ"
	    xSql = xSql & ",今回単価マスタ単価フラグ"
	End If
	
	
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS AspitID"
	Call xParameterList.AddVarchar(apstrAspitID, 60)
	xSql = xSql & ",? AS 作成日時"
	Call xParameterList.AddVarchar(apstrSysDate, 19)
	xSql = xSql & ",BASE_TABLE.企業CD"
	xSql = xSql & ",BASE_TABLE.企業CDL"
	xSql = xSql & ",BASE_TABLE.企業名称L"
	xSql = xSql & ",BASE_TABLE.企業名称R"
	xSql = xSql & ",BASE_TABLE.店舗名称"
	xSql = xSql & ",? AS 対象期間"
	Call xParameterList.AddVarchar(apstrTaishoKikan, 55)
	xSql = xSql & ",BASE_TABLE.店舗CD"
	xSql = xSql & ",BASE_TABLE.部門CD"
	xSql = xSql & ",? AS 前回棚卸日"
	Call xParameterList.AddVarchar(apstrZenTanaDate, 10)
	xSql = xSql & ",? AS 今回棚卸日"
	Call xParameterList.AddVarchar(apstrKonTanaDate, 10)
	xSql = xSql & ",BASE_TABLE.大分類CD"
	xSql = xSql & ",BASE_TABLE.中分類CD"
	xSql = xSql & ",BASE_TABLE.企業食材CD"
	xSql = xSql & ",BASE_TABLE.部門名称"
	xSql = xSql & ",BASE_TABLE.大分類名称"
	xSql = xSql & ",BASE_TABLE.中分類名称"
	xSql = xSql & ",BASE_TABLE.企業食材名称"
	xSql = xSql & ",BASE_TABLE.前回単価"
	xSql = xSql & ",ROUND(BASE_TABLE.前回単価 * BASE_TABLE.前回棚卸数, 0) AS 前回棚卸金額"
	xSql = xSql & ",BASE_TABLE.今回単価"
	xSql = xSql & ",ROUND(BASE_TABLE.今回単価 * BASE_TABLE.今回棚卸数, 0) AS 今回棚卸金額"
	xSql = xSql & ",BASE_TABLE.単位名称"
	xSql = xSql & ",BASE_TABLE.前回棚卸数"
	xSql = xSql & ",BASE_TABLE.対象期間入荷"
	xSql = xSql & ",BASE_TABLE.対象期間入荷金額"
	xSql = xSql & ",BASE_TABLE.今回棚卸数"
	xSql = xSql & ",BASE_TABLE.実際使用量"
	xSql = xSql & ",ROUND(BASE_TABLE.前回単価 * BASE_TABLE.前回棚卸数, 0) + BASE_TABLE.対象期間入荷金額 - ROUND(BASE_TABLE.今回単価 * BASE_TABLE.今回棚卸数, 0) AS 実際使用金額"
	xSql = xSql & ",BASE_TABLE.回転数"
	xSql = xSql & ",CASE WHEN BASE_TABLE.実際使用量 < 0 THEN '？' WHEN BASE_TABLE.今回棚卸未入力 = 1 THEN '未' ELSE '' END AS 実績"
	xSql = xSql & ",0 AS 中分類計フラグ"
	xSql = xSql & ",0 AS 大分類計フラグ"
	xSql = xSql & ",0 AS 合計フラグ"
	xSql = xSql & ",? 在庫締表示"
	Call xParameterList.AddVarchar(cfIIf(apblnIsShimeZumi, "在庫締済", "在庫締前"), 8)
	xSql = xSql & ",BASE_TABLE.前回棚卸未入力"
	xSql = xSql & ",BASE_TABLE.今回棚卸未入力"

    '◆ログイン企業がアメイズ and 単価計算区分＝月別総平均単価の場合
    If (aplngLogonKigyoCd = P_CON_KIGYOCD_AMAZE) and (vintTankaCalcKbn <> 0) Then
	    xSql = xSql & ",BASE_TABLE.前回単価マスタ単価フラグ"
	    xSql = xSql & ",BASE_TABLE.今回単価マスタ単価フラグ"
    End If
	
	
	xSql = xSql & " FROM ("
	
	'○SELECT句
	xSql = xSql & "SELECT"
	xSql = xSql & " GZ.企業CD"
	xSql = xSql & ",GZ.店舗CD"
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & ",GZ.部門CD"
		xSql = xSql & ",ISNULL(MB.部門名称,'未設定') AS 部門名称"
	Else
		xSql = xSql & ",0 AS 部門CD"
		xSql = xSql & ",'' AS 部門名称"
	End If
	If apblnOutputDaiBunrui Then	'大分類計を出力
		xSql = xSql & ",MK.大分類CD"
		xSql = xSql & ",MD.大分類名称 AS 大分類名称"
	Else
		xSql = xSql & ",0 AS 大分類CD"
		xSql = xSql & ", '' AS 大分類名称"
	End If
	If apblnOutputChuBunrui Then	'中分類計を出力
		xSql = xSql & ",MK.中分類CD"
		xSql = xSql & ",MC.中分類名称 AS 中分類名称"
	Else
		xSql = xSql & ",0 AS 中分類CD"
		xSql = xSql & ",'' AS 中分類名称"
	End If
	xSql = xSql & ",GZ.企業食材CD"
	xSql = xSql & ",CONVERT(VARCHAR(50), MK.企業食材名称 + CASE WHEN MG.規格 IS NULL OR MG.規格 = '' THEN '' ELSE '【' + MG.規格 + '】' END) AS 企業食材名称"
	
	'帳票用項目群
	xSql = xSql & "," & xstrItemKigyoCD_L & " AS 企業CDL"
	xSql = xSql & "," & xstrItemKigyoNM_L & " AS 企業名称L"
	xSql = xSql & "," & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & "," & xstrItemTenpoNM & " AS 店舗名称"
	
	'判別用
	xSql = xSql & ",CASE WHEN TMP_前回棚卸.棚卸数 IS NULL THEN 1 ELSE 0 END AS 前回棚卸未入力"
	xSql = xSql & ",CASE WHEN TMP_今回棚卸.棚卸数 IS NULL THEN 1 ELSE 0 END AS 今回棚卸未入力"
	
	'前回単価・今回単価（詳細設計書の補足資料参照）
	Select Case vintTankaCalcKbn
	Case 0	'単価計算区分＝最終仕入単価
		xSql = xSql & ",ROUND(CASE"
		xSql = xSql & " WHEN ? < GZ.年月"
		xSql = xSql & " THEN ISNULL(AVG(在庫履歴_前回.当月末最終仕入単価), 0)"
		xSql = xSql & " WHEN ? = GZ.年月"
		xSql = xSql & " THEN ISNULL(AVG(GZ.当月末最終仕入単価), 0)"
		xSql = xSql & " ELSE ISNULL(AVG(GZ.翌月末最終仕入単価), 0)"
		xSql = xSql & " END"
		If (apintTankaTani = 2) Then	'単価単位使用区分＝2:(棚卸単位優先)
			xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
		End If
		xSql = xSql & ",2) AS 前回単価"
		Call xParameterList.AddVarchar(xZenTanaYM, 7)	'前回棚卸日の年月
		Call xParameterList.AddVarchar(xZenTanaYM, 7)	'前回棚卸日の年月
		xSql = xSql & ",ROUND(CASE"
		xSql = xSql & " WHEN ? < GZ.年月"
		xSql = xSql & " THEN ISNULL(AVG(在庫履歴_今回.当月末最終仕入単価), 0)"
		xSql = xSql & " WHEN ? = GZ.年月"
		xSql = xSql & " THEN ISNULL(AVG(GZ.当月末最終仕入単価), 0)"
		xSql = xSql & " ELSE ISNULL(AVG(GZ.翌月末最終仕入単価), 0)"
		xSql = xSql & " END"
		If (apintTankaTani = 2) Then	'単価単位使用区分＝2:(棚卸単位優先)
			xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
		End If
		xSql = xSql & ",2) AS 今回単価"
		Call xParameterList.AddVarchar(xKonTanaYM, 7)	'今回棚卸日の年月
		Call xParameterList.AddVarchar(xKonTanaYM, 7)	'今回棚卸日の年月

		
	Case Else	'単価計算区分＝月別総平均単価
	    
	    '＜前回単価＞
        If (aplngLogonKigyoCd = P_CON_KIGYOCD_AMAZE) Then
        '◆ログイン企業がアメイズの場合
            
             '【マスタ単価取得用SQL】 
            xSql_MstTanka = ""
 	        xSql_MstTanka = xSql_MstTanka & " CASE WHEN MK.半製品区分 = 1 THEN"
	        xSql_MstTanka = xSql_MstTanka & "   MK.半製品原価"
	        xSql_MstTanka = xSql_MstTanka & " ELSE"
	        xSql_MstTanka = xSql_MstTanka & "   0"
	        xSql_MstTanka = xSql_MstTanka & " END"
	        
	        '【マスタ単価取得用SQL(マスタ単価チェック用)】 ⇒マスタ単価をあとで更新するためのフラグをセット
 	        xSql_MstTanka_Chk = xSql_MstTanka_Chk & " CASE WHEN MK.半製品区分 = 1 THEN"
	        xSql_MstTanka_Chk = xSql_MstTanka_Chk & "   0"
	        xSql_MstTanka_Chk = xSql_MstTanka_Chk & " ELSE"
	        xSql_MstTanka_Chk = xSql_MstTanka_Chk & "   1"  'マスタ単価フラグ：1をセット
	        xSql_MstTanka_Chk = xSql_MstTanka_Chk & " END"	        
 
        
            '【当月単価取得用SQL】
            xSql_TogetsuTanka = ""
	        xSql_TogetsuTanka = xSql_TogetsuTanka & " (CASE WHEN SUM(GZ.当月仕入入庫数) <= 0 THEN"
	        xSql_TogetsuTanka = xSql_TogetsuTanka & "       CASE WHEN SUM(GZ.前月末棚卸数) = 0 THEN"
	        xSql_TogetsuTanka = xSql_TogetsuTanka & xSql_MstTanka 'マスタ単価
	        xSql_TogetsuTanka = xSql_TogetsuTanka & "       ELSE"
	        xSql_TogetsuTanka = xSql_TogetsuTanka & "           ISNULL(SUM(GZ.前月末棚卸金額) / NULLIF(SUM(GZ.前月末棚卸数), 0), 0)"
	        xSql_TogetsuTanka = xSql_TogetsuTanka & "       END"
	        xSql_TogetsuTanka = xSql_TogetsuTanka & "  ELSE"
	        xSql_TogetsuTanka = xSql_TogetsuTanka & "       ISNULL(SUM(GZ.前月末棚卸金額 + GZ.当月仕入入庫金額) / NULLIF(SUM(GZ.前月末棚卸数 + GZ.当月仕入入庫数), 0), 0)"
	        xSql_TogetsuTanka = xSql_TogetsuTanka & "  END)"        

            '【当月単価取得用SQL(マスタ単価チェック用)】
	        xSql_TogetsuTanka_Chk = xSql_TogetsuTanka_Chk & " (CASE WHEN SUM(GZ.当月仕入入庫数) <= 0 THEN"
	        xSql_TogetsuTanka_Chk = xSql_TogetsuTanka_Chk & "       CASE WHEN SUM(GZ.前月末棚卸数) = 0 THEN"
	        xSql_TogetsuTanka_Chk = xSql_TogetsuTanka_Chk & xSql_MstTanka_Chk 'マスタ単価
	        xSql_TogetsuTanka_Chk = xSql_TogetsuTanka_Chk & "       ELSE"
	        xSql_TogetsuTanka_Chk = xSql_TogetsuTanka_Chk & "           0"
	        xSql_TogetsuTanka_Chk = xSql_TogetsuTanka_Chk & "       END"
	        xSql_TogetsuTanka_Chk = xSql_TogetsuTanka_Chk & "  ELSE"
	        xSql_TogetsuTanka_Chk = xSql_TogetsuTanka_Chk & "       0"
	        xSql_TogetsuTanka_Chk = xSql_TogetsuTanka_Chk & "  END)" 
        
            '【翌月以降の単価取得用SQL】
            xSql_YokugetsuTanka = ""
		    xSql_YokugetsuTanka = xSql_YokugetsuTanka & " (CASE WHEN SUM(GZ.翌月仕入入庫数) <= 0 THEN"
		    xSql_YokugetsuTanka = xSql_YokugetsuTanka & "       CASE WHEN SUM(GZ.当月末棚卸数) = 0 THEN"
		    xSql_YokugetsuTanka = xSql_YokugetsuTanka & xSql_MstTanka 'マスタ単価
		    xSql_YokugetsuTanka = xSql_YokugetsuTanka & "       ELSE"
		    xSql_YokugetsuTanka = xSql_YokugetsuTanka & xSql_TogetsuTanka '当月単価
		    xSql_YokugetsuTanka = xSql_YokugetsuTanka & "       END"
		    xSql_YokugetsuTanka = xSql_YokugetsuTanka & "  ELSE"
 		    xSql_YokugetsuTanka = xSql_YokugetsuTanka & "       (("
		    xSql_YokugetsuTanka = xSql_YokugetsuTanka & xSql_TogetsuTanka '当月単価
  		    xSql_YokugetsuTanka = xSql_YokugetsuTanka & "        * SUM(GZ.当月末棚卸数)) + SUM(GZ.翌月仕入入庫金額)) / NULLIF(SUM(GZ.当月末棚卸数 + GZ.翌月仕入入庫数),0)"
		    xSql_YokugetsuTanka = xSql_YokugetsuTanka & "  END)"
        
            '【翌月以降の単価取得用SQL(マスタ単価チェック用)】
		    xSql_YokugetsuTanka_Chk = xSql_YokugetsuTanka_Chk & " (CASE WHEN SUM(GZ.翌月仕入入庫数) <= 0 THEN"
		    xSql_YokugetsuTanka_Chk = xSql_YokugetsuTanka_Chk & "       CASE WHEN SUM(GZ.当月末棚卸数) = 0 THEN"
		    xSql_YokugetsuTanka_Chk = xSql_YokugetsuTanka_Chk & xSql_MstTanka_Chk 'マスタ単価
		    xSql_YokugetsuTanka_Chk = xSql_YokugetsuTanka_Chk & "       ELSE"
		    xSql_YokugetsuTanka_Chk = xSql_YokugetsuTanka_Chk & xSql_TogetsuTanka_Chk '当月単価
		    xSql_YokugetsuTanka_Chk = xSql_YokugetsuTanka_Chk & "       END"
		    xSql_YokugetsuTanka_Chk = xSql_YokugetsuTanka_Chk & "  ELSE"
		    xSql_YokugetsuTanka_Chk = xSql_YokugetsuTanka_Chk & xSql_TogetsuTanka_Chk '当月単価
		    xSql_YokugetsuTanka_Chk = xSql_YokugetsuTanka_Chk & "  END)"
		            
            
 		    xSql = xSql & ",ROUND("
 		    xSql = xSql & " CASE"
 		    '【締済み】
		    xSql = xSql & " WHEN ? < GZ.年月 THEN"
		    xSql = xSql & "     ISNULL(AVG(在庫履歴_前回.当月末月別総平均単価), 0)"
		    Call xParameterList.AddVarchar(xZenTanaYM, 7)	'前回棚卸日の年月
		    
		    '【当月】
		    xSql = xSql & " WHEN ? = GZ.年月 THEN"
		    Call xParameterList.AddVarchar(xZenTanaYM, 7)	'前回棚卸日の年月
		    
		    '当月単価
		    xSql = xSql & xSql_TogetsuTanka
		   
		    '【翌月以降】 
		    xSql = xSql & " ELSE "
		    xSql = xSql & xSql_YokugetsuTanka
		    xSql = xSql & " END"
		    
		    If (apintTankaTani = 2) Then	'単価単位使用区分＝2:(棚卸単位優先)
			    xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
		    End If
		    xSql = xSql & ",2) AS 前回単価"	
		    
		    '＜前回単価マスタ単価フラグ＞
 		    xSql = xSql & ",CASE"
 		    '【締済み】
		    xSql = xSql & " WHEN ? < GZ.年月 THEN"
		    xSql = xSql & "     0"
		    Call xParameterList.AddVarchar(xZenTanaYM, 7)	'前回棚卸日の年月
		    
		    '【当月】
		    xSql = xSql & " WHEN ? = GZ.年月 THEN"
		    Call xParameterList.AddVarchar(xZenTanaYM, 7)	'前回棚卸日の年月
	        xSql = xSql & xSql_TogetsuTanka_Chk
		   
		    '【翌月以降】 
		    xSql = xSql & " ELSE "
	        xSql = xSql & xSql_YokugetsuTanka_Chk
		    xSql = xSql & " END"
		    xSql = xSql & " AS 前回単価マスタ単価フラグ"			    
		    
            
	    Else
	    '◆ログイン企業がアメイズ以外の場合
		    xSql = xSql & ",ROUND(CASE"
		    xSql = xSql & " WHEN ? < GZ.年月"
		    xSql = xSql & " THEN ISNULL(AVG(在庫履歴_前回.当月末月別総平均単価), 0)"
		    xSql = xSql & " WHEN ? = GZ.年月"
		    xSql = xSql & " THEN "
		    xSql = xSql & "(CASE WHEN SUM(GZ.当月仕入入庫数) > 0"
		    xSql = xSql & " THEN ISNULL(SUM(GZ.前月末棚卸金額 + GZ.当月仕入入庫金額) / NULLIF(SUM(GZ.前月末棚卸数 + GZ.当月仕入入庫数), 0), 0)"
		    xSql = xSql & " ELSE ISNULL(AVG(在庫履歴_前回前月.当月末月別総平均単価), ISNULL(TMP_前回棚卸.棚卸金額 / NULLIF(TMP_前回棚卸.棚卸数, 0), 0))"
		    xSql = xSql & " END)"
		    xSql = xSql & " ELSE "
		    '※翌月以降パターンここから
		    xSql = xSql & "(CASE"
		    xSql = xSql & " WHEN SUM(GZ.翌月仕入入庫数) > 0 AND SUM(GZ.当月仕入入庫数) > 0"
		    xSql = xSql & " THEN ISNULL((ROUND(ISNULL(SUM(GZ.前月末棚卸金額 + GZ.当月仕入入庫金額) / NULLIF(SUM(GZ.前月末棚卸数 + GZ.当月仕入入庫数), 0), 0) * SUM(GZ.当月末棚卸数), 0) + SUM(GZ.翌月仕入入庫金額)) / NULLIF(SUM(GZ.当月末棚卸数 + GZ.翌月仕入入庫数), 0), 0)"
		    xSql = xSql & " WHEN SUM(GZ.翌月仕入入庫数) > 0 AND SUM(GZ.当月仕入入庫数) <= 0"	'※ちょっと考えにくいパターン
		    xSql = xSql & " THEN ISNULL((ROUND(ISNULL(AVG(在庫履歴_前回前月.当月末月別総平均単価), ISNULL(TMP_前回棚卸.棚卸単価, 0)) * SUM(GZ.当月末棚卸数), 0) + SUM(GZ.翌月仕入入庫金額)) / NULLIF(SUM(GZ.当月末棚卸数 + GZ.翌月仕入入庫数), 0), 0)"
		    xSql = xSql & " WHEN SUM(GZ.翌月仕入入庫数) <= 0 AND SUM(GZ.当月仕入入庫数) > 0"
		    xSql = xSql & " THEN ISNULL(SUM(GZ.前月末棚卸金額 + GZ.当月仕入入庫金額) / NULLIF(SUM(GZ.前月末棚卸数 + GZ.当月仕入入庫数), 0), 0)"
		    xSql = xSql & " ELSE ISNULL(AVG(在庫履歴_前回前月.当月末月別総平均単価), ISNULL(TMP_前回棚卸.棚卸単価, 0))"
		    xSql = xSql & " END)"
		    '※翌月以降パターンここまで
		    xSql = xSql & " END"
		    If (apintTankaTani = 2) Then	'単価単位使用区分＝2:(棚卸単位優先)
			    xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
		    End If
		    xSql = xSql & ",2) AS 前回単価"	

		    Call xParameterList.AddVarchar(xZenTanaYM, 7)	'前回棚卸日の年月
		    Call xParameterList.AddVarchar(xZenTanaYM, 7)	'前回棚卸日の年月

	    End If

		'＜今回単価＞
		If (aplngLogonKigyoCd = P_CON_KIGYOCD_AMAZE) Then
		'◆ログイン企業がアメイズの場合

		    xSql = xSql & ",ROUND("
		    xSql = xSql & " CASE"
		    '【締済み】
		    xSql = xSql & " WHEN ? < GZ.年月 THEN"
		    xSql = xSql & "      ISNULL(AVG(在庫履歴_今回.当月末月別総平均単価), 0)"
		    Call xParameterList.AddVarchar(xKonTanaYM, 7)	'今回棚卸日の年月
		    
		    '【当月】
		    xSql = xSql & " WHEN ? = GZ.年月 THEN"
		    Call xParameterList.AddVarchar(xKonTanaYM, 7)	'今回棚卸日の年月
		    
		    '当月単価
		    xSql = xSql & xSql_TogetsuTanka
		    
		    '【翌月以降】
		    xSql = xSql & " ELSE "
		    xSql = xSql & xSql_YokugetsuTanka
		    
		    xSql = xSql & " END"
		    If (apintTankaTani = 2) Then	'単価単位使用区分＝2:(棚卸単位優先)
			    xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
		    End If
		    xSql = xSql & ",2) AS 今回単価"	
		    
		    '＜今回単価マスタ単価フラグ＞
 		    xSql = xSql & ",CASE"
 		    '【締済み】
		    xSql = xSql & " WHEN ? < GZ.年月 THEN"
		    xSql = xSql & "     0"
		    Call xParameterList.AddVarchar(xKonTanaYM, 7)	'今回棚卸日の年月
		    
		    '【当月】
		    xSql = xSql & " WHEN ? = GZ.年月 THEN"
		    Call xParameterList.AddVarchar(xKonTanaYM, 7)	'今回棚卸日の年月
	        xSql = xSql & xSql_TogetsuTanka_Chk
		   
		    '【翌月以降】 
		    xSql = xSql & " ELSE "
	        xSql = xSql & xSql_YokugetsuTanka_Chk
		    xSql = xSql & " END"

		    xSql = xSql & " AS 今回単価マスタ単価フラグ"		    
		    			    
		
		Else
        '◆ログイン企業がアメイズ以外の場合
        
		    xSql = xSql & ",ROUND(CASE"
		    xSql = xSql & " WHEN ? < GZ.年月"
		    xSql = xSql & " THEN ISNULL(AVG(在庫履歴_今回.当月末月別総平均単価), 0)"
		    xSql = xSql & " WHEN ? = GZ.年月"
		    xSql = xSql & " THEN "
		    xSql = xSql & "(CASE WHEN SUM(GZ.当月仕入入庫数) > 0"
		    xSql = xSql & " THEN ISNULL(SUM(GZ.前月末棚卸金額 + GZ.当月仕入入庫金額) / NULLIF(SUM(GZ.前月末棚卸数 + GZ.当月仕入入庫数), 0), 0)"
		    xSql = xSql & " ELSE ISNULL(AVG(在庫履歴_今回前月.当月末月別総平均単価), ISNULL(TMP_今回棚卸.棚卸金額 / NULLIF(TMP_今回棚卸.棚卸数, 0), 0))"
		    xSql = xSql & " END)"
		    xSql = xSql & " ELSE "
		    '※翌月以降パターンここから
		    xSql = xSql & "(CASE"
		    xSql = xSql & " WHEN SUM(GZ.翌月仕入入庫数) > 0 AND SUM(GZ.当月仕入入庫数) > 0"
		    xSql = xSql & " THEN ISNULL((ROUND(ISNULL(SUM(GZ.前月末棚卸金額 + GZ.当月仕入入庫金額) / NULLIF(SUM(GZ.前月末棚卸数 + GZ.当月仕入入庫数), 0), 0) * SUM(GZ.当月末棚卸数), 0) + SUM(GZ.翌月仕入入庫金額)) / NULLIF(SUM(GZ.当月末棚卸数 + GZ.翌月仕入入庫数), 0), 0)"
		    xSql = xSql & " WHEN SUM(GZ.翌月仕入入庫数) > 0 AND SUM(GZ.当月仕入入庫数) <= 0"	'※ちょっと考えにくいパターン
		    xSql = xSql & " THEN ISNULL((ROUND(ISNULL(AVG(在庫履歴_今回前月.当月末月別総平均単価), ISNULL(TMP_今回棚卸.棚卸単価, 0)) * SUM(GZ.当月末棚卸数), 0) + SUM(GZ.翌月仕入入庫金額)) / NULLIF(SUM(GZ.当月末棚卸数 + GZ.翌月仕入入庫数), 0), 0)"
		    xSql = xSql & " WHEN SUM(GZ.翌月仕入入庫数) <= 0 AND SUM(GZ.当月仕入入庫数) > 0"
		    xSql = xSql & " THEN ISNULL(SUM(GZ.前月末棚卸金額 + GZ.当月仕入入庫金額) / NULLIF(SUM(GZ.前月末棚卸数 + GZ.当月仕入入庫数), 0), 0)"
		    xSql = xSql & " ELSE ISNULL(AVG(在庫履歴_今回前月.当月末月別総平均単価), ISNULL(TMP_今回棚卸.棚卸単価, ISNULL(TMP_前回棚卸.棚卸単価, 0)))"
		    xSql = xSql & " END)"
		    '※翌月以降パターンここまで
		    xSql = xSql & " END"
		    If (apintTankaTani = 2) Then	'単価単位使用区分＝2:(棚卸単位優先)
			    xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
		    End If
		    xSql = xSql & ",2) AS 今回単価"
		    Call xParameterList.AddVarchar(xKonTanaYM, 7)	'今回棚卸日の年月
		    Call xParameterList.AddVarchar(xKonTanaYM, 7)	'今回棚卸日の年月
		
		End If
		
		
	End Select
	
	If (apintTankaTani = 1) Then
		'単価単位使用区分＝1:(単価単位使用)
		'--単位
		xSql = xSql & ",ISNULL(TMP_単価単位.単位名称,TMP_半製品単位.単位名称) AS 単位名称"
		'--前回棚卸数
		xSql = xSql & ",ROUND(ISNULL(TMP_前回棚卸.棚卸数,0),2) AS 前回棚卸数"
		'--対象期間入荷
		xSql = xSql & ",ROUND("
		xSql = xSql & "ISNULL(仕入伝票.仕入数量,0)"
		xSql = xSql & "+ISNULL(TMP_振替入庫.振替数量,0)"
		xSql = xSql & "-ISNULL(TMP_振替出庫.振替数量,0)"
		If apblnChkHaiki Then
		xSql = xSql & "-ISNULL(GS.廃棄数量,0)"
		End If
		xSql = xSql & ",2) AS 対象期間入荷"
		'--対象期間入荷金額
		xSql = xSql & ",ISNULL(仕入伝票.店舗仕入金額,0)" 
		xSql = xSql & "+ISNULL(TMP_振替入庫.振替金額,0)"
		xSql = xSql & "-ISNULL(TMP_振替出庫.振替金額,0)"
		xSql = xSql & " AS 対象期間入荷金額"
		'--今回棚卸数
		xSql = xSql & ",ROUND(ISNULL(TMP_今回棚卸.棚卸数,0),2) AS 今回棚卸数"
		'--実際使用量・・・（前回棚卸数+対象期間入荷-今回棚卸数）
		xSql = xSql & ",ROUND"
		xSql = xSql & "(ISNULL(TMP_前回棚卸.棚卸数,0)"
		xSql = xSql & "+ISNULL(仕入伝票.仕入数量,0)"
		xSql = xSql & "+ISNULL(TMP_振替入庫.振替数量,0)"
		xSql = xSql & "-ISNULL(TMP_振替出庫.振替数量,0)"
		If apblnChkHaiki Then
		xSql = xSql & "-ISNULL(GS.廃棄数量,0)"
		End If
		xSql = xSql & "-ISNULL(TMP_今回棚卸.棚卸数,0)"
		xSql = xSql & ",2) AS 実際使用量 "
		'--回転数・・・（実際使用量/今回棚卸数）
		xSql = xSql & ",CASE WHEN TMP_今回棚卸.棚卸数 = 0 or TMP_今回棚卸.棚卸数 IS NULL"
		xSql = xSql & " THEN 0"
		xSql = xSql & " ELSE"
		xSql = xSql & " ROUND(ROUND"
		xSql = xSql & "(ISNULL(TMP_前回棚卸.棚卸数,0)"
		xSql = xSql & "+ISNULL(仕入伝票.仕入数量,0)"
		xSql = xSql & "+ISNULL(TMP_振替入庫.振替数量,0)"
		xSql = xSql & "-ISNULL(TMP_振替出庫.振替数量,0)"
		If apblnChkHaiki Then
		xSql = xSql & "-ISNULL(GS.廃棄数量,0)"
		End If
		xSql = xSql & "-ISNULL(TMP_今回棚卸.棚卸数,0)"
		xSql = xSql & ",2)"
		xSql = xSql & " / TMP_今回棚卸.棚卸数"
		xSql = xSql & ",2)"
		xSql = xSql & " END AS 回転数"
	Else
		'単価単位使用区分＝2:(棚卸単位優先)
		'--単位
		xSql = xSql & ",ISNULL(TMP_棚卸単位.単位名称, ISNULL(TMP_単価単位.単位名称, TMP_半製品単位.単位名称)) AS 単位名称"
		'--前回棚卸数
		xSql = xSql & ",ROUND(ISNULL(ISNULL(TMP_前回棚卸.棚卸数 * MTTH.変換倍率, TMP_前回棚卸.棚卸数), 0), 2) AS 前回棚卸数"
		'--対象期間入荷
		xSql = xSql & ",ISNULL("
		xSql = xSql & "(ISNULL(仕入伝票.仕入数量,0)"
		xSql = xSql & "+ISNULL(TMP_振替入庫.振替数量,0)"
		xSql = xSql & "-ISNULL(TMP_振替出庫.振替数量,0)"
		If apblnChkHaiki Then
		xSql = xSql & "-ISNULL(GS.廃棄数量,0) "
		End If
		xSql = xSql & ") * MTTH.変換倍率 "
		xSql = xSql & ",ISNULL(仕入伝票.仕入数量,0)"
		xSql = xSql & "+ISNULL(TMP_振替入庫.振替数量,0)"
		xSql = xSql & "-ISNULL(TMP_振替出庫.振替数量,0)"
		If apblnChkHaiki Then
		xSql = xSql & "-ISNULL(GS.廃棄数量,0)"
		End If
		xSql = xSql & ") AS 対象期間入荷"
		'--対象期間入荷金額
		xSql = xSql & ",ISNULL(仕入伝票.店舗仕入金額,0)"
		xSql = xSql & "+ISNULL(TMP_振替入庫.振替金額,0)"
		xSql = xSql & "-ISNULL(TMP_振替出庫.振替金額,0)"
		xSql = xSql & " AS 対象期間入荷金額"
		'--今回棚卸数
		xSql = xSql & ",ROUND(ISNULL(ISNULL(TMP_今回棚卸.棚卸数 * MTTH.変換倍率, TMP_今回棚卸.棚卸数),0),2) AS 今回棚卸数"
		'--実際使用量・・・（前回棚卸数+対象期間入荷-今回棚卸数）
		xSql = xSql & ",ISNULL("
		xSql = xSql & "(ISNULL(TMP_前回棚卸.棚卸数,0)"
		xSql = xSql & "+ISNULL(仕入伝票.仕入数量,0)"
		xSql = xSql & "+ISNULL(TMP_振替入庫.振替数量,0)"
		xSql = xSql & "-ISNULL(TMP_振替出庫.振替数量,0)"
		If apblnChkHaiki Then
		xSql = xSql & "-ISNULL(GS.廃棄数量,0)"
		End If
		xSql = xSql & "-ISNULL(TMP_今回棚卸.棚卸数,0)"
		xSql = xSql & ") * MTTH.変換倍率"
		xSql = xSql & ",ISNULL(TMP_前回棚卸.棚卸数,0)"
		xSql = xSql & "+ISNULL(仕入伝票.仕入数量,0)"
		xSql = xSql & "+ISNULL(TMP_振替入庫.振替数量,0)"
		xSql = xSql & "-ISNULL(TMP_振替出庫.振替数量,0)"
		If apblnChkHaiki Then
		xSql = xSql & "-ISNULL(GS.廃棄数量,0)"
		End If
		xSql = xSql & "-ISNULL(TMP_今回棚卸.棚卸数,0)"
		xSql = xSql & ") AS 実際使用量"
		'--回転数・・・（実際使用量/今回棚卸数）
		xSql = xSql & ",CASE WHEN TMP_今回棚卸.棚卸数 = 0 or TMP_今回棚卸.棚卸数 IS NULL"
		xSql = xSql & " THEN 0"
		xSql = xSql & " ELSE"
		xSql = xSql & " ROUND"
		xSql = xSql & "(ISNULL("
		xSql = xSql & "(ISNULL(TMP_前回棚卸.棚卸数,0)"
		xSql = xSql & "+ISNULL(仕入伝票.仕入数量,0)"
		xSql = xSql & "+ISNULL(TMP_振替入庫.振替数量,0)"
		xSql = xSql & "-ISNULL(TMP_振替出庫.振替数量,0)"
		If apblnChkHaiki Then
		xSql = xSql & "-ISNULL(GS.廃棄数量,0)"
		End If
		xSql = xSql & "-ISNULL(TMP_今回棚卸.棚卸数,0)"
		xSql = xSql & ") * MTTH.変換倍率"
		xSql = xSql & ",ISNULL(TMP_前回棚卸.棚卸数,0)"
		xSql = xSql & "+ISNULL(仕入伝票.仕入数量,0)"
		xSql = xSql & "+ISNULL(TMP_振替入庫.振替数量,0)"
		xSql = xSql & "-ISNULL(TMP_振替出庫.振替数量,0)"
		If apblnChkHaiki Then
		xSql = xSql & "-ISNULL(GS.廃棄数量,0)"
		End If
		xSql = xSql & "-ISNULL(TMP_今回棚卸.棚卸数,0)"
		xSql = xSql & ")"
		xSql = xSql & " / ROUND(ISNULL(ISNULL(TMP_今回棚卸.棚卸数 * MTTH.変換倍率, TMP_今回棚卸.棚卸数),0),2),2)"
		xSql = xSql & " END AS 回転数 "
	End If
	
	'○FROM句
	'【G_在庫F】
	xSql = xSql & " FROM [G_在庫F] AS GZ WITH(NOLOCK)"
	
	'【M_企業食材】
	xSql = xSql & " INNER JOIN [M_企業食材] AS MK WITH(NOLOCK)"
	xSql = xSql & " ON GZ.企業CD = MK.企業CD"
	xSql = xSql & " AND GZ.企業食材CD = MK.企業食材CD"
	
	'【M_店舗】
	xSql = xSql & " INNER JOIN M_店舗 AS MT WITH(NOLOCK)"
	xSql = xSql & " ON GZ.企業CD = MT.企業CD"
	xSql = xSql & " AND GZ.店舗CD = MT.店舗CD"
	
	'【企業LR取得用SQL】
	xSql = xSql & xstrJoinSql
	
	If apblnOutputBumon Then		'部門計を出力
		'【M_部門】
		xSql = xSql & " LEFT JOIN [M_部門] AS MB WITH(NOLOCK)"
		xSql = xSql & " ON GZ.企業CD = MB.企業CD"
		xSql = xSql & " AND GZ.店舗CD = MB.店舗CD"
		xSql = xSql & " AND GZ.部門CD = MB.部門CD"
	End If
	
	'【M_大分類】
	xSql = xSql & " LEFT JOIN [M_大分類] AS MD WITH(NOLOCK)"
	xSql = xSql & " ON GZ.企業CD   = MD.企業CD"
	xSql = xSql & " AND MK.大分類CD = MD.大分類CD"
	
	'【M_中分類】
	xSql = xSql & " LEFT JOIN [M_中分類] AS MC WITH(NOLOCK)"
	xSql = xSql & " ON GZ.企業CD   = MC.企業CD"
	xSql = xSql & " AND MK.大分類CD = MC.大分類CD"
	xSql = xSql & " AND MK.中分類CD = MC.中分類CD"
	
	If (apintKeihiKbn = 0) Then		'経費科目在庫計上区分＝0:(計上しない)
		'【M_科目】
		xSql = xSql & " LEFT JOIN [M_科目] AS MDK WITH(NOLOCK)"
		xSql = xSql & " ON MD.企業CD = MDK.企業CD"
		xSql = xSql & " AND MD.科目CD = MDK.科目CD"
	End If
	
	
	'【G_棚卸F(TMP_前回棚卸)】
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",企業食材CD"
	If apblnOutputBumon Then		'部門計を出力
        xSql = xSql & ",部門CD"
    End If
	xSql = xSql & ",AVG(ISNULL(棚卸単価,0)) AS 棚卸単価"
	xSql = xSql & ",SUM(ISNULL(棚卸数,0)) AS 棚卸数"
	xSql = xSql & ",SUM(ISNULL(棚卸金額,0)) AS 棚卸金額"
	xSql = xSql & " FROM [G_棚卸F] WITH(NOLOCK)"
	xSql = xSql & " WHERE 年月日 = ? "	'前回棚卸日
	Call xParameterList.AddVarchar(apstrZenTanaDate, 10)
	xSql = xSql & " GROUP BY"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",企業食材CD"
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & ",部門CD "
	End If
	xSql = xSql & ") AS TMP_前回棚卸"
	xSql = xSql & "  ON GZ.企業CD = TMP_前回棚卸.企業CD"
	xSql = xSql & " AND GZ.店舗CD = TMP_前回棚卸.店舗CD"
	xSql = xSql & " AND GZ.企業食材CD = TMP_前回棚卸.企業食材CD"
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & " AND GZ.部門CD = TMP_前回棚卸.部門CD "
	End If
	
	'【G_棚卸F(TMP_今回棚卸)】
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",企業食材CD"
	If apblnOutputBumon Then		'部門計を出力
        xSql = xSql & ",部門CD"
    End If
	xSql = xSql & ",AVG(ISNULL(棚卸単価,0)) AS 棚卸単価"
	xSql = xSql & ",SUM(ISNULL(棚卸数,0)) AS 棚卸数"
	xSql = xSql & ",SUM(ISNULL(棚卸金額,0)) AS 棚卸金額"
	xSql = xSql & " FROM G_棚卸F WITH(NOLOCK)"
	xSql = xSql & " WHERE 年月日 = ? "	'今回棚卸日
	Call xParameterList.AddVarchar(apstrKonTanaDate, 10)
	xSql = xSql & " GROUP BY"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",企業食材CD"
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & ",部門CD "
	End If
	xSql = xSql & ") AS TMP_今回棚卸"
	xSql = xSql & "  ON GZ.企業CD = TMP_今回棚卸.企業CD"
	xSql = xSql & " AND GZ.店舗CD = TMP_今回棚卸.店舗CD"
	xSql = xSql & " AND GZ.企業食材CD = TMP_今回棚卸.企業食材CD"
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & " AND GZ.部門CD = TMP_今回棚卸.部門CD "
	End If
	
	'【S_仕入伝票HF＆MF(仕入伝票)】
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT"
	xSql = xSql & " SH.企業CD"
	xSql = xSql & ",SH.店舗CD"
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & ",SH.部門CD"
	End If
	xSql = xSql & ",SM.企業食材CD"
	xSql = xSql & ",SUM(ISNULL(CASE WHEN SH.伝票区分 <> 1 THEN SM.仕入数量 ELSE - 1 * SM.仕入数量 END,0)) AS 仕入数量"
	xSql = xSql & ",SUM(ISNULL(CASE WHEN SH.伝票区分 <> 1 THEN SM.店舗仕入金額 ELSE - 1 * SM.店舗仕入金額 END,0)) AS 店舗仕入金額"
	xSql = xSql & " FROM S_仕入伝票HF AS SH WITH (NOLOCK)"
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & " S_仕入伝票MF AS SM WITH (NOLOCK)"
	xSql = xSql & "  ON SH.企業CD = SM.企業CD"
	xSql = xSql & " AND SH.企業伝票番号 = SM.企業伝票番号"
	If (apintKeihiKbn = 0) Then		'経費科目在庫計上区分＝0:(計上しない)
		xSql = xSql & " LEFT JOIN M_科目 AS SHK WITH (NOLOCK) "
		xSql = xSql & " ON SH.企業CD = SHK.企業CD "
		xSql = xSql & " AND  SH.科目CD = SHK.科目CD "
		xSql = xSql & " LEFT JOIN M_企業食材 WITH (NOLOCK) "
		xSql = xSql & " ON  SM.企業CD = M_企業食材.企業CD"
		xSql = xSql & " AND SM.企業食材CD = M_企業食材.企業食材CD "
		xSql = xSql & " LEFT JOIN M_大分類 WITH (NOLOCK) "
		xSql = xSql & " ON  SM.企業CD = M_大分類.企業CD "
		xSql = xSql & " AND M_企業食材.大分類CD = M_大分類.大分類CD "
		xSql = xSql & " LEFT JOIN M_科目 AS MDK WITH (NOLOCK) "
		xSql = xSql & " ON  M_大分類.企業CD = MDK.企業CD "
		xSql = xSql & " AND M_大分類.科目CD = MDK.科目CD "
	End If
	xSql = xSql & " WHERE SH.精算仕入日 BETWEEN ? AND ? "
	Call xParameterList.AddVarchar(apstrKikanFr, 10)
	Call xParameterList.AddVarchar(apstrKikanTo, 10)
	If (apintKeihiKbn = 0) Then		'経費科目在庫計上区分＝0:(計上しない)
		xSql = xSql & " AND ISNULL(SHK.経費区分,MDK.経費区分) <> 1"
	End If
	xSql = xSql & " GROUP BY "
	xSql = xSql & " SH.企業CD"
	xSql = xSql & ",SH.店舗CD"
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & ",SH.部門CD"
	End If
	xSql = xSql & ",SM.企業食材CD"
	xSql = xSql & ") AS 仕入伝票"
	xSql = xSql & "  ON GZ.企業CD = 仕入伝票.企業CD "
	xSql = xSql & " AND GZ.店舗CD = 仕入伝票.店舗CD "
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & " AND GZ.部門CD = 仕入伝票.部門CD "
	End If
	xSql = xSql & "AND  GZ.企業食材CD = 仕入伝票.企業食材CD "
	
	'【G_振替F(TMP_振替入庫)】
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT"
	xSql = xSql & " G_振替F.企業CD"
	xSql = xSql & ",G_振替F.振替先店舗CD"
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & ",G_振替F.振替先部門CD"
	End If
	xSql = xSql & ",G_振替F.企業食材CD"
	xSql = xSql & ",SUM(ISNULL(G_振替F.振替数量,0)) as 振替数量"
	xSql = xSql & ",SUM(ISNULL(G_振替F.振替金額,0)) as 振替金額"
	xSql = xSql & " FROM G_振替F "
	If (apintKeihiKbn = 0) Then		'経費科目在庫計上区分＝0:(計上しない)
		xSql = xSql & " LEFT JOIN M_科目 WITH (NOLOCK) "
		xSql = xSql & " ON  G_振替F.企業CD = M_科目.企業CD "
		xSql = xSql & " AND G_振替F.科目CD = M_科目.科目CD "
		xSql = xSql & " LEFT JOIN M_企業食材 WITH (NOLOCK) "
		xSql = xSql & " ON  G_振替F.企業CD =  M_企業食材.企業CD "
		xSql = xSql & " AND G_振替F.企業食材CD = M_企業食材.企業食材CD "
		xSql = xSql & " LEFT JOIN M_大分類 WITH (NOLOCK) "
		xSql = xSql & " ON  G_振替F.企業CD   = M_大分類.企業CD "
		xSql = xSql & " AND M_企業食材.大分類CD = M_大分類.大分類CD "
		xSql = xSql & " LEFT JOIN M_科目 AS MDK WITH (NOLOCK) "
		xSql = xSql & " ON  M_大分類.企業CD   = MDK.企業CD "
		xSql = xSql & " AND M_大分類.科目CD = MDK.科目CD "
	End If
	xSql = xSql & " WHERE 振替日 BETWEEN ? AND ? "
	Call xParameterList.AddVarchar(apstrKikanFr, 10)
	Call xParameterList.AddVarchar(apstrKikanTo, 10)
	If (apintKeihiKbn = 0) Then		'経費科目在庫計上区分＝0:(計上しない)
		xSql = xSql & "AND ISNULL(M_科目.経費区分, MDK.経費区分) <> 1 "
	End If
	xSql = xSql & " GROUP BY"
	xSql = xSql & " G_振替F.企業CD"
	xSql = xSql & ",G_振替F.振替先店舗CD"
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & ",G_振替F.振替先部門CD"
	End If
	xSql = xSql & ",G_振替F.企業食材CD"
	xSql = xSql & ") AS TMP_振替入庫 "
	xSql = xSql & " ON   GZ.企業CD = TMP_振替入庫.企業CD "
	xSql = xSql & " AND  GZ.店舗CD = TMP_振替入庫.振替先店舗CD "
	If apblnOutputBumon Then		'部門計を出力
	xSql = xSql & " AND  GZ.部門CD = TMP_振替入庫.振替先部門CD "
	End If
	xSql = xSql & " AND  GZ.企業食材CD = TMP_振替入庫.企業食材CD "
	
	'【G_振替F(TMP_振替出庫)】
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT"
	xSql = xSql & " G_振替F.企業CD"
	xSql = xSql & ",G_振替F.振替元店舗CD"
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & ",G_振替F.振替元部門CD"
	End If
	xSql = xSql & ",G_振替F.企業食材CD"
	xSql = xSql & ",SUM(ISNULL(G_振替F.振替数量,0)) as 振替数量"
	xSql = xSql & ",SUM(ISNULL(G_振替F.振替金額,0)) as 振替金額"
	xSql = xSql & " FROM G_振替F "
	If (apintKeihiKbn = 0) Then		'経費科目在庫計上区分＝0:(計上しない)
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & " M_科目 WITH (NOLOCK) "
		xSql = xSql & " ON   G_振替F.企業CD = M_科目.企業CD "
		xSql = xSql & " AND  G_振替F.科目CD = M_科目.科目CD "
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & " M_企業食材 WITH (NOLOCK) "
		xSql = xSql & " ON  G_振替F.企業CD =  M_企業食材.企業CD "
		xSql = xSql & " AND G_振替F.企業食材CD = M_企業食材.企業食材CD "
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & " M_大分類 WITH (NOLOCK) "
		xSql = xSql & " ON  G_振替F.企業CD   = M_大分類.企業CD "
		xSql = xSql & " AND M_企業食材.大分類CD = M_大分類.大分類CD "
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & " M_科目 AS MDK WITH (NOLOCK) "
		xSql = xSql & " ON  M_大分類.企業CD   = MDK.企業CD "
		xSql = xSql & " AND M_大分類.科目CD = MDK.科目CD "
		xSql = xSql & " AND ISNULL(M_科目.経費区分, MDK.経費区分) <> 1 "
	End If
	xSql = xSql & " WHERE 振替日 BETWEEN ? AND ? "
	Call xParameterList.AddVarchar(apstrKikanFr, 10)
	Call xParameterList.AddVarchar(apstrKikanTo, 10)
	If (apintKeihiKbn = 0) Then		'経費科目在庫計上区分＝0:(計上しない)
		xSql = xSql & "AND ISNULL(M_科目.経費区分, MDK.経費区分) <> 1 "
	End If
	xSql = xSql & " GROUP BY"
	xSql = xSql & " G_振替F.企業CD"
	xSql = xSql & ",G_振替F.振替元店舗CD"
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & ",G_振替F.振替元部門CD"
	End If
	xSql = xSql & ",G_振替F.企業食材CD"
	xSql = xSql & ") AS TMP_振替出庫 "
	xSql = xSql & " ON  GZ.企業CD = TMP_振替出庫.企業CD "
	xSql = xSql & " AND GZ.店舗CD = TMP_振替出庫.振替元店舗CD "
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & " AND GZ.部門CD = TMP_振替出庫.振替元部門CD "
	End If
	xSql = xSql & " AND GZ.企業食材CD = TMP_振替出庫.企業食材CD "
	
	If apblnChkHaiki Then	'入出庫数量から廃棄数量を差し引く
		'【G_食材廃棄F(GS)】
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "(SELECT"
		xSql = xSql & " 企業CD "
		xSql = xSql & ",店舗CD "
		If apblnOutputBumon Then		'部門計を出力
			xSql = xSql & ",部門CD "
		End If
		xSql = xSql & ",企業食材CD "
		xSql = xSql & ",SUM(ISNULL(廃棄数量,0)) AS 廃棄数量 "
		xSql = xSql & " FROM [G_食材廃棄F] WITH (NOLOCK) "
		xSql = xSql & " WHERE 廃棄日 BETWEEN ? AND ? "
		Call xParameterList.AddVarchar(apstrKikanFr, 10)
		Call xParameterList.AddVarchar(apstrKikanTo, 10)
		xSql = xSql & " GROUP BY "
		xSql = xSql & " 企業CD "
		xSql = xSql & ",店舗CD "
		If apblnOutputBumon Then		'部門計を出力
			xSql = xSql & ",部門CD "
		End If
		xSql = xSql & " ,企業食材CD "
		xSql = xSql & " ) AS GS "
		xSql = xSql & " ON GZ.企業CD = GS.企業CD "
		xSql = xSql & " AND GZ.店舗CD = GS.店舗CD "
		If apblnOutputBumon Then		'部門計を出力
			xSql = xSql & " AND GZ.部門CD = GS.部門CD "
		End If
		xSql = xSql & "AND GZ.企業食材CD = GS.企業食材CD "
	End If
	
	'【M_業者企業食材(MG)】
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT DISTINCT"
	xSql = xSql & " M_店舗.企業CD"
	xSql = xSql & ",M_店舗.店舗CD"
	xSql = xSql & ",M_食材企業単価一覧.企業食材CD"
	xSql = xSql & ",CASE"
	xSql = xSql & " WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.開始日"
	xSql = xSql & " WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.開始日"
	xSql = xSql & " ELSE M_食材企業単価一覧.開始日"
	xSql = xSql & " END AS 開始日"
	xSql = xSql & ",CASE"
	xSql = xSql & " WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.終了日"
	xSql = xSql & " WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.終了日"
	xSql = xSql & " ELSE M_食材企業単価一覧.終了日"
	xSql = xSql & " END AS 終了日"
	xSql = xSql & ",CASE WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.食材ID"
	xSql = xSql & " WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.食材ID"
	xSql = xSql & " ELSE M_食材企業単価一覧.食材ID"
	xSql = xSql & " END AS 食材ID"
	xSql = xSql & " FROM M_店舗 WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN M_食材企業単価一覧 WITH(NOLOCK)"
	xSql = xSql & " ON M_店舗.企業CD = M_食材企業単価一覧.企業CD"
	xSql = xSql & " LEFT JOIN M_食材地区単価一覧 WITH(NOLOCK)"
	xSql = xSql & " ON M_店舗.企業CD = M_食材地区単価一覧.企業CD"
	xSql = xSql & " AND M_店舗.地区CD = M_食材地区単価一覧.地区CD"
	xSql = xSql & " AND M_食材企業単価一覧.企業食材CD = M_食材地区単価一覧.企業食材CD"
	xSql = xSql & " LEFT JOIN M_食材店舗単価一覧 WITH(NOLOCK)"
	xSql = xSql & " ON M_店舗.企業CD = M_食材店舗単価一覧.企業CD"
	xSql = xSql & " AND M_店舗.店舗CD = M_食材店舗単価一覧.店舗CD"
	xSql = xSql & " AND M_食材企業単価一覧.企業食材CD = M_食材店舗単価一覧.企業食材CD"
	xSql = xSql & ") AS WK_食材単価"
	xSql = xSql & " ON WK_食材単価.企業CD = GZ.[企業CD]"
	xSql = xSql & " AND WK_食材単価.店舗CD = GZ.[店舗CD]"
	xSql = xSql & " AND WK_食材単価.企業食材CD = GZ.[企業食材CD]"
	xSql = xSql & " AND WK_食材単価.[開始日] <= ?"
	xSql = xSql & " AND WK_食材単価.[終了日] > ?"
	Call xParameterList.AddVarchar(apstrKonTanaDate, 10)	'今回棚卸日
	Call xParameterList.AddVarchar(apstrKonTanaDate, 10)	'今回棚卸日
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " M_業者企業食材 AS MG WITH (NOLOCK)"
	xSql = xSql & " ON MG.食材ID = WK_食材単価.食材ID"
	
	
	'【M_単位(TMP_単価単位)】
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " M_単位 AS TMP_単価単位 WITH (NOLOCK) "
	xSql = xSql & " ON MG.単価単位 = TMP_単価単位.単位CD "
	'【M_単位(TMP_半製品単位)】
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " M_単位 AS TMP_半製品単位 WITH (NOLOCK) "
	xSql = xSql & " ON MK.本部在庫単位 = TMP_半製品単位.単位CD "
	
	
	If (apintTankaTani = 2) Then		'単価単位使用区分＝2:(棚卸単位優先)
		'【M_棚卸単位変換(MTTH)】
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & " M_棚卸単位変換 AS MTTH WITH (NOLOCK)"
		xSql = xSql & " ON   GZ.企業CD = MTTH.企業CD "
		xSql = xSql & " AND  GZ.企業食材CD = MTTH.企業食材CD "
		xSql = xSql & " AND  MG.業者CD = MTTH.仕入先CD "
		xSql = xSql & " AND  MK.配送部門CD = MTTH.配送部門CD "
		xSql = xSql & " AND  MG.業者食材CD = MTTH.業者食材CD "
		'【M_単位(TMP_棚卸単位)】
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & " M_単位 AS TMP_棚卸単位 WITH (NOLOCK) "
		xSql = xSql & " ON TMP_棚卸単位.単位CD = MTTH.変換後単価単位  "
	End If
	
	'【G_在庫履歴F(在庫履歴_前回)】
	xSql = xSql & " LEFT JOIN [G_在庫履歴F] AS 在庫履歴_前回 WITH(NOLOCK)"
	xSql = xSql & " ON 在庫履歴_前回.[企業CD] = GZ.[企業CD]"
	xSql = xSql & " AND 在庫履歴_前回.[店舗CD] = GZ.[店舗CD]"
	xSql = xSql & " AND 在庫履歴_前回.[部門CD] = GZ.[部門CD]"
	xSql = xSql & " AND 在庫履歴_前回.[企業食材CD] = GZ.[企業食材CD]"
	xSql = xSql & " AND 在庫履歴_前回.[年月] = ?"
	Call xParameterList.AddVarchar(xZenTanaYM, 7)	'前回棚卸日の年月
	'【G_在庫履歴F(在庫履歴_今回)】
	xSql = xSql & " LEFT JOIN [G_在庫履歴F] AS 在庫履歴_今回 WITH(NOLOCK)"
	xSql = xSql & " ON 在庫履歴_今回.[企業CD] = GZ.[企業CD]"
	xSql = xSql & " AND 在庫履歴_今回.[店舗CD] = GZ.[店舗CD]"
	xSql = xSql & " AND 在庫履歴_今回.[部門CD] = GZ.[部門CD]"
	xSql = xSql & " AND 在庫履歴_今回.[企業食材CD] = GZ.[企業食材CD]"
	xSql = xSql & " AND 在庫履歴_今回.[年月] = ?"
	Call xParameterList.AddVarchar(xKonTanaYM, 7)	'今回棚卸日の年月
	If vintTankaCalcKbn <> 0 Then	'単価計算区分＝月別総平均単価
		'【G_在庫履歴F(在庫履歴_前回前月)】
		xSql = xSql & " LEFT JOIN [G_在庫履歴F] AS 在庫履歴_前回前月 WITH(NOLOCK)"
		xSql = xSql & " ON 在庫履歴_前回前月.[企業CD] = GZ.[企業CD]"
		xSql = xSql & " AND 在庫履歴_前回前月.[店舗CD] = GZ.[店舗CD]"
		xSql = xSql & " AND 在庫履歴_前回前月.[部門CD] = GZ.[部門CD]"
		xSql = xSql & " AND 在庫履歴_前回前月.[企業食材CD] = GZ.[企業食材CD]"
		xSql = xSql & " AND 在庫履歴_前回前月.[年月] = ?"
		If apblnIsShimeZumiZen Then
			'前回棚卸日が締済
			Call xParameterList.AddVarchar(xZenTanaZenYM, 7)	'前回棚卸日の年月の前月
		Else
			'前回棚卸日が締前
			Call xParameterList.AddVarchar(apstrShimeYM, 7)		'締年月
		End If
		'【G_在庫履歴F(在庫履歴_今回)】
		xSql = xSql & " LEFT JOIN [G_在庫履歴F] AS 在庫履歴_今回前月 WITH(NOLOCK)"
		xSql = xSql & " ON 在庫履歴_今回前月.[企業CD] = GZ.[企業CD]"
		xSql = xSql & " AND 在庫履歴_今回前月.[店舗CD] = GZ.[店舗CD]"
		xSql = xSql & " AND 在庫履歴_今回前月.[部門CD] = GZ.[部門CD]"
		xSql = xSql & " AND 在庫履歴_今回前月.[企業食材CD] = GZ.[企業食材CD]"
		xSql = xSql & " AND 在庫履歴_今回前月.[年月] = ?"
		If apblnIsShimeZumi Then
			'今回棚卸日が締済
			Call xParameterList.AddVarchar(xKonTanaZenYM, 7)	'今回棚卸日の年月の前月
		Else
			'今回棚卸日が締前
			Call xParameterList.AddVarchar(apstrShimeYM, 7)		'締年月
		End If
	End If
	
	
	
	'○WHERE句１
	xSql = xSql & " WHERE GZ.企業CD = ?"
	Call xParameterList.AddNumeric(pKigyoCd, 8, 0)
	
	xTmpArray = Split(pTenpoCd, ",")
	For xIdx = 0 To UBound(xTmpArray)
	    If (xIdx = 0) Then
	        xTmpSql = "?"
	    Else
	        xTmpSql = xTmpSql & ",?"
	    End If
	    Call xParameterList.AddNumeric(xTmpArray(xIdx), 4, 0)
	Next
	xSql = xSql & " AND GZ.店舗CD in (" & xTmpSql & ")"
	
	'仕入先
	IF (aplngSelShiire <> 0) Then
		xSql = xSql & " AND MG.業者CD = ? "
		Call xParameterList.AddNumeric(aplngSelShiire, 8, 0) 
	End If
	
	'食材大分類CD
	IF (aplngSelDaibunrui <> 0) Then
		xSql = xSql & " AND MK.大分類CD = ? "
		Call xParameterList.AddNumeric(aplngSelDaibunrui, 4, 0)
	End If
	
	'食材中分類CD
	IF (aplngSelChubunrui <> 0) Then
		xSql = xSql & " AND MK.中分類CD = ? "
		Call xParameterList.AddNumeric(aplngSelChubunrui, 4, 0)
	End If
	
	'食材コード
	Select Case apintRdoShokuzai
	Case 0
		'[値指定]
		IF (aplngShokuzaiCdF <> "") Then
		   xSql = xSql & " AND MK.企業食材CD = ? "
		   Call xParameterList.AddVarchar(aplngShokuzaiCdF, 13)
		End If
	Case 1 
		'[複数指定]
		IF (aplngShokuzaiCdF <> "") Then
			xTmpArray = Split(aplngShokuzaiCdF, ",")
			For xIdx = 0 To UBound(xTmpArray)
			    If (xIdx = 0) Then
			        xTmpSql = "?"
			    Else
			        xTmpSql = xTmpSql & ",?"
			    End If
			    Call xParameterList.AddVarchar(xTmpArray(xIdx), 13)
			Next
			xSql = xSql & " AND MK.企業食材CD in (" & xTmpSql & ")"
		End If
	Case 2
		'[前方一致]
		IF (aplngShokuzaiCdF <> "") Then
		   xSql = xSql & " AND MK.企業食材CD LIKE ? "
		   Call xParameterList.AddVarchar(aplngShokuzaiCdF & "%", 14)
		End If
	Case 3
		'[範囲指定]
		IF (aplngShokuzaiCdF <> "") Then
		   xSql = xSql & " AND MK.企業食材CD >= ? "
		   Call xParameterList.AddVarchar(aplngShokuzaiCdF, 13)
		End If
		IF (aplngShokuzaiCdT <> "") Then
		   xSql = xSql & " AND MK.企業食材CD <= ? "
		   Call xParameterList.AddVarchar(aplngShokuzaiCdT, 13)
		End If
	End Select
	
	'食材名称
	IF (aplngShokuzaiNm <> "") Then
		xSql = xSql & " AND MK.企業食材名称 LIKE ? "
		Call xParameterList.AddVarchar("%" & aplngShokuzaiNm & "%", 52)
	End If
	
	'半製品区分
	If vstrHanseihinKbn <> "" Then
		xSql = xSql & " AND MK.半製品区分 = " & vstrHanseihinKbn
	End If
	
	'○GROUP BY句
    xSql = xSql & " GROUP BY"
	xSql = xSql & " GZ.企業CD"
	xSql = xSql & ",GZ.店舗CD"
	If (xstrItemKigyoDisp_R <> "NULL") Then
		xSql = xSql & ",WK_企業_R.企業CD,WK_企業_R.企業略称,WK_企業_R.企業名称"
	End If
	If apblnOutputBumon Then		'部門計を出力
		xSql = xSql & ",GZ.部門CD"
		xSql = xSql & ",MB.部門名称"
	End If
	If apblnOutputDaiBunrui Then	'大分類計を出力
		xSql = xSql & ",MK.大分類CD"
		xSql = xSql & ",MD.大分類名称"
	End If
	If apblnOutputChuBunrui Then	'中分類計を出力
		xSql = xSql & ",MK.中分類CD"
		xSql = xSql & ",MC.中分類名称"
	End If
	xSql = xSql & ",GZ.企業食材CD"
	xSql = xSql & ",MK.企業食材名称"
	xSql = xSql & ",MG.規格"
	IF (xstrItemKigyoCD_L <> "NULL") Then
		xSql = xSql & "," & xstrItemKigyoCD_L
	End If
	IF (xstrItemKigyoCD_L <> "NULL") Then
		xSql = xSql & "," & xstrItemKigyoNM_L
	End If
	xSql = xSql & "," & xstrItemTenpoNM
	xSql = xSql & ",GZ.年月"
	xSql = xSql & ",TMP_前回棚卸.棚卸単価"
	xSql = xSql & ",TMP_今回棚卸.棚卸単価"
	xSql = xSql & ",TMP_前回棚卸.棚卸数"
	xSql = xSql & ",TMP_前回棚卸.棚卸金額"
	xSql = xSql & ",TMP_今回棚卸.棚卸数"
	xSql = xSql & ",TMP_今回棚卸.棚卸金額"
	xSql = xSql & ",TMP_単価単位.単位名称"
	xSql = xSql & ",TMP_半製品単位.単位名称"
	xSql = xSql & ",TMP_振替入庫.振替数量"
	xSql = xSql & ",TMP_振替出庫.振替数量"
	xSql = xSql & ",TMP_振替入庫.振替金額"
	xSql = xSql & ",TMP_振替出庫.振替金額"
	xSql = xSql & ",仕入伝票.仕入数量"
	xSql = xSql & ",仕入伝票.店舗仕入金額"
	If apblnChkHaiki Then
		xSql = xSql & ",GS.廃棄数量"
	End If
	If (apintTankaTani = 2) Then		'単価単位使用区分＝2:(棚卸単位優先)
		xSql = xSql & ",MTTH.変換倍率"
		xSql = xSql & ",TMP_棚卸単位.単位名称"
	End If
	
	'◆ログイン企業がアメイズ and 単価計算区分＝月別総平均単価の場合
    If (aplngLogonKigyoCd = P_CON_KIGYOCD_AMAZE) and (vintTankaCalcKbn <> 0) Then
 		xSql = xSql & ",MK.半製品区分"
 		xSql = xSql & ",MK.半製品原価"
    End If
	
	xSql = xSql & ") AS BASE_TABLE"
	
	
	'○WHERE句２
	xSql = xSql & " WHERE (BASE_TABLE.前回棚卸数 <> 0 OR BASE_TABLE.今回棚卸数 <> 0 OR BASE_TABLE.実際使用量 <> 0)"
	If apblnShowOnlyNotInput Then		'今回棚卸未入力の食材のみ表示
		xSql = xSql & " AND BASE_TABLE.今回棚卸未入力 = 1"
	End If
	If apblnShowOnlyNumMinus Then		'使用数量がマイナスの食材のみ表示
		xSql = xSql & " AND BASE_TABLE.実際使用量 < 0"
	End If
	If apblnShowOnlyDiffTanka Then		'前回単価と今回単価の差が？？％より大きい食材のみ表示
		'ABS(前回単価 - 今回単価) > 前回単価 * apintDiffRate / 100
		xSql = xSql & " AND ABS(BASE_TABLE.前回単価 - BASE_TABLE.今回単価) > BASE_TABLE.前回単価 * ? / 100"
		Call xParameterList.AddInteger(apintDiffRate)	'指定％
	End If
	
	
	'INSERT実行
	If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afMakeWk_Meisai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		Set xParameterList = Nothing
		apintResult = SQL_NG
		Exit Function
	End If
	
	'食材⇒半製品の順にデータ登録する場合、食材登録時はここまでで一旦終了し、半製品の登録時に以降の処理を実施
	If vstrHanseihinKbn = "0" Then
		afMakeWk_Meisai = True
		Exit Function
	End If
	
	'◆ログイン企業がアメイズ and 単価計算区分＝月別総平均単価の場合
	If (aplngLogonKigyoCd = P_CON_KIGYOCD_AMAZE) And (vintTankaCalcKbn <> 0) Then
	 
        '共通SQL関数用オブジェクト生成
        Set xObjArgument = New Argument_TenpoShiyoShokuzai	 
	    xObjArgument.Select_BaikaItem = True
	    
	    xParameterList.Clear
	    
	    '今回単価・今回棚卸金額をマスタ単価で再計算して更新
	    xSql = ""
	    xSql = xSql & "UPDATE [SVG_棚卸分析比較表] SET "
	    xSql = xSql & " [今回単価] = ROUND(ISNULL(TEMP_今回棚卸日マスタ単価.店舗売価,0),2) "
	    xSql = xSql & ",[今回棚卸金額] = ROUND(ISNULL(TEMP_今回棚卸日マスタ単価.店舗売価,0) * ISNULL(SVG_棚卸分析比較表.今回棚卸数,0),0)"

	    xSql = xSql & " FROM [SVG_棚卸分析比較表] "

	    xSql = xSql & " LEFT JOIN ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS TEMP_今回棚卸日マスタ単価"
	    xSql = xSql & " ON  TEMP_今回棚卸日マスタ単価.企業CD = SVG_棚卸分析比較表.[企業CD] "
	    xSql = xSql & " AND TEMP_今回棚卸日マスタ単価.店舗CD = SVG_棚卸分析比較表.[店舗CD]  "
	    xSql = xSql & " AND TEMP_今回棚卸日マスタ単価.企業食材CD = SVG_棚卸分析比較表.[企業食材CD] " 
	    
	    '翌月以降の場合は前月度の月度終了日でマスタ単価を取得する
	    if (xKonTanaYM <= Left(cfFormatDateYMD(DateAdd("m", 1, apstrShimeYM & "/01")), 7)) then
	        xSql = xSql & " AND TEMP_今回棚卸日マスタ単価.[開始日] <= SVG_棚卸分析比較表.[今回棚卸日] "   
	        xSql = xSql & " AND TEMP_今回棚卸日マスタ単価.[終了日] > SVG_棚卸分析比較表.[今回棚卸日] "   
	    Else
	        xSql = xSql & " AND TEMP_今回棚卸日マスタ単価.[開始日] <= ? "   
	        xSql = xSql & " AND TEMP_今回棚卸日マスタ単価.[終了日] > ? "   
	        Call xParameterList.AddVarchar(apstrZaikoShimeYM_next_end, 10)
	        Call xParameterList.AddVarchar(apstrZaikoShimeYM_next_end, 10)
	    End If
	    
	    xSql = xSql & " WHERE [AspitID] = ?"
	    xSql = xSql & " AND [作成日時] = ?"
	    xSql = xSql & " AND SVG_棚卸分析比較表.[企業CD] = ?"
	    xSql = xSql & " AND SVG_棚卸分析比較表.[今回単価マスタ単価フラグ] = 1"
	    Call xParameterList.AddVarchar(apstrAspitID, 60)
	    Call xParameterList.AddVarchar(apstrSysDate, 19)
	    Call xParameterList.AddNumeric(pKigyoCd, 8, 0)
	    
	    'UPDATE実行
	    If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afMakeWk_Meisai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		    'DBアクセスエラー
		    Set xParameterList = Nothing
		    apintResult = SQL_NG
		    Exit Function
	    End If
	    
	    xParameterList.Clear
	    
	    '前回単価・前回棚卸金額をマスタ単価で再計算して更新
	    xSql = ""
	    xSql = xSql & "UPDATE [SVG_棚卸分析比較表] SET "
	    xSql = xSql & " [前回単価] = ROUND(TEMP_前回棚卸日マスタ単価.店舗売価,2) "
	    xSql = xSql & ",[前回棚卸金額] = ROUND(ISNULL(TEMP_前回棚卸日マスタ単価.店舗売価,0) * ISNULL(SVG_棚卸分析比較表.前回棚卸数,0),0)"

	    xSql = xSql & " FROM [SVG_棚卸分析比較表] "

	    xSql = xSql & " LEFT JOIN ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS TEMP_前回棚卸日マスタ単価"
	    xSql = xSql & " ON  TEMP_前回棚卸日マスタ単価.企業CD = SVG_棚卸分析比較表.[企業CD] "
	    xSql = xSql & " AND TEMP_前回棚卸日マスタ単価.店舗CD = SVG_棚卸分析比較表.[店舗CD]  "
	    xSql = xSql & " AND TEMP_前回棚卸日マスタ単価.企業食材CD = SVG_棚卸分析比較表.[企業食材CD] "   
	    
	    '翌月以降の場合は前月度の月度終了日でマスタ単価を取得する
	    if (xZenTanaYM <= Left(cfFormatDateYMD(DateAdd("m", 1, apstrShimeYM & "/01")), 7)) then
	        xSql = xSql & " AND TEMP_前回棚卸日マスタ単価.[開始日] <= SVG_棚卸分析比較表.[前回棚卸日] "   
	        xSql = xSql & " AND TEMP_前回棚卸日マスタ単価.[終了日] > SVG_棚卸分析比較表.[前回棚卸日] "   
	    Else
	        xSql = xSql & " AND TEMP_前回棚卸日マスタ単価.[開始日] <= ? "   
	        xSql = xSql & " AND TEMP_前回棚卸日マスタ単価.[終了日] > ? "  
	        Call xParameterList.AddVarchar(apstrZaikoShimeYM_next_end, 10)
	        Call xParameterList.AddVarchar(apstrZaikoShimeYM_next_end, 10)
	    End If	    
	    
	    xSql = xSql & " WHERE [AspitID] = ?"
	    xSql = xSql & " AND [作成日時] = ?"
	    xSql = xSql & " AND SVG_棚卸分析比較表.[企業CD] = ?"
	    xSql = xSql & " AND SVG_棚卸分析比較表.[前回単価マスタ単価フラグ] = 1"	    

	    Call xParameterList.AddVarchar(apstrAspitID, 60)
	    Call xParameterList.AddVarchar(apstrSysDate, 19)
	    Call xParameterList.AddNumeric(pKigyoCd, 8, 0)
	    
	    'UPDATE実行
	    If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afMakeWk_Meisai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		    'DBアクセスエラー
		    Set xParameterList = Nothing
		    apintResult = SQL_NG
		    Exit Function
	    End If
	
	    '実際使用金額を再計算して更新
	    xSql = ""
	    xSql = xSql & "UPDATE [SVG_棚卸分析比較表] SET "
	    xSql = xSql & " [実際使用金額] = ROUND(前回単価 * 前回棚卸数, 0) + 対象期間入荷金額 - ROUND(今回単価 * 今回棚卸数, 0) "
	    xSql = xSql & " WHERE [AspitID] = ?"
	    xSql = xSql & " AND [作成日時] = ?"
	    xSql = xSql & " AND SVG_棚卸分析比較表.[企業CD] = ?"
	    xSql = xSql & " AND (SVG_棚卸分析比較表.[今回単価マスタ単価フラグ] = 1 or SVG_棚卸分析比較表.[前回単価マスタ単価フラグ] = 1)"	    

	    'UPDATE実行
	    If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afMakeWk_Meisai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		    'DBアクセスエラー
		    Set xParameterList = Nothing
		    apintResult = SQL_NG
		    Exit Function
	    End If	
	
	    Set xObjArgument = Nothing
	    
	End If	
	
	
	'明細罫線フラグの更新
	xParameterList.Clear
	xSql = ""
	xSql = xSql & "UPDATE [SVG_棚卸分析比較表] SET"
	xSql = xSql & " [明細罫線フラグ] = CASE TMP.明細カウント % 3 WHEN 0 THEN 1 ELSE 0 END"
	xSql = xSql & ",[改ページキー] = TMP.改ページキー"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT"
	xSql = xSql & " [AspitID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[部門CD]"
	xSql = xSql & ",[大分類CD]"
	xSql = xSql & ",[中分類CD]"
	xSql = xSql & ",[企業食材CD]"
	If apblnOutputBumon Then		'部門計出力が有効
		xSql = xSql & ",RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) + RIGHT('0000' + CONVERT(Varchar,部門CD), 4) AS 改ページキー"
	Else
		xSql = xSql & ",RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	End If
	xSql = xSql & ",RANK() OVER "
	xSql = xSql & "(PARTITION BY"
	xSql = xSql & " [AspitID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[部門CD]"
	xSql = xSql & ",[大分類CD]"
	xSql = xSql & ",[中分類CD]"
	xSql = xSql & " ORDER BY"
	'表示順(0:食材コード(昇順), 1:使用量(金額降順), 2:回転数(降順))
	Select Case apintRdoOrder
	Case 0
		xSql = xSql & " 企業食材CD"
	Case 1
		xSql = xSql & " 実際使用金額 DESC"
		xSql = xSql & ",企業食材CD"
	Case 2
		xSql = xSql & " 回転数 DESC"
		xSql = xSql & ",企業食材CD"
	End Select
	xSql = xSql & ") AS 明細カウント"
	xSql = xSql & " FROM [SVG_棚卸分析比較表]"
	xSql = xSql & " WHERE [AspitID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [大分類計フラグ] = 0"
	xSql = xSql & " AND [中分類計フラグ] = 0"
	xSql = xSql & " AND [合計フラグ] = 0"
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[AspitID] = [SVG_棚卸分析比較表].[AspitID]"
	xSql = xSql & " AND TMP.[作成日時] = [SVG_棚卸分析比較表].[作成日時]"
	xSql = xSql & " AND TMP.[企業CD] = [SVG_棚卸分析比較表].[企業CD]"
	xSql = xSql & " AND TMP.[店舗CD] = [SVG_棚卸分析比較表].[店舗CD]"
	xSql = xSql & " AND TMP.[部門CD] = [SVG_棚卸分析比較表].[部門CD]"
	xSql = xSql & " AND TMP.[大分類CD] = [SVG_棚卸分析比較表].[大分類CD]"
	xSql = xSql & " AND TMP.[中分類CD] = [SVG_棚卸分析比較表].[中分類CD]"
	xSql = xSql & " AND TMP.[企業食材CD] = [SVG_棚卸分析比較表].[企業食材CD]"
	Call xParameterList.AddVarchar(apstrAspitID, 60)
	Call xParameterList.AddVarchar(apstrSysDate, 19)
	
	'UPDATE実行
	If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afMakeWk_Meisai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		Set xParameterList = Nothing
		apintResult = SQL_NG
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afMakeWk_Meisai = True
	
End Function


Function afMakeWk_Chubunrui()
'************************************************************************
'*  関数名      : Function afMakeWk_Chubunrui()
'*  機能概要    : 中分類計データ作成
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	afMakeWk_Chubunrui = afMakeWk_Total(True, False, False)
End Function

Function afMakeWk_Daibunrui()
'************************************************************************
'*  関数名      : Function afMakeWk_Daibunrui()
'*  機能概要    : 大分類計データ作成
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	afMakeWk_Daibunrui = afMakeWk_Total(False, True, False)
End Function


Function afMakeWk_Gokei()
'************************************************************************
'*  関数名      : Function afMakeWk_Gokei()
'*  機能概要    : 合計データ作成
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	afMakeWk_Gokei = afMakeWk_Total(False, False, True)
End Function

Function afMakeWk_Total(ByVal vblnChuBunruiKei, ByVal vblnDaiBunruiKei, ByVal vblnGokei)
'************************************************************************
'*  関数名      : Function afMakeWk_Total()
'*  機能概要    : 中分類計データ・大分類計データ・合計データ作成
'*  引数        : ByVal vblnChuBunruiKei : 中分類計フラグ
'*              : ByVal vblnDaiBunruiKei : 大分類計フラグ
'*              : ByVal vblnGokei        : 合計フラグ
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRcdCount
	
	afMakeWk_Total = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "INSERT INTO SVG_棚卸分析比較表 "
	xSql = xSql & "(AspitID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業CDL"
	xSql = xSql & ",企業名称L"
	xSql = xSql & ",企業名称R"
	xSql = xSql & ",対象期間"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",部門名称"
	xSql = xSql & ",前回棚卸日"
	xSql = xSql & ",今回棚卸日"
	xSql = xSql & ",在庫締表示"
	xSql = xSql & ",改ページキー"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",大分類名称"
	xSql = xSql & ",中分類CD"
	xSql = xSql & ",中分類名称"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",企業食材名称"
	xSql = xSql & ",前回棚卸金額"
	xSql = xSql & ",対象期間入荷金額"
	xSql = xSql & ",今回棚卸金額"
	xSql = xSql & ",実際使用金額"
	xSql = xSql & ",回転数"
	xSql = xSql & ",実績"
	xSql = xSql & ",中分類計フラグ"
	xSql = xSql & ",大分類計フラグ"
	xSql = xSql & ",合計フラグ"
	xSql = xSql & ",明細罫線フラグ"
	xSql = xSql & ") "
	
	'○SELECT句
	xSql = xSql & "SELECT"
	xSql = xSql & " AspitID "
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業CDL"
	xSql = xSql & ",企業名称L"
	xSql = xSql & ",企業名称R"
	xSql = xSql & ",対象期間"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",部門名称"
	xSql = xSql & ",前回棚卸日"
	xSql = xSql & ",今回棚卸日"
	xSql = xSql & ",在庫締表示"
	xSql = xSql & ",改ページキー"
	If vblnChuBunruiKei Or vblnDaiBunruiKei Then
		xSql = xSql & ",大分類CD"
		xSql = xSql & ",大分類名称"
	Else
		xSql = xSql & ",0 AS 大分類CD"
		xSql = xSql & ",'' AS 大分類名称"
	End If
	If vblnChuBunruiKei Then
		xSql = xSql & ",中分類CD"
		xSql = xSql & ",中分類名称"
	Else
		xSql = xSql & ",0 AS 中分類CD"
		xSql = xSql & ",'' AS 中分類名称"
	End If
	xSql = xSql & ",'' AS 企業食材CD"
	xSql = xSql & ",'' AS 企業食材名称"
	xSql = xSql & ",SUM(前回棚卸金額) AS 前回棚卸金額"
	xSql = xSql & ",SUM(対象期間入荷金額) AS 対象期間入荷金額"
	xSql = xSql & ",SUM(今回棚卸金額) AS 今回棚卸金額"
	xSql = xSql & ",SUM(実際使用金額) AS 実際使用金額"
	xSql = xSql & ",CASE WHEN SUM(今回棚卸金額) = 0"
	xSql = xSql & " THEN 0"
	xSql = xSql & " ELSE ROUND(SUM(実際使用金額) / SUM(今回棚卸金額) ,2)"
	xSql = xSql & " END AS 回転数"
	xSql = xSql & ",'' AS 実績"
	If vblnChuBunruiKei Then
		xSql = xSql & ",1 AS 中分類計フラグ"
	Else
		xSql = xSql & ",0 AS 中分類計フラグ"
	End If
	If vblnDaiBunruiKei Then
		xSql = xSql & ",1 AS 大分類計フラグ"
	Else
		xSql = xSql & ",0 AS 大分類計フラグ"
	End If
	If vblnGokei Then
		xSql = xSql & ",1 AS 合計フラグ"
	Else
		xSql = xSql & ",0 AS 合計フラグ"
	End If
	If vblnDaiBunruiKei Then
		xSql = xSql & ",1 AS 明細罫線フラグ"
	Else
		xSql = xSql & ",0 AS 明細罫線フラグ"
	End If
	
	'○FROM句
	xSql = xSql & " FROM SVG_棚卸分析比較表 WITH (NOLOCK)"
	
	'○WHERE句
	xSql = xSql & " WHERE AspitID = ?"
	xSql = xSql & " AND 作成日時 = ?"
	xSql = xSql & " AND 中分類計フラグ = 0"
	xSql = xSql & " AND 大分類計フラグ = 0"
	xSql = xSql & " AND 合計フラグ = 0"
	Call xParameterList.AddVarchar(apstrAspitID, 60)
	Call xParameterList.AddVarchar(apstrSysDate, 19)
	
	'○GROUP BY句
	xSql = xSql & " GROUP BY"
	xSql = xSql & " AspitID "
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業CDL"
	xSql = xSql & ",企業名称L"
	xSql = xSql & ",企業名称R"
	xSql = xSql & ",対象期間"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",前回棚卸日"
	xSql = xSql & ",今回棚卸日"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",部門名称"
	xSql = xSql & ",在庫締表示"
	xSql = xSql & ",改ページキー"
	If vblnChuBunruiKei Or vblnDaiBunruiKei Then
		xSql = xSql & ",大分類CD"
		xSql = xSql & ",大分類名称"
	End If
	If vblnChuBunruiKei Then
		xSql = xSql & ",中分類CD"
		xSql = xSql & ",中分類名称"
	End If
	
	'INSERT実行
	If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afMakeWk_Total(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		Set xParameterList = Nothing
		apintResult = SQL_NG
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afMakeWk_Total = True
	
End Function


Function afGetTenpoData()
'************************************************************************
'*  関数名      : Function afGetTenpoData()
'*  機能概要    : 明細の店舗セレクトボックス内容を取得する
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
Dim xSql
Dim xResult
Dim xParameterList
	
	afGetTenpoData = False
	
	'SQL作成
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",RIGHT('00000000' + CAST(企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(店舗CD AS VARCHAR), 4) AS VAL"
	xSql = xSql & " FROM SVG_棚卸分析比較表 WITH(NOLOCK)"
	xSql = xSql & " WHERE AspitID = ?"
	xSql = xSql & " AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrAspitID, 60)
	Call xParameterList.AddVarchar(apstrSysDate, 19)
	xSql = xSql & " GROUP BY"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " CASE WHEN 企業CD = ? THEN 0 ELSE 企業CD END"
	xSql = xSql & ",店舗CD"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, apintTenpoCnt, apstrSelTenpoData, "afGetTenpoData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		If apstrSelectTenpoCd = "" Then
			'初回起動時の場合、検索対象の店舗CDを設定
			apstrSelectTenpoCd = cfTryCStr(apstrSelTenpoData(3, 0))
		End If
		afGetTenpoData = True
	End Select
	Set xParameterList = Nothing
	
End Function


Function afGetBumonData()
'************************************************************************
'*  関数名      : Function afGetBumonData()
'*  機能概要    : 明細の部門セレクトボックス内容を取得する
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xResult
Dim xParameterList
	
	afGetBumonData = False
	
	'SQL作成
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 部門CD"
	xSql = xSql & ",ISNULL(部門名称,'未設定') AS 部門名称"
	xSql = xSql & " FROM SVG_棚卸分析比較表 WITH(NOLOCK)"
	xSql = xSql & " WHERE AspitID = ?"
	xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4)) = ?"
	Call xParameterList.AddVarchar(apstrAspitID, 60)
	Call xParameterList.AddVarchar(apstrSysDate, 19)
	Call xParameterList.AddVarchar(apstrSelectTenpoCd, 12)
	xSql = xSql & " GROUP BY 部門CD,部門名称"
	xSql = xSql & " ORDER BY 部門CD"
	
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, apintBumonCnt, apstrSelBumonData, "afGetBumonData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		If apstrSelectBumonCd = "" Then
			'初回起動時の場合、検索対象の部門CDを設定
			apstrSelectBumonCd = cfTryCStr(apstrSelBumonData(0, 0))
		End If
		afGetBumonData = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名      : Function afGetKigyoNm()
'*  機能概要    : 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数        : xKigyoCd:企業コード
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
	
	'初期化
	afGetKigyoNm = False
	
	If (xKigyoCd = "99999999") Then
		apstrDispKigyoNm = ""
		afGetKigyoNm = True
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT 企業略称 FROM M_企業 WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = ? "
	Call xParameterList.AddNumeric(xKigyoCd, 8, 0)
	
	apintResult = cfGetSearchData_Param(xSql, xParameterList, apstrDispKigyoNm, "afGetKigyoNm(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		afGetKigyoNm = True
	End Select
	Set xParameterList = Nothing
	
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList()
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : afCreateSQLから分離
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetWorkDataList = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 大分類CD"
	xSql = xSql & ",大分類名称"
	xSql = xSql & ",中分類CD"
	xSql = xSql & ",中分類名称"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",企業食材名称"
	xSql = xSql & ",単位名称"
	xSql = xSql & ",前回単価"
	xSql = xSql & ",今回単価"
	xSql = xSql & ",前回棚卸数"
	xSql = xSql & ",前回棚卸金額"
	xSql = xSql & ",対象期間入荷"
	xSql = xSql & ",対象期間入荷金額"
	xSql = xSql & ",今回棚卸数"
	xSql = xSql & ",今回棚卸金額"
	xSql = xSql & ",実際使用量"
	xSql = xSql & ",実際使用金額"
	xSql = xSql & ",回転数"
	xSql = xSql & ",実績"
	xSql = xSql & ",中分類計フラグ"
	xSql = xSql & ",大分類計フラグ"
	xSql = xSql & ",合計フラグ"
	xSql = xSql & ",対象期間"
	xSql = xSql & ",前回棚卸日"
	xSql = xSql & ",今回棚卸日"
	xSql = xSql & ",在庫締表示"
	xSql = xSql & ",前回棚卸未入力"
	xSql = xSql & ",今回棚卸未入力"
	xSql = xSql & " FROM SVG_棚卸分析比較表 WITH(NOLOCK)"
	xSql = xSql & " WHERE AspitID = ?"
	xSql = xSql & " AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrAspitID, 60)
	Call xParameterList.AddVarchar(apstrSysDate, 19)
	If apintAddJyoken = 1 Then
		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4)) = ?"
		Call xParameterList.AddVarchar(apstrSelectTenpoCd, 12)
		If apblnOutputBumon Then		'部門計を出力
			xSql = xSql & " AND 部門CD = ?"
			Call xParameterList.AddNumeric(apstrSelectBumonCd, 4, 0)
		End If
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & " CASE WHEN 企業CD = ? THEN 0 ELSE 企業CD END"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",合計フラグ"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",大分類計フラグ"
	xSql = xSql & ",中分類CD"
	xSql = xSql & ",中分類計フラグ"
	'表示順(0:食材コード(昇順), 1:使用量(金額降順), 2:回転数(降順))
	Select Case apintRdoOrder
	Case 0
		xSql = xSql & ",企業食材CD"
	Case 1
		xSql = xSql & ",実際使用金額 DESC"
		xSql = xSql & ",企業食材CD"
	Case 2
		xSql = xSql & ",回転数 DESC"
		xSql = xSql & ",企業食材CD"
	End Select
	
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, aplngMeisaiCnt, apstrMeisaiData, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		apstrTaishoKikan		= apstrMeisaiData(P_CON_COL_TAISHOKIKAN,0)			'対象期間
		apstrZenTanaDate	= apstrMeisaiData(P_CON_COL_ZENKAI_TANAOROSHIBI,0)	'前回棚卸日
		apstrKonTanaDate	= apstrMeisaiData(P_CON_COL_KONKAI_TANAOROSHIBI,0)	'今回棚卸日
		afGetWorkDataList = True
	End Select
	Set xParameterList = Nothing
	
End Function


Function afCreateReportSql()
'************************************************************************
'*  関数名      : Function afCreateReportSql()
'*  機能概要    : 帳票出力用SQLの作成
'*  引数        : 無し
'*  戻り値      : 帳票出力用SQL
'*  備考        : 旧afCreateSQL
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	Dim xSql
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM SVG_棚卸分析比較表 WITH(NOLOCK)"
	xSql = xSql & " WHERE AspitID = '" & apstrAspitID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
	If apintAddJyoken = 1 Then
		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4)) = '" & apstrSelectTenpoCd & "'"
		If apblnOutputBumon Then		'部門計を出力
			xSql = xSql & " AND 部門CD = " & apstrSelectBumonCd
		End If
	End If
	If Not(apblnOutputMeisai) Then	'食材明細出力が無効
		xSql = xSql & " AND ([大分類計フラグ] = 1 OR [中分類計フラグ] = 1 OR [合計フラグ] = 1)"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & " CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",CASE 大分類CD WHEN 0 THEN 1 ELSE 0 END"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",CASE 中分類CD WHEN 0 THEN 1 ELSE 0 END"
	xSql = xSql & ",中分類CD"
	xSql = xSql & ",CASE 企業食材CD WHEN '' THEN 1 ELSE 0 END"
	'表示順(0:食材コード(昇順), 1:使用量(金額降順), 2:回転数(降順))
	Select Case apintRdoOrder
	Case 0
		xSql = xSql & ",企業食材CD"
	Case 1
		xSql = xSql & ",実際使用金額 DESC"
		xSql = xSql & ",企業食材CD"
	Case 2
		xSql = xSql & ",回転数 DESC"
		xSql = xSql & ",企業食材CD"
	End Select
	
	afCreateReportSql = xSql
	
End Function

Sub asCreateReportPdf()
'************************************************************************
'*  関数名      : Sub asCreateReportPdf()
'*  機能概要    : 帳票出力処理
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	Dim objSvfAccessor
	Dim iWhichRpt
	
On Error Resume Next
	'帳票エンジンのオブジェクト生成
	Set objSvfAccessor = New SvfAccessor
	
	If apblnOutputMeisai Then
		objSvfAccessor.pLayoutFileName = "tgr420.xml"
	Else
		objSvfAccessor.pLayoutFileName = "tgr420_1.xml"
	End If
	
	'データ抽出SQL
	objSvfAccessor.pSql = apstrSql
	
	'出力形式(ページ,日付,時間)
	objSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'項目追加
	objSvfAccessor.AddItemAssign "出力明細", afPrintMeisaiText()
	If apblnOutputMeisai Then
		objSvfAccessor.AddItemAssign "表示順", afSortNameText()
	End If
	objSvfAccessor.AddItemAssign "部門出力", cfIIf(apblnOutputBumon, 1, 0)
	
	'帳票出力処理実行
	apstrPdfName = objSvfAccessor.Execute()
	bRunSuccess = (apstrPdfName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	'Call csOutputLogDebug("asCreateReportPdf(meisai_ajax_search.asp)", "【apstrPdfName】" & apstrPdfName, apblnConst_DebugMode)
	
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number, "asCreateReportPdf(meisai_ajax_search.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", apstrLogName)
	End If
	
	'オブジェクトの破棄
	Set objSvfAccessor = Nothing
	
End Sub




'******
'*----- 返却データ作成処理用サブルーチン
'******

Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細HTML作成(検索条件表示部)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
Dim xVisibilityButtonPrev		'「前のデータ」ボタンのvisibility値
Dim xVisibilityButtonNext		'「次のデータ」ボタンのvisibility値
Dim xDisplayButtonTable			'ボタン表示領域テーブルのdisplay値

Dim xDisplayPdfButtonAll		'PDF出力ボタンのdisplay値
Dim xDisplayPdfButtonSelect		'PDF出力ボタンのdisplay値
Dim xDisplayPdfButtonTenpo		'PDF出力ボタンのdisplay値
Dim xDisplayPdfButtonTable		'PDF出力ボタン表示領域テーブルのdisplay値

Dim xSelectIdx
Dim xVal
Dim xIdx
	
	'次へ/前へボタン表示制御
	xVisibilityButtonPrev = "hidden"
	xVisibilityButtonNext = "hidden"
	xDisplayButtonTable   = "none"
	If apintTenpoKbn = 1 Then
		'店舗セレクトボックスの現在選択されているデータ位置を取得
		For xIdx = 0 To apintTenpoCnt - 1
			xVal = cfTryCStr(apstrSelTenpoData(3, xIdx))
			If xVal = apstrSelectTenpoCd Then 
				xSelectIdx = xIdx
			End If
		Next
		'現在の選択位置が0よりも大きい場合は、「前へ」を表示
		If 0 < xSelectIdx Then
			xVisibilityButtonPrev = "visible"
		End If 
		'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		If xSelectIdx < apintTenpoCnt - 1 Then
			xVisibilityButtonNext = "visible"
		End If
		'いずれかのボタンが表示されている場合はボタン領域を表示
		If xVisibilityButtonPrev = "visible" or xVisibilityButtonNext = "visible" Then
			xDisplayButtonTable = "block"
		End If
	End If
	
	'PDF出力ボタン表示制御
	xDisplayPdfButtonAll	= "none"
	xDisplayPdfButtonSelect	= "none"
	xDisplayPdfButtonTenpo	= "none"
	xDisplayPdfButtonTable	= "none"
	If apintTenpoKbn = 1 Then
		'本部ログイン時
		If apintTenpoCnt > 0 Then
			xDisplayPdfButtonAll	= "table-cell"
			If apintTenpoCnt > 1 Then
				xDisplayPdfButtonSelect	= "table-cell"
			End If
			xDisplayPdfButtonTable	= "block"
		End If
	Else
		'店舗ログイン時
		xDisplayPdfButtonTenpo	= "block"
		xDisplayPdfButtonTable	= "block"
	End If
%>

<form name="frmMeisai">
<!-- 検索条件部作成 -->

<!-- ページ遷移用hidden -->
<input type="hidden" name="hidSelPos" value="<% = xSelectIdx%>">
  

<div id="divMeisai_jouken" style="width:<% = P_CON_MEISAI_TABLE_WIDTH %>; padding-top: 10px">
	<!-- 前へ / 次へ ボタン -->
	<table style="display:<% = xDisplayButtonTable%>">
	<tr>
		<td>
			<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button img_left" id="btnPrevData" alt="前のデータ"
			 onclick="asjBtnMovePage('0');" style="visibility:<% = xVisibilityButtonPrev%>" />
		</td>  
		<td>
			<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button img_right" id="btnNextData" alt="次のデータ"
			 onclick="asjBtnMovePage('1');" style="visibility:<% = xVisibilityButtonNext%>" />
		</td>
	</tr>
	</table>
	<!-- 検索条件表示部 -->
	<div class="divKensakuFrame">
		<table class="tbl_link">
		<colgroup>
			<col width="70px">
			<col width="5px">
			<col width="400px">
			<col width="65px">
			<col width="5px">
			<col width="*">
		</colgroup>
		<tr>
			<td>対象期間</td>
			<td>：</td>
			<td><% = apstrTaishoKikan %></td>
			<td>出力条件</td>
			<td>：</td>
			<td><% = afOutputJyokenText() %></td>
		</tr>
		<%
		If apintTenpoKbn = 1 Then
			Select Case apintFcMode
			Case G_CON_FC_MODE_SEE, G_CON_FC_MODE_SER
				'ＦＣジー・ＦＣザー…（企業名／出力明細）（店舗名）（表示順）
		%>
		<tr>
			<td><% = cfIIf(Left(apstrSelectTenpoCd, 8) = "99999999", "企業名", cfIIf(apintFcMode = G_CON_FC_MODE_SEE, "企業名(R)", "企業名(E)")) %></td>
			<td>：</td>
			<td><% = apstrDispKigyoNm%></td>
			<td>出力明細</td>
			<td>：</td>
			<td><% = afOutputMeisaiText() %></td>
		</tr>
		<tr>
			<td>店舗名</td>
			<td>：</td>
			<td>
				<select id="selTenpo_meisai" name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
					<% Call csMakeTblList(apstrSelTenpoData, apintTenpoCnt, 3, 1, apstrSelectTenpoCd) %>
				</select>
		    </td>
		</tr>
		<%
			Case G_CON_FC_MODE_NORMAL, G_CON_FC_MODE_SVR
				'通常ログイン・SVRログイン…（店舗名／出力明細）（表示順）
		%>
		<tr>
			<td>店舗名</td>
			<td>：</td>
			<td>
				<select id="selTenpo_meisai" name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
					<% Call csMakeTblList(apstrSelTenpoData, apintTenpoCnt, 3, 1, apstrSelectTenpoCd) %>
				</select>
			</td>
			<td>出力明細</td>
			<td>：</td>
			<td><% = afOutputMeisaiText() %></td>
		</tr>
		<%
			End Select
			If apblnOutputMeisai Then
		%>
		<tr>
			<td>表示順</td>
			<td>：</td>
			<td><% = afSortNameText() %></td>
		</tr>
		<%
			End If
		Else
			'店舗ログイン時…（表示順／出力明細）
		%>
		<tr>
			<td><% = cfIIf(apblnOutputMeisai, "表示順", "&nbsp;") %></td>
			<td><% = cfIIf(apblnOutputMeisai, "：", "&nbsp;") %></td>
			<td><% = cfIIf(apblnOutputMeisai, afSortNameText(), "&nbsp;") %></td>
			<td>出力明細</td>
			<td>：</td>
			<td><% = afOutputMeisaiText() %></td>
		</tr>
		<input type="hidden" id="selTenpo_meisai" name="selTenpoMeisai" value="<% = Right("00000000" & aplngLogonKigyoCd, 8) & Right("0000" & aplngTenpoCd, 4)%>">
		<%
		End If
		%>
		</table>
	</div>
	</div>
	<!-- PDF出力ﾎﾞﾀﾝ表示 -->
	<br>
	<table style="display:<% = xDisplayPdfButtonTable %>">
		<tr>
			<!-- 全データ出力 -->
			<td style="display:<% = xDisplayPdfButtonAll %>">
				<img src="<% = G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="全店舗PDF出力"
				onclick="asjOutPDFAllOnClick();" />&nbsp;
			</td>
			<!-- 選択データ出力 -->
			<td style="display:<% = xDisplayPdfButtonSelect %>">
				<img src="<% = G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnOutPDF" alt="選択店舗PDF出力"
				onclick="asjOutPDFOnClick(<% = cfIIf(apblnOutputBumon, 1, 0)%>);" />
			</td>
			<!-- データ出力 -->
			<td style="display:<% = xDisplayPdfButtonTenpo %>">
				<img src="<% = G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnOutPDFTenpo" alt="店舗PDF出力"
				onclick="asjOutPDFOnClick(<% = cfIIf(apblnOutputBumon, 1, 0)%>);" />
			</td>
		</tr>
	</table>
	<br>
	<!-- 部門セレクト -->
	<table style="width:<% = P_CON_MEISAI_TABLE_WIDTH %>;">
	<tr>
		<td width="540px" class="cell_left cell_bottom">
			<% If apblnOutputBumon Then %>
			<span style="margin-right:5px">部門名</span>
			<span style="margin-right:5px">：</span>
			<select id="selBumon_meisai" name="selBumonMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiBumonChange(this.value)">
				<% Call csMakeTblList(apstrSelBumonData, apintBumonCnt, 0, 1, apstrSelectBumonCd) %>
			</select>
			<% End If %>
		</td>
		<td width="116px" class="cell_center cell_bottom" style="background-color:transparent">
			(<% = apstrZenTanaDate %>)
		</td>
		<td width="116px">&nbsp;</td>
		<td width="116px" class="cell_center cell_bottom" style="background-color:transparent">
			(<% = apstrKonTanaDate %>)
		</td>
		<td width="*" class="cell_right cell_bottom">
			<div class="divZaikoShimeText"><% = apstrMeisaiData(P_CON_COL_ZAIKO_SHIME,0) %></div>
			？：使用量マイナス
			<br>
			未：棚卸未入力
		</td>
	</tr>
	</table>

	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidWkCreateDate" value="<% = apstrSysDate%>">
	<input type="hidden" name="hidselTenpo" value="<% = apstrSelTenpo%>">
	<input type="hidden" id="hidOutputBumon" value="<% = cfIIf(apblnOutputBumon, 1, 0) %>">
	<input type="hidden" id="hidOutputDaiBunrui" value="<% = cfIIf(apblnOutputDaiBunrui, 1, 0) %>">
	<input type="hidden" id="hidOutputChuBunrui" value="<% = cfIIf(apblnOutputChuBunrui, 1, 0) %>">
	<input type="hidden" id="hidOutputMeisai" value="<% = cfIIf(apblnOutputMeisai, 1, 0) %>">
	<input type="hidden" id="hidRdoOrder" value="<% = apintRdoOrder %>">

	<input type="hidden" name="hidselMeisaiTenpo">
	<input type="hidden" name="hidselMeisaiBumon">

</form>
<%
End sub


Sub asCreateHtml_Table()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Table()
'*  機能概要    : 明細表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'*              : Rev 13.10.11 棚卸未入力の場合、単価に未入力と表示 by 田坂
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
Dim xHeaderFlgDaiBunrui
Dim xHeaderFlgChuBunrui
Dim xCellClass
Dim xblnChuBunruiKei
Dim xblnDaiBunruiKei
Dim xblnGokei
Dim xIdx
	xHeaderFlgDaiBunrui = apblnOutputDaiBunrui
	xHeaderFlgChuBunrui = apblnOutputChuBunrui
	xCellClass = ""
%>
<!-- 明細部作成 -->
<div id="divMeisaiFrame" style="height:auto;">

<table class="tbl_radius tbl_shadow tbl_border" style="width:<% = P_CON_MEISAI_TABLE_WIDTH %>;">
<%
	'テーブルヘッダ出力
	Call asCreateHtml_Header()
	
	For xIdx = 0 To UBound(apstrMeisaiData, 2)
		xblnChuBunruiKei = CBool(apstrMeisaiData(P_CON_COL_CHUBUNRUI_FLG,xIdx))
		xblnDaiBunruiKei = CBool(apstrMeisaiData(P_CON_COL_DAIBUNRUI_FLG,xIdx))
		xblnGokei = CBool(apstrMeisaiData(P_CON_COL_GOKEI_FLG,xIdx))
		If apblnOutputMeisai Then	'食材明細出力が有効
			If apblnOutputDaiBunrui Then	'大分類計出力が有効
				If xHeaderFlgDaiBunrui And Not(xblnChuBunruiKei) And Not(xblnDaiBunruiKei) And Not(xblnGokei) Then
					'大分類計の後、明細行ならば直前に大分類ヘッダ出力
					xHeaderFlgDaiBunrui = False
					Call asCreateHtml_BunruiHeader("大分類名：" & apstrMeisaiData(P_CON_COL_DAIBUNRUI_CD,xIdx) & " " & apstrMeisaiData(P_CON_COL_DAIBUNRUI_NM,xIdx))
				End If
			End If
			If apblnOutputChuBunrui Then	'中分類計出力が有効
				If xHeaderFlgChuBunrui And Not(xblnChuBunruiKei) And Not(xblnDaiBunruiKei) And Not(xblnGokei) Then
					'中分類計の後、明細行ならば直前に中分類ヘッダ出力
					xHeaderFlgChuBunrui = False
					Call asCreateHtml_BunruiHeader("中分類名：" & apstrMeisaiData(P_CON_COL_CHUBUNRUI_CD,xIdx) & " " & apstrMeisaiData(P_CON_COL_CHUBUNRUI_NM,xIdx))
				End If
			End If
			If Not(xblnChuBunruiKei) And Not(xblnDaiBunruiKei) And Not(xblnGokei) Then
				'明細行を出力
				xCellClass = afToggleCellClass(xCellClass)
				Call asCreateHtml_TableMeisai(xCellClass, xIdx)
			End If
		End If
		If apblnOutputChuBunrui Then	'中分類計出力が有効
			If xblnChuBunruiKei Then
				xHeaderFlgChuBunrui = True
				'中分類計の集計行を作成
				If apblnOutputMeisai Then
					xCellClass = "cell_field_sum1"
				Else
					xCellClass = afToggleCellClass(xCellClass)
				End If
				Call asCreateHtml_TableTotal(True, False, False, xCellClass, xIdx)
			End If
		End If
		If apblnOutputDaiBunrui Then	'大分類計出力が有効
			If xblnDaiBunruiKei Then
				xHeaderFlgDaiBunrui = True
				'大分類計の集計行を作成
				If apblnOutputMeisai Or apblnOutputChuBunrui Then
					xCellClass = "cell_field_sum1"
				Else
					xCellClass = afToggleCellClass(xCellClass)
				End If
				Call asCreateHtml_TableTotal(False, True, False, xCellClass, xIdx)
			End If
		End If
		If xblnGokei Then
			'合計行を作成
			xCellClass = "cell_field_sum2"
			Call asCreateHtml_TableTotal(False, False, True, xCellClass, xIdx)
		End If
	Next
%>
</table>
</div>
<%
End Sub

Sub asCreateHtml_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Header() 
'*  機能概要    : 明細表示(テーブルヘッダ行)のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
%>
<colgroup>
	<col width="70px">
	<col width="250px">
	<col width="70px">
	<!-- 単価 -->
	<col width="75px">
	<col width="75px">
	<!-- 前回棚卸残 -->
	<col width="50px">
	<col width="60px">
	<!-- 対象期間入荷 -->
	<col width="50px">
	<col width="60px">
	<!-- 今回棚卸残 -->
	<col width="50px">
	<col width="60px">
	<!-- 実際使用量 -->
	<col width="50px">
	<col width="60px">
	<!-- 回転数 -->
	<col width="55px">
	<!-- 実績 -->
	<col width="14px">
</colgroup>
<tr>
	<td class="cell_header cell_center" rowspan="2">
		<% = cfIIf(apblnOutputMeisai, "食材コード", "分類コード") %>
	</td>
	<td class="cell_header cell_center" rowspan="2">
		<% = cfIIf(apblnOutputMeisai, "食材名称【規格】", "分類名称") %>
	</td>
	<td class="cell_header cell_center" rowspan="2">
		単位
	</td>
	<td class="cell_header cell_center" rowspan="2">
		前回単価
	</td>
	<td class="cell_header cell_center" rowspan="2">
		今回単価
	</td>
	<td class="cell_header cell_center" colspan="2">
		前回棚卸残
	</td>
	<td class="cell_header cell_center" colspan="2">
		対象期間入荷
	</td>
	<td class="cell_header cell_center" colspan="2">
		今回棚卸残
	</td>
	<td class="cell_header cell_center" colspan="2">
		実際使用量
	</td>
	<td class="cell_header cell_center" rowspan="2">
		回転数
	</td>
	<td class="cell_header cell_center" rowspan="2">
		<!-- 実績 -->
		&nbsp;
	</td>
</tr>
<tr>
	<td class="cell_header cell_center">
		数量
	</td>
	<td class="cell_header cell_center">
		金額
	</td>
	<td class="cell_header cell_center">
		数量
	</td>
	<td class="cell_header cell_center">
		金額
	</td>
	<td class="cell_header cell_center">
		数量
	</td>
	<td class="cell_header cell_center">
		金額
	</td>
	<td class="cell_header cell_center">
		数量
	</td>
	<td class="cell_header cell_center">
		金額
	</td>
</tr>
<%
End Sub

Sub asCreateHtml_BunruiHeader(ByVal vText)
'************************************************************************
'*  関数名      : Sub asCreateHtml_BunruiHeader() 
'*  機能概要    : 明細表示(大分類ヘッダ行・中分類ヘッダ行)のHTMLを出力する
'*  引数        : ByVal vText : ヘッダ行のテキスト
'*  備考        :
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
%>
<tr>
	<td class="cell_field cell_field_sum1 cell_left" colspan="15"><% = vText %></td>
</tr>
<%
End Sub

Sub asCreateHtml_TableMeisai(ByVal vCellClass, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableMeisai()
'*  機能概要    : 明細表示(明細行)のHTMLを出力する
'*  引数        : ByVal vCellClass : セルのクラス
'*              : ByVal vIdx       : 行INDEX
'*  備考        :
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
%>
<!-- 明細 -->
<tr>
	<!-- 企業食材CD -->
	<td class="<% = vCellClass %> cell_left">
		<% = cfHtmlEncode(apstrMeisaiData(P_CON_COL_SHOKUZAI_CD,vIdx)) %>
	</td>
	<!-- 企業食材名称 -->
	<td class="<% = vCellClass %> cell_left">
		<% = cfHtmlEncode(apstrMeisaiData(P_CON_COL_SHOKUZAI_NM,vIdx)) %>
	</td>
	<!-- 単位名称 -->
	<td class="<% = vCellClass %> cell_center">
		<% = cfHtmlEncode(apstrMeisaiData(P_CON_COL_TANI,vIdx)) %>
	</td>
	<!-- 前回単価 -->
	<td class="<% = vCellClass %> cell_right">
		<% = afFormat_Tanka(apstrMeisaiData(P_CON_COL_ZENKAI_TANKA,vIdx)) %>
	</td>
	<!-- 今回単価 -->
	<td class="<% = vCellClass %> cell_right">
		<% = afFormat_Tanka(apstrMeisaiData(P_CON_COL_KONKAI_TANKA,vIdx)) %>
	</td>
	<!-- 前回棚卸残（数量） -->
	<td class="<% = vCellClass %> cell_right">
		<% = cfIIf(apstrMeisaiData(P_CON_COL_ZENTANA_IS_BLANK,vIdx), "&nbsp;", afFormat_Suryo(apstrMeisaiData(P_CON_COL_ZENKAI_SURYO,vIdx))) %>
	</td>
	<!-- 前回棚卸残（金額） -->
	<td class="<% = vCellClass %> cell_right">
		<% = cfIIf(apstrMeisaiData(P_CON_COL_ZENTANA_IS_BLANK,vIdx), "&nbsp;", afFormat_Kingaku(apstrMeisaiData(P_CON_COL_ZENKAI_KINGAKU,vIdx))) %>
	</td>
	<!-- 対象期間入荷（数量） -->
	<td class="<% = vCellClass %> cell_right">
		<% = afFormat_Suryo(apstrMeisaiData(P_CON_COL_TAISHO_SURYO,vIdx)) %>
	</td>
	<!-- 対象期間入荷（金額） -->
	<td class="<% = vCellClass %> cell_right">
		<% = afFormat_Kingaku(apstrMeisaiData(P_CON_COL_TAISHO_KINGAKU,vIdx)) %>
	</td>
	<!-- 今回棚卸残（数量） -->
	<td class="<% = vCellClass %> cell_right">
		<% = cfIIf(apstrMeisaiData(P_CON_COL_KONTANA_IS_BLANK,vIdx), "&nbsp;", afFormat_Suryo(apstrMeisaiData(P_CON_COL_KONKAI_SURYO,vIdx))) %>
	</td>
	<!-- 今回棚卸残（金額） -->
	<td class="<% = vCellClass %> cell_right">
		<% = cfIIf(apstrMeisaiData(P_CON_COL_KONTANA_IS_BLANK,vIdx), "&nbsp;", afFormat_Kingaku(apstrMeisaiData(P_CON_COL_KONKAI_KINGAKU,vIdx))) %>
	</td>
	<!-- 実際使用量（数量） -->
	<td class="<% = vCellClass %> cell_right">
		<% = afFormat_Suryo(apstrMeisaiData(P_CON_COL_JISSAI_SURYO,vIdx)) %>
	</td>
	<!-- 実際使用量（金額） -->
	<td class="<% = vCellClass %> cell_right">
		<% = afFormat_Kingaku(apstrMeisaiData(P_CON_COL_KJISSAI_KINGAKU,vIdx)) %>
	</td>
	<!-- 回転数 -->
	<td class="<% = vCellClass %> cell_right">
		<% = FormatNumber(apstrMeisaiData(P_CON_COL_KAITENSU,vIdx),1,-1,0,-1) %>
	</td>
	<!-- 実績 -->
	<td class="<% = vCellClass %> cell_center">
		<% = cfHtmlEncode(apstrMeisaiData(P_CON_COL_JISSEKI,vIdx)) %>
	</td>
</tr>
<%
End Sub

Sub asCreateHtml_TableTotal(ByVal vblnChuBunruiKei, ByVal vblnDaiBunruiKei, ByVal vblnGokei, ByVal vCellClass, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableTotal() 
'*  機能概要    : 明細表示(集計行)のHTMLを出力する
'*  引数        : ByVal vblnChuBunruiKei : 中分類計フラグ
'*              : ByVal vblnDaiBunruiKei : 大分類計フラグ
'*              : ByVal vblnGokei        : 合計フラグ
'*              : ByVal vCellClass       : セルのクラス
'*              : ByVal vIdx             : 行INDEX
'*  備考        :
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
Dim xText
Dim xCode
Dim xName
	If vblnChuBunruiKei Then
		If apblnOutputMeisai Then
			xText = apstrMeisaiData(P_CON_COL_CHUBUNRUI_NM,vIdx) & "　計"
		Else
			xCode = apstrMeisaiData(P_CON_COL_CHUBUNRUI_CD,vIdx)
			xName = apstrMeisaiData(P_CON_COL_CHUBUNRUI_NM,vIdx)
		End If
	End If
	If vblnDaiBunruiKei Then
		If apblnOutputMeisai Then
			xText = apstrMeisaiData(P_CON_COL_DAIBUNRUI_NM,vIdx) & "　計"
		Else
			xCode = apstrMeisaiData(P_CON_COL_DAIBUNRUI_CD,vIdx)
			xName = apstrMeisaiData(P_CON_COL_DAIBUNRUI_NM,vIdx)
		End If
	End If
	If vblnGokei Then
		xText = "合計"
	End If
%>
<tr>
	<% If apblnOutputMeisai Or vblnGokei Then %>
	<td class="cell_field <% = vCellClass %> cell_left" colspan ="2">
		<% = xText %>
	</td>
	<% Else %>
	<td class="cell_field <% = vCellClass %> cell_left">
		<% = xCode %>
	</td>
	<td class="cell_field <% = vCellClass %> cell_left">
		<% = xName %>
	</td>
	<% End If %>
	<!-- 単位名称 -->
	<td class="cell_field <% = vCellClass %> cell_center">
		&nbsp;
	</td>
	<!-- 前回単価 -->
	<td class="cell_field <% = vCellClass %> cell_center">
		&nbsp;
	</td>
	<!-- 今回単価 -->
	<td class="cell_field <% = vCellClass %> cell_center">
		&nbsp;
	</td>
	<!-- 前回棚卸数 -->
	<td class="cell_field <% = vCellClass %> cell_center">
		&nbsp;
	</td>
	<!-- 前回棚卸金額 -->
	<td class="cell_field <% = vCellClass %> cell_right">
		<% = FormatNumber(apstrMeisaiData(P_CON_COL_ZENKAI_KINGAKU,vIdx),0,-1,0,-1) %>
	</td>
	<!-- 対象期間入荷 -->
	<td class="cell_field <% = vCellClass %> cell_center">
		&nbsp;
	</td>
	<!-- 対象期間入荷金額 -->
	<td class="cell_field <% = vCellClass %> cell_right">
		<% = FormatNumber(apstrMeisaiData(P_CON_COL_TAISHO_KINGAKU,vIdx),0,-1,0,-1) %>
	</td>
	<!-- 今回棚卸数 -->
	<td class="cell_field <% = vCellClass %> cell_center">
		&nbsp;
	</td>
	<!-- 今回棚卸金額 -->
	<td class="cell_field <% = vCellClass %> cell_right">
		<% = FormatNumber(apstrMeisaiData(P_CON_COL_KONKAI_KINGAKU,vIdx),0,-1,0,-1) %>
	</td>
	<!-- 実際使用量 -->
	<td class="cell_field <% = vCellClass %> cell_center">
		&nbsp;
	</td>
	<!-- 実際使用金額 -->
	<td class="cell_field <% = vCellClass %> cell_right">
		<% = FormatNumber(apstrMeisaiData(P_CON_COL_KJISSAI_KINGAKU,vIdx),0,-1,0,-1) %>
	</td>
	<!-- 回転数 -->
	<td class="cell_field <% = vCellClass %> cell_right">
		<% = FormatNumber(apstrMeisaiData(P_CON_COL_KAITENSU,vIdx),1,-1,0,-1) %>
	</td>
	<!-- 実績 -->
	<td class="cell_field <% = vCellClass %> cell_center">
		&nbsp;
	</td>
</tr>
<%
End Sub

Sub asCreateHtml_Pdf()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Pdf()
'*  機能概要    : 帳票出力HTML作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示
%>
<script language="javascript">
<!--
	var jOption
	jOption = ""
	jOption = jOption +  "width = 900"
	jOption = jOption + ",height = 600"
	jOption = jOption + ",left = 50"
	jOption = jOption + ",top = 50"
	jOption = jOption + ",menubar = no"
	jOption = jOption + ",toolbar = no"
	jOption = jOption + ",location = no"
	jOption = jOption + ",status = no"
	jOption = jOption + ",resizable = yes"
	jOption = jOption + ",scrollbars = no"
	var xPdfWin = window.open("../tgr420/pop_pdf.asp?hidPdfName=<% = apstrPdfName %>","",jOption)
//-->
</script>
<%
	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	
End Sub




'******
'*----- 名称変換等サブルーチン
'******

Function afOutputJyokenText()
'************************************************************************
'*  関数名      : Function afOutputJyokenText()
'*  機能概要    : 出力条件の名称を返却する
'*  引数        : 無し
'*  戻り値      : 出力条件の名称
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	If apblnChkHaiki Then
		afOutputJyokenText = "入出庫数量から廃棄数量を差し引く"
	Else
		afOutputJyokenText = "選択なし"
	End If
End Function

Function afOutputMeisaiText()
'************************************************************************
'*  関数名      : Function afOutputMeisaiText()
'*  機能概要    : 出力明細の名称を返却する
'*  引数        : 無し
'*  戻り値      : 出力明細の名称
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
Dim xOutputMeisaiText
Dim xTmp
	xTmp = ""
	xOutputMeisaiText = ""
	If apblnOutputBumon Then
		xOutputMeisaiText = xOutputMeisaiText & xTmp & "部門計"
		xTmp = "・"
	End If
	If apblnOutputDaiBunrui Then
		xOutputMeisaiText = xOutputMeisaiText & xTmp & "大分類計"
		xTmp = "・"
	End If
	If apblnOutputChuBunrui Then
		xOutputMeisaiText = xOutputMeisaiText & xTmp & "中分類計"
		xTmp = "・"
	End If
	If apblnOutputMeisai Then
		xOutputMeisaiText = xOutputMeisaiText & xTmp & "食材明細"
		xTmp = "・"
	End If
	afOutputMeisaiText = xOutputMeisaiText & "を出力"
End Function

Function afPrintMeisaiText()
'************************************************************************
'*  関数名      : Function afPrintMeisaiText()
'*  機能概要    : 出力明細の名称を返却する（帳票用）
'*  引数        : 無し
'*  戻り値      : 出力明細の名称
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
Dim xOutputMeisaiText
Dim xTmp
	xTmp = "（"
	xOutputMeisaiText = ""
	If apblnOutputDaiBunrui Then
		xOutputMeisaiText = xOutputMeisaiText & xTmp & "大分類計"
		xTmp = "・"
	End If
	If apblnOutputChuBunrui Then
		xOutputMeisaiText = xOutputMeisaiText & xTmp & "中分類計"
		xTmp = "・"
	End If
	If apblnOutputMeisai Then
		xOutputMeisaiText = xOutputMeisaiText & xTmp & "食材明細"
		xTmp = "・"
	End If
	afPrintMeisaiText = xOutputMeisaiText & "）"
End Function


Function afSortNameText()
'************************************************************************
'*  関数名      : Function afSortNameText()
'*  機能概要    : 表示順の名称を返却する
'*  引数        : 無し
'*  戻り値      : 表示順の名称
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	Select Case apintRdoOrder
	Case 0
		afSortNameText = "食材コード(昇順)"
	Case 1
		afSortNameText = "使用量(金額降順)"
	Case 2
		afSortNameText = "回転数(降順)"
	End Select
End Function


Function afFormat_Tanka(ByVal vValue)
'************************************************************************
'*  関数名      : Function afFormat_Tanka()
'*  機能概要    : 単価をフォーマットして返却する
'*  引数        : ByVal vValue
'*  戻り値      : フォーマット済み単価
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	afFormat_Tanka = FormatNumber(vValue, 2, -1, 0, -1)
End Function


Function afFormat_Suryo(ByVal vValue)
'************************************************************************
'*  関数名      : Function afFormat_Suryo()
'*  機能概要    : 数量をフォーマットして返却する
'*  引数        : ByVal vValue
'*  戻り値      : フォーマット済み数量
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	afFormat_Suryo = FormatNumber(vValue, 3, -1, 0, -1)
End Function


Function afFormat_Kingaku(ByVal vValue)
'************************************************************************
'*  関数名      : Function afFormat_Suryo()
'*  機能概要    : 金額をフォーマットして返却する
'*  引数        : ByVal vValue
'*  戻り値      : フォーマット済み金額
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	afFormat_Kingaku = FormatNumber(vValue, 0, -1, 0, -1)
End Function


Function afToggleCellClass(ByVal vCellClass)
'************************************************************************
'*  関数名      : Function afToggleCellClass()
'*  機能概要    : セルのクラスを返却する
'*  引数        : ByVal vCellClass : セルのクラス
'*  戻り値      : セルのクラス
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	If vCellClass = "cell_field_odd" Then
		'INDEXが奇数な行：茶色
		afToggleCellClass = "cell_field"
	Else
		'INDEXが偶数な行：白
		afToggleCellClass = "cell_field_odd"
	End If
End Function
%>
