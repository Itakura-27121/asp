<!-- download_Default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tsf260/download_View.asp"-->
<!--#INCLUDE FILE="../tsf260/download_View1.asp"-->
<!--#INCLUDE FILE="../tsf260/download_View2.asp"-->
<!--#INCLUDE FILE="../tsf260/download_js.asp"-->
<!--#INCLUDE FILE="../tsf260/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../tsf260/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../tsf260/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../tsf260/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../tsf260/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../tsf260/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../tsf260/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../tsf260/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../tsf260/daichubunrui/DaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../tsf260/daichubunrui/DaiChuBunruiSelect_js.asp"-->
<%
'************************************************************************
'*	ファイル名		: download_Default.asp
'*	機能概要		: 入荷予定・実績ダウンロード：ダウンロード画面主処理
'*	備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.2.13  複数便対応 by 森川
'*                  : Rev 14.5.15  部門なしでも画面表示対応 by 福岡
'*                  : Rev 19.9.5   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 藤本
'************************************************************************
'■変数宣言(ダウンロード画面)
Dim apintTenpoKbn		        '店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apstrKitenDay		        '月度開始日
Dim apblnHaisouPatternDispFlg   '配送ﾊﾟﾀｰﾝセレクト表示ﾌﾗｸﾞ
' Add -S- Rev 14.5.15
Dim apblnBumonDispFlg           '部門セレクト表示ﾌﾗｸﾞ
' Add -E- Rev 14.5.15
Dim apDLPatternListTbl()        'DLパターンリスト
Dim apDLPatternListCnt	        'DLパターン数
Dim apstrDLPattern		        'DLパターン
Dim apstrDLFileName		        'DLファイル名
Dim apintArchiveType	        '圧縮形式(1:CAB形式、2:ZIP形式、3:非圧縮)
Dim apintDateType		        '対象日付(1:発注日、2:仕入日、3:精算仕入日)
Dim apintKikanType		        '対象期間(1:単日指定、2:範囲指定)
Dim apstrKikanF_Y		        '対象期間(開始・年)
Dim apstrKikanF_M		        '対象期間(開始・月)
Dim apstrKikanF_D		        '対象期間(開始・日)
Dim apstrKikanT_Y		        '対象期間(終了・年)
Dim apstrKikanT_M		        '対象期間(終了・月)
Dim apstrKikanT_D		        '対象期間(終了・日)
Dim apintKenpin			        '検品(1:済、0:未、9:全て)
Dim apintShukkaKakutei	        '出荷確定(1:済、0:未、9:全て)
Dim apintDenpyo			        '伝票(9:全伝票、1:発注入力分、2:新規伝票、3:追加伝票、4:返品伝票)
Dim apstrKigyo			        '企業
Dim apstrChiku			        '地区
Dim apstrGyotai			        '業態
Dim apstrTenpo			        '店舗
Dim apstrBumon			        '部門
Dim apstrShiiresaki		        '仕入先
Dim apstrKamoku			        '科目
Dim apstrDaiChuBunrui	        '食材分類
Dim apstrHaisouPattern          '配送ﾊﾟﾀｰﾝ
Dim apstrCodeFrom		        '食材コード(開始)
Dim apstrCodeTo			        '食材コード(終了)
Dim apstrName			        '食材名
'表示用
Dim apstrDispDLPattern		'DLパターン(表示用)
Dim apstrDispDLFileName		'DLファイル名(表示用 兼 実行用)
Dim apstrDispKikan			'対象期間(表示用)
Dim apstrDispKigyo			'企業(表示用)
Dim apstrDispChiku			'地区(表示用)
Dim apstrDispGyotai			'業態(表示用)
Dim apstrDispTenpo			'店舗(表示用)
Dim apstrDispBumon			'部門(表示用)
Dim apstrDispShiiresaki		'仕入先(表示用)
Dim apstrDispKamoku			'科目(表示用)
Dim apstrDispDaiChuBunrui	'食材分類(表示用)
Dim apstrDispHaisouPattern	'配送ﾊﾟﾀｰﾝ(表示用)

Sub asDownloadMain()
'************************************************************************
'*	関数名			: Sub asDownloadMain
'*	機能概要		: ダウンロード画面主処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	
	Select Case Request("hidStep")
	Case 2
		'ステップ２：ダウンロード実行画面
		Call asMainLogic_Download_Execute()
		
		'HTMLを作成
		Call asCreateDownloadHtml(2)
	Case Else
		'ステップ１：ダウンロード条件画面
		Call asMainLogic_Download_Jyoken()
		
		'HTMLを作成
		Call asCreateDownloadHtml(1)
	End Select
End Sub

Sub asMainLogic_Download_Jyoken()
'************************************************************************
'*	関数名			: Sub asMainLogic_Download_Jyoken
'*	機能概要		: ダウンロード条件画面用の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.2.13 複数便対応 by 森川
'*                  : Rev 14.4.30 配送パターンなし時も画面表示 by 福岡
'*                  : Rev 14.5.15  部門なしでも画面表示対応 by 福岡
'************************************************************************
Dim xintKessanDay		    '決算日
Dim xintGatsudoFlg		    '月度ﾌﾗｸﾞ
Dim xGatsudo			    '月度
Dim xEndDay				    '月度終了日
Dim xblnExistHacchuCtrl     '[M_発注ｺﾝﾄﾛｰﾙ]存在ﾌﾗｸﾞ
	
	'変数初期化
	apintTenpoKbn		= 9	'店舗区分(9:全て)
	apstrDLPattern		= cfNullToDefault(Trim(Request("hidDLPattern")), "")
	apstrDLFileName		= cfNullToDefault(Trim(Request("hidDLFileName")), "")
	apintArchiveType	= cfTryCInt(Trim(Request("hidArchiveType")), cfTryCInt(Trim(Request.Cookies("rdoArchiveType")), 1))
	apintDateType		= cfTryCInt(Trim(Request("hidDateType")), cfTryCInt(Trim(Request.Cookies("rdoDateType")), 1))
	apintKikanType		= cfTryCInt(Trim(Request("hidKikanType")), 2)
	apstrKikanF_Y		= cfNullToDefault(Trim(Request("hidKikanF_Y")), Left(apstrSysDate, 4))
	apstrKikanF_M		= cfNullToDefault(Trim(Request("hidKikanF_M")), Mid(apstrSysDate, 6, 2))
	apstrKikanF_D		= cfNullToDefault(Trim(Request("hidKikanF_D")), Right(apstrSysDate, 2))
	apstrKikanT_Y		= cfNullToDefault(Trim(Request("hidKikanT_Y")), Left(apstrSysDate, 4))
	apstrKikanT_M		= cfNullToDefault(Trim(Request("hidKikanT_M")), Mid(apstrSysDate, 6, 2))
	apstrKikanT_D		= cfNullToDefault(Trim(Request("hidKikanT_D")), Right(apstrSysDate, 2))
	apintKenpin			= cfTryCInt(Trim(Request("hidKenpin")), cfTryCInt(Trim(Request.Cookies("rdoKenpin")), 9))
	apintShukkaKakutei	= cfTryCInt(Trim(Request("hidShukkaKakutei")), cfTryCInt(Trim(Request.Cookies("rdoShukkaKakutei")), 9))
	apintDenpyo			= cfTryCInt(Trim(Request("hidDenpyo")), cfTryCInt(Trim(Request.Cookies("rdoDenpyo")), 9))
	apstrKigyo			= cfNullToDefault(Trim(Request("hidKigyo")), "")
	apstrChiku			= cfNullToDefault(Trim(Request("hidChiku")), "")
	apstrGyotai			= cfNullToDefault(Trim(Request("hidGyotai")), "")
	apstrTenpo			= cfNullToDefault(Trim(Request("hidTenpo")), "")
	apstrBumon			= cfNullToDefault(Trim(Request("hidBumon")), "")
	apstrShiiresaki		= cfNullToDefault(Trim(Request("hidShiiresaki")), "")
	apstrKamoku			= cfNullToDefault(Trim(Request("hidKamoku")), "")
	apstrDaiChuBunrui	= cfNullToDefault(Trim(Request("hidDaiChuBunrui")), "")
	apstrHaisouPattern	= cfNullToDefault(Trim(Request("hidHaisouPattern")), "")
	apstrCodeFrom		= cfNullToDefault(Trim(Request("hidCodeFrom")), "")
	apstrCodeTo			= cfNullToDefault(Trim(Request("hidCodeTo")), "")
	apstrName			= cfNullToDefault(Trim(Request("hidName")), "")
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apblnIsError = True
		apstrMessage = MSG_ERR001
		apstrDetail = "asMainLogic_Download_Jyoken(download_Default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(xintKessanDay, xintGatsudoFlg)) Then
		apblnIsError = True
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, xintKessanDay, xintGatsudoFlg, xGatsudo)
	Call csGetGetudoDate(xGatsudo, xintKessanDay, xintGatsudoFlg, apstrKitenDay, xEndDay)
	Call asOutputDebugModeLogMessage("asMainLogic_Download_Jyoken(download_Default.asp):xintKessanDay=[" & xintKessanDay & "], xintGatsudoFlg=[" & xintGatsudoFlg & "], apstrKitenDay=[" & apstrKitenDay & "]")
	
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, False) Then
		apblnIsError = True
		Call cfCloseDatabase
		Exit Sub
	End If
	
	If apblnIsTenpo Then
		'店舗・地区・業態の名称取得
		If Not(afGetTenpoInfo(apstrDispTenpo, apstrDispChiku, apstrDispGyotai)) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Else
		If apintFcMode = 2 Then
			'企業リストの存在チェック
			If Not cfIsExsistKigyoList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
				apstrMessage = Replace(MSG_INF005, "{0}", "企業")
				apblnIsError = True
				Call cfCloseDatabase
				Exit sub
			End If
		End If
		'店舗リストの存在チェック
		If Not cfIsExsistTenpoList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
			apblnIsError = True
			'店舗マスタが登録されていません
			apstrMessage = Replace(MSG_INF005,"{0}","店舗")
			apblnIsError = True
			Call cfCloseDatabase
			Exit Sub
		End If
		'地区リストの存在チェック
		If Not cfIsExsistChikuList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
			apblnIsError = True
			'地区マスタが登録されていません
			apstrMessage = Replace(MSG_INF005,"{0}","地区")
			apblnIsError = True
			Call cfCloseDatabase
			Exit Sub
		End If
		'業態リストの存在チェック
		If Not cfIsExsistGyotaiList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
			apblnIsError = True
			'業態マスタが登録されていません
			apstrMessage = Replace(MSG_INF005,"{0}","業態")
			apblnIsError = True
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	'部門リストの存在チェック
	If Not afIsExistBumonList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
' Upd -S- Rev 14.5.15
'		apblnIsError = True
'		'部門マスタが登録されていません
'		apstrMessage = Replace(MSG_INF005,"{0}","部門")
'		apblnIsError = True
'		Call cfCloseDatabase
'		Exit Sub
        apblnBumonDispFlg = False
    Else
        apblnBumonDispFlg = True
' Upd -E- Rev 14.5.15
	End If
	'科目リストの存在チェック
	If Not afIsExistKamokuList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
		apblnIsError = True
		'科目マスタが登録されていません
		apstrMessage = Replace(MSG_INF005,"{0}","科目")
		apblnIsError = True
		Call cfCloseDatabase
		Exit Sub
	End If
	'仕入先リストの存在チェック
	If Not afIsExistShiiresakiList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
		apblnIsError = True
		'仕入先マスタが登録されていません
		apstrMessage = Replace(MSG_INF005,"{0}","仕入先")
		apblnIsError = True
		Call cfCloseDatabase
		Exit Sub
	End If
	'食材分類【】中分類リストの存在チェック
	If Not afIsExistDaiChuBunruiList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
		apblnIsError = True
		'食材分類マスタが登録されていません
		apstrMessage = Replace(MSG_INF005,"{0}","食材分類")
		apblnIsError = True
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'配送ﾊﾟﾀｰﾝセレクト表示ﾌﾗｸﾞの取得
	If apintFcMode = G_CON_FC_MODE_NORMAL And ( apstrLogonComType = CON_HONBU Or apstrLogonComType = CON_TENPO ) Then
	    '[M_発注ｺﾝﾄﾛｰﾙ]の存在チェック
	    If Not afIsExistHacchuControl(xblnExistHacchuCtrl) Then
	        apblnIsError = True
	        apstrMessage = MSG_ERR001
	        Call cfCloseDatabase
		    Exit Sub
	    End If
	    '--[M_発注ｺﾝﾄﾛｰﾙ]が存在すれば配送ﾊﾟﾀｰﾝセレクトを表示する
	    apblnHaisouPatternDispFlg = xblnExistHacchuCtrl
	Else
	    '--本部・店舗ログイン時以外は表示しない
	    apblnHaisouPatternDispFlg = False
	End If
	
	If apblnHaisouPatternDispFlg = True Then
	    '配送ﾊﾟﾀｰﾝリストの存在チェック
	    If Not cfIsExistShiiresakiHaisouPatternList_Param(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnDebugMode) Then
' Upd -S- Rev 14.4.30
'	        apblnIsError = True
'		    '配送パターンマスタが登録されていません
'		    apstrMessage = Replace(MSG_INF005,"{0}","配送パターン")
'		    Call cfCloseDatabase
'		    Exit Sub  
            apblnHaisouPatternDispFlg = False
' Upd -E- Rev 14.4.30
	    End If
	End If
	    
	
	
	'DLパターン一覧を取得
	If Not(afGetDLPatternList(apDLPatternListTbl, apDLPatternListCnt)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub


Sub asMainLogic_Download_Execute()
'************************************************************************
'*	関数名			: Sub asMainLogic_Download_Execute
'*	機能概要		: ダウンロード実行画面用の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.2.13 複数便対応 by 森川
'*                  : Rev 14.5.15  部門なしでも画面表示対応 by 福岡
'*                  : Rev 19.9.5   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 藤本
'************************************************************************
Dim xstrKikanF
Dim xstrKikanT
Dim xWshShell
Dim xExe
	
	'配送ﾊﾟﾀｰﾝ表示ﾌﾗｸﾞの取得
	apblnHaisouPatternDispFlg = (cfRequestToCInt("hidHaisouPatternDisp", 0) = 1)

' Add -S- Rev 14.5.15
	'配送ﾊﾟﾀｰﾝ表示ﾌﾗｸﾞの取得
	apblnBumonDispFlg = (cfRequestToCInt("hidBumonDisp", 0) = 1)
' Add -E- Rev 14.5.15
	
	'パラメータ取得
	apstrDLPattern		= cfNullToDefault(Trim(Request("selDLPattern")), "")
	apstrDLFileName		= cfNullToDefault(Trim(Request("txtDLFileName")), "")
	apintArchiveType	= cfTryCInt(Trim(Request("rdoArchiveType")), 1)
	apintDateType		= cfTryCInt(Trim(Request("rdoDateType")), 1)
	apintKikanType		= cfTryCInt(Trim(Request("rdoKikanType")), 2)
	apstrKikanF_Y		= cfNullToDefault(Trim(Request("selKikanF_Y")), Left(apstrSysDate, 4))
	apstrKikanF_M		= cfNullToDefault(Trim(Request("selKikanF_M")), Mid(apstrSysDate, 6, 2))
	apstrKikanF_D		= cfNullToDefault(Trim(Request("selKikanF_D")), Right(apstrSysDate, 2))
	apstrKikanT_Y		= cfNullToDefault(Trim(Request("selKikanT_Y")), Left(apstrSysDate, 4))
	apstrKikanT_M		= cfNullToDefault(Trim(Request("selKikanT_M")), Mid(apstrSysDate, 6, 2))
	apstrKikanT_D		= cfNullToDefault(Trim(Request("selKikanT_D")), Right(apstrSysDate, 2))
	apintKenpin			= cfTryCInt(Trim(Request("rdoKenpin")), 9)
	apintShukkaKakutei	= cfTryCInt(Trim(Request("rdoShukkaKakutei")), 9)
	apintDenpyo			= cfTryCInt(Trim(Request("rdoDenpyo")), 9)
	apstrChiku			= cfNullToDefault(Trim(Request("selChiku")), "")
	apstrGyotai			= cfNullToDefault(Trim(Request("selGyotai")), "")
	apstrKigyo			= cfNullToDefault(Trim(Request("selKigyo")), "")
	apstrTenpo			= cfNullToDefault(Trim(Request("selTenpo")), "")
	apstrBumon			= cfNullToDefault(Trim(Request("selBumon")), "")
	apstrShiiresaki		= cfNullToDefault(Trim(Request("selShiiresaki")), "")
	apstrKamoku			= cfNullToDefault(Trim(Request("selKamoku")), "")
	apstrDaiChuBunrui	= cfNullToDefault(Trim(Request("selDaiChuBunrui")), "")
	apstrHaisouPattern	= cfNullToDefault(Trim(Request("selShiiresakiHaisouPattern")), "")
	apstrCodeFrom		= cfNullToDefault(Trim(Request("txtCodeFrom")), "")
	apstrCodeTo			= cfNullToDefault(Trim(Request("txtCodeTo")), "")
	apstrName			= cfNullToDefault(Trim(Request("txtName")), "")
	apstrKitenDay		= Trim(Request("Select_Common_KitenDay"))
	
	If apstrDLFileName = "" Then
		apstrDispDLFileName = Trim(Request("hidDLFileName_" & apstrDLPattern))
	Else
		apstrDispDLFileName = apstrDLFileName
	End If
	
	Select Case apintKikanType
	Case 1	'単日指定
		xstrKikanF = apstrKikanF_Y & "/" & apstrKikanF_M & "/" & apstrKikanF_D
		xstrKikanT = apstrKikanF_Y & "/" & apstrKikanF_M & "/" & apstrKikanF_D
		apstrDispKikan = xstrKikanF
	Case 2	'範囲指定
		xstrKikanF = apstrKikanF_Y & "/" & apstrKikanF_M & "/" & apstrKikanF_D
		xstrKikanT = apstrKikanT_Y & "/" & apstrKikanT_M & "/" & apstrKikanT_D
		apstrDispKikan = xstrKikanF & "～" & xstrKikanT
	End Select
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apblnIsError = True
		apstrMessage = MSG_ERR001
		apstrDetail = "asMainLogic_Download_Execute(download_Default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	'○ワークに条件データ登録
	' WS_仕入実績_未検品伝票DL選択店舗
	If Not(afDeleteInsertWorkData_ChoiceTenpo(apstrKigyo, apstrTenpo)) Then
		apblnIsError = True
		Exit Sub
	End If
	If Not(apblnIsTenpo) Then
		' WS_仕入実績_未検品伝票DL選択地区
		If Not(afDeleteInsertWorkData_ChoiceChiku(apstrChiku)) Then
			apblnIsError = True
			Exit Sub
		End If
		' WS_仕入実績_未検品伝票DL選択業態
		If Not(afDeleteInsertWorkData_ChoiceGyotai(apstrGyotai)) Then
			apblnIsError = True
			Exit Sub
		End If
	End If
' Add -S- Rev 14.5.15
	If apblnBumonDispFlg Then 
' Add -S- Rev 14.5.15
    	' WS_仕入実績_未検品伝票DL選択部門
	    If Not(afDeleteInsertWorkData_ChoiceBumon(apstrBumon)) Then
		    apblnIsError = True
		    Exit Sub
	    End If
' Add -S- Rev 14.5.15
    End If
' Add -E- Rev 14.5.15
	' WS_仕入実績_未検品伝票DL選択仕入先
	If Not(afDeleteInsertWorkData_ChoiceShiiresaki(apstrShiiresaki)) Then
		apblnIsError = True
		Exit Sub
	End If
	' WS_仕入実績_未検品伝票DL選択科目
	If Not(afDeleteInsertWorkData_ChoiceKamoku(apstrKamoku)) Then
		apblnIsError = True
		Exit Sub
	End If
	' WS_仕入実績_未検品伝票DL選択食材分類
	If Not(afDeleteInsertWorkData_ChoiceDaiChuBunrui(apstrDaiChuBunrui)) Then
		apblnIsError = True
		Exit Sub
	End If
	If apblnHaisouPatternDispFlg Then 
	    ' WS_仕入実績_未検品伝票DL選択配送ﾊﾟﾀｰﾝ
	    If Not(afDeleteInsertWorkData_ChoiceHaisouPattern(apstrHaisouPattern)) Then
		    apblnIsError = True
		    Exit Sub
	    End If
	End If
	' WS_仕入実績_未検品伝票DL抽出条件
	If Not(afDeleteInsertWorkData_Jyoken(apstrDLPattern, apstrDispDLFileName, apintArchiveType, apintDateType, xstrKikanF, xstrKikanT, _
			apintKenpin, apintShukkaKakutei, apintDenpyo, apstrCodeFrom, apstrCodeTo, apstrName)) Then
		apblnIsError = True
		Exit Sub
	End If
	
	'○表示用名称取得
	apstrDispDLPattern    = afGetDispDLPatternName(apstrDLPattern)
	If Not(apblnIsTenpo) Then
		If apintFcMode = 2 Then
			apstrDispKigyo        = afGetDispKigyoName(apstrKigyo)
		End If
		apstrDispTenpo        = afGetDispTenpoName(apstrTenpo)
		apstrDispChiku        = afGetDispChikuName(apstrChiku)
		apstrDispGyotai       = afGetDispGyotaiName(apstrGyotai)
	End If
	apstrDispBumon            = afGetDispBumonName(apstrBumon)
	apstrDispShiiresaki       = afGetDispShiiresakiName(apstrShiiresaki)
	apstrDispKamoku           = afGetDispKamokuName(apstrKamoku)
	apstrDispDaiChuBunrui     = afGetDispDaiChuBunruiName(apstrDaiChuBunrui)
	apstrDispHaisouPattern    = afGetDispHaisouPatternName(apstrHaisouPattern)
	
	'○バッチ起動開始
	' 処理状況ワークを作成
	If Not(afInsertWTShoriJyokyo2()) Then
		apblnIsError = True
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
	' バッチ処理EXEを実行
	xExe = ""
	xExe = xExe & SERVER_EXEPATH & "BATCH\TSP270\TSP270.exe"
	xExe = xExe & " """ & apstrSessionId & """"
	xExe = xExe & " """ & apstrCreateDate & """"
	
On Error Resume Next
	
	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	If err <> 0 Then
		apblnIsError = True
		apstrMessage = MSG_ERR001
		apstrDetail = "asMainLogic_Download_Execute(download_Default.asp):" & err.Description & "【Exe】" & xExe
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
End Sub
%>
