<!-- download_Default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tafa60/download_View.asp"-->
<!--#INCLUDE FILE="../tafa60/download_js.asp"-->

<%
'************************************************************************
'*	ファイル名		: download_Default.asp
'*	機能概要		: 売上データダウンロード：ダウンロード画面主処理
'*	備考			: 
'*  更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*  更新履歴		: Rev 16.8.18  変数名の修正(No.16_021 売上データダウンロードの汎用項目追加（#218)) by 藤本
'*                  : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
'■変数宣言(ダウンロード画面)
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apstrKitenDay		'月度開始日
Dim apDLPatternListTbl()'DLパターンリスト
Dim apDLPatternListCnt	'DLパターン数
Dim apstrDLPattern		'DLパターン
Dim apstrDLFileName		'DLファイル名
Dim apintArchiveType	'圧縮形式(1:CAB形式、2:ZIP形式、3:非圧縮)

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim aplngFcMode

Dim apintKikanType		'対象期間(1:単日指定、2:範囲指定)
Dim apintDateJyoken		'対象期間(1:年度、2:月度、3:週、4:日)

Dim apdateTaishoDateFrom '対象期間(From)
Dim apdateTaishoDateTo   '対象期間(To)

'対象期間における初期値
Dim apstrDispNendoF		'対象期間From(年度)
Dim apstrDispGatsudoF	'対象期間From(月度)
Dim apstrDispShuCdF		'対象期間From(週CD)
Dim apstrDispNendoT		'対象期間To(年度)
Dim apstrDispGatsudoT	'対象期間To(月度)
Dim apstrDispShuCdT		'対象期間To(週CD)

Dim apintNendoFlg		'年度ﾌﾗｸﾞ
Dim apstrShonichi		'週初日
Dim apintShoyobi		'週初曜日

Dim apintMenuType		'ﾒﾆｭｰｺｰﾄﾞ指定(0:値指定、1:複数指定、2:前方一致、3:範囲指定)

Dim apstrKigyo			'企業
Dim apstrChiku			'地区
Dim apstrGyotai			'業態
Dim apstrTenpo			'店舗

Dim apstrBunseki		'分析グループ
Dim apstrMenuG			'ﾒﾆｭｰｸﾞﾙｰﾌﾟ
Dim apstrMenuBumon		'ﾒﾆｭｰ部門
Dim apstrMenuBunrui1	'ﾒﾆｭｰ分類1
Dim apstrMenuBunrui2	'ﾒﾆｭｰ分類2

Dim apstrCodeFrom		'ﾒﾆｭｰコード(開始)
Dim apstrCodeFrom_area	'ﾒﾆｭｰコード(開始)
Dim apstrCodeTo			'ﾒﾆｭｰコード(終了)
Dim apstrName			'ﾒﾆｭｰ名

Dim apstrMinFromDate
'表示最小年
Dim apstrMinFromNenY        '年度指定時
Dim apstrMinFromGetuY       '月度指定時
Dim apstrMinFromWeekY       '週指定時
Dim apstrMinFromYear        '日指定時

Dim apstrSanshoNendo        '参照年度
Dim apstrSanshoGatudo       '参照月度
Dim apstrSanshoShu          '参照週
Dim apstrSanshoDay          '参照日付
Dim apstrSanshoSysDate      '参照年度と比較するためのSYS年度
Dim apstrSanshoDisp         '参照情報

Sub asDownloadMain()
'************************************************************************
'*	関数名			: Sub asDownloadMain
'*	機能概要		: ダウンロード画面主処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*  				: Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加（#218) by 藤本
'************************************************************************
	'DB接続
	If Not(cfConnectDatabase) Then
		apblnIsError = True
		apstrDetail = "asDownloadMain(download_Default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	'ダウンロード条件画面
	If Not afMainLogic_Download_Jyoken() Then
		apblnIsError = True
	End If
	
	'DB接続解除
	Call cfCloseDatabase

	'HTMLを作成
	Call asCreateDownloadHtml()
End Sub

Function afMainLogic_Download_Jyoken()
'************************************************************************
'*	関数名			: Function asMainLogic_Download_Jyoken
'*	機能概要		: ダウンロード条件画面用の処理
'*	引数			: 無し
'*  戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*                  : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
Dim xintKessanDay		'決算日
Dim xintGatsudoFlg		'月度ﾌﾗｸﾞ
Dim xEndDay				'月度終了日

Dim xintKessanM			'決算月
Dim xWeekday			'曜日
Dim xResult
Dim xstrDLPattern

	afMainLogic_Download_Jyoken = False

	'変数初期化
    aplngFcMode         = CLng(RIGHT(SESSION("PROCID"),1))
	apintTenpoKbn		= 9	'店舗区分(9:全て)
	apstrDLPattern		= cfNullToDefault(Trim(Request("hidDLPattern")), "")
	apstrDLFileName		= cfNullToDefault(Trim(Request("hidDLFileName")), "")
	apintArchiveType	= cfTryCLng(Trim(Request("hidArchiveType")), cfTryCLng(Trim(Request.Cookies("tafa60rdoArchiveType")), 1))

	apintKikanType		= cfTryCLng(Trim(Request("hidKikanType")), cfTryCLng(Trim(Request.Cookies("tafa60rdoDateKikan")), 2))
	apintDateJyoken		= cfTryCLng(Trim(Request("hidDateJyoken")), cfTryCLng(Trim(Request.Cookies("tafa60rdoDateJyoken")), 4))
    
    apdateTaishoDateFrom = apstrSysDate
    apdateTaishoDateTo = apstrSysDate
		
	apstrKigyo			= cfNullToDefault(Trim(Request("hidKigyo")), "")
	apstrChiku			= cfNullToDefault(Trim(Request("hidChiku")), "")
	apstrGyotai			= cfNullToDefault(Trim(Request("hidGyotai")), "")
	apstrTenpo			= cfNullToDefault(Trim(Request("hidTenpo")), "")
	apstrBunseki		= cfNullToDefault(Trim(Request("hidBunseki")), "")

	apstrMenuG			= cfNullToDefault(Trim(Request("hidMenuG")), "")
	apstrMenuBumon		= cfNullToDefault(Trim(Request("hidMenuBumon")), "")
	apstrMenuBunrui1	= cfNullToDefault(Trim(Request("hidMenuBunrui1")), "")
	apstrMenuBunrui2	= cfNullToDefault(Trim(Request("hidMenuBunrui2")), "")

	apstrCodeTo			= cfNullToDefault(Trim(Request("hidCodeTo")), "")
	apstrName			= cfNullToDefault(Trim(Request("hidName")), "")
	
	apintMenuType		= cfTryCLng(Trim(Request("hidMenuType")), cfTryCLng(Trim(Request.Cookies("tafa60rdoMenu")), G_CON_SHITEI_METHOD_VALUE))
	
	if (apintMenuType = G_CON_SHITEI_METHOD_MULTIPLE) then
		apstrCodeFrom_area = cfNullToDefault(Trim(Request("hidCodeFrom")), "")
	else
		apstrCodeFrom = cfNullToDefault(Trim(Request("hidCodeFrom")), "")
	end if
	
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(xintKessanDay, xintGatsudoFlg, xintKessanM, apintNendoFlg, apstrShonichi, apintShoyobi)) Then
		Exit Function
	End If
	
	'サブタイトル取得
	apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO_DOWNLOAD, apstrPGID, apblnDebugMode)

	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, xintKessanDay, xintGatsudoFlg, apstrDispGatsudoF)
	Call csGetGetudoDate(apstrDispGatsudoF, xintKessanDay, xintGatsudoFlg, apstrKitenDay, xEndDay)
	
	apstrDispGatsudoT = apstrDispGatsudoF
	
	'初期表示年度を算出
	apstrDispNendoF = cfGetNendo(apstrDispGatsudoF, xintKessanM, apintNendoFlg)
	apstrDispNendoT = apstrDispNendoF
	
	
	'週コードを取得
	apstrDispShuCdF = cfGetWeekCd(apstrSysDate,apintShoyobi,apstrShonichi,xintKessanDay,apintNendoFlg,xintGatsudoFlg)	
	apstrDispShuCdT = apstrDispShuCdF
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apblnDebugMode) Then
		Exit Function
	End If
	
		
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnDebugMode) Then
		'店舗マスタが登録されていません
		apstrMessage = Replace(MSG_INF005,"{0}","店舗")
		Exit Function
	End If
		
	'地区リストの存在チェック
	If Not cfIsExistChikuList_Param(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnDebugMode) Then
		'地区マスタが登録されていません
		apstrMessage = Replace(MSG_INF005,"{0}","地区")
		Exit Function
	End If
		
	'業態リストの存在チェック
	If Not cfIsExistGyotaiList_Param(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnDebugMode) Then
		'業態マスタが登録されていません
		apstrMessage = Replace(MSG_INF005,"{0}","業態")
		Exit Function
	End If

	
	'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストの存在チェック
	If Not cfIsExistMenuGroupList_Param(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnDebugMode) Then
		'ﾒﾆｭｰｸﾞﾙｰﾌﾟマスタが登録されていません
		apstrMessage = Replace(MSG_INF005,"{0}","ﾒﾆｭｰｸﾞﾙｰﾌﾟ")
		Exit Function
	End If
	
	
	'ﾒﾆｭｰ部門リストの存在チェック
	If Not cfIsExistMenuBumonList_Param(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, _
		G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION, apblnDebugMode) Then
		'ﾒﾆｭｰ部門マスタが登録されていません
		apstrMessage = Replace(MSG_INF005,"{0}","ﾒﾆｭｰ部門")
		Exit Function
	End If

	
	'DLパターン一覧を取得
	If Not(afGetDLPatternList(apDLPatternListTbl, apDLPatternListCnt)) Then
		Exit Function
	End If

    '対象参照期間取得(管理者以外)
    If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then
        xstrDLPattern = apstrDLPattern
        If xstrDLPattern = "" Then
            xstrDLPattern = apDLPatternListTbl(P_CON_PATTERN_LIST_VIEW_NAME, 0)
        End If
        xResult = afGetSanshoKikan(apstrLogonKigyoCd, xstrDLPattern, apstrSanshoNendo, apstrSanshoGatudo, apstrSanshoShu, apstrSanshoDay, apstrSanshoSysDate)
        Select Case xResult
        Case SQL_SUCCESS
            apstrSanshoDisp = "年度：" & apstrSanshoNendo & "、月度：" & apstrSanshoGatudo & "、週・日：" & apstrSanshoDay & "以降のデータが参照可能です。"
        Case SQL_DATA_NONE
            apstrSanshoDisp = ""
        Case SQL_NG
            apstrMessage = MSG_ERR001
            Exit Function
        End Select
    End If

    Call asGetSanshoYearFrom

	afMainLogic_Download_Jyoken = True
	
End Function

Sub asGetSanshoYearFrom()
'************************************************************************
'*  関数名      : Sub asGetSanshoYearFrom()
'*  機能概要    : 参照日付を考慮した初期値を取得する
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
    '年度・月度・日の最小値をそれぞれ設定する
    apstrMinFromDate = P_CON_MIN_YEAR
    apstrMinFromNenY = P_CON_MIN_YEAR
    apstrMinFromGetuY = P_CON_MIN_YEAR
    apstrMinFromWeekY = P_CON_MIN_YEAR
    apstrMinFromYear = P_CON_MIN_YEAR

    If Trim(Session("ComType")) = CON_ASPIT Then Exit Sub

    apstrMinFromNenY = apstrSanshoNendo
    apstrMinFromGetuY = Left(apstrSanshoGatudo, 4)
    apstrMinFromWeekY = Left(apstrSanshoShu, 4)
    apstrMinFromYear = Left(apstrSanshoDay, 4)
    
    '初期表示最小年を設定
    Select Case apintDateJyoken
    Case P_CON_DATEKIKAN_DATEKUBUN_NENDO
        apstrMinFromDate = apstrMinFromNenY
    Case P_CON_DATEKIKAN_DATEKUBUN_GATSUDO
        apstrMinFromDate = apstrMinFromGetuY
    Case P_CON_DATEKIKAN_DATEKUBUN_WEEK
        apstrMinFromDate = apstrMinFromWeekY
    Case P_CON_DATEKIKAN_DATEKUBUN_DATE
        apstrMinFromDate = apstrMinFromYear
    End Select


End Sub    
%>
