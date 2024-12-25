<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjr080/const.asp"-->
<!--#INCLUDE FILE="../tjr080/default_html.asp"-->
<!--#INCLUDE FILE="../tjr080/default_vbs.asp"-->
<!--#INCLUDE FILE="../tjr080/meisai_ajax_function.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14. 2.17 新規作成 by森川
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'*              : Rev 19.10.2  No.19_024  納品明細書の検索項目追加2(s-1003) (2次フェーズ) by 藤本
'*              : Rev 20.1.29  No.34 店舗価格、本部価格の表示の改修（s-1014）
'*              : Rev 23.4.28  V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
	'■定数宣言
	'伝票名
	Const P_CON_DENPYO_TABLE_URIAGE         = 1     '売上伝票
	Const P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI = 2     '入出荷予定伝票

    '企業仕入先情報
    Const P_CON_COL_KIGYO_SHIIRESAKI_SETTING_KIGYO_CODE                = 0
    Const P_CON_COL_KIGYO_SHIIRESAKI_SETTING_SHIIRESAKI_CODE           = 1
    Const P_CON_COL_KIGYO_SHIIRESAKI_SETTING_TAX_RATE_CALCULATE_KUBUN  = 2
    Const P_CON_COL_KIGYO_SHIIRESAKI_SETTING_TAX_RATE_CALCULATE_METHOD = 3
	
	'■変数宣言
	Dim apintAjaxShoriMode              '処理モード【1:明細表示 2:帳票出力（未発行全件） 3:ページ遷移 4:選択発行】
	Dim apintKensaku                    '検索処理結果
	Dim apintShoriStep                  '処理ステップ(ワーク作成段階)【0～5:作成中 100:作成完了】
		                                
	Dim xintDirection                   'ページ遷移方向【0:そのまま -1:前のページ 1:次のページ】
	Dim xlngRcdNum                      '選択レコード
	Dim xintMaxCount				    '表示件数
	                                    
	Dim xintOutputForm                  '出力形式
    Dim aplngUriagebiSearchMode         '売上日検索モード【1：対象が全て旧フォーマット(軽減税率月度開始日より前) 2：対象が全て新フォーマット(軽減税率月度開始日以降) 3：対象が新旧フォーマット(軽減税率月度開始日以降を跨ぐ)】
	Dim xstrUriagebi_From               '売上日（From）検索条件
	Dim xstrUriagebi_To                 '売上日（To）　検索条件
    Dim xintDenpyoFilter                '伝票
    Dim xstrHaisouRouteGroup            '配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
    Dim xstrHaisouRouteGroupName        '配送ﾙｰﾄｸﾞﾙｰﾌﾟ名
    Dim xstrHaisouRoute                 '配送ﾙｰﾄCD
    Dim xstrHaisouRouteName             '配送ﾙｰﾄ名
    Dim xlngSelectEigyosho              '選択営業所CD
	Dim xlngKigyo                       '企業CD
	Dim xstrKigyoName                   '企業名称
	Dim xstrShiiresaki                  '仕入先CD
	Dim xstrShiiresakiName              '仕入先名称
	Dim xstrTenpo                       '店舗CD/Index
	Dim xintKamoku                      '科目CD
	Dim xstrSyukkaKingakuFrom           '出荷金額From
	Dim xstrSyukkaKingakuTo             '出荷金額To
	Dim xstrKamokuName                  '科目名称
	Dim xintOutputKubun                 '出力区分
	Dim xintOutputOrder                 '出力順
	Dim xintDispKamokuSum               '科目計出力
	Dim xintDispAllSum                  '総計出力
	Dim xintOutputNohinMain             '納品明細書（出力対象）
	Dim xintOutputNohinSub              '納品明細書（控）（出力対象）
	Dim xintOutputInfoGyosha            '業者情報（出力情報）
	Dim xintDenpyoPublishKubun          '伝票発行
	Dim xstrHaisouPattern               '配送ﾊﾟﾀｰﾝCD
	Dim xintOutputHaisouPattern         '配送ﾊﾟﾀｰﾝ出力
	Dim xintKaiPageHaisouPattern        '配送ﾊﾟﾀｰﾝで改ページ
	                                    
	Dim xShiiresakiHacchuKubun          '仕入先発注区分
	Dim xblnNohinsakiDispFlg            '納品先表示ﾌﾗｸﾞ
	                                    
	Dim xSelectFlgTbl                   '選択ﾌﾗｸﾞ
	Dim xKigyoCDTbl                     '企業CD
	Dim xDenpyoNumberTbl                '伝票番号
	Dim xTargetTableKubunTbl            '対処テーブル区分(1:[SVJ_納品明細書]など 2:[SVJ_納品明細書k]など)
	                                    
	Dim apintSearchResult               '検索結果
	Dim aparrMeisaiData()               '検索データ格納配列
	Dim apMeisaiListCnt                 '検索データ件数
	
	Dim apstrUriageDateLbl              '売上日特別ﾗﾍﾞﾙ
	Dim apstrNohinDateLbl               '納品日特別ﾗﾍﾞﾙ
	                                    
	Dim apstrReportSql(1)               '帳票発行時のSQL
    apstrReportSql(0) = ""
    apstrReportSql(1) = ""
    Dim apPdfOutputLoopFrom             '帳票発行時ループ回数From
    Dim apPdfOutputLoopTo               '帳票発行時ループ回数To
	
	Dim objBASP
	
	'【帳票用変数】
	Dim rptServer
	Dim fName(1)
    Dim bRunSuccess(1)
    Dim iWhichRpt
    Dim bHeaderAdded
	
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
        
    Call csMonitorLog("meisai_ajax_search.asp", "START")
        
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName                = cfRequestToCStr("strLogName")
	apintAjaxShoriMode          = cfRequestToCInt("intShoriMode", P_CON_AJAX_MEISAI_MODE)
	xintDirection               = cfRequestToCInt("intDirection", 0)
	xlngRcdNum                  = cfRequestToCLng("lngRcdNumber", 0)
	xintMaxCount                = cfRequestToCInt("intMaxCount", 15)
	apintShoriStep              = cfRequestToCInt("intShoriStep", 0)
	apstrWkCreateTime           = cfRequestToCStr("strWkCreateTime")
	
	apstrKitenDay               = cfRequestToCStr("strKitenDay")
	xintOutputForm              = cfRequestToCInt("intOutputForm", P_CON_OUTPUT_FORM_MEISAI_SINGLE)
	xstrUriagebi_From           = cfRequestToCStr("strUriagebi_From")
	xstrUriagebi_To             = cfRequestToCStr("strUriagebi_To")
    xintDenpyoFilter            = cfRequestToCInt("intDenpyoFilter", P_CON_DENPYO_FILTER_ALL)
    xstrHaisouRouteGroup        = cfRequestToCStr("strHaisouRouteGroup")
    xstrHaisouRouteGroupName	= cfRequestToCStrWithBASP("strHaisouRouteGroupName", objBASP)
    xstrHaisouRoute             = cfRequestToCStr("strHaisouRoute")
    xstrHaisouRouteName         = cfRequestToCStrWithBASP("strHaisouRouteName", objBASP)
	apEigyoshoResultFlg         = cfIIf(cfRequestToCLng("blnEigyoshoResultFlg",0) = 1, True, False) 
	apDenshiChoboFlg            = cfIIf(cfRequestToCLng("binDenshiChoboFlg",0) = 1, True, False) 
	xlngSelectEigyosho          = cfRequestToCLng("lngEigyosho", 0)
	xlngKigyo                   = cfRequestToCLng("lngKigyo", 0)
	xstrKigyoName               = cfRequestToCStrWithBASP("strKigyoName", objBASP)
	xstrShiiresaki              = cfRequestToCStr("strShiiresaki")
	xstrShiiresakiName          = cfRequestToCStrWithBASP("strShiiresakiName", objBASP)
	xstrTenpo                   = cfRequestToCStr("strTenpo")
	xintKamoku                  = cfRequestToCInt("intKamoku", 0)
	xstrSyukkaKingakuFrom       = cfRequestToCInt("strSyukkaKingakuFrom", 0)
	xstrSyukkaKingakuTo         = cfRequestToCInt("strSyukkaKingakuTo", 0)
	xstrKamokuName              = cfRequestToCStrWithBASP("strKamokuName", objBASP)
	xintOutputKubun             = cfRequestToCInt("intOutputKubun", P_CON_OUTPUT_KUBUN_FIXED)
	xintOutputOrder             = cfRequestToCInt("intOutputOrder", P_CON_OUTPUT_ORDER_DENPYO)
	xintDispKamokuSum           = cfRequestToCInt("chkDispKamokuSum", 0)
	xintDispAllSum              = cfRequestToCInt("chkDispAllSum", 0)
	xintOutputNohinMain         = cfRequestToCInt("chkOutputNohinMain", 0)
	xintOutputNohinSub          = cfRequestToCInt("chkOutputNohinSub", 0)
	xintOutputInfoGyosha        = cfRequestToCInt("chkOutputInfoGyosha", 0)
	xintDenpyoPublishKubun      = cfRequestToCInt("intDenpyoPublishKubun", P_CON_DENPYO_PUBLISH_NOTYET)
	xstrHaisouPattern           = cfRequestToCStr("strHaisouPattern")
	xintOutputHaisouPattern     = cfRequestToCInt("chkOutputHaisouPattern", 0)
	xintKaiPageHaisouPattern    = cfRequestToCInt("chkKaiPageHaisouPattern", 0)
	apstrReducedTaxStartDate    = cfRequestToCStr("strReducedTaxStartDate")
	aplngDispOrder              = cfRequestToCLng("lngDispOrder", P_CON_ORDER_KIGYO_TENPO_BUMON_DENPYO)
    apstrDispOrderLabel         = cfRequestToCStrWithBASP("strDispOrderLabel", objBASP)
    	
    '売上日設定
    If apintShoriStep = 0 Then
	    If xstrUriagebi_To <= cfFormatDateYMD(DateAdd("m", -1, apstrReducedTaxStartDate)) Then
            '検索条件：日付Toが「軽減税率開始日の一月前」より前の場合、新フォーマットを使用する可能性はないので。旧フォーマットのみ対象
            aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BEFORE_REDUCE
        ElseIf xstrUriagebi_From >= cfFormatDateYMD(DateAdd("m", +1, apstrReducedTaxStartDate)) Then
            '検索条件：日付Fromが「軽減税率開始日の一月後」より後の場合、旧フォーマットを使用する可能性はないので。新フォーマットのみ対象
            aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_AFTER_REDUCE
        Else
            'それ以外の場合、[M_企業仕入先]の設定によっては、軽減税率開始日月度開始日を跨いでいる可能性があるので。新旧フォーマット対象
            aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BOTH
        End If
    ElseIf apintShoriStep <= 2 Then
        'この時点では、まだ判断つかないので([対象ﾌﾗｸﾞ]によるため)、両方対象として進める
        aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BOTH
    Else
	    aplngUriagebiSearchMode                  = cfRequestToCLng("lngUriagebiSearchMode", P_CON_URIAGEBI_SEARCH_MODE_NONE)
    End If
	
	
	'--ワーク更新用情報
	xSelectFlgTbl               = cfRequestToCStr("arrSelectFlg")
	xKigyoCDTbl                 = cfRequestToCStr("arrKigyoCD")
	xDenpyoNumberTbl            = cfRequestToCStr("arrDenpyoNumber")
	xTargetTableKubunTbl        = cfRequestToCStr("arrTargetTableKubun")
	
	xblnNohinsakiDispFlg        = (cfRequestToCInt("intNohinsakiFlg", 0) = 1)
	
	Set objBASP = Nothing
On Error GoTo 0

    'SESSIONIDの取得
	apstrSessionID = Session.SessionID
	If apintShoriStep = 0 Then
	    'ワーク作成日時の取得
	    apstrWkCreateTime = cfSetDatetime()
	End If
    'サーバー名の取得
    apstrServerName = cfGetServerName()
	
	'tjr080からの発行時は伝票番号の指定は無し
	aplngDenpyoNumber = 0
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMeisai_Search_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintKensaku
	Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
		If apintAjaxShoriMode =  P_CON_AJAX_SELECT_PUBLISH_MODE Then
		    Call asCreateHtml_CreateMessageHtml("発行を行う伝票No.を選択してください。")
		Else
		    Response.Write("data_none")
		End If
	Case P_CON_MEISAI_KENSAKU_WAIT      'ワーク作成処理完了待ち
	    Call asCreateHtml_WkCreateWaitDiv()
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'検索成功
		Select Case apintAjaxShoriMode
		Case P_CON_AJAX_MEISAI_MODE
		    Call asCreateHtml_SearchResultDiv()
		Case P_CON_AJAX_PAGEMOVE_MODE , P_CON_AJAX_ALL_SELECTED_ON , P_CON_AJAX_ALL_SELECTED_OFF
		    Call asCreateHtml_PgaeButton()     'ページボタン部のHTML
            Call asCreateHtml_Meisai()         '明細部のHTML 
        Case Else
            Call asCreateHtml_WkCreateWaitDiv()
            
        End Select
	End Select
	
	Call csMonitorLog("meisai_ajax_search.asp", "END" & vbCrLf)
	
Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*  関数名      : Sub asMeisai_Search_ajaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.10.2  No.19_024  納品明細書の検索項目追加2(s-1003) (2次フェーズ) by 藤本
'*              : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
Dim xIdx
Dim xTempShiiresakiCd   '仕入先CD
Dim xTempHacchuKubun    '発注区分
Dim xTempSelectFlg      '選択ﾌﾗｸﾞ
Dim xTempKigyoCd        '企業CD
Dim xTempTenpoCd        '店舗CD
Dim xTempBumonCd        '部門CD
Dim xTempUriageDate     '売上日
Dim xTempNohinDate      '納品日
Dim xTempDenpyoNumber   '伝票番号
Dim xTargetTableKubun   '対象テーブル区分
Dim xTempLastLine       '最終行番号
Dim xSumInfo            '税率毎合計行計算用情報
Dim xTempArray()
    
    apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
    Call csMonitorLog("meisai_ajax_search.asp", "asMeisai_Search_ajaxMain")
    
    '情報のセット(ループ数など)
    Call asSetUriageSearchInfo()
    
    If apintShoriStep = 0 Then
        
        '---仕入先発注区分取得
        If Not afGetShiiresakiHacchuKubun(xShiiresakiHacchuKubun) Then
            Exit Sub
        End If
        
        
        '---ワークの削除
        If Not afDeleteWorkData(xintOutputForm) Then
            Exit Sub
        End If
    
        '---ワークの作成
        If afExistsDenshiChobo(xShiiresakiHacchuKubun, xintOutputForm) And apintAjaxShoriMode <> P_CON_AJAX_PUBLISH_MODE Then
            'J_電子帳簿データHF_納品明細書_企業にデータが存在する場合
            '旧フォーマット→S_入出荷予定伝票・S_売上伝票からデータ取得
            '新フォーマット→電子帳簿データが存在する場合→J_電子帳簿データ_納品明細書_企業からデータ取得
            '                電子帳簿データが存在しない場合→S_入出荷予定伝票・S_売上伝票からデータ取得
            If Not afInsertWorkData(xShiiresakiHacchuKubun, xintOutputForm, 1) Then
               Exit Sub
            End If
        Else
            'J_電子帳簿データHF_納品明細書_企業にデータが存在しない場合
            '旧・新フォーマット→S_入出荷予定伝票・S_売上伝票からデータ取得
            If Not afInsertWorkData(xShiiresakiHacchuKubun, xintOutputForm, 0) Then
               Exit Sub
            End If
        End If

        If aplngUriagebiSearchMode <> P_CON_URIAGEBI_SEARCH_MODE_BEFORE_REDUCE Then
            If xintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then

                '伝票別税種別合計情報の取得
                If Not afSelectDenpyoSumInfo(xSumInfo, xintOutputForm) Then
                    Exit Sub
                End If
    
                '伝票別税種別合計情報ごとにワークを更新
                If  Not IsEmpty(xSumInfo) Then
                    If Not afUpdateDenpyoSumData(xSumInfo) Then
                        Exit Sub
                    End If
                End If
            End If
        End If
        

        '---納品先表示ﾌﾗｸﾞの取得
        If Not afGetNohinsakiDispFlg(xblnNohinsakiDispFlg) Then
            Exit Sub
        End If
        
        If apintAjaxShoriMode = P_CON_AJAX_MEISAI_MODE Or xintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
            apintShoriStep = 100
        End If
        
    End If

    Select Case apintAjaxShoriMode 
    Case P_CON_AJAX_PAGEMOVE_MODE, P_CON_AJAX_SELECT_PUBLISH_MODE
    
        '---ワークの更新
        If xSelectFlgTbl <> "" Then
            xSelectFlgTbl    = Split(xSelectFlgTbl,",")
            xKigyoCDTbl      = Split(xKigyoCDTbl,",")
            xDenpyoNumberTbl = Split(xDenpyoNumberTbl,",")
            xTargetTableKubunTbl = Split(xTargetTableKubunTbl,",")
            For xIdx = 0 To UBound(xSelectFlgTbl)
                xTempSelectFlg    = cfTryCInt(xSelectFlgTbl(xIdx),0)
                xTempKigyoCd      = cfTryCLng(xKigyoCDTbl(xIdx),0)
                xTempDenpyoNumber = cfTryCLng(xDenpyoNumberTbl(xIdx),0)
                xTargetTableKubun = cfTryCLng(xTargetTableKubunTbl(xIdx),0)
                If Not afUpdateWorkData(xintOutputForm, xTempSelectFlg, xTempKigyoCd, xTempDenpyoNumber, xTargetTableKubun) Then
                    Exit Sub
                End If
            Next
        End If
    Case P_CON_AJAX_ALL_SELECTED_ON
        'ワークの選択ﾌﾗｸﾞをすべて1に更新
        If Not afUpdateCheckFlgAllToggle(xintOutputForm, 1) Then
            Exit Sub
        End If
    Case P_CON_AJAX_ALL_SELECTED_OFF
        'ワークの選択ﾌﾗｸﾞをすべて0に更新
        If Not afUpdateCheckFlgAllToggle(xintOutputForm, 0) Then
            Exit Sub
        End If
    End Select
    
    Select Case apintShoriStep
    Case 1
        '一覧明細(SVJ_納品明細書)更新～【明細行の追加】
        '---すでに作成された追加行を削除
        If Not afDelete_CreatedData(xintOutputNohinMain) Then
            Exit Sub
        End If
        
        '---SVJ納品明細書のデータ取得
        If Not afGetWkNohinMeisaishoData(xTempArray) Then
            Exit Sub
        End If
        
        '---伝票番号毎に明細行の追加
        For xIdx = 0 To UBound(xTempArray,2)
            xTempKigyoCd        = CLng(xTempArray(0,xIdx))
            xTempTenpoCd        = CInt(xTempArray(1,xIdx))
            xTempBumonCd        = CInt(xTempArray(2,xIdx))
            xTempDenpyoNumber   = CLng(xTempArray(3,xIdx))
            xTempUriageDate     = CStr(xTempArray(4,xIdx))
            xTempNohinDate      = CStr(xTempArray(5,xIdx))
            xTempLastLine       = CInt(xTempArray(6,xIdx))
            xTargetTableKubun   = CInt(xTempArray(7,xIdx))
            
            If Not afInsertMeisaiAddData(xTempKigyoCd, xTempTenpoCd, xTempBumonCd, xTempDenpyoNumber, xTempUriageDate, xTempNohinDate, xTempLastLine, xTargetTableKubun) Then
                Exit Sub
            End If
        Next
        
        
    Case 2
        '一覧明細(SVJ_納品明細書)更新～【伝票計データ作成】
        If Not afInsertDenpyoSumData() Then
            Exit Sub
        End If
        
    Case 3
        '一覧明細(SVJ_納品明細書)更新～【備考データ作成】
        If Not afInsertBikouData() Then
            Exit Sub
        End If
        
        
    Case 4
        '一覧明細(SVJ_納品明細書)更新～【科目計データ作成】
        If xintDispKamokuSum = 1 Then
            '空行データの作成
            If Not afInsertEmptyLine(P_CON_WK_NOHINMEISAI_DISPFLG_EMPTYLINE_KAMOKUSUM) Then
                Exit Sub
            End If
            
            If Not afCreateKamokuData() Then
                Exit Sub
            End If
        End If
        
    Case 5
        '一覧明細(SVJ_納品明細書)更新～【総計データ作成】
        If xintDispAllSum = 1 Then
            '空行データの作成
            If Not afInsertEmptyLine(P_CON_WK_NOHINMEISAI_DISPFLG_EMPTYLINE_ALLSUM) Then
                Exit Sub
            End If
    
            '---仕入先発注区分取得
            If Not afGetShiiresakiHacchuKubun(xShiiresakiHacchuKubun) Then
                Exit Sub
            End If

            '伝票別税種別合計情報の取得
            If Not afSelectDenpyoSumInfo(xSumInfo, xintOutputForm) Then
                Exit Sub
            End If

            If  Not IsEmpty(xSumInfo) Then
                '合計行追加
                If Not afInsertSumDataForTaxRates(xSumInfo, xShiiresakiHacchuKubun) Then
                    Exit Sub
                End If
            End If

            '総計データの作成
            If Not afInsertAllSumData() Then
                Exit Sub
            End If
        End If
        
    Case 6
        '一覧明細(SVJ_納品明細書)更新～【ページ数セット】
        If Not afSetPageNumber() Then
            Exit Sub
        End If
        
    Case 7
        '一覧明細(SVJ_納品明細書)更新～【控データ作成】
        If xintOutputNohinSub = 1 Then
            If xintOutputNohinMain = 1 Then 
                '--*明細 + 控えを出力する場合
                If Not afInsertSubData() Then
                    Exit Sub
                End If
            Else       
                '--*控えのみを出力する場合
                If Not afUpdateMainData_ToSubData() Then
                    Exit Sub
                End If
            End If
            
        End If
        
    Case 8
        '一覧明細(SVJ_納品明細書)更新～【FC企業関連データ更新】
        If Not afUpdateFCKigyoData() Then
            Exit Sub
        End If
        
        apintShoriStep = 100
    End Select
    
    If apintShoriStep < 100 Then
        apintShoriStep = apintShoriStep + 1
        apintKensaku = P_CON_MEISAI_KENSAKU_WAIT
        Exit Sub
    Else

        '情報の再セット(検索モードが変わっているかもしれないので)
        asSetUriageSearchInfo()

    End If
    
    Select Case apintAjaxShoriMode
    Case P_CON_AJAX_MEISAI_MODE, P_CON_AJAX_PAGEMOVE_MODE, _
           P_CON_AJAX_ALL_SELECTED_ON, P_CON_AJAX_ALL_SELECTED_OFF
    '▼明細表示時
        '--ワークテーブルのデータを取得
        If xintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
            If Not afCreateSQL_Meisai_Normal() Then
                Exit Sub
            End If
            
            '---ラベルの設定
            apstrUriageDateLbl = "売上日"
        Else
            If Not afCreateSQL_Meisai_FourDenpyo() Then
                Exit Sub
            End If
            
            '---特別変換ラベルの取得
            '売上日
            If Not afGetSpecialLbl(P_CON_LABEL_TYPE_URIAGEBI, apstrUriageDateLbl) Then
                Exit Sub
            End If 
        
        End If
    Case P_CON_AJAX_PUBLISH_MODE, P_CON_AJAX_SELECT_PUBLISH_MODE
    '▼帳票発行時
        
	    '== 操作監視履歴（検索開始）==
	    if PG_KANSHI="ON" then
		    call cfSrchWriteLog(false,apstrWkCreateTime)
	    end if
        
        '--J_電子帳簿データHF_納品明細書_仕入先・J_電子帳簿データMF_納品明細書_仕入先を登録する
        If apDenshiChoboFlg Then
            Dim xTargetTable
            Dim xSubQuery
            'サブクエリの取得
            For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
                If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
                    xSubQuery = afGetSubQuery_ForPrc(xintOutputForm)
                    Exit For
                End If
            Next
      
            'PJ_電子帳簿データ_納品明細書_仕入先を呼び出し
            If Not afExecProcedure(xSubQuery) Then
                Exit Sub
            End If

        End If
        
        '--伝票発行情報を更新する
        '▼▼トランザクション開始▼▼
        objConn.begintrans
        
        '---S_売上伝票HFの更新
        If Not afUpdateDenpyoPublishKubun(P_CON_DENPYO_TABLE_URIAGE, xintOutputForm) Then
            objConn.rollbacktrans	'ロールバック
            Exit Sub
        End If
        
        '---S_入出荷予定伝票HFの更新
        If Not afUpdateDenpyoPublishKubun(P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI, xintOutputForm) Then
            objConn.rollbacktrans	'ロールバック
            Exit Sub
        End If
        
        '--ワークテーブルのデータを取得
        If xintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
            If Not afCreateSQL_Publish_Normal() Then
                objConn.rollbacktrans	'ロールバック
                '== 操作監視履歴（検索終了）==
	            If PG_KANSHI="ON" then
		            call cfSrchWriteEndLog(false,apstrWkCreateTime)
	            End If
                Exit Sub
            End If
        Else
            '---特別変換ラベルの取得
            '売上日
            If Not afGetSpecialLbl(P_CON_LABEL_TYPE_URIAGEBI, apstrUriageDateLbl) Then
                objConn.rollbacktrans	'ロールバック
                Exit Sub
            End If 
            '納品日
            If Not afGetSpecialLbl(P_CON_LABEL_TYPE_NOHINBI, apstrNohinDateLbl) Then
                objConn.rollbacktrans	'ロールバック
                Exit Sub
            End If 
            
            If Not afCreateSQL_Publish_FourDenpyo() Then
                objConn.rollbacktrans	'ロールバック
                '== 操作監視履歴（検索終了）==
	            If PG_KANSHI="ON" then
		            call cfSrchWriteEndLog(false,apstrWkCreateTime)
	            End If
                Exit Sub
            End If 
        End If
        
	    objConn.committrans
        '▲▲コミット▲▲
        
        '--帳票発行
        Call asOpenReport()
        
        
	    
    End Select

    apintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
	
End Sub

Function afGetNohinsakiDispFlg(ByRef rblnNohinsakiDispFlg)
'************************************************************************
'*  関数名　　  : Function afGetNohinsakiUseFlg()
'*  機能概要　  : 納品先表示ﾌﾗｸﾞの取得
'*  引数　　　  : ByRef rblnNohinsakiDispFlg : 納品先表示ﾌﾗｸﾞ(IN)
'*  戻り値      : True:成功 False:失敗
'*  備考　　　  :
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Call csMonitorLog("meisai_ajax_search.asp", "afGetNohinsakiDispFlg")
    Set xParameterList = New ParameterList
    
	'SQL文
	xSql = "SELECT [納品先使用ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_発注基本] WITH(NOLOCK) "
	xSql = xSql & " WHERE [企業CD] in ( "
	xSql = xSql & "     SELECT [企業CD] "
	xSql = xSql & "     FROM [SVJ_納品明細書_通常伝票] WITH(NOLOCK) "
	xSql = xSql & "     WHERE [SVJ_納品明細書_通常伝票].[SESSIONID] = ? "
	    Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
	xSql = xSql & "     AND [SVJ_納品明細書_通常伝票].[作成日時] = ? "
	    Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
    xSql = xSql & "     AND [SVJ_納品明細書_通常伝票].[サーバー名] = ? "
	    Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
	xSql = xSql & " )"
	xSql = xSql & " AND [納品先使用ﾌﾗｸﾞ] = 1 "
	xSql = xSql & " GROUP BY [納品先使用ﾌﾗｸﾞ] "
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afGetNohinsakiDispFlg", xSql, xParameterList)
	Select Case cfIsExistData_Param(xSql, xParameterList, "afGetNohinsakiDispFlg(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	Case SQL_DATA_NONE
		rblnNohinsakiDispFlg = False
		afGetNohinsakiDispFlg = True
	Case Else
		'SQL_SUCCESS
		rblnNohinsakiDispFlg = True
		afGetNohinsakiDispFlg = True
	End Select
	Set xParameterList = Nothing
    

End Function

Function afCreateSQL_Meisai_Normal()
'************************************************************************
'*  関数名　　  : Function afCreateSQL_Meisai_Normal()
'*  機能概要　  : 明細取得SQLの作成（単票表示時）
'*  引数　　　  : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考　　　  :
'*  更新履歴    : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afCreateSQL_Meisai_Normal = False
    Call csMonitorLog("meisai_ajax_search.asp", "afCreateSQL_Meisai_Normal")
    Set xParameterList = New ParameterList
    
    xSql = "SELECT * FROM ("
    Dim xTargetTable
    Dim xTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_SINGLE)

        xSql = xSql & " SELECT "
        xSql = xSql & " [企業CD]"
	    xSql = xSql & ",[企業名]"
	    xSql = xSql & ",[伝票番号]"
	    xSql = xSql & ",[店舗CD]"
	    xSql = xSql & ",[店舗名]"
	    xSql = xSql & ",[部門CD]"
	    xSql = xSql & ",[部門名称]"
	    xSql = xSql & ",[合計金額]"
	    xSql = xSql & ",[売上日]"
	    xSql = xSql & ",[発注日]"
	    xSql = xSql & ",[伝票区分]"
	    xSql = xSql & ",[FCｵｰﾅｰ企業優先ﾌﾗｸﾞ]"
	    xSql = xSql & ",[FCｵｰﾅｰ企業CD]"
	    xSql = xSql & ",[FCｵｰﾅｰ企業名]"
	    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
	    xSql = xSql & ",[仕入先名]"
	    xSql = xSql & ",ISNULL([店舗仕入単価設定区分], 0) AS 店舗仕入単価設定区分 "
	    xSql = xSql & ",[納品先名称]"
	    xSql = xSql & ",[伝票発行区分]"
	    xSql = xSql & ",[更新ﾌﾗｸﾞ]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
	    xSql = xSql & ",? AS テーブル区分"
	    Call xParameterList.AddNumeric(xTargetTable, 1, 0)		'テーブル区分… numeric(1,0)
        If aplngDispOrder = P_CON_ORDER_HAISOUROUTE_DENPYO Then
	        xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	        xSql = xSql & ",[表示順用優先順位]"
        End If
	    xSql = xSql & ",[仕入先CD]"
	    xSql = xSql & ",[納品日]"

	    xSql = xSql & " FROM [" & xTable & "] WITH (NOLOCK)"
	    xSql = xSql & " WHERE [SESSIONID] = ? "
	        Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
	    xSql = xSql & "   AND [作成日時]= ? "
	        Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
        xSql = xSql & "   AND [サーバー名]= ? "
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
	    xSql = xSql & " GROUP BY"
	    xSql = xSql & " [企業CD]"
	    xSql = xSql & ",[企業名]"
	    xSql = xSql & ",[伝票番号]"
	    xSql = xSql & ",[店舗CD]"
	    xSql = xSql & ",[店舗名]"
	    xSql = xSql & ",[部門CD]"
	    xSql = xSql & ",[部門名称]"
	    xSql = xSql & ",[合計金額]"
	    xSql = xSql & ",[売上日]"
	    xSql = xSql & ",[発注日]"
	    xSql = xSql & ",[伝票区分]"
	    xSql = xSql & ",[FCｵｰﾅｰ企業優先ﾌﾗｸﾞ]"
	    xSql = xSql & ",[FCｵｰﾅｰ企業CD]"
	    xSql = xSql & ",[FCｵｰﾅｰ企業名]"
	    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
	    xSql = xSql & ",[仕入先名]"
	    xSql = xSql & ",[店舗仕入単価設定区分]"
	    xSql = xSql & ",[納品先名称]"
	    xSql = xSql & ",[伝票発行区分]"
	    xSql = xSql & ",[更新ﾌﾗｸﾞ]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        If aplngDispOrder = P_CON_ORDER_HAISOUROUTE_DENPYO Then
	        xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	        xSql = xSql & ",[表示順用優先順位]"
        End If
	    xSql = xSql & ",[仕入先CD]"
	    xSql = xSql & ",[納品日]"
        If apPdfOutputLoopTo - xTargetTable = 1 Then
            '新旧フォーマット両方が対象かつ、一回目の場合
	        xSql = xSql & " UNION "
        End If
    Next
    
	xSql = xSql & " ) AS TMP_納品明細書_通常伝票 "

    If aplngDispOrder = P_CON_ORDER_HAISOUROUTE_DENPYO Then
	    xSql = xSql & " LEFT JOIN [M_取引設定] WITH (NOLOCK) " 
	    xSql = xSql & " ON  TMP_納品明細書_通常伝票.[企業CD]   = [M_取引設定].[企業CD] " 
	    xSql = xSql & " AND TMP_納品明細書_通常伝票.[仕入先CD] = [M_取引設定].[仕入先CD] " 
    End If
	xSql = xSql & " ORDER BY"
    '検索条件指定の表示順が「配送ルート、企業伝票番号順」の場合は先頭に配送ルートCDおよび優先順位を先頭に持ってくる
    If aplngDispOrder = P_CON_ORDER_HAISOUROUTE_DENPYO Then
	    xSql = xSql & " TMP_納品明細書_通常伝票.[表示順用配送ﾙｰﾄCD],"
	    xSql = xSql & " TMP_納品明細書_通常伝票.[表示順用優先順位],"
    End If
	xSql = xSql & " TMP_納品明細書_通常伝票.[企業CD]"
    If aplngDispOrder = P_CON_ORDER_HAISOUROUTE_DENPYO Then
    '検索条件指定の表示順が「配送ルート、企業伝票番号順」の場合は単票表示であっても４伝票と表示順を合わせる
	    xSql = xSql & ",CASE WHEN [M_取引設定].[FCｵｰﾅｰ企業名称表示区分] = 1 THEN TMP_納品明細書_通常伝票.[FCｵｰﾅｰ企業CD] ELSE 99999999 END "
	    xSql = xSql & ",TMP_納品明細書_通常伝票.[店舗CD]"
	    xSql = xSql & ",TMP_納品明細書_通常伝票.[部門CD]"
	    xSql = xSql & ",TMP_納品明細書_通常伝票.[売上日]"
	    xSql = xSql & ",TMP_納品明細書_通常伝票.[納品日]"
    End If
	xSql = xSql & ",TMP_納品明細書_通常伝票.[伝票番号]"
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afCreateSQL_Meisai_Normal", xSql, xParameterList)
	apintSearchResult = cfMkSearchTbl_Param(xSql,xParameterList,xintDirection,xintMaxCount,xlngRcdNum,apMeisaiListCnt,aparrMeisaiData,"afCreateSQL_Meisai_Normal(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) 
    Select Case apintSearchResult
	    Case SQL_NG
	        Set xParameterList = Nothing
	        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	        Exit Function
	    Case SQL_DATA_NONE
	        Set xParameterList = Nothing
	        apintKensaku = P_CON_MEISAI_KENSAKU_NONE
            Exit Function
        Case Else
            'インデックスの指定
            P_CON_COL_KIGYO_CD                    =  0
            P_CON_COL_KIGYO_NAME                  =  1
            P_CON_COL_DENPYO_NUMBER               =  2
            P_CON_COL_TENPO_CD                    =  3
            P_CON_COL_TENPO_NAME                  =  4
            P_CON_COL_BUMON_CD                    =  5
            P_CON_COL_BUMON_NAME                  =  6
            P_CON_COL_DENPYO_SUM                  =  7
            P_CON_COL_URIAGE_DATE                 =  8
            P_CON_COL_HACCHU_DATE                 =  9
            P_CON_COL_DENPYO_KUBUN                = 10
            P_CON_COL_FC_OWNER_FLG                = 11
            P_CON_COL_FC_OWNER_KIGYO_CD           = 12
            P_CON_COL_FC_OWNER_KIGYO_NAME         = 13
            P_CON_COL_SELECT_FLG                  = 14
            P_CON_COL_SHIIRESAKI_NAME             = 15
            P_CON_COL_TENPO_SHIIRE_TANKA_KUBUN    = 16
            P_CON_COL_NOHINSAKI_NAME              = 17
            P_CON_COL_DENPYO_PUBLISH_KUBUN        = 18
            P_CON_COL_KOUSHIN_FLG                 = 19
            P_CON_COL_HAISOUPATTERN_CD            = 20
            P_CON_COL_HAISOUPATTERN_NAME          = 21
            P_CON_COL_TARGET_TABLE_KUBUN          = 22
            
    End Select
	
	Set xParameterList = Nothing
	
	afCreateSQL_Meisai_Normal = True
    
End Function

Function afCreateSQL_Meisai_FourDenpyo()
'************************************************************************
'*  関数名　　  : Function afCreateSQL_Meisai_FourDenpyo()
'*  機能概要　  : 明細取得SQLの作成（一覧(6行明細×4伝票)表示時）
'*  引数　　　  : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考　　　  :
'*  更新履歴    : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afCreateSQL_Meisai_FourDenpyo = False
    Call csMonitorLog("meisai_ajax_search.asp", "afCreateSQL_Meisai_FourDenpyo1")
    Set xParameterList = New ParameterList
    
    xSql = "SELECT * FROM ("
    Dim xTargetTable
    Dim xTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)

        xSql = xSql & " SELECT  "
        xSql = xSql & " [企業CD]"
	    xSql = xSql & ",[企業名]"
	    xSql = xSql & ",[伝票番号]"
	    xSql = xSql & ",[店舗CD]"
	    xSql = xSql & ",[店舗名]"
	    xSql = xSql & ",[部門CD]"
	    xSql = xSql & ",[部門名称]"
	    xSql = xSql & ",[合計金額]"
	    xSql = xSql & ",[売上日]"
	    xSql = xSql & ",[発注日]"
	    xSql = xSql & ",[納品日]"
	    xSql = xSql & ",[伝票区分]"
	    xSql = xSql & ",[FCｵｰﾅｰ企業優先ﾌﾗｸﾞ]"
	    xSql = xSql & ",[FCｵｰﾅｰ企業CD]"
	    xSql = xSql & ",[FCｵｰﾅｰ企業名]"
	    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
	    xSql = xSql & ",ISNULL(店舗仕入単価設定区分, 0) AS 店舗仕入単価設定区分 "
	    xSql = xSql & ",[伝票発行区分]"
	    xSql = xSql & ",[更新ﾌﾗｸﾞ]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
	    xSql = xSql & ",? AS テーブル区分"
	    Call xParameterList.AddNumeric(xTargetTable, 1, 0)		'テーブル区分… numeric(1,0)

        If aplngDispOrder = P_CON_ORDER_HAISOUROUTE_DENPYO Then
	        xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	        xSql = xSql & ",[表示順用優先順位]"
        End If
	    xSql = xSql & ",[仕入先CD]"

	    xSql = xSql & " FROM [" & xTable & "] WITH (NOLOCK)"
	    xSql = xSql & " WHERE [SESSIONID] = ? "
	        Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
	    xSql = xSql & "   AND [作成日時]= ? "
	        Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
        xSql = xSql & "   AND [サーバー名]= ? "
	        Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
	    xSql = xSql & "   AND [初回登録ﾌﾗｸﾞ]= 1 "

	    xSql = xSql & " GROUP BY"
	    xSql = xSql & " [企業CD]"
	    xSql = xSql & ",[企業名]"
	    xSql = xSql & ",[伝票番号]"
	    xSql = xSql & ",[店舗CD]"
	    xSql = xSql & ",[店舗名]"
	    xSql = xSql & ",[部門CD]"
	    xSql = xSql & ",[部門名称]"
	    xSql = xSql & ",[合計金額]"
	    xSql = xSql & ",[売上日]"
	    xSql = xSql & ",[発注日]"
	    xSql = xSql & ",[納品日]"
	    xSql = xSql & ",[伝票区分]"
	    xSql = xSql & ",[FCｵｰﾅｰ企業優先ﾌﾗｸﾞ]"
	    xSql = xSql & ",[FCｵｰﾅｰ企業CD]"
	    xSql = xSql & ",[FCｵｰﾅｰ企業名]"
	    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
	    xSql = xSql & ",ISNULL(店舗仕入単価設定区分, 0)"
	    xSql = xSql & ",[伝票発行区分]"
	    xSql = xSql & ",[更新ﾌﾗｸﾞ]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        If aplngDispOrder = P_CON_ORDER_HAISOUROUTE_DENPYO Then
	        xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	        xSql = xSql & ",[表示順用優先順位]"
        End If
	    xSql = xSql & ",[仕入先CD]"
        If apPdfOutputLoopTo - xTargetTable = 1 Then
            '新旧フォーマット両方が対象かつ、一回目の場合
	        xSql = xSql & " UNION "
        End If

    Next
    xSql = xSql & " ) AS TMP_納品明細書 "
	xSql = xSql & " LEFT JOIN [M_取引設定] WITH (NOLOCK) " 
	xSql = xSql & " ON  TMP_納品明細書.[企業CD]   = [M_取引設定].[企業CD] " 
	xSql = xSql & " AND TMP_納品明細書.[仕入先CD] = [M_取引設定].[仕入先CD] " 

	xSql = xSql & " ORDER BY"
    '検索条件指定の表示順が「配送ルート、企業伝票番号順」の場合は先頭に配送ルートCDおよび優先順位を先頭に持ってくる
    If aplngDispOrder = P_CON_ORDER_HAISOUROUTE_DENPYO Then
	    xSql = xSql & " TMP_納品明細書.[表示順用配送ﾙｰﾄCD],"
	    xSql = xSql & " TMP_納品明細書.[表示順用優先順位],"
    End If
	xSql = xSql & " TMP_納品明細書.[企業CD]"
	xSql = xSql & ",CASE WHEN [M_取引設定].[FCｵｰﾅｰ企業名称表示区分] = 1 THEN TMP_納品明細書.[FCｵｰﾅｰ企業CD] ELSE 99999999 END "
	xSql = xSql & ",TMP_納品明細書.[店舗CD]"
	xSql = xSql & ",TMP_納品明細書.[部門CD]"
	xSql = xSql & ",TMP_納品明細書.[売上日]"
	xSql = xSql & ",TMP_納品明細書.[納品日]"
	'▼配送ﾊﾟﾀｰﾝで改ﾍﾟｰｼﾞする場合のみ
    If xintKaiPageHaisouPattern = 1 Then
        xSql = xSql & ",TMP_納品明細書.[配送ﾊﾟﾀｰﾝCD]"
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateSQL_Meisai_FourDenpyo2")
    End If
	xSql = xSql & ",TMP_納品明細書.[伝票番号]"
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afCreateSQL_Meisai_FourDenpyo", xSql, xParameterList)
	apintSearchResult = cfMkSearchTbl_Param(xSql,xParameterList,xintDirection,xintMaxCount,xlngRcdNum,apMeisaiListCnt,aparrMeisaiData,"afCreateSQL_Meisai_FourDenpyo(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) 
    Select Case apintSearchResult
	    Case SQL_NG
	        Set xParameterList = Nothing
	        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	        Exit Function
	    Case SQL_DATA_NONE
	        Set xParameterList = Nothing
	        apintKensaku = P_CON_MEISAI_KENSAKU_NONE
            Exit Function
        Case Else
            'インデックスの指定
            P_CON_COL_KIGYO_CD                    =  0
            P_CON_COL_KIGYO_NAME                  =  1
            P_CON_COL_DENPYO_NUMBER               =  2
            P_CON_COL_TENPO_CD                    =  3
            P_CON_COL_TENPO_NAME                  =  4
            P_CON_COL_BUMON_CD                    =  5
            P_CON_COL_BUMON_NAME                  =  6
            P_CON_COL_DENPYO_SUM                  =  7
            P_CON_COL_URIAGE_DATE                 =  8
            P_CON_COL_HACCHU_DATE                 =  9
            P_CON_COL_NOHIN_DATE                  = 10
            P_CON_COL_DENPYO_KUBUN                = 11
            P_CON_COL_FC_OWNER_FLG                = 12
            P_CON_COL_FC_OWNER_KIGYO_CD           = 13
            P_CON_COL_FC_OWNER_KIGYO_NAME         = 14
            P_CON_COL_SELECT_FLG                  = 15
            P_CON_COL_TENPO_SHIIRE_TANKA_KUBUN    = 16
            P_CON_COL_DENPYO_PUBLISH_KUBUN        = 17
            P_CON_COL_KOUSHIN_FLG                 = 18
            P_CON_COL_HAISOUPATTERN_CD            = 19
            P_CON_COL_HAISOUPATTERN_NAME          = 20
            P_CON_COL_TARGET_TABLE_KUBUN          = 21
    End Select
	
	Set xParameterList = Nothing
	
    afCreateSQL_Meisai_FourDenpyo = True

End Function

    
'******
'*----- 帳票出力
'******

Function afGetSubQuery_ForPrc(ByVal vintOutputForm)
'************************************************************************
'*  関数名      : Function afGetSubQuery_ForPrc()
'*  機能概要    : サブクエリ構築
'*  引数        : vintOutputForm : 出力形式(0:単票 1:一覧)(IN)
'*  戻り値      : サブクエリ
'*  備考        : 
'*  更新履歴    : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
    Dim xSql
    Dim xTable

    
    xTable = afGetShoriTargetTableName(P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE, vintOutputForm)

    xSql = ""
    xSql = xSql & " SELECT DISTINCT"
    xSql = xSql & "  企業CD"
    xSql = xSql & " ,伝票番号 AS 企業伝票番号"
    xSql = xSql & " FROM [" & xTable & "] "
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & apstrWkCreateTime & "'"
    xSql = xSql & " AND [サーバー名] = '" & apstrServerName & "'"
    If apintAjaxShoriMode <> P_CON_AJAX_PUBLISH_MODE And apintAjaxShoriMode <> P_CON_AJAX_PUBLISH_FROM_URIAGEDENPYO Then
        xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
    End If

    afGetSubQuery_ForPrc = xSql
    
End Function

Function afExecProcedure(Byval vSubQuery)
'************************************************************************
'*  関数名　　  : Function afExecProcedure(xSubQuery, vGetTable)
'*  機能概要　  : PJ_電子帳簿データ_納品明細書_仕入先を呼び出す
'*  引数　　　  : Byval vSubQuery    : サブクエリ
'*  戻り値      : True:成功 False:失敗
'*  備考　　　  :
'*  更新履歴    : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
Dim apobjCommand
Dim xErrorCd
Dim apstrMessage
Dim xSysDate
Dim xTableFlg
Dim xStrMessage

    afExecProcedure = False

    '作成日時取得
    xSysDate = cfSetdatetime()

    '取得テーブル（0:S_売上伝票、1:S_入出荷予定伝票）フラグ取得
    If xShiiresakiHacchuKubun > 2 Then
        '--*発注区分 > 2 (FAX,未参加)  の場合
        xTableFlg = 1
    Else
        '--*発注区分 < 3 (WEB(DAT),FTP,WEB)の場合
        xTableFlg = 0
    End If


    'ｵﾌﾞｼﾞｪｸﾄ生成
    Set apobjCommand = Server.CreateObject ("ADODB.Command")

    'J_電子帳簿データHF_納品明細書_仕入先・J_電子帳簿データMF_納品明細書_仕入先 登録処理
    With apobjCommand
        'ｺﾈｸﾄ
        Set .ActiveConnection = objConn
        'TimeOut時間の設定
        .CommandTimeout = SQL_TIMEOUT
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = 4
        'ｽﾄｱﾄﾞ名を設定
        .CommandText = "PJ_電子帳簿データ_納品明細書_仕入先"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("R_value",3,4)                              '戻り値
        .Parameters.Append .CreateParameter("createDateTime",200,1,19,xSysDate)         '作成日時
        .Parameters.Append .CreateParameter("userID",200,1,8,apstrLogonUserId)          'ﾕｰｻﾞID 
        .Parameters.Append .CreateParameter("subQuery",200,1,400,vSubQuery)             'サブクエリ
        .Parameters.Append .CreateParameter("getTable",3,1,,xTableFlg)                  '取得テーブル（0:S_売上伝票、1:S_入出荷予定伝票）
        .Parameters.Append .CreateParameter("uriageDateTo",200,1,19,xstrUriagebi_To)    '売上日（To）　検索条件

    
    xStrMessage = " '" &xSysDate & "'  '" & apstrLogonUserId & "'  '" & vSubQuery & "'  '" & xTableFlg & "'  '" & xstrUriagebi_To & "'"
    call csOutputLogTxt("PJ_電子帳簿データ_納品明細書_仕入先",xStrMessage, "Debug","TJR080")

        '実行
        .Execute

        'ｴﾗｰｺｰﾄﾞｾｯﾄ
        If .Parameters("R_Value").Value = "" Then
            xErrorCd = 99
        Else
            xErrorCd = .Parameters("R_Value").Value
        End If

        If xErrorCd <> 0 Then
            apstrMessage = MSG_ERR001
            Call csInsErrLog(1,err.Description)
            Set apobjCommand = Nothing
            afExecProcedure = False
            Exit Function
        End If
        
    End With
    
    Set apobjCommand = Nothing
    
    afExecProcedure = True
        
End Function


'******
'*----- 画面表示用の関数群
'******

Sub asCreateHtml_SearchResultDiv()
'************************************************************************
'*  関数名      : Sub asCreateHtml_SearchResultDiv() 
'*  機能概要    : 検索結果部(divMeisai)のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'************************************************************************
    Dim xTenpoLbl
    Dim xHaisouPatternLbl
    Dim xTemp
    
    If xstrTenpo = "0" Then
        xTenpoLbl = "全ての店舗"
    Else
        xTemp = UBound(Split(xstrTenpo,","))
        xTenpoLbl = cfTryCstr(aparrMeisaiData(P_CON_COL_TENPO_NAME,0)) 
        If xTemp <> 0 Then
            xTenpoLbl = xTenpoLbl & " 他" & xTemp & "店舗"
        End If
    End If
    
    If xstrHaisouPattern = "-999" Then
        xHaisouPatternLbl = "全ての配送パターン"
    Else
        xTemp = UBound(Split(xstrHaisouPattern,","))
        xHaisouPatternLbl = cfTryCstr(aparrMeisaiData(P_CON_COL_HAISOUPATTERN_NAME,0)) 
        If xTemp <> 0 Then
            xHaisouPatternLbl = xHaisouPatternLbl & " 他" & xTemp & "件"
        End If
    End If
        

Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<!--検索実行条件表示部-->
<div id="divMeisai_KensakuJoken" class="divKensakuFrame" style="height:auto; width:940px">
<table width="100%">
    <colgruop>
        <col width="140">
		<col width="20">
		<col width="280">
		<col width="100">
		<col width="20">
		<col width="380">
    </colgruop>
    <tr>
        <td>出力形式</td>
        <td>&nbsp;：&nbsp;</td>
        <td colspan="4" class="cell_left"><%=afGetOutputFormName(xintOutputForm)%></td>
    </tr>
    <tr>
        <td><%=apstrUriageDateLbl %></td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=afFormatUriagebi(xstrUriagebi_From) %>&nbsp;～&nbsp;<%=afFormatUriagebi(xstrUriagebi_To) %></td>
        <td>伝票</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=afGetDenpyoFilterName(xintDenpyoFilter) %></td>
    </tr>
<%If xstrHaisouRouteGroupName <> "" And xstrHaisouRouteName <> "" Then %>
    <tr>
        <td>配送ルートグループ</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=xstrHaisouRouteGroupName%></td>
        <td>配送ルート</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=xstrHaisouRouteName%></td>
    </tr>
<%End If %>
    <tr>
        <td>企業名</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=xstrKigyoName %></td>
        <td>店舗名</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=xTenpoLbl %></td>
    </tr>
    <%If xintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then %>
    <tr>
        <td>科目名</td>
        <td>&nbsp;：&nbsp;</td>
        <td colspan="4"><%=xstrKamokuName %></td>
    </tr>
    <%End If %>
    <%If xintOutputForm = P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO Then %>
    <tr>
        <td>出力区分</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=afGetOutputKubunName(xintOutputKubun) %></td>
        <td>控え出力方法</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=afGetOutputOrderName(xintOutputOrder) %></td>
    </tr>
    <%Else %>
    <tr>
        <td>出力区分</td>
        <td>&nbsp;：&nbsp;</td>
        <td colspan="4"><%=afGetOutputKubunName(xintOutputKubun) %></td>
    </tr>
    <%End If %>
    <%If xintOutputForm = P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO Then %>
    <tr>
        <td>表示条件</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=afGetDispJokenLbl(xintDispKamokuSum,xintDispAllSum) %></td>
        <td>出力対象</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=afGetOutputTargetLbl(xintOutputNohinMain,xintOutputNohinSub) %></td>
    </tr>
    <%End If %>
    <tr>
        <td>出力情報（控）</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=cfIIf(xintOutputInfoGyosha = 1,"業者情報（控の商品情報に業者食材CD、業者食材名称を表示）","")%></td>
    </tr>
    <tr>
        <td>配送パターン名</td>
        <td>&nbsp;：&nbsp;</td>
        <td colspan="4"><%=xHaisouPatternLbl %></td>
    </tr>
<%If xstrHaisouRouteGroupName <> "" And xstrHaisouRouteName <> "" Then %>
    <tr>
        <td>表示順</td>
        <td>&nbsp;：&nbsp;</td>
        <td colspan="4"><%=apstrDispOrderLabel %></td>
    </tr>
<%End If %>

</table>
</div>
<br>
<%If aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BOTH Then %>        
    <label class="forMessage">※軽減税率開始日を含む月度以降と、それよりも前の月度は別の帳票として出力します。</label>
<% End If %>
<!--納品先表示ﾌﾗｸﾞ-->
<input type="hidden" id="hidNohinsakiDispFlg" name="hidNohinsakiDispFlg" value = "<%=cfIIf(xblnNohinsakiDispFlg,1,0) %>" >
	<%'Ajaxループ時値保持用hidden項目 %>
<input type="hidden" id="hidUriagebiSearchMode"		            name="hidUriagebiSearchMode"			value="<%cwStr(aplngUriagebiSearchMode)%>">         <%'売上日検索モード「aplngUriagebiSearchMode」 %>
<!--検索条件保存用div-->
<input type="hidden" id="hidOutputForm" name="hidOutputForm" value = "<%=xintOutputForm %>" />
<input type="hidden" id="hidOutputOrder" value="<%=xintOutputOrder %>" />
<input type="hidden" id="hidDispKamokuSum" value="<%=xintDispKamokuSum %>" />
<input type="hidden" id="hidDispAllSum" value="<%=xintDispAllSum %>" />
<input type="hidden" id="hidOutputNohinMain" value="<%=xintOutputNohinMain %>" />
<input type="hidden" id="hidOutputNohinSub" value="<%=xintOutputNohinSub %>" />
<input type="hidden" id="hidOutputInfoGyosha" name="hidOutputInfoGyosha" value = "<%=xintOutputInfoGyosha %>" >
<input type="hidden" id="hidOutputHaisouPattern" value = "<%=xintOutputHaisouPattern %>" />
<input type="hidden" id="hidKaiPageHaisouPattern" value = "<%=xintKaiPageHaisouPattern %>" />
<input type="hidden" id="hidDispOrder" value = "<%=aplngDispOrder %>" />
<!--伝票発行時用読み込みdiv-->
<div id="divMeisai_Preview">
</div>
<!--明細表示部-->
<div id="divMeisai_Meisai">
<%  Call asCreateHtml_PgaeButton()      'ページボタン部のHTML
    Call asCreateHtml_Meisai()         '明細部のHTML
%>
</div>
<%
End Sub

Sub asCreateHtml_WkCreateWaitDiv()
'************************************************************************
'*  関数名      : Sub asCreateHtml_WkCreateWaitDiv() 
'*  機能概要    : ワーク作成処理完了待ち用のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'************************************************************************
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<!--ワーク作成処理待ち判断用-->
<input type="hidden" id="hidShoriStep" value="<%=apintShoriStep %>" />
<input type="hidden" id="hidShoriMode" value="<%=apintAjaxShoriMode %>" />
<input type="hidden" id="hidSessionID" value="<%=apstrSessionID %>" />
	<%'Ajaxループ時値保持用hidden項目 %>
<input type="hidden" id="hidUriagebiSearchMode_Loop"		            name="hidUriagebiSearchMode_Loop"			value="<%cwStr(aplngUriagebiSearchMode)%>">         <%'売上日検索モード「aplngUriagebiSearchMode」 %>
<%If apintAjaxShoriMode = P_CON_AJAX_PUBLISH_MODE Then %>
    <input type="hidden" id="hidWkCreateTime" value="<%=apstrWkCreateTime %>" />
    <input type="hidden" id="hidOutputOrder" value="<%=xintOutputOrder %>" />
    <input type="hidden" id="hidDispKamokuSum" value="<%=xintDispKamokuSum %>" />
    <input type="hidden" id="hidDispAllSum" value="<%=xintDispAllSum %>" />
    <input type="hidden" id="hidOutputNohinMain" value="<%=xintOutputNohinMain %>" />
    <input type="hidden" id="hidOutputNohinSub" value="<%=xintOutputNohinSub %>" />
    <input type="hidden" id="hidOutputInfoGyosha" name="hidOutputInfoGyosha" value = "<%=xintOutputInfoGyosha %>" />
    <input type="hidden" id="hidOutputHaisouPattern" value = "<%=xintOutputHaisouPattern %>" />
    <input type="hidden" id="hidKaiPageHaisouPattern" value = "<%=xintKaiPageHaisouPattern %>" />
    <input type="hidden" id="hidDispOrder" value = "<%=aplngDispOrder %>" />
<%End If %>
<%
End Sub

Sub asCreateHtml_PgaeButton()
'************************************************************************
'*  関数名      : Sub asCreateHtml_PgaeButton() 
'*  機能概要    : ボタン部のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.10.2  No.19_024  納品明細書の検索項目追加2(s-1003) (2次フェーズ) by 藤本
'************************************************************************
    Dim xPage       		'現在ページ
    Dim xPageMax    		'総ページ数
    Dim xVisibleBtnPrev     '前ページボタン・表示ﾌﾗｸﾞ
    Dim xVisibleBtnNext     '次ページボタン・表示ﾌﾗｸﾞ
    Dim xIdx

    '--現在ページ
    xPage = CLng(xlngRcdNum)/CLng(xintMaxCount) + 1
    '--総ページ数
    xPageMax = (CLng(apMeisaiListCnt) + CLng(xintMaxCount) -1 ) \CLng(xintMaxCount)
    '--ボタン表示制御
    If apintSearchResult = BUTTON_BACK Or apintSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apintSearchResult = BUTTON_NEXT Or apintSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
    

'検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<br>
    <div id="divMeisaiPageButtons">
	<table>
	<tr>
		<td colspan="11">
		    <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" id="imgPublish_SelectedData" alt="選択データ出力" class="img_button" style="margin:5px 0px;"
		    onclick="asMeisaiPageRedisplay_Preview(<%=P_CON_AJAX_SELECT_PUBLISH_MODE %>,0,0,15);"/>
	    </td>
	</tr>
	<tr>
	    <td style="width:80px;">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgMeisai_SelectAll" class="img_button"  alt="全選択"
			 onclick = "asClick_ToggleAllCheck(1);" />
		</td>
		<td style="width:80px;">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgMeisai_SelectAll_Cancel" class="img_button"  alt="全選択解除"
			 onclick = "asClick_ToggleAllCheck(0);"/>
		</td>
	    <td style="width:122px;">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_INPAGE %>" id="imgMeisai_SelectAllInPage" class="img_button"  alt="ページ内全選択"
			 onclick = "asClick_ToggleAllCheckInPage(1);" />
		</td>
		<td style="width:150px;">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL_INPAGE %>" id="imgMeisai_SelectAllInPage_Cancel" class="img_button"  alt="ページ内全選択解除"
			 onclick = "asClick_ToggleAllCheckInPage(0);"/>
		</td>
	    <td style="width:40px;">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asPageMove_Meisai(this);" />
		</td>
		<td style="width:40px;">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove_Meisai(this);" />
		</td>
		<td style="width:150px;" class="cell_right">
			<select id="selMeisai_Page" class="selNum4" onchange="asPageMove_Meisai(this);" style="vertical-align:middle;">
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td style="width:75px;" class="cell_left">
			（<% = apMeisaiListCnt %>件）
		</td>
		<td style="width:40px;">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageMove_Meisai(this);" />
		</td>
		<td style="width:40px;">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove_Meisai(this);" />
		</td>
		<td style="width:150px;" class="cell_right">
			表示件数
			<select id="selMeisai_MaxCount" class="selNum3" onchange="asPageMove_Meisai(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<%= aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<!--ページ遷移用hidden項目-->
	<input type="hidden" id="hidShoriStep" value="<%=apintShoriStep %>" />
	<input type="hidden" id="hidRcdNumber" name="hidRcdNumber" value = "<%=xlngRcdNum %>" >
	<input type="hidden" id="hidMaxCount" name="hidMaxCount" value = "<%=xintMaxCount %>" >	
	<input type="hidden" id="hidPageMax" name="hidPageMax" value = "<%=xPageMax %>">
	<input type="hidden" id="hidWkCreateTime" name="hidWkCreateTime" value = "<%=apstrWkCreateTime %>" >
	<input type="hidden" id="hidDataCnt" name="hidDataCnt" value = "<%=UBound(aparrMeisaiData,2) %>"><!--現在表示しているページのデータ件数-->
    <input type="hidden" id="hidShoriMode" value="<%=apintAjaxShoriMode %>" />
	</div>

<%
End Sub

Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai() 
'*  機能概要    : 明細表示画面のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 20.1.29  No.34 店舗価格、本部価格の表示の改修（s-1014）
'************************************************************************
    Dim xIdx
%>
<table class="tbl_radius tbl_shadow tbl_border" style="width:1000px;" name = "table_Main">

	<tr>
        <td class="cell_header cell_center" nowrap>出力</td>
        <td class="cell_header cell_center" nowrap>伝票発行</td>
        <td class="cell_header cell_center" nowrap>伝票No.</td>
        <td class="cell_header cell_center" nowrap>区分</td>
        <td class="cell_header cell_center" nowrap><%=apstrUriageDateLbl %></td>
        <td class="cell_header cell_center" nowrap>企業名</td>
        <td class="cell_header cell_center" nowrap>FCｵｰﾅｰ企業名</td>
        <td class="cell_header cell_center" nowrap>店舗名</td>
        <td class="cell_header cell_center" nowrap>部門名</td>
        <%If xintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then %>
            <%If xblnNohinsakiDispFlg Then
            '▼納品先使用時のみ %>
            <td class="cell_header cell_center" nowrap>納品先名</td>
            <%End If %>
        <%End If %>
        <td class="cell_header cell_center" nowrap>出荷金額</td>
        <td class="cell_header cell_center" nowrap>配送パターン</td>
        <td class="cell_header cell_center" nowrap>伝票起票</td>
    </tr>
    <%For xIdx = 0 To UBound(aparrMeisaiData,2)%>
    <!--明細-->
    <tr>
        <!--出力-->
        <td class = "cell_field cell_center" nowrap>
            <input type="checkbox" id="chkSelect<%=xIdx%>"         class ="MeisaiCheckBox" value="1" 
            <% = cfCompareToChecked(cfTryCInt(aparrMeisaiData(P_CON_COL_SELECT_FLG,xIdx),0),1) %>
            onchange = "asOnChange_MeisaicheckBox(<%=xIdx%>);">
            <input type ="hidden"  id ="hidChangeFlg<%=xIdx %>"    class ="MeisaiChangeFlg"      value= "0">
            <input type ="hidden"  id ="hidDenpyoNumber<%=xIdx %>" class ="MeisaiDenpyoNumber"
             value= "<%=Right("00000000" & aparrMeisaiData(P_CON_COL_DENPYO_NUMBER,xIdx),8) %>" />
            <input type ="hidden"  id ="hidKigyoCD<%=xIdx %>"      class ="MeisaiKigyoCD"
             value= "<%=Right("00000000" & aparrMeisaiData(P_CON_COL_KIGYO_CD,xIdx),8) %>" />
            <input type ="hidden"  id ="hidTargetTableKubun_<%cwStr(xIdx) %>" class ="MeisaiTargetTableKubun"
             value= "<%cwStr(aparrMeisaiData(P_CON_COL_TARGET_TABLE_KUBUN,xIdx)) %>" />
        </td>
        <!--伝票発行-->
        <td class = "cell_field cell_center" nowrap>
            <%=cfIIf(cfTryCInt(aparrMeisaiData(P_CON_COL_DENPYO_PUBLISH_KUBUN,xIdx),0)=1,"済","") %>
        </td>
        <!--伝票No.-->
        <td class = "cell_field cell_right" nowrap>
            <%=aparrMeisaiData(P_CON_COL_DENPYO_NUMBER,xIdx) %>
        </td>
        <!--区分-->
        <td class = "cell_field cell_center" nowrap>
            <%=afGetDenpyoKubunLbl(aparrMeisaiData(P_CON_COL_DENPYO_KUBUN,xIdx)) %>
        </td>
        <!--売上日-->
        <td class = "cell_field cell_center" nowrap>
            <%=Right(cfTryCStr(aparrMeisaiData(P_CON_COL_URIAGE_DATE,xIdx)),5) %>
        </td>
        <!--企業名-->
        <td class="cell_field cell_left" nowrap>
            <%=aparrMeisaiData(P_CON_COL_KIGYO_NAME,xIdx) %>
        </td>
        <!--FCｵｰﾅｰ企業名-->
        <td class="cell_field cell_left" nowrap>
            <%=cfIIf(cfTryCInt(aparrMeisaiData(P_CON_COL_FC_OWNER_FLG,xIdx),0) = 1,aparrMeisaiData(P_CON_COL_FC_OWNER_KIGYO_NAME,xIdx),"") %>
        </td>
        <!--店舗名-->
        <td class="cell_field cell_left" nowrap>
            <%=aparrMeisaiData(P_CON_COL_TENPO_NAME,xIdx) %>
        </td>
        <!--部門名-->
        <td class="cell_field cell_left" nowrap>
            <%=aparrMeisaiData(P_CON_COL_BUMON_NAME,xIdx) %>
        </td>
        <%If xblnNohinsakiDispFlg Then
        '▼納品先使用時のみ %>
        <!--納品先名-->
        <td class="cell_field cell_left" nowrap>
            <%=aparrMeisaiData(P_CON_COL_NOHINSAKI_NAME,xIdx) %>
        </td>
        <%End If %>
        <!--出荷金額-->
        <td class = "cell_field cell_right" nowrap>
            <%=cfIIf(cfTryCInt(aparrMeisaiData(P_CON_COL_TENPO_SHIIRE_TANKA_KUBUN,xIdx),0) <> 1,aparrMeisaiData(P_CON_COL_DENPYO_SUM,xIdx),"") %>           
        </td>
        <!--配送ﾊﾟﾀｰﾝ-->
        <td class="cell_field cell_left" nowrap>
            <%=aparrMeisaiData(P_CON_COL_HAISOUPATTERN_NAME,xIdx) %>
        </td>
        <!--伝票起票-->
        <td class = "cell_field cell_center" nowrap>
            <%=afGetDenpyoKihyoLbl(xIdx) %>
        </td>
    </tr>
    <%Next%>
</table>
<%
End Sub


'******
'*----- 変換系の関数群（DBアクセスなし）
'******
Function afGetOutputFormName(ByVal vintOutputForm)
'************************************************************************
'*  関数名      : Function afGetOutputFormName()
'*  機能概要    : 出力形式の名称を返却する
'*  引数        : ByVal vintOutputForm : 出力形式(IN)
'*  戻り値      : 出力形式の名称
'*  備考        : 
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'************************************************************************
	Select Case vintOutputForm
	Case P_CON_OUTPUT_FORM_MEISAI_SINGLE
		afGetOutputFormName = "単票(6行明細)"
	Case P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO
		afGetOutputFormName = "一覧(6行明細×4伝票)"
	End Select
End Function

Function afFormatUriagebi(ByVal vstrUriagebi)
'************************************************************************
'*  関数名      : Function afFormatUriagebi()
'*  機能概要    : 売上日のフォーマット処理(YYYY年MM月DD日(曜日)に変換)
'*  引数        : ByVal vstrUriagebi : 売上日(IN)
'*  戻り値      : 日付のフォーマット済み文字列
'*  備考        : 
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'************************************************************************
    afFormatUriagebi = left(vstrUriagebi,4) & "年" & mid(vstrUriagebi,6,2) & "月" & right(vstrUriagebi,2) & "日("
    afFormatUriagebi = afFormatUriagebi & WeekDayName(Weekday(vstrUriagebi), True) & ")"

End Function

Function afGetOutputKubunName(ByVal vintOutputKubun)
'************************************************************************
'*  関数名      : Function afGetOutputKubunName()
'*  機能概要    : 出力区分の名称を返却する
'*  引数        : ByVal vintOutputKubun : 出力区分(IN)
'*  戻り値      : 出力区分の名称
'*  備考        : 
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'************************************************************************
	Select Case vintOutputKubun
	Case P_CON_OUTPUT_KUBUN_FIXED
		afGetOutputKubunName = "確定分のみ"
	Case P_CON_OUTPUT_KUBUN_ALL
		afGetOutputKubunName = "全て"
	End Select
End Function

Function afGetOutputOrderName(ByVal vintOutputOrder)
'************************************************************************
'*  関数名      : Function afGetOutputOrderName()
'*  機能概要    : 控え出力方法の名称を返却する
'*  引数        : ByVal vintOutputOrder : 控え出力方法(IN)
'*  戻り値      : 控え出力方法の名称
'*  備考        : 
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'************************************************************************
	Select Case vintOutputOrder
	Case P_CON_OUTPUT_ORDER_DENPYO
		afGetOutputOrderName = "伝票毎"
	Case P_CON_OUTPUT_ORDER_MAIN_SUB
		afGetOutputOrderName = "最後にまとめる"
	End Select
End Function

Function afGetDispJokenLbl(ByVal vintKamokuSum, ByVal vintAllSum)
'************************************************************************
'*  関数名      : Function afGetDispJokenLbl()
'*  機能概要    : 表示条件のラベルを返却する
'*  引数        : ByVal vintKamokuSum : 科目計出力(IN)
'*              : ByVal vintAllSum    : 総計出力(IN)
'*  戻り値      : 表示条件のラベル
'*  備考        : 
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'************************************************************************
	afGetDispJokenLbl = cfIIf(vintKamokuSum = 1,"科目計出力","")
	If vintAllSum = 1 Then
	    afGetDispJokenLbl = afGetDispJokenLbl & cfIIf(afGetDispJokenLbl = "","総計出力","、総計出力")
	End If
End Function

Function afGetOutputTargetLbl(ByVal vintNohinMain, ByVal vintNohinSub)
'************************************************************************
'*  関数名      : Function afGetOutputTargetLbl()
'*  機能概要    : 出力対象のラベルを返却する
'*  引数        : ByVal vintNohinMain : 納品明細書(IN)
'*              : ByVal vintNohinSub  : 納品明細書（控）(IN)
'*  戻り値      : 出力対象のラベル
'*  備考        : 
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'************************************************************************
	afGetOutputTargetLbl = cfIIf(vintNohinMain = 1,"納品明細書","")
	If vintNohinSub = 1 Then
	    afGetOutputTargetLbl = afGetOutputTargetLbl & cfIIf(afGetOutputTargetLbl = "","納品明細書（控）","、納品明細書（控）")
	End If
End Function

Function afGetDenpyoKubunLbl(ByVal vintDenpyoKubun)
'************************************************************************
'*  関数名      : Function afGetDenpyoKubunLbl()
'*  機能概要    : 伝票区分のラベルを返却する
'*  引数        : ByVal vintDenpyoKubun : 伝票区分(IN)
'*  戻り値      : 伝票区分のラベル
'*  備考        : 伝票区分が返品(=1)の場合のみ表示する
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'************************************************************************
    If cfTryCInt(vintDenpyoKubun,0) = P_CON_DENPYO_KUBUN_HENPIN Then
        afGetDenpyoKubunLbl = "返品"
    Else
        afGetDenpyoKubunLbl = ""
    End If
    
End Function

Function afGetDenpyoKihyoLbl(ByVal vIndex)
'************************************************************************
'*  関数名      : Function afGetDenpyoKihyoLbl()
'*  機能概要    : 伝票起票のラベルを返却する
'*  引数        : ByVal vIndex : インデックス(IN)
'*  戻り値      : 伝票起票のラベル
'*  備考        : 
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'************************************************************************
	Dim xTemp
	
	If cfTryCstr(aparrMeisaiData(P_CON_COL_HACCHU_DATE,vIndex)) = "" Then
	    Select Case cfTryCInt(aparrMeisaiData(P_CON_COL_KOUSHIN_FLG,vIndex),0)
	    Case P_CON_KOUSHIN_FLG_SHIIRESAKI
	        xTemp = "自社"
	    Case P_CON_KOUSHIN_FLG_KIGYO
	        xTemp = "企業"
	    End Select
	    
	Else
	    xTemp = ""
	End If
	
	afGetDenpyoKihyoLbl = xTemp
	
End Function

Function afFormatKingaku(ByVal vcurKingaku)
'************************************************************************
'*  関数名      : Function afFormatKingaku()
'*  機能概要    : 金額のフォーマット処理
'*  引数        : ByVal vcurKingaku : 金額
'*  戻り値      : 金額のフォーマット済み文字列
'*  備考        : 
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'************************************************************************
	afFormatKingaku = FormatNumber(vcurKingaku, 0, -1, 0, -1)
End Function

Function afGetDenpyoFilterName(ByVal vintDenpyoFilter)
'************************************************************************
'*  関数名      : Function afGetDenpyoFilterName()
'*  機能概要    : 伝票の名称を返却する
'*  引数        : ByVal vintDenpyoFilter : 伝票(IN)
'*  戻り値      : 伝票の名称
'*  備考        : 
'*  更新履歴　  : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'************************************************************************
	Select Case vintDenpyoFilter
	Case P_CON_DENPYO_FILTER_ALL
		afGetDenpyoFilterName = "全伝票"
	Case P_CON_DENPYO_FILTER_ORDER_INPUT
		afGetDenpyoFilterName = "発注入力分"
    Case P_CON_DENPYO_FILTER_NEW
		afGetDenpyoFilterName = "新規伝票(追加伝票+返品伝票)"
    Case P_CON_DENPYO_FILTER_ADD
		afGetDenpyoFilterName = "追加伝票"
    Case P_CON_DENPYO_FILTER_RETURNS
		afGetDenpyoFilterName = "返品伝票"
	End Select
End Function
%>
