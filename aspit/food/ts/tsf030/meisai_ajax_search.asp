<%@ Language=VBScript %>
<% Option Explicit %>
<%
'<!-- meisai_ajax_search.asp -->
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->					
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->				
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->				
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf030/const.asp"-->
<!--#INCLUDE FILE="../tsf030/default_vbs.asp"-->
<!--#INCLUDE FILE="../tsf030/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tsf030/meisai_ajax_search_html.asp"-->
<!--#INCLUDE FILE="../tsf030/meisai_ajax_search_html_softmerit.asp"-->
<!--#INCLUDE FILE="../tsf030/meisai_ajax_search_html_tablet.asp"-->
<!--#INCLUDE FILE="../tsf030/meisai_ajax_search_html_smartphone.asp"-->

<!--#INCLUDE FILE="../tsf030/UserActionLog.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->

<%

'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理(初期画面、複写画面共通)
'*  備考        : 
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev.14.4.23  gsf030遷移対応 by 樋野
'*              : Rev 14.9.24  タイムアウトエラー対応 by 内田
'*              : Rev 14.10.16 ログ出力対応 by yamamura
'*              : Rev.15.4.16  伝票検索実行時、検品済伝票は対象としない様修正 by tamura
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.3.18  CPU負荷軽減のため、発注入力更新ワークSQL分割 by 末永
'*              : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'*              : Rev.17.4.4   No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554)  by 力久
'*              : Rev.17.4.27 No.17_013 タイムアウト・内部エラー改善  by 西野
'*              : Rev.17.8.21 【保守対応】発注差異で絞込時の金額誤り、検品指定時のページ遷移と検品処理において選択した明細が一部無視される不具合対応 （ソフメリ時）（help-1395）by 末永
'*              : Rev.17.10.16【保守対応】同一発注書兼納品書番号に対して備考にNULLと空文字がある場合のエラー対応 by 末永
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 By 石川
'*              : Rev.18.8.28 【保守対応】明細単位にて検索時、同一伝票中に検品済のものがある場合、未検品明細の数量を変更した場合にヘッダと明細で金額差異が発生する不具合を修正  by 末永
'************************************************************************
	'■変数宣言
	Dim xintShukka              '出荷確定
	Dim xintDenpyo				'伝票区分
	Dim xstrShiireDate          '仕入日
	Dim xIntIzenflg             '"以前を含む"ﾌﾗｸﾞ(0:含まない 1:含む)
    Dim xintGyotai              '業態CD
    Dim xstrGyotaiNm            '業態名称
	Dim xintChiku				'地区CD
	Dim xstrChikuNm			    '地区名称 
	Dim xintTenpoIdx            '店舗CD(検索条件で選択した表示順)
    Dim xstrTenpoNm             '店舗名称
	Dim xintBumon				'部門CD
	Dim xstrBumonNm				'部門名称
    Dim xlngShiiresaki          '仕入先CD
    Dim xstrShiiresakiNm        '仕入先名称
	Dim xintHaiso				'配送パターンCD
	Dim xstrHaisoNm			    '配送パターン名称
	Dim xintDenpyoFlg		    '伝票番号検索指定
	Dim xlngDenpyoNo_From		'伝票番号(FROM)
	Dim xlngDenpyoNo_To		    '伝票番号(TO)
	Dim xstrDenpyoNo		    '伝票番号(複数指定)
	Dim xintTekiyo			    '摘要
	Dim xintBiko                '備考
	Dim xintHacchu				'発注差異
    Dim xstrChkDenpyoNo         '検品指定されている伝票番号(カンマ区切り)
    Dim xstrDispDenpyoNo        '画面に表示されている伝票番号(カンマ区切り)
    Dim xstrDispNohinshoNo      '画面に表示されている発注書兼納品書番号(カンマ区切り)

    Dim xKenpinTaishoList()     '検品対象リスト
    Dim xKenpinTaishoCnt        '検品対象件数
    Dim xstrKenpin

    'ソフメリ用変数
    Dim xlngHacchushoNum        '発注書兼納品書No.(値指定)
    Dim xstrHacchushoNumCsv     '発注書兼納品書No.(複数指定)
    Dim xlngHacchushoNumKubun   '発注書兼納品書No.区分
    Dim xstrBiko                '備考
    Dim xlngBikoKubun           '備考区分
    Dim xlngHyojiKubun          '表示方法
    Dim xlngSuryoKubun          '数量表示
    Dim xlngMeisaiCnt           '画面表示明細行数
    Dim xstrDispGyoNo           '画面に表示されている伝票番号の行番号(カンマ区切り)
    Dim xstrChkGyoNo            '検品指定されている伝票番号の行番号(カンマ区切り)
    Dim xstrKenpinChk           '検品選択チェック
    Dim xstrHacchu              '発注数量
    Dim xstrSuryo               '仕入数量
    Dim xstrKingaku             '仕入金額
    Dim xstrTenpoKingaku        '店舗仕入金額
    Dim xstrTeikyoJikanCd       '提供時間CD
    Dim xstrShokushuName        '食種名
    Dim xstrRyoriName           '料理名
    Dim xstrJisshibi            '実施日
    Dim xstrDenpyoNum           '伝票番号
    Dim xstrGyoNum              '行番号
    Dim xarrIsanTbl()           '違算チェックNGリスト
    Dim xlngIsanCnt             '違算チェックNGリスト件数

    Dim xTeikyoJikanTbl()       '提供時間CD選択リスト
    Dim xTeikyoJikanCnt         '提供時間CD選択リスト件数

    Dim xlngSumKingaku          '合計金額

    Dim xstrShiireDate_Jyoken   '検索条件部の仕入年月日+曜日

	Dim xintTekiyoFlg			'摘要非表示フラグ(0:非表示 1:表示)
	Dim xintBikoFlg             '備考非表示フラグ(0:非表示 1:表示)

    Dim xblnZaikoControlFlg     '在庫ｺﾝﾄﾛｰﾙﾏｽﾀ存在ﾌﾗｸﾞ
    Dim xZaikoShimebi           '在庫締日
    Dim xKessanbi               '決算日
    Dim xGatsudoFlg             '月度ﾌﾗｸﾞ
    Dim xZaikoNengetu           '在庫年月
    Dim xintShoriMode           '0:検索実行 1:ページ遷移 2:全選択解除 3:全選択 4:検品処理 5:伝票検索実行

	Dim aplngDispPage			'表示のページ数
	Dim aplngMeisaiDispCnt		'表示件数（明細セレクト）
	Dim aparrDisplayCount(6)	'表示件数セレクト
	aparrDisplayCount(0) = 5
	aparrDisplayCount(1) = 10
	aparrDisplayCount(2) = 15
	aparrDisplayCount(3) = 20
	aparrDisplayCount(4) = 25
	aparrDisplayCount(5) = 50
	aparrDisplayCount(6) = 100

	Dim apintMeisaiAllCnt       '明細全件数
	Dim xListCnt                'レコード件数
	Dim apListTbl()			    '結果が格納される配列
    
    Dim xintPageHoukou          'ページ遷移方向(0:初回 1:次ページ 2:前ページ)
    Dim apintRcdNumber          '検索開始レコード位置(初回0)
    
	Dim objBASP
	Dim xParameterList
	Dim xTemp()
	Dim xIdx


	Call csMonitorLog("meisai_ajax_search.asp", "START")

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfValidateSessionConnection()) Then
		Response.End
	End If

	'--------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------
	Call asRequestDataSet()
    
    Select Case xintShoriMode
    Case 0
        Call csCollectOperationLog("検索実行")
    Case 4
        Call csCollectOperationLog("検品処理")
    Case 5
        Call csCollectOperationLog("伝票表示")
    End Select
    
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
	Select Case apintResult
	Case P_CON_MEISAI_RESULT_ERROR		'エラー発生
		Response.Write("err")
	Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE	'エラー(リトライ可)
		Response.Write("err_retry")
	Case P_CON_MEISAI_RESULT_DATA_NONE	'検索結果無し
		Response.Write("data_none")
	Case P_CON_MEISAI_RESULT_COUNT_OVER '検品件数オーバー
		Response.Write("count_over")
	Case P_CON_MEISAI_INSERT_COUNT_OVER '登録件数オーバー
		Response.Write("insert_count_over")
	Case P_CON_MEISAI_RESULT_SUCCESS,P_CON_MEISAI_ISAN_NG	'検索成功
        If xintShoriMode <> 5  Then
            '検索実行時
            If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
    		    Call asCreateHtml_Meisai_Search_SmartPhone()
            ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then
    		    Call asCreateHtml_Meisai_Search_Tablet()
            Else
                If Not apblnSoftMeritFlg Then
                    Call asCreateHtml_Meisai_Search()
                Else
                    Call asCreateHtml_Meisai_Search_SoftMerit()
                End If
            End If
        End If
	End Select

	Call csMonitorLog("meisai_ajax_search.asp", "END" & vbCrLf)

Sub asRequestDataSet
'************************************************************************
'*  関数名      : Sub asRequestDataSet
'*  機能概要    : 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev.14.4.23  gsf030遷移対応 by 樋野
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'*              : Rev.17.8.21 【保守対応】発注差異で絞込時の金額誤り、検品指定時のページ遷移と検品処理において選択した明細が一部無視される不具合対応 （ソフメリ時）（help-1395）by 末永
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
	Dim xstrRequest

	Call csMonitorLog("meisai_ajax_search.asp", "asRequestDataSet")
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
	apstrSessionID		= Session.SessionID
	apintFcMode			= cfRequestToCLng("intFcMode", 0)
	aplngTenpoCd		= Trim(CStr(Session("wk_BrcCD")))
	apstrKitenDay       = cfRequestToCStr("strKitenDay")
    apintResult         = P_CON_MEISAI_RESULT_ERROR
    apstrLogName        = cfRequestToCStr("strLogName")

    xintShoriMode       = cfRequestToCLng("intShoriMode", 0)

	Set objBASP = Server.CreateObject("BASP21")
	
	If xintShoriMode <> 5 Then
        If xintShoriMode = 0 or xintShoriMode = 6 Then
            '検索実行、仕入伝票で検品処理後
    	    apstrSysDate        = cfSetDatetime()
	    Else
	        apstrSysDate        = cfRequestToCStr("strSysDate")
	    End If
	    xintShukka          = cfRequestToCLng("intShukka", 0)
	    xintDenpyo          = cfRequestToCLng("intDenpyo", 0)
	    xstrShiireDate      = cfRequestToCStr("strShiireDate")
	    xIntIzenflg         = cfRequestToCLng("IntIzenflg", 1)
        If apstrWkComType = CON_TENPO Then
            '店舗ログイン時はログイン名称を設定
            xstrTenpoNm     = Trim(Session("wk_BrcName"))
	    End If
        xintGyotai          = cfRequestToCLng("intGyotai", 0)
	    xintChiku           = cfRequestToCLng("intChiku", 0)
        xintTenpoIdx        = cfRequestToCLng("intTenpo", 0)
	    xintBumon           = cfRequestToCLng("intBumon", 0)
	    xlngShiiresaki      = cfRequestToCLng("lngShiireSaki", 0)
	    xintHaiso           = cfRequestToCLng("intHaiso", 0)
	    xintDenpyoFlg       = cfRequestToCLng("intDenpyoFlg", 0)
	    xlngDenpyoNo_From   = cfRequestToCLng("lngDenpyoNo_From", 0)
	    xlngDenpyoNo_To     = cfRequestToCLng("lngDenpyoNo_To", 99999999)
	    xstrDenpyoNo        = cfRequestToCStr("strDenpyoNo")
	    xintTekiyo          = cfRequestToCLng("intTekiyo", 0)
	    xintBiko            = cfRequestToCLng("intBiko", 0)
	    xintHacchu          = cfRequestToCLng("intHacchu", 0)
	    xintTekiyoFlg       = cfRequestToCLng("intTekiyoFlg", 0)
	    xintBikoFlg         = cfRequestToCLng("intBikoFlg", 0)
	    aplngDispPage		= cfRequestToCLng("lngDispPage", 0)			'-- 表示のページ数
	    aplngMeisaiDispCnt	= cfRequestToCLng("lngMeisaiDispCnt", 0)	'-- 表示件数（明細セレクト）
	    xintPageHoukou      = cfRequestToCLng("intPageHoukou", 0)		'-- ページ遷移方向
        apintRcdNumber      = cfRequestToCLng("intRcdNumber", 0)		'-- 検索開始レコード位置

        '業態名称
	    If xintGyotai = 0 then
            xstrGyotaiNm         = "全ての業態"
        Else
    	    xstrGyotaiNm         = cfRequestToCStrWithBASP("strGyotaiNm", objBASP)
        End If

        '地区名称
	    If xintChiku = 0 then
            xstrChikuNm         = "全ての地区"
        Else
    	    xstrChikuNm         = cfRequestToCStrWithBASP("strChikuNm", objBASP)
        End If

        '部門名称
	    If xintBumon = 0 then
            xstrBumonNm         = "全ての部門"
        Else
    	    xstrBumonNm         = cfRequestToCStrWithBASP("strBumonNm", objBASP)
        End If
        '仕入先名称
        If xlngShiiresaki = 0 Then
    	    xstrShiiresakiNm    = "全ての仕入先"
        Else
    	    xstrShiiresakiNm    = cfRequestToCStrWithBASP("strShiireSakiNm", objBASP)
        End If
        '配送パターン名称
        If xintHaiso = -999 Then
    	    xstrHaisoNm         = "全ての配送ﾊﾟﾀｰﾝ"
        Else
    	    xstrHaisoNm         = cfRequestToCStrWithBASP("strHaisoNm", objBASP)
        End If

        '仕入日
        If xstrShiireDate = "0/0/0" Then
            xstrShiireDate_Jyoken = "指定無し"
        Else
            xstrShiireDate_Jyoken = Left(xstrShiireDate, 4) & "年" & Mid(xstrShiireDate, 6, 2) & "月" & Right(xstrShiireDate, 2) & "日("
            xstrShiireDate_Jyoken = xstrShiireDate_Jyoken & afSelected_YobiGet(Weekday(xstrShiireDate)) & ")"
            If xIntIzenflg = 1 Then
                xstrShiireDate_Jyoken = xstrShiireDate_Jyoken & " 以前を含む"
            End If
        End If
        
        '伝票番号の複数指定に空白行を削除
        xstrDenpyoNo = Replace(xstrDenpyoNo, " ", "")
        Do While InStr(xstrDenpyoNo, ",,") > 0
            xstrDenpyoNo = Replace(xstrDenpyoNo, ",,", ",")
        Loop
        If Left(xstrDenpyoNo, 1) = "," Then
            xstrDenpyoNo = Right(xstrDenpyoNo, Len(xstrDenpyoNo) - 1)
        End If
        If Right(xstrDenpyoNo, 1) = "," Then
            xstrDenpyoNo = Left(xstrDenpyoNo, Len(xstrDenpyoNo) - 1)
        End If
         
        'ページ遷移、検品処理
        If xintShoriMode = 1 or xintShoriMode = 4 Then
            xstrChkDenpyoNo         = cfRequestToCStr("strChkDenpyoNo")
            xstrDispDenpyoNo        = cfRequestToCStr("strDispDenpyoNo")
        End If

        'ソフメリ用変数
        apblnSoftMeritFlg = cfIIf(cfRequestToCLng("lngSoftMeritFlg",0)=1,true,false)
        If apblnSoftMeritFlg Then
            xlngHacchushoNum = cfRequestToCCur("lngHacchushoNum", 0)
            xstrHacchushoNumCsv = cfRequestToCStr("strHacchushoNumCsv")
            xlngHacchushoNumKubun = cfRequestToCLng("lngHacchushoNumKubun", 0)
            xstrBiko = cfRequestToCStrWithBASP("strBiko", objBASP)
            xlngBikoKubun = cfRequestToCLng("lngBikoKubun", 0)
            xlngHyojiKubun = cfRequestToCLng("lngHyojiKubun", 0)
            xlngSuryoKubun = cfRequestToCLng("lngSuryoKubun", 0)
            'ページ遷移、検品処理
            If xintShoriMode = 1 or xintShoriMode = 4 Then
                xlngMeisaiCnt         = cfRequestToCLng("lngMeisaiCnt",0)
                xstrHacchu            = cfRequestToCStr("strHacchuSuryo")
                xstrSuryo             = cfRequestToCStr("strShiireSuryo")
                xstrKingaku           = cfRequestToCStr("strShiireKingaku")
                xstrTenpoKingaku      = cfRequestToCStr("strTenpoShiireKingaku")
                xstrTeikyoJikanCd     = cfRequestToCStr("strTeikyoJikanCd")
                xstrShokushuName      = cfRequestToCStrWithBASP("strShokushuName", objBASP)
                xstrRyoriName         = cfRequestToCStrWithBASP("strRyoriName", objBASP)
                xstrJisshibi          = cfRequestToCStr("strJisshibi")
                xstrDenpyoNum         = cfRequestToCStr("strDenpyoNum")
                xstrDispNohinshoNo    = cfRequestToCStr("strDispNohinshoNo")
                xstrGyoNum            = cfRequestToCStr("strGyoNum")
                If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then
                    xstrChkGyoNo      = cfRequestToCStr("strChkGyoNo")
                    xstrDispGyoNo     = cfRequestToCStr("strDispGyoNo")
                    xstrKenpinChk     = cfRequestToCStr("strKenpinChk")
                End If
            End If
        End If
    Else
        '伝票検索実行
	    xlngDenpyoNo_From   = cfRequestToCLng("lngDenpyoNo_From", 0)
    End If
        	
	Set objBASP = Nothing
	On Error GoTo 0


End Sub

	
Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*  関数名      : Sub asMeisai_Search_ajaxMain
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev.17.4.27 No.17_013 タイムアウト・内部エラー改善  by 西野
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************

	Call csMonitorLog("meisai_ajax_search.asp", "asMeisai_Search_ajaxMain")

    If xintShoriMode <> 5 Then
        '検索実行orページ遷移or全選択or全選択解除
        '----------------------------------------------
        '　店舗CD取得(店舗ログイン時以外)
        '----------------------------------------------				
        If apstrwkComType <> CON_TENPO Then
            If xintTenpoIdx = 0 Then
                xstrTenpoNm = "全ての店舗"
            Else
                If Not(afGetTenpo(aplngTenpoCd, xintTenpoIdx)) Then 
                    Exit Sub
                End If
            End If
        End If

        '提供時間CDリスト取得
        If Not afGetTeikyoJikan() Then
            Exit Sub
        End If

        Select Case xintShoriMode
        Case 1  'ページ遷移時のみ
            '----------------------------------------------
            '　検品対象更新処理
            '----------------------------------------------
            If Not (afWKKoushin()) Then 
                Exit Sub
            End if
        
        Case 2, 3  '全選択解除、全選択時のみ
            '----------------------------------------------
            '　全件検品対象更新処理
            '----------------------------------------------
            If Not (afWKAllChkKoushin(xintShoriMode - 2)) Then 
                Exit Sub
            End if
        
        Case 4  '検品処理
            
            '----------------------------------------------
            '　検品対象更新処理
            '----------------------------------------------
            If Not (afWKKoushin()) Then 
                Exit Sub
            End if

            
            If apblnSoftMeritFlg Then
                If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then
                    If Not (afChkIsan()) Then
                        Exit Sub
                    End If
                End If

                objConn.BeginTrans			'トランザクション

                '----------------------------------------------
                '　S_入出荷予定伝票更新処理(ソフメリ使用時)
                '----------------------------------------------    
                If Not (afUpdateNyushukka()) Then
                    objConn.RollbackTrans           'ロールバック
                    Exit Sub
                End If

                '----------------------------------------------
                '　伝票単位での検品指定ﾌﾗｸﾞ更新処理(ソフメリ使用時)
                '----------------------------------------------
                If Not (afUpdateKenpinFlg()) Then
                    objConn.RollbackTrans           'ロールバック
                    Exit Sub 
                End If

                '----------------------------------------------
                '　検品対象件数取得処理
                '----------------------------------------------
                If Not (afChkKoushin()) Then 
                    objConn.RollbackTrans           'ロールバック
                    Exit Sub
                End if

                '----------------------------------------------
                '　検品処理
                '----------------------------------------------
                If Not (afKoushin()) Then 
                    objConn.RollbackTrans           'ロールバック
                    Exit Sub
                End if         
    
                objConn.CommitTrans		'コミット       
            Else
                '----------------------------------------------
                '　検品対象件数取得処理
                '----------------------------------------------
                If Not (afChkKoushin()) Then 
                    Exit Sub
                End if

                '----------------------------------------------
                '　検品処理
                '----------------------------------------------
                If Not (afKoushin()) Then 
                    Exit Sub
                End if
            End If        



            '作成日時をリセット
            apstrPreSysDate = apstrSysDate
    	    apstrSysDate = cfSetDatetime()
        End Select
        
        Select Case xintShoriMode
        Case 0, 4, 6  '検索実行、検品処理時、仕入伝票で検品処理後のみ
            '----------------------------------------------
            '　WS_未検品一覧削除処理
            '----------------------------------------------
            If Not (afDeleteWKData()) Then 
                Exit Sub
            End if
            '----------------------------------------------
            '　WS_未検品一覧作成処理
            '----------------------------------------------
            If Not (afInsertWKData()) Then 
                Exit Sub
            End if

            If apstrPreSysDate <> "" Then
                If Not afUpdateWkData() Then        
                    Exit Sub
                End If
            End If
        End Select
        
        '----------------------------------------------
        '　検品対象件数取得処理
        '----------------------------------------------
        If Not (afChkKoushin()) Then 
            Exit Sub
        End if
        
        '----------------------------------------------
        '　合計金額算出処理
        '----------------------------------------------
        If Not (afSumKingak()) Then 
            Exit Sub
        End if
        
        '----------------------------------------------
        '　明細表示データ取得処理
        '----------------------------------------------
        If Not apblnSoftMeritFlg Then
            If Not (afSelectWKData()) Then 
                Exit Sub
            End If
        Else
            If Not (afSelectWKData_SoftMerit()) Then 
                Exit Sub
            End If
        End If

    Else
        '伝票検索実行
        If Not (afSearchDenpyoSQL()) Then 
            Exit Sub
        End If
    End If

    If apintResult <> P_CON_MEISAI_ISAN_NG Then
    	apintResult = P_CON_MEISAI_RESULT_SUCCESS
	End If

End Sub

Function afGetTenpo(ByRef rTenpoCd, ByVal vSelectIdx)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗CDを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*              : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetTenpo = False

	Call csMonitorLog("meisai_ajax_search.asp", "afGetTenpo")
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", vSelectIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rTenpoCd = xTempTbl(0, 0)
        xstrTenpoNm = xTempTbl(1, 0)
        
        afGetTenpo = True
    Case SQL_DATA_NONE
        apintResult = P_CON_MEISAI_RESULT_ERROR
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
    End Select
	Set xParameterList = Nothing
	
End Function

Function afInsertWKData()
'************************************************************************
'*  関数名      : Function afInsertWKData()
'*  機能概要    : 明細取得SQLの作成
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev 14.9.24  タイムアウトエラー対応 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'*              : Rev 16.3.18  CPU負荷軽減のため、発注入力更新ワークSQL分割 by 末永
'*              : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'*              : Rev.17.4.4   No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554)  by 力久
'*              : Rev.17.5.16 No.17_013 タイムアウト・内部エラー改善  by 西野
'*              : Rev.17.8.21 【保守対応】発注差異で絞込時の金額誤り、検品指定時のページ遷移と検品処理において選択した明細が一部無視される不具合対応 （ソフメリ時）（help-1395）by 末永
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 By 石川
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
    Dim xInsCnt
    Dim xUpdCnt
    Dim xDelCnt
    Dim xLogTenpoCd
    Dim xDenpyoSeigyoKbn
    Dim xIdx
    Dim xTempArr
    Dim xRetryCnt
    Dim xMaxInsertDataNum       'WS_未検品一覧、WS_未検品一覧ｻﾌﾞへの登録数
    Dim xflgMeisaiCntCheck_Insert
    Dim xflgMeisaiCntCheck_Delete
    xflgMeisaiCntCheck_Insert = False
    xflgMeisaiCntCheck_Delete = False
        
	afInsertWKData = False

    '明細件数の判断タイミングチェックフラグ
    If xlngHyojiKubun = P_CON_HYOJI_KUBUN_HACCHUSHO_TANI and apblnSoftMeritFlg Then
        '(afSelectWKData_SoftMerit内)SELECT時に集計するからワークレコード数でのチェック不可※フラグ不要
    Else
        If CLng(xintHacchu) <> P_CON_HACCHU_ALL Then
            'Delete後にチェック可
            xflgMeisaiCntCheck_Delete = True
        Else
            'Insert後にチェック可
            xflgMeisaiCntCheck_Insert = True
        End If
    End If

	Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData:開始")
	
	If apstrWkComType = CON_TENPO or xintTenpoIdx <> 0 Then
	    xLogTenpoCd = aplngTenpoCd
	Else
	    xLogTenpoCd = "全ての店舗"
	End If

	'操作ログ出力(検索開始)
	Call asPutUserActionLog_Search_Start(xintShukka, xintDenpyo, xstrShiireDate, xIntIzenflg, _
	                                     xLogTenpoCd, xlngShiiresaki, xintBumon, _
	                                     xintTekiyo, xintBiko, xintHacchu, xintHaiso, _
	                                     xintDenpyoFlg, xlngDenpyoNo_From, xlngDenpyoNo_To, xstrDenpyoNo)

	Set xParameterList = New ParameterList

	'伝票制御情報取得
	xSql = " SELECT 伝票制御区分 " 
	xSql = xSql & " FROM M_企業仕入先 "
	xSql = xSql & " WHERE 企業CD = ? "
    xSql = xSql & "   AND 伝票制御区分 IN (2, 3) "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    'ログイン企業CD:Numeric(8, 0)

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xDenpyoSeigyoKbn = 1
    Case SQL_DATA_NONE
        xDenpyoSeigyoKbn = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()

	Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData:登録処理")

    Dim xObjSelectItem

    'サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
	xObjSelectItem.Select_ShiiresakiItem = True
    xObjSelectItem.Select_KigyoItem = True

	'INSERT
    If Not apblnSoftMeritFlg Then
	    xSql = ""
	    xSql = xSql & "INSERT INTO WS_未検品一覧 "
	    xSql = xSql & " (作成日時 "
	    xSql = xSql & " ,SESSIONID "
	    xSql = xSql & " ,サーバー名 "
        xSql = xSql & " ,企業CD "
	    xSql = xSql & " ,仕入日 "
	    xSql = xSql & " ,店舗CD "
	    xSql = xSql & " ,部門CD "
	    xSql = xSql & " ,科目CD "
	    xSql = xSql & " ,仕入先CD "
	    xSql = xSql & " ,仕入先名 "
	    xSql = xSql & " ,伝票番号 "
	    xSql = xSql & " ,発注金額 "
	    xSql = xSql & " ,発注日 "
	    xSql = xSql & " ,検品ﾌﾗｸﾞ "
	    xSql = xSql & " ,出荷確定ﾌﾗｸﾞ "
	    xSql = xSql & " ,買掛締ﾌﾗｸﾞ "
        xSql = xSql & " ,在庫締ﾌﾗｸﾞ "
	    xSql = xSql & " ,仕入先伝票番号 "
	    xSql = xSql & " ,伝票制御区分 "
	    xSql = xSql & " ,伝票区分 "
	    xSql = xSql & " ,備考 "
	    xSql = xSql & " ,摘要設定 "
	    xSql = xSql & " ,発注差異ﾌﾗｸﾞ "
	    xSql = xSql & " ,伝票起票 "
	    xSql = xSql & " ,配送ﾊﾟﾀｰﾝ名 "
        xSql = xSql & " ,精算仕入日 "
	    xSql = xSql & " ) "
	    xSql = xSql & "SELECT "
        If xflgMeisaiCntCheck_Insert Then
            xSql = xSql & " TOP (?) "
            Call xParameterList.AddInteger(P_CON_MAX_MEISAI_DATA_NUM + 1)     '表示可能最大明細数＋1:Integer
        End If
	    xSql = xSql & "  ? "
	    xSql = xSql & " ,? "
        xSql = xSql & " ,? "
        Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
        Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	        'サーバー名…Varchar(20)
	    xSql = xSql & " ,S_入出荷予定伝票HF.企業CD "
	    xSql = xSql & " ,S_入出荷予定伝票HF.仕入日 "
	    xSql = xSql & " ,S_入出荷予定伝票HF.店舗CD "
	    xSql = xSql & " ,S_入出荷予定伝票HF.部門CD "
	    xSql = xSql & " ,S_入出荷予定伝票HF.科目CD "
	    xSql = xSql & " ,S_入出荷予定伝票HF.仕入先CD "
	    xSql = xSql & " ,M_企業仕入先.仕入先略称 "
	    xSql = xSql & " ,S_入出荷予定伝票HF.企業伝票番号 "
	    xSql = xSql & " ,(CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -1 ELSE 1 END) "
        If apstrWkComType = CON_TENPO Then
            '店舗ログイン
    	    xSql = xSql & "     * S_入出荷予定伝票HF.店舗伝票合計金額 AS 発注金額 "
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・店舗・店舗伝票合計金額")
	    Else
	        '本部ログイン
    	    xSql = xSql & "     * S_入出荷予定伝票HF.伝票合計金額 AS 発注金額 "
    	    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・本部・伝票合計金額")
	    End If
	    xSql = xSql & " ,S_入出荷予定伝票HF.発注日 "
	    xSql = xSql & " ,S_入出荷予定伝票HF.検品ﾌﾗｸﾞ "
	    xSql = xSql & " ,CASE WHEN S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "
	    xSql = xSql & "     THEN "
	    xSql = xSql & "         CASE WHEN "
	    xSql = xSql & "             CASE WHEN M_仕入先営業所.営業所CD IS NULL "
	    xSql = xSql & "             THEN M_仕入先.発注区分 "
	    xSql = xSql & "             ELSE M_仕入先営業所.発注区分 "
	    xSql = xSql & "             END >= 3"
	    xSql = xSql & "         THEN 1"
	    xSql = xSql & "         ELSE 0 "
	    xSql = xSql & "         END"
	    xSql = xSql & "     ELSE 1 "		
	    xSql = xSql & "     END AS 出荷確定ﾌﾗｸﾞ"		
	    xSql = xSql & " ,CASE WHEN (買掛締F.年月日 < S_入出荷予定伝票HF.精算仕入日 or 買掛締F.年月日 IS NULL) "
	    xSql = xSql & "     THEN 0 "
	    xSql = xSql & "     ELSE 1 "
	    xSql = xSql & "     END AS 買掛締ﾌﾗｸﾞ "
        xSql = xSql & " ,0 AS 在庫締ﾌﾗｸﾞ"
	    xSql = xSql & " ,S_入出荷予定伝票HF.仕入先伝票番号"
	    '伝票制御区分
	    xSql = xSql & " ,CASE WHEN M_企業仕入先.検品制御区分 = 1 AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "
	    xSql = xSql & "     THEN 1"
	    xSql = xSql & "     ELSE "
        If xDenpyoSeigyoKbn = 1 Then
	        xSql = xSql & "         CASE WHEN S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 1 AND M_企業仕入先.伝票制御区分 > 1 "
	        xSql = xSql & "             THEN "
	        xSql = xSql & "                 CASE WHEN S_入出荷予定伝票HF.伝票合計金額 + S_入出荷予定伝票HF.伝票外税消費税金額 = S_売上伝票HF.伝票合計金額 + S_売上伝票HF.伝票外税消費税金額 AND "
	        xSql = xSql & "                     CASE WHEN M_企業仕入先.締日 >= RIGHT(S_入出荷予定伝票HF.精算仕入日,2) "
	        xSql = xSql & "                         THEN LEFT(S_入出荷予定伝票HF.精算仕入日, 7) "
	        xSql = xSql & "                         ELSE LEFT(CONVERT(VARCHAR, DATEADD(mm, 1, S_入出荷予定伝票HF.精算仕入日), 111), 7) "
	        xSql = xSql & "                         END "
	        xSql = xSql & "                 = CASE WHEN M_企業仕入先.締日 >= RIGHT(S_売上伝票HF.売上日,2) "
	        xSql = xSql & "                     THEN LEFT(S_売上伝票HF.売上日,7) "
	        xSql = xSql & "                     ELSE LEFT(CONVERT(VARCHAR,DATEADD(mm, 1, S_売上伝票HF.売上日), 111), 7) "
	        xSql = xSql & "                     END "
	        xSql = xSql & "                 THEN 0 "
	        xSql = xSql & "                 ELSE 2 "
	        xSql = xSql & "                 END "
	        xSql = xSql & "             ELSE 0 "
	        xSql = xSql & "             END "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・伝票制御区分=1")
        Else
 		    xSql = xSql & " 0 "
 		    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・伝票制御区分<>1")
        End If
	    xSql = xSql & "     END AS 伝票制御区分 "
	    xSql = xSql & " ,S_入出荷予定伝票HF.伝票区分 "
	    xSql = xSql & " ,S_売上伝票HF.備考 "
	    xSql = xSql & " ,S_入出荷予定伝票HF.摘要設定 "
	    xSql = xSql & " ,0 AS 発注差異ﾌﾗｸﾞ "

	    xSql = xSql & " ,CASE WHEN ISNULL(S_入出荷予定伝票HF.発注日, '') = '' "
	    xSql = xSql & "     THEN '新規' "
	    xSql = xSql & "     ELSE '発注' "
	    xSql = xSql & "     END AS 伝票起票 "
	    xSql = xSql & " ,CASE WHEN S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = 0 "
	    xSql = xSql & "     THEN '基本配送' "
	    xSql = xSql & "     ELSE ISNULL(M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称, '') "
	    xSql = xSql & "     END AS 配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & " ,S_入出荷予定伝票HF.精算仕入日 "
	    xSql = xSql & "FROM S_入出荷予定伝票HF WITH(NOLOCK)"

	    xSql = xSql & "LEFT JOIN ("
	    xSql = xSql & " SELECT "
	    xSql = xSql & "      買掛締年月日 AS 年月日 "
	    xSql = xSql & "     ,企業CD "
	    xSql = xSql & "     ,仕入先CD "
	    xSql = xSql & " FROM VK_買掛制御日 "
	    xSql = xSql & " WHERE 企業CD = ? "
	    xSql = xSql & " ) AS 買掛締F "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    'ログイン企業CD:Numeric(8, 0)
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = 買掛締F.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.仕入先CD = 買掛締F.仕入先CD "

        If apstrWkComType <> CON_TENPO Then
            '本部ログイン
            xSql = xSql & "INNER JOIN ( "
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, 0, xintTenpoIdx, xParameterList)
            xSql = xSql & "	) AS WK_選択店舗 "
            xSql = xSql & "     ON  [S_入出荷予定伝票HF].[企業CD] = [WK_選択店舗].[企業CD] "
            xSql = xSql & "     AND [S_入出荷予定伝票HF].[店舗CD] = [WK_選択店舗].[店舗CD] "
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・本部・WK_選択店舗JOIN")
        End If

	    xSql = xSql & "LEFT JOIN M_仕入先 WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.仕入先CD = M_仕入先.仕入先CD "

	    xSql = xSql & "LEFT JOIN M_仕入先営業所 WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.仕入先CD = M_仕入先営業所.仕入先CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.仕入先営業所CD = M_仕入先営業所.営業所CD "

	    xSql = xSql & "LEFT JOIN M_企業仕入先 WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = M_企業仕入先.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.仕入先CD = M_企業仕入先.仕入先CD "

	    xSql = xSql & "LEFT JOIN S_売上伝票HF WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = S_売上伝票HF.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.企業伝票番号 = S_売上伝票HF.企業伝票番号 "

	    xSql = xSql & "LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "

	    xSql = xSql & "LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.仕入先CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD "
	    xSql = xSql & " AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "

	    xSql = xSql & "LEFT JOIN M_店舗 WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = M_店舗.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.店舗CD = M_店舗.店舗CD "

	    xSql = xSql & "WHERE S_入出荷予定伝票HF.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)


	    xSql = xSql & "   AND S_入出荷予定伝票HF.検品ﾌﾗｸﾞ= 0 "
	
	    If xstrShiireDate <> "0/0/0" Then
	    '仕入年月日が指定なし以外の場合、条件追加
	        If xIntIzenflg = 1 Then
	            '以前を含む場合
	            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 <= ? "
	        Else
	            '以前を含まない場合
	            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 = ? "
	        End If
	        Call xParameterList.AddVarchar(xstrShiireDate, 10)	    '仕入年月日…Varchar(10)
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・仕入年月日指定なし")
	    End If

        If xintGyotai <> 0 Then
            '選択業態が全ての業態以外
            xSql = xSql & "   AND M_店舗.業態CD = ? "
            Call xParameterList.AddNumeric(xintGyotai, 4, 0)		    '業態CD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・業態選択時")
        End If

        If xintChiku <> 0 Then
            '選択地区が全ての地区以外
            xSql = xSql & "   AND M_店舗.地区CD = ? "
            Call xParameterList.AddNumeric(xintChiku, 4, 0)		    '地区CD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・地区選択時")
        End If

        If apstrWkComType = CON_TENPO or xintTenpoIdx <> 0 Then
            '店舗ログイン時または、選択店舗が全ての店舗以外
            xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = ? "
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		'店舗CD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・店舗選択時")
        End If
    
        If xintBumon <> 0 Then
            '選択部門が全ての部門以外
            xSql = xSql & "   AND S_入出荷予定伝票HF.部門CD = ? "
            Call xParameterList.AddNumeric(xintBumon, 4, 0)		    '部門CD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・部門選択時")
        End If

        If xlngShiiresaki <> 0 Then
            '選択仕入先が全ての仕入先以外
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = ? "
            Call xParameterList.AddNumeric(xlngShiiresaki, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・仕入先選択時")
        End If

        Select Case xintDenpyoFlg
        Case P_CON_DENPYO_VALUE     '値指定
            If xlngDenpyoNo_From <> 0 Then
                '伝票番号が入力されている場合
                xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号 = ? "
                Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)		'企業伝票番号:Numeric(8, 0)
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・伝票番号値指定")
            End If
        Case P_CON_DENPYO_RANGE     '範囲指定
            xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号 >= ? "
            xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号 <= ? "
            Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)		'企業伝票番号(FROM):Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngDenpyoNo_To, 8, 0)		'企業伝票番号(TO):Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・伝票番号範囲指定")
        Case Else                   '複数指定
            If Trim(xstrDenpyoNo) <> "" Then
                '伝票番号が入力されている場合
                xTempArr = Split(xstrDenpyoNo, ",")
                xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号 IN ("
                For xIdx = 0 To UBound(xTempArr)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
                    Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 8, 0)		'企業伝票番号(TO):Numeric(8, 0)
                Next
                xSql = xSql & ") "
                 Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・伝票番号複数指定")
            End If
        End Select

        '出荷確定
	    Select Case CLng(xintShukka)
        Case P_CON_KAKUTEI_KISAI    '済
	        xSql = xSql & "  AND (S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 1 "
	        xSql = xSql & "     OR CASE WHEN M_仕入先営業所.営業所CD IS NULL "
	        xSql = xSql & "         THEN M_仕入先.発注区分 "
	        xSql = xSql & "         ELSE M_仕入先営業所.発注区分 "
	        xSql = xSql & "         END >= 3) "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・出荷確定済")
        Case P_CON_KAKUTEI_MISAI    '未
	        xSql = xSql & "  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "
	        xSql = xSql & "  AND CASE WHEN M_仕入先営業所.営業所CD IS NULL "
	        xSql = xSql & "         THEN M_仕入先.発注区分 "
	        xSql = xSql & "         ELSE M_仕入先営業所.発注区分 "
	        xSql = xSql & "         END < 3 "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・未出荷")
	    End Select	

        '伝票区分
	    Select Case CLng(xintDenpyo)
        Case P_CON_DENPYO_HENPIN    '返品分のみ
	        xSql = xSql & "  AND S_入出荷予定伝票HF.伝票区分 = 1 "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・伝票区分・返品")
        Case P_CON_DENPYO_SINKI     '新規分のみ
	        xSql = xSql & "  AND (S_入出荷予定伝票HF.発注日 = '' OR S_入出荷予定伝票HF.発注日 IS NULL) "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・伝票区分・新規")
	    End Select	

        '摘要
	    Select Case CLng(xintTekiyo)
        Case P_CON_TEKIYO_ON        '有
	        xSql = xSql & "  AND S_入出荷予定伝票HF.摘要設定 = 1 "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・摘要・有")
        Case P_CON_TEKIYO_OFF       '無
	        xSql = xSql & "  AND S_入出荷予定伝票HF.摘要設定 = 0 "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・摘要・無")
	    End Select	

        '備考
	    Select Case CLng(xintBiko)
        Case P_CON_BIKO_ON          '有
	        xSql = xSql & "  AND ISNULL(S_売上伝票HF.備考, '') <> '' "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・備考・有")
        Case P_CON_BIKO_OFF         '無
	        xSql = xSql & "  AND ISNULL(S_売上伝票HF.備考, '') = '' "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・備考・無")
	    End Select	
    
        '配送パターン
        If xintHaiso <> -999 Then
            '選択配送パターンが全ての配送パターン以外
            xSql = xSql & "  AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = ? "
            Call xParameterList.AddNumeric(xintHaiso, 4, 0)		    '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・配送パターン選択")
        End If

	    Call csSQLMonitorLog("meisai_ajax_search.asp", "WS_未検品一覧登録", xSql, xParameterList)

    Else
    
        'ソフメリ使用時SQL
	    xSql = ""
        xSql = xSql & "INSERT INTO WS_未検品一覧_ｻﾌﾞ "
	    xSql = xSql & " (企業CD "
	    xSql = xSql & " ,SESSIONID "
	    xSql = xSql & " ,作成日時 "
	    xSql = xSql & " ,仕入日 "
	    xSql = xSql & " ,店舗CD "
	    xSql = xSql & " ,部門CD "
	    xSql = xSql & " ,仕入先CD "
	    xSql = xSql & " ,仕入先名 "
	    xSql = xSql & " ,伝票番号 "
	    xSql = xSql & " ,発注日 "
	    xSql = xSql & " ,出荷確定ﾌﾗｸﾞ "
	    xSql = xSql & " ,買掛締ﾌﾗｸﾞ "
        xSql = xSql & " ,在庫締ﾌﾗｸﾞ "
	    xSql = xSql & " ,伝票制御区分 "
	    xSql = xSql & " ,備考 "
	    xSql = xSql & " ,発注差異ﾌﾗｸﾞ "
        xSql = xSql & ",行番号"
        xSql = xSql & ",発注書兼納品書番号"
        xSql = xSql & ",検品指定ﾌﾗｸﾞ"
        xSql = xSql & ",検品ﾌﾗｸﾞ_ｻﾌﾞMF"
        xSql = xSql & ",明細行数"
        xSql = xSql & ",合計金額"
        xSql = xSql & ",店舗合計金額"
        xSql = xSql & ",企業食材CD"
        xSql = xSql & ",企業食材名称"
        xSql = xSql & ",規格"
        xSql = xSql & ",仕入数量"
        xSql = xSql & ",単価単位"
        xSql = xSql & ",単価単位名称"
        xSql = xSql & ",仕入単価"
        xSql = xSql & ",仕入金額"
        xSql = xSql & ",店舗仕入単価"
        xSql = xSql & ",店舗仕入金額"
        xSql = xSql & ",入数"
        xSql = xSql & ",発注数量"
        xSql = xSql & ",発注単位"
        xSql = xSql & ",発注単位名称"
        xSql = xSql & ",提供時間CD"
        xSql = xSql & ",ﾒｰｶｰ"
        xSql = xSql & ",実施日"
        xSql = xSql & ",食種名"
        xSql = xSql & ",料理名"
        xSql = xSql & ",摘要"
        xSql = xSql & ",消費税区分"
        xSql = xSql & ",合計端数処理区分"
        xSql = xSql & ",合計端数桁数"
        xSql = xSql & ",消費税端数処理区分"
        xSql = xSql & ",消費税端数桁数"
        xSql = xSql & ",仕入数量_変更前"
        xSql = xSql & ",サーバー名"
        xSql = xSql & ",伝票区分"
	    xSql = xSql & " ) "
	    xSql = xSql & "SELECT "
        If xflgMeisaiCntCheck_Insert Then
            xSql = xSql & " TOP (?) "
            Call xParameterList.AddInteger(P_CON_MAX_MEISAI_DATA_NUM + 1)     '表示可能最大明細数＋1:Integer
        End If
	    xSql = xSql & "  S_入出荷予定伝票HF.企業CD "
	    xSql = xSql & " ,? "
	    xSql = xSql & " ,? "
        Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	    xSql = xSql & " ,S_入出荷予定伝票HF.仕入日 "
	    xSql = xSql & " ,S_入出荷予定伝票HF.店舗CD "
	    xSql = xSql & " ,S_入出荷予定伝票HF.部門CD "
	    xSql = xSql & " ,S_入出荷予定伝票HF.仕入先CD "
	    xSql = xSql & " ,M_企業仕入先.仕入先略称 "
	    xSql = xSql & " ,S_入出荷予定伝票HF.企業伝票番号 "
	    xSql = xSql & " ,S_入出荷予定伝票HF.発注日 "
	    xSql = xSql & " ,CASE WHEN S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "
	    xSql = xSql & "     THEN "
	    xSql = xSql & "         CASE WHEN "
	    xSql = xSql & "             CASE WHEN M_仕入先営業所.営業所CD IS NULL "
	    xSql = xSql & "             THEN M_仕入先.発注区分 "
	    xSql = xSql & "             ELSE M_仕入先営業所.発注区分 "
	    xSql = xSql & "             END >= 3"
	    xSql = xSql & "         THEN 1"
	    xSql = xSql & "         ELSE 0 "
	    xSql = xSql & "         END"
	    xSql = xSql & "     ELSE 1 "		
	    xSql = xSql & "     END AS 出荷確定ﾌﾗｸﾞ"		
	    xSql = xSql & " ,CASE WHEN (買掛締F.年月日 < S_入出荷予定伝票HF.精算仕入日 or 買掛締F.年月日 IS NULL) "
	    xSql = xSql & "     THEN 0 "
	    xSql = xSql & "     ELSE 1 "
	    xSql = xSql & "     END AS 買掛締ﾌﾗｸﾞ "
        xSql = xSql & " ,0 AS 在庫締ﾌﾗｸﾞ"
	    '伝票制御区分
	    xSql = xSql & " ,CASE WHEN M_企業仕入先.検品制御区分 = 1 AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "
	    xSql = xSql & "     THEN 1"
	    xSql = xSql & "     ELSE "
        If xDenpyoSeigyoKbn = 1 Then
	        xSql = xSql & "         CASE WHEN S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 1 AND M_企業仕入先.伝票制御区分 > 1 "
	        xSql = xSql & "             THEN "
	        xSql = xSql & "                 CASE WHEN S_入出荷予定伝票HF.伝票合計金額 + S_入出荷予定伝票HF.伝票外税消費税金額 = S_売上伝票HF.伝票合計金額 + S_売上伝票HF.伝票外税消費税金額 AND "
	        xSql = xSql & "                     CASE WHEN M_企業仕入先.締日 >= RIGHT(S_入出荷予定伝票HF.精算仕入日,2) "
	        xSql = xSql & "                         THEN LEFT(S_入出荷予定伝票HF.精算仕入日, 7) "
	        xSql = xSql & "                         ELSE LEFT(CONVERT(VARCHAR, DATEADD(mm, 1, S_入出荷予定伝票HF.精算仕入日), 111), 7) "
	        xSql = xSql & "                         END "
	        xSql = xSql & "                 = CASE WHEN M_企業仕入先.締日 >= RIGHT(S_売上伝票HF.売上日,2) "
	        xSql = xSql & "                     THEN LEFT(S_売上伝票HF.売上日,7) "
	        xSql = xSql & "                     ELSE LEFT(CONVERT(VARCHAR,DATEADD(mm, 1, S_売上伝票HF.売上日), 111), 7) "
	        xSql = xSql & "                     END "
	        xSql = xSql & "                 THEN 0 "
	        xSql = xSql & "                 ELSE 2 "
	        xSql = xSql & "                 END "
	        xSql = xSql & "             ELSE 0 "
	        xSql = xSql & "             END "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・伝票制御区分=1")
        Else
 		    xSql = xSql & " 0 "
 		    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・伝票制御区分<>1")
        End If
	    xSql = xSql & "     END AS 伝票制御区分 "
	    xSql = xSql & " ,S_売上伝票HF.備考 "
	    xSql = xSql & " ,0 AS 発注差異ﾌﾗｸﾞ "
        xSql = xSql & ",S_入出荷予定伝票MF.行番号"
        xSql = xSql & ",ISNULL(S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号,0)"

        If xlngHyojiKubun = P_CON_HYOJI_KUBUN_HACCHUSHO_TANI Then
            xSql = xSql & ",0 AS 検品指定ﾌﾗｸﾞ"
            xSql = xSql & ",0 AS 検品ﾌﾗｸﾞ_ｻﾌﾞMF"
            xSql = xSql & ",0 AS 明細行数"
            xSql = xSql & ",(CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -1 ELSE 1 END) "
            If apstrWkComType <> CON_TENPO Then
                xSql = xSql & " * S_入出荷予定伝票MF.仕入金額"
            Else
                xSql = xSql & " * S_入出荷予定伝票MF.店舗仕入金額"
            End If
            xSql = xSql & ",(CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -1 ELSE 1 END) * S_入出荷予定伝票MF.店舗仕入金額"
            xSql = xSql & ",'' AS 企業食材CD"
            xSql = xSql & ",'' AS 企業食材名称"
            xSql = xSql & ",'' AS 規格"
            xSql = xSql & ",0 AS 仕入数量"
            xSql = xSql & ",0 AS 単価単位"
            xSql = xSql & ",'' AS 単価単位名称"
            xSql = xSql & ",0 AS 仕入単価"
            xSql = xSql & ",0 AS 仕入金額"
            xSql = xSql & ",0 AS 店舗仕入単価"
            xSql = xSql & ",0 AS 店舗仕入金額"
            xSql = xSql & ",0 AS 入数"
            xSql = xSql & ",0 AS 発注数量"
            xSql = xSql & ",0 AS 発注単位"
            xSql = xSql & ",'' AS 発注単位名称"
            xSql = xSql & ",0 AS 提供時間CD"
            xSql = xSql & ",'' AS ﾒｰｶｰ"
            xSql = xSql & ",'' AS 実施日"
            xSql = xSql & ",'' AS 食種名"
            xSql = xSql & ",'' AS 料理名"
            xSql = xSql & ",0 AS 摘要"
            xSql = xSql & ",0 AS 消費税区分"
            xSql = xSql & ",0 AS 合計端数処理区分"
            xSql = xSql & ",0 AS 合計端数桁数"
            xSql = xSql & ",0 AS 消費税端数処理区分"
            xSql = xSql & ",0 AS 消費税端数桁数"
        Else
            xSql = xSql & ",CASE WHEN S_入出荷予定伝票ｻﾌﾞMF.検品ﾁｪｯｸﾌﾗｸﾞ= 1 THEN 1"
            xSql = xSql & "      ELSE CASE WHEN S_入出荷予定伝票HF.検品ﾌﾗｸﾞ= 1 THEN 1"
            xSql = xSql & "                ELSE 0 END"
            xSql = xSql & " END AS 検品指定ﾌﾗｸﾞ"
            xSql = xSql & ",CASE WHEN S_入出荷予定伝票ｻﾌﾞMF.検品ﾁｪｯｸﾌﾗｸﾞ= 1 THEN 1"
            xSql = xSql & "      ELSE CASE WHEN S_入出荷予定伝票HF.検品ﾌﾗｸﾞ= 1 THEN 1"
            xSql = xSql & "                ELSE 0 END"
            xSql = xSql & " END AS 検品ﾌﾗｸﾞ_ｻﾌﾞMF"
            xSql = xSql & ",0 AS 明細行数"
            xSql = xSql & ",(CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -1 ELSE 1 END) "
            If apstrWkComType <> CON_TENPO Then
                xSql = xSql & " * S_入出荷予定伝票MF.仕入金額"
            Else
                xSql = xSql & " * S_入出荷予定伝票MF.店舗仕入金額"
            End If
            xSql = xSql & ",(CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -1 ELSE 1 END) * S_入出荷予定伝票MF.店舗仕入金額"
            xSql = xSql & ",S_入出荷予定伝票MF.企業食材CD"
            xSql = xSql & ",'' AS 企業食材名称"
            xSql = xSql & ",'' AS 規格"
            xSql = xSql & ",S_入出荷予定伝票MF.仕入数量"
            xSql = xSql & ",0 AS 単価単位"
            xSql = xSql & ",'' AS 単価単位名称"
            xSql = xSql & ",S_入出荷予定伝票MF.仕入単価"
            xSql = xSql & ",(CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -1 ELSE 1 END) * S_入出荷予定伝票MF.仕入金額"
            xSql = xSql & ",S_入出荷予定伝票MF.店舗仕入単価"
            xSql = xSql & ",(CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN -1 ELSE 1 END) * S_入出荷予定伝票MF.店舗仕入金額"
            xSql = xSql & ",0 AS 入数"
            xSql = xSql & ",S_入出荷予定伝票MF.発注数量"
            xSql = xSql & ",0 AS 発注単位"
            xSql = xSql & ",'' AS 発注単位名称"
            xSql = xSql & ",S_入出荷予定伝票ｻﾌﾞMF.提供時間CD"
            xSql = xSql & ",'' AS ﾒｰｶｰ"
            xSql = xSql & ",S_入出荷予定伝票ｻﾌﾞMF.実施日 AS 実施日"
            xSql = xSql & ",S_入出荷予定伝票ｻﾌﾞMF.食種名 AS 食種名"
            xSql = xSql & ",S_入出荷予定伝票ｻﾌﾞMF.料理名 AS 料理名"
            xSql = xSql & ",CASE WHEN S_売上伝票MF.摘要CD <> 0 OR S_売上伝票MF.摘要文言 <> '' THEN 1 ELSE 0 END AS 摘要"            
            xSql = xSql & ",0 AS 消費税区分"
            xSql = xSql & ",M_企業仕入先.合計端数処理区分 AS 合計端数処理区分"
            xSql = xSql & ",M_企業仕入先.合計端数桁数 AS 合計端数桁数"
            xSql = xSql & ",M_企業仕入先.消費税端数処理区分 AS 消費税端数処理区分"
            xSql = xSql & ",M_企業仕入先.消費税端数桁数 AS 消費税端数桁数"
        End If
        xSql = xSql & ",S_入出荷予定伝票MF.仕入数量 AS 仕入数量_変更前 "
        xSql = xSql & ",? AS サーバー名 "        
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	            'サーバー名…Varchar(20)
        xSql = xSql & ",S_入出荷予定伝票HF.伝票区分 "        
	    xSql = xSql & "FROM S_入出荷予定伝票HF WITH(NOLOCK)"


	    xSql = xSql & "LEFT JOIN ("
	    xSql = xSql & " SELECT "
	    xSql = xSql & "      買掛締年月日 AS 年月日 "
	    xSql = xSql & "     ,企業CD "
	    xSql = xSql & "     ,仕入先CD "
	    xSql = xSql & " FROM VK_買掛制御日 "
	    xSql = xSql & " WHERE 企業CD = ? "
	    xSql = xSql & " ) AS 買掛締F "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    'ログイン企業CD:Numeric(8, 0)
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = 買掛締F.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.仕入先CD = 買掛締F.仕入先CD "

        If apstrWkComType <> CON_TENPO Then
            '本部ログイン
            xSql = xSql & "INNER JOIN ( "
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, 0, xintTenpoIdx, xParameterList)
            xSql = xSql & "	) AS WK_選択店舗 "
            xSql = xSql & "     ON  [S_入出荷予定伝票HF].[企業CD] = [WK_選択店舗].[企業CD] "
            xSql = xSql & "     AND [S_入出荷予定伝票HF].[店舗CD] = [WK_選択店舗].[店舗CD] "
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・本部・WK_選択店舗JOIN")
        End If
	    xSql = xSql & "LEFT JOIN M_仕入先 WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.仕入先CD = M_仕入先.仕入先CD "

	    xSql = xSql & "LEFT JOIN M_仕入先営業所 WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.仕入先CD = M_仕入先営業所.仕入先CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.仕入先営業所CD = M_仕入先営業所.営業所CD "

	    xSql = xSql & "LEFT JOIN M_企業仕入先 WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = M_企業仕入先.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.仕入先CD = M_企業仕入先.仕入先CD "

	    xSql = xSql & "LEFT JOIN S_売上伝票HF WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = S_売上伝票HF.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.企業伝票番号 = S_売上伝票HF.企業伝票番号 "

	    xSql = xSql & "LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "

	    xSql = xSql & "LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.仕入先CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD "
	    xSql = xSql & " AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "

        xSql = xSql & "LEFT JOIN S_入出荷予定伝票MF WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD "
        xSql = xSql & " AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "

        xSql = xSql & "LEFT JOIN S_入出荷予定伝票ｻﾌﾞMF WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞMF.企業CD "
        xSql = xSql & " AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 "
        xSql = xSql & " AND S_入出荷予定伝票MF.行番号 = S_入出荷予定伝票ｻﾌﾞMF.行番号 "

        xSql = xSql & "LEFT JOIN S_売上伝票MF WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票MF.企業CD = S_売上伝票MF.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票MF.企業伝票番号 = S_売上伝票MF.企業伝票番号 "
   	    xSql = xSql & " AND S_入出荷予定伝票MF.行番号 = S_売上伝票MF.行番号 "

	    xSql = xSql & "LEFT JOIN M_店舗 WITH(NOLOCK)"
	    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = M_店舗.企業CD "
	    xSql = xSql & " AND S_入出荷予定伝票HF.店舗CD = M_店舗.店舗CD "

	    xSql = xSql & "WHERE S_入出荷予定伝票HF.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)


	    xSql = xSql & "   AND S_入出荷予定伝票HF.検品ﾌﾗｸﾞ= 0 "
	
	    If xstrShiireDate <> "0/0/0" Then
	    '仕入年月日が指定なし以外の場合、条件追加
	        If xIntIzenflg = 1 Then
	            '以前を含む場合
	            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 <= ? "
	        Else
	            '以前を含まない場合
	            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 = ? "
	        End If
	        Call xParameterList.AddVarchar(xstrShiireDate, 10)	    '仕入年月日…Varchar(10)
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・仕入年月日指定なし")
	    End If

        If xintGyotai <> 0 Then
            '選択業態が全ての業態以外
            xSql = xSql & "   AND M_店舗.業態CD = ? "
            Call xParameterList.AddNumeric(xintGyotai, 4, 0)		    '業態CD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・業態選択時")
        End If

        If xintChiku <> 0 Then
            '選択地区が全ての地区以外
            xSql = xSql & "   AND M_店舗.地区CD = ? "
            Call xParameterList.AddNumeric(xintChiku, 4, 0)		    '地区CD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・地区選択時")
        End If

        If apstrWkComType = CON_TENPO or xintTenpoIdx <> 0 Then
            '店舗ログイン時または、選択店舗が全ての店舗以外
            xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = ? "
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		'店舗CD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・店舗選択")
        End If
    
        If xintBumon <> 0 Then
            '選択部門が全ての部門以外
            xSql = xSql & "   AND S_入出荷予定伝票HF.部門CD = ? "
            Call xParameterList.AddNumeric(xintBumon, 4, 0)		    '部門CD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・部門選択")
        End If

        If xlngShiiresaki <> 0 Then
            '選択仕入先が全ての仕入先以外
            xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = ? "
            Call xParameterList.AddNumeric(xlngShiiresaki, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧登録・仕入先選択")
        End If

        '発注書兼納品書No.

        Select Case CLng(xlngHacchushoNumKubun)
        Case P_CON_HACCHUSHO_NUM_SITEI
            If cfRequestToCStr("lngHacchushoNum") <> "" Then
                xSql = xSql & " AND S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号 = ?"
                Call xParameterList.AddNumeric(xlngHacchushoNum, 12, 0)	'発注書兼納品書番号:Numeric(12, 0)
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・発注書指定")
            End If
        Case P_CON_HACCHUSHO_NUM_MULTI
            If xstrHacchushoNumCsv <> "" Then
                xTempArr = Split(xstrHacchushoNumCsv, ",")
                xSql = xSql & "   AND S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号 IN ("
                For xIdx = 0 To UBound(xTempArr)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
                    Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 12, 0)		'発注書兼納品書番号:Numeric(12, 0)
                Next
                xSql = xSql & ") "
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・発注書複数指定")
            End If
        End Select

        '備考
        If xstrBiko <> "" Then
            Select Case CLng(xlngBikoKubun)
            Case P_CON_BIKO_BUBUN
                xSql = xSql & " AND S_売上伝票HF.備考 LIKE ?"
                Call xParameterList.AddVarchar("%" & xstrBiko & "%", 102)	'備考:Varchar(100)
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・備考部分")
            Case P_CON_BIKO_KANZEN
                xSql = xSql & " AND S_売上伝票HF.備考 = ?"
                Call xParameterList.AddVarchar(xstrBiko, 100)	'備考:Varchar(100)
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・備考完全")
            Case P_CON_BIKO_ZENPOU
                xSql = xSql & " AND S_売上伝票HF.備考 LIKE ?"
                Call xParameterList.AddVarchar(xstrBiko & "%", 101)	'備考:Varchar(100)
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・備考前方")     
            Case P_CON_BIKO_KOUHOU
                xSql = xSql & " AND S_売上伝票HF.備考 LIKE ?"
                Call xParameterList.AddVarchar("%" & xstrBiko, 101)	'備考:Varchar(100)
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・備考後方")
            End Select
        End If

        '出荷確定
	    Select Case CLng(xintShukka)
        Case P_CON_KAKUTEI_KISAI    '済
	        xSql = xSql & "  AND (S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 1 "
	        xSql = xSql & "     OR CASE WHEN M_仕入先営業所.営業所CD IS NULL "
	        xSql = xSql & "         THEN M_仕入先.発注区分 "
	        xSql = xSql & "         ELSE M_仕入先営業所.発注区分 "
	        xSql = xSql & "         END >= 3) "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・出荷確定済")
        Case P_CON_KAKUTEI_MISAI    '未
	        xSql = xSql & "  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "
	        xSql = xSql & "  AND CASE WHEN M_仕入先営業所.営業所CD IS NULL "
	        xSql = xSql & "         THEN M_仕入先.発注区分 "
	        xSql = xSql & "         ELSE M_仕入先営業所.発注区分 "
	        xSql = xSql & "         END < 3 "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・未出荷")
	    End Select	

        '伝票区分
	    Select Case CLng(xintDenpyo)
        Case P_CON_DENPYO_HENPIN    '返品分のみ
	        xSql = xSql & "  AND S_入出荷予定伝票HF.伝票区分 = 1 "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・伝票区分・返品")
        Case P_CON_DENPYO_SINKI     '新規分のみ
	        xSql = xSql & "  AND (S_入出荷予定伝票HF.発注日 = '' OR S_入出荷予定伝票HF.発注日 IS NULL) "
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData: WS_未検品一覧_ｻﾌﾞ登録・伝票区分・新規")
	    End Select	

	    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData:WS_未検品一覧_ｻﾌﾞ登録", xSql, xParameterList)
    End If

    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xInsCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xMaxInsertDataNum = xInsCnt
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()

    'WS_未検品一覧、またはWS_未検品一覧_ｻﾌﾞへの登録件数がオーバーしていないか？
    If xflgMeisaiCntCheck_Insert Then
        If xMaxInsertDataNum > P_CON_MAX_MEISAI_DATA_NUM Then
            apintResult = P_CON_MEISAI_INSERT_COUNT_OVER
            Exit Function
        End If
    End If

    '店舗名・部門名更新
    If Not apblnSoftMeritFlg Then
        
        xSql = ""
        xSql = xSql & "UPDATE WS_未検品一覧 "
        xSql = xSql & "SET  店舗名 = M_店舗.店舗名称 "
        xSql = xSql & "  ,  部門名 = M_部門.部門名称 "
        xSql = xSql & "FROM WS_未検品一覧 "
        xSql = xSql & "LEFT JOIN M_店舗 WITH(NOLOCK)"
	    xSql = xSql & "  ON WS_未検品一覧.企業CD = M_店舗.企業CD "
	    xSql = xSql & " AND WS_未検品一覧.店舗CD = M_店舗.店舗CD "
	    xSql = xSql & " LEFT JOIN M_部門 WITH(NOLOCK)"
	    xSql = xSql & "   ON WS_未検品一覧.企業CD = M_部門.企業CD "
	    xSql = xSql & "  AND WS_未検品一覧.店舗CD = M_部門.店舗CD "
	    xSql = xSql & "  AND WS_未検品一覧.部門CD = M_部門.部門CD "
    	xSql = xSql & "WHERE WS_未検品一覧.SESSIONID = ? "
   	    xSql = xSql & "  AND WS_未検品一覧.作成日時 = ? "
       	xSql = xSql & "  AND WS_未検品一覧.企業CD = ? "
        xSql = xSql & "  AND WS_未検品一覧.サーバー名 = ? "
        Call xParameterList.AddVarchar(apstrSessionID, 20)          'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)            '更新日付…Varchar(19)
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)       'サーバー名…Varchar(20)
    Else
        
        xSql = ""
        xSql = xSql & "UPDATE WS_未検品一覧_ｻﾌﾞ "
        xSql = xSql & "SET  店舗名 = M_店舗.店舗名称 "
        xSql = xSql & "FROM WS_未検品一覧_ｻﾌﾞ "
        xSql = xSql & "LEFT JOIN M_店舗 WITH(NOLOCK)"
	    xSql = xSql & "  ON WS_未検品一覧_ｻﾌﾞ.企業CD = M_店舗.企業CD "
	    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.店舗CD = M_店舗.店舗CD "
    	xSql = xSql & "WHERE WS_未検品一覧_ｻﾌﾞ.SESSIONID = ? "
   	    xSql = xSql & "  AND WS_未検品一覧_ｻﾌﾞ.作成日時 = ? "
       	xSql = xSql & "  AND WS_未検品一覧_ｻﾌﾞ.企業CD = ? "
       	xSql = xSql & "  AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = ? "
        Call xParameterList.AddVarchar(apstrSessionID, 20)          'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)            '更新日付…Varchar(19)
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)       'サーバー名…Varchar(20)
    End If
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData:店舗名・部門名更新", xSql, xParameterList)
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()


    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData:業者食材名等更新処理開始")

    If apblnSoftMeritFlg And xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then
	    xSql = ""
        xSql = xSql & " UPDATE WS_未検品一覧_ｻﾌﾞ"
	    xSql = xSql & " SET 企業食材名称 = SUB_企業店舗食材.業者食材名称 "
	    xSql = xSql & "  ,  規格         = SUB_企業店舗食材.規格 "
	    xSql = xSql & "  ,  単価単位     = SUB_企業店舗食材.単価単位 "
	    xSql = xSql & "  ,  単価単位名称 = WK_単価単位.単位名称 "
	    xSql = xSql & "  ,  入数         = SUB_企業店舗食材.発注入数 "
	    xSql = xSql & "  ,  発注単位     = SUB_企業店舗食材.発注単位 "
	    xSql = xSql & "  ,  発注単位名称 = WK_発注単位.単位名称 "
	    xSql = xSql & "  ,  ﾒｰｶｰ         = SUB_企業店舗食材.自社管理項目 "
	    xSql = xSql & "  ,  消費税区分   = SUB_企業店舗食材.消費税区分 "
        xSql = xSql & " FROM WS_未検品一覧_ｻﾌﾞ"
        xSql = xSql & " LEFT JOIN ("
   	    xSql = xSql & "     SELECT 企業CD,店舗CD,企業食材CD,開始日,終了日,発注入数,業者食材名称,規格,単価単位,発注単位,消費税区分, 自社管理項目"
   	    xSql = xSql & "     FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem) & ") AS WK_企業店舗食材 "
   	    xSql = xSql & "     WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) 'ログイン企業CD:Numeric(8, 0)
   	    xSql = xSql & " ) AS SUB_企業店舗食材 "
   	    xSql = xSql & "  ON WS_未検品一覧_ｻﾌﾞ.企業CD = SUB_企業店舗食材.企業CD "
   	    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.店舗CD = SUB_企業店舗食材.店舗CD "
   	    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.企業食材CD = SUB_企業店舗食材.企業食材CD "
   	    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.仕入日 >= SUB_企業店舗食材.開始日 "
   	    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.仕入日 < SUB_企業店舗食材.終了日 "
        xSql = xSql & "LEFT JOIN M_単位 WK_発注単位 WITH(NOLOCK) "
        xSql = xSql & "  ON SUB_企業店舗食材.発注単位 = WK_発注単位.単位CD "
        xSql = xSql & "LEFT JOIN M_単位 WK_単価単位 WITH(NOLOCK) "
        xSql = xSql & "  ON SUB_企業店舗食材.単価単位 = WK_単価単位.単位CD "
	    xSql = xSql & " WHERE WS_未検品一覧_ｻﾌﾞ.SESSIONID = ? "
   	    xSql = xSql & "  AND WS_未検品一覧_ｻﾌﾞ.作成日時 = ? "
        xSql = xSql & "  AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = ? "    
        Call xParameterList.AddVarchar(apstrSessionID, 20)       'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)         '更新日付…Varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)    'サーバー名…Varchar(20)

        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResult = P_CON_MEISAI_RESULT_ERROR
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()

        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData:業者食材名等更新処理終了")
	End If

	'タイムアウト時間を60に変更
    xParameterList.CommandTimeout = 60

    '在庫ｺﾝﾄﾛｰﾙﾏｽﾀ存在有無チェック
    If Not afCheckZaikoControl() Then
        Exit Function
    End If

    If xblnZaikoControlFlg Then
        '在庫締ﾌﾗｸﾞの更新処理
        xSql = ""
        If Not apblnSoftMeritFlg Then
            xSql = xSql & " UPDATE WS_未検品一覧"
        Else
            xSql = xSql & " UPDATE WS_未検品一覧_ｻﾌﾞ"
        End If
        xSql = xSql & " SET 在庫締ﾌﾗｸﾞ = "

        xSql = xSql & " CASE WHEN EXISTS("
        xSql = xSql & " SELECT * FROM S_入出荷予定伝票MF WITH(NOLOCK)"
        xSql = xSql & "     LEFT JOIN (SELECT ? 企業CD, ? 在庫管理年月)在庫F "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(xZaikoNengetu, 7)            '在庫締日:Varchar(10)
        xSql = xSql & "     ON WS_未検品一覧.企業CD = 在庫F.企業CD"
        xSql = xSql & "     WHERE WS_未検品一覧.企業CD = S_入出荷予定伝票MF.企業CD"
        xSql = xSql & "     AND WS_未検品一覧.伝票番号 = S_入出荷予定伝票MF.企業伝票番号"

        If Not apblnSoftMeritFlg Then
    	    xSql = xSql & "     AND WS_未検品一覧.検品ﾌﾗｸﾞ = 0 "
	        xSql = xSql & "     AND NOT (NOT (dbo.fn_GetGetsudo(WS_未検品一覧.精算仕入日, ?, ?) > "
        Else
    	    xSql = xSql & "     AND WS_未検品一覧.検品指定ﾌﾗｸﾞ = 0 "
	        xSql = xSql & "     AND NOT (NOT (dbo.fn_GetGetsudo(WS_未検品一覧.仕入日, ?, ?) > "
        End If
        Call xParameterList.AddNumeric(xKessanbi, 2, 0)         '決算日:Numeric(2, 0)
        Call xParameterList.AddNumeric(xGatsudoFlg, 1, 0)       '月度ﾌﾗｸﾞ:Numeric(1, 0)
	    If xZaikoShimebi = "" Then
	        xSql = xSql & "                 dbo.fn_GetGetsudo(REPLACE(CONVERT(VARCHAR,GETDATE(),120), '-', '/'), ?, ?) "
            Call xParameterList.AddNumeric(xKessanbi, 2, 0)         '決算日:Numeric(2, 0)
            Call xParameterList.AddNumeric(xGatsudoFlg, 1, 0)       '月度ﾌﾗｸﾞ:Numeric(1, 0)
	        xSql = xSql & "           ) AND NOT (( "
	        xSql = xSql & "                 dbo.fn_GetGetsudo(REPLACE(CONVERT(VARCHAR, GETDATE(), 120), '-', '/'), ?, ?) "
            Call xParameterList.AddNumeric(xKessanbi, 2, 0)         '決算日:Numeric(2, 0)
            Call xParameterList.AddNumeric(xGatsudoFlg, 1, 0)       '月度ﾌﾗｸﾞ:Numeric(1, 0) 
        Else
	        xSql = xSql & "                 LEFT(REPLACE(CONVERT(VARCHAR,DATEADD(m, 2, ?), 120), '-', '/'), 7) "
            Call xParameterList.AddVarchar(xZaikoShimebi+"/01", 10)       '在庫締日:Varchar(10)
	        xSql = xSql & "           ) AND NOT (( "
    	    xSql = xSql & "                 LEFT(REPLACE(CONVERT(VARCHAR, DATEADD(m, 2, ?), 120), '-', '/'), 7) "
            Call xParameterList.AddVarchar(xZaikoShimebi+"/01", 10)       '在庫締日:Varchar(10)
        End If

	    xSql = xSql & "                 < 在庫管理年月) "
	    xSql = xSql & "             AND 在庫管理年月 IS NOT NULL)) "
        xSql = xSql & "        ) THEN 2 ELSE 1 END"

        If Not apblnSoftMeritFlg Then
            xSql = xSql & " FROM WS_未検品一覧 WS_未検品一覧"
        Else
            xSql = xSql & " FROM WS_未検品一覧_ｻﾌﾞ WS_未検品一覧"
        End If

        xSql = xSql & " WHERE WS_未検品一覧.SESSIONID = ?"
        xSql = xSql & " AND WS_未検品一覧.作成日時 = ?"
        xSql = xSql & "  AND WS_未検品一覧.サーバー名 = ? "    
        Call xParameterList.AddVarchar(apstrSessionID, 20)	               'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	               '更新日付…Varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	           'サーバー名…Varchar(20)
        xSql = xSql & " AND EXISTS("
        xSql = xSql & " SELECT * FROM S_入出荷予定伝票MF WITH(NOLOCK)"
        xSql = xSql & "     LEFT JOIN (SELECT ? 企業CD, ? 在庫管理年月)在庫F "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(xZaikoNengetu, 7)            '在庫締日:Varchar(10)
        xSql = xSql & "     ON WS_未検品一覧.企業CD = 在庫F.企業CD"
        xSql = xSql & "     WHERE S_入出荷予定伝票MF.企業CD = WS_未検品一覧.企業CD"
        xSql = xSql & "     AND S_入出荷予定伝票MF.企業伝票番号 = WS_未検品一覧.伝票番号"
        If Not apblnSoftMeritFlg Then
	        xSql = xSql & "     AND WS_未検品一覧.検品ﾌﾗｸﾞ = 0 "
	        xSql = xSql & "     AND NOT (dbo.fn_GetGetsudo(WS_未検品一覧.精算仕入日, ?, ?) "
        Else
	        xSql = xSql & "     AND WS_未検品一覧.検品指定ﾌﾗｸﾞ = 0 "
	        xSql = xSql & "     AND NOT (dbo.fn_GetGetsudo(WS_未検品一覧.仕入日, ?, ?) "
        End If

        Call xParameterList.AddNumeric(xKessanbi, 2, 0)         '決算日:Numeric(2, 0)
        Call xParameterList.AddNumeric(xGatsudoFlg, 1, 0)       '月度ﾌﾗｸﾞ:Numeric(1, 0)
	    xSql = xSql & "             BETWEEN "
	    If xZaikoShimebi = "" Then
	        xSql = xSql & "                 dbo.fn_GetGetsudo(REPLACE(CONVERT(VARCHAR,DATEADD(m, -1 , GETDATE()), 120), '-' , '/'), ?, ?) "
            Call xParameterList.AddNumeric(xKessanbi, 2, 0)         '決算日:Numeric(2, 0)
            Call xParameterList.AddNumeric(xGatsudoFlg, 1, 0)       '月度ﾌﾗｸﾞ:Numeric(1, 0)
            xSql = xSql & "             AND "
	        xSql = xSql & "                 dbo.fn_GetGetsudo(REPLACE(CONVERT(VARCHAR,GETDATE(),120), '-', '/'), ?, ?) "
            Call xParameterList.AddNumeric(xKessanbi, 2, 0)         '決算日:Numeric(2, 0)
            Call xParameterList.AddNumeric(xGatsudoFlg, 1, 0)       '月度ﾌﾗｸﾞ:Numeric(1, 0)
	        xSql = xSql & "           AND ((( "
	        xSql = xSql & "                 dbo.fn_GetGetsudo(REPLACE(CONVERT(VARCHAR, DATEADD(m, -1, GETDATE()), 120), '-', '/'), ?, ?) = 在庫管理年月)"
            Call xParameterList.AddNumeric(xKessanbi, 2, 0)         '決算日:Numeric(2, 0)
            Call xParameterList.AddNumeric(xGatsudoFlg, 1, 0)       '月度ﾌﾗｸﾞ:Numeric(1, 0)
	        xSql = xSql & "             OR ("
	        xSql = xSql & "                 dbo.fn_GetGetsudo(REPLACE(CONVERT(VARCHAR, GETDATE(), 120), '-', '/'), ?, ?)  = 在庫管理年月)) "
            Call xParameterList.AddNumeric(xKessanbi, 2, 0)         '決算日:Numeric(2, 0)
            Call xParameterList.AddNumeric(xGatsudoFlg, 1, 0)       '月度ﾌﾗｸﾞ:Numeric(1, 0)
        Else
	        xSql = xSql & "                 LEFT(REPLACE(CONVERT(VARCHAR,DATEADD(m, 1, ?), 120), '-', '/'), 7) "
            Call xParameterList.AddVarchar(xZaikoShimebi+"/01", 10)       '在庫締日:Varchar(10)
            xSql = xSql & "             AND "
    	    xSql = xSql & "                 LEFT(REPLACE(CONVERT(VARCHAR,DATEADD(m, 2, ?), 120), '-', '/'), 7) "
            Call xParameterList.AddVarchar(xZaikoShimebi+"/01", 10)       '在庫締日:Varchar(10)
	        xSql = xSql & "           AND ((( "
	        xSql = xSql & "                 LEFT(REPLACE(CONVERT(VARCHAR, DATEADD(m, 1, ?), 120), '-', '/'), 7) = 在庫管理年月)"
            Call xParameterList.AddVarchar(xZaikoShimebi+"/01", 10)       '在庫締日:Varchar(10)
    	    xSql = xSql & "             OR ("
	        xSql = xSql & "                 LEFT(REPLACE(CONVERT(VARCHAR, DATEADD(m, 2, ?), 120), '-', '/'), 7)  = 在庫管理年月)) "
            Call xParameterList.AddVarchar(xZaikoShimebi+"/01", 10)       '在庫締日:Varchar(10)
        End If

	    xSql = xSql & "             OR 在庫管理年月 IS NULL)) "
        xSql = xSql & " )"

        Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData:在庫締ﾌﾗｸﾞの更新処理", xSql, xParameterList)

       'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResult = P_CON_MEISAI_RESULT_ERROR
            End If
            Exit Function
        End Select

    End  If

    xParameterList.Clear()

	Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData:発注差異ﾌﾗｸﾞ更新処理")

	'タイムアウト時間を60に変更
    xParameterList.CommandTimeout = 60

    '発注差異ﾌﾗｸﾞの更新処理
	xSql = ""
    If Not apblnSoftMeritFlg Then
        xSql = xSql & " UPDATE WS_未検品一覧"
	    xSql = xSql & " SET 発注差異ﾌﾗｸﾞ = 1 "
	    xSql = xSql & " WHERE WS_未検品一覧.SESSIONID = ? "
   	    xSql = xSql & "  AND WS_未検品一覧.作成日時 = ? "
        xSql = xSql & "  AND WS_未検品一覧.サーバー名 = ? "    
    Else
        xSql = xSql & " UPDATE WS_未検品一覧_ｻﾌﾞ"
	    xSql = xSql & " SET 発注差異ﾌﾗｸﾞ = 1 "
	    xSql = xSql & " WHERE WS_未検品一覧_ｻﾌﾞ.SESSIONID = ? "
   	    xSql = xSql & "  AND WS_未検品一覧_ｻﾌﾞ.作成日時 = ? "
        xSql = xSql & "  AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = ? "    
    End If

    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)	        'サーバー名…Varchar(20)

   	xSql = xSql & "  AND EXISTS("
   	xSql = xSql & "     SELECT * "
   	xSql = xSql & "     FROM ("
   	xSql = xSql & "         SELECT "
	xSql = xSql & "              WK_差異MF.企業CD "
 	xSql = xSql & "             ,WK_差異MF.企業伝票番号 "
 	xSql = xSql & "             ,WK_差異MF.差異ﾌﾗｸﾞ 発注差異数 "
	xSql = xSql & "         FROM ("
   	xSql = xSql & "             SELECT "
   	xSql = xSql & "                  S_入出荷予定伝票MF.企業CD "
   	xSql = xSql & "                 ,S_入出荷予定伝票MF.企業伝票番号 "
   	xSql = xSql & "                 ,CASE WHEN S_入出荷予定伝票MF.発注数量 * ISNULL(SUB_企業店舗食材.発注入数, 1) <> S_入出荷予定伝票MF.仕入数量 "
   	xSql = xSql & "                     THEN 1 "
   	xSql = xSql & "                     ELSE 0 "
   	xSql = xSql & "                     END 差異ﾌﾗｸﾞ "
   	xSql = xSql & "             FROM ("
   	xSql = xSql & "                 SELECT "
   	xSql = xSql & "                      S_入出荷予定伝票MF.企業CD "
    xSql = xSql & "                     ,S_入出荷予定伝票MF.企業食材CD "
    If apblnSoftMeritFlg Then
   	    xSql = xSql & "                 ,S_入出荷予定伝票MF.業者食材CD "
   	End If
    xSql = xSql & "                     ,S_入出荷予定伝票MF.企業伝票番号 "
    xSql = xSql & "                     ,S_入出荷予定伝票MF.発注数量 "
    xSql = xSql & "                     ,S_入出荷予定伝票MF.仕入数量 "
   	xSql = xSql & "                     ,WS_未検品一覧.店舗CD "
    If Not apblnSoftMeritFlg Then
       	xSql = xSql & "                 FROM WS_未検品一覧 WS_未検品一覧 "
   	Else
        xSql = xSql & "                 FROM WS_未検品一覧_ｻﾌﾞ WS_未検品一覧 "
    End If
    xSql = xSql & "                 INNER JOIN S_入出荷予定伝票MF WITH(NOLOCK)"
   	xSql = xSql & "                      ON WS_未検品一覧.企業CD = S_入出荷予定伝票MF.企業CD "
   	xSql = xSql & "                     AND WS_未検品一覧.伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
    If apblnSoftMeritFlg Then
   	    xSql = xSql & "                 AND WS_未検品一覧.行番号 = S_入出荷予定伝票MF.行番号 "
   	End If
    xSql = xSql & "                 WHERE WS_未検品一覧.SESSIONID = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
   	xSql = xSql & "                   AND WS_未検品一覧.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
    xSql = xSql & "                 　AND WS_未検品一覧.サーバー名 = ? "    
    Call xParameterList.AddVarchar(cfGetServerName(), 20)	        'サーバー名…Varchar(20)

   	xSql = xSql & "                 ) AS S_入出荷予定伝票MF "

   	xSql = xSql & "             LEFT JOIN ("
   	xSql = xSql & "                 SELECT 企業CD,店舗CD,企業食材CD,業者食材CD,開始日,終了日,発注入数"
   	xSql = xSql & "                 FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem) & ") AS WK_企業店舗食材 "
   	xSql = xSql & "                 WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
   	xSql = xSql & "                 ) AS SUB_企業店舗食材 "
   	xSql = xSql & "                  ON S_入出荷予定伝票MF.企業CD = SUB_企業店舗食材.企業CD "
   	xSql = xSql & "                 AND S_入出荷予定伝票MF.店舗CD = SUB_企業店舗食材.店舗CD "
   	xSql = xSql & "                 AND S_入出荷予定伝票MF.企業食材CD = SUB_企業店舗食材.企業食材CD "
    If Not apblnSoftMeritFlg Then
   	    xSql = xSql & "                 AND WS_未検品一覧.仕入日 >= SUB_企業店舗食材.開始日 "
   	    xSql = xSql & "                 AND WS_未検品一覧.仕入日 < SUB_企業店舗食材.終了日 "

   	    xSql = xSql & "             ) AS WK_差異MF "
	    xSql = xSql & "         ) AS TBL_発注差異 "
	    xSql = xSql & "     WHERE WS_未検品一覧.企業CD = TBL_発注差異.企業CD "
	    xSql = xSql & "       AND WS_未検品一覧.伝票番号 = TBL_発注差異.企業伝票番号 "
	    xSql = xSql & "       AND TBL_発注差異.発注差異数 > 0 "    
    Else
   	    xSql = xSql & "                 AND S_入出荷予定伝票MF.業者食材CD = SUB_企業店舗食材.業者食材CD "
   	    xSql = xSql & "                 AND WS_未検品一覧_ｻﾌﾞ.仕入日 >= SUB_企業店舗食材.開始日 "
   	    xSql = xSql & "                 AND WS_未検品一覧_ｻﾌﾞ.仕入日 < SUB_企業店舗食材.終了日 "

   	    xSql = xSql & "             ) AS WK_差異MF "
	    xSql = xSql & "         ) AS TBL_発注差異 "
	    xSql = xSql & "     WHERE WS_未検品一覧_ｻﾌﾞ.企業CD = TBL_発注差異.企業CD "
	    xSql = xSql & "       AND WS_未検品一覧_ｻﾌﾞ.伝票番号 = TBL_発注差異.企業伝票番号 "
	    xSql = xSql & "       AND TBL_発注差異.発注差異数 > 0 "
    End If

	xSql = xSql & "     ) "
	xSql = xSql & " OPTION(RECOMPILE) "

	Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData:発注差異ﾌﾗｸﾞの更新処理", xSql, xParameterList)
 
   'UPDATE実行
   For xRetryCnt = 0 To P_CON_RETRY_COUNT
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
             If xRetryCnt > 0 Then
                Call csOutputLogTxt(0, "afInsertWKData(meisai_ajax_search.asp)：発注差異フラグの更新処理：リトライ" & xRetryCnt& "回目で成功", "Error",apstrLogName)
             End If
             Exit For
        Case SQL_NG_DEADLOCK         
            If xRetryCnt = P_CON_RETRY_COUNT Then
                Call csOutputLogTxt(xResultCode, "afInsertWKData(meisai_ajax_search.asp)：発注差異フラグの更新処理：リトライオーバー", "Error",apstrLogName)
                apintResult = P_CON_MEISAI_RESULT_ERROR
                Exit Function
            End If
            Call csOutputLogTxt(xResultCode, "afInsertWKData(meisai_ajax_search.asp)：発注差異フラグの更新処理：リトライ実施" & xRetryCnt + 1 & "回目", "Error",apstrLogName)
    Case Else
        'SQL_NG
            apintResult = P_CON_MEISAI_RESULT_ERROR
            Exit Function      
        End Select
   Next

    xParameterList.Clear()


    'ソフメリ時、伝票番号ではなく発注書兼納品書No.毎に発注差異を判断するため、対象となる発注差異フラグを更新
    If apblnSoftMeritFlg And CLng(xintHacchu) <> P_CON_HACCHU_ALL Then
    
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData:発注差異ﾌﾗｸﾞ更新処理２")

        xSql = ""
        xSql = xSql & " UPDATE WS_未検品一覧_ｻﾌﾞ"
	    xSql = xSql & " SET 発注差異ﾌﾗｸﾞ = 1 "
	    xSql = xSql & " WHERE WS_未検品一覧_ｻﾌﾞ.SESSIONID = ? "
   	    xSql = xSql & "  AND WS_未検品一覧_ｻﾌﾞ.作成日時 = ? "        
        xSql = xSql & "  AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = ? "    
        Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	        'サーバー名…Varchar(20)
        xSql = xSql & "  AND WS_未検品一覧_ｻﾌﾞ.発注書兼納品書番号 IN ("
        xSql = xSql & "     SELECT WK_未検品一覧.発注書兼納品書番号"
        xSql = xSql & "     FROM WS_未検品一覧_ｻﾌﾞ AS WK_未検品一覧"
        xSql = xSql & "     WHERE WK_未検品一覧.SESSIONID = WS_未検品一覧_ｻﾌﾞ.SESSIONID"
        xSql = xSql & "     AND WK_未検品一覧.作成日時 = WS_未検品一覧_ｻﾌﾞ.作成日時"
        xSql = xSql & "     AND WK_未検品一覧.サーバー名 = WS_未検品一覧_ｻﾌﾞ.サーバー名"
        xSql = xSql & "     AND WK_未検品一覧.発注書兼納品書番号 <> 0"
        xSql = xSql & "     AND WK_未検品一覧.発注差異ﾌﾗｸﾞ = 1"
        xSql = xSql & "     )"
        
        Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData:発注差異ﾌﾗｸﾞの更新処理２", xSql, xParameterList)

        For xRetryCnt = 0 To P_CON_RETRY_COUNT
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
                 If xRetryCnt > 0 Then
                    Call csOutputLogTxt(0, "afInsertWKData(meisai_ajax_search.asp)：発注差異フラグの更新処理２：リトライ" & xRetryCnt& "回目で成功", "Error",apstrLogName)
                 End If
                 Exit For
            Case SQL_NG_DEADLOCK         
                If xRetryCnt = P_CON_RETRY_COUNT Then
                    Call csOutputLogTxt(xResultCode, "afInsertWKData(meisai_ajax_search.asp)：発注差異フラグの更新処理２：リトライオーバー", "Error",apstrLogName)
            apintResult = P_CON_MEISAI_RESULT_ERROR
                    Exit Function
                End If
                Call csOutputLogTxt(xResultCode, "afInsertWKData(meisai_ajax_search.asp)：発注差異フラグの更新処理２：リトライ実施" & xRetryCnt + 1 & "回目", "Error",apstrLogName)
            Case Else
            'SQL_NG
                apintResult = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    End Select
   Next

    xParameterList.Clear()

    End If



	Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData:該当データ以外削除処理")
    
    '【発注差異：全て】以外を選択時は、該当データ以外を削除する
    If CLng(xintHacchu) <> P_CON_HACCHU_ALL Then 
	    xSql = ""
        If Not apblnSoftMeritFlg Then
            xSql = xSql & "DELETE FROM WS_未検品一覧 "
        Else
    	    xSql = xSql & "DELETE FROM WS_未検品一覧_ｻﾌﾞ "
        End If
	    xSql = xSql & "WHERE SESSIONID = ? "
	    xSql = xSql & "  AND 作成日時 = ? "
        xSql = xSql & "  AND サーバー名 = ? "
        Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	        'サーバー名…Varchar(20)

        Select Case CLng(xintHacchu)
        Case P_CON_HACCHU_ON    '有
    	    xSql = xSql & "  AND ISNULL(発注差異ﾌﾗｸﾞ, 0) = 0 "    '差異なしのレコードを削除
      
        Case P_CON_HACCHU_OFF   '無
    	    xSql = xSql & "  AND ISNULL(発注差異ﾌﾗｸﾞ, 0) = 1 "    '差異ありのレコードを削除
    	   
        End Select
    
		Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData:該当データ以外削除処理", xSql, xParameterList)

        'DELETE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xDelCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            xMaxInsertDataNum = xMaxInsertDataNum - xDelCnt
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResult = P_CON_MEISAI_RESULT_ERROR
            End If
            Set xParameterList = Nothing
            Set xObjSelectItem = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
    End If

    '明細件数が確定。総件数をオーバーしていないかの再確認
    If xflgMeisaiCntCheck_Delete Then 
        If xMaxInsertDataNum > P_CON_MAX_MEISAI_DATA_NUM Then
            apintResult = P_CON_MEISAI_INSERT_COUNT_OVER
            Exit Function
        End If
    End If

    If apblnSoftMeritFlg Then
        '明細行数更新
        xSql = ""
        xSql = xSql & " UPDATE WS_未検品一覧_ｻﾌﾞ "
        xSql = xSql & " SET "
        xSql = xSql & " 明細行数 = WK_未検品一覧.明細行数"
        xSql = xSql & ",合計金額 = WK_未検品一覧.合計金額"
        xSql = xSql & ",店舗合計金額 = WK_未検品一覧.店舗合計金額"
        xSql = xSql & " FROM ("
        xSql = xSql & "     SELECT SESSIONID, 作成日時, サーバー名, ISNULL(発注書兼納品書番号,0) AS 発注書兼納品書番号, COUNT(*) AS 明細行数"
        xSql = xSql & "     ,SUM(合計金額) AS 合計金額"
        xSql = xSql & "     ,SUM(店舗仕入金額) AS 店舗合計金額"
        xSql = xSql & "     ,仕入日"
        xSql = xSql & "     ,店舗CD"
        xSql = xSql & "     ,仕入先CD"
        xSql = xSql & "     ,CASE WHEN 発注書兼納品書番号 = 0 THEN 伝票番号 ELSE 0 END AS 伝票番号"
        xSql = xSql & "     FROM WS_未検品一覧_ｻﾌﾞ "
	    xSql = xSql & "     WHERE SESSIONID = WS_未検品一覧_ｻﾌﾞ.SESSIONID "
	    xSql = xSql & "     AND 作成日時 = WS_未検品一覧_ｻﾌﾞ.作成日時 "
    	xSql = xSql & "     AND サーバー名 = WS_未検品一覧_ｻﾌﾞ.サーバー名 "    
        xSql = xSql & " GROUP BY SESSIONID"
        xSql = xSql & " , 作成日時"
        xSql = xSql & " , サーバー名"
        xSql = xSql & " , 発注書兼納品書番号"
        xSql = xSql & " , 仕入日"
        xSql = xSql & " , 店舗CD"
        xSql = xSql & " , 仕入先CD"
        xSql = xSql & " , CASE WHEN 発注書兼納品書番号 = 0 THEN 伝票番号 ELSE 0 END"
        xSql = xSql & " ) WK_未検品一覧"
        xSql = xSql & " WHERE WK_未検品一覧.SESSIONID = ? "
        xSql = xSql & " AND WK_未検品一覧.作成日時 = ? "
        xSql = xSql & " AND WK_未検品一覧.サーバー名 = ? "
        Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	        'サーバー名…Varchar(20)
        xSql = xSql & " AND WK_未検品一覧.発注書兼納品書番号 = WS_未検品一覧_ｻﾌﾞ.発注書兼納品書番号"
        xSql = xSql & " AND WK_未検品一覧.仕入日 = WS_未検品一覧_ｻﾌﾞ.仕入日"
        xSql = xSql & " AND WK_未検品一覧.店舗CD = WS_未検品一覧_ｻﾌﾞ.店舗CD"
        xSql = xSql & " AND WK_未検品一覧.仕入先CD = WS_未検品一覧_ｻﾌﾞ.仕入先CD"
        xSql = xSql & " AND (WK_未検品一覧.伝票番号 = WS_未検品一覧_ｻﾌﾞ.伝票番号"
        xSql = xSql & " OR WK_未検品一覧.伝票番号 = 0)"

       'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResult = P_CON_MEISAI_RESULT_ERROR
            End If
            Exit Function
        End Select
    End If

	Set xParameterList = Nothing
    Set xObjSelectItem = Nothing
    
	'操作ログ出力(検索終了)
	Call asPutUserActionLog_Search_End(xInsCnt)

	afInsertWKData	= True

End Function


Function afWKKoushin()
'************************************************************************
'*  関数名      : Function afWKKoushin
'*  機能概要    : 検品対象更新処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'*              : Rev.17.8.21 【保守対応】発注差異で絞込時の金額誤り、検品指定時のページ遷移と検品処理において選択した明細が一部無視される不具合対応 （ソフメリ時）（help-1395）by 末永
'*              : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 By 石川
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xIdx
	Dim xUpdCnt
	Dim xTempArr
	Dim xTempArr2
    Dim xGyoNumArr
	
	afWKKoushin = False

	Call csMonitorLog("meisai_ajax_search.asp", "afWKKoushin:関数開始")
	
	Set xParameterList = New ParameterList
	
	objConn.BeginTrans			'トランザクション



	Call csMonitorLog("meisai_ajax_search.asp", "afWKKoushin:トランザクション開始")
	If Not apblnSoftMeritFlg Or xlngHyojiKubun = P_CON_HYOJI_KUBUN_HACCHUSHO_TANI Then

        xTempArr = Split(xstrDispDenpyoNo, ",")
        xTempArr2 = Split(xstrDispNohinshoNo, ",")
        '画面表示されていた伝票番号の検品ﾌﾗｸﾞを全て０(対象外)にする
        xSql = ""
        If Not apblnSoftMeritFlg Then
	        xSql = xSql & "UPDATE WS_未検品一覧 "
	        xSql = xSql & " SET 検品ﾌﾗｸﾞ = 0 "
        Else
	        xSql = xSql & "UPDATE WS_未検品一覧_ｻﾌﾞ "
	        xSql = xSql & " SET 検品指定ﾌﾗｸﾞ = 0 "
        End If
	    xSql = xSql & "WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
        xSql = xSql & "  AND SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
        xSql = xSql & "  AND 作成日時 = ? "
        Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
        xSql = xSql & "  AND サーバー名 = ? "    
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)

        If Not apblnSoftMeritFlg Then
            xSql = xSql & "  AND 伝票番号 IN ("
            For xIdx = 0 To UBound(xTempArr)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 8, 0)		'伝票番号:Numeric(8, 0)
                Call csMonitorLog("meisai_ajax_search.asp", "afWKKoushin:伝票番号ｾｯﾄ")
            Next
            xSql = xSql & ") "
        Else
            '発注書兼納品書№単位
            For xIdx = 0 To UBound(xTempArr)
                If xIdx = 0 Then
                        xSql = xSql & " AND ("
                Else
                        xSql = xSql & " OR"
                End If
                    If Trim(xTempArr(xIdx)) = 0 Then
                        xSql = xSql & " 発注書兼納品書番号 = ?"
                        Call xParameterList.AddNumeric(Trim(xTempArr2(xIdx)), 12, 0)		'発注書兼納品書番号:Numeric(12, 0)
                Else
                        xSql = xSql & " 伝票番号 = ?"
                    Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 8, 0)		'伝票番号:Numeric(8, 0)
                End If
                    If xIdx = UBound(xTempArr) Then
                        xSql = xSql & " )"
                    End If
            Next
        End If

	    Call csSQLMonitorLog("meisai_ajax_search.asp", "afWKKoushin:検品ﾌﾗｸﾞ=0更新", xSql, xParameterList)

        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResult = P_CON_MEISAI_RESULT_ERROR
            End If
            objConn.RollbackTrans           'ロールバック
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()

	    If Trim(xstrChkDenpyoNo) <> "" Then
            '検品指定されていた伝票番号の検品ﾌﾗｸﾞを１(対象)にする
            xTempArr = Split(xstrChkDenpyoNo, ",")
            xTempArr2 = Split(xstrDenpyoNum, ",")
            xSql = ""
            If Not apblnSoftMeritFlg Then
	            xSql = xSql & "UPDATE WS_未検品一覧 "
	            xSql = xSql & " SET 検品ﾌﾗｸﾞ = 1 "
            Else
	            xSql = xSql & "UPDATE WS_未検品一覧_ｻﾌﾞ "
	            xSql = xSql & " SET 検品指定ﾌﾗｸﾞ = 1 "
            End If
	        xSql = xSql & "WHERE 企業CD = ? "
            xSql = xSql & "  AND SESSIONID = ? "
            xSql = xSql & "  AND 作成日時 = ? "
            xSql = xSql & "  AND サーバー名 = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
            Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
            Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
            Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)

            If Not apblnSoftMeritFlg Then
                xSql = xSql & "  AND 伝票番号 IN ("
                For xIdx = 0 To UBound(xTempArr)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
                    Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 8, 0)		'伝票番号:Numeric(8, 0)
                    Call csMonitorLog("meisai_ajax_search.asp", "afWKKoushin:伝票番号ｾｯﾄ")
                Next
                xSql = xSql & ") "
            Else
                '発注書兼納品書№単位
                xSql = xSql & "  AND サーバー名 = ? "    
                Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
                For xIdx = 0 To UBound(xTempArr)
                    If xIdx = 0 Then
                        xSql = xSql & " AND ("
                    Else
                        xSql = xSql & " OR"
                    End If
                    If Trim(xTempArr(xIdx)) = 0 Then
                        xSql = xSql & " 伝票番号 = ?"
                        Call xParameterList.AddNumeric(Trim(xTempArr2(xIdx)), 8, 0)		'伝票番号:Numeric(8, 0)
                    Else
                        xSql = xSql & " 発注書兼納品書番号 = ?"
                        Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 12, 0)		'発注書兼納品書番号:Numeric(12, 0)
                    End If
                    If xIdx = UBound(xTempArr) Then
                        xSql = xSql & " )"
                    End If
                Next
            End If
        


		    Call csSQLMonitorLog("meisai_ajax_search.asp", "afWKKoushin:検品ﾌﾗｸﾞ=1更新", xSql, xParameterList)

            'UPDATE実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
                    apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    apintResult = P_CON_MEISAI_RESULT_ERROR
                End If
                objConn.RollbackTrans           'ロールバック
                Set xParameterList = Nothing
                Exit Function
            End Select
        End If
    Else

        'ソフメリ使用時(表示単位：明細単位)の場合

        xTempArr = Split(xstrDispDenpyoNo, ",")
        xGyoNumArr = Split(xstrDispGyoNo,",")
        For xIdx = 0 To UBound(xTempArr)
            xParameterList.Clear()
            '画面表示されていた伝票番号の検品ﾌﾗｸﾞを全て０(対象外)にする
            xSql = ""
	        xSql = xSql & "UPDATE WS_未検品一覧_ｻﾌﾞ "
	        xSql = xSql & " SET 検品指定ﾌﾗｸﾞ = 0 "
	        xSql = xSql & " WHERE 企業CD = ? "
            xSql = xSql & " AND SESSIONID = ? "
            xSql = xSql & " AND 作成日時 = ? "
            xSql = xSql & " AND サーバー名 = ? "
            xSql = xSql & " AND 伝票番号 = ? "
            xSql = xSql & " AND 行番号 = ?"
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
            Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
            Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
            Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
            Call xParameterList.AddNumeric(xTempArr(xIdx), 8, 0) 	    '伝票番号…Numeric(8, 0)
            Call xParameterList.AddNumeric(xGyoNumArr(xIdx),2, 0)       '行番号…Numeric(2, 0)
            xSql = xSql & " AND 検品ﾌﾗｸﾞ_ｻﾌﾞMF = 0"

	        Call csSQLMonitorLog("meisai_ajax_search.asp", "afWKKoushin:WS_未検品一覧_ｻﾌﾞ.検品指定ﾌﾗｸﾞ=0更新", xSql, xParameterList)

            'UPDATE実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
                    apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    apintResult = P_CON_MEISAI_RESULT_ERROR
                End If
                objConn.RollbackTrans           'ロールバック
                Set xParameterList = Nothing
                Exit Function
            End Select
        Next

        xParameterList.Clear()


        xTempArr2 = Split(xstrChkDenpyoNo, ",")
        xGyoNumArr = Split(xstrChkGyoNo,",")
        For xIdx = 0 To UBound(xTempArr2)
            xParameterList.Clear()
            xSql = ""
            xSql = xSql & " UPDATE WS_未検品一覧_ｻﾌﾞ"
            xSql = xSql & " SET"
            xSql = xSql & " 検品指定ﾌﾗｸﾞ = 1"
	        xSql = xSql & " WHERE 企業CD = ? "
            xSql = xSql & " AND SESSIONID = ? "
            xSql = xSql & " AND 作成日時 = ? "
            xSql = xSql & " AND サーバー名 = ? "
            xSql = xSql & " AND 伝票番号 = ? "
            xSql = xSql & " AND 行番号 = ?"
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
            Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
            Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
            Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
            Call xParameterList.AddNumeric(xTempArr2(xIdx), 8, 0) 	    '伝票番号…Numeric(8, 0)
            Call xParameterList.AddNumeric(xGyoNumArr(xIdx),2, 0)       '行番号…Numeric(2, 0)
        
            'UPDATE実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
                    apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    apintResult = P_CON_MEISAI_RESULT_ERROR
                End If
                objConn.RollbackTrans           'ロールバック
                Set xParameterList = Nothing
                Exit Function
            End Select

        Next

    End If

    If apblnSoftMeritFlg And xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then

        Dim xKenpinChkList
        Dim xHacchuSuryoList
        Dim xSuryoList
        Dim xKingakuList
        Dim xTenpoKingakuList
        Dim xTeikyoJikanCdList
        Dim xJisshibiList
        Dim xShokushuList
        Dim xRyoriList
        Dim xDenpyoNum
        Dim xGyoNum

        xKenpinChkList = Split(xstrKenpinChk,",")
        xHacchuSuryoList = Split(xstrHacchu,",")
        xSuryoList = Split(xstrSuryo,",")
        xKingakuList = Split(xstrKingaku,",")
        xTenpoKingakuList = Split(xstrTenpoKingaku,",")
        xTeikyoJikanCdList = Split(xstrTeikyoJikanCd,",")
        xJisshibiList = Split(xstrJisshibi,",")
        xShokushuList = Split(" " & xstrShokushuName,",")
        xRyoriList = Split(" " & xstrRyoriName,",")
        xDenpyoNum = Split(xstrDenpyoNum,",")
        xGyoNum = Split(xstrGyoNum, ",")


        For xIdx = 0 To xlngMeisaiCnt - 1
            If CBool(xKenpinChkList(xIdx)) Then
                xParameterList.Clear()
                xSql = ""
                xSql = xSql & " UPDATE WS_未検品一覧_ｻﾌﾞ"
                xSql = xSql & " SET "
                xSql = xSql & " 仕入数量 = ?"
                If xlngSuryoKubun = P_CON_SURYO_KUBUN_HACCHU_TANI Then
                    xSql = xSql & ",発注数量 = ?"
                End If
                xSql = xSql & ",仕入金額 = ?"
                xSql = xSql & ",店舗仕入金額 = ?"
                xSql = xSql & ",実施日 = ?"
                xSql = xSql & ",食種名 = ?"
                xSql = xSql & ",提供時間CD = ?"
                xSql = xSql & ",料理名 = ?"
                xSql = xSql & " WHERE SESSIONID = ?"
                xSql = xSql & "   AND 作成日時 = ?"
                xSql = xSql & "   AND サーバー名 = ?"
                xSql = xSql & "   AND 企業CD = ?"
                xSql = xSql & "   AND 伝票番号 = ?"
                xSql = xSql & "   AND 行番号 = ?"
                xSql = xSql & "   AND 検品指定ﾌﾗｸﾞ = 1"
                xSql = xSql & "   AND 検品ﾌﾗｸﾞ_ｻﾌﾞMF = 0"

                Call xParameterList.AddMoney(xSuryoList(xIdx))                  '仕入数量:Money
                If xlngSuryoKubun = P_CON_SURYO_KUBUN_HACCHU_TANI Then
                    Call xParameterList.AddMoney(xHacchuSuryoList(xIdx))        '発注数量:Money
                End If            
                Call xParameterList.AddNumeric(xKingakuList(xIdx), 8, 0)        '仕入金額:Numeric(8, 0)
                If xTenpoKingakuList(xIdx) = "" Then
                    Call xParameterList.AddNumeric(xKingakuList(xIdx), 8, 0)   '仕入金額:Numeric(8, 0)
                Else
                    Call xParameterList.AddNumeric(xTenpoKingakuList(xIdx), 8, 0)   '店舗仕入金額:Numeric(8, 0)
                End If
                Call xParameterList.AddVarchar(xJisshibiList(xIdx), 10)	        '実施日…Varchar(10)
                Call xParameterList.AddVarchar(Trim(xShokushuList(xIdx)), 30)	        '食種名…Varchar(30)
                Call xParameterList.AddNumeric(cfNullToDefault(xTeikyoJikanCdList(xIdx),0), 8, 0)  '提供時間CD…Numeric(8, 0)
                Call xParameterList.AddVarchar(Trim(xRyoriList(xIdx)), 60)	        '料理名…Varchar(60)
                Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
                Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)        
                Call xParameterList.AddVarchar(cfGetServerName(), 20)	        'サーバー名…Varchar(20)
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         'ログイン企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xDenpyoNum(xIdx), 8, 0)           '伝票番号:Numeric(8, 0)
                Call xParameterList.AddNumeric(xGyoNum(xIdx), 2, 0)              '行番号:Numeric(2, 0)

                'UPDATE実行
                xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
                Select Case xResultCode
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
                    If cfSystemRetryPossible(xResultCode) Then
                        apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        apintResult = P_CON_MEISAI_RESULT_ERROR
                    End If
                    objConn.RollbackTrans           'ロールバック
                    Set xParameterList = Nothing
                    Exit Function
                End Select
            End If
        Next

        xParameterList.Clear()

        xSql = ""
        xSql = xSql & " UPDATE WS_未検品一覧_ｻﾌﾞ SET"
        xSql = xSql & " 合計金額 = WK_未検品一覧.合計金額"
        xSql = xSql & ",店舗合計金額 = WK_未検品一覧.店舗合計金額"
        xSql = xSql & " FROM ("
        xSql = xSql & "     SELECT SESSIONID, 作成日時, サーバー名, 企業CD"
        xSql = xSql & "           , 発注書兼納品書番号, SUM(仕入金額) AS 合計金額, SUM(店舗仕入金額) AS 店舗合計金額"
        xSql = xSql & "           , CASE WHEN 発注書兼納品書番号 = 0 THEN 伝票番号 ELSE 0 END AS 伝票番号"
        xSql = xSql & "     FROM WS_未検品一覧_ｻﾌﾞ"
        xSql = xSql & "     WHERE SESSIONID = ?"
        xSql = xSql & "       AND 作成日時 = ?"
        xSql = xSql & "       AND サーバー名 = ?"
        Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)        
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	        'サーバー名…Varchar(20)
        xSql = xSql & "     GROUP BY SESSIONID, 作成日時, サーバー名, 企業CD, 発注書兼納品書番号"
        xSql = xSql & "             ,CASE WHEN 発注書兼納品書番号 = 0 THEN 伝票番号 ELSE 0 END "
        
        xSql = xSql & " ) WK_未検品一覧"
        xSql = xSql & " WHERE WS_未検品一覧_ｻﾌﾞ.SESSIONID = ?"
        xSql = xSql & "   AND WS_未検品一覧_ｻﾌﾞ.作成日時 = ?"
        xSql = xSql & "   AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = ?"
        xSql = xSql & "   AND WS_未検品一覧_ｻﾌﾞ.SESSIONID = WK_未検品一覧.SESSIONID"
        xSql = xSql & "   AND WS_未検品一覧_ｻﾌﾞ.作成日時 = WK_未検品一覧.作成日時"
        xSql = xSql & "   AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = WK_未検品一覧.サーバー名"
        xSql = xSql & "   AND WS_未検品一覧_ｻﾌﾞ.企業CD = WK_未検品一覧.企業CD"
        xSql = xSql & "   AND WS_未検品一覧_ｻﾌﾞ.発注書兼納品書番号 = WK_未検品一覧.発注書兼納品書番号"
        xSql = xSql & "   AND (WS_未検品一覧_ｻﾌﾞ.伝票番号 = WK_未検品一覧.伝票番号"
        xSql = xSql & "   OR WK_未検品一覧.伝票番号 = 0)"
        Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)        
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	        'サーバー名…Varchar(20)

        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResult = P_CON_MEISAI_RESULT_ERROR
            End If
            objConn.RollbackTrans           'ロールバック
            Set xParameterList = Nothing
            Exit Function
        End Select
    End If

	Set xParameterList = Nothing

	objConn.CommitTrans		'コミット

	afWKKoushin = True
	
End Function

Function afWKAllChkKoushin(vFlg)
'************************************************************************
'*  関数名      : Function afWKAllChkKoushin
'*  機能概要    : 全件検品対象更新処理
'*  引数        : vFlg:更新値
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xIdx
	Dim xUpdCnt
	
	afWKAllChkKoushin = False

	Call csMonitorLog("meisai_ajax_search.asp", "afWKAllChkKoushin")
	
	Set xParameterList = New ParameterList
	
	objConn.BeginTrans			'トランザクション

    '検索対象伝票の検品ﾌﾗｸﾞを更新する
    xSql = ""
    If Not apblnSoftMeritFlg Then
    	xSql = xSql & "UPDATE WS_未検品一覧 "
        xSql = xSql & " SET 検品ﾌﾗｸﾞ = ? "
    Else
        xSql = xSql & "UPDATE WS_未検品一覧_ｻﾌﾞ "
        xSql = xSql & " SET 検品指定ﾌﾗｸﾞ = ? "
	End If

    Call xParameterList.AddNumeric(vFlg, 1, 0)
	xSql = xSql & "WHERE 企業CD = ? "
    xSql = xSql & "  AND SESSIONID = ? "
    xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND サーバー名 = ? "    
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)

    If apblnSoftMeritFlg Then
        xSql = xSql & "  AND WS_未検品一覧_ｻﾌﾞ.検品ﾌﾗｸﾞ_ｻﾌﾞMF = 0"
    End If
'↓↓ﾁｪｯｸﾎﾞｯｸｽdisabled制御のものは更新しない
    xSql = xSql & "  AND NOT ("
    xSql = xSql & "        買掛締ﾌﾗｸﾞ = 1 "
    xSql = xSql & "     OR 在庫締ﾌﾗｸﾞ = 1 "
    xSql = xSql & "     OR 伝票制御区分 <> 0 "
    If Not apblnSoftMeritFlg Then
        xSql = xSql & "     OR 科目CD = 0 "
    End If
    xSql = xSql & "     ) "               
'↑↑
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afWKAllChkKoushin", xSql, xParameterList)

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKAllChkKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        objConn.RollbackTrans           'ロールバック
        Set xParameterList = Nothing
        Exit Function
    End Select
	Set xParameterList = Nothing

	objConn.CommitTrans		'コミット

	afWKAllChkKoushin = True
	
End Function

Function afChkKoushin()
'************************************************************************
'*  関数名      : Function afChkKoushin
'*  機能概要    : 検品対象取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'*              : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 By 石川
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xIdx
	
	afChkKoushin = False
	
	Set xParameterList = New ParameterList

	Call csMonitorLog("meisai_ajax_search.asp", "afChkKoushin")
	
	xSql = ""
	xSql = xSql & "SELECT 伝票番号 "
    If Not apblnSoftMeritFlg Then
        xSql = xSql & "FROM WS_未検品一覧 WITH(NOLOCK) "	
	Else
        xSql = xSql & "FROM WS_未検品一覧_ｻﾌﾞ WITH(NOLOCK) "	
    End If
    xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "  AND SESSIONID = ? "
	xSql = xSql & "  AND 作成日時 = ? "
	xSql = xSql & "  AND サーバー名 = ? "    

    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)

    If Not apblnSoftMeritFlg Then
        xSql = xSql & "  AND 検品ﾌﾗｸﾞ = 1 "
    Else
        If xintShoriMode = 0 Or xintShoriMode = 4 Then
            xSql = xSql & "  AND 検品ﾌﾗｸﾞ_ｻﾌﾞHF = 1 "
        Else
            xSql = xSql & "  AND 検品指定ﾌﾗｸﾞ = 1 "
            xSql = xSql & "  AND 検品ﾌﾗｸﾞ_ｻﾌﾞMF = 0 "
        End If
        
        If xintShoriMode = 4 And xlngIsanCnt > 0 Then
            xSql = xSql & "  AND NOT 伝票番号 IN ("
            For xIdx = 0 To xlngIsanCnt - 1
                If xIdx <> 0 Then
                    xSql = xSql & ","    
                End If
                xSql = xSql & " ?"
                Call xParameterList.AddNumeric(xarrIsanTbl(1, xIdx), 8, 0)	    '伝票番号…Numeric(8, 0)
            Next
            xSql = xSql & " )"
        End If
        xSql = xSql & "  GROUP BY"
        xSql = xSql & "  伝票番号"        
    End If

	Call csSQLMonitorLog("meisai_ajax_search.asp", "afChkKoushin", xSql, xParameterList)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xKenpinTaishoCnt, xKenpinTaishoList, "afChkKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '更新対象伝票番号セット
        For xIdx = 0 To UBound(xKenpinTaishoList, 2)
            If xIdx = 0 Then
                xstrKenpin = xKenpinTaishoList(0, xIdx)
            Else
                xstrKenpin = xstrKenpin & "," & xKenpinTaishoList(0, xIdx)
            End If
        Next
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
	Set xParameterList = Nothing

	afChkKoushin = True
	
End Function

Function afSumKingak()
'************************************************************************
'*  関数名      : Function afSumKingak
'*  機能概要    : 合計金額算出処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'*              : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 By 石川
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xIdx
	Dim xGokeiList()
	Dim xGokeiCnt
	
	afSumKingak = False
	xlngSumKingaku = 0

	Call csMonitorLog("meisai_ajax_search.asp", "afSumKingak")
	
	Set xParameterList = New ParameterList
	
	xSql = ""
    If Not apblnSoftMeritFlg Then
    	xSql = xSql & "SELECT SUM(発注金額) "
	    xSql = xSql & "FROM WS_未検品一覧 WITH(NOLOCK) "	   
    Else
    	xSql = xSql & "SELECT SUM(合計金額) "
	    xSql = xSql & "FROM (SELECT 企業CD, SESSIONID, 作成日時, サーバー名, CASE WHEN 発注書兼納品書番号 = 0 THEN 伝票番号 ELSE 0 END AS 伝票番号, 合計金額 "
        xSql = xSql & "      FROM WS_未検品一覧_ｻﾌﾞ WITH(NOLOCK) "
        xSql = xSql & "      GROUP BY 企業CD, SESSIONID, 作成日時, サーバー名, 発注書兼納品書番号, CASE WHEN 発注書兼納品書番号 = 0 THEN 伝票番号 ELSE 0 END , 合計金額"
        xSql = xSql & "     ) WS_未検品一覧_ｻﾌﾞ "	     
    End If
	xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "  AND SESSIONID = ? "
	xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)

	Call csSQLMonitorLog("meisai_ajax_search.asp", "afSumKingak", xSql, xParameterList)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xGokeiCnt, xGokeiList, "afSumKingak(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xlngSumKingaku = xGokeiList(0, 0)
    Case SQL_DATA_NONE
        apintResult = P_CON_MEISAI_RESULT_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
	Set xParameterList = Nothing

	afSumKingak = True
	
End Function

Function afSelectWKData()
'************************************************************************
'*  関数名      : Function afSelectWKData
'*  機能概要    : 明細表示データ取得処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.3.18  CPU負荷軽減のため、発注入力更新ワークSQL分割 by 末永
'*              : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'*              : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 By 石川
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xIdx
	
	afSelectWKData = False

	Call csMonitorLog("meisai_ajax_search.asp", "afSelectWKData")
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "  仕入日"
	xSql = xSql & " ,店舗CD"
	xSql = xSql & " ,店舗名"
	xSql = xSql & " ,部門CD"
	xSql = xSql & " ,部門名"
	xSql = xSql & " ,仕入先CD"
	xSql = xSql & " ,仕入先名"
	xSql = xSql & " ,伝票番号"
	xSql = xSql & " ,発注金額"
	xSql = xSql & " ,発注日"
	xSql = xSql & " ,検品ﾌﾗｸﾞ"
	xSql = xSql & " ,出荷確定ﾌﾗｸﾞ"
	xSql = xSql & " ,買掛締ﾌﾗｸﾞ"
	xSql = xSql & " ,科目CD"
	xSql = xSql & " ,CASE WHEN 発注日 = '' AND 仕入先伝票番号 <> 0 "
	xSql = xSql & "     THEN CONVERT(VARCHAR,仕入先伝票番号) "
	xSql = xSql & "     ELSE '' "
	xSql = xSql & "     END "
	xSql = xSql & " ,在庫締ﾌﾗｸﾞ"
	xSql = xSql & " ,CASE WHEN 伝票区分 = 1 "
	xSql = xSql & "     THEN '返品' "
	xSql = xSql & "     ELSE '　' "
	xSql = xSql & "     END "
	xSql = xSql & " ,伝票制御区分"
	xSql = xSql & " ,備考"
	xSql = xSql & " ,摘要設定"
	xSql = xSql & " ,発注差異ﾌﾗｸﾞ "
	xSql = xSql & " ,伝票起票 "
	xSql = xSql & " ,配送ﾊﾟﾀｰﾝ名 "
	xSql = xSql & "FROM WS_未検品一覧 WITH(NOLOCK)"	
	xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "  AND SESSIONID = ? "
	xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)

	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'PCの場合
    	xSql = xSql & "ORDER BY 仕入日, 店舗CD, 部門CD, 仕入先CD, 伝票番号 "
    	Call csSQLMonitorLog("meisai_ajax_search.asp", "afSelectWKData1", xSql, xParameterList)
	Else
		'Tablet SmartPhoneの場合
		xSql = xSql & "ORDER BY 店舗CD, 部門CD, 仕入先CD, 仕入日, 伝票番号"
		Call csSQLMonitorLog("meisai_ajax_search.asp", "afSelectWKData2", xSql, xParameterList)
	End If
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afSelectWKData3", xSql, xParameterList)

    xResultCode = cfSelectPageData_CPT(xSQL, xParameterList, xintPageHoukou, aplngMeisaiDispCnt, apintRcdNumber, xListCnt, apListTbl, "afSelectWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
        apintMeisaiAllCnt = xListCnt
    Case SQL_DATA_NONE, SQL_DATA_DEL
        apintResult = P_CON_MEISAI_RESULT_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

	afSelectWKData = True
	
End Function


Function afSelectWKData_SoftMerit()
'************************************************************************
'*  関数名      : Function afSelectWKData_SoftMerit
'*  機能概要    : 明細表示データ取得処理(ソフメリ使用)
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'*              : Rev.17.8.21 【保守対応】発注差異で絞込時の金額誤り、検品指定時のページ遷移と検品処理において選択した明細が一部無視される不具合対応 （ソフメリ時）（help-1395）by 末永
'*              : Rev.17.10.16【保守対応】同一発注書兼納品書番号に対して備考にNULLと空文字がある場合のエラー対応 by 末永
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xIdx
	
	afSelectWKData_SoftMerit = False

	Call csMonitorLog("meisai_ajax_search.asp", "afSelectWKData")
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "  仕入日"                   '0
	xSql = xSql & " ,WS_未検品一覧_ｻﾌﾞ.店舗CD" '1
	xSql = xSql & " ,店舗名"                   '2
	xSql = xSql & " ,仕入先CD"                 '3
	xSql = xSql & " ,仕入先名"                 '4
    xSql = xSql & " ,検品指定ﾌﾗｸﾞ"             '5
	xSql = xSql & " ,ISNULL(備考,'')"          '6
    If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then
        xSql = xSql & " ,発注差異ﾌﾗｸﾞ"         '7
    Else
	    xSql = xSql & " ,MAX(発注差異ﾌﾗｸﾞ)"    '7
    End If
    xSql = xSql & " ,出荷確定ﾌﾗｸﾞ"             '8
    xSql = xSql & " ,買掛締ﾌﾗｸﾞ"               '9
    xSql = xSql & " ,在庫締ﾌﾗｸﾞ"               '10 
    xSql = xSql & " ,伝票制御区分"             '11
    xSql = xSql & " ,ISNULL(発注書兼納品書番号,0)"'12
    xSql = xSql & " ,明細行数"                 '13
    xSql = xSql & " ,合計金額"                 '14
	
    If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then
        xSql = xSql & ",伝票番号"              '15
        xSql = xSql & ",企業食材名称"          '16
        xSql = xSql & ",規格"                  '17
        xSql = xSql & ",仕入数量"              '18
        xSql = xSql & ",仕入単価"              '19
        xSql = xSql & ",仕入金額"              '20
        xSql = xSql & ",店舗仕入単価"          '21
        xSql = xSql & ",店舗仕入金額"          '22
        xSql = xSql & ",単価単位名称"          '23
        xSql = xSql & ",入数"                  '24
        xSql = xSql & ",発注数量"              '25
        xSql = xSql & ",発注単位名称"          '26
        xSql = xSql & ",WS_未検品一覧_ｻﾌﾞ.提供時間CD"'27
        xSql = xSql & ",提供時間名称"          '28
        xSql = xSql & ",ﾒｰｶｰ"                  '29
        xSql = xSql & ",WS_未検品一覧_ｻﾌﾞ.企業食材CD"'30
        xSql = xSql & ",実施日"                '31
        xSql = xSql & ",食種名"                '32
        xSql = xSql & ",料理名"                '33
        xSql = xSql & ",摘要"                  '34
        xSql = xSql & ",検品ﾌﾗｸﾞ_ｻﾌﾞMF"        '35
        xSql = xSql & ",FC区分"                '36
        xSql = xSql & ",発注日"                '37
        xSql = xSql & ",消費税区分"            '38
        xSql = xSql & ",CASE WHEN 新消費税開始日 > 仕入日 THEN 旧消費税率 ELSE 新消費税率 END AS 消費税率"  '39
        xSql = xSql & ",行番号"                '40
        xSql = xSql & ",合計端数処理区分"      '41
        xSql = xSql & ",合計端数桁数"          '42
        xSql = xSql & ",消費税端数処理区分"    '43
        xSql = xSql & ",消費税端数桁数"        '44
        xSql = xSql & ",店舗合計金額"          '45
        xSql = xSql & ",伝票区分"              '46
    Else
        xSql = xSql & " ,CASE WHEN 発注書兼納品書番号 = 0 THEN 伝票番号 ELSE 0 END"                 '15
    End If
    xSql = xSql & " FROM WS_未検品一覧_ｻﾌﾞ WITH(NOLOCK) "
    If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then
        xSql = xSql & " LEFT JOIN MNT_提供時間 WITH(NOLOCK)"
        xSql = xSql & " ON MNT_提供時間.企業CD = WS_未検品一覧_ｻﾌﾞ.企業CD"
        xSql = xSql & " AND MNT_提供時間.提供時間CD = WS_未検品一覧_ｻﾌﾞ.提供時間CD"
        xSql = xSql & " LEFT JOIN M_店舗 WITH(NOLOCK)"
        xSql = xSql & " ON M_店舗.企業CD = WS_未検品一覧_ｻﾌﾞ.企業CD"
        xSql = xSql & " AND M_店舗.店舗CD = WS_未検品一覧_ｻﾌﾞ.店舗CD"
        xSql = xSql & " LEFT JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
        xSql = xSql & " ON ID = 1"
    End If
	xSql = xSql & " WHERE WS_未検品一覧_ｻﾌﾞ.企業CD = ? "
	xSql = xSql & "  AND SESSIONID = ? "
	xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND サーバー名 = ? "    
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
    If xlngHyojiKubun = P_CON_HYOJI_KUBUN_HACCHUSHO_TANI Then
        xSql = xSql & " GROUP BY "
        xSql = xSql & " 検品指定ﾌﾗｸﾞ"
        xSql = xSql & ",発注書兼納品書番号"
        xSql = xSql & ",仕入先名"
        xSql = xSql & ",仕入日"
        xSql = xSql & ",店舗CD"
        xSql = xSql & ",店舗名"
        xSql = xSql & ",仕入先CD"
        xSql = xSql & ",仕入先名"
        xSql = xSql & ",ISNULL(備考,'')"
        xSql = xSql & ",出荷確定ﾌﾗｸﾞ"
        xSql = xSql & ",買掛締ﾌﾗｸﾞ"  
        xSql = xSql & ",在庫締ﾌﾗｸﾞ"  
        xSql = xSql & ",伝票制御区分"
        xSql = xSql & ",明細行数"
        xSql = xSql & ",合計金額"
        xSql = xSql & ",CASE WHEN 発注書兼納品書番号 = 0 THEN 伝票番号 ELSE 0 END"
    End If
    xSql = xSql & " ORDER BY "
    xSql = xSql & " 仕入日"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",仕入先CD"
    xSql = xSql & ",CASE WHEN 発注書兼納品書番号 = 0 THEN 999999999999 ELSE 発注書兼納品書番号 END "
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afSelectWKData3", xSql, xParameterList)

    xResultCode = cfSelectPageData_CPT(xSQL, xParameterList, xintPageHoukou, aplngMeisaiDispCnt, apintRcdNumber, xListCnt, apListTbl, "afSelectWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
        apintMeisaiAllCnt = xListCnt
        If apintMeisaiAllCnt > P_CON_MAX_MEISAI_DATA_NUM Then
            apintResult = P_CON_MEISAI_INSERT_COUNT_OVER
            Exit Function
        End If
    Case SQL_DATA_NONE, SQL_DATA_DEL
        apintResult = P_CON_MEISAI_RESULT_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

	afSelectWKData_SoftMerit = True
	
End Function

Function afKoushin()
'************************************************************************
'*  関数名      : Function afKoushin
'*  機能概要    : データの更新(検品処理)
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
    
    Dim apobjCommand            'ｺﾏﾝﾄﾞ

	afKoushin = False


	Call csMonitorLog("meisai_ajax_search.asp", "afKoushin")
	
	'検品処理開始
	Call asPutUserActionLog_Kenpin_Start()
	
	If Len(xstrKenpin) > P_CON_MAX_LENGTH Then
	    apintResult = P_CON_MEISAI_RESULT_COUNT_OVER
        Exit Function
	End If

    If xstrKenpin = "" Then
        afKoushin = True
        Exit Function
    End If

    On Error Resume Next    'For Execute Procedure ということで許容

    'オブジェクト生成
    Set apobjCommand = Server.CreateObject ("ADODB.Command")

    'ワーク作成
    With apobjCommand
        'ｺﾈｸﾄ
        Set .ActiveConnection = objConn
        'TimeOut時間の設定
        .CommandTimeout = SQL_TIMEOUT
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = 4
        'ｽﾄｱﾄﾞ名設定
        .CommandText = "PS_検品在庫処理"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("Return_Value", 3, 4)								'結果戻り値
        .Parameters.Append .CreateParameter("KigyoCd", 3, 1, , aplngLogonKigyoCd)				'企業CD
        .Parameters.Append .CreateParameter("DenpyoNum", 200, 1, P_CON_MAX_LENGTH, xstrKenpin)	'検品対象伝票番号
        .Parameters.Append .CreateParameter("UserID", 200, 1, 8, apstrLogonUserId)				'ﾕｰｻﾞｰID

        Err.number = 0

        '実行
        .Execute

        If Err.number <> 0 or .Parameters("Return_Value").value <> 0 Then 
			call csOutputLogTxt(err.number, "PS_検品在庫処理(meisai_ajax_search.asp):" & err.Description, "Error","tsf030")
	        apintResult = P_CON_MEISAI_RESULT_ERROR
            Exit Function
        End If

		'検品終了
		Call asPutUserActionLog_Kenpin(aplngLogonKigyoCd, xstrKenpin)
		

    End With

    'ｵﾌﾞｼﾞｪｸﾄ解放
    Set apobjCommand = Nothing

	afKoushin = True
	
End Function

Function afSearchDenpyoSQL()
'************************************************************************
'*  関数名      : Function afSearchDenpyoSQL
'*  機能概要    : 伝票検索
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.4.16  検品済伝票は、対象としない様修正 by tamura
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xTempCnt
	Dim xTempTbl()

	afSearchDenpyoSQL = false

	Call csMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL")

	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "SELECT TOP 1 S_入出荷予定伝票HF.* "
	xSql = xSql & "FROM S_入出荷予定伝票HF "
	xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "  AND 企業伝票番号 = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)		'伝票番号:Numeric(8, 0)
    If apstrWkComType = CON_TENPO Then
        '店舗ログイン時は店舗CDも条件に追加
    	xSql = xSql & "  AND 店舗CD = ? "
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		'店舗CD:Numeric(4, 0)
        Call csSQLMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL1", xSql, xParameterList)
    End If
	xSql = xSql & "  AND 検品ﾌﾗｸﾞ = 0 "

	Call csSQLMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL2", xSql, xParameterList)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afSearchDenpyoSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afSearchDenpyoSQL = true
    Case SQL_DATA_NONE
	    apintResult = P_CON_MEISAI_RESULT_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
    End Select
	Set xParameterList = Nothing
	
End Function

Function afIsExistSelect(ByVal vSelectValues)
'************************************************************************
'*  関数名      : Function afIsExistSelect()
'*  機能概要    : 選択有無の判定処理
'*  引数        : ByVal vSelectValues : 選択値(IN)
'*  戻り値      : 0:"選択無し"の選択時、1:"選択無し"以外の選択時
'*  備考        :
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
	afIsExistSelect = cfIIf(InStr("," & vSelectValues & "," , ",0,") <> 0, 0, 1)
End Function

Function afCheckZaikoControl()
'************************************************************************
'*  関数名      : Function afCheckZaikoControl()
'*  機能概要    : 在庫ｺﾝﾄﾛｰﾙの判定処理
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev 16.3.18  CPU負荷軽減のため、発注入力更新ワークSQL分割 by 末永
'*              : Rev.17.4.27 No.17_013 タイムアウト・内部エラー改善  by 西野
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
	Dim xTempCnt
	Dim xTempTbl()

	afCheckZaikoControl = False

	Call csMonitorLog("meisai_ajax_search.asp", "afCheckZaikoControl")

	Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT 決算日, 月度ﾌﾗｸﾞ, 締年月,"
    xSql = xSql & "        CASE WHEN IsNull(締年月, '')<>'' THEN LEFT(REPLACE(CONVERT(VARCHAR, DATEADD(m, 1, 締年月 + '/01'), 120), '-', '/'), 7) ELSE Null END "
    xSql = xSql & " FROM M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN M_企業 WITH(NOLOCK)"
    xSql = xSql & " ON M_企業.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
    xSql = xSql & " WHERE M_在庫ｺﾝﾄﾛｰﾙ.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)

	Call csSQLMonitorLog("meisai_ajax_search.asp", "afCheckZaikoControl", xSql, xParameterList)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afCheckZaikoControl(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		xblnZaikoControlFlg = True
        xKessanbi = CLng(xTempTbl(0,0))
        xGatsudoFlg = CLng(xTempTbl(1,0))
        xZaikoShimebi = xTempTbl(2,0)
        xZaikoNengetu = xTempTbl(3,0)
    Case SQL_DATA_NONE
	    xblnZaikoControlFlg = False
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Exit Function
    End Select
	Set xParameterList = Nothing

	afCheckZaikoControl = True

End Function

Function afUpdateNyushukka()
'************************************************************************
'*  関数名      : Function afUpdateNyushukka()
'*  機能概要    : 入出荷伝票更新処理(ソフメリ使用時)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'*              : Rev.18.8.28 【保守対応】明細単位にて検索時、同一伝票中に検品済のものがある場合、未検品明細の数量を変更した場合にヘッダと明細で金額差異が発生する不具合を修正  by 末永
'************************************************************************    
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xIdx
	Dim xUpdCnt
    Dim xTempArr
    Dim xUpdateDate

    afUpdateNyushukka = False

    Call csMonitorLog("meisai_ajax_search.asp", "afUpdateNyushukka")

    xUpdateDate = cfSetDatetime()

    Set xParameterList = New ParameterList

    'ｻﾌﾞMF更新処理

    xSql = ""
    xSql = xSql & " UPDATE S_入出荷予定伝票ｻﾌﾞMF SET"
    xSql = xSql & " 検品ﾁｪｯｸﾌﾗｸﾞ = 1"
    If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then
        xSql = xSql & ",実施日 = WS_未検品一覧_ｻﾌﾞ.実施日"
        xSql = xSql & ",食種名 = WS_未検品一覧_ｻﾌﾞ.食種名"
        xSql = xSql & ",提供時間CD = WS_未検品一覧_ｻﾌﾞ.提供時間CD"
        xSql = xSql & ",料理名 = WS_未検品一覧_ｻﾌﾞ.料理名"
    End If
    xSql = xSql & ",ﾕｰｻﾞID = ?"
    xSql = xSql & ",更新日付 = ?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)	        'ﾕｰｻﾞID…Varchar(8)
    Call xParameterList.AddVarchar(xUpdateDate, 19)	            '更新日付…Varchar(19)
    xSql = xSql & " FROM WS_未検品一覧_ｻﾌﾞ "
    xSql = xSql & " WHERE "
    xSql = xSql & " WS_未検品一覧_ｻﾌﾞ.企業CD = ?"
    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.SESSIONID = ?"
    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.作成日時 = ?"
    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
    xSql = xSql & " AND S_入出荷予定伝票ｻﾌﾞMF.企業CD =WS_未検品一覧_ｻﾌﾞ.企業CD"
    xSql = xSql & " AND S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 =WS_未検品一覧_ｻﾌﾞ.伝票番号"
    xSql = xSql & " AND S_入出荷予定伝票ｻﾌﾞMF.行番号 =WS_未検品一覧_ｻﾌﾞ.行番号"
    xSql = xSql & " AND 検品指定ﾌﾗｸﾞ = 1"
    xSql = xSql & " AND 検品ﾌﾗｸﾞ_ｻﾌﾞMF = 0"
    If xlngIsanCnt > 0 Then
        xSql = xSql & " AND NOT 伝票番号 IN ("
        For xIdx = 0 To xlngIsanCnt - 1
            If xIdx <> 0 Then
                xSql = xSql & ","    
            End If
            xSql = xSql & " ?"
            Call xParameterList.AddNumeric(xarrIsanTbl(1, xIdx), 8, 0)	    '伝票番号…Numeric(8, 0)
        Next
        xSql = xSql & " )"
    End If

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
	xParameterList.Clear()

    If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then
        '入出荷伝票MFの更新
        xSql = ""
        xSql = xSql & " UPDATE S_入出荷予定伝票MF SET "
        xSql = xSql & " 仕入数量 = WS_未検品一覧_ｻﾌﾞ.仕入数量"
        xSql = xSql & ",店舗仕入金額 = (CASE WHEN WS_未検品一覧_ｻﾌﾞ.伝票区分=1 THEN -1 ELSE 1 END) * WS_未検品一覧_ｻﾌﾞ.店舗仕入金額"
        xSql = xSql & ",仕入金額 = (CASE WHEN WS_未検品一覧_ｻﾌﾞ.伝票区分=1 THEN -1 ELSE 1 END) * WS_未検品一覧_ｻﾌﾞ.仕入金額"
        If xlngSuryoKubun = P_CON_SURYO_KUBUN_HACCHU_TANI Then
            xSql = xSql & ",発注数量 = WS_未検品一覧_ｻﾌﾞ.発注数量"
        End If
        xSql = xSql & ",ﾕｰｻﾞID = ?"
        xSql = xSql & ",更新日付 = ?"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	        'ﾕｰｻﾞID…Varchar(8)
        Call xParameterList.AddVarchar(xUpdateDate, 19)	            '更新日付…Varchar(19)
        xSql = xSql & " FROM WS_未検品一覧_ｻﾌﾞ"
        xSql = xSql & " WHERE WS_未検品一覧_ｻﾌﾞ.企業CD = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.SESSIONID = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.作成日時 = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	        '作成日時…Varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
        xSql = xSql & " AND S_入出荷予定伝票MF.企業CD = WS_未検品一覧_ｻﾌﾞ.企業CD"
        xSql = xSql & " AND S_入出荷予定伝票MF.企業伝票番号 = WS_未検品一覧_ｻﾌﾞ.伝票番号"
        xSql = xSql & " AND S_入出荷予定伝票MF.行番号 = WS_未検品一覧_ｻﾌﾞ.行番号"
        xSql = xSql & " AND 検品指定ﾌﾗｸﾞ = 1 "
        xSql = xSql & " AND 検品ﾌﾗｸﾞ_ｻﾌﾞMF = 0 "
        xSql = xSql & " AND 仕入数量_変更前 <> WS_未検品一覧_ｻﾌﾞ.仕入数量"
        If xlngIsanCnt > 0 Then
            xSql = xSql & " AND NOT 伝票番号 IN ("
            For xIdx = 0 To xlngIsanCnt - 1
                If xIdx <> 0 Then
                    xSql = xSql & ","    
                End If
                xSql = xSql & " ?"
                Call xParameterList.AddNumeric(xarrIsanTbl(1, xIdx), 8, 0)	    '伝票番号…Numeric(8, 0)
            Next
            xSql = xSql & " )"
        End If

        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResult = P_CON_MEISAI_RESULT_ERROR
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
        
        '入出荷予定伝票HF
        xSql = ""
        xSql = xSql & " UPDATE S_入出荷予定伝票HF SET "
        xSql = xSql & " 店舗伝票合計金額 = (CASE WHEN WS_未検品一覧_ｻﾌﾞ.伝票区分=1 THEN -1 ELSE 1 END) * WS_未検品一覧_ｻﾌﾞ.店舗伝票合計金額"
        xSql = xSql & ",店舗伝票外税対象金額 = (CASE WHEN WS_未検品一覧_ｻﾌﾞ.伝票区分=1 THEN -1 ELSE 1 END) * WS_未検品一覧_ｻﾌﾞ.店舗伝票外税対象金額"
        xSql = xSql & ",店舗伝票外税消費税金額 = (CASE WHEN WS_未検品一覧_ｻﾌﾞ.伝票区分=1 THEN -1 ELSE 1 END) * WS_未検品一覧_ｻﾌﾞ.店舗伝票外税消費税金額"
        xSql = xSql & ",伝票合計金額 = (CASE WHEN WS_未検品一覧_ｻﾌﾞ.伝票区分=1 THEN -1 ELSE 1 END) * WS_未検品一覧_ｻﾌﾞ.伝票合計金額"
        xSql = xSql & ",伝票外税対象金額 = (CASE WHEN WS_未検品一覧_ｻﾌﾞ.伝票区分=1 THEN -1 ELSE 1 END) * WS_未検品一覧_ｻﾌﾞ.伝票外税対象金額"
        xSql = xSql & ",伝票外税消費税金額 = (CASE WHEN WS_未検品一覧_ｻﾌﾞ.伝票区分=1 THEN -1 ELSE 1 END) * WS_未検品一覧_ｻﾌﾞ.伝票外税消費税金額"
        xSql = xSql & ",ﾕｰｻﾞID = ?"
        xSql = xSql & ",更新日付 = ?"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	        'ﾕｰｻﾞID…Varchar(8)
        Call xParameterList.AddVarchar(xUpdateDate, 19)	            '更新日付…Varchar(19)
        xSql = xSql & " FROM "
        xSql = xSql & " ( SELECT SESSIONID"
        xSql = xSql & "         ,作成日時"
        xSql = xSql & "         ,サーバー名"
        xSql = xSql & "         ,企業CD"
        xSql = xSql & "         ,伝票番号"
        xSql = xSql & "         ,SUM(dbo.fn_CalculateHasuu(店舗仕入金額,合計端数桁数,合計端数処理区分)) AS 店舗伝票合計金額"
        xSql = xSql & "         ,SUM(CASE WHEN 消費税区分 = 0 THEN dbo.fn_CalculateHasuu(店舗仕入金額,合計端数桁数,合計端数処理区分) ELSE 0 END) AS 店舗伝票外税対象金額"
        xSql = xSql & "         ,dbo.fn_CalculateHasuu(SUM(CASE WHEN 消費税区分 = 0 THEN 店舗仕入金額 ELSE 0 END) * CASE WHEN 仕入日 < 新消費税開始日 THEN 旧消費税率 ELSE 新消費税率 END / 100,消費税端数桁数,消費税端数処理区分) AS 店舗伝票外税消費税金額"
        xSql = xSql & "         ,SUM(dbo.fn_CalculateHasuu(仕入金額,合計端数桁数,合計端数処理区分)) AS 伝票合計金額"
        xSql = xSql & "         ,SUM(CASE WHEN 消費税区分 = 0 THEN dbo.fn_CalculateHasuu(仕入金額,合計端数桁数,合計端数処理区分) ELSE 0 END) AS 伝票外税対象金額"
        xSql = xSql & "         ,dbo.fn_CalculateHasuu(SUM(CASE WHEN 消費税区分 = 0 THEN 仕入金額 ELSE 0 END) * CASE WHEN 仕入日 < 新消費税開始日 THEN 旧消費税率 ELSE 新消費税率 END / 100,消費税端数桁数,消費税端数処理区分) AS 伝票外税消費税金額"
        xSql = xSql & "         ,MAX(検品指定ﾌﾗｸﾞ) AS 検品指定ﾌﾗｸﾞ"
        xSql = xSql & "         ,MIN(検品ﾌﾗｸﾞ_ｻﾌﾞMF) AS 検品ﾌﾗｸﾞ_ｻﾌﾞMF"
        xSql = xSql & "         ,伝票区分"
        xSql = xSql & "   FROM WS_未検品一覧_ｻﾌﾞ "
        xSql = xSql & "   LEFT JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
        xSql = xSql & "   ON ID = 1"
        xSql = xSql & "   WHERE WS_未検品一覧_ｻﾌﾞ.企業CD = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.SESSIONID = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.作成日時 = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	        '作成日時…Varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
        xSql = xSql & " GROUP BY SESSIONID, 作成日時, サーバー名, 企業CD, 伝票番号"
        xSql = xSql & " ,旧消費税率,新消費税率,消費税端数桁数,消費税端数処理区分,仕入日,新消費税開始日,伝票区分"
        xSql = xSql & " ) WS_未検品一覧_ｻﾌﾞ"
        xSql = xSql & " WHERE WS_未検品一覧_ｻﾌﾞ.企業CD = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.SESSIONID = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.作成日時 = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	        '作成日時…Varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
        xSql = xSql & " AND S_入出荷予定伝票HF.企業CD = WS_未検品一覧_ｻﾌﾞ.企業CD"
        xSql = xSql & " AND S_入出荷予定伝票HF.企業伝票番号 = WS_未検品一覧_ｻﾌﾞ.伝票番号"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.検品指定ﾌﾗｸﾞ = 1 "
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.検品ﾌﾗｸﾞ_ｻﾌﾞMF = 0 " 
        xTempArr = Split(xstrChkDenpyoNo, ",")
        xSql = xSql & " AND 伝票番号 IN ("
        For xIdx = 0 To UBound(xTempArr)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 8, 0)		'伝票番号:Numeric(8, 0)
        Next
        xSql = xSql & ") "

        If xlngIsanCnt > 0 Then
            xSql = xSql & " AND NOT 伝票番号 IN ("
            For xIdx = 0 To xlngIsanCnt - 1
                If xIdx <> 0 Then
                    xSql = xSql & ","    
                End If
                xSql = xSql & " ?"
                Call xParameterList.AddNumeric(xarrIsanTbl(1, xIdx), 8, 0)	    '伝票番号…Numeric(8, 0)
            Next
            xSql = xSql & " )"
        End If
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResult = P_CON_MEISAI_RESULT_ERROR
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select        

        xParameterList.Clear()
        '入出荷予定伝票ｻﾌﾞHF
        xSql = ""
        xSql = xSql & " UPDATE S_入出荷予定伝票ｻﾌﾞHF SET "
        xSql = xSql & " 伝票内税消費税金額 = WS_未検品一覧_ｻﾌﾞ.伝票内税消費税金額"
        xSql = xSql & ",店舗伝票内税消費税金額 = WS_未検品一覧_ｻﾌﾞ.店舗伝票内税消費税金額"
        xSql = xSql & ",ﾕｰｻﾞID = ?"
        xSql = xSql & ",更新日付 = ?"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	        'ﾕｰｻﾞID…Varchar(8)
        Call xParameterList.AddVarchar(xUpdateDate, 19)	            '更新日付…Varchar(19)
        xSql = xSql & " FROM "
        xSql = xSql & " ( SELECT SESSIONID"
        xSql = xSql & "         ,作成日時"
        xSql = xSql & "         ,サーバー名"
        xSql = xSql & "         ,企業CD"
        xSql = xSql & "         ,伝票番号"
        xSql = xSql & "         ,dbo.fn_CalculateHasuu(SUM(CASE WHEN 消費税区分 = 1 THEN dbo.fn_CalculateHasuu(仕入金額,合計端数桁数,合計端数処理区分) ELSE 0 END) * CASE WHEN 仕入日 < 新消費税開始日 THEN 旧消費税率 ELSE 新消費税率 END / (100 + CASE WHEN 仕入日 < 新消費税開始日 THEN 旧消費税率 ELSE 新消費税率 END),消費税端数桁数,消費税端数処理区分)  AS 伝票内税消費税金額"
        xSql = xSql & "         ,dbo.fn_CalculateHasuu(SUM(CASE WHEN 消費税区分 = 1 THEN dbo.fn_CalculateHasuu(店舗仕入金額,合計端数桁数,合計端数処理区分) ELSE 0 END) * CASE WHEN 仕入日 < 新消費税開始日 THEN 旧消費税率 ELSE 新消費税率 END / (100 + CASE WHEN 仕入日 < 新消費税開始日 THEN 旧消費税率 ELSE 新消費税率 END),消費税端数桁数,消費税端数処理区分)  AS 店舗伝票内税消費税金額"
        xSql = xSql & "   FROM WS_未検品一覧_ｻﾌﾞ "
        xSql = xSql & "   LEFT JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
        xSql = xSql & "   ON ID = 1"
        xSql = xSql & "   WHERE WS_未検品一覧_ｻﾌﾞ.企業CD = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.SESSIONID = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.作成日時 = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	        '作成日時…Varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
        xSql = xSql & " GROUP BY SESSIONID, 作成日時, サーバー名, 企業CD, 伝票番号"
        xSql = xSql & " ,旧消費税率,新消費税率,消費税端数桁数,消費税端数処理区分,仕入日,新消費税開始日"
        xSql = xSql & " ) WS_未検品一覧_ｻﾌﾞ"
        xSql = xSql & " WHERE WS_未検品一覧_ｻﾌﾞ.企業CD = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.SESSIONID = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.作成日時 = ?"
        xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	        '作成日時…Varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
        xSql = xSql & " AND S_入出荷予定伝票ｻﾌﾞHF.企業CD = WS_未検品一覧_ｻﾌﾞ.企業CD"
        xSql = xSql & " AND S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 = WS_未検品一覧_ｻﾌﾞ.伝票番号"

        xSql = xSql & " AND 伝票番号 IN ("
        For xIdx = 0 To UBound(xTempArr)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 8, 0)		'伝票番号:Numeric(8, 0)
        Next
        xSql = xSql & ") "

        If xlngIsanCnt > 0 Then
            xSql = xSql & " AND NOT 伝票番号 IN ("
            For xIdx = 0 To xlngIsanCnt - 1
                If xIdx <> 0 Then
                    xSql = xSql & ","    
                End If
                xSql = xSql & " ?"
                Call xParameterList.AddNumeric(xarrIsanTbl(1, xIdx), 8, 0)	    '伝票番号…Numeric(8, 0)
            Next
            xSql = xSql & " )"
        End If
            
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResult = P_CON_MEISAI_RESULT_ERROR
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
    End If

    Set xParameterList = Nothing

    afUpdateNyushukka = True


End Function	

Function afUpdateKenpinFlg()
'************************************************************************
'*  関数名      : Function afUpdateKenpinFlg()
'*  機能概要    : 検品指定ﾌﾗｸﾞ更新処理(ソフメリ使用時)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'************************************************************************    
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xIdx
	Dim xUpdCnt

    afUpdateKenpinFlg = False

    Call csMonitorLog("meisai_ajax_search.asp", "afUpdateKenpinFlg")

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " UPDATE WS_未検品一覧_ｻﾌﾞ"
    xSql = xSql & " SET 検品ﾌﾗｸﾞ_ｻﾌﾞHF = WK_未検品一覧.検品ﾌﾗｸﾞ_ｻﾌﾞHF"
    xSql = xSql & " FROM ("
    xSql = xSql & "     SELECT SESSIONID, 作成日時, サーバー名, 企業CD, 発注書兼納品書番号, CASE WHEN 発注書兼納品書番号 = 0 THEN 伝票番号 ELSE 0 END AS 伝票番号, MIN(検品指定ﾌﾗｸﾞ) AS 検品ﾌﾗｸﾞ_ｻﾌﾞHF"
    xSql = xSql & "     FROM WS_未検品一覧_ｻﾌﾞ "
    xSql = xSql & "     WHERE 企業CD = ?"
    xSql = xSql & "     AND SESSIONID = ?"
    xSql = xSql & "     AND 作成日時 = ?"
    xSql = xSql & "     AND サーバー名 = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
    xSql = xSql & "     GROUP BY SESSIONID, 作成日時, サーバー名, 企業CD, 発注書兼納品書番号, CASE WHEN 発注書兼納品書番号 = 0 THEN 伝票番号 ELSE 0 END"
    xSql = xSql & " ) WK_未検品一覧"
    xSql = xSql & " WHERE WS_未検品一覧_ｻﾌﾞ.企業CD = ?"
    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.SESSIONID = ?"
    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.作成日時 = ?"
    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.企業CD = WK_未検品一覧.企業CD"
    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.SESSIONID = WK_未検品一覧.SESSIONID"
    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.作成日時 = WK_未検品一覧.作成日時"
    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.サーバー名 = WK_未検品一覧.サーバー名"
    xSql = xSql & " AND WK_未検品一覧.伝票番号 = CASE WHEN WK_未検品一覧.伝票番号 = 0 THEN 0 ELSE WS_未検品一覧_ｻﾌﾞ.伝票番号 END"
    xSql = xSql & " AND WK_未検品一覧.発注書兼納品書番号 = CASE WHEN WK_未検品一覧.発注書兼納品書番号 = 0 THEN 0 ELSE WS_未検品一覧_ｻﾌﾞ.発注書兼納品書番号 END"

    xSql = xSql & " AND WS_未検品一覧_ｻﾌﾞ.検品ﾌﾗｸﾞ_ｻﾌﾞHF = 0"

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afUpdateKenpinFlg(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afUpdateKenpinFlg = True

End Function


Function afGetTeikyoJikan()
'************************************************************************
'*  関数名      : Function afGetTeikyoJikan()
'*  機能概要    : 提供時間リスト取得処理(ソフメリ使用時)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'************************************************************************   
    Dim xSql
    Dim xParameterList
    Dim xResultCode

	afGetTeikyoJikan = False

	Call csMonitorLog("meisai_ajax_search.asp", "afGetTeikyoJikan")

	Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT 提供時間CD, 提供時間名称"
    xSql = xSql & " FROM MNT_提供時間 WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)

	Call csSQLMonitorLog("meisai_ajax_search.asp", "afCheckZaikoControl", xSql, xParameterList)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTeikyoJikanCnt, xTeikyoJikanTbl, "afGetTeikyoJikan(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase xTeikyoJikanTbl
		xTeikyoJikanCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Exit Function
    End Select
	Set xParameterList = Nothing

	afGetTeikyoJikan = True
End Function

Function afChkIsan()
'************************************************************************
'*  関数名      : Function afChkIsan()
'*  機能概要    : 違算チェック処理(ソフメリ使用時)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'*              : Rev.17.4.4   No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554)  by 力久
'************************************************************************   
    Dim xSql
    Dim xParameterList
    Dim xResultCode

	afChkIsan = False

	Call csMonitorLog("meisai_ajax_search.asp", "afChkIsan")

	Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT [WS_未検品一覧_ｻﾌﾞ].[発注書兼納品書番号],[WS_未検品一覧_ｻﾌﾞ].[伝票番号]"
    xSql = xSql & " FROM ( "
    xSql = xSql & "     SELECT 企業CD,SESSIONID,作成日時,サーバー名"
    xSql = xSql & "           ,仕入先CD,発注書兼納品書番号,伝票番号"
    xSql = xSql & "           ,SUM(仕入金額) AS 伝票仕入金額"
    xSql = xSql & "           ,SUM(店舗仕入金額) AS 店舗伝票仕入金額"
    xSql = xSql & "           ,MAX(検品指定ﾌﾗｸﾞ) AS 検品指定ﾌﾗｸﾞ"
    xSql = xSql & "     FROM [WS_未検品一覧_ｻﾌﾞ] WITH(NOLOCK)"
    xSql = xSql & "     GROUP BY [企業CD],[SESSIONID],[作成日時],[サーバー名],[仕入先CD],[発注書兼納品書番号],[伝票番号]"
    xSql = xSql & " ) AS WS_未検品一覧_ｻﾌﾞ"
    xSql = xSql & " LEFT JOIN [S_売上伝票HF] WITH(NOLOCK)"
    xSql = xSql & " ON [S_売上伝票HF].[企業CD] = [WS_未検品一覧_ｻﾌﾞ].[企業CD]"
    xSql = xSql & " AND [S_売上伝票HF].[企業伝票番号] = [WS_未検品一覧_ｻﾌﾞ].[伝票番号]"
    xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業仕入先].[企業CD] = [WS_未検品一覧_ｻﾌﾞ].[企業CD]"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [WS_未検品一覧_ｻﾌﾞ].[仕入先CD]"

    xSql = xSql & " WHERE [WS_未検品一覧_ｻﾌﾞ].[企業CD] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
    xSql = xSql & " AND ([WS_未検品一覧_ｻﾌﾞ].[店舗伝票仕入金額] <> [S_売上伝票HF].[店舗伝票合計金額]"
    xSql = xSql & " OR [WS_未検品一覧_ｻﾌﾞ].[伝票仕入金額] <> [S_売上伝票HF].[伝票合計金額])"
    xSql = xSql & " AND [S_売上伝票HF].[店舗伝票合計金額] IS NOT NULL"     
    xSql = xSql & " AND [S_売上伝票HF].[伝票合計金額] IS NOT NULL"
    xSql = xSql & " AND [WS_未検品一覧_ｻﾌﾞ].[検品指定ﾌﾗｸﾞ] = 1"
    xSql = xSql & " AND ([M_企業仕入先].[伝票制御区分] <> 0"
    xSql = xSql & " OR [M_企業仕入先].[検品制御区分] <> 0)"
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afChkIsan", xSql, xParameterList)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xlngIsanCnt, xarrIsanTbl, "afChkIsan(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apintResult = P_CON_MEISAI_ISAN_NG
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Exit Function
    End Select
	Set xParameterList = Nothing

	afChkIsan = True

End Function

Function afUpdateWkData()
'************************************************************************
'*  関数名      : Function afUpdateWkData()
'*  機能概要    : 違算チェック処理(ソフメリ使用時)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'************************************************************************   
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xIdx
	Dim xUpdCnt

    afUpdateWkData = False

    Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWkData")

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " UPDATE WK_未検品一覧_最新"
    xSql = xSql & " SET 検品指定ﾌﾗｸﾞ = WK_未検品一覧.検品指定ﾌﾗｸﾞ"
    xSql = xSql & "    ,仕入数量 = WK_未検品一覧.仕入数量"
    xSql = xSql & "    ,発注数量 = WK_未検品一覧.発注数量"
    xSql = xSql & "    ,仕入金額 = WK_未検品一覧.仕入金額"
    xSql = xSql & "    ,店舗仕入金額 = WK_未検品一覧.店舗仕入金額"
    xSql = xSql & "    ,提供時間CD = WK_未検品一覧.提供時間CD"
    xSql = xSql & "    ,実施日 = WK_未検品一覧.実施日"
    xSql = xSql & "    ,食種名 = WK_未検品一覧.食種名"
    xSql = xSql & "    ,料理名 = WK_未検品一覧.料理名"
    xSql = xSql & "    ,仕入数量_変更前 = WK_未検品一覧.仕入数量_変更前"

    xSql = xSql & " FROM WS_未検品一覧_ｻﾌﾞ WK_未検品一覧_最新"
    xSql = xSql & " LEFT JOIN WS_未検品一覧_ｻﾌﾞ WK_未検品一覧"
    xSql = xSql & " ON WK_未検品一覧.SESSIONID = WK_未検品一覧_最新.SESSIONID"
    xSql = xSql & " AND WK_未検品一覧.サーバー名 = WK_未検品一覧_最新.サーバー名"
    xSql = xSql & " AND WK_未検品一覧.企業CD = WK_未検品一覧_最新.企業CD"
    xSql = xSql & " AND WK_未検品一覧.伝票番号 = WK_未検品一覧_最新.伝票番号"
    xSql = xSql & " AND WK_未検品一覧.行番号 = WK_未検品一覧_最新.行番号"
    
    xSql = xSql & " WHERE WK_未検品一覧_最新.企業CD = ?"
    xSql = xSql & " AND WK_未検品一覧_最新.SESSIONID = ?"
    xSql = xSql & " AND WK_未検品一覧_最新.作成日時 = ?"
    xSql = xSql & " AND WK_未検品一覧_最新.サーバー名 = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ログイン企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)	    'サーバー名…Varchar(20)
    xSql = xSql & " AND WK_未検品一覧.企業CD = WK_未検品一覧_最新.企業CD"
    xSql = xSql & " AND WK_未検品一覧.SESSIONID = WK_未検品一覧_最新.SESSIONID"
    xSql = xSql & " AND WK_未検品一覧.作成日時 = ?"
    Call xParameterList.AddVarchar(apstrPreSysDate, 19)	        '作成日時…Varchar(19)
    xSql = xSql & " AND WK_未検品一覧.サーバー名 = WK_未検品一覧_最新.サーバー名"
    xSql = xSql & " AND WK_未検品一覧.伝票番号 = WK_未検品一覧_最新.伝票番号"
    xSql = xSql & " AND WK_未検品一覧.行番号 = WK_未検品一覧_最新.行番号"

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afUpdateWkData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResult = P_CON_MEISAI_RESULT_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afUpdateWkData = True


End Function

Function afDeleteWKData()
'************************************************************************
'*  関数名      : Function afDeleteWKData
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : ByVal vstrWorkCreateDate : 作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev.17.4.27 No.17_013 タイムアウト・内部エラー改善  by 西野
'*              : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 By 石川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode
    
    afDeleteWKData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    If Not apblnSoftMeritFlg Then
        xSql = xSql & "DELETE FROM [WS_未検品一覧]"
        xSql = xSql & " WHERE [企業CD]  = ?"
        xSql = xSql & " AND [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時]  = ?"
        xSql = xSql & " AND [サーバー名] = ?" 
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)        '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名
    Else
        xSql = xSql & "DELETE FROM [WS_未検品一覧_ｻﾌﾞ]"
        xSql = xSql & " WHERE [企業CD]   = ?"
        xSql = xSql & " AND [SESSIONID]  = ?"
        xSql = xSql & " AND [作成日時]   = ?"
        xSql = xSql & " AND [サーバー名] = ?" 
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)        '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名
    End If

    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDeleteWork_BeforeInsert(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afDeleteWKData = True
    Case Else
        'SQL_NG
        afDeleteWork_BeforeInsert = False
        If cfSystemRetryPossible(xResultCode) Then
            apintResult = P_CON_ERROR_RETRY
        Else
            apintResult = P_CON_ERROR_NOT_RETRY
        End If
    End Select
    Set xParameterList = Nothing

End Function

%>
