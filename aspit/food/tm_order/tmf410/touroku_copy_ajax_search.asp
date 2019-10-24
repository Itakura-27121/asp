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
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_tmf410/Tenpo_tmf410_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_tmf410/Tenpo_tmf410_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_tmf410/Tenpo_tmf410_Search_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf410/Const.asp"-->
<!--#INCLUDE FILE="../tmf410/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf410/default_html.asp"-->
<!--#INCLUDE FILE="../tmf410/touroku_copy_js.asp"-->
<!--#INCLUDE FILE="../tmf410/function_tourokucopy_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : touroku_copy_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'*              : Rev 14.6.6  仕入別設定、部門別設定の追加 by 原田
'************************************************************************
	'【明細の列INDEX】
	Const P_CON_COL_XCOLUMN_CD               = 0    '項目CD（業態CD or 店舗CD)
	Const P_CON_COL_XCOLUMN_NM               = 1    '項目名称(業態名称 or 店舗名称)
	Const P_CON_COL_HACCHUBUNRUI_CD          = 2    '発注分類CD
	Const P_CON_COL_HACCHUBUNRUI_NM          = 3    '発注分類名称
	Const P_CON_COL_START_DAY                = 4    '使用開始日
	Const P_CON_COL_END_DAY                  = 5    '使用終了日
	Const P_CON_COL_USE_KUBUN                = 6    '使用業務区分
	Const P_CON_COL_HBCTRL_SHIIRE_FLG        = 7    'M_発注分類制御_仕入先のデータの有無
	Const P_CON_COL_HBCTRL_TENPO_OB          = 8    'M_発注分類制御_店舗・オーダーブック制御区分
	'--Rev 14/6/6 --------------------------------------------------------------------------------
	Const P_CON_COL_HB_SELECT                = 9    'M_発注分類選択のデータの有無
	Const P_CON_COL_HB_SELECT_BUMON          = 10   'M_部門発注分類選択のデータの有無
	'---------------------------------------------------------------------------------------------
	Const P_CON_COL_HBNAME_CHG_FLG           = 11   '発注分類名称変更フラグ
	Const P_CON_COL_STARTDAY_CHG_FLG         = 12   '使用開始日変更フラグ
	Const P_CON_COL_ENDDAY_CHG_FLG           = 13   '使用終了日変更フラグ
	Const P_CON_COL_USEKBN_HACCHU_CHG_FLG    = 14   '使用区分_発注変更フラグ
	Const P_CON_COL_USEKBN_ZAIKO_CHG_FLG     = 15   '使用区分_在庫変更フラグ
	Const P_CON_COL_HBCTRL_SHIIRE_CHG_FLG    = 16   '発注分類制御_仕入先変更フラグ
	Const P_CON_COL_HBCTRL_TENPO_CHG_FLG     = 17   '発注分類制御_店舗変更フラグ
	'--Rev 14/6/6 --------------------------------------------------------------------------------
	Const P_CON_COL_HB_SELECT_FLG            = 18   'M_発注分類選択変更フラグ
	Const P_CON_COL_HB_SELECT_BUMON_FLG      = 19   'M_部門発注分類選択変更フラグ
	'---------------------------------------------------------------------------------------------
	Const P_CON_COL_COPY_TARGET_FLG          = 20   '複写対象フラグ
	Const P_CON_COL_TOUROKU_JOUKYOU_KBN      = 21   '登録状況区分
	
	'■変数宣言
	Dim apintShoriMode              '処理モード
	Dim apintCopyTouroku            '処理結果
	Dim xintDirection               'ページ遷移方向【0:そのまま -1:前のページ 1:次のページ】
	Dim xlngRcdNum                  '選択レコード
	Dim xWkCreateFlg                'Wk作成フラグ【0:作成しない　1:作成する】
	Dim xintMaxCount				'表示件数
	Dim apintShinkiFlg              '登録状況・新規登録
	Dim apintKoushinFlg             '登録状況・既存の発注分類に上書き
	Dim xintHacchuBunruiTanni		'発注分類設定単位
	Dim xstrGyotai                  '業態CD
	Dim xarrGyotaiCD                '業態CD格納配列
	Dim xstrTenpoIdx                '店舗インデックス
	Dim xstrShiteibi			    '使用期間・指定日
	Dim xintUseEndFlg               '使用期間区分・使用終了  【0:False 1:True】
	Dim xintUseNowFlg               '使用期間区分・使用中    【0:False 1:True】
	Dim xintUseBeforeFlg            '使用期間区分・使用開始前【0:False 1:True】
	Dim xintShiyouGyomuKbn			'使用業務区分
	Dim xintHacchuBunruiKbn         '発注分類指定区分
	Dim xstrHacchuBunruiCD_From		'発注分類コード(From)
	Dim xintHacchuBunruiCD_To		'発注分類コード(To)
	Dim xstrHacchuBunruiNm			'発注分類名称
	
	'--複写対象
	Dim xHBNameCopyFlg              '発注分類名称
	Dim xShiyouKikanCopyFlg         '使用期間
	Dim xShiyouGyomuKbnCopyFlg      '使用業務区分
	Dim xOBCtrlShiireCopyFlg        '発注分類制御_仕入先
	Dim xOBCtrlTenpoCopyFlg         '発注分類制御_店舗
	Dim xDispCtrCopyFlg             '表示制御設定
	
	'--複写元データ
	Dim xintSourceColumnCD          'KeyCD
	Dim xintSourceHBTanni           '発注分類設定単位 
	Dim xintSourceHBCode            '発注分類CD
	Dim xstrSourceHBName            '発注分類名称
	Dim xstrSourceStartDay          '使用開始日
	Dim xstrSourceEndDay            '使用終了日
	Dim xintSourceGyomuKbn          '使用業務区分
	Dim xSourceOBShiireFlg          'OB制御区分仕入先
	Dim xSourceOBTenpoFlg           'OB制御区分店舗
	Dim xintTourokuMode             '登録処理モード
	Dim apstrInitialTime            '初期表示時刻（通常時・ワーク登録時刻）
	
	'--登録チェック失敗時用
	Dim xintErrKeyCD                		'KeyCD
	Dim xintErrHBCD                 		'発注分類CD
	
	Dim apintSearchResult                   '検索結果
	Dim aparrMeisaiData()                   '検索データ格納配列
	Dim apMeisaiListCnt                     '検索データ件数
	Dim apstrSessionID                      'セッションID
	Dim xstrSystemDate                      'システム日付
	Dim apstrWkCreateTime_CopyTouroku       '作成日時
	Dim xintOBShiireFlg                     'OB制御区分仕入先・変更ﾌﾗｸﾞ
	
	Dim apintHBDispFlg_Shiiresaki   '発注分類表示制御使用フラグ_仕入先【0:使用しない 1:使用する】
	Dim apintHBDispFlg_Bumon        '発注分類表示制御使用フラグ_部門  【0:使用しない 1:使用する】
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	'SESSIONIDの取得
	apstrSessionID = Session.SessionID
	'システム日付の取得
	xstrSystemdate = cfSetDatetime()
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	'--検索条件
	apstrLogName            = cfRequestToCStr("strLogName")
	apstrKitenDay           = cfRequestToCStr("strKitenDay")
	apintFcMode             = cfRequestToCInt("intFcMode", 0)
	apintShoriMode          = cfRequestToCInt("intShoriMode", 0)
	xintDirection           = cfRequestToCInt("intDirection", 0)
	xlngRcdNum              = cfRequestToCLng("lngRcdNumber", 0)
	xintMaxCount            = cfRequestToCInt("intMaxCount", 15)
	xWkCreateFlg            = cfRequestToCInt("intWkCreateFlg", P_CON_WK_NOT_CREATE)
	apintShinkiFlg          = cfRequestToCInt("intShinkiFlg", 0)
	apintKoushinFlg         = cfRequestToCInt("intKoushinFlg", 0)
	xintHacchuBunruiTanni   = cfRequestToCInt("intHacchuBunruiTanni", 0)
	xstrGyotai              = cfRequestToCStr("strGyotai")
	xstrTenpoIdx            = cfRequestToCStr("strTenpo")
	xstrShiteibi            = cfRequestToCStr("strShiteibi")
	xintUseEndFlg           = cfRequestToCInt("chkShiyouKikanEnd", 0)
	xintUseNowFlg           = cfRequestToCInt("chkShiyouKikanNow", 0)
	xintUseBeforeFlg        = cfRequestToCInt("chkShiyouKikanBefore", 0)
	xintShiyouGyomuKbn      = cfRequestToCInt("intShiyouGyomuKbn", 111)
	xintHacchuBunruiKbn     = cfRequestToCInt("intHacchuBunruiShitei", 0)
	xstrHacchuBunruiCD_From = cfRequestToCStr("strHacchuBunruiCD_From")
	xintHacchuBunruiCD_To   = cfRequestToCInt("intHacchuBunruiCD_To", 0)
	xstrHacchuBunruiNm      = cfRequestToCStrWithBASP("strHacchuBunruiNM", objBASP)
	'--複写元データ
    xintSourceHBTanni       = cfRequestToCInt("intSourceHBTanni", 0)
    xintSourceHBCode        = cfRequestToCInt("intSourceHBCode", 0)
    xstrSourceHBName        = cfRequestToCStrWithBASP("strSourceHBName", objBASP)
    xstrSourceStartDay      = cfRequestToCStr("strSourceStartDay")
    xstrSourceEndDay        = cfRequestToCStr("strSourceEndDay")
    xintSourceGyomuKbn      = cfRequestToCInt("intSourceGyomuKbn", 0)
    xSourceOBShiireFlg      = cfRequestToCInt("SourceOBShiireFlg", 0)
    xSourceOBTenpoFlg       = cfRequestToCInt("SourceOBTenpoFlg", 0)
    xintSourceColumnCD      = cfRequestToCInt("intSourceColumnCD", 0)
    apstrInitialTime        = cfRequestToCStr("strInitialTime")
    '--複写対象条件
    xintTourokuMode         = cfRequestToCInt("intTourokuMode", 0)
    xHBNameCopyFlg          = cfRequestToCInt("HBNameCopyFlg", 0)
    xShiyouKikanCopyFlg     = cfRequestToCInt("ShiyouKikanCopyFlg", 0)
    xShiyouGyomuKbnCopyFlg  = cfRequestToCInt("ShiyouGyomuKbnCopyFlg", 0)
    xOBCtrlShiireCopyFlg    = cfRequestToCInt("OBCtrlSHiireCopyFlg", 0)
    xOBCtrlTenpoCopyFlg     = cfRequestToCInt("OBCtrlTenpoCopyFlg", 0)
    xDispCtrCopyFlg         = cfRequestToCInt("DispCtrCopyFlg", 0)
    
    
    '作成日時の取得
    If xWkCreateFlg = P_CON_WK_CREATE Then
        apstrWkCreateTime_CopyTouroku = xstrSystemdate
    Else
        apstrWkCreateTime_CopyTouroku = cfRequestToCStr("strWkCreateTime")
    End If
    
    '店舗ログイン時
    If apstrwkComType = CON_TENPO Then
        xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO
    End If
	
	Set objBASP = Nothing
On Error GoTo 0

    
    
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
	If apintShoriMode = P_CON_COPYTOUROKU_TOUROKU Then  '◆登録処理時
	    Call asCopyTouroku_Touroku_ajaxMain()
	Else                                                '◆ステップ実行時
	    Call asCopyTouroku_Search_ajaxMain()
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintCopyTouroku
	Case P_CON_COPY_PROC_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_COPY_PROC_DATANONE		'検索結果無し
		Response.Write("data_none")
	Case P_CON_COPY_PROC_REGISTERED
	    Call asCreateErrHtml_Registered(xintErrKeyCD,xintErrHBCD)
	    Call asCreateJavascriptHtml_TourokuCopy_AfterCheck()
	Case P_CON_COPY_PROC_NOSELECT
		
	    Call asCreateJavascriptHtml_TourokuCopy_AfterCheck()
	Case P_CON_COPY_PROC_SUCCESS	'検索成功
	    Select Case apintShoriMode
		Case P_CON_COPYTOUROKU_KENSAKU
		    Call asCreateHtml_Kensaku()
		    Call asCreateHtml_Meisai()
		    Call asCreateJavascriptHtml_TourokuCopy_AjaxSearch()
		Case P_CON_COPYTOUROKU_CHECK
		    Call asCreateHtml_Checked()
		    Call asCreateJavascriptHtml_TourokuCopy_AfterCheck()
		Case P_CON_COPYTOUROKU_KAKUNIN
		    Call asCreateHtml_Kakunin()
		    Call asCreateJavascriptHtml_TourokuCopy_Kakunin()
		Case P_CON_COPYTOUROKU_TOUROKU
		    
		End Select
		
	End Select
%>

<%'メイン処理（ステップ処理実行時）%>
<%
Sub asCopyTouroku_Search_ajaxMain()
'************************************************************************
'*  関数名      : Sub asMeisai_Search_ajaxMain()
'*  機能概要    : メイン処理（ステップ処理実行時）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    '発注分類表示制御使用フラグ取得
    If Not afGetHBDispCtrlFlg(apintHBDispFlg_Shiiresaki,apintHBDispFlg_Bumon) Then
        Exit Sub
    End If        
    
    'ワークテーブルを作成する場合
    If xWkCreateFlg = P_CON_WK_CREATE Then
        If apstrwkComType = CON_HONBU Then
            '業態CDを配列にセット
	        If xstrGyotai <> 0 then
                xarrGyotaiCD = Split(xstrGyotai,",")
            End If
        End If
        
        '▼▼トランザクションの開始▼▼
        objConn.begintrans
        
        '◆新規登録の場合
        If apintShinkiFlg = 1 Then
            If Not afInsertWk_NewRecord Then
                objConn.rollbacktrans	'ロールバック
                Exit Sub
            End If
        End If
        '◆既存の発注分類に上書きの場合
        If apintKoushinFlg = 1 Then
            
            '明細のデータをワークに登録
            If Not afInsertWk_SearchData() Then
                objConn.rollbacktrans	'ロールバック
                Exit Sub
            End If
        End If
    
	    objConn.committrans
	    '▲▲コミット▲▲
    
    Else
        
        If apintShoriMode = P_CON_COPYTOUROKU_CHECK   Then      'データチェックモードの場合
            '登録前チェック
	        If Not afCheckTouroku(xintErrKeyCD,xintErrHBCD) then
	            Exit Sub
	        End If
	        
	        apintCopyTouroku      = P_CON_COPY_PROC_SUCCESS
	        Exit Sub
	    
	    Else                                                '検索処理，確認ボタン押下後の場合
                
            '▼▼トランザクションの開始▼▼
            objConn.begintrans
            
            'ワークの更新
            If Not afUpdate_WkTbl() Then
                objConn.rollbacktrans	'ロールバック
                Exit Sub
            End If
                
	        objConn.committrans
	        '▲▲コミット▲▲
            
        End If        
    End If
    
    '明細のデータ取得
    If Not afCreateSQL() Then
        Exit Sub
    End If
    
	apintCopyTouroku      = P_CON_COPY_PROC_SUCCESS
	
End Sub
%>

<% 'メイン処理（登録時） %>
<%
Sub asCopyTouroku_Touroku_ajaxMain()
'************************************************************************
'*  関数名      : Sub asCopyTouroku_Touroku_ajaxMain()
'*  機能概要    : メイン処理（登録時）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev 13.10.4 新規作成 by 森川
'*              : Rev 14.6.6  M_発注分類選択,M_部門発注分類選択の更新処理追加 by 原田
'************************************************************************
    
    '発注分類表示制御使用フラグ取得
    If Not afGetHBDispCtrlFlg(apintHBDispFlg_Shiiresaki,apintHBDispFlg_Bumon) Then
        Exit Sub
    End If
    
    '▼▼トランザクションの開始▼▼
    objConn.begintrans
    
     
    '●登録状況・新規登録がチェックされている場合
    If apintShinkiFlg = 1 Then
        '◆発注分類マスタの更新
        If Not afInsert_HacchuBunrui_CopyTouroku() Then
            objConn.rollbacktrans	'ロールバック
            Exit Sub
        End If
        
        '◆M_発注分類制御_仕入先の更新
        If  xOBCtrlShiireCopyFlg = 1 Then
            If Not afUpdate_HBCtrl_Shiiresaki_CopyTouroku(P_CON_COPYTOUROKU_SHINKI) Then
                objConn.rollbacktrans	'ロールバック
                Exit Sub
            End If
        End If
        
        '※本部ログイン時
        If apstrwkComType = CON_HONBU Then
            '◆M_発注分類制御_店舗の更新
            'OB制御区分店舗を複写する場合のみ
            If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO And  xOBCtrlTenpoCopyFlg = 1 Then
                If Not afUpdate_HBCtrl_Tenpo_CopyTouroku(P_CON_COPYTOUROKU_SHINKI) Then
                    objConn.rollbacktrans	'ロールバック
                    Exit Sub
                End If
            End If                       
        End If
        
        'Rev 14/6/6--------------------------------------------------------------------------
        '◆M_発注分類選択の更新
        '--表示制御設定されている場合のみ更新を行う
        If apintHBDispFlg_Shiiresaki = 1 AND xDispCtrCopyFlg = 1 Then
            If Not afUpdate_HB_Select(P_CON_COPYTOUROKU_SHINKI) Then
                objConn.rollbacktrans	'ロールバック
                Exit Sub
            End If
        End If
        
        '◆M_部門発注分類選択の更新
        '--表示制御設定されている場合のみ更新を行う
        If apintHBDispFlg_Bumon = 1 AND xDispCtrCopyFlg = 1 Then
            If Not afUpdate_HB_Bumon_Select(P_CON_COPYTOUROKU_SHINKI) Then
                objConn.rollbacktrans	'ロールバック
                Exit Sub
            End If
        End If
        '------------------------------------------------------------------------------------
        
    End If
    
    '●登録状況・既存の発注分類に上書きがチェックされている場合
    If apintKoushinFlg = 1 Then
        '更新対象の情報を取得
        If afCreateSQL() = True Then        '更新対象データがある場合
            '◆発注分類マスタの更新
            If Not afUpdate_HacchuBunrui_CopyTouroku() Then
                objConn.rollbacktrans	'ロールバック
                Exit Sub
            End If
            
            '◆M_発注分類制御_仕入先の更新
            If  xOBCtrlShiireCopyFlg = 1 Then
                If Not afUpdate_HBCtrl_Shiiresaki_CopyTouroku(P_CON_COPYTOUROKU_KOUSHIN) Then
                    objConn.rollbacktrans	'ロールバック
                    Exit Sub
                End If
            End If
            
            '※本部ログイン時
            If apstrwkComType = CON_HONBU Then
                '◆M_発注分類制御_店舗の更新
                'OB制御区分店舗を複写する場合のみ
                If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO And  xOBCtrlTenpoCopyFlg = 1 Then
                    If Not afUpdate_HBCtrl_Tenpo_CopyTouroku(P_CON_COPYTOUROKU_KOUSHIN) Then
                        objConn.rollbacktrans	'ロールバック
                        Exit Sub
                    End If
                End If
            End If
            
            'Rev 14/6/6--------------------------------------------------------------------------
            '◆M_発注分類選択の更新
            '--表示制御設定されている場合のみ更新を行う
            If apintHBDispFlg_Shiiresaki = 1 AND xDispCtrCopyFlg = 1 Then
                If Not afUpdate_HB_Select(P_CON_COPYTOUROKU_KOUSHIN) Then
                    objConn.rollbacktrans	'ロールバック
                    Exit Sub
                End If
            End If
            
            '◆M_部門発注分類選択の更新
            '--表示制御設定されている場合のみ更新を行う
            If apintHBDispFlg_Bumon = 1 AND xDispCtrCopyFlg = 1 Then
                If Not afUpdate_HB_Bumon_Select(P_CON_COPYTOUROKU_KOUSHIN) Then
                    objConn.rollbacktrans	'ロールバック
                    Exit Sub
                End If
            End If
            '------------------------------------------------------------------------------------
        Else
            If apintCopyTouroku = P_CON_COPY_PROC_ERROR Then
                objConn.rollbacktrans	'ロールバック
                Exit Sub
            End If
        End If
    
    End If
    
	 objConn.committrans
	'▲▲コミット▲▲
    
    apintCopyTouroku      = P_CON_COPY_PROC_SUCCESS

End Sub
%>

<%'新規登録用レコードの挿入%>
<%
Function afInsertWk_NewRecord()
'************************************************************************
'*  関数名　　: Function afInsertWk_NewRecord()
'*  機能概要　: 新規登録用レコードの挿入
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xVal
    Dim xintCnt
    
    Dim xTable
    Dim xColumn
    Dim xName
    Dim xOBShiireVal
    
    afInsertWk_NewRecord = False
    
    'データを取得するテーブルなどの設定
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xTable    = "M_業態"
        xColumn   = "業態CD"
        xName   = "業態名称"
    Else
        xTable  = "M_店舗"
        xColumn = "店舗CD"
        xName = "店舗名称"
    End If   

    Set xParameterList = New ParameterList
    xSql = " INSERT INTO WM_発注分類複写 ("
    xSql = xSql & " SESSIONID "
    xSql = xSql & ",作成日時 "
    xSql = xSql & ",企業CD "
    xSql = xSql & ",Key区分 "
    xSql = xSql & ",KeyCD "
    xSql = xSql & ",Key名称 "
    xSql = xSql & ",発注分類CD "
    xSql = xSql & ",発注分類名称 "
    xSql = xSql & ",使用開始日 "
    xSql = xSql & ",使用終了日 "
    xSql = xSql & ",使用区分 "
    xSql = xSql & ",発注分類制御_仕入先 "
    xSql = xSql & ",発注分類制御_店舗 "
    xSql = xSql & ",発注分類名称変更フラグ "
    xSql = xSql & ",使用開始日変更フラグ "
    xSql = xSql & ",使用終了日変更フラグ "
    xSql = xSql & ",使用区分_発注変更フラグ "
    xSql = xSql & ",使用区分_在庫変更フラグ "
    xSql = xSql & ",発注分類制御_仕入先変更フラグ "
    xSql = xSql & ",発注分類制御_店舗変更フラグ "
    xSql = xSql & ",複写対象フラグ "
    xSql = xSql & ",登録状況区分 "
    xSql = xSql & ",ﾕｰｻﾞID "
    xSql = xSql & ",更新日付 ) "
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & " ? AS SESSIONID "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & ", ? AS 作成日時 "
        Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19)
    xSql = xSql & ", ? AS 企業CD "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    xSql = xSql & ", ? AS Key区分 "
        Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'Key区分（発注分類設定単位）…Numeric(1,0)
    xSql = xSql & ", " & xTable & "." & xColumn & " AS KeyCD "
    xSql = xSql & ", " & xTable & "." & xName & " AS Key名称 "
    xSql = xSql & ", 0 AS 発注分類CD"
    xSql = xSql & ", ? AS 発注分類名称"
        If xHBNameCopyFlg = 0 Then
            Call xParameterList.AddVarchar("",20)	    '発注分類名称…Varchar(20)
        Else   
            Call xParameterList.AddVarchar(xstrSourceHBName,20)	    '発注分類名称…Varchar(20)   
        End If
    xSql = xSql & ", '0000/00/00' AS 使用開始日"
        
    xSql = xSql & ", '9999/99/99' AS 使用終了日"
        
    xSql = xSql & ", ? AS 使用区分"
        If xShiyouGyomuKbnCopyFlg = 0 Then
            Call xParameterList.AddNumeric(P_CON_GYOMU_ZAIKO_HACCHU,1,0)	'使用業務区分…Numeric(1,0)
        Else
            Call xParameterList.AddNumeric(xintSourceGyomuKbn,1,0)	'使用業務区分…Numeric(1,0)
        End If
    xSql = xSql & ", '' AS 発注分類制御_仕入先 "
    
    xSql = xSql & ", ? AS 発注分類制御_店舗 "
        '※店舗ログイン時　または　複写元が業態の場合 または　OBメンテナンス設定が複写対象でない場合→「追加・削除可」
        If apstrwkComType = CON_TENPO or xintSourceHBTanni = P_CON_HB_TANNI_GYOTAI or xOBCtrlTenpoCopyFlg = 0 Then
            Call xParameterList.AddNumeric(P_CON_OB_TENPO_ADD_DELETE,1,0)	    'OBメンテナンス店舗設定…Numeric(1,0)
        Else
            Call xParameterList.AddNumeric(xSourceOBTenpoFlg,1,0)	    'OBメンテナンス店舗設定…Numeric(1,0)
        End If
    xSql = xSql & ", 0 AS 発注分類名称変更フラグ "
    xSql = xSql & ", 0 AS 使用開始日変更フラグ "
    xSql = xSql & ", 0 AS 使用終了日変更フラグ "
    xSql = xSql & ", 0 AS 使用区分_発注変更フラグ "
    xSql = xSql & ", 0 AS 使用区分_在庫変更フラグ "
    xSql = xSql & ", 0 AS 発注分類制御_仕入先変更フラグ "
    xSql = xSql & ", 0 AS 発注分類制御_店舗変更フラグ "
    xSql = xSql & ", 0 AS 複写対象フラグ "
    xSql = xSql & ", " & P_CON_COPYTOUROKU_SHINKI & " AS 登録状況区分 "
    xSql = xSql & " , ? AS ﾕｰｻﾞID "
        Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
    xSql = xSql & " , ? AS 更新日付 "
        Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
    
    xSql = xSql & " FROM " & xTable
    If apstrwkComType = CON_HONBU And xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        xSql = xSql & " INNER JOIN("
	    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", xstrTenpoIdx, xParameterList)
        xSql = xSql & " ) WK_選択店舗 "
        xSql = xSql & "ON "
        xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
    End If
    xSql = xSql & " WHERE " 
    xSql = xSql & xTable & ".企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    '※本部ログイン時
    If apstrwkComType = CON_HONBU Then  
        If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI And xstrGyotai <> 0 Then
            xSql = xSql & " AND "
            xSql = xSql & "M_業態.業態CD IN ( "
            For xIdx = 0 To Ubound(xarrGyotaiCD)-1
	            'パラメータ入力用に値をセット
	            xVal = CInt(xarrGyotaiCD(xIdx))
	            xSql = xSql & "?,"
	                Call xParameterList.AddNumeric(xVal,4,0)	'業態CD…Numeric(4,0)
	        Next
	        xVal = CInt(xarrGyotaiCD(xIdx))
	        xSql = xSql & "?) "
	            Call xParameterList.AddNumeric(xVal,4,0)	'業態CD…Numeric(4,0) 
        ElseIf xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO And xstrGyotai <> 0 Then
            xSql = xSql & " AND "
            xSql = xSql & "M_店舗.業態CD IN ("
            For xIdx = 0 To Ubound(xarrGyotaiCD)-1
	            'パラメータ入力用に値をセット
	            xVal = CInt(xarrGyotaiCD(xIdx))
	            xSql = xSql & "?,"
	                Call xParameterList.AddNumeric(xVal,4,0)	'業態CD…Numeric(4,0)
	        Next
	        xVal = CInt(xarrGyotaiCD(xIdx))
	        xSql = xSql & "?) "
	            Call xParameterList.AddNumeric(xVal,4,0)	'業態CD…Numeric(4,0)   
        End If
    Else
        xSql = xSql & " AND "
        xSql = xSql & "M_店舗.店舗CD = ? "
            Call xParameterList.AddNumeric(apintLogonTenpoCd,4,0)	'店舗CD…Numeric(4,0)
    End If
    
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afInsertWk_NewRecord(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    apintCopyTouroku = P_CON_COPY_PROC_ERROR
	    Exit Function
	End If
    
    If xintCnt = 0 Then
        apintCopyTouroku = P_CON_COPY_PROC_DATANONE
        Exit Function
    End If
    
       
    Set xParameterList = Nothing
        
        
    afInsertWk_NewRecord = True
End Function
%>

<%'検索結果をワークテーブルに登録%>
<%
Function afInsertWk_SearchData()
'************************************************************************
'*  関数名　　: Function afInsertWk_SearchData()
'*  機能概要　: 検索結果をワークテーブルに登録
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'*          　: Rev 14.6.6  INSERT項目の追加 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterlist
    Dim xIdx
    Dim xVal
    Dim xintCnt
    
    Dim xarrHacchuBunruiCD  '発注分類CD用配列
    Dim xKbn                '使用業務区分
    Dim xSign               '使用業務区分・抽出記号
    
    Dim xintShiireFlg       '発注分類表示制御使用ﾌﾗｸﾞ_仕入先
    Dim xintBumonFlg        '発注分類表示制御使用ﾌﾗｸﾞ_部門（関数の引数としてのみ使用）
    
    Dim xTable      		'テーブル名
    Dim xColumn     		'カラム名
    Dim xJoin       		'JOINするテーブル名
    Dim xName     			'JOINしたテーブルから取得する値のカラム名
  
    
    afInsertWk_SearchData = False
    
    '--M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞの取得
    If Not afGetHBDispCtrlFlg(xintShiireFlg,xintBumonFlg) Then
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function
    End If
    
    '使用業務区分のセット
    Select Case xintShiyouGyomuKbn
    Case 1
        xKbn = P_CON_GYOMU_ZAIKO_HACCHU
        xSign = "="
    Case 10
        xKbn = P_CON_GYOMU_HACCHU_ONLY
        xSign = "="
    Case 100
        xKbn = P_CON_GYOMU_ZAIKO_ONLY
        xSign = "="
    Case 11
        xKbn = P_CON_GYOMU_ZAIKO_ONLY
        xSign = "<>"
    Case 101
        xKbn = P_CON_GYOMU_HACCHU_ONLY
        xSign = "<>"
    Case 110
        xKbn = P_CON_GYOMU_ZAIKO_HACCHU
        xSign = "<>"
    End Select
    
    If xintHacchuBunruiKbn = P_CON_INPUT_SHITEI_MULTI Then     '発注分類指定区分・複数選択時
        '発注分類CDを配列にセット
	    If xstrHacchuBunruiCD_From <> "" then
    	    xarrHacchuBunruiCD = Split(xstrHacchuBunruiCD_From,",")
        End If
    End If    
    
    'データを取得するテーブルなどの設定
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xTable    = "M_業態発注分類"
        xColumn   = "業態CD"
        xJoin     = "M_業態"
        xName   = "業態名称"
    Else
        xTable  = "M_発注分類"
        xColumn = "店舗CD"
        xJoin   = "M_店舗"
        xName = "店舗名称"
    End If
    
    Set xParameterList = New ParameterList
    xSql = " INSERT INTO WM_発注分類複写 ("
    xSql = xSql & " SESSIONID "
    xSql = xSql & ",作成日時 "
    xSql = xSql & ",企業CD "
    xSql = xSql & ",Key区分 "
    xSql = xSql & ",KeyCD "
    xSql = xSql & ",Key名称 "
    xSql = xSql & ",発注分類CD "
    xSql = xSql & ",発注分類名称 "
    xSql = xSql & ",使用開始日 "
    xSql = xSql & ",使用終了日 "
    xSql = xSql & ",使用区分 "
    xSql = xSql & ",発注分類制御_仕入先 "
    xSql = xSql & ",発注分類制御_店舗 "
    '--Rev 14/6/6 ------------------------------------
    xSql = xSql & ",発注分類選択_仕入先"
    xSql = xSql & ",発注分類選択_部門 "    
    '-------------------------------------------------
    xSql = xSql & ",発注分類名称変更フラグ "
    xSql = xSql & ",使用開始日変更フラグ "
    xSql = xSql & ",使用終了日変更フラグ "
    xSql = xSql & ",使用区分_発注変更フラグ "
    xSql = xSql & ",使用区分_在庫変更フラグ "
    xSql = xSql & ",発注分類制御_仕入先変更フラグ "
    xSql = xSql & ",発注分類制御_店舗変更フラグ "
    '--Rev 14/6/6 ------------------------------------
    xSql = xSql & ",発注分類選択_仕入先変更ﾌﾗｸﾞ"
    xSql = xSql & ",発注分類選択_部門変更ﾌﾗｸﾞ "    
    '-------------------------------------------------
    xSql = xSql & ",複写対象フラグ "
    xSql = xSql & ",登録状況区分 "
    xSql = xSql & ",ﾕｰｻﾞID "
    xSql = xSql & ",更新日付 ) "
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & " ? AS SESSIONID "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & ", ? AS 作成日時 "
        Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19)
    xSql = xSql & ", ? AS 企業CD "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    xSql = xSql & ", ? AS Key区分 "
        Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'Key区分（発注分類設定単位）…Numeric(1,0)
    xSql = xSql & ", " & xTable & "." & xColumn & " AS KeyCD "
    xSql = xSql & ", " & xJoin & "." & xName & " AS Key名称 "
    xSql = xSql & ", " & xTable & ".発注分類CD"
    xSql = xSql & ", " & xTable & ".発注分類名称"
    xSql = xSql & ", " & xTable & ".使用開始日"
    xSql = xSql & ", " & xTable & ".使用終了日"
    xSql = xSql & ", " & xTable & ".使用区分"
    xSql = xSql & " , CASE WHEN M_発注分類制御_仕入先.企業CD IS NULL "
    xSql = xSql & " THEN ''"
    xSql = xSql & " ELSE '有'"
    xSql = xSql & " END AS 発注分類制御_仕入先 "
   
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        xSql = xSql & " , CASE WHEN M_発注分類制御_店舗.OB制御区分 IS NULL "
        xSql = xSql & " THEN " & P_CON_OB_TENPO_ADD_DELETE
        xSql = xSql & " ELSE M_発注分類制御_店舗.OB制御区分 "
        xSql = xSql & " END AS 発注分類制御_店舗 "
        '--Rev 14/6/6 -------------------------------------
        '発注分類選択_仕入先
        xSql = xSql & " , CASE WHEN M_発注分類選択.企業CD IS NULL "
        xSql = xSql & " THEN ''"
        xSql = xSql & " ELSE '有'"
        xSql = xSql & " END AS 発注分類選択_仕入先 "
        
        '発注分類選択_部門
        xSql = xSql & " , CASE WHEN M_部門発注分類選択.企業CD IS NULL "
        xSql = xSql & " THEN ''"
        xSql = xSql & " ELSE '有'"
        xSql = xSql & " END AS 発注分類選択_部門 "
        '--------------------------------------------------
    Else
        xSql = xSql & " ," & P_CON_OB_TENPO_UNAVAILABLE & " AS 発注分類制御_店舗 "
        xSql = xSql & " ,''"
        xSql = xSql & " ,''"
    End If       
    
    '--発注分類名称変更フラグ
    xSql = xSql & " , CASE WHEN " & xTable & ".発注分類名称 = ? "
        Call xParameterList.AddVarchar(xstrSourceHBName,20)	    '発注分類名称…Varchar(20)
    xSql = xSql & " THEN 0 "
    xSql = xSql & " ELSE 1 "
    xSql = xSql & " END AS 発注分類名称変更フラグ "
    
    '--使用開始日変更フラグ
    xSql = xSql & " , CASE WHEN " & xTable & ".使用開始日 = ? "
        Call xParameterList.AddVarchar(xstrSourceStartDay,10)	    '使用開始日…Varchar(10)
    xSql = xSql & " THEN 0 "
    xSql = xSql & " ELSE 1 "
    xSql = xSql & " END AS 使用開始日変更フラグ "
    
    '--使用終了日変更フラグ
    xSql = xSql & " , CASE WHEN " & xTable & ".使用終了日 = ? "
        Call xParameterList.AddVarchar(xstrSourceEndDay,10)	    '使用終了日…Varchar(10)
    xSql = xSql & " THEN 0 "
    xSql = xSql & " ELSE 1 "
    xSql = xSql & " END AS 使用終了日変更フラグ "
    
    '--使用区分（発注・在庫）変更フラグ
    Select Case xintSourceGyomuKbn
    Case P_CON_GYOMU_ZAIKO_HACCHU
        xSql = xSql & " , CASE WHEN " & xTable & ".使用区分 = " & P_CON_GYOMU_ZAIKO_ONLY
        xSql = xSql & " THEN 1 "
        xSql = xSql & " ELSE 0 "
        xSql = xSql & " END AS 使用区分_発注変更フラグ "
        
        xSql = xSql & " , CASE WHEN " & xTable & ".使用区分 = " & P_CON_GYOMU_HACCHU_ONLY
        xSql = xSql & " THEN 1 "
        xSql = xSql & " ELSE 0 "
        xSql = xSql & " END AS 使用区分_在庫変更フラグ "
    Case P_CON_GYOMU_HACCHU_ONLY
        xSql = xSql & " , CASE WHEN " & xTable & ".使用区分 = " & P_CON_GYOMU_ZAIKO_ONLY
        xSql = xSql & " THEN 1 "
        xSql = xSql & " ELSE 0 "
        xSql = xSql & " END AS 使用区分_発注変更フラグ "
        
        xSql = xSql & " , CASE WHEN " & xTable & ".使用区分 = " & P_CON_GYOMU_HACCHU_ONLY
        xSql = xSql & " THEN 0 "
        xSql = xSql & " ELSE 1 "
        xSql = xSql & " END AS 使用区分_在庫変更フラグ "
    Case P_CON_GYOMU_ZAIKO_ONLY
        xSql = xSql & " , CASE WHEN " & xTable & ".使用区分 = " & P_CON_GYOMU_ZAIKO_ONLY
        xSql = xSql & " THEN 0 "
        xSql = xSql & " ELSE 1 "
        xSql = xSql & " END AS 使用区分_発注変更フラグ "
        
        xSql = xSql & " , CASE WHEN " & xTable & ".使用区分 = " & P_CON_GYOMU_HACCHU_ONLY
        xSql = xSql & " THEN 1 "
        xSql = xSql & " ELSE 0 "
        xSql = xSql & " END AS 使用区分_在庫変更フラグ "
    End Select
    
    '--発注分類制御_仕入先変更フラグ（仮設定）
    'If xSourceOBShiireFlg = 0 Then
    '    xSql = xSql & " , CASE WHEN M_発注分類制御_仕入先.企業CD IS NULL "
    '    xSql = xSql & " THEN 0 "
    '    xSql = xSql & " ELSE 1 "
    '    xSql = xSql & " END AS 発注分類制御_仕入先変更フラグ "
    '    xSql = xSql & " , 0 AS 発注分類制御_仕入先変更フラグ "
    'Else
        xSql = xSql & " , 1 AS 発注分類制御_仕入先変更フラグ "
    'End If
    
    '--発注分類制御_店舗変更フラグ
    If apstrWkComType = CON_HONBU And xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        If xSourceOBTenpoFlg = P_CON_OB_TENPO_ADD_DELETE Then
            xSql = xSql & " , CASE WHEN (M_発注分類制御_店舗.OB制御区分 IS NULL OR M_発注分類制御_店舗.OB制御区分 = " & P_CON_OB_TENPO_ADD_DELETE & ")"
            xSql = xSql & " THEN 0 "
            xSql = xSql & " ELSE 1 "
            xSql = xSql & " END AS 発注分類制御_店舗変更フラグ "
        Else
            xSql = xSql & " , CASE WHEN M_発注分類制御_店舗.OB制御区分 = ? "
                Call xParameterList.AddNumeric(xSourceOBTenpoFlg,1,0)	'発注分類制御_店舗・OB制御区分…Numeric(1,0) 
            xSql = xSql & " THEN 0 "
            xSql = xSql & " ELSE 1 "
            xSql = xSql & " END AS 発注分類制御_店舗変更フラグ "
        End If
    Else
        xSql = xSql & " , 0 AS 発注分類制御_店舗変更フラグ "
    End If
    
    '--Rev 14/6/6 -------------------------------------
    '仮設定を行う
    If apintHBDispFlg_Shiiresaki <> 1 Then
    '複写元にデータ無し
        '発注分類選択_仕入先
        xSql = xSql & " , CASE WHEN M_発注分類制御_仕入先.企業CD IS NULL "
        xSql = xSql & " THEN 0 "
        xSql = xSql & " ELSE 1 "
        xSql = xSql & " END AS 発注分類選択_仕入先変更ﾌﾗｸﾞ "
        '発注分類選択_部門
        xSql = xSql & " , CASE WHEN M_発注分類制御_仕入先.企業CD IS NULL "
        xSql = xSql & " THEN 0 "
        xSql = xSql & " ELSE 1 "
        xSql = xSql & " END AS 発注分類選択_部門変更ﾌﾗｸﾞ "
    Else
    '複写元にデータ有り
        xSql = xSql & " ,1 AS 発注分類選択_仕入先変更ﾌﾗｸﾞ "
        xSql = xSql & " ,1 AS 発注分類選択_部門変更ﾌﾗｸﾞ "
    End If
    '--------------------------------------------------
    
    xSql = xSql & " , 0 AS 複写対象フラグ "
    xSql = xSql & ", " & P_CON_COPYTOUROKU_KOUSHIN & " AS 登録状況区分 "
    xSql = xSql & " , ? AS ﾕｰｻﾞID "
        Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
    xSql = xSql & " , ? AS 更新日付 "
        Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
    
    xSql = xSql & " FROM " & xTable
    
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xSql = xSql & " LEFT JOIN " & xJoin
        xSql = xSql & " ON " & xTable & ".企業CD = " & xJoin & ".企業CD"
        xSql = xSql & " AND " & xTable & "." & xColumn & " = " & xJoin & "." & xColumn
    Else
        xSql = xSql & " INNER JOIN " & xJoin
        xSql = xSql & " ON " & xTable & ".企業CD = " & xJoin & ".企業CD"
        xSql = xSql & " AND " & xTable & "." & xColumn & " = " & xJoin & "." & xColumn
        '※本部ログイン時
        If apstrwkComType = CON_HONBU Then
            xSql = xSql & " INNER JOIN("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", xstrTenpoIdx, xParameterList)
            xSql = xSql & " ) WK_選択店舗 "
            xSql = xSql & "ON "
            xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
        End If
    End If
            
    xSql = xSql & " LEFT JOIN M_発注分類制御_仕入先 "
    xSql = xSql & "  ON " & xTable & ".企業CD  = M_発注分類制御_仕入先.企業CD "
    xSql = xSql & "  AND M_発注分類制御_仕入先.Key区分 = ? "
        Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'発注分類設定単位…Numeric(1,0) 
    xSql = xSql & "  AND "& xTable & "." & xColumn & "= M_発注分類制御_仕入先.KeyCD " 
    xSql = xSql & "  AND " & xTable & ".発注分類CD  = M_発注分類制御_仕入先.発注分類CD "
    xSql = xSql & " AND EXISTS ("
    xSql = xSql & " SELECT  * "
    xSql = xSql & " FROM M_企業仕入先 "
    xSql = xSql & "  WHERE M_発注分類制御_仕入先.企業CD = M_企業仕入先.企業CD "
    xSql = xSql & "  AND M_発注分類制御_仕入先.仕入先CD = M_企業仕入先.仕入先CD "
    xSql = xSql & "  AND M_企業仕入先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED & " ) "
    'If xintShiireFlg = 1 Then
    '    xSql = xSql & "  AND EXISTS("
    '    xSql = xSql & "     SELECT * "
    '    xSql = xSql & "     FROM M_発注分類選択 "
    '    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        '--*業態発注分類の場合
    '        xSql = xSql & " INNER JOIN "
    '        xSql = xSql & " M_店舗 "
    '        xSql = xSql & " ON M_発注分類選択.企業CD = M_店舗.企業CD  "
    '        xSql = xSql & " AND M_発注分類選択.店舗CD = M_店舗.店舗CD  "
    '    End If
    '    xSql = xSql & "     WHERE M_発注分類選択.企業CD = M_発注分類制御_仕入先.企業CD "
    '    xSql = xSql & "     AND M_発注分類選択.仕入先CD = M_発注分類制御_仕入先.仕入先CD "
    '    If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        '--*店舗発注分類の場合
    '        xSql = xSql & " AND M_発注分類選択.店舗CD = M_発注分類制御_仕入先.KeyCD "
    '    Else
        '--*業態発注分類の場合
     '       xSql = xSql & " AND M_店舗.業態CD = M_発注分類制御_仕入先.KeyCD " 
     '   End If
     '   xSql = xSql & "     AND M_発注分類選択.発注分類CD = M_発注分類制御_仕入先.発注分類CD "
     '   xSql = xSql & "     AND M_発注分類選択.業店判断ﾌﾗｸﾞ = M_発注分類制御_仕入先.Key区分 ) "
    'End If
    
    '▼発注分類設定単位 = 店舗 のときのみ
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        xSql = xSql & " LEFT JOIN M_発注分類制御_店舗 "
        xSql = xSql & "  ON " & xTable & ".企業CD  = M_発注分類制御_店舗.企業CD " 
        xSql = xSql & "  AND " & xTable & ".店舗CD  = M_発注分類制御_店舗.店舗CD " 
        xSql = xSql & "  AND " & xTable & ".発注分類CD  = M_発注分類制御_店舗.発注分類CD " 
        
        '--Rev 14/6/6 --------------------------------------------------------------------------
        xSql = xSql & " LEFT JOIN M_発注分類選択 "
        xSql = xSql & "  ON " & xTable & ".企業CD  = M_発注分類選択.企業CD "     
        xSql = xSql & "  AND " & xTable & ".発注分類CD  = M_発注分類選択.発注分類CD " 
        xSql = xSql & "  AND " & xTable & ".店舗CD = M_発注分類選択.店舗CD "
        xSql = xSql & "  AND M_発注分類選択.業店判断ﾌﾗｸﾞ = 1 " 
        
        xSql = xSql & " LEFT JOIN M_部門発注分類選択 "
        xSql = xSql & "  ON " & xTable & ".企業CD  = M_部門発注分類選択.企業CD "     
        xSql = xSql & "  AND " & xTable & ".発注分類CD  = M_部門発注分類選択.発注分類CD " 
        xSql = xSql & "  AND " & xTable & ".店舗CD = M_部門発注分類選択.店舗CD "
        xSql = xSql & "  AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 1 " 
        '---------------------------------------------------------------------------------------
    End If       
        
    xSql = xSql & " WHERE "
    xSql = xSql & xTable & ".企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    '※本部ログイン時
    If apstrwkComType = CON_HONBU Then
        If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI And xstrGyotai <> 0 Then
            xSql = xSql & " AND "
            xSql = xSql & "M_業態発注分類.業態CD IN ( "
            For xIdx = 0 To Ubound(xarrGyotaiCD)-1
	            'パラメータ入力用に値をセット
	            xVal = CInt(xarrGyotaiCD(xIdx))
	            xSql = xSql & "?,"
	                Call xParameterList.AddNumeric(xVal,4,0)	'業態CD…Numeric(4,0)
	        Next
	        xVal = CInt(xarrGyotaiCD(xIdx))
	        xSql = xSql & "?) "
	            Call xParameterList.AddNumeric(xVal,4,0)	'業態CD…Numeric(4,0) 
        ElseIf xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO And xstrGyotai <> 0 Then
            xSql = xSql & " AND "
            xSql = xSql & "M_店舗.業態CD IN ("
            For xIdx = 0 To Ubound(xarrGyotaiCD)-1
	            'パラメータ入力用に値をセット
	            xVal = CInt(xarrGyotaiCD(xIdx))
	            xSql = xSql & "?,"
	                Call xParameterList.AddNumeric(xVal,4,0)	'業態CD…Numeric(4,0)
	        Next
	        xVal = CInt(xarrGyotaiCD(xIdx))
	        xSql = xSql & "?) "
	            Call xParameterList.AddNumeric(xVal,4,0)	'業態CD…Numeric(4,0)   
        End If
    '※店舗ログイン時
    Else
        xSql = xSql & " AND "
        xSql = xSql & "M_発注分類.店舗CD = ? "
             Call xParameterList.AddNumeric(apintLogonTenpoCd,4,0)	'店舗CD…Numeric(4,0)
    End If
    
    '▼使用期間の条件
    '--使用終了がチェックされていない場合
    If xintUseEndFlg = 0 Then
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".使用終了日 >= ? "
            Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日付…Varchar(10)
    End If
    
    '--使用中がチェックされていない場合
    If xintUseNowFlg = 0 Then
        xSql = xSql & " AND ("
        xSql = xSql & xTable & ".使用終了日 < ? "
            Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日付…Varchar(10)
        xSql = xSql & " OR "
        xSql = xSql & xTable & ".使用開始日 > ? ) "
            Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日付…Varchar(10)
    End If
    
    '--使用開始前がチェックされていない場合
    If xintUseBeforeFlg = 0 Then
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".使用開始日 <= ? "
            Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日付…Varchar(10)
    End If
    
    '▼使用業務区分の条件
    If xintShiyouGyomuKbn <> 111 Then
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".使用区分 " & xSign & " ? "
            Call xParameterList.AddNumeric(xKbn,1,0)	'使用業務区分…Numeric(1,0)
    End If 
    
    '▼発注分類CDの条件
    If xstrHacchuBunruiCD_From <> "" Or xintHacchuBunruiCD_To <> 0 Then                      
        Select Case xintHacchuBunruiKbn
        '--値指定の場合
        Case P_CON_INPUT_SHITEI_VALUE
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".発注分類CD = ? "
                Call xParameterList.AddNumeric(xstrHacchuBunruiCD_From,4,0)	'発注分類CD…Numeric(4,0)    
        
        '--複数指定の場合
        Case P_CON_INPUT_SHITEI_MULTI
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".発注分類CD in ( "
                For xIdx = 0 To Ubound(xarrHacchuBunruiCD)-1
	                'パラメータ入力用に値をセット
	                xVal = CInt(xarrHacchuBunruiCD(xIdx))
	                xSql = xSql & "?,"
	                    Call xParameterList.AddNumeric(xVal,4,0)	'発注分類CD…Numeric(4,0)
	            Next
	        xVal = CInt(xarrHacchuBunruiCD(xIdx))
	        xSql = xSql & "?) "
	            Call xParameterList.AddNumeric(xVal,4,0)	'発注分類CD…Numeric(4,0) 
        
        '--前方一致の場合
        Case P_CON_INPUT_SHITEI_FRONTMATCH
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".発注分類CD like ? "
                Call xParameterList.AddVarchar(xstrHacchuBunruiCD_From & "%",5)	'発注分類CD…Varchar(5)
            
        '--範囲指定の場合
        Case P_CON_INPUT_SHITEI_RANGE
            If xstrHacchuBunruiCD_From <> "" Then
                xSql = xSql & " AND "
                xSql = xSql & xTable & ".発注分類CD >= ? "
                    Call xParameterList.AddNumeric(xstrHacchuBunruiCD_From,4,0)	'発注分類CD…Numeric(4,0)
            End If
            If xintHacchuBunruiCD_To <> 0 Then
                xSql = xSql & " AND "
                xSql = xSql & xTable & ".発注分類CD <= ? "
                    Call xParameterList.AddNumeric(xintHacchuBunruiCD_To,4,0)	'発注分類CD…Numeric(4,0)
            End If  
        End Select
    End If
    
    If xstrHacchuBunruiNm <> "" Then
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".発注分類名称 like ? "
            Call xParameterList.AddVarchar("%" & xstrHacchuBunruiNm & "%",22)	'発注分類名称…Varchar(22)
    End If
    xSql = xSql & " ORDER BY "
    xSql = xSql & xTable & "." & xColumn 
    xSql = xSql & "," & xTable & ".発注分類CD " 
    
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afInsertWk_SearchData(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    apintCopyTouroku = P_CON_COPY_PROC_ERROR
	    Exit Function
	End If
    
    
    Set xParameterList = Nothing
    
    '複写元のデータがあれば削除
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = " DELETE "
    xSql = xSql & " WM_発注分類複写 "
    xSql = xSql & " FROM WM_発注分類複写 "
    '本部ログイン時
    If apstrwkComType = CON_HONBU Then
        '発注分類設定単位が店舗で新規登録から複写に来たとき
        '→複写元のKeyCDが店舗IndexになっているのでサブクエリをJoin
        If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI And xintSourceHBTanni = P_CON_HB_TANNI_TENPO Then
            xSql = xSql & " INNER JOIN("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", xintSourceColumnCD, xParameterList)
            xSql = xSql & " ) WK_選択店舗 "
            xSql = xSql & "ON "
            xSql = xSql & " WM_発注分類複写.企業CD = WK_選択店舗.企業CD AND WM_発注分類複写.KeyCD = WK_選択店舗.店舗CD "
        End If
    End If
    xSql = xSql & " WHERE "
    xSql = xSql & " WM_発注分類複写.SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.作成日時 = ? "
        Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.Key区分 = ? "
        Call xParameterList.AddNumeric(xintSourceHBTanni,1,0)	'Key区分（発注分類設定単位）…Numeric(1, 0)
    If apstrwkComType = CON_TENPO or xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN or xintSourceHBTanni = P_CON_HB_TANNI_GYOTAI Then
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類複写.KeyCD = ? "
            Call xParameterList.AddNumeric(xintSourceColumnCD,4,0)	'項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
    End If
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.発注分類CD = ? " 
        Call xParameterList.AddNumeric(xintSourceHBCode,4,0)	'発注分類CD…Numeric(4,0)
    
                  
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afInsertWk_SearchData(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    apintCopyTouroku = P_CON_COPY_PROC_ERROR
	    Exit Function
	End If
    
    Set xParameterList = Nothing
    
    'If xSourceOBShiireFlg = 1 Then
        'オーダーブックメンテナンス権限仕入先設定・変更ﾌﾗｸﾞの更新
        If Not afCompareOBCtrl_ShiireData() Then
            Exit Function
        End If        
    'End If
    
    '---------Rev 14/6/6----------------------------------------
    '仕入先別設定の更新
    If Not afCompareShiireData() Then
        Exit Function
    End If
    '部門別設定の更新
    If Not afCompareBumonData() Then
        Exit Function
    End If
    '-----------------------------------------------------------
        
    afInsertWk_SearchData = True
End Function
%>

<%'仕入先別設定・変更ﾌﾗｸﾞの更新%>
<%
Function afCompareShiireData()
'************************************************************************
'*  関数名　　: Function afCompareShiireData()
'*  機能概要　: 仕入先別設定・変更ﾌﾗｸﾞの更新
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 14.6.6 新規作成 by 原田
'************************************************************************
    Dim xTempTbl()
	Dim xTempCnt
	Dim xintCnt
	Dim xTempExistFlg_Disp
	Dim xMaster
	
	afCompareShiireData = false
    
    'M_発注分類選択_一時保存のデータの有無の確認
    If Not afCheck_TempSaveData_CopyTouroku(P_CON_SETTEI_LAYER_DISP_SHIIRE,xTempExistFlg_Disp,apstrInitialTime) Then
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function
    End If
    
    If xTempExistFlg_Disp = 1 Then
        xMaster = "WM_発注分類選択_一時保存"
    Else
        xMaster = "M_発注分類選択"
    End If
    
    '複写先のデータを取得
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = " SELECT "
    xSql = xSql & " WM_発注分類複写.企業CD "        '0
    xSql = xSql & ",WM_発注分類複写.Key区分 "       '1
    xSql = xSql & ",WM_発注分類複写.KeyCD "         '2
    xSql = xSql & ",WM_発注分類複写.発注分類CD "    '3
    xSql = xSql & " FROM "
    xSql = xSql & " WM_発注分類複写 "
    xSql = xSql & " WHERE WM_発注分類複写.SESSIONID = ? "        
    xSql = xSql & " AND WM_発注分類複写.作成日時 = ? "        
    xSql = xSql & " AND WM_発注分類複写.企業CD = ? "        
    xSql = xSql & " AND WM_発注分類複写.登録状況区分 = " & P_CON_COPYTOUROKU_KOUSHIN
    Call xParameterList.AddVarchar(apstrSessionID,20)	                'SESSIONID…Varchar(20) 
    Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	'作成日時…Varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	            '企業CD…Numeric(8,0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afCompareShiireData(touroku_copy_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG 'エラー終了
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function  
    Case SQL_DATA_NONE  'データ無し	     
    Case Else   '更新判断→更新処理
        For xIdx = 0 To UBound(xTempTbl,2)
            Set xParameterList = New ParameterList    
            '【複写元データ】
            xSql = "("            
            xSql = xSql & " SELECT " & xMaster & ".仕入先CD "
            xSql = xSql & " FROM " & xMaster
            xSql = xSql & " LEFT JOIN M_店舗仕入先選択 " 
            xSql = xSql & " ON M_店舗仕入先選択.企業CD = " & xMaster & ".企業CD "
            xSql = xSql & " AND M_店舗仕入先選択.仕入先CD = " & xMaster & ".仕入先CD "
            xSql = xSql & " AND M_店舗仕入先選択.店舗CD = ? "            
            Call xParameterList.AddNumeric(xTempTbl(2,xIdx),4,0)	'項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
            
            xSql = xSql & " WHERE " & xMaster & ".企業CD = ? "
            xSql = xSql & "   AND " & xMaster & ".店舗CD = ? "
            xSql = xSql & "   AND " & xMaster & ".発注分類CD = ? "
            xSql = xSql & "   AND " & xMaster & ".業店判断ﾌﾗｸﾞ = ? "
            xSql = xSql & "   AND M_店舗仕入先選択.企業CD IS NOT NULL "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
            Call xParameterList.AddNumeric(xintSourceColumnCD,4,0)	'項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
            Call xParameterList.AddNumeric(xintSourceHBCode,4,0)	'発注分類CD…Numeric(4,0)
            Call xParameterList.AddNumeric(xintSourceHBTanni,1,0)	'Key区分（発注分類設定単位）…Numeric(1, 0)
            
            If xTempExistFlg_Disp = 1 Then
                xSql = xSql & " AND " & xMaster & ".表示ﾌﾗｸﾞ = 1"
                xSql = xSql & " AND " & xMaster & ".作成日時 = ?"        
                Call xParameterList.AddVarchar(apstrInitialTime,19)	'一時保存データ作成日付…Varchar(19) 
            End If
    
            '【↑複写元　比較　複写先↓】
            xSql = xSql & " EXCEPT "
            
            '【複写先データ】                
            xSql = xSql & " SELECT 仕入先CD "
            xSql = xSql & " FROM M_発注分類選択 "
            xSql = xSql & " WHERE 企業CD = ? "
            xSql = xSql & "   AND 店舗CD = ? "
            xSql = xSql & "   AND 発注分類CD = ? "
            xSql = xSql & "   AND 業店判断ﾌﾗｸﾞ = ? "
            xSql = xSql & " ) "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
            Call xParameterList.AddNumeric(xTempTbl(2,xIdx),4,0)	'項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
            Call xParameterList.AddNumeric(xTempTbl(3,xIdx),4,0)	'発注分類CD…Numeric(4,0)
            Call xParameterList.AddNumeric(xTempTbl(1,xIdx),1,0)	'Key区分（発注分類設定単位）…Numeric(1, 0)            
            
            '【結合】
            xSql = xSql & " UNION "
            
            '【複写先データ】
            xSql = xSql & "("            
            xSql = xSql & " SELECT M_発注分類選択.仕入先CD "
            xSql = xSql & " FROM M_発注分類選択 "
            xSql = xSql & " LEFT JOIN M_店舗仕入先選択 "
            xSql = xSql & " ON M_店舗仕入先選択.企業CD = M_発注分類選択.企業CD "
            xSql = xSql & " AND M_店舗仕入先選択.仕入先CD = M_発注分類選択.仕入先CD "
            xSql = xSql & " AND M_店舗仕入先選択.店舗CD = ? "
            Call xParameterList.AddNumeric(xTempTbl(2,xIdx),4,0)	'項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
            
            xSql = xSql & " WHERE M_発注分類選択.企業CD = ? "
            xSql = xSql & "   AND M_発注分類選択.店舗CD = ? "
            xSql = xSql & "   AND 発注分類CD = ? "
            xSql = xSql & "   AND 業店判断ﾌﾗｸﾞ = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
            Call xParameterList.AddNumeric(xTempTbl(2,xIdx),4,0)	'項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
            Call xParameterList.AddNumeric(xTempTbl(3,xIdx),4,0)	'発注分類CD…Numeric(4,0)
            Call xParameterList.AddNumeric(xTempTbl(1,xIdx),1,0)	'Key区分（発注分類設定単位）…Numeric(1, 0)    
            xSql = xSql & "   AND M_店舗仕入先選択.企業CD IS NOT NULL "
            
            '【↑複写先　比較　複写元↓】
            xSql = xSql & " EXCEPT "
            
            '【複写元データ】                
            xSql = xSql & " SELECT 仕入先CD "
            xSql = xSql & " FROM " & xMaster
            xSql = xSql & " WHERE " & xMaster & ".企業CD = ? "
            xSql = xSql & "   AND " & xMaster & ".店舗CD = ? "
            xSql = xSql & "   AND " & xMaster & ".発注分類CD = ? "
            xSql = xSql & "   AND " & xMaster & ".業店判断ﾌﾗｸﾞ = ? "            
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
            Call xParameterList.AddNumeric(xintSourceColumnCD,4,0)	'項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
            Call xParameterList.AddNumeric(xintSourceHBCode,4,0)	'発注分類CD…Numeric(4,0)
            Call xParameterList.AddNumeric(xintSourceHBTanni,1,0)	'Key区分（発注分類設定単位）…Numeric(1, 0)
            
            If xTempExistFlg_Disp = 1 Then
                xSql = xSql & " AND " & xMaster & ".表示ﾌﾗｸﾞ = 1"
                xSql = xSql & " AND " & xMaster & ".作成日時 = ?"        
                Call xParameterList.AddVarchar(apstrInitialTime,19)	'一時保存データ作成日付…Varchar(19) 
            End If
            
            xSql = xSql & " ) "
            
            Select Case cfIsExistData_Param(xSql, xParameterList, "afCompareOBCtrl_ShiireData(touroku_copy_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
            Case SQL_NG
                apintCopyTouroku = P_CON_COPY_PROC_ERROR
                Exit Function
            Case SQL_DATA_NONE
                Set xParameterList = Nothing
                
                Set xParameterList = New ParameterList
                xSql = ""
                xSql = xSql & " UPDATE WM_発注分類複写 "
                xSql = xSql & " SET WM_発注分類複写.発注分類選択_仕入先変更フラグ = 0 "
                xSql = xSql & " WHERE WM_発注分類複写.SESSIONID = ? "                    
                xSql = xSql & " AND WM_発注分類複写.作成日時 = ? "                
                xSql = xSql & " AND WM_発注分類複写.企業CD = ? "                    
                xSql = xSql & " AND WM_発注分類複写.Key区分 = ? "                        
                xSql = xSql & " AND WM_発注分類複写.KeyCD = ? "                    
                xSql = xSql & " AND WM_発注分類複写.発注分類CD = ? "
                Call xParameterList.AddVarchar(apstrSessionID,20)	                'SESSIONID…Varchar(20)    
                Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	'作成日時…Varchar(19)
                Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	            '企業CD…Numeric(8, 0) 
                Call xParameterList.AddNumeric(xTempTbl(1,xIdx),1,0)	            'Key区分（発注分類設定単位）…Numeric(1, 0) 
                Call xParameterList.AddNumeric(xTempTbl(2,xIdx),4,0)	            '項目CD（業態CD or 店舗CD ）…Numeric(4, 0)  
                Call xParameterList.AddNumeric(xTempTbl(3,xIdx),4,0)	            '発注分類CD…Numeric(4,0) 
                    
                If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afCompareShiireData(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	                apintCopyTouroku = P_CON_COPY_PROC_ERROR
	                Exit Function
	            End If                
            End Select
            
            Set xParameterList = Nothing            
        Next
    End Select
    
    Set xParameterList = Nothing
    afCompareShiireData = True
    
End Function
%>

<%'部門別設定・変更ﾌﾗｸﾞの更新%>
<%
Function afCompareBumonData()
'************************************************************************
'*  関数名　　: Function afCompareBumonData()
'*  機能概要　: 部門別設定・変更ﾌﾗｸﾞの更新
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 14.6.6 新規作成 by 原田
'************************************************************************
    Dim xTempTbl()
	Dim xTempCnt
	Dim xintCnt
	Dim xTempExistFlg_Disp
	Dim xMaster
	
	afCompareBumonData = false
    
    'M_部門発注分類選択_一時保存のデータの有無の確認
    If Not afCheck_TempSaveData_CopyTouroku(P_CON_SETTEI_LAYER_DISP_BUMON,xTempExistFlg_Disp,apstrInitialTime) Then
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function
    End If
    
    If xTempExistFlg_Disp = 1 Then
        xMaster = "WM_部門発注分類選択_一時保存"
    Else
        xMaster = "M_部門発注分類選択"
    End If
    
    '複写先のデータを取得
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = " SELECT "
    xSql = xSql & " WM_発注分類複写.企業CD "        '0
    xSql = xSql & ",WM_発注分類複写.Key区分 "       '1
    xSql = xSql & ",WM_発注分類複写.KeyCD "         '2
    xSql = xSql & ",WM_発注分類複写.発注分類CD "    '3
    xSql = xSql & " FROM "
    xSql = xSql & " WM_発注分類複写 "
    xSql = xSql & " WHERE WM_発注分類複写.SESSIONID = ? "        
    xSql = xSql & " AND WM_発注分類複写.作成日時 = ? "        
    xSql = xSql & " AND WM_発注分類複写.企業CD = ? "       
    xSql = xSql & " AND WM_発注分類複写.登録状況区分 = " & P_CON_COPYTOUROKU_KOUSHIN
    Call xParameterList.AddVarchar(apstrSessionID,20)	                'SESSIONID…Varchar(20) 
    Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	'作成日時…Varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	            '企業CD…Numeric(8,0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afCompareBumonData(touroku_copy_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG 'エラー終了
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function  
    Case SQL_DATA_NONE  'データ無し	     
    Case Else   '更新判断→更新処理
        For xIdx = 0 To UBound(xTempTbl,2)
            Set xParameterList = New ParameterList    
            
            xSql = " SELECT * FROM( "
            '【複写元データ】
            xSql = xSql & "("
            xSql = xSql & " SELECT " & xMaster & ".部門CD, M_部門.部門名称 "
            xSql = xSql & " FROM " & xMaster
            xSql = xSql & "     LEFT JOIN M_部門 "
            xSql = xSql & "         ON  " & xMaster & ".企業CD = M_部門.企業CD "
            xSql = xSql & "         AND " & xMaster & ".店舗CD = M_部門.店舗CD "
            xSql = xSql & "         AND " & xMaster & ".部門CD = M_部門.部門CD "  
            xSql = xSql & " WHERE " & xMaster & ".企業CD = ? "
            xSql = xSql & "   AND " & xMaster & ".店舗CD = ? "
            xSql = xSql & "   AND " & xMaster & ".発注分類CD = ? "
            xSql = xSql & "   AND " & xMaster & ".業店判断ﾌﾗｸﾞ = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
            Call xParameterList.AddNumeric(xintSourceColumnCD,4,0)	'項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
            Call xParameterList.AddNumeric(xintSourceHBCode,4,0)	'発注分類CD…Numeric(4,0)
            Call xParameterList.AddNumeric(xintSourceHBTanni,1,0)	'Key区分（発注分類設定単位）…Numeric(1, 0)
            
            If xTempExistFlg_Disp = 1 Then
                xSql = xSql & " AND " & xMaster & ".表示ﾌﾗｸﾞ = 1"
                xSql = xSql & " AND " & xMaster & ".作成日時 = ?"        
                Call xParameterList.AddVarchar(apstrInitialTime,19)	'一時保存データ作成日付…Varchar(19) 
            End If
            
            '【↑複写元　比較　複写先↓】
            xSql = xSql & " EXCEPT "
            
            '【複写先データ】    
            xSql = xSql & " SELECT M_部門発注分類選択.部門CD, M_部門.部門名称 "
            xSql = xSql & " FROM M_部門発注分類選択 "
            xSql = xSql & "     LEFT JOIN M_部門 "
            xSql = xSql & "         ON  M_部門発注分類選択.企業CD = M_部門.企業CD "
            xSql = xSql & "         AND M_部門発注分類選択.店舗CD = M_部門.店舗CD "
            xSql = xSql & "         AND M_部門発注分類選択.部門CD = M_部門.部門CD "  
            xSql = xSql & " WHERE M_部門発注分類選択.企業CD = ? "
            xSql = xSql & "   AND M_部門発注分類選択.店舗CD = ? "
            xSql = xSql & "   AND M_部門発注分類選択.発注分類CD = ? "
            xSql = xSql & "   AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = ? "
            xSql = xSql & " ) "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
            Call xParameterList.AddNumeric(xTempTbl(2,xIdx),4,0)	'項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
            Call xParameterList.AddNumeric(xTempTbl(3,xIdx),4,0)	'発注分類CD…Numeric(4,0)
            Call xParameterList.AddNumeric(xTempTbl(1,xIdx),1,0)	'Key区分（発注分類設定単位）…Numeric(1, 0)            
            
            '【結合】
            xSql = xSql & " UNION "
            
            '【複写先データ】
            xSql = xSql & "("
            xSql = xSql & " SELECT M_部門発注分類選択.部門CD, M_部門.部門名称 "
            xSql = xSql & " FROM M_部門発注分類選択 "
            xSql = xSql & "     LEFT JOIN M_部門 "
            xSql = xSql & "         ON  M_部門発注分類選択.企業CD = M_部門.企業CD "
            xSql = xSql & "         AND M_部門発注分類選択.店舗CD = M_部門.店舗CD "
            xSql = xSql & "         AND M_部門発注分類選択.部門CD = M_部門.部門CD "  
            xSql = xSql & " WHERE M_部門発注分類選択.企業CD = ? "
            xSql = xSql & "   AND M_部門発注分類選択.店舗CD = ? "
            xSql = xSql & "   AND M_部門発注分類選択.発注分類CD = ? "
            xSql = xSql & "   AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
            Call xParameterList.AddNumeric(xTempTbl(2,xIdx),4,0)	'項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
            Call xParameterList.AddNumeric(xTempTbl(3,xIdx),4,0)	'発注分類CD…Numeric(4,0)
            Call xParameterList.AddNumeric(xTempTbl(1,xIdx),1,0)	'Key区分（発注分類設定単位）…Numeric(1, 0)    
            
            '【↑複写先　比較　複写元↓】
            xSql = xSql & " EXCEPT "
            
            '【複写元データ】    
            xSql = xSql & " SELECT " & xMaster & ".部門CD, M_部門.部門名称 "
            xSql = xSql & " FROM " & xMaster
            xSql = xSql & "     LEFT JOIN M_部門 "
            xSql = xSql & "         ON  " & xMaster & ".企業CD = M_部門.企業CD "
            xSql = xSql & "         AND " & xMaster & ".店舗CD = M_部門.店舗CD "
            xSql = xSql & "         AND " & xMaster & ".部門CD = M_部門.部門CD "  
            xSql = xSql & " WHERE " & xMaster & ".企業CD = ? "
            xSql = xSql & "   AND " & xMaster & ".店舗CD = ? "
            xSql = xSql & "   AND " & xMaster & ".発注分類CD = ? "
            xSql = xSql & "   AND " & xMaster & ".業店判断ﾌﾗｸﾞ = ? "           
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
            Call xParameterList.AddNumeric(xintSourceColumnCD,4,0)	'項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
            Call xParameterList.AddNumeric(xintSourceHBCode,4,0)	'発注分類CD…Numeric(4,0)
            Call xParameterList.AddNumeric(xintSourceHBTanni,1,0)	'Key区分（発注分類設定単位）…Numeric(1, 0)
            
            If xTempExistFlg_Disp = 1 Then
                xSql = xSql & " AND " & xMaster & ".表示ﾌﾗｸﾞ = 1"
                xSql = xSql & " AND " & xMaster & ".作成日時 = ?"        
                Call xParameterList.AddVarchar(apstrInitialTime,19)	'一時保存データ作成日付…Varchar(19) 
            End If
            
            xSql = xSql & " ) "
            xSql = xSql & " ) AS 部門設定 "
            xSql = xSql & " INNER JOIN M_部門 "
	        xSql = xSql & "    ON M_部門.部門CD = 部門設定.部門CD "
	        xSql = xSql & "    AND M_部門.部門名称 = 部門設定.部門名称 "
	        xSql = xSql & "    AND M_部門.企業CD = ? "
	        xSql = xSql & "    AND M_部門.店舗CD = ? "
	        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	        Call xParameterList.AddNumeric(xTempTbl(2,xIdx),4,0)	'項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
	        
	
            Select Case cfIsExistData_Param(xSql, xParameterList, "afCompareBumonData(touroku_copy_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
            Case SQL_NG
                apintCopyTouroku = P_CON_COPY_PROC_ERROR
                Exit Function
            Case SQL_DATA_NONE
                Set xParameterList = Nothing
                
                Set xParameterList = New ParameterList
                xSql = ""
                xSql = xSql & " UPDATE WM_発注分類複写 "
                xSql = xSql & " SET WM_発注分類複写.発注分類選択_部門変更フラグ = 0 "
                xSql = xSql & " WHERE WM_発注分類複写.SESSIONID = ? "                    
                xSql = xSql & " AND WM_発注分類複写.作成日時 = ? "                
                xSql = xSql & " AND WM_発注分類複写.企業CD = ? "                    
                xSql = xSql & " AND WM_発注分類複写.Key区分 = ? "                        
                xSql = xSql & " AND WM_発注分類複写.KeyCD = ? "                    
                xSql = xSql & " AND WM_発注分類複写.発注分類CD = ? "
                Call xParameterList.AddVarchar(apstrSessionID,20)	                'SESSIONID…Varchar(20)    
                Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	'作成日時…Varchar(19)
                Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	            '企業CD…Numeric(8, 0) 
                Call xParameterList.AddNumeric(xTempTbl(1,xIdx),1,0)	            'Key区分（発注分類設定単位）…Numeric(1, 0) 
                Call xParameterList.AddNumeric(xTempTbl(2,xIdx),4,0)	            '項目CD（業態CD or 店舗CD ）…Numeric(4, 0)  
                Call xParameterList.AddNumeric(xTempTbl(3,xIdx),4,0)	            '発注分類CD…Numeric(4,0) 
                    
                If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afCompareBumonData(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	                apintCopyTouroku = P_CON_COPY_PROC_ERROR
	                Exit Function
	            End If                
            End Select
            
            Set xParameterList = Nothing            
        Next
    End Select
    
    Set xParameterList = Nothing
    afCompareBumonData = True
    
End Function
%>

<%'オーダーブックメンテナンス仕入先設定・変更ﾌﾗｸﾞの更新%>
<%
Function afCompareOBCtrl_ShiireData()
'************************************************************************
'*  関数名　　: Function afCompareOBCtrl_ShiireData()
'*  機能概要　: オーダーブックメンテナンス仕入先設定・変更ﾌﾗｸﾞの更新
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Const X_CON_COLUMN_KIGYO_CD         = 0
    Const X_CON_COLUMN_KEY_KBN          = 1
    Const X_CON_COLUMN_KEY_CD           = 2
    Const X_CON_COLUMN_HACCHUBUNRUi_CD  = 3
    
    Dim xTempExistFlg_OB    'M_発注分類制御_仕入先_一時保存・データ存在ﾌﾗｸﾞ
    Dim xTempExistFlg_Disp  'M_発注分類選択_一時保存・データ存在ﾌﾗｸﾞ
    
    Dim xintShiireFlg
    Dim xintBumonFlg
    
    Dim xTempTbl()
    Dim xTempCnt
    
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xintCnt
    

    afCompareOBCtrl_ShiireData = False
    
    'M_発注分類制御_仕入先_一時保存のデータの有無の確認
    If Not afCheck_TempSaveData_CopyTouroku(P_CON_SETTEI_LAYER_OBCTRL_SHIIRE,xTempExistFlg_OB,apstrInitialTime) Then
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function
    End If
    
    'M_発注分類選択_一時保存のデータの有無の確認
    If Not afCheck_TempSaveData_CopyTouroku(P_CON_SETTEI_LAYER_DISP_SHIIRE,xTempExistFlg_Disp,apstrInitialTime) Then
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function
    End If
    
    
    '--M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞの取得
    If Not afGetHBDispCtrlFlg(xintShiireFlg,xintBumonFlg) Then
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function
    End If
    

    '複写先のデータを取得
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = " SELECT "
    xSql = xSql & " WM_発注分類複写.企業CD "
    xSql = xSql & ",WM_発注分類複写.Key区分 "
    xSql = xSql & ",WM_発注分類複写.KeyCD "
    xSql = xSql & ",WM_発注分類複写.発注分類CD "
    xSql = xSql & " FROM "
    xSql = xSql & " WM_発注分類複写 "
    xSql = xSql & " WHERE "
    xSql = xSql & " WM_発注分類複写.SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20) 
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.作成日時 = ? "
        Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.登録状況区分 = " & P_CON_COPYTOUROKU_KOUSHIN
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afCompareOBCtrl_ShiireData(touroku_copy_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function  
    Case SQL_DATA_NONE
	     
    Case Else
        For xIdx = 0 To UBound(xTempTbl,2)
            '--複写元のデータ件数が複写先のデータ件数よりも多い場合--
            '--▼▼複写元のM_発注分類制御_仕入先のデータの取得▼▼
            Set xParameterList = New ParameterList
            xSql = ""
            xSql = " ( SELECT DISTINCT "
            xSql = xSql & " M_企業仕入先_複写元.仕入先CD "
            xSql = xSql & ",M_企業仕入先_複写元.OBﾒﾝﾃ区分 "
            xSql = xSql & ",発注分類制御_仕入先_複写元.OB制御区分 "
            
            xSql = xSql & " FROM "
            xSql = xSql & " M_企業仕入先 AS M_企業仕入先_複写元 "
            
            '▼発注分類制御_仕入先 のJoin   (複写元)
            xSql = xSql & " INNER JOIN ( "
            xSql = xSql & afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki(xTempExistFlg_OB, xintTourokuMode, xintSourceHBTanni, xintSourceColumnCD, xintSourceHBCode, xParameterList)
            xSql = xSql & " ) AS 発注分類制御_仕入先_複写元 "
            xSql = xSql & " ON M_企業仕入先_複写元.企業CD = 発注分類制御_仕入先_複写元.企業CD "
            xSql = xSql & " AND M_企業仕入先_複写元.仕入先CD = 発注分類制御_仕入先_複写元.仕入先CD "
            
            '-----14/6/6---------------------------------------------------------------------------------------------------    
            xSql = xSql & " INNER JOIN M_店舗仕入先選択 "
            xSql = xSql & " ON M_企業仕入先_複写元.企業CD = M_店舗仕入先選択.企業CD "
            xSql = xSql & " AND M_企業仕入先_複写元.仕入先CD = M_店舗仕入先選択.仕入先CD "
	        xSql = xSql & " AND M_店舗仕入先選択.店舗CD = ? "
	        Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	    '業態CD or 店舗CD…Numeric(4,0) 
	        '--------------------------------------------------------------------------------------------------------------
            
            '▼M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用フラグ_仕入先 = 1 の場合→表示仕入先を発注分類選択に存在する仕入先で絞り込み
            'If xintShiireFlg = 1 Then
                '複写元の発注分類選択情報
                'xSql = xSql & " INNER JOIN ( "
                'xSql = xSql & afCreateSubQuery_HacchuBunruiSelect(xTempExistFlg_Disp, xintTourokuMode, xintSourceHBTanni, xintSourceColumnCD, xintSourceHBCode, xParameterList)
                'xSql = xSql & " ) AS 発注分類選択_複写元 "
                'xSql = xSql & " ON M_企業仕入先_複写元.企業CD = 発注分類選択_複写元.企業CD "
                'xSql = xSql & " AND M_企業仕入先_複写元.仕入先CD = 発注分類選択_複写元.仕入先CD "
                
                '複写先の発注分類選択情報（複写先に設定が無い仕入先については違いを加味しない）
                'xSql = xSql & " INNER JOIN "
                'xSql = xSql & " ( SELECT  "
                'xSql = xSql & " M_発注分類選択.企業CD "
                'xSql = xSql & ",M_発注分類選択.店舗CD "
                'xSql = xSql & ",M_発注分類選択.仕入先CD "
                'xSql = xSql & ",M_発注分類選択.発注分類CD "
                'xSql = xSql & ",M_発注分類選択.業店判断ﾌﾗｸﾞ "
                'xSql = xSql & ",M_店舗.業態CD "
                'xSql = xSql & " FROM M_発注分類選択 "
                'xSql = xSql & " INNER JOIN M_店舗 "
                'xSql = xSql & " ON M_発注分類選択.企業CD = M_店舗.企業CD "
                'xSql = xSql & " AND M_発注分類選択.店舗CD = M_店舗.店舗CD "
                'xSql = xSql & " ) AS M_発注分類選択_複写先  "
                'xSql = xSql & " ON M_企業仕入先_複写元.企業CD = M_発注分類選択_複写先.企業CD "
                'xSql = xSql & " AND M_企業仕入先_複写元.仕入先CD = M_発注分類選択_複写先.仕入先CD "
                'If CInt(xTempTbl(X_CON_COLUMN_KEY_KBN,xIdx)) = P_CON_HB_TANNI_TENPO Then
                '    xSql = xSql & " AND M_発注分類選択_複写先.店舗CD = ? "
                '        Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	            '店舗CD…Numeric(4,0)
                'Else
                '    xSql = xSql & " AND M_発注分類選択_複写先.業態CD = ? "
                '        Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	            '業態CD…Numeric(4,0) 
                'End If
                'xSql = xSql & " AND M_発注分類選択_複写先.発注分類CD = ? "
                '    Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_HACCHUBUNRUi_CD,xIdx),4,0)	    '発注分類CD…Numeric(4,0) 
                'xSql = xSql & " AND M_発注分類選択_複写先.業店判断ﾌﾗｸﾞ = ? " 
                '    Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_KBN,xIdx),1,0)	    '発注分類設定単位…Numeric(1,0)                    
            'End If
            
            xSql = xSql & " WHERE "
            xSql = xSql & " M_企業仕入先_複写元.企業CD = ? "
                Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
            xSql = xSql & " AND "
            xSql = xSql & " M_企業仕入先_複写元.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED
            
            xSql = xSql & " EXCEPT "
            
            '--▼▼複写先のM_発注分類制御_仕入先のデータの取得▼▼
            xSql = xSql & " ( SELECT DISTINCT "
            xSql = xSql & " M_企業仕入先_複写先.仕入先CD "
            xSql = xSql & ",M_企業仕入先_複写先.OBﾒﾝﾃ区分 "
            xSql = xSql & ",発注分類制御_仕入先_複写先.OB制御区分 "
            
            xSql = xSql & " FROM "
            xSql = xSql & " M_企業仕入先 AS M_企業仕入先_複写先 "
            
            '▼発注分類制御_仕入先 のJoin  (複写先)
            xSql = xSql & " INNER JOIN M_発注分類制御_仕入先 AS 発注分類制御_仕入先_複写先 "
            xSql = xSql & " ON M_企業仕入先_複写先.企業CD = 発注分類制御_仕入先_複写先.企業CD "
            xSql = xSql & " AND M_企業仕入先_複写先.仕入先CD = 発注分類制御_仕入先_複写先.仕入先CD "
            xSql = xSql & " AND 発注分類制御_仕入先_複写先.Key区分 = ? "
                Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_KBN,xIdx),1,0)	    'Key区分…Numeric(1,0)
            xSql = xSql & "AND 発注分類制御_仕入先_複写先.KeyCD = ? "
                Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	    '業態CD or 店舗CD…Numeric(4,0) 
            xSql = xSql & "AND 発注分類制御_仕入先_複写先.発注分類CD = ? "
                Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_HACCHUBUNRUi_CD,xIdx),4,0)	    '発注分類CD…Numeric(4,0)    
            
            '▼M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用フラグ_仕入先 = 1 の場合→表示仕入先を発注分類選択に存在する仕入先で絞り込み
            'If xintShiireFlg = 1 Then
            '    xSql = xSql & " INNER JOIN "
            '    xSql = xSql & " ( SELECT  "
            '    xSql = xSql & " M_発注分類選択.企業CD "
            '    xSql = xSql & ",M_発注分類選択.店舗CD "
            '    xSql = xSql & ",M_発注分類選択.仕入先CD "
            '    xSql = xSql & ",M_発注分類選択.発注分類CD "
            '    xSql = xSql & ",M_発注分類選択.業店判断ﾌﾗｸﾞ "
            '    xSql = xSql & ",M_店舗.業態CD "
            '    xSql = xSql & " FROM M_発注分類選択 "
            '    xSql = xSql & " INNER JOIN M_店舗 "
            '    xSql = xSql & " ON M_発注分類選択.企業CD = M_店舗.企業CD "
            '    xSql = xSql & " AND M_発注分類選択.店舗CD = M_店舗.店舗CD "
            '    xSql = xSql & " ) AS M_発注分類選択_複写先  "
            '    xSql = xSql & " ON M_企業仕入先_複写先.企業CD = M_発注分類選択_複写先.企業CD "
            '    xSql = xSql & " AND M_企業仕入先_複写先.仕入先CD = M_発注分類選択_複写先.仕入先CD "
            '    If CInt(xTempTbl(X_CON_COLUMN_KEY_KBN,xIdx)) = P_CON_HB_TANNI_TENPO Then
            '        xSql = xSql & " AND M_発注分類選択_複写先.店舗CD = ? "
            '            Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	            '店舗CD…Numeric(4,0)
            '    Else
            '        xSql = xSql & " AND M_発注分類選択_複写先.業態CD = ? "
            '            Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	            '業態CD…Numeric(4,0) 
            '    End If
            '    xSql = xSql & " AND M_発注分類選択_複写先.発注分類CD = ? "
            '        Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_HACCHUBUNRUi_CD,xIdx),4,0)	    '発注分類CD…Numeric(4,0) 
            '    xSql = xSql & " AND M_発注分類選択_複写先.業店判断ﾌﾗｸﾞ = ? " 
            '        Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_KBN,xIdx),1,0)	    '発注分類設定単位…Numeric(1,0)      
            'End If
               
            xSql = xSql & " WHERE "
            xSql = xSql & " M_企業仕入先_複写先.企業CD = ? "
                Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KIGYO_CD,xIdx),8,0)	'企業CD…Numeric(8,0)    
            
            xSql = xSql & " AND "
            xSql = xSql & " M_企業仕入先_複写先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED & ")"
                        
            xSql = xSql & " ) UNION ( "
            
            '--複写先のデータ件数が複写元のデータ件数よりも多い場合--
            '--▼▼複写先のM_発注分類制御_仕入先のデータの取得▼▼
            xSql = xSql & " SELECT DISTINCT "
            xSql = xSql & " M_企業仕入先_複写先.仕入先CD "
            xSql = xSql & ",M_企業仕入先_複写先.OBﾒﾝﾃ区分 "
            xSql = xSql & ",発注分類制御_仕入先_複写先.OB制御区分 "
            
            xSql = xSql & " FROM "
            xSql = xSql & " M_企業仕入先 AS M_企業仕入先_複写先 "
            
            '▼発注分類制御_仕入先 のJoin  (複写先)
            xSql = xSql & " INNER JOIN M_発注分類制御_仕入先 AS 発注分類制御_仕入先_複写先 "
            xSql = xSql & " ON M_企業仕入先_複写先.企業CD = 発注分類制御_仕入先_複写先.企業CD "
            xSql = xSql & " AND M_企業仕入先_複写先.仕入先CD = 発注分類制御_仕入先_複写先.仕入先CD "
            xSql = xSql & " AND 発注分類制御_仕入先_複写先.Key区分 = ? "
                Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_KBN,xIdx),1,0)	    'Key区分…Numeric(1,0)
            xSql = xSql & " AND 発注分類制御_仕入先_複写先.KeyCD = ? "
                Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	    '業態CD or 店舗CD…Numeric(4,0)
            xSql = xSql & " AND 発注分類制御_仕入先_複写先.発注分類CD = ? "
                Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_HACCHUBUNRUi_CD,xIdx),4,0)	    '発注分類CD…Numeric(4,0)    
            
            '▼M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用フラグ_仕入先 = 1 の場合→表示仕入先を発注分類選択に存在する仕入先で絞り込み
            'If xintShiireFlg = 1 Then
            '    xSql = xSql & " INNER JOIN "
            '    xSql = xSql & " ( SELECT  "
            '    xSql = xSql & " M_発注分類選択.企業CD "
            '    xSql = xSql & ",M_発注分類選択.店舗CD "
            '    xSql = xSql & ",M_発注分類選択.仕入先CD "
            '    xSql = xSql & ",M_発注分類選択.発注分類CD "
            '    xSql = xSql & ",M_発注分類選択.業店判断ﾌﾗｸﾞ "
            '    xSql = xSql & ",M_店舗.業態CD "
            '    xSql = xSql & " FROM M_発注分類選択 "
            '    xSql = xSql & " INNER JOIN "
            '    xSql = xSql & " M_店舗 "
            '    xSql = xSql & " ON M_発注分類選択.企業CD = M_店舗.企業CD "
            '    xSql = xSql & " AND M_発注分類選択.店舗CD = M_店舗.店舗CD "
            '    xSql = xSql & " ) AS M_発注分類選択_複写先 "
            '    xSql = xSql & " ON M_企業仕入先_複写先.企業CD = M_発注分類選択_複写先.企業CD "
            '    xSql = xSql & " AND M_企業仕入先_複写先.仕入先CD = M_発注分類選択_複写先.仕入先CD "
            '    If CInt(xTempTbl(X_CON_COLUMN_KEY_KBN,xIdx)) = P_CON_HB_TANNI_TENPO Then
            '        xSql = xSql & " AND M_発注分類選択_複写先.店舗CD = ? "
            '            Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	            '店舗CD…Numeric(4,0)
            '    Else
            '        xSql = xSql & " AND M_発注分類選択_複写先.業態CD = ? "
            '            Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	            '業態CD…Numeric(4,0)   
            '    End If
            '    xSql = xSql & " AND M_発注分類選択_複写先.発注分類CD = ? "
            '        Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_HACCHUBUNRUi_CD,xIdx),4,0)	    '発注分類CD…Numeric(4,0) 
            '    xSql = xSql & " AND M_発注分類選択_複写先.業店判断ﾌﾗｸﾞ = ? "
            '        Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_KBN,xIdx),1,0)	    '発注分類設定単位…Numeric(1,0)      
            'End If
               
            xSql = xSql & " WHERE "
            xSql = xSql & " M_企業仕入先_複写先.企業CD = ? "
                Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KIGYO_CD,xIdx),8,0)	'企業CD…Numeric(8,0)
                   
            
            xSql = xSql & " AND "
            xSql = xSql & " M_企業仕入先_複写先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED
            

            
            xSql = xSql & " EXCEPT ("
            
            '--▼▼複写元のM_発注分類制御_仕入先のデータの取得▼▼
            xSql = xSql & " SELECT DISTINCT "
            xSql = xSql & " M_企業仕入先_複写元.仕入先CD "
            xSql = xSql & ",M_企業仕入先_複写元.OBﾒﾝﾃ区分 "
            xSql = xSql & ",発注分類制御_仕入先_複写元.OB制御区分 "
            
            xSql = xSql & " FROM "
            xSql = xSql & " M_企業仕入先 AS M_企業仕入先_複写元 "
            
            '▼発注分類制御_仕入先 のJoin   (複写元)
            xSql = xSql & " INNER JOIN ( "
            xSql = xSql & afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki(xTempExistFlg_OB, xintTourokuMode, xintSourceHBTanni, xintSourceColumnCD, xintSourceHBCode, xParameterList)
            xSql = xSql & " ) AS 発注分類制御_仕入先_複写元 "
            xSql = xSql & " ON M_企業仕入先_複写元.企業CD = 発注分類制御_仕入先_複写元.企業CD "
            xSql = xSql & " AND M_企業仕入先_複写元.仕入先CD = 発注分類制御_仕入先_複写元.仕入先CD "
            
            '-----14/6/6---------------------------------------------------------------------------------------------------    
            xSql = xSql & " INNER JOIN M_店舗仕入先選択 "
            xSql = xSql & " ON M_企業仕入先_複写元.企業CD = M_店舗仕入先選択.企業CD "
            xSql = xSql & " AND M_企業仕入先_複写元.仕入先CD = M_店舗仕入先選択.仕入先CD "
	        xSql = xSql & " AND M_店舗仕入先選択.店舗CD = ? "
	        Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	    '業態CD or 店舗CD…Numeric(4,0) 
	        '--------------------------------------------------------------------------------------------------------------
	        
            '▼M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用フラグ_仕入先 = 1 の場合→表示仕入先を発注分類選択に存在する仕入先で絞り込み
            'If xintShiireFlg = 1 Then
                '複写元の発注分類選択情報
                'xSql = xSql & " INNER JOIN ( "
                'xSql = xSql & afCreateSubQuery_HacchuBunruiSelect(xTempExistFlg_Disp, xintTourokuMode, xintSourceHBTanni, xintSourceColumnCD, xintSourceHBCode, xParameterList)
                'xSql = xSql & " ) AS 発注分類選択_複写元 "
                'xSql = xSql & " ON M_企業仕入先_複写元.企業CD = 発注分類選択_複写元.企業CD "
                'xSql = xSql & " AND M_企業仕入先_複写元.仕入先CD = 発注分類選択_複写元.仕入先CD "
                
                '複写先の発注分類選択情報（複写先に設定が無い仕入先については違いを加味しない）
                'xSql = xSql & " INNER JOIN "
                'xSql = xSql & " ( SELECT  "
                'xSql = xSql & " M_発注分類選択.企業CD "
                'xSql = xSql & ",M_発注分類選択.店舗CD "
                'xSql = xSql & ",M_発注分類選択.仕入先CD "
                'xSql = xSql & ",M_発注分類選択.発注分類CD "
                'xSql = xSql & ",M_発注分類選択.業店判断ﾌﾗｸﾞ "
                'xSql = xSql & ",M_店舗.業態CD "
                'xSql = xSql & " FROM M_発注分類選択 "
                'xSql = xSql & " INNER JOIN M_店舗 "
                'xSql = xSql & " ON M_発注分類選択.企業CD = M_店舗.企業CD "
                'xSql = xSql & " AND M_発注分類選択.店舗CD = M_店舗.店舗CD "
                'xSql = xSql & " ) AS M_発注分類選択_複写先  "
                'xSql = xSql & " ON M_企業仕入先_複写元.企業CD = M_発注分類選択_複写先.企業CD "
                'xSql = xSql & " AND M_企業仕入先_複写元.仕入先CD = M_発注分類選択_複写先.仕入先CD "
                'If CInt(xTempTbl(X_CON_COLUMN_KEY_KBN,xIdx)) = P_CON_HB_TANNI_TENPO Then
                '    xSql = xSql & " AND M_発注分類選択_複写先.店舗CD = ? "
                '        Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	            '店舗CD…Numeric(4,0)
                'Else
                '    xSql = xSql & " AND M_発注分類選択_複写先.業態CD = ? "
                '        Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	            '業態CD…Numeric(4,0) 
                'End If
                'xSql = xSql & " AND M_発注分類選択_複写先.発注分類CD = ? "
                '    Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_HACCHUBUNRUi_CD,xIdx),4,0)	    '発注分類CD…Numeric(4,0) 
                'xSql = xSql & " AND M_発注分類選択_複写先.業店判断ﾌﾗｸﾞ = ? " 
                '    Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_KBN,xIdx),1,0)	    '発注分類設定単位…Numeric(1,0)    
            'End If
            
            xSql = xSql & " WHERE "
            xSql = xSql & " M_企業仕入先_複写元.企業CD = ? "
                Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
            xSql = xSql & " AND "
            xSql = xSql & " M_企業仕入先_複写元.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED & " ) "
            xSql = xSql & " )"
            
            Select Case cfIsExistData_Param(xSql, xParameterList, "afCompareOBCtrl_ShiireData(touroku_copy_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
            Case SQL_NG
                apintCopyTouroku = P_CON_COPY_PROC_ERROR
                Exit Function
            Case SQL_DATA_NONE
                Set xParameterList = Nothing
                
                Set xParameterList = New ParameterList
                xSql = ""
                xSql = " UPDATE "
                xSql = xSql & " WM_発注分類複写 "
                xSql = xSql & " SET "
                xSql = xSql & " WM_発注分類複写.発注分類制御_仕入先変更フラグ = 0 "
                xSql = xSql & " WHERE "
                xSql = xSql & " WM_発注分類複写.SESSIONID = ? "
                    Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)    
                xSql = xSql & " AND "
                xSql = xSql & " WM_発注分類複写.作成日時 = ? "
                    Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19) 
                xSql = xSql & " AND "
                xSql = xSql & " WM_発注分類複写.企業CD = ? "
                    Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KIGYO_CD,xIdx),8,0)	'企業CD…Numeric(8,0)
                xSql = xSql & " AND "
                xSql = xSql & " WM_発注分類複写.Key区分 = ? "    
                    Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_KBN,xIdx),1,0)	'Key区分（発注分類設定単位）…Numeric(1,0)
                xSql = xSql & " AND "
                xSql = xSql & " WM_発注分類複写.KeyCD = ? "
                    Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_KEY_CD,xIdx),4,0)	'KeyCD…Numeric(4,0)
                xSql = xSql & " AND "
                xSql = xSql & " WM_発注分類複写.発注分類CD = ? "
                    Call xParameterList.AddNumeric(xTempTbl(X_CON_COLUMN_HACCHUBUNRUi_CD,xIdx),4,0)	'発注分類CD…Numeric(4,0)
                    
                If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afCompareOBCtrl_ShiireData(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	                apintCopyTouroku = P_CON_COPY_PROC_ERROR
	                Exit Function
	            End If
                
            End Select
            
            Set xParameterList = Nothing
            
        Next
    
    
    End Select
    
    Set xParameterList = Nothing

    afCompareOBCtrl_ShiireData = True

End Function
%>

<%'データ存在チェック%>
<%
Function afCheckTouroku(ByRef rKeyCD,ByRef rHBCD)
'************************************************************************
'*  関数名      : Function afCheckTouroku() 
'*  機能概要    : データ存在チェック
'*  引数        : ByRef rKeyCD  : KeyCD (OUT)
'*              : ByRef rHBCD   : 発注分類CD (OUT)
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xKeyCode
    Dim xHBCode
    Dim xTourokuKbn
    Dim xFlg            '複写対象フラグ
    
    Dim xTable
    Dim xColumn
    
    Dim xSql
    Dim xParameterList
    Dim xResult
    
    afCheckTouroku = False
    
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xTable = "M_業態発注分類"
        xColumn = "業態CD"
    Else
        xTable = "M_発注分類"
        xColumn = "店舗CD"
    End If 
    
    For xIdx = 0 to cfRequestToCInt("intCopyMeisaiCnt",0)
        If cfRequestToCInt("CopyChangeFlg" & xIdx ,0) = 1 Then
            xKeyCode = cfRequestToCInt("CopyKeyCD" & xIdx ,0)
            xHBCode  = cfRequestToCInt("CopyHBCode" & xIdx ,0)
            xTourokuKbn = cfRequestToCInt("CopyTourokuKbn" & xIdx ,0)
            xFlg = cfRequestToCInt("CopyFlg" & xIdx ,0)
            
            If xTourokuKbn = P_CON_COPYTOUROKU_SHINKI And xFlg = 1 Then
    
                Set xParameterList = New ParameterList
                
                xSql = " SELECT " & xTable & ".企業CD"
                xSql = xSql & " FROM " & xTable
                xSql = xSql & " WHERE "
                xSql = xSql & xTable & ".企業CD = ? "
                    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
                xSql = xSql & " AND "
                xSql = xSql & xTable & "." & xColumn & " = ? "
                    Call xParameterList.AddNumeric(xKeyCode,4,0)	'KeyCD…Numeric(4,0)
                xSql = xSql & " AND "
                xSql = xSql & xTable & ".発注分類CD = ? "
                    Call xParameterList.AddNumeric(xHBCode,4,0)	'発注分類CD…Numeric(4,0)
                
                
                xResult = cfIsExistData_Param(xSql,xParameterList,"afCheckTouroku(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode)
               
                Select Case xResult
                Case SQL_NG
                    apintCopyTouroku = P_CON_COPY_PROC_ERROR
	                Exit Function
	            Case SQL_DATA_NONE
	            Case SQL_SUCCESS
	                apintCopyTouroku = P_CON_COPY_PROC_REGISTERED
	                rKeyCD = xKeyCode
	                rHBCD = xHBCode
	                Exit Function
	            End Select 
	            
	        End If  
    
        End If
        
    Next
    
        
    afCheckTouroku = True
    
End Function
%>

<%'ワークテーブルの更新%>
<%
Function afUpdate_WkTbl()
'************************************************************************
'*  関数名　　: Function afUpdate_WkTbl()
'*  機能概要　: ワークテーブルの更新
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xIdx
    Dim objBASP
    Dim xTourokuKbn         '登録状況
    Dim xKeyCode            'KeyCD
    Dim xHBCode             '発注分類CD
    Dim xHBName             '発注分類名称
    Dim xGyomuKbn           '業務区分
    Dim xChkH               '業務区分・発注
    Dim xChkZ               '業務区分・在庫
    Dim xFlg                '複写対象フラグ
    
    
    afUpdate_WkTbl = False
    
    For xIdx = 0 to cfRequestToCInt("intCopyMeisaiCnt",0)
        If cfRequestToCInt("CopyChangeFlg" & xIdx ,0) = 1 Then
            xKeyCode = cfRequestToCInt("CopyKeyCD" & xIdx ,0)
            xHBCode  = cfRequestToCInt("CopyHBCode" & xIdx ,0)
            xFlg     = cfRequestToCInt("CopyFlg" & xIdx ,0)
            
            xTourokuKbn = cfRequestToCInt("CopyTourokuKbn" & xIdx ,0)
            If xTourokuKbn = P_CON_COPYTOUROKU_SHINKI Then
                Set objBASP = Server.CreateObject("BASP21")
                xHBName = cfRequestToCStrWithBASP("CopyHBName" & xIdx , objBASP)
                Set objBASP = Nothing
                xChkH = cfRequestToCInt("CopyGyomuKbnH" & xIdx ,0)
                xChkZ = cfRequestToCInt("CopyGyomuKbnZ" & xIdx ,0)
                If xChkH = 1 And xChkZ = 1 Then
                    xGyomuKbn = P_CON_GYOMU_ZAIKO_HACCHU
                ElseIf xChkH = 1 And xChkZ = 0 Then
                    xGyomuKbn = P_CON_GYOMU_HACCHU_ONLY
                ElseIf xChkH = 0 And xChkZ = 1 Then
                    xGyomuKbn = P_CON_GYOMU_ZAIKO_ONLY
                End If

            End If
            
            
            Set xParameterList = New ParameterList
            xSql = " UPDATE "
            xSql = xSql & " WM_発注分類複写 "
            xSql = xSql & " SET "
            xSql = xSql & " WM_発注分類複写.複写対象フラグ = ? "
                Call xParameterList.AddNumeric(xFlg,1,0)	'複写対象ﾌﾗｸﾞ…Numeric(1,0)
            If xTourokuKbn = P_CON_COPYTOUROKU_SHINKI And xFlg = 1 Then
                xSql = xSql & ",WM_発注分類複写.発注分類CD = ? "
                    Call xParameterList.AddNumeric(xHBCode,4,0)	'発注分類CD…Numeric(4,0)
                xSql = xSql & ",WM_発注分類複写.発注分類名称 = ? "
                    Call xParameterList.AddVarchar(xHBName,20)	'発注分類名称…Varchar(20)
                xSql = xSql & ",WM_発注分類複写.使用区分 = ? "
                    Call xParameterList.AddNumeric(xGyomuKbn,1,0)	'使用業務区分…Numeric(1,0)
            End If
            xSql = xSql & ",WM_発注分類複写.ﾕｰｻﾞID = ? "
                Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
            xSql = xSql & ",WM_発注分類複写.更新日付 = ? "
                Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
            
            xSql = xSql & " WHERE "
            xSql = xSql & " WM_発注分類複写.SESSIONID = ? "
                Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)    
            xSql = xSql & " AND "
            xSql = xSql & " WM_発注分類複写.作成日時 = ? "
                Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19) 
            xSql = xSql & " AND "
            xSql = xSql & " WM_発注分類複写.企業CD = ? "
                Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
            xSql = xSql & " AND "
            xSql = xSql & " WM_発注分類複写.Key区分 = ? "    
                Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'Key区分（発注分類設定単位）…Numeric(1,0)
            xSql = xSql & " AND "
            xSql = xSql & " WM_発注分類複写.KeyCD = ? "
                Call xParameterList.AddNumeric(xKeyCode,4,0)	'KeyCD…Numeric(4,0)
            If xTourokuKbn = P_CON_COPYTOUROKU_SHINKI Then
                xSql = xSql & " AND "
                xSql = xSql & " WM_発注分類複写.登録状況区分 = " & P_CON_COPYTOUROKU_SHINKI
            Else
                xSql = xSql & " AND "
                xSql = xSql & " WM_発注分類複写.発注分類CD = ? "
                    Call xParameterList.AddNumeric(xHBCode,4,0)	'発注分類CD…Numeric(4,0)
            End If
            
            
            
            If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdate_WkTbl(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	            apintCopyTouroku = P_CON_COPY_PROC_ERROR
	            Exit Function
	        End If
            
            If xintCnt = 0 Then
                apintCopyTouroku = P_CON_COPY_PROC_DATANONE
                Exit Function
            End If 
            
            Set xParameterList = Nothing
        End If
    
    Next
    
    afUpdate_WkTbl = True

End Function
%>

<%'明細取得SQLの作成%>
<%
Function afCreateSQL()
'************************************************************************
'*  関数名　　: Function afCreateSQL()
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afCreateSQL = False
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " WM_発注分類複写.KeyCD"
    xSql = xSql & ",WM_発注分類複写.Key名称 "
    xSql = xSql & ",WM_発注分類複写.発注分類CD "
    xSql = xSql & ",WM_発注分類複写.発注分類名称 "
    xSql = xSql & ",WM_発注分類複写.使用開始日 "
    xSql = xSql & ",WM_発注分類複写.使用終了日 "
    xSql = xSql & ",WM_発注分類複写.使用区分 "
    xSql = xSql & ",WM_発注分類複写.発注分類制御_仕入先 "
    xSql = xSql & ",WM_発注分類複写.発注分類制御_店舗 "
    '--Rev 14/6/6 --------------------------------------------------
    xSql = xSql & ",WM_発注分類複写.発注分類選択_仕入先 "
    xSql = xSql & ",WM_発注分類複写.発注分類選択_部門 "
    '---------------------------------------------------------------
    xSql = xSql & ",WM_発注分類複写.発注分類名称変更フラグ "
    xSql = xSql & ",WM_発注分類複写.使用開始日変更フラグ "
    xSql = xSql & ",WM_発注分類複写.使用終了日変更フラグ "
    xSql = xSql & ",WM_発注分類複写.使用区分_発注変更フラグ "
    xSql = xSql & ",WM_発注分類複写.使用区分_在庫変更フラグ "
    xSql = xSql & ",WM_発注分類複写.発注分類制御_仕入先変更フラグ "
    xSql = xSql & ",WM_発注分類複写.発注分類制御_店舗変更フラグ "  
    '--Rev 14/6/6 --------------------------------------------------
    xSql = xSql & ",WM_発注分類複写.発注分類選択_仕入先変更フラグ "
    xSql = xSql & ",WM_発注分類複写.発注分類選択_部門変更フラグ "
    '---------------------------------------------------------------  
    xSql = xSql & ",WM_発注分類複写.複写対象フラグ "
    xSql = xSql & ",WM_発注分類複写.登録状況区分 "
    xSql = xSql & " FROM "
	xSql = xSql & " WM_発注分類複写 WITH(NOLOCK) "
	xSql = xSql & " WHERE "
	xSql = xSql & " WM_発注分類複写.SESSIONID = ? "
	    Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
	xSql = xSql & " AND "
	xSql = xSql & " WM_発注分類複写.作成日時 = ? "
	    Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19)
	xSql = xSql & " AND "
	xSql = xSql & " WM_発注分類複写.企業CD = ? "
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	
	If apintShoriMode = P_CON_COPYTOUROKU_KAKUNIN  or apintShoriMode = P_CON_COPYTOUROKU_TOUROKU Then
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類複写.複写対象フラグ = 1 "
    End If
    
    If apintShoriMode = P_CON_COPYTOUROKU_TOUROKU Then
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類複写.登録状況区分 = " & P_CON_COPYTOUROKU_KOUSHIN
    End If
	
	xSql = xSql & " ORDER BY "
	xSql = xSql & " WM_発注分類複写.KeyCD "
	xSql = xSql & ",WM_発注分類複写.登録状況区分 DESC "
	xSql = xSql & ",WM_発注分類複写.発注分類CD "
    
    
    If apintShoriMode <> P_CON_COPYTOUROKU_KAKUNIN Then
        apintSearchResult = cfMkArraySearchData_Param(xSql,xParameterList,apMeisaiListCnt,aparrMeisaiData,"afCreateSQL(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) 
    Else
        apintSearchResult = cfMkSearchTbl_Param(xSql,xParameterList,xintDirection,xintMaxCount,xlngRcdNum,apMeisaiListCnt,aparrMeisaiData,"afCreateSQL(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) 
    End If
    Select Case apintSearchResult
	    Case SQL_NG
	        apintCopyTouroku = P_CON_COPY_PROC_ERROR
	        Exit Function
	    Case SQL_DATA_NONE
	        If apintShoriMode = P_CON_COPYTOUROKU_KAKUNIN Then
	            apintCopyTouroku = P_CON_COPY_PROC_NOSELECT
	        Else
	            apintCopyTouroku = P_CON_COPY_PROC_DATANONE
	        End If
            Exit Function
        Case Else
	End Select
    
    
    Set xParameterList = Nothing
	
	afCreateSQL = True

End Function
%>

<%'発注分類マスタに新規登録%>
<%
Function afInsert_HacchuBunrui_CopyTouroku()
'************************************************************************
'*  関数名　　: Function afInsert_HacchuBunrui_CopyTouroku()
'*  機能概要　: 発注分類マスタに新規登録
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xTable
    Dim xColumn
    Dim xName
    
    Dim xSql    'SELECT用
    Dim xParameterList
    Dim xintCnt
    
    afInsert_HacchuBunrui_CopyTouroku = False
    
    'データを取得するテーブルなどの設定
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xTable    = "M_業態発注分類"
        xColumn   = "業態CD"
        xName   = "業態名称"
    Else
        xTable  = "M_発注分類"
        xColumn = "店舗CD"
        xName = "店舗名称"
    End If
    
    Set xParameterList = New ParameterList
    
    xSql = " INSERT INTO " & xTable & " ("
    xSql = xSql & " 企業CD "
    xSql = xSql & " ," & xColumn
    xSql = xSql & " ,発注分類CD "
    xSql = xSql & " ,発注分類名称 "
    xSql = xSql & " ,使用開始日 "
    xSql = xSql & " ,使用終了日 "
    xSql = xSql & " ,使用区分 "
    xSql = xSql & " ,ﾕｰｻﾞID "
    xSql = xSql & " ,更新日付 ) "
    xSql = xSql & " SELECT "
    xSql = xSql & " WM_発注分類複写.企業CD "
    xSql = xSql & ",WM_発注分類複写.KeyCD "
    xSql = xSql & ",WM_発注分類複写.発注分類CD "
    xSql = xSql & ",WM_発注分類複写.発注分類名称 "
    If xShiyouKikanCopyFlg = 0 Then
        xSql = xSql & ",WM_発注分類複写.使用開始日 "
        xSql = xSql & ",WM_発注分類複写.使用終了日 "
    Else
        xSql = xSql & ",? AS 使用開始日 "
            Call xParameterList.AddVarchar(xstrSourceStartDay,10)	    '使用開始日…Varchar(10)  
        xSql = xSql & ",? AS 使用終了日 "
            Call xParameterList.AddVarchar(xstrSourceEndDay,10)	    '使用終了日…Varchar(10)
    End If
    xSql = xSql & ",WM_発注分類複写.使用区分 "
    xSql = xSql & ",? AS ﾕｰｻﾞID "
        Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
    xSql = xSql & ",? AS 更新日付 "
        Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
    xSql = xSql & " FROM WM_発注分類複写 "
    xSql = xSql & " WHERE "
    xSql = xSql & " WM_発注分類複写.SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.作成日時 = ? "
        Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.複写対象フラグ = 1 "
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.登録状況区分 = " & P_CON_COPYTOUROKU_SHINKI
    
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afInsert_HacchuBunrui_CopyTouroku(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    '[L_ﾛｸﾞ]の出力
	    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
	    apintCopyTouroku = P_CON_COPY_PROC_ERROR
	    Exit Function
	End If
    '[L_ﾛｸﾞ]の出力
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
    
    Set xParameterList = Nothing
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " WM_発注分類複写.KeyCD "
    xSql = xSql & ",WM_発注分類複写.企業CD "
    xSql = xSql & ",WM_発注分類複写.発注分類CD "    
    xSql = xSql & " FROM WM_発注分類複写 "
    xSql = xSql & " WHERE "
    xSql = xSql & " WM_発注分類複写.SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.作成日時 = ? "
        Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.複写対象フラグ = 1 "


    Select Case cfMkArraySearchData_Param(xSql,xParameterList,apMeisaiListCnt,aparrMeisaiData,"afInsert_HacchuBunrui_CopyTouroku(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) 
    Case SQL_NG,SQL_DATA_NONE
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function    
    End Select
        
    '[L_ﾛｸﾞ]の出力
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
    
    Set xParameterList = Nothing
    
    afInsert_HacchuBunrui_CopyTouroku = True
    
End Function
%>

<%'発注分類マスタの更新%>
<%
Function afUpdate_HacchuBunrui_CopyTouroku()
'************************************************************************
'*  関数名　　: Function afUpdate_HacchuBunrui_CopyTouroku()
'*  機能概要　: 発注分類マスタの更新
'*  引数　　　: 
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xTable
    Dim xColumn
    Dim xName
    
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xIdx
    
    'データを取得するテーブルなどの設定
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xTable    = "M_業態発注分類"
        xColumn   = "業態CD"
        xName   = "業態名称"
    Else
        xTable  = "M_発注分類"
        xColumn = "店舗CD"
        xName = "店舗名称"
    End If
    
    afUpdate_HacchuBunrui_CopyTouroku = False
    
    For xIdx = 0 To UBound(aparrMeisaiData,2)
    
        Set xParameterList = New ParameterList
        xSql = " UPDATE " & xTable
        xSql = xSql & " SET "
        If xHBNameCopyFlg = 1 Then
            xSql = xSql & xTable & ".発注分類名称 = ? ,"
                 Call xParameterList.AddVarchar(xstrSourceHBName,20)	'発注分類名称…Varchar(20)
        End If
        If xShiyouKikanCopyFlg = 1 Then
            xSql = xSql & xTable & ".使用開始日 = ? ,"
                Call xParameterList.AddVarchar(xstrSourceStartDay,10)	    '使用開始日…Varchar(10)  
            xSql = xSql & xTable & ".使用終了日 = ? ,"
                Call xParameterList.AddVarchar(xstrSourceEndDay,10)	    '使用終了日…Varchar(10)
        End If
        If xShiyouGyomuKbnCopyFlg = 1 Then
            xSql = xSql & xTable & ".使用区分 = ? ,"
                Call xParameterList.AddNumeric(xintSourceGyomuKbn,1,0)	'使用業務区分…Numeric(1,0)
        End If 
        xSql = xSql & xTable & ".ﾕｰｻﾞID = ? ,"
            Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)   
        xSql = xSql & xTable & ".更新日付 = ? "
            Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
            
        xSql = xSql & " WHERE "
        xSql = xSql & xTable & ".企業CD = ? "
             Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
        xSql = xSql & " AND "
        xSql = xSql & xTable & "." & xColumn & " = ? "
            Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	'KeyCD…Numeric(4,0)    
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".発注分類CD = ? "
            Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4,0)   
            
        If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdate_WkTbl(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	        '[L_ﾛｸﾞ]の出力
	        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
	        apintCopyTouroku = P_CON_COPY_PROC_ERROR
	        Exit Function
	    End If
	    
	    If xintCnt = 0 Then
            apintCopyTouroku = P_CON_COPY_PROC_ERROR
            Exit Function
        End If
        
        '[L_ﾛｸﾞ]の出力
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
        
        Set xParameterList = Nothing  
    
    Next
    
    afUpdate_HacchuBunrui_CopyTouroku = True

End Function
%>

<%'M_発注分類制御_仕入先の更新%>
<%
Function afUpdate_HBCtrl_Shiiresaki_CopyTouroku(ByVal vFlg)
'************************************************************************
'*  関数名　　: Function afUpdate_HBCtrl_Shiiresaki_CopyTouroku()
'*  機能概要　: M_発注分類制御_仕入先の更新
'*  引数　　　: 0:新規登録 1:更新
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xTempExistFlg           'WM_発注分類制御_仕入先_一時保存・存在ﾌﾗｸﾞ
    Dim xHBSelectTempExistFlg   'WM_発注分類選択一時保存・存在ﾌﾗｸﾞ
    
    Dim xintShiireFlg       'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ・仕入先
    Dim xintBumonFlg        'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ・部門
    
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xIdx
    
    afUpdate_HBCtrl_Shiiresaki_CopyTouroku = False
    
    '--M_発注分類制御_仕入先_一時保存のデータの有無の確認
    If Not afCheck_TempSaveData_CopyTouroku(P_CON_SETTEI_LAYER_OBCTRL_SHIIRE,xTempExistFlg,apstrInitialTime) Then
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function
    End If
    
    '--M_発注分類選択_一時保存のデータの有無の確認
    If Not afCheck_TempSaveData_CopyTouroku(P_CON_SETTEI_LAYER_DISP_SHIIRE,xHBSelectTempExistFlg,apstrInitialTime) Then
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function
    End If
    
    '--M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞの取得
    If Not afGetHBDispCtrlFlg(xintShiireFlg,xintBumonFlg) Then
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function
    End If
            
    '◆M_発注分類制御_仕入先の更新
    '--更新の場合
    If vFlg = P_CON_COPYTOUROKU_KOUSHIN Then
        
        For xIdx = 0 To UBound(aparrMeisaiData,2)
       
            Set xParameterList = New ParameterList
           
            xSql = " DELETE FROM M_発注分類制御_仕入先 "
            xSql = xSql & " WHERE "
            xSql = xSql & "M_発注分類制御_仕入先.企業CD = ? "
                Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
            xSql = xSql & " AND "
            xSql = xSql &  "M_発注分類制御_仕入先.Key区分 = ? "
                Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'Key区分（発注分類設定単位）…Numeric(1,0)
            xSql = xSql & " AND "
            xSql = xSql &  "M_発注分類制御_仕入先.KeyCD = ? "
                Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	'KeyCD…Numeric(4,0)    
            xSql = xSql & " AND "
            xSql = xSql & "M_発注分類制御_仕入先.発注分類CD = ? "
                Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4,0)   
               
            If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdate_HBCtrl_Shiiresaki_CopyTouroku(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	            '[L_ﾛｸﾞ]の出力
	            Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
	            apintCopyTouroku = P_CON_COPY_PROC_ERROR
	            Exit Function
	        End If
           
           '[L_ﾛｸﾞ]の出力
           Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
           
           Set xParameterList = Nothing
           
        Next   
    
    End If
    
    '※複写元にOBメンテナンス_仕入先のデータがある場合のみ登録する
    If xSourceOBShiireFlg = 1 Then
    
        If Not afInsert_HBCtrl_Shiiresaki_CopyTouroku(vFlg, xintShiireFlg, xTempExistFlg, xHBSelectTempExistFlg) Then
            apintCopyTouroku = P_CON_COPY_PROC_ERROR
            Exit Function
        End If
        
        'Rev 14/6/6 M_発注分類選択ではなくM_店舗仕入先選択で絞り込む
        If xintShiireFlg = 1 Then
            'M_発注分類選択に存在しない仕入先のデータを削除
            If Not afDelete_HBCtrl_Shiiresaki_NotExistInHBSelect() Then
                apintCopyTouroku = P_CON_COPY_PROC_ERROR
                Exit Function
            End If
        End If
        
    End If
    
    afUpdate_HBCtrl_Shiiresaki_CopyTouroku = True
    
End Function
%>

<%'M_発注分類制御_仕入先の登録%>
<%
Function afInsert_HBCtrl_Shiiresaki_CopyTouroku(ByVal vTourokuFlg, ByVal vHBselectUseFlg, ByVal vHBCtrl_TempExistFlg, ByVal vHBSelect_TempExistFlg)
'************************************************************************
'*  関数名　　: Function afInsert_HBCtrl_Shiiresaki_CopyTouroku()
'*  機能概要　: M_発注分類制御_仕入先の登録
'*  引数　　　: ByVal vTourokuFlg            : 登録状況区分(IN)
'*      　　　: ByVal vHBselectUseFlg        : M_発注ｺﾝﾄﾛｰﾙ.発注分類制御使用フラグ_仕入先(IN)（M_発注分類選択に存在する仕入先で絞り込むか否か）
'*            : ByVal vHBCtrl_TempExistFlg   : 発注分類制御_仕入先の一時保存データの有無 (IN)
'*            : ByVal vHBSelect_TempExistFlg : 発注分類選択の一時保存データの有無 (IN)
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afInsert_HBCtrl_Shiiresaki_CopyTouroku = False

    Set xParameterList = New ParameterList
       
    xSql = " INSERT INTO M_発注分類制御_仕入先 ("
    xSql = xSql & " 企業CD "
    xSql = xSql & ",仕入先CD "
    xSql = xSql & ",Key区分 "
    xSql = xSql & ",KeyCD "
    xSql = xSql & ",発注分類CD "
    xSql = xSql & ",OB制御区分 "
    xSql = xSql & ",優先順位権限区分 "
    xSql = xSql & ",ﾕｰｻﾞID "
    xSql = xSql & ",更新日付 ) "
    xSql = xSql & " SELECT "
    xSql = xSql & " WM_発注分類複写.企業CD "
    xSql = xSql & ",発注分類制御_仕入先_複写元.仕入先CD "
    xSql = xSql & ", ? AS Key区分 "
        Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'Key区分（発注分類設定単位）…Numeric(1,0)
    xSql = xSql & ",WM_発注分類複写.KeyCD "
    xSql = xSql & ",WM_発注分類複写.発注分類CD "
    xSql = xSql & ",発注分類制御_仕入先_複写元.OB制御区分 "
    xSql = xSql & ",発注分類制御_仕入先_複写元.優先順位権限区分 "
    xSql = xSql & ",? AS ﾕｰｻﾞID "
        Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
    xSql = xSql & ",? AS 更新日付 "
        Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
    
    xSql = xSql & " FROM WM_発注分類複写 "
    
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki(vHBCtrl_TempExistFlg, xintTourokuMode, xintSourceHBTanni, xintSourceColumnCD, xintSourceHBCode, xParameterList)
    xSql = xSql & " ) AS 発注分類制御_仕入先_複写元 "
    xSql = xSql & " ON "
    xSql = xSql & " WM_発注分類複写.企業CD = 発注分類制御_仕入先_複写元.企業CD "
    
    'If vHBselectUseFlg = 1 Then
    '    xSql = xSql & " LEFT JOIN ("
    '    xSql = xSql & afCreateSubQuery_HacchuBunruiSelect(vHBSelect_TempExistFlg, xintTourokuMode, xintSourceHBTanni, xintSourceColumnCD, xintSourceHBCode, xParameterList)
    '    xSql = xSql & " ) AS TMP_発注分類選択 "
    '    xSql = xSql & " ON 発注分類制御_仕入先_複写元.企業CD = TMP_発注分類選択.企業CD "
    '    xSql = xSql & " AND 発注分類制御_仕入先_複写元.仕入先CD = TMP_発注分類選択.仕入先CD "
    'End If  
   
    xSql = xSql & " WHERE "
    xSql = xSql & " WM_発注分類複写.SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.作成日時 = ? "
        Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.複写対象フラグ = 1 "    
    xSql = xSql & " AND "
    xSql = xSql & " WM_発注分類複写.登録状況区分 = ? "
        Call xParameterList.AddNumeric(vTourokuFlg,1,0)	'登録状況区分…Numeric(1,0)
    
    
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afInsert_HBCtrl_Shiiresaki_CopyTouroku(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
        '[L_ﾛｸﾞ]の出力
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
        Set xParameterList = Nothing
        Exit Function
    End If
    
    '[L_ﾛｸﾞ]の出力
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
    
    Set xParameterList = Nothing
    
    afInsert_HBCtrl_Shiiresaki_CopyTouroku = True

End Function
%>

<%'M_店舗仕入先選択に存在しない仕入先のデータを削除%>
<%
Function afDelete_HBCtrl_Shiiresaki_NotExistInHBSelect()
'************************************************************************
'*  関数名　　: Function afDelete_HBCtrl_Shiiresaki_NotExistInHBSelect()
'*  機能概要　: M_店舗仕入先選択に存在しない仕入先のデータを削除
'*  引数　　　: 
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'*  更新履歴　: Rev 14.6.6  参照マスタを「M_店舗仕入先選択」へ変更 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afDelete_HBCtrl_Shiiresaki_NotExistInHBSelect = False

    Set xParameterList = New ParameterList
    
    xSql = "DELETE M_発注分類制御_仕入先"
    xSql = xSql & " FROM M_発注分類制御_仕入先 "
    xSql = xSql & " INNER JOIN "
    xSql = xSql & " WM_発注分類複写 "  
    xSql = xSql & " ON WM_発注分類複写.企業CD = M_発注分類制御_仕入先.企業CD "
    xSql = xSql & " AND WM_発注分類複写.Key区分 = M_発注分類制御_仕入先.Key区分 "
    xSql = xSql & " AND WM_発注分類複写.KeyCD = M_発注分類制御_仕入先.KeyCD "
    xSql = xSql & " AND WM_発注分類複写.発注分類CD = M_発注分類制御_仕入先.発注分類CD "
    xSql = xSql & " AND WM_発注分類複写.SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND WM_発注分類複写.作成日時 = ? "
        Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19)
    xSql = xSql & " AND WM_発注分類複写.複写対象ﾌﾗｸﾞ = 1 "
        
    xSql = xSql & " WHERE NOT EXISTS ( "
    xSql = xSql & " SELECT * "
    xSql = xSql & " FROM M_店舗仕入先選択  "    
    xSql = xSql & " WHERE M_店舗仕入先選択.店舗CD = M_発注分類制御_仕入先.KeyCD "
    xSql = xSql & " AND M_店舗仕入先選択.仕入先CD = M_発注分類制御_仕入先.仕入先CD "
    xSql = xSql & " AND M_店舗仕入先選択.店舗CD = M_発注分類制御_仕入先.Key区分 "    
    xSql = xSql & " )"
    
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afDelete_HBCtrl_Shiiresaki_NotExistInHBSelect(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
        '[L_ﾛｸﾞ]の出力
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
        Set xParameterList = Nothing
        Exit Function
    End If
    
    '[L_ﾛｸﾞ]の出力
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
    
    Set xParameterList = Nothing
    
    afDelete_HBCtrl_Shiiresaki_NotExistInHBSelect = True
End Function
%>

<%'M_発注分類制御_店舗の更新%>
<%
Function afUpdate_HBCtrl_Tenpo_CopyTouroku(ByVal vFlg)
'************************************************************************
'*  関数名　　: Function afUpdate_HBCtrl_Tenpo_CopyTouroku()
'*  機能概要　: M_発注分類制御_店舗の更新
'*  引数　　　: 0:新規登録 1:更新
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'*            : Rev 14.6.6  発注分類制御区分の制限を削除 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xIdx
    
    afUpdate_HBCtrl_Tenpo_CopyTouroku = False
    
    '--更新の場合
    If vFlg = P_CON_COPYTOUROKU_KOUSHIN Then
        
        For xIdx = 0 To UBound(aparrMeisaiData,2)
       
           Set xParameterList = New ParameterList
           
           xSql = " DELETE FROM M_発注分類制御_店舗 "
           xSql = xSql & " WHERE "
           xSql = xSql & "M_発注分類制御_店舗.企業CD = ? "
                Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
           xSql = xSql & " AND "
           xSql = xSql &  "M_発注分類制御_店舗.店舗CD = ? "
               Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	'KeyCD…Numeric(4,0)    
           xSql = xSql & " AND "
           xSql = xSql & "M_発注分類制御_店舗.発注分類CD = ? "
               Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4,0)   
               
           If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdate_HBCtrl_Tenpo_CopyTouroku(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	           '[L_ﾛｸﾞ]の出力
	           Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
	           apintCopyTouroku = P_CON_COPY_PROC_ERROR
	           Exit Function
	       End If
           
           '[L_ﾛｸﾞ]の出力
           Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
           
           Set xParameterList = Nothing
           
        Next   
    
    End If

    
    '複写元の発注分類制御区分が「追加・削除可」でなければデータを登録
    'If xSourceOBTenpoFlg <> P_CON_OB_TENPO_ADD_DELETE Then
       
        Set xParameterList = New ParameterList
       
        xSql = " INSERT INTO M_発注分類制御_店舗 ("
        xSql = xSql & " 企業CD "
        xSql = xSql & ",店舗CD "
        xSql = xSql & ",発注分類CD "
        xSql = xSql & ",OB制御区分 "
        xSql = xSql & ",ﾕｰｻﾞID "
        xSql = xSql & ",更新日付 ) "
        xSql = xSql & " SELECT "
        xSql = xSql & " WM_発注分類複写.企業CD "
        xSql = xSql & ",WM_発注分類複写.KeyCD "
        xSql = xSql & ",WM_発注分類複写.発注分類CD "
        xSql = xSql & ",? AS OB制御区分 "
            Call xParameterList.AddNumeric(xSourceOBTenpoFlg,1,0)	'OB制御区分…Numeric(1,0)
        xSql = xSql & ",? AS ﾕｰｻﾞID "
            Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
        xSql = xSql & ",? AS 更新日付 "
            Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
        xSql = xSql & " FROM WM_発注分類複写 "
        xSql = xSql & " WHERE "
        xSql = xSql & " WM_発注分類複写.SESSIONID = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類複写.作成日時 = ? "
            Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19)
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類複写.企業CD = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類複写.複写対象フラグ = 1 "
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類複写.登録状況区分 = ? "
            Call xParameterList.AddNumeric(vFlg,1,0)	'登録状況区分…Numeric(1,0)   
       
       
        If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdate_HBCtrlTenpo_CopyTouroku(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
            '[L_ﾛｸﾞ]の出力
            Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
            apintCopyTouroku = P_CON_COPY_PROC_ERROR
            Exit Function
        End If
        
        '[L_ﾛｸﾞ]の出力
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
        
        Set xParameterList = Nothing
    
    'End If       
       
    afUpdate_HBCtrl_Tenpo_CopyTouroku = True
    
End Function
%>

<%'M_発注分類選択の更新%>
<%
Function afUpdate_HB_Select(ByVal vFlg)
'************************************************************************
'*  関数名　　: Function afUpdate_HB_Select()
'*  機能概要　: M_発注分類選択の更新
'*  引数　　　: 0:新規登録 1:更新
'*  戻り値    : True:成功 False:失敗
'*  備考　　　: DELETE INSERT
'*  更新履歴　: Rev 14.6.6 新規作成 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xIdx
    
    Dim xTempExistFlg_Disp          '仕入設定一時データ有無フラグ    
	Dim xMaster     	            '参照マスタ	
	
	afUpdate_HB_Select = false
    
    'M_発注分類選択_一時保存のデータの有無の確認
    If Not afCheck_TempSaveData_CopyTouroku(P_CON_SETTEI_LAYER_DISP_SHIIRE,xTempExistFlg_Disp,apstrInitialTime) Then
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function
    End If
    
    If xTempExistFlg_Disp = 1 Then
        xMaster = "WM_発注分類選択_一時保存"
    Else
        xMaster = "M_発注分類選択"
    End If
    
    
    For xIdx = 0 To UBound(aparrMeisaiData,2)

       Set xParameterList = New ParameterList
       
       '更新の場合のみ元複写先のデータの削除処理
       If vFlg = P_CON_COPYTOUROKU_KOUSHIN Then
       
           xSql = " DELETE FROM M_発注分類選択 "
           xSql = xSql & " WHERE M_発注分類選択.企業CD = ? "                
           xSql = xSql & " AND M_発注分類選択.店舗CD = ? "               
           xSql = xSql & " AND M_発注分類選択.発注分類CD = ? "
           xSql = xSql & " AND M_発注分類選択.業店判断ﾌﾗｸﾞ = ? "
           Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	                            '企業CD…Numeric(8,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	    'KeyCD…Numeric(4,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4,0)   
           Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	                        '発注分類設定単位…Numeric(1,0)   
           xSql = xSql & "  AND NOT EXISTS( "
           xSql = xSql & "  SELECT * "
           xSql = xSql & "  FROM " & xMaster
           xSql = xSql & "  WHERE " & xMaster & ".企業CD = ? "
           xSql = xSql & "    AND " & xMaster & ".店舗CD = ? "
           xSql = xSql & "    AND " & xMaster & ".発注分類CD = ? "
           xSql = xSql & "    AND " & xMaster & ".業店判断ﾌﾗｸﾞ = ? "
           xSql = xSql & "    AND " & xMaster & ".企業CD = M_発注分類選択.企業CD "
           xSql = xSql & "    AND " & xMaster & ".仕入先CD = M_発注分類選択.仕入先CD "           
           Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	                '企業CD…Numeric(8,0)    
           Call xParameterList.AddNumeric(xintSourceColumnCD,4,0)	                'KeyCD…Numeric(4,0)    
           Call xParameterList.AddNumeric(xintSourceHBCode,4,0)	                    '発注分類CD…Numeric(4,0)   
           Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	            '発注分類設定単位…Numeric(1,0)           
           
           If xTempExistFlg_Disp = 1 Then
                xSql = xSql & " AND " & xMaster & ".表示ﾌﾗｸﾞ = 1"
                xSql = xSql & " AND " & xMaster & ".作成日時 = ?"        
                Call xParameterList.AddVarchar(apstrInitialTime,19)	                            '一時保存データ作成日付…Varchar(19) 
           End If
           
           xSql = xSql & " ) "

           If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdate_HB_Select(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
               '[L_ﾛｸﾞ]の出力
               Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
               apintCopyTouroku = P_CON_COPY_PROC_ERROR
               Exit Function
           End If
           
           '[L_ﾛｸﾞ]の出力
           Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
           
           Set xParameterList = Nothing       
       
           'データ登録
           Set xParameterList = New ParameterList

           xSql = " INSERT INTO M_発注分類選択 ("
           xSql = xSql & " 企業CD "
           xSql = xSql & ",店舗CD "
           xSql = xSql & ",仕入先CD "
           xSql = xSql & ",発注分類CD "
           xSql = xSql & ",業店判断ﾌﾗｸﾞ "
           xSql = xSql & ",ﾕｰｻﾞID "
           xSql = xSql & ",更新日付 ) "
           xSql = xSql & "     SELECT "
           xSql = xSql & "      複写元.企業CD "
           xSql = xSql & "     ,複写先.KeyCD "
           xSql = xSql & "     ,複写元.仕入先CD "
           xSql = xSql & "     ,複写先.発注分類CD "
           xSql = xSql & "     ,複写先.Key区分 "
           xSql = xSql & "     , ? AS ﾕｰｻﾞID "        
           xSql = xSql & "     , ? AS 更新日付 "
           Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
           Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)

           xSql = xSql & "     FROM  WM_発注分類複写 AS 複写先 "
           xSql = xSql & "     INNER JOIN " & xMaster & " as 複写元 "
           xSql = xSql & "         ON 複写先.企業CD = 複写元.企業CD "
           xSql = xSql & "         AND 複写先.複写対象フラグ = 1 "
           xSql = xSql & "         AND 複写先.SESSIONID = ? "
           xSql = xSql & "         AND 複写先.作成日時 = ? "
           xSql = xSql & "         AND 複写先.KeyCD = ? " 
           xSql = xSql & "         AND 複写先.発注分類CD = ? "
           xSql = xSql & "         AND 複写先.Key区分 = ? "             
            Call xParameterList.AddVarchar(apstrSessionID,20)	                                'SESSIONID…Varchar(20)        
            Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	                '作成日時…Varchar(19)              
            Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	    'KeyCD…Numeric(4,0)    
            Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4,0)   
            Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	                        '発注分類設定単位…Numeric(1,0)     
           
           If xTempExistFlg_Disp = 1 Then
                xSql = xSql & " AND 複写元.表示ﾌﾗｸﾞ = 1"
                xSql = xSql & " AND 複写元.作成日時 = ?"        
                Call xParameterList.AddVarchar(apstrInitialTime,19)	                            '一時保存データ作成日付…Varchar(19) 
           End If
        
           xSql = xSql & "      INNER JOIN M_店舗仕入先選択 "
           xSql = xSql & "       ON M_店舗仕入先選択.企業CD = 複写先.企業CD "
           xSql = xSql & "      AND M_店舗仕入先選択.仕入先CD = 複写元.仕入先CD "
           xSql = xSql & "      AND M_店舗仕入先選択.店舗CD = ? "
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	    'KeyCD…Numeric(4,0)     
           xSql = xSql & "     WHERE 複写先.SESSIONID = ? "        
           xSql = xSql & "      AND  複写先.作成日時 = ? "
           xSql = xSql & "      AND  複写元.企業CD = ? "
           xSql = xSql & "      AND  複写元.店舗CD = ? "
           xSql = xSql & "      AND  複写元.発注分類CD = ? "
           xSql = xSql & "      AND  複写元.業店判断ﾌﾗｸﾞ = ? "        
           Call xParameterList.AddVarchar(apstrSessionID,20)	                'SESSIONID…Varchar(20)
           Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19)   
           Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	            '企業CD…Numeric(8,0)
           Call xParameterList.AddNumeric(xintSourceColumnCD,4,0)	            '項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
           Call xParameterList.AddNumeric(xintSourceHBCode,4,0)	                '発注分類CD…Numeric(4,0)
           Call xParameterList.AddNumeric(xintSourceHBTanni,1,0)	            'Key区分（発注分類設定単位）…Numeric(1, 0)

           xSql = xSql & "      AND NOT EXISTS( "
           xSql = xSql & "      SELECT * "
           xSql = xSql & "      FROM M_発注分類選択 as xTo "
           xSql = xSql & "      WHERE xTo.企業CD = ? "
           xSql = xSql & "      AND xTo.店舗CD = ? " 
           xSql = xSql & "      AND xTo.発注分類CD = ? "
           xSql = xSql & "      AND xTo.業店判断ﾌﾗｸﾞ = ? "
           xSql = xSql & "      AND xTo.企業CD = 複写元.企業CD "
           xSql = xSql & "      AND xTo.仕入先CD = 複写元.仕入先CD "
           xSql = xSql & "      ) "

           Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	                            '企業CD…Numeric(8,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	    'KeyCD…Numeric(4,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4,0)   
           Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	                        '発注分類設定単位…Numeric(1,0)   
           
           If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdate_HB_Select(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
                '[L_ﾛｸﾞ]の出力
                Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
                apintCopyTouroku = P_CON_COPY_PROC_ERROR
                Exit Function
           End If

           '[L_ﾛｸﾞ]の出力
           Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
       
       Else
            'データ登録
           Set xParameterList = New ParameterList

           xSql = " INSERT INTO M_発注分類選択 ("
           xSql = xSql & " 企業CD "
           xSql = xSql & ",店舗CD "
           xSql = xSql & ",仕入先CD "
           xSql = xSql & ",発注分類CD "
           xSql = xSql & ",業店判断ﾌﾗｸﾞ "
           xSql = xSql & ",ﾕｰｻﾞID "
           xSql = xSql & ",更新日付 ) "
           xSql = xSql & "     SELECT "
           xSql = xSql & "      複写元.企業CD "
           xSql = xSql & "     ,複写先.KeyCD "
           xSql = xSql & "     ,複写元.仕入先CD "
           xSql = xSql & "     ,複写先.発注分類CD "
           xSql = xSql & "     ,複写先.Key区分 "
           xSql = xSql & "     , ? AS ﾕｰｻﾞID "        
           xSql = xSql & "     , ? AS 更新日付 "
           Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
           Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)

           xSql = xSql & "     FROM  WM_発注分類複写 AS 複写先 "
           xSql = xSql & "     INNER JOIN " & xMaster & " as 複写元 "
           xSql = xSql & "         ON 複写先.企業CD = 複写元.企業CD "
           xSql = xSql & "         AND 複写先.SESSIONID = ? "
           xSql = xSql & "         AND 複写先.作成日時 = ? "           
           xSql = xSql & "         AND 複写元.店舗CD = ? " 
           xSql = xSql & "         AND 複写元.発注分類CD = ? "
           xSql = xSql & "         AND 複写元.業店判断ﾌﾗｸﾞ = ? " 
            Call xParameterList.AddVarchar(apstrSessionID,20)	                'SESSIONID…Varchar(20)        
            Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	'作成日時…Varchar(19)                                        
           Call xParameterList.AddNumeric(xintSourceColumnCD,4,0)	            '項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
           Call xParameterList.AddNumeric(xintSourceHBCode,4,0)	                '発注分類CD…Numeric(4,0)
           Call xParameterList.AddNumeric(xintSourceHBTanni,1,0)	            'Key区分（発注分類設定単位）…Numeric(1, 0)

           If xTempExistFlg_Disp = 1 Then
                xSql = xSql & " AND 複写元.表示ﾌﾗｸﾞ = 1"
                xSql = xSql & " AND 複写元.作成日時 = ?"        
                Call xParameterList.AddVarchar(apstrInitialTime,19)	                            '一時保存データ作成日付…Varchar(19) 
           End If
                       
           xSql = xSql & "     WHERE 複写先.企業CD = ? "
           xSql = xSql & "      AND  複写先.KeyCD = ? "
           xSql = xSql & "      AND  複写先.発注分類CD = ? "
           xSql = xSql & "      AND  複写先.Key区分 = ? "
           Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	                            '企業CD…Numeric(8,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	    'KeyCD…Numeric(4,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4,0)   
           Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	                        '発注分類設定単位…Numeric(1,0)     
           
           If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdate_HB_Select(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
                '[L_ﾛｸﾞ]の出力
                Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
                apintCopyTouroku = P_CON_COPY_PROC_ERROR
                Exit Function
           End If

           '[L_ﾛｸﾞ]の出力
           Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
       
       End If
       
       Set xParameterList = Nothing

       Next
            
    afUpdate_HB_Select = True
    
End Function
%>

<%'M_部門発注分類選択の更新%>
<%
Function afUpdate_HB_Bumon_Select(ByVal vFlg)
'************************************************************************
'*  関数名　　: Function afUpdate_HB_Bumon_Select()
'*  機能概要　: M_部門発注分類選択
'*  引数　　　: 0:新規登録 1:更新
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 14.6.6 新規作成 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xIdx
    
    Dim xTempExistFlg_Disp    '部門設定一時データ有無フラグ
	Dim xMaster               '参照マスタ
	
    afUpdate_HB_Bumon_Select = False
    
    'M_発注分類選択_一時保存のデータの有無の確認
    If Not afCheck_TempSaveData_CopyTouroku(P_CON_SETTEI_LAYER_DISP_BUMON,xTempExistFlg_Disp,apstrInitialTime) Then
        apintCopyTouroku = P_CON_COPY_PROC_ERROR
        Exit Function
    End If
    
    If xTempExistFlg_Disp = 1 Then
        xMaster = "WM_部門発注分類選択_一時保存"
    Else
        xMaster = "M_部門発注分類選択"
    End If
    
    For xIdx = 0 To UBound(aparrMeisaiData,2)
        '更新の場合
        If vFlg = P_CON_COPYTOUROKU_KOUSHIN Then
           Set xParameterList = New ParameterList
           
           xSql = " DELETE FROM M_部門発注分類選択 "
           xSql = xSql & " WHERE Exists( SELECT * FROM M_部門発注分類選択 as a "
           xSql = xSql & " LEFT JOIN M_部門 AS M_部門_TO "
           xSql = xSql & "  ON M_部門_TO.企業CD = M_部門発注分類選択.企業CD "
           xSql = xSql & "  AND M_部門_TO.店舗CD = M_部門発注分類選択.店舗CD "
           xSql = xSql & "  AND M_部門_TO.部門CD = M_部門発注分類選択.部門CD "
           xSql = xSql & " WHERE M_部門発注分類選択.企業CD = ? "                
           xSql = xSql & " AND M_部門発注分類選択.店舗CD = ? "               
           xSql = xSql & " AND M_部門発注分類選択.発注分類CD = ? "
           xSql = xSql & " AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = ? "
           Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	                            '企業CD…Numeric(8,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	    'KeyCD…Numeric(4,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4,0)   
           Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	                        '発注分類設定単位…Numeric(1,0)   
           xSql = xSql & "  AND NOT EXISTS( "
	       xSql = xSql & "  SELECT * "
	       xSql = xSql & "  FROM " & xMaster
	       xSql = xSql & "  LEFT JOIN M_部門 AS M_部門_FROM "
		   xSql = xSql & "      ON M_部門_FROM.企業CD = " & xMaster & ".企業CD "
		   xSql = xSql & "      AND M_部門_FROM.店舗CD = " & xMaster & ".店舗CD "
		   xSql = xSql & "      AND M_部門_FROM.部門CD = " & xMaster & ".部門CD "
	       xSql = xSql & "  WHERE " & xMaster & ".企業CD = ? "
	       xSql = xSql & "    AND " & xMaster & ".店舗CD = ? "
	       xSql = xSql & "    AND " & xMaster & ".発注分類CD = ? "
	       xSql = xSql & "    AND " & xMaster & ".業店判断ﾌﾗｸﾞ = ? "
	       xSql = xSql & "    AND " & xMaster & ".企業CD = M_部門発注分類選択.企業CD "
	       xSql = xSql & "    AND " & xMaster & ".部門CD = M_部門発注分類選択.部門CD "
	       xSql = xSql & "    AND M_部門_TO.部門名称 = M_部門_FROM.部門名称 "
	       Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	                '企業CD…Numeric(8,0)    
           Call xParameterList.AddNumeric(xintSourceColumnCD,4,0)	                'KeyCD…Numeric(4,0)    
           Call xParameterList.AddNumeric(xintSourceHBCode,4,0)	                    '発注分類CD…Numeric(4,0)   
           Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	            '発注分類設定単位…Numeric(1,0)
           
	       If xTempExistFlg_Disp = 1 Then
                xSql = xSql & " AND " & xMaster & ".表示ﾌﾗｸﾞ = 1"
                xSql = xSql & " AND " & xMaster & ".作成日時 = ?"        
                Call xParameterList.AddVarchar(apstrInitialTime,19)	                            '一時保存データ作成日付…Varchar(19) 
           End If
           xSql = xSql & "  ) "
           xSql = xSql & " ) "
           
           If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdate_HB_Bumon_Select(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	           '[L_ﾛｸﾞ]の出力
	           Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
	           apintCopyTouroku = P_CON_COPY_PROC_ERROR
	           Exit Function
	       End If
           
           '[L_ﾛｸﾞ]の出力
           Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
           
           Set xParameterList = Nothing
           
           'データ登録
           Set xParameterList = New ParameterList
           
           xSql = " INSERT INTO M_部門発注分類選択 ("
           xSql = xSql & " 企業CD "
           xSql = xSql & ",店舗CD "
           xSql = xSql & ",部門CD "
           xSql = xSql & ",発注分類CD "
           xSql = xSql & ",業店判断ﾌﾗｸﾞ "
           xSql = xSql & ",ﾕｰｻﾞID "
           xSql = xSql & ",更新日付 ) "
           xSql = xSql & "     SELECT "
           xSql = xSql & "      複写元.企業CD "
           xSql = xSql & "     ,複写先.KeyCD "
           xSql = xSql & "     ,複写元.部門CD "
           xSql = xSql & "     ,複写先.発注分類CD "
           xSql = xSql & "     ,複写先.Key区分 "
           xSql = xSql & "     , ? AS ﾕｰｻﾞID "        
           xSql = xSql & "     , ? AS 更新日付 "
           Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
           Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
            
           xSql = xSql & "     FROM  WM_発注分類複写 AS 複写先 "
           xSql = xSql & "     INNER JOIN " & xMaster & " as 複写元 "
           xSql = xSql & "         ON 複写先.企業CD = 複写元.企業CD "
           xSql = xSql & "         AND 複写先.SESSIONID = ? "
           xSql = xSql & "         AND 複写先.作成日時 = ? " 
           xSql = xSql & "         AND 複写先.複写対象フラグ = 1 "
           xSql = xSql & "         AND 複写先.KeyCD = ? " 
           xSql = xSql & "         AND 複写先.発注分類CD = ? "
           xSql = xSql & "         AND 複写先.Key区分 = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	                                'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	                '作成日時…Varchar(19)
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	    'KeyCD…Numeric(4,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4,0)   
           Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	                        '発注分類設定単位…Numeric(1,0)            
           xSql = xSql & "      LEFT JOIN M_部門 AS 部門_TO "
	       xSql = xSql & "       ON 部門_TO.企業CD = 複写先.企業CD "
	       xSql = xSql & "      AND 部門_TO.部門CD = 複写元.部門CD "
	       xSql = xSql & "      AND 部門_TO.店舗CD = ? "
	       Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	    'KeyCD…Numeric(4,0)    
	        
           xSql = xSql & "     WHERE 複写先.SESSIONID = ? "        
           xSql = xSql & "      AND  複写先.作成日時 = ? "
           xSql = xSql & "      AND  複写元.企業CD = ? "
           xSql = xSql & "      AND  複写元.店舗CD = ? "
           xSql = xSql & "      AND  複写元.発注分類CD = ? "
           xSql = xSql & "      AND  複写元.業店判断ﾌﾗｸﾞ = ? "        
           Call xParameterList.AddVarchar(apstrSessionID,20)	                'SESSIONID…Varchar(20)
           Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	    '作成日時…Varchar(19)   
           Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	            '企業CD…Numeric(8,0)
           Call xParameterList.AddNumeric(xintSourceColumnCD,4,0)	            '項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
           Call xParameterList.AddNumeric(xintSourceHBCode,4,0)	                '発注分類CD…Numeric(4,0)
           Call xParameterList.AddNumeric(xintSourceHBTanni,1,0)	            'Key区分（発注分類設定単位）…Numeric(1, 0)
           
           If xTempExistFlg_Disp = 1 Then
                xSql = xSql & " AND 複写元.表示ﾌﾗｸﾞ = 1"
                xSql = xSql & " AND 複写元.作成日時 = ?"        
                Call xParameterList.AddVarchar(apstrInitialTime,19)	                            '一時保存データ作成日付…Varchar(19) 
           End If
        
           xSql = xSql & "      AND NOT EXISTS( "
           xSql = xSql & "      SELECT * "
           xSql = xSql & "      FROM M_部門発注分類選択 as xTo "
           xSql = xSql & "      WHERE xTo.企業CD = ? "
           xSql = xSql & "      AND xTo.店舗CD = ? " 
           xSql = xSql & "      AND xTo.発注分類CD = ? "
           xSql = xSql & "      AND xTo.業店判断ﾌﾗｸﾞ = ? "
           xSql = xSql & "      AND xTo.企業CD = 複写元.企業CD "
           xSql = xSql & "      AND xTo.部門CD = 複写元.部門CD "
           xSql = xSql & "      ) "           
           Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	                            '企業CD…Numeric(8,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	    'KeyCD…Numeric(4,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4,0)   
           Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	                        '発注分類設定単位…Numeric(1,0)  
           
            xSql = xSql & "      AND EXISTS( "
	        xSql = xSql & "      SELECT * FROM M_部門 "
	        xSql = xSql & "      WHERE M_部門.企業CD = 部門_TO.企業CD "
	        xSql = xSql & "      AND M_部門.店舗CD = ? "
	        xSql = xSql & "      AND M_部門.部門CD = 部門_TO.部門CD "
	        xSql = xSql & "      AND M_部門.部門名称 = 部門_TO.部門名称"
            xSql = xSql & "      ) "
            Call xParameterList.AddNumeric(xintSourceColumnCD,4,0)	            '項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
            
           xSql = xSql & "      AND 部門_TO.企業CD IS NOT NULL "
           
           If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdate_HB_Bumon_Select(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
                '[L_ﾛｸﾞ]の出力
                Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
                apintCopyTouroku = P_CON_COPY_PROC_ERROR
                Exit Function
           End If
            
           '[L_ﾛｸﾞ]の出力
           Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
            
           Set xParameterList = Nothing
    
        
        Else
            'データ登録
           Set xParameterList = New ParameterList

           xSql = " INSERT INTO M_部門発注分類選択 ("
           xSql = xSql & " 企業CD "
           xSql = xSql & ",店舗CD "
           xSql = xSql & ",部門CD "
           xSql = xSql & ",発注分類CD "
           xSql = xSql & ",業店判断ﾌﾗｸﾞ "
           xSql = xSql & ",ﾕｰｻﾞID "
           xSql = xSql & ",更新日付 ) "
           xSql = xSql & "     SELECT "
           xSql = xSql & "      複写元.企業CD "
           xSql = xSql & "     ,複写先.KeyCD "
           xSql = xSql & "     ,複写元.部門CD "
           xSql = xSql & "     ,複写先.発注分類CD "
           xSql = xSql & "     ,複写先.Key区分 "
           xSql = xSql & "     , ? AS ﾕｰｻﾞID "        
           xSql = xSql & "     , ? AS 更新日付 "
           Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
           Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)

           xSql = xSql & "     FROM  WM_発注分類複写 AS 複写先 "
           xSql = xSql & "     INNER JOIN " & xMaster & " as 複写元 "
           xSql = xSql & "         ON 複写先.企業CD = 複写元.企業CD "
           xSql = xSql & "         AND 複写先.SESSIONID = ? "
           xSql = xSql & "         AND 複写先.作成日時 = ? "           
           xSql = xSql & "         AND 複写元.店舗CD = ? " 
           xSql = xSql & "         AND 複写元.発注分類CD = ? "
           xSql = xSql & "         AND 複写元.業店判断ﾌﾗｸﾞ = ? "                           
           Call xParameterList.AddVarchar(apstrSessionID,20)	                'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime_CopyTouroku,19)	'作成日時…Varchar(19)
           Call xParameterList.AddNumeric(xintSourceColumnCD,4,0)	            '項目CD（業態CD or 店舗CD ）…Numeric(4, 0)
           Call xParameterList.AddNumeric(xintSourceHBCode,4,0)	                '発注分類CD…Numeric(4,0)
           Call xParameterList.AddNumeric(xintSourceHBTanni,1,0)	            'Key区分（発注分類設定単位）…Numeric(1, 0)

           If xTempExistFlg_Disp = 1 Then
                xSql = xSql & " AND 複写元.表示ﾌﾗｸﾞ = 1"
                xSql = xSql & " AND 複写元.作成日時 = ?"        
                Call xParameterList.AddVarchar(apstrInitialTime,19)	                            '一時保存データ作成日付…Varchar(19) 
           End If
                       
           xSql = xSql & "     WHERE 複写先.企業CD = ? "
           xSql = xSql & "      AND  複写先.KeyCD = ? "
           xSql = xSql & "      AND  複写先.発注分類CD = ? "
           xSql = xSql & "      AND  複写先.Key区分 = ? "
           Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	                            '企業CD…Numeric(8,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx),4,0)	    'KeyCD…Numeric(4,0)    
           Call xParameterList.AddNumeric(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4,0)   
           Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	                        '発注分類設定単位…Numeric(1,0)     
           
           If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdate_HB_Select(touroku_copy_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
                '[L_ﾛｸﾞ]の出力
                Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
                apintCopyTouroku = P_CON_COPY_PROC_ERROR
                Exit Function
           End If

           '[L_ﾛｸﾞ]の出力
           Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
        
        End If
    
    Next
    
    afUpdate_HB_Bumon_Select = True
    
End Function
%>

<%'明細HTML作成(検索条件表示部)%>
<%
Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名　　: Sub asCreateHtml_Kensaku() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'************************************************************************
    
    Dim xPage       		'現在ページ
    Dim xPageMax    		'総ページ数
    Dim xVisibleBtnPrev     '前ページボタン・表示ﾌﾗｸﾞ
    Dim xVisibleBtnNext     '次ページボタン・表示ﾌﾗｸﾞ
   
    
    '◆ページ遷移ボタンの設定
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

<br />
<table class="tbl_radius tbl_shadow tbl_border" style="width:300px;">
<tr>
    <td class = "cell_header2 cell_center">◆複写先</td>
</tr>
</table>

<br />
    <div id="divMeisaiPageButtons">
	<table>
	<tr>
	    <td width="100px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgCopyTouroku_SelectAll" class="img_button"  alt="全選択" />
		</td>
		<td width="100px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgCopyTouroku_SelectAll_Cancel" class="img_button"  alt="全選択解除"/>
		</td>
	    <td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asPageMove_CopyTourokuMeisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove_CopyTourokuMeisai(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selMeisai_Page" class="selNum4"  style="vertical-align:middle;">
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = apMeisaiListCnt %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageMove_CopyTourokuMeisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove_CopyTourokuMeisai(this);" />
		</td>
		<td width="250px" class="cell_right">
			表示件数
			<select id="selMeisai_MaxCount" class="selNum3" >
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<%= aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<!--ページ遷移用hidden項目-->
	<input type="hidden" id="hidMeisai_RcdNumber" name="hidMeisai_RcdNumber" value = "<%=xlngRcdNum %>" >
	<input type="hidden" id="hidMeisai_MaxCount" name="hidMeisai_MaxCount" value = "<%=xintMaxCount %>" >	
	<input type="hidden" id="hidMeisai_PageMax" name="hidMeisai_PageMax" value = "<%=xPageMax %>">
	<input type="hidden" id="hidMeisai_SelectedPage" name="hidMeisai_SelectedPage" value = "<%=xPage %>">
	<input type="hidden" id="hidMeisai_WkCreateTime" name="hidMeisai_WkCreateTime" value = "<%=apstrWkCreateTime_CopyTouroku %>">
	<input type="hidden" id="hidCopyMeisaiCnt" name="hidCopyMeisaiCnt" value = "<%=UBound(aparrMeisaiData,2) %>">
	</div>

<%
End Sub
%>

<%'明細表示画面のHTMLを出力する%>
<%
Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai() 
'*  機能概要    : 明細表示画面のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xIdx
    Dim xColCnt         '列幅
    Dim xColumnCDLbl    'KeyCD（表示用）
    Dim xColumnNMLbl    'Key名称（表示用）
    Dim xHBCodeVal      '発注分類CD（新規・テキストボックス用）
    Dim xHBNameVal      '発注分類名称（新規・テキストボックス用）
    Dim xStartDayLbl    '開始日（表示用）
    Dim xEndDayLbl      '終了日（表示用）
    Dim xClass          'セルの背景色（更新・表示用）
    Dim xHacchuLbl      '使用業務区分・発注（更新・表示用）
    Dim xZaikoLbl       '使用業務区分・在庫（更新・表示用）
    Dim xChkHacchuVal   '使用業務区分・発注（新規・チェックボックス用）
    Dim xChkZaikoVal    '使用業務区分・在庫（新規・チェックボックス用）
    Dim xColCount       '表示制御設定のセルサイズ
    
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xColumnCDLbl = "業態コード"
        xColumnNMLbl = "業態名称"
    Else
        xColumnCDLbl = "店舗コード"
        xColumnNMLbl = "店舗名称"
    End If     
%>

<!-- 明細部作成 -->
<div id="divMeisai_Meisai" style="height:auto;"> 
<table class="tbl_radius tbl_shadow tbl_border" style="width:1450px;" name = "table_Main">
    <colgroup>
        <col width="50px">
        <col width="80px">
	    <col width="200px">
        <col width="100px">
	    <col width="200px">
	    <col width="120px">
	    <col width="120px">
	    <col width="50px">
	    <col width="50px">
	    
	    <%'--Rev 14/6/6------------------------------------------ %>    
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 の場合表示 %>
        <% If apintHBDispFlg_Shiiresaki = 1 Then %>
            <col width="120px">
        <% End If %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 の場合表示 %>
        <% If apintHBDispFlg_Bumon = 1 Then %>
            <col width="120px">
        <% End If %>
        <%'----------------------------------------------------- %>
        
	    <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then %>
	        <col width="230px">
	    <%Else %>
	        <col width="115px">
	        <col width="115px">
	    <%End If %>
    </colgroup>

    <tr>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">複写<br>対象</td>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center"><%=xColumnCDLbl %></td>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center"><%=xColumnNMLbl%></td>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">発注分類コード</td>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">発注分類名称</td>
        <td colspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">使用期間</td>       
        <td colspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">使用業務区分</td>
        <% xColCount = 0
	    'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 の場合
	    If apintHBDispFlg_Shiiresaki = 1 Then xColCount = xColCount +1
	    
	    'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 の場合
	    If apintHBDispFlg_Bumon = 1 Then xColCount = xColCount +1
	    %>	
        
        <%'--Rev 14/6/6------------------------------------------ %>       
        <% If apintHBDispFlg_Shiiresaki = 1 OR apintHBDispFlg_Bumon = 1 Then %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 または M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1の場合表示 %>
            <td colspan= "<%=xColCount %>" class="cell_header cell_field_orange cell_whitecharacter cell_center">表示制御設定</td>
        <% End If %>
        <%'----------------------------------------------------- %>
        
        <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">オーダーブックメンテナンス権限設定</td>
        <%Else %>
            <td colspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">オーダーブックメンテナンス権限設定</td>
        <%End If %>
    </tr>
    <tr>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">開始日</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">終了日</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">発注</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">在庫</td>
        
        <%'--Rev 14/6/6------------------------------------------ %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 の場合表示 %>
        <% If apintHBDispFlg_Shiiresaki = 1 Then %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>
                仕入先別設定
            </td>
        <% End If %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 の場合表示 %>
        <% If apintHBDispFlg_Bumon = 1 Then %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>
                部門別設定
            </td>
        <% End If %>
        <%'----------------------------------------------------- %>
        
        <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">仕入先設定</td>
        <%Else %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">仕入先設定</td>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">店舗設定</td>
        <%End If %>
    </tr>
    <%For xIdx = 0 To UBound(aparrMeisaiData,2)
        
        '◆発注分類CD表示設定（新規登録用）
        If CInt(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx)) = 0 Then
            xHBCodeVal = ""
        Else
            xHBCodeVal = (aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx))
        End If
        
        '◆発注分類名称表示設定（新規登録用）
         xHBNameVal = (aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_NM,xIdx))
        
        
        '◆使用開始日・終了日表示設定
        '--使用開始日
        If aparrMeisaiData(P_CON_COL_START_DAY,xIdx) = "0000/00/00" Then
            xStartDayLbl = ""
        Else
            xStartDayLbl = Left(aparrMeisaiData(P_CON_COL_START_DAY,xIdx),4) & "年" & Mid(aparrMeisaiData(P_CON_COL_START_DAY,xIdx),6,2) & "月" & Right(aparrMeisaiData(P_CON_COL_START_DAY,xIdx),2) & "日"
        End If
        '--使用終了日
        If aparrMeisaiData(P_CON_COL_END_DAY,xIdx) = "9999/99/99" Then
            xEndDayLbl = ""
        Else
            xEndDayLbl = Left(aparrMeisaiData(P_CON_COL_END_DAY,xIdx),4) & "年" & Mid(aparrMeisaiData(P_CON_COL_END_DAY,xIdx),6,2) & "月" & Right(aparrMeisaiData(P_CON_COL_END_DAY,xIdx),2) & "日"
        End If
        
        '◆使用業務区分表示設定
        
        Select Case CInt(aparrMeisaiData(P_CON_COL_USE_KUBUN,xIdx))
        Case  P_CON_GYOMU_ZAIKO_HACCHU
            xHacchuLbl    = "○"
            xZaikoLbl     = "○"    
            xChkHacchuVal = 1
            xChkZaikoVal  = 1
        Case P_CON_GYOMU_HACCHU_ONLY
            xHacchuLbl    = "○"
            xZaikoLbl     = ""    
            xChkHacchuVal = 1
            xChkZaikoVal  = 0
        Case P_CON_GYOMU_ZAIKO_ONLY
            xHacchuLbl    = ""
            xZaikoLbl     = "○"    
            xChkHacchuVal = 0
            xChkZaikoVal  = 1
        End Select
            
%>
    <!--明細-->
    <tr>
        <!--複写対象-->
        <td class = "cell_field cell_center">
            <input type="checkbox"  id="idchkCopyTarget_Flg<%=xIdx %>"  class = "InputCheckbox" value="1" <% = cfCompareToChecked(aparrMeisaiData(P_CON_COL_COPY_TARGET_FLG,xIdx), "True") %>>
        </td>
        <!--KeyCD-->
        <td class = "cell_field cell_right">
            <%=CInt(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx)) %>
        </td>
        <!--Key名称-->
        <td class = "cell_field cell_left">
            <%=(aparrMeisaiData(P_CON_COL_XCOLUMN_NM,xIdx)) %>
        </td>
        <!--発注分類コード-->
        <td class = "cell_field cell_right">
            <%If CInt(aparrMeisaiData(P_CON_COL_TOUROKU_JOUKYOU_KBN,xIdx)) = P_CON_COPYTOUROKU_SHINKI Then  '--新規登録の場合%>
                <input type="text" name="txtHacchuBunruiCD_CopyTouroku" id="idtxtHacchuBunruiCD_CopyTouroku<%=xIdx %>" class="TourokuForm txtNum4 right" style="text-align: right;" maxlength="4" value="<%=xHBCodeVal %>">
            <%Else      '--既存の発注分類に上書きする場合%>    
                <%=CInt(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx)) %>
            <%End If %>
        </td>  
        <!--発注分類名称-->
        <%If xHBNameCopyFlg = 1 And aparrMeisaiData(P_CON_COL_HBNAME_CHG_FLG,xIdx) = True Then 
            xClass = "cell_ChangeColumn"
          Else
            xClass = "cell_field"
          End If%>
        <td class = " <%=xClass %> cell_left">
            <%If CInt(aparrMeisaiData(P_CON_COL_TOUROKU_JOUKYOU_KBN,xIdx)) = P_CON_COPYTOUROKU_SHINKI Then  '--新規登録の場合%>
                <input type="text" name="txtHacchuBunruiNM_CopyTouroku" id="idtxtHacchuBunruiNM_CopyTouroku<%=xIdx %>" class="TourokuForm left"  style="width: 200px;" maxlength="20" value = "<%=xHBNameVal %>">
            <%Else      '--既存の発注分類に上書きする場合%>
                <%=(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_NM,xIdx)) %>
            <%End If %>
        </td>
        <!--使用開始日-->
        <%If xShiyouKikanCopyFlg = 1 And aparrMeisaiData(P_CON_COL_STARTDAY_CHG_FLG,xIdx) = True Then 
            xClass = "cell_ChangeColumn"
          Else
            xClass = "cell_field"
          End If%>
        <td class = " <%=xClass %> cell_center">
            <%=xStartDayLbl %>
        </td>
        <!--使用終了日-->
        <%If xShiyouKikanCopyFlg = 1 And aparrMeisaiData(P_CON_COL_ENDDAY_CHG_FLG,xIdx) = True Then 
            xClass = "cell_ChangeColumn"
          Else
            xClass = "cell_field"
          End If%>
        <td class = " <%=xClass %> cell_center">
            <%=xEndDayLbl %>
        </td>
        <!--仕様業務区分・発注-->
        <%If xShiyouGyomuKbnCopyFlg = 1 And aparrMeisaiData(P_CON_COL_USEKBN_HACCHU_CHG_FLG,xIdx) = True Then 
            xClass = "cell_ChangeColumn"
        Else
            xClass = "cell_field"
        End If%>
        <td class = " <%=xClass %> cell_center">
            <%If CInt(aparrMeisaiData(P_CON_COL_TOUROKU_JOUKYOU_KBN,xIdx)) = P_CON_COPYTOUROKU_SHINKI Then  '--新規登録の場合%>
                <input type="checkbox" name="chkUse_Hacchu_CopyTouroku" class="TourokuForm" id="idchkUseKubun_Hachu_CopyTouroku<%=xIdx %>" value="1" <% = cfCompareToChecked(xChkHacchuVal, 1) %>>
            <%Else      '--既存の発注分類に上書きする場合%>
                <%=xHacchuLbl %>
            <%End If %>
        </td>
        <!--仕様業務区分・在庫-->
        <%If xShiyouGyomuKbnCopyFlg = 1 And aparrMeisaiData(P_CON_COL_USEKBN_ZAIKO_CHG_FLG,xIdx) = True Then 
            xClass = "cell_ChangeColumn"
        Else
            xClass = "cell_field"
        End If%>
        <td class = " <%=xClass %> cell_center">
            <%If CInt(aparrMeisaiData(P_CON_COL_TOUROKU_JOUKYOU_KBN,xIdx)) = P_CON_COPYTOUROKU_SHINKI Then  '--新規登録の場合%>
                <input type="checkbox" name="chkUse_Zaiko_CopyTouroku" class="TourokuForm" id="idchkUseKubun_Zaiko_CopyTouroku<%=xIdx %>" value="1" <% = cfCompareToChecked(xChkZaikoVal, 1) %>>   
            <%Else      '--既存の発注分類に上書きする場合%>
                <%=xZaikoLbl %>
            <%End If%>
        </td>
        
        <%'--Rev 14/6/6------------------------------------------ %>        
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 の場合表示 %>
        <% If apintHBDispFlg_Shiiresaki = 1 Then %>
            <% If aparrMeisaiData(P_CON_COL_HB_SELECT_FLG,xIdx) = True AND xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND xintSourceHBTanni = P_CON_HB_TANNI_TENPO  Then 
                xClass = "cell_ChangeColumn"
            Else
                xClass = "cell_field"
            End If%>
            <td class = " <%=xClass %> cell_center">
                <% If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND xintSourceHBTanni = P_CON_HB_TANNI_TENPO  Then %>
                    <a  href="javascript:asOpenBefore(<%=CInt(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx))%>,<%=CInt(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx))%>,0);">
                    <% =aparrMeisaiData(P_CON_COL_HB_SELECT,xIdx) %>
                    </a>
                <% End If %>
            </td>
        <% End If %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 の場合表示 %>
        <% If apintHBDispFlg_Bumon = 1 Then %>
            <%If xShiyouGyomuKbnCopyFlg = 1 And aparrMeisaiData(P_CON_COL_HB_SELECT_BUMON_FLG,xIdx) = True AND xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND xintSourceHBTanni = P_CON_HB_TANNI_TENPO  Then 
                xClass = "cell_ChangeColumn"
            Else
                xClass = "cell_field"
            End If%>
            <td class = " <%=xClass %> cell_center">
                <% If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND xintSourceHBTanni = P_CON_HB_TANNI_TENPO  Then %>
                    <a  href="javascript:asOpenBefore(<%=CInt(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx))%>,<%=CInt(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx))%>,1);">
                    <% =aparrMeisaiData(P_CON_COL_HB_SELECT_BUMON,xIdx) %>
                    </a>
                <% End If %>
            </td>        
        <% End If %>
        <%'----------------------------------------------------- %>
        
        <!--OBメンテナンス権限設定・仕入先-->
        <%
        If xOBCtrlShiireCopyFlg = 1 And aparrMeisaiData(P_CON_COL_HBCTRL_SHIIRE_CHG_FLG,xIdx) = True Then 
            xClass = "cell_ChangeColumn"
          Else
            xClass = "cell_field"
          End If%>
        <td class = " <%=xClass %> cell_center">
            <% If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND xintSourceHBTanni = P_CON_HB_TANNI_TENPO  Then %>
                <a  href="javascript:asOpenPopupSetteiLayer_CopyTouroku(0,0,15,<%=P_CON_COPY_LAYER_COMPARE_DATA%>,<%=CInt(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx))%>,<%=CInt(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx))%>);">
                <% =aparrMeisaiData(P_CON_COL_HBCTRL_SHIIRE_FLG,xIdx) %>
                </a>
            <% End If %>
        </td>
        <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then %>
            <!--OBメンテナンス権限設定・店舗-->
            <%If CInt(aparrMeisaiData(P_CON_COL_TOUROKU_JOUKYOU_KBN,xIdx)) = P_CON_COPYTOUROKU_SHINKI Then %>
                <td class = " cell_field cell_center">
                </td>
            <%ElseIf CInt(aparrMeisaiData(P_CON_COL_HBCTRL_TENPO_OB,xIdx)) = P_CON_OB_TENPO_UNAVAILABLE Then %>    
                <%If xOBCtrlTenpoCopyFlg = 1 And aparrMeisaiData(P_CON_COL_HBCTRL_TENPO_CHG_FLG,xIdx) = True Then 
                    xClass = "cell_ChangeColumn"
                  Else
                    xClass = "cell_field"
                  End If%>
                <td class = " <%=xClass %> cell_center">
                    全て不可
                </td>
            <%Else %>
                <%Select Case CInt(aparrMeisaiData(P_CON_COL_HBCTRL_TENPO_OB,xIdx)) 
                  Case P_CON_OB_TENPO_ADD_DELETE%>
                    <%If xOBCtrlTenpoCopyFlg = 1 And aparrMeisaiData(P_CON_COL_HBCTRL_TENPO_CHG_FLG,xIdx) = True Then 
                        xClass = "cell_ChangeColumn"
                      Else
                        xClass = "cell_field"
                      End If%>
                    <td class = " <%=xClass %> cell_center">
                        追加・削除可
                    </td>
                <%Case P_CON_OB_TENPO_DELETE_ONLY%>
                    <%If xOBCtrlTenpoCopyFlg = 1 And aparrMeisaiData(P_CON_COL_HBCTRL_TENPO_CHG_FLG,xIdx) = True Then 
                        xClass = "cell_ChangeColumn"
                      Else
                        xClass = "cell_field"
                      End If%>
                    <td class = " <%=xClass %> cell_center">
                        削除のみ可
                    </td>
                <%End Select%>
            <%End If %>
        <%End If %>
    </tr>
    <!--ページ遷移用hidden項目-->
    <input type="hidden" id="hidTourokuJoukyou<%=xIdx %>"  value="<%= CInt(aparrMeisaiData(P_CON_COL_TOUROKU_JOUKYOU_KBN,xIdx)) %>">
    <input type="hidden" id="hidChangeFlg<%=xIdx %>" class = "ChangeFlg"  value="0">
    <%Next %>
</table>
<input type="hidden" id="hidHacchuBunruiTanni"     name="hidHacchuBunruiTanni"     value="<%= xintHacchuBunruiTanni %>">

</div>

<%End Sub 
%>

<%'確認ボタン押下後の画面のHTMLを出力する%>
<%
Sub asCreateHtml_Kakunin()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kakunin() 
'*  機能概要    : 確認ボタン押下後の画面のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xIdx
    Dim xColCnt         '列幅
    Dim xColumnCDLbl    'KeyCD（表示用）
    Dim xColumnNMLbl    'Key名称（表示用）
    Dim xStartDayLbl    '開始日（表示用）
    Dim xEndDayLbl      '終了日（表示用）
    Dim xClass          'セルの背景色（更新・表示用）
    Dim xHacchuLbl      '使用業務区分・発注（更新・表示用）
    Dim xZaikoLbl       '使用業務区分・在庫（更新・表示用）
    
    
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xColumnCDLbl = "業態コード"
        xColumnNMLbl = "業態名称"
    Else
        xColumnCDLbl = "店舗コード"
        xColumnNMLbl = "店舗名称"
    End If
%>
<br />
<table class="tbl_radius tbl_shadow tbl_border" style="width:300px;">
<tr>
    <td class = "cell_header2 cell_center">◆複写先</td>
</tr>
</table>

<br />
<!-- 明細部作成 -->
<div id="divKakunin_Meisai" style="height:auto;"> 
<table class="tbl_radius tbl_shadow tbl_border" style="width:1350px;" name = "table_Main">
    <colgroup>
        <col width="80px">
	    <col width="200px">
        <col width="100px">
	    <col width="200px">
	    <col width="120px">
	    <col width="120px">
	    <col width="50px">
	    <col width="50px">
	    
	    <%'--Rev 14/6/6------------------------------------------ %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 の場合表示 %>
        <% If apintHBDispFlg_Shiiresaki = 1 Then %>
            <col width="100px">
        <% End If %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 の場合表示 %>
        <% If apintHBDispFlg_Bumon = 1 Then %>
            <col width="100px">
        <% End If %>
        <%'----------------------------------------------------- %>
        
	    <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then %>
	        <col width="230px">
	    <%Else %>
	        <col width="115px">
	        <col width="115px">
	    <%End If %>
    </colgroup>

    <tr>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center"><%=xColumnCDLbl %></td>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center"><%=xColumnNMLbl%></td>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">発注分類コード</td>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">発注分類名称</td>
        <td colspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">使用期間</td>
        <td colspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">使用業務区分</td>
        
        <%'--Rev 14/6/6------------------------------------------ %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 かつ M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1の場合表示 %>
        <% If apintHBDispFlg_Shiiresaki = 1 AND apintHBDispFlg_Bumon = 1 Then %>
            <td colspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">表示制御設定</td>
        <% ElseIf apintHBDispFlg_Shiiresaki = 1 OR apintHBDispFlg_Bumon = 1 Then %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 または M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1の場合表示 %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">表示制御設定</td>
        <% End If %>
        <%'----------------------------------------------------- %>
        
        <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">オーダーブックメンテナンス権限設定</td>
        <%Else %>
            <td colspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">オーダーブックメンテナンス権限設定</td>
        <%End If %>
    </tr>
    <tr>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">開始日</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">終了日</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">発注</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">在庫</td>
        
        <%'--Rev 14/6/6------------------------------------------ %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 の場合表示 %>
        <% If apintHBDispFlg_Shiiresaki = 1 Then %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>
                仕入先別設定
            </td>
        <% End If %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 の場合表示 %>
        <% If apintHBDispFlg_Bumon = 1 Then %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>
                部門別設定
            </td>
        <% End If %>
        <%'----------------------------------------------------- %>
        
        <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">仕入先設定</td>
        <%Else %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">仕入先設定</td>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">店舗設定</td>
        <%End If %>
    </tr>
    <%For xIdx = 0 To UBound(aparrMeisaiData,2)
        
        
        
        '◆使用開始日・終了日表示設定
        '--使用開始日
        If aparrMeisaiData(P_CON_COL_START_DAY,xIdx) = "0000/00/00" Then
            xStartDayLbl = ""
        Else
            xStartDayLbl = Left(aparrMeisaiData(P_CON_COL_START_DAY,xIdx),4) & "年" & Mid(aparrMeisaiData(P_CON_COL_START_DAY,xIdx),6,2) & "月" & Right(aparrMeisaiData(P_CON_COL_START_DAY,xIdx),2) & "日"
        End If
        '--使用終了日
        If aparrMeisaiData(P_CON_COL_END_DAY,xIdx) = "9999/99/99" Then
            xEndDayLbl = ""
        Else
            xEndDayLbl = Left(aparrMeisaiData(P_CON_COL_END_DAY,xIdx),4) & "年" & Mid(aparrMeisaiData(P_CON_COL_END_DAY,xIdx),6,2) & "月" & Right(aparrMeisaiData(P_CON_COL_END_DAY,xIdx),2) & "日"
        End If
        
        Select Case CInt(aparrMeisaiData(P_CON_COL_USE_KUBUN,xIdx))
        Case  P_CON_GYOMU_ZAIKO_HACCHU
            xHacchuLbl    = "○"
            xZaikoLbl     = "○"    
        Case P_CON_GYOMU_HACCHU_ONLY
            xHacchuLbl    = "○"
            xZaikoLbl     = ""    
        Case P_CON_GYOMU_ZAIKO_ONLY
            xHacchuLbl    = ""
            xZaikoLbl     = "○"    
        End Select
        
%>
    <!--明細-->
    <tr>
        <!--KeyCD-->
        <td class = "cell_field cell_right">
            <%=CInt(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx)) %>
        </td>
        <!--Key名称-->
        <td class = "cell_field cell_left">
            <%=(aparrMeisaiData(P_CON_COL_XCOLUMN_NM,xIdx)) %>
        </td>
        <!--発注分類コード-->
        <td class = "cell_field cell_right">
            <%=CInt(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx)) %>
        </td>
        <!--発注分類名称-->
        <%If xHBNameCopyFlg = 1 And aparrMeisaiData(P_CON_COL_HBNAME_CHG_FLG,xIdx) = True Then 
            xClass = "cell_ChangeColumn"
          Else
            xClass = "cell_field"
          End If%>
        <td class = " <%=xClass %> cell_left">
            <%=(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_NM,xIdx)) %>
        </td>
        <!--使用開始日-->
        <%If xShiyouKikanCopyFlg = 1 And aparrMeisaiData(P_CON_COL_STARTDAY_CHG_FLG,xIdx) = True Then 
            xClass = "cell_ChangeColumn"
          Else
            xClass = "cell_field"
          End If%>
        <td class = " <%=xClass %> cell_center">
            <%=xStartDayLbl %>
        </td>
        <!--使用終了日-->
        <%If xShiyouKikanCopyFlg = 1 And aparrMeisaiData(P_CON_COL_ENDDAY_CHG_FLG,xIdx) = True Then 
            xClass = "cell_ChangeColumn"
          Else
            xClass = "cell_field"
          End If%>
        <td class = " <%=xClass %> cell_center">
            <%=xEndDayLbl %>
        </td>
        <!--仕様業務区分・発注-->
        <%If xShiyouGyomuKbnCopyFlg = 1 And aparrMeisaiData(P_CON_COL_USEKBN_HACCHU_CHG_FLG,xIdx) = True Then 
            xClass = "cell_ChangeColumn"
        Else
            xClass = "cell_field"
        End If%>
        <td class = " <%=xClass %> cell_center">
            <%=xHacchuLbl %>
        </td>
        <!--仕様業務区分・在庫-->
        <%If xShiyouGyomuKbnCopyFlg = 1 And aparrMeisaiData(P_CON_COL_USEKBN_ZAIKO_CHG_FLG,xIdx) = True Then 
            xClass = "cell_ChangeColumn"
        Else
            xClass = "cell_field"
        End If%>
        <td class = " <%=xClass %> cell_center">
            <%=xZaikoLbl %>
        </td>
        <%'--Rev 14/6/6------------------------------------------ %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 の場合表示 %>
        <% If apintHBDispFlg_Shiiresaki = 1 Then %>
        <% If aparrMeisaiData(P_CON_COL_HB_SELECT_FLG,xIdx) = True AND xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND xintSourceHBTanni = P_CON_HB_TANNI_TENPO Then 
            xClass = "cell_ChangeColumn"
        Else
            xClass = "cell_field"
        End If%>
            <td class = " <%=xClass %> cell_center">
                <% 
                If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND xintSourceHBTanni = P_CON_HB_TANNI_TENPO  Then %>
                <a  href="javascript:asOpenBefore(<%=CInt(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx))%>,<%=CInt(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx))%>,0);">
                <% =aparrMeisaiData(P_CON_COL_HB_SELECT,xIdx) %>
                </a>
                <% End If %>
            </td>
        <% End If %>
        <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 の場合表示 %>
        <% If apintHBDispFlg_Bumon = 1 Then %>
        <%If xShiyouGyomuKbnCopyFlg = 1 And aparrMeisaiData(P_CON_COL_HB_SELECT_BUMON_FLG,xIdx) = True AND xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND xintSourceHBTanni = P_CON_HB_TANNI_TENPO Then 
            xClass = "cell_ChangeColumn"
        Else
            xClass = "cell_field"
        End If%>
            <td class = " <%=xClass %> cell_center">
                <% If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND xintSourceHBTanni = P_CON_HB_TANNI_TENPO  Then %>
                <a  href="javascript:asOpenBefore(<%=CInt(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx))%>,<%=CInt(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx))%>,1);">
                <% =aparrMeisaiData(P_CON_COL_HB_SELECT_BUMON,xIdx) %>
                </a>
                <% End If %>
            </td>
        <% End If %>
        <%'----------------------------------------------------- %>
        <!--OBメンテナンス権限設定・仕入先-->
        <%
        If xOBCtrlShiireCopyFlg = 1 And aparrMeisaiData(P_CON_COL_HBCTRL_SHIIRE_CHG_FLG,xIdx) = True AND xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND xintSourceHBTanni = P_CON_HB_TANNI_TENPO Then 
            xClass = "cell_ChangeColumn"
          Else
            xClass = "cell_field"
          End If%>
        <td class = " <%=xClass %> cell_center">
            <% If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND xintSourceHBTanni = P_CON_HB_TANNI_TENPO  Then %>
            <a  href="javascript:asOpenPopupSetteiLayer_CopyTouroku(0,0,15,<%=P_CON_COPY_LAYER_COMPARE_DATA%>,<%=CInt(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx))%>,<%=CInt(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx))%>);">
            <% =aparrMeisaiData(P_CON_COL_HBCTRL_SHIIRE_FLG,xIdx) %>
            </a>
            <% End If %>
        </td>
        <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then %>
            <!--OBメンテナンス権限設定・店舗-->
            <%If CInt(aparrMeisaiData(P_CON_COL_HBCTRL_TENPO_OB,xIdx)) = P_CON_OB_TENPO_UNAVAILABLE Then %>    
                <%If xOBCtrlTenpoCopyFlg = 1 And aparrMeisaiData(P_CON_COL_HBCTRL_TENPO_CHG_FLG,xIdx) = True Then 
                    xClass = "cell_ChangeColumn"
                  Else
                    xClass = "cell_field"
                  End If%>
                <td class = " <%=xClass %> cell_center">
                    全て不可
                </td>
            <%Else %>
                <%Select Case CInt(aparrMeisaiData(P_CON_COL_HBCTRL_TENPO_OB,xIdx)) 
                  Case P_CON_OB_TENPO_ADD_DELETE%>
                    <%If xOBCtrlTenpoCopyFlg = 1 And aparrMeisaiData(P_CON_COL_HBCTRL_TENPO_CHG_FLG,xIdx) = True Then 
                        xClass = "cell_ChangeColumn"
                      Else
                        xClass = "cell_field"
                      End If%>
                    <td class = " <%=xClass %> cell_center">
                        追加・削除可
                    </td>
                <%Case P_CON_OB_TENPO_DELETE_ONLY%>
                    <%If xOBCtrlTenpoCopyFlg = 1 And aparrMeisaiData(P_CON_COL_HBCTRL_TENPO_CHG_FLG,xIdx) = True Then 
                        xClass = "cell_ChangeColumn"
                      Else
                        xClass = "cell_field"
                      End If%>
                    <td class = " <%=xClass %> cell_center">
                        削除のみ可
                    </td>
                <%End Select%>
            <%End If %>
        <%End If %>
    </tr>
    <%Next %>
</table>
</div>        
<%
End Sub
%>

<%'チェックエラー時のHTMLを出力する（コード重複）%>
<%
Sub asCreateErrHtml_Registered(ByVal vKeyCD,ByVal vHBCD)
'************************************************************************
'*  関数名      : Sub asCreateErrHtml_Registered() 
'*  機能概要    : チェックエラー時のHTMLを出力する（コード重複）
'*  引数        : vResult 処理結果
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xMessage
    Dim xHBTanni
    
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xHBTanni = "業態"
    Else
        xHBTanni = "店舗"
    End If
            
    xMessage = xHBTanni & "コード 「" & vKeyCD & "」 の"
    xMessage = xMessage & Replace(MSG_ERR042,"{0}","発注分類")
    xMessage = Replace(xMessage,"{1}",vHBCD)
        
    Call asCreateHtml_CreateMessageHtml(xMessage)
%>
   
<%    
End Sub
%>

<%'チェック処理実行後のHTMLを出力する%>
<%
Sub asCreateHtml_Checked()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Checked() 
'*  機能概要    : チェック処理実行後のHTMLを出力する
'*  引数        : 
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xAfterShoriMode     'チェック時・チェック後の処理モード
    
    xAfterShoriMode = cfRequestToCInt("intAfterShoriMode", 0)
%>
<input type="hidden" id="hidCopyAfterShoriMode" name="hidCopyAfterShoriMode" value="<%= xAfterShoriMode %>">

<%End Sub %>