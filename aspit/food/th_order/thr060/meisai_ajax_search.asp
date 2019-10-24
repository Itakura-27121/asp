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
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thr060/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴　  : Rev 13.9.18 新規作成 by 森川
'************************************************************************
	'【明細の列INDEX】
    Dim P_CON_COL_TENPO_CD 		            '店舗CD
    Dim P_CON_COL_TENPO_NM 		            '店舗名
    Dim P_CON_COL_BUMON_CD 		            '部門CD
    Dim P_CON_COL_BUMON_NM 		            '部門名称
    Dim P_CON_COL_HAISOUBUMON_CD 		    '配送部門CD
    Dim P_CON_COL_HAISOUBUMON_NM 		    '配送部門名
    Dim P_CON_COL_NOUHIN_DAY 		        '納品日
    Dim P_CON_COL_SYUKKA_DAY 		        '出荷予定日
    Dim P_CON_COL_SYOKUZAI_CD 		        '食材CD
    Dim P_CON_COL_SYOKUZAI_NM 		        '食材名
    Dim P_CON_COL_IRISU 		            '入数
    Dim P_CON_COL_SURYO 		            '数量
    Dim P_CON_COL_TANNI 		            '単位
    Dim P_CON_COL_KAMOKU_CD 		        '科目CD
    Dim P_CON_COL_KAMOKU_NM 		        '科目名称
    Dim P_CON_COL_HAISOUPATTERN_CD 		    '配送ﾊﾟﾀｰﾝCD
    Dim P_CON_COL_HAISOUPATTERN_NM 		    '配送ﾊﾟﾀｰﾝ名称
    Dim P_CON_COL_SYOKUZAI_KIKAKU 		    '食規
    Dim P_CON_COL_KAIPAGE 		            '改ページキー
    
	'■変数宣言
	Dim apstrSystemdate          'システム日付
	Dim apstrSessionID           'セッションID
	
	Dim apintKensaku				'検索処理結果
	
	'--前画面引継ぎ値
	Dim xintShoriMode           '処理モード
	Dim xintWkCreate            'Wk作成フラグ【0:作成しない　1:作成する】
	Dim xintDirection           'ページ遷移方向【0:そのまま -1:前のデータ 1:次のデータ】
	Dim xintAddJoken            '抽出条件フラグ【0:抽出条件なし　1:抽出条件あり】
	Dim xstrKitenDay            '基点日
		
	Dim xintOutput              '出力区分          
	Dim xintDay                 '日付指定(日付区分)
	Dim xstrShiteibi            '指定日
	Dim xintHaisoubumonIdx		'配送部門インデックス
	Dim xintHaisoubumonCD       '配送部門CD
	Dim xintKamoku              '科目CD
	Dim xstrKamokuNm            '科目名（検索条件部・ラベル用）
	Dim xstrChikuCD             '地区CD受渡し用
	Dim xintChiku               '地区CD
	Dim xstrTenpoIdx            '店舗インデックス
	Dim xintTenpoCD             '店舗CD
	Dim xintHaisouPattern       '配送ﾊﾟﾀｰﾝCD
	Dim xintHaisouSyuuyaku      '配送ﾊﾟﾀｰﾝでの集約区分【0:集約なし　1:集約あり】
	Dim xintKaiPage             '改ページ区分
	Dim xintKaiPageHaisou       '配送ﾊﾟﾀｰﾝでの改ページ【0:改ページなし　1:改ページあり】
	
	Dim xShiteibiLbl            '指定日（表示用）
	
	Dim apstrSql
	Dim objBASP
	
	'【明細表示用変数】
	'--ページ遷移時Wk抽出条件
    Dim apstrSelectSysDate          'Wk作成日時
    Dim apstrSelectHaisouBmnCd      '明細表示対象配送部門CD
    Dim apstrSelectTenpoCd          '明細表示対象店舗CD
    Dim apstrSelectHaisouPtnCd      '明細表示対象配送パターンCD
    
    '--ページ情報
    Dim apArrPageList()             'ページ情報             
    Dim aplngPageCnt                'ページ総数
    Dim aplngPageIdx                '選択ページ数
    	
	'--明細データ
	Dim apArrMeisaiData()        '検索データ
	Dim aplngMeisaiDataCnt       '検索データ総数
	
	'--セレクトボックス表示ﾌﾗｸﾞ
	Dim apintVisibleTenpoSelect     '店舗セレクト表示フラグ      【0:非表示　1:表示】
    Dim apintVisibleHaisouPSelect   '配送ﾊﾟﾀｰﾝセレクト表示フラグ 【0:非表示　1:表示】
	
	 '--明細配送部門セレクト
	Dim apintHaisouBmnCnt			 '配送部門件数
    Dim apstrSelHaisouBmnData()      '配送部門セレクトボックス用データ
	
	'--明細店舗セレクト
	Dim apintTenpoCnt			 '店舗件数
    Dim apstrSelTenpoData()      '店舗セレクトボックス用データ
    
     '--明細配送パターンセレクト
	Dim apintHaisouPtnCnt			 '配送パターン件数
    Dim apstrSelHaisouPtnData()      '配送パターンセレクトボックス用データ
	
	'【帳票用変数】
	Dim rptServer
	Dim fName
    Dim bRunSuccess
    Dim iWhichRpt
    Dim bHeaderAdded
    
	
	'セッションIDの取得
	apstrSessionID = Session.SessionID
	'システム日付の取得
	apstrSystemdate = cfSetDatetime()
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName            = cfRequestToCStr("strLogName")
	xstrKitenDay            = cfRequestToCStr("strKitenDay")
	xintShoriMode           = cfRequestToCInt("intShoriMode", 0)
	xintWkCreate            = cfRequestToCInt("intWkCreateFlg",0)
	xintDirection           = cfRequestToCInt("intDirection",0)
	xintAddJoken            = cfRequestToCInt("intJokenFlg",0)
	xintOutput              = cfRequestToCInt("intOutput", 0)
	xintDay                 = cfRequestToCInt("intDay", 0)
	xstrShiteibi            = cfRequestToCStr("strShiteibi")
	xintHaisoubumonIdx      = cfRequestToCInt("intHaisoubumon", 0)
	xintKamoku              = cfRequestToCInt("intKamoku", 0)
	xstrKamokuNm            = cfRequestToCStrWithBASP("strKamokuNm", objBASP)
	xstrChikuCD             = cfRequestToCStr("strChiku")
	xstrTenpoIdx            = cfRequestToCStr("strTenpo")
	xintHaisouPattern       = cfRequestToCLng("intHaisouPattern", P_CON_NO_SELECT)
	xintHaisouSyuuyaku      = cfRequestToCInt("chkHaisouSyuuyaku", 0)
	xintKaiPage             = cfRequestToCInt("intKaiPage",0)
	xintKaiPageHaisou       = cfRequestToCInt("chkKaiPageHaisou",0)
	apstrSelectSysDate      = cfRequestToCStr("strWkCreateDate")
	apstrSelectHaisouBmnCd  = cfRequestToCStr("intSearchHaisouBCd")
	apstrSelectTenpoCd      = cfRequestToCStr("intSearchTenpoCd")
	apstrSelectHaisouPtnCd  = cfRequestToCStr("intSearchHaisouPCd")
	Set objBASP = Nothing
On Error GoTo 0
    
    'システム日付
    If CStr(apstrSelectSysDate) <> "" Then
		'引継時は引継日付を入れる
		apstrSystemdate = apstrSelectSysDate
	End If
    
    '表示用指定日の設定
    xShiteibiLbl = left(xstrShiteibi,4) & "年" & mid(xstrShiteibi,6,2) & "月" & right(xstrShiteibi,2) & "日("
    xShiteibiLbl = xShiteibiLbl & WeekDayName(Weekday(xstrShiteibi), True) & ")"
    
    '定数の指定
    If xintOutput = P_CON_OUTPUT_SYOKUZAI_NOT_TENPOMEISAI Then
        P_CON_COL_HAISOUBUMON_CD    = 2		    '配送部門CD
        P_CON_COL_HAISOUBUMON_NM    = 3		    '配送部門名
        P_CON_COL_HAISOUPATTERN_CD  = 4		    '配送ﾊﾟﾀｰﾝCD
        P_CON_COL_HAISOUPATTERN_NM  = 5		    '配送ﾊﾟﾀｰﾝ名称
        P_CON_COL_NOUHIN_DAY        = 6		    '納品日
        P_CON_COL_SYOKUZAI_CD       = 7		    '食材CD
        P_CON_COL_SYOKUZAI_NM       = 8		    '食材名
        P_CON_COL_IRISU             = 10		'入数
        P_CON_COL_SURYO             = 11		'数量
        P_CON_COL_TANNI             = 12		'単位
        P_CON_COL_SYOKUZAI_KIKAKU   = 13		'食規
        P_CON_COL_KAIPAGE           = 14		'改ページキー
    Else
        P_CON_COL_TENPO_CD          = 5		    '店舗CD
        P_CON_COL_TENPO_NM          = 6		    '店舗名
        P_CON_COL_BUMON_CD          = 7		    '部門CD
        P_CON_COL_BUMON_NM          = 8		    '部門名称
        P_CON_COL_HAISOUBUMON_CD    = 9		    '配送部門CD
        P_CON_COL_HAISOUBUMON_NM    = 10		'配送部門名
        P_CON_COL_NOUHIN_DAY        = 11		'納品日
        P_CON_COL_SYUKKA_DAY        = 12		'出荷予定日
        P_CON_COL_SYOKUZAI_CD       = 13		'食材CD
        P_CON_COL_SYOKUZAI_NM       = 14		'食材名
        P_CON_COL_IRISU             = 16		'入数
        P_CON_COL_SURYO             = 17		'数量
        P_CON_COL_TANNI             = 18		'単位
        P_CON_COL_KAMOKU_CD         = 22		'科目CD
        P_CON_COL_KAMOKU_NM         = 23		'科目名称
        P_CON_COL_HAISOUPATTERN_CD  = 24		'配送ﾊﾟﾀｰﾝCD
        P_CON_COL_HAISOUPATTERN_NM  = 25		'配送ﾊﾟﾀｰﾝ名称
        P_CON_COL_SYOKUZAI_KIKAKU   = 26		'食規
        P_CON_COL_KAIPAGE           = 27		'改ページキー
    End If
	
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
	' 操作監視履歴（検索開始）
	'--------------------------------------------------
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSystemdate)
	end if
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMeisai_Search_ajaxMain()
	
	'--------------------------------------------------
	' 操作監視履歴（検索終了）
	'--------------------------------------------------
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,apstrSystemdate)
	end if
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
	
	Select Case apintKensaku
	Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
		Response.Write("data_none")
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'検索成功
	    Select Case xintShoriMode
	    Case P_CON_SHORI_MODE_MEISAI 
		    Call asCreateHtml_Kensaku()
		    Call asCreateHtml_Meisai()
		Case P_CON_SHORI_MODE_PREVIEW  
		    Response.Write("")
		Case P_CON_SHORI_MODE_DOWNLOAD
		    Call asCreateJavascript_Download()
		End Select 
	End Select
	
Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*  関数名      : Sub asMeisai_Search_ajaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev 13.9.18 新規作成 by 森川
'*        　    : Rev 17.2.22 #00272 本部受注照会エラー(-->SQLレスポンス改善)対応 by 藤本
'************************************************************************
	Dim xValB
    Dim xValP
    Dim xValT
    Dim xKaiPageJoken
    Dim xIdx
    
	'Wkを作成する場合
	If xintWkCreate = P_CON_WK_CREATE Then
    	
	    '地区CDを配列にセット
	    If xstrChikuCD <> 0 then
    	    xintChiku = Split(xstrChikuCD,",")
        End If
	
	    'トランザクションの開始
        objConn.begintrans
        
        'ワークの作成
        If Not afInsertWorkData Then
            objConn.rollbacktrans	'ロールバック
            Exit Sub
        End If

        'ワークの食材部分更新
        If Not afUpdateWorkData_Shokuzai Then
            objConn.rollbacktrans	'ロールバック
            Exit Sub
        End If

        '食材情報が存在しないデータについてワークから削除する
        If Not afDeleteWorkData_NotExistShokuzai Then
            objConn.rollbacktrans	'ロールバック
            Exit Sub
        End If
    	
	    'コミット
	    objConn.committrans
	 
	End If

	'明細表示時
	If xintShoriMode = P_CON_SHORI_MODE_MEISAI Then
	
	    '--セレクトボックス表示制御
        If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU and xintKaiPageHaisou = P_CON_KAIPAGE Then 
	        '配送ﾊﾟﾀｰﾝ単位で集約なしかつ配送ﾊﾟﾀｰﾝでの改ページがある場合
            apintVisibleHaisouPSelect   = P_CON_SELECT_VISIBLE
        Else
            apintVisibleHaisouPSelect   = P_CON_SELECT_INVISIBLE
        End If
        If xintKaiPage = P_CON_PAGE_HAISOU_TENPO Then
            '改ページ区分が『配送部門毎店舗毎』の場合
            apintVisibleTenpoSelect     = P_CON_SELECT_VISIBLE
        Else
            apintVisibleTenpoSelect     = P_CON_SELECT_INVISIBLE
        End If
	
        '--セレクトボックス用データ取得 
	    '配送部門セレクト
	    If Not (afGetHaisouData()) Then
	        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	        Exit Sub
	    End If
	    
	    '配送パターンセレクト	    
	    If apintVisibleHaisouPSelect = P_CON_SELECT_VISIBLE Then
	        If Not (afGetHaisouPtnData()) Then
	            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	            Exit Sub
	        End If
	     End If
	    
	    '店舗セレクト
	    If apintVisibleTenpoSelect = P_CON_SELECT_VISIBLE Then
	        If Not (afGetTenpoData()) Then
	            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	            Exit Sub
	        End If
        End If
	   
	    '--ページ遷移用データ取得
	    If Not (afGetPageList(apintVisibleHaisouPSelect,apintVisibleTenpoSelect)) Then
	        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	        Exit Sub
	    End If
	    
	    '改ページ条件の設定
	    xKaiPageJoken = apintVisibleTenpoSelect + 10 * apintVisibleHaisouPSelect
    	
	    'ページリストの現在選択されているデータ位置を取得
	    aplngPageIdx = -1
	    Select Case xKaiPageJoken
	    Case 0      '--配送部門毎
	        for xIdx = 0 to aplngPageCnt
		        xValB = Right("0000" & apArrPageList(0,xIdx), 4)
		        if cstr(xValB) = cstr(apstrSelectHaisouBmnCd) then 
			        aplngPageIdx = xIdx
		        end if
	        next
	    Case 1      '--配送部門毎・店舗毎
	        for xIdx = 0 to aplngPageCnt
	            xValB = Right("0000" & apArrPageList(0,xIdx), 4)
	            xValT = Right("0000" & apArrPageList(1,xIdx), 4)
	            if cstr(xValB) = cstr(apstrSelectHaisouBmnCd) _
	                and cstr(xValT) = cstr(apstrSelectTenpoCd) then 
			            aplngPageIdx = xIdx
		        end if
	        next
	    Case 10     '--配送部門毎・配送ﾊﾟﾀｰﾝ毎
	        for xIdx = 0 to aplngPageCnt
	            xValB = Right("0000" & apArrPageList(0,xIdx), 4)
	            xValP = Right("0000" & apArrPageList(1,xIdx), 4)
	            if cstr(xValB) = cstr(apstrSelectHaisouBmnCd) _
	                and cstr(xValP) = cstr(apstrSelectHaisouPtnCd) then 
			            aplngPageIdx = xIdx
		        end if
	        next
	    Case 11     '--配送部門毎・配送ﾊﾟﾀｰﾝ毎・店舗毎
	        for xIdx = 0 to aplngPageCnt
	            xValB = Right("0000" & apArrPageList(0,xIdx), 4)
	            xValP = Right("0000" & apArrPageList(1,xIdx), 4)
	            xValT = Right("0000" & apArrPageList(2,xIdx), 4)
	            if cstr(xValB) = cstr(apstrSelectHaisouBmnCd) _
	                and cstr(xValP) = cstr(apstrSelectHaisouPtnCd) _ 
	                and cstr(xValT) = cstr(apstrSelectTenpoCd) then 
			            aplngPageIdx = xIdx
		        end if
	        next
	            
	    End Select
	    
	    '前へ／次へボタン押下時のデータ取得
	    aplngPageIdx = aplngPageIdx + xintDirection
	    '検索結果が無い場合
	    If aplngPageIdx = -1 Then %>
	        <script type="text/javascript">
	            afShowMessage("<%= MSG_INF007%>");
	        </script>
	   <%    Call asCreateHtml_Kensaku
	        Response.End
	        Exit Sub
	    End If
	    
	    Select Case xKaiPageJoken
	    Case 0      '--配送部門毎
	        apstrSelectHaisouBmnCd = Right("0000" & apArrPageList(0,aplngPageIdx), 4)
	    Case 1      '--配送部門毎・店舗毎
	        apstrSelectHaisouBmnCd = Right("0000" & apArrPageList(0,aplngPageIdx), 4)
	        apstrSelectTenpoCd = Right("0000" & apArrPageList(1,aplngPageIdx), 4)
	    Case 10     '--配送部門毎・配送ﾊﾟﾀｰﾝ毎
	        apstrSelectHaisouBmnCd = Right("0000" & apArrPageList(0,aplngPageIdx), 4)
	        apstrSelectHaisouPtnCd = Right("0000" & apArrPageList(1,aplngPageIdx), 4)
	    Case 11     '--配送部門毎・配送ﾊﾟﾀｰﾝ毎・店舗毎
	        apstrSelectHaisouBmnCd = Right("0000" & apArrPageList(0,aplngPageIdx), 4)
	        apstrSelectHaisouPtnCd = Right("0000" & apArrPageList(1,aplngPageIdx), 4)
	        apstrSelectTenpoCd = Right("0000" & apArrPageList(2,aplngPageIdx), 4)
	    End Select 
	    
	    If  xintDirection <> 0 Then
	        '前のページ／次のページボタンで遷移した場合→選択ページの配送部門CDでもう一度セレクトボックスの中身を取得
	        
	        '配送パターンセレクト	    
	        If apintVisibleHaisouPSelect = P_CON_SELECT_VISIBLE Then
	            If Not (afGetHaisouPtnData()) Then
	                apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	                Exit Sub
	            End If
	         End If
    	    
	        '店舗セレクト
	        If apintVisibleTenpoSelect = P_CON_SELECT_VISIBLE Then
	            If Not (afGetTenpoData()) Then
	                apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	                Exit Sub
	            End If
            End If
            
        End If      
	    
	End If
	
	'明細検索時・帳票表示時
	If xintShoriMode <> P_CON_SHORI_MODE_DOWNLOAD Then
	
	    '明細取得SQL作成 & 実行
	    If Not (afCreateSQL()) Then 
	            Exit Sub	
	        End if
    End If
	
	
	'帳票表示時
	If xintShoriMode = P_CON_SHORI_MODE_PREVIEW Then
	    Call asOpenRpt
	End If
	
	
	apintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
End Sub

Function afInsertWorkData()
'************************************************************************
'*	関数名		: Function afInsertWorkData 
'*	機能概要	: ﾜｰｸﾃﾞｰﾀ作成処理
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　: Rev 13.9.18 新規作成 by 森川
'*        　  : Rev 17.2.22 #00272 本部受注照会エラー(-->SQLレスポンス改善)対応 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterlist
    Dim xIdx
    Dim xVal
    Dim xintCnt
    
    afInsertWorkData = False
    
    
    Set xParameterList = New ParameterList
    
    xSql = "INSERT INTO SVH_本部受注照会 ( "
	xSql = xSql & "SESSIONID,作成日時,企業CD, "
	xSql = xSql & "発注日,受注日, "
	xSql = xSql & "店舗CD,店舗名, "
	xSql = xSql & "部門CD,部門名称, "
	xSql = xSql & "配送部門CD,配送部門名, "
	xSql = xSql & "納品日,出荷予定日, "
	xSql = xSql & "食材CD, "
	xSql = xSql & "数量, "
	xSql = xSql & "指定日付,日付区分,出力区分, "
	xSql = xSql & "科目CD,科目名称, "
    xSql = xSql & "配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称) "
        
    xSql = xSql & "SELECT ? AS SESSIONID, "
	    Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
	xSql = xSql & "? AS 作成日時, "
	    Call xParameterList.AddVarchar(apstrSystemdate,19)	'システム日付…Varchar(19)
	xSql = xSql & "? AS 企業CD, "
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	xSql = xSql & "G_入荷予定F.発注日, "
    If  xintDay = P_CON_DAY_JUCHU then  '日付指定(日付区分)が「受注日」の場合
        xSql = xSql & "? AS 受注日, "
            Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)   
    Else
        xSql = xSql & "G_入荷予定F.受注日, "
    End If
	xSql = xSql & "G_入荷予定F.店舗CD,M_店舗.店舗名称,G_入荷予定F.部門CD,M_部門.部門名称, "
	xSql = xSql & "G_入荷予定F.配送部門CD,M_店舗_配送.店舗名称, "
    If  xintDay = P_CON_DAY_NOUHIN then  '日付指定(日付区分)が「納品日」の場合
        xSql = xSql & "? AS 納品日, "
            Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)   
    Else
        xSql = xSql & "G_入荷予定F.納品日, "
    End If
    If  xintDay = P_CON_DAY_SYUKKA then  '日付指定(日付区分)が「出荷予定日」の場合
	    xSql = xSql & "? AS 出荷予定日, "
	        Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)   
	Else
	    xSql = xSql & "G_入荷予定F.出荷予定日, "
	End If
    xSql = xSql & "G_入荷予定F.企業食材CD, "
    xSql = xSql & "G_入荷予定F.発注ﾛｯﾄ数, "
    xSql = xSql & "? AS 指定日付, "
        Call xParameterList.AddVarchar(Left(xShiteibiLbl,11),50)	'指定日(YYYY年MM月DD日)…Varchar(50)
    xSql = xSql & "? AS 日付区分, "    
        Call xParameterList.AddNumeric(xintDay,1,0)	'日付区分…Numeric(1,0) 
    xSql = xSql & "? AS 出力区分, "    
        Call xParameterList.AddNumeric(xintOutput,1,0)	'出力区分…Numeric(1,0)
    xSql = xSql & "G_入荷予定F.科目CD,M_科目.科目名称, "
    If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU then  '配送ﾊﾟﾀｰﾝで集約しない場合
	    xSql = xSql & "IsNull(G_入荷予定F.配送ﾊﾟﾀｰﾝCD,0) AS 配送ﾊﾟﾀｰﾝCD, "
	    xSql = xSql & " CASE "
	    xSql = xSql & " WHEN IsNull(G_入荷予定F.配送ﾊﾟﾀｰﾝCD,0) = 0 "
	    xSql = xSql & " THEN "
	    xSql = xSql & " '基本配送' "
	    xSql = xSql & " ELSE "
	    xSql = xSql & "M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
	    xSql = xSql & " END AS 配送ﾊﾟﾀｰﾝ名称 "
	Else                                            '配送ﾊﾟﾀｰﾝで集約する場合
	    xSql = xSql & "0 AS 配送ﾊﾟﾀｰﾝCD, "   
	    xSql = xSql & "NULL AS 配送ﾊﾟﾀｰﾝ名称 "
	End If
	
	xSql = xSql & "FROM G_入荷予定F "
	xSql = xSql & "INNER JOIN M_店舗 "
	xSql = xSql & " ON G_入荷予定F.企業CD = M_店舗.企業CD AND G_入荷予定F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "INNER JOIN("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(0, aplngLogonKigyoCd, apstrLogonUserId, 9, xstrKitenDay, 0, xstrTenpoIdx, xParameterList)
    xSql = xSql & " ) WK_選択店舗 "
    xSql = xSql & "ON "
    xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & "INNER JOIN M_店舗 M_店舗_配送 "
	xSql = xSql & " ON G_入荷予定F.企業CD = M_店舗_配送.企業CD AND G_入荷予定F.配送部門CD = M_店舗_配送.店舗CD "
	xSql = xSql & "INNER JOIN("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(0, aplngLogonKigyoCd, apstrLogonUserId, 4, xstrKitenDay, 0, xintHaisoubumonIdx, xParameterList)
    xSql = xSql & " ) WK_選択店舗_配送 "
    xSql = xSql & "ON "
    xSql = xSql & " M_店舗_配送.企業CD = WK_選択店舗_配送.企業CD AND M_店舗_配送.店舗CD = WK_選択店舗_配送.店舗CD "
	xSql = xSql & "LEFT JOIN M_部門 "
	xSql = xSql & " ON G_入荷予定F.企業CD = M_部門.企業CD AND G_入荷予定F.店舗CD = M_部門.店舗CD "
	xSql = xSql & " AND G_入荷予定F.部門CD = M_部門.部門CD "
    xSql = xSql & "LEFT JOIN M_科目 "
	xSql = xSql & " ON G_入荷予定F.企業CD = M_科目.企業CD AND G_入荷予定F.科目CD = M_科目.科目CD "

	If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU then  '配送ﾊﾟﾀｰﾝで集約しない場合	
	    xSql = xSql & "LEFT JOIN M_配送ﾊﾟﾀｰﾝ "
	    xSql = xSql & " ON G_入荷予定F.企業CD = M_配送ﾊﾟﾀｰﾝ.企業CD AND G_入荷予定F.配送ﾊﾟﾀｰﾝCD = M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
	End If
		
	xSql = xSql & "WHERE G_入荷予定F.企業CD = ? "
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    If xstrChikuCD <> 0 Then                  '地区CDが選択されている場合
	    xSql = xSql & "AND M_店舗.地区CD IN ("
	    For xIdx = 0 To Ubound(xintChiku)-1
	            'パラメータ入力用に値をセット
	        xVal = CInt(xintChiku(xIdx))
	        xSql = xSql & "?,"
	            Call xParameterList.AddNumeric(xVal,4,0)	'地区CD…Numeric(4,0)
	    Next
	xVal = CInt(xintChiku(xIdx))
	xSql = xSql & "?) "
	    Call xParameterList.AddNumeric(xVal,4,0)	'地区CD…Numeric(4,0) 
	End If
	If xintKamoku <> 0 Then                 '科目CDが選択されている場合
	    xSql = xSql & "AND M_科目.科目CD = ? "
	        Call xParameterList.AddNumeric(xintKamoku,4,0)	'科目CD…Numeric(4,0)
	Else                                    '科目CDが選択されていない場合：表示業務区分が「全てで使用」のものを選択
	    xSql = xSql & "AND M_科目.表示業務区分 = " & G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU   
	End If
	select case xintDay
	case P_CON_DAY_SYUKKA
	    xSql = xSql & " AND G_入荷予定F.出荷予定日 = ? "
	        Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)
	case P_CON_DAY_JUCHU
	    xSql = xSql & " AND G_入荷予定F.受注日 = ? "
	        Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)
	case P_CON_DAY_NOUHIN
	    xSql = xSql & " AND G_入荷予定F.納品日 = ? "
	        Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)
	End Select
	If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU and xintHaisouPattern <> P_CON_NO_SELECT Then       '"配送ﾊﾟﾀｰﾝ単位で集約する"がチェックなしかつ配送ﾊﾟﾀｰﾝCDが選択されている場合
	    If xintHaisouPattern <> 0 Then      '「基本配送」以外を選択した場合
	        xSql = xSql & " AND G_入荷予定F.配送ﾊﾟﾀｰﾝCD = ? "
	            Call xParameterList.AddNumeric(xintHaisouPattern,4,0)	'配送ﾊﾟﾀｰﾝCD…Numeric(4,0)
	    Else
	        xSql = xSql & " AND IsNull(G_入荷予定F.配送ﾊﾟﾀｰﾝCD,0) = 0 "
	    End If
	End If
	
	If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afInsertWorkData(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
	    apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	    Exit Function
	End If
    
    If xintCnt = 0 Then
        Set xParameterList = Nothing
        apintKensaku = P_CON_MEISAI_KENSAKU_NONE
        Exit Function
    End If

    Set xParameterList = Nothing
    
    afInsertWorkData = True
	 
End Function


Function afDeleteWorkData_NotExistShokuzai()
'************************************************************************
'*	関数名		: Function afDeleteWorkData_NotExistShokuzai 
'*	機能概要	: ワークデータ削除処理(食材情報が存在しないデータについて削除)
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 17.2.22 新規作成(#00272 本部受注照会エラー-->SQLレスポンス改善対応) by 藤本
'************************************************************************
    Dim xSql
    Dim xintCnt
    Dim xParameterlist

    afDeleteWorkData_NotExistShokuzai = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " DELETE FROM SVH_本部受注照会 "
	xSql = xSql & " WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionID, 20)
	xSql = xSql & "   AND 作成日時 = ? "
	Call xParameterList.AddVarchar(apstrSystemdate, 19)
	xSql = xSql & "   AND 食材名 IS NULL "
	xSql = xSql & "   AND 規格   IS NULL "
	xSql = xSql & "   AND 入数   = 0 "
	xSql = xSql & "   AND 単位   IS NULL "

	If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afDeleteWorkData_NotExistShokuzai(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
	    apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	    Exit Function
	End If

    Set xParameterList = Nothing

    afDeleteWorkData_NotExistShokuzai = True

End Function


Function afUpdateWorkData_Shokuzai()
'************************************************************************
'*	関数名		: Function afUpdateWorkData_Shokuzai 
'*	機能概要	: ワークデータ更新処理(食材部分の更新)
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 17.2.22 新規作成(#00272 本部受注照会エラー-->SQLレスポンス改善対応) by 藤本
'************************************************************************
    Dim xSql
    Dim xintCnt
    Dim xParameterlist
    Dim xObjSelectItem

    afUpdateWorkData_Shokuzai = False

    Set xParameterList = New ParameterList
           
    'サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
	xObjSelectItem.Select_KigyoItem = True
	xObjSelectItem.Select_ShiiresakiItem = True

    xSql = xSql & " UPDATE SVH_本部受注照会 SET "
    xSql = xSql & " 食材名 = F_企業店舗食材.企業食材名称 "
    xSql = xSql & ",規格   = F_企業店舗食材.規格 "
    xSql = xSql & ",入数   = F_企業店舗食材.本部入数 "
    xSql = xSql & ",単位   = M_単位.単位名称 "
    xSql = xSql & " FROM ("
	xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem)
	xSql = xSql & ") AS F_企業店舗食材 "
	xSql = xSql & "INNER JOIN M_単位 "
	xSql = xSql & " ON F_企業店舗食材.本部発注単位 = M_単位.単位CD "

	xSql = xSql & " WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionID, 20)
	xSql = xSql & "   AND 作成日時 = ? "
	Call xParameterList.AddVarchar(apstrSystemdate, 19)

	xSql = xSql & " AND SVH_本部受注照会.企業CD = F_企業店舗食材.企業CD "
    xSql = xSql & " AND SVH_本部受注照会.店舗CD = F_企業店舗食材.店舗CD "
	xSql = xSql & " AND SVH_本部受注照会.食材CD = F_企業店舗食材.企業食材CD "
	xSql = xSql & " AND F_企業店舗食材.開始日 <= ? "
	Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)
	xSql = xSql & " AND F_企業店舗食材.終了日 > ? "
	Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)

	If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdateWorkData_Shokuzai(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
	    apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	    Exit Function
	End If

    Set xParameterList = Nothing

    afUpdateWorkData_Shokuzai = True
End Function

Function afCreateSQL()
'************************************************************************
'*  関数名　　: Function afCreateSQL()
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.9.18 新規作成 by 森川
'************************************************************************
    Dim xSelectListCnt
    Dim xSql
    Dim xSql2
	
	afCreateSQL = False
	
	Select Case xintOutput
	Case P_CON_OUTPUT_TENPO                         '出力区分：店舗別
	    xSql = " SELECT *,"
		xSql = xSql & " CASE WHEN 規格 IS NULL OR 規格 = '' "
		xSql = xSql & "      THEN 食材名 ELSE 食材名+'【'+規格+'】' END AS 食規,"
		xSql = xSql & "  RIGHT('0000' + CONVERT(Varchar,配送部門CD), 4) "
		If xintKaiPageHaisou = P_CON_KAIPAGE Then      '配送ﾊﾟﾀｰﾝでの改ページする場合
		    xSql = xSql & " + RIGHT('0000' + CONVERT(Varchar,配送ﾊﾟﾀｰﾝCD), 4) "
		End If
		If xintKaiPage = P_CON_PAGE_HAISOU_TENPO then '改ページ区分：配送部門毎店舗毎
			xSql = xSql & " + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) "
		End If
		xSql = xSql & " AS 改ページキー "
			
	    If xintKaiPage = P_CON_PAGE_HAISOU_TENPO And xintKaiPageHaisou = P_CON_NOT_KAIPAGE Then
	        xSql2 = " ORDER BY 配送部門CD,店舗CD,配送ﾊﾟﾀｰﾝCD,部門CD,科目CD,納品日,食材CD" 
	    Else
			xSql2 = " ORDER BY 配送部門CD,配送ﾊﾟﾀｰﾝCD,店舗CD,部門CD,科目CD,納品日,食材CD"
	    End If
	
	Case P_CON_OUTPUT_SYOKUZAI                      '出力区分：食材別
	    xSql = " SELECT *,"
		xSql = xSql & " CASE WHEN 規格 IS NULL OR 規格 = '' "
		xSql = xSql & "      THEN 食材名 ELSE 食材名+'【'+規格+'】' END AS 食規,"
		xSql = xSql & "  RIGHT('0000' + CONVERT(Varchar,配送部門CD), 4) "
		If xintKaiPageHaisou = P_CON_KAIPAGE Then      '配送ﾊﾟﾀｰﾝでの改ページする場合
		    xSql = xSql & " + RIGHT('0000' + CONVERT(Varchar,配送ﾊﾟﾀｰﾝCD), 4) "
		End If
		xSql = xSql & " AS 改ページキー "
		    
		xSql2 = " ORDER BY 配送部門CD,配送ﾊﾟﾀｰﾝCD,科目CD,食材CD,納品日,店舗CD,部門CD"	
	
	Case P_CON_OUTPUT_SYOKUZAI_NOT_TENPOMEISAI      '出力区分：食材別(店舗明細無)
	    xSql = " SELECT 指定日付,日付区分,配送部門CD,配送部門名,配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称,納品日,食材CD,食材名,規格,入数,Sum(数量) as 数量,単位,"
	    xSql = xSql & " CASE WHEN 規格 IS NULL OR 規格 = '' "
	    xSql = xSql & "      THEN 食材名 ELSE 食材名+'【'+規格+'】' END AS 食規,"
	    xSql = xSql & "  RIGHT('0000' + CONVERT(Varchar,配送部門CD), 4) "
	    If xintKaiPageHaisou = P_CON_KAIPAGE Then      '配送ﾊﾟﾀｰﾝでの改ページする場合
		    xSql = xSql & " + RIGHT('0000' + CONVERT(Varchar,配送ﾊﾟﾀｰﾝCD), 4) "
		End If
		xSql = xSql & " AS 改ページキー " 
		    
        xSql2 = " GROUP BY 指定日付,日付区分,配送部門CD,配送部門名,配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称,納品日,食材CD,食材名,規格,入数,単位"     
        xSql2 = xSql2 & " ORDER BY 配送部門CD,配送ﾊﾟﾀｰﾝCD,納品日,食材CD"
    
    End Select
            
    xSql = xSql & " FROM SVH_本部受注照会 WITH(NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' AND"
	xSql = xSql & " 作成日時='" & apstrSystemdate & "'"
        
    If xintAddJoken = P_CON_SET_JOKEN Then    'データの絞り込みを行う場合
        xSql = xSql & " AND RIGHT('0000' + CONVERT(Varchar,配送部門CD), 4) = " & apstrSelectHaisouBmnCd
        if xintKaiPage = P_CON_PAGE_HAISOU_TENPO Then 
            xSql = xSql & " AND RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) = " & apstrSelectTenpoCd
        end if
        if (xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU And xintKaiPageHaisou = P_CON_KAIPAGE) Then
            xSql = xSql & " AND RIGHT('0000' + CONVERT(Varchar,配送ﾊﾟﾀｰﾝCD), 4) = " & apstrSelectHaisouPtnCd
        end if
    End If
            
    xSql = xSql & xSql2
            
    If xintShoriMode = P_CON_SHORI_MODE_MEISAI Then    '「検索」ボタン押下時
        '明細データの取得
        Select Case cfMkArraySearchData(xSql, aplngMeisaiDataCnt, apArrMeisaiData, False)
        Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afCreateSQL(meisai_ajax_search.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrLogName)
			apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintKensaku = P_CON_MEISAI_KENSAKU_NONE
			Exit Function
		Case Else
		End Select
    Else                                                        '「プレビュー」ボタン押下時
        '帳票データの存在チェック
	    Select Case csIsReportDataExist(xSql, false)
	    Case SQL_NG
		    'SQLエラー
		    Call csOutputLogTxt(err.number, "afCreateSQL(meisai_ajax_search.asp)" & err.Description & "【SQL】" & xSql, "Error",apstrLogName)
	        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		    Exit Function
	    Case SQL_DATA_NONE
		    'データ無し
		    apintKensaku = P_CON_MEISAI_KENSAKU_NONE
		    Exit Function
	    Case Else
	        apstrSql = xSql
	    End Select
	End If
	
	
	afCreateSQL = True
	
End Function



Function afGetHaisouData()
'************************************************************************
'*  関数名　　: Function afGetHaisouData() 
'*  機能概要　: 明細の配送部門セレクトボックス内容を取得する
'*  戻り値    : True:成功 False:失敗
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 13.9.18 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xintCnt
    Dim xResult
    Dim xParameterList

	afGetHaisouData = False
	
	'SQL作成
	Set xParameterList = New ParameterList
	
	xSql = "SELECT 配送部門CD, 配送部門名  "
	xSql = xSql & " FROM SVH_本部受注照会 WITH(NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = ? "
	    Call xParameterList.AddVarchar(apstrSessionID, 20)
	xSql = xSql & "   AND 作成日時 = ? "
	    Call xParameterList.AddVarchar(apstrSystemdate, 19)
	xSql = xSql & " GROUP BY 配送部門CD, 配送部門名 "
	xSql = xSql & " ORDER BY 配送部門CD"
    
	xResult = cfMkArraySearchData_Param(xSql, xParameterList, xintCnt, apstrSelHaisouBmnData, "afGetHaisouData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)    
	
	Set xParameterList = Nothing
	
	If xResult = SQL_SUCCESS Then
	    apintHaisouBmnCnt = xintCnt - 1
	    
	    If cstr(apstrSelectHaisouBmnCd) = "" Then
			'初回起動時の場合、検索対象の配送部門CDを設定
			apstrSelectHaisouBmnCd = Right("0000" & apstrSelHaisouBmnData(0,0), 4)
		End If
	    
	    afGetHaisouData = True
	End If

End Function

Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  機能概要　: 明細の店舗セレクトボックス内容を取得する
'*  戻り値    : True:成功 False:失敗
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 13.9.18 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xintCnt
    Dim xResult
    Dim xParameterList

	afGetTenpoData = False

	'SQL作成
	Set xParameterList = New ParameterList
	
	xSql = "SELECT 店舗CD, 店舗名  "
	xSql = xSql & " FROM SVH_本部受注照会 WITH(NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = ? "
	    Call xParameterList.AddVarchar(apstrSessionID, 20)
	xSql = xSql & "   AND 作成日時 = ? "
	    Call xParameterList.AddVarchar(apstrSystemdate, 19)
	xSql = xSql & "   AND 配送部門CD = ? "
	    Call xParameterList.AddNumeric(apstrSelectHaisouBmnCd,4,0)	'配送部門CD…Numeric(4,0)
	xSql = xSql & " GROUP BY 店舗CD, 店舗名 "
	xSql = xSql & " ORDER BY"
	xSql = xSql & " 店舗CD"

	xResult = cfMkArraySearchData_Param(xSql, xParameterList, xintCnt, apstrSelTenpoData, "afGetTenpoData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	
	Set xParameterList = Nothing
	
	If (xResult = SQL_SUCCESS) Then

		apintTenpoCnt = xintCnt -1

		If cstr(apstrSelectTenpoCd) = "" Then
			'初回起動時の場合、検索対象の店舗CDを設定
			apstrSelectTenpoCd =  Right("0000" & apstrSelTenpoData(0,0), 4)
		End If

		afGetTenpoData = True
    
	End If	



End Function

Function afGetHaisouPtnData()
'************************************************************************
'*  関数名　　: Function afGetHaisouPtnData() 
'*  機能概要　: 明細の配送パターンセレクトボックス内容を取得する
'*  戻り値    : True:成功 False:失敗
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 13.9.18 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xintCnt
    Dim xResult
    Dim xParameterList

	afGetHaisouPtnData = False
	
	'SQL作成
	Set xParameterList = New ParameterList
	
	xSql = "SELECT 配送ﾊﾟﾀｰﾝCD, 配送ﾊﾟﾀｰﾝ名称  "
	xSql = xSql & " FROM SVH_本部受注照会 WITH(NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = ? "
	    Call xParameterList.AddVarchar(apstrSessionID, 20)
	xSql = xSql & "   AND 作成日時 = ? "
	    Call xParameterList.AddVarchar(apstrSystemdate, 19)
	xSql = xSql & "   AND 配送部門CD = ? "
	    Call xParameterList.AddNumeric(apstrSelectHaisouBmnCd,4,0)	'配送部門CD…Numeric(4,0)

	xSql = xSql & " GROUP BY 配送ﾊﾟﾀｰﾝCD, 配送ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & " ORDER BY 配送ﾊﾟﾀｰﾝCD"
    
	xResult = cfMkArraySearchData_Param(xSql, xParameterList, xintCnt, apstrSelHaisouPtnData, "afGetHaisouData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)    
	
	Set xParameterList = Nothing
	
	If xResult = SQL_SUCCESS Then
	    apintHaisouPtnCnt = xintCnt - 1
	    
	    If cstr(apstrSelectHaisouPtnCd) = "" Then
			'初回起動時の場合、検索対象の配送パターンCDを設定
			apstrSelectHaisouPtnCd = Right("0000" & apstrSelHaisouPtnData(0,0), 4)
		End If
	    
	    afGetHaisouPtnData = True
	End If

End Function

Function afGetPageList(ByVal xPFlg,ByVal xTFlg)
'************************************************************************
'*  関数名　　: Function afGetPageList() 
'*  機能概要　: 明細のページ情報を取得する
'*  戻り値    : True:成功 False:失敗
'*  引数　　　: ByVal xPFlg       配送ﾊﾟﾀｰﾝ毎での改ページﾌﾗｸﾞ(IN)
'*            : ByVal xTFlg       店舗毎での改ページﾌﾗｸﾞ(IN)
'*  備考　　　:
'*  更新履歴　: Rev 13.9.18 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xintCnt
    Dim xResult
    Dim xParameterList

	afGetPageList = False
	
	'SQL作成
	Set xParameterList = New ParameterList
	
	xSql = "SELECT 配送部門CD "
    If xPFlg = P_CON_SELECT_VISIBLE Then
        xSql = xSql & " ,配送ﾊﾟﾀｰﾝCD "
    End If
    If xTFlg = P_CON_SELECT_VISIBLE Then
        xSql = xSql & " ,店舗CD "
    End If
	   
	xSql = xSql & " FROM SVH_本部受注照会 WITH(NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = ? "
	    Call xParameterList.AddVarchar(apstrSessionID, 20)
	xSql = xSql & "   AND 作成日時 = ? "
	    Call xParameterList.AddVarchar(apstrSystemdate, 19)
	    
	xSql = xSql & " GROUP BY 配送部門CD "
    If xPFlg = P_CON_SELECT_VISIBLE Then
        xSql = xSql & " ,配送ﾊﾟﾀｰﾝCD "
    End If
    If xTFlg = P_CON_SELECT_VISIBLE Then
        xSql = xSql & " ,店舗CD "
    End If 
	    
	xSql = xSql & " ORDER BY 配送部門CD"
    If xPFlg = P_CON_SELECT_VISIBLE Then
        xSql = xSql & " ,配送ﾊﾟﾀｰﾝCD "
    End If
    If xTFlg = P_CON_SELECT_VISIBLE Then
        xSql = xSql & " ,店舗CD "
    End If 
    
	xResult = cfMkArraySearchData_Param(xSql, xParameterList, xintCnt, apArrPageList, "afGetPageList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)    
	
	Set xParameterList = Nothing
	
	If xResult = SQL_SUCCESS Then	    
	    aplngPageCnt = xintCnt - 1
	    afGetPageList = True
	End If

End Function

Sub asOpenRpt()
'************************************************************************
'*  関数名　　: Sub asOpenRpt() 
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.9.18 新規作成 by 森川
'************************************************************************
    Dim xobjSvf		'帳票エンジン
    
    '帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	Select Case xintOutput
	Case P_CON_OUTPUT_TENPO 
		xobjSvf.pLayoutFileName = "thr060_1.xml"
	Case P_CON_OUTPUT_SYOKUZAI 
		xobjSvf.pLayoutFileName = "thr060_2.xml"
	Case P_CON_OUTPUT_SYOKUZAI_NOT_TENPOMEISAI 
		xobjSvf.pLayoutFileName = "thr060_3.xml"
	End Select
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'項目追加
	xobjSvf.AddItemAssign "配送ﾊﾟﾀｰﾝ集約ﾌﾗｸﾞ", xintHaisouSyuuyaku

	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
    
    '----------------------------------------------
	'画面出力準備(エラーメッセージ用)
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script type="text/javascript">
		<!--
		    var jOption
		    jOption = ''
		    jOption = jOption + 'width = 900'
		    jOption = jOption + ',height = 600'
		    jOption = jOption + ',left = 50'
		    jOption = jOption + ',top = 50'
		    jOption = jOption + ',menubar = no'
		    jOption = jOption + ',toolbar = no'
		    jOption = jOption + ',location = no'
		    jOption = jOption + ',status = no'
		    jOption = jOption + ',resizable = yes'
		    jOption = jOption + ',scrollbars = no'
		    SubPdfWin = window.open('../thr060/pop_pdf.asp?hidPdfName=<%=fName%>', '', jOption)
			
		//-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
    
End Sub


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名　　: Sub asCreateHtml_Kensaku() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.9.18 新規作成 by 森川
'************************************************************************	
    Dim xVal
    Dim xIdx
    
    Dim xVisibleBtnPrev
    Dim xVisibleBtnNext
    Dim xVisibleBtnTable
    
    
    Dim xShiteibiNm    '日付指定
    Dim xOutputNm      '出力区分
     
    Select Case xintDay
    Case P_CON_DAY_SYUKKA
         xShiteibiNm = "出荷予定日"
    Case P_CON_DAY_JUCHU
        xShiteibiNm = "受注日"
    Case P_CON_DAY_NOUHIN
        xShiteibiNm = "納品日"
    End Select
    
    Select Case xintOutput
    Case P_CON_OUTPUT_TENPO
        xOutputNm = "店舗別"
    Case P_CON_OUTPUT_SYOKUZAI
        xOutputNm = "食材別"
    Case P_CON_OUTPUT_SYOKUZAI_NOT_TENPOMEISAI
        xOutputNm = "食材別（店舗明細無）"
    End Select

    
        
    '次へ/前へボタン表示制御
	'初期化
	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	xVisibleBtnTable = "display:none;"
	
	
	
	'現在の選択位置が0よりも大きい場合は、「前へ」を表示
	if 0 < aplngPageIdx then
		xVisibleBtnPrev = "visible"
	end if 
	
	'現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
	if aplngPageIdx < aplngPageCnt then
		xVisibleBtnNext = "visible"
	end if
	
	'いずれかのボタンが表示されている場合はボタン領域を表示
	if xVisibleBtnPrev = "visible" or xVisibleBtnNext = "visible" then
		xVisibleBtnTable = "display:block;"
	end if
	
%>
<form name="frmMeisai">
<!-- 検索条件部作成 -->

<!-- ページ遷移用hidden -->
<input type="hidden" name="hidSelPos" value="<%=aplngPageIdx%>">

<div id="divMeisai_jouken" style="width:800px;">
<br>
<table width="200px" style="<%=xVisibleBtnTable%>">  
    <%'--- 前へ／次へ ﾎﾞﾀﾝ表示 %>
	<tr>   
	    <td class="cell_left">
			<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnSearchPrev" alt="前のデータ" class="img_button"
			 onclick="asjBtnMovePage(-1,<%=apintVisibleHaisouPSelect %>,<%=apintVisibleTenpoSelect %>);" style="visibility:<% = xVisibleBtnPrev %>;" />
		</td>
		
		<td class="cell_left">
			<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnSearchNext" alt="次のデータ" class="img_button"
			 onclick="asjBtnMovePage(1,<%=apintVisibleHaisouPSelect %>,<%=apintVisibleTenpoSelect %>);" style="visibility:<% = xVisibleBtnNext %>;" />
		</td>
	</tr>      
</table>
<!-- 検索条件表示部 -->
	<div class="divKensakuFrame">
	<table width="800px">
	<colgroup>
	    <col width="100px">
	    <col width="10px">
	    <col width="290px">
	    <col width="100px">
	    <col width="10px">
	    <col width="*">
	</colgroup>
	    <tr>
	        <td>日付指定</td>
	        <td>：</td>
	        <td>&nbsp;&nbsp;<%=xShiteibiNm %></td>
	    </tr>
        <tr>
	        <td>指定日</td>
	        <td>：</td>
	        <td>&nbsp;&nbsp;<%=xShiteibiLbl %></td>
	        
	        <td>出力区分</td>
	        <td>：</td>
	        <td>&nbsp;&nbsp;<%=xOutputNm %></td>
	    </tr>
	    <tr>
	        <td>配送部門名</td>
	        <td>：</td>
	        <td>
	            <% If apintHaisouBmnCnt = 0 then %>
	                &nbsp;&nbsp;<%=apstrSelHaisouBmnData(1, 0)%>
	                <input type="hidden" id="selHaisouBmn_meisai" name="selHaiouBMeisai" value="<%=Right("0000" & apstrSelHaisouBmnData(0,0), 4)%>">
	            <%Else %>
	                 &nbsp;
	                <select id="selHaisouBmn_meisai" name="selHaiouBMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiHaisouBmnChange(this.value)">
	                <%	For xIdx = 0 To apintHaisouBmnCnt
	                        xVal = Right("0000" & apstrSelHaisouBmnData(0,xIdx), 4)
	                        if cstr(xVal) = cstr(apstrSelectHaisouBmnCd) then  %>
	                            <option value="<%=xVal%>" selected>
						   		    <%=apstrSelHaisouBmnData(1, xIdx)%>
						   	    </option>
					    <%	else %>
							    <option value="<%=xVal%>">
								    <%=apstrSelHaisouBmnData(1, xIdx)%>
							    </option>
					    <%  end if %>
				    <%  Next %>
				    </select>
				<%End If %>    
	        </td>
	    <%If apintVisibleHaisouPSelect   = P_CON_SELECT_VISIBLE Then %>
	        <td>配送パターン</td>
	        <td>：</td>
	        <td>
	            <% If apintHaisouPtnCnt = 0 then %>
	                &nbsp;&nbsp;<%=apstrSelHaisouPtnData(1, 0)%>
	                <input type="hidden" id="selHaisouPtn_meisai" name="selHaiouPMeisai" value="<%=Right("0000" & apstrSelHaisouPtnData(0,0), 4)%>">
	            <%Else %>
	                &nbsp;
	                <select id="selHaisouPtn_meisai" name="selHaiouPMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiHaisouPtnChange(this.value,<%=apintVisibleTenpoSelect %>)">
	                <%	For xIdx = 0 To apintHaisouPtnCnt
	                        xVal = Right("0000" & apstrSelHaisouPtnData(0,xIdx), 4)
	                        if cstr(xVal) = cstr(apstrSelectHaisouPtnCd) then  %>
	                            <option value="<%=xVal%>" selected>
						   		    <%=apstrSelHaisouPtnData(1, xIdx)%>
						   	    </option>
					    <%	else %>
							    <option value="<%=xVal%>">
								    <%=apstrSelHaisouPtnData(1, xIdx)%>
							    </option>
					    <%  end if %>
				    <%  Next %>
				    </select>
			    <%End If %>       
	        </td>
	    <%End If %>  
	    </tr>
    <%If apintVisibleTenpoSelect = P_CON_SELECT_VISIBLE Then %>
        <tr>
            <td>店舗名</td>
	        <td>：</td>
	        <td>
	            <% If apintTenpoCnt = 0 then %>
	                    &nbsp;&nbsp;<%=apstrSelTenpoData(1, 0)%>
	                    <input type="hidden" id="selTenpo_meisai" name="selTenpoMeisai" value="<%=Right("0000" & apstrSelTenpoData(0,0), 4)%>">
	            <%Else %>
	                    &nbsp;
	                    <select id="selTenpo_meisai" name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
	                        <%	For xIdx = 0 To apintTenpoCnt
	                                xVal = Right("0000" & apstrSelTenpoData(0,xIdx), 4)
	                                if cstr(xVal) = cstr(apstrSelectTenpoCd) then  %>
	                                    <option value="<%=xVal%>" selected>
						   		            <%=apstrSelTenpoData(1, xIdx)%>
						   	            </option>
					            <%	else %>
							            <option value="<%=xVal%>">
								            <%=apstrSelTenpoData(1, xIdx)%>
							            </option>
					            <%  end if %>
				            <%  Next %>
			            </select>
			     <%End If %>    
	        </td>
	    </tr>
    <%End If %>
	    <tr>
	        <td>科目名</td>
	        <td>：</td>
	        <td>&nbsp;&nbsp;<%=xstrKamokuNm %></td>
	    </tr>
    </table>
    </div>
    </div>
    <br>       
    <table width="200px">
        <%'---PDF出力ﾎﾞﾀﾝ表示 %>
        <tr>
            <td class="cell_left">
	            <img src="<% = G_CON_IMG_BTN_ALLDATA_PDF %>" id="btnPDFALL" alt="全データ出力" class="img_button"
	            onclick="asjOutputPDFAll();"/>
	        </td>
	        <td class="cell_left">
		        <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" id="btnPDFSELECT" alt="選択データ出力" class="img_button"
		        onclick="asjOutputPDFSelect(<%=apintVisibleHaisouPSelect %>,<%=apintVisibleTenpoSelect %>);"/>
	        </td>
        </tr>
    </table>

	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSystemdate%>">
	
	<input type="hidden" name="hidselMeisaiHaisouBmn">
	<input type="hidden" name="hidselMeisaiTenpo">
    <input type="hidden" name="hidselMeisaiHaisouPtn">
    
</form>
<%
End Sub

Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai() 
'*  機能概要    : 明細表示画面のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.18 新規作成 by 森川
'************************************************************************
    Dim xIdx
    Dim xBGColor
    Dim xRowIdx

    '改ヘッダー条件
    Dim xKaiHedderJoken
    '改ヘッダー比較用変数
    Dim xTenpoCD     
    Dim xKamokuCD
    Dim xSyokuzaiCD
    Dim xBumonCD
    Dim xHaisoPatternCD
    '納品日
    Dim xNohinbi
    Dim xNohinbiLbl
    
    xTenpoCD = ""
    xKamokuCD = ""
    xSyokuzaiCD = ""
    xBumonCD = ""
    xHaisoPatternCD = ""
    
    xNohinbi = ""
%>
<br>
<!-- 明細部作成 -->
<div id="divMeisai_Meisai" style="height:auto;">

<table class="tbl_radius tbl_shadow tbl_border" style="width:900px;" name = "table_Main">
<%Select Case xintOutput
    Case P_CON_OUTPUT_TENPO     '◆出力区分・店舗別の場合◆
    %>
    <table class="tbl_radius tbl_shadow tbl_border" style="width:900px;" name = "table_Header">
            <colgroup>
	            <col width="85px">
	            <col width="120px">
	            <col width="475px">
	            <col width="80px">
	            <col width="70px">
	            <col width="70px">
            </colgroup>
             <tr>
		        <td class="cell_header cell_center">納品日</td>
		        <td class="cell_header cell_center">食材コード</td>
		        <td class="cell_header cell_center">食材名称【規格】</td>
		        <td class="cell_header cell_center">入数</td>
		        <td class="cell_header cell_center">数量</td>
		        <td class="cell_header cell_center">発注単位</td>
	        </tr>
<%	    
        xRowIdx = 0
        For xIdx = 0 to ubound(apArrMeisaiData, 2)
            '--改ヘッダー条件の指定
            If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU and xintKaiPageHaisou = P_CON_NOT_KAIPAGE Then  
                '配送ﾊﾟﾀｰﾝ単位で集約なしかつ配送ﾊﾟﾀｰﾝでの改ページもない場合
                 xKaiHedderJoken = (xTenpoCD        = Cstr(apArrMeisaiData(P_CON_COL_TENPO_CD,xIdx)) _
                                and xKamokuCD       = Cstr(apArrMeisaiData(P_CON_COL_KAMOKU_CD,xIdx)) _
                                and xBumonCD        = Cstr(apArrMeisaiData(P_CON_COL_BUMON_CD,xIdx)) _
                                and xHaisoPatternCD = Cstr(apArrMeisaiData(P_CON_COL_HAISOUPATTERN_CD,xIdx)))           
             Else
                 xKaiHedderJoken = (xTenpoCD  = Cstr(apArrMeisaiData(P_CON_COL_TENPO_CD,xIdx)) _
                                and xKamokuCD = Cstr(apArrMeisaiData(P_CON_COL_KAMOKU_CD,xIdx)) _
                                and xBumonCD  = Cstr(apArrMeisaiData(P_CON_COL_BUMON_CD,xIdx)))
             End If
            
            If Not xKaiHedderJoken Then
                
                'サブヘッダーの表示                  
%>
                </table>
                <table class="tbl_radius tbl_shadow tbl_border" style="width:900px;" name = "table_SubHeader">
                    <colgroup>
	                    <col width=50%>
	                    <col width=50%>
	                </colgroup>
                    <%If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU and xintKaiPageHaisou = P_CON_NOT_KAIPAGE Then  
                    '配送ﾊﾟﾀｰﾝ単位で集約なしかつ配送ﾊﾟﾀｰﾝでの改ページもない場合%>
                        <tr>
	                        <td class="cell_field2 cell_left" nowrap colspan = "2">
			                    配送パターン名&nbsp;：&nbsp;<%=apArrMeisaiData(P_CON_COL_HAISOUPATTERN_CD,xIdx) %> &nbsp;
			                    <%=apArrMeisaiData(P_CON_COL_HAISOUPATTERN_NM,xIdx) %>
		                    </td>
	                    </tr>
                    <%End If %>
                    <tr>
		                <td class="cell_field2 cell_left" nowrap >
			                店舗名&nbsp;：&nbsp;<%=apArrMeisaiData(P_CON_COL_TENPO_CD,xIdx) %> &nbsp;
			                <%=apArrMeisaiData(P_CON_COL_TENPO_NM,xIdx) %>
		                </td>
		                <td class="cell_field2 cell_left" nowrap >
		                    <%If Cint(apArrMeisaiData(P_CON_COL_BUMON_CD,xIdx)) <> 0 Then  %>
			                    部門名&nbsp;：&nbsp;<%=apArrMeisaiData(P_CON_COL_BUMON_CD,xIdx) %> &nbsp;
			                <%Else %>
			                    部門名&nbsp;：&nbsp; &nbsp;
			                <%End If %>
			                <%=apArrMeisaiData(P_CON_COL_BUMON_NM,xIdx) %>
		                </td>
	                </tr>
	                <tr>
	                    <td class="cell_field2 cell_left" nowrap colspan = "2">
			                科目名&nbsp;：&nbsp;<%=apArrMeisaiData(P_CON_COL_KAMOKU_CD,xIdx) %> &nbsp;
			                <%=apArrMeisaiData(P_CON_COL_KAMOKU_NM,xIdx) %>
		                </td>
	                </tr>
                </table>
                <table class="tbl_radius tbl_shadow tbl_border" style="width:900px;" name = "table_Meisai">
                    <colgroup>
	                    <col width="80px">
	                    <col width="120px">
	                    <col width="480px">
	                    <col width="80px">
	                    <col width="70px">
	                    <col width="70px">
                    </colgroup>
<%      
                '比較用変数のセット
                xTenpoCD        = Cstr(apArrMeisaiData(P_CON_COL_TENPO_CD,xIdx))
                xBumonCD        = Cstr(apArrMeisaiData(P_CON_COL_BUMON_CD,xIdx))
                xKamokuCD       = Cstr(apArrMeisaiData(P_CON_COL_KAMOKU_CD,xIdx))
                xHaisoPatternCD = Cstr(apArrMeisaiData(P_CON_COL_HAISOUPATTERN_CD,xIdx))
                
                xNohinbi = ""
                xRowIdx = 0
            End If
            
            '納品日の表示制御
            If xNohinbi <> Cstr(apArrMeisaiData(P_CON_COL_NOUHIN_DAY,xIdx)) Then
                xNohinbi    = Cstr(apArrMeisaiData(P_CON_COL_NOUHIN_DAY,xIdx))
                xNohinbiLbl = apArrMeisaiData(P_CON_COL_NOUHIN_DAY,xIdx)
            Else
                xNohinbiLbl = ""
            End If
            
            xBGColor = "cell_field"	'水色
    
            if xRowIdx mod 2 = 0 then
			        '偶数行は背景色を変更
			        xBGColor = "cell_field_odd" '白
	        end if
        				
	        xRowIdx = xRowIdx + 1
%>       
            <!--明細--> 
            <tr>
                 <!-- 納品日 -->
		        <td class="<%=xBGColor%> cell_center">
			        <%= xNohinbiLbl%>
		        </td>
                <!-- 食材CD -->
		        <td class="<%=xBGColor%> cell_right">
			        <%= apArrMeisaiData(P_CON_COL_SYOKUZAI_CD,xIdx)%>
		        </td>
		        <!-- 食材名称【規格】 -->
		        <td class="<%=xBGColor%> cell_left">
			        <%= apArrMeisaiData(P_CON_COL_SYOKUZAI_KIKAKU,xIdx)%>
		        </td>
		        <!-- 入数 -->
		        <td class="<%=xBGColor%> cell_right">
			        <%= FormatNumber(apArrMeisaiData(P_CON_COL_IRISU,xIdx),3,-1,0,-1)%>
		        </td>
		        <!-- 数量 -->
		        <td class="<%=xBGColor%> cell_right">
			        <%= FormatNumber(apArrMeisaiData(P_CON_COL_SURYO,xIdx),1,-1,0,-1)%>
		        </td>
		        <!-- 単位 -->
		        <td class="<%=xBGColor%> cell_center">
			        <%= apArrMeisaiData(P_CON_COL_TANNI,xIdx)%>
		        </td>   
            </tr>
<%      Next   %>
		</table>
            
<%    Case P_CON_OUTPUT_SYOKUZAI    '◆出力区分・食材別の場合◆
    %>
        <table class="tbl_radius tbl_shadow tbl_border" style="width:900px;" name = "table_Header1">
             <colgroup>
	            <col width="115px">
	            <col width="640px">
	            <col width="68px">
	            <col width="70px">
	         </colgroup>
             <tr>
		        <td class="cell_header cell_center">食材コード</td>
		        <td class="cell_header cell_center">食材名称【規格】</td>
		        <td class="cell_header cell_center">入数</td>
		        <td class="cell_header cell_center">発注単位</td>
		     </tr>
		</table>
        <table class="tbl_radius tbl_shadow tbl_border" style="width:900px;" name = "table_Header2">
             <colgroup>
	            <col width="80px">
	            <col width="60px">
	            <col width="300px">
	            <col width="60px">
	            <col width="300px">
	            <col width="100px">
             </colgroup>
             <tr>
		        <td class="cell_header cell_center">納品日</td>
		        <td class="cell_header cell_center">店舗CD</td>
		        <td class="cell_header cell_center">店舗名称</td>
		        <td class="cell_header cell_center">部門CD</td>
		        <td class="cell_header cell_center">部門名称</td>
		        <td class="cell_header cell_center">数量</td>
	        </tr>   
        
<%      
        For xIdx = 0 to ubound(apArrMeisaiData, 2)  %>
<%            '--改ヘッダー条件の指定
            If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU and xintKaiPageHaisou = P_CON_NOT_KAIPAGE Then  
                '配送ﾊﾟﾀｰﾝ単位で集約なしかつ配送ﾊﾟﾀｰﾝでの改ページもない場合
                 xKaiHedderJoken = (xKamokuCD       = Cstr(apArrMeisaiData(P_CON_COL_KAMOKU_CD,xIdx))_
                                and xSyokuzaiCD     = Cstr(apArrMeisaiData(P_CON_COL_SYOKUZAI_CD,xIdx))_
                                and xHaisoPatternCD = Cstr(apArrMeisaiData(P_CON_COL_HAISOUPATTERN_CD,xIdx)))           
            Else
                 xKaiHedderJoken = (xKamokuCD   = Cstr(apArrMeisaiData(P_CON_COL_KAMOKU_CD,xIdx))_
                                and xSyokuzaiCD = Cstr(apArrMeisaiData(P_CON_COL_SYOKUZAI_CD,xIdx)))
            End If
            If Not xKaiHedderJoken Then
                
                'サブヘッダーの表示 %>
                </table>
                <table class="tbl_radius tbl_shadow tbl_border" style="width:900px;" name = "table_SubHeader1">
                    <%If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU and xintKaiPageHaisou = P_CON_NOT_KAIPAGE Then  
                    '配送ﾊﾟﾀｰﾝ単位で集約なしかつ配送ﾊﾟﾀｰﾝでの改ページもない場合%>
                        <tr>
	                        <td class="cell_field2 cell_left">
			                    配送パターン名&nbsp;：&nbsp;<%=Cstr(apArrMeisaiData(P_CON_COL_HAISOUPATTERN_CD,xIdx)) %> &nbsp;
			                    <%=Cstr(apArrMeisaiData(P_CON_COL_HAISOUPATTERN_NM,xIdx)) %>
		                    </td>
	                    </tr>
                    <%End If %>
                    <tr>
                        <!--科目-->
		                <td class="cell_field2 cell_left">
			                科目名&nbsp;：&nbsp;<%=Cstr(apArrMeisaiData(P_CON_COL_KAMOKU_CD,xIdx)) %> &nbsp;
			                <%=Cstr(apArrMeisaiData(P_CON_COL_KAMOKU_NM,xIdx)) %>
		                </td>
	                </tr>
	            </table>
	            <table class="tbl_radius tbl_shadow tbl_border" style="width:900px;" name = "table_SubHeader2">
                    <colgroup>
	                    <col width="120px">
	                    <col width="630px">
	                    <col width="78px">
	                    <col width="70px">
	                </colgroup>
	                <tr>
	                   <!--食材CD-->
	                   <td class="cell_field2 cell_right" nowrap >
			                <%= apArrMeisaiData(P_CON_COL_SYOKUZAI_CD,xIdx)%>
		               </td>
		               <!-- 食材名称【規格】 -->
		               <td class="cell_field2 cell_left" nowrap >
			                <%= apArrMeisaiData(P_CON_COL_SYOKUZAI_KIKAKU,xIdx)%>
		               </td>
		               <!-- 入数 -->
		               <td class="cell_field2 cell_right" nowrap >
			               <%= FormatNumber(apArrMeisaiData(P_CON_COL_IRISU,xIdx),3,-1,0,-1)%>
		               </td>
		               <!-- 単位 -->
		               <td class="cell_field2 cell_center" nowrap >
			               <%= apArrMeisaiData(P_CON_COL_TANNI,xIdx)%>
		               </td>
	                </tr>
	            </table> 
                <table class="tbl_radius tbl_shadow tbl_border" style="width:900px;" name = "table_Meisai">
                    <colgroup>
	                    <col width="80px">
	                    <col width="60px">
	                    <col width="300px">
	                    <col width="60px">
	                    <col width="300px">
	                    <col width="100px">
                     </colgroup>
                
<%      
                '比較用変数のセット
                xKamokuCD       = Cstr(apArrMeisaiData(P_CON_COL_KAMOKU_CD,xIdx))
                xSyokuzaiCD     = Cstr(apArrMeisaiData(P_CON_COL_SYOKUZAI_CD,xIdx))
                xHaisoPatternCD = Cstr(apArrMeisaiData(P_CON_COL_HAISOUPATTERN_CD,xIdx))
                
                xNohinbi = ""
                xRowIdx = 0
            End If
            
            '納品日の表示制御
            If xNohinbi <> Cstr(apArrMeisaiData(P_CON_COL_NOUHIN_DAY,xIdx)) Then
                xNohinbi    = Cstr(apArrMeisaiData(P_CON_COL_NOUHIN_DAY,xIdx))
                xNohinbiLbl = apArrMeisaiData(P_CON_COL_NOUHIN_DAY,xIdx)
            Else
                xNohinbiLbl = ""
            End If
                
            xBGColor = "cell_field"	'水色
    
            if xRowIdx mod 2 = 0 then
			    '偶数行は背景色を変更
			    xBGColor = "cell_field_odd" '白
	        end if
        				
	        xRowIdx = xRowIdx + 1
%>       
            <!--明細-->
                <tr>
                    <!-- 納品日 -->
		            <td class="<%=xBGColor%> cell_center">
			            <%= xNohinbiLbl%>
		            </td>
                    <!-- 店舗CD -->
		            <td class="<%=xBGColor%> cell_left">
			            <%= apArrMeisaiData(P_CON_COL_TENPO_CD,xIdx)%>
		            </td>
		            <!-- 店舗名称 -->
		            <td class="<%=xBGColor%> cell_left">
			            <%= apArrMeisaiData(P_CON_COL_TENPO_NM,xIdx)%>
		            </td>
		            <!-- 部門CD -->
		            <td class="<%=xBGColor%> cell_right">
		                <%If CInt(apArrMeisaiData(P_CON_COL_BUMON_CD,xIdx)) <> 0 Then%>
			                <%= apArrMeisaiData(P_CON_COL_BUMON_CD,xIdx)%>
			            <%End If %>
		            </td>
		            <!-- 部門名称 -->
		            <td class="<%=xBGColor%> cell_left">
			            <%= apArrMeisaiData(P_CON_COL_BUMON_NM,xIdx)%>
		            </td>
		            <!-- 数量 -->
		            <td class="<%=xBGColor%> cell_right">
			            <%= FormatNumber(apArrMeisaiData(P_CON_COL_SURYO,xIdx),1,-1,0,-1)%>
		            </td>   
                </tr>
           
<%      Next %>
        </table>
            
<%    Case P_CON_OUTPUT_SYOKUZAI_NOT_TENPOMEISAI    '◆出力区分・食材別（店舗明細無）の場合◆%>
             <colgroup>
	            <col width="85px">
	            <col width="110px">
	            <col width="475px">
	            <col width="80px">
	            <col width="80px">
	            <col width="70px">
            </colgroup>
             <tr>
		        <td class="cell_header cell_center">納品日</td>
		        <td class="cell_header cell_center">食材コード</td>
		        <td class="cell_header cell_center">食材名称【規格】</td>
		        <td class="cell_header cell_center">入数</td>
		        <td class="cell_header cell_center">数量</td>
		        <td class="cell_header cell_center">発注単位</td>
	        </tr>    
    <% 
        For xIdx = 0 to ubound(apArrMeisaiData, 2)
            
            If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU and xintKaiPageHaisou = P_CON_NOT_KAIPAGE Then  
                    '配送ﾊﾟﾀｰﾝ単位で集約なしかつ配送ﾊﾟﾀｰﾝでの改ページもない場合
                        If Not xHaisoPatternCD = Cstr(apArrMeisaiData(P_CON_COL_HAISOUPATTERN_CD,xIdx)) Then%>
                            <tr>
	                            <td class="cell_field2 cell_left" nowrap colspan = "6">
			                        配送パターン名&nbsp;：&nbsp;<%=Cstr(apArrMeisaiData(P_CON_COL_HAISOUPATTERN_CD,xIdx)) %> &nbsp;
			                        <%=Cstr(apArrMeisaiData(P_CON_COL_HAISOUPATTERN_NM,xIdx)) %>
		                        </td>
	                        </tr>
    <%	                    '比較用変数のセット
                            xHaisoPatternCD = Cstr(apArrMeisaiData(P_CON_COL_HAISOUPATTERN_CD,xIdx))
                            
                            xNohinbi = ""
                            xRowIdx = 0
                        End If
            End If 
            
            '納品日の表示制御
            If xNohinbi <> Cstr(apArrMeisaiData(P_CON_COL_NOUHIN_DAY,xIdx)) Then
                xNohinbi    = Cstr(apArrMeisaiData(P_CON_COL_NOUHIN_DAY,xIdx))
                xNohinbiLbl = apArrMeisaiData(P_CON_COL_NOUHIN_DAY,xIdx)
            Else
                xNohinbiLbl = ""
            End If
            
            xBGColor = "cell_field"	'水色
    
            if xRowIdx mod 2 = 0 then
			        '偶数行は背景色を変更
			        xBGColor = "cell_field_odd" '白
	        end if
        				
	        xRowIdx = xRowIdx + 1
%>       
            <!--明細--> 
            <tr>
                 <!-- 納品日 -->
		        <td class="<%=xBGColor%> cell_center">
			        <%= xNohinbiLbl%>
		        </td>
                <!-- 食材CD -->
		        <td class="<%=xBGColor%> cell_right">
			        <%= apArrMeisaiData(P_CON_COL_SYOKUZAI_CD,xIdx)%>
		        </td>
		        <!-- 食材名称【規格】 -->
		        <td class="<%=xBGColor%> cell_left">
			        <%= apArrMeisaiData(P_CON_COL_SYOKUZAI_KIKAKU,xIdx)%>
		        </td>
		         <!-- 入数 -->
		        <td class="<%=xBGColor%> cell_right">
			        <%= FormatNumber(apArrMeisaiData(P_CON_COL_IRISU,xIdx),3,-1,0,-1)%>
		        </td>
		        <!-- 数量 -->
		        <td class="<%=xBGColor%> cell_right">
			        <%= FormatNumber(apArrMeisaiData(P_CON_COL_SURYO,xIdx),1,-1,0,-1)%>
		        </td>
		        <!-- 単位 -->
		        <td class="<%=xBGColor%> cell_center">
			        <%= apArrMeisaiData(P_CON_COL_TANNI,xIdx)%>
		        </td>   
            </tr>
<%      Next        
End Select
%>
             
 </table>
 </div>

<%
End Sub

Sub asCreateJavascript_Download()
'************************************************************************
'*  関数名      : Sub asCreateJavascript_Download() 
'*  機能概要    : ダウンロード用の抽出条件をhidden項目にセットする
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.18 新規作成 by 森川
'************************************************************************
%>
<script type="text/javascript">
    $(function() {
        $("#hidSessionId").val("<%=apstrSessionID %>");
        $("#hidSystemDate").val("<%=apstrSystemdate %>");
        $("#hidDay").val("<%=xintDay %>");
        $("#hidHaiouSyuuyaku").val("<%=xintHaisouSyuuyaku %>");
        $("#hidOutputKbn").val("<%=xintOutput %>");
    }
    )
</script>
<%
End Sub
%>
