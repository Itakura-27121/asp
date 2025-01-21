<%@ Language=VBScript %>
<% Option Explicit %>
<!-- publish_UriageDenpyo.asp -->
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

<!--#INCLUDE FILE="../tjr080/const.asp"-->
<!--#INCLUDE FILE="../tjr080/default_vbs.asp"-->
<!--#INCLUDE FILE="../tjr080/meisai_ajax_function.asp"-->

<%
'************************************************************************
'*  ファイル名		: publish_UriageDenpyo.asp
'*  機能概要		: 売上伝票画面から伝票を発行する
'*  備考			: tjf060からの遷移時に使用
'*  更新履歴        : Rev 14.2.17 新規作成 by森川
'*                  : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*                  : Rev 17.9.25  No.17_040 伝票番号が不正のとき調査用ログを出力 by 松尾
'*                  : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************

	'■定数宣言
	'伝票名
	Const P_CON_DENPYO_TABLE_URIAGE         = 1     '売上伝票
	Const P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI = 2     '入出荷予定伝票
    '■変数宣言
    Dim apintAjaxShoriMode          '処理モード【1:明細表示 2:帳票出力（未発行全件） 3:ページ遷移 4:選択発行 5:売上伝票で作成分発行】
    Dim apintKensaku                '検索処理結果
    Dim xintOutputForm              '出力形式
	Dim xstrUriagebi_From           '売上日（From）
	Dim xstrUriagebi_To             '売上日（To）
    Dim xintDenpyoFilter            '伝票
    Dim xstrHaisouRouteGroup        '配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
    Dim xstrHaisouRouteGroupName    '配送ﾙｰﾄｸﾞﾙｰﾌﾟ名
    Dim xstrHaisouRoute             '配送ﾙｰﾄCD
    Dim xstrHaisouRouteName         '配送ﾙｰﾄ名
	Dim xlngKigyo                   '企業CD
	Dim xstrKigyoName               '企業名称
	'Dim xstrShiiresaki              '仕入先CD
	'Dim xstrShiiresakiName          '仕入先名称
	Dim xstrTenpo                   '店舗CD/Index
	Dim xintKamoku                  '科目CD
	Dim xstrKamokuName              '科目名称
	Dim xintOutputKubun             '出力区分
	Dim xintOutputOrder             '出力順
	Dim xintDispKamokuSum           '科目計出力
	Dim xintDispAllSum              '総計出力
	Dim xintOutputNohinMain         '納品明細書（出力対象）
	Dim xintOutputNohinSub          '納品明細書（控）（出力対象）
	Dim xintOutputInfoGyosha        '業者情報（出力情報）
	Dim xintDenpyoPublishKubun      '伝票発行
	Dim xstrHaisouPattern           '配送ﾊﾟﾀｰﾝCD
	Dim xintOutputHaisouPattern     '配送ﾊﾟﾀｰﾝ出力
	Dim xintKaiPageHaisouPattern    '配送ﾊﾟﾀｰﾝで改ページ
	Dim xShiiresakiHacchuKubun      '仕入先発注区分
    Dim apPdfOutputLoopFrom         '帳票発行時ループ回数From
    Dim apPdfOutputLoopTo           '帳票発行時ループ回数To
    Dim aplngUriagebiSearchMode     '売上日検索モード【1：対象が全て旧フォーマット(軽減税率月度開始日より前) 2：対象が全て新フォーマット(軽減税率月度開始日以降) 3：対象が新旧フォーマット(軽減税率月度開始日以降を跨ぐ)】
	
	Dim apstrReportSql(1)              '帳票発行時のSQL
    apstrReportSql(0) = ""
    apstrReportSql(1) = ""
	
	Dim xRequestDataMap
	
	'【帳票用変数】
	Dim rptServer
	Dim fName(1)
    Dim bRunSuccess(1)
    Dim iWhichRpt
    Dim bHeaderAdded	
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set xRequestDataMap = New RequestDataMap
	apstrLogName		= xRequestDataMap.GetStr("strLogName")
	aplngDenpyoNumber       = xRequestDataMap.GetLng("hidDenpyoNumber", 0)
	xlngKigyo               = xRequestDataMap.GetLng("hidKigyoCD", 0)
    xintOutputInfoGyosha    = xRequestDataMap.GetInt("hidOutputInfo_Gyosha", 0)
    xintOutputHaisouPattern = xRequestDataMap.GetInt("hidOutput_HaisouPattern", 0)
    aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BOTH
	
	'◆帳票出力条件の設定
    apintAjaxShoriMode      = P_CON_AJAX_PUBLISH_FROM_URIAGEDENPYO
    xintOutputForm          = P_CON_OUTPUT_FORM_MEISAI_SINGLE
    xstrTenpo               = 0
    xintKamoku              = 0
    xintOutputKubun         = P_CON_OUTPUT_KUBUN_FIXED
    xstrHaisouPattern       = "-999"
    
    
    apstrSessionID = Session.SessionID
    apstrWkCreateTime = cfSetDatetime()
    apstrServerName = cfGetServerName()

    'パラメータチェック
    If aplngDenpyoNumber = 0 Then
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":納品明細書出力時に伝票番号が不正のため調査ログ出力", "Error", SESSION("PROCID"))
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp", "Error", SESSION("PROCID"))
        'リクエスト情報
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":REQUEST_METHOD        ＝ " & Request.ServerVariables("REQUEST_METHOD"), "Error", SESSION("PROCID"))
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":Request.Form          ＝ " & Request.Form, "Error", SESSION("PROCID"))
        'セッション情報
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":Session.SessionID     ＝ " & Session.SessionID, "Error", SESSION("PROCID"))
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":Session(""ComType"")    ＝ " & Session("ComType"), "Error", SESSION("PROCID"))
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":Session(""ComCD"")      ＝ " & Session("ComCD"), "Error", SESSION("PROCID"))
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":Session(""BrcCD"")      ＝ " & Session("BrcCD"), "Error", SESSION("PROCID"))
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":Session(""LogonID"")    ＝ " & Session("LogonID"), "Error", SESSION("PROCID"))
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":Session(""WK_ComType"") ＝ " & Session("WK_ComType"), "Error", SESSION("PROCID"))
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":Session(""Wk_ComCd"")   ＝ " & Session("Wk_ComCd"), "Error", SESSION("PROCID"))
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":Session(""WK_BrcCD"")   ＝ " & Session("WK_BrcCD"), "Error", SESSION("PROCID"))
        'クライアント情報
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":REMOTE_ADDR           ＝ " & Request.ServerVariables("REMOTE_ADDR"), "Error", SESSION("PROCID"))
        Call csOutputLogTxt(err.number, "publish_UriageDenpyo.asp" & ":HTTP_USER_AGENT       ＝ " & Request.ServerVariables("HTTP_USER_AGENT"), "Error", SESSION("PROCID"))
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
	' 帳票出力処理
	'--------------------------------------------------	
	Call asPublishUriageDenpyo_Main()
	
	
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
	    Response.Write("data_none")
	End Select
	
	
Sub asPublishUriageDenpyo_Main()
'************************************************************************
'*  関数名      : Sub asPublishUriageDenpyo_Main()
'*  機能概要    : 帳票発行処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
    
    '情報のセット(ループ数など)
    Call asSetUriageSearchInfo()
	
	'--仕入先発注区分取得
    If Not afGetShiiresakiHacchuKubun(xShiiresakiHacchuKubun) Then
        Exit Sub
    End If
    
    '--ワークの削除
    If Not afDeleteWorkData(xintOutputForm) Then
        Exit Sub
    End If
    
    '--ワークの作成
    '電子帳簿保存伝票からデータ取得
    If Not afInsertWorkDataFromDenshiChobo(xShiiresakiHacchuKubun, xintOutputForm) Then
        Exit Sub
    End If
    'S_入出荷予定伝票・S_売上伝票からデータ取得
    If Not afInsertWorkData(xShiiresakiHacchuKubun, xintOutputForm) Then
       Exit Sub
    End If

    '情報のセット(ループ数など)
    Call asSetUriageSearchInfo()
    
    '== 操作監視履歴（検索開始）==
	if PG_KANSHI="ON" then
	    call cfSrchWriteLog(false,apstrWkCreateTime)
	end if
	
	'--伝票発行情報を更新する
    '▼▼トランザクション開始▼▼
    objConn.begintrans
    
    '--S_売上伝票HFの更新
    If Not afUpdateDenpyoPublishKubun(P_CON_DENPYO_TABLE_URIAGE, xintOutputForm) Then
        objConn.rollbacktrans	'ロールバック
        Exit Sub
    End If
    
    '--S_入出荷予定伝票HFの更新
    If Not afUpdateDenpyoPublishKubun(P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI, xintOutputForm) Then
        objConn.rollbacktrans	'ロールバック
        Exit Sub
    End If
    
    '--ワークテーブルのデータを取得
    If Not afCreateSQL_Publish_Normal() Then
        objConn.rollbacktrans	'ロールバック
        Exit Sub
    End If
    
    objConn.committrans
        '▲▲コミット▲▲
        
        
    '--帳票発行
    Call asOpenReport()
    
    '--J_電子帳簿データHF_納品明細書_仕入先・J_電子帳簿データMF_納品明細書_仕入先を登録する
    If apDenshiChoboFlg And xShiiresakiHacchuKubun < 3 Then
        '電子帳簿保存利用ユーザかつ、発注区分 < 3 (WEB(DAT),FTP,WEB)の場合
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
	
End Sub


%>
