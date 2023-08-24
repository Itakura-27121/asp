
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--include_ajax.aspファイルはRev 18.2.22で追加したインクルードファイル(include_ajax_shokuzai_preview等)にまとめました-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->             <% 'SVF帳票操作クラスファイル %>
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_preview.asp
'*  機能概要    : 帳票出力処理のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*      		: Rev 15.10.6 発注分類の開始日終了日の絞り込み判断を修正 by 森川
'*              : Rev.16.6.9 No.16_007 ホンダ開発  by 末永
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
Dim apstrMessage		'結果メッセージ（正常時は空文字）
    
    Call csCollectOperationLog("プレビュー")
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                     = apRequestDataMap.GetStr("strLogName")
    apstrPdfName                     = ""
    apstrWorkCreateDate              = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime             = apRequestDataMap.GetStr("strExeKickDateTime")
    apstrSourceId                    = apRequestDataMap.GetStr("strSourceId")
    apintFcMode                      = apRequestDataMap.GetInt("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
	apstrKitenDay                    = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apstrdateTanaoroshiDate          = cfIIf( apRequestDataMap.GetStr("selTanaoroshiDate") <> "0" , apRequestDataMap.GetStr("selTanaoroshiDate") , apRequestDataMap.GetStr("dateTanaoroshiDate") )
    apintHyojijun                    = apRequestDataMap.GetInt("hidHyojijun", apRequestDataMap.GetInt("intHyojijun", P_CON_HYOJIJUN_SHOKUZAI_CODE))
    apintShuturyokuTanni             = apRequestDataMap.GetInt("hidShuturyokuTanni", apRequestDataMap.GetInt("intShuturyokuTanni", P_CON_SHUTURYOKU_TANNI_KIGYO))
    aplngKigyoCd                     = apRequestDataMap.GetLng("lngKigyo", 0)
    apintTenpoCd                     = apRequestDataMap.GetInt("intTenpo", apintLogonTenpoCd)
    apintBumonListExistFlg           = apRequestDataMap.GetInt("hidBumonListExistFlg",0)
    apintBumonCd                     = apRequestDataMap.GetLng("intBumon", 0)
    apstrHacchuBunrui                = apRequestDataMap.GetStr("lngHacchuBunrui")
    apintDaiBunrui                   = apRequestDataMap.GetInt("intDaiBunrui", 0)
    apintChuBunrui                   = apRequestDataMap.GetInt("intChuBunrui", 0)
    apintJittanaHyojiKubun           = apRequestDataMap.GetInt("intJittanaHyojiKubun", P_CON_JITTANA_HYOJI_KUBUN_NO)
    apintJittanaMinyuryokuHyojiKubun = apRequestDataMap.GetInt("hidJittanaMinyuryokuHyojiKubun", apRequestDataMap.GetInt("intJittanaMinyuryokuHyojiKubun", P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_NO))
    apintBunruiBetuTanaoroshiKubun   = apRequestDataMap.GetInt("hidBunruiBetuTanaoroshiKubun",0)
    
    aplngMeisaiSelListCnt            = apRequestDataMap.GetLng("hidlngMeisaiSelListCnt",0)
    
    If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_KIGYO )Then
		aplngMeisaiSelCd             = apRequestDataMap.GetStrNullToDefault("lngKigyo_meisai", "")
	Else
		If( apintBumonListExistFlg = 1 AND apstrSourceId = "lngBumon_meisai")Then
			aplngMeisaiSelCd         = apRequestDataMap.GetStrNullToDefault("lngBumon_meisai", "")
		Else
			aplngMeisaiSelCd         = apRequestDataMap.GetStrNullToDefault("lngTenpo_meisai", "")
		End If
	End If
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_Preview()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON_Preview()
    Set apRequestDataMap = Nothing
    
Sub asMain_Preview()
'************************************************************************
'*  関数名      : Sub asMain_Preview()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev.16.6.9 No.16_007 ホンダ開発  by 末永
'*              : Rev 21.10.26 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
	Dim xstrWorkCreateDate  '操作監視履歴 記録用 日時
    Dim xSql
    Dim xParameterList
    Dim xWhichRpt
    Dim xobjSvfAccessor
    Dim xResultCode
    
    '直前で在庫単価計算共通バッチが実行された場合、apstrExeKickDateTime で操作監視履歴が開始済み
    xstrWorkCreateDate = cfIIf(apstrExeKickDateTime <> "", Left(apstrExeKickDateTime, 19), cfSetDatetime())
    
    '--------------------------------------------------------
    ' pdfの出力タイプを決定
    '--------------------------------------------------------
    If( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU )Then
    	apstrPdfType = P_CON_PDF_TYPE_PREVIEW1
    Else
    	apstrPdfType = P_CON_PDF_TYPE_PREVIEW2
    End If
    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
    	' プレビューボタン押下時モニターログ出力(START)
        '--------------------------------------------------------
	    Call csMonitorLog("kensakuAjax_preview.asp", "START")

	    '--------------------------------------------------------
	    ' ワーク作成
	    '--------------------------------------------------------
	    '[SVG_棚卸一覧表2015] 作成
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If      
        
		'③．検索部．出力単位 = 1（企業単位）の場合のみ、②の登録ワークをもとに企業集計処理を行う
		If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_KIGYO )Then
			'③－１．企業計レコードを登録
	    	If Not afCreateSVGTanaoroshiItiranhyo2014_KigyoKei() Then
		        Exit Sub
		    End If
		    '③－２．企業計以外のレコードを削除
	    	If Not afDeleteSVGTanaoroshiItiranhyo2014_KigyoShoKei() Then
		        Exit Sub
		    End If
		End If
		
        '--------------------------------------------------------
        ' 画面指定に応じてワークテーブルの行番号を更新
        '--------------------------------------------------------
        If Not afUpdateWork_RowNumber() Then
            Exit Sub
        End If  
		
        '--------------------------------------------------------
        ' 画面指定に応じてワークテーブルの明細罫線ﾌﾗｸﾞを更新
        '--------------------------------------------------------
        If Not afUpdateWork_MeisaiKeisenFlg() Then
            Exit Sub
        End If
		
        '--------------------------------------------------------
        ' 「合計用棚卸金額」「合計用実棚卸金額」を更新
        '--------------------------------------------------------
        If Not afUpdateWork_TanaoroshiGokei() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
    	' プレビューボタン押下時モニターログ出力(END)
        '--------------------------------------------------------
	    Call csMonitorLog("kensakuAjax_preview.asp", "END")
    Else
        '全データ出力、選択データ出力、データ出力

        '操作監視履歴に開始を記録
        If PG_KANSHI = "ON" Then
            Call cfSrchWriteLog_Param(xstrWorkCreateDate)
        End If

	End If
	
    '--------------------------------------------------------
    ' 分類別棚卸区分 取得
    '--------------------------------------------------------
    If Not afGetBunruibetuTanaoroshiKubun() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' ワーク抽出ＳＱＬ構築
    ' （ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
    '   また、SQLが長すぎるとエラーとなるため"*"を活用。）
    '--------------------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SVG_棚卸一覧表2015].*"
	xSql = xSql & "     , (RIGHT('00000000' + CONVERT(Varchar, [SVG_棚卸一覧表2015].企業CD), 8)"
	If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_KIGYO Then
		xSql = xSql & "        + RIGHT('0000' + CONVERT(Varchar, 店舗CD), 4)"
		xSql = xSql & "        + RIGHT('0000' + CONVERT(Varchar, 部門CD), 4)"
	End If
	If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
		'出力区分が"発注分類単位"の場合
		xSql = xSql & "        + RIGHT('0000000' + CONVERT(Varchar, 発注分類CD), 8)"
	End If
	xSql = xSql & "       ) AS 改ページキー"
	xSql = xSql & "  , CONVERT(Int,RIGHT('0000' + CONVERT(Varchar, 発注分類CD), 4)) AS 表示用発注分類CD "
    xSql = xSql & "  , [M_発注ｺﾝﾄﾛｰﾙ].[ｿﾌﾒﾘ使用ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [SVG_棚卸一覧表2015] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " ON [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = [SVG_棚卸一覧表2015].[企業CD]"
    xSql = xSql & " WHERE [作成日時] = '" & apstrWorkCreateDate& "'"
    xSql = xSql & " AND   [AspitID]  = '" & SESSION("AspitID") & "'"
    If( apstrSourceId = "imgSelectDataPdf" )Then
    '明細部セレクトによる絞り込み
		If( Split(aplngMeisaiSelCd,",")(0) <> 0 )Then
		    xSql = xSql & " AND [SVG_棚卸一覧表2015].[企業CD] = " & Split(aplngMeisaiSelCd,",")(0)   '企業CD
		End If
		If( apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_KIGYO)Then
		    xSql = xSql & " AND [店舗CD] = " & Split(aplngMeisaiSelCd,",")(1)   '店舗CD
		End If
    End If
	xSql = xSql & " ORDER BY "
	If( apintFcMode <> G_CON_FC_MODE_SER )Then
		xSql = xSql & "    [SVG_棚卸一覧表2015].[企業CD]"
	Else
		xSql = xSql & " CASE WHEN [SVG_棚卸一覧表2015].[企業CD] = [SVG_棚卸一覧表2015].[企業CDL] THEN 0 ELSE [SVG_棚卸一覧表2015].[企業CD] END "
	End If
	
    Select Case apintShuturyokuTanni
	Case P_CON_SHUTURYOKU_TANNI_KIGYO
    	xSql = xSql & " , 企業CDL "
	Case P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI
    	xSql = xSql & " , 企業CDL , 店舗CD , 部門CD "
	Case P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU
    	xSql = xSql & " , 企業CDL , 店舗CD , 部門CD , 発注分類CD"
    End Select    
    
    Select Case apintHyojijun
    Case P_CON_HYOJIJUN_SHOKUZAI_CODE
    	xSql = xSql & " , 企業食材CD , 行番号 "
    Case P_CON_HYOJIJUN_HACCHUBUNRUI
		xSql = xSql & " , 優先順位 , 企業食材CD , 行番号 "
    Case P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU
		xSql = xSql & " , 大分類CD , 中分類CD , 企業食材CD , 行番号 "
	End Select
    
    '--------------------------------------------------------
    ' データ存在チェック
    '--------------------------------------------------------

    xResultCode = cfIsExistData_CPT(xSql, Nothing, "asMain_Preview(kensakuAjax_preview.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Sub
    End Select


    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    Set xobjSvfAccessor = New SvfAccessor
    xobjSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
    xobjSvfAccessor.pSql = xSql
    xobjSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    xobjSvfAccessor.AddItemAssign "出力単位"         , apintShuturyokuTanni
    xobjSvfAccessor.AddItemAssign "部門表示ﾌﾗｸﾞ"     , apintBumonListExistFlg
    xobjSvfAccessor.AddItemAssign "理論値表示ﾌﾗｸﾞ"   , apintJittanaMinyuryokuHyojiKubun
	If( CDbl(apintBunruiBetuTanaoroshiKubun) = 1 AND apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU )Then
		xobjSvfAccessor.AddItemAssign "Text発注分類別出力","※発注分類別出力"
	End If
    apstrPdfName = xobjSvfAccessor.Execute()
    xWhichRpt = CLng(Request.QueryString("cboReport"))
    Call csOutputLogDebug("asMain_Preview(kensakuAjax_preview.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, apblnConst_DebugMode)
    Set xobjSvfAccessor = Nothing
    
    '操作監視履歴(検索終了)
    If PG_KANSHI="ON" Then
        Call cfSrchWriteEndLog_Param(xstrWorkCreateDate)
    End If
    
    If apstrPdfName = "" Then
        '出力エラー
        apintResultCode = G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        Call csInsErrRepLog(err.Description,err.number)
        Call csInsErrLog(1,err.Description)
    Else
        '正常終了
        apstrMessage = ""
    End If
    
End Sub


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        '"エラー: ReportServer() の実行に失敗しました。 レポートを作成できません。<br>詳細は、サーバーのアプリケーションイベントログを確認してください。"
        xMessage = MSG_ERR055
    Case G_CON_RESULT_CODE_NG
        'サーバーエラーです。
        xMessage = MSG_ERR057
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strMessage"       : "<% Response.Write xMessage %>"
,"strPdfType"       : "<% cwStr(apstrPdfType) %>"
,"strPdfName"       : "<% cwStr(apstrPdfName) %>"
}
<%
End Sub
%>
