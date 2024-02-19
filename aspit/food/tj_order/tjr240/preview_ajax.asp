<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->			<% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjr240/const.asp"-->
<!--#INCLUDE FILE="../tjr240/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : preview_ajax.asp
'*  機能概要    : 帳票出力処理のajax処理
'*  備考        : 縦の帳票も横の帳票もこのファイルで同じように処理するが、
'*              : 最終的にAjaxコールバックから呼ばれるpop_pdf.asp内で処理が分岐する
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 17.10.10 No.17_030  ソフトメリット連携時の固有データのcsvダウンロード機能追加（s-707）by 藤本
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'*              : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川	
'*              : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'************************************************************************
	'■変数宣言
	Dim xintOutputTanni     '出力単位
	
	Dim bHeaderAdded		'SendHTMLHeader内で使用するグローバル変数
	Dim apstrPdfType		'"tmf730_2":受注条件一覧(縦)、"tjr080":納品明細書(横)
	Dim apstrPdfName		'PDFファイル名
	Dim apstrMessage		'結果メッセージ（正常時は空文字）
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	'POSTされた値を取得
	'--------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintEigyoshoSelectCd       = apRequestDataMap.GetInt("idSelect_Common_EigyoshoSelectCd", 0)
	apstrNouhinbiLbl            = apRequestDataMap.GetStr("hidNouhinbiLbl")
	
	apExistTohoOrderingGroupUseFlg = apRequestDataMap.GetBool("blnExistTohoOrderingGroupUseFlg")
	apintOutputTanni		    = apRequestDataMap.GetInt("intOutputTanni", P_CON_OUTPUT_TANNI_KIGYO) 
	apEigyoshoResultFlg         = apRequestDataMap.GetBool("blnEigyoshoResultFlg")
	apintSelectEigyoshoCd		= apRequestDataMap.GetStr("idEigyoshoSelector")
	apstrKigyoCd				= apRequestDataMap.GetStr("strKigyoCd")
	apstrHaisouPatternCd		= apRequestDataMap.GetStr("strHaisouPatternCd")
	apintKaiPageHaisouPattern   = apRequestDataMap.GetInt("intKaiPageHaisouPattern", 0) 
	apdateNouhinbiFrom		    = apRequestDataMap.GetStr("dateNouhinbiFrom")
	apdateNouhinbiTo			= apRequestDataMap.GetStr("dateNouhinbiTo")
	apstrShiwakeGroupCd         = apRequestDataMap.GetStr("strShiwakeGroupCd")
	apstrShokuzaiCodeFrom		= apRequestDataMap.GetStr("strShokuzaiCodeFrom")
	apstrShokuzaiCodeTo		    = apRequestDataMap.GetStr("strShokuzaiCodeTo")
	apstrShokuzaiCode			= apRequestDataMap.GetStr("strShokuzaiCode")
	apintShokuzaiCodeMethod	    = apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	apstrShokuzaiName			= apRequestDataMap.GetStr("strShokuzaiName")
	apintJuchuKakuteiKubun      = apRequestDataMap.GetInt("intJuchuKakuteiKubun", P_CON_JUCHU_KAKUTEI_KUBUN_ONLY_MIKAKUTEI)
	apintShukeiTanni            = apRequestDataMap.GetInt("intShukeiTanni", P_CON_SHUKEI_TANNI_KIKAN)
	apintOutputMethod           = apRequestDataMap.GetInt("intOutputMethod", P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO)
	apintOutputOrder            = apRequestDataMap.GetInt("intOutputOrder", P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO)
	apintDisplayTanni           = apRequestDataMap.GetInt("intDisplayTanni", P_CON_DISPLAY_TANNI_HACCHU)
	
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
    apblnDownloadFlg            = False
	apintResultCode             = G_CON_RESULT_CODE_SUCCESSFUL  
	
	xintOutputTanni             = apintOutputTanni
	
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_KIKAN Then
	    apintOutputOrder = P_CON_OUTPUT_ORDER_NONE
	End If
	apstrMessage			= MSG_ERR001
	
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
	Call asCreateJSON_Preview()
	
Sub asMain_Preview()
'************************************************************************
'*  関数名      : Sub asMain_Preview()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
	Dim xFileName               '帳票レイアウトファイル名
	Dim xstrWorkCreateDate		'ワーク作成日時
	Dim xSql
	Dim xWhichRpt
	Dim objSvfAccessor
	
	xstrWorkCreateDate = cfSetDatetime()
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, xstrWorkCreateDate)
	End If
	
	If apstrSourceId = "" Then
	    '--------------------------------------------------------
	    ' ワークテーブル内のデータ事前削除
	    '--------------------------------------------------------
	    If Not afDeleteWork_MeisaiSearch() Then
		    Exit Sub
	    End If
    	
	    '--------------------------------------------------------
	    ' 検索結果を全てワークテーブルに登録
	    '--------------------------------------------------------
	    If Not afInsertWork_MeisaiSearch() Then
		    Exit Sub
	    End If
	Else
	    '--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 納品日FROM、納品日TO、企業店舗キーを取得
	'--------------------------------------------------------
	If Not afUpdateNouhinbi_FromTo() Then
	    Exit Sub
	End If
	
	'--------------------------------------------------------
	' 明細罫線フラグをを設定
	'--------------------------------------------------------
	If Not afUpdate_MeisaiLineFlg() Then
        Exit Sub
    End If
	
	
	'--------------------------------------------------------
	' ワーク抽出ＳＱＬ構築
	' 【注意】
	'   ワーク抽出SQLはSVFに渡すため、パラメータクエリを使わない。
	'   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
	'--------------------------------------------------------
	xSql = ""
	Select Case apintOutputMethod
	Case P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO
	    '==食材別店舗毎==
	    Call asCreateReportSQL_ShokuzaiEachTenpo(xSql)
	Case P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI
	    '==店舗別食材毎==
	    Call asCreateReportSQL_TenpoEachShokuzai(xSql)
	Case P_CON_OUTPUT_METHOD_EACH_SHOKUZAI
	    '==食材毎==
	    Call asCreateReportSQL_EachShokuzai(xSql)
	End Select
	
	
	
	'--------------------------------------------------------
	' データ存在チェック
	'--------------------------------------------------------
	Select Case cfIsExistData_Param(xSql, Nothing, "asMain_Preview(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Exit Sub
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		Exit Sub
	End Select
	
	'--------------------------------------------------------
	' 帳票出力処理実行
	'--------------------------------------------------------
	
	'--*レイアウトファイル設定*--
	Select Case apintOutputMethod
	Case P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO
	    '==食材別店舗毎==
	    Select Case apintOutputOrder
	    Case P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI
	    '--*食材、店舗、納品日
	        xFileName = "tjr240_4.xml"
	    Case Else
	    '--*納品日、食材、店舗 OR 期間集計
	        xFileName = "tjr240_2.xml"
	    End Select
	Case P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI
	    '==店舗別食材毎==
	    Select Case apintOutputOrder
	    Case P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI
	    '--*店舗、納品日、食材
	        xFileName = "tjr240_5.xml"
	    Case P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI
	    '--*店舗、食材、納品日
	        xFileName = "tjr240_6.xml"
	    Case Else
	    '--*納品日、店舗、食材 OR 期間集計
	        xFileName = "tjr240_3.xml"
	    End Select
	Case P_CON_OUTPUT_METHOD_EACH_SHOKUZAI
	    '==食材毎==
	    xFileName = "tjr240_1.xml"
	End Select
	
	Set objSvfAccessor = New SvfAccessor
	objSvfAccessor.pLayoutFileName = xFileName
	objSvfAccessor.pSql = xSql
	objSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

    
	objSvfAccessor.AddItemAssign "日付名称" , apstrNouhinbiLbl
	objSvfAccessor.AddItemAssign "受注確定区分" , apintJuchuKakuteiKubun

	apstrPdfName = objSvfAccessor.Execute()
	xWhichRpt = CInt(Request.QueryString("cboReport"))
	Call csOutputLogDebug("asMain_Preview(preview_ajax.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, apblnConst_DebugMode)
	Set objSvfAccessor = Nothing
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, xstrWorkCreateDate)
	End If
	
	If apstrPdfName = "" Then
		'出力エラー
		apstrMessage = MSG_ERR055
		Call csInsErrRepLog(err.Description,err.number)
		Call csInsErrLog(1,err.Description)
	Else
		'正常終了
		apstrMessage = ""
	End If
	
End Sub

Function afUpdate_MeisaiLineFlg()
'************************************************************************
'*  関数名      : Function afUpdate_MeisaiLineFlg
'*  機能概要    : 明細罫線フラグの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xTemp
	
	afUpdate_MeisaiLineFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [SVJ_受注予定照会2014] SET"
	xSql = xSql & " [明細罫線フラグ] = CASE TMP.明細カウント % 3 WHEN 0 THEN 1 ELSE 0 END"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT"
	xSql = xSql & " [SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[部門CD]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",DENSE_RANK() OVER "
	Select Case apintOutputMethod
	Case P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO
	'◆出力単位：【食材別・店舗毎】
	    xSql = xSql & "(PARTITION BY"
	    xSql = xSql & " [SESSIONID]"
	    xSql = xSql & ",[作成日時]"
	    Select Case apintOutputOrder
	    Case P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO
	    '--*【納品日・食材・店舗】順の場合
	        xSql = xSql & ",[納品日]"
	        xSql = xSql & ",[企業CD]"
        Case P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI	   
	    '--*【食材・店舗・納品日】順の場合
	       xSql = xSql & ",RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[店舗CD]), 4)"
	    Case Else
	    '--*【期間集計集計】
	        xSql = xSql & ",[企業CD]"
	    End Select
	    If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	       xSql = xSql & ",RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4)"
	    End If
	    xSql = xSql & ",[業者食材CD]"
	    xSql = xSql & ",[発注単位]"
	    xSql = xSql & ",[入数]"
	    xSql = xSql & " ORDER BY"
	    If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	        xSql = xSql & " RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4),"
	    End If
	    Select Case apintOutputOrder
	    Case P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO
	    '--*【納品日単位】・【納品日・食材・店舗】
	        xSql = xSql & " [納品日]"
	        xSql = xSql & ",[業者食材CD]"
	        xSql = xSql & ",[発注単位]"
	        xSql = xSql & ",[入数]"
	        xSql = xSql & ",[企業CD]"
	        xSql = xSql & ",[店舗CD]"
	    Case P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI
	    '--*【納品日単位】・【食材・店舗・納品日】
	        xSql = xSql & " [業者食材CD]"
	        xSql = xSql & ",[発注単位]"
	        xSql = xSql & ",[入数]"
	        xSql = xSql & ",[企業CD]"
	        xSql = xSql & ",[店舗CD]"
	        xSql = xSql & ",[納品日]"
	    Case Else
	    '--*【期間集計集計】
	        xSql = xSql & " [業者食材CD]"
	        xSql = xSql & ",[発注単位]"
	        xSql = xSql & ",[入数]"
	        xSql = xSql & ",[企業CD]"
	        xSql = xSql & ",[店舗CD]"
	    End Select
	        xSql = xSql & " ) AS 明細カウント"
	Case P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI
	'◆出力単位：【店舗別・食材毎】
	    xSql = xSql & "(PARTITION BY"
	    xSql = xSql & " [SESSIONID]"
	    xSql = xSql & ",[作成日時]"
	    If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	       xSql = xSql & ",RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4)"
	    End If
	    Select Case apintOutputOrder
	    Case P_CON_OUTPUT_ORDER_NOUHINBI_TENPO_SHOKUZAI, P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI
	    '--*【納品日単位】・【納品日・店舗・食材】OR 【店舗・納品日・食材】順
	        xSql = xSql & ",[納品日]"
	    Case P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI
	    '--*【納品日単位】・【店舗・食材・納品日】
	        xSql = xSql & ",[業者食材CD]"
	    End Select
        xSql = xSql & ",RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[店舗CD]), 4)"
        xSql = xSql & " ORDER BY"
	    If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	       xSql = xSql & " RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4),"
	    End If
	    Select Case apintOutputOrder
	    Case P_CON_OUTPUT_ORDER_NOUHINBI_TENPO_SHOKUZAI
	    '--*【納品日単位】・【納品日・店舗・食材】
	        xSql = xSql & " [納品日]"
	        xSql = xSql & ",[企業CD]"
	        xSql = xSql & ",[店舗CD]"
	        xSql = xSql & ",[業者食材CD]"
	    Case P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI
	    '--*【納品日単位】・【店舗・納品日・食材】
	        xSql = xSql & " [企業CD]"
	        xSql = xSql & ",[店舗CD]"
	        xSql = xSql & ",[納品日]"
	        xSql = xSql & ",[業者食材CD]"
	    Case P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI
	    '--*【納品日単位】・【店舗・食材・納品日】
	        xSql = xSql & " [企業CD]"
	        xSql = xSql & ",[店舗CD]"
	        xSql = xSql & ",[業者食材CD]"
	        xSql = xSql & ",[納品日]"
	    Case Else
	    '--*【期間集計】の場合
	        xSql = xSql & " [企業CD]"
	        xSql = xSql & ",[店舗CD]"
	        xSql = xSql & ",[業者食材CD]"
	    End Select
	    xSql = xSql & " ) AS 明細カウント"
	
	Case Else
	'◆出力単位：【(納品先に関わらず)食材毎】
	    xSql = xSql & "(PARTITION BY"
	    xSql = xSql & " [SESSIONID]"
	    xSql = xSql & ",[作成日時]"
	    If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	        xSql = xSql & ",[納品日]"
	    End If	
	    If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	       xSql = xSql & ",RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4)"
	    End If
    
        xSql = xSql & " ORDER BY"
        If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	        xSql = xSql & " [企業CD],"    
	        xSql = xSql & " [配送ﾊﾟﾀｰﾝCD],"
	    End If
	    If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	        xSql = xSql & " [納品日],"
	    End If
	    xSql = xSql & " [業者食材CD]"
	    xSql = xSql & " ) AS 明細カウント"
	End Select
	xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [納品日] <> ''"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [SVJ_受注予定照会2014].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [SVJ_受注予定照会2014].[作成日時]"
	xSql = xSql & " AND TMP.[企業CD] = [SVJ_受注予定照会2014].[企業CD]"
	xSql = xSql & " AND TMP.[店舗CD] = [SVJ_受注予定照会2014].[店舗CD]"
	xSql = xSql & " AND TMP.[部門CD] = [SVJ_受注予定照会2014].[部門CD]"
	xSql = xSql & " AND TMP.[納品日] = [SVJ_受注予定照会2014].[納品日]"
	xSql = xSql & " AND TMP.[企業食材CD] = [SVJ_受注予定照会2014].[企業食材CD]"
	xSql = xSql & " AND TMP.[配送ﾊﾟﾀｰﾝCD] = [SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	
	
	'UPDATE実行
	If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_MeisaiLineFlg(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	
	
    afUpdate_MeisaiLineFlg = True

End Function

Sub asCreateReportSQL_ShokuzaiEachTenpo(ByRef rstrSql)
'************************************************************************
'*  関数名      : Sub asCreateReportSQL_ShokuzaiEachTenpo()
'*  機能概要    : 帳票出力用SQLの作成
'*  引数        : ByRef rstrSql : 作成後のSQL(OUT)
'*  備考        : 出力方法が【食材別・店舗毎】の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by 森川
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & "SELECT"
    If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & " [納品日]"
	Else
	    xSql = xSql & " '' AS [納品日]"
	End If
	xSql = xSql & ",[業者食材CD]"
	xSql = xSql & ",[業者食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'--*【単価単位】で表示する場合
	    xSql = xSql & ",ROUND(SUM([受注予定数量]),3) AS 受注予定数量"
	Else
	'--*【発注単位】で表示する場合
        xSql = xSql & ",CASE WHEN [入数] = 0 THEN 0 ELSE ROUND(SUM([受注予定数量]) / [入数], 1) END AS 受注予定数量"
    End If
	xSql = xSql & ",[発注単位]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	    xSql = xSql & ",RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4) AS 配送ﾊﾟﾀｰﾝCD"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
	Else
	    xSql = xSql & ",0 AS 配送ﾊﾟﾀｰﾝCD"
	    xSql = xSql & ",'' AS 配送ﾊﾟﾀｰﾝ名称"
	End If
	xSql = xSql & ",[納品日FROM]"
	xSql = xSql & ",[納品日TO]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'--*【単価単位】で表示する場合
	    xSql = xSql & ",ROUND(SUM([受注予定数量]),3) AS 企業計数量"
	Else
	'--*【発注単位】で表示する場合
	    xSql = xSql & ",CASE WHEN [入数] = 0 THEN 0 ELSE ROUND(SUM([受注予定数量]) / [入数], 1) END AS 企業計数量"
	End If
	xSql = xSql & ",RIGHT('000000000000' + [業者食材CD], 13) + [業者食材名称] + [発注単位] + RIGHT ('00000000' + CONVERT( varchar, [入数]), 8) AS 食材キー"
	xSql = xSql & ",[明細罫線ﾌﾗｸﾞ]"
	xSql = xSql & ",[食材表示単位]"
	If apintOutputOrder = P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI Then
	    xSql = xSql & ",[企業店舗キー]"
	End If
    
    xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
	xSql = xSql & " AND [作成日時] = '" & apstrWorkCreateDate & "'"
	xSql = xSql & " AND [納品日] <> ''"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	
	xSql = xSql & " GROUP BY"
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & "[納品日],"
	End If
    xSql = xSql & " [業者食材CD]"
	xSql = xSql & ",[業者食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[発注単位]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	    xSql = xSql & ",[企業CD]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
	End If
	xSql = xSql & ",[納品日FROM]"
	xSql = xSql & ",[納品日TO]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[食材表示単位]"
	xSql = xSql & ",[明細罫線ﾌﾗｸﾞ]"
	If apintOutputOrder = P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI Then
	    xSql = xSql & ",[企業店舗キー]"
	End If
	xSql = xSql & " ORDER BY"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	    xSql = xSql & " RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4),"
	End If
	If apintOutputOrder = P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI Then
	    xSql = xSql & " [業者食材CD]"
	    xSql = xSql & ",[発注単位]"
	    xSql = xSql & ",[入数]"
	    xSql = xSql & ",[企業CD]"
	    xSql = xSql & ",[店舗CD]"
	    xSql = xSql & ",[納品日]"
	Else
	    If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	        xSql = xSql & " [納品日],"
	    End If
	    xSql = xSql & " [業者食材CD]"
	    xSql = xSql & ",[発注単位]"
	    xSql = xSql & ",[入数]"
	    xSql = xSql & ",[企業CD]"
	    xSql = xSql & ",[店舗CD]"
	End If
    
    rstrSql = xSql
    
End Sub

Sub asCreateReportSQL_TenpoEachShokuzai(ByRef rstrSql)
'************************************************************************
'*  関数名      : Sub asCreateReportSQL_TenpoEachShokuzai()
'*  機能概要    : 帳票出力用SQLの作成
'*  引数        : ByRef rstrSql : 作成後のSQL(OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by 森川
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & "SELECT"
    If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & " [納品日]"
	Else
	    xSql = xSql & " '' AS [納品日]"
	End If
    xSql = xSql & ",[業者食材CD]"
	xSql = xSql & ",[業者食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
    If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'--*【単価単位】で表示する場合
	    xSql = xSql & ",ROUND(SUM([受注予定数量]),3) AS 受注予定数量"
	Else
	'--*【発注単位】で表示する場合
        xSql = xSql & ",CASE WHEN [入数] = 0 THEN 0 ELSE ROUND(SUM([受注予定数量]) / [入数], 1) END AS 受注予定数量"
    End If
	xSql = xSql & ",[発注単位]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	    xSql = xSql & ",RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4) AS 配送ﾊﾟﾀｰﾝCD"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
	Else
	    xSql = xSql & ",0 AS 配送ﾊﾟﾀｰﾝCD"
	    xSql = xSql & ",'' AS 配送ﾊﾟﾀｰﾝ名称"
	End If
	xSql = xSql & ",[納品日FROM]"
	xSql = xSql & ",[納品日TO]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[食材表示単位]"
	xSql = xSql & ",[明細罫線ﾌﾗｸﾞ]"
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & ",RIGHT('000000000000' + [業者食材CD], 13) + [業者食材名称] AS 食材キー"
	End If

    xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
	xSql = xSql & " AND [作成日時] = '" & apstrWorkCreateDate & "'"
	xSql = xSql & " AND [納品日] <> ''"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	
	xSql = xSql & " GROUP BY"
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & "[納品日],"
	End If
    xSql = xSql & " [業者食材CD]"
	xSql = xSql & ",[業者食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[発注単位]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	    xSql = xSql & ",[企業CD]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
	End If
	xSql = xSql & ",[納品日FROM]"
	xSql = xSql & ",[納品日TO]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[食材表示単位]"
	xSql = xSql & ",[明細罫線ﾌﾗｸﾞ]"
	
	xSql = xSql & " ORDER BY"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	    xSql = xSql & " RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4),"
	End If
	Select Case apintOutputOrder
	Case P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI
	'--*店舗、納品日、食材
	    xSql = xSql & " [企業CD]"
	    xSql = xSql & ",[店舗CD]"
	    xSql = xSql & ",[納品日]"
	    xSql = xSql & ",[業者食材CD]"
	Case P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI
	'--*店舗、食材、納品日
	    xSql = xSql & " [企業CD]"
	    xSql = xSql & ",[店舗CD]"
	    xSql = xSql & ",[業者食材CD]"
	    xSql = xSql & ",[納品日]"
	Case Else
	'--*納品日、店舗、食材 OR 期間集計
	    If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	        xSql = xSql & "[納品日],"
	    End If
	    xSql = xSql & " [企業CD]"
	    xSql = xSql & ",[店舗CD]"
	    xSql = xSql & ",[業者食材CD]"
	End Select


    rstrSql = xSql
    
End Sub

Sub asCreateReportSQL_EachShokuzai(ByRef rstrSql)
'************************************************************************
'*  関数名      : Sub asCreateReportSQL_EachShokuzai()
'*  機能概要    : 帳票出力用SQLの作成
'*  引数        : ByRef rstrSql : 作成後のSQL(OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by 森川
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & "SELECT"
    If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & " [納品日]"
	Else
	    xSql = xSql & " '' AS [納品日]"
	End If
	xSql = xSql & ",[業者食材CD]"
	xSql = xSql & ",[業者食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'--*【単価単位】で表示する場合
	    xSql = xSql & ",ROUND(SUM([受注予定数量]),3) AS 受注予定数量"
	Else
	'--*【発注単位】で表示する場合
        xSql = xSql & ",CASE WHEN [入数] = 0 THEN 0 ELSE ROUND(SUM([受注予定数量]) / [入数], 1) END AS 受注予定数量"
    End If
	xSql = xSql & ",[発注単位]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	    xSql = xSql & ",RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4) AS 配送ﾊﾟﾀｰﾝCD"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
	Else
	    xSql = xSql & ",0 AS 配送ﾊﾟﾀｰﾝCD"
	    xSql = xSql & ",'' AS 配送ﾊﾟﾀｰﾝ名称"
	End If
	xSql = xSql & ",[納品日FROM]"
	xSql = xSql & ",[納品日TO]"
	xSql = xSql & ",[食材表示単位]"
	xSql = xSql & ",[明細罫線ﾌﾗｸﾞ]"
	
	
	xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
	xSql = xSql & " AND [作成日時] = '" & apstrWorkCreateDate & "'"
	xSql = xSql & " AND [納品日] <> ''"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	
	xSql = xSql & " GROUP BY"
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & "[納品日],"
	End If
    xSql = xSql & " [業者食材CD]"
	xSql = xSql & ",[業者食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[発注単位]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	    xSql = xSql & ",[企業CD]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
	End If
	xSql = xSql & ",[納品日FROM]"
	xSql = xSql & ",[納品日TO]"
	xSql = xSql & ",[食材表示単位]"
	xSql = xSql & ",[明細罫線ﾌﾗｸﾞ]"
	
	xSql = xSql & " ORDER BY"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	    xSql = xSql & " RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4),"
	End If
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & " [納品日],"
	End If
	xSql = xSql & " [業者食材CD]"
	
	rstrSql = xSql

End Sub


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by 森川
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strMessage" : "<% = apstrMessage %>",
"strPdfName" : "<% = apstrPdfName %>",
"strPdfType" : "<% = apstrPdfType %>"
}
<%
End Sub
%>
