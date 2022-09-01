<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tmfj70/const.asp"-->
<!--#INCLUDE FILE="../tmfj70/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmfj70/meisai_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 15.6.5 No.15_020 食材管理設定項目追加 対応 by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 22.7.14  V2A9-410 【保守対応】食材管理設定マスタのタイムアウトエラーについて by 松尾
'*				: Rev 22.8.26 V2A9-352 食材管理設定マスタへのDL/UL機能の追加 by大隈 
'************************************************************************
    Dim apstrKitenDay           '基点日
    Dim apTenpoMeisho           '店舗名称
    Dim apGyotaiMeisho          '業態名称
    Dim apintSetteiTanni		'設定単位
    Dim apintToriatukaiShokuzai '取扱食材
    Dim apintHacchuShienKbn		'発注支援区分

    Dim apHacchutenSuryouPatternCd		  '発注点数量ﾊﾟﾀｰﾝ
    Dim apHacchutenSuryouPatternMeisho 	  '発注点数量ﾊﾟﾀｰﾝ名称
    Dim apHacchuShienFukugouSetteiKubun   '発注支援複合設定区分
    Dim apintGyotaiSettei       '業態設定
    Dim apKijunNissu            '基準日数
    Dim apKijunUriageKingaku    '基準売上金額
    Dim apTenpoCd               '店舗CD
    Dim apGyotaiCode            '業態CD
    
    Dim apintShienKubun_Ikkatu  '発注支援方式 一括設定
    Dim apintTeiryouNyuryokuTanni   '定量入力単位(1:単価単位 2:発注単位)
    Dim apTmpHacchuKubunCode        '発注支援方式判定用
	Dim apParameter 
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrKitenDay				= apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apTenpoMeisho               = apRequestDataMap.GetStr("idTenpoMeisho")
    apGyotaiMeisho              = apRequestDataMap.GetStr("idGyotaiMeisho")
    apHacchuShienFukugouSetteiKubun     = apRequestDataMap.GetInt("idHacchuShienFukugouSetteiKubun",0)
  
    apintHacchuShienKbn					= apRequestDataMap.GetInt("hidHacchuShienKbn",apRequestDataMap.GetInt("selHacchuShienKbn",P_CON_SEL_HACCHU_SHIEN_SYUKAN))
    apHacchutenSuryouPatternCd 			= apRequestDataMap.GetInt("hidHacchuSuryouPattern",apRequestDataMap.GetInt("selHacchuSuryouPattern",0))
    apHacchuTenSuryouPatternCnt			= apRequestDataMap.GetInt("intHacchuTenSuryouPatternCnt",0)
    apHacchutenSuryouPatternMeisho		= apRequestDataMap.GetStr("idHacchutenSuryouPattern")
    apParameter                         = apRequestDataMap.GetStr("idParameter")
    apintSetteiTanni			= apRequestDataMap.GetLng("hidSetteiTanni",apRequestDataMap.GetLng("rdoSetteiTanni",P_CON_RDO_SETTEITANNI_TENPO))
    
    If( Cstr(Session("Wk_ComType")) = CON_HONBU )Then
	    Select Case apintSetteiTanni
	    Case P_CON_RDO_SETTEITANNI_GYOTAI
			aplngSelTenpoCd			    = apRequestDataMap.GetLng("idTenpoSelector", 0)
			aplngSelGyotaiCd			= apRequestDataMap.GetLng("idGyotaiCd",apRequestDataMap.GetLng("idGyotaiSelector", 0))
			apstrSelHacchuBunrui		= apRequestDataMap.GetStr("idHacchuBunruiSelector_Gyotai")
			apstrShiiresakiCd			= apRequestDataMap.GetLng("idShiiresakiSelector", 0)
	    Case P_CON_RDO_SETTEITANNI_TENPO 
			aplngSelTenpoCd			    = apRequestDataMap.GetLng("idTenpoSelector", 0)
			aplngSelGyotaiCd			= apRequestDataMap.GetLng("idGyotaiCd",apRequestDataMap.GetLng("idGyotaiSelector", 0))
			apstrSelHacchuBunrui		= apRequestDataMap.GetStr("idHacchuBunruiSelector_Tenpo")
			apstrShiiresakiCd			= apRequestDataMap.GetLng("idShiiresakiSelector_tenpo", 0)
	    End Select
	Else
			aplngSelTenpoCd			    = CInt(Session("Wk_BrcCd"))
			aplngSelGyotaiCd			= 0
			apstrSelHacchuBunrui		= apRequestDataMap.GetStr("idHacchuBunruiSelector_Tenpo")
			apstrShiiresakiCd			= apRequestDataMap.GetLng("idShiiresakiSelector_tenpo", 0)
	End If

	aplngSelDaiBunrui			= apRequestDataMap.GetLng("idDaiBunruiSelector", 0)
	aplngSelChuBunrui			= apRequestDataMap.GetLng("idChuBunruiSelector", 0)

	apintToriatukaiShokuzai     = apRequestDataMap.GetInt("rdoToriatukaiShokuzai", P_CON_RDO_TORIATUKAI_SHOKUZAI_TORIATUKAICHU)
	
	apstrCodeFrom		        = apRequestDataMap.GetStrNullToDefault("hidCodeFrom",apRequestDataMap.GetStr("strCodeFrom"))
	apstrCodeTo		            = apRequestDataMap.GetStrNullToDefault("hidCodeTo" ,apRequestDataMap.GetStr("strCodeTo"))
	apstrCode		            = apRequestDataMap.GetStr("strCode")
	apintCodeMethod	            = apRequestDataMap.GetInt("intShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	apstrName			        = apRequestDataMap.GetStr("strShokuzaiMeisho")
	apintSettei	                = apRequestDataMap.GetInt("rdoSettei", P_CON_RDO_SETTEI_ZENKEN)

    '発注支援複合設定区分が１(ON)かつ店舗単位の場合、業態設定を取得
	If(apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO) Then
        apintGyotaiSettei	                = apRequestDataMap.GetInt("rdoGyotaiSettei", P_CON_RDO_SETTEI_ZENKEN)
    End If
    
    apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apintShienKubun_Ikkatu		= apRequestDataMap.GetInt("intShienKubun_Ikkatu", 9)
    apintTeiryouNyuryokuTanni	= apRequestDataMap.GetInt("hidTeiryoNyuryokuTanni",apRequestDataMap.GetInt("rdoTeiryoNyuryokuTanni", 0))

	apintResultCode             = G_CON_RESULT_CODE_SUCCESSFUL


	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
		
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	If     apParameter =1 Then
        Call asMain_MeisaiSearch()
    ElseIf apParameter =2 Then
        Call asMain_MeisaiSearch()
    ElseIf apParameter =3 Then
        Call asCsvDownload()
    End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
    If apParameter =1 Then
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
		Call asCreateHtml_MeisaiSearch()
    Case Else
	    Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
    End Select
	Set apRequestDataMap = Nothing
    END If
	'--------------------------------------------------------
	' エラー処理
	'--------------------------------------------------------
    If apParameter =3 Then
    	Response.Clear()
	If agResult = false Then
        'ダウンロード可否判定用に件数を戻す
        Response.Write xListCnt
    End If
    End If
    
	Response.end
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
	
    If Cstr(Session("Wk_ComType")) = CON_HONBU Then
        '選択店舗表示順から店舗CDを取得する
        apTenpoCd = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngSelTenpoCd, apblnConst_DebugMode)
    Else
        'セッションの店舗CDを使用
        apTenpoCd = CInt(Session("Wk_BrcCd"))

        '店舗名称を取得
	    If Not afGetTenpoMeisho() Then
		    Exit Sub
	    End If
    End If

    '発注支援複合設定区分=1（ON）かつ、設定単位=店舗単位の時
    If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
        '業態CDを取得
	    If Not afGetGyotaiCode() Then
	        Exit Sub
	    End If
    End If
	
	If apstrSourceId = "" Then
		'--------------------------------------------------------
		' 発注点発注方式かつ発注点ﾊﾟﾀｰﾝが1件もない場合、処理を抜ける
		'--------------------------------------------------------
		If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN AND apHacchuTenSuryouPatternCnt <= 0 )Then
			apintResultCode = P_CON_RESULT_CODE_NO_PATTERN
			Exit Sub
		End If
		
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
	' M_発注支援基本設定を取得
	'--------------------------------------------------------
	If apstrSourceId = "" Then
	    If Not afGetM_HattyuShienKihonSettei() Then
		    Exit Sub
	    End If
	Else
        apKijunNissu = apRequestDataMap.GetStr("KijunNissu")
        apKijunUriageKingaku = apRequestDataMap.GetStr("KijunUriageKingaku")
	End If

	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If

	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
	End If
	
End Sub

Function afGetGyotaiCode()
'************************************************************************
'*  関数名      : Function afGetGyotaiCode
'*  機能概要    : 業態CDを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.6.10 新規作成  by 白水
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xlngRecordCnt			'表示レコード件数
	Dim xarrRecordTbl()			'表示レコード配列

	afGetGyotaiCode = False
	
	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "     M_店舗.業態CD  "
    xSql = xSql & "FROM M_店舗 "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_店舗.企業CD = ? "
    xSql = xSql & "    AND M_店舗.店舗CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
	Call xParameterList.AddNumeric(apTenpoCd, 4, 0)		    '店舗CD

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngRecordCnt, xarrRecordTbl, "afGetGyotaiCode(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        apGyotaiCode = xarrRecordTbl(0, 0)
	End Select
	
	Set xParameterList = Nothing
	
	afGetGyotaiCode = True
	
End Function

Function afGetTenpoMeisho()
'************************************************************************
'*  関数名      : Function afGetTenpoMeisho
'*  機能概要    : 店舗名称を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xlngRecordCnt			'表示レコード件数
	Dim xarrRecordTbl()			'表示レコード配列

	afGetTenpoMeisho = False
	
	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "     M_店舗.店舗名称  "
    xSql = xSql & "FROM M_店舗 "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_店舗.企業CD = ? "
    xSql = xSql & "    AND M_店舗.店舗CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
	Call xParameterList.AddNumeric(apTenpoCd, 4, 0)		    '店舗CD

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngRecordCnt, xarrRecordTbl, "afGetTenpoMeisho(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        apTenpoMeisho = xarrRecordTbl(0, 0)
	End Select
	
	Set xParameterList = Nothing
	
	afGetTenpoMeisho = True
	
End Function



Function afIsExistHacchutenPatternCode()
'************************************************************************
'*  関数名      : Sub afIsExistHacchutenPatternCode()
'*  機能概要    : 発注点数量パターン データ取得
'*  引数        : 無し
'*  備考        : apHacchuTenSuryouPatternCnt , apHacchuTenSuryouPatternTbl にそれぞれデータ格納
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
Dim xSql
Dim xParameterList
	
	afGetHacchuTenSuryouPattern = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     企業CD "
	xSql = xSql & "    ,発注点数量ﾊﾟﾀｰﾝCD "
	xSql = xSql & "    ,発注点数量ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & " FROM M_発注点数量パターン "
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apHacchuTenSuryouPatternCnt, apHacchuTenSuryouPatternTbl, "afGetHacchuTenSuryouPattern(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select

    Set xParameterList = Nothing
    
	afGetHacchuTenSuryouPattern = True
End Function



Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WM_食材管理設定2014] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	Dim xFukugoTenpoCount
	Dim xFukugoTenpoCountTo
	Dim apSetteiTanni
    Dim apSettei

    '共通SQL関数用
    Dim xObjArgument
    
    Dim xStrTenpoAndGyotaiShiborikomi
    Dim xStrHacchuShienHoushikiNumberList
	
	afInsertWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	
    '共通SQL関数用オブジェクト生成
	If( apintSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
	    Set xObjArgument = New Argument_KigyoGyotaiShokuzai	
	Else		
	    Set xObjArgument = New Argument_TenpoShiyoShokuzai	
        xObjArgument.Select_BaikaItem = True
	End If
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
	
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WM_食材管理設定2014] "
	xSql = xSql & "([作成日時]"
	xSql = xSql & ",[SESSIONID]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[部門CD]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[企業食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[発注支援計算方法]"
	xSql = xSql & ",[発注定量]"
	xSql = xSql & ",[単価単位]"
	xSql = xSql & ",[発注入数]"
	xSql = xSql & ",[発注単位]"
	
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & ",[発注点]"
	xSql = xSql & ",[適正在庫数]"
	xSql = xSql & ",[発注定量_単価単位]"
	xSql = xSql & ",[行番号] " 
	xSql = xSql & ",[他発注点数量ﾊﾟﾀｰﾝ有無] " 
    xSql = xSql & ",[単価] "
	xSql = xSql & ") "

    apSetteiTanni = apintSetteiTanni
    'ループ回数設定
    xFukugoTenpoCountTo = 0

    '発注支援複合設定区分=1（ON）かつ、設定単位=店舗単位の場合
    If(apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO)Then
        '業態設定が「設定済み」と業態設定が「全件」かつ店舗設定が「未設定」or「全件」の時のみループする
        Select Case apintGyotaiSettei
        Case P_CON_RDO_SETTEI_SETTEIZUMI   '設定済
                xFukugoTenpoCountTo = 1
        Case P_CON_RDO_SETTEI_ZENKEN       '全件
            Select Case apintSettei
            Case P_CON_RDO_SETTEI_MISETTEI, P_CON_RDO_SETTEI_ZENKEN    '未設定,全件
                xFukugoTenpoCountTo = 1
            End Select 
        End Select
        
    End If

    For xFukugoTenpoCount = 0 To xFukugoTenpoCountTo
        'ループ時は業態設定の食材データ→店舗設定の食材データの順でデータを取得
        If( xFukugoTenpoCountTo = 1)Then
            If( xFukugoTenpoCount = 0 )Then
                apSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI
                xSql = xSql & "SELECT  "
                xSql = xSql & " [WK_店舗食材一覧].[作成日時]"
                xSql = xSql & ",[WK_店舗食材一覧].[SESSIONID]"
                xSql = xSql & ",[WK_店舗食材一覧].[企業CD]"
                xSql = xSql & ",ISNULL([WK_業態食材一覧].[業態CD], [WK_店舗食材一覧].[業態CD]) AS 業態CD"
                xSql = xSql & ",ISNULL([WK_業態食材一覧].[店舗CD], [WK_店舗食材一覧].[店舗CD]) AS 店舗CD"
                xSql = xSql & ",[WK_店舗食材一覧].[部門CD]"
                xSql = xSql & ",[WK_店舗食材一覧].[企業食材CD]"
                xSql = xSql & ",[WK_店舗食材一覧].[企業食材名称]"
                xSql = xSql & ",[WK_店舗食材一覧].[規格]"
                xSql = xSql & ",ISNULL([WK_業態食材一覧].[発注支援計算方法], [WK_店舗食材一覧].[発注支援計算方法]) AS 発注支援計算方法"
                xSql = xSql & ",ISNULL([WK_業態食材一覧].[発注定量], [WK_店舗食材一覧].[発注定量]) AS 発注定量"
                xSql = xSql & ",[WK_店舗食材一覧].[単価単位名称]"
                xSql = xSql & ",ISNULL([WK_業態食材一覧].[発注入数], [WK_店舗食材一覧].[発注入数]) AS 発注入数"
                xSql = xSql & ",[WK_店舗食材一覧].[発注単位名称]"
                xSql = xSql & ",ISNULL([WK_業態食材一覧].[発注点数量ﾊﾟﾀｰﾝCD], [WK_店舗食材一覧].[発注点数量ﾊﾟﾀｰﾝCD]) AS 発注点数量ﾊﾟﾀｰﾝCD"
                xSql = xSql & ",ISNULL([WK_業態食材一覧].[発注点数量ﾊﾟﾀｰﾝ名称], [WK_店舗食材一覧].[発注点数量ﾊﾟﾀｰﾝ名称]) AS 発注点数量ﾊﾟﾀｰﾝ名称"
                xSql = xSql & ",ISNULL([WK_業態食材一覧].[発注点], [WK_店舗食材一覧].[発注点]) AS 発注点"
                xSql = xSql & ",ISNULL([WK_業態食材一覧].[適正在庫数], [WK_店舗食材一覧].[適正在庫数]) AS 適正在庫数"
                xSql = xSql & ",ISNULL([WK_業態食材一覧].[発注定量_単価単位], [WK_店舗食材一覧].[発注定量_単価単位]) AS 発注定量_単価単位"
                xSql = xSql & ",[WK_店舗食材一覧].[行番号] " 
                xSql = xSql & ",[WK_店舗食材一覧].[他発注点数量ﾊﾟﾀｰﾝ有無] " 
                xSql = xSql & ",[WK_店舗食材一覧].[単価] "
                xSql = xSql & "FROM (  "
            Else
                xSql = xSql & ") AS WK_業態食材一覧 "
                xSql = xSql & "RIGHT JOIN (  "
                apSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO
            End If
        End If


	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [作成日時]"
	xSql = xSql & ",? AS [SESSIONID]"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
    
    xSql = xSql & ",[WK_食材一覧].[企業CD]"
    
    If( apSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & ",[WK_食材一覧].[業態CD]"
		xSql = xSql & ",0 AS [店舗CD]"
	Else
		xSql = xSql & ",0 AS [業態CD]"
		xSql = xSql & ",[WK_食材一覧].[店舗CD]"
	End If
	xSql = xSql & ",0 AS 部門CD "
	xSql = xSql & ",[WK_食材一覧].[企業食材CD]"
	xSql = xSql & ",[WK_食材一覧].[企業食材名称]"
	xSql = xSql & ",[WK_食材一覧].[規格]"
	xSql = xSql & ",ISNULL(M_食材管理設定.発注支援計算方法, ISNULL( 食材発注支援計算方法 , 0 )) AS 発注支援計算方法"
	xSql = xSql & ",ISNULL(M_食材管理設定.発注定量,0) AS 発注定量"
    If( apSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
    	xSql = xSql & "," & afGetSqlGyosyaOrKigyoForGyotai("TEMP_単価単位.単位名称" , "TEMP_単価単位_本部.単位名称") & " AS 単価単位名称"
    	xSql = xSql & "," & afGetSqlGyosyaOrKigyoForGyotai("ISNULL([WK_食材一覧].[発注入数],0)" , "ISNULL([WK_食材一覧].[本部入数],0)") & " AS 発注入数"
    	xSql = xSql & "," & afGetSqlGyosyaOrKigyoForGyotai("TEMP_発注単位.単位名称" , "TEMP_発注単位_本部.単位名称") & " AS 発注単位名称"
	Else
    	xSql = xSql & "," & afGetSqlGyosyaOrKigyoForTenpo("TEMP_単価単位.単位名称" , "TEMP_単価単位_本部.単位名称") & " AS 単価単位名称"
    	xSql = xSql & "," & afGetSqlGyosyaOrKigyoForTenpo("ISNULL([WK_食材一覧].[発注入数],0)" , "ISNULL([WK_食材一覧].[本部入数],0)") & " AS 発注入数"
    	xSql = xSql & "," & afGetSqlGyosyaOrKigyoForTenpo("TEMP_発注単位.単位名称" , "TEMP_発注単位_本部.単位名称") & " AS 発注単位名称"	
	End If
	
	If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
		xSql = xSql & ",M_発注点数量ﾊﾟﾀｰﾝ.発注点数量ﾊﾟﾀｰﾝCD"
		xSql = xSql & ",M_発注点数量ﾊﾟﾀｰﾝ.発注点数量ﾊﾟﾀｰﾝ名称"
		xSql = xSql & ",M_食材管理設定.[発注点]"
		xSql = xSql & ",M_食材管理設定.[適正在庫数]"
	Else
		xSql = xSql & ",0 AS 発注点数量ﾊﾟﾀｰﾝCD"
		xSql = xSql & ",'' AS 発注点数量ﾊﾟﾀｰﾝ名称"
		xSql = xSql & ",0 AS [発注点]"
		xSql = xSql & ",0 AS [適正在庫数]"
	End If
	xSql = xSql & ",M_食材管理設定.発注定量_単価単位"
	
    If apstrSelHacchuBunrui <> "0" Then
	   	xSql = xSql & ",DENSE_RANK() OVER (ORDER BY 優先順位 , [WK_食材一覧].企業食材CD ) AS 行番号 "
    Else
        If( apSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
	    	xSql = xSql & ",DENSE_RANK() OVER (ORDER BY [WK_食材一覧].企業CD , [WK_食材一覧].業態CD , [WK_食材一覧].企業食材CD ) AS 行番号 "
	    Else
		    xSql = xSql & ",DENSE_RANK() OVER (ORDER BY [WK_食材一覧].企業CD , [WK_食材一覧].店舗CD , [WK_食材一覧].企業食材CD ) AS 行番号 "
	    End If
    End If

	xSql = xSql & ",CASE WHEN 他発注点数量ﾊﾟﾀｰﾝ数 > 0 THEN 1 ELSE 0 END AS 他発注点数量ﾊﾟﾀｰﾝ有無 "
    xSql = xSql & afGetSqlShokuzaiTanka(apSetteiTanni)
    	
    If( apSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
    	xSql = xSql & " FROM ( " & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument) & ") AS WK_食材一覧"
    Else
		xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧"
	End If

    xSql = xSql & "    LEFT JOIN M_企業食材 "
    xSql = xSql & "        ON WK_食材一覧.企業CD     = M_企業食材.企業CD "
    xSql = xSql & "       AND WK_食材一覧.企業食材CD = M_企業食材.企業食材CD "
	
    xSql = xSql & "    LEFT JOIN M_単位 AS TEMP_単価単位 "
    xSql = xSql & "        ON WK_食材一覧.単価単位 = TEMP_単価単位.単位CD "
    xSql = xSql & "    LEFT JOIN M_単位 AS TEMP_発注単位 "
    xSql = xSql & "        ON WK_食材一覧.発注単位 = TEMP_発注単位.単位CD "

    xSql = xSql & "    LEFT JOIN M_単位 AS TEMP_単価単位_本部 "
    xSql = xSql & "        ON WK_食材一覧.本部在庫単位 = TEMP_単価単位_本部.単位CD "
    xSql = xSql & "    LEFT JOIN M_単位 AS TEMP_発注単位_本部 "
    xSql = xSql & "        ON WK_食材一覧.本部発注単位 = TEMP_発注単位_本部.単位CD "
    
	xSql = xSql & "  LEFT JOIN ("
	xSql = xSql & "    SELECT 企業CD , 業態CD , 店舗CD , 部門CD , 企業食材CD , MAX(発注支援計算方法) AS 食材発注支援計算方法 "
    '発注点数量ﾊﾟﾀｰﾝﾘｽﾄを選択している場合、他の発注点数量ﾊﾟﾀｰﾝ数を取得
    If(  apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN AND apHacchutenSuryouPatternCd <> 0 )Then
	    xSql = xSql & "     , SUM(CASE WHEN 発注点数量ﾊﾟﾀｰﾝCD <> ? THEN 1 ELSE 0 END) AS 他発注点数量ﾊﾟﾀｰﾝ数 "
    	Call xParameterList.AddNumeric(apHacchutenSuryouPatternCd, 4, 0)                      '発注点数量パターンCD
	Else
	    xSql = xSql & "     , 0 AS 他発注点数量ﾊﾟﾀｰﾝ数 "
	End If
	xSql = xSql & "    FROM M_食材管理設定"
	xSql = xSql & "    GROUP BY 企業CD , 業態CD , 店舗CD , 部門CD , 企業食材CD ) AS 食材単位発注支援計算方法"
	xSql = xSql & "    ON WK_食材一覧.企業CD = 食材単位発注支援計算方法.企業CD"
    If( apSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & "    AND WK_食材一覧.業態CD = 食材単位発注支援計算方法.業態CD "
		xSql = xSql & "    AND 食材単位発注支援計算方法.店舗CD = 0 "
    Else
		xSql = xSql & "    AND WK_食材一覧.店舗CD = 食材単位発注支援計算方法.店舗CD "
		xSql = xSql & "    AND 食材単位発注支援計算方法.業態CD = 0 "
	End If
	xSql = xSql & "    AND 食材単位発注支援計算方法.部門CD = 0 "
	xSql = xSql & "    AND WK_食材一覧.企業食材CD = 食材単位発注支援計算方法.企業食材CD"
    
	If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
		xSql = xSql & "  LEFT JOIN M_発注点数量ﾊﾟﾀｰﾝ"
		xSql = xSql & "    ON WK_食材一覧.企業CD = M_発注点数量ﾊﾟﾀｰﾝ.企業CD"
	End If
	
	xSql = xSql & "    LEFT JOIN M_食材管理設定"
	xSql = xSql & "        ON WK_食材一覧.企業CD = M_食材管理設定.企業CD"
    If( apSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & "        AND WK_食材一覧.業態CD = M_食材管理設定.業態CD"
		xSql = xSql & "        AND M_食材管理設定.店舗CD = 0"
    Else
		xSql = xSql & "        AND WK_食材一覧.店舗CD = M_食材管理設定.店舗CD"
		xSql = xSql & "        AND M_食材管理設定.業態CD = 0"
	End If
	xSql = xSql & "        AND M_食材管理設定.部門CD = 0 "
	xSql = xSql & "        AND WK_食材一覧.企業食材CD = M_食材管理設定.企業食材CD"
	If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then  'パターンCDと紐づく場合のみ紐づける
		xSql = xSql & "        AND M_食材管理設定.発注点数量ﾊﾟﾀｰﾝCD = M_発注点数量ﾊﾟﾀｰﾝ.発注点数量ﾊﾟﾀｰﾝCD "
	End If


    '発注分類CD(業態CD4桁+店舗CD4桁+発注分類CD4桁)
    If apstrSelHacchuBunrui <> "0" Then
        Dim xIntSelHacchuBunruiGyotaiCode   '選択した発注分類の業態CD
        Dim xIntSelHacchuBunruiTenpoCode    '選択した発注分類の店舗CD
        Dim xIntSelHacchuBunruiCode         '選択した発注分類の発注分類CD
	    Select Case apintSetteiTanni
	    Case P_CON_RDO_SETTEITANNI_GYOTAI
	        xIntSelHacchuBunruiGyotaiCode = aplngSelGyotaiCd
	        xIntSelHacchuBunruiTenpoCode = 0
	        xIntSelHacchuBunruiCode = apstrSelHacchuBunrui
	    Case P_CON_RDO_SETTEITANNI_TENPO 
	        xIntSelHacchuBunruiGyotaiCode = Cint(Left(apstrSelHacchuBunrui,4))
	        xIntSelHacchuBunruiTenpoCode = Cint(Mid(apstrSelHacchuBunrui,5,4))
	        xIntSelHacchuBunruiCode = Cint(Right(apstrSelHacchuBunrui,4))
	    End Select
		
		If( apSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		
    		'発注分類(業態発注分類)
            xSql = xSql & "    INNER JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ  "
            xSql = xSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = WK_食材一覧.企業CD  "
            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = WK_食材一覧.業態CD "
            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = WK_食材一覧.企業食材CD  "
            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ? "
            Call xParameterList.AddNumeric(xIntSelHacchuBunruiCode, 4, 0)                      '発注分類CD
	    Else
	        If xIntSelHacchuBunruiTenpoCode <> 0 Then
	            '発注分類(店舗発注分類)
	            xSql = xSql & "    INNER JOIN M_ｵｰﾀﾞﾌﾞｯｸ "
	            xSql = xSql & "        ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = WK_食材一覧.企業CD "
	            xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = WK_食材一覧.店舗CD "
	            xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = WK_食材一覧.企業食材CD "
	            xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ? "
	            Call xParameterList.AddNumeric(xIntSelHacchuBunruiCode, 4, 0)                      '発注分類CD
	        ElseIf xIntSelHacchuBunruiGyotaiCode <> 0 Then
	            '発注分類(業態発注分類)
	            xSql = xSql & "    INNER JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ  "
	            xSql = xSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = WK_食材一覧.企業CD  "
	            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = (  "
	            xSql = xSql & "            SELECT "
	            xSql = xSql & "                 M_店舗.業態CD  "
	            xSql = xSql & "            FROM M_店舗  "
	            xSql = xSql & "            WHERE "
	            xSql = xSql & "                M_店舗.企業CD = WK_食材一覧.企業CD  "
	            xSql = xSql & "                AND M_店舗.店舗CD = WK_食材一覧.店舗CD "
	            xSql = xSql & "        )  "
	            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = WK_食材一覧.企業食材CD  "
	            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ? "
	            Call xParameterList.AddNumeric(xIntSelHacchuBunruiCode, 4, 0)                      '発注分類CD
	        End If
        End If
    End If

    '設定単位が店舗の場合、M_配送店舗設定と結合
    If apSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO Then
        xSql = xSql & " LEFT JOIN M_配送店舗設定  "
        xSql = xSql & "        ON M_配送店舗設定.企業CD = WK_食材一覧.企業CD  "
        xSql = xSql & "       AND M_配送店舗設定.店舗CD = WK_食材一覧.店舗CD "
    End If

	xSql = xSql & "     WHERE [WK_食材一覧].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	            '企業CD
	If( apSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & "     AND   [WK_食材一覧].[業態CD] = ? "
        '発注支援複合設定区分=1（ON）かつ、設定単位=店舗単位の時
        If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
		    Call xParameterList.AddNumeric(apGyotaiCode, 4, 0)	        '業態CD
	    Else
		    Call xParameterList.AddNumeric(aplngSelGyotaiCd, 4, 0)	    '業態CD
	    End If
    Else
		xSql = xSql & "     AND   [WK_食材一覧].[店舗CD] = ? "
		Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	                '店舗CD
	End If

	If( apSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
		xSql = xSql & "     AND   [WK_食材一覧].[開始日] <= CONVERT(VARCHAR,GETDATE(),111) "
		xSql = xSql & "     AND   [WK_食材一覧].[終了日] > CONVERT(VARCHAR,GETDATE(),111) "
	End If

    '取扱食材が「取扱中」の時のみ条件追加
	If( apintToriatukaiShokuzai = P_CON_RDO_TORIATUKAI_SHOKUZAI_TORIATUKAICHU )Then
        xSql = xSql & "     AND   WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "     AND   WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
    End If

    '仕入先CD
    If apstrShiiresakiCd <> 0 Then
        xSql = xSql & "    AND WK_食材一覧.仕入先CD = ? "
        Call xParameterList.AddNumeric(apstrShiiresakiCd, 8, 0)                                  '仕入先CD
    End If

    '大分類CD
    If aplngSelDaiBunrui <> 0 Then
        xSql = xSql & "    AND WK_食材一覧.大分類CD = ? "
        Call xParameterList.AddNumeric(aplngSelDaiBunrui, 4, 0)                                  '大分類CD
    End If
    
    '中分類CD
    If aplngSelChuBunrui <> 0 Then
        xSql = xSql & "    AND WK_食材一覧.中分類CD = ? "
        Call xParameterList.AddNumeric(aplngSelChuBunrui, 4, 0)                                  '大分類CD
    End If

    '企業食材CD
    Select Case CInt(apintCodeMethod)
    Case G_CON_SHITEI_METHOD_VALUE  '値指定
        If apstrCodeFrom <> "" Then
            xSql = xSql & "    AND WK_食材一覧.企業食材CD = ? "
            Call xParameterList.AddVarchar(apstrCodeFrom,13)                        '企業食材CD_From
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE  '複数一致
        If apstrCode <> "" Then
            xArray = Split(apstrCode, vbLf)
            xSql = xSql & " AND WK_食材一覧.企業食材CD IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 13)    '企業食材CD
            Next
            xSql = xSql & ")"
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH    '前方一致
        If apstrCodeFrom <> "" Then
            xSql = xSql & " AND WK_食材一覧.企業食材CD LIKE ? "
            Call xParameterList.AddVarchar(apstrCodeFrom & "%", 13) '企業食材CD
        End If
    Case G_CON_SHITEI_METHOD_RANGE  '範囲指定
        If apstrCodeFrom <> "" And apstrCodeTo = "" Then
            'Fromのみ指定の場合
            xSql = xSql & "    AND WK_食材一覧.企業食材CD >= ? "
            Call xParameterList.AddVarchar(apstrCodeFrom ,13)                       '企業食材CD_From
        ElseIf apstrCodeFrom = "" And apstrCodeTo <> "" Then
            'Toのみ指定の場合
            xSql = xSql & "    AND WK_食材一覧.企業食材CD <= ? "
            Call xParameterList.AddVarchar(apstrCodeTo   ,13)                       '企業食材CD_To
        ElseIf apstrCodeFrom <> "" And apstrCodeTo <> "" Then
            'From,To指定の場合
            xSql = xSql & "    AND WK_食材一覧.企業食材CD BETWEEN ? AND ? "
            Call xParameterList.AddVarchar(apstrCodeFrom ,13)                       '企業食材CD_From
            Call xParameterList.AddVarchar(apstrCodeTo   ,13)                       '企業食材CD_To
        End If
    End Select

    '食材名称
    If apstrName <> "" Then
        xSql = xSql & "    AND (WK_食材一覧.企業食材名称 LIKE ? OR WK_食材一覧.企業食材ｶﾅ名称 LIKE ? ) "
        Call xParameterList.AddVarchar("%" & apstrName & "%", 52)                     '企業食材名称
        Call xParameterList.AddVarchar("%" & cfConvertToHanKana(apstrName) & "%", 52) '企業食材名称(ひらがな・カタカナを半角カタカナに変換)
    End If
    
    
    'M_食材管理設定の店舗と業態の絞り込み条件
    xStrTenpoAndGyotaiShiborikomi = ""
    If( apSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xStrTenpoAndGyotaiShiborikomi = xStrTenpoAndGyotaiShiborikomi & "        AND M_食材管理設定.業態CD = WK_食材一覧.業態CD"
		xStrTenpoAndGyotaiShiborikomi = xStrTenpoAndGyotaiShiborikomi & "        AND M_食材管理設定.店舗CD = 0 "
        '発注支援複合設定区分=1（ON）かつ、設定単位=店舗単位でループ処理の場合
        If( xFukugoTenpoCountTo = 1)Then
            'ループ一回目（業態データを取得時）
		    If( xFukugoTenpoCount = 0 )Then
                'M_食材管理設定に選択店舗かつ同じ食材CDが存在した場合、取得しない
                xStrTenpoAndGyotaiShiborikomi = xStrTenpoAndGyotaiShiborikomi & "     AND NOT EXISTS ( SELECT * FROM M_食材管理設定 AS TEMP WHERE TEMP.企業CD = WK_食材一覧.企業CD AND TEMP.企業食材CD = WK_食材一覧.企業食材CD "
		        xStrTenpoAndGyotaiShiborikomi = xStrTenpoAndGyotaiShiborikomi & "                                                AND TEMP.発注点数量ﾊﾟﾀｰﾝCD = M_発注点数量ﾊﾟﾀｰﾝ.発注点数量ﾊﾟﾀｰﾝCD "  
		        xStrTenpoAndGyotaiShiborikomi = xStrTenpoAndGyotaiShiborikomi & "                                                AND TEMP.店舗CD = ? ) "  
		        Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	                '店舗CD
                'M_食材管理設定に存在する業態設定済みのデータのみ取得する
                xStrTenpoAndGyotaiShiborikomi = xStrTenpoAndGyotaiShiborikomi & "     AND EXISTS ( SELECT * FROM M_食材管理設定 AS TEMP WHERE TEMP.企業CD = WK_食材一覧.企業CD AND TEMP.企業食材CD = WK_食材一覧.企業食材CD "
		        xStrTenpoAndGyotaiShiborikomi = xStrTenpoAndGyotaiShiborikomi & "                                            AND TEMP.発注点数量ﾊﾟﾀｰﾝCD = M_発注点数量ﾊﾟﾀｰﾝ.発注点数量ﾊﾟﾀｰﾝCD "  
		        xStrTenpoAndGyotaiShiborikomi = xStrTenpoAndGyotaiShiborikomi & "                                            AND TEMP.業態CD = WK_食材一覧.業態CD ) "  
			End If
        End If
   Else
		xStrTenpoAndGyotaiShiborikomi = xStrTenpoAndGyotaiShiborikomi & "        AND WK_食材一覧.店舗CD = M_食材管理設定.店舗CD"
		xStrTenpoAndGyotaiShiborikomi = xStrTenpoAndGyotaiShiborikomi & "        AND M_食材管理設定.業態CD = 0 "
   End If


	'M_食材管理設定の発注支援区分のナンバーリスト
	xStrHacchuShienHoushikiNumberList = ""
	xStrHacchuShienHoushikiNumberList = cfIIF(apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN,"3,4,6,0","1,2,5,7,0")
	

    apSettei = apintSettei
    '発注支援複合設定区分=1（ON）かつ、設定単位=店舗単位かつ業態設定が「設定済み」「全件」の場合
    If( xFukugoTenpoCountTo = 1)Then
        If( xFukugoTenpoCount = 0 )Then
            apSettei = apintGyotaiSettei
        Else
            apSettei = apintSettei
        End If
    End If
    
    '設定
    Select Case apSettei
    Case P_CON_RDO_SETTEI_SETTEIZUMI '設定済
			xSql = xSql & " AND EXISTS ( SELECT * FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
			xSql = xSql & xStrTenpoAndGyotaiShiborikomi
            xSql = xSql & " AND M_食材管理設定.発注支援計算方法 IN (" & xStrHacchuShienHoushikiNumberList & ")) "
            '発注支援複合設定区分=1（ON）かつ、設定単位=店舗単位の場合の場合
            If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
                '店舗データを取得時
		        If( xFukugoTenpoCountTo = 0)Then
                     '業態設定
                    Select Case apintGyotaiSettei
                    Case P_CON_RDO_SETTEI_MISETTEI '未設定
                        xSql = xSql & "     AND  NOT EXISTS ( SELECT * FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		    	        xSql = xSql & xStrTenpoAndGyotaiShiborikomi
			            xSql = xSql & "     AND M_食材管理設定.発注支援計算方法 NOT IN (" & xStrHacchuShienHoushikiNumberList & ",0) ) "
                        xSql = xSql & "     AND [WK_食材一覧].企業食材CD NOT IN ( SELECT 企業食材CD FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		                xSql = xSql & "                                            AND M_食材管理設定.業態CD = ?  "  
		                Call xParameterList.AddNumeric(apGyotaiCode, 4, 0)	                '業態CD
        			    xSql = xSql & "AND M_食材管理設定.企業食材CD IN( SELECT 企業食材CD FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		                xSql = xSql & "                 AND M_食材管理設定.店舗CD = ? )) "  
		                Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	                '店舗CD
                        xSql = xSql & "     AND WK_食材一覧.企業食材CD  IN ( SELECT 企業食材CD FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		                xSql = xSql & "                 AND M_食材管理設定.店舗CD = ? ) "  
		                Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	                '店舗CD
                    End Select
                End If  
		        If( xFukugoTenpoCount = 1 )Then
                    '業態設定
                    Select Case apintGyotaiSettei
                    Case P_CON_RDO_SETTEI_SETTEIZUMI '設定済
                        xSql = xSql & "     AND  WK_食材一覧.企業食材CD IN ( SELECT 企業食材CD FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		                xSql = xSql & "                                            AND M_食材管理設定.業態CD = ? ) "  
		                Call xParameterList.AddNumeric(apGyotaiCode, 4, 0)	                '業態CD
                    End Select
                End If
            End If
    Case P_CON_RDO_SETTEI_MISETTEI '未設定
			xSql = xSql & " AND NOT EXISTS ( SELECT * FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
			xSql = xSql & xStrTenpoAndGyotaiShiborikomi
			xSql = xSql & " ) "
            If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
                '店舗データを取得時
		        If( xFukugoTenpoCountTo = 0)Then
                     '業態設定
                    Select Case apintGyotaiSettei
                    Case P_CON_RDO_SETTEI_MISETTEI '未設定
                        xSql = xSql & "     AND  NOT EXISTS ( SELECT * FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		    	        xSql = xSql & xStrTenpoAndGyotaiShiborikomi
			            xSql = xSql & "     AND M_食材管理設定.発注支援計算方法 NOT IN (" & xStrHacchuShienHoushikiNumberList & ",0) ) "
                        xSql = xSql & "     AND (WK_食材一覧.企業食材CD NOT IN ( SELECT 企業食材CD FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		                xSql = xSql & "                                            AND M_食材管理設定.業態CD = ?  "  
		                Call xParameterList.AddNumeric(apGyotaiCode, 4, 0)	                '業態CD
        			    xSql = xSql & "AND WK_食材一覧.企業食材CD NOT IN( SELECT 企業食材CD FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		                xSql = xSql & "                 AND M_食材管理設定.店舗CD = ? ))) "  
		                Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	                '店舗CD
                    End Select
                End If  
		        If( xFukugoTenpoCount = 1 )Then
                    '業態設定
                    Select Case apintGyotaiSettei
                    Case P_CON_RDO_SETTEI_SETTEIZUMI '設定済
                        xSql = xSql & "     AND WK_食材一覧.企業食材CD IN ( SELECT 企業食材CD FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		                xSql = xSql & "                                            AND M_食材管理設定.業態CD = ? ) "  
		                Call xParameterList.AddNumeric(apGyotaiCode, 4, 0)	                '業態CD
                    End Select
                End If
            End If
    Case P_CON_RDO_SETTEI_ZENKEN '全件
            If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
                '業態データを取得時
		        If( xFukugoTenpoCountTo = 1 AND xFukugoTenpoCount = 0)Then
        			xSql = xSql & " AND EXISTS ( SELECT * FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		        	xSql = xSql & xStrTenpoAndGyotaiShiborikomi
                    xSql = xSql & " AND M_食材管理設定.発注支援計算方法 IN (" & xStrHacchuShienHoushikiNumberList & ")) "
		        Else
                    '業態設定
                    Select Case apintGyotaiSettei
                    Case P_CON_RDO_SETTEI_SETTEIZUMI '設定済
                        xSql = xSql & "     AND WK_食材一覧.企業食材CD IN ( SELECT 企業食材CD FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		                xSql = xSql & "     AND M_食材管理設定.発注支援計算方法 IN (" & xStrHacchuShienHoushikiNumberList & ") "
                        xSql = xSql & "                                            AND M_食材管理設定.業態CD = ? ) "  
		                Call xParameterList.AddNumeric(apGyotaiCode, 4, 0)	                '業態CD
                    Case P_CON_RDO_SETTEI_MISETTEI   '未設定
                        xSql = xSql & "     AND  NOT EXISTS ( SELECT * FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		    	        xSql = xSql & xStrTenpoAndGyotaiShiborikomi
			            xSql = xSql & "     AND M_食材管理設定.発注支援計算方法 NOT IN (" & xStrHacchuShienHoushikiNumberList & ",0) ) "
                        xSql = xSql & "     AND WK_食材一覧.企業食材CD NOT IN ( SELECT 企業食材CD FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		                xSql = xSql & "                                            AND M_食材管理設定.業態CD = ? ) "  
		                Call xParameterList.AddNumeric(apGyotaiCode, 4, 0)	                '業態CD
                    Case P_CON_RDO_SETTEI_ZENKEN   '全件
        			    xSql = xSql & "AND NOT EXISTS ( SELECT * FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
		    	        xSql = xSql & xStrTenpoAndGyotaiShiborikomi
			            xSql = xSql & " AND M_食材管理設定.発注支援計算方法 NOT IN (" & xStrHacchuShienHoushikiNumberList & ",0) ) "
                    End Select
                End If
            Else
			    xSql = xSql & "AND NOT EXISTS ( SELECT * FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
			    xSql = xSql & xStrTenpoAndGyotaiShiborikomi
			    xSql = xSql & " AND M_食材管理設定.発注支援計算方法 NOT IN (" & xStrHacchuShienHoushikiNumberList & ",0) ) "
            End If
    End Select
    
    '発注点数量ﾊﾟﾀｰﾝﾘｽﾄ
    If(  apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN AND apHacchutenSuryouPatternCd <> 0 )Then
    	xSql = xSql & " AND M_発注点数量ﾊﾟﾀｰﾝ.発注点数量ﾊﾟﾀｰﾝCD = ? "
    	Call xParameterList.AddNumeric(apHacchutenSuryouPatternCd, 4, 0)                      '発注点数量パターンCD
    End If

    '設定単位が店舗の場合、以下の条件を追加
    If apSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO Then
        xSql = xSql & " AND NOT( "
        xSql = xSql & "         WK_食材一覧.半製品区分  = 1 "
        xSql = xSql & "     AND WK_食材一覧.配送部門CD  = 0 "
        xSql = xSql & "     AND WK_食材一覧.配送区分    = 0 "
        xSql = xSql & "     ) "
        xSql = xSql & " AND NOT( "
        xSql = xSql & "         WK_食材一覧.半製品区分  = 1 "
        xSql = xSql & "     AND WK_食材一覧.配送部門CD  = 0 "
        xSql = xSql & "     AND WK_食材一覧.配送区分    = 1 "
        xSql = xSql & "     AND ISNULL(M_配送店舗設定.配送部門CD, 0) = 0 "
        xSql = xSql & "     ) "
        xSql = xSql & " AND NOT( "
        xSql = xSql & "         WK_食材一覧.半製品区分  = 1 "
        xSql = xSql & "     AND WK_食材一覧.配送部門CD  = WK_食材一覧.店舗CD "
        xSql = xSql & "     AND WK_食材一覧.配送区分    = 1 "
        xSql = xSql & "     ) "
    '設定単位が業態の場合、以下の条件を追加
    Else
        xSql = xSql & " AND NOT( "
        xSql = xSql & "         WK_食材一覧.半製品区分  = 1 "
        xSql = xSql & "     AND WK_食材一覧.配送区分    = 0 "
        xSql = xSql & "     ) "
    End If
	 
    NEXT

    If( xFukugoTenpoCountTo = 1 )Then
        xSql = xSql & " ) AS WK_店舗食材一覧  "
        xSql = xSql & "  ON  WK_店舗食材一覧.[作成日時]   = WK_業態食材一覧.[作成日時] "
        xSql = xSql & "  AND WK_店舗食材一覧.[SESSIONID]  = WK_業態食材一覧.[SESSIONID] "
        xSql = xSql & "  AND WK_店舗食材一覧.[企業CD]     = WK_業態食材一覧.[企業CD] "
        xSql = xSql & "  AND WK_店舗食材一覧.[企業食材CD] = WK_業態食材一覧.[企業食材CD] "
        xSql = xSql & "  AND WK_店舗食材一覧.[発注点数量ﾊﾟﾀｰﾝCD] = WK_業態食材一覧.[発注点数量ﾊﾟﾀｰﾝCD] "
    End If

	'INSERT実行
	If aplngLogonKigyoCd = 73440271 Then
		'【20220714：help-8118の暫定対応】タイムアウト秒数を600秒に変更
		Server.ScriptTimeout=600
		xParameterList.CommandTimeout = 600
	End If
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
    Set xObjArgument = Nothing
 	
	afInsertWork_MeisaiSearch = True
	
End Function

Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(meisai_ajax_search.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If Not afUpdateWork_Input_Sub(xIdx) Then
				Exit Function
			End If
		Next
		
		If( apstrSourceId = "imgIkkatsu_Settei" )Then
			'--------------------------------------------------------
			' 一括反映ボタン押下時であれば、ワークへ反映
			'-------------------------------------------------------
			if Not afUpdateWork_Input_ShienKubun_Ikkatu() Then
				Exit Function
			End If
		End If
	End If
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
    Dim xstrShokuzaiCd
    Dim xstrPatternCd
	Dim xlngTeiryo
	Dim xlngTeiryo_HacchuTanni
    Dim xintKubun
    Dim xintShienKubunSelectBoxHantei
    Dim xintHacchuten
    Dim xintTekiseiZaiko
    Dim xintMeisaiHenkouFlg      '明細データ変更あり：1、変更なし：0(発注支援複合設定ONかつ店舗単位の時)
    Dim xintGyotaiDataHenkoFlg   '業態設定済みデータ変更あり：1、変更なし：0(発注支援複合設定ONかつ店舗単位の時)

	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False

	xstrShokuzaiCd  				= apRequestDataMap.GetStr("strShokuzaiCode_" & vIdx)
	xstrPatternCd  		 			= apRequestDataMap.GetStr("hidPatternCd_" & vIdx )
	xintKubun						= apRequestDataMap.GetInt("intShienKubun_" & vIdx, 0)
  	xintMeisaiHenkouFlg				= apRequestDataMap.GetInt("hidMeisaiHenkoFlg_" & vIdx, 0)
  	xintGyotaiDataHenkoFlg			= apRequestDataMap.GetInt("hidGyotaiDataHenkoFlg_" & vIdx, 0)
    If xintKubun = P_CON_SHIEN_KUBUN_TAISHOGAI Then
    '発注支援方式に対象外が選択されている場合
        xlngTeiryo = 0
        xlngTeiryo_HacchuTanni = 0
    Else
        If( apintHacchuShienKbn = P_CON_COL_SHIEN_KUBUN_HITANNI AND apintTeiryouNyuryokuTanni = P_CON_RDO_HACCHUTANNI_NYURYOKU )Then 
            xlngTeiryo						= apRequestDataMap.GetCur("hidTeiryosu_TankaTanni_" & vIdx, 0)
	        xlngTeiryo_HacchuTanni			= apRequestDataMap.GetCur("txtTeiryoHacchu_" & vIdx, 0)
        Else
            xlngTeiryo						= apRequestDataMap.GetCur("txtTeiryo_" & vIdx, 0)
	        xlngTeiryo_HacchuTanni			= apRequestDataMap.GetCur("hidTeiryosu_HacchuTanni_" & vIdx, 0)
        End If
    End If
	xintHacchuten					= apRequestDataMap.GetCur("txtHacchuTen_" & vIdx, 0)
	xintTekiseiZaiko 				= apRequestDataMap.GetLng("txtTekiseiZaikoSu_" & vIdx, 0)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	
	xSql = xSql & " [発注支援計算方法] = ? "
	Call xParameterList.AddNumeric(xintKubun, 1, 0)	            '発注支援計算方法, numeric(1, 0)

    If apintHacchuShienKbn = P_CON_COL_SHIEN_KUBUN_HITANNI Then
	    xSql = xSql & " , [発注定量] = ? "
	    Call xParameterList.AddNumeric(xlngTeiryo_HacchuTanni, 9, 3)	        '発注定量, numeric(9, 3)
	    
	    xSql = xSql & " , [発注定量_単価単位] = ? "
	    Call xParameterList.AddNumeric(xlngTeiryo,11,3)  '発注定量_単価単位 , numeric(11, 3)
    Else
        xSql = xSql & " , [発注定量] = ? "
	    Call xParameterList.AddNumeric(xlngTeiryo_HacchuTanni, 7, 0)	        '発注定量, numeric(7, 0)
	    
	    xSql = xSql & " , [発注定量_単価単位] = ? "
	    Call xParameterList.AddNumeric(xlngTeiryo,6,0)  '発注定量_単価単位 , numeric(6, 0)
    End If
	
	If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
		xSql = xSql & " , [発注点] = ? "
		If( xintKubun <> P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI )Then
			Call xParameterList.AddNumeric(xintHacchuten, 7, 1)	        '発注点              , numeric(7, 1)
		Else
			Call xParameterList.AddNumeric(xintTekiseiZaiko, 7, 1)	    '発注点(=適正在庫数) , numeric(7, 1)
		End If
		xSql = xSql & " , [適正在庫数] = ? " 
		Call xParameterList.AddNumeric(xintTekiseiZaiko, 6, 0)	   		'適正在庫数 , numeric(6, 0)
	End If

    '業態設定済みデータを変更した場合、店舗データとして登録する
    If( xintGyotaiDataHenkoFlg = 1 And xintMeisaiHenkouFlg = 1 )Then
 	    xSql = xSql & "   , [業態CD] = 0 " 
  	    xSql = xSql & "   , [店舗CD] = ? " 
	    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	   		        '検索条件の店舗CD , numeric(4, 0)        
    End If

    If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
        xSql = xSql & "   , [明細変更ﾌﾗｸﾞ] = ? "
	    Call xParameterList.AddNumeric(xintMeisaiHenkouFlg, 1, 0)	    '明細変更ﾌﾗｸﾞ , numeric(1, 0)
    End If

	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	
	If( apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
        If( xintGyotaiDataHenkoFlg = 1 )Then
		    xSql = xSql & " AND [業態CD] = ?"
		    Call xParameterList.AddNumeric(apGyotaiCode, 4, 0)		'指定した店舗CDの業態CD, numeric(4, 0)
        Else
	    	xSql = xSql & " AND [店舗CD] = ?"
		    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)		        '店舗CD, numeric(4, 0)
        End If
	Else
		xSql = xSql & " AND [業態CD] = ?"
		Call xParameterList.AddNumeric(aplngSelGyotaiCd, 4, 0)		'業態CD, numeric(4, 0)
	End If
	
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddVarchar(xstrShokuzaiCd, 13)		    '企業食材CD, varchar(13)
	xSql = xSql & " AND [発注点数量ﾊﾟﾀｰﾝCD] = ?"
	Call xParameterList.AddNumeric(xstrPatternCd, 4 , 0)		'発注点数量ﾊﾟﾀｰﾝCD, numeric(4 , 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True
	
End Function


Function afUpdateWork_Input_ShienKubun_Ikkatu()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_ShienKubun_Ikkatu
'*  機能概要    : 一括反映ボタン押下時の一括セレクト値の反映
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
	Dim xParameterList
	Dim xSql
	Dim xRcdCount
	
	afUpdateWork_Input_ShienKubun_Ikkatu = False
  	
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & " [発注支援計算方法] = ? "
	Call xParameterList.AddNumeric(apintShienKubun_Ikkatu, 1, 0)	            '発注支援計算方法, numeric(1, 0)

	If( apintShienKubun_Ikkatu = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI )Then
		xSql = xSql & " , [適正在庫数] = [発注点] " 
	End If

    If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
        xSql = xSql & "   , [明細変更ﾌﾗｸﾞ] = CASE WHEN [店舗CD] <> 0 THEN 1 ELSE 0 END "
    End If
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	afUpdateWork_Input_ShienKubun_Ikkatu = True
	
End Function


Function afGetM_HattyuShienKihonSettei()
'************************************************************************
'*  関数名      : Function afGetM_HattyuShienKihonSettei
'*  機能概要    : M_発注支援基本設定を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xlngRecordCnt			'表示レコード件数
	Dim xarrRecordTbl()			'表示レコード配列

	afGetM_HattyuShienKihonSettei = False
	
	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      TOP 1 *  "
    xSql = xSql & "FROM ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              M_発注支援基本設定.基準日数 "
    xSql = xSql & "            , M_発注支援基本設定.基準売上金額 "
    xSql = xSql & "            , 0 AS 優先順位  "
    xSql = xSql & "        FROM M_発注支援基本設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_発注支援基本設定.企業CD = ? "
	xSql = xSql & "            AND M_発注支援基本設定.店舗CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
	Call xParameterList.AddNumeric(apTenpoCd, 4, 0)		    '店舗CD
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              M_発注支援基本設定.基準日数 "
    xSql = xSql & "            , M_発注支援基本設定.基準売上金額 "
    xSql = xSql & "            , 1 AS 優先順位  "
    xSql = xSql & "        FROM M_発注支援基本設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_発注支援基本設定.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	xSql = xSql & "            AND M_発注支援基本設定.店舗CD = 0 "
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    If apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_SYUKAN Then
        xSql = xSql & "              7 "
    Else
        xSql = xSql & "              1 "
    End If
    xSql = xSql & "            , NULL "
    xSql = xSql & "            , 2 AS 優先順位 "
    xSql = xSql & "    ) AS TEMP  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    優先順位 "

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngRecordCnt, xarrRecordTbl, "afGetM_HattyuShienKihonSettei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        apKijunNissu = xarrRecordTbl(0, 0)
        apKijunUriageKingaku = xarrRecordTbl(1, 0)
	End Select
	
	Set xParameterList = Nothing
	
	afGetM_HattyuShienKihonSettei = True
	
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList = False
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(DISTINCT 行番号) AS 件数"
	xSql = xSql & " FROM [WM_食材管理設定2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業食材CD]"			'0
	xSql = xSql & ",[企業食材名称]"			'1
	xSql = xSql & ",[規格]"			        '2
	xSql = xSql & ",[発注支援計算方法]"		'3
	xSql = xSql & ",[発注定量]"			    '4
	xSql = xSql & ",[単価単位]"	            '5
	xSql = xSql & ",[発注入数]"	            '6
	xSql = xSql & ",[発注単位]"	            '7
	xSql = xSql & ",[店舗CD]"	            '8
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝCD]"	'9
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝ名称] " '10
	xSql = xSql & ",ISNULL([発注点],0) "    '11
	xSql = xSql & ",ISNULL([適正在庫数],0) " '12
	xSql = xSql & ",[発注定量_単価単位] "    '13
	xSql = xSql & ",[他発注点数量ﾊﾟﾀｰﾝ有無] " '14
    xSql = xSql & ",[単価] "                  '15
	xSql = xSql & ",[業態CD] "	              '16
	xSql = xSql & ",[明細変更ﾌﾗｸﾞ] "	      '17
	xSql = xSql & " FROM [WM_食材管理設定2014] WITH(NOLOCK)"
	
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [行番号],[発注点数量ﾊﾟﾀｰﾝCD]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 6, 0)	'行番号, numeric(6, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 6, 0)		'行番号, numeric(6, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function

Function afFormatDecimal(ByVal vcurRate, ByVal vintDec)
'************************************************************************
'*  関数名      : Function afFormatDecimal()
'*  機能概要    : 小数桁数指定のフォーマット処理
'*  引数        : ByVal vcurRate : 率
'*              : ByVal vintDec  : 小数部桁数
'*  戻り値      : 率のフォーマット済み文字列
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
    If IsNull(vcurRate) or (vcurRate = "") Then
        afFormatDecimal = ""
    Else
        afFormatDecimal = FormatNumber(vcurRate, vintDec, -1, 0, 0)
    End If
	
End Function

Function afGetSqlGyosyaOrKigyoForTenpo(ByVal vstrGyosyaVal, ByVal vstrKigyoVal)
'************************************************************************
'*  関数名      : Function afGetSqlGyosyaOrKigyoForTenpo()
'*  機能概要    : 条件により業者食材情報もしくは企業食材情報を
'*                取得するSQLを作成(店舗設定用)
'*  引数        : ByVal vstrGyosyaVal : 業者食材情報の項目名
'*              : ByVal vstrKigyoVal  : 企業食材情報の項目名
'*  戻り値      : SQL文字列
'*  備考        : 
'*  更新履歴    : Rev 15.3.20 新規作成  by 福岡
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & " CASE WHEN [WK_食材一覧].[配送部門CD] = 0 THEN "
    xSql = xSql & "     CASE WHEN [WK_食材一覧].[配送区分] = 0 THEN "
    xSql = xSql & "     " & vstrGyosyaVal
    xSql = xSql & "     ELSE "
    xSql = xSql & "         CASE WHEN ISNULL([M_配送店舗設定].[配送部門CD], 0) = 0 THEN "
    xSql = xSql & "         " & vstrGyosyaVal
    xSql = xSql & "         ELSE "
    xSql = xSql & "         " & vstrKigyoVal
    xSql = xSql & "         END "
    xSql = xSql & "     END "
    xSql = xSql & " ELSE "
    xSql = xSql & "     CASE WHEN [WK_食材一覧].[配送部門CD] = [WK_食材一覧].[店舗CD] THEN "
    xSql = xSql & "     " & vstrGyosyaVal
    xSql = xSql & "     ELSE "
    xSql = xSql & "     " & vstrKigyoVal
    xSql = xSql & "     END "
    xSql = xSql & " END "

    afGetSqlGyosyaOrKigyoForTenpo = xSql

End Function

Function afGetSqlGyosyaOrKigyoForGyotai(ByVal vstrGyosyaVal, ByVal vstrKigyoVal)
'************************************************************************
'*  関数名      : Function afGetSqlGyosyaOrKigyoForGyotai()
'*  機能概要    : 条件により業者食材情報もしくは企業食材情報を
'*                取得するSQLを作成(業態設定用)
'*  引数        : ByVal vstrGyosyaVal : 業者食材情報の項目名
'*              : ByVal vstrKigyoVal  : 企業食材情報の項目名
'*  戻り値      : SQL文字列
'*  備考        : 
'*  更新履歴    : Rev 15.3.20 新規作成  by 福岡
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & " CASE WHEN [WK_食材一覧].[配送区分] = 0 THEN "
    xSql = xSql & " " & vstrGyosyaVal
    xSql = xSql & " ELSE "
    xSql = xSql & " " & vstrKigyoVal
    xSql = xSql & " END "

    afGetSqlGyosyaOrKigyoForGyotai = xSql

End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 15.6.5 No.15_020 食材管理設定項目追加 対応 by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	Dim xArray
	
    Dim xJokenSetteiTanni           '設定単位
    Dim xSetteiTanniMeisho          '設定単位 企業or業態or店舗 名称
    Dim xJokenSettei                '設定
    Dim xJokenGyotaiSettei          '業態設定
    Dim xShiiresakiMeisho           '仕入先名称
    Dim xHattyuBunruiMeisho         '発注分類名称
    Dim xToriatukaiShokuzaiMeisho   '取扱食材
    Dim xDaiBunruiMeisho            '大分類名称
    Dim xChuBunruiMeisho            '中分類名称
    Dim xJokenShokuzaiShiborikomi   '食材絞込み
    Dim xTeiryoNyuryokuTanni
    Dim xTenpoCode                  '店舗CD判定用

	If Cstr(Session("Wk_ComType")) = CON_HONBU Then
		Select Case apintSetteiTanni
	    Case P_CON_RDO_SETTEITANNI_GYOTAI
	        xJokenSetteiTanni = "業態単位"
	        xSetteiTanniMeisho = "　（" & apGyotaiMeisho & "）"
	    Case P_CON_RDO_SETTEITANNI_TENPO
	        xJokenSetteiTanni = "店舗単位"
	        xSetteiTanniMeisho = "　（" & apTenpoMeisho & "）"
	    End Select
	Else
		xJokenSetteiTanni = ""
		xSetteiTanniMeisho = apTenpoMeisho
	End If
    
    
    Select Case apintSettei
    Case P_CON_RDO_SETTEI_SETTEIZUMI
        xJokenSettei = "設定済"
    Case P_CON_RDO_SETTEI_MISETTEI
        xJokenSettei = "未設定"
    Case P_CON_RDO_SETTEI_ZENKEN
        xJokenSettei = "全件"
    End Select

    Select Case apintGyotaiSettei
    Case P_CON_RDO_SETTEI_SETTEIZUMI
        xJokenGyotaiSettei = "設定済"
    Case P_CON_RDO_SETTEI_MISETTEI
        xJokenGyotaiSettei = "未設定"
    Case P_CON_RDO_SETTEI_ZENKEN
        xJokenGyotaiSettei = "全件"
    End Select

    xShiiresakiMeisho = apRequestDataMap.GetStr("idShiiresakiMeisho")
    xHattyuBunruiMeisho = apRequestDataMap.GetStr("idHattyuBunruiMeisho")
    xToriatukaiShokuzaiMeisho = apRequestDataMap.GetStr("idToriatukaiShokuzaiMeisho")
    xDaiBunruiMeisho = apRequestDataMap.GetStr("idDaiBunruiMeisho")
    xChuBunruiMeisho = apRequestDataMap.GetStr("idChuBunruiMeisho")

    '企業食材CD
    xJokenShokuzaiShiborikomi = "（指定無し）"
    Select Case CInt(apintCodeMethod)
    Case G_CON_SHITEI_METHOD_VALUE  '値指定
        If apstrCodeFrom <> "" Then
            xJokenShokuzaiShiborikomi = "<nobr>（" & apstrCodeFrom & "）</nobr><br>"
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrCode <> "" Then
        	xJokenShokuzaiShiborikomi = "<nobr>（"
            xArray = Split(apstrCode, vbLf)
            For xIdx = 0 To UBound(xArray)
            	If xIdx = 0 Then
                    xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & xArray(xIdx)
                ElseIf xIdx < 3 Then
                    xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & ", " & xArray(xIdx)
                Else
            		xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & " その他 " & CLng( UBound(xArray) - xIdx + 1 ) & "件"
            		Exit For
                End If
            Next
            xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "）</nobr><br>"
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
    	If apstrCodeFrom <> "" Then
            xJokenShokuzaiShiborikomi = apstrCodeFrom & "(前方一致)"
        End If
    Case G_CON_SHITEI_METHOD_RANGE  '範囲指定
        If apstrCodeFrom <> "" And apstrCodeTo = "" Then
            'Fromのみ指定の場合
            xJokenShokuzaiShiborikomi = "<nobr>（" & apstrCodeFrom & "～）</nobr><br>"
        ElseIf apstrCodeFrom = "" And apstrCodeTo <> "" Then
            'Toのみ指定の場合
            xJokenShokuzaiShiborikomi = "<nobr>（～" & apstrCodeTo & "）</nobr><br>"
        ElseIf apstrCodeFrom <> "" And apstrCodeTo <> "" Then
            'From,To指定の場合
            xJokenShokuzaiShiborikomi = "<nobr>（" & apstrCodeFrom & "～" & apstrCodeTo & "）</nobr><br>"
        End If
    End Select

	' 総ページ数
	xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	If apintCurrentPage > 1 Then
		xVisibleBtnPrev = "visible"
	End If
	If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
		xVisibleBtnNext = "visible"
	End If

	Select Case apintTeiryouNyuryokuTanni
	   Case P_CON_RDO_TANKATANNI_NYURYOKU
	       xTeiryoNyuryokuTanni = "（定量入力単位 ： 単価単位）"
	   Case P_CON_RDO_HACCHUTANNI_NYURYOKU
	       xTeiryoNyuryokuTanni = "（定量入力単位 ： 発注単位)"
	End Select

    If( apHacchuShienFukugouSetteiKubun  = 1 AND  apintSetteiTanni  = P_CON_RDO_SETTEITANNI_TENPO AND Cstr(aparrRecordTbl(8, 0)) = 0)Then
        xTenpoCode = apTenpoCd
    Else
        xTenpoCode = aparrRecordTbl(8, 0)
    End If

		
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div id="divPageButtons">
	<table>
	<tr>
		<td colspan="9">
			<div class="divKensakuJyoken" style="width:900px;margin : 10px 0px 5px 0px;">
				<table>
<!--
				<tr>
					<td><% = cfIIF(Cstr(Session("Wk_ComType")) = CON_HONBU , "設定単位" , "店舗名称" ) %></td>
					<td>：</td>
					<td><nobr><%=xJokenSetteiTanni%><%=xSetteiTanniMeisho%></nobr>
					</td>
					<% If (xJokenShokuzaiShiborikomi <> "") Then %>
					    <td rowspan=3 class="cell_right">食材絞込み</td>
					    <td rowspan=3>：</td>
					    <td rowspan=3 ><% = xJokenShokuzaiShiborikomi %></td>
					<% End If %>
				</tr>

			<% If Cstr(Session("Wk_ComType")) = CON_HONBU Then %>
				<tr>
					<td>設定</td>
					<td>：</td>
					<td><% = xJokenSettei %></td>
				</tr>
			<% End If %>
				<tr>
					<td>定量マスタ設定売上金額</td>
					<td>：</td>
					<td>
                        <input type="text" id="idKijunUriageKingaku" class="txtNum8" maxlength="8" value="<% = apKijunUriageKingaku %>" /> 円/
                            <span><%=apKijunNissu%></span>日
                    </td>
                </tr>
                <tr>
				</tr>
				<tr>
					<td>発注支援区分</td>
					<td>：</td>
					<td>
                       <% = cfIIF(apintHacchuShienKbn=P_CON_SEL_HACCHU_SHIEN_HACCHUTEN,"発注点発注方式","週間必要数量発注方式") %>
                    </td>
                    <% If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then %>
					<td>発注点数量ﾊﾟﾀｰﾝ</td>
					<td>：</td>
					<td>
                        <% = apHacchutenSuryouPatternMeisho %>
                    </td>
                    <% End If %>
				</tr>
-->

				<tr>
					<td width="100px"><% = cfIIF(Cstr(Session("Wk_ComType")) = CON_HONBU , "設定単位" , "店舗名称" ) %></td>
					<td width="*">：</td>
					<td width="250px"><nobr><%=xJokenSetteiTanni%><%=xSetteiTanniMeisho%></nobr>
					<td width="80px">食材絞込み</td>
					<td width="*">：</td>
					<td width="200px" nowrap>発注分類 （<%= xHattyuBunruiMeisho %>）</td>
					<td>仕入先 （<%= xShiiresakiMeisho %>）</td>
				</tr>
				<% If( apHacchuShienFukugouSetteiKubun  = 1 AND  apintSetteiTanni  = P_CON_RDO_SETTEITANNI_TENPO )Then %>
                    <tr>
					    <td>業態設定</td>
					    <td>：</td>
					    <td colspan="3"><%= xJokenGyotaiSettei %></td>
					    <td nowrap>大分類 （<%= xDaiBunruiMeisho %>）</td>
					    <td>中分類 （<%= xChuBunruiMeisho %>）</td>
				    </tr>
                    <tr>
					    <td>店舗設定</td>
					    <td>：</td>
					    <td colspan="3"><%= xJokenSettei %></td>
					    <td colspan="2">取扱食材 （<%= xToriatukaiShokuzaiMeisho %>）</td>
				    </tr>
	            <% Else %>
				    <tr>
					    <td>設定</td>
					    <td>：</td>
					    <td colspan="3"><%= xJokenSettei %></td>
					    <td nowrap>大分類 （<%= xDaiBunruiMeisho %>）</td>
					    <td>中分類 （<%= xChuBunruiMeisho %>）</td>
				    </tr>
				    <tr>
					    <td colspan="5"></td>
					    <td colspan="2">取扱食材 （<%= xToriatukaiShokuzaiMeisho %>）</td>
				    </tr>
	            <% End If %>
				<tr>
					<td colspan="5"></td>
					<td nowrap>食材CD <%= xJokenShokuzaiShiborikomi %></td>
					<td>食材名称 （<%= cfIIF(apstrName="","指定無し",apstrName) %>）</td>
				</tr>
				<% If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_SYUKAN OR apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HITANNI )Then %>
					<tr>
						<td>定量マスタ設定売上金額</td>
						<td>：</td>
						<td>
	                        <input type="text" id="idKijunUriageKingaku" class="txtNum8" maxlength="8" value="<% = apKijunUriageKingaku %>" /> 円/
	                            <span><%=apKijunNissu%></span>日
	                    </td>
	                </tr>
	            <% End If %>
				<tr>
					<td>発注支援区分</td>
					<td>：</td>
					<td>
                        <% If apintHacchuShienKbn = P_CON_COL_SHIEN_KUBUN_HITANNI Then %>
                            日単位の必要数量発注方式<% = xTeiryoNyuryokuTanni%>
                        <% Else %>
                            <% = cfIIF(apintHacchuShienKbn=P_CON_SEL_HACCHU_SHIEN_HACCHUTEN,"発注点発注方式","週間必要数量発注方式") %>
                        <% End If %>
                    </td>
                    <% If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then %>
					<td nowrap>発注点数量ﾊﾟﾀｰﾝ</td>
					<td>：</td>
					<td>
                        <% = apHacchutenSuryouPatternMeisho %>
                    </td>
                    <% End If %>
				</tr>
				</table>
			</div>
		</td>
	</tr>
	<tr>
		<td width="auto">

		</td>	
		<td width="25px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="25px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="130px" class="cell_right">
			<select id="intCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
			<% If aplngRecordCnt > 0 Then %>
			<%	For xIdx = 1 To xMaxPage %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			<span style="vertical-align:middle;">/<% = xMaxPage %>ページ</span>
		</td>
		<td width="75px" class="cell_left" nowrap>
			（<% = aplngDataCount %>件）
		</td>
		<td width="25px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="25px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="180px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="intMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
		<td width="120px">

		</td>	
	</tr>
	</table>
</div>
<div id="divResult_MeisaiSearch">
	<table>
	<%
	Call asCreateHtml_MeisaiSearch_TableHeader()
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To aplngRecordCnt - 1
			Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		Next
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = xMaxPage %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="idTenpoSelector"		value="<% = aplngSelTenpoCd %>" />
<input type="hidden" id="idGyotaiSelector"		value="<% = aplngSelGyotaiCd %>" />

<%'検索条件表示用%>
<input type="hidden" id="idTenpoMeisho"         value="<% = apTenpoMeisho%>" />
<input type="hidden" id="idGyotaiMeisho"         value="<% = apGyotaiMeisho%>" />
<input type="hidden" id="idHacchutenSuryouPattern"         value="<% = apHacchutenSuryouPatternMeisho %>" />

<input type="hidden" id="hidSetteiTanni"		        value="<% = apintSetteiTanni %>" />
<input type="hidden" id="idShiiresakiMeisho"    value="<% = xShiiresakiMeisho%>" />
<input type="hidden" id="idHattyuBunruiMeisho"  value="<% = xHattyuBunruiMeisho%>" />
<input type="hidden" id="idToriatukaiShokuzaiMeisho" value="<% = xToriatukaiShokuzaiMeisho%>" />
<input type="hidden" id="idDaiBunruiMeisho"     value="<% = xDaiBunruiMeisho%>" />
<input type="hidden" id="idChuBunruiMeisho"     value="<% = xChuBunruiMeisho%>" />
<input type="hidden" id="intShiteiMethod"		value="<% = apintCodeMethod %>" />
<input type="hidden" id="hidCodeFrom"		    value="<% = apstrCodeFrom %>" />
<input type="hidden" id="hidCodeTo"		        value="<% = apstrCodeTo %>" />
<input type="hidden" id="strShokuzaiMeisho"		value="<% = apstrName %>" />

<input type="hidden" id="hidHacchuShienKbn"		        value="<% = apintHacchuShienKbn %>" />
<input type="hidden" id="hidHacchuSuryouPattern"		value="<% = apHacchutenSuryouPatternCd %>" />
<input type="hidden" id="hidTeiryoNyuryokuTanni"		value="<% = apintTeiryouNyuryokuTanni %>" />

<%'更新用%>
<input type="hidden" id="idTenpoCd"		        value="<% = xTenpoCode %>" />
<input type="hidden" id="idGyotaiCd"		    value="<% = aplngSelGyotaiCd %>" />
<input type="hidden" id="idTenpoGyotaiCd"		value="<% = apGyotaiCode %>" />
<input type="hidden" id="idKijunNissu"		    value="<% = apKijunNissu %>" />

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 15.6.5 No.15_020 食材管理設定項目追加 対応 by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
    Dim xCopyButtonFlg 
    xCopyButtonFlg = False
    '発注点方式かつ、パターンが「全て」指定だった場合、明細にコピーボタンを出す
	If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN AND apHacchutenSuryouPatternCd = P_CON_HACCHUTEN_SURYOU_PATTERN_ALL )Then
        xCopyButtonFlg = True
    End If
%>

<% If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_SYUKAN OR apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HITANNI OR apHacchutenSuryouPatternCd = P_CON_HACCHUTEN_SURYOU_PATTERN_ALL)Then %>
<tr style="height:30px;">
	<td colspan="3">
	<td style="padding:0px 5px 0px 5px;">
		<select id="intShienKubun_Ikkatu" class="clsShienKubun">
			<option value="9" selected></option>
			<option value="0">対象外</option>
			<% If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then %>
				<option value="3">適正(発注点)</option>
				<option value="6">適正(発注点なし)</option>
				<option value="4">定量(発注点)</option>
			<% ElseIf( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then %> %>
				<option value="1">定量(売上連動)</option>
				<option value="2">使用量予測</option>
				<option value="5">定量(固定)</option>
			<% Else %>
                <option value="7">定量(売上予測連動)</option>
            <% End If %>
		</select>
	</td>
	<td style="padding-left:5px" colspan="10"><img src="<% = G_CON_IMG_BTN_ALLSETTING %>" id="imgIkkatsu_Settei" class="img_button left"
                alt="一括設定" title="一括設定" onclick="asReDisplay_MeisaiSearch(this);"/>
    </td>
<% End If %>
  </tr>

<%'一括設定セレクトの1行下の単価単位・発注単位列の位置に説明文を記載する %>
  <tr>
    <% If( apintHacchuShienKbn = P_CON_COL_SHIEN_KUBUN_HITANNI AND apintTeiryouNyuryokuTanni = P_CON_RDO_TANKATANNI_NYURYOKU )Then %>
          	<td colspan="4">                    
                <% If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then %>
                    <span id="gyotaiCellColor">：業態設定</span><span id="tenpoCellColor">：店舗設定</span><br/>
                    <span id="setteiSetumei">店舗設定が優先されます。
                <% End If %>
            </td>
		    <td style="line-height:16px;" colspan="4">
                発注単位の定量数 = 単価単位の定量数 / 発注入数<br/>
                ※小数第４位を切り上げ
            </td>
    <% ElseIf ( apintHacchuShienKbn = P_CON_COL_SHIEN_KUBUN_HITANNI AND apintTeiryouNyuryokuTanni = P_CON_RDO_HACCHUTANNI_NYURYOKU )Then %>
            <td colspan="4">　
                <% If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then %>
                    <span id="gyotaiCellColor">：業態設定</span><span id="tenpoCellColor">：店舗設定</span><br/>
                    <span id="setteiSetumei">店舗設定が優先されます。
                <% End If %>
            </td>
		    <td style="line-height:16px;" colspan="4">
                単価単位の定量数 = 発注単位の定量数 × 発注入数<br/>
                ※小数第４位を切り上げ
            </td>
    <% Else %>
        <% If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then %>
        		<td colspan="4">                    
                    <% If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then %>
                        <span id="gyotaiCellColor">：業態設定</span><span id="tenpoCellColor">：店舗設定</span><br/>
                        <span id="setteiSetumei">店舗設定が優先されます。
                    <% End If %>
        		</td>

	    	    <td style="line-height:16px;" colspan="3">
	    <% Else %>
        		<td colspan="5">
                    <% If( apHacchuShienFukugouSetteiKubun = 1 AND apintSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then %>
                        <span id="gyotaiCellColor">：業態設定</span><span id="tenpoCellColor">：店舗設定</span><br/>
                        <span id="setteiSetumei">店舗設定が優先されます。
                    <% End If %>
        		</td>
	    	    <td style="line-height:16px;" colspan="5">
	    <% End If %>
             単価単位＝棚卸時に利用する単位<br/>
             発注単位＝発注時に利用する単位
        </td>
	    <% If( xCopyButtonFlg )Then %>
            <td style="line-height:16px;" colspan="4"  nowrap>
        <% Else %>
            <td style="line-height:16px;" colspan="3"  nowrap>
	    <% End If %>
            ※発注単位の定量数<br/>
            &nbsp;&nbsp;&nbsp;＝単価単位の定量数／発注入数
        </td>
    <% End If %>
</tr>
<tr>
	<td class="cell_header cell_center" width="80px" rowspan="2" nowrap>食材コード</td>
	<td class="cell_header cell_center" width="280px" rowspan="2" nowrap>食材名称</td>
	<td class="cell_header cell_center" width="100px" rowspan="2" nowrap>規格</td>
	<td class="cell_header cell_center" width="130px" rowspan="2" nowrap>発注支援方式</td>
	<% If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then %>
		<td class="cell_header cell_center" width="60px" rowspan="2" nowrap>ﾊﾟﾀｰﾝ名</td>
		<td class="cell_header cell_center" colspan="5" nowrap>単価単位</td>
	<% Else %>
		<td class="cell_header cell_center" colspan="3" nowrap>単価単位</td>
	<% End If %>
	<td class="cell_break_level1 cell_center" colspan="3" nowrap>発注単位</td>
	<% If( xCopyButtonFlg )Then %>
		<td class="cell_field_Blue cell_center" width="60px" rowspan="2" nowrap></td><!-- コピー -->
	<% End If %>
</tr>
<tr>
	<% If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then %>
		<td class="cell_header cell_field_orange cell_center" width="62px" style="color:white;" nowrap>発注点</td>
		<td class="cell_header cell_field_orange cell_center" style="color:white;" nowrap>適正在庫数</td>
		<td class="cell_header cell_field_orange cell_center" style="color:white;" nowrap>定量数</td>
		<td class="cell_header cell_field_orange cell_center" style="color:white;" width="40px" nowrap>単位</td>
	<% Else %>
		<td class="cell_header cell_field_orange cell_center" width="110px" style="color:white;" nowrap><%=apKijunNissu%>日あたりの定量数</td>
		<td class="cell_header cell_field_orange cell_center" width="40px" style="color:white;" nowrap>単位</td>
	<% End If %>
	<td class="cell_header cell_field_orange cell_center" width="40px" style="color:white;" nowrap>単価</td>
	<td class="cell_header cell_field_Blue cell_center" width="40px" nowrap>入数</td>
	<td class="cell_header cell_field_Blue cell_center" width="50px" nowrap>定量数</td>
	<td class="cell_header cell_field_Blue cell_center" width="40px" nowrap>単位</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 15.6.5 No.15_020 食材管理設定項目追加 対応 by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
	Const IDX_SHOKUZAI_CODE			= 0
	Const IDX_SHOKUZAI_NAME			= 1
	Const IDX_KIKAKU				= 2
	Const IDX_SHIEN_KUBUN			= 3
	Const IDX_TEIRYO				= 4
	Const IDX_TANKATANI			 	= 5
	Const IDX_HACCHU_IRISU			= 6
	Const IDX_HACCHU_TANI			= 7
	Const IDX_PATTERN_CODE			= 9
	Const IDX_PATTERN_NAME			= 10
	Const IDX_HACCHUTEN				= 11
	Const IDX_TEKISEIZAIKO			= 12
	Const IDX_TEIRYO_HACCHU_TANNI	= 13
	Const IDX_OTHER_PATTERN_FLG	    = 14
	Const IDX_TANKA      		 	= 15
	Const IDX_GYOTAI      		 	= 16
	Const IDX_MEISAI_HENKOU		 	= 17
	
    'RowSpanの計算
    Dim xAreaMeiOutputFlg
    Dim xAreaMeiRowSpan
    
    Dim xCntFrom     '発注支援方式の判定用変数
    Dim xCntTo       '発注支援方式の判定用変数
	Dim xKubun       '発注支援方式
	Dim xKubunLabel  '発注支援方式ラベル
    Dim count

	xKubun = cint(aparrRecordTbl(IDX_SHIEN_KUBUN, vIdx))
	xAreaMeiOutputFlg = 0
	xAreaMeiRowSpan = 1
	
	If( vIdx = 0 )Then
		'1行目であれば、無条件に食材コード・食材名称etcを表示
		xAreaMeiOutputFlg = 1
		xAreaMeiRowSpan =  afCalcRowspan(vIdx)
        '発注支援複合設定区分=1（ON）かつ、設定単位=店舗単位の時
        If(apHacchuShienFukugouSetteiKubun  = 1 AND  apintSetteiTanni  = P_CON_RDO_SETTEITANNI_TENPO)Then
            xCntTo     =  vIdx + xAreaMeiRowSpan -1
            count = 0
		    For xCntFrom =  vIdx To xCntTo
                If(count > 0)Then
                    '一つ前の行のデータが発注支援方式が対象外の時
                    If(cint(aparrRecordTbl(IDX_SHIEN_KUBUN, xCntFrom-1)) = 0)Then
                        '発注支援方式が対象外以外の時に上書きする
                        If(cint(aparrRecordTbl(IDX_SHIEN_KUBUN, xCntFrom)) <> 0) Then
                            xKubun = cint(aparrRecordTbl(IDX_SHIEN_KUBUN, xCntFrom))
                        End If
                    Else 
                        '業態表示データの時
                        If(cint(aparrRecordTbl(IDX_GYOTAI, xCntFrom-1)) <> 0)Then
                           '店舗表示データかつ発注支援方式が対象外以外の時に上書きする
                           If(cint(aparrRecordTbl(IDX_GYOTAI, xCntFrom)) = 0 AND cint(aparrRecordTbl(IDX_SHIEN_KUBUN, xCntFrom)) <> 0)Then
                               xKubun = cint(aparrRecordTbl(IDX_SHIEN_KUBUN, xCntFrom))
                           End If
                        End If
                    End If   
                End If
                count = count + 1 
		    Next
            '設定した発注支援方式を退避させる
            apTmpHacchuKubunCode = xKubun
        End If
    Else
    	If( CStr(aparrRecordTbl(IDX_SHOKUZAI_CODE,vIdx-1)) <> CStr(aparrRecordTbl(IDX_SHOKUZAI_CODE,vIdx)) )Then
			xAreaMeiOutputFlg = 1
			xAreaMeiRowSpan =  afCalcRowspan(vIdx)
            '発注支援複合設定区分=1（ON）かつ、設定単位=店舗単位の時
            If(apHacchuShienFukugouSetteiKubun  = 1 AND  apintSetteiTanni  = P_CON_RDO_SETTEITANNI_TENPO)Then
                xCntTo     =  vIdx + xAreaMeiRowSpan -1
                count = 0
		        For xCntFrom =  vIdx To xCntTo
                    If(count > 0)Then
                        '一つ前の行のデータが発注支援方式が対象外の時
                        If(cint(aparrRecordTbl(IDX_SHIEN_KUBUN, xCntFrom-1)) = 0)Then
                            '発注支援方式が対象外以外の時に上書きする
                            If(cint(aparrRecordTbl(IDX_SHIEN_KUBUN, xCntFrom)) <> 0) Then
                                xKubun = cint(aparrRecordTbl(IDX_SHIEN_KUBUN, xCntFrom))
                            End If
                        Else 
                            '業態表示データの時
                            If(cint(aparrRecordTbl(IDX_GYOTAI, xCntFrom-1)) <> 0)Then
                               '店舗表示データかつ発注支援方式が対象外以外の時に上書きする
                               If(cint(aparrRecordTbl(IDX_GYOTAI, xCntFrom)) = 0 AND cint(aparrRecordTbl(IDX_SHIEN_KUBUN, xCntFrom)) <> 0)Then
                                   xKubun = cint(aparrRecordTbl(IDX_SHIEN_KUBUN, xCntFrom))
                               End If
                            End If
                        End If   
                    End If
                    count = count + 1 
		        Next
               '設定した発注支援方式を退避させる
                apTmpHacchuKubunCode = xKubun
            End If
		Else
            '発注支援複合設定区分=1（ON）かつ、設定単位=店舗単位の時
            If(apHacchuShienFukugouSetteiKubun  = 1 AND  apintSetteiTanni  = P_CON_RDO_SETTEITANNI_TENPO)Then
                '同一食材の中で判定した発注支援方式を設定する
                xKubun = apTmpHacchuKubunCode
            End If
	    End If
    End If
    Dim xTeiryoSuClass      '定量数クラス
    Dim xTeiryoSuDisabled   '定量数Disabled
    
    Dim xTeiryoSu             '定量数
    Dim xTeiryoSu_HacchuTanni '定量数(発注単位) 計算値
    
    Dim xHacchutenClass      '発注点クラス
    Dim xHacchutenDisabled   '発注点Disabled
    
    Dim xHacchuTanniDisableColorClass  '発注単位(定量数・単位)セルのDisable
    
    Dim xHacchutenTextVisible	'発注点テキストvisible
    Dim xHacchutenLabelVisible	'発注点ラベルvisible
    
    Dim xTekiyoZaikoClass      '適用在庫数クラス
    Dim xTekiyoZaikoDisabled   '適用在庫数Disabled
    
    Dim xGyotaiDataClass    '業態データクラス

    Dim xGyotaiDataFlg    '業態データ判定用
    
    xGyotaiDataFlg = 0
    '業態CDが0以外かつ発注支援複合設定区分=1（ON）かつ、設定単位=店舗単位の時、背景色を変更
    If( CStr(aparrRecordTbl(IDX_GYOTAI,vIdx)) <> 0  AND apHacchuShienFukugouSetteiKubun  = 1 AND  apintSetteiTanni  = P_CON_RDO_SETTEITANNI_TENPO)Then
        xGyotaiDataFlg = 1
        If( CStr(aparrRecordTbl(IDX_MEISAI_HENKOU,vIdx)) <> 1)Then
            xGyotaiDataClass = "cell_field_Gyotai "
        Else
            xGyotaiDataClass = ""
        End If
    End If
	
    If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
	    Select Case xKubun
	    Case 3
	    	xKubunLabel          = "適正(発注点)"
	        xHacchutenClass      = ""
	        xHacchutenDisabled   = ""
	        xTeiryoSuClass       = "txtDisabled"
	        xTeiryoSuDisabled    = "disabled"
	        xTekiyoZaikoClass    = ""
	        xTekiyoZaikoDisabled = ""
	        
	        xHacchuTanniDisableColorClass = "cell_field_gray"
	        
	        xHacchutenTextVisible = ""
	        xHacchutenLabelVisible = "display:none; "
	    Case 4
	    	xKubunLabel          = "定量(発注点)"
	        xHacchutenClass      = ""
	        xHacchutenDisabled   = ""
	        xTeiryoSuClass       = ""
	        xTeiryoSuDisabled    = ""
	        xTekiyoZaikoClass    = "txtDisabled"
	        xTekiyoZaikoDisabled = "disabled"
	        
	        xHacchuTanniDisableColorClass = ""
	        
	        xHacchutenTextVisible = ""
	        xHacchutenLabelVisible = "display:none; "
	    Case 6
	    	xKubunLabel          = "適正(発注点なし)"
	        xHacchutenClass      = "txtDisabled"
	        xHacchutenDisabled   = "disabled"
	        xTeiryoSuClass       = "txtDisabled"
	        xTeiryoSuDisabled    = "disabled"
	        xTekiyoZaikoClass    = ""
	        xTekiyoZaikoDisabled = ""
	        
	        xHacchuTanniDisableColorClass = "cell_field_gray"
	        
	        xHacchutenTextVisible = "display:none; "
	        xHacchutenLabelVisible = ""
	    Case Else
	    	xKubunLabel          = "対象外"
	        xHacchutenClass      = "txtDisabled"
	        xHacchutenDisabled   = "disabled"
	        xTeiryoSuClass       = "txtDisabled"
	        xTeiryoSuDisabled    = "disabled"
	        xTekiyoZaikoClass    = "txtDisabled"
	        xTekiyoZaikoDisabled = "disabled"
	        
	        xHacchuTanniDisableColorClass = "cell_field_gray"
	        
	        xHacchutenTextVisible = ""
	        xHacchutenLabelVisible = " display:none; "
	    End Select
    ElseIf( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then
    	Select Case xKubun
	    Case 1,5 '定量(固定)、定量(売上連動)の場合
	    	xKubunLabel  = cfIIF( xKubun = 1 ,"定量(売上連動)","定量(固定)")
	        xTeiryoSuClass = ""
	        xTeiryoSuDisabled = ""
	        xHacchuTanniDisableColorClass = ""
	    Case Else
	        '定量以外は定量数は無効にする
	        xKubunLabel          = cfIIF( xKubun = 2 ,"使用量予測","対象外")
	        xTeiryoSuClass       = "txtDisabled"
	        xTeiryoSuDisabled    = "disabled"
	        xHacchuTanniDisableColorClass = "cell_field_gray"
	    End Select
	Else '日単位の必要数量発注方式
        Select Case xKubun
        Case 1,5 '定量(固定)、定量(売上連動)の場合
	        xKubunLabel  = cfIIF( xKubun = 1 ,"定量(売上連動)","定量(固定)")
	        xTeiryoSuClass = "txtDisabled"
	        xTeiryoSuDisabled = "disabled"
	        xHacchuTanniDisableColorClass = "cell_field_gray"
        Case 7 '定量(売上予測連動)の場合
	        xKubunLabel  = "定量(売上予測連動)"
	        xTeiryoSuClass = ""
	        xTeiryoSuDisabled = ""
	        xHacchuTanniDisableColorClass = ""
    	Case Else'対象外の場合
            xKubunLabel          = "対象外"
	        xTeiryoSuClass       = "txtDisabled"
	        xTeiryoSuDisabled    = "disabled"
	        xHacchuTanniDisableColorClass = "cell_field_gray"
        End Select
	End If
	
	
	If( ISNULL( aparrRecordTbl(IDX_TEIRYO_HACCHU_TANNI, vIdx) ) = False )Then
		xTeiryoSu = aparrRecordTbl(IDX_TEIRYO_HACCHU_TANNI, vIdx)
	Else
		xTeiryoSu = CLng(aparrRecordTbl(IDX_HACCHU_IRISU, vIdx)) * CLng(aparrRecordTbl(IDX_TEIRYO, vIdx))
	End If
	
	
%>
<tr>
    <!-- 食材コード -->
    <% If( xAreaMeiOutputFlg = 1 )Then %>
		<td class="cell_field cell_left" rowspan="<% = xAreaMeiRowSpan %>" nowrap>
			<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>
			<input type="hidden" id="strShokuzaiCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" />
		</td>
		<!-- 食材名称 -->
		<td class="cell_field cell_left" rowspan="<% = xAreaMeiRowSpan %>" nowrap>
		    <% = aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx) %>
		</td>
		<!-- 規格 -->
		<td class="cell_field cell_left" rowspan="<% = xAreaMeiRowSpan %>" nowrap>
		    <% = aparrRecordTbl(IDX_KIKAKU, vIdx) %>
		</td>
		<!-- 発注支援方式 -->
		<td class="cell_field cell_center" rowspan="<% = xAreaMeiRowSpan %>" nowrap>
			<% '発注点発注で、パターン絞り込みを行っている際は、食材単位での操作ではないため、発注支援区分をラベル表示にする(※他パターンの登録がない場合は選択可) %>
			<% If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN AND apHacchutenSuryouPatternCd <> P_CON_HACCHUTEN_SURYOU_PATTERN_ALL And CInt(aparrRecordTbl(IDX_OTHER_PATTERN_FLG, vIdx)) = P_CON_OTHER_PATTERN_EXIST) Then %>
				<% = xKubunLabel %>
				<input type="hidden" id="intShienKubun_<%=vIdx%>" value="<%=xKubun%>">
			<% Else %>
				<select id="intShienKubun_<%=vIdx%>" class="clsShienKubun" onchange="asChangeShienKubun(<% = vIdx %>,<% = xAreaMeiRowSpan %>);">
					<option value="0" <% If xKubun = 0 Then %> selected <% End If %>>対象外</option>
					<% If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then %>
						<option value="3" <% If xKubun = 3 Then %> selected <% End If %>>適正(発注点)</option>
						<option value="6" <% If xKubun = 6 Then %> selected <% End If %>>適正(発注点なし)</option>
						<option value="4" <% If xKubun = 4 Then %> selected <% End If %>>定量(発注点)</option>
					<% ElseIf( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then %>
						<option value="5" <% If xKubun = 5 Then %> selected <% end if %>>定量(固定)</option>
						<option value="1" <% If xKubun = 1 Then %> selected <% end if %>>定量(売上連動)</option>
						<option value="2" <% If xKubun = 2 Then %> selected <% end if %>>使用量予測</option>
                    <% Else %>
						<option value="7" <% If xKubun = 7 Then %> selected <% end if %>>定量(売上予測連動)</option>
					<% End If %>
				</select>
			<% End If %>
		</td>
	<% Else %>
		<input type="hidden" id="strShokuzaiCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" />
		<input type="hidden" id="intShienKubun_<% = vIdx %>" class="cls_hidShienKbn_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" value="<% = xKubun %>" />
	<% End If %>

	<% If( apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then %>
		<!-- ﾊﾟﾀｰﾝ名 -->
		<td class="cell_field cell_center" nowrap>
			<% = aparrRecordTbl(IDX_PATTERN_NAME, vIdx) %>
			<input type="hidden" id="hidPatternCd_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_PATTERN_CODE, vIdx) %>" />
		</td>
		<!-- 発注点 -->
		<td id="hacchuTenCell_<%=vIdx%>" class="<% = xGyotaiDataClass %>cell_field cell_center" nowrap>
			<input type="text" id="txtHacchuTen_<%=vIdx%>" class="txtNum8 <%=xHacchutenClass%> clsHacchuten_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" 
			  style="ime-mode:disabled; <% = xHacchutenTextVisible %>" <%=xHacchutenDisabled%> maxlength="8" value="<%=cfRoundFormatNumber(aparrRecordTbl(IDX_HACCHUTEN, vIdx),1)%>" onblur="asBtnPlusMinusTapped(this.id,0,1);" onchange="asChangeBackgroundColor(<% = vIdx %>);" >
	          <% If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then %>
	                <button type='button' class='btnPlus clsHacchuten_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>'  style='background-color:lightgray; <% = xHacchutenTextVisible %>'
	                 <%=xHacchutenDisabled%> onClick="asBtnPlusMinusTapped('txtHacchuTen_<%=vIdx%>',1,1);"><span style="color:green">＋</span></button>
	                <button type='button' class='btnMinus clsHacchuten_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>' style='background-color:lightgray; <% = xHacchutenTextVisible %>'
	                 <%=xHacchutenDisabled%> onClick="asBtnPlusMinusTapped('txtHacchuTen_<%=vIdx%>',-1,1);"><span style="color:red">－</span></button>
	          <% End If %>
			<div id="lblHacchuten_<%=vIdx%>" class="cls_lblHacchuten_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" 
			   style="<% = xHacchutenLabelVisible %> width:60px; text-align:right;"><% = aparrRecordTbl(IDX_TEKISEIZAIKO, vIdx) %></div>
		</td>
		<!-- 適正在庫数 -->
		<td id="tekiseiZaikoSuCell_<%=vIdx%>" class="<% = xGyotaiDataClass %>cell_field cell_center" nowrap>
			<input type="text"   id="txtTekiseiZaikoSu_<%=vIdx%>" class="txtNum7  <%=xTekiyoZaikoClass%> clsTekiseiZaikoSu_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>"
			 <%=xTekiyoZaikoDisabled%> maxlength="6" value="<% = aparrRecordTbl(IDX_TEKISEIZAIKO, vIdx) %>" onChange="cfTekiseiZaikoSuChange(this); asChangeBackgroundColor(<% = vIdx %>);" onblur="if( this.value == '' ){ this.value='0'; }" >
			<input type="hidden" id="idhidTekiseiZaikoSu_<%=vIdx%>" value="<% = aparrRecordTbl(IDX_TEKISEIZAIKO, vIdx) %>">
	          <% If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then %>
	                <button type='button' class='btnPlus clsTekiseiZaikoSu_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>'  style='background-color:lightgray;' 
	                 <%=xTekiyoZaikoDisabled%> onClick="asBtnPlusMinusTapped('txtTekiseiZaikoSu_<%=vIdx%>',1,0);"><span style="color:green">＋</span></button>
	                <button type='button' class='btnMinus clsTekiseiZaikoSu_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>' style='background-color:lightgray;' 
	                 <%=xTekiyoZaikoDisabled%> onClick="asBtnPlusMinusTapped('txtTekiseiZaikoSu_<%=vIdx%>',-1,0);"><span style="color:red">－</span></button>
	          <% End If %>
		</td>
		<!-- 定量 -->
		<td id="teiryoCell_<%=vIdx%>" class="<% = xGyotaiDataClass %>cell_field cell_center" nowrap>
			<input type="text" id="txtTeiryo_<% = vIdx %>" class="txtNum7 <%=xTeiryoSuClass%> clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" <%=xTeiryoSuDisabled%> maxlength="6"
			 value="<% = xTeiryoSu %>"  onblur="if( this.value == '' ){ this.value='0'; } " onChange="asTeiryoChange_HacchuTanniCalc(this.id); asChangeBackgroundColor(<% = vIdx %>);" />
	          <% If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then %>
	                <button type='button' class='btnPlus clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>'  style='background-color:lightgray;' 
	                 <%=xTeiryoSuDisabled%> onClick="asBtnPlusMinusTapped('txtTeiryo_<%=vIdx%>',1,0); "><span style="color:green">＋</span></button>
	                <button type='button' class='btnMinus clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>' style='background-color:lightgray;' 
	                 <%=xTeiryoSuDisabled%> onClick="asBtnPlusMinusTapped('txtTeiryo_<%=vIdx%>',-1,0);"><span style="color:red">－</span></button>
	          <% End If %>
		</td>
		<% If( xAreaMeiOutputFlg = 1 )Then %>
		    <!-- 単価単位 -->
			<td class="cell_field cell_center" rowspan="<% = xAreaMeiRowSpan %>" nowrap>
			    <% = aparrRecordTbl(IDX_TANKATANI, vIdx) %>
			</td>
		    <!-- 単価 -->
			<td class="cell_field cell_right" rowspan="<% = xAreaMeiRowSpan %>" nowrap>
		        <% = FormatNumber(CLng(aparrRecordTbl(IDX_TANKA, vIdx)),False,True,False,True) %>
			</td>
		<% End If %>
	<% Else %>
		<!-- ﾊﾟﾀｰﾝ名 -->
		<input type="hidden" id="hidPatternCd_<% = vIdx %>" value="0" />
		<!-- ○日あたりの定量 -->
    <% If apintHacchuShienKbn = P_CON_COL_SHIEN_KUBUN_HITANNI AND apintTeiryouNyuryokuTanni = P_CON_RDO_HACCHUTANNI_NYURYOKU Then %>
    	<td class="cell_field cell_right <% = xHacchuTanniDisableColorClass %> clsHacchuTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" nowrap>
		<span id="lblTeiryosu_TankaTanni_<% = vIdx %>" class="clsTeiryoHacchuTanni_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>"><%= xTeiryoSu %></span>
		<input type="hidden" id="hidTeiryosu_TankaTanni_<% = vIdx %>" class="clshidTeiryoHacchuTanni_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" value="<% = xTeiryoSu %>">
    <% Else %>
		<td class="cell_field cell_center" nowrap>
            <% If apintHacchuShienKbn = P_CON_COL_SHIEN_KUBUN_HITANNI AND apintTeiryouNyuryokuTanni = P_CON_RDO_TANKATANNI_NYURYOKU Then %>
			    <input type="text" id="txtTeiryo_<% = vIdx %>" class="txtNum13 <%=xTeiryoSuClass%> clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" <%=xTeiryoSuDisabled%> maxlength="12"
			    value="<% = xTeiryoSu %>" onblur="if( this.value == '' ){ this.value='0'; }" onChange="asTeiryoChange_TankaTanniNyuryokuCalc(this.id);" />
            <% Else %>
                <input type="text" id="txtTeiryo_<% = vIdx %>" class="txtNum7 <%=xTeiryoSuClass%> clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" <%=xTeiryoSuDisabled%> maxlength="6"
			    value="<% = xTeiryoSu %>" onblur="if( this.value == '' ){ this.value='0'; }" onChange="asTeiryoChange_HacchuTanniCalc(this.id);" />
	            <% If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then %>
	                  <button type='button' class='btnPlus clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>'  style='background-color:lightgray;' 
	                   <%=xTeiryoSuDisabled%> onClick="asBtnPlusMinusTapped('txtTeiryo_<%=vIdx%>',1,0);asTeiryoChange_HacchuTanniCalc('txtTeiryo_<%=vIdx%>');"><span style="color:green">＋</span></button>
	                  <button type='button' class='btnMinus clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>' style='background-color:lightgray;' 
	                   <%=xTeiryoSuDisabled%> onClick="asBtnPlusMinusTapped('txtTeiryo_<%=vIdx%>',-1,0);asTeiryoChange_HacchuTanniCalc('txtTeiryo_<%=vIdx%>');"><span style="color:red">－</span></button>
	            <% End If %>
            <% End If %>
       <% End If %>
		</td>
		<!-- 単価単位 -->
		<td class="cell_field cell_center" rowspan="<% = xAreaMeiRowSpan %>" nowrap>
		    <% = aparrRecordTbl(IDX_TANKATANI, vIdx) %>
		</td>
		<!-- 単価 -->
		<td class="cell_field cell_right" rowspan="<% = xAreaMeiRowSpan %>" nowrap>
		    <% = FormatNumber(CLng(aparrRecordTbl(IDX_TANKA, vIdx)),False,True,False,True) %>
		</td>
	<% End If %>
	<% If( xAreaMeiOutputFlg = 1 )Then %>
		<!-- 入数 -->
		<td class="cell_field cell_right" rowspan="<% = xAreaMeiRowSpan %>" nowrap>
			<% = afFormatDecimal(aparrRecordTbl(IDX_HACCHU_IRISU, vIdx),3) %>
		</td>
	<% End If %>
	<!-- 定量数(発注単位) -->
    <%If apintHacchuShienKbn = P_CON_COL_SHIEN_KUBUN_HITANNI AND apintTeiryouNyuryokuTanni = P_CON_RDO_HACCHUTANNI_NYURYOKU Then%>
        <td class="cell_field cell_center" nowrap>
	        <input type="text" id="txtTeiryoHacchu_<% = vIdx %>" class="txtNum11 <%=xTeiryoSuClass%> clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" <%=xTeiryoSuDisabled%> maxlength="10"
	        value="<% = aparrRecordTbl(IDX_TEIRYO, vIdx) %>" onblur="if( this.value == '' ){ this.value='0'; }" onChange="asTeiryoChange_HacchuTanniNyuryokuCalc(this.id);" />
    <%Else %>
	    <td class="cell_field cell_right <% = xHacchuTanniDisableColorClass %> clsHacchuTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" nowrap>
		    <span id="lblTeiryosu_HacchuTanni_<% = vIdx %>" class="clsTeiryoHacchuTanni_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>"><% = aparrRecordTbl(IDX_TEIRYO, vIdx) %></span>
		    <input type="hidden" id="hidTeiryosu_HacchuTanni_<% = vIdx %>" class="clshidTeiryoHacchuTanni_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" value="<% = aparrRecordTbl(IDX_TEIRYO, vIdx) %>">
    <%End If %>
	</td>
	<% If( xAreaMeiOutputFlg = 1 )Then %>
		<!-- 発注単位 -->
		<td class="cell_field cell_center clsHacchuTanni_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" rowspan="<% = xAreaMeiRowSpan %>" nowrap>
			<% = aparrRecordTbl(IDX_HACCHU_TANI, vIdx) %>
		</td>
	<% End If %>
	<input type="hidden" id="hidHacchuIrisu_<% = vIdx %>" value="<% = afFormatDecimal(aparrRecordTbl(IDX_HACCHU_IRISU, vIdx),3) %>" />
	<input type="hidden" id="hidMeisaiHenkoFlg_<% = vIdx %>" class="clsMeisaiHenkoFlg_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" value="<% =aparrRecordTbl(IDX_MEISAI_HENKOU, vIdx) %>" />
	<input type="hidden" id="hidGyotaiDataHenkoFlg_<% = vIdx %>" value="<%=xGyotaiDataFlg%>" />
	
	<% If(  apintHacchuShienKbn = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN AND apHacchutenSuryouPatternCd = P_CON_HACCHUTEN_SURYOU_PATTERN_ALL )Then %>
		<!-- コピー↓ -->
	    <% If( xAreaMeiOutputFlg = 1 )Then %>
			<td class="cell_field cell_center"  rowspan="<% = xAreaMeiRowSpan %>" style="vertical-align:text-bottom; padding-top:4px;">
				<img class="img_button" src="<% = G_CON_IMG_BTN_COPY_YAJIRUSHI %>" id="imgCopy" 
				   onClick="asSyokuzaiTanniTextVerticaCopy(<% = vIdx %> , '<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>');"/>
			</td>
		<% End If %>
	<% End If %>
</tr>
<%
End Sub

Sub asCsvDownload()

'************************************************************************
'*  関数名　　: Sub asCsvDownload()
'*  機能概要　: データ取得処理を実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 22.8.22 新規作成 by大隈
'************************************************************************
    
    agResult = false
    xListCnt = -1
	
    '--------------------------------------------------
    ' 表示データを取得(レコードセット)
    '--------------------------------------------------
    If Not afSelectMeisai_Data() Then
        Exit Sub
    End If

    '--------------------------------------------------
    ' 出力件数のチェック
    '--------------------------------------------------
    If Cbool(Request("hidExecuteChk")) Then
        Exit Sub
    End If
    If xListCnt=0 Then
        Exit Sub
    End If
    '最大件数オーバー
    If xListCnt > P_CON_CSVOUTPUT_MAXRECORDS Then
        Exit Sub
    End If

    '--------------------------------------------------
    ' ダウンロードデータを取得
    '--------------------------------------------------
    If Not afSet_DownLoadFile() Then Exit Sub

    agResult = True
End Sub
%>

<%
Function afSet_DownLoadFile()
'************************************************************************
'*	関数名		: afSet_DownLoadFile 
'*	機能概要	: ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙの取得
'*	引数		: 無し
'*	備考		:
'*  更新履歴  : Rev 22.8.22 新規作成 by大隈
'************************************************************************
    Dim xHed
    Dim xIdx
    Dim xCol
	Dim xBuf
	Dim xSub
	xBuf = ""
	xSub = ""

    afSet_DownLoadFile = false 

    'ﾀﾞｳﾝﾛｰﾄﾞ
	Response.Expires = 0
	Response.Buffer = true
	Response.Clear
	'HTTPヘッダ
	Response.AddHeader "Content-Disposition","filename=shokuzaiSetting.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=x-sjis"
	Response.ContentType = "application/x-download"

    '--------------------------------------------------
    ' 出力
    '--------------------------------------------------
	'ヘッダ部データ取得
    xHed = "企業CD,企業名称,業態CD,業態名称,店舗CD,店舗名称,企業食材CD,企業食材名称,規格,発注支援計算方法,発注定量,単価単位,発注入数,単価,発注単位,発注点数量ﾊﾟﾀｰﾝCD,発注点数量ﾊﾟﾀｰﾝ名称,発注点,適正在庫数,発注定量_単価単位"
  
    'ヘッダ出力
    Response.Write xHed
    Response.Write VbNewLine

    For xCol = 0 To UBound(xListTbl, 2) 
        xBuf = ""
        xBuf = xBuf & xListTbl(0, xCol) & ","
        xBuf = xBuf & xListTbl(1, xCol) & ","
        xBuf = xBuf & xListTbl(2, xCol) & ","
        xBuf = xBuf & xListTbl(3, xCol) & ","
        xBuf = xBuf & xListTbl(4, xCol) & ","
        xBuf = xBuf & xListTbl(5, xCol) & ","
        xBuf = xBuf & xListTbl(6, xCol) & ","
        xBuf = xBuf & xListTbl(7, xCol) & ","
        xBuf = xBuf & xListTbl(8, xCol) & ","
        xBuf = xBuf & xListTbl(9, xCol) & ","
        xBuf = xBuf & xListTbl(10, xCol) & ","
        xBuf = xBuf & xListTbl(11, xCol) & ","
        xBuf = xBuf & xListTbl(12, xCol) & ","
        xBuf = xBuf & xListTbl(13, xCol) & ","
        xBuf = xBuf & xListTbl(14, xCol) & ","
        xBuf = xBuf & xListTbl(15, xCol) & ","
        xBuf = xBuf & xListTbl(16, xCol) & ","
        xBuf = xBuf & xListTbl(17, xCol) & ","
        xBuf = xBuf & xListTbl(18, xCol) & ","
        xBuf = xBuf & xListTbl(19, xCol)

        Response.Write xBuf
        Response.Write VbNewLine
    Next
    
    Response.flush
    afSet_DownLoadFile = true 
     	
End Function
%>
<%
Function afSelectCsvData()
'************************************************************************
'*  関数名      : afSelectCsvData
'*  機能概要    : DBからCSVダウンロードデータ抽出
'*  引数        : 無し
'*  戻り値      : 無し
'*	備考		: 本関数に修正が発生した場合、以下にも修正が必要になる場合があります。
'*  更新履歴    : Rev 22.8.26 V2A9-352 食材管理設定マスタへのDL/UL機能の追加 by大隈 
'************************************************************************
    Dim xIdx
    Dim xSql
    Dim xResultCode
    Dim xParameterList
    Set xParameterList = New ParameterList
    xSql = ""
xSql = xSql & " SELECT "
xSql = xSql & "    WM_食材管理設定2014.企業CD, "
xSql = xSql & "    M_企業.企業名称, "
xSql = xSql & "    WM_食材管理設定2014.業態CD, "
xSql = xSql & "    業態名称, "
xSql = xSql & "    WM_食材管理設定2014.店舗CD, "
xSql = xSql & "    店舗名称, "
xSql = xSql & "    企業食材CD, "
xSql = xSql & "    企業食材名称, "
xSql = xSql & "    規格, "
xSql = xSql & "    発注支援計算方法, "
xSql = xSql & "    発注定量, "
xSql = xSql & "    単価単位, "
xSql = xSql & "    発注入数, "
xSql = xSql & "    単価, "
xSql = xSql & "    発注単位, "
xSql = xSql & "    発注点数量ﾊﾟﾀｰﾝCD, "
xSql = xSql & "    発注点数量ﾊﾟﾀｰﾝ名称, "
xSql = xSql & "    発注点, "
xSql = xSql & "    適正在庫数, "
xSql = xSql & "    発注定量_単価単位 "
xSql = xSql & " FROM "
xSql = xSql & "    WM_食材管理設定2014 "
xSql = xSql & "    INNER JOIN "
xSql = xSql & "        M_企業 "
xSql = xSql & "    ON  WM_食材管理設定2014.企業CD = M_企業.企業CD "
xSql = xSql & "    INNER JOIN "
xSql = xSql & "        M_業態 "
xSql = xSql & "    ON  WM_食材管理設定2014.企業CD = M_業態.企業CD "
xSql = xSql & "    AND WM_食材管理設定2014.業態CD = M_業態.業態CD "
xSql = xSql & "    INNER JOIN "
xSql = xSql & "        M_店舗 "
xSql = xSql & "    ON  WM_食材管理設定2014.企業CD = M_店舗.企業CD "
xSql = xSql & "　　AND WM_食材管理設定2014.店舗CD = M_店舗.店舗CD "
xSql = xSql & " WHERE WM_食材管理設定2014.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)  

    Select Case xResultCode
    Case SQL_SUCCESS
        afSelectMeisai_SHORI_MODE_HANSEIHIN = True
    Case SQL_DATA_NONE
        afSelectMeisai_SHORI_MODE_HANSEIHIN = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select

    Set xParameterList = Nothing

End Function
%>
<%
Function afConvertVarcharCSV(csv)
'************************************************************************
'*  関数名　　: Sub afConvertVarcharCSV()
'*  機能概要　: CSVをシングルコーテション書式に変換
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 22.8.17 V2A9-352 食材管理設定マスタへのDL/UL機能の追加 by大隈 

'************************************************************************
    afConvertVarcharCSV = ""
    Dim xValue
    xValue = Split(csv,",")
    Dim i 
    For i = 0 To UBound(xValue)
        afConvertVarcharCSV = afConvertVarcharCSV + "'" + xValue(i) + "',"
    Next 
    If i <> 0 then
        afConvertVarcharCSV = Left(afConvertVarcharCSV,Len(afConvertVarcharCSV)-1)
    End If
End Function
%>
<%
Function afCalcRowspan(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub afCalcRowspan()
'*  機能概要    : 渡されたindex以降同じ食材CDの行のRowSpanを計算し、返す
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
	Const IDX_SHOKUZAI_CODE			= 0
	Dim xIdx
	xIdx = vIdx
	afCalcRowspan = 1
	Do while( xIdx+1 < aplngRecordCnt )
		If( CStr(aparrRecordTbl(IDX_SHOKUZAI_CODE,xIdx)) <> CStr(aparrRecordTbl(IDX_SHOKUZAI_CODE,xIdx+1)) )Then
			Exit Do
		End If
		afCalcRowspan = afCalcRowspan + 1
		xIdx = xIdx + 1
	Loop
End Function


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
