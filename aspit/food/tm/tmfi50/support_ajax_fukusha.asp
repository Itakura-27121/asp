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
<!--#INCLUDE FILE="../tmfi50/const.asp"-->
<!--#INCLUDE FILE="../tmfi50/support_html.asp"-->
<!--#INCLUDE FILE="../tmfi50/support_vbs.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->

<%
'************************************************************************
'*  ファイル名  : support_ajax_fukusha.asp
'*  機能概要    : 複写機能用ajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	'■変数宣言
	Dim apRequestDataMap

	Dim apintDisplayCount			'表示件数
	Dim apstrWorkCreateDate			'ワーク作成日時
    Dim apintResultCode             '結果コード
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID

    Dim apstrKitenDay                   '基点日

    '【複写元情報】
    Dim apFukushaMotoTenpoHyojijun                              '複写元店舗表示順(店舗セレクト選択値)
    Dim apFukushaMotoTenpoCd                                    '複写元店舗CD
    Dim apFukushaMotoTenpoMeisho                                '複写元店舗名称
    Dim apFukushaMotoKijunNissu                                 '複写元基準日数
    Dim apFukushaMotoKijunUriageKingaku                         '複写元基準売上金額
    Dim apFukushaMotoHattyuShienHoshikiTeiryoKotei_Count        '複写元の発注支援方式が定量(固定)の設定の数
    Dim apFukushaMotoHattyuShienHoshikiTeiryoUriageRendo_Count  '複写元の発注支援方式が定量(売上連動)の設定の数
    Dim apFukushaMotoHattyuShienHoshikiShiyoryoYosoku_Count     '複写元の発注支援方式が使用量予測の設定の数

    '【複写先情報】
    Dim apFukushaSakiTenpoHyojijun                              '複写先店舗表示順(店舗セレクト選択値)
    Dim apFukushaSakiTenpoCdCSV                                 '複写先店舗CDのCSV形式(チェックONの店舗CDがCSV形式で入る)
    Dim apFukushaSakiTenpoMeisho                                '複写先店舗名称("、"で連結されたものが入る)

    '【複写先店舗ページ遷移用】
    Dim apFukushaSakiTenpoSearchResultFlg                       '複写先店舗検索検索結果フラグ
    Dim apFukushaSakiTenpoSearchTotalDataCount                  '複写先店舗検索データ総数
	Dim apFukushaSakiTenpoSearchRecordTbl()			            '複写先店舗検索表示レコード配列
    Dim aplngRcdNumber                                          'レコード位置

    '【更新時用】
    Dim apUpdatePhase
	
    'POSTされた値を取得
	Set apRequestDataMap = New RequestDataMap
	
	'POSTされた値を取得
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrKitenDay				= apRequestDataMap.GetStr("idSelect_Common_KitenDay")
	apintShoriMode			    = apRequestDataMap.GetInt("intShoriMode", 0)

	Select Case apintShoriMode
	Case P_CON_FUKUSHA_MODE_FukushaSakiTenpoKakutei '複写先店舗確定
        apFukushaMotoTenpoMeisho        = apRequestDataMap.GetStr("strFukushaMotoTenpoMeisho")
        apFukushaMotoTenpoHyojijun      = apRequestDataMap.GetStr("idTenpoSelector_FukushaMoto")
        apFukushaSakiTenpoHyojijun      = apRequestDataMap.GetStr("idTenpoSelector_FukushaSaki")
	    apintDisplayCount			    = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
        apFukushaSakiTenpoCdCSV         = apRequestDataMap.GetStr("strFukushaSakiTenpoCdCSV")
	Case P_CON_FUKUSHA_MODE_FukushaJikkou           '複写実行
        apFukushaMotoTenpoHyojijun      = apRequestDataMap.GetStr("idTenpoSelector_FukushaMoto")
        apFukushaSakiTenpoCdCSV         = apRequestDataMap.GetStr("strFukushaSakiTenpoCdCSV")
        apFukushaMotoKijunNissu         = apRequestDataMap.GetStr("KijunNissu")
        apFukushaMotoKijunUriageKingaku = apRequestDataMap.GetStr("KijunUriageKingaku")
	Case P_CON_FUKUSHA_MODE_FukushaNaiyoHyouji      '複写内容表示
        apFukushaMotoTenpoHyojijun      = apRequestDataMap.GetStr("idTenpoSelector_FukushaMoto")
        apFukushaSakiTenpoCdCSV         = apRequestDataMap.GetStr("strFukushaSakiTenpoCdCSV")
	    apintDisplayCount			    = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
        apFukushaMotoTenpoMeisho        = apRequestDataMap.GetStr("strFukushaMotoTenpoMeisho")
        apFukushaMotoTenpoHyojijun      = apRequestDataMap.GetStr("idTenpoSelector_FukushaMoto")
	    apstrWorkCreateDate			    = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	    apintCurrentPage			    = apRequestDataMap.GetInt("intCurrentPage", 1)
	    apstrSourceId				    = apRequestDataMap.GetStr("strSourceId")
        apFukushaMotoKijunNissu         = apRequestDataMap.GetStr("KijunNissu")
        apFukushaMotoKijunUriageKingaku = apRequestDataMap.GetStr("KijunUriageKingaku")
	Case P_CON_FUKUSHA_MODE_Koushin                 '更新
        apFukushaMotoTenpoHyojijun      = apRequestDataMap.GetStr("idTenpoSelector_FukushaMoto")
	    apstrWorkCreateDate			    = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
        apFukushaSakiTenpoCdCSV         = apRequestDataMap.GetStr("strFukushaSakiTenpoCdCSV")
        apFukushaMotoKijunNissu         = apRequestDataMap.GetStr("KijunNissu")
        apFukushaMotoKijunUriageKingaku = apRequestDataMap.GetStr("KijunUriageKingaku")
        apUpdatePhase                   = apRequestDataMap.GetLng("UpdatePhase", P_CON_UPDATE_PHASE_CHECK)
    End Select

	apintResultCode             = G_CON_RESULT_CODE_SUCCESSFUL
	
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
	Call asMain_MeisaiSearch()

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
	    Select Case apintShoriMode
	    Case P_CON_FUKUSHA_MODE_FukushaSakiTenpoKakutei                     '複写先店舗確定
            Call asCreateHtml_FukushaStep4()
	    Case P_CON_FUKUSHA_MODE_FukushaJikkou,P_CON_FUKUSHA_MODE_Koushin    '複写実行、更新
            Call asCreateHtml_FukushaStep5_Jikkou()
	    Case P_CON_FUKUSHA_MODE_FukushaNaiyoHyouji                          '複写内容表示
            Call asCreateHtml_FukushaStep5()
        End Select
    Case P_CON_RESULT_CODE_UPDATE_CHECK_NEED
        Call asCreateHtml_FukushaStep5_Jikkou()
    Case Else
	    Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
    End Select
	Set apRequestDataMap = Nothing

Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
    Dim xIdx
    Dim xArrayFukushaSakiTenpoCd
	
    '選択店舗表示順から店舗CDを取得する
    apFukushaMotoTenpoCd = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apFukushaMotoTenpoHyojijun, apblnConst_DebugMode)

	Select Case apintShoriMode
	Case P_CON_FUKUSHA_MODE_FukushaSakiTenpoKakutei '複写先店舗確定
	    '--------------------------------------------------------
	    ' M_食材管理設定(複写元)を取得
	    '--------------------------------------------------------
	    If Not afGetM_ShokuzaiKanriSettei_FukushaMoto() Then
		    Exit Sub
	    End If

	    '--------------------------------------------------------
	    ' M_発注支援基本設定を取得
	    '--------------------------------------------------------
	    If Not afGetM_HattyuShienKihonSettei() Then
		    Exit Sub
	    End If

	    '--------------------------------------------------------
	    ' M_食材管理設定(複写先)を取得
	    '--------------------------------------------------------
	    If Not afGetFukushaSakiTenpoJouhou() Then
		    Exit Sub
	    End If

	Case P_CON_FUKUSHA_MODE_FukushaJikkou,P_CON_FUKUSHA_MODE_Koushin      '複写実行、更新
        xArrayFukushaSakiTenpoCd = Split(apFukushaSakiTenpoCdCSV,",")

        If apintShoriMode = P_CON_FUKUSHA_MODE_Koushin And apUpdatePhase = P_CON_UPDATE_PHASE_CHECK Then
		    '--------------------------------------------------------
		    ' 画面の内容をワークテーブルに反映
		    '--------------------------------------------------------
		    If Not afUpdateWork_Input() Then
			    Exit Sub
		    End If
	        '--------------------------------------------------------
	        ' 基準チェックフラグを設定する
	        '--------------------------------------------------------
	        If Not afSetKijunCheckFlag() Then
                apintResultCode = G_CON_RESULT_CODE_NG
	        End If
		    Exit Sub
        Else
            For xIdx = 0 To Ubound(xArrayFukushaSakiTenpoCd)
                'トランザクション開始
	            objConn.BeginTrans
	            '--------------------------------------------------------
	            ' M_履歴_食材管理設定の登録
	            '--------------------------------------------------------
	            If Not afInsert_RirekiM_ShokuzaiKanriSettei(xArrayFukushaSakiTenpoCd(xIdx)) Then
                    apintResultCode = G_CON_RESULT_CODE_NG
		            objConn.RollbackTrans
		            Exit Sub
	            End If	
	
	            '--------------------------------------------------------
	            ' M_食材管理設定の削除
	            '--------------------------------------------------------
	            If Not afDeleteM_ShokuzaiKanriSettei(xArrayFukushaSakiTenpoCd(xIdx)) Then
                    apintResultCode = G_CON_RESULT_CODE_NG
		            objConn.RollbackTrans
		            Exit Sub
	            End If

	            '--------------------------------------------------------
	            ' M_食材管理設定に登録(複写元→複写先)
	            '--------------------------------------------------------
	            If Not afInsertM_ShokuzaiKanriSettei(xArrayFukushaSakiTenpoCd(xIdx)) Then
                    apintResultCode = G_CON_RESULT_CODE_NG
		            objConn.RollbackTrans
		            Exit Sub
	            End If

	            '--------------------------------------------------------
	            ' M_発注支援基本設定の更新(複写元→複写先)
	            '--------------------------------------------------------
	            If Not afUpdateTable_Sien(xArrayFukushaSakiTenpoCd(xIdx)) Then
                   apintResultCode = G_CON_RESULT_CODE_NG
		            objConn.RollbackTrans
		            Exit Sub
	            End If

                'コミット
	            objConn.CommitTrans
            Next
        End If
	Case P_CON_FUKUSHA_MODE_FukushaNaiyoHyouji '複写内容表示
        'Call asCreateHtml_FukushaStep5()
	    If apstrSourceId = "" Then
		    '--------------------------------------------------------
		    ' ワークテーブル内のデータ事前削除
		    '--------------------------------------------------------
		    If Not afDeleteWork_MeisaiSearch() Then
			    Exit Sub
		    End If
		
'            xArrayFukushaSakiTenpoCd = Split(apFukushaSakiTenpoCdCSV,",")
'            For xIdx = 0 To Ubound(xArrayFukushaSakiTenpoCd)
'		        '--------------------------------------------------------
'		        ' 検索結果を全てワークテーブルに登録
'		        '--------------------------------------------------------
'		        If Not afInsertWork_MeisaiSearch(xArrayFukushaSakiTenpoCd(xIdx)) Then
'			        Exit Sub
'		        End If
'            Next

		    '--------------------------------------------------------
		    ' 複写先店舗名称を取得
		    '--------------------------------------------------------
	        If Not afGetFukushaSakiTenpoMeisho() Then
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
		    
		    '--------------------------------------------------------
		    ' 複写先店舗名称を取得
		    '--------------------------------------------------------
	        If Not afGetFukushaSakiTenpoMeisho() Then
		        Exit Sub
	        End If		    
		    
	    End If
	
	    '--------------------------------------------------------
	    ' 画面指定に応じてワークテーブルの行番号を更新
	    '--------------------------------------------------------
	    If apstrSourceId = "" Then
		    If Not afUpdateWork_RowNumber() Then
			    Exit Sub
		    End If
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
	Case Else
	    '処理なし
	End select
	
End Sub

Function afGetM_ShokuzaiKanriSettei_FukushaMoto()
'************************************************************************
'*  関数名      : Function afGetM_ShokuzaiKanriSettei_FukushaMoto
'*  機能概要    : M_食材管理設定(複写元)を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xlngRecordCnt			'表示レコード件数
	Dim xarrRecordTbl()			'表示レコード配列

	afGetM_ShokuzaiKanriSettei_FukushaMoto = False
	
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "        SELECT "
    xSql = xSql & "              'X' "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_食材管理設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_食材管理設定.企業CD = ? "
    xSql = xSql & "            AND M_食材管理設定.店舗CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
	Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngRecordCnt, xarrRecordTbl, "afGetM_ShokuzaiKanriSettei_FukushaMoto(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintResultCode = P_CON_RESULT_CODE_NO_DATA_SHOKUZAIKANRISETTEI
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select

    xParameterList.Clear()
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              COUNT(*)  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_食材管理設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_食材管理設定.企業CD = ? "
    xSql = xSql & "            AND M_食材管理設定.店舗CD = ? "
    xSql = xSql & "            AND M_食材管理設定.発注支援計算方法 = 5 "
    xSql = xSql & "    ) AS '定量(固定)' "
    xSql = xSql & "    , (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              COUNT(*)  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_食材管理設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_食材管理設定.企業CD = ? "
    xSql = xSql & "            AND M_食材管理設定.店舗CD = ? "
    xSql = xSql & "            AND M_食材管理設定.発注支援計算方法 = 1 "
    xSql = xSql & "    ) AS '定量(売上連動)' "
    xSql = xSql & "    , (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              COUNT(*)  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_食材管理設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_食材管理設定.企業CD = ? "
    xSql = xSql & "            AND M_食材管理設定.店舗CD = ? "
    xSql = xSql & "            AND M_食材管理設定.発注支援計算方法 = 2 "
    xSql = xSql & "    ) AS 使用量予測 "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
	Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
	Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
	Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngRecordCnt, xarrRecordTbl, "afGetM_ShokuzaiKanriSettei_FukushaMoto(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        apFukushaMotoHattyuShienHoshikiTeiryoKotei_Count       = xarrRecordTbl(0, 0)
        apFukushaMotoHattyuShienHoshikiTeiryoUriageRendo_Count = xarrRecordTbl(1, 0)
        apFukushaMotoHattyuShienHoshikiShiyoryoYosoku_Count    = xarrRecordTbl(2, 0)
	End Select
	
	Set xParameterList = Nothing
	
	afGetM_ShokuzaiKanriSettei_FukushaMoto = True
	
End Function

Function afGetM_HattyuShienKihonSettei()
'************************************************************************
'*  関数名      : Function afGetM_HattyuShienKihonSettei
'*  機能概要    : M_発注支援基本設定(複写元)を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xlngRecordCnt			'表示レコード件数
	Dim xarrRecordTbl()			'表示レコード配列

	afGetM_HattyuShienKihonSettei = False
	
	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""
    xSql = xSql & "        SELECT "
    xSql = xSql & "              M_発注支援基本設定.基準日数 "
    xSql = xSql & "            , M_発注支援基本設定.基準売上金額 "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_発注支援基本設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_発注支援基本設定.企業CD = ? "
	xSql = xSql & "            AND M_発注支援基本設定.店舗CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
	Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngRecordCnt, xarrRecordTbl, "afGetM_HattyuShienKihonSettei(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintResultCode = P_CON_RESULT_CODE_NO_DATA_HATTYUSHIENKIHONSETTEI
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        apFukushaMotoKijunNissu = xarrRecordTbl(0, 0)
        apFukushaMotoKijunUriageKingaku = xarrRecordTbl(1, 0)
	End Select
	
	Set xParameterList = Nothing
	
	afGetM_HattyuShienKihonSettei = True
	
End Function

Function afGetFukushaSakiTenpoJouhou()
'************************************************************************
'*  関数名      : Function afGetFukushaSakiTenpoJouhou
'*  機能概要    : 複写先店舗情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx

    '【ページ遷移用】
    Dim xPageHoukou         '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
	Dim xMaxCount			'データ表示件数
    Dim xPageMoveFlag       'ページ遷移フラグ

	afGetFukushaSakiTenpoJouhou = False

    xPageHoukou    = apRequestDataMap.GetInt("intMeisai_PageHoukou",0)
	xMaxCount      = apRequestDataMap.GetInt("intMeisai_MaxCount",10)
	aplngRcdNumber = apRequestDataMap.GetInt("lngMeisai_RcdNumber",0)
    xPageMoveFlag  = apRequestDataMap.GetInt("intPageMoveFlag",0)
	
	Set xParameterList = New ParameterList
    '【複写先店舗一覧表に出力する内容】
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    M_店舗.店舗名称 "
    xSql = xSql & "    , M_発注支援基本設定.基準売上金額 "
    xSql = xSql & "    , M_発注支援基本設定.基準日数 "
    xSql = xSql & "    , (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              COUNT(*)  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_食材管理設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_食材管理設定.企業CD = M_店舗.企業CD  "
    xSql = xSql & "            AND M_食材管理設定.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "            AND M_食材管理設定.発注支援計算方法 = 5 "
    xSql = xSql & "    ) AS '定量(固定)' "
    xSql = xSql & "    , (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              COUNT(*)  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_食材管理設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_食材管理設定.企業CD = M_店舗.企業CD  "
    xSql = xSql & "            AND M_食材管理設定.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "            AND M_食材管理設定.発注支援計算方法 = 1 "
    xSql = xSql & "    ) AS '定量(売上連動)' "
    xSql = xSql & "    , (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              COUNT(*)  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_食材管理設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_食材管理設定.企業CD = M_店舗.企業CD  "
    xSql = xSql & "            AND M_食材管理設定.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "            AND M_食材管理設定.発注支援計算方法 = 2 "
    xSql = xSql & "    ) AS '使用量予測'  "
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN (  "
    xSql = xSql & "            (  "
    xSql = xSql & "                SELECT "
    xSql = xSql & "                      COUNT(*)  "
    xSql = xSql & "                FROM "
    xSql = xSql & "                    M_食材管理設定  "
    xSql = xSql & "                WHERE "
    xSql = xSql & "                    M_食材管理設定.企業CD = M_店舗.企業CD  "
    xSql = xSql & "                    AND M_食材管理設定.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "            ) > 0 "
    xSql = xSql & "        )  "
    xSql = xSql & "        OR (M_発注支援基本設定.基準売上金額 IS NOT NULL)  "
    xSql = xSql & "        THEN 1  "
    xSql = xSql & "        ELSE 0  "
    xSql = xSql & "        END AS '設定済フラグ' "
    xSql = xSql & "    , M_店舗.店舗CD "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_店舗  "
	xSql = xSql & "    INNER JOIN "
	xSql = xSql & "        ("
	xSql = xSql &           cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apFukushaSakiTenpoHyojijun, xParameterList)
	xSql = xSql & "        ) AS WK_店舗"
	xSql = xSql & "        ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & "        AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
    xSql = xSql & "    LEFT JOIN M_発注支援基本設定  "
    xSql = xSql & "        ON M_発注支援基本設定.企業CD = M_店舗.企業CD  "
    xSql = xSql & "        AND M_発注支援基本設定.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_店舗.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_店舗.店舗CD "

	apFukushaSakiTenpoSearchResultFlg = cfMkSearchTbl_Param(xSql, xParameterList, xPageHoukou, xMaxCount, aplngRcdNumber, apFukushaSakiTenpoSearchTotalDataCount, apFukushaSakiTenpoSearchRecordTbl, "afGetFukushaSakiTenpoJouhou(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apFukushaSakiTenpoSearchResultFlg
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        'ページ遷移時は引き継いだチェックを使用する為、DBからは取得しない
        'If apFukushaSakiTenpoCdCSV = Empty Then
        'If Len(apFukushaSakiTenpoCdCSV) = 0 Then
        'If xPageHoukou = 0 Then
        If xPageMoveFlag = 0 Then
            xParameterList.Clear()
            '【複写先店舗チェックボックス保持用】
            xSql = ""
            xSql = xSql & "SELECT "
            xSql = xSql & "      WK_店舗.店舗CD  "
            xSql = xSql & "FROM "
            xSql = xSql & "    (  "
            xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apFukushaSakiTenpoHyojijun, xParameterList)
            xSql = xSql & "    ) AS WK_店舗  "
            xSql = xSql & "    LEFT JOIN M_発注支援基本設定  "
            xSql = xSql & "        ON M_発注支援基本設定.企業CD = WK_店舗.企業CD  "
            xSql = xSql & "        AND M_発注支援基本設定.店舗CD = WK_店舗.店舗CD  "
            xSql = xSql & "WHERE "
            xSql = xSql & "    WK_店舗.企業CD = ? "
	        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
            xSql = xSql & "    AND CASE  "
            xSql = xSql & "        WHEN (  "
            xSql = xSql & "            (  "
            xSql = xSql & "                SELECT "
            xSql = xSql & "                      COUNT(*)  "
            xSql = xSql & "                FROM "
            xSql = xSql & "                    M_食材管理設定  "
            xSql = xSql & "                WHERE "
            xSql = xSql & "                    M_食材管理設定.企業CD = WK_店舗.企業CD  "
            xSql = xSql & "                    AND M_食材管理設定.店舗CD = WK_店舗.店舗CD "
            xSql = xSql & "            ) > 0 "
            xSql = xSql & "        )  "
            xSql = xSql & "        OR (M_発注支援基本設定.基準売上金額 IS NOT NULL)  "
            xSql = xSql & "        THEN 1  "
            xSql = xSql & "        ELSE 0  "
            xSql = xSql & "        END = 0 "

	        Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetFukushaSakiTenpoJouhou(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	        Case SQL_NG
		        apintResultCode = G_CON_RESULT_CODE_NG
		        Set xParameterList = Nothing
		        Exit Function
	        Case Else
		        'SQL_SUCCESS,SQL_DATA_NONE
                apFukushaSakiTenpoCdCSV = ""
                For xIdx = 0 To aplngRecordCnt -1
                    If Len(apFukushaSakiTenpoCdCSV) Then
                        apFukushaSakiTenpoCdCSV = apFukushaSakiTenpoCdCSV & ","
                    End If
                    apFukushaSakiTenpoCdCSV = apFukushaSakiTenpoCdCSV & aparrRecordTbl(0,xIdx)
                Next
	        End Select
        End If
	End Select

	Set xParameterList = Nothing
	
	afGetFukushaSakiTenpoJouhou = True
	
End Function

Function afSetKijunCheckFlag()
'************************************************************************
'*  関数名      : Function afSetKijunCheckFlag
'*  機能概要    : 基準チェックフラグを設定する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 定量(売上連動)の設定がある場合は要チェック
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afSetKijunCheckFlag = False
	
	Set xParameterList = New ParameterList
    '表示中のワークに定量(売上連動)が存在するかチェック

	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & "FROM "
    xSql = xSql & "    WM_食材管理設定2014 "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WM_食材管理設定2014.SESSIONID = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.作成日時 = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.企業CD = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.店舗CD = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.発注支援計算方法 = 1 "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD
	Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '複写元店舗CD

	'SQL実行
	Select Case cfIsExistData_Param(xSql, xParameterList, "afSetKijunCheckFlag(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_SUCCESS
        apintResultCode = P_CON_RESULT_CODE_UPDATE_CHECK_NEED
	Case Else
		'SQL_DATA_NONE
	End Select
	
	Set xParameterList = Nothing
	
	afSetKijunCheckFlag = True
	
End Function

Function afInsert_RirekiM_ShokuzaiKanriSettei(ByVal vFukushaSakiTenpoCd)
'************************************************************************
'*  関数名      : Function afInsert_RirekiM_ShokuzaiKanriSettei
'*  機能概要    : M_履歴_食材管理設定への登録処理
'*  引数        : vFukushaSakiTenpoCd:複写先店舗CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsert_RirekiM_ShokuzaiKanriSettei = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO M_履歴_食材管理設定"
	xSql = xSql & " (変更日付"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",発注支援計算方法"
	xSql = xSql & ",発注定量"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"	
	
	xSql = xSql & "SELECT"
	xSql = xSql & " CONVERT(VARCHAR,GETDATE(),111) + ' ' + convert(char(8),getdate(),108) AS 変更日付"
	xSql = xSql & ",M_食材管理設定.企業CD"
	xSql = xSql & ",M_食材管理設定.店舗CD"
	xSql = xSql & ",M_食材管理設定.企業食材CD"
	xSql = xSql & ",M_食材管理設定.発注支援計算方法"
	xSql = xSql & ",M_食材管理設定.発注定量"
	xSql = xSql & ",M_食材管理設定.ﾕｰｻﾞID"
	xSql = xSql & ",M_食材管理設定.更新日付"
	xSql = xSql & " FROM [M_食材管理設定]"
	xSql = xSql & " WHERE"
    xSql = xSql & "    M_食材管理設定.企業CD = ? "
    xSql = xSql & "    AND M_食材管理設定.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD
    Call xParameterList.AddNumeric(vFukushaSakiTenpoCd, 4, 0)   '複写先店舗CD
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_RirekiM_ShokuzaiKanriSettei(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afInsert_RirekiM_ShokuzaiKanriSettei = True
	
End Function

Function afDeleteM_ShokuzaiKanriSettei(ByVal vFukushaSakiTenpoCd)
'************************************************************************
'*  関数名      : Function afDeleteM_ShokuzaiKanriSettei
'*  機能概要    : [M_食材管理設定]の削除
'*  引数        : vFukushaSakiTenpoCd:複写先店舗CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteM_ShokuzaiKanriSettei = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
    xSql = ""
    xSql = xSql & "DELETE M_食材管理設定  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_食材管理設定.企業CD = ? "
    xSql = xSql & "    AND M_食材管理設定.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD
    Call xParameterList.AddNumeric(vFukushaSakiTenpoCd, 4, 0)   '複写先店舗CD

	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteM_ShokuzaiKanriSettei(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteM_ShokuzaiKanriSettei = True
	
End Function

Function afInsertM_ShokuzaiKanriSettei(ByVal vFukushaSakiTenpoCd)
'************************************************************************
'*  関数名      : Function afInsertM_ShokuzaiKanriSettei
'*  機能概要    : M_食材管理設定に登録(複写元→複写先)
'*  引数        : vFukushaSakiTenpoCd:複写先店舗CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
    '共通SQL関数用
    Dim xObjArgument
	
	afInsertM_ShokuzaiKanriSettei = False
	
	Set xParameterList = New ParameterList
	
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai	

    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
	
	'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO M_食材管理設定(  "
    xSql = xSql & "    [企業CD]  "
    xSql = xSql & "    , [店舗CD]  "
    xSql = xSql & "    , [企業食材CD] "
    xSql = xSql & "    , [発注支援計算方法] "
    xSql = xSql & "    , [発注定量] "
    xSql = xSql & "    , [ﾕｰｻﾞID] "
    xSql = xSql & "    , [更新日付] "
    xSql = xSql & ")  "
	Select Case apintShoriMode
	Case P_CON_FUKUSHA_MODE_FukushaJikkou   '複写実行
        xSql = xSql & "SELECT "
        xSql = xSql & "      M_食材管理設定.企業CD "
        xSql = xSql & "    , ? "
        Call xParameterList.AddNumeric(vFukushaSakiTenpoCd, 4, 0)    '複写先店舗CD
        xSql = xSql & "    , M_食材管理設定.企業食材CD "
        xSql = xSql & "    , M_食材管理設定.発注支援計算方法 "
        xSql = xSql & "    , M_食材管理設定.発注定量  "
        xSql = xSql & "    , ? "
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID
        xSql = xSql & "    , CONVERT(VARCHAR,GETDATE(),111) + ' ' + convert(char(8),getdate(),108) "
        xSql = xSql & "FROM "
        xSql = xSql & "    M_食材管理設定 "
        xSql = xSql & "WHERE "
        xSql = xSql & "    M_食材管理設定.企業CD = ? "
        xSql = xSql & "    AND M_食材管理設定.店舗CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD
        Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD
        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              *  "
        xSql = xSql & "        FROM "
        xSql = xSql & "            ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧  "
        xSql = xSql & "        WHERE "
        xSql = xSql & "            WK_食材一覧.企業CD = M_食材管理設定.企業CD  "
        xSql = xSql & "            AND WK_食材一覧.店舗CD = ? "
        Call xParameterList.AddNumeric(vFukushaSakiTenpoCd, 4, 0)    '複写先店舗CD
        xSql = xSql & "            AND WK_食材一覧.企業食材CD = M_食材管理設定.企業食材CD  "
        xSql = xSql & "            AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "    ) "
	Case P_CON_FUKUSHA_MODE_Koushin         '更新
        xSql = xSql & "SELECT "
        xSql = xSql & "      WM_食材管理設定2014.企業CD "
        xSql = xSql & "    , ? "
        Call xParameterList.AddNumeric(vFukushaSakiTenpoCd, 4, 0)    '複写先店舗CD
        xSql = xSql & "    , WM_食材管理設定2014.企業食材CD "
        xSql = xSql & "    , WM_食材管理設定2014.発注支援計算方法 "
        xSql = xSql & "    , WM_食材管理設定2014.発注定量  "
        xSql = xSql & "    , ? "
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID
        xSql = xSql & "    , CONVERT(VARCHAR,GETDATE(),111) + ' ' + convert(char(8),getdate(),108) "
        xSql = xSql & "FROM "
        xSql = xSql & "    WM_食材管理設定2014 "
        xSql = xSql & "WHERE "
        xSql = xSql & "    WM_食材管理設定2014.SESSIONID = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.作成日時 = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.企業CD = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.店舗CD = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.発注支援計算方法 <> " & P_CON_SHIEN_KUBUN_SENTAKUNASHI 
        
	    Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD
        Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD
        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              *  "
        xSql = xSql & "        FROM "
        xSql = xSql & "            ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧  "
        xSql = xSql & "        WHERE "
        xSql = xSql & "            WK_食材一覧.企業CD = WM_食材管理設定2014.企業CD  "
        xSql = xSql & "            AND WK_食材一覧.店舗CD = ? "
        Call xParameterList.AddNumeric(vFukushaSakiTenpoCd, 4, 0)    '複写先店舗CD
        xSql = xSql & "            AND WK_食材一覧.企業食材CD = WM_食材管理設定2014.企業食材CD  "
        xSql = xSql & "            AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "    ) "
    End Select

	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertM_ShokuzaiKanriSettei(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
    Set xObjArgument = Nothing
 	
	afInsertM_ShokuzaiKanriSettei = True
	
End Function

Function afUpdateTable_Sien(ByVal vFukushaSakiTenpoCd)
'************************************************************************
'*  関数名      : Function afUpdateTable_Sien
'*  機能概要    : [M_発注支援基本設定]の更新
'*  引数        : vFukushaSakiTenpoCd:複写先店舗CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable_Sien = False
	
	Set xParameterList = New ParameterList
	
	'selectしてあればUPDATE、なければINSERT
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X'  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_発注支援基本設定  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_発注支援基本設定.企業CD = ? "
    xSql = xSql & "    AND M_発注支援基本設定.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    Call xParameterList.AddNumeric(vFukushaSakiTenpoCd, 4, 0)   '店舗CD

	'SQL実行
	Select Case cfIsExistData_Param(xSql, xParameterList, "afUpdateTable_Sien(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "INSERT INTO M_発注支援基本設定 (  "
        xSql = xSql & "    企業CD "
        xSql = xSql & "    , 店舗CD "
        xSql = xSql & "    , 基準日数 "
        xSql = xSql & "    , 基準売上金額 "
        xSql = xSql & "    , ﾕｰｻﾞID "
        xSql = xSql & "    , 更新日付 "
        xSql = xSql & ")  "
        xSql = xSql & "VALUES (  "
        xSql = xSql & "         ? " '企業CD
        xSql = xSql & "       , ? " '店舗CD
        xSql = xSql & "       , ? " '基準日数
        xSql = xSql & "       , ? " '基準売上金額
        xSql = xSql & "       , ? " 'ﾕｰｻﾞID
        xSql = xSql & "       , CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108) " '更新日付
        xSql = xSql & ")  "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
        Call xParameterList.AddNumeric(vFukushaSakiTenpoCd, 4, 0)   '店舗CD
        Call xParameterList.AddNumeric(apFukushaMotoKijunNissu, 2, 0)          '基準日数
        Call xParameterList.AddNumeric(apFukushaMotoKijunUriageKingaku, 8, 0)  '基準売上金額
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID
	Case Else
        'SQL_SUCCESS
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "UPDATE M_発注支援基本設定  "
        xSql = xSql & "SET "
        xSql = xSql & "      基準日数 = ? "
        xSql = xSql & "    , 基準売上金額 = ? "
        xSql = xSql & "    , ﾕｰｻﾞID = ? "
        Call xParameterList.AddNumeric(apFukushaMotoKijunNissu, 2, 0)          '基準日数
        Call xParameterList.AddNumeric(apFukushaMotoKijunUriageKingaku, 8, 0)  '基準売上金額
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID
        xSql = xSql & "    , 更新日付 = CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108) "
        xSql = xSql & "WHERE "
        xSql = xSql & "    企業CD = ? "
        xSql = xSql & "    AND 店舗CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
        Call xParameterList.AddNumeric(vFukushaSakiTenpoCd, 4, 0)   '店舗CD
    End Select

'    'SQL文
'    xSql = ""
'    xSql = xSql & "MERGE INTO M_発注支援基本設定  "
'    xSql = xSql & "    USING (  "
'    xSql = xSql & "        SELECT "
'    xSql = xSql & "              ?                                                                          AS 企業CD "
'    xSql = xSql & "            , ?                                                                          AS 店舗CD "
'    xSql = xSql & "            , ?                                                                          AS 基準日数 "
'    xSql = xSql & "            , ?                                                                          AS 基準売上金額 "
'    xSql = xSql & "            , 0                                                                          AS 安全値 "
'    xSql = xSql & "            , 0                                                                          AS 安全区分 "
'    xSql = xSql & "            , ?                                                                          AS ﾕｰｻﾞID "
'    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '企業CD
'    Call xParameterList.AddNumeric(vFukushaSakiTenpoCd, 4, 0)               '店舗CD
'    Call xParameterList.AddNumeric(apFukushaMotoKijunNissu, 2, 0)           '基準日数
'    Call xParameterList.AddNumeric(apFukushaMotoKijunUriageKingaku, 8, 0)   '基準売上金額
'    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID
'    xSql = xSql & "            , CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108) AS 更新日付 "
'    xSql = xSql & "    ) AS SOURCE  "
'    xSql = xSql & "        ON (  "
'    xSql = xSql & "            M_発注支援基本設定.企業CD = SOURCE.企業CD  "
'    xSql = xSql & "            AND M_発注支援基本設定.店舗CD = SOURCE.店舗CD "
'    xSql = xSql & "        ) "
'    xSql = xSql & "WHEN MATCHED THEN UPDATE  "
'    xSql = xSql & "    SET "
'    xSql = xSql & "        M_発注支援基本設定.基準日数 = SOURCE.基準日数 "
'    xSql = xSql & "        , M_発注支援基本設定.基準売上金額 = SOURCE.基準売上金額 "
'    xSql = xSql & "        , M_発注支援基本設定.ﾕｰｻﾞID = SOURCE.ﾕｰｻﾞID "
'    xSql = xSql & "        , M_発注支援基本設定.更新日付 = SOURCE.更新日付 "
'    xSql = xSql & "WHEN NOT MATCHED THEN  "
'    xSql = xSql & "    INSERT VALUES (  "
'    xSql = xSql & "        SOURCE.企業CD "
'    xSql = xSql & "        , SOURCE.店舗CD "
'    xSql = xSql & "        , SOURCE.基準日数 "
'    xSql = xSql & "        , SOURCE.基準売上金額 "
'    xSql = xSql & "        , SOURCE.安全値 "
'    xSql = xSql & "        , SOURCE.安全区分 "
'    xSql = xSql & "        , SOURCE.ﾕｰｻﾞID "
'    xSql = xSql & "        , SOURCE.更新日付 "
'    xSql = xSql & "    ); "

	
	'MERGE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable_Sien(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afUpdateTable_Sien = True
	
End Function

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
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
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function

Function afGetFukushaSakiTenpoMeisho()
'************************************************************************
'*  関数名      : Function afGetFukushaSakiTenpoMeisho
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	
	afGetFukushaSakiTenpoMeisho = False
	
	Set xParameterList = New ParameterList

    '複写先店舗CD
    Dim xArrayFukushaSakiTenpoCd
    xArrayFukushaSakiTenpoCd = Split(apFukushaSakiTenpoCdCSV,",")
	
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_店舗.店舗名称  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_店舗  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_店舗.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
    xSql = xSql & "    AND M_店舗.店舗CD IN ( "
    For xIdx = 0 To Ubound(xArrayFukushaSakiTenpoCd)
        If xIdx <> 0 Then
            xSql = xSql & "                , "
        End If
        xSql = xSql & "                ? "
        Call xParameterList.AddNumeric(xArrayFukushaSakiTenpoCd(xIdx), 4, 0)    '複写先店舗CD
    Next 
    xSql = xSql & "                )  "
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetFukushaSakiTenpoMeisho(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        If aplngRecordCnt = 1 Then
            apFukushaSakiTenpoMeisho = aparrRecordTbl(0,0)
        Else
            
            apFukushaSakiTenpoMeisho = aparrRecordTbl(0,0)
            
            '5件以上選択された場合は、その他○店舗で表示
            If (aplngRecordCnt > 4) Then
                For xIdx = 1 To 3
                    apFukushaSakiTenpoMeisho = apFukushaSakiTenpoMeisho & "、" & aparrRecordTbl(0,xIdx)
                Next
                apFukushaSakiTenpoMeisho = apFukushaSakiTenpoMeisho & " その他 " & aplngRecordCnt -4 & "店舗"
            Else
                For xIdx = 1 To aplngRecordCnt - 1
                    apFukushaSakiTenpoMeisho = apFukushaSakiTenpoMeisho & "、" & aparrRecordTbl(0,xIdx)
                Next
            End If
            
        End If
	End Select
	Set xParameterList = Nothing
	
	afGetFukushaSakiTenpoMeisho = True
	
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
    '共通SQL関数用
    Dim xObjArgument
	
	afInsertWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai	

    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
	
	
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WM_食材管理設定2014] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[企業食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[発注支援計算方法]"
	xSql = xSql & ",[発注定量]"
	xSql = xSql & ",[単価単位]"
	xSql = xSql & ",[発注入数]"
	xSql = xSql & ",[発注単位]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
    
    xSql = xSql & ",[WK_食材一覧].[企業CD]"
	xSql = xSql & ",[WK_食材一覧].[店舗CD]"
	xSql = xSql & ",[WK_食材一覧].[企業食材CD]"
	xSql = xSql & ",[WK_食材一覧].[企業食材名称]"
	xSql = xSql & ",[WK_食材一覧].[規格]"
	
	xSql = xSql & ",ISNULL(M_食材管理設定.発注支援計算方法,9)"
	xSql = xSql & ",ISNULL(M_食材管理設定.発注定量,0)"
  
	xSql = xSql & ",TEMP_単価単位.単位名称 AS 単価単位名称"
	xSql = xSql & ",[WK_食材一覧].[発注入数]"
	xSql = xSql & ",TEMP_発注単位.単位名称 AS 発注単位名称"
	
	xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧"
    xSql = xSql & "    LEFT JOIN M_単位 AS TEMP_単価単位 "
    xSql = xSql & "        ON WK_食材一覧.単価単位 = TEMP_単価単位.単位CD "
    xSql = xSql & "    LEFT JOIN M_単位 AS TEMP_発注単位 "
    xSql = xSql & "        ON WK_食材一覧.発注単位 = TEMP_発注単位.単位CD "
	xSql = xSql & "    LEFT JOIN M_食材管理設定"
	xSql = xSql & "        ON WK_食材一覧.企業CD = M_食材管理設定.企業CD"
	xSql = xSql & "        AND WK_食材一覧.店舗CD = M_食材管理設定.店舗CD"
	xSql = xSql & "        AND WK_食材一覧.企業食材CD = M_食材管理設定.企業食材CD"
	xSql = xSql & "        AND M_食材管理設定.業態CD = 0"
	xSql = xSql & "     WHERE [WK_食材一覧].[企業CD] = ? "
	xSql = xSql & "     AND   [WK_食材一覧].[店舗CD] = ? "
	xSql = xSql & "     AND   [WK_食材一覧].[開始日] <= CONVERT(VARCHAR,GETDATE(),111) "
	xSql = xSql & "     AND   [WK_食材一覧].[終了日] > CONVERT(VARCHAR,GETDATE(),111) "
    xSql = xSql & "     AND   WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
    xSql = xSql & "     AND   WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	            '企業CD
    Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)	        '店舗CD
    'Call xParameterList.AddNumeric(vFukushaSakiTenpoCd, 4, 0)	        '店舗CD
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode) Then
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
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(support_ajax_fukusha.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If Not afUpdateWork_Input_Sub(xIdx) Then
				Exit Function
			End If
		Next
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
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
    Dim xstrShokuzaiCd
	Dim xlngTeiryo
    Dim xintKubun

	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False

	xstrShokuzaiCd  = apRequestDataMap.GetStr("strShokuzaiCode_" & vIdx)
	xintKubun		= apRequestDataMap.GetInt("intShienKubun_" & vIdx, 0)
	xlngTeiryo		= apRequestDataMap.GetLng("lngTeiryo_" & vIdx, 0)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"

	xSql = xSql & "[発注支援計算方法] = ?"
	Call xParameterList.AddNumeric(xintKubun, 1, 0)	            '発注支援計算方法, numeric(1, 0)
	xSql = xSql & ",[発注定量] = ?"
	Call xParameterList.AddNumeric(xlngTeiryo, 7, 0)	        '発注定量, numeric(7, 0)

	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)	'店舗CD, numeric(4, 0)
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddVarchar(xstrShokuzaiCd, 13)		    '企業食材CD, varchar(13)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True
	
End Function

Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_RowNumber = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & " [行番号] = 0"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & " [行番号] = TMP.行番号"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT"
	xSql = xSql & " [WM_食材管理設定2014].[SESSIONID]"
	xSql = xSql & ",[WM_食材管理設定2014].[作成日時]"
	xSql = xSql & ",[WM_食材管理設定2014].[企業CD]"
	xSql = xSql & ",[WM_食材管理設定2014].[店舗CD]"
	xSql = xSql & ",[WM_食材管理設定2014].[企業食材CD]"
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	xSql = xSql & " [WM_食材管理設定2014].[企業CD],[WM_食材管理設定2014].[店舗CD],[WM_食材管理設定2014].[企業食材CD]"
	xSql = xSql & ") AS 行番号"
	xSql = xSql & " FROM [WM_食材管理設定2014]"
	xSql = xSql & " WHERE [WM_食材管理設定2014].[SESSIONID] = ?"
	xSql = xSql & " AND [WM_食材管理設定2014].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WM_食材管理設定2014].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WM_食材管理設定2014].[作成日時]"
	xSql = xSql & " AND TMP.[企業CD] = [WM_食材管理設定2014].[企業CD]"
	xSql = xSql & " AND TMP.[店舗CD] = [WM_食材管理設定2014].[店舗CD]"
	xSql = xSql & " AND TMP.[企業食材CD] = [WM_食材管理設定2014].[企業食材CD]"
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_RowNumber = True
	
End Function



Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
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
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WM_食材管理設定2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()

    '共通SQL関数用
    Dim xObjArgument
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai	
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True

    '複写先店舗CD
    Dim xArrayFukushaSakiTenpoCd
    xArrayFukushaSakiTenpoCd = Split(apFukushaSakiTenpoCdCSV,",")
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & "     [企業食材CD]"			'0
	xSql = xSql & "    ,[企業食材名称]"			'1
	xSql = xSql & "    ,[規格]"			        '2
	xSql = xSql & "    ,[発注支援計算方法]"		'3
	xSql = xSql & "    ,[発注定量]"			    '4
	xSql = xSql & "    ,[単価単位]"	            '5
	xSql = xSql & "    ,[発注入数]"	            '6
	xSql = xSql & "    ,[発注単位]"	            '7
	xSql = xSql & "    ,[店舗CD]"	            '8
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN (  "
    xSql = xSql & "            SELECT "
    xSql = xSql & "                  COUNT(*)  "
    xSql = xSql & "            FROM "
    xSql = xSql & "                ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧  "
    xSql = xSql & "            WHERE "
    xSql = xSql & "                WK_食材一覧.企業CD = WM_食材管理設定2014.企業CD  "
    xSql = xSql & "                AND WK_食材一覧.店舗CD IN ( "
    For xIdx = 0 To Ubound(xArrayFukushaSakiTenpoCd)
        If xIdx <> 0 Then
            xSql = xSql & "                , "
        End If
        xSql = xSql & "                ? "
        Call xParameterList.AddNumeric(xArrayFukushaSakiTenpoCd(xIdx), 4, 0)    '複写先店舗CD
    Next 
    xSql = xSql & "                )  "
    xSql = xSql & "                AND WK_食材一覧.企業食材CD = WM_食材管理設定2014.企業食材CD  "
    xSql = xSql & "                AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
    xSql = xSql & "                AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111) "
    xSql = xSql & "                AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
    xSql = xSql & "                AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
    xSql = xSql & "        ) = ? "
    Call xParameterList.AddNumeric(Ubound(xArrayFukushaSakiTenpoCd)+1, 4, 0)    '複写先店舗CD数
    xSql = xSql & "        THEN 0  "
    xSql = xSql & "        ELSE 1  "
    xSql = xSql & "        END AS 使用不可店舗存在フラグ " '9


	xSql = xSql & " FROM [WM_食材管理設定2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)	'行番号, numeric(4, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)		'行番号, numeric(4, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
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
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************

    If IsNull(vcurRate) or (vcurRate = "") Then
        afFormatDecimal = ""
    Else
        afFormatDecimal = FormatNumber(vcurRate, vintDec, -1, 0, 0)
    End If
    
End Function
Sub asCreateHtml_FukushaStep4()
'************************************************************************
'*  関数名      : Sub asCreateHtml_FukushaStep4()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
    Dim xIdx
    Dim xIdx2
    Dim xTableWidth 'テーブル幅

    '【ページ遷移用】
    Dim xblnNextBtn	'ﾎﾞﾀﾝ制御用
    Dim xblnBackBtn	'ﾎﾞﾀﾝ制御用
    Dim xNowPage	'現在のﾍﾟｰｼﾞ
    Dim xTotalPage	'総ﾍﾟｰｼﾞ数
	
    '【複写先情報】
    Dim xKijunUriage
    Dim xChecked
    Dim xRowBackColor
    Dim xArrayFukushaSakiTenpoCd

    xTableWidth ="700px"

    xArrayFukushaSakiTenpoCd = Split(apFukushaSakiTenpoCdCSV,",")

	'ページ判定処理
	'初期設定(次へ・前へ非表示)
	xblnNextBtn="hidden"
	xblnBackBtn="hidden"
	select case apFukushaSakiTenpoSearchResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		xblnNextBtn="hidden"
		xblnBackBtn="visible"
	case BUTTON_BOTH
	'途中のページのときの処理
		xblnNextBtn="visible"
		xblnBackBtn="visible"
	case BUTTON_NEXT
	'最初のページのときの処理
		xblnNextBtn="visible"
		xblnBackBtn="hidden"
	case SQL_DATA_NONE
%>
        <table class="tbl_radius tbl_shadow common_search_tbl_margin tablewidth tablemargin_bottom_0">
            <tr>
            	<td class="cell_center" colspan="3">
                    <span class="common_search_result_nodata error_massage"><% = MSG_INF007 %></span>
            	</td>
            </tr>
        </table>
<%
        Exit Sub
	End Select

	'総ページ数
	xTotalPage = (apFukushaSakiTenpoSearchTotalDataCount + apintDisplayCount - 1) \ apintDisplayCount
	
	'現在のページ番号
    xNowPage = aplngRcdNumber / apintDisplayCount + 1

Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

%>
    <div class="forMessage">
        ※複写先店舗の『複写』チェックボックスを選択し、以下のどちらかのボタンを押下してステップ5へ
    </div>
    <br />
    <table width="<%=xTableWidth%>" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header" nowrap>
                複写データの詳細を確認する場合は、『複写内容表示』ボタンを押下してください
            </td>
             <td class="cell_field cell_center">
                <IMG class="img_button" name="imgFukushaNaiyoHyouji" alt="複写内容表示" title="複写内容表示" src="<%=G_CON_IMG_BTN_COPY_DETAILSDISP %>">
            </td>           
        </tr> 
        <tr>
            <td class="cell_header" nowrap>
                下記設定で複写する場合は、『複写実行』ボタンを押下してください
            </td>
             <td class="cell_field cell_center">
                <IMG class="img_button" name="imgFukushaJikkou" alt="複写実行" title="複写実行" src="<%=G_CON_IMG_BTN_COPY_EXEC %>">
            </td>           
        </tr>                 
    </table>
    <br />	
    <table width="<%=xTableWidth%>" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_center" nowrap colspan=3>
                ■複写元
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="200px" nowrap>
                店舗名
            </td>
             <td class="cell_field" colspan=2>
                <%=apFukushaMotoTenpoMeisho%>
            </td>
        </tr>
        <tr>
            <td class="cell_header" nowrap>
                定量マスタ設定売上金額
            </td>
             <td class="cell_field" colspan=2>
                <%=cfCommaEditing(apFukushaMotoKijunUriageKingaku,0) & "円 /" & apFukushaMotoKijunNissu & "日"%>
                 <input type="hidden" id="idFukushaMotoKijunUriageKingaku" value="<%=apFukushaMotoKijunUriageKingaku%>" />
                 <input type="hidden" id="idFukushaMotoKijunNissu" value="<%=apFukushaMotoKijunNissu%>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header" nowrap rowspan=3>
                設定件数
            </td>
             <td class="cell_header" width="150px">
                定量(固定)
            </td>
             <td class="cell_field">
                <%=apFukushaMotoHattyuShienHoshikiTeiryoKotei_Count%> 件
            </td>
        </tr>
        <tr>
             <td class="cell_header">
                定量(売上連動)
            </td>
             <td class="cell_field">
                <%=apFukushaMotoHattyuShienHoshikiTeiryoUriageRendo_Count%> 件
            </td>
        </tr>
        <tr>
             <td class="cell_header">
                使用量予測
            </td>
             <td class="cell_field">
                <%=apFukushaMotoHattyuShienHoshikiShiyoryoYosoku_Count%> 件
            </td>
        </tr>
    </table>
	 
    <br />
    <table width="<%=xTableWidth%>">
        <tr>
            <td class="cell_right">
                表示件数
			    <select id="idFukushaSakiTenpoDisplayCount" class="selNum3" onchange="asFukushaSakiTenpoKakutei(this)">
			    <% For xIdx = 0 To UBound(aparrMaxCount) %>
				    <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			    <% Next %>
			    </select>
                件
            </td>
        </tr>
    </table>
    <table width="<%=xTableWidth%>" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_center" nowrap colspan=6>
				<table width="100%">
					<tr>
						<td class="cell_left">
            				<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgPrevData" alt="前のデータ" class="img_button" style="visibility:<%=xblnBackBtn%>;" onclick="asFukushaSakiTenpoKakutei(this);">
						</td>
						<td class="common_search_cell_title">
                            <%=apFukushaSakiTenpoSearchTotalDataCount%> 件
            				(
        					<select class="selNum2 " id="selSearchShain_DispMaxCnt" onchange="asFukushaSakiTenpoKakutei(this)">
								<%	For xIdx = 1 To xTotalPage %>
								<option value="<% = xIdx %>" <% If xIdx = xNowPage Then Response.Write "selected" %>><% = xIdx %></option>
								<%	Next %>
        					</select>
						    / <% = xTotalPage %> ページ)
						</td>
						<td class="cell_right">
            				<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgNextData" alt="次のデータ" class="img_button" style="visibility:<%=xblnNextBtn%>;" onclick="asFukushaSakiTenpoKakutei(this);">
						</td>
					</tr>
				</table>
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_center" nowrap colspan=6>
                ■複写先
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_center" nowrap>
                店舗名
            </td>
            <td class="cell_header cell_center" nowrap>
                定量マスタ設定売上金額
            </td>
            <td class="cell_header cell_center" nowrap>
                定量<br />(固定)
            </td>
            <td class="cell_header cell_center" nowrap>
                定量<br />(売上連動)
            </td>
            <td class="cell_header cell_center" nowrap>
                使用量<br />予測
            </td>
            <td class="cell_header cell_center" nowrap>
                複写
            </td>
        </tr>
        <div id="divFukushaSakiTenpoMeisai">
        <%For xIdx = 0 To UBound(apFukushaSakiTenpoSearchRecordTbl,2)%>
<%
            '基準売上情報
            If Len(apFukushaSakiTenpoSearchRecordTbl(1,xIdx)) Then
                xKijunUriage = cfCommaEditing(apFukushaSakiTenpoSearchRecordTbl(1,xIdx),0) & "円/" & apFukushaSakiTenpoSearchRecordTbl(2,xIdx) & "日"
            Else
                xKijunUriage = "未設定"
            End If

            '設定済フラグ
            If apFukushaSakiTenpoSearchRecordTbl(6,xIdx) = 1 Then
                xRowBackColor = "style='background:linear-gradient(to bottom, Fuchsia, Fuchsia);filter:"";' bgcolor=Fuchsia"
            Else
                xRowBackColor = ""
            End If

            '複写チェック
            xChecked = ""
            For xIdx2 = 0 To Ubound(xArrayFukushaSakiTenpoCd)
                If CStr(apFukushaSakiTenpoSearchRecordTbl(7,xIdx)) = CStr(xArrayFukushaSakiTenpoCd(xIdx2)) Then
                    xChecked = " checked"
                    Exit For
                End If
            Next
%>
            <tr>
                <td class="cell_field cell_left" nowrap <%=xRowBackColor%>>
                    <%=apFukushaSakiTenpoSearchRecordTbl(0,xIdx)%>
                </td>
                <td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
                    <%=xKijunUriage%>
                </td>
                <td class="cell_field cell_right" nowrap <%=xRowBackColor%>>
                    <%=apFukushaSakiTenpoSearchRecordTbl(3,xIdx)%>
                </td>
                <td class="cell_field cell_right" nowrap <%=xRowBackColor%>>
                    <%=apFukushaSakiTenpoSearchRecordTbl(4,xIdx)%>
                </td>
                <td class="cell_field cell_right" nowrap <%=xRowBackColor%>>
                    <%=apFukushaSakiTenpoSearchRecordTbl(5,xIdx)%>
                </td>
                <td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
                    <input type="checkbox" id="idChkFukusha_<%=xIdx%>" class="clsChkFukusha" value="<%=apFukushaSakiTenpoSearchRecordTbl(7,xIdx)%>" <%=xChecked%>/>
                </td>
            </tr>
        <%Next%>
        </div>
        <tr>
            <table width="<%=xTableWidth%>">
            <tr><!--
                <td nowrap style="background-color:Fuchsia" width=30px>
                </td>
                -->
                <td nowrap>
                    <span class="forMessage">
                        ※<span style="color:Fuchsia;font-size:12pt;">■</span>既に設定済み店舗の為、実行時は注意してください
                    </span>
                </td>
                <td class="cell_right" nowrap>
                    <img class="img_button" name="imgFukushaSakiTenpoZensentakuKaijo" alt="全選択解除" src="<%=G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>">
                    <img class="img_button" name="imgFukushaSakiTenpoZensentaku" alt="全選択" src="<%=G_CON_IMG_BTN_SUB_SELECT_ALL%>">
                </td>
            </tr>
            </table>
        </tr>
    </table>

<!--ページ遷移用-->
	<input type="hidden" id="hidMeisai_RcdNumber"           value="<%=aplngRcdNumber %>" />
<!--チェックボックス保持用-->
	<input type="hidden" id="idhidFukushaSakiTenpoCdCSV"    value="<%=apFukushaSakiTenpoCdCSV%>" />
<%
End Sub

Sub asCreateHtml_FukushaStep5_Jikkou()
'************************************************************************
'*  関数名      : Sub asCreateHtml_FukushaStep5_Jikkou()
'*  機能概要    : 複写実行結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidUpdatePhase"        value="<% = apUpdatePhase %>" />
<input type="hidden" id="hidMeisaiUpdateResult" value="<% = apintResultCode %>" />
<%
End Sub

Sub asCreateHtml_FukushaStep5()
'************************************************************************
'*  関数名      : Sub asCreateHtml_FukushaStep5()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
    Dim xIdx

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

Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

%>
    <div class="forMessage">
        ※複写内容を確認し、『更新』ボタンを押下してください。
    </div>
    <br />
<div id="divPageButtons">
	<table>
	<tr>
		<td colspan="9">
			<div class="divKensakuJyoken" style="margin : 5px;">
				<table>
				<colgroup>
					<col width="150px">
					<col width="*">
					<col width="200px">
				</colgroup>
				<tr>
					<td>複写元店舗名</td>
					<td>：</td>
					<td><%=apFukushaMotoTenpoMeisho%></td>
				</tr>
				<tr>
					<td>複写先店舗名</td>
					<td>：</td>
					<td nowrap><% =apFukushaSakiTenpoMeisho%></td>
				</tr>
				<tr>
					<td>定量マスタ設定売上金額</td>
					<td>：</td>
					<td>
                        <input type="text" id="idKijunUriageKingaku" class="txtNum8" maxlength="8" value="<%= apFukushaMotoKijunUriageKingaku%>"/> 円/<span><%=apFukushaMotoKijunNissu%></span>日
                    </td>
				</tr>				
				</table>
			</div>
		</td>
	</tr>
	<tr>
		<td width="90px">

		</td>
		<td width="90px">

		</td>		
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);">
			<% If aplngRecordCnt > 0 Then %>
			<%	For xIdx = 1 To xMaxPage %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xMaxPage %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = aplngDataCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
</div>
<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_MeisaiSearch_TableHeader()
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To aplngRecordCnt - 1
			Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		Next
	End If
	%>
    <tr>
        <table>
            <tr>
            <!--
                <td nowrap style="background-color:Gray" width=30px rowspan=2>
                </td>
                -->
                <td nowrap>
                    <span class="forMessage">
                        ※<span style="color:Gray;font-size:12pt;">■</span>複写先店舗で使用できない食材の為、複写対象外となります。
                    </span>
                </td>
            </tr>
            <tr>
                <td nowrap>
                    <span class="forMessage">
                        使用できない店舗を確認したい場合は、食材名称のリンクを押下して対象店舗を確認してください。
                    </span>
                </td>
            </tr>
        </table>
    </tr>
	</table>
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
'食材使用不可店舗リスト%>
<div id="idDivLayer_FoodUnavailableTenpoList" class="PopupWrapper">
    <div class="left" style="margin-right: 10px;">
        【<span id="idLayerFoodName"></span>】が使用できない店舗
    </div>
    <div class="right">
        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser">
    </div>
    <div style="clear:both;">
	    <div id="idDivLayer_FoodUnavailableTenpoListMeisai" style="margin-top: 10px;">
	    </div>
    </div>
</div>

<input type="hidden" id="hidMeisaiSearchResult"	        value="0" />
<input type="hidden" id="strWorkCreateDate"		        value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			        value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		        value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			        value="<% = xMaxPage %>" />
<input type="hidden" id="strSourceId" />

<%'更新用%>
<input type="hidden" id="idTenpoCd"		                value="<% = aparrRecordTbl(8, 0) %>" />
<input type="hidden" id="idKijunNissu"		            value="<% = apFukushaMotoKijunNissu %>" />
<!--チェックボックス保持用-->
<input type="hidden" id="idhidFukushaSakiTenpoCdCSV"    value="<%=apFukushaSakiTenpoCdCSV%>" />
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
%>
<colgroup>
	<col width="100px"><%'食材コード%>
	<col width="310px"><%'食材名称%>
	<col width="140px"><%'規格%>
	<col width="130px"><%'発注支援方式%>
	<col width="110px"><%'○日あたりの定量数%>
	<col width="70px"><%'単価単位%>
	<col width="70px"><%'発注入数%>
	<col width="70px"><%'発注単位%>
</colgroup>
<tr>
	<td class="cell_header cell_center" nowrap>食材コード</td>
	<td class="cell_header cell_center" nowrap>食材名称</td>
	<td class="cell_header cell_center" nowrap>規格</td>
	<td class="cell_header cell_center" nowrap>発注支援方式</td>
	<td class="cell_header cell_center" nowrap><%=apFukushaMotoKijunNissu%>日あたりの定量数</td>
	<td class="cell_header cell_center" nowrap>単価単位</td>
	<td class="cell_header cell_center" nowrap>発注入数</td>
	<td class="cell_header cell_center" nowrap>発注単位</td>

</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Const IDX_SHOKUZAI_CODE			= 0
	Const IDX_SHOKUZAI_NAME			= 1
	Const IDX_KIKAKU			    = 2
	Const IDX_SHIEN_KUBUN			= 3
	Const IDX_TEIRYO			    = 4
	Const IDX_TANKATANI		        = 5
	Const IDX_HACCHU_IRISU			= 6
	Const IDX_HACCHU_TANI			= 7

	Dim xKubun  '発注支援方式
	xKubun = cint(aparrRecordTbl(IDX_SHIEN_KUBUN, vIdx))

    Dim xTeiryoSuClass      '定量数クラス
    Dim xTeiryoSuDisabled   '定量数Disabled
    Dim xTeiryoSuValue      '定量数値
    Select Case xKubun
    Case 1,5 '定量(固定)、定量(売上連動)の場合
        xTeiryoSuClass = ""
        xTeiryoSuDisabled = ""
        xTeiryoSuValue = aparrRecordTbl(IDX_TEIRYO, vIdx)
    Case Else
        '定量以外は定量数は無効にする
        xTeiryoSuClass = "txtDisabled"
        xTeiryoSuDisabled = "disabled"
        xTeiryoSuValue = ""
    End Select


    Dim xRowBackColor
    Dim xShokuzaiMeishoClass
    '使用不可店舗存在フラグ
    If aparrRecordTbl(9,vIdx) = 1 Then
        xRowBackColor = "style='background:linear-gradient(to bottom, Gray, Gray);filter:"";' bgcolor=Gray"
        xShokuzaiMeishoClass = " forLinkText_tmfi50"
    Else
        xRowBackColor = ""
        xShokuzaiMeishoClass = ""
    End If



%>
<tr>
    <!-- 食材コード -->
	<td class="cell_field cell_left" nowrap <%=xRowBackColor%>>
		<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>
		<input type="hidden" id="strShokuzaiCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" />
	</td>
	<!-- 食材名称 -->
	<td class="cell_field cell_left <%=xShokuzaiMeishoClass%>" nowrap <%=xRowBackColor%> id="<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>">
	    <% = aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx) %>
	</td>
	<!-- 規格 -->
	<td class="cell_field cell_left" nowrap <%=xRowBackColor%>>
	    <% = aparrRecordTbl(IDX_KIKAKU, vIdx) %>
	</td>
	<!-- 発注支援方式 -->
	<td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
		<select id="intShienKubun_<%=vIdx%>" class="clsShienKubun">
			<option value="9" <% If xKubun = 9 Then %> selected <% end if %>></option>
			<option value="0" <% If xKubun = 0 Then %> selected <% end if %>>対象外</option>
			<option value="5" <% If xKubun = 5 Then %> selected <% end if %>>定量(固定)</option>
			<option value="1" <% If xKubun = 1 Then %> selected <% end if %>>定量(売上連動)</option>
			<option value="2" <% If xKubun = 2 Then %> selected <% end if %>>使用量予測</option>
		</select>
	</td>
	<!-- ○日あたりの定量 -->
	<td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
		<input type="text" id="lngTeiryo_<% = vIdx %>" class="txtNum7 <%=xTeiryoSuClass%>" <%=xTeiryoSuDisabled%> maxlength="6"
		 value="<% = xTeiryoSuValue %>" />
	</td>
	<!-- 単価単位 -->
	<td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
	    <% = aparrRecordTbl(IDX_TANKATANI, vIdx) %>
	</td>
	<!-- 発注入数 -->
	<td class="cell_field cell_right" nowrap <%=xRowBackColor%>>
		<% = afFormatDecimal(aparrRecordTbl(IDX_HACCHU_IRISU, vIdx),3) %>
	</td>
	<!-- 発注単位 -->
	<td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
		<% = aparrRecordTbl(IDX_HACCHU_TANI, vIdx) %>
	</td>

</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case P_CON_RESULT_CODE_NO_DATA_SHOKUZAIKANRISETTEI
        xMessage = "複写元店舗に食材管理設定マスタデータが有りません。<br>複写元店舗を選択しなおしてください。"
    Case P_CON_RESULT_CODE_NO_DATA_HATTYUSHIENKIHONSETTEI
        xMessage = "複写元店舗に発注支援基本設定マスタデータが有りません。<br>複写元店舗を選択しなおしてください。"
    Case Else
        xMessage = MSG_ERR001
    End Select

	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<div class="forMessage" style="text-align:center;"><%= xMessage %></div>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
