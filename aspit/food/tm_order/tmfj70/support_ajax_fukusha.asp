<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfj70/const.asp"-->
<!--#INCLUDE FILE="../tmfj70/support_html.asp"-->
<!--#INCLUDE FILE="../tmfj70/support_vbs.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->

<%
'************************************************************************
'*  ファイル名  : support_ajax_fukusha.asp
'*  機能概要    : 複写機能用ajax処理
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
	Dim apintHacchuShienKubun		'発注支援区分(発注点:1  週間必要:2)

    Dim apstrKitenDay                   '基点日

    '【複写元情報】
    Dim apFukushaMotoSetteiTanni                                '複写元の設定単位
    Dim apFukushaMotoTenpoHyojijun                              '複写元店舗表示順(店舗セレクト選択値)
    Dim apFukushaMotoTenpoCd                                    '複写元店舗CD
    Dim apFukushaMotoGyotaiCd                                   '複写元業態CD
    Dim apFukushaMotoTenpoMeisho                                '複写元店舗名称
    Dim apFukushaMotoGyotaiMeisho                               '複写元業態名称
    Dim apFukushaMotoKijunNissu                                 '複写元基準日数
    Dim apFukushaMotoKijunUriageKingaku                         '複写元基準売上金額
    Dim apFukushaMotoHattyuShienHoshikiTeiryoKotei_Count        '複写元の発注支援方式が定量(固定)の設定の数
    Dim apFukushaMotoHattyuShienHoshikiTeiryoUriageRendo_Count  '複写元の発注支援方式が定量(売上連動)の設定の数
    Dim apFukushaMotoHattyuShienHoshikiShiyoryoYosoku_Count     '複写元の発注支援方式が使用量予測の設定の数
    Dim apFukushaMotoHattyuShienHoshikiTekiseiHacchu_Count      '複写元の発注支援方式が適正(発注点)の設定の数
    Dim apFukushaMotoHattyuShienHoshikiTekiseiHacchuNashi_Count '複写元の発注支援方式が適正(発注点なし)の設定の数
    Dim apFukushaMotoHattyuShienHoshikiTeiryoHacchu_Count       '複写元の発注支援方式が定量(発注点)の設定の数

    '【複写先情報】
    Dim apFukushaSakiSetteiTanni                                '複写元の設定単位
    Dim apFukushaSakiTenpoHyojijun                              '複写先店舗表示順(店舗セレクト選択値)
    Dim apFukushaSakiGyotaiCd                                   '複写先業態CD(業態セレクト選択値)
    Dim apFukushaSakiCdCSV                                      '複写先店舗CDのCSV形式(チェックONの店舗CDがCSV形式で入る)
    Dim apFukushaSakiTenpoCdAllCSV                              '複写先店舗CDのCSV形式(チェックONOFFかかわらず全ての店舗CDがCSV形式で入る)
    Dim apFukushaSakiTenpoMeisho                                '複写先店舗名称("、"で連結されたものが入る)
    Dim apFukushaSakiZenSentakuFlag                             '複写先チェック全選択・全選択解除のﾌﾗｸﾞ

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
	apintHacchuShienKubun		= apRequestDataMap.GetInt("hidHacchuShienKubun", P_CON_SEL_HACCHU_SHIEN_SYUKAN)

	Select Case apintShoriMode
	Case P_CON_FUKUSHA_MODE_FukushaSakiTenpoKakutei '複写先店舗確定
	    apFukushaMotoSetteiTanni        = apRequestDataMap.GetInt("rdoSetteiTanni_FukushaMoto",P_CON_RDO_SETTEITANNI_TENPO)
	    apFukushaSakiSetteiTanni        = apRequestDataMap.GetInt("rdoSetteiTanni_FukushaSaki",P_CON_RDO_SETTEITANNI_TENPO)
        apFukushaMotoTenpoMeisho        = apRequestDataMap.GetStr("strFukushaMotoTenpoMeisho")
        apFukushaMotoGyotaiMeisho       = apRequestDataMap.GetStr("strFukushaMotoGyotaiMeisho")
        apFukushaMotoTenpoHyojijun      = apRequestDataMap.GetStr("idTenpoSelector_FukushaMoto")
        apFukushaSakiTenpoHyojijun      = apRequestDataMap.GetStr("idTenpoSelector_FukushaSaki")
        apFukushaMotoGyotaiCd           = apRequestDataMap.GetStr("idGyotaiSelector_FukushaMoto")
        apFukushaSakiGyotaiCd           = apRequestDataMap.GetStr("idGyotaiSelector_FukushaSaki")
	    apintDisplayCount			    = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
        apFukushaSakiCdCSV         = apRequestDataMap.GetStr("strFukushaSakiTenpoCdCSV")
        apFukushaSakiTenpoCdAllCSV      = apRequestDataMap.GetStr("strFukushaSakiTenpoCdAllCSV")
	Case P_CON_FUKUSHA_MODE_FukushaJikkou           '複写実行
	    apFukushaMotoSetteiTanni        = apRequestDataMap.GetInt("hidSetteiTanni_FukushaMoto",P_CON_RDO_SETTEITANNI_TENPO)
	    apFukushaSakiSetteiTanni        = apRequestDataMap.GetInt("hidSetteiTanni_FukushaSaki",P_CON_RDO_SETTEITANNI_TENPO)
        apFukushaMotoTenpoHyojijun      = apRequestDataMap.GetStr("idTenpoSelector_FukushaMoto")
        apFukushaMotoGyotaiCd           = apRequestDataMap.GetStr("idGyotaiSelector_FukushaMoto")
        apFukushaSakiCdCSV         = apRequestDataMap.GetStr("strFukushaSakiTenpoCdCSV")
        apFukushaSakiTenpoCdAllCSV      = apRequestDataMap.GetStr("strFukushaSakiTenpoCdAllCSV")
        apFukushaSakiGyotaiCd           = apRequestDataMap.GetStr("idGyotaiSelector_FukushaSaki")
        apFukushaSakiZenSentakuFlag     = apRequestDataMap.GetInt("intZenSentakuFlag",P_CON_CHECKBOX_NATURAL)
        apFukushaMotoKijunNissu         = apRequestDataMap.GetStr("KijunNissu")
        apFukushaMotoKijunUriageKingaku = apRequestDataMap.GetStr("KijunUriageKingaku")
	Case P_CON_FUKUSHA_MODE_FukushaNaiyoHyouji      '複写内容表示
	    apFukushaMotoSetteiTanni        = apRequestDataMap.GetInt("hidSetteiTanni_FukushaMoto",P_CON_RDO_SETTEITANNI_TENPO)
	    apFukushaSakiSetteiTanni        = apRequestDataMap.GetInt("hidSetteiTanni_FukushaSaki",P_CON_RDO_SETTEITANNI_TENPO)
        apFukushaMotoTenpoHyojijun      = apRequestDataMap.GetStr("idTenpoSelector_FukushaMoto")
        apFukushaMotoGyotaiCd           = apRequestDataMap.GetStr("idGyotaiSelector_FukushaMoto")
        apFukushaMotoTenpoMeisho        = apRequestDataMap.GetStr("strFukushaMotoTenpoMeisho")
        apFukushaMotoGyotaiMeisho       = apRequestDataMap.GetStr("strFukushaMotoGyotaiMeisho")
        
	    apFukushaSakiSetteiTanni        = apRequestDataMap.GetInt("hidSetteiTanni_FukushaSaki",P_CON_RDO_SETTEITANNI_TENPO)
        apFukushaSakiCdCSV         = apRequestDataMap.GetStr("strFukushaSakiTenpoCdCSV")
        apFukushaSakiTenpoCdAllCSV      = apRequestDataMap.GetStr("strFukushaSakiTenpoCdAllCSV")
        apFukushaSakiGyotaiCd           = apRequestDataMap.GetStr("idGyotaiSelector_FukushaSaki")
        
        apFukushaSakiZenSentakuFlag     = apRequestDataMap.GetInt("intZenSentakuFlag",P_CON_CHECKBOX_NATURAL)
	    apintDisplayCount			    = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)

	    apstrWorkCreateDate			    = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	    apintCurrentPage			    = apRequestDataMap.GetInt("intCurrentPage", 1)
	    apstrSourceId				    = apRequestDataMap.GetStr("strSourceId")
        apFukushaMotoKijunNissu         = apRequestDataMap.GetStr("KijunNissu")
        apFukushaMotoKijunUriageKingaku = apRequestDataMap.GetStr("KijunUriageKingaku")
	Case P_CON_FUKUSHA_MODE_Koushin                 '更新
	    apFukushaMotoSetteiTanni        = apRequestDataMap.GetInt("hidSetteiTanni_FukushaMoto",P_CON_RDO_SETTEITANNI_TENPO)
	    apFukushaSakiSetteiTanni        = apRequestDataMap.GetInt("hidSetteiTanni_FukushaSaki",P_CON_RDO_SETTEITANNI_TENPO)
        apFukushaMotoGyotaiCd           = apRequestDataMap.GetStr("idGyotaiSelector_FukushaMoto")
        apFukushaMotoTenpoHyojijun      = apRequestDataMap.GetStr("idTenpoSelector_FukushaMoto")
	    apstrWorkCreateDate			    = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
        apFukushaSakiCdCSV         = apRequestDataMap.GetStr("strFukushaSakiTenpoCdCSV")
        apFukushaSakiTenpoCdAllCSV      = apRequestDataMap.GetStr("strFukushaSakiTenpoCdAllCSV")
		apFukushaSakiGyotaiCd           = apRequestDataMap.GetStr("idGyotaiSelector_FukushaSaki")
        apFukushaSakiZenSentakuFlag     = apRequestDataMap.GetInt("intZenSentakuFlag",P_CON_CHECKBOX_NATURAL)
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
    Dim xIdx
    Dim xArrayFukushaSakiCd
	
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
	    ' M_発注支援基本設定を取得(週間必要数量発注方式のみ)
	    '--------------------------------------------------------
	    If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then
		    If Not afGetM_HattyuShienKihonSettei() Then
			    Exit Sub
		    End If
		End If

	    '--------------------------------------------------------
	    ' M_食材管理設定(複写先)を取得
	    '--------------------------------------------------------
	    If Not afGetFukushaSakiJouhou() Then
		    Exit Sub
	    End If

	Case P_CON_FUKUSHA_MODE_FukushaJikkou,P_CON_FUKUSHA_MODE_Koushin      '複写実行、更新
	    If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
			xArrayFukushaSakiCd = Split(apFukushaSakiCdCSV,",")
		Else
			xArrayFukushaSakiCd = Split(apFukushaSakiGyotaiCd,",")
		End If

	    '--------------------------------------------------------
	    ' 画面の内容をワークテーブルに反映
	    '--------------------------------------------------------
	    If Not afUpdateWork_Input() Then
		    Exit Sub
	    End If

        If apintShoriMode = P_CON_FUKUSHA_MODE_Koushin And apUpdatePhase = P_CON_UPDATE_PHASE_CHECK Then
	        '--------------------------------------------------------
	        ' 基準チェックフラグを設定する
	        '--------------------------------------------------------
	        If Not afSetKijunCheckFlag() Then
                apintResultCode = G_CON_RESULT_CODE_NG
	        End If
		    Exit Sub
        Else
            For xIdx = 0 To Ubound(xArrayFukushaSakiCd)
                'トランザクション開始
	            objConn.BeginTrans
	            '--------------------------------------------------------
	            ' M_履歴_食材管理設定の登録
	            '--------------------------------------------------------
	            If Not afInsert_RirekiM_ShokuzaiKanriSettei(xArrayFukushaSakiCd(xIdx)) Then
                    apintResultCode = G_CON_RESULT_CODE_NG
		            objConn.RollbackTrans
		            Exit Sub
	            End If	

	            '--------------------------------------------------------
	            ' M_食材管理設定の削除
	            '--------------------------------------------------------
	            If Not afDeleteM_ShokuzaiKanriSettei(xArrayFukushaSakiCd(xIdx)) Then
                    apintResultCode = G_CON_RESULT_CODE_NG
		            objConn.RollbackTrans
		            Exit Sub
	            End If

	            '--------------------------------------------------------
	            ' M_食材管理設定に登録(複写元→複写先)
	            '--------------------------------------------------------
	            If Not afInsertM_ShokuzaiKanriSettei(xArrayFukushaSakiCd(xIdx)) Then
                    apintResultCode = G_CON_RESULT_CODE_NG
		            objConn.RollbackTrans
		            Exit Sub
	            End If

	            '--------------------------------------------------------
	            ' M_発注支援基本設定の更新(複写元→複写先)(週間必要数量発注方式のみ)
	            '--------------------------------------------------------
	            If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then
                    If Not afUpdateTable_Sien(xArrayFukushaSakiCd(xIdx)) Then
                       apintResultCode = G_CON_RESULT_CODE_NG
                        objConn.RollbackTrans
                        Exit Sub
                    End If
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
		
'            xArrayFukushaSakiCd = Split(apFukushaSakiCdCSV,",")
'            For xIdx = 0 To Ubound(xArrayFukushaSakiCd)
'		        '--------------------------------------------------------
'		        ' 検索結果を全てワークテーブルに登録
'		        '--------------------------------------------------------
'		        If Not afInsertWork_MeisaiSearch(xArrayFukushaSakiCd(xIdx)) Then
'			        Exit Sub
'		        End If
'            Next

		    '--------------------------------------------------------
		    ' 複写先店舗名称を取得
		    '--------------------------------------------------------
	        If Not afGetFukushaSakiMeisho() Then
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
	        If Not afGetFukushaSakiMeisho() Then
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
    xSql = xSql & "        FROM M_食材管理設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_食材管理設定.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
	
    If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
	    xSql = xSql & "            AND M_食材管理設定.店舗CD = ? "
		Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD
    Else
	    xSql = xSql & "            AND M_食材管理設定.業態CD = ? "
		Call xParameterList.AddNumeric(apFukushaMotoGyotaiCd, 4, 0)  '業態CD
	End If
	xSql = xSql & afHacchutenOrSyukanSuryoShiborikomiSql(0,xParameterList)
	xSql = xSql & " AND M_食材管理設定.発注支援計算方法 <> 0 "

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
    
    xSql = xSql       & afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect(apFukushaMotoSetteiTanni,P_CON_SHIEN_KUBUN_KOTEI ,"定量(固定)"    ,0,xParameterList)
    xSql = xSql & "," & afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect(apFukushaMotoSetteiTanni,P_CON_SHIEN_KUBUN_RENDO ,"定量(売上連動)",0,xParameterList)
    xSql = xSql & "," & afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect(apFukushaMotoSetteiTanni,P_CON_SHIEN_KUBUN_YOSOKU,"使用量予測"    ,0,xParameterList)

    xSql = xSql & "," & afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect(apFukushaMotoSetteiTanni,P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN      ,"適正(発注点)"     ,0,xParameterList)
    xSql = xSql & "," & afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect(apFukushaMotoSetteiTanni,P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI,"適正(発注点なし)" ,0,xParameterList)
    xSql = xSql & "," & afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect(apFukushaMotoSetteiTanni,P_CON_SHIEN_KUBUN_TEIRYO_HACCHUTEN       ,"定量(発注点)"     ,0,xParameterList)

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngRecordCnt, xarrRecordTbl, "afGetM_ShokuzaiKanriSettei_FukushaMoto(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        apFukushaMotoHattyuShienHoshikiTeiryoKotei_Count        = xarrRecordTbl(0, 0)
        apFukushaMotoHattyuShienHoshikiTeiryoUriageRendo_Count  = xarrRecordTbl(1, 0)
        apFukushaMotoHattyuShienHoshikiShiyoryoYosoku_Count     = xarrRecordTbl(2, 0)
        apFukushaMotoHattyuShienHoshikiTekiseiHacchu_Count      = xarrRecordTbl(3, 0)
        apFukushaMotoHattyuShienHoshikiTekiseiHacchuNashi_Count = xarrRecordTbl(4, 0)
        apFukushaMotoHattyuShienHoshikiTeiryoHacchu_Count       = xarrRecordTbl(5, 0)
	End Select
	
	Set xParameterList = Nothing
	
	afGetM_ShokuzaiKanriSettei_FukushaMoto = True
	
End Function


Function afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect( ByVal vSetteiTanni , ByVal vIntHacchuShienHoushiki , ByVal vStrHoushikiName , ByVal vIntTblMusubituke , ByRef xParameterList )
'************************************************************************
'*  関数名      : Function afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect
'*  機能概要    : M_食材管理設定(複写元/複写先)取得関数内のSELECT文の項目1つを生成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
Dim xSql

	afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect = ""
	
	xSql = ""
    xSql = xSql & "      (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              COUNT(DISTINCT 企業食材CD)  "
    xSql = xSql & "        FROM M_食材管理設定  "
    xSql = xSql & "        WHERE "

    Select Case vIntTblMusubituke
    Case 0
		xSql = xSql & "            M_食材管理設定.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)        '企業CD
		If( vSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
			xSql = xSql & "        AND M_食材管理設定.店舗CD = ? "
			Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)     '店舗CD
		Else
			xSql = xSql & "        AND M_食材管理設定.業態CD = ? "
			Call xParameterList.AddNumeric(apFukushaMotoGyotaiCd, 4, 0)     '業態CD
		End If
	Case 1
		If( vSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
			xSql = xSql & "            M_食材管理設定.企業CD = M_店舗.企業CD "
			xSql = xSql & "        AND M_食材管理設定.店舗CD = M_店舗.店舗CD "
		Else
			xSql = xSql & "            M_食材管理設定.企業CD = M_業態.企業CD "
			xSql = xSql & "        AND M_食材管理設定.業態CD = M_業態.業態CD "
		End If
	Case Else
		If( vSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
			xSql = xSql & "            M_食材管理設定.企業CD = WK_店舗.企業CD "
			xSql = xSql & "        AND M_食材管理設定.店舗CD = WK_店舗.店舗CD "
		Else
			xSql = xSql & "            M_食材管理設定.企業CD = M_業態.企業CD "
			xSql = xSql & "        AND M_食材管理設定.業態CD = M_業態.業態CD "
		End If
	End Select
	
    xSql = xSql & "            AND M_食材管理設定.発注支援計算方法 = ? "
	Call xParameterList.AddNumeric(vIntHacchuShienHoushiki, 1, 0)  '発注支援計算方法
	
    xSql = xSql & "    ) AS '" & vStrHoushikiName & "' "
    
    afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect = xSql
    
End Function



Function afGetM_HattyuShienKihonSettei()
'************************************************************************
'*  関数名      : Function afGetM_HattyuShienKihonSettei
'*  機能概要    : M_発注支援基本設定(複写元)を取得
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
    xSql = xSql & "        SELECT "
    xSql = xSql & "              M_発注支援基本設定.基準日数 "
    xSql = xSql & "            , M_発注支援基本設定.基準売上金額 "
    xSql = xSql & "        FROM M_発注支援基本設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_発注支援基本設定.企業CD = ? "
    xSql = xSql & "        AND M_発注支援基本設定.店舗CD = ? "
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

Function afGetFukushaSakiJouhou()
'************************************************************************
'*  関数名      : Function afGetFukushaSakiJouhou
'*  機能概要    : 複写先店舗情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	Dim xArray

    '【ページ遷移用】
    Dim xPageHoukou         '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
	Dim xMaxCount			'データ表示件数
    Dim xPageMoveFlag       'ページ遷移フラグ

	afGetFukushaSakiJouhou = False

    xPageHoukou    = apRequestDataMap.GetInt("intMeisai_PageHoukou",0)
	xMaxCount      = apRequestDataMap.GetInt("intMeisai_MaxCount",10)
	aplngRcdNumber = apRequestDataMap.GetInt("lngMeisai_RcdNumber",0)
    xPageMoveFlag  = apRequestDataMap.GetInt("intPageMoveFlag",0)
	
	Set xParameterList = New ParameterList
	
    '【複写先店舗一覧表に出力する内容】
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
        xSql = xSql & "    M_店舗.店舗名称 "
    Else
    	xSql = xSql & "    M_業態.業態名称 "
    End If
    
    If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then
        xSql = xSql & "    , M_発注支援基本設定.基準売上金額 "
        xSql = xSql & "    , M_発注支援基本設定.基準日数 "
    Else

        xSql = xSql & "    , 0 AS 基準売上金額 "
        xSql = xSql & "    , 0 AS 基準日数 "
    End If
    
    xSql = xSql & "," & afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect(apFukushaSakiSetteiTanni,P_CON_SHIEN_KUBUN_KOTEI ,"定量(固定)"    ,1,xParameterList)
    xSql = xSql & "," & afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect(apFukushaSakiSetteiTanni,P_CON_SHIEN_KUBUN_RENDO ,"定量(売上連動)",1,xParameterList)
    xSql = xSql & "," & afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect(apFukushaSakiSetteiTanni,P_CON_SHIEN_KUBUN_YOSOKU,"使用量予測"    ,1,xParameterList)

    xSql = xSql & "," & afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect(apFukushaSakiSetteiTanni,P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN      ,"適正(発注点)"     ,1,xParameterList)
    xSql = xSql & "," & afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect(apFukushaSakiSetteiTanni,P_CON_SHIEN_KUBUN_TEIRYO_HACCHUTEN       ,"定量(発注点)"     ,1,xParameterList)
    xSql = xSql & "," & afGetM_ShokuzaiKanriSettei_Fukusha_SqlSelect(apFukushaSakiSetteiTanni,P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI,"適正(発注点なし)" ,1,xParameterList)
    
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN (  "
    xSql = xSql & "            (  "
    xSql = xSql & "                SELECT "
    xSql = xSql & "                      COUNT(*)  "
    xSql = xSql & "                FROM M_食材管理設定  "
    xSql = xSql & "                WHERE "
    If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
        xSql = xSql & "                    M_食材管理設定.企業CD = M_店舗.企業CD  "
        xSql = xSql & "                AND M_食材管理設定.店舗CD = M_店舗.店舗CD "
    Else
        xSql = xSql & "                    M_食材管理設定.企業CD = M_業態.企業CD  "
        xSql = xSql & "                AND M_食材管理設定.業態CD = M_業態.業態CD "
    End If
	If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
		xSql = xSql & " AND M_食材管理設定.発注支援計算方法 NOT IN (1,2,5,0) "
	Else
		xSql = xSql & " AND M_食材管理設定.発注支援計算方法 NOT IN (3,4,6,0) "
	End If
    xSql = xSql & "            ) > 0 "
    xSql = xSql & "        )  "
    If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then
        xSql = xSql & "        OR (M_発注支援基本設定.基準売上金額 IS NOT NULL)  "
    End If
    xSql = xSql & "        THEN 1  "
    xSql = xSql & "        ELSE 0  "
    xSql = xSql & "        END AS '設定済フラグ' "
    
    If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
        xSql = xSql & "    , M_店舗.店舗CD "
	    xSql = xSql & "FROM M_店舗  "
		xSql = xSql & "    INNER JOIN ("
		xSql = xSql &           cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apFukushaSakiTenpoHyojijun, xParameterList)
		xSql = xSql & "        ) AS WK_店舗"
		xSql = xSql & "        ON WK_店舗.企業CD = [M_店舗].[企業CD]"
		xSql = xSql & "        AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
    Else
        xSql = xSql & "    , M_業態.業態CD "
	    xSql = xSql & " FROM M_業態  "
    End If
    
    If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then
        xSql = xSql & "    LEFT JOIN M_発注支援基本設定  "
        xSql = xSql & "         ON M_発注支援基本設定.企業CD = M_店舗.企業CD  "
        xSql = xSql & "        AND M_発注支援基本設定.店舗CD = M_店舗.店舗CD  "
    End If
    
    
    xSql = xSql & "WHERE "
    If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
        xSql = xSql & "    M_店舗.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    Else
        xSql = xSql & "     M_業態.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
		
		If InStr("," & Trim(CStr(apFukushaSakiGyotaiCd)) & ",", ",0,") = 0 Then
			xArray = Split(apFukushaSakiGyotaiCd, ",")
			
			xSql = xSql & " AND M_業態.業態CD IN ("
			For xIdx = 0 To UBound(xArray)
				xSql = xSql & cfIIf( xIdx = 0 ,"?" , ", ? " )
				Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)     '業態CD
			Next
			xSql = xSql & ") "
		End If
		
    End If
	
	
	
    If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
        xSql = xSql & " ORDER BY M_店舗.店舗CD "
    Else
        xSql = xSql & " ORDER BY M_業態.業態CD "
    End If

	apFukushaSakiTenpoSearchResultFlg = cfMkSearchTbl_Param(xSql, xParameterList, xPageHoukou, xMaxCount, aplngRcdNumber, apFukushaSakiTenpoSearchTotalDataCount, apFukushaSakiTenpoSearchRecordTbl, "afGetFukushaSakiJouhou(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apFukushaSakiTenpoSearchResultFlg
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        'ページ遷移時は引き継いだチェックを使用する為、DBからは取得しない
        'If apFukushaSakiCdCSV = Empty Then
        'If Len(apFukushaSakiCdCSV) = 0 Then
        'If xPageHoukou = 0 Then
        If xPageMoveFlag = 0 Then
            xParameterList.Clear()
            '【複写先店舗チェックボックス保持用】
            xSql = ""
            xSql = xSql & "SELECT "
            If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
                xSql = xSql & "      WK_店舗.店舗CD  "
            Else
                xSql = xSql & "       M_業態.業態CD  "
            End If
            
            xSql = xSql & "  , CASE  "
            xSql = xSql & "        WHEN (  "
            xSql = xSql & "            (  "
            xSql = xSql & "                SELECT "
            xSql = xSql & "                      COUNT(*)  "
            xSql = xSql & "                FROM M_食材管理設定  "
            xSql = xSql & "                WHERE "
            If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
                xSql = xSql & "            M_食材管理設定.企業CD = WK_店舗.企業CD "
                xSql = xSql & "        AND M_食材管理設定.店舗CD = WK_店舗.店舗CD "
            Else
                xSql = xSql & "            M_食材管理設定.企業CD = M_業態.企業CD "
                xSql = xSql & "        AND M_食材管理設定.業態CD = M_業態.業態CD "
            End If
			If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
				xSql = xSql & " AND M_食材管理設定.発注支援計算方法 NOT IN (1,2,5,0) "
			Else
				xSql = xSql & " AND M_食材管理設定.発注支援計算方法 NOT IN (3,4,6,0) "
			End If
            xSql = xSql & "            ) > 0 "
            xSql = xSql & "        )  "
			
            If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then
                xSql = xSql & "        OR (M_発注支援基本設定.基準売上金額 IS NOT NULL)  "
            End If
            xSql = xSql & "        THEN 1  "
            xSql = xSql & "        ELSE 0  "
            xSql = xSql & "        END AS ﾁｪｯｸﾌﾗｸﾞ "
            
            If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
                xSql = xSql & " FROM ( "
                xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apFukushaSakiTenpoHyojijun, xParameterList)
                xSql = xSql & "    ) AS WK_店舗  "
                If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then
	                xSql = xSql & "    LEFT JOIN M_発注支援基本設定  "
	                xSql = xSql & "        ON M_発注支援基本設定.企業CD = WK_店舗.企業CD  "
	                xSql = xSql & "        AND M_発注支援基本設定.店舗CD = WK_店舗.店舗CD  "
	            End If
            Else
                xSql = xSql & " FROM M_業態 "
            End If

            xSql = xSql & "WHERE "
            If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
                xSql = xSql & "    WK_店舗.企業CD = ? "
				Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
            Else
		        xSql = xSql & "     M_業態.企業CD = ? "
				Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
				
				If InStr("," & Trim(CStr(apFukushaSakiGyotaiCd)) & ",", ",0,") = 0 Then
					xArray = Split(apFukushaSakiGyotaiCd, ",")
					
					xSql = xSql & " AND M_業態.業態CD IN ("
					For xIdx = 0 To UBound(xArray)
						xSql = xSql & cfIIf( xIdx = 0 ,"?" , ", ? " )
						Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)     '業態CD
					Next
					xSql = xSql & ") "
				End If
            End If

	        Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetFukushaSakiJouhou(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	        Case SQL_NG
		        apintResultCode = G_CON_RESULT_CODE_NG
		        Set xParameterList = Nothing
		        Exit Function
	        Case Else
		        'SQL_SUCCESS,SQL_DATA_NONE
                apFukushaSakiCdCSV = ""
                For xIdx = 0 To aplngRecordCnt -1
                    If(  CLng(aparrRecordTbl(1,xIdx)) = 0 )Then
                    	apFukushaSakiCdCSV = apFukushaSakiCdCSV & aparrRecordTbl(0,xIdx) & ","
                    End If
                    apFukushaSakiTenpoCdAllCSV = apFukushaSakiTenpoCdAllCSV & aparrRecordTbl(0,xIdx) & ","
                Next
                If Len(apFukushaSakiCdCSV) > 0 Then
                    apFukushaSakiCdCSV = Left(apFukushaSakiCdCSV,Len(apFukushaSakiCdCSV)-1)
                End If
                If Len(apFukushaSakiTenpoCdAllCSV) > 0 Then
                    apFukushaSakiTenpoCdAllCSV = Left(apFukushaSakiTenpoCdAllCSV,Len(apFukushaSakiTenpoCdAllCSV)-1)
                End If
	        End Select
        End If
	End Select

	Set xParameterList = Nothing
	
	afGetFukushaSakiJouhou = True
	
End Function

Function afSetKijunCheckFlag()
'************************************************************************
'*  関数名      : Function afSetKijunCheckFlag
'*  機能概要    : 基準チェックフラグを設定する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 定量(売上連動)の設定がある場合は要チェック
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
    xSql = xSql & "FROM WM_食材管理設定2014 "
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

Function afInsert_RirekiM_ShokuzaiKanriSettei(ByVal vFukushaSakiCd)
'************************************************************************
'*  関数名      : Function afInsert_RirekiM_ShokuzaiKanriSettei
'*  機能概要    : M_履歴_食材管理設定への登録処理
'*  引数        : vFukushaSakiCd:複写先店舗/業態CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
	xSql = xSql & ",業態CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",発注点数量ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",発注支援計算方法"
	xSql = xSql & ",発注定量"
	xSql = xSql & ",発注定量_単価単位"
	xSql = xSql & ",定量日数"
	xSql = xSql & ",発注点"
	xSql = xSql & ",適正在庫数"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"	
	
	xSql = xSql & "SELECT"
	xSql = xSql & " CONVERT(VARCHAR,GETDATE(),111) + ' ' + convert(char(8),getdate(),108) AS 変更日付"
	xSql = xSql & ",M_食材管理設定.企業CD"
	xSql = xSql & ",M_食材管理設定.業態CD"
	xSql = xSql & ",M_食材管理設定.店舗CD"
	xSql = xSql & ",M_食材管理設定.企業食材CD"
	xSql = xSql & ",M_食材管理設定.発注点数量ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",M_食材管理設定.発注支援計算方法"
	xSql = xSql & ",M_食材管理設定.発注定量"
	xSql = xSql & ",M_食材管理設定.発注定量_単価単位"
	xSql = xSql & ",M_食材管理設定.定量日数"
	xSql = xSql & ",M_食材管理設定.発注点"
	xSql = xSql & ",M_食材管理設定.適正在庫数"
	xSql = xSql & ",M_食材管理設定.ﾕｰｻﾞID"
	xSql = xSql & ",M_食材管理設定.更新日付"
	xSql = xSql & " FROM [M_食材管理設定]"
	xSql = xSql & " WHERE"
    xSql = xSql & "    M_食材管理設定.企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD
    
    If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & "    AND M_食材管理設定.業態CD = ? "
    Else
		xSql = xSql & "    AND M_食材管理設定.店舗CD = ? "
    End If
    Call xParameterList.AddNumeric(vFukushaSakiCd, 4, 0)   '複写先CD
    
	xSql = xSql & afHacchutenOrSyukanSuryoShiborikomiSql(0,xParameterList)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_RirekiM_ShokuzaiKanriSettei(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afInsert_RirekiM_ShokuzaiKanriSettei = True
	
End Function



Function afHacchutenOrSyukanSuryoShiborikomiSql(ByVal vTblFlg , ByRef xParameterList)
'************************************************************************
'*  関数名      : Function afHacchutenOrSyukanSuryoShiborikomiSql
'*  機能概要    : 発注点発注か週間発注かの食材設定の絞り込みのSQL文を返す
'*  引数        : vTblFlg : 0:M_食材管理設定  1:WM_食材管理設定2014
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
Dim xSql

	If( vTblFlg = 0 )Then
		xSql = xSql & "    AND M_食材管理設定.発注支援計算方法 IN ( ? , ? , ? , ? ) "
	Else
		xSql = xSql & "    AND WM_食材管理設定2014.発注支援計算方法 IN ( ? , ? , ? , ? ) "
	End If
	
    If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then
    	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_RENDO, 1, 0)
    	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_YOSOKU, 1, 0)
    	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_KOTEI, 1, 0)
    	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TAISHOGAI, 1, 0)
    Else
    	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN, 1, 0)
    	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TEIRYO_HACCHUTEN, 1, 0)
    	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI, 1, 0)
    	Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TAISHOGAI, 1, 0)
    End If
    
    afHacchutenOrSyukanSuryoShiborikomiSql = xSql
End Function


Function afGetSELECT_M_ShokuzaiKanriSettei(ByVal vFukushaSakiCd , ByRef xParameterList)
'************************************************************************
'*  関数名      : Function afGetSELECT_M_ShokuzaiKanriSettei
'*  機能概要    : [M_食材管理設定]の複写元の食材管理設定をSELECTするSQLを出す
'*  引数        : vFukushaSakiCd:複写先CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    :  Rev 15.1.6 新規作成  by 藤本
'*              :  Rev 15.6.5 No.15_020 食材管理設定項目追加 対応 by 藤本
'************************************************************************
Dim xSql
'共通SQL関数用
Dim xObjArgument
Dim xObjArgument_FukushaSaki
	
    '共通SQL関数用オブジェクト生成
	If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
	    Set xObjArgument = New Argument_KigyoGyotaiShokuzai	
	Else		
	    Set xObjArgument = New Argument_TenpoShiyoShokuzai	
	End If
	
	If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
	    Set xObjArgument_FukushaSaki = New Argument_KigyoGyotaiShokuzai	
	Else		
	    Set xObjArgument_FukushaSaki = New Argument_TenpoShiyoShokuzai	
	End If

    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument_FukushaSaki.Select_KigyoItem = True
    xObjArgument_FukushaSaki.Select_ShiiresakiItem = True

	afGetSELECT_M_ShokuzaiKanriSettei = ""
	xSql = ""
	
	Select Case apintShoriMode
	Case P_CON_FUKUSHA_MODE_FukushaJikkou   '複写実行
        xSql = xSql & "SELECT "
        xSql = xSql & "      M_食材管理設定.企業CD "
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
	        xSql = xSql & "    , ? AS 業態CD "
	        xSql = xSql & "    , 0 AS 店舗CD "
	    Else
	        xSql = xSql & "    , 0 AS 業態CD "
	        xSql = xSql & "    , ? AS 店舗CD"
	    End If
        Call xParameterList.AddNumeric(vFukushaSakiCd, 4, 0)    '複写先CD
        xSql = xSql & "    , M_食材管理設定.企業食材CD "
        xSql = xSql & "    , M_食材管理設定.発注点数量ﾊﾟﾀｰﾝCD "
        xSql = xSql & "    , M_食材管理設定.発注支援計算方法 "
        xSql = xSql & "    , M_食材管理設定.発注定量  "
        xSql = xSql & "    , M_食材管理設定.発注定量_単価単位 "
        xSql = xSql & "    , M_食材管理設定.発注点 "
        xSql = xSql & "    , M_食材管理設定.適正在庫数 "
        xSql = xSql & "    , ? AS ﾕｰｻﾞID "
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID
        xSql = xSql & "    , CONVERT(VARCHAR,GETDATE(),111) + ' ' + convert(char(8),getdate(),108) AS 更新日時 "
        xSql = xSql & "FROM M_食材管理設定 "
        xSql = xSql & "WHERE "
        xSql = xSql & "    M_食材管理設定.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD
        
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
	        xSql = xSql & "    AND M_食材管理設定.業態CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoGyotaiCd, 4, 0)  '業態CD
	    Else
	        xSql = xSql & "    AND M_食材管理設定.店舗CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD
	    End If
	    
	    '複写元企業の使用可能食材かどうか
        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              *  "
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
            xSql = xSql & " FROM ( " & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument) & ") AS WK_食材一覧"
        Else
            xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧"
        End If
        xSql = xSql & "        WHERE "
        xSql = xSql & "            WK_食材一覧.企業CD = M_食材管理設定.企業CD  "
        
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
        	xSql = xSql & "            AND WK_食材一覧.業態CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoGyotaiCd, 4, 0)  '業態CD
	    Else
        	xSql = xSql & "            AND WK_食材一覧.店舗CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD
	    End If
	    
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
	        xSql = xSql & "            AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
	        xSql = xSql & "            AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111) "
        End If
        xSql = xSql & "            AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "    ) "
		
		'複写先企業の使用可能食材かどうか
        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              *  "
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
            xSql = xSql & " FROM ( " & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument_FukushaSaki) & ") AS WK_食材一覧 "
        Else
            xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument_FukushaSaki) & ") AS WK_食材一覧"
        End If
        xSql = xSql & "        WHERE "
        xSql = xSql & "            WK_食材一覧.企業CD = M_食材管理設定.企業CD  "
        
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
        	xSql = xSql & "            AND WK_食材一覧.業態CD = ? "
	    Else
        	xSql = xSql & "            AND WK_食材一覧.店舗CD = ? "
	    End If
        Call xParameterList.AddNumeric(vFukushaSakiCd, 4, 0)    '複写先CD
        
        xSql = xSql & "            AND WK_食材一覧.企業食材CD = M_食材管理設定.企業食材CD  "
        
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
	        xSql = xSql & "            AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
	        xSql = xSql & "            AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111) "
        End If
        xSql = xSql & "            AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "    ) "
        
        xSql = xSql & afHacchutenOrSyukanSuryoShiborikomiSql(0,xParameterList)
		xSql = xSql & " AND M_食材管理設定.発注支援計算方法 NOT IN ( ? , ? ) "
	    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TAISHOGAI, 1, 0)
	    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_YOSOKU, 1, 0)
		xSql = xSql & " AND ( 発注点 <> 0 OR 適正在庫数 <> 0 OR 発注定量_単価単位 <> 0 ) "
		
		xSql = xSql & " UNION "
		
		xSql = xSql & " SELECT "
		xSql = xSql & " [企業CD] "
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
	        xSql = xSql & "    , ? AS 業態CD "
	        xSql = xSql & "    , 0 AS 店舗CD "
	    Else
	        xSql = xSql & "    , 0 AS 業態CD "
	        xSql = xSql & "    , ? AS 店舗CD "
	    End If
        Call xParameterList.AddNumeric(vFukushaSakiCd, 4, 0)    '複写先CD
		xSql = xSql & ",[企業食材CD] "
		xSql = xSql & ",0 AS [発注点数量ﾊﾟﾀｰﾝCD] "
		xSql = xSql & ",[発注支援計算方法] "
		xSql = xSql & ",0 AS [発注定量] "
		xSql = xSql & ",0 AS [発注定量_単価単位] "
		xSql = xSql & ",0 AS [発注点] "
		xSql = xSql & ",0 AS [適正在庫数] "
		xSql = xSql & ",? AS ﾕｰｻﾞID "
	    xSql = xSql & ", CONVERT(VARCHAR,GETDATE(),111) + ' ' + convert(char(8),getdate(),108) "
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID, varchar(8)
		
		xSql = xSql & " FROM M_食材管理設定 "
        xSql = xSql & "WHERE "
        xSql = xSql & "    M_食材管理設定.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD
        
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
	        xSql = xSql & "    AND M_食材管理設定.業態CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoGyotaiCd, 4, 0)  '業態CD
	    Else
	        xSql = xSql & "    AND M_食材管理設定.店舗CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD
	    End If

		'複写元企業の使用可能食材かどうか
        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              *  "
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
            xSql = xSql & " FROM ( " & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument) & ") AS WK_食材一覧"
        Else
            xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧"
        End If
        xSql = xSql & "        WHERE "
        xSql = xSql & "            WK_食材一覧.企業CD = M_食材管理設定.企業CD  "

        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
        	xSql = xSql & "            AND WK_食材一覧.業態CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoGyotaiCd, 4, 0)  '業態CD
	    Else
        	xSql = xSql & "            AND WK_食材一覧.店舗CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD
	    End If
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
	        xSql = xSql & "            AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
	        xSql = xSql & "            AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111) "
        End If
        xSql = xSql & "            AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "    ) "
	    
		'複写先企業の使用可能食材かどうか
        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              *  "
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
            xSql = xSql & " FROM ( " & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument_FukushaSaki) & ") AS WK_食材一覧 "
        Else
            xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument_FukushaSaki) & ") AS WK_食材一覧"
        End If
        xSql = xSql & "        WHERE "
        xSql = xSql & "            WK_食材一覧.企業CD = M_食材管理設定.企業CD  "
        
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
        	xSql = xSql & "            AND WK_食材一覧.業態CD = ? "
	    Else
        	xSql = xSql & "            AND WK_食材一覧.店舗CD = ? "
	    End If
        Call xParameterList.AddNumeric(vFukushaSakiCd, 4, 0)    '複写先CD
        
        xSql = xSql & "            AND WK_食材一覧.企業食材CD = M_食材管理設定.企業食材CD  "
        
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
	        xSql = xSql & "            AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
	        xSql = xSql & "            AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111) "
        End If
        xSql = xSql & "            AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "    ) "
        
        If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then
			xSql = xSql & " AND M_食材管理設定.発注支援計算方法 IN ( ? , ? ) "
		    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TAISHOGAI, 1, 0)
		    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_YOSOKU, 1, 0)
		Else
			xSql = xSql & " AND M_食材管理設定.発注支援計算方法 = ? "
		    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TAISHOGAI, 1, 0)
		End If
		xSql = xSql & " GROUP BY"
		xSql = xSql & "    企業CD"
		xSql = xSql & "  , 業態CD"
		xSql = xSql & "  , 店舗CD"
		xSql = xSql & "  , 部門CD"
		xSql = xSql & "  , 企業食材CD"
		xSql = xSql & "  , 発注支援計算方法"
	Case P_CON_FUKUSHA_MODE_Koushin         '更新
        xSql = xSql & "SELECT "
        xSql = xSql & "      WM_食材管理設定2014.企業CD "
        
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
	        xSql = xSql & "    , ? AS 業態CD"
	        xSql = xSql & "    , 0 AS 店舗CD "
	    Else
	        xSql = xSql & "    , 0 AS 業態CD "
	        xSql = xSql & "    , ? AS 店舗CD "
	    End If
	    Call xParameterList.AddNumeric(vFukushaSakiCd, 4, 0)    '複写先CD

        xSql = xSql & "    , WM_食材管理設定2014.企業食材CD "
        xSql = xSql & "    , WM_食材管理設定2014.発注点数量ﾊﾟﾀｰﾝCD "
        xSql = xSql & "    , WM_食材管理設定2014.発注支援計算方法 "
        xSql = xSql & "    , WM_食材管理設定2014.発注定量  "
        xSql = xSql & "    , WM_食材管理設定2014.発注定量_単価単位  "
        xSql = xSql & "    , WM_食材管理設定2014.発注点  "
        xSql = xSql & "    , WM_食材管理設定2014.適正在庫数  "
        xSql = xSql & "    , ? AS ﾕｰｻﾞID "
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID
        xSql = xSql & "    , CONVERT(VARCHAR,GETDATE(),111) + ' ' + convert(char(8),getdate(),108) AS 更新日時  "
        xSql = xSql & "FROM WM_食材管理設定2014 "
        xSql = xSql & "WHERE "
        xSql = xSql & "    WM_食材管理設定2014.SESSIONID = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.作成日時 = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.企業CD = ? "
	    Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD

        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
			xSql = xSql & "    AND WM_食材管理設定2014.業態CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoGyotaiCd, 4, 0)  '業態CD
		Else
			xSql = xSql & "    AND WM_食材管理設定2014.店舗CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD
		End If

		'複写元企業の使用可能食材かどうか
        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              *  "
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
            xSql = xSql & " FROM ( " & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument) & ") AS WK_食材一覧"
        Else
            xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧"
        End If
        xSql = xSql & "        WHERE "
        xSql = xSql & "            WK_食材一覧.企業CD = WM_食材管理設定2014.企業CD  "
        
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
        	xSql = xSql & "            AND WK_食材一覧.業態CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoGyotaiCd, 4, 0)  '業態CD
	    Else
        	xSql = xSql & "            AND WK_食材一覧.店舗CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD
	    End If
        
        xSql = xSql & "            AND WK_食材一覧.企業食材CD = WM_食材管理設定2014.企業食材CD  "
        
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
	        xSql = xSql & "            AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
	        xSql = xSql & "            AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111) "
	    End If
        
        xSql = xSql & "            AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "    ) "
        
		'複写先企業の使用可能食材かどうか
        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              *  "
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
            xSql = xSql & " FROM ( " & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument_FukushaSaki) & ") AS WK_食材一覧 "
        Else
            xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument_FukushaSaki) & ") AS WK_食材一覧"
        End If
        xSql = xSql & "        WHERE "
        xSql = xSql & "            WK_食材一覧.企業CD = WM_食材管理設定2014.企業CD  "
        
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
        	xSql = xSql & "            AND WK_食材一覧.業態CD = ? "
	    Else
        	xSql = xSql & "            AND WK_食材一覧.店舗CD = ? "
	    End If
        Call xParameterList.AddNumeric(vFukushaSakiCd, 4, 0)    '複写先CD
        
        xSql = xSql & "            AND WK_食材一覧.企業食材CD = WM_食材管理設定2014.企業食材CD  "
        
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
	        xSql = xSql & "            AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
	        xSql = xSql & "            AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111) "
        End If
        xSql = xSql & "            AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "    ) "
        
        xSql = xSql & afHacchutenOrSyukanSuryoShiborikomiSql(1,xParameterList)
		xSql = xSql & " AND WM_食材管理設定2014.発注支援計算方法 NOT IN ( ? , ? ) "
	    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TAISHOGAI, 1, 0)
	    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_YOSOKU, 1, 0)
		xSql = xSql & " AND ( 発注点 <> 0 OR 適正在庫数 <> 0 OR 発注定量_単価単位 <> 0 ) "

		xSql = xSql & " UNION "
		
		xSql = xSql & " SELECT "
		xSql = xSql & " [企業CD] "
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
	        xSql = xSql & "    , ? AS 業態CD "
	        xSql = xSql & "    , 0 AS 店舗CD "
	    Else
	        xSql = xSql & "    , 0 AS 業態CD "
	        xSql = xSql & "    , ? AS 店舗CD "
	    End If
	    Call xParameterList.AddNumeric(vFukushaSakiCd, 4, 0)    '複写先CD
	    
		xSql = xSql & ",[企業食材CD] "
		xSql = xSql & ",0 AS [発注点数量ﾊﾟﾀｰﾝCD] "
		xSql = xSql & ",[発注支援計算方法] "
		xSql = xSql & ",0 AS [発注定量] "
		xSql = xSql & ",0 AS [発注定量_単価単位] "
		xSql = xSql & ",0 AS [発注点] "
		xSql = xSql & ",0 AS [適正在庫数] "
		xSql = xSql & ",? AS ﾕｰｻﾞID "
	    xSql = xSql & ", CONVERT(VARCHAR,GETDATE(),111) + ' ' + convert(char(8),getdate(),108) "
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID, varchar(8)
		
		xSql = xSql & " FROM [WM_食材管理設定2014]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
        If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then
			xSql = xSql & " AND WM_食材管理設定2014.発注支援計算方法 IN ( ? , ? ) "
		    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TAISHOGAI, 1, 0)
		    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_YOSOKU, 1, 0)
		Else
			xSql = xSql & " AND WM_食材管理設定2014.発注支援計算方法 = ? "
		    Call xParameterList.AddNumeric(P_CON_SHIEN_KUBUN_TAISHOGAI, 1, 0)
		End If
		'複写元企業の使用可能食材かどうか
        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              *  "
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
            xSql = xSql & " FROM ( " & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument) & ") AS WK_食材一覧"
        Else
            xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧"
        End If
        xSql = xSql & "        WHERE "
        xSql = xSql & "            WK_食材一覧.企業CD = WM_食材管理設定2014.企業CD  "
        
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
        	xSql = xSql & "            AND WK_食材一覧.業態CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoGyotaiCd, 4, 0)  '業態CD
	    Else
        	xSql = xSql & "            AND WK_食材一覧.店舗CD = ? "
	        Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)  '店舗CD
	    End If
        
        xSql = xSql & "            AND WK_食材一覧.企業食材CD = WM_食材管理設定2014.企業食材CD  "
        
        If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
	        xSql = xSql & "            AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
	        xSql = xSql & "            AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111) "
	    End If
        
        xSql = xSql & "            AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "    ) "
        
		'複写先企業の使用可能食材かどうか
        xSql = xSql & "    AND EXISTS (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              *  "
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
            xSql = xSql & " FROM ( " & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument_FukushaSaki) & ") AS WK_食材一覧 "
        Else
            xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument_FukushaSaki) & ") AS WK_食材一覧"
        End If
        xSql = xSql & "        WHERE "
        xSql = xSql & "            WK_食材一覧.企業CD = WM_食材管理設定2014.企業CD  "
        
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
        	xSql = xSql & "            AND WK_食材一覧.業態CD = ? "
	    Else
        	xSql = xSql & "            AND WK_食材一覧.店舗CD = ? "
	    End If
        Call xParameterList.AddNumeric(vFukushaSakiCd, 4, 0)    '複写先CD
        
        xSql = xSql & "            AND WK_食材一覧.企業食材CD = WM_食材管理設定2014.企業食材CD  "
        
        If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
	        xSql = xSql & "            AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
	        xSql = xSql & "            AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111) "
        End If
        xSql = xSql & "            AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "            AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
        xSql = xSql & "    ) "
		xSql = xSql & " GROUP BY"
		xSql = xSql & "    企業CD"
		xSql = xSql & "  , 業態CD"
		xSql = xSql & "  , 店舗CD"
		xSql = xSql & "  , 部門CD"
		xSql = xSql & "  , 企業食材CD"
		xSql = xSql & "  , 発注支援計算方法"
    End Select
    
    Set xObjArgument = Nothing
    
    afGetSELECT_M_ShokuzaiKanriSettei = xSql

End Function



Function afDeleteM_ShokuzaiKanriSettei(ByVal vFukushaSakiCd)
'************************************************************************
'*  関数名      : Function afDeleteM_ShokuzaiKanriSettei
'*  機能概要    : [M_食材管理設定]の削除
'*  引数        : vFukushaSakiCd:複写先CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteM_ShokuzaiKanriSettei = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
    xSql = ""
    xSql = xSql & "DELETE 複写先食材管理設定 FROM  M_食材管理設定 AS 複写先食材管理設定  "
	xSql = xSql & " INNER JOIN ( SELECT 企業食材CD FROM (" & afGetSELECT_M_ShokuzaiKanriSettei(vFukushaSakiCd,xParameterList) & ") WK_複写元食材設定 ) 複写元食材設定"
	xSql = xSql & " ON 複写元食材設定.企業食材CD =  複写先食材管理設定.企業食材CD "
    xSql = xSql & "WHERE "
    xSql = xSql & "    複写先食材管理設定.企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD
	If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & "    AND 複写先食材管理設定.業態CD = ? "
	Else
		xSql = xSql & "    AND 複写先食材管理設定.店舗CD = ? "
	End If
    Call xParameterList.AddNumeric(vFukushaSakiCd, 4, 0)   '複写先CD
    
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteM_ShokuzaiKanriSettei(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteM_ShokuzaiKanriSettei = True
	
End Function

Function afInsertM_ShokuzaiKanriSettei(ByVal vFukushaSakiCd)
'************************************************************************
'*  関数名      : Function afInsertM_ShokuzaiKanriSettei
'*  機能概要    : M_食材管理設定に登録(複写元→複写先)
'*  引数        : vFukushaSakiCd:複写先店舗CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	Set xParameterList = New ParameterList
	
	'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO M_食材管理設定(  "
    xSql = xSql & "    [企業CD]  "
    xSql = xSql & "    , [業態CD]  "
    xSql = xSql & "    , [店舗CD]  "
    xSql = xSql & "    , [企業食材CD] "
    xSql = xSql & "    , [発注点数量ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "    , [発注支援計算方法] "
    xSql = xSql & "    , [発注定量] "
    xSql = xSql & "    , [発注定量_単価単位] "
    xSql = xSql & "    , [発注点] "
    xSql = xSql & "    , [適正在庫数] "
    xSql = xSql & "    , [ﾕｰｻﾞID] "
    xSql = xSql & "    , [更新日付] "
    xSql = xSql & ")  "
    xSql = xSql & afGetSELECT_M_ShokuzaiKanriSettei(vFukushaSakiCd,xParameterList)

	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertM_ShokuzaiKanriSettei(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
 	
	afInsertM_ShokuzaiKanriSettei = True
	
End Function

Function afUpdateTable_Sien(ByVal vFukushaSakiTenpoCd)
'************************************************************************
'*  関数名      : Function afUpdateTable_Sien
'*  機能概要    : [M_発注支援基本設定]の更新
'*  引数        : vFukushaSakiTenpoCd:複写先店舗CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
    xSql = xSql & "FROM M_発注支援基本設定  "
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
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function

Function afGetFukushaSakiMeisho()
'************************************************************************
'*  関数名      : Function afGetFukushaSakiMeisho
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	
	afGetFukushaSakiMeisho = False
	
	Set xParameterList = New ParameterList

    '複写先店舗CD
    Dim xArrayFukushaSakiCd
    If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
		xArrayFukushaSakiCd = Split(apFukushaSakiCdCSV,",")
	Else
		xArrayFukushaSakiCd = Split(apFukushaSakiGyotaiCd,",")
	End If
	
	'SQL文
    xSql = ""
    If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
	    xSql = xSql & "SELECT "
	    xSql = xSql & "      M_店舗.店舗名称  "
	    xSql = xSql & "FROM M_店舗  "
	    xSql = xSql & "WHERE "
	    xSql = xSql & "    M_店舗.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
	    xSql = xSql & "    AND M_店舗.店舗CD IN ( "
    Else
	    xSql = xSql & "SELECT "
	    xSql = xSql & "     M_業態.業態名称  "
	    xSql = xSql & "FROM M_業態  "
	    xSql = xSql & "WHERE "
	    xSql = xSql & "    M_業態.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
	    xSql = xSql & "    AND M_業態.業態CD IN ( "
	End If

    For xIdx = 0 To Ubound(xArrayFukushaSakiCd)
        If xIdx <> 0 Then
            xSql = xSql & "                , "
        End If
        xSql = xSql & "                ? "
        Call xParameterList.AddNumeric(xArrayFukushaSakiCd(xIdx), 4, 0)    '複写先店舗CD
    Next 
    xSql = xSql & "                )  "
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetFukushaSakiMeisho(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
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
                apFukushaSakiTenpoMeisho = apFukushaSakiTenpoMeisho & " その他 " & aplngRecordCnt -4 & cfIIf(apFukushaSakiSetteiTanni=P_CON_RDO_SETTEITANNI_TENPO,"店舗","業態")
            Else
                For xIdx = 1 To aplngRecordCnt - 1
                    apFukushaSakiTenpoMeisho = apFukushaSakiTenpoMeisho & "、" & aparrRecordTbl(0,xIdx)
                Next
            End If
            
        End If
	End Select
	Set xParameterList = Nothing
	
	afGetFukushaSakiMeisho = True
	
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
	If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
        xObjArgument.Select_BaikaItem = True
	End If
	
	
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WM_食材管理設定2014] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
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
	xSql = xSql & ",[行番号]"
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & ",[発注点]"
	xSql = xSql & ",[適正在庫数]"
	xSql = xSql & ",[発注定量_単価単位]"
    xSql = xSql & ",[単価] "
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
    
    xSql = xSql & ",[WK_食材一覧].[企業CD]"
	
    If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & ",[WK_食材一覧].[業態CD]"
		xSql = xSql & ",0 AS [店舗CD]"
	Else
		xSql = xSql & ",0 AS [業態CD]"
		xSql = xSql & ",[WK_食材一覧].[店舗CD]"
	End If
	
	xSql = xSql & ",0 AS [部門CD]"
	xSql = xSql & ",[WK_食材一覧].[企業食材CD]"
	xSql = xSql & ",[WK_食材一覧].[企業食材名称]"
	xSql = xSql & ",[WK_食材一覧].[規格]"
	
	xSql = xSql & ",ISNULL(M_食材管理設定.発注支援計算方法,ISNULL( 食材発注支援計算方法 ," & P_CON_SHIEN_KUBUN_TAISHOGAI & "))"
	xSql = xSql & ",ISNULL(M_食材管理設定.発注定量,0)"
	xSql = xSql & ",TEMP_単価単位.単位名称 AS 単価単位名称"
	xSql = xSql & ",[WK_食材一覧].[発注入数]"
	xSql = xSql & ",TEMP_発注単位.単位名称 AS 発注単位名称"
	
    If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & ",DENSE_RANK() OVER (ORDER BY [WK_食材一覧].企業CD , [WK_食材一覧].業態CD , [WK_食材一覧].企業食材CD ) AS 行番号 "
	Else
		xSql = xSql & ",DENSE_RANK() OVER (ORDER BY [WK_食材一覧].企業CD , [WK_食材一覧].店舗CD , [WK_食材一覧].企業食材CD ) AS 行番号 "
	End If

	If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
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
	xSql = xSql & ",ISNULL(M_食材管理設定.発注定量_単価単位,0)"
    xSql = xSql & afGetSqlShokuzaiTanka(apFukushaMotoSetteiTanni)
	
    If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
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
    
	xSql = xSql & "  LEFT JOIN ("
	xSql = xSql & "    SELECT 企業CD , 業態CD , 店舗CD , 部門CD , 企業食材CD , MAX(発注支援計算方法) AS 食材発注支援計算方法 "
	xSql = xSql & "    FROM M_食材管理設定"
	xSql = xSql & "    GROUP BY 企業CD , 業態CD , 店舗CD , 部門CD , 企業食材CD ) AS 食材単位発注支援計算方法"
	xSql = xSql & "    ON WK_食材一覧.企業CD = 食材単位発注支援計算方法.企業CD"
    If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & "    AND WK_食材一覧.業態CD = 食材単位発注支援計算方法.業態CD "
		xSql = xSql & "        AND 食材単位発注支援計算方法.店舗CD = 0 "
    Else
		xSql = xSql & "        AND 食材単位発注支援計算方法.業態CD = 0 "
		xSql = xSql & "    AND WK_食材一覧.店舗CD = 食材単位発注支援計算方法.店舗CD "
	End If
	xSql = xSql & "        AND 食材単位発注支援計算方法.部門CD = 0 "
	xSql = xSql & "    AND WK_食材一覧.企業食材CD = 食材単位発注支援計算方法.企業食材CD"
    
	If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
		xSql = xSql & "  LEFT JOIN M_発注点数量ﾊﾟﾀｰﾝ"
		xSql = xSql & "    ON WK_食材一覧.企業CD = M_発注点数量ﾊﾟﾀｰﾝ.企業CD"
	End If
	xSql = xSql & "    LEFT JOIN M_食材管理設定"
	xSql = xSql & "        ON WK_食材一覧.企業CD = M_食材管理設定.企業CD"
    If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & "        AND WK_食材一覧.業態CD = M_食材管理設定.業態CD"
		xSql = xSql & "        AND M_食材管理設定.店舗CD = 0 "
    Else
		xSql = xSql & "        AND M_食材管理設定.業態CD = 0 "
		xSql = xSql & "        AND WK_食材一覧.店舗CD = M_食材管理設定.店舗CD"
	End If
	xSql = xSql & "        AND M_食材管理設定.部門CD = 0 "
	xSql = xSql & "        AND WK_食材一覧.企業食材CD = M_食材管理設定.企業食材CD"
	If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
		xSql = xSql & "        AND  M_発注点数量ﾊﾟﾀｰﾝ.発注点数量ﾊﾟﾀｰﾝCD = M_食材管理設定.発注点数量ﾊﾟﾀｰﾝCD"
	End If
	
	xSql = xSql & "     WHERE [WK_食材一覧].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	            '企業CD
	If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & "     AND   [WK_食材一覧].[業態CD] = ? "
		Call xParameterList.AddNumeric(apFukushaMotoGyotaiCd, 4, 0)	        '業態CD
	Else
		xSql = xSql & "     AND   [WK_食材一覧].[店舗CD] = ? "
		Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)	                '店舗CD
	End If
	
	If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
		xSql = xSql & "     AND   [WK_食材一覧].[開始日] <= CONVERT(VARCHAR,GETDATE(),111) "
		xSql = xSql & "     AND   [WK_食材一覧].[終了日] > CONVERT(VARCHAR,GETDATE(),111) "
	End If
    xSql = xSql & "     AND   WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
    xSql = xSql & "     AND   WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "

    
	xSql = xSql & "AND NOT EXISTS ( SELECT 企業食材CD FROM M_食材管理設定 WHERE M_食材管理設定.企業CD = WK_食材一覧.企業CD AND M_食材管理設定.企業食材CD = WK_食材一覧.企業食材CD "
    If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & "        AND M_食材管理設定.業態CD = WK_食材一覧.業態CD "
		xSql = xSql & "        AND M_食材管理設定.店舗CD = 0 "
    Else
		xSql = xSql & "        AND WK_食材一覧.店舗CD = M_食材管理設定.店舗CD"
		xSql = xSql & "        AND M_食材管理設定.業態CD = 0 "
	End If
	xSql = xSql & "        AND M_食材管理設定.部門CD = 0 "
	
	If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
		xSql = xSql & " AND M_食材管理設定.発注支援計算方法 NOT IN (3,4,6,0) "
	Else
		xSql = xSql & " AND M_食材管理設定.発注支援計算方法 NOT IN (1,2,5,0) "
	End If
	xSql = xSql & " ) "
	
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
    Dim xstrShokuzaiCd
    Dim xstrPatternCd
	Dim xlngTeiryo
    Dim xintKubun
    Dim xintShienKubunSelectBoxHantei
    Dim xintHacchuten
    Dim xintTekiseiZaiko
    Dim xlngTeiryo_HacchuTanni

	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False

	xstrShokuzaiCd					= apRequestDataMap.GetStr("strShokuzaiCode_" & vIdx)
	xstrPatternCd					= apRequestDataMap.GetStr("hidPatternCd_" & vIdx )
	xintKubun						= apRequestDataMap.GetInt("intShienKubun_" & vIdx, 0)
	xlngTeiryo						= apRequestDataMap.GetLng("txtTeiryo_" & vIdx, 0)
	xlngTeiryo_HacchuTanni			= apRequestDataMap.GetLng("hidTeiryosu_HacchuTanni_" & vIdx, 0)
	xintHacchuten					= apRequestDataMap.GetCur("txtHacchuTen_" & vIdx, 0)
	xintTekiseiZaiko				= apRequestDataMap.GetLng("txtTekiseiZaikoSu_" & vIdx, 0)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	
	xSql = xSql & " [発注支援計算方法] = ? "
	Call xParameterList.AddNumeric(xintKubun, 1, 0)	            '発注支援計算方法, numeric(1, 0)

	xSql = xSql & " , [発注定量] = ? "
	Call xParameterList.AddNumeric(xlngTeiryo_HacchuTanni, 7, 0)	        '発注定量, numeric(7, 0)
	
	xSql = xSql & " , [発注定量_単価単位] = ? "
	Call xParameterList.AddNumeric(xlngTeiryo,6,0)  '発注定量_単価単位 , numeric(6, 0)
	
	If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
		xSql = xSql & " , [発注点] = ? "
		If( xintKubun <> P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI )Then
			Call xParameterList.AddNumeric(xintHacchuten, 7, 1)	        '発注点              , numeric(7, 1)
		Else
			Call xParameterList.AddNumeric(xintTekiseiZaiko, 7, 1)	    '発注点(=適正在庫数) , numeric(7, 1)
		End If
		xSql = xSql & " , [適正在庫数] = ? " 
		Call xParameterList.AddNumeric(xintTekiseiZaiko, 6, 0)	   		'適正在庫数 , numeric(6, 0)
	End If

	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	
	If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(apFukushaMotoTenpoCd, 4, 0)		        '店舗CD, numeric(4, 0)
	Else
		xSql = xSql & " AND [業態CD] = ?"
		Call xParameterList.AddNumeric(apFukushaMotoGyotaiCd, 4, 0)		'業態CD, numeric(4, 0)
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



Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 15.6.5 No.15_020 食材管理設定項目追加 対応 by 藤本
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
    Dim xArrayFukushaSakiCd
    xArrayFukushaSakiCd = Split(apFukushaSakiCdCSV,",")
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & "     [企業食材CD]"		 	 '0
	xSql = xSql & "    ,[企業食材名称]"		 	 '1
	xSql = xSql & "    ,[規格]"			         '2
	xSql = xSql & "    ,[発注支援計算方法]"	 	 '3
	xSql = xSql & "    ,[発注定量]"			     '4
	xSql = xSql & "    ,[単価単位]"	             '5
	xSql = xSql & "    ,[発注入数]"	             '6
	xSql = xSql & "    ,[発注単位]"	             '7
	xSql = xSql & "    ,[店舗CD]"	             '8
	xSql = xSql & "    ,[発注点数量ﾊﾟﾀｰﾝCD]"	 '9
	xSql = xSql & "    ,[発注点数量ﾊﾟﾀｰﾝ名称] "  '10
	xSql = xSql & "    ,ISNULL([発注点],0) "     '11
	xSql = xSql & "    ,ISNULL([適正在庫数],0) " '12
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN (  "
    xSql = xSql & "            SELECT "
    xSql = xSql & "                  COUNT(*)  "
    If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
    	xSql = xSql & " FROM ( " & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument) & ") AS WK_食材一覧"
    Else
		xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧"
	End If
    xSql = xSql & "            WHERE "
    xSql = xSql & "                WK_食材一覧.企業CD = WM_食材管理設定2014.企業CD  "
    If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
		xSql = xSql & "                AND WK_食材一覧.業態CD IN ( "
	Else
		xSql = xSql & "                AND WK_食材一覧.店舗CD IN ( "
	End If
    For xIdx = 0 To Ubound(xArrayFukushaSakiCd)
        If xIdx <> 0 Then
            xSql = xSql & "                , "
        End If
        xSql = xSql & "                ? "
        Call xParameterList.AddNumeric(xArrayFukushaSakiCd(xIdx), 4, 0)    '複写先CD
    Next 
    xSql = xSql & "                )  "
    xSql = xSql & "                AND WK_食材一覧.企業食材CD = WM_食材管理設定2014.企業食材CD  "

    If( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO )Then
	    xSql = xSql & "                AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
	    xSql = xSql & "                AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111) "
	End If
    xSql = xSql & "                AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
    xSql = xSql & "                AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
    xSql = xSql & "        ) = ? "
    Call xParameterList.AddNumeric(Ubound(xArrayFukushaSakiCd)+1, 4, 0)    '複写先店舗CD数
    xSql = xSql & "        THEN 0  "
    xSql = xSql & "        ELSE 1  "
    xSql = xSql & "        END AS 使用不可店舗存在フラグ " '13
	xSql = xSql & ",ISNULL([発注定量_単価単位],0) " '14
	xSql = xSql & ",[単価] " '15

	xSql = xSql & " FROM [WM_食材管理設定2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 6, 0)	'行番号, numeric(6, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 6, 0)		'行番号, numeric(6, 0)
	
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
Const IDX_FUKUSHA_SAKI_TENPO_GYOTAI_MEISHO			= 0
Const IDX_FUKUSHA_SAKI_KIZYUN_URIAGE_KIN			= 1
Const IDX_FUKUSHA_SAKI_KIZYUN_NISSU					= 2
Const IDX_FUKUSHA_SAKI_TEIRYO_KOTEI					= 3
Const IDX_FUKUSHA_SAKI_TEIRYO_RENDO					= 4
Const IDX_FUKUSHA_SAKI_SHIYORYO_YOSOKU				= 5
Const IDX_FUKUSHA_SAKI_TEKISEI_HACCHUTEN			= 6
Const IDX_FUKUSHA_SAKI_TEIRYO_HACCHUTEN				= 7
Const IDX_FUKUSHA_SAKI_TEKISEI_HACCHUTEN_NASHI		= 8
Const IDX_FUKUSHA_SAKI_SETTEIZUMI_FLG				= 9
Const IDX_FUKUSHA_SAKI_TENPO_GYOTAI_CODE			= 10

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
    Dim xArrayFukushaSakiCd

    xTableWidth ="700px"

    xArrayFukushaSakiCd = Split(apFukushaSakiCdCSV,",")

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
        ※複写先の『複写』チェックボックスを選択し、以下のどちらかのボタンを押下してステップ5へ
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
                <% = cfIIf(apFukushaMotoSetteiTanni=P_CON_RDO_SETTEITANNI_TENPO,"店舗名","業態名") %>
            </td>
             <td class="cell_field" colspan=2>
                <% = cfIIf(apFukushaMotoSetteiTanni=P_CON_RDO_SETTEITANNI_TENPO,apFukushaMotoTenpoMeisho,apFukushaMotoGyotaiMeisho) %>
            </td>
        </tr>
        <% If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then %>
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
        <% End If %>
        <tr>
            <td class="cell_header" nowrap rowspan=3>
                設定件数
            </td>
             <td class="cell_header" width="150px">
                <% = cfIIf( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN , "定量(固定)" , "適正(発注点)" ) %>
            </td>
             <td class="cell_field">
                <% = cfIIf( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN , apFukushaMotoHattyuShienHoshikiTeiryoKotei_Count , apFukushaMotoHattyuShienHoshikiTekiseiHacchu_Count ) %>件
            </td>
        </tr>
        <tr>
             <td class="cell_header">
             	<% = cfIIf( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN , "定量(売上連動)" , "適正(発注点なし)" ) %>
            </td>
             <td class="cell_field">
                <% = cfIIf( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN , apFukushaMotoHattyuShienHoshikiTeiryoUriageRendo_Count , apFukushaMotoHattyuShienHoshikiTekiseiHacchuNashi_Count ) %>件
            </td>
        </tr>
        <tr>
             <td class="cell_header">
                <% = cfIIf( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN , "使用量予測" , "定量(発注点)" ) %>
            </td>
             <td class="cell_field">
                <% = cfIIf( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN , apFukushaMotoHattyuShienHoshikiShiyoryoYosoku_Count , apFukushaMotoHattyuShienHoshikiTeiryoHacchu_Count ) %>件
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
                <% = cfIIf(apFukushaSakiSetteiTanni=P_CON_RDO_SETTEITANNI_TENPO,"店舗名","業態名") %>
            </td>
            <% If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then %>
                <td class="cell_header cell_center" nowrap>
                    定量マスタ設定売上金額
                </td>
            <% End If %>
            <td class="cell_header cell_center" nowrap>
            	<% = cfIIf( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN , "定量<br />(固定)"     , "適正(発注点)" ) %>
            </td>
            <td class="cell_header cell_center" nowrap>
                <% = cfIIf( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN , "定量<br />(売上連動)" , "適正(発注点なし)" ) %>
            </td>
            <td class="cell_header cell_center" nowrap>
                <% = cfIIf( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN , "使用量<br />予測"     , "定量(発注点)" ) %>
            </td>
            <td class="cell_header cell_center" nowrap>
                複写
            </td>
        </tr>
        <div id="divFukushaSakiTenpoMeisai">
        <%For xIdx = 0 To UBound(apFukushaSakiTenpoSearchRecordTbl,2)%>
<%
            '基準売上情報
            If Len(apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_KIZYUN_URIAGE_KIN,xIdx)) Then
                xKijunUriage = cfCommaEditing(apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_KIZYUN_URIAGE_KIN,xIdx),0) & "円/" & apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_KIZYUN_NISSU,xIdx) & "日"
            Else
                xKijunUriage = "未設定"
            End If

            '設定済フラグ
            If apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_SETTEIZUMI_FLG,xIdx) = 1 Then
        		xRowBackColor = "style='background:linear-gradient(to bottom, Fuchsia, Fuchsia); background: -webkit-gradient(linear, left top, left bottom, from(Fuchsia), to(Fuchsia)); filter:"""";' bgcolor=Fuchsia"
            Else
                xRowBackColor = ""
            End If

            '複写チェック
            xChecked = ""
            For xIdx2 = 0 To Ubound(xArrayFukushaSakiCd)
                If CStr(apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_TENPO_GYOTAI_CODE,xIdx)) = CStr(xArrayFukushaSakiCd(xIdx2)) Then
                    xChecked = " checked"
                    Exit For
                End If
            Next
%>
            <tr>
                <td class="cell_field cell_left" nowrap <%=xRowBackColor%>>
                    <%=apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_TENPO_GYOTAI_MEISHO,xIdx)%>
                </td>
                <% If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then %>
	                <td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
	                    <%=xKijunUriage%>
	                </td>
                <% End If %>

                <td class="cell_field cell_right" nowrap <%=xRowBackColor%>>
                    <% = cfIIf( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN ,apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_TEIRYO_KOTEI,xIdx)   ,apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_TEKISEI_HACCHUTEN,xIdx)) %>
                </td>
                <td class="cell_field cell_right" nowrap <%=xRowBackColor%>>
                	<% = cfIIf( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN ,apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_TEIRYO_RENDO,xIdx)   ,apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_TEKISEI_HACCHUTEN_NASHI,xIdx)) %>
                </td>
                <td class="cell_field cell_right" nowrap <%=xRowBackColor%>>
                	<% = cfIIf( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN ,apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_SHIYORYO_YOSOKU,xIdx),apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_TEIRYO_HACCHUTEN,xIdx)) %>
                </td>
                <td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
                    <input type="checkbox" id="idChkFukusha_<%=xIdx%>" class="clsChkFukusha" value="<%=apFukushaSakiTenpoSearchRecordTbl(IDX_FUKUSHA_SAKI_TENPO_GYOTAI_CODE,xIdx)%>" <%=xChecked%>/>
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
                        ※<span style="color:Fuchsia;font-size:12pt;">■</span>既に設定済みの為、実行時は注意してください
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
	<input type="hidden" id="idhidFukushaSakiTenpoCdCSV"    value="<%=apFukushaSakiCdCSV%>" />
	<input type="hidden" id="idhidFukushaSakiTenpoCdCSV_All"    value="<%=apFukushaSakiTenpoCdAllCSV%>" />
	
	<input type="hidden" id="hidSetteiTanni_FukushaMoto"	  value="<% =apFukushaMotoSetteiTanni %>" />
	<input type="hidden" id="hidSetteiTanni_FukushaSaki"	  value="<% =apFukushaSakiSetteiTanni %>" />
<%
End Sub

Sub asCreateHtml_FukushaStep5_Jikkou()
'************************************************************************
'*  関数名      : Sub asCreateHtml_FukushaStep5_Jikkou()
'*  機能概要    : 複写実行結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
				<tr>
					<td width="150px"><%=cfIIf( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO,"複写元店舗名","複写元業態名")%></td>
					<td width="*">：</td>
					<td width="200px"><%=cfIIf( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO, apFukushaMotoTenpoMeisho,apFukushaMotoGyotaiMeisho ) %></td>
				</tr>
				<tr>
					<td><%=cfIIf( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO,"複写先店舗名","複写先業態名")%></td>
					<td>：</td>
					<td><%=cfIIf( apFukushaSakiSetteiTanni = P_CON_RDO_SETTEITANNI_TENPO, apFukushaSakiTenpoMeisho,apFukushaSakiTenpoMeisho ) %></td>
				</tr>
				<% If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_SYUKAN )Then %>
					<tr>
						<td>定量マスタ設定売上金額</td>
						<td>：</td>
						<td>
	                        <input type="text" id="idKijunUriageKingaku" class="txtNum8" maxlength="8" value="<%= apFukushaMotoKijunUriageKingaku%>"/> 円/<span><%=apFukushaMotoKijunNissu%></span>日
	                    </td>
					</tr>
				<% End If %>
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
			<select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);"  onfocus="this.prevValue=this.value;">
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
			<select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch(this);"  onfocus="this.prevValue=this.value;">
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
	<table>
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
                        ※<span style="color:Gray;font-size:12pt;">■</span>複写先で使用できない食材の為、複写対象外となります。
                    </span>
                </td>
            </tr>
            <tr>
                <td nowrap>
                    <span class="forMessage">
                        使用できない店舗/業態を確認したい場合は、食材名称のリンクを押下して対象店舗/業態を確認してください。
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
        【<span id="idLayerFoodName"></span>】が使用できない店舗/業態
    </div>
    <div class="right">
        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser">
    </div>
    <div>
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
<input type="hidden" id="hidHacchuShienKubun"		        value="<% = apintHacchuShienKubun %>" />

<%'更新用%>
<input type="hidden" id="idTenpoCd"		                value="<% = aparrRecordTbl(8, 0) %>" />
<input type="hidden" id="idKijunNissu"		            value="<% = apFukushaMotoKijunNissu %>" />

<input type="hidden" id="hidSetteiTanni_FukushaMoto"	  value="<% =apFukushaMotoSetteiTanni %>" />
<input type="hidden" id="hidSetteiTanni_FukushaSaki"	  value="<% =apFukushaSakiSetteiTanni %>" />

<!--チェックボックス保持用-->
<input type="hidden" id="idhidFukushaSakiTenpoCdCSV"    value="<%=apFukushaSakiCdCSV%>" />
<input type="hidden" id="idhidFukushaSakiTenpoCdCSV_All"    value="<%=apFukushaSakiTenpoCdAllCSV%>" />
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
'************************************************************************
%>
<tr>
	<% If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then %>
		<td colspan="5">　</td>
		<td colspan="5" style="line-height:16px;">
	<% Else %>
		<td colspan="4">　</td>
		<td colspan="3" style="line-height:16px;">
	<% End If %>
	  単価単位＝棚卸時に利用する単位<br/>
        発注単位＝発注時に利用する単位
	</td>
	<td colspan="3" nowrap style="line-height:16px;">
      ※発注単位の定量数<br />
      &nbsp;&nbsp;&nbsp;＝単価単位の定量数／発注入数
    </td>
<tr>
	<td class="cell_header cell_center" width="80px" rowspan="2" nowrap>食材コード</td>
	<td class="cell_header cell_center" width="280px" rowspan="2" nowrap>食材名称</td>
	<td class="cell_header cell_center" width="100px" rowspan="2" nowrap>規格</td>
	<td class="cell_header cell_center" width="130px" rowspan="2" nowrap>発注支援方式</td>
	<% If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then %>
		<td class="cell_header cell_center" width="60px" rowspan="2" nowrap>ﾊﾟﾀｰﾝ名</td>
		<td class="cell_header cell_center" colspan="5" nowrap>単価単位</td>
	<% Else %>
		<td class="cell_header cell_center" colspan="3" nowrap>単価単位</td>
	<% End If %>
	<td class="cell_break_level1 cell_center" colspan="3" nowrap>発注単位</td>
</tr>
<tr>
	<% If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then %>
		<td class="cell_header cell_field_orange cell_center" width="62px" style="color:white;" nowrap>発注点</td>
		<td class="cell_header cell_field_orange cell_center" style="color:white;" nowrap>適正在庫数</td>
		<td class="cell_header cell_field_orange cell_center" style="color:white;" nowrap>定量数</td>
		<td class="cell_header cell_field_orange cell_center" style="color:white;" nowrap>単位</td>
	<% Else %>
		<td class="cell_header cell_field_orange cell_center" width="110px" style="color:white;" nowrap><%=apFukushaMotoKijunNissu%>日あたりの定量数</td>
		<td class="cell_header cell_field_orange cell_center" width="40px" style="color:white;" nowrap>単位</td>
	<% End If %>
	<td class="cell_header cell_field_orange cell_center" width="40px" style="color:white;" nowrap>単価</td>
	<td class="cell_header cell_field_Blue cell_center" width="40px" nowrap>入数</td>
	<td class="cell_header cell_field_Blue cell_center" width="50px" nowrap>定量数</td>
	<td class="cell_header cell_field_Blue cell_center" width="40px"  nowrap>単位</td>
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
'************************************************************************
	Const IDX_SHOKUZAI_CODE			= 0
	Const IDX_SHOKUZAI_NAME			= 1
	Const IDX_KIKAKU			    = 2
	Const IDX_SHIEN_KUBUN			= 3
	Const IDX_TEIRYO			    = 4
	Const IDX_TANKATANI		        = 5
	Const IDX_HACCHU_IRISU			= 6
	Const IDX_HACCHU_TANI			= 7
	Const IDX_TENPO_CODE			= 8
	Const IDX_PATTERN_CODE			= 9
	Const IDX_PATTERN_NAME			= 10
	Const IDX_HACCHUTEN				= 11
	Const IDX_TEKISEIZAIKO			= 12
	Const IDX_SHIYOU_KANOU_FLG		= 13
	Const IDX_TEIRYO_TANKA_TANNI	= 14
    Const IDX_TANKA                 = 15
	
    'RowSpanの計算
    Dim xAreaMeiOutputFlg
    Dim xAreaMeiRowSpan

	Dim xKubun  '発注支援方式
	Dim xKubunLabel  '発注支援方式ラベル
	xKubun = cint(aparrRecordTbl(IDX_SHIEN_KUBUN, vIdx))

    Dim xTeiryoSuClass      '定量数クラス
    Dim xTeiryoSuDisabled   '定量数Disabled
    Dim xTeiryoSuValue      '定量数値
    
    Dim xHacchutenClass      '発注点クラス
    Dim xHacchutenDisabled   '発注点Disabled
    
    Dim xHacchuTanniDisableColorClass  '発注単位(定量数・単位)セルのDisable
    
    Dim xHacchutenTextVisible	'発注点テキストvisible
    Dim xHacchutenLabelVisible	'発注点ラベルvisible
    
    Dim xTekiyoZaikoClass      '適用在庫数クラス
    Dim xTekiyoZaikoDisabled   '適用在庫数Disabled
    
    
	If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then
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
	Else
	    Select Case xKubun
	    Case 1,5 '定量(固定)、定量(売上連動)の場合
	        xTeiryoSuClass = ""
	        xTeiryoSuDisabled = ""
	        xTeiryoSuValue = aparrRecordTbl(IDX_TEIRYO, vIdx)
	        xHacchuTanniDisableColorClass = ""
	    Case Else
	        '定量以外は定量数は無効にする
	        xTeiryoSuClass = "txtDisabled"
	        xTeiryoSuDisabled = "disabled"
	        xTeiryoSuValue = ""
	        xHacchuTanniDisableColorClass = "cell_field_gray"
	    End Select
	End If
	
	
	'------行 RowSpan 計算
	xAreaMeiOutputFlg = 0
	xAreaMeiRowSpan = 1
	
	If( vIdx = 0 )Then
		'1行目であれば、無条件に食材コード・食材名称etcを表示
		xAreaMeiOutputFlg = 1
		xAreaMeiRowSpan =  afCalcRowspan(vIdx)
    Else
    	If( CStr(aparrRecordTbl(IDX_SHOKUZAI_CODE,vIdx-1)) <> CStr(aparrRecordTbl(IDX_SHOKUZAI_CODE,vIdx)) )Then
			xAreaMeiOutputFlg = 1
			xAreaMeiRowSpan =  afCalcRowspan(vIdx)
		End If
	End If
	'---------------------
	

    Dim xRowBackColor
    Dim xShokuzaiMeishoClass
    '使用不可店舗存在フラグ
    If aparrRecordTbl(IDX_SHIYOU_KANOU_FLG,vIdx) = 1 Then
        xRowBackColor = "style='background:linear-gradient(to bottom, Gray, Gray); background: -moz-linear-gradient(gray, gray); background: -webkit-gradient(linear, left top, left bottom, from(gray), to(gray));' bgcolor=Gray"
        xShokuzaiMeishoClass = " forLinkText_tmfj70"
    Else
        xRowBackColor = ""
        xShokuzaiMeishoClass = ""
    End If

%>
<tr>
    <!-- 食材コード -->
    <% If( xAreaMeiOutputFlg = 1 )Then %>
	<td class="cell_field cell_left"  rowspan="<% = xAreaMeiRowSpan %>" nowrap <%=xRowBackColor%>>
		<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>
		<input type="hidden" id="strShokuzaiCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" />
	</td>
	<!-- 食材名称 -->
	<td class="cell_field cell_left <%=xShokuzaiMeishoClass%>"  rowspan="<% = xAreaMeiRowSpan %>" nowrap <%=xRowBackColor%> id="<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" >
	    <% = aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx) %>
	</td>
	<!-- 規格 -->
	<td class="cell_field cell_left" nowrap <%=xRowBackColor%> rowspan="<% = xAreaMeiRowSpan %>">
	    <% = aparrRecordTbl(IDX_KIKAKU, vIdx) %>
	</td>
		<!-- 発注支援方式 -->
		<td class="cell_field cell_center" nowrap <%=xRowBackColor%>  rowspan="<% = xAreaMeiRowSpan %>">
			<select id="intShienKubun_<%=vIdx%>" class="clsShienKubun">
				<option value="0" <% If xKubun = 0 Then %> selected <% End If %>>対象外</option>
				<% If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then %>
					<option value="3" <% If xKubun = 3 Then %> selected <% End If %>>適正(発注点)</option>
					<option value="6" <% If xKubun = 6 Then %> selected <% End If %>>適正(発注点なし)</option>
					<option value="4" <% If xKubun = 4 Then %> selected <% End If %>>定量(発注点)</option>
				<% Else %>
					<option value="5" <% If xKubun = 5 Then %> selected <% end if %>>定量(固定)</option>
					<option value="1" <% If xKubun = 1 Then %> selected <% end if %>>定量(売上連動)</option>
					<option value="2" <% If xKubun = 2 Then %> selected <% end if %>>使用量予測</option>
				<% End If %>
			</select>
		</td>
	<% Else %>
		<input type="hidden" id="strShokuzaiCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" />
		<input type="hidden" id="intShienKubun_<% = vIdx %>" class="cls_hidShienKbn_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" value="<% = xKubun %>" />
	<% End If %>
	
	<% If( apintHacchuShienKubun = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN )Then %>
		<!-- ﾊﾟﾀｰﾝ名 -->
		<td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
			<% = aparrRecordTbl(IDX_PATTERN_NAME, vIdx) %>
			<input type="hidden" id="hidPatternCd_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_PATTERN_CODE, vIdx) %>" />
		</td>
		<!-- 発注点 -->
		<td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
			<input type="text" id="txtHacchuTen_<%=vIdx%>" class="txtNum8 <%=xHacchutenClass%> clsHacchuten_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" 
			  style="ime-mode:disabled; <% = xHacchutenTextVisible %>" <%=xHacchutenDisabled%> maxlength="8" value="<%=cfRoundFormatNumber(aparrRecordTbl(IDX_HACCHUTEN, vIdx),1)%>" onblur="asBtnPlusMinusTapped(this.id,0,1);"" >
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
		<td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
			<input type="text"   id="txtTekiseiZaikoSu_<%=vIdx%>" class="txtNum7  <%=xTekiyoZaikoClass%> clsTekiseiZaikoSu_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>"
			 <%=xTekiyoZaikoDisabled%> maxlength="6" value="<% = aparrRecordTbl(IDX_TEKISEIZAIKO, vIdx) %>" onChange="cfTekiseiZaikoSuChange(this);" onblur="if( this.value == '' ){ this.value='0'; }" >
			<input type="hidden" id="idhidTekiseiZaikoSu_<%=vIdx%>" value="<% = aparrRecordTbl(IDX_TEKISEIZAIKO, vIdx) %>">
	          <% If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then %>
	                <button type='button' class='btnPlus clsTekiseiZaikoSu_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>'  style='background-color:lightgray;' 
	                 <%=xTekiyoZaikoDisabled%> onClick="asBtnPlusMinusTapped('txtTekiseiZaikoSu_<%=vIdx%>',1,0);"><span style="color:green">＋</span></button>
	                <button type='button' class='btnMinus clsTekiseiZaikoSu_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>' style='background-color:lightgray;' 
	                 <%=xTekiyoZaikoDisabled%> onClick="asBtnPlusMinusTapped('txtTekiseiZaikoSu_<%=vIdx%>',-1,0);"><span style="color:red">－</span></button>
	          <% End If %>
		</td>
		<!-- 定量 -->
		<td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
			<input type="text" id="txtTeiryo_<% = vIdx %>" class="txtNum7 <%=xTeiryoSuClass%> clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" <%=xTeiryoSuDisabled%> maxlength="6"
			 value="<% = aparrRecordTbl(IDX_TEIRYO_TANKA_TANNI, vIdx) %>"  onblur="if( this.value == '' ){ this.value='0'; }"  onChange="asTeiryoChange_HacchuTanniCalc(this.id);" />
	          <% If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then %>
	                <button type='button' class='btnPlus clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>'  style='background-color:lightgray;' 
	                 <%=xTeiryoSuDisabled%> onClick="asBtnPlusMinusTapped('txtTeiryo_<%=vIdx%>',1,0);"><span style="color:green">＋</span></button>
	                <button type='button' class='btnMinus clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>' style='background-color:lightgray;' 
	                 <%=xTeiryoSuDisabled%> onClick="asBtnPlusMinusTapped('txtTeiryo_<%=vIdx%>',-1,0);"><span style="color:red">－</span></button>
	          <% End If %>
		</td>
		<% If( xAreaMeiOutputFlg = 1 )Then %>
		    <!-- 単価単位 -->
			<td class="cell_field cell_center" rowspan="<% = xAreaMeiRowSpan %>" nowrap <%=xRowBackColor%>>
			    <% = aparrRecordTbl(IDX_TANKATANI, vIdx) %>
			</td>
		    <!-- 単価 -->
			<td class="cell_field cell_right" rowspan="<% = xAreaMeiRowSpan %>" nowrap <%=xRowBackColor%>>
			    <% = FormatNumber(CLng(aparrRecordTbl(IDX_TANKA, vIdx)),False,True,False,True) %>
			</td>
		<% End If %>
	<% Else %>
		<!-- ﾊﾟﾀｰﾝ名 -->
		<input type="hidden" id="hidPatternCd_<% = vIdx %>" value="0" />
		<!-- ○日あたりの定量 -->
		<td class="cell_field cell_center" nowrap <%=xRowBackColor%>>
			<input type="text" id="txtTeiryo_<% = vIdx %>" class="txtNum7 <%=xTeiryoSuClass%> clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" <%=xTeiryoSuDisabled%> maxlength="6"
			 value="<% = aparrRecordTbl(IDX_TEIRYO_TANKA_TANNI, vIdx) %>" onblur="if( this.value == '' ){ this.value='0'; }"  onChange="asTeiryoChange_HacchuTanniCalc(this.id);" />
	          <% If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then %>
	                <button type='button' class='btnPlus clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>'  style='background-color:lightgray;' id="btnPlusTeiryo_<% = vIdx %>"
	                 <%=xTeiryoSuDisabled%> onClick="asBtnPlusMinusTapped('txtTeiryo_<%=vIdx%>',1,0);asTeiryoChange_HacchuTanniCalc(this.id);"><span style="color:green">＋</span></button>
	                <button type='button' class='btnMinus clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>' style='background-color:lightgray;' id="btnMinusTeiryo_<% = vIdx %>"
	                 <%=xTeiryoSuDisabled%> onClick="asBtnPlusMinusTapped('txtTeiryo_<%=vIdx%>',-1,0);asTeiryoChange_HacchuTanniCalc(this.id);"><span style="color:red">－</span></button>
	          <% End If %>
		</td>
		<!-- 単価単位 -->
		<td class="cell_field cell_center" rowspan="<% = xAreaMeiRowSpan %>" nowrap <%=xRowBackColor%>>
		    <% = aparrRecordTbl(IDX_TANKATANI, vIdx) %>
		</td>
		<!-- 単価 -->
		<td class="cell_field cell_right" rowspan="<% = xAreaMeiRowSpan %>" nowrap <%=xRowBackColor%>>
		    <% = FormatNumber(CLng(aparrRecordTbl(IDX_TANKA, vIdx)),False,True,False,True) %>
		</td>
	<% End If %>
	<% If( xAreaMeiOutputFlg = 1 )Then %>
		<!-- 入数 -->
		<td class="cell_field cell_right" rowspan="<% = xAreaMeiRowSpan %>" nowrap <%=xRowBackColor%>>
			<% = afFormatDecimal(aparrRecordTbl(IDX_HACCHU_IRISU, vIdx),3) %>
		</td>
	<% End If %>
	<!-- 定量数(発注単位) -->
	<td class="cell_field <% = xHacchuTanniDisableColorClass %> clsHacchuTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %> cell_right" id="tdTeiryosu_HacchuTanni_<% = vIdx %>" nowrap <%=xRowBackColor%>>
		<span id="lblTeiryosu_HacchuTanni_<% = vIdx %>" class="clsTeiryoHacchuTanni_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>"><% = aparrRecordTbl(IDX_TEIRYO, vIdx) %></span>
		<input type="hidden" id="hidTeiryosu_HacchuTanni_<% = vIdx %>" class="clshidTeiryoHacchuTanni_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" value="<% = aparrRecordTbl(IDX_TEIRYO, vIdx) %>">
	</td>
	<% If( xAreaMeiOutputFlg = 1 )Then %>
		<!-- 発注単位 -->
		<td class="cell_field clsHacchuTanni_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %> cell_center" id="tdHacchuTanni_<% = vIdx %>" rowspan="<% = xAreaMeiRowSpan %>" nowrap <%=xRowBackColor%>>
			<% = aparrRecordTbl(IDX_HACCHU_TANI, vIdx) %>
		</td>
	<% End If %>
	<input type="hidden" id="hidHacchuIrisu_<% = vIdx %>" value="<% = afFormatDecimal(aparrRecordTbl(IDX_HACCHU_IRISU, vIdx),3) %>" />
</tr>
<%
End Sub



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
    Dim xMessage
    Select Case apintResultCode
    Case P_CON_RESULT_CODE_NO_DATA_SHOKUZAIKANRISETTEI
    	If( apFukushaMotoSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
        	xMessage = "複写元業態に食材管理設定マスタデータが有りません。<br>複写元業態を選択しなおしてください。"
        Else
        	xMessage = "複写元店舗に食材管理設定マスタデータが有りません。<br>複写元店舗を選択しなおしてください。"
        End If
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
