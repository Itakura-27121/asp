<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf040/const.asp"-->
<!--#INCLUDE FILE="../tnf040/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tnf040/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_download.asp
'*  機能概要    : ダウンロード処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	'■変数宣言
	Dim apstrServerName                 'サーバー名
	Dim aplngRecordNumber               '行番号
	Dim apintResultCode			        '処理結果コード
	Dim apstrFilePath                   'ファイルパス
	Dim apstrFileName                   'ファイル名
	Dim apstrShiteiDenpyoNo             '伝票番号
	Dim apstrDenpyoCreateNouhinbi       '伝票作成時納品日(tnf070から呼び出し時に使用)
	
	Dim apstrDownloadTime               'ダウンロード日時
	
	Dim apstrProcId                     '呼び出し元画面(tnf040/tnf070)
	
	Dim apRequestDataMap
	'Dim xTimer1
	'Dim xTimer2
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	'xTimer1 = CDbl(Timer())
	Set apRequestDataMap = New RequestDataMap
	'xTimer2 = CDbl(Timer())
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrWorkCreateDate     	= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	aplngRecordNumber           = apRequestDataMap.GetLng("lngRecordNumber",0)
	apintDenpyoDivideKubun      = apRequestDataMap.GetInt("intDivideKubun",0)
    apstrShiteiDenpyoNo         = apRequestDataMap.GetStr("strDenpyoNumber")
    apstrDenpyoCreateNouhinbi   = apRequestDataMap.GetStr("strCreateNouhinbi")
    apstrProcId                 = apRequestDataMap.GetStrNullToDefault("strProcId", "TNF040")
    apintResultCode             = 0
    
    If apblnConst_DebugMode Then
        Call csOutputLogDebug("(meisai_ajax_search.asp)呼び出し元ﾌﾟﾛｸﾞﾗﾑID", apstrProcId, True)
    End If
	'Call csOutputLogDebug("(meisai_ajax_search.asp)", err.Description & ":リクエストパラメータ処理秒数=" & (xTimer2 - xTimer1), True)
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiDownload()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	
	Call asCreateHtml_MeisaiDownload()
	
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiDownload()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiDownload()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim objWshNetwork
	
	'--------------------------------------------------------
	' ワークテーブルのキー用の値を取得する
	'--------------------------------------------------------
	Set objWshNetwork = CreateObject("WScript.Network")
	apstrServerName = Left(objWshNetwork.ComputerName, 20)
	Set objWshNetwork = Nothing
	
	apstrDownloadTime = cfSetDatetime()
    
    
    '--------------------------------------------------------
	' CSVファイルの作成
	'--------------------------------------------------------
	If Not afMakeCSVFile() Then
	    Exit Sub
	End If

	    
	'--------------------------------------------------------
	' ダウンロード履歴の更新
	'--------------------------------------------------------
	'▼トランザクションの開始▼
    objConn.BeginTrans
    If apintDenpyoDivideKubun = P_CON_DENPYO_DIVIDE_KUBUN_DENPYO_DIVIDED Then
    '--*伝票データの場合
        If Not afDeleteDownloadHistory_DenpyoF() Then
            'ロールバック
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	    
	    If Not afInsertDownloadHistory_DenpyoHF() Then
            'ロールバック
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	    
	    If Not afInsertDownloadHistory_DenpyoMF() Then
            'ロールバック
	        objConn.RollbackTrans
	        Exit Sub
	    End If  
    
    Else
    '--*発注データの場合
	    If Not afDeleteDownloadHistory_HacchuF() Then
	        'ロールバック
	        objConn.RollbackTrans
	        Exit Sub
	    End If
        
	    If Not afInsertDownloadHistory_HacchuF() Then
	        'ロールバック
	        objConn.RollbackTrans
	        Exit Sub
	    End If
	End If
	
	objConn.CommitTrans
	'▲コミット▲
	apintResultCode = P_CON_BATCH_DOWNLOAD_SUCCESS
	    
    

    
	
	'--------------------------------------------------------
	' ワークテーブルの更新
	'--------------------------------------------------------
	If apintResultCode = P_CON_BATCH_DOWNLOAD_SUCCESS Then
	    If apstrProcId = "TNF040" Then
	        If Not afUpdateWkSearch() Then
	            Exit Sub
	        End If
	    End If
	End If


	
	
End Sub

Function afCreateSql_ChokusouData(ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSql_ChokusouData
'*  機能概要    :  [N_入出荷予定伝票]のデータ取得SQLの作成
'*  引数        : ByRef rParameterList : パラメータリスト(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : SQL文
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & " SELECT "
    '【01】 自社仕入先CD
    xSql = xSql & "   WTN_元データ.[発注元仕入先CD] AS COL_01 "
    '【02】 伝票番号
    xSql = xSql & " , WTN_元データ.[発注元仕入先買掛伝票番号] AS COL_02 "
    '【03】 発注先仕入先CD 
    xSql = xSql & " , IsNull(M_発注先仕入先_自社管理情報.[取引仕入先自社管理CD], [N_入出荷予定伝票HF].[発注先仕入先CD]) AS COL_03 "
    '【04】 発注先仕入先名
    xSql = xSql & " , M_発注先仕入先_マスタ情報.[仕入先名称] AS COL_04 "
    '【05】 発注先営業所CD
    xSql = xSql & " , IsNull(M_発注先営業所_自社管理情報.[取引営業所自社管理CD], [N_入出荷予定伝票HF].[発注先営業所CD]) AS COL_05 "
    '【06】 発注先営業所名
    xSql = xSql & " , M_発注先営業所_マスタ情報.[営業所名称] AS COL_06 "
    '【07】 納品先企業CD
    xSql = xSql & " , IsNull(M_納品先企業_自社管理情報.[企業自社管理CD], [N_入出荷予定伝票MF].[納品先企業CD]) AS COL_07 "
    '【08】 納品先企業名
    xSql = xSql & " , M_納品先企業_マスタ情報.[企業名称]  AS COL_08 "
    '【09】 納品先店舗CD
    xSql = xSql & " , IsNull(M_納品先店舗_自社管理情報.[店舗自社管理CD], [N_入出荷予定伝票MF].[納品先店舗CD]) AS COL_09 "
    '【10】 納品先店舗名
    xSql = xSql & " , M_納品先店舗_マスタ情報.[店舗名称]  AS COL_10 "
    '【11】 納品先店舗住所
    xSql = xSql & " , IsNull(M_納品先店舗_マスタ情報.[所在地1], '') + IsNull(M_納品先店舗_マスタ情報.[所在地2], '') AS COL_11 "
    '【12】 納品先店舗TEL
    xSql = xSql & " , M_納品先店舗_マスタ情報.[電話番号] AS COL_12 "
    '【13】 納品先店舗FAX
    xSql = xSql & " , M_納品先店舗_マスタ情報.[FAX番号] AS COL_13 "
    '【14】 発注日
    xSql = xSql & " , [N_入出荷予定伝票HF].[発注日] AS COL_14 "
    '【15】 納品日
    xSql = xSql & " , [N_入出荷予定伝票HF].[納品日] AS COL_15 "
    '【16】 前回送信納品日
    xSql = xSql & " , [N_入出荷予定伝票HF_受発注情報送信履歴].[送信時納品日] AS COL_16 "
    '【17】 備考1
    xSql = xSql & " , [N_入出荷予定伝票HF].[発注書備考1] AS COL_17 "
    '【18】 備考2
    xSql = xSql & " , [N_入出荷予定伝票HF].[発注書備考2] AS COL_18 "
    '【19】 備考3
    xSql = xSql & " , [N_入出荷予定伝票HF].[発注書備考3] AS COL_19 "
    '【20】 発注情報最終更新日時
    xSql = xSql & " , [N_入出荷予定伝票HF].[更新日付] AS COL_20 "
    '【21】 行番号
    xSql = xSql & " , [N_入出荷予定伝票MF].[行番号] AS COL_21 "
    '【22】 食材CD
    xSql = xSql & " , [N_入出荷予定伝票MF].[発注元仕入先食材CD] AS COL_22 "
    '【23】 食材名称
    xSql = xSql & " , CASE WHEN [N_入出荷予定伝票MF].[発注元仕入先食材CD] <> '' THEN M_食材情報_発注元.[食材名] ELSE [N_入出荷予定伝票MF_コード無し].[食材名称] END AS COL_23 "
    '【24】 規格
    xSql = xSql & " , CASE WHEN [N_入出荷予定伝票MF].[発注元仕入先食材CD] <> '' THEN M_食材情報_発注元.[規格]   ELSE [N_入出荷予定伝票MF_コード無し].[規格]     END AS COL_24 "
    '【25】 入数
    xSql = xSql & " , CASE WHEN [N_入出荷予定伝票MF].[発注元仕入先食材CD] <> '' THEN M_食材情報_発注元.[入数]   ELSE [N_入出荷予定伝票MF_コード無し].[入数]     END AS COL_25 "
    '【26】 前回送信発注数_ケース
    xSql = xSql & " , CASE WHEN [N_入出荷予定伝票MF].[単位区分] = 1 THEN [N_入出荷予定伝票MF_受発注情報送信履歴].[前回送信時数量] ELSE NULL END AS COL_26 "
    '【27】 前回送信発注数_バラ
    xSql = xSql & " , CASE WHEN [N_入出荷予定伝票MF].[単位区分] = 2 THEN [N_入出荷予定伝票MF_受発注情報送信履歴].[前回送信時数量] ELSE NULL END AS COL_27 "
    '【28】 前回送信発注差異数_ケース
    xSql = xSql & " , CASE WHEN [N_入出荷予定伝票MF].[単位区分] = 1 THEN [N_入出荷予定伝票MF].[数量] - IsNull([N_入出荷予定伝票MF_受発注情報送信履歴].[前回送信時数量], 0) ELSE NULL END AS COL_28 "
    '【29】 前回送信発注差異数_バラ
    xSql = xSql & " , CASE WHEN [N_入出荷予定伝票MF].[単位区分] = 2 THEN [N_入出荷予定伝票MF].[数量] - IsNull([N_入出荷予定伝票MF_受発注情報送信履歴].[前回送信時数量], 0) ELSE NULL END AS COL_29 "
    '【30】 発注数_ケース
    xSql = xSql & " , CASE WHEN [N_入出荷予定伝票MF].[単位区分] = 1 THEN [N_入出荷予定伝票MF].[数量] ELSE NULL END AS COL_30 "
    '【31】 発注数_バラ
    xSql = xSql & " , CASE WHEN [N_入出荷予定伝票MF].[単位区分] = 2 THEN [N_入出荷予定伝票MF].[数量] ELSE NULL END AS COL_31 "
    '▼▼▼▼▼ FROM 句 ▼▼▼▼▼
    Select Case apstrProcId
    Case "TNF040"
        '--*発注データダウンロードの場合
        xSql = xSql & "   FROM [WTN_発注データダウンロード] WTN_元データ "
    Case Else
        '--*TNF040以外の場合
        xSql = xSql & "   FROM ("
        xSql = xSql & " SELECT"
        xSql = xSql & " [N_入出荷予定伝票HF].[発注元仕入先CD]"
        xSql = xSql & ",[N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
        xSql = xSql & ",[N_入出荷予定伝票HF].[伝票作成時納品日]"
        xSql = xSql & ",[N_入出荷予定伝票HF].[発注先仕入先CD]"
        xSql = xSql & ",[N_入出荷予定伝票HF].[発注先営業所CD]"
        xSql = xSql & " FROM [N_入出荷予定伝票HF] "
        xSql = xSql & " WHERE [N_入出荷予定伝票HF].[発注元仕入先CD] = ?"
        xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] = ?"
        xSql = xSql & " AND [N_入出荷予定伝票HF].[伝票作成時納品日] = ?"
        xSql = xSql & " ) AS WTN_元データ "
        Call rParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
        Call rParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)	            '伝票番号 varchar(18)
        Call rParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)		'伝票作成時納品日, varchar(10)
    End Select
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [N_入出荷予定伝票HF] "
    xSql = xSql & "     ON [N_入出荷予定伝票HF].[発注元仕入先CD]           = WTN_元データ.[発注元仕入先CD] "
    xSql = xSql & "    AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] = WTN_元データ.[発注元仕入先買掛伝票番号] "
    xSql = xSql & "    AND [N_入出荷予定伝票HF].[伝票作成時納品日]         = WTN_元データ.[伝票作成時納品日] "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [N_入出荷予定伝票MF] "
    xSql = xSql & "     ON [N_入出荷予定伝票MF].[発注元仕入先CD]           = [N_入出荷予定伝票HF].[発注元仕入先CD] "
    xSql = xSql & "    AND [N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] "
    xSql = xSql & "    AND [N_入出荷予定伝票MF].[伝票作成時納品日]         = [N_入出荷予定伝票HF].[伝票作成時納品日] "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_業者食材] M_食材情報_発注元 "
    xSql = xSql & "     ON M_食材情報_発注元.[仕入先CD]     = [N_入出荷予定伝票MF].[発注元仕入先CD] "
    xSql = xSql & "    AND M_食材情報_発注元.[仕入先食材CD] = [N_入出荷予定伝票MF].[発注元仕入先食材CD] "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [N_入出荷予定伝票MF_コード無し] "
    xSql = xSql & "     ON [N_入出荷予定伝票MF_コード無し].[発注元仕入先CD]           = [N_入出荷予定伝票MF].[発注元仕入先CD] "
    xSql = xSql & "    AND [N_入出荷予定伝票MF_コード無し].[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号] "
    xSql = xSql & "    AND [N_入出荷予定伝票MF_コード無し].[伝票作成時納品日]         = [N_入出荷予定伝票MF].[伝票作成時納品日] "
    xSql = xSql & "    AND [N_入出荷予定伝票MF_コード無し].[行番号]                   = [N_入出荷予定伝票MF].[行番号] "
    xSql = xSql & "  "
    '▽▽▽▽▽ 送信履歴 JOIN ▽▽▽▽▽
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [N_入出荷予定伝票HF_受発注情報送信履歴] "
    xSql = xSql & "     ON [N_入出荷予定伝票HF_受発注情報送信履歴].[発注元仕入先CD]           = WTN_元データ.[発注元仕入先CD] "
    xSql = xSql & "    AND [N_入出荷予定伝票HF_受発注情報送信履歴].[発注元仕入先買掛伝票番号] = WTN_元データ.[発注元仕入先買掛伝票番号] "
    xSql = xSql & "    AND [N_入出荷予定伝票HF_受発注情報送信履歴].[伝票作成時納品日]         = WTN_元データ.[伝票作成時納品日] "
    xSql = xSql & "    AND [N_入出荷予定伝票HF_受発注情報送信履歴].送信先企業区分           = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
    xSql = xSql & "    AND [N_入出荷予定伝票HF_受発注情報送信履歴].送信先企業CD             = WTN_元データ.[発注先仕入先CD] "
    xSql = xSql & "    AND [N_入出荷予定伝票HF_受発注情報送信履歴].送信先店舗CD             = WTN_元データ.[発注先営業所CD] "
    xSql = xSql & "    AND [N_入出荷予定伝票HF_受発注情報送信履歴].直近履歴フラグ           = 1 "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [N_入出荷予定伝票MF_受発注情報送信履歴] "
    xSql = xSql & "     ON [N_入出荷予定伝票MF_受発注情報送信履歴].発注元仕入先CD           = [N_入出荷予定伝票MF].発注元仕入先CD "
    xSql = xSql & "    AND [N_入出荷予定伝票MF_受発注情報送信履歴].発注元仕入先買掛伝票番号 = [N_入出荷予定伝票MF].発注元仕入先買掛伝票番号 "
    xSql = xSql & "    AND [N_入出荷予定伝票MF_受発注情報送信履歴].伝票作成時納品日         = [N_入出荷予定伝票MF].伝票作成時納品日 "
    xSql = xSql & "    AND [N_入出荷予定伝票MF_受発注情報送信履歴].行番号                   = [N_入出荷予定伝票MF].行番号 "
    xSql = xSql & "    AND [N_入出荷予定伝票MF_受発注情報送信履歴].送信先企業区分           = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
    xSql = xSql & "    AND [N_入出荷予定伝票MF_受発注情報送信履歴].送信先企業CD             = WTN_元データ.[発注先仕入先CD] "
    xSql = xSql & "    AND [N_入出荷予定伝票MF_受発注情報送信履歴].送信先店舗CD             = WTN_元データ.[発注先営業所CD] "
    xSql = xSql & "    "
    '▽▽▽▽▽ 発注先仕入先情報 JOIN ▽▽▽▽▽
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] M_発注先仕入先_自社管理情報 "
    xSql = xSql & "     ON M_発注先仕入先_自社管理情報.[仕入先CD]     = [N_入出荷予定伝票HF].[発注元仕入先CD] "
    xSql = xSql & "    AND M_発注先仕入先_自社管理情報.[取引仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD] "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_仕入先] M_発注先仕入先_マスタ情報 "
    xSql = xSql & "     ON M_発注先仕入先_マスタ情報.[仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD] "
    xSql = xSql & "  "
    '▽▽▽▽▽ 発注先営業所情報 JOIN ▽▽▽▽▽
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] M_発注先営業所_自社管理情報 "
    xSql = xSql & "     ON M_発注先営業所_自社管理情報.[仕入先CD]     = [N_入出荷予定伝票HF].[発注元仕入先CD] "
    xSql = xSql & "    AND M_発注先営業所_自社管理情報.[取引仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD] "
    xSql = xSql & "    AND M_発注先営業所_自社管理情報.[取引営業所CD] = [N_入出荷予定伝票HF].[発注先営業所CD] "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_仕入先営業所] M_発注先営業所_マスタ情報 "
    xSql = xSql & "     ON M_発注先営業所_マスタ情報.[仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD] "
    xSql = xSql & "    AND M_発注先営業所_マスタ情報.[営業所CD] = [N_入出荷予定伝票HF].[発注先営業所CD] "
    xSql = xSql & "    "
    '▽▽▽▽▽ 納品先企業情報 JOIN ▽▽▽▽▽
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_自社管理情報_仕入先ﾕｰｻﾞ_企業] M_納品先企業_自社管理情報 "
    xSql = xSql & "     ON M_納品先企業_自社管理情報.[仕入先CD] = [N_入出荷予定伝票HF].[発注元仕入先CD] "
    xSql = xSql & "    AND M_納品先企業_自社管理情報.[企業CD]   = [N_入出荷予定伝票MF].[納品先企業CD] "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_企業] M_納品先企業_マスタ情報 "
    xSql = xSql & "     ON M_納品先企業_マスタ情報.[企業CD] = [N_入出荷予定伝票MF].[納品先企業CD] "
    xSql = xSql & "    "
    '▽▽▽▽▽ 納品先店舗情報 JOIN ▽▽▽▽▽
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] M_納品先店舗_自社管理情報 "
    xSql = xSql & "     ON M_納品先店舗_自社管理情報.[仕入先CD] = [N_入出荷予定伝票HF].[発注元仕入先CD] "
    xSql = xSql & "    AND M_納品先店舗_自社管理情報.[企業CD]   = [N_入出荷予定伝票MF].[納品先企業CD] "
    xSql = xSql & "    AND M_納品先店舗_自社管理情報.[店舗CD]   = [N_入出荷予定伝票MF].[納品先店舗CD] "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_店舗] M_納品先店舗_マスタ情報 "
    xSql = xSql & "     ON M_納品先店舗_マスタ情報.[企業CD] = [N_入出荷予定伝票MF].[納品先企業CD] "
    xSql = xSql & "    AND M_納品先店舗_マスタ情報.[店舗CD] = [N_入出荷予定伝票MF].[納品先店舗CD] "
    xSql = xSql & "    "
    If apstrProcId = "TNF040" Then
        '▼▼▼▼▼ WHERE句 ▼▼▼▼▼
        xSql = xSql & "  WHERE WTN_元データ.[SESSIONID] = ? "
        xSql = xSql & "    AND WTN_元データ.[作成日時]  = ? "
        xSql = xSql & "    AND WTN_元データ.[行番号]    = ? "
        Call rParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時, varchar(19)
        Call rParameterList.AddNumeric(aplngRecordNumber, 6, 0)	    '行番号, varchar(6,0)
    End If
    '▼▼▼▼▼ ORDER BY 句 ▼▼▼▼▼
    xSql = xSql & " ORDER BY "
    xSql = xSql & "       [N_入出荷予定伝票HF].[発注元仕入先CD] "
    xSql = xSql & "     , [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] "
    xSql = xSql & "     , [N_入出荷予定伝票MF].[行番号] "
    
    afCreateSql_ChokusouData = xSql

End Function

Function afCreateSql_KuradashiData(ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSql_KuradashiData
'*  機能概要    :  [N_発注F]のデータ取得SQLの作成
'*  引数        : ByRef rParameterList : パラメータリスト(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : SQL文
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & " SELECT "
    '【01】 自社仕入先CD
    xSql = xSql & "  [N_発注F].[発注元仕入先CD] AS COL_01 "
    '【02】 伝票番号
    xSql = xSql & ", '' AS COL_02 "
    '【03】 発注先仕入先CD
    xSql = xSql & ", IsNull(M_発注先仕入先_自社管理情報.[取引仕入先自社管理CD], [N_発注F].[発注先仕入先CD]) AS COL_03 "
    '【04】 発注先仕入先名
    xSql = xSql & ", M_発注先仕入先_マスタ情報.[仕入先名称] AS COL_04 "
    '【05】 発注先営業所CD 
    xSql = xSql & ", IsNull(M_発注先営業所_自社管理情報.[取引営業所自社管理CD], IsNull(M_発注先選択_店舗別.[発注先営業所CD], M_発注先選択_基本.[発注先営業所CD])) AS COL_05 "
    '【06】 発注先営業所名 
    xSql = xSql & ", M_発注先営業所_マスタ情報.[営業所名称] AS COL_06 "
    '【07】 納品先企業CD 
    xSql = xSql & ", IsNull(M_納品先企業_自社管理情報.[企業自社管理CD], [N_発注F].[納品先企業CD]) AS COL_07 "
    '【08】 納品先企業名 
    xSql = xSql & ", M_納品先企業_マスタ情報.[企業名称]  AS COL_08 "
    '【09】 納品先店舗CD 
    xSql = xSql & ", IsNull(M_納品先店舗_自社管理情報.[店舗自社管理CD], [N_発注F].[納品先店舗CD]) AS COL_09 "
    '【10】 納品先店舗名 
    xSql = xSql & ", M_納品先店舗_マスタ情報.[店舗名称]  AS COL_10 "
    '【11】 納品先店舗住所 
    xSql = xSql & ", IsNull(M_納品先店舗_マスタ情報.[所在地1], '') + IsNull(M_納品先店舗_マスタ情報.[所在地2], '') AS COL_11 "
    '【12】 納品先店舗TEL 
    xSql = xSql & ", M_納品先店舗_マスタ情報.[電話番号] AS COL_12 "
    '【13】 納品先店舗FAX 
    xSql = xSql & ", M_納品先店舗_マスタ情報.[FAX番号] AS COL_13 "
    '【14】 発注日 
    xSql = xSql & ", '' AS COL_14 "
    '【15】 納品日 
    xSql = xSql & ", [N_発注F].[納品日] AS COL_15 "
    '【16】 前回送信納品日 
    xSql = xSql & ", '' AS COL_16 "
    '【17】 備考1 
    xSql = xSql & ", '' AS COL_17 "
    '【18】 備考2 
    xSql = xSql & ", '' AS COL_18 "
    '【19】 備考3 
    xSql = xSql & ", '' AS COL_19 "
    '【20】 発注情報最終更新日時 
    xSql = xSql & ", [N_発注F].[更新日付] AS COL_20 "
    '【21】 行番号 
    xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY [N_発注F].[発注元仕入先食材CD])"
    '【22】 食材CD 
    xSql = xSql & ", [N_発注F].[発注元仕入先食材CD] AS COL_22 "
    '【23】 食材名称 
    xSql = xSql & ", CASE WHEN [N_発注F].[発注元仕入先食材CD] <> '' THEN M_食材情報_発注元.[食材名] ELSE [N_発注F].[食材名称] END AS COL_23 "
    '【24】 規格 
    xSql = xSql & ", CASE WHEN [N_発注F].[発注元仕入先食材CD] <> '' THEN M_食材情報_発注元.[規格]   ELSE [N_発注F].[規格]     END AS COL_24 "
    '【25】 入数 
    xSql = xSql & ", CASE WHEN [N_発注F].[発注元仕入先食材CD] <> '' THEN M_食材情報_発注元.[入数]   ELSE [N_発注F].[入数]     END AS COL_25 "
    '【26】 前回送信発注数_ケース 
    xSql = xSql & ", '' AS COL_26 "
    '【27】 前回送信発注数_バラ 
    xSql = xSql & ", '' AS COL_27 "
    '【28】 前回送信発注差異数_ケース 
    xSql = xSql & ", '' AS COL_28 "
    '【29】 前回送信発注差異数_バラ 
    xSql = xSql & ", '' AS COL_29 "
    '【30】 発注数_ケース 
    xSql = xSql & ", CASE WHEN [N_発注F].[発注単位区分] = 1 THEN [N_発注F].[発注数量] ELSE NULL END AS COL_30 "
    '【31】 発注数_バラ 
    xSql = xSql & ", CASE WHEN [N_発注F].[発注単位区分] = 2 THEN [N_発注F].[発注数量] ELSE NULL END AS COL_31 "
    '▼▼▼▼▼ FROM 句 ▼▼▼▼▼
    xSql = xSql & "   FROM [N_発注F] "
    '▽▽▽▽▽ 発注先営業所 JOIN ▽▽▽▽▽ 
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_仕入先発注_発注先選択] M_発注先選択_基本 "
    xSql = xSql & "     ON M_発注先選択_基本.[発注元仕入先CD] = [N_発注F].[発注元仕入先CD] "
    xSql = xSql & "    AND M_発注先選択_基本.[発注元営業所CD] = [N_発注F].[発注元営業所CD] "
    xSql = xSql & "    AND M_発注先選択_基本.[納品先企業CD]   = 0 "
    xSql = xSql & "    AND M_発注先選択_基本.[納品先店舗CD]   = 0 "
    xSql = xSql & "    AND M_発注先選択_基本.[発注先仕入先CD] = [N_発注F].[発注先仕入先CD] "
    xSql = xSql & "    AND M_発注先選択_基本.[発注不可ﾌﾗｸﾞ]   = 0 "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_仕入先発注_発注先選択] M_発注先選択_店舗別 "
    xSql = xSql & "     ON M_発注先選択_店舗別.[発注元仕入先CD] = [N_発注F].[発注元仕入先CD] "
    xSql = xSql & "    AND M_発注先選択_店舗別.[発注元営業所CD] = [N_発注F].[発注元営業所CD] "
    xSql = xSql & "    AND M_発注先選択_店舗別.[納品先企業CD]   = [N_発注F].[納品先企業CD] "
    xSql = xSql & "    AND M_発注先選択_店舗別.[納品先店舗CD]   = [N_発注F].[納品先店舗CD] "
    xSql = xSql & "    AND M_発注先選択_店舗別.[発注先仕入先CD] = [N_発注F].[発注先仕入先CD] "
    xSql = xSql & "    AND M_発注先選択_店舗別.[発注不可ﾌﾗｸﾞ]   = 0 "
    '▽▽▽▽▽ 発注先営業所 JOIN ▽▽▽▽▽ 
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        M_仕入先発注_発注先選択 M_発注先選択_中帳合 "
    xSql = xSql & "     ON M_発注先選択_中帳合.[納品先企業CD]   = [N_発注F].[納品先企業CD] "
    xSql = xSql & "    AND M_発注先選択_中帳合.[納品先店舗CD]   = [N_発注F].[納品先店舗CD] "
    xSql = xSql & "    AND M_発注先選択_中帳合.[発注先仕入先CD] = [N_発注F].[発注元仕入先CD] "
    xSql = xSql & "    AND M_発注先選択_中帳合.[発注先営業所CD] = [N_発注F].[発注元営業所CD] "
    xSql = xSql & "    AND M_発注先選択_中帳合.[発注不可ﾌﾗｸﾞ]   = 0 "
    '▽▽▽▽▽ 食材情報 JOIN ▽▽▽▽▽ 
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_業者食材] M_食材情報_発注元 "
    xSql = xSql & "     ON M_食材情報_発注元.[仕入先CD]     = [N_発注F].[発注元仕入先CD] "
    xSql = xSql & "    AND M_食材情報_発注元.[仕入先食材CD] = [N_発注F].[発注元仕入先食材CD] "

    '▽▽▽▽▽ 発注先仕入先情報 JOIN ▽▽▽▽▽ 
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] M_発注先仕入先_自社管理情報 "
    xSql = xSql & "     ON M_発注先仕入先_自社管理情報.[仕入先CD]     = [N_発注F].[発注元仕入先CD] "
    xSql = xSql & "    AND M_発注先仕入先_自社管理情報.[取引仕入先CD] = [N_発注F].[発注先仕入先CD] "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_仕入先] M_発注先仕入先_マスタ情報 "
    xSql = xSql & "     ON M_発注先仕入先_マスタ情報.[仕入先CD] = [N_発注F].[発注先仕入先CD] "
    '▽▽▽▽▽ 発注先営業所情報 JOIN ▽▽▽▽▽ 
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] M_発注先営業所_自社管理情報 "
    xSql = xSql & "     ON M_発注先営業所_自社管理情報.[仕入先CD]     = [N_発注F].[発注元仕入先CD] "
    xSql = xSql & "    AND M_発注先営業所_自社管理情報.[取引仕入先CD] = [N_発注F].[発注先仕入先CD] "
    xSql = xSql & "    AND M_発注先営業所_自社管理情報.[取引営業所CD] = IsNull(M_発注先選択_店舗別.[発注先営業所CD], M_発注先選択_基本.[発注先営業所CD]) "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_仕入先営業所] M_発注先営業所_マスタ情報 "
    xSql = xSql & "     ON M_発注先営業所_マスタ情報.[仕入先CD] = [N_発注F].[発注先仕入先CD] "
    xSql = xSql & "    AND M_発注先営業所_マスタ情報.[営業所CD] = IsNull(M_発注先選択_店舗別.[発注先営業所CD], M_発注先選択_基本.[発注先営業所CD]) "
    xSql = xSql & "    "
    '▽▽▽▽▽ 納品先企業情報 JOIN ▽▽▽▽▽ 
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_自社管理情報_仕入先ﾕｰｻﾞ_企業] M_納品先企業_自社管理情報 "
    xSql = xSql & "     ON M_納品先企業_自社管理情報.[仕入先CD] = [N_発注F].[発注元仕入先CD] "
    xSql = xSql & "    AND M_納品先企業_自社管理情報.[企業CD]   = [N_発注F].[納品先企業CD] "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_企業] M_納品先企業_マスタ情報 "
    xSql = xSql & "     ON M_納品先企業_マスタ情報.[企業CD] = [N_発注F].[納品先企業CD] "
    xSql = xSql & "    "
    '▽▽▽▽▽ 納品先店舗情報 JOIN ▽▽▽▽▽ 
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] M_納品先店舗_自社管理情報 "
    xSql = xSql & "     ON M_納品先店舗_自社管理情報.[仕入先CD] = [N_発注F].[発注元仕入先CD] "
    xSql = xSql & "    AND M_納品先店舗_自社管理情報.[企業CD]   = [N_発注F].[納品先企業CD] "
    xSql = xSql & "    AND M_納品先店舗_自社管理情報.[店舗CD]   = [N_発注F].[納品先店舗CD] "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "       [M_店舗] M_納品先店舗_マスタ情報 "
    xSql = xSql & "     ON M_納品先店舗_マスタ情報.[企業CD] = [N_発注F].[納品先企業CD] "
    xSql = xSql & "    AND M_納品先店舗_マスタ情報.[店舗CD] = [N_発注F].[納品先店舗CD] "
    xSql = xSql & "    "
    '▼▼▼▼▼ WHERE句 ▼▼▼▼▼ 
    xSql = xSql & "  WHERE EXISTS "
    xSql = xSql & "        (SELECT * "
    xSql = xSql & "           FROM [WTN_発注データダウンロード] WTN_元データ "
    xSql = xSql & "          WHERE WTN_元データ.[SESSIONID]          = ? "
    xSql = xSql & "            AND WTN_元データ.[作成日時]           = ? "
    xSql = xSql & "            AND WTN_元データ.[発注元仕入先CD]     = [N_発注F].[発注元仕入先CD] "
    xSql = xSql & "            AND WTN_元データ.[発注元営業所CD]     = [N_発注F].[発注元営業所CD] "
    xSql = xSql & "            AND WTN_元データ.[納品日]             = [N_発注F].[納品日] "
    xSql = xSql & "            AND WTN_元データ.[直倉区分]           = [N_発注F].[直倉区分] "
    xSql = xSql & "            AND WTN_元データ.[発注先仕入先CD]     = [N_発注F].[発注先仕入先CD] "
    xSql = xSql & "            AND WTN_元データ.[発注先営業所CD]     = IsNull(M_発注先選択_店舗別.[発注先営業所CD], M_発注先選択_基本.[発注先営業所CD]) "
    xSql = xSql & "            AND WTN_元データ.[中帳合仕入先CD]     = CASE WHEN ? < 2 THEN 0 ELSE IsNull(M_発注先選択_中帳合.[発注元仕入先CD], 0) END "
    xSql = xSql & "            AND WTN_元データ.[中帳合営業所CD]     = CASE WHEN ? < 2 THEN 0 ELSE IsNull(M_発注先選択_中帳合.[発注元営業所CD], 0) END "
    xSql = xSql & "            AND WTN_元データ.[納品先企業CD]       = CASE WHEN ? < 3 THEN 0 ELSE [N_発注F].[納品先企業CD] END "
    xSql = xSql & "            AND WTN_元データ.[納品先店舗CD]       = CASE WHEN ? < 3 THEN 0 ELSE [N_発注F].[納品先店舗CD] END "
    xSql = xSql & "            AND WTN_元データ.[発注元受信伝票番号] = CASE WHEN ? < 4 THEN '' ELSE [N_発注F].[発注元受信伝票番号] END "
    xSql = xSql & "            AND WTN_元データ.[行番号]             = ? "
    Call rParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	Call rParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時, varchar(19)
    Call rParameterList.AddNumeric(apintDenpyoDivideKubun, 1, 0)	    '伝票分割区分, varchar(1,0)
    Call rParameterList.AddNumeric(apintDenpyoDivideKubun, 1, 0)	    '伝票分割区分, varchar(1,0)
    Call rParameterList.AddNumeric(apintDenpyoDivideKubun, 1, 0)	    '伝票分割区分, varchar(1,0)
    Call rParameterList.AddNumeric(apintDenpyoDivideKubun, 1, 0)	    '伝票分割区分, varchar(1,0)
    Call rParameterList.AddNumeric(apintDenpyoDivideKubun, 1, 0)	    '伝票分割区分, varchar(1,0)
    Call rParameterList.AddNumeric(aplngRecordNumber, 6, 0)	    '行番号, varchar(6,0)
    xSql = xSql & "        ) "
    '▼▼▼▼▼ ORDER BY 句 ▼▼▼▼▼ 
'    xSql = xSql & " ORDER BY "
'    xSql = xSql & "       [N_発注F].[発注元仕入先食材CD] "

    
    afCreateSql_KuradashiData = xSql
    
End Function


Function afMakeCSVFile()
'************************************************************************
'*  関数名      : Function afMakeCSVFile
'*  機能概要    : ダウンロードファイル作成
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xCommand
    
    Dim objFSO
    Dim objTS
    Dim xColCount
    
    Dim xSql
    Dim xParameterList
        
    Dim xHeader
    
      
    
    afMakeCSVFile = False
    
    
    '--------------------------------------------------
	' ダウンロード用データ抽出
	'--------------------------------------------------
	'◆ファイル名の取得
	If apstrProcId = "TNF040" Then
	    '--伝票番号の取得
	    If Not afGetDenpyoNumber() Then
	        Exit Function
	    End If
	End If
	apstrFileName = apstrShiteiDenpyoNo & "_" & cfFormatDateTime_YYYYMMDDHHMMSS(apstrDownloadTime) & ".csv"
    apstrFilePath = "c:\TempCab\" & apstrFileName
    
    '◆ヘッダーの取得
    xHeader = " 自社仕入先CD"
    xHeader = xHeader & " ,伝票番号"
    xHeader = xHeader & " ,発注先仕入先CD"
    xHeader = xHeader & " ,発注先仕入先名"
    xHeader = xHeader & " ,発注先営業所CD"
    xHeader = xHeader & " ,発注先営業所名"
    xHeader = xHeader & " ,納品先企業CD"
    xHeader = xHeader & " ,納品先企業名"
    xHeader = xHeader & " ,納品先店舗CD"
    xHeader = xHeader & " ,納品先店舗名"
    xHeader = xHeader & " ,納品先店舗住所"
    xHeader = xHeader & " ,納品先店舗TEL"
    xHeader = xHeader & " ,納品先店舗FAX"
    xHeader = xHeader & " ,発注日"
    xHeader = xHeader & " ,納品日"
    xHeader = xHeader & " ,前回送信納品日"
    xHeader = xHeader & " ,備考1"
    xHeader = xHeader & " ,備考2"
    xHeader = xHeader & " ,備考3"
    xHeader = xHeader & " ,発注情報最終更新日時"
    xHeader = xHeader & " ,行番号"
    xHeader = xHeader & " ,食材CD"
    xHeader = xHeader & " ,食材名称"
    xHeader = xHeader & " ,規格"
    xHeader = xHeader & " ,入数"
    xHeader = xHeader & " ,前回送信発注数_ケース"
    xHeader = xHeader & " ,前回送信発注数_バラ"
    xHeader = xHeader & " ,前回送信発注差異数_ケース"
    xHeader = xHeader & " ,前回送信発注差異数_バラ"
    xHeader = xHeader & " ,発注数_ケース"
    xHeader = xHeader & " ,発注数_バラ"
    
    '◆明細の取得
	Set xParameterList = New ParameterList
	
	If apintDenpyoDivideKubun = P_CON_DENPYO_DIVIDE_KUBUN_DENPYO_DIVIDED Then
    '--*伝票データの場合
	    xSql = afCreateSql_ChokusouData(xParameterList)
	Else
	    xSql = afCreateSql_KuradashiData(xParameterList)
	End If

    
    'コマンドオブジェクト取得
On Error Resume Next

    Set xCommand = cfGetADODBCommand_Param(xSql, xParameterList, "(meisai_ajax_download.asp)", apstrLogName, apblnConst_DebugMode)
    'SQL発行
    Set objRS = xCommand.Execute


	If err <> 0 Then
		apintResultCode = P_CON_BATCH_DOWNLOAD_ERROR
		Call csOutputSqlLog_Param(err.number, err.Description, "(meisai_ajax_download.asp)", xSql, xParameterList, "Error", apstrLogName, True)
		Set xParameterList = Nothing
		Set xCommand = Nothing
		Exit Function
	End If
	
	If objRS.EOF Then
		'データ無し
		apintResultCode = P_CON_BATCH_DOWNLOAD_ERROR
		Call csOutputSqlLog_Param(err.number, err.Description, "(meisai_ajax_download.asp):DATA_NONE", xSql, xParameterList, "Error", apstrLogName, True)
		Set xParameterList = Nothing
		Set xCommand = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
		
	'--------------------------------------------------------
	' CSVファイルの作成
	'--------------------------------------------------------
    
    Call csOutputLogDebug("asCreateDownloadResponse(meisai_ajax_download.asp)", "apstrFileName＝" & apstrFileName & " " _
						& "apstrFilePath＝" & apstrFilePath, apblnConst_DebugMode)
    
    Set objFSO  = CreateObject("Scripting.FileSystemObject")
    Set objTS   = objFSO.CreateTextFile(apstrFilePath)
	
	'ヘッダー出力
	objTS.Write xHeader & vbCrLf
	
	'明細行出力
	xColCount = objRS.Fields.Count
	Do Until objRS.EOF
		objTS.Write afReadLine(xColCount, vbCrLf)
		objRS.MoveNext
	Loop
	
	objRS.Close
	
	Set objFSO = Nothing
	Set objTS = Nothing
	Set xCommand = Nothing
	
	
    
    afMakeCSVFile = True

End Function

Function afReadLine(ByVal vColCount, ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : Sub afReaLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行有り）
'*  備考        : グローバル変数objRSを利用
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xCol
	Dim xBuf
	xBuf = ""
	For xCol = 0 To vColCount - 1
		If xCol > 0 Then
			xBuf = xBuf & ","
		End If
		xBuf = xBuf & objRS(xCol)
	Next
	afReadLine = xBuf & vstrLineEnd
End Function

Function afGetDenpyoNumber()
'************************************************************************
'*  関数名      : Function afGetDenpyoNumber
'*  機能概要    : 伝票番号を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	
	
	afGetDenpyoNumber = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [発注元仕入先買掛伝票番号]"
	xSql = xSql & " FROM [WTN_発注データダウンロード]"
	xSql = xSql & "  WHERE [WTN_発注データダウンロード].[SESSIONID] = ? "
    xSql = xSql & "    AND [WTN_発注データダウンロード].[作成日時]  = ? "
    xSql = xSql & "    AND [WTN_発注データダウンロード].[行番号]    = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngRecordNumber, 6, 0)	    '行番号, varchar(6,0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetDenpyoNumber(meisai_ajax_download.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = P_CON_BATCH_DOWNLOAD_ERROR
	Case SQL_DATA_NONE
	    Call csOutputSqlLog_Param(err.number, err.Description, "afGetDenpyoNumber(meisai_ajax_download.asp):DATA_NONE", xSql, xParameterList, "Error", apstrLogName, True)
	    apintResultCode = P_CON_BATCH_DOWNLOAD_ERROR
	Case Else
	    apstrShiteiDenpyoNo = cfNullToDefault(xTemp," ")
		afGetDenpyoNumber = True    
	End Select
	
	Set xParameterList = Nothing

End Function

Function afDeleteDownloadHistory_DenpyoF()
'************************************************************************
'*  関数名      : Function afDeleteDownloadHistory_DenpyoF
'*  機能概要    : [N_入出荷予定伝票HF(MF)_ダウンロード履歴]のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteDownloadHistory_DenpyoF = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	'[N_入出荷予定伝票HF_ダウンロード履歴]のデータ削除
	xSql = xSql & "DELETE FROM [N_入出荷予定伝票HF_ダウンロード履歴]"
	Select Case apstrProcId
	Case "TNF040"
	    xSql = xSql & " WHERE EXISTS("
	    xSql = xSql & " SELECT *"
        xSql = xSql & " FROM [WTN_発注データダウンロード] WITH(NOLOCK) "
        xSql = xSql & " WHERE [WTN_発注データダウンロード].[SESSIONID]        = ? "
        xSql = xSql & " AND [WTN_発注データダウンロード].[作成日時]           = ? "
        xSql = xSql & " AND [WTN_発注データダウンロード].[行番号]             = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時, varchar(19)
	    Call xParameterList.AddNumeric(aplngRecordNumber, 6, 0)	            '行番号, varchar(6,0)
        xSql = xSql & " AND [WTN_発注データダウンロード].[発注元仕入先CD]               = [N_入出荷予定伝票HF_ダウンロード履歴].[発注元仕入先CD] "
        xSql = xSql & " AND [WTN_発注データダウンロード].[発注元仕入先買掛伝票番号]     = [N_入出荷予定伝票HF_ダウンロード履歴].[発注元仕入先買掛伝票番号] "
        xSql = xSql & " AND [WTN_発注データダウンロード].[伝票作成時納品日]             = [N_入出荷予定伝票HF_ダウンロード履歴].[伝票作成時納品日] "
        xSql = xSql & "  ) "
	Case Else
	    xSql = xSql & " WHERE [N_入出荷予定伝票HF_ダウンロード履歴].[発注元仕入先CD] = ?"
	    xSql = xSql & " AND [N_入出荷予定伝票HF_ダウンロード履歴].[発注元仕入先買掛伝票番号] = ?"
	    xSql = xSql & " AND [N_入出荷予定伝票HF_ダウンロード履歴].[伝票作成時納品日] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
        Call xParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)	            '伝票番号 varchar(18)
        Call xParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)		'伝票作成時納品日, varchar(10)
	End Select
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteDownloadHistory_DenpyoF【N_入出荷予定伝票HF_ダウンロード履歴】(meisai_ajax_download.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	xParameterList.Clear()
	
	'SQL文
	xSql = ""
	'[N_入出荷予定伝票MF_ダウンロード履歴]のデータ削除
	xSql = xSql & "DELETE FROM [N_入出荷予定伝票MF_ダウンロード履歴]"
	Select Case apstrProcId
	Case "TNF040"
	    xSql = xSql & " WHERE EXISTS("
	    xSql = xSql & " SELECT *"
        xSql = xSql & " FROM [WTN_発注データダウンロード] WITH(NOLOCK) "
        xSql = xSql & " WHERE [WTN_発注データダウンロード].[SESSIONID]        = ? "
        xSql = xSql & " AND [WTN_発注データダウンロード].[作成日時]           = ? "
        xSql = xSql & " AND [WTN_発注データダウンロード].[行番号]             = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時, varchar(19)
	    Call xParameterList.AddNumeric(aplngRecordNumber, 6, 0)	    '行番号, varchar(6,0)
        xSql = xSql & " AND [WTN_発注データダウンロード].[発注元仕入先CD]               = [N_入出荷予定伝票MF_ダウンロード履歴].[発注元仕入先CD] "
        xSql = xSql & " AND [WTN_発注データダウンロード].[発注元仕入先買掛伝票番号]     = [N_入出荷予定伝票MF_ダウンロード履歴].[発注元仕入先買掛伝票番号] "
        xSql = xSql & " AND [WTN_発注データダウンロード].[伝票作成時納品日]             = [N_入出荷予定伝票MF_ダウンロード履歴].[伝票作成時納品日] "
        xSql = xSql & "  ) "
    Case Else
	    xSql = xSql & " WHERE [N_入出荷予定伝票MF_ダウンロード履歴].[発注元仕入先CD] = ?"
	    xSql = xSql & " AND [N_入出荷予定伝票MF_ダウンロード履歴].[発注元仕入先買掛伝票番号] = ?"
	    xSql = xSql & " AND [N_入出荷予定伝票MF_ダウンロード履歴].[伝票作成時納品日] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
        Call xParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)	            '伝票番号 varchar(18)
        Call xParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)		'伝票作成時納品日, varchar(10)
	End Select
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteDownloadHistory_DenpyoF【N_入出荷予定伝票MF_ダウンロード履歴】(meisai_ajax_download.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afDeleteDownloadHistory_DenpyoF = True
	
End Function

Function afInsertDownloadHistory_DenpyoHF()
'************************************************************************
'*  関数名      : Function afInsertDownloadHistory_DenpyoHF
'*  機能概要    : [N_入出荷予定伝票HF_ダウンロード履歴]の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
		
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertDownloadHistory_DenpyoHF = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [N_入出荷予定伝票HF_ダウンロード履歴] "
	xSql = xSql & "([発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[伝票作成時納品日]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ")"
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & " [発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[伝票作成時納品日]"
	xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	xSql = xSql & ",? AS [更新日付]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	        'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(apstrDownloadTime, 19)	    '更新日付, varchar(19)
	Select Case apstrProcId
	Case "TNF040"
	    xSql = xSql & " FROM [WTN_発注データダウンロード] WITH(NOLOCK) "
        xSql = xSql & " WHERE [WTN_発注データダウンロード].[SESSIONID]        = ? "
        xSql = xSql & " AND [WTN_発注データダウンロード].[作成日時]           = ? "
        xSql = xSql & " AND [WTN_発注データダウンロード].[行番号]             = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時, varchar(19)
	    Call xParameterList.AddNumeric(aplngRecordNumber, 6, 0)	    '行番号, varchar(6,0)
	Case Else
	    xSql = xSql & " FROM [N_入出荷予定伝票HF] WITH(NOLOCK) "
	    xSql = xSql & " WHERE [N_入出荷予定伝票HF].[発注元仕入先CD] = ?"
	    xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] = ?"
	    xSql = xSql & " AND [N_入出荷予定伝票HF].[伝票作成時納品日] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
        Call xParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)	            '伝票番号 varchar(18)
        Call xParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)		'伝票作成時納品日, varchar(10)
    End Select

	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertDownloadHistory_DenpyoHF(meisai_ajax_download.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertDownloadHistory_DenpyoHF = True
	
End Function

Function afInsertDownloadHistory_DenpyoMF()
'************************************************************************
'*  関数名      : Function afInsertDownloadHistory_DenpyoMF
'*  機能概要    : [N_入出荷予定伝票MF_ダウンロード履歴]の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
		
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertDownloadHistory_DenpyoMF = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [N_入出荷予定伝票MF_ダウンロード履歴] "
	xSql = xSql & "([発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[伝票作成時納品日]"
	xSql = xSql & ",[行番号]"
	xSql = xSql & ",[前回ダウンロード時数量]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ")"
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & " TEMP_ダウンロード対象データ.[発注元仕入先CD]"
	xSql = xSql & ",TEMP_ダウンロード対象データ.[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",TEMP_ダウンロード対象データ.[伝票作成時納品日]"
	xSql = xSql & ",TEMP_ダウンロード対象データ.[行番号]"
	xSql = xSql & ",TEMP_ダウンロード対象データ.[数量] AS [前回ダウンロード時数量]"
	xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	xSql = xSql & ",? AS [更新日付]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	        'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(apstrDownloadTime, 19)	    '更新日付, varchar(19)
	Select Case apstrProcId
	Case "TNF040"
	    xSql = xSql & " FROM ("
	    xSql = xSql & " SELECT"
	    xSql = xSql & " [WTN_発注データダウンロード].[発注元仕入先CD]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[発注元仕入先買掛伝票番号]"
	    xSql = xSql & ",[WTN_発注データダウンロード].[伝票作成時納品日]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[行番号]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[数量]"
	    xSql = xSql & " FROM [WTN_発注データダウンロード] WITH(NOLOCK) "
	    xSql = xSql & " INNER JOIN [N_入出荷予定伝票MF] WITH(NOLOCK) "
	    xSql = xSql & " ON [N_入出荷予定伝票MF].[発注元仕入先CD] = [WTN_発注データダウンロード].[発注元仕入先CD]"
        xSql = xSql & " AND [N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号] = [WTN_発注データダウンロード].[発注元仕入先買掛伝票番号]"
        xSql = xSql & " AND [N_入出荷予定伝票MF].[伝票作成時納品日] = [WTN_発注データダウンロード].[伝票作成時納品日]"
        xSql = xSql & " WHERE [WTN_発注データダウンロード].[SESSIONID]        = ? "
        xSql = xSql & " AND [WTN_発注データダウンロード].[作成日時]           = ? "
        xSql = xSql & " AND [WTN_発注データダウンロード].[行番号]             = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時, varchar(19)
	    Call xParameterList.AddNumeric(aplngRecordNumber, 6, 0)	    '行番号, varchar(6,0)
	    xSql = xSql & " ) AS TEMP_ダウンロード対象データ"
	Case Else
	    xSql = xSql & " FROM [N_入出荷予定伝票MF] AS TEMP_ダウンロード対象データ WITH(NOLOCK)"
	    xSql = xSql & " WHERE TEMP_ダウンロード対象データ.[発注元仕入先CD] = ?"
	    xSql = xSql & " AND TEMP_ダウンロード対象データ.[発注元仕入先買掛伝票番号] = ?"
	    xSql = xSql & " AND TEMP_ダウンロード対象データ.[伝票作成時納品日] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
        Call xParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)	            '伝票番号 varchar(18)
        Call xParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)		'伝票作成時納品日, varchar(10)
	End Select
	

	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertDownloadHistory_DenpyoMF(meisai_ajax_download.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertDownloadHistory_DenpyoMF = True
	
End Function

Function afDeleteDownloadHistory_HacchuF()
'************************************************************************
'*  関数名      : Function afDeleteDownloadHistory_HacchuF
'*  機能概要    :  [N_発注F_ダウンロード履歴]のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteDownloadHistory_HacchuF = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [N_発注F_ダウンロード履歴]"
	xSql = xSql & " WHERE EXISTS("
	xSql = xSql & " SELECT *"
    xSql = xSql & " FROM [WTN_発注データダウンロード] "
    xSql = xSql & " WHERE [WTN_発注データダウンロード].[SESSIONID]        = ? "
    xSql = xSql & " AND [WTN_発注データダウンロード].[作成日時]           = ? "
    xSql = xSql & " AND [WTN_発注データダウンロード].[行番号]             = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngRecordNumber, 6, 0)	    '行番号, varchar(6,0)
    xSql = xSql & " AND [WTN_発注データダウンロード].[発注元仕入先CD]     = [N_発注F_ダウンロード履歴].[発注元仕入先CD] "
    xSql = xSql & " AND [WTN_発注データダウンロード].[発注元営業所CD]     = [N_発注F_ダウンロード履歴].[発注元営業所CD] "
    xSql = xSql & " AND [WTN_発注データダウンロード].[中帳合仕入先CD]     = [N_発注F_ダウンロード履歴].[中帳合仕入先CD] "
    xSql = xSql & " AND [WTN_発注データダウンロード].[中帳合営業所CD]     = [N_発注F_ダウンロード履歴].[中帳合営業所CD] "
    xSql = xSql & " AND [WTN_発注データダウンロード].[納品先企業CD]       = [N_発注F_ダウンロード履歴].[納品先企業CD] "
    xSql = xSql & " AND [WTN_発注データダウンロード].[納品先店舗CD]       = [N_発注F_ダウンロード履歴].[納品先店舗CD] "
    xSql = xSql & " AND [WTN_発注データダウンロード].[発注先仕入先CD]     = [N_発注F_ダウンロード履歴].[発注先仕入先CD] "
    xSql = xSql & " AND [WTN_発注データダウンロード].[発注元受信伝票番号] = [N_発注F_ダウンロード履歴].[発注元受信伝票番号] "
    xSql = xSql & " AND [WTN_発注データダウンロード].[納品日]             = [N_発注F_ダウンロード履歴].[納品日] "
    xSql = xSql & "  ) "
	
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteDownloadHistory_HacchuF(meisai_ajax_download.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteDownloadHistory_HacchuF = True
	
End Function



Function afInsertDownloadHistory_HacchuF()
'************************************************************************
'*  関数名      : Function afInsertDownloadHistory_HacchuF
'*  機能概要    : [N_発注F_ダウンロード履歴]の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
		
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertDownloadHistory_HacchuF = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [N_発注F_ダウンロード履歴] "
	xSql = xSql & "([発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[中帳合仕入先CD]"
	xSql = xSql & ",[中帳合営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ")"
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & " [発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[中帳合仕入先CD]"
	xSql = xSql & ",[中帳合営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	xSql = xSql & ",? AS [更新日付]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	        'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(apstrDownloadTime, 19)	    '更新日付, varchar(19)
	xSql = xSql & " FROM [WTN_発注データダウンロード] "
    xSql = xSql & " WHERE [WTN_発注データダウンロード].[SESSIONID]        = ? "
    xSql = xSql & " AND [WTN_発注データダウンロード].[作成日時]           = ? "
    xSql = xSql & " AND [WTN_発注データダウンロード].[行番号]             = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)	    'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	    '作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngRecordNumber, 6, 0)	    '行番号, varchar(6,0)
	

	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertDownloadHistory_HacchuF(meisai_ajax_download.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertDownloadHistory_HacchuF = True
	
End Function


Function afUpdateWkSearch()
'************************************************************************
'*  関数名      : Function afUpdateWkSearch
'*  機能概要    : 送信後情報をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xSoushinName
	
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWkSearch = False
	
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注データダウンロード] SET"
	xSql = xSql & " [ダウンロード区分] = " & P_CON_DLKUBUN_ALREADY_DOWNLOADED
	xSql = xSql & ",[最終ダウンロード日時] = ? "
	xSql = xSql & ",[CSVファイルパス] = ? "
	Call xParameterList.AddVarchar(apstrDownloadTime, 19)	    '更新日付, varchar(19)	
	Call xParameterList.AddVarchar(apstrFilePath, 100)	            'ファイルパス, varchar(20)
	xSql = xSql & " FROM [WTN_発注データダウンロード] "
		
	xSql = xSql & " WHERE [WTN_発注データダウンロード].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注データダウンロード].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注データダウンロード].[行番号] = ?"
	Call xParameterList.AddNumeric(aplngRecordNumber, 6, 0)	    '行番号, varchar(6,0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWkSearch(meisai_ajax_download.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWkSearch = True
	
End Function

Sub asCreateHtml_MeisaiDownload()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiDownload()
'*  機能概要    : 送信処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
Dim xMessage
    
    Select Case apintResultCode
    Case P_CON_BATCH_DOWNLOAD_ERROR
        xMessage = "ダウンロードに失敗しました。"
    Case Else
        xMessage = MSG_ERR001
    End Select
	
    Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'送信結果メッセージ出力
	Call asCreateHtml_ResultMessage_Layer(xMessage)

%>
<%'ダウンロード用フォーム%>
<form name="frmMeisaiDownload" action="../tnf040/meisai_downloadFile.asp" method="post">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden"  name="hidLogName" value = "<%=apstrLogName %>">
	<input type="hidden"  name="hidCreateDate" value="<% = apstrWorkCreateDate %>">
	<input type="hidden"  name="hidRecordNumber" value="<% = aplngRecordNumber %>" />
	<input type="hidden"  name="hidFilePath" value="<% = apstrFilePath %>" />
	<input type="hidden"  name="hidFileName" value="<% = apstrFileName %>" />
</form>
<input type="hidden" id="hidMeisaiDownloadResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
