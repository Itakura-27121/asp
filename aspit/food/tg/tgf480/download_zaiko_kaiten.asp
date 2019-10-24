<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <% 'マルチデバイス対応 %>

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf480/const.asp"-->
<!--#INCLUDE FILE="../tgf480/default_dim.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_zaiko_kaiten_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/default_html.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/default_js.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : download_zaiko_kaiten.asp
'*  機能概要    : 「在庫回転期間」ダウンロード処理時のsubmit処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("hidDown_strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("hidDown_strWorkCreateDate", cfSetDatetime())
    aplngSelKigyoCd				= apRequestDataMap.GetLng("hidDown_intKijunKigyo",0)
    apintKijunTenpo				= apRequestDataMap.GetInt("hidDown_intKijunTenpo",0)
    apintKijunBumon				= apRequestDataMap.GetInt("hidDown_intKijunBumon",0)
    apstrShiteiKikan            = apRequestDataMap.GetStr("hidDown_strTargetDate")
    apdateKijun					= apRequestDataMap.GetStr("hidDown_dateKijun")
	
    '--------------------------------------------------------
    ' 初期値設定
    '--------------------------------------------------------
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------------
	' CSV表示データ取得
	'--------------------------------------------------------
	If Not afGetDownloadData() Then
        asCreateHtml_Default()
        Response.End
	End If
 
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		'--------------------------------------------------------
		' HTTPレスポンスの生成
		'--------------------------------------------------------
		Call asCreateHTTPResponse()
    End If

    Response.End

Function afGetDownloadData()
'************************************************************************
'*  関数名      : Function afGetDownloadData
'*  機能概要    : CSV表示データ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'************************************************************************
    afGetDownloadData = False
    
    '--------------------------------------------------------
	' 表示対象データの店舗部門情報を取得
	'--------------------------------------------------------
	If Not afGetWorkTenpoBumonInfo() Then
		Exit Function
	End If
	
    '--------------------------------------------------
	' ダウンロード用データ抽出
	'--------------------------------------------------
    If Not afGetDownloadMeisai() Then
		Exit Function
    End If
    
    afGetDownloadData = True
End Function

Function afGetDownloadMeisai()
'************************************************************************
'*  関数名      : Function afGetDownloadMeisai
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
    Dim xIdx
    
    afGetDownloadMeisai = False
    
    Set xParameterList = New ParameterList

    'SQL文(明細取得)
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "       '[' + 食材.[企業食材CD] + ']' "
	xSql = xSql & "      ,食材.[企業食材名称] "
	xSql = xSql & "      ,食材.[単位] "
	xSql = xSql & "      ,CASE WHEN 実績.[棚卸数] IS NOT NULL "
	xSql = xSql & "            THEN 実績.[棚卸数] "
	xSql = xSql & "            WHEN 実績.[指定期間終了時理論在庫数] IS NOT NULL "
	xSql = xSql & "            THEN 実績.[指定期間終了時理論在庫数] "
	xSql = xSql & "            ELSE NULL END AS 理論在庫数 "
	xSql = xSql & "      ,CASE WHEN 実績.[在庫回転期間] >0"
	xSql = xSql & "            THEN ROUND(実績.[在庫回転期間],1) "
	xSql = xSql & "            ELSE NULL END AS 在庫回転期間"
	xSql = xSql & "		 ,店舗部門.[店舗CD]"
	xSql = xSql & "		 ,店舗部門.[部門CD]"
    xSql = xSql & "      ,食材.[企業CD] "
    xSql = xSql & "      ,M_企業.[企業略称] "
	xSql = xSql & "  FROM [WTG_在庫照会_食材] AS 食材 WITH (NOLOCK)"
	xSql = xSql & "  LEFT JOIN [WTG_在庫照会_店舗部門] AS 店舗部門 WITH (NOLOCK)"
	xSql = xSql & "    ON 店舗部門.[SESSIONID] = 食材.[SESSIONID] "
	xSql = xSql & "   AND 店舗部門.[作成日時] = 食材.[作成日時] "
	xSql = xSql & "   AND 店舗部門.[サーバー名] = 食材.[サーバー名] "
	xSql = xSql & "   AND 店舗部門.[企業CD] = 食材.[企業CD] "
	xSql = xSql & "  LEFT JOIN [WTG_在庫照会_実績] AS 実績 WITH (NOLOCK)"
	xSql = xSql & "    ON 実績.[SESSIONID] = 食材.[SESSIONID] "
	xSql = xSql & "   AND 実績.[作成日時] = 食材.[作成日時] "
	xSql = xSql & "   AND 実績.[サーバー名] = 食材.[サーバー名] "
	xSql = xSql & "   AND 実績.[企業CD] = 食材.[企業CD] "
	xSql = xSql & "   AND 実績.[企業食材CD] = 食材.[企業食材CD] "
  	xSql = xSql & "   AND 実績.[店舗CD] = 店舗部門.[店舗CD] "
	xSql = xSql & "   AND 実績.[部門CD] = 店舗部門.[部門CD] "  
	xSql = xSql & " LEFT JOIN [M_企業] "
	xSql = xSql & "   ON  食材.[企業CD] = M_企業.[企業CD] "
	xSql = xSql & " WHERE 食材.[SESSIONID] = ? "
	xSql = xSql & "   AND 食材.[作成日時] = ? "
	xSql = xSql & "   AND 食材.[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)	
	Call xParameterList.AddVarchar(cfGetServerName(), 19)           'サーバー名, varchar(20)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngRecordCnt, aparrResultTbl, "afGetDownloadMeisai(kensaku_zaiko_kaitenLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetDownloadMeisai = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select	

    Set xParameterList = Nothing
    
    
End Function

Sub asCreateHTTPResponse()
 '************************************************************************
'*  関数名      : Sub asCreateHTTPResponse()
'*  機能概要    : HTTPレスポンスの生成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'************************************************************************
    Const IDX_SHOKUZAI_CODE			= 0 '食材CD
    Const IDX_SHOKUZAI_NAME			= 1 '食材名称
	Const IDX_TANNI					= 2 '単位
	Const IDX_RIRON_ZAIKO_COUNT		= 3 '理論在庫数or理論在庫金額
	Const IDX_ZAIKO_KAITEN_KIKAN	= 4 '在庫回転期間
	Const IDX_TENPO_CODE			= 5 '店舗CD
	Const IDX_BUMON_CODE			= 6 '部門CD
	Const IDX_KIGYO_CODE			= 7 '企業CD
	Const IDX_KIGYO_NAME			= 8 '企業略称

	Dim xstrHeader  'ヘッダー項目
	Dim xstrCsv  '明細項目
    Dim xIdx_c '列
    Dim xIdx_r '行
    Dim xIdx
    Dim xkeepKigyoSyokuzaiCD
    
    xkeepKigyoSyokuzaiCD = "0"

    Response.Clear()
 	Response.AddHeader "Content-Disposition","filename= 在庫回転期間.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
 
	'--------------------------------------------------
	'ヘッダー出力
	'--------------------------------------------------
	xstrHeader = ""
	xstrHeader = xstrHeader & "企業CD"
	xstrHeader = xstrHeader & ",企業名"
	xstrHeader = xstrHeader & ",基準日"
	xstrHeader = xstrHeader & ",指定期間"
    xstrHeader = xstrHeader & ",企業食材CD"
    xstrHeader = xstrHeader & ",企業食材名"
	xstrHeader = xstrHeader & ",単位"
    For xIdx = 0 To Ubound(aparrTenpoBumonTbl,2)
        If xIdx = 0 And apintKijunTenpo <> 0 Then
            xstrHeader = xstrHeader & ",在庫数_【基準】" & aparrTenpoBumonTbl(2,xIdx) & "(" & aparrTenpoBumonTbl(3,xIdx) & ")"
	        xstrHeader = xstrHeader & ",在庫回転期間_【基準】" & aparrTenpoBumonTbl(2,xIdx) & "("  & aparrTenpoBumonTbl(3,xIdx) & ")"
        Else
            xstrHeader = xstrHeader & ",在庫数_" & aparrTenpoBumonTbl(2,xIdx) & "(" & aparrTenpoBumonTbl(3,xIdx) & ")"
            xstrHeader = xstrHeader & ",在庫回転期間_" & aparrTenpoBumonTbl(2,xIdx) & "("  & aparrTenpoBumonTbl(3,xIdx) & ")"
        End If
	Next
	
    Response.Write xstrHeader & vbCrLf
	
	'--------------------------------------------------
	'明細行出力
	'--------------------------------------------------
	For xIdx_c = 0 To Ubound(aparrResultTbl,2)
	        xstrCsv = xstrCsv & aparrResultTbl(IDX_KIGYO_CODE,xIdx_c)
	        xstrCsv = xstrCsv & "," & aparrResultTbl(IDX_KIGYO_NAME,xIdx_c)
	        xstrCsv = xstrCsv & "," & apdateKijun
	        xstrCsv = xstrCsv & "," & apstrShiteiKikan
	        xstrCsv = xstrCsv & "," & aparrResultTbl(IDX_SHOKUZAI_CODE,xIdx_c)
	        xstrCsv = xstrCsv & "," & aparrResultTbl(IDX_SHOKUZAI_NAME,xIdx_c)
	        xstrCsv = xstrCsv & "," & aparrResultTbl(IDX_TANNI,xIdx_c)
            If xkeepKigyoSyokuzaiCD <> aparrResultTbl(IDX_SHOKUZAI_CODE,xIdx_c) Then
                xkeepKigyoSyokuzaiCD = aparrResultTbl(IDX_SHOKUZAI_CODE,xIdx_c)
	            For xIdx_r = xIdx_c To Ubound(aparrResultTbl,2)
	                 If xkeepKigyoSyokuzaiCD = aparrResultTbl(IDX_SHOKUZAI_CODE,xIdx_r) Then
                        xstrCsv = xstrCsv & "," & aparrResultTbl(IDX_RIRON_ZAIKO_COUNT,xIdx_r)
                        xstrCsv = xstrCsv & "," & aparrResultTbl(IDX_ZAIKO_KAITEN_KIKAN,xIdx_r)
                     Else
                         Exit For
                     End If
                Next
	        End If
	     If xIdx_r = Ubound(aparrResultTbl,2) Then
	         xIdx_c = xIdx_r
	     Else
	         xIdx_c = xIdx_r - 1
	     End If
         xstrCsv = xstrCsv & vbCrLf
	     Response.Write xstrCsv
	     Response.flush
         xstrCsv=""
   Next
	
End Sub
%>