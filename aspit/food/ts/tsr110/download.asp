<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tsr110/include_ajax.asp"-->


<!--▼エラー表示用-->



<% '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    apstrPdfType        = apRequestDataMap.GetStr("strPdfType")
    apstrPdfName        = ""
    
    aplngFcMode                 = apRequestDataMap.GetLng("idSelect_Common_Mode", 0)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    
    If apstrSourceId = "" Then
        apdateShiireDateFrom    = apRequestDataMap.GetStr("dateShiireDateFrom_Y") & "/" & apRequestDataMap.GetStr("dateShiireDateFrom_M")
        apdateShiireDateTo      = apRequestDataMap.GetStr("dateShiireDateTo_Y") & "/" & apRequestDataMap.GetStr("dateShiireDateTo_M")
        aplngMonthCnt           = DateDiff("m",apdateShiireDateFrom,apdateShiireDateTo) + 1
    Else
        apdateShiireDateFrom    = apRequestDataMap.GetStr("hiddateShiireDateFrom")
        apdateShiireDateTo      = apRequestDataMap.GetStr("hiddateShiireDateTo")
        aplngMonthCnt           = apRequestDataMap.GetLng("hidLngMonthCnt", 0)
    End If
    aplngSyutsuryokuTanni       = apRequestDataMap.GetLng("lngSyutsuryokuTanni",P_CON_SYUTSURYOKU_CHIKUBETSU)
    aplngMeisaiTanni            = apRequestDataMap.GetLng("hidMeisaiTanni",apRequestDataMap.GetLng("lngMeisaiTanni",P_CON_MEISAI_TENPO))
    aplngChikuKei               = apRequestDataMap.GetLng("lngChikuKei",P_CON_CHIKUKEI_ARI)
    aplngSouGoukei              = apRequestDataMap.GetLng("lngSouGoukei",P_CON_SOUGOUKEI_ARI)
    apblnJisseki_Kingaku        = (apRequestDataMap.GetLng("hidblnJisseki_Kingaku",apRequestDataMap.GetLng("blnIsCheck_JissekiSyubetsuKingaku",1))=1)
    apblnJisseki_Suryo          = (apRequestDataMap.GetLng("hidblnJisseki_Suryo",apRequestDataMap.GetLng("blnIsCheck_JissekiSyubetsuSuryo",1))=1)
    apblnJisseki_HeikinTanka    = (apRequestDataMap.GetLng("hidblnJisseki_HeikinTanka",apRequestDataMap.GetLng("blnIsCheck_JissekiSyubetsuHeikinTanka",1))=1)
    aplngKigyoCode              = apRequestDataMap.GetLng("lngKigyo", 0)
    apstrKigyoName              = apRequestDataMap.GetStr("strKigyoName")
    aplngShiiresakiCode         = apRequestDataMap.GetLng("lngShiiresaki", 0)
    apstrShiiresakiName         = cfNulltodefault(apRequestDataMap.GetStr("hidShiiresakiName"),apRequestDataMap.GetStr("strShiiresakiName"))
    apstrTenpoCodeCsv           = cfNulltodefault(apRequestDataMap.GetStr("arrMultiTenpo"),aplngLogonTenpoCd)
    apstrDaiBunruiCodeCsv       = cfNulltodefault(apRequestDataMap.GetStr("hidMultiDaiBunrui"),apRequestDataMap.GetStr("arrMultiDaiBunrui"))
    apstrDaiBunruiNameCsv       = cfNulltodefault(apRequestDataMap.GetStr("hidMultiDaiBunruiName"),apRequestDataMap.GetStr("arrMultiDaiBunruiName"))
    apstrShokuzaiCodeFrom       = apRequestDataMap.GetStr("strShokuzaiCodeFrom")
    apstrShokuzaiCodeTo         = apRequestDataMap.GetStr("strShokuzaiCodeTo")
    apstrShokuzaiCode           = apRequestDataMap.GetStr("strShokuzaiCode")
    aplngShokuzaiCodeMethod     = apRequestDataMap.GetLng("lngShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShokuzaiName           = apRequestDataMap.GetStr("strShokuzaiName")
    aplngKouseihi               = apRequestDataMap.GetLng("hidlngKouseihi", apRequestDataMap.GetLng("lngKouseihi", P_CON_KOUSEIHI_TENPO_TANNI))
    aplngHyojijun               = apRequestDataMap.GetLng("hidHyojijun", apRequestDataMap.GetLng("lngHyojijun",P_CON_HYOJIJUN_SHOKUZAI_CODE))
    apblnHyojiTanka_Honbu        = apRequestDataMap.GetLng("hidblnHyojiTanka_Honbu",apRequestDataMap.GetLng("blnIsCheck_HyojiTankaHonbu",1))
    apblnHyojiTanka_Tenpo        = apRequestDataMap.GetLng("hidblnHyojiTanka_Tenpo",apRequestDataMap.GetLng("blnIsCheck_HyojiTankaTenpo",1))
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("hidCurrentPage", 1)
    apstrMeisaiSelect_TenpoKeyCode = cfNulltodefault(apRequestDataMap.GetStr("strTenpoCd_Meisai"),"")
    apstrMeisaiSelect_BumonCode    = cfNulltodefault(apRequestDataMap.GetStr("strBumonCd_Meisai"),"")

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    
    '--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Call asInitialize_Default(P_CON_ERR_CODE_ERROR_ELSE)
		Response.End
	End If

	'--------------------------------------------------
	' ダウンロード処理
	'--------------------------------------------------
	'ダウンロードできるかの確認
    Dim xStrCsv
    Dim xHeader
    Dim xIdx

    'ﾍｯﾀﾞｰに情報入力'
'    xHeader = "企業CD,企業名,期間,地区CD,地区名,店舗CD,店舗名,食材CD,現在単価,単位,食材名称(規格),実績種別"
'    For xIdx = 0 to aplngMonthCnt - 1
'        xHeader = xHeader & ",1"
'    Next

    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 	Response.AddHeader "Content-Disposition","filename=" & "test" & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'ﾍｯﾀﾞｰ出力
    xstrCsv = xHeader & VbNewLine
    Response.Write xstrCsv 
	Response.flush
        
    Response.End


%>