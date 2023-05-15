<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj50/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_registConfigLayer.asp
'*  機能概要    : メール受信設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************
    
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
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrMailAddress			= apRequestDataMap.GetStr("strMailAddress_Config")
	apstrJushinConfigName		= apRequestDataMap.GetStr("strJushinConfigName_Config")
	aplngMailAddressID			= apRequestDataMap.GetLng("lngMailAddressID_Config",0)
	aplngShiiresakiCd			= apRequestDataMap.GetLng("lngShiiresakiCd_Config", 0)
	apstrShiiresakiName			= apRequestDataMap.GetStr("strShiiresakiName_Config")
	apintEigyoshoCd				= apRequestDataMap.GetInt("intEigyoshoCd_Config",0)
	apstrEigyoshoName			= apRequestDataMap.GetStr("strEigyoshoName_Config")
	aplngKigyoCd				= apRequestDataMap.GetLng("lngKigyoCd_Config",0)
	apstrKigyoName				= apRequestDataMap.GetStr("strKigyoName_Config")
	apintTenpoCd				= apRequestDataMap.GetInt("intTenpoCd_Config",0)
	apstrTenpoName				= apRequestDataMap.GetStr("strTenpoName_Config")
	apintShokuzaiMeisaiDispKbn	= apRequestDataMap.GetInt("intShokuzaiMeisaiDispKbn_Config",0)
	apintJuchuMeisaiDispKbn		= apRequestDataMap.GetInt("intJuchuMeisaiDispKbn_Config",0)
	apintSendingKbn				= apRequestDataMap.GetInt("intSendingKbn_Config",0)
	apstrSendingTime			= Trim(apRequestDataMap.GetStr("strSendingTime_Config"))
	

	apstrSendingTimeKbnCSV		= apRequestDataMap.GetStr("strSendingTimeKbn_Config")
	apstrWorkCreateDate			= cfFormatDateYMD(Now)
	apintMailAddressUpdateKbn	= apRequestDataMap.GetInt("intInsertMode",0)
	apintGyomuNaiyo				= apRequestDataMap.GetInt("intGyomuNaiyo",0)
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    apintTenpogotoTankaUseKbn	= Trim(apRequestDataMap.GetStr("intTenpogotoTankaUseKbn_Config"))
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_registLayer()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON_registLayer()
    Set apRequestDataMap = Nothing
    
Sub asMain_registLayer()
'************************************************************************
'*  関数名      : Sub asMain_registLayer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    
    '--------------------------------------------------------
    ' データ取得処理が何かあれば
    '--------------------------------------------------------
    'とりあえずエラー判定入れておく
    If apRequestDataMap.GetBool("blnIsError") Then
        apintResultCode = G_CON_RESULT_CODE_NG
    End If
    
End Sub

Sub asCreateJSON_registLayer()
'************************************************************************
'*  関数名      : Sub asCreateJSON_registLayer()
'*  機能概要    : メール受信設定レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"			: <% cwStr(apintResultCode) %>
,"strMailAddress"			: "<% cwStr(apstrMailAddress) %>"
,"strJushinConfigName"		: "<% cwStr(apstrJushinConfigName) %>"
,"lngMailAddressID"			: "<% cwStr(aplngMailAddressID) %>"
,"lngShiiresakiCd"			: "<% cwStr(aplngShiiresakiCd) %>"
,"strShiiresakiName"		: "<% cwStr(apstrShiiresakiName) %>"
,"intEigyoshoCd"			: "<% cwStr(apintEigyoshoCd) %>"
,"strEigyoshoName"			: "<% cwStr(cfIIf(apintEigyoshoCd=9999,"全営業所",apstrEigyoshoName)) %>"
,"lngKigyoCd"				: "<% cwStr(aplngKigyoCd) %>"
,"strKigyoName"				: "<% cwStr(cfIIf(aplngKigyoCd=0,"全企業",apstrKigyoName)) %>"
,"intTenpoCd"				: "<% cwStr(apintTenpoCd) %>"
,"strTenpoName"				: "<% cwStr(apstrTenpoName) %>"
,"intShokuzaiMeisaiDispKbn"	: "<% cwStr(apintShokuzaiMeisaiDispKbn) %>"
,"intJuchuMeisaiDispKbn"	: "<% cwStr(apintJuchuMeisaiDispKbn) %>"
,"intSendingKbn"			: "<% cwStr(apintSendingKbn) %>"
,"strSendingTime"			: "<% cwStr(apstrSendingTime) %>"
,"strSelectCdName"			: "<% cwStr(cfIIf(apintTenpoCd=0,"営業所","店舗")) %>"
,"intGyomuNaiyo"			: "<% cwStr(apintGyomuNaiyo) %>"
,"strSendingTimeKbnCSV"		: "<% cwStr(apstrSendingTimeKbnCSV) %>"
}
<%
End Sub
%>
