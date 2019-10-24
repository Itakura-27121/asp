<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apstrKigyoCodeFrom          = ""
    apstrKigyoCodeTo            = ""
    apstrKigyoCode              = ""
    apintKigyoCodeMethod        = G_CON_SHITEI_METHOD_VALUE
    apintFtpCodeMethod          = G_CON_ALL_METHOD_VALUE
    apstrKigyoName              = ""
    apintDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    
End Sub
    
%>
