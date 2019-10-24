<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->              <% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->             <% 'VBScript標準関数ファイル（HTML用機能） %>

<!--#INCLUDE FILE="../tmfj30/const.asp"-->
<!--#INCLUDE FILE="../tmfj30/default_html.asp"-->
<!--#INCLUDE FILE="../tmfj30/pattern_html.asp"-->
<!--#INCLUDE FILE="../tmfj30/pattern_vbs.asp"-->
<%
	
	'■変数宣言
	
	Dim apstrPattern_SearchFlag
	Dim apintPattern_DetailSearchArray
	Dim apintDefault_ShoriMode
	Dim objBASP
	
	'--------------------------------------------------
	'【tmfj30】呼ばれ方によって処理を変更
	'--------------------------------------------------
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")

    apintPattern_DetailSearchArray = Array(cfRequestToCStr("sSearchFlag"), _
                                            cfRequestToCInt("sDisNumber", 0), _
                                            cfRequestToCStr("sCodeStart"), _
                                            cfRequestToCStr("sCodeStop"), _
                                            cfRequestToCInt("sCodeKubun", 0), _
                                            cfRequestToCStrWithBASP("sName", objBASP), _
                                            cfRequestToCInt("sConf", 0), _
                                            CStr(Now()))    '作成日時をシステム日付から取得

                                            
    apstrLogName = cfRequestToCStr("strLogName")
    Set objBASP = Nothing
On Error GoTo 0
    '--------------------------------------------------
    '【tmfj30】前画面からの引継値を取得
    '--------------------------------------------------
    apintPattern_MaxCount	= apintPattern_DetailSearchArray(1) '表示件数
    aplngPattern_RcdNumber	= cfRequestToCLng("lngRcdNumber", 0)
	
	'--------------------------------------------------
    ' 処理モード設定
    '--------------------------------------------------
    apintDefault_ShoriMode    = 2
	
    '--------------------------------------------------
    ' 【tmfj30】パターン設定画面表示用データを取得
    '--------------------------------------------------
    
    'セッションチェック
    If Not cfSessionCheck_t() Then
	    Response.Write("err")
	    Response.End
    End If

	If cfConnectDatabase = False Then
	    'DB接続エラー
	    Response.Write("err")
	    Response.End
    End If

    'データ取得
    apintPattern_SearchResult = afSelectList_Pattern(cfRequestToCInt("intPageHoukou", 0), _
									 apintPattern_MaxCount, _
									 aplngPattern_RcdNumber, _
									 apintPattern_RcdCount, _
									 apstrPattern_ListTbl, _
									 apstrLogName, _ 
									 apintPattern_DetailSearchArray, _
									 0)
    
    'DB接続解除
    Call cfCloseDatabase
    
	Response.Clear()
    Select Case apintPattern_SearchResult
    Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
	    Response.Write("err")

    Case P_CON_MEISAI_KENSAKU_NONE    	'検索結果無し
	    Response.Write("data_none")

    Case Else                           '検索成功
        Call asCreateHtml_Pattern_Meisai()
    
    End Select    
%>