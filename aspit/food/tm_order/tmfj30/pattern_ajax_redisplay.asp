<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->              <% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->             <% 'VBScript標準関数ファイル（HTML用機能） %>

<!--#INCLUDE FILE="../tmfj30/const.asp"-->
<!--#INCLUDE FILE="../tmfj30/pattern_html.asp"-->
<!--#INCLUDE FILE="../tmfj30/pattern_vbs.asp"-->
<!--#INCLUDE FILE="../tmfj30/default_html.asp"-->

<%
'************************************************************************
'*  ファイル名  : pattern_ajax_redisplay.asp
'*  機能概要    : パターン設定画面の再表示ajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'************************************************************************
	'■変数宣言
	Dim xintPageHoukou
	Dim xstrMethod
	Dim apstrPattern_SearchFlag
	Dim apintPattern_DetailSearchArray
	Dim apintDefault_ShoriMode
	Dim objBASP
	
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	apstrLogName			= cfRequestToCStr("strLogName")
	apintFcMode				= cfRequestToCInt("intFcMode", G_CON_FC_MODE_NORMAL)
	xintPageHoukou			= cfRequestToCInt("intPageHoukou", 0)
	apintPattern_MaxCount	= cfRequestToCInt("intMaxCount", P_CON_MAX_COUNT_DEFAULT)
	aplngPattern_RcdNumber	= cfRequestToCLng("lngRcdNumber", 0)
	xstrMethod				= cfRequestToCStr("strMethod")
	
	apintPattern_DetailSearchArray = Array(cfRequestToCStr("sSearchFlag"), _
	                                        cfRequestToCInt("sDisNumber", P_CON_MAX_COUNT_DEFAULT), _
	                                        cfRequestToCStr("sCodeStart"), _
	                                        cfRequestToCStr("sCodeStop"), _
	                                        cfRequestToCInt("sCodeKubun", 0), _
	                                        cfRequestToCStrWithBASP("sName", objBASP), _
	                                        cfRequestToCInt("sConf", 0), _
	                                        cfRequestToCStr("strCreateDateTime"))   '作成日時を引継値から取得
    Set objBASP = Nothing
On Error GoTo 0
	
	'--------------------------------------------------
    ' 処理モード設定
    '--------------------------------------------------
    apintDefault_ShoriMode    = 2
	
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
	' メニュー別明細画面表示用データを取得
	'--------------------------------------------------
	apintPattern_SearchResult = afSelectList_Pattern(xintPageHoukou, _
													 apintPattern_MaxCount, _
													 aplngPattern_RcdNumber, _
													 apintPattern_RcdCount, _
													 apstrPattern_ListTbl, _
													 apstrLogName, _ 
													 apintPattern_DetailSearchArray, _
													 1)


	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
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
