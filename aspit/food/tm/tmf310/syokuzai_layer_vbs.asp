<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"

'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->
<!--#INCLUDE FILE="../tmf310/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf310/syokuzai_pop_html.asp"-->
<!--#INCLUDE FILE="../tmf310/syokuzai_pop_js.asp"-->
<%
	
	Dim apintDefault_ShoriMode		'食材検索処理モード
	Dim apintHyojiKbn				'0:食材指定変更 1:ﾚｼﾋﾟ食材指定 2:初期検索食材指定
	Dim apintNewOldKbn
	Dim apintFirstSecondKbn
	Dim apintWindowKbn				'ウィンドウ区分(0:ポップアップ 1:レイヤ)
	Dim apMenuSiyoFlg
	Dim apintZeiHyojiKbn            '税表示区分
	
	call asInitialize_SyokuzaiSearchDefault
	
Sub asInitialize_SyokuzaiSearchDefault()
'************************************************************************
'*  関数名      : Sub asInitialize_SyokuzaiSearchDefault()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------	
	call asSyokuzaiSearchRequestSet
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'初期表示
		Call asInitialize_SyokuzaiSearchMeisai()
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = 99
	End If
	
	
	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------

	'初期表示
	If apintDefault_ErrCd = 0 Then
		Call asCreateSyokuzaiSearchHtml_Default()
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<%
	End If
	
	
	
End Sub

Sub asInitialize_SyokuzaiSearchMeisai()
'************************************************************************
'*  関数名      : Function asInitialize_SyokuzaiSearchMeisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************

	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param(0, aplngKigyoCd, apstrLogonId, 0, apstrKiten, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If	
	
End Sub

Sub asSyokuzaiSearchRequestSet
'************************************************************************
'*	ファイル名	: Sub asSyokuzaiSearchRequestSet
'*	版数		: 001
'*	機能概要	: リクエスト値のセット
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
	
	aplngKigyoCd				= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogName 				= cfRequestToCStr("hidLogName")
	apstrLogonId				= Trim(Session("LogonId"))
	apintPhase 					= cfRequestToCInt("hidPhase",0)
	apintDefault_ShoriMode    	= P_CON_SYOKUZAI_POP_MODE_KENSAKU
	apintHyojiKbn 				= cfRequestToCInt("hidHyojiKbn",0)
	apStrTaisyoBi 				= cfRequestToCStr("hidTaisyobi")
	apintHyojiKensu 			= Cint(Request("selKensu"))	
	aplngGyotaiCd 				= cfRequestToCStr("hidSelGyotaiCd_SyokuzaiChange")
	aplngTenpoCd  				= cfRequestToCStr("hidSelTenpoCd_SyokuzaiChange")
	apMenuSiyoFlg 				= cfRequestToCInt("hidMenuSiyoFlg_SyokuzaiChange",0)
	apintWindowKbn 				= 1
	apintZeiHyojiKbn            = cfRequestToCInt("hidZeiHyojiKbn", 0)
	
	if apStrTaisyoBi = "" then
		apStrTaisyoBi = cfRequestToCStr("hidTaisyobi_SyokuzaiChange")
	end if
	
end sub

%>