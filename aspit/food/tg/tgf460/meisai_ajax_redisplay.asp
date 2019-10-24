<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_group/MenuGroupSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_group/MenuGroupSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bumon/MenuBumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bumon/MenuBumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bunrui/MenuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bunrui/MenuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf460/const.asp"-->
<!--#INCLUDE FILE="../tgf460/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf460/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tgf460/meisai_html.asp"-->
<!--#INCLUDE FILE="../tgf460/meisai_js.asp"-->
<!--#INCLUDE FILE="../tgf460/daichubunrui/DaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../tgf460/daichubunrui/DaiChuBunruiSelect_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_redisplay.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.10.22 新規作成 by 末永
'************************************************************************
	Dim apRequestDataMap
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	apintFcMode = Cint(Right(SESSION("PROCID"),1))
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Or apintFcMode = G_CON_FC_MODE_SVR Then
		'企業セレクトを使用
		Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
	End If	
	'地区セレクトボックスを利用
	Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnConst_DebugMode)
	Call csIncludeChikuSelectHeader_Param("idMotoChikuSelector", apblnConst_DebugMode)
	Call csIncludeChikuSelectHeader_Param("idSakiChikuSelector", apblnConst_DebugMode)
	
	
	'業態セレクトボックスを利用
	Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)
	Call csIncludeGyotaiSelectHeader_Param("idMotoGyotaiSelector", apblnConst_DebugMode)
	Call csIncludeGyotaiSelectHeader_Param("idSakiGyotaiSelector", apblnConst_DebugMode)		
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	Call csIncludeTenpoSelectHeader_Param("idMotoTenpoSelector", apblnConst_DebugMode)
	Call csIncludeTenpoSelectHeader_Param("idSakiTenpoSelector", apblnConst_DebugMode)
	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)
	Call csIncludeBumonSelectHeader_Param("idMotoBumonSelector", apblnConst_DebugMode)
	Call csIncludeBumonSelectHeader_Param("idSakiBumonSelector", apblnConst_DebugMode)		
	'科目セレクトボックスを利用
	Call csIncludeKamokuSelectHeader_Param("idKamokuSelector", apblnConst_DebugMode)
	Call csIncludeKamokuSelectHeader_Param("idMotoKamokuSelector", apblnConst_DebugMode)
	Call csIncludeKamokuSelectHeader_Param("idSakiKamokuSelector", apblnConst_DebugMode)		
	'メニューセレクトボックスを利用
	Call csIncludeMenuGroupSelectHeader_Param("idMenuGroupSelector", apblnConst_DebugMode)	
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)		
	'メニュー部門セレクトボックスを利用
	Call csIncludeMenuBumonSelectHeader_Param("idMenuBumonSelector", apblnConst_DebugMode)
	'メニュー分類セレクトボックスを利用
	Call csIncludeMenuBunruiSelectHeader_Param("idMenuBunrui1Selector", 1, apblnConst_DebugMode)
	Call csIncludeMenuBunruiSelectHeader_Param("idMenuBunrui2Selector", 2, apblnConst_DebugMode)

	'食材分類セレクトボックスを利用
	Call asIncludeDaiChuBunruiSelectHeader()		
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apintDataType = apRequestDataMap.GetInt("intPatternType", 0)
	apintPatternCd = apRequestDataMap.GetInt("intPatternCd", 0)
	apintPatternCd_Idx = apRequestDataMap.GetInt("intPatternCd_Idx", 0)
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If

	'在庫基本マスタ存在チェック
	If Not afIsExistZaikoList(aplngLogonKigyoCd) Then
	    apintDefault_ErrCd = 6
	End If	
		
	Erase apSearchConfigListTbl
	apSearchConfigListFlg = 0
	'ダウンロードパターン取得
	If Not afGetDLPatternList(aparrDownloadPatternTbl,aparrDownloadPatternCnt, 1) Then
	    apstrMessage = MSG_ERR001
	    Call asMake_MessageHtml(apstrMessage)
	    
	Else
		If aparrDownloadPatternCnt <> 0 Then
			'検索条件リストの取得
			If Not(afGetSearchConfigList(apSearchConfigListTbl,apSearchConfigListFlg)) Then
				apintDefault_ErrCd = 99
			End If
		End If	
		If apSearchConfigListFlg = 0 Then
			apintDefault_ErrCd = 99
		Else
			Call asCreateChushutsuConfigHtml(P_CON_DISPLAY_PERIOD_ON)
		End IF
	End If
	

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
 %>
 
 