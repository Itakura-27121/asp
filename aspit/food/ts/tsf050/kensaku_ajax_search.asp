<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_tenposhokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf050/const.asp"-->

<%
'************************************************************************
'*  ファイル名  : kensaku_ajax_search.asp
'*  機能概要    : 企業食材選択画面の明細再表示ajax処理
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*  		    : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'************************************************************************
	'■変数宣言
	Dim objBASP
	Dim aplngSentakuKigyoCd				'選択企業CD
	Dim apintPageKensu					'(ﾚｲﾔｰ)表示件数
	Dim aplngDaibunruiCD				'(ﾚｲﾔｰ)大分類CD
	Dim aplngChubunruiCD				'(ﾚｲﾔｰ)中分類CD
	Dim apstrShokuzaiCdF				'(ﾚｲﾔｰ)食材ｺｰﾄﾞFrom
	Dim apstrShokuzaiCdT				'(ﾚｲﾔｰ)食材ｺｰﾄﾞTo
	Dim apintRdoShokuzai				'(ﾚｲﾔ-)食材ｺｰﾄﾞ(0:値指定, 1:複数指定, 2:前方一致, 3:範囲指定)
	Dim apstrSyokuzaiNm					'(ﾚｲﾔｰ)食材名称
	Dim apstrKikaku						'(ﾚｲﾔｰ)規格
	Dim apintToriatukaiSyokuzai			'(ﾚｲﾔｰ)取扱食材(0:取扱中, 1:全て, 2:取扱終了)
	Dim apintOrderBookTouroku			'(ﾚｲﾔｰ)ｵｰﾀﾞｰﾌﾞｯｸ登録状況(0:登録. 1:登録済)
	Dim apstrHedderShiirebi				'(ﾍｯﾀﾞｰ)仕入日
	Dim apintHedderTenpo				'(ﾍｯﾀﾞｰ)店舗Index
	Dim apintHedderTenpoCD				'(ﾍｯﾀﾞｰ)店舗CD
	Dim aplngHedderShiiresakiCD			'(ﾍｯﾀﾞｰ)仕入先CD
	Dim apintResult						'SQL実行結果
	Dim apSyokuzaiSearchList()			'明細表示データ
	Dim apintRcdCount					'検索結果全レコード数	
	Dim apintPageHoukou					'初回(=0)、次ページ処理(=1)、前ページ処理(=2)
	Dim apintMaxCount					'1ページ最大表示件数
	Dim aplngRcdNumber					'レコード位置
	Dim apstrKitenDay
	Dim apintFCKbn

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If
	
	Set objBASP = Server.CreateObject("BASP21")
	'POSTされた値を取得
	apstrLogName				= cfRequestToCStr("strLogName")
	aplngDaibunruiCD			= cfRequestToCLng("lngDaibunruiCD", 0)
	aplngChubunruiCD			= cfRequestToCLng("lngChubunruiCD", 0)
	apintRdoShokuzai     		= cfRequestToCLng("intrdoShokuzai",0)
	apstrShokuzaiCdF			= cfRequestToCStr("strShokuzaiCdF")
	apstrShokuzaiCdT			= cfRequestToCStr("strShokuzaiCdT")
	apstrSyokuzaiNm				= cfRequestToCStrWithBASP("strSyokuzaiNm", objBASP)
	apstrKikaku					= cfRequestToCStrWithBASP("strKikaku", objBASP)
	apintToriatukaiSyokuzai		= cfRequestToCLng("intToriatukaiSyokuzai",0)
	apintOrderBookTouroku		= cfRequestToCLng("intOrderBookTouroku",0)
	apstrHedderShiirebi			= cfRequestToCStr("strHedderShiirebi")
	apintHedderTenpo			= cfRequestToCLng("intHedderTenpo",0)
	aplngHedderShiiresakiCD		= cfRequestToCLng("lngHedderShiiresakiCD",0)
	apintPageHoukou        		= cfRequestToCLng("intPageHoukou", 0)
	apintMaxCount 				= cfRequestToCLng("OnePageKensu",0)
	aplngRcdNumber				= cfRequestToCLng("lngRcdNumber", 0)
	apstrKitenDay    			= cfRequestToCStr("strKitenDay")
	apintFcMode					= cfRequestToCLng("intFcMode", 0)
	aplngSentakuKigyoCd   		= cfRequestToCLng("lngSentakuKigyoCD",0)	'選択された企業CD
	apintFCKbn 					= cfRequestToCLng("intFCKbn", 0)
	Set objBASP = Nothing
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' 検索処理
	'--------------------------------------------------
	apintHedderTenpoCD = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngSentakuKigyoCd, apintHedderTenpo, apblnConst_DebugMode)
	
	If Not(afSearchSyokuzai_GetSyokuzaiList()) Then
	    Call asSetErrResult()
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 明細表示
	'--------------------------------------------------------
	Call asKensaku_ajax_searchMain()

Sub asSetErrResult()
'************************************************************************
'*  関数名　　: Sub asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴  : Rev 13. 2. 1 新規作成 by 安田
'*            : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************

		Select Case apintResult
		Case G_CON_RESULT_CODE_NG 'エラー発生
			Response.Clear()
			Response.Write("err")
			Response.End
        Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE 'タイムアウト
			Response.Clear()
			Response.Write("timeout")
			Response.End
		Case G_CON_RESULT_CODE_NO_DATA  '検索結果無し
			Response.Clear()
			Response.Write("data_none")
			Response.End
		End Select

End Sub


Function afSearchSyokuzai_GetSyokuzaiList()
'************************************************************************
'*  関数名			: Function afSearchSyokuzai_GetSyokuzaiList()
'*  機能概要		: 食材のリストを取得
'*  引数			: 
'*  戻り値			: SQL_DATA_NONE : 検索結果なし
'*					: SQL_DATA_DEL  : 他ユーザによる削除
'*					: SQL_NG        : SQLエラー
'*					: その他        : 取得成功
'*  備考			:
'*	更新履歴		: Rev 13. 2. 1 新規作成 by 安田
'*                  : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*                  : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*  		        : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xPara
	Dim xstrArrCd
	Dim xIdx
	Dim xObjSelectItem
	
	afSearchSyokuzai_GetSyokuzaiList = False
	
	'サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
	xObjSelectItem.Select_KigyoItem = True	
	xObjSelectItem.Select_ShiiresakiItem = True	
	xObjSelectItem.Select_BaikaItem = True	

	Set xParameterList = New ParameterList
	
	'抽出SQL作成
	xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & " FNC_企業店舗食材.企業食材CD"
	xSql = xSql & ",FNC_企業店舗食材.企業食材名称"
	xSql = xSql & ",FNC_企業店舗食材.業者食材CD"
	xSql = xSql & ",FNC_企業店舗食材.食材ID枝番"
	xSql = xSql & ",CASE WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') > ? THEN FNC_企業店舗食材.本部旧売価	"
	Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)			'ヘッダー.仕入日:Varchar(10, 0)
    xSql = xSql & "      WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') <= ? THEN FNC_企業店舗食材.本部新売価	"
    Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)			'ヘッダー.仕入日:Varchar(10, 0)
    xSql = xSql & " ELSE 0	"
    xSql = xSql & " END AS 本部売価	"
	xSql = xSql & "	,CASE WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') >  ? "
	Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	xSql = xSql & " 	THEN dbo.fn_GetTenpoShiireTanka(FNC_企業店舗食材.本部旧売価 "
	xSql = xSql & "									   ,FNC_企業店舗食材.店舗旧売価 "
	xSql = xSql & "			  						   ,FNC_企業店舗食材.店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "		      						   ,VM_店舗仕入単価設定.UP率 "
	xSql = xSql & "			  						   ,VM_店舗仕入単価設定.UP額 "
	xSql = xSql & "			  						   ,VM_店舗仕入単価端数設定.端数処理区分 "
	xSql = xSql & "			  						   ,VM_店舗仕入単価端数設定.端数桁数) "
	xSql = xSql & " 	WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') <=  ? "
	Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	xSql = xSql & " 	THEN dbo.fn_GetTenpoShiireTanka(FNC_企業店舗食材.本部新売価 "
	xSql = xSql & "									   ,FNC_企業店舗食材.店舗新売価 "
	xSql = xSql & "									   ,FNC_企業店舗食材.店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "									   ,VM_店舗仕入単価設定.UP率 "
	xSql = xSql & "									   ,VM_店舗仕入単価設定.UP額 "
	xSql = xSql & "									   ,VM_店舗仕入単価端数設定.端数処理区分 "
	xSql = xSql & "									   ,VM_店舗仕入単価端数設定.端数桁数) "
	xSql = xSql & " 	ELSE 0"
	xSql = xSql & " 	END AS 店舗売価"
	xSql = xSql & ",M_在庫単位.単位名称"
	xSql = xSql & ",M_発注単位.単位名称"
	xSql = xSql & ",FNC_企業店舗食材.消費税区分"
	xSql = xSql & ",FNC_企業店舗食材.発注入数"
	xSql = xSql & ",FNC_企業店舗食材.規格"
	xSql = xSql & ",FNC_企業店舗食材.諸口区分"
	xSql = xSql & ",FNC_企業店舗食材.相場品区分"
	xSql = xSql & ",CASE WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') > ? "
	Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	xSql = xSql & " 		THEN FNC_企業店舗食材.店舗旧単価適用区分"
	xSql = xSql & " 		Else FNC_企業店舗食材.店舗新単価適用区分"
	xSql = xSql & "			End as 店舗単価適用区分"
	xSql = xSql & ",Case WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') > ? "
	Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	xSql = xSql & " 		THEN FNC_企業店舗食材.元店舗旧売価"
	xSql = xSql & " 		Else FNC_企業店舗食材.元店舗新売価"
	xSql = xSql & "			End as 元店舗売価"
	xSql = xSql & ",CASE WHEN ISNULL(VM_店舗仕入単価設定.企業CD, 0) = 0 "
    xSql = xSql &      " THEN 0"
    xSql = xSql &      " ELSE 1"
    xSql = xSql &      " END AS VM適用FLG"
    xSql = xSql & ",FNC_企業店舗食材.店舗単価適用ﾌﾗｸﾞ"
    xSql = xSql & ",ISNULL(VM_店舗仕入単価設定.UP率,0) AS UP率"
    xSql = xSql & ",ISNULL(VM_店舗仕入単価設定.UP額,0) AS UP額"
    xSql = xSql & ",ISNULL(VM_店舗仕入単価端数設定.端数処理区分,2) AS 端数処理区分"
    xSql = xSql & ",ISNULL(VM_店舗仕入単価端数設定.端数桁数,3) AS 端数桁数"
    xSql = xSql & ",FNC_企業店舗食材.食材ID"

	xSql = xSql & " FROM "
	xSql = xSql & " ( "
	xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(aplngSentakuKigyoCd,apintHedderTenpoCD,xObjSelectItem)
	xSql = xSql & ") AS FNC_企業店舗食材"

	xSql = xSql & " LEFT JOIN VM_店舗仕入単価設定 WITH(NOLOCK)"
	xSql = xSql &   " ON FNC_企業店舗食材.企業CD = VM_店舗仕入単価設定.企業CD"
	xSql = xSql &  " AND FNC_企業店舗食材.店舗CD = VM_店舗仕入単価設定.店舗CD"
	xSql = xSql &  " AND FNC_企業店舗食材.企業食材CD = VM_店舗仕入単価設定.企業食材CD"
	xSql = xSql &  " AND FNC_企業店舗食材.仕入先CD = VM_店舗仕入単価設定.仕入先CD"
	xSql = xSql &  " AND VM_店舗仕入単価設定.開始日 <=  ? "
	xSql = xSql &  " AND VM_店舗仕入単価設定.終了日 >  ? "
	Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	xSql = xSql & " LEFT JOIN M_単位 M_在庫単位 WITH(NOLOCK)"
	xSql = xSql &   " ON FNC_企業店舗食材.単価単位=M_在庫単位.単位CD"
	xSql = xSql & " LEFT JOIN M_単位 M_発注単位 WITH(NOLOCK)"
	xSql = xSql &   " ON FNC_企業店舗食材.発注単位=M_発注単位.単位CD"
	xSql = xSql & " LEFT JOIN VM_店舗仕入単価端数設定 WITH(NOLOCK)"
	xSql = xSql &   " ON FNC_企業店舗食材.企業CD = VM_店舗仕入単価端数設定.企業CD"
	xSql = xSql &  " AND FNC_企業店舗食材.店舗CD = VM_店舗仕入単価端数設定.店舗CD"
	
	xSql = xSql & " WHERE FNC_企業店舗食材.企業CD = ? "
	xSql = xSql & "	AND   FNC_企業店舗食材.店舗CD = ? "
	xSql = xSql & "	AND   FNC_企業店舗食材.仕入先CD = ?"
	xSql = xSql & "	AND   FNC_企業店舗食材.開始日 <= ? "
	xSql = xSql & "	AND   FNC_企業店舗食材.終了日 > ? "
	xSql = xSql &   " AND FNC_企業店舗食材.配送部門CD = 0"
	Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintHedderTenpoCD, 4, 0)			'店舗CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(aplngHedderShiiresakiCD, 8, 0)		'仕入先CD:Numeric(8, 0) "
	Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)				'ヘッダー.仕入日:Varchar(10, 0)
	Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)				'ヘッダー.仕入日:Varchar(10, 0)
	
	If aplngDaibunruiCD <> 0 Then
		xSql = xSql & " AND FNC_企業店舗食材.大分類CD =  ? "
		Call xParameterList.AddNumeric(aplngDaibunruiCD, 4, 0)			'大分類CD:Numeric(4, 0)
	End If
	If aplngChubunruiCD <> 0 Then
		xSql = xSql & " AND FNC_企業店舗食材.中分類CD = ? "
		Call xParameterList.AddNumeric(aplngChubunruiCD, 4, 0)			'中分類CD:Numeric(4, 0)
	End If
	
	'▼【食材ｺｰﾄﾞ】指定あり
	Select Case apintRdoShokuzai
	Case 0
  '[値指定]
		IF (apstrShokuzaiCdF <> "") Then
		   xSql = xSql & " AND FNC_企業店舗食材.企業食材CD = ? "
		   Call xParameterList.AddVarchar(apstrShokuzaiCdF, 13)			'企業食材CD:Varchar(13)
		End If	
		
	Case 1 
  '[複数指定]
		xPara = ""
		xstrArrCd = ""
		IF (apstrShokuzaiCdF <> "") Then
			xstrArrCd = Split(apstrShokuzaiCdF, ",")

			For xIdx = 0 To UBound(xstrArrCd)
			    If (xIdx = 0) Then
			        xPara = "?"
			    Else
			        xPara = xPara & ",?"
			    End If
			    Call xParameterList.AddVarchar(xstrArrCd(xIdx), 13)
			Next

			xSql = xSql & " AND FNC_企業店舗食材.企業食材CD in (" & xPara & ")"		
		End If	
		
		
	Case 2
  '[前方一致]
		IF (apstrShokuzaiCdF <> "") Then
		   xSql = xSql & " AND FNC_企業店舗食材.企業食材CD LIKE ? "
		   Call xParameterList.AddVarchar(apstrShokuzaiCdF & "%", 14)
		End If
		
	Case 3
  '[範囲指定]
		IF (apstrShokuzaiCdF <> "") Then
		   xSql = xSql & " AND FNC_企業店舗食材.企業食材CD >= ? "
		   Call xParameterList.AddVarchar(apstrShokuzaiCdF, 13)
		End If

		IF (apstrShokuzaiCdT <> "") Then
		   xSql = xSql & " AND FNC_企業店舗食材.企業食材CD <= ? "
		   Call xParameterList.AddVarchar(apstrShokuzaiCdT, 13)
		End If
	End Select
	
	'▼【食材名称】指定あり
	IF (apstrSyokuzaiNm <> "") Then
		xSql = xSql & " AND (FNC_企業店舗食材.企業食材名称 LIKE ? "
		Call xParameterList.AddVarchar("%" & apstrSyokuzaiNm & "%", 52)
		xSql = xSql & " OR   FNC_企業店舗食材.企業食材ｶﾅ名称 LIKE ? )"
		Call xParameterList.AddVarchar("%" & apstrSyokuzaiNm & "%", 52)
    End If
	
	'▼【規格】指定あり
	IF (apstrKikaku <> "") Then
		xSql = xSql & " AND FNC_企業店舗食材.規格 LIKE ? "
		Call xParameterList.AddVarchar("%" & apstrKikaku & "%", 52)
   End If
	
	'▼【取扱食材】取扱中
	if apintToriatukaiSyokuzai = "0" Then
		xSql = xSql & " AND FNC_企業店舗食材.取扱開始日 <= ? "
		xSql = xSql & " AND ISNULL(FNC_企業店舗食材.取扱終了日,'9999/99/99') >= ? "
		Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)				'ヘッダー.仕入日:Varchar(10, 0)
		Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)				'ヘッダー.仕入日:Varchar(10, 0)
	end if
	
	'▼【取扱食材】全て
	if apintToriatukaiSyokuzai = "1" Then
		xSql = xSql & " AND FNC_企業店舗食材.取扱開始日 <= ? "
		 Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)
	end if
	
	'▼【取扱食材】取扱終了
	if apintToriatukaiSyokuzai = "2" Then
		xSql = xSql & " AND ISNULL(FNC_企業店舗食材.取扱終了日,'9999/99/99') < ? "
		 Call xParameterList.AddVarchar(apstrHedderShiirebi, 10)
	end if
	
	'▼【ｵｰﾀﾞｰﾌﾞｯｸ登録状況】登録済
	if apintOrderBookTouroku = "1" Then
		xSql = xSql & " AND EXISTS(SELECT * FROM M_ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK) "
		xSql = xSql & " 	   WHERE  企業CD = ? "
		xSql = xSql & " 	   AND	  店舗CD = ? "
		Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(apintHedderTenpoCD, 4, 0)			'店舗CD:Numeric(4, 0)
		xSql = xSql & "		   AND    食材CD = FNC_企業店舗食材.企業食材CD ) "
	end if

	xSql = xSql & " ORDER BY 企業食材CD "	

	'SQL実行
    apintResult = cfSelectPageData_CPT(xSql,xParameterList,apintPageHoukou, apintMaxCount,aplngRcdNumber, xListCnt, apSyokuzaiSearchList,"afSearchSyokuzai_GetSyokuzaiList(kensaku_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintResult
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT

    Case SQL_DATA_NONE
        apintResult = G_CON_RESULT_CODE_NO_DATA
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(apintResult), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	
	apintRcdCount = xListCnt 
	Set xParameterList = Nothing
	afSearchSyokuzai_GetSyokuzaiList = true
	
End Function


Sub asKensaku_ajax_searchMain()
'************************************************************************
'*
'*  レイヤー内HTML作成
'*
'************************************************************************
	Dim xIdx
	Dim xMaxCount			'データ表示件数
	Dim xRcdNumber			'データレコード位置（指定ページNo）
	Dim xRcdCount			'データ数
	Dim xSearchResult		'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xintCount
	Dim xWidth				'横幅
	
	'ｽﾏｰﾄﾌｫﾝ
	If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		xWidth = "98%"
	'ﾀﾌﾞﾚｯﾄ
	Else
		xWidth = "600px"
	End If
	
	xMaxCount = apintMaxCount
	xRcdNumber = aplngRcdNumber
	xRcdCount = apintRcdCount
	xSearchResult = apintResult
	
' 現在ページ
	xPage = xRcdNumber/xMaxCount + 1
' 総ページ数
	xPageMax = (xRcdCount + xMaxCount - 1) \ xMaxCount
' ボタン表示制御
	If xSearchResult = BUTTON_BACK Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xSearchResult = BUTTON_NEXT Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<div id="divSyokuzaiMeisai">
<form id="frmSyokuzaiMeisai">
	<table width="100%">
	<tr><td class="cell_center">
	<%	'-------------------------------------------------------------
		'  ボタン（レイヤー内HTML）
		'-------------------------------------------------------------%>
		<div id="divPageButtons">
			<%If cfEqDeviceType(G_CON_DEVICE_PC) Then
			'*PC[食材検索明細HTML]**********************************************************%>
				<table style="width:500px;">
				<tr>
					<td width="40px" class="cell_right">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
						 onclick="asPageMove(this);" />
					</td>
					<td width="40px">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
						 onclick="asPageMove(this);" />
					</td>
					<td width="130px" class="cell_right">
						<select id="selPage" class="selNum4" onchange="asPageMove(this);" style="vertical-align:middle;">
						<%	For xIdx = 1 To xPageMax %>
							<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
						<%	Next %>
						</select>
						/<% = xPageMax %>ページ
					</td>
					<td width="50px" class="cell_left">
						（<% = xRcdCount %>件）
					</td>
					<td width="40px">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
						 onclick="asPageMove(this);" />
					</td>
					<td width="40px">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
						 onclick="asPageMove(this);" />
					</td>
				</tr>
				</table>
			<%End If
		'******************************************************************************%>
			
			<!--ページ遷移情報-->
			<input type="hidden" id="hidMaxCount"      			value="<% = apintMaxCount %>" />
			<input type="hidden" id="hidRcdNumber"     			value="<% = aplngRcdNumber %>" />
			<input type="hidden" id="hidPageMax"       			value="<% = xPageMax %>" />
			<!--食材検索のﾍｯﾀﾞｰ情報-->
			<input type="hidden" id="hidDaibunruiCD"      		value="<% = aplngDaibunruiCD %>" />
			<input type="hidden" id="hidChubunruiCDr"     		value="<% = aplngChubunruiCD %>" />
			<input type="hidden" id="hidrdoShokuzai"       		value="<% = apintrdoShokuzai %>" />
			<input type="hidden" id="hidShokuzaiCdF"      		value="<% = apstrShokuzaiCdF %>" />
			<input type="hidden" id="hidShokuzaiCdT"     		value="<% = apstrShokuzaiCdT %>" />
			<input type="hidden" id="histrSyokuzaiNm"       	value="<% = apstrSyokuzaiNm %>" />
			<input type="hidden" id="hidKensakuHedderKikaku"       			value="<% = apstrKikaku %>" />
			<input type="hidden" id="hidToriatukaiSyokuzai"     value="<% = apintToriatukaiSyokuzai %>" />
			<input type="hidden" id="hidOrderBookTouroku"       value="<% = apintOrderBookTouroku %>" />
			<input type="hidden" id="hidHedderShiirebi"      	value="<% = apstrHedderShiirebi %>" />
			<input type="hidden" id="hidHedderTenpo"       		value="<% = apintHedderTenpo %>" />
			<input type="hidden" id="hidHedderShiiresakiCD"     value="<% = aplngHedderShiiresakiCD %>" />

		</div>
	</td></tr>
	<tr><td>
	<%	'-------------------------------------------------------------
		'  明細ヘッダー（レイヤー内HTML）
		'-------------------------------------------------------------%>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'*PC[食材検索明細HTML]**********************************************************%>
			<table width="780px"  class="tbl_radius tbl_shadow tbl_border">
				<colgroup>
					<col width="140px">
					<col width="400px">
					<col width="140px">
					<col width="80px">
				</colgroup>
				<tr>
					<td class="common_search_cell_header cell_center">
						食材コード
					</td>
					<td class="common_search_cell_header cell_center">
						食材名
					</td>
					<td class="common_search_cell_header cell_center">
						規格
					</td>
					<td class="common_search_cell_header cell_center">
						選択
					</td>
				</tr>
		<%Else
		'*ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ[食材検索明細HTML]**********************************************************%>
			<table align="center" class="tbl_radius tbl_shadow tbl_border" width="<% = xWidth%>">
			<tr class="cell_header">
				<td width="25%">コード</td>
				<td width="*">名称</td>
			</tr>
		<%End If%>
		
	<%	'-------------------------------------------------------------
		'  明細情報（レイヤー内HTML）
		'-------------------------------------------------------------%>
		
		<%For xIdx = 0 To Ubound(apSyokuzaiSearchList,2)%>
			<%If cfEqDeviceType(G_CON_DEVICE_PC) Then
			'*PC[食材検索明細HTML]**********************************************************%>
				<tr>
					<td class="common_search_cell_field">
						<font name="idKigyoSyokuzaiCD_Layer"><%=apSyokuzaiSearchList(CON_LAYER_KIGYO_SYOKUZAI_CD,xIdx)%></font>
					</td>
					<td class="common_search_cell_field">
						<font name="idKigyoSyokuzaiName_Layer"><%=apSyokuzaiSearchList(CON_LAYER_KIGYO_SYOKUZAI_NAME,xIdx)%></font>
					</td>
					<td class="common_search_cell_field ">
						<%=apSyokuzaiSearchList(CON_LAYER_KIKAKU,xIdx)%>
					</td>
					<td class="common_search_cell_field cell_center">
						<img src="<% = G_CON_IMG_BTN_SUB_ADDTION %>" id="" alt="追加"  value="" name="imgSetting" class="img_center img_button" style="vertical-align: middle;"/>
					</td>
				</tr>
			<%Else
			'*ﾀﾌﾞﾚｯﾄ[食材検索明細HTML]**********************************************************%>
				<tr>
				<td class="cell_field">
					<a href="javascript:afLineAddition('<%=xIdx%>');"><%=apSyokuzaiSearchList(CON_LAYER_KIGYO_SYOKUZAI_CD,xIdx)%></a>
				</td>
				<td class="cell_field">
					<a href="javascript:afLineAddition('<%=xIdx%>');"><%=apSyokuzaiSearchList(CON_LAYER_KIGYO_SYOKUZAI_NAME,xIdx)%>
						<%If apSyokuzaiSearchList(CON_LAYER_KIKAKU,xIdx) <> "" Then%>【<%=apSyokuzaiSearchList(CON_LAYER_KIKAKU,xIdx)%>】<%End If%></a>
				</td>
				</tr>
			<%End If%>
			
			
			<!--企業食材CD-->
			<input type="hidden" name="hidKensaku_SyokuzaiCD" 				value="<%=apSyokuzaiSearchList(CON_LAYER_KIGYO_SYOKUZAI_CD,xIdx)%>">
			<!--企業食材名称-->
			<input type="hidden" name="hidKensaku_KigyoSyokuzaiName"		value="<%=apSyokuzaiSearchList(CON_LAYER_KIGYO_SYOKUZAI_NAME,xIdx)%>">
			<!--規格-->
			<input type="hidden" name="hidKensaku_Kikaku" 					value="<%=apSyokuzaiSearchList(CON_LAYER_KIKAKU,xIdx)%>">
			<!--(在庫単位)単位名称-->
			<input type="hidden" name="hidKensaku_ShiireTani" 				value="<%=apSyokuzaiSearchList(CON_LAYER_ZAIKO_TANI_NAME,xIdx)%>">
			<!--(発注単位)単位名称-->
			<input type="hidden" name="hidKensaku_HacchuTani" 				value="<%=apSyokuzaiSearchList(CON_LAYER_HACCHU_TANI_NAME,xIdx)%>">
			<!--店舗売価-->
			<input type="hidden" name="hidKensaku_TenpoBaika" 				value="<%=apSyokuzaiSearchList(CON_LAYER_TENPO_BAIKA,xIdx)%>">
			<!--本部売価-->
			<input type="hidden" name="hidKensaku_HonbuBaika" 				value="<%=apSyokuzaiSearchList(CON_LAYER_HONBU_BAIKA,xIdx)%>">
			<!--諸口-->
			<input type="hidden" name="hidKensaku_Syokuti" 					value="<%=apSyokuzaiSearchList(CON_LAYER_SYOKUTI_KUBUN,xIdx)%>">
			<!--相場区分-->
			<input type="hidden" name="hidKensaku_SoubaKubun" 				value="<%=apSyokuzaiSearchList(CON_LAYER_SOUBA_KUBUN,xIdx)%>">
			<!--発注入数-->
			<input type="hidden" name="hidKensaku_HacchuIrisu" 				value="<%=apSyokuzaiSearchList(CON_LAYER_HACCHU_IRISU,xIdx)%>">
			<!--業者食材CD-->
			<input type="hidden" name="hidKensaku_GyosyaSyokuzaiCD"			value="<%=apSyokuzaiSearchList(CON_LAYER_GYOUSYA_SYOKUZAI_CD,xIdx)%>">
			<!--消費税区分-->
			<input type="hidden" name="hidKensaku_SyouhizeiKubun" 			value="<%=apSyokuzaiSearchList(CON_LAYER_SYOUHIZEI_KUBUN,xIdx)%>">
			<!--店舗単価摘要区分-->
			<input type="hidden" name="hidKensaku_TenpoTankaTekiyouKubun" 	value="<%=apSyokuzaiSearchList(CON_LAYER_TENPO_TENKA_TEKIYOU_KUBUN,xIdx)%>">
			<!--元店舗売価-->
			<input type="hidden" name="hidKensaku_MotoTenpoBaika" 			value="<%=apSyokuzaiSearchList(CON_LAYER_MOTO_TENPO_BAIKA,xIdx)%>">
			<!--VB摘要FLG(VM単価の使用判断ﾌﾗｸﾞ)-->
			<input type="hidden" name="hidKensaku_VBTekiyouFLG" 			value="<%=apSyokuzaiSearchList(CON_LAYER_VM_TEKIYOU_FLG,xIdx)%>">
			<!--VM単価で使う場合の単価-->
			<input type="hidden" name="hidKensaku_VMTankaTanka" 			value="0">		<%'★★★★%>
			<!--VM店舗単価摘要ﾌﾗｸﾞ-->
			<input type="hidden" name="hidKensaku_VMTenpoTankaTekiyouFlg" 	value="<%=apSyokuzaiSearchList(CON_LAYER_TENPO_TANKA_TKEIYOU_FLG,xIdx)%>">
			<!--UP率-->
			<input type="hidden" name="hidKensaku_UPRate" 					value="<%=apSyokuzaiSearchList(CON_LAYER_UP_RATE,xIdx)%>">
			<!--UP額-->
			<input type="hidden" name="hidKensaku_UPMoney" 					value="<%=apSyokuzaiSearchList(CON_LAYER_UP_MONEY,xIdx)%>">
			<!--端数処理区分-->
			<input type="hidden" name="hidKensaku_HasuSyoriKubun" 			value="<%=apSyokuzaiSearchList(CON_LAYER_HASU_SYORI_KUBUN,xIdx)%>">
			<!--端数桁数-->
			<input type="hidden" name="hidKensaku_HasuKeta" 				value="<%=apSyokuzaiSearchList(CON_LAYER_HASU_KERA,xIdx)%>">
			<!--食材ID-->
			<input type="hidden" name="hidKensaku_SyokuzaiID" 				value="<%=apSyokuzaiSearchList(CON_LAYER_SYOKUZAI_ID,xIdx)%>">
			<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
				<%
				If apSyokuzaiSearchList(CON_LAYER_SYOKUTI_KUBUN,xIdx) = "1" And apSyokuzaiSearchList(CON_LAYER_SOUBA_KUBUN,xIdx) = "2" Then	%>
					<input type="hidden" name="hidKensaku_TankaHensyuFlg" 		value="1">
				<%
				ElseIf apintWkComType =  CON_TENPO And (apSyokuzaiSearchList(CON_LAYER_SYOKUTI_KUBUN,xIdx) = "1" Or (apSyokuzaiSearchList(CON_LAYER_SOUBA_KUBUN,xIdx) = "2" And apintFCKbn = "0")) Then%>
					<input type="hidden" name="hidKensaku_TankaHensyuFlg" 		value="1">
				<%Else%>
					<input type="hidden" name="hidKensaku_TankaHensyuFlg" 		value="0">
				<%End If%>
			<%Else%>
				<%If apintWkComType =  CON_TENPO And (apSyokuzaiSearchList(CON_LAYER_SYOKUTI_KUBUN,xIdx) = "1" Or (apSyokuzaiSearchList(CON_LAYER_SOUBA_KUBUN,xIdx) = "2" And apintFCKbn = "0")) Then%>
					<input type="hidden" name="hidKensaku_TankaHensyuFlg" 		value="1">
				<%ElseIf apintWkComType =  CON_TENPO Then%>
					<input type="hidden" name="hidKensaku_TankaHensyuFlg" 		value="0">
				<%Else%>
					<input type="hidden" name="hidKensaku_TankaHensyuFlg" 		value="1">
				<%End If%>
			<%End If%>
			
		<%Next%>

		</table>
			</td></tr>
		<%If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then
			'*PC[食材検索明細HTML]**********************************************************%>
					<tr><td>
					<table align="center" width="<%= xWidth %>" style="margin-top:10px;">
						<tr>
							<td align="center" width="50%">
								<input type="button" style="width:130px;height:35px;visibility:<% = xVisibleBtnPrev %>;" id="imgPagePrev" class="img_button"  value="前のデータ"  onclick="asPageMove(this);" >
							</td>
							<td align="center" width="50%">
								<input type="button" style="width:130px;height:35px;visibility:<% = xVisibleBtnNext %>;" id="imgPageNext" class="img_button"   value="次のデータ" onclick="asPageMove(this);" >
							</td>
						</tr>
					</table>
				</td></tr>
		<%End If%>
	</table>
</form>
</div>

<%
End Sub
%>
