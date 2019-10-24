<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	
	Dim apstrZenGatsudo				'月度-1ヶ月　（基点日取得時に使用）
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'*              : Rev 16.3.15  仕入先存在チェック時に企業仕入先マスタのみを見るよう修正 by 森川
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	
	
	'--------------------------------------------------
	'前画面からの引継値を取得
	'--------------------------------------------------
	'◆検索条件・クッキー値取得
	'--表示件数
	apintMaxCount     = cfTryCLng(Trim(CStr(Request("sel_MaxCount"))), 15)
	'--ステータス
	apintDefaultStatus   = cfTryCLng(Trim(CStr(Request("rdoStatus"))), P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN)
	'--企業食材コード・指定区分
	apintDefaultSearchKbn   = cfTryCLng(Trim(CStr(Request("rdoSyokuzaiCode"))), P_CON_SEARCH_KUBUN_CODE_SINGLE)
	'--表示順
	apintDefaultSort   = cfTryCLng(Trim(CStr(Request("rdoSort"))), P_CON_SORT_SHOKUZAICD)
	'--未承認時取扱終了日更新のみ
    apintDefaultUpdateToriEndDateOnly = cfTryCLng(Trim(CStr(Request("chkUpdateToriEndDateOnly"))), 0)
    '--未承認時取扱終了日更新を除く
    apintDefaultUpdateToriEndDateExcept = cfTryCLng(Trim(CStr(Request("chkUpdateToriEndDateExcept"))),0)
    '--スタート開始区分
    aplngRequest_StartMode  = cfTryCLng(Trim(CStr(Request("hidStartKubun"))), P_CON_START_MODE_NORMAL)
	'--------------------------------------------------
	'セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	'--月度-1ヶ月の取得
	apstrZenGatsudo = Datepart("yyyy",Dateadd("m",-1,apstrGatsudo)) & "/" & right("0" & Datepart("m",Dateadd("m",-1,apstrGatsudo)),2)
	Call csGetGetudoDate(apstrZenGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_TENPO_NONE
		Exit Sub
	End If
	
	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param_2(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, P_CON_FLAG_REFINE_ONLY_KIGYO, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_SHIIRE_NONE
		Exit Sub
	End If
	
	'大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_DAIBUNRUI_NONE
		Exit Sub
	End If
	
	'中分類リストの存在チェック（存在しなくてもエラーにはならない）
'	If Not cfIsExistShokuzaiChuBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
'		apintDefault_ErrCd = P_CON_ERR_CODE_CHUBUNRUI_NONE
'		Exit Sub
'	End If
	
	
	
	
End Sub
%>
