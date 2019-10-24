<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjf060/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 16.5.27  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) by 酒匂
'*              : Rev 17.12.4  No.17_078 食材検索クエリの参照先テーブル変更(s-809) by 矢俣
'*  　　　　　　: Rev 18.6.13  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	'■変数宣言
	Dim xintKensaku				'検索処理結果
	Dim objBASP

	Dim aplngKigyoCD				'企業CD
	Dim aplngShiiresakiCD			'仕入先CD
	Dim apintTenpoCD				'店舗CD   (店舗名がｾﾚｸﾄﾎﾞｯｸｽの場合=0)
	Dim apintTenpoShiireTankaKbn	'店舗仕入単価設定区分
	Dim apintFCKbn					'FC区分
	Dim apstrKitenDay				'基点日
	Dim apintModeFlag				'モードﾌﾗｸﾞ(1:店舗セレクト変更時)
	Dim apBikoFlg
	Dim apBikoSelectFlg
	Dim xList()
	Dim apstrComment				'メッセージ
	Dim apstrUriageDay				'売上日
	Dim apCommentFontsize
	Dim aplngHacchuKigyoCD			'発注ｺﾝﾄﾛｰﾙ企業CD
	Dim apintTenKingakuInfo			'店舗金額情報表示/非表示(1:表示,0:非表示)
    Dim apintSoftoMerit_UseFlg      'ソフメリ対象企業が存在するかどうかの判断フラグ
    Dim apintUsingDateFlg           '使用日利用区分フラグ(0:利用しない、1:利用する（指定無しを許可）、2:利用する（指定無しを許可しない）)
    Dim apintKowakeNyuryokuRiyouFlg '小分け入力利用区分(0:利用しない、1:食材毎に利用設定、2:利用する)
    Dim apintUsingDateDefaultNum    '使用日初期値
    Dim aplngTeikyoTimeCnt          '取得した提供時間のカウント
    Dim aparrTeikyoTimeList()       '取得した提供時間
	Dim apintKamokuHininKubun		'科目違い伝票登録否認区分
    Dim xIdx
	
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります

	Set objBASP			= Server.CreateObject("BASP21")
	apstrLogName   		= cfRequestToCStr("strLogName")
	aplngKigyoCD		= cfRequestToCLng("lngKigyoCD",0)	     '企業CD
	aplngShiiresakiCD 	= cfRequestToCLng("lngShiiresakiCD",0)	 '仕入先CD
	apintTenpoCD    	= cfRequestToCLng("intTenpoCD",0)   	 '店舗CD
	apstrKitenDay		= cfRequestToCStr("strKitenDay")		 '基点日
	apintModeFlag		= cfRequestToCLng("intModeFlag",0)		 'FC区分
	apstrUriageDay		= cfRequestToCStr("strUriageDay")		 '売上日
	Set objBASP = Nothing

	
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
	' メイン処理
	'--------------------------------------------------
	If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		apCommentFontsize = "style='font-size:12;'"
	ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		apCommentFontsize = ""
	Else
		apCommentFontsize = ""
	End If
	apstrComment = ""

	
	Select Case apintModeFlag 
		Case 0

		Case P_CON_SHORI_KUBUN_FC_JUDGE
			If apintTenpoCD <> "0" Then
				'[1]店舗仕入先単価設定区分取得 (M_企業仕入先)
				If Not(afGetTenpoShiireTankaSetteiKbn()) Then
					Call asSetErrResult()
				End If
				
				'店舗セレクトボックス変更時
				'[2]FC区分取得 (M_店舗)
				If Not(afGetFCKbn()) Then
					Call asSetErrResult()
				End If
				
				'店舗金額情報の表示制御
				If apintTenpoShiireTankaKbn <> "1" And apintFCKbn = "1" Then
					'店舗金額情報表示	
					apintTenKingakuInfo = 1
				Else
					apintTenKingakuInfo = 0
				End If
			Else
				apintTenKingakuInfo = 0
				apintFCKbn          = 0
			End If%>
			<input type="hidden" id="hidTenKingakuInfo_Ajax"   value="<% = apintTenKingakuInfo %>"/>
			<input type="hidden" id="hidFCKbn_Ajax"  			 value="<% = apintFCKbn %>"/>
	<%	Case P_CON_SHORI_KUBUN_BIKO_DISP_CONTROL
			If aplngKigyoCD <> "0" Then
				'備考制御処理
				If Not(afTekiyoCheck()) Then
					Call asSetErrResult()
				End If
			

				'端数、桁取得
				If Not(afGetSyouhizei()) Then
					Call asSetErrResult()
				End If
				
				'発注ｺﾝﾄﾛｰﾙチェック
				If Not(afHacchuControlCheck()) Then
					Call asSetErrResult()
				End If
				%>	
				<input type="hidden" name="hidSyouhiHasuKbn_Ajax"   value="<% = xList(0,0) %>"/>
				<input type="hidden" name="hidSyouhiHasuKeta_Ajax"  value="<% = xList(1,0) %>"/>
				<input type="hidden" name="hidGokeiHasuKbn_Ajax"    value="<% = xList(2,0) %>"/>
				<input type="hidden" name="hidGokeiHasuKeta_Ajax"   value="<% = xList(3,0) %>"/>
				<input type="hidden" name="hidBikoFlg_Ajax"         value="<% = apBikoFlg %>"/>          <!--表示/非表示-->
				<input type="hidden" name="hidBikoSelectFlg_Ajax"   value="<% = apBikoSelectFlg %>"/>    <!--セレクトボックスあり/なし-->
				<input type="hidden" name="hidHacchuKigyoCD_Ajax"   value="<% = aplngHacchuKigyoCD %>"> <!--発注ｺﾝﾄﾛｰﾙ企業CD-->
				<%
			Else
			%>	
				<input type="hidden" name="hidSyouhiHasuKbn_Ajax"   value="<% = 0%>"/>
				<input type="hidden" name="hidSyouhiHasuKeta_Ajax"  value="<% = 0 %>"/>
				<input type="hidden" name="hidGokeiHasuKbn_Ajax"    value="<% = 0 %>"/>
				<input type="hidden" name="hidGokeiHasuKeta_Ajax"   value="<% = 0 %>"/>
				<input type="hidden" name="hidBikoFlg_Ajax"         value="<% = 0 %>"/>
				<input type="hidden" name="hidBikoSelectFlg_Ajax"   value="<% = 0 %>"/>
				<input type="hidden" name="hidHacchuKigyoCD_Ajax"   value="0">
			<%
			End If

		Case P_CON_SHORI_KUBUN_KAKUTEI_COMMENT_DISP_CONTROL
			If aplngKigyoCD <> "0" Then
							'コメント
				If Not(asGetComment()) Then
					Call asSetErrResult()
				End If
				
				If apstrComment <> "" Then
				apstrComment = apstrComment + "</TABLE></CENTER>"
				End If
			End If
			%>
				<input type="hidden" name="hidMessage_Ajax" value="<% = apstrComment%>">
			<%
        Case P_CON_SHORI_KUBUN_SOFTOMERIT_DISP_CONTROL
			'M_発注ｺﾝﾄﾛｰﾙから各定義値取得                      
			If Not(afGetHacchuCtrl()) Then
				Call asSetErrResult()
			End If
            %><input type="hidden" name="hidSoftoMeritUseFlg_Ajax"  id="hidSoftoMeritUseFlg_Ajax"   value="<% = apintSoftoMerit_UseFlg %>"> <!--ソフメリ使用ﾌﾗｸﾞ--><%
            %><input type="hidden" name="hidUsingDateFlg_Ajax"  id="hidUsingDateFlg_Ajax"   value="<% = apintUsingDateFlg %>"> <!--使用日利用区分フラグ--><%
            %><input type="hidden" name="hidUsingDateDefaultNum_Ajax"  id="hidUsingDateDefaultNum_Ajax"   value="<% = apintUsingDateDefaultNum %>"> <!--使用日初期値--><%
            %><input type="hidden" name="hidKowakeNyuryokuRiyouFlg_Ajax"  id="hidKowakeNyuryokuRiyouFlg_Ajax"   value="<% = apintKowakeNyuryokuRiyouFlg %>"> <!--使用日利用区分--><%
        Case P_CON_SHORI_KUBUN_TEIKYO_TIME_BOX_CREATE
			'提供時間(ソフメリ用) 取得処理
			If Not(afGetTeikyoTime()) Then
				Call asSetErrResult()
			End If
            'セレクト内部生成
            %><option value="0">無し</option><%
            If aplngTeikyoTimeCnt > 0 Then 
                For xIdx = 0 to aplngTeikyoTimeCnt - 1
                    %><option value="<% cwStr(aparrTeikyoTimeList(P_CON_IDX_TEIKYO_TIME_CODE,xIdx)) %>"><% cwStr(aparrTeikyoTimeList(P_CON_IDX_TEIKYO_TIME_NAME,xIdx)) %></option><%
                Next
            End If
        Case P_CON_SHORI_KUBUN_KAMOKUHININKUBUN_CHECK
            '科目違い伝票登録否認区分取得処理
			If aplngKigyoCD <> "0" Then
				If Not(asGetKamokuHininKubun()) Then
					Call asSetErrResult()
				End If
            Else
                apintKamokuHininKubun = 0
            End If
			%>
				<input type="hidden" name="hidKamokuHininKubun_Ajax" value="<% = apintKamokuHininKubun%>">
			<%
	End Select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
%>

<%
Sub asSetErrResult()
'************************************************************************
'*  関数名    : Sub asSetErrResult()
'*  機能概要  : エラー時の画面表示セット
'*  引数      : 
'*  備考      :
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'************************************************************************

	Response.Clear()
	Select Case xintKensaku
	Case SQL_DATA_NONE	                 '検索結果無し
		Response.Write("data_none")
		Response.End
    Case SQL_NG_TIMEOUT , SQL_NG_DEADLOCK  'タイムアウト
		Response.Write("timeout")
		Response.End
	Case SQL_NG			                 'エラー発生
		Response.Write("err")
		Response.End
	End Select

End Sub
%>
<%
Function afGetSyouhizei()
'************************************************************************
'*  関数名      : Function afGetSyouhizei
'*  機能概要    : 消費税端数処理区分/桁数取得
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xstrSysDate
	Dim xListCnt

	afGetSyouhizei = False

	Set xParameterList = New ParameterList

	xSql = "SELECT"
	xSql = xSql & "  消費税端数処理区分"
	xSql = xSql & " ,消費税端数桁数"
	xSql = xSql & " ,合計端数処理区分"
	xSql = xSql & " ,合計端数桁数"
	xSql = xSql & " FROM  M_企業仕入先"
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & " AND   仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	'仕入先CD…Numeric(8, 0)

	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afGetSyouhizei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		xintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
	End Select

	afGetSyouhizei = true

End function
%>
<%
Function afHacchuControlCheck()
'************************************************************************
'*  関数名      : Function afHacchuControlCheck
'*  機能概要    : 発注ｺﾝﾄﾛｰﾙチェック
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xstrSysDate
	Dim xListCnt
	Dim xHacchuList()

	afHacchuControlCheck = False

	Set xParameterList = New ParameterList

	xSql = "SELECT"
	xSql = xSql & " 企業CD"
	xSql = xSql & " FROM M_発注ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)

	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xHacchuList, "afHacchuControlCheck(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		xintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		aplngHacchuKigyoCD = 0
	Case Else
		aplngHacchuKigyoCD = xHacchuList(0, 0)
	End Select

	afHacchuControlCheck = true

End function
%>

<%
Function afGetTenpoShiireTankaSetteiKbn()
'************************************************************************
'*  関数名      : Function afGetTenpoShiireTankaSetteiKbn
'*  機能概要    : 店舗仕入先単価設定区分取得(M_企業仕入先)
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTenpoShiireTankaKbnCnt
	Dim xTenpoShiireTankaKbnTbl()
	
	afGetTenpoShiireTankaSetteiKbn = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " 店舗仕入単価設定区分 "
	xSql = xSql & " FROM M_企業仕入先 "
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & " AND   仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	'仕入先CD:Numeric(8, 0)

	xintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xTenpoShiireTankaKbnCnt, xTenpoShiireTankaKbnTbl, "afGetTenpoShiireTankaSetteiKbn(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case xintKensaku
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		apintTenpoShiireTankaKbn = xTenpoShiireTankaKbnTbl(0,0)
	End Select
	
	Set xParameterList = Nothing
	afGetTenpoShiireTankaSetteiKbn = True
	
End Function
%>
	
<%
Function afGetFCKbn()
'************************************************************************
'*  関数名      : Function afGetFCKbn
'*  機能概要    : FC区分取得(M_店舗)
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xFCKbnCnt
	Dim xFCKbnTbl()
	
	afGetFCKbn = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " FC区分"
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & " AND   店舗CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)	'店舗CD:Numeric(4, 0)

	xintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xFCKbnCnt, xFCKbnTbl, "afGetFCKbn(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case xintKensaku
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		apintFCKbn = xFCKbnTbl(0,0)
	End Select
	
	Set xParameterList = Nothing
	afGetFCKbn = True
	
End Function
%>

<%
Function afTekiyoCheck()
'************************************************************************
'*	関数名			: afTekiyoCheck() 
'*	機能概要		: 備考情報の表示制御
'*	引数			: 
'*	戻り値			: 摘要欄の表示区分（0;使用不可 1;CDのみ 2;文言のみ 3;CD+文言）
'*	備考			: meisai_ajax_search.asp
'*  更新履歴        : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xintResult
	Dim xListCnt
	Dim xBikoTbl()
	Dim apBikouList()

	
	afTekiyoCheck = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT 備考区分 "
	xSql = xSql & " FROM   M_摘要管理 "
	xSql = xSql & " WHERE  企業CD = ? "
	xSql = xSql & " AND 仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)		'仕入先CD:Numeric(8, 0)

	'SQL実行
	xintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xBikoTbl, "afTekiyoCheck(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
		
	Select Case xintResult
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case  SQL_DATA_NONE,SQL_DATA_DEL
		'非表示
		Set xParameterList = Nothing
		apBikoFlg = 0        '備考項目非表示
		apBikoSelectFlg = 0  '備考セレクトボックス非表示
	Case else
		If xBikoTbl(0, 0) <> "1" Then
			Set xParameterList = Nothing
			apBikoFlg = 0	     '備考項目非表示
			apBikoSelectFlg = 0  '備考セレクトボックス非表示
		Else
			apBikoFlg = 1	     '備考項目表示
		End If
		
		'▼備考リストの取得
		Set xParameterList = New ParameterList

		xSql = ""
		xSql = xSql & " SELECT  企業CD "
		xSql = xSql & " FROM   M_備考名称 "
		xSql = xSql & " WHERE  企業CD = ? "
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD:Numeric(8, 0)

		'SQL実行
		xintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apBikouList, "afTekiyoCheck(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)

		Select Case xintResult
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE	    'セレクトボックス中身なし
			apBikoSelectFlg = 0 '備考セレクトボックス表示
		Case Else			 	'セレクトボックス中身あり
			apBikoSelectFlg = 1 '備考セレクトボックス表示
		End Select
	End Select
	
	Set xParameterList = Nothing

End Function
%>
<%
Function afGetHacchuCtrl()
'************************************************************************
'*	関数名			: afGetHacchuCtrl() 
'*	機能概要		: M_発注ｺﾝﾄﾛｰﾙから各定義値取得
'*	引数			: 無し
'*	戻り値			: True : 成功   False : 失敗
'*	備考			: 
'*  更新履歴        : Rev 16.5.27  No.16_007 ホンダ開発(#208) by 藤本
'*  　　　　　　　  : Rev 18.6.13  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xListCnt
	Dim xHCtrlList()

	Set xParameterList = New ParameterList
	afGetHacchuCtrl = False
	
	xSql = ""
	xSql = xSql & " SELECT ｿﾌﾒﾘ使用ﾌﾗｸﾞ, 使用日利用区分, 使用日初期値, 小分け入力利用区分 "
	xSql = xSql & "   FROM M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
	xSql = xSql & " WHERE  企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD:Numeric(8, 0)

	'SQL実行
    xintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xHCtrlList, "afTekiyoCheck(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)

    Select Case xintKensaku
    Case SQL_SUCCESS	
        If xHCtrlList(0,0) = "1" then  'ｿﾌﾒﾘ使用ﾌﾗｸﾞ
            '発注書兼納品書No.表示
	    	apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST
            '使用日 非表示
            apintUsingDateFlg = P_CON_FLG_USINGDATE_NO_USE
        Else
            '発注書兼納品書No.非表示
    		apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_NOTEXIST
            '使用日 表示
            apintUsingDateFlg = xHCtrlList(1,0)
            '使用日　初期値
            apintUsingDateDefaultNum = xHCtrlList(2,0)
        End If 
        '小分け入力利用区分
        apintKowakeNyuryokuRiyouFlg = xHCtrlList(3,0)
    Case SQL_DATA_NONE	
        '発注書兼納品書No.非表示
		apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_NOTEXIST
        '使用日非表示
        apintUsingDateFlg = P_CON_FLG_USINGDATE_NO_USE
        '小分け入力利用区分
        apintKowakeNyuryokuRiyouFlg = P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		Exit Function
    End Select

	afGetHacchuCtrl = True
End Function
%>
<%
Function afGetTeikyoTime()
'************************************************************************
'*	関数名			: afGetTeikyoTime() 
'*	機能概要		: 提供時間を取得
'*	引数			: 無し
'*	戻り値			: True : 成功   False : 失敗
'*	備考			: 
'*  更新履歴        : Rev 16.5.27  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList

	Set xParameterList = New ParameterList
	afGetTeikyoTime = False
	
	xSql = ""
	xSql = xSql & " SELECT 提供時間CD "
    xSql = xSql & "       ,提供時間名称 "
	xSql = xSql & "   FROM MNT_提供時間 WITH(NOLOCK) "
	xSql = xSql & " WHERE  企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD:Numeric(8, 0)
	
	'SQL実行
    xintKensaku = cfSelectArrayData_CPT(xSql, xParameterList , aplngTeikyoTimeCnt , aparrTeikyoTimeList , "afTekiyoCheck(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xintKensaku
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		Exit Function
    End Select
    
    afGetTeikyoTime = True
    
End Function
%>
<%
Function asGetComment()
'************************************************************************
'*	関数名			: asGetComment
'*	機能概要		: コメント表示部情報の取得(確定ボタン制御)
'*	引数			: 
'*	備考			: ※編集時、meisai_vbs.aspのasGetCommentも修正
'*  更新履歴        : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xintResult
	Dim apKaikakeShimetList()
	Dim xKaikakeShimeDay
	

		Set xParameterList = New ParameterList

		xSql = ""
		xSql = xSql & " SELECT TOP 1 "
		xSql = xSql & " 	  買掛締年月日"
		xSql = xSql & " FROM  VJ_買掛締"
		xSql = xSql & " WHERE 企業CD = ?"
		xSql = xSql & " AND 仕入先CD = ? "
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)		'仕入先CD:Numeric(8, 0)
		xSql = xSql & " ORDER BY 買掛締年月日 DESC "
		
		'SQL実行
		xintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apKaikakeShimetList, "asGetComment(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
		
		Select Case xintResult
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case  SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			Set xParameterList = Nothing
			Exit Function
		Case else
		'正常
			'買掛締年月日>= 精算仕入日
			If apKaikakeShimetList(0,0) >= apstrUriageDay Then
			
			 '【確定使用可否】---------------------------
				 xKaikakeShimeDay = apKaikakeShimetList(0,0)
				If Right(xKaikakeShimeDay ,2) = "99" Then
					xKaikakeShimeDay = Left(xKaikakeShimeDay,8) + "末日"
				End If
			 
			 	If apstrComment = "" Then apstrComment =  "<CENTER><TABLE>" End If
			   	apstrComment = apstrComment + "<TR><TD class='forMessage' " + apCommentFontsize + ">買掛締済みです。『" + xKaikakeShimeDay + "』以前の売上日の登録および訂正はできません。</TD></TR>"
			End If
		End Select
End Function
%>
<%
Function asGetKamokuHininKubun()
'************************************************************************
'*  関数名      : Function asGetKamokuHininKubun
'*  機能概要    : 科目違い伝票登録否認区分取得(M_企業仕入先)
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) by 酒匂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xKamokuHininKubunCnt
	Dim xKamokuHininKubunTbl()
	
	asGetKamokuHininKubun = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " 科目違い伝票登録否認区分 "
	xSql = xSql & " FROM M_企業仕入先 "
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & " AND   仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	'仕入先CD:Numeric(8, 0)

	xintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xKamokuHininKubunCnt, xKamokuHininKubunTbl, "asGetKamokuHininKubun(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case xintKensaku
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		apintKamokuHininKubun = xKamokuHininKubunTbl(0,0)
	End Select
	
	Set xParameterList = Nothing
	asGetKamokuHininKubun = True
	
End Function
%>
	