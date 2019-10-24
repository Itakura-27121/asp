<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../tmf710/const.asp"-->
<!--#INCLUDE FILE="../tmf710/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf710/meisai_ajax_html.asp"-->
<!--#INCLUDE FILE="../tmf710/meisai_ajax_js.asp"-->
<!--#INCLUDE FILE="../tmf710/meisai_ajax_update_vbs.asp"-->

'* ■発注元仕入先セレクトボックス・テキスト検索・検索レイヤー
'*  （セレクトボックスに依存したテキスト検索）
%>
<!--#INCLUDE FILE="../../../food/tn/common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../../../food/tn/common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSelect_js.asp"-->		<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../../../food/tn/common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSearch_js.asp"-->		<%' 検索レイヤー用JavaScript %>

<%
'* ■発注元仕入先営業所セレクトボックス
%>
<!--#INCLUDE FILE="../../../food/tn/common/hacchu_moto_shiiresaki_eigyosho/HacchuMotoShiiresakiEigyoshoSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../../../food/tn/common/hacchu_moto_shiiresaki_eigyosho/HacchuMotoShiiresakiEigyoshoSelect_js.asp"-->		<%' セレクトボックス用JavaScript %>

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'*              : Rev 14.6.24 選択営業所解除かつ未締データ存在時、メッセージ表示対応 by tamura
'************************************************************************
	'■変数宣言
    Dim aparrMeisaiData()           		'明細データ
    Dim apintMeisai_SqlResult				'明細データ取得結果
    Dim apintRcdCount               		'検索結果レコード数
    Dim aplngRcdNumber              		'レコード位置
    Dim apintGyoNoFrom              		'行番号開始位置
    Dim apintGyoNoTo                		'行番号終了位置
    Dim apintSelPage
    
    Dim aparrSentakuEigyosyoList()          '選択営業所一覧データ
	
	Dim apintNakaCyoaiEigyosyoCode			'発注ルートとなる中帳合営業所CD
	Dim apintMishimeShiiresakiDataCount		'発注先選択解除かつ未締データ有仕入先数
	Dim aparrMishimeShiiresakiData()		'発注先選択解除かつ未締データ有仕入先データ
	
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	Dim apstrSessionId
	Dim aplngSelKigyoCode
	Dim apstrSelKigyoMei
	Dim aplngSelTenpoCode
	Dim apstrSelTenpoMei
	Dim apintRdoHachuMotoKbn
	Dim aplngSelNakaCyoaiCode
	Dim apstrSelNakaCyoaiMei
	Dim apintSelNakaCyoaiEigyosyoCode
	Dim apintRdoShiiresaki
	Dim apstrShiiresakiCodeFrom
	Dim apstrShiiresakiCodeTo
	Dim apstrhidShiiresakiCodeMulti
	Dim apstrShiiresakiMeisho
	Dim apintHachusakiEigyosyoSentakuKbn
	Dim apintMeisai_MaxCount_Meisai
	Dim apintHachuMotoChangeFlag		'中帳合営業所変更フラグ(0:変更なし、1:変更あり)
	Dim aplngNakaChoaiSettei
	Dim apExistsNakaChoaiFlag			'0：存在しない 1：存在する
	
	Dim aparrShiiresakiCD			'仕入先CD(配列)
	Dim aparrEigyosyoCD				'営業所CD(配列)
	Dim aparrHachusakiSentaku		'発注先選択(配列)
	Dim aparrShiiresakiKaijo		'仕入先解除(配列)
	
	'POSTされた値を取得
	'※JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
	'※無い場合、BASP21は不要です
On Error Resume Next
	'--------------------------------------------------------
	' 引継情報の設定
	'--------------------------------------------------------
	call asSetMeisaiRequestValue
	
On Error GoTo 0
	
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
	Call asMeisai_Search_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateHtml_MeisaiControl()
	
Sub asMeisai_Search_ajaxMain()

    Select Case CInt(Request("intShoriMode"))
    Case P_CON_SHORI_MODE_SEARCH    
    '◆検索実行時
		
		'関連設定の存在チェック
		if cint(apintRdoHachuMotoKbn) = 0 then
			'店舗-営業所関連データの存在チェック
			if afIsExistRelationTenpoEigyosyo() = false then
				exit sub
			end if
		else
			'営業所-営業所関連データの存在チェック
			if afIsExistRelationEigyosyoEigyosyo() = false then
				exit sub
			end if
		end if
		
		'ワークテーブル内のデータ事前削除
		if afDelWkData()=false then
			exit sub
		end if

		'ワークテーブルに検索結果を登録
		if afCreateWkData()=false then
			exit sub
		end if
		
		'明細画面表示用データ取得
		if afGetWkData()=false then
			exit sub
		end if
		
		'中帳合存在チェック
		if cfIsExistHacchuMotoShiiresakiList_TN(aplngLogonShiiresakiCd,apintLogonEigyoshoCd,apblnConst_DebugMode) then
		'存在する場合のみ
			apExistsNakaChoaiFlag = 1
			'中帳合設定情報取得
			if afGetNakaChoaiSettei() = false then
				exit sub
			end if
			
			if clng(aplngNakaChoaiSettei) <> 0 then
				'発注ルートとなる<中帳合営業所CD>を取得
				if afGetNakaChyoaiEigyosyoCode()=false then
					exit sub
				end if	
			end if
		else
			apExistsNakaChoaiFlag = 0
		end if
	
    Case P_CON_SHORI_MODE_PAGE_MOVE
    '◆ページ遷移/表示件数変更時
    	
    	'ワーク更新処理
    	if afUpdWkData()=false then
    		exit sub
    	end if
    
		'明細画面表示用データ取得
		if afGetWkData()=false then
			exit sub
		end if
	
	Case P_CON_SHORI_MODE_UPDATE
	'◆更新実行処理
		
		'ワーク更新処理
    	if afUpdWkData()=false then
    		exit sub
    	end if
		
    	'基本設定解除かつ未締データ仕入先取得
    	if afGetSentakuKaijoAndMishimeDataShiiresaki() = false then
			exit sub
		end if
		
		'実テーブル登録処理
    	if afUpdMasterDataControl()=false then
    		exit sub
    	end if
    			
    End Select
    
On Error GoTo 0
	
End Sub
	
'************************************************************************
'*  関数名      : asSetMeisaiRequestValue
'*  機能概要    : 引き継ぎ値を変数にセットする
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Sub asSetMeisaiRequestValue()
	on error resume next
	
	'■共通
    apstrSessionId  = Session.SessionID	
	apstrLogName                = cfRequestToCStr("strLogName")
	aplngRcdNumber              = cfRequestToCInt("lngMeisai_RcdNumber",0)
    apintSelPage                = cfRequestToCInt("intSelPage",1)
	'ワーク作成日時セット
	apstrWkCreateDateTime 		= cfRequestToCStr("hidstrWkCreateDateTime")

	
    Select Case CInt(Request("intShoriMode"))
    Case P_CON_SHORI_MODE_SEARCH    
    '◆検索実行時
		apintRdoHachuMotoKbn        		= cfRequestToCInt("hidHachuMotoKbn",0)
		aplngSelKigyoCode           		= request("selKigyoCode")
		aplngSelTenpoCode           		= request("selTenpoCode")
		aplngSelNakaCyoaiCode       		= request("selNakaCyoaiCode")
		apintRdoShiiresaki          		= cfRequestToCInt("rdoShiiresaki", 0)
		apstrShiiresakiCodeFrom     		= cfRequestToCStr("txtShiiresakiCodeFrom")
		apstrShiiresakiCodeTo       		= cfRequestToCStr("txtShiiresakiCodeTo")
		apstrhidShiiresakiCodeMulti			= Replace(Replace(cfRequestToCStr("hidShiiresakiCodeMulti"), vbCrLf, vbLf), vbCr, vbLf)
		Set objBASP = Server.CreateObject("BASP21")
		apstrShiiresakiMeisho       		= cfRequestToCStrWithBASP("hidShiiresakiMeisho", objBASP)
		apstrSelKigyoMei            		= cfRequestToCStrWithBASP("selKigyoMei", objBASP)
		apstrSelTenpoMei            		= cfRequestToCStrWithBASP("selTenpoMei", objBASP)
		apstrSelNakaCyoaiMei                = cfRequestToCStrWithBASP("selNakaCyoaiMei", objBASP)
		Set objBASP = Nothing
		apintHachusakiEigyosyoSentakuKbn    = cfRequestToCInt("rdoHachusakiEigyosyoSentakuKbn", 0)
		apintMeisai_MaxCount_Meisai 		= cfRequestToCInt("selMeisai_MaxCount", P_CON_MAX_COUNT_DEFAULT)
		
    Case P_CON_SHORI_MODE_PAGE_MOVE
    '◆ページ遷移/表示件数変更時
    	apintRcdCount         				= cint(request("intMeisai_RcdCount"))
    	apintGyoNoFrom        				= cint(request("intGyoNoFrom"))
    	apintGyoNoTo          				= cint(request("intGyoNoTo"))
		apintMeisai_MaxCount_Meisai         = cfRequestToCInt("selMeisai_MaxCount_Meisai", P_CON_MAX_COUNT_DEFAULT)	'表示件数
    	aparrShiiresakiCD 					= split(request("lngShiiresakiCDCsv"),",")		'仕入先CD
    	aparrEigyosyoCD 					= split(request("intEigyosyoCDCsv"),",")		'営業所CD
    	aparrHachusakiSentaku 				= split(request("intHachusakiSentakuCsv"),",")	'発注先選択
    	aparrShiiresakiKaijo				= split(request("intShiiresakiKaijoCsv"),",")	'仕入先解除
    Case P_CON_SHORI_MODE_UPDATE
    '◆更新画像押下時
		apintRdoHachuMotoKbn        		= cfRequestToCInt("hidHachuMotoKbn",0)
    	apintRcdCount         				= cint(request("intMeisai_RcdCount"))
    	aparrShiiresakiCD 					= split(request("lngShiiresakiCDCsv"),",")		'仕入先CD
    	aparrEigyosyoCD 					= split(request("intEigyosyoCDCsv"),",")		'営業所CD
    	aparrHachusakiSentaku 				= split(request("intHachusakiSentakuCsv"),",")	'発注先選択
    	aparrShiiresakiKaijo				= split(request("intShiiresakiKaijoCsv"),",")	'仕入先解除
    	
		aplngSelKigyoCode           		= request("selKigyoCode")
		aplngSelTenpoCode           		= request("selTenpoCode")
		aplngSelNakaCyoaiCode       		= request("selNakaCyoaiCode")
		apintSelNakaCyoaiEigyosyoCode       = request("selHachuMotoEigyosyo")
		apintHachuMotoChangeFlag			= request("hidHachuMotoChangeFlag")
    End Select
End Sub

'************************************************************************
'*  関数名      : afIsExistRelationTenpoEigyosyo
'*  機能概要    : 店舗-営業所関連データの存在チェック
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Function afIsExistRelationTenpoEigyosyo()
    Dim xSql
	Dim xParameterList

    afIsExistRelationTenpoEigyosyo = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT * FROM M_仕入先営業所設定 "
	xSql = xSql & " WHERE "
	xSql = xSql & " 	      企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)      	'選択企業CD	
	xSql = xSql & " 	  AND 店舗CD = ? "
    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)      	'選択店舗CD	
	xSql = xSql & "       AND 仕入先CD = ?"
   	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   	'仕入先CD
	xSql = xSql & "       AND 営業所CD = ? "
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)      '営業所CD		

	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistRelationTenpoEigyosyo(meisai_ajax_search_vbs.asp)", Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG
		xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Set xParameterList = Nothing
        Exit Function
	Case SQL_DATA_NONE
		xintKensaku = P_CON_TENPO_EIGYOSYO_RELATION_DATA_NONE
		Set xParameterList = Nothing
        Exit Function
	End Select
	
	Set xParameterList = Nothing	

    afIsExistRelationTenpoEigyosyo = True
    
End Function

'************************************************************************
'*  関数名      : afIsExistRelationEigyosyoEigyosyo
'*  機能概要    : 営業所-営業所関連データの存在チェック
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Function afIsExistRelationEigyosyoEigyosyo()
    Dim xSql
	Dim xParameterList

    afIsExistRelationEigyosyoEigyosyo = False
    
    on error resume next

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT * FROM M_仕入先発注_営業所関連 "
	xSql = xSql & " WHERE "
	xSql = xSql & " 	      発注元仕入先CD = ? "
   	Call xParameterList.AddNumeric(aplngSelNakaCyoaiCode, 8, 0)   	'選択中帳合仕入先CD
	xSql = xSql & "       AND 発注先仕入先CD = ?"
   	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   	'発注先仕入先CD
	xSql = xSql & "       AND 発注先営業所CD = ? "
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)      '発注先営業所CD		

	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistRelationEigyosyoEigyosyo(meisai_ajax_search_vbs.asp)", Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG
		xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Set xParameterList = Nothing
        Exit Function
	Case SQL_DATA_NONE
		xintKensaku = P_CON_EIGYOSYO_EIGYOSYO_RELATION_DATA_NONE
		Set xParameterList = Nothing
        Exit Function
	End Select
	
	Set xParameterList = Nothing	

    afIsExistRelationEigyosyoEigyosyo = True
    
End Function

function afDelWkData()
'************************************************************************
'*	ファイル名	: Sub afDelWkData
'*	版数		: 001
'*	機能概要	: ワーク削除
'*	備考		:
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afDelWkData = False

	on error resume next


	Set xParameterList = New ParameterList
	
	'■業態登録
	xSql = ""
	xSql = xSql & "DELETE FROM "
	xSql = xSql & " WTM_発注先営業所選択"
	xSql = xSql & "  WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "  AND 作成日時 = ?"	
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelWkData(meisai_ajax_search_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
			xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	afDelWkData = true
	
end function

function afCreateWkData
'************************************************************************
'*	ファイル名	: Sub afCreateWkData
'*	版数		: 001
'*	機能概要	: ワーク作成
'*	備考		:
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx
Dim xShiiresakiCodeMultiTbl

	afCreateWkData = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " INSERT INTO [WTM_発注先営業所選択] "
	xSql = xSql & "            ([SESSIONID] "
	xSql = xSql & "            ,[作成日時] "
	xSql = xSql & "            ,[発注先仕入先CD] "
	xSql = xSql & "            ,[発注先営業所CD] "
	xSql = xSql & "            ,[表示仕入先CD] "
	xSql = xSql & "            ,[仕入先名] "
	xSql = xSql & "            ,[営業所名] "
	xSql = xSql & "            ,[基本発注先フラグ] "
	xSql = xSql & "            ,[選択フラグ] "
	xSql = xSql & "            ,[変更フラグ] "
	xSql = xSql & "            ,[表示順]) "
	
	xSql = xSql & " SELECT  "
	xSql = xSql & "  ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & " ,? "
	Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & " ,M_仕入先発注_仕入先関連.発注先仕入先CD "
	xSql = xSql & " ,M_仕入先発注_営業所関連.発注先営業所CD "
	xSql = xSql & " ,ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注先仕入先CD) "		'表示取引仕入先CD
	xSql = xSql & " ,M_仕入先.仕入先名称 "							'取引仕入先名
	xSql = xSql & " ,M_仕入先営業所.営業所名称 "					'取引営業所名
	xSql = xSql & " ,CASE WHEN ALIAS_基本発注先営業所.発注先営業所CD = M_仕入先発注_営業所関連.発注先営業所CD THEN 1 ELSE 0 END "	'基本発注先フラグ
	xSql = xSql & " ,CASE WHEN ALIAS_発注不可フラグ.発注元仕入先CD IS NULL THEN (CASE WHEN ALIAS_店舗別発注先営業所.発注元仕入先CD IS NOT NULL THEN (CASE WHEN ALIAS_店舗別発注先営業所.発注先営業所CD = M_仕入先発注_営業所関連.発注先営業所CD THEN 1 ELSE 0 END) ELSE (CASE WHEN ALIAS_基本発注先営業所.発注先営業所CD = M_仕入先発注_営業所関連.発注先営業所CD THEN 1 ELSE 0 END) END) ELSE 0 END "
	xSql = xSql & " ,0 "
	xSql = xSql & " ,row_number() over(order by ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注先仕入先CD),M_仕入先営業所.営業所CD) "
	xSql = xSql & " FROM M_仕入先発注_仕入先関連 "
	xSql = xSql & " INNER JOIN M_仕入先営業所 "
	xSql = xSql & " ON M_仕入先営業所.仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
	xSql = xSql & " INNER JOIN M_仕入先発注_営業所関連 "
	xSql = xSql & "        ON M_仕入先発注_仕入先関連.発注元仕入先CD = M_仕入先発注_営業所関連.発注元仕入先CD "
	xSql = xSql & "       AND M_仕入先発注_営業所関連.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)      	'営業所CD		
	xSql = xSql & " 	  AND M_仕入先発注_仕入先関連.発注先仕入先CD = M_仕入先発注_営業所関連.発注先仕入先CD "
	xSql = xSql & " 	  AND M_仕入先営業所.営業所CD = M_仕入先発注_営業所関連.発注先営業所CD "
	xSql = xSql & " LEFT JOIN M_仕入先発注_発注先選択 AS ALIAS_基本発注先営業所 "
	xSql = xSql & "        ON ALIAS_基本発注先営業所.発注元仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
	xSql = xSql & "       AND ALIAS_基本発注先営業所.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)      	'営業所CD		
	xSql = xSql & " 	  AND ALIAS_基本発注先営業所.発注先仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
	xSql = xSql & " 	  AND ALIAS_基本発注先営業所.納品先企業CD = 0 "
	xSql = xSql & " 	  AND ALIAS_基本発注先営業所.納品先店舗CD = 0 "
	xSql = xSql & " 	  AND ALIAS_基本発注先営業所.発注不可フラグ = 0 "
	xSql = xSql & " LEFT JOIN M_仕入先発注_発注先選択 AS ALIAS_店舗別発注先営業所 "
	xSql = xSql & "        ON ALIAS_店舗別発注先営業所.発注元仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
	xSql = xSql & "       AND ALIAS_店舗別発注先営業所.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)      	'営業所CD		
	xSql = xSql & " 	  AND ALIAS_店舗別発注先営業所.発注先仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
	xSql = xSql & " 	  AND ALIAS_店舗別発注先営業所.納品先企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)      	'選択企業CD	
	xSql = xSql & " 	  AND ALIAS_店舗別発注先営業所.納品先店舗CD = ? "
    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)      	'選択店舗CD	
	xSql = xSql & " 	  AND ALIAS_店舗別発注先営業所.発注不可フラグ = 0 "
	xSql = xSql & " LEFT JOIN M_仕入先発注_発注先選択 AS ALIAS_発注不可フラグ "
	xSql = xSql & "        ON ALIAS_発注不可フラグ.発注元仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
	xSql = xSql & "       AND ALIAS_発注不可フラグ.発注元営業所CD = ? "
    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)      	'営業所CD		
	xSql = xSql & " 	  AND ALIAS_発注不可フラグ.発注先仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
	xSql = xSql & " 	  AND ALIAS_発注不可フラグ.納品先企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)      	'選択企業CD	
	xSql = xSql & " 	  AND ALIAS_発注不可フラグ.納品先店舗CD = ? "
    Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)      	'選択店舗CD	
	xSql = xSql & " 	  AND ALIAS_発注不可フラグ.発注不可フラグ = 1 "
	xSql = xSql & " LEFT JOIN M_仕入先 "
	xSql = xSql & "        ON M_仕入先発注_仕入先関連.発注先仕入先CD = M_仕入先.仕入先CD "
	xSql = xSql & " LEFT JOIN M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先 "
	xSql = xSql & "        ON M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
	xSql = xSql & " 	  AND M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
	xSql = xSql & " 	   "
	xSql = xSql & " WHERE M_仕入先発注_仕入先関連.発注元仕入先CD = ?"
   	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   '仕入先CD
	
	'発注先仕入先CD
	select case apintRdoShiiresaki
		case P_CON_SEARCH_KUBUN_CODE_SINGLE
		'値指定
			if apstrShiiresakiCodeFrom <> "" then
				xSql = xSql & " AND ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注先仕入先CD) = ?"
				Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)   '仕入先CDFrom
			end if
		case P_CON_SEARCH_KUBUN_CODE_MULTI
		'複数指定
			if apstrhidShiiresakiCodeMulti <> "" then
				xShiiresakiCodeMultiTbl = Split(apstrhidShiiresakiCodeMulti, vbLf)
				for xIdx = 0 to ubound(xShiiresakiCodeMultiTbl)
					if xIdx=0 then
						xSql = xSql & " AND ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注先仕入先CD) in (?"
					else
						xSql = xSql & ",?"
					end if
					Call xParameterList.AddVarchar(trim(xShiiresakiCodeMultiTbl(xIdx)), 20)	'仕入先CDMulti
				next
				xSql = xSql & ") "
			end if
		case P_CON_SEARCH_KUBUN_CODE_FORWARD
		'前方一致
			if apstrShiiresakiCodeFrom <> "" then
				xSql = xSql & " AND ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注先仕入先CD) like ?"
				Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom & "%", 20)	'仕入先CDFrom
			end if
		case P_CON_SEARCH_KUBUN_CODE_RANGE
		'範囲指定
			if apstrShiiresakiCodeFrom <> "" and apstrShiiresakiCodeTo <> "" then
				xSql = xSql & " AND ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注先仕入先CD) between ? and ?"
				Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)   '仕入先CDFrom
				Call xParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)     '仕入先CDTo
			else
				if apstrShiiresakiCodeFrom <> "" then
					xSql = xSql & " AND ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注先仕入先CD) >= ? "
					Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)   '仕入先CDFrom
				else
					if apstrShiiresakiCodeTo <> "" then
						xSql = xSql & " AND ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注先仕入先CD) <= ? "
						Call xParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)     '仕入先CDTo
					end if
				end if
			end if
	end select
	
	'仕入先名称
	if apstrShiiresakiMeisho <> "" then
		xSql = xSql & " AND ("
		xSql = xSql & " M_仕入先.仕入先名称 like ? "
		Call xParameterList.AddVarchar("%" & apstrShiiresakiMeisho & "%", 52)
		xSql = xSql & " OR M_仕入先.仕入先ｶﾅ名称 like ? "
		Call xParameterList.AddVarchar("%" & apstrShiiresakiMeisho & "%", 52)
		xSql = xSql & " OR M_仕入先.仕入先略称 like ? "
		Call xParameterList.AddVarchar("%" & apstrShiiresakiMeisho & "%", 52)
		xSql = xSql & " ) "
	end if
	
	'発注先営業所選択
	select case apintHachusakiEigyosyoSentakuKbn
		case P_CON_HACHUSAKI_EIGYOSYO_SENTAKU_EXISTS
		'選択有り
			xSql = xSql & " AND (ALIAS_発注不可フラグ.発注元仕入先CD IS NULL AND (ALIAS_基本発注先営業所.発注先仕入先CD IS NOT NULL OR ALIAS_店舗別発注先営業所.発注元仕入先CD IS NOT NULL)) "
		case P_CON_HACHUSAKI_EIGYOSYO_SENTAKU_NONE
		'選択無し
			xSql = xSql & " AND (ALIAS_発注不可フラグ.発注元仕入先CD IS NOT NULL OR (ALIAS_基本発注先営業所.発注先仕入先CD IS NULL AND ALIAS_店舗別発注先営業所.発注元仕入先CD IS NULL)) "
		case P_CON_HACHUSAKI_EIGYOSYO_SENTAKU_ALL
		'全て
	end select
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afCreateWkData(meisai_ajax_search_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
			Exit Function
		End If
	End If
	
	Set xParameterList = Nothing
		
	afCreateWkData = true
end function	
	
function afGetWkData()
'************************************************************************
'*	ファイル名	: Sub afGetWkData
'*	版数		: 001
'*	機能概要	: 明細画面表示用データ取得
'*	備考		:
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
    Dim xSql
	Dim xParameterList
    Dim xPageHoukou         '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
    Dim xRcdNumber
	Dim xIdx
	Dim xDataCount

on error resume next

    afGetWkData = False    
    
    xPageHoukou   = cfRequestToCInt("intMeisai_PageHoukou",0)
    
	Set xParameterList = New ParameterList

    xSql = ""
	xSql = xSql & " SELECT WTM_発注先営業所選択.[発注先仕入先CD] "
	xSql = xSql & "       ,[発注先営業所CD] "
	xSql = xSql & "       ,[表示仕入先CD] "
	xSql = xSql & "       ,[仕入先名] "
	xSql = xSql & "       ,[営業所名] "
	xSql = xSql & "       ,[基本発注先フラグ] "
	xSql = xSql & "       ,[選択フラグ] "
	xSql = xSql & "       ,[変更フラグ] "
	xSql = xSql & "       ,[表示順] "
	xSql = xSql & "       ,CASE WHEN 仕入先選択存在テーブル.発注先仕入先CD IS NOT NULL THEN 1 ELSE 0 END "
	xSql = xSql & "   FROM [WTM_発注先営業所選択] "
	xSql = xSql & "   LEFT JOIN  "
	xSql = xSql & "   (SELECT 発注先仕入先CD "
	xSql = xSql & "    FROM WTM_発注先営業所選択 "
	xSql = xSql & "    WHERE SESSIONID = ? "
	xSql = xSql & "      AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
	xSql = xSql & " 	 AND 選択フラグ = 1 "
	xSql = xSql & "    GROUP BY 発注先仕入先CD "
	xSql = xSql & "   ) AS 仕入先選択存在テーブル "
	xSql = xSql & "  ON WTM_発注先営業所選択.発注先仕入先CD=仕入先選択存在テーブル.発注先仕入先CD "
	
	xSql = xSql & "  WHERE SESSIONID = ?"
	xSql = xSql & "    AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
    if CInt(Request("intShoriMode")) <> P_CON_SHORI_MODE_SEARCH then
		xSql = xSql & "    AND 表示順 between ? and ?"
		Call xParameterList.AddNumeric(apintGyoNoFrom, 4, 0)
		Call xParameterList.AddNumeric(apintGyoNoTo, 4, 0)
	end if
	
	xSql = xSql & " ORDER BY 表示順"
	
	
	apintMeisai_SqlResult = cfMkSearchTbl_Param(xSql, xParameterList, xPageHoukou, apintMeisai_MaxCount_Meisai, xRcdNumber, xDataCount, aparrMeisaiData, "afGetWkData(meisai_ajax_search_vbs.asp)", Request("strLogName"), apblnConst_DebugMode)
	Set xParameterList = Nothing
	Select Case apintMeisai_SqlResult
	Case SQL_NG
        xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        Exit Function
	Case SQL_DATA_NONE
		xintKensaku = P_CON_MEISAI_KENSAKU_NONE
        Exit Function
	End Select
	
	xintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
	if CInt(Request("intShoriMode")) = P_CON_SHORI_MODE_SEARCH then
		apintRcdCount = xDataCount
	end if

    afGetWkData = True
End Function


function afGetNakaChyoaiEigyosyoCode()
'************************************************************************
'*	ファイル名	: Sub afGetNakaChyoaiEigyosyoCode
'*	版数		: 001
'*	機能概要	: 発注ルートとなる<中帳合営業所CD>を取得
'*	備考		:
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xResult

on error resume next

    afGetNakaChyoaiEigyosyoCode = False    
    
    xPageHoukou   = cfRequestToCInt("intMeisai_PageHoukou",0)
    
	Set xParameterList = New ParameterList

    xSql = ""
	xSql = xSql & " SELECT 営業所CD "
	xSql = xSql & "   FROM M_仕入先営業所設定 "
	
	xSql = xSql & " WHERE 企業CD = ?"
   	Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)   '選択企業CD
	xSql = xSql & "   AND 店舗CD = ?"
   	Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)   '選択店舗CD
	xSql = xSql & "   AND 仕入先CD = ?"
   	Call xParameterList.AddNumeric(aplngNakaChoaiSettei, 8, 0)   '選択中帳合仕入先CD
	
	xResult = cfGetSearchData_Param(xSql, xParameterList, apintNakaCyoaiEigyosyoCode, "afGetNakaChyoaiEigyosyoCode(meisai_ajax_search_vbs.asp)", Request("strLogName"), apblnConst_DebugMode)
	Set xParameterList = Nothing
	Select Case xResult
	Case SQL_NG
        xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        Exit Function
	End Select
	

    afGetNakaChyoaiEigyosyoCode = True
End Function

	
Sub asCreateHtml_MeisaiControl()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiControl()
'*  機能概要    : 明細画面のHTML出力判断
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************

on error resume next

	Response.Clear()
	Select Case xintKensaku
		Case P_CON_MEISAI_KENSAKU_ERROR			'エラー発生
			Response.Write("err")
		Case P_CON_MEISAI_KENSAKU_NONE			'検索結果無し
			Response.Write("data_none")
		Case P_CON_MEISAI_UPDATE_DATA_NONE		'更新データ無し
			Response.Write("update_data_none")
		Case P_CON_MEISAI_OTHER_UPDATE_ERROR	'他ユーザ更新
			Response.Write("other_update")
		Case P_CON_MEISAI_KENSAKU_SUCCESS		'検索成功
		
		    Select Case CInt(Request("intShoriMode"))
			    Case P_CON_SHORI_MODE_SEARCH    
			    '◆検索実行時
					Call asCreateHtml_Meisai_HachuRoute()
					Call asCreateHtml_Meisai_Search()
					
			    Case P_CON_SHORI_MODE_PAGE_MOVE
			    '◆ページ遷移/表示件数変更時
					Call asCreateHtml_Meisai_Search()
				
				Case P_CON_SHORI_MODE_UPDATE
				'◆更新実行完了
					Call asCreateHtml_UpdateResult()
							    
		    End Select
		Case Else
			call asCreateHtml_Error(xintKensaku)
	End Select
end sub

function afUpdMasterDataControl()
'************************************************************************
'*	ファイル名	: Sub afUpdMasterDataControl
'*	版数		: 001
'*	機能概要	: マスタ登録処理コントロール
'*	備考		:
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'*              : Rev 14.6.24 選択営業所解除かつ未締データ存在時、メッセージ表示対応 by tamura
'************************************************************************

	on error resume next

	afUpdMasterDataControl = False

	'●●●トランザクション●●●
	objConn.BeginTrans
	
	'●●履歴テーブル登録処理
	'◆履歴_基本発注先データを登録	
	if afInsertHistoryHachusakiSentaku() = false then
		objConn.RollbackTrans
		exit function
	end if	
	
	'●●マスタ削除処理	
	if apintRdoHachuMotoKbn = 0 or apintHachuMotoChangeFlag = 1 then
	'納品先と同じ場合 もしくは、 中帳合が変更された場合、下記を行う
		'◆仕入先営業所設定を削除
		if afDelShiiresakiEigyosyoSettei() = false then
			objConn.RollbackTrans
			exit function
		end if
	end if
	
	'◆仕入先発注_発注先選択を削除
	if afDelHachuSakiSentaku() = false then
		objConn.RollbackTrans
		exit function
	end if
	
	'●●マスタ登録処理
	'◆発注不可のデータを登録する
	if afInsertHachuSakiSentakuHachuFuka() = false then
		objConn.RollbackTrans
		exit function
	end if
	
	'◆店舗別発注選択のデータを登録する
	if afInsertHachuSakiSentaku() = false then
		objConn.RollbackTrans
		exit function
	end if
	
	if apintRdoHachuMotoKbn = 1 and apintHachuMotoChangeFlag = 1 then
	'発注元区分が納品先と異なる かつ 中帳合営業所が変更された場合
		'◆店舗と中帳合営業所の関連付けを設定する(DELETE - INSERT)
		if afDelInsEigyosyoSettei() = false then
			objConn.RollbackTrans
			exit function
		end if
	end if

	
	'●●●コミット●●●
	objConn.CommitTrans
	
	xintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
	
	afUpdMasterDataControl = true
	
end function

'************************************************************************
'*  関数名      : afGetNakaChoaiSettei
'*  機能概要    : 中帳合設定情報取得
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Function afGetNakaChoaiSettei()
    Dim xSql
	Dim xParameterList
	Dim xResult

    afGetNakaChoaiSettei = False

    on error resume next
    
	Set xParameterList = New ParameterList

    xSql = ""
	xSql = xSql & " SELECT 発注元仕入先CD "
	xSql = xSql & "   FROM M_仕入先発注_発注先選択 "
	
	xSql = xSql & " WHERE 納品先企業CD = ?"
   	Call xParameterList.AddNumeric(aplngSelKigyoCode, 8, 0)   '選択企業CD
	xSql = xSql & "   AND 納品先店舗CD = ?"
   	Call xParameterList.AddNumeric(aplngSelTenpoCode, 4, 0)   '選択店舗CD
	xSql = xSql & "   AND 発注先仕入先CD = ?"
   	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)   	'仕入先CD
	xSql = xSql & "   AND 発注先営業所CD = ?"
   	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)   	'営業所CD
	
	xResult = cfGetSearchData_Param(xSql, xParameterList, aplngNakaChoaiSettei, "afGetNakaChoaiSettei(meisai_ajax_search_vbs.asp)", Request("strLogName"), apblnConst_DebugMode)
	Set xParameterList = Nothing
	Select Case xResult
	Case SQL_NG
        Exit Function
    Case SQL_DATA_NONE
    	aplngNakaChoaiSettei = 0
	End Select

    afGetNakaChoaiSettei = True
End Function
%>

