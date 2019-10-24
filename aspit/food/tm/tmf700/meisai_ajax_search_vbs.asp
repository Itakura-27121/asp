<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf700/const.asp"-->
<!--#INCLUDE FILE="../tmf700/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf700/meisai_ajax_html.asp"-->
<!--#INCLUDE FILE="../tmf700/meisai_ajax_js.asp"-->
<!--#INCLUDE FILE="../tmf700/meisai_ajax_update_vbs.asp"-->
<!--#INCLUDE FILE="../tmf700/shime_pattern.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search_vbs.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
	'■変数宣言
	Dim aparrKihonSetteiData()				'基本設定初期値データ
    Dim aparrMeisaiData()           		'明細データ
    Dim apintMeisai_SqlResult				'明細データ取得結果
    Dim apintRcdCount               		'検索結果レコード数
    Dim aplngRcdNumber              		'レコード位置
    Dim apintGyoNoFrom              		'行番号開始位置
    Dim apintGyoNoTo                		'行番号終了位置
    Dim apintSelPage
	Dim apintMishimeShiiresakiDataCount		'基本発注先選択解除かつ未締データ有仕入先数
	Dim aparrMishimeShiiresakiData()		'基本発注先選択解除かつ未締データ有仕入先データ
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	Dim apstrSessionId
	Dim apintSetteiTaisyoKbn
	Dim apintRdoShiiresaki
	Dim apstrShiiresakiCodeFrom
	Dim apstrShiiresakiCodeTo
	Dim apstrhidShiiresakiCodeMulti
	Dim apstrShiiresakiMeisho
	Dim apstrEigyosyoMeisho
	Dim apstrEigyosyoJyusyo
	Dim apintTorihikiSetteiKbn
	Dim apintMeisai_MaxCount_Meisai
	

	Dim xWidthEigyousyoNm
	Dim xWidthKihonHachuSaki
	Dim xWidthTorihikiSettei
	Dim xWidthHachusyoSoshinhoho
	Dim xWidthKihonSetteiHanei
	Dim xWidthHachubi
	Dim xWidthHachujikan
	Dim xWidthSyukujitusettei
	Dim xWidthTyosei
	
	Dim xWidthHeader
	Dim xWidthHeaderKotei
	Dim xWidthHeaderScroll
	
	'◆画面情報更新用
	Dim aplngMeisaiCount			'画面表示明細行数
	Dim aparrGyoNo					'行番号(配列)
	Dim aparrShiiresakiCD			'仕入先CD(配列)
	Dim aparrEigyosyoCD				'営業所CD(配列)
	Dim aparrTorihikiSettei			'取引設定(配列)
	Dim aparrSoshinhoho				'発注送信方法(配列)
	Dim aparrUpdateFlag				'更新フラグ(配列)
	'その他配列は、shime_pattern_select.asp の中
		
	'◆基本発注先更新用
	Dim aplngKihonUpdShiiresakiCD	'基本発注先設定仕入先CD
	Dim aplngKihonUpdEigyosyoCD		'基本発注先設定営業所CD
	Dim apstrKihonUpdEigyosyoMei	'基本発注先設定営業所名
	Dim aplngKihonUpdKubun			'基本発注先設定区分（1:設定のみ、2:解除＆設定、3:解除のみ）
	Dim apintScrollTop				'スクロール場所位置
	
	
On Error Resume Next
	
On Error GoTo 0
	'--------------------------------------------------------
	' 引継情報の設定
	'--------------------------------------------------------
	call asSetMeisaiRequestValue
	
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
	Call asMeisai_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateHtml_MeisaiControl()
	
Sub asMeisai_ajaxMain()
	'--------------------------------------------------------
	' データ取得処理を実行
	'--------------------------------------------------------
On Error Resume Next

    Select Case CInt(Request("intShoriMode"))
    Case P_CON_SHORI_MODE_SEARCH    
    '◆検索実行時
		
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
    	
    	'更新対象存在チェック
    	if afIsExistWkUpdateData() = false then
			exit sub
		end if
		
		if apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
		'◆設定対象 自社⇒発注先仕入先
	    	'基本設定解除かつ未締データ仕入先取得
	    	if afGetKihonKaijoAndMishimeDataShiiresaki() = false then
				exit sub
			end if
		end if
		
		'実テーブル登録処理
    	if afUpdMasterDataControl()=false then
    		exit sub
    	end if
    	
	Case P_CON_SHORI_MODE_UPDATE_KIHON
	'◆基本発注先更新実行処理
		
    	'ワーク更新処理
    	if afUpdWkData()=false then
    		exit sub
    	end if
    	
    	'ワーク更新処理
    	if afUpdWkDataKihonSettei()=false then
    		exit sub
    	end if
    	
		'明細画面表示用データ取得
		if afGetWkData()=false then
			exit sub
		end if
		
	Case P_CON_SHORI_MODE_UPDATE_PAGE_MOVE
	'◆更新実行ページ遷移処理
		
		'ワーク更新処理
    	if afUpdWkData()=false then
    		exit sub
    	end if
		
		if apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
		'◆設定対象 自社⇒発注先仕入先
	    	'基本設定解除かつ未締データ仕入先取得
	    	if afGetKihonKaijoAndMishimeDataShiiresaki() = false then
				exit sub
			end if
		end if
		
		'実テーブル登録処理
    	if afUpdMasterDataControl()=false then
    		exit sub
    	end if
    	
    	'ワークテーブルの変更フラグを0にする
    	if afUpdClearWkData()=false then
    		exit sub
    	end if
    	
		'明細画面表示用データ取得
		if afGetWkData()=false then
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
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Sub asSetMeisaiRequestValue()
	on error resume next
	
	'■共通
    apstrSessionId  = Session.SessionID	
	apstrLogName                = cfRequestToCStr("strLogName")
	apintSetteiTaisyoKbn        = cint(request("hidSetteiTaisyoKbn"))
	aplngRcdNumber              = cfRequestToCInt("lngMeisai_RcdNumber",0)
    apintSelPage                = cfRequestToCInt("intSelPage",1)
	
	
    Select Case CInt(Request("intShoriMode"))
    Case P_CON_SHORI_MODE_SEARCH    
    '◆検索実行時
		'ワーク作成日時セット
		apstrWkCreateDateTime = cfSetDatetime()
		
		Set objBASP = Server.CreateObject("BASP21")
		apintRdoShiiresaki          = cfRequestToCInt("rdoShiiresaki", 0)
		apstrShiiresakiCodeFrom     = cfRequestToCStr("txtShiiresakiCodeFrom")
		apstrShiiresakiCodeTo       = cfRequestToCStr("txtShiiresakiCodeTo")
		apstrhidShiiresakiCodeMulti	= Replace(Replace(cfRequestToCStr("hidShiiresakiCodeMulti"), vbCrLf, vbLf), vbCr, vbLf)
		apstrShiiresakiMeisho       = cfRequestToCStrWithBASP("hidShiiresakiMeisho", objBASP)
		apstrEigyosyoMeisho         = cfRequestToCStrWithBASP("hidEigyosyoMeisho", objBASP)
		apstrEigyosyoJyusyo         = cfRequestToCStrWithBASP("hidEigyosyoJyusyo", objBASP)
		apintTorihikiSetteiKbn      = cint(request("hidTorihikiSetteiKbn"))
		apintMeisai_MaxCount_Meisai = cfRequestToCInt("selMeisai_MaxCount", P_CON_MAX_COUNT_DEFAULT)
		Set objBASP = Nothing
		apintScrollTop              = 0
	
    Case P_CON_SHORI_MODE_PAGE_MOVE
    '◆ページ遷移/表示件数変更時
		'ワーク作成日時セット
		apstrWkCreateDateTime 				= cfRequestToCStr("hidstrWkCreateDateTime")
    	apintRcdCount         				= cint(request("intMeisai_RcdCount"))
    	apintGyoNoFrom        				= cint(request("intGyoNoFrom"))
    	apintGyoNoTo          				= cint(request("intGyoNoTo"))
		apintMeisai_MaxCount_Meisai         = cfRequestToCInt("selMeisai_MaxCount_Meisai", P_CON_MAX_COUNT_DEFAULT)	'表示件数
		aplngMeisaiCount 					= cint(request("intMeisaiCount"))				'画面表示明細行数
		
    	aparrGyoNo 							= split(request("intGyoNoCsv"),",")				'行番号
    	aparrShiiresakiCD 					= split(request("lngShiiresakiCDCsv"),",")		'仕入先CD
    	aparrEigyosyoCD 					= split(request("intEigyosyoCDCsv"),",")		'営業所CD
    	aparrTorihikiSettei 				= split(request("intChkTorihikiSetteiCsv"),",")	'取引設定
    	aparrSoshinhoho						= split(request("intSelSoshinhohoCsv"),",")		'発注送信方法
    	aparrHachubi0 						= split(request("strHachubi0Csv"),",")			'発注締日0
    	aparrHachubi1 						= split(request("strHachubi1Csv"),",")			'発注締日1
    	aparrHachubi2 						= split(request("strHachubi2Csv"),",")			'発注締日2
    	aparrHachubi3 						= split(request("strHachubi3Csv"),",")			'発注締日3
    	aparrHachubi4 						= split(request("strHachubi4Csv"),",")			'発注締日4
    	aparrHachubi5 						= split(request("strHachubi5Csv"),",")			'発注締日5
    	aparrHachubi6 						= split(request("strHachubi6Csv"),",")			'発注締日6
    	aparrHachujikan0 					= split(request("strHachujikan0Csv"),",")		'発注締時間0
    	aparrHachujikan1 					= split(request("strHachujikan1Csv"),",")		'発注締時間1
    	aparrHachujikan2 					= split(request("strHachujikan2Csv"),",")		'発注締時間2
    	aparrHachujikan3 					= split(request("strHachujikan3Csv"),",")		'発注締時間3
    	aparrHachujikan4 					= split(request("strHachujikan4Csv"),",")		'発注締時間4
    	aparrHachujikan5 					= split(request("strHachujikan5Csv"),",")		'発注締時間5
    	aparrHachujikan6 					= split(request("strHachujikan6Csv"),",")		'発注締時間6
    	aparrSyukujituHachuNohin 			= split(request("intChkSyukujituHachuNohinCsv"),",")		'祝日発注納品
    	aparrUpdateFlag 					= split(request("intUpdateFlagCsv"),",")		'更新対象フラグ
		apintScrollTop              = 0

    Case P_CON_SHORI_MODE_UPDATE
    '◆更新画像押下時
		apstrWkCreateDateTime 				= cfRequestToCStr("hidstrWkCreateDateTime")
    	apintRcdCount         				= cint(request("intMeisai_RcdCount"))
    	
		aplngMeisaiCount 					= cint(request("intMeisaiCount"))				'画面表示明細行数
    	aparrGyoNo 							= split(request("intGyoNoCsv"),",")				'行番号
    	aparrShiiresakiCD 					= split(request("lngShiiresakiCDCsv"),",")		'仕入先CD
    	aparrEigyosyoCD 					= split(request("intEigyosyoCDCsv"),",")		'営業所CD
    	aparrTorihikiSettei 				= split(request("intChkTorihikiSetteiCsv"),",")	'取引設定
    	aparrSoshinhoho						= split(request("intSelSoshinhohoCsv"),",")		'発注送信方法
    	aparrHachubi0 						= split(request("strHachubi0Csv"),",")			'発注締日0
    	aparrHachubi1 						= split(request("strHachubi1Csv"),",")			'発注締日1
    	aparrHachubi2 						= split(request("strHachubi2Csv"),",")			'発注締日2
    	aparrHachubi3 						= split(request("strHachubi3Csv"),",")			'発注締日3
    	aparrHachubi4 						= split(request("strHachubi4Csv"),",")			'発注締日4
    	aparrHachubi5 						= split(request("strHachubi5Csv"),",")			'発注締日5
    	aparrHachubi6 						= split(request("strHachubi6Csv"),",")			'発注締日6
    	aparrHachujikan0 					= split(request("strHachujikan0Csv"),",")		'発注締時間0
    	aparrHachujikan1 					= split(request("strHachujikan1Csv"),",")		'発注締時間1
    	aparrHachujikan2 					= split(request("strHachujikan2Csv"),",")		'発注締時間2
    	aparrHachujikan3 					= split(request("strHachujikan3Csv"),",")		'発注締時間3
    	aparrHachujikan4 					= split(request("strHachujikan4Csv"),",")		'発注締時間4
    	aparrHachujikan5 					= split(request("strHachujikan5Csv"),",")		'発注締時間5
    	aparrHachujikan6 					= split(request("strHachujikan6Csv"),",")		'発注締時間6
    	aparrSyukujituHachuNohin 			= split(request("intChkSyukujituHachuNohinCsv"),",")		'祝日発注納品
    	aparrUpdateFlag 					= split(request("intUpdateFlagCsv"),",")		'更新対象フラグ
		apintScrollTop              = 0
    
    Case P_CON_SHORI_MODE_UPDATE_KIHON
    '◆基本発注先変更時
		apstrWkCreateDateTime 				= cfRequestToCStr("hidstrWkCreateDateTime")
    	apintRcdCount         				= cint(request("intMeisai_RcdCount"))
    	apintGyoNoFrom        				= cint(request("intGyoNoFrom"))
    	apintGyoNoTo          				= cint(request("intGyoNoTo"))
		apintMeisai_MaxCount_Meisai         = cfRequestToCInt("selMeisai_MaxCount_Meisai", P_CON_MAX_COUNT_DEFAULT)	'表示件数
		
		aplngMeisaiCount 					= cint(request("intMeisaiCount"))				'画面表示明細行数
		
    	aparrGyoNo 							= split(request("intGyoNoCsv"),",")				'行番号
    	aparrShiiresakiCD 					= split(request("lngShiiresakiCDCsv"),",")		'仕入先CD
    	aparrEigyosyoCD 					= split(request("intEigyosyoCDCsv"),",")		'営業所CD
    	aparrTorihikiSettei 				= split(request("intChkTorihikiSetteiCsv"),",")	'取引設定
    	aparrSoshinhoho						= split(request("intSelSoshinhohoCsv"),",")		'発注送信方法
    	aparrHachubi0 						= split(request("strHachubi0Csv"),",")			'発注締日0
    	aparrHachubi1 						= split(request("strHachubi1Csv"),",")			'発注締日1
    	aparrHachubi2 						= split(request("strHachubi2Csv"),",")			'発注締日2
    	aparrHachubi3 						= split(request("strHachubi3Csv"),",")			'発注締日3
    	aparrHachubi4 						= split(request("strHachubi4Csv"),",")			'発注締日4
    	aparrHachubi5 						= split(request("strHachubi5Csv"),",")			'発注締日5
    	aparrHachubi6 						= split(request("strHachubi6Csv"),",")			'発注締日6
    	aparrHachujikan0 					= split(request("strHachujikan0Csv"),",")		'発注締時間0
    	aparrHachujikan1 					= split(request("strHachujikan1Csv"),",")		'発注締時間1
    	aparrHachujikan2 					= split(request("strHachujikan2Csv"),",")		'発注締時間2
    	aparrHachujikan3 					= split(request("strHachujikan3Csv"),",")		'発注締時間3
    	aparrHachujikan4 					= split(request("strHachujikan4Csv"),",")		'発注締時間4
    	aparrHachujikan5 					= split(request("strHachujikan5Csv"),",")		'発注締時間5
    	aparrHachujikan6 					= split(request("strHachujikan6Csv"),",")		'発注締時間6
    	aparrSyukujituHachuNohin 			= split(request("intChkSyukujituHachuNohinCsv"),",")		'祝日発注納品
    	aparrUpdateFlag 					= split(request("intUpdateFlagCsv"),",")		'更新対象フラグ
    
		aplngKihonUpdShiiresakiCD   		= clng(request("lngKihonUpdShiiresakiCD"))		'基本発注先設定仕入先CD
		aplngKihonUpdEigyosyoCD     		= cint(request("intKihonUpdEigyosyoCD"))		'基本発注先設定営業所CD
		aplngKihonUpdKubun          		= cint(request("intKihonSetteiKubun"))			'基本発注先設定区分（1:設定のみ、2:解除＆設定、3:解除のみ）
		Set objBASP = Server.CreateObject("BASP21")
		apstrKihonUpdEigyosyoMei    		= cfRequestToCStrWithBASP("intKihonUpdEigyosyoMei", objBASP)	'基本発注先設定営業所名
		Set objBASP = Nothing
		apintScrollTop              		= request("hidScrollTop")
		
    Case P_CON_SHORI_MODE_UPDATE_PAGE_MOVE
    '◆更新画像押下時
		apstrWkCreateDateTime 				= cfRequestToCStr("hidstrWkCreateDateTime")
    	apintRcdCount         				= cint(request("intMeisai_RcdCount"))
    	apintGyoNoFrom        				= cint(request("intGyoNoFrom"))
    	apintGyoNoTo          				= cint(request("intGyoNoTo"))
		apintMeisai_MaxCount_Meisai         = cfRequestToCInt("selMeisai_MaxCount_Meisai", P_CON_MAX_COUNT_DEFAULT)	'表示件数
    	
		aplngMeisaiCount 					= cint(request("intMeisaiCount"))				'画面表示明細行数
    	aparrGyoNo 							= split(request("intGyoNoCsv"),",")				'行番号
    	aparrShiiresakiCD 					= split(request("lngShiiresakiCDCsv"),",")		'仕入先CD
    	aparrEigyosyoCD 					= split(request("intEigyosyoCDCsv"),",")		'営業所CD
    	aparrTorihikiSettei 				= split(request("intChkTorihikiSetteiCsv"),",")	'取引設定
    	aparrSoshinhoho						= split(request("intSelSoshinhohoCsv"),",")		'発注送信方法
    	aparrHachubi0 						= split(request("strHachubi0Csv"),",")			'発注締日0
    	aparrHachubi1 						= split(request("strHachubi1Csv"),",")			'発注締日1
    	aparrHachubi2 						= split(request("strHachubi2Csv"),",")			'発注締日2
    	aparrHachubi3 						= split(request("strHachubi3Csv"),",")			'発注締日3
    	aparrHachubi4 						= split(request("strHachubi4Csv"),",")			'発注締日4
    	aparrHachubi5 						= split(request("strHachubi5Csv"),",")			'発注締日5
    	aparrHachubi6 						= split(request("strHachubi6Csv"),",")			'発注締日6
    	aparrHachujikan0 					= split(request("strHachujikan0Csv"),",")		'発注締時間0
    	aparrHachujikan1 					= split(request("strHachujikan1Csv"),",")		'発注締時間1
    	aparrHachujikan2 					= split(request("strHachujikan2Csv"),",")		'発注締時間2
    	aparrHachujikan3 					= split(request("strHachujikan3Csv"),",")		'発注締時間3
    	aparrHachujikan4 					= split(request("strHachujikan4Csv"),",")		'発注締時間4
    	aparrHachujikan5 					= split(request("strHachujikan5Csv"),",")		'発注締時間5
    	aparrHachujikan6 					= split(request("strHachujikan6Csv"),",")		'発注締時間6
    	aparrSyukujituHachuNohin 			= split(request("intChkSyukujituHachuNohinCsv"),",")		'祝日発注納品
    	aparrUpdateFlag 					= split(request("intUpdateFlagCsv"),",")		'更新対象フラグ
		apintScrollTop              		= 0

    End Select
    
	
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
	'◆設定対象 自社⇒発注先仕入先
		xWidthEigyousyoNm 			= 190
		xWidthKihonHachuSaki 		= 54
		xWidthTorihikiSettei 		= 38
		xWidthHachusyoSoshinhoho 	= 72
		xWidthKihonSetteiHanei	 	= 54
		xWidthHachubi 				= 74
		xWidthHachujikan 			= 64
		xWidthSyukujitusettei 		= 64
		
		xWidthTyosei = 0
		
		xWidthHeaderKotei = xWidthEigyousyoNm + xWidthKihonHachuSaki + xWidthTorihikiSettei + xWidthHachusyoSoshinhoho + xWidthKihonSetteiHanei
		xWidthHeader = xWidthEigyousyoNm + xWidthKihonHachuSaki + xWidthTorihikiSettei + xWidthHachusyoSoshinhoho + xWidthKihonSetteiHanei + (xWidthHachubi *7) + (xWidthHachujikan * 7) + xWidthSyukujitusettei + xWidthTyosei
		xWidthHeaderScroll = (xWidthHachubi *7) + (xWidthHachujikan * 7) + xWidthSyukujitusettei + 16
	else
	'◆設定対象 発注元仕入先⇒自社
		xWidthEigyousyoNm 			= 400
		xWidthTorihikiSettei 		= 80
		xWidthHachusyoSoshinhoho 	= 200
		
		xWidthTyosei = 0
		
		xWidthHeader = xWidthEigyousyoNm + xWidthTorihikiSettei + xWidthHachusyoSoshinhoho + xWidthTyosei

	
	end if
    
End Sub

function afDelWkData()
'************************************************************************
'*	ファイル名	: Sub afDelWkData
'*	版数		: 001
'*	機能概要	: ワーク削除
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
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
	xSql = xSql & " WTM_営業所間取引設定"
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
'*	機能概要	: 明細複数画面用ワーク作成
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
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
	
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
	'◆設定対象 自社⇒発注先仕入先
		xSql = xSql & "INSERT INTO WTM_営業所間取引設定 "
		xSql = xSql & "(SESSIONID"
		xSql = xSql & ",作成日時"
		xSql = xSql & ",行番号"
		xSql = xSql & ",取引仕入先CD"
		xSql = xSql & ",取引営業所CD"
		xSql = xSql & ",表示取引仕入先CD"
		xSql = xSql & ",取引仕入先名"
		xSql = xSql & ",取引営業所名"
		xSql = xSql & ",基本発注先営業所CD"
		xSql = xSql & ",基本発注先営業所名"
		xSql = xSql & ",取引設定フラグ"
		xSql = xSql & ",送信方法区分"
		xSql = xSql & ",日曜納品リードタイム"
		xSql = xSql & ",月曜納品リードタイム"
		xSql = xSql & ",火曜納品リードタイム"
		xSql = xSql & ",水曜納品リードタイム"
		xSql = xSql & ",木曜納品リードタイム"
		xSql = xSql & ",金曜納品リードタイム"
		xSql = xSql & ",土曜納品リードタイム"
		xSql = xSql & ",日曜発注締時間"
		xSql = xSql & ",月曜発注締時間"
		xSql = xSql & ",火曜発注締時間"
		xSql = xSql & ",水曜発注締時間"
		xSql = xSql & ",木曜発注締時間"
		xSql = xSql & ",金曜発注締時間"
		xSql = xSql & ",土曜発注締時間"
		xSql = xSql & ",祝日受注配送フラグ"
		xSql = xSql & ",基本発注先変更フラグ"
		xSql = xSql & ",取引設定変更フラグ)"
		xSql = xSql & " "

		xSql = xSql & " SELECT "
		xSql = xSql & " ? "		'SESSIONID
		Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
		xSql = xSql & ",? "		'作成日時
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		'行番号
		xSql = xSql & ",row_number() over(order by ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注先仕入先CD),M_仕入先営業所.営業所CD) "
		xSql = xSql & ",M_仕入先発注_仕入先関連.発注先仕入先CD "		'取引仕入先CD
		xSql = xSql & ",ISNULL(M_仕入先営業所.営業所CD,0) "				'取引営業所CD
		xSql = xSql & ",ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注先仕入先CD) "		'表示取引仕入先CD
		xSql = xSql & ",M_仕入先.仕入先名称 "							'取引仕入先名
		xSql = xSql & ",M_仕入先営業所.営業所名称 "						'取引営業所名
		xSql = xSql & ",M_仕入先発注_発注先選択.発注先営業所CD "		'基本発注先営業所CD
		xSql = xSql & ",発注先営業所.営業所名称 "						'基本発注先営業所名
		xSql = xSql & ",CASE WHEN M_仕入先発注_営業所関連.発注元仕入先CD IS NULL THEN 0 ELSE 1 END "		'取引設定フラグ
		xSql = xSql & ",M_仕入先発注_発注書送信方法.送信方法区分 "		'送信方法区分
		xSql = xSql & ",ISNULL(M_仕入先発注_締設定.日曜納品リードタイム,-1) "		'日曜納品リードタイム
		xSql = xSql & ",ISNULL(M_仕入先発注_締設定.月曜納品リードタイム,-1) "		'月曜納品リードタイム
		xSql = xSql & ",ISNULL(M_仕入先発注_締設定.火曜納品リードタイム,-1) "		'火曜納品リードタイム
		xSql = xSql & ",ISNULL(M_仕入先発注_締設定.水曜納品リードタイム,-1) "		'水曜納品リードタイム
		xSql = xSql & ",ISNULL(M_仕入先発注_締設定.木曜納品リードタイム,-1) "		'木曜納品リードタイム
		xSql = xSql & ",ISNULL(M_仕入先発注_締設定.金曜納品リードタイム,-1) "		'金曜納品リードタイム
		xSql = xSql & ",ISNULL(M_仕入先発注_締設定.土曜納品リードタイム,-1) "		'土曜納品リードタイム
		xSql = xSql & " ,(CASE WHEN ISNULL(M_仕入先発注_締設定.日曜発注締時間,'') = '' THEN '' ELSE (CASE WHEN M_仕入先発注_締設定.日曜発注締時間 > '04:00' THEN M_仕入先発注_締設定.日曜発注締時間 ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(M_仕入先発注_締設定.日曜発注締時間,1,2)) + 24)) + SUBSTRING(M_仕入先発注_締設定.日曜発注締時間,3,3)  END) END) "	'日曜発注締時間
		xSql = xSql & " ,(CASE WHEN ISNULL(M_仕入先発注_締設定.月曜発注締時間,'') = '' THEN '' ELSE (CASE WHEN M_仕入先発注_締設定.月曜発注締時間 > '04:00' THEN M_仕入先発注_締設定.月曜発注締時間 ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(M_仕入先発注_締設定.月曜発注締時間,1,2)) + 24)) + SUBSTRING(M_仕入先発注_締設定.月曜発注締時間,3,3)  END) END) "	'月曜発注締時間
		xSql = xSql & " ,(CASE WHEN ISNULL(M_仕入先発注_締設定.火曜発注締時間,'') = '' THEN '' ELSE (CASE WHEN M_仕入先発注_締設定.火曜発注締時間 > '04:00' THEN M_仕入先発注_締設定.火曜発注締時間 ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(M_仕入先発注_締設定.火曜発注締時間,1,2)) + 24)) + SUBSTRING(M_仕入先発注_締設定.火曜発注締時間,3,3)  END) END) "	'火曜発注締時間
		xSql = xSql & " ,(CASE WHEN ISNULL(M_仕入先発注_締設定.水曜発注締時間,'') = '' THEN '' ELSE (CASE WHEN M_仕入先発注_締設定.水曜発注締時間 > '04:00' THEN M_仕入先発注_締設定.水曜発注締時間 ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(M_仕入先発注_締設定.水曜発注締時間,1,2)) + 24)) + SUBSTRING(M_仕入先発注_締設定.水曜発注締時間,3,3)  END) END) "	'水曜発注締時間
		xSql = xSql & " ,(CASE WHEN ISNULL(M_仕入先発注_締設定.木曜発注締時間,'') = '' THEN '' ELSE (CASE WHEN M_仕入先発注_締設定.木曜発注締時間 > '04:00' THEN M_仕入先発注_締設定.木曜発注締時間 ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(M_仕入先発注_締設定.木曜発注締時間,1,2)) + 24)) + SUBSTRING(M_仕入先発注_締設定.木曜発注締時間,3,3)  END) END) "		'木曜発注締時間
		xSql = xSql & " ,(CASE WHEN ISNULL(M_仕入先発注_締設定.金曜発注締時間,'') = '' THEN '' ELSE (CASE WHEN M_仕入先発注_締設定.金曜発注締時間 > '04:00' THEN M_仕入先発注_締設定.金曜発注締時間 ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(M_仕入先発注_締設定.金曜発注締時間,1,2)) + 24)) + SUBSTRING(M_仕入先発注_締設定.金曜発注締時間,3,3)  END) END) "		'金曜発注締時間
		xSql = xSql & " ,(CASE WHEN ISNULL(M_仕入先発注_締設定.土曜発注締時間,'') = '' THEN '' ELSE (CASE WHEN M_仕入先発注_締設定.土曜発注締時間 > '04:00' THEN M_仕入先発注_締設定.土曜発注締時間 ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(M_仕入先発注_締設定.土曜発注締時間,1,2)) + 24)) + SUBSTRING(M_仕入先発注_締設定.土曜発注締時間,3,3)  END) END) "		'土曜発注締時間
		xSql = xSql & ",M_仕入先発注_締設定.祝日受注配送フラグ "	'祝日受注配送フラグ
		xSql = xSql & ",0 "		'基本発注先変更フラグ
		xSql = xSql & ",0 "		'取引設定変更フラグ
		
		xSql = xSql & " FROM M_仕入先発注_仕入先関連 "
		xSql = xSql & " INNER JOIN M_仕入先営業所 "
		xSql = xSql & " ON M_仕入先営業所.仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
		xSql = xSql & " LEFT JOIN M_仕入先発注_営業所関連 "
		xSql = xSql & " ON M_仕入先発注_営業所関連.発注先仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
		xSql = xSql & " AND M_仕入先発注_営業所関連.発注先営業所CD = (CASE WHEN M_仕入先営業所.営業所CD IS NULL THEN 0 ELSE M_仕入先営業所.営業所CD END) "
		xSql = xSql & " AND M_仕入先発注_営業所関連.発注元仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
		xSql = xSql & " AND M_仕入先発注_営業所関連.発注元営業所CD = ? "
    	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)      	'営業所CD		
		xSql = xSql & " LEFT JOIN M_仕入先発注_発注書送信方法 "
		xSql = xSql & " ON M_仕入先発注_発注書送信方法.発注先仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
		xSql = xSql & " AND M_仕入先発注_発注書送信方法.発注先営業所CD = (CASE WHEN M_仕入先営業所.営業所CD IS NULL THEN 0 ELSE M_仕入先営業所.営業所CD END) "
		xSql = xSql & " AND M_仕入先発注_発注書送信方法.発注元仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
		xSql = xSql & " AND M_仕入先発注_発注書送信方法.発注元営業所CD = ? "
    	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)      	'営業所CD    	
		xSql = xSql & " LEFT JOIN M_仕入先発注_締設定 "
		xSql = xSql & " ON M_仕入先発注_締設定.発注先仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
		xSql = xSql & " AND M_仕入先発注_締設定.発注先営業所CD = (CASE WHEN M_仕入先営業所.営業所CD IS NULL THEN 0 ELSE M_仕入先営業所.営業所CD END) "
		xSql = xSql & " AND M_仕入先発注_締設定.発注元仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
		xSql = xSql & " AND M_仕入先発注_締設定.発注元営業所CD = ? "
    	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)      	'営業所CD
		xSql = xSql & " LEFT JOIN M_仕入先発注_発注先選択 "
		xSql = xSql & " ON M_仕入先発注_発注先選択.発注先仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
		xSql = xSql & " AND M_仕入先発注_発注先選択.発注元仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
		xSql = xSql & " AND M_仕入先発注_発注先選択.発注元営業所CD = ? "
    	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)      	'営業所CD
		xSql = xSql & " AND M_仕入先発注_発注先選択.納品先企業CD = 0 "
		xSql = xSql & " AND M_仕入先発注_発注先選択.納品先店舗CD = 0 "
		xSql = xSql & " AND M_仕入先発注_発注先選択.発注不可フラグ = 0 "
		xSql = xSql & " LEFT JOIN M_仕入先営業所 AS 発注先営業所 "
		xSql = xSql & " ON 発注先営業所.仕入先CD = M_仕入先発注_発注先選択.発注先仕入先CD "
		xSql = xSql & " AND (CASE WHEN 発注先営業所.営業所CD IS NULL THEN 0 ELSE 発注先営業所.営業所CD END) = M_仕入先発注_発注先選択.発注先営業所CD "
		xSql = xSql & " LEFT JOIN M_仕入先 "
		xSql = xSql & " ON M_仕入先.仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
		xSql = xSql & " LEFT JOIN M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先 "
		xSql = xSql & " ON M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
		xSql = xSql & " AND M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
		xSql = xSql & " WHERE M_仕入先発注_仕入先関連.発注元仕入先CD = ?"
    	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
    	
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
		
		
		'取引設定
		select case apintTorihikiSetteiKbn
			case P_CON_SEARCH_KUBUN_TORIHIKISETTEI_EXISTS
			'有り
				xSql = xSql & " AND M_仕入先発注_営業所関連.発注先仕入先CD IS NOT NULL "
			case P_CON_SEARCH_KUBUN_TORIHIKISETTEI_NONE
			'無し
				xSql = xSql & " AND M_仕入先発注_営業所関連.発注先仕入先CD IS NULL "
			case P_CON_SEARCH_KUBUN_TORIHIKISETTEI_ALL
			'全て
		end select
		
	else
	'◆設定対象 発注元仕入先⇒自社
		xSql = xSql & "INSERT INTO WTM_営業所間取引設定 "
		xSql = xSql & "(SESSIONID"
		xSql = xSql & ",作成日時"
		xSql = xSql & ",行番号"
		xSql = xSql & ",取引仕入先CD"
		xSql = xSql & ",取引営業所CD"
		xSql = xSql & ",表示取引仕入先CD"
		xSql = xSql & ",取引仕入先名"
		xSql = xSql & ",取引営業所名"
		xSql = xSql & ",取引設定フラグ"
		xSql = xSql & ",送信方法区分"
		xSql = xSql & ",基本発注先変更フラグ"
		xSql = xSql & ",取引設定変更フラグ)"
		xSql = xSql & " "

		xSql = xSql & " SELECT "
		xSql = xSql & " ? "		'SESSIONID
		Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
		xSql = xSql & ",? "		'作成日時
		Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
		'行番号
		xSql = xSql & ",row_number() over(order by ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注元仕入先CD),M_仕入先発注_仕入先関連.発注元仕入先CD,M_仕入先営業所.営業所CD) "
		xSql = xSql & ",M_仕入先発注_仕入先関連.発注元仕入先CD "		'取引仕入先CD
		xSql = xSql & ",ISNULL(M_仕入先営業所.営業所CD,0) "				'取引営業所CD
		xSql = xSql & ",ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注元仕入先CD) "		'表示取引仕入先CD
		xSql = xSql & ",M_仕入先.仕入先名称 "							'取引仕入先名
		xSql = xSql & ",M_仕入先営業所.営業所名称 "						'取引営業所名
		xSql = xSql & ",CASE WHEN M_仕入先発注_営業所関連.発注元仕入先CD IS NULL THEN 0 ELSE 1 END "		'取引設定フラグ
		xSql = xSql & ",M_仕入先発注_受注確定書送信方法.送信方法区分 "	'送信方法区分
		xSql = xSql & ",0 "		'基本発注先変更フラグ
		xSql = xSql & ",0 "		'取引設定変更フラグ
		
		xSql = xSql & " FROM M_仕入先発注_仕入先関連 "
		xSql = xSql & " INNER JOIN M_仕入先営業所 "
		xSql = xSql & " ON M_仕入先営業所.仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
		xSql = xSql & " LEFT JOIN M_仕入先発注_営業所関連 "
		xSql = xSql & " ON M_仕入先発注_営業所関連.発注元仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
		xSql = xSql & " AND M_仕入先発注_営業所関連.発注元営業所CD = (CASE WHEN M_仕入先営業所.営業所CD IS NULL THEN 0 ELSE M_仕入先営業所.営業所CD END) "
		xSql = xSql & " AND M_仕入先発注_営業所関連.発注先仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
		xSql = xSql & " AND M_仕入先発注_営業所関連.発注先営業所CD = ? "
    	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)      	'営業所CD		
		xSql = xSql & " LEFT JOIN M_仕入先発注_受注確定書送信方法 "
		xSql = xSql & " ON M_仕入先発注_受注確定書送信方法.発注元企業CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
		xSql = xSql & " AND M_仕入先発注_受注確定書送信方法.発注元店舗CD = (CASE WHEN M_仕入先営業所.営業所CD IS NULL THEN 0 ELSE M_仕入先営業所.営業所CD END) "
		xSql = xSql & " AND M_仕入先発注_受注確定書送信方法.発注先仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
		xSql = xSql & " AND M_仕入先発注_受注確定書送信方法.発注先営業所CD = ? "
    	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)      	'営業所CD   
		xSql = xSql & " LEFT JOIN M_仕入先 "
		xSql = xSql & " ON M_仕入先.仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "		 	
		xSql = xSql & " LEFT JOIN M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先 "
		xSql = xSql & " ON M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.仕入先CD = M_仕入先発注_仕入先関連.発注先仕入先CD "
		xSql = xSql & " AND M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先CD = M_仕入先発注_仕入先関連.発注元仕入先CD "
		xSql = xSql & " WHERE M_仕入先発注_仕入先関連.発注先仕入先CD = ?"
    	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
    	
		'発注元仕入先CD
		select case apintRdoShiiresaki
			case P_CON_SEARCH_KUBUN_CODE_SINGLE
			'値指定
				if apstrShiiresakiCodeFrom <> "" then
					xSql = xSql & " AND ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注元仕入先CD) = ?"
    				Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)   '仕入先CDFrom
				end if
			case P_CON_SEARCH_KUBUN_CODE_MULTI
			'複数指定
				if apstrhidShiiresakiCodeMulti <> "" then
					xShiiresakiCodeMultiTbl = Split(apstrhidShiiresakiCodeMulti, vbLf)
					for xIdx = 0 to ubound(xShiiresakiCodeMultiTbl)
						if xIdx=0 then
							xSql = xSql & " AND ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注元仕入先CD) in (?"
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
					xSql = xSql & " AND ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注元仕入先CD) like ?"
					Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom & "%", 9)	'仕入先CDFrom
				end if
			case P_CON_SEARCH_KUBUN_CODE_RANGE
			'範囲指定
				if apstrShiiresakiCodeFrom <> "" and apstrShiiresakiCodeTo <> "" then
					xSql = xSql & " AND ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注元仕入先CD) between ? and ?"
    				Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)   '仕入先CDFrom
    				Call xParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)     '仕入先CDTo
				else
					if apstrShiiresakiCodeFrom <> "" then
						xSql = xSql & " AND ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注元仕入先CD) >= ? "
    					Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)   '仕入先CDFrom
					else
						if apstrShiiresakiCodeTo <> "" then
							xSql = xSql & " AND ISNULL(M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先.取引仕入先自社管理CD,M_仕入先発注_仕入先関連.発注元仕入先CD) <= ? "
    						Call xParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)     '仕入先CDTo
						end if
					end if
				end if
		end select
		
		'取引設定
		select case apintTorihikiSetteiKbn
			case P_CON_SEARCH_KUBUN_TORIHIKISETTEI_EXISTS
			'有り
				xSql = xSql & " AND M_仕入先発注_営業所関連.発注元仕入先CD IS NOT NULL "
			case P_CON_SEARCH_KUBUN_TORIHIKISETTEI_NONE
			'無し
				xSql = xSql & " AND M_仕入先発注_営業所関連.発注元仕入先CD IS NULL "
			case P_CON_SEARCH_KUBUN_TORIHIKISETTEI_ALL
			'全て
		end select
	end if
	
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
		
	if apstrShiiresakiMeisho <> "" then
		'仕入先名称
		xSql = xSql & " AND ("
		xSql = xSql & " M_仕入先.仕入先名称 like ? "
		Call xParameterList.AddVarchar("%" & apstrShiiresakiMeisho & "%", 52)
		xSql = xSql & " OR M_仕入先.仕入先ｶﾅ名称 like ? "
		Call xParameterList.AddVarchar("%" & apstrShiiresakiMeisho & "%", 52)
		xSql = xSql & " OR M_仕入先.仕入先略称 like ? "
		Call xParameterList.AddVarchar("%" & apstrShiiresakiMeisho & "%", 52)
		xSql = xSql & " ) "
	end if
	if apstrEigyosyoMeisho <> "" then
		'営業所名称
		xSql = xSql & " AND ("
		xSql = xSql & " M_仕入先営業所.営業所名称 like ? "
		Call xParameterList.AddVarchar("%" & apstrEigyosyoMeisho & "%", 52)
		xSql = xSql & " OR M_仕入先営業所.営業所ｶﾅ名称 like ? "
		Call xParameterList.AddVarchar("%" & apstrEigyosyoMeisho & "%", 52)
		xSql = xSql & " OR M_仕入先営業所.営業所略称 like ? "
		Call xParameterList.AddVarchar("%" & apstrEigyosyoMeisho & "%", 52)
		xSql = xSql & " ) "
	end if
	if apstrEigyosyoJyusyo <> "" then
		xSql = xSql & " AND (M_仕入先営業所.所在地1 like ?"
		xSql = xSql & "      OR M_仕入先営業所.所在地2 like ?)"
			Call xParameterList.AddVarchar("%" & apstrEigyosyoJyusyo & "%", 52)			'所在地1
			Call xParameterList.AddVarchar("%" & apstrEigyosyoJyusyo & "%", 52)			'所在地2
	end if
	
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
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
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
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
	'◆設定対象 自社⇒発注先仕入先
		xSql = xSql & " SELECT [行番号] "
		xSql = xSql & "  ,[取引仕入先CD] "
		xSql = xSql & "  ,[取引営業所CD] "
		xSql = xSql & "  ,[表示取引仕入先CD] "
		xSql = xSql & "  ,[取引仕入先名] "
		xSql = xSql & "  ,[取引営業所名] "
		xSql = xSql & "  ,[基本発注先営業所CD] "
		xSql = xSql & "  ,[基本発注先営業所名] "
		xSql = xSql & "  ,[取引設定フラグ] "
		xSql = xSql & "  ,[送信方法区分] "
		xSql = xSql & "  ,[日曜納品リードタイム] "
		xSql = xSql & "  ,[月曜納品リードタイム] "
		xSql = xSql & "  ,[火曜納品リードタイム] "
		xSql = xSql & "  ,[水曜納品リードタイム] "
		xSql = xSql & "  ,[木曜納品リードタイム] "
		xSql = xSql & "  ,[金曜納品リードタイム] "
		xSql = xSql & "  ,[土曜納品リードタイム] "
		xSql = xSql & "  ,[日曜発注締時間] "
		xSql = xSql & "  ,[月曜発注締時間] "
		xSql = xSql & "  ,[火曜発注締時間] "
		xSql = xSql & "  ,[水曜発注締時間] "
		xSql = xSql & "  ,[木曜発注締時間] "
		xSql = xSql & "  ,[金曜発注締時間] "
		xSql = xSql & "  ,[土曜発注締時間] "
		xSql = xSql & "  ,ISNULL([祝日受注配送フラグ],0) "
		xSql = xSql & "  ,[基本発注先変更フラグ] "
		xSql = xSql & "  ,[取引設定変更フラグ] "
	else
	'◆設定対象 発注元仕入先⇒自社
		xSql = xSql & " SELECT [行番号] "
		xSql = xSql & "  ,[取引仕入先CD] "
		xSql = xSql & "  ,[取引営業所CD] "
		xSql = xSql & "  ,[表示取引仕入先CD] "
		xSql = xSql & "  ,[取引仕入先名] "
		xSql = xSql & "  ,[取引営業所名] "
		xSql = xSql & "  ,[取引設定フラグ] "
		xSql = xSql & "  ,[送信方法区分] "
		xSql = xSql & "  ,[基本発注先変更フラグ] "
		xSql = xSql & "  ,[取引設定変更フラグ] "	
		xSql = xSql & "  ,(CASE WHEN M_仕入先発注_発注先選択.発注元仕入先CD IS NULL THEN 0 ELSE 1 END) AS [disabledフラグ] "	
	end if
	
	xSql = xSql & "  FROM [WTM_営業所間取引設定] "
	
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_SHIIRE Then
	'◆設定対象 発注元仕入先⇒自社
		xSql = xSql & " LEFT JOIN M_仕入先発注_発注先選択 "
		xSql = xSql & " ON  WTM_営業所間取引設定.取引仕入先CD = M_仕入先発注_発注先選択.発注元仕入先CD "
		xSql = xSql & " AND WTM_営業所間取引設定.取引営業所CD = M_仕入先発注_発注先選択.発注元営業所CD "
		xSql = xSql & " AND M_仕入先発注_発注先選択.発注先仕入先CD = ? "
    	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
		xSql = xSql & " AND M_仕入先発注_発注先選択.発注先営業所CD = ? "
    	Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)  	'営業所CD   
		xSql = xSql & " AND M_仕入先発注_発注先選択.納品先企業CD <> 0 "
		xSql = xSql & " AND M_仕入先発注_発注先選択.納品先店舗CD <> 0 "
	end if
	
	xSql = xSql & "  WHERE SESSIONID = ?"
	xSql = xSql & "    AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)			'SESSIONID
    Call xParameterList.AddVarchar(apstrWkCreateDateTime, 19)	'作成日時
    if CInt(Request("intShoriMode")) <> P_CON_SHORI_MODE_SEARCH then
		xSql = xSql & "    AND 行番号 between ? and ?"
		Call xParameterList.AddNumeric(apintGyoNoFrom, 4, 0)
		Call xParameterList.AddNumeric(apintGyoNoTo, 4, 0)
	end if
	
	xSql = xSql & " ORDER BY 行番号"
	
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

Sub asCreateHtml_MeisaiControl()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiControl()
'*  機能概要    : 明細画面のHTML出力判断
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'*              : Rev 14.6.24 更新実行完了時出力内容変更 by tamura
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
			    	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
					'◆設定対象 自社⇒発注先仕入先
						Call asCreateHtml_Meisai_SearchKihonSettei()
						Call asCreateHtml_Meisai_Search_Hachu()
					else
					'◆設定対象 発注元仕入先⇒自社
						Call asCreateHtml_Meisai_Search_Shiire()
					end if
					
			    Case P_CON_SHORI_MODE_PAGE_MOVE
			    '◆ページ遷移/表示件数変更時
			    	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
					'◆設定対象 自社⇒発注先仕入先
						Call asCreateHtml_Meisai_Search_Hachu()
					else
					'◆設定対象 発注元仕入先⇒自社
						Call asCreateHtml_Meisai_Search_Shiire()
					end if
				
					
			    Case P_CON_SHORI_MODE_UPDATE_PAGE_MOVE
			    '◆更新してページ遷移時
			    	Call asCreateHtml_UpdateResultPageMove
			    	
			    	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
					'◆設定対象 自社⇒発注先仕入先
						Call asCreateHtml_Meisai_Search_Hachu()
					else
					'◆設定対象 発注元仕入先⇒自社
						Call asCreateHtml_Meisai_Search_Shiire()
					end if
				
				Case P_CON_SHORI_MODE_UPDATE
				'◆更新実行完了
					'callback処理にて
					'apintMishimeShiiresakiDataCountの結果表示
					Call asCreateHtml_UpdateResult()
					
				Case P_CON_SHORI_MODE_UPDATE_KIHON
			    '◆基本発注先更新時
			    	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
					'◆設定対象 自社⇒発注先仕入先
						Call asCreateHtml_Meisai_Search_Hachu()
					else
					'◆設定対象 発注元仕入先⇒自社
						Call asCreateHtml_Meisai_Search_Shiire()
					end if
				
		    
		    End Select
	End Select
end sub

function afUpdMasterDataControl()
'************************************************************************
'*	ファイル名	: Sub afUpdMasterDataControl
'*	版数		: 001
'*	機能概要	: マスタ登録処理コントロール
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	on error resume next

	afUpdMasterDataControl = False

	'●●●トランザクション●●●
	objConn.BeginTrans
	
	'●●他ユーザ[取引設定]更新チェック
	if afChkTorihikiSetteiOtherDataExists() = false then
		objConn.RollbackTrans
		exit function
	end if
	
	'●●他ユーザ[基本発注先]更新チェック
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
	'◆設定対象 自社⇒発注先仕入先のみ
		if afChkKihonHachuSakiOtherDataExists() = false then
			objConn.RollbackTrans
			exit function
		end if
	end if
	
	'●●履歴テーブル登録処理
	'履歴_仕入先発注_営業所関連登録	
	if afInsertHistoryEigyosyoKanren() = false then
		objConn.RollbackTrans
		exit function
	end if
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
	'◆設定対象 自社⇒発注先仕入先
		'履歴_仕入先発注_締設定登録	
		if afInsertHistoryShimeSettei() = false then
			objConn.RollbackTrans
			exit function
		end if
		'履歴_仕入先発注_発注書送信方法登録	
		if afInsertHistoryHachusyoSoshinhoho() = false then
			objConn.RollbackTrans
			exit function
		end if
		
		'■基本発注先の登録
		'履歴_基本発注先データを登録	
		if afInsertHistoryHachusakiSentaku() = false then
			objConn.RollbackTrans
			exit function
		end if	
	else
	'◆設定対象 発注元仕入先⇒自社
		'履歴_受注確定書送信方法データの登録
		if afInsertHistoryJyushinKakuteisyoSoshinhoho() = false then
			objConn.RollbackTrans
			exit function
		end if
	end if
	
	
		
	'●●取引設定無し営業所のデータを削除
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
	'◆設定対象 自社⇒発注先仕入先
		'仕入先発注_営業所関連削除
		if afDelEigyosyoKanren() = false then
			objConn.RollbackTrans
			exit function
		end if
		'仕入先発注_締設定削除
		if afDelShimeSettei() = false then
			objConn.RollbackTrans
			exit function
		end if
		'仕入先発注_発注書送信方法削除
		if afDelHachusyoSoshinhoho() = false then
			objConn.RollbackTrans
			exit function
		end if
	else
	'◆設定対象 発注元仕入先⇒自社
		'仕入先発注_営業所関連削除
		if afDelEigyosyoKanren() = false then
			objConn.RollbackTrans
			exit function
		end if
		'仕入先発注_受注確定書送信方法削除
		if afDelJyushinKakuteisyoSoshinhoho() = false then
			objConn.RollbackTrans
			exit function
		end if
	end if
	
	'●●マスタ登録処理
	'■関連付けデータを登録	
	'仕入先発注_営業所関連登録	
	if afInsertEigyosyoKanren() = false then
		objConn.RollbackTrans
		exit function
	end if
	If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then
	'◆設定対象 自社⇒発注先仕入先
		'仕入先発注_締設定登録	
		if afInsertShimeSettei() = false then
			objConn.RollbackTrans
			exit function
		end if
		'仕入先発注_発注書送信方法登録	
		if afInsertHachusyoSoshinhoho() = false then
			objConn.RollbackTrans
			exit function
		end if
		
		'■基本発注先の登録
		'既存データで変更があるデータを削除	
		if afDelHachusakiSentaku() = false then
			objConn.RollbackTrans
			exit function
		end if
		'基本発注先データを登録	
		if afInsertHachusakiSentaku() = false then
			objConn.RollbackTrans
			exit function
		end if	
	else
	'◆設定対象 発注元仕入先⇒自社
		'受注確定書送信方法データの登録
		if afInsertJyushinKakuteisyoSoshinhoho() = false then
			objConn.RollbackTrans
			exit function
		end if
	end if
	
	'●●●コミット●●●
	objConn.CommitTrans
	
	xintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
	
	afUpdMasterDataControl = true
	
end function
%>