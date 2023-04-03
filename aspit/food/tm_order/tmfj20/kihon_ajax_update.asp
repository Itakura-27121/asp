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
<!--#INCLUDE FILE="../tmfj20/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : kihon_ajax_update.asp
'*  機能概要    : 更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*              : Rev 15.01.15 発注支援 新受発注対応 by 藤本
'*              : Rev 15.05.08 No.15_001 カクヤス対応 by 安田
'*              : Rev 16.05.12 No.16_007 ホンダ開発対応 by 佐藤
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 21.8.27  No.261 発注支援機能の強化（s-1122）By 川上
'*              : Rev 23.3.2   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'************************************************************************
	'■変数宣言
	Dim apstrResult
	
	Dim xintSyokuzaiTyubunrui
	Dim xintHatyuBunruiHyoji_Sentekunashi
	Dim xintHatyuBunruiHyoji_Mitouroku
	Dim xintHatyuBunruiHyoji_Zensyokuzai
	Dim xintOrderBook
	Dim xintGoukeiKingaku_Gousan
	Dim xintGoukeiKingaku_Shimezumi
	Dim xintGoukeiKingaku_Mishime
	Dim xintShiiresakiHatyuBunrui
	Dim xintBumonHatyuBunrui
	Dim xintHatyuNyuryokuSeigen
	Dim xintHatyuNyuryokuDateShime
	Dim xintKamokuShitei
	Dim xintHukusuBumonHatyu
	Dim xintTenpoSeteiKyoka
	Dim xintHatyuKirikae
	Dim xintHatyuKiten
	Dim xintMeisaiJidoHyoji
	Dim xintZensyuJIseki
	Dim xintKensaku_HatyuBunrui
	Dim xintKensaku_Shiiresaki
	Dim xintKensaku_HaisouPattern
	Dim xintKensaku_SyokuzaiDaiBunrui
	Dim xintKensaku_SyokuzaiTyuBunrui
	Dim xintKensaku_SyokuzaiCd
	Dim xintKensaku_SyokuzaiName
	Dim xstrStartDate
	Dim xstrStartDateyyyy
	Dim xstrStartDatemonth
	Dim xstrStartDateday
	Dim xStartDateUpdFlag
	Dim xintHacchuShienKbn
	Dim xintHacchutenHacchu
    Dim xShosuIkaKiriage
	Dim xintShukanHituyouHacchu
	Dim xintUL_JidouRenkeiFlag
	Dim xstrUL_JidoRenkeiFolder
	Dim xintUL_MailSendSetting
	Dim xintUL_ResultFileCreateRecord

	Dim xstrHatyuKihonFlug
	Dim xstrMessage
	Dim xstrObSetteiCheck
	Dim xstrHatyubunruiShiiresaki
	Dim xstrHatyubunruiBumon

	Dim xintSoftMeritFlg
    Dim xintMikenpinJidouKensakuFlag
    Dim xintHacchuShienUriageShukkoMishoriKamiKubun
	
	Dim objBASP	
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP 						= Server.CreateObject("BASP21")
	apstrLogName    	 				= cfRequestToCStr("strLogName")
	xintSyokuzaiTyubunrui 				= cfRequestToCInt("intSyokuzaiTyubunrui", 0)
	xintHatyuBunruiHyoji_Sentekunashi  	= cfRequestToCInt("intHatyuBunruiHyoji_Sentekunashi", 0)
	xintHatyuBunruiHyoji_Mitouroku  	= cfRequestToCInt("intHatyuBunruiHyoji_Mitouroku", 0)
	xintHatyuBunruiHyoji_Zensyokuzai 	= cfRequestToCInt("intHatyuBunruiHyoji_Zensyokuzai", 0)
	xintOrderBook         				= cfRequestToCInt("intOrderBook", 0)
	xintGoukeiKingaku_Gousan     		= cfRequestToCInt("intGoukeiKingaku_Gousan", 0)
	xintGoukeiKingaku_Shimezumi   		= cfRequestToCInt("intGoukeiKingaku_Shimezumi", 0)
	xintGoukeiKingaku_Mishime    		= cfRequestToCInt("intGoukeiKingaku_Mishime", 0)
	xintShiiresakiHatyuBunrui			= cfRequestToCInt("intShiiresakiHatyuBunrui", 0)
	xintBumonHatyuBunrui				= cfRequestToCInt("intBumonHatyuBunrui", 0)
	xintHatyuNyuryokuSeigen     		= cfRequestToCInt("intHatyuNyuryokuSeigen", 0)
	xintHatyuNyuryokuDateShime  		= cfRequestToCInt("intHatyuNyuryokuDateShime", 0)
	xintKamokuShitei         			= cfRequestToCInt("intKamokuShitei", 0)
	xintHukusuBumonHatyu        		= cfRequestToCInt("intHukusuBumonHatyu", 0)
	xintTenpoSeteiKyoka         		= cfRequestToCInt("intTenpoSeteiKyoka", 0)
	xintHatyuKirikae         			= cfRequestToCInt("intHatyuKirikae", 0)
	xintHatyuKiten         				= cfRequestToCInt("intHatyuKiten", 0)
	xintMeisaiJidoHyoji         		= cfRequestToCInt("intMeisaiJidoHyoji", 0)
	xintZensyuJIseki         			= cfRequestToCInt("intZensyuJiseki", 0)
	xintKensaku_HatyuBunrui         	= cfRequestToCInt("intKensaku_HatyuBunrui", 0)
	xintKensaku_Shiiresaki         		= cfRequestToCInt("intKensaku_Shiiresaki", 0)
	xintKensaku_HaisouPattern         	= cfRequestToCInt("intKensaku_HaisouPattern", 0)
	xintKensaku_SyokuzaiDaiBunrui       = cfRequestToCInt("intKensaku_SyokuzaiDaiBunrui", 0)
	xintKensaku_SyokuzaiTyuBunrui       = cfRequestToCInt("intKensaku_SyokuzaiTyuBunrui", 0)
	xintKensaku_SyokuzaiCd         		= cfRequestToCInt("intKensaku_SyokuzaiCd", 0)
	xintKensaku_SyokuzaiName         	= cfRequestToCInt("intKensaku_SyokuzaiName", 0)
	xintMikenpinJidouKensakuFlag        = cfRequestToCInt("intMikenpinJidouKensakuFlag", 0)
	xintHacchuShienUriageShukkoMishoriKamiKubun = cfRequestToCInt("intHacchuShienUriageShukkoMishoriKamiKubun", 0)
	xintUL_JidouRenkeiFlag 				= cfRequestToCInt("intUL_JidouRenkeiFlag", 0)
	xstrUL_JidoRenkeiFolder				= cfRequestToCStr("strUL_JidoRenkeiFolder")
	xintUL_MailSendSetting				= cfRequestToCInt("intUL_MailSendSetting", 0)
	xintUL_ResultFileCreateRecord		= cfRequestToCInt("intUL_ResultFileCreateRecord", 0)
'2014/04/25 Add Start
	xstrStartDateyyyy					= cfRequestToCStr("strStartDateyyyy")
    If (xstrStartDateyyyy = "") Then
        xstrStartDateyyyy = "0000"
    End If
	xstrStartDatemonth					= cfRequestToCStr("strStartDatemonth")
	xstrStartDateday					= cfRequestToCStr("strStartDateday")
	
'2014/04/25 Add End
	xstrHatyuKihonFlug					= cfRequestToCStr("strHatyuKihonFlug")
	
	xintHacchuShienKbn					= cfRequestToCInt("intHacchuShienKbn" , 0)
	xintHacchutenHacchu					= cfIIF( xintHacchuShienKbn = 1 AND cfRequestToCStr("strHacchutenHacchu") = "true" , 1 , 0 )
    xShosuIkaKiriage                    = cfIIF( xintHacchuShienKbn = 1 AND xintHacchutenHacchu = 1 AND cfRequestToCStr("strShosuIkaKiriage") = "true" , 1 , 0 )
	xintShukanHituyouHacchu				= cfIIF( xintHacchuShienKbn = 1 AND cfRequestToCStr("strShukanHituyouHacchu") = "true" , 1 , 0 )

	xintSoftMeritFlg		            = cfRequestToCInt("intSoftMeritFlg", 0)
	
	Set objBASP = Nothing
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

'2014/04/25 Add Start
	'--------------------------------------------------
	' H_発注F,H_発注予定Fのチェック
	'--------------------------------------------------
	xStartDateUpdFlag=True
	if xstrStartDateyyyy = 0  and xstrStartDatemonth = 0 and xstrStartDateday = 0 then
		xStartDateUpdFlag=False
		if afHatyuFTbl_Check() or afHatyuYoteiFTbl_Check() then
			xstrStartDate = "9999/99/99"
		else
			xstrStartDate = "0000/00/00"
		end if
	else
		xstrStartDate = xstrStartDateyyyy + "/" +  xstrStartDatemonth + "/" + xstrStartDateday
	end if
'2014/04/25 Add End
	
	'--------------------------------------------------
	' 登録・更新
	'--------------------------------------------------
	If xintOrderBook = 0 Then
		If Not(afOrderBook_Check()) Then	'OB登録チェック
  			Call asSetErrResult()
		End If
	End If


	If xintShiiresakiHatyuBunrui = 0 Then
		If Not(afHatyubunruiShiiresaki_Check()) Then	'M_発注分類選択のデータチェック
  			Call asSetErrResult()
		End If
	End If
	
	If xintBumonHatyuBunrui = 0 Then
		If Not(afHatyubunruiBumon_Check()) Then	'、M_部門発注分類選択のデータチェック
  			Call asSetErrResult()
		End If
	End If

		'▼▼▼トランザクション開始▼▼▼
	objConn.BeginTrans
	If (xstrHatyuKihonFlug) Then		'更新(ボタン表示)
	
		If xintUL_JidouRenkeiFlag = P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_EXEC Then
		'自動連携を行う
			If xstrUL_JidoRenkeiFolder = "" Then		   		
				'自動連携ﾌｫﾙﾀﾞﾊﾟｽ(ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ)の取得)取得
				If Not(afGetDataReceiveFilePath(xstrUL_JidoRenkeiFolder)) Then
					Call asSetErrResult()
				End If
			End If
		End If
		
		If Not(afUpdateTb(xStartDateUpdFlag)) Then	'更新
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
	    	Call asSetErrResult()
		End If
		xstrMessage = MSG_INF003 + xstrObSetteiCheck + xstrHatyubunruiShiiresaki + xstrHatyubunruiBumon
	Else	'登録(ボタン非表示)
		If xintUL_JidouRenkeiFlag = P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_EXEC Then
		   '自動連携ﾌｫﾙﾀﾞﾊﾟｽ(ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ)の取得
		   If Not(afGetDataReceiveFilePath(xstrUL_JidoRenkeiFolder)) Then
		   		Call asSetErrResult()
		   End If
		End If
	
		If Not(afInsertTb()) Then   '登録
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
	    	Call asSetErrResult()
		End If
		xstrMessage = MSG_INF001 + xstrObSetteiCheck + xstrHatyubunruiShiiresaki + xstrHatyubunruiBumon
	End If
	'***** ｺﾐｯﾄ *****
	objConn.CommitTrans
	'▲▲▲トランザクション終了▲▲▲

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	%>
	<input type="hidden" id="hidstrMessage"      value="<% = xstrMessage %>" />
	<%

Sub asSetErrResult()
'************************************************************************
'*  関数名　　: asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 13.10.25 新規作成 by 安田
'************************************************************************

	Select Case apstrResult
	Case SQL_NG 'エラー発生
		Response.Clear()
		Response.Write("err")
		Response.End
	End Select

End Sub



function afInsertTb()
'************************************************************************
'*  関数名      : function afInsertTb
'*  機能概要    : 登録処理
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*              : Rev 15.05.08 No.15_001 カクヤス対応 by 安田
'*              : Rev 16.05.12 No.16_007 ホンダ開発対応 by 佐藤
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 23.3.2   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'************************************************************************	
	
	afInsertTb = false
	
	Dim xParameterList
	Dim xIdx
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " Insert into  M_発注ｺﾝﾄﾛｰﾙ( "
	xSql = xSql & "				 企業CD "
	xSql = xSql & "				,食材中分類表示 "
	xSql = xSql & "				,発注分類表示内容_選択なし "
	xSql = xSql & "				,発注分類表示内容_未登録 "
	xSql = xSql & "				,発注分類表示内容_全食材 "
	xSql = xSql & "				,ｵｰﾀﾞｰﾌﾞｯｸ設定有無 "
	xSql = xSql & "				,合計金額表示内容_合算金額 "
	xSql = xSql & "				,合計金額表示内容_発注締済 "
	xSql = xSql & "				,合計金額表示内容_未締 "
	xSql = xSql & "				,発注分類表示制御使用ﾌﾗｸﾞ_仕入先 "
	xSql = xSql & "				,発注分類表示制御使用ﾌﾗｸﾞ_部門 "
	xSql = xSql & "				,発注入力制限機能 "
	xSql = xSql & "				,発注入力データの締時機 "
	xSql = xSql & "				,科目指定 "
	xSql = xSql & "				,複数部門発注機能 "
	xSql = xSql & "				,店舗設定許可 "
	xSql = xSql & "				,週間発注での切替曜日 "
	xSql = xSql & "				,週間発注での基点曜日 "
	xSql = xSql & "				,明細自動表示 "
	xSql = xSql & "				,前週実績表示 "
	xSql = xSql & "				,表示検索項目_発注分類 "
	xSql = xSql & "				,表示検索項目_仕入先 "
	xSql = xSql & "				,表示検索項目_配送ﾊﾟﾀｰﾝ "
	xSql = xSql & "				,表示検索項目_食材大分類 "
	xSql = xSql & "				,表示検索項目_食材中分類 "
	xSql = xSql & "				,表示検索項目_食材ｺｰﾄﾞ "
	xSql = xSql & "				,表示検索項目_食材名称 "
	xSql = xSql & "				,使用開始日 "
	xSql = xSql & "				,発注支援区分 "
	xSql = xSql & "				,発注支援方式_発注点発注方式 "
    xSql = xSql & "				,発注支援方式_発注点発注方式_小数以下切上フラグ"
	xSql = xSql & "				,発注支援方式_週間必要数量発注方式 "
	xSql = xSql & "				,発注UL_自動連携フラグ"
	xSql = xSql & "				,発注UL_自動連携フォルダ"
	xSql = xSql & "				,発注UL_メール送信設定"
	xSql = xSql & "				,発注UL_更新結果ファイル作成設定"
	xSql = xSql & "				,ｿﾌﾒﾘ使用ﾌﾗｸﾞ"
    xSql = xSql & "				,未検品一覧機能制御_本部ユーザ自動検索フラグ "
    If apstrComType = CON_ASPIT Then
        xSql = xSql & ", 発注支援売上出庫未処理加味有無 "
    End If
	xSql = xSql & "				,ﾕｰｻﾞID "
	xSql = xSql & "				,更新日付) "

	xSql = xSql & "	values ( "
	xSql = xSql & "				? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "				, ? "
		Call xParameterList.AddNumeric(xintSyokuzaiTyubunrui, 1, 0)
	xSql = xSql & "     		, ? "
		Call xParameterList.AddNumeric(xintHatyuBunruiHyoji_Sentekunashi, 1, 0)
	xSql = xSql & "				, ? "
		Call xParameterList.AddNumeric(xintHatyuBunruiHyoji_Mitouroku, 1, 0)
	xSql = xSql & "     		, ? "
		Call xParameterList.AddNumeric(xintHatyuBunruiHyoji_Zensyokuzai, 1, 0)
	xSql = xSql & "				, ? "
	    Call xParameterList.AddNumeric(xintOrderBook, 1, 0)
	xSql = xSql & "        		, ? "
	    Call xParameterList.AddNumeric(xintGoukeiKingaku_Gousan, 1, 0)
	xSql = xSql & "				, ? "
		Call xParameterList.AddNumeric(xintGoukeiKingaku_Shimezumi, 1, 0)
	xSql = xSql & "     		, ? "
		Call xParameterList.AddNumeric(xintGoukeiKingaku_Mishime, 1, 0)
	xSql = xSql & "				, ? "
		Call xParameterList.AddNumeric(xintShiiresakiHatyuBunrui, 1, 0)
	xSql = xSql & "     		, ? "
		Call xParameterList.AddNumeric(xintBumonHatyuBunrui, 1, 0)	
	xSql = xSql & "				, ? "
		Call xParameterList.AddNumeric(xintHatyuNyuryokuSeigen, 1, 0)
	xSql = xSql & "     		, ? "
		Call xParameterList.AddNumeric(xintHatyuNyuryokuDateShime, 1, 0)
	xSql = xSql & "				, ? "
	    Call xParameterList.AddNumeric(xintKamokuShitei, 1, 0)
	xSql = xSql & "        		, ? "
	    Call xParameterList.AddNumeric(xintHukusuBumonHatyu, 1, 0)
	xSql = xSql & "				, ? "
		Call xParameterList.AddNumeric(xintTenpoSeteiKyoka, 1, 0)
	xSql = xSql & "     		, ? "
		Call xParameterList.AddNumeric(xintHatyuKirikae, 1, 0)
	xSql = xSql & "				, ? "
		Call xParameterList.AddNumeric(xintHatyuKiten, 2, 0)
	xSql = xSql & "     		, ? "
		Call xParameterList.AddNumeric(xintMeisaiJidoHyoji, 1, 0)
	xSql = xSql & "				, ? "
	    Call xParameterList.AddNumeric(xintZensyuJIseki, 1, 0)
	xSql = xSql & "        		, ? "
	    Call xParameterList.AddNumeric(xintKensaku_HatyuBunrui, 1, 0)
	xSql = xSql & "				, ? "
	    Call xParameterList.AddNumeric(xintKensaku_Shiiresaki, 1, 0)
	xSql = xSql & "				, ? "
	    Call xParameterList.AddNumeric(xintKensaku_HaisouPattern, 1, 0)
	xSql = xSql & "				, ? "
		Call xParameterList.AddNumeric(xintKensaku_SyokuzaiDaiBunrui, 1, 0)
	xSql = xSql & "     		, ? "
		Call xParameterList.AddNumeric(xintKensaku_SyokuzaiTyuBunrui, 1, 0)
	xSql = xSql & "				, ? "
	    Call xParameterList.AddNumeric(xintKensaku_SyokuzaiCd, 1, 0)
	xSql = xSql & "				, ?  "
	    Call xParameterList.AddNumeric(xintKensaku_SyokuzaiName, 1, 0)
	xSql = xSql & "				, ?  "
	    Call xParameterList.AddVarchar(xstrStartDate, 10)
	xSql = xSql & "				, ?  "
	    Call xParameterList.AddNumeric(xintHacchuShienKbn, 1, 0)
	xSql = xSql & "				, ?  "
	    Call xParameterList.AddNumeric(xintHacchutenHacchu, 1, 0)
    xSql = xSql & "				, ?  "
	    Call xParameterList.AddNumeric(xShosuIkaKiriage, 1, 0)
	xSql = xSql & "				, ?  "
	    Call xParameterList.AddNumeric(xintShukanHituyouHacchu, 1, 0)
	xSql = xSql & "				, ? "
		Call xParameterList.AddNumeric(xintUL_JidouRenkeiFlag, 1, 0)
	xSql = xSql & "				, ?  "
	    Call xParameterList.AddVarchar(xstrUL_JidoRenkeiFolder, 50)
	xSql = xSql & "				, ? "
	    Call xParameterList.AddNumeric(xintUL_MailSendSetting, 1, 0)
	xSql = xSql & "				, ?  "
	    Call xParameterList.AddNumeric(xintUL_ResultFileCreateRecord, 1, 0)
	xSql = xSql & "				, ?  "
	    Call xParameterList.AddNumeric(xintSoftMeritFlg, 1, 0)
	xSql = xSql & "				, ? "
	    Call xParameterList.AddNumeric(xintMikenpinJidouKensakuFlag, 1, 0)
    If apstrComType = CON_ASPIT Then
        xSql = xSql & ", ? "
        Call xParameterList.AddNumeric(xintHacchuShienUriageShukkoMishoriKamiKubun, 1, 0)
    End If
	xSql = xSql & "				, ?  "
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & "				, ?  )"
	    Call xParameterList.AddVarchar(xstrSysDate, 19)

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afInsertTb(kihon_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		Set xParameterList = Nothing   
		apstrResult = SQL_NG
		exit function
	End If

	Set xParameterList = Nothing   
	afInsertTb = true
End function

function afUpdateTb(StartDateUpdFlag)
'************************************************************************
'*  関数名      : function afUpdateTb
'*  機能概要    : 更新処理
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*              : Rev 16.05.12 No.16_007 ホンダ開発対応 by 佐藤
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 23.3.2   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'************************************************************************	
	
	afUpdateTb = false
	
	Dim xParameterList
	Dim xIdx
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate

	Set xParameterList = New ParameterList
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	
	xSql = ""
	xSql = xSql & " UPDATE M_発注ｺﾝﾄﾛｰﾙ "
	xSql = xSql & "	SET "
	xSql = xSql & "		 食材中分類表示 =  ? "
		Call xParameterList.AddNumeric(xintSyokuzaiTyubunrui, 1, 0)
	xSql = xSql & "     , 発注分類表示内容_選択なし = ? "
		Call xParameterList.AddNumeric(xintHatyuBunruiHyoji_Sentekunashi, 1, 0)
	xSql = xSql & "		, 発注分類表示内容_未登録 = ? "
		Call xParameterList.AddNumeric(xintHatyuBunruiHyoji_Mitouroku, 1, 0)
	xSql = xSql & "     , 発注分類表示内容_全食材 = ? "
		Call xParameterList.AddNumeric(xintHatyuBunruiHyoji_Zensyokuzai, 1, 0)
	xSql = xSql & "		, ｵｰﾀﾞｰﾌﾞｯｸ設定有無 = ? "
	    Call xParameterList.AddNumeric(xintOrderBook, 1, 0)
	xSql = xSql & "     , 合計金額表示内容_合算金額 = ? "
	    Call xParameterList.AddNumeric(xintGoukeiKingaku_Gousan, 1, 0)
	xSql = xSql & "		, 合計金額表示内容_発注締済 = ? "
		Call xParameterList.AddNumeric(xintGoukeiKingaku_Shimezumi, 1, 0)
	xSql = xSql & "     , 合計金額表示内容_未締 = ? "
		Call xParameterList.AddNumeric(xintGoukeiKingaku_Mishime, 1, 0)		
	xSql = xSql & "		, 発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = ? "
		Call xParameterList.AddNumeric(xintShiiresakiHatyuBunrui, 1, 0)
	xSql = xSql & "     , 発注分類表示制御使用ﾌﾗｸﾞ_部門 = ? "
		Call xParameterList.AddNumeric(xintBumonHatyuBunrui, 1, 0)		
	xSql = xSql & "		, 発注入力制限機能 = ? "
		Call xParameterList.AddNumeric(xintHatyuNyuryokuSeigen, 1, 0)
	xSql = xSql & "     , 発注入力データの締時機 = ? "
		Call xParameterList.AddNumeric(xintHatyuNyuryokuDateShime, 1, 0)
	xSql = xSql & "		, 科目指定 = ? "
	    Call xParameterList.AddNumeric(xintKamokuShitei, 1, 0)
	xSql = xSql & "     , 複数部門発注機能 = ? "
	    Call xParameterList.AddNumeric(xintHukusuBumonHatyu, 1, 0)
	xSql = xSql & "		, 店舗設定許可 = ? "
		Call xParameterList.AddNumeric(xintTenpoSeteiKyoka, 1, 0)
	xSql = xSql & "     , 週間発注での切替曜日 = ? "
		Call xParameterList.AddNumeric(xintHatyuKirikae, 1, 0)
	xSql = xSql & "		, 週間発注での基点曜日 = ? "
		Call xParameterList.AddNumeric(xintHatyuKiten, 2, 0)
	xSql = xSql & "     , 明細自動表示 = ? "
		Call xParameterList.AddNumeric(xintMeisaiJidoHyoji, 1, 0)
	xSql = xSql & "		, 前週実績表示 = ? "
	    Call xParameterList.AddNumeric(xintZensyuJIseki, 1, 0)
	xSql = xSql & "     , 表示検索項目_発注分類 = ? "
	    Call xParameterList.AddNumeric(xintKensaku_HatyuBunrui, 1, 0)
	xSql = xSql & "		, 表示検索項目_仕入先 = ? "
	    Call xParameterList.AddNumeric(xintKensaku_Shiiresaki, 1, 0)
	xSql = xSql & "		, 表示検索項目_配送ﾊﾟﾀｰﾝ = ? "
	    Call xParameterList.AddNumeric(xintKensaku_HaisouPattern, 1, 0)
	xSql = xSql & "		, 表示検索項目_食材大分類 = ? "
		Call xParameterList.AddNumeric(xintKensaku_SyokuzaiDaiBunrui, 1, 0)
	xSql = xSql & "     , 表示検索項目_食材中分類 = ? "
		Call xParameterList.AddNumeric(xintKensaku_SyokuzaiTyuBunrui, 1, 0)
	xSql = xSql & "		, 表示検索項目_食材コード = ? "
	    Call xParameterList.AddNumeric(xintKensaku_SyokuzaiCd, 1, 0)
	xSql = xSql & "		, 表示検索項目_食材名称 = ?  "
	    Call xParameterList.AddNumeric(xintKensaku_SyokuzaiName, 1, 0)
	if StartDateUpdFlag then
		xSql = xSql & "		, 使用開始日 = ?  "
		    Call xParameterList.AddVarchar(xstrStartDate, 10)
	end if
	xSql = xSql & "		,発注支援区分 = ? "
	    Call xParameterList.AddNumeric(xintHacchuShienKbn, 1, 0)
	xSql = xSql & "		,発注支援方式_発注点発注方式 = ?  "
	    Call xParameterList.AddNumeric(xintHacchutenHacchu, 1, 0)
    xSql = xSql & "		,発注支援方式_発注点発注方式_小数以下切上フラグ = ?  "
	    Call xParameterList.AddNumeric(xShosuIkaKiriage, 1, 0)
	xSql = xSql & "		,発注支援方式_週間必要数量発注方式 = ? "
	    Call xParameterList.AddNumeric(xintShukanHituyouHacchu, 1, 0)
	xSql = xSql & "		,発注UL_自動連携フラグ = ? "
		Call xParameterList.AddNumeric(xintUL_JidouRenkeiFlag, 1, 0)
	xSql = xSql & "		,発注UL_自動連携フォルダ = ? "
	    Call xParameterList.AddVarchar(xstrUL_JidoRenkeiFolder, 50)
	xSql = xSql & "		,発注UL_メール送信設定 = ? "
	    Call xParameterList.AddNumeric(xintUL_MailSendSetting, 1, 0)
	xSql = xSql & "		,発注UL_更新結果ファイル作成設定 = ?"
	    Call xParameterList.AddNumeric(xintUL_ResultFileCreateRecord, 1, 0)
	xSql = xSql & "		,ｿﾌﾒﾘ使用ﾌﾗｸﾞ = ?"
	    Call xParameterList.AddNumeric(xintSoftMeritFlg, 1, 0)
	xSql = xSql & "		,未検品一覧機能制御_本部ユーザ自動検索フラグ = ? "
	    Call xParameterList.AddNumeric(xintMikenpinJidouKensakuFlag, 1, 0)
    If apstrComType = CON_ASPIT Then
        xSql = xSql & " ,発注支援売上出庫未処理加味有無 = ? "
        Call xParameterList.AddNumeric(xintHacchuShienUriageShukkoMishoriKamiKubun, 1, 0)
    End If
	xSql = xSql & "		, ユーザID = ?  "
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & "		, 更新日付 = ?  "
	    Call xParameterList.AddVarchar(xstrSysDate, 19)
	xSql = xSql & "	WHERE	企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afUpdateTb(kihon_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		Set xParameterList = Nothing   
		apstrResult = SQL_NG
		exit function
	End If

	Set xParameterList = Nothing   
	afUpdateTb = true
End function


function afOrderBook_Check()
'************************************************************************
'*  関数名      : function afOrderBook_Check() 
'*  機能概要    : OB設定内容のチェック
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************

	afOrderBook_Check = false
	
	Dim xParameterList
	Dim xSql
	

	'パラメータのクリア
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 	 企業CD "
	xSql = xSql & " FROM M_企業別発注表示項目設定 "
	xSql = xSql & " WHERE EXISTS ( "
	xSql = xSql & "				SELECT 企業CD "
	xSql = xSql & "				  FROM MNT_発注表示項目 "
	xSql = xSql & "				 WHERE M_企業別発注表示項目設定.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "				   AND MNT_発注表示項目.項目ID = ? "
			Call xParameterList.AddNumeric(P_CON_KOUMOKU_ID_OB, 2, 0)
	xSql = xSql & "				   AND MNT_発注表示項目.項目ID = M_企業別発注表示項目設定.項目ID) "
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT "
	xSql = xSql & " 	 企業CD "
	xSql = xSql & " FROM M_企業別週間発注表示項目設定 "
	xSql = xSql & " WHERE EXISTS ( "
	xSql = xSql & "				SELECT 企業CD "
	xSql = xSql & "				  FROM MNT_発注表示項目 "
	xSql = xSql & "				 WHERE M_企業別週間発注表示項目設定.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "				   AND MNT_発注表示項目.項目ID =  ? "
		Call xParameterList.AddNumeric(P_CON_KOUMOKU_ID_OB, 2, 0)
	xSql = xSql & "				   AND MNT_発注表示項目.項目ID = M_企業別週間発注表示項目設定.項目ID) "

	'SQL実行
	apstrResult = cfIsExistData_Param(xSql, xParameterList, "afOrderBook_Check(kihon_ajax_update.asp)" ,apstrLogName ,apblnConst_DebugMode)
	Select Case apstrResult
		Case SQL_NG
			Set xParameterList = Nothing 
			Exit Function
		Case SQL_DATA_NONE	'正常
			xstrObSetteiCheck = ""
		Case SQL_SUCCESS	'正常(言葉あり)
			xstrObSetteiCheck = "<br>発注基本設定で「ｵｰﾀﾞｰﾌﾞｯｸ設定は行わない」が選択されているため、OB設定は利用できません。"
	End Select
	Set xParameterList = Nothing 
	afOrderBook_Check = true
End function




function afHatyubunruiShiiresaki_Check()
'************************************************************************
'*  関数名      : function afHatyubunruiShiiresaki_Check() 
'*  機能概要    : 仕入先ごとの発注分類表示チェック
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************

	afHatyubunruiShiiresaki_Check = false
	
	Dim xParameterList
	Dim xSql
	

	'パラメータのクリア
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 	 企業CD "
    xSql = xSql & " FROM M_発注分類選択 "
	xSql = xSql & "	WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		
	apstrResult = cfIsExistData_Param(xSql, xParameterList, "afHatyubunruiShiiresaki_Check(kihon_ajax_update.asp)" ,apstrLogName ,apblnConst_DebugMode)
	Select Case apstrResult
		Case SQL_NG
			Set xParameterList = Nothing 
			Exit Function
		Case SQL_DATA_NONE	'正常
			xstrHatyubunruiShiiresaki = ""
		Case SQL_SUCCESS	'正常(言葉あり)
			xstrHatyubunruiShiiresaki = "<br>仕入先ごとの発注分類が「使用しない」のため、仕入先別設定を行うことができません。"
	End Select
	Set xParameterList = Nothing 
	afHatyubunruiShiiresaki_Check = true
End function





function afHatyubunruiBumon_Check()
'************************************************************************
'*  関数名      : function afHatyubunruiBumon_Check() 
'*  機能概要    : 部門ごとの発注分類表示チェック
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************

	afHatyubunruiBumon_Check = false
	
	Dim xParameterList
	Dim xSql
	

	'パラメータのクリア
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 	 企業CD "
	xSql = xSql & " FROM M_部門発注分類選択 "
	xSql = xSql & "				 WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	'SQL実行
	apstrResult = cfIsExistData_Param(xSql, xParameterList, "afHatyubunruiBumon_Check(kihon_ajax_update.asp)" ,apstrLogName ,apblnConst_DebugMode)
	Select Case apstrResult
		Case SQL_NG
			Set xParameterList = Nothing 
			Exit Function
		Case SQL_DATA_NONE	'正常
			xstrHatyubunruiBumon = ""
		Case SQL_SUCCESS	'正常(言葉あり)
			xstrHatyubunruiBumon = "<br>部門ごとの発注分類が「使用しない」のため、部門別設定を行うことができません。"
	End Select
	Set xParameterList = Nothing 
	afHatyubunruiBumon_Check = true
End function
'2014/04/30 Add Start
function afHatyuFTbl_Check()
'************************************************************************
'*  関数名      : function afHatyuFTbl_Check() 
'*  機能概要    : H_発注Fテーブルデータチェック
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.04.22 新規作成 by 安田
'************************************************************************
	afHatyuFTbl_Check = False
	
	Dim xParameterList
	Dim xSql

	'パラメータのクリア
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 企業CD "
	xSql = xSql & " FROM H_発注F "
	xSql = xSql & " WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	'SQL実行
	apstrResult = cfIsExistData_Param(xSql, xParameterList, "afHatyuFTbl_Check(kihon_ajax_update.asp)" ,apstrLogName ,apblnConst_DebugMode)
	Select Case apstrResult
		Case SQL_NG
			afHatyuFTbl_Check = False 
		Case SQL_DATA_NONE	'データ無し
			afHatyuFTbl_Check = False
		Case SQL_SUCCESS	'データ有り
			afHatyuFTbl_Check = True
	End Select
	
	Set xParameterList = Nothing 
End function

function afHatyuYoteiFTbl_Check()
'************************************************************************
'*  関数名      : function afHatyuYoteiFTbl_Check() 
'*  機能概要    : H_発注予定Fテーブルデータチェック
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.04.22 新規作成 by 安田
'************************************************************************
	afHatyuYoteiFTbl_Check = False
	
	Dim xParameterList
	Dim xSql

	'パラメータのクリア
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 企業CD "
    xSql = xSql & " FROM H_発注予定F "
	xSql = xSql & " WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	'SQL実行
	apstrResult = cfIsExistData_Param(xSql, xParameterList, "afHatyuYoteiFTbl_Check(kihon_ajax_update.asp)" ,apstrLogName ,apblnConst_DebugMode)
	Select Case apstrResult
		Case SQL_NG
			afHatyuYoteiFTbl_Check = False 
		Case SQL_DATA_NONE	'データ無し
			afHatyuYoteiFTbl_Check = False
		Case SQL_SUCCESS	'データ有り
			afHatyuYoteiFTbl_Check = True
	End Select
	
	Set xParameterList = Nothing 
End function

'2014/04/30 Add End

Function afGetDataReceiveFilePath(ByRef rintUL_JidoRenkeiFolder)
'************************************************************************
'*  関数名      : function afGetDataReceiveFilePath() 
'*  機能概要    : 自動連携ﾌｫﾙﾀﾞﾊﾟｽ(ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ)の取得
'*  引数        : rintUL_JidoRenkeiFolder : 発注UL_自動連携フォルダ
'   戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.05.08 No.15_001 カクヤス対応 by 安田
'************************************************************************

	afGetDataReceiveFilePath = false
	
	Dim xParameterList
	Dim xSql
	Dim xFilePath

	'パラメータのクリア
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ"
	xSql = xSql & "   FROM M_ｺﾝﾄﾛｰﾙ  WITH(NOLOCK) "
	xSql = xSql & "  WHERE ID = 1"

	'SQL実行
	Select Case cfGetSearchData_Param(xSql, xParameterList, xFilePath, "afGetDataReceiveFilePath(kihon_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		rintUL_JidoRenkeiFolder = xFilePath + "FTP" + Right("00000000" & aplngLogonKigyoCd, 8)
	End Select
	
	Set xParameterList = Nothing 
	afGetDataReceiveFilePath = true
End Function
%>