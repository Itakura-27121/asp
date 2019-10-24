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
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時、確定押下時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*  　　　　　　: Rev 18.6.15  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	'■変数宣言
	Dim objBASP
	Dim apintResult

	Dim aplngSentakuKigyoCd				'選択企業CD
	Dim aplngTenpoCD					'店舗CD
	Dim aplngShiiresakiCD				'仕入先CD
	Dim apintModeFlag
	Dim apstrSeisanShiireDay			'精算仕入日
	Dim aplngDenpyoNum					'伝票番号
	Dim apintSelectTenpoIdxFlg			'0:aplngTenpoCDに店舗CD, 1:aplngTenpoCDに店舗Index
	Dim apstrKitenDay
	Dim apKaikakeShimetList()
	Dim apintDefault_DispMode
	Dim apintGatsudoFlg
	Dim apintKessanDay
	Dim apstrShiireDay					'仕入日
	Dim apstrComment					'エラーコメント
	Dim apCommentFontsize				'コメントフォントサイズ	
    Dim apintUsingDateFlg           '使用日利用区分フラグ(0:利用しない、1:利用する（指定無しを許可）、2:利用する（指定無しを許可しない）)
    Dim apintUsingDateDefaultNum    '使用日初期値
    
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If
    
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります

	Set objBASP 					= Server.CreateObject("BASP21")
	apstrLogName     				= cfRequestToCStr("strLogName")
	aplngTenpoCD   					= cfRequestToCLng("intTenpo",0)						'選択された店舗CD
	aplngSentakuKigyoCd   			= cfRequestToCLng("lngSentakuKigyoCD",0)			'選択された企業CD
	aplngShiiresakiCD   			= cfRequestToCLng("lngShiiresakiCD",0)				'選択された仕入先
	apintModeFlag       			= cfRequestToCLng("intModeFlag",0)
	apstrSeisanShiireDay			= cfRequestToCStr("strSeisanShiireDay")				'精算仕入日
	apintDefault_DispMode			= cfRequestToCLng("intDefault_DispMode", 0)   		'画面フェーズ
	apintKessanDay					= cfRequestToCLng("intKessanDay", 0)   '
	apintGatsudoFlg					= cfRequestToCLng("intGatsudoFlg", 0)   '
	aplngDenpyoNum					= cfRequestToCLng("lngDenpyoNum",0)					'伝票番号
	apstrKitenDay    	        	= cfRequestToCStr("strKitenDay")
	apintFcMode						= cfRequestToCLng("intFcMode", 0)
	apintSelectTenpoIdxFlg			= cfRequestToCLng("intSelectTenpoIdx", 0)			'店舗セレクトボックスIndex
	apstrShiireDay					= cfRequestToCStr("strShiireDay")					'仕入日
	Set objBASP = Nothing

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If

	'--------------------------------------------------
	' 変更時処理
	'--------------------------------------------------
	'メッセージフォントサイズ
	If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		apCommentFontsize = "style='font-size:12;'"
	ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		apCommentFontsize = "style='font-size:15;'"
	Else
		apCommentFontsize = ""
	End If
	
	Select Case apintModeFlag
	Case 1	'【仕入先変更時】
		
		If aplngShiiresakiCD <> 0 Then
			'▼消費税端数処理区分/桁数取得
			If Not(afGetSyouhizei()) Then
			    Call asSetErrResult()
			End If
		End If
		
		'▼備考・備考(仕入先)判断
		If Not(afBikouCheck()) Then
		    Call asSetErrResult()
		End If
		
		
	
	Case 2	'【店舗変更時】
		
		If apintSelectTenpoIdxFlg <> 0 Then  		'店舗セレクトボックス選択時(店舗Index)
			aplngTenpoCD = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngSentakuKigyoCd, apintSelectTenpoIdxFlg, apblnConst_DebugMode)
		End If
		
		'▼FC区分判断
		If Not(afFCKubunCheck()) Then
		    Call asSetErrResult()
		End If

	Case 3	'【精算仕入日変更時】
		apstrComment = ""
		
		'▼コメント表示部情報の取得
		'在庫
		If Not(asJudgZaiko()) Then
		    Call asSetErrResult()
		End If
		
		'買掛
		If apstrComment = "" Then
			If Not(asGetComment()) Then
			    Call asSetErrResult()
			End If
		End If
		
		If apstrComment = "" Then
		 '【確定使用可能】---------------------------
			Response.Clear()
			Response.Write("comment_none")
			Response.End
		Else
			apstrComment = apstrComment + "</TABLE>"
		End If
		%>
		<input type="hidden" id="hidstrComment"      value="<%=apstrComment%>" />
<%	End Select

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase


Sub asSetErrResult()
'************************************************************************
'*  関数名    : Sub asSetErrResult()
'*  機能概要  : エラー時の画面表示セット
'*  引数      : 
'*  備考      :
'*  更新履歴  : Rev 13. 2. 1 新規作成 by 安田
'*            : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************

		Select Case apintResult
		Case G_CON_RESULT_CODE_NG                   'サーバーエラー発生
			Response.Clear()
			Response.Write("err")
			Response.End
        Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE    'タイムアウトエラー
			Response.Clear()
			Response.Write("timeout")
			Response.End
		Case SQL_DATA_NONE                          '検索結果無し
			Response.Clear()
			Response.Write("data_none")
			Response.End
		End Select

End Sub


Function afGetSyouhizei()
'************************************************************************
'*  関数名      : Function afGetSyouhizei
'*  機能概要    : 消費税端数処理区分/桁数取得
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xList()
	Dim xListCnt
    Dim xResultCode

	afGetSyouhizei = False

	Set xParameterList = New ParameterList

	xSql = "SELECT"
	xSql = xSql & "  消費税端数処理区分"
	xSql = xSql & " ,消費税端数桁数"
	xSql = xSql & " ,合計端数処理区分"
	xSql = xSql & " ,合計端数桁数"
	xSql = xSql & " FROM M_企業仕入先"
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	xSql = xSql & " AND 仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	'仕入先CD…Numeric(8, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xList, "afGetSyouhizei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintResult = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

%>	
	<input type="hidden" name="hidSyouhizeiKubun_Ajax" 	value="<%=xList(0,0)%>"><!--消費税端数処理区分-->
	<input type="hidden" name="hidSyouhizeiKeta_Ajax" 	value="<%=xList(1,0)%>"><!--消費税端数桁数-->
	<input type="hidden" name="hidGoukeiKubun_Ajax" 	value="<%=xList(2,0)%>"><!--合計端数処理区分-->
	<input type="hidden" name="hidGoukeiKeta_Ajax" 		value="<%=xList(3,0)%>"><!--合計端数桁-->
<%
	afGetSyouhizei = true

End function

Function afBikouCheck()
'************************************************************************
'*  関数名      : Function afBikouCheck
'*  機能概要    : 備考、備考(仕入先)項目非表示
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xList()
	Dim xListCnt
    Dim xResultCode

	afBikouCheck = False

	Set xParameterList = New ParameterList

	xSql = "SELECT"
	xSql = xSql & " 備考区分"
	xSql = xSql & " FROM M_摘要管理"
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	xSql = xSql & " AND 仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	'仕入先CD…Numeric(8, 0)
	xSql = xSql & " AND 備考区分 > 0 "

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xList, "afBikouCheck(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	%>
		<input type="hidden" id="idBikoHyojiFlg_Ajax" 	 value="1">
		<input type="hidden" id="idBikoKbn_Ajax"				 value="<%=xList(0, 0)%>">
	<%
    Case SQL_DATA_NONE
	%>
		<input type="hidden" id="idBikoHyojiFlg_Ajax" 	 value="0">
		<input type="hidden" id="idBikoKbn_Ajax"				 value="0">
	<%
    Case Else
        'SQL_NG
		apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	afBikouCheck = true

End function


Function afFCKubunCheck()
'************************************************************************
'*  関数名      : Function afFCKubunCheck
'*  機能概要    : FC区分判定
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xList()
	Dim xListCnt
    Dim xResultCode

	afFCKubunCheck = False

	Set xParameterList = New ParameterList

	xSql = "SELECT"
	xSql = xSql & " FC区分"
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	xSql = xSql & " AND 店舗CD = ? "
	Call xParameterList.AddNumeric(aplngTenpoCD, 4, 0)	'店舗CD…Numeric(8, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xList, "afFCKubunCheck(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    If xList(0,0) = "1" Then
		    Response.Clear()
		    Response.Write("fckubun_1")
		    Response.End
	    End If
    Case SQL_DATA_NONE
		apintResult = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select	

	afFCKubunCheck = true

End function


Function asGetComment()
'************************************************************************
'*	関数名			: asGetComment
'*	機能概要		: コメント表示部情報の取得(確定ボタン制御)
'*	引数			: 
'*	備考			: ※編集時、meisai_vbs.aspのasGetCommentも修正
'*	更新履歴		: Rev 13. 2. 1 新規作成 by 安田
'*                  : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xKaikakeShimeDay
	Dim xstrStartDay
	Dim xstrKaikakeGatsudo
    Dim xResultCode
	
	If aplngShiiresakiCD <> 0 Then
		Set xParameterList = New ParameterList

		xSql = ""
		xSql = xSql & " SELECT "
		xSql = xSql & " 	  買掛締年月日"
		xSql = xSql & " FROM  VK_買掛制御日"
		xSql = xSql & " WHERE 企業CD = ?"
		Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
		xSql = xSql & " AND 仕入先CD = ? "
		Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)		'仕入先CD:Numeric(8, 0)

		'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, apKaikakeShimetList, "asGetComment(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
		'正常
			'買掛締年月日>= 精算仕入日
			If apKaikakeShimetList(0,0) >= apstrSeisanShiireDay Then
				xKaikakeShimeDay = apKaikakeShimetList(0,0)
				If Right(xKaikakeShimeDay ,2) = "99" Then
					if CLng(apintGatsudoFlg)=1 then
						if CLng(Right(apKaikakeShimetList(0,0),2)) <= CLng(apintKessanDay) then
							xstrKaikakeGatsudo =  CLng(Left(apKaikakeShimetList(0,0),4)) & "/" & right("0" & Mid(apKaikakeShimetList(0,0),6,2),2)
						else
							xstrKaikakeGatsudo = Datepart("yyyy",Dateadd("m",1,apKaikakeShimetList(0,0))) & "/" & right("0" & Datepart("m",Dateadd("m",1,apKaikakeShimetList(0,0))),2)
						end if
					else
						if CLng(Right(apKaikakeShimetList(0,0),2)) > CLng(apintKessanDay) or CLng(apintKessanDay)=99 then
							xstrKaikakeGatsudo =  CLng(Left(apKaikakeShimetList(0,0),4)) & "/" & right("0" & Mid(apKaikakeShimetList(0,0),6,2),2)
						else
							xstrKaikakeGatsudo = Datepart("yyyy",Dateadd("m",-1,apKaikakeShimetList(0,0))) & "/" & right("0" & Datepart("m",Dateadd("m",-1,apKaikakeShimetList(0,0))),2)
						end if
					end if
					Call csGetGetudoDate(xstrKaikakeGatsudo, apintKessanDay, apintGatsudoFlg, xstrStartDay, xKaikakeShimeDay)
				End If
				
			 '【確定使用可否】---------------------------
			 	If apstrComment = "" Then apstrComment =  "<TABLE>" End If
			   	apstrComment = apstrComment + "<TR><TD class='forMessage' " + apCommentFontsize + ">買掛締済みです。『" +xKaikakeShimeDay + "』以前の精算仕入日の登録および訂正はできません。</TD></TR>"
			End If
        Case SQL_DATA_NONE
			'データ無し処理
            apintResult = G_CON_RESULT_CODE_NG
			Set xParameterList = Nothing
			Exit Function
        Case Else
            apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Set xParameterList = Nothing
			Exit Function
        End Select

	End If

End Function


Function asJudgZaiko()
'************************************************************************
'*	関数名			: asJudgZaiko
'*	機能概要		: 在庫データ判断(確定ボタン制御)	
'*	引数			: 
'*	備考			: ※編集時、meisai_vbs.aspのasJudgZaikoも修正
'*	更新履歴		: Rev 13. 2. 1 新規作成 by 安田
'*                  : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xJudgZaikoList()
	Dim xstrGatsudo
	Dim xstrKitenDay
	Dim xstrStartDay
	Dim xstrEndDay
	Dim xstrZaikoShimeYM
	Dim xstrShiireGatsudo
    Dim xResultCode
	
	asJudgZaiko = false
	
	Set xParameterList = New ParameterList

	'消費税率ｾｯﾄ
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 	  締年月"
	xSql = xSql & " FROM  M_在庫ｺﾝﾄﾛｰﾙ "
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xJudgZaikoList, "asJudgZaiko(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select


	'M_在庫ｺﾝﾄﾛｰﾙにデータが存在
	'▼M_在庫ｺﾝﾄﾛｰﾙの締年月度+1ヶ月開始日を取得
	xstrZaikoShimeYM = Datepart("yyyy",Dateadd("m",1,xJudgZaikoList(0,0))) & "/" & right("0" & Datepart("m",Dateadd("m",1,xJudgZaikoList(0,0))),2)
	Call csGetGetudoDate(xstrZaikoShimeYM, apintKessanDay, apintGatsudoFlg, xstrStartDay, xstrKitenDay)
	
	'▼M_在庫ｺﾝﾄﾛｰﾙの締年月度+2ヶ月終了日を取得
	xstrZaikoShimeYM = Datepart("yyyy",Dateadd("m",2,xJudgZaikoList(0,0))) & "/" & right("0" & Datepart("m",Dateadd("m",2,xJudgZaikoList(0,0))),2)
	Call csGetGetudoDate(xstrZaikoShimeYM, apintKessanDay, apintGatsudoFlg, xstrKitenDay, xstrEndDay)
	
	'精算仕入日月度
	Call csGetGetudo(apstrSeisanShiireDay, apintKessanDay, apintGatsudoFlg, xstrShiireGatsudo)
	
	If xJudgZaikoList(0,0) >= xstrShiireGatsudo Then
	
		'【確定使用可否】---------------------------
			If apstrComment = "" Then apstrComment = "<TABLE>" End If
		  apstrComment = apstrComment + "<TR><TD class='forMessage'" + apCommentFontsize + ">在庫締が行われているため伝票の登録および訂正は行えません。</TD></TR>"
	
	End If
	If  xstrStartDay > apstrSeisanShiireDay Or xstrEndDay < apstrSeisanShiireDay Then
	
		'【確定使用可否】---------------------------
		  If apstrComment = "" Then apstrComment = "<TABLE>" End If
		  apstrComment = apstrComment + "<TR><TD class='forMessage'" + apCommentFontsize + ">" + xstrStartDay + "～" + xstrEndDay + "のデータのみ登録および訂正可能です。</TD></TR>"
	End If
	
	asJudgZaiko = true
	
End Function
%>
