<%@ Language=VBScript %>
<% Option Explicit %>
<!-- list.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->              <%'format関数ファイル(スクリプト作成)'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <%'共通HTML定義ファイル'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/tb/common/include.asp"-->
<!--#INCLUDE FILE="../tbf080/error.asp"-->
<!--#INCLUDE FILE="../tbf080/common_vbs.asp"-->
<!--#INCLUDE FILE="../tbf080/list_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 検索結果表示のajax処理
'*  備考        : 
'*  更新履歴    : Rev 11.5.9   新規作成 by 神田
'*              : Rev 11.12.22 新勤怠管理対応 by 高木
'*              : Rev 14.9.19  締範囲内における研修者存在時に警告メッセージ by 藤本
'*              : Rev 14.12.15 既存不具合対応(指マークにならない・PA処理月度表示) by 安田
'*              : Rev 15.1.22  日付切替対応時の改修漏れ対応 by 土井
'*              : Rev 15.1.26  include修正＆コードチェック対応 by 吉村
'*              : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*				: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************

	'結果出力
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	
'◆◆変数宣言◆◆
Dim aplngKigyoCd		'企業CD
Dim apstrToday			'本日度
Dim	apstrMonth			'今月度
Dim	apstrMonthPA		'今月度PA
Dim apstrTenpoNm		'店舗

Dim apstrShimeDay		'勤怠締日
Dim apstrShimeDayPA		'勤怠締日PA
Dim apintGetudoFlg		'月度ﾌﾗｸﾞ
Dim apintGetudoFlgPA	'月度ﾌﾗｸﾞPA

Dim apstrLastShime		'締F締年月
Dim apstrLastShimePA	'締F締年月PA
Dim apstrLastShime_Fr	'締F締日_From
Dim apstrLastShimePA_Fr	'締F締日PA_From
Dim apstrLastShime_To	'締F締日_To
Dim apstrLastShimePA_To	'締F締日PA_To

Dim apintSyoriFlg
Dim apintSyoriFlgPA
Dim apintSyoriResult
Dim apintSyoriResultPA

Dim aplngOwnerKigyoCD	'FC企業CD(通常：FCｵｰﾅｰ FCｼﾞｰ機能：FCｻﾞｰ)
Dim apintShimeJoken		'締単位条件(0:企業 1:直営/FC 2:FCｼﾞｰ機能時)
Dim apShimeTani

Dim apstrShimeYotei		'締対象年月


Dim apintBtnFlg				'--- 処理ﾎﾞﾀﾝﾌﾗｸﾞ（0：検索実行、1：検索実行（解除）、2：締処理、3：締解除処理）
Dim apintTenpoChkFlg		'--- 店舗確認状況の表示ﾌﾗｸﾞ（0:表示、1:非表示）
Dim apintShimeChkFlg		'--- 締処理可能かの判断ﾌﾗｸﾞ【社員】（0:可能、1:不可能）
Dim apintShimeChkFlg_PA		'--- 締処理可能かの判断ﾌﾗｸﾞ【PA】（0:可能、1:不可能）
Dim apintShimeDataFlg		'--- 締データの有無ﾌﾗｸﾞ（0:締データなし、1:締データあり）
Dim apintShimeDataFlg_PA	'--- 締データの有無ﾌﾗｸﾞ（0:締データなし、1:締データあり）
Dim apintGetShimeDataFlg	'--- 締データの取得ﾌﾗｸﾞ（0:処理成功、8:処理失敗(後処理継続)、9:処理失敗(処理終了)）

Dim aplngMstKigyoCd			'--- ﾏｽﾀ取得企業ｺｰﾄﾞ（FC店舗設定を加味）

Dim apstrKensyuMessage		'--- 締時に研修者を含んでいた場合の警告メッセージ

Dim apstrKigyoCdData()		'--- 表示対象企業ﾃﾞｰﾀ
Dim apstrGetKigyoSql		'--- 企業ﾃﾞｰﾀ取得sql

Dim apstrKintaiChkSql		'--- 勤怠確認区分取得SQL格納変数
Dim apstrKintaiChkData()	'--- 勤怠データ確認ﾃﾞｰﾀ
Dim apintKintaiChkCnt		'--- 勤怠データ確認ﾃﾞｰﾀ件数

Dim apintKigyoSettingCount			'--- 企業設定単位のｶｳﾝﾄ
Dim apstrSettingKigyoCdList			'--- 企業設定単位の企業ｺｰﾄﾞﾘｽﾄ
Dim apstrSettingTenpoCdList()		'--- 企業設定単位の対象店舗の店舗ｺｰﾄﾞﾘｽﾄ
Dim apstrSettingTenpoCdList_All()	'--- 企業設定単位の対象店舗の店舗ｺｰﾄﾞﾘｽﾄ（全企業単位）

Dim apintKensyuExistFlg		'--- 研修者が締範囲内にいるかどうか
Dim apintKensyuExistFlg_PA	'--- 研修者が締範囲内にいるかどうか(Part/Arbeit)

	Call csCollectOperationLog("検索結果表示")
	Call asMain_list


Sub asMain_list()

Dim xIdx
Dim xKigyoCd
Dim xKigyoCd2
Dim xTenpoCdList
Dim xFlg

On Error Resume Next

    'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Exit Sub
	End If

	'DB接続
	If Not cfConnectDatabase() Then
		Call asEditError(99)
		Exit Sub
	Else
		'ﾒｲﾝ処理
		If afGetData_List() = True Then
			
			xFlg = true
			
			If Request("hidPhase") > "0" Then

				xKigyoCd2 = split(apstrSettingKigyoCdList,",")

				'--- 表示企業分ループし、全ﾌﾗｸﾞが<>1であればhtml作成
				'--- ﾌﾗｸﾞ= true
				for xIdx = 0 to apintKigyoSettingCount - 1
					
					if apintFcKbn = 1 then
						xKigyoCd = apstrKigyoCdData(0,xIdx)
					else
						xKigyoCd = xKigyoCd2(xIdx)
					end if
					
					'--- 企業設定単位の店舗情報取得
					if Not(afGetKigyoSettingTenpoList(xKigyoCd, xTenpoCdList)) then
						Call asEditError(99)
						Call cfCloseDatabase()
						Exit sub
					end if

					'--- 通常機能の場合、ﾃﾞｰﾀ取得企業がﾛｸﾞｲﾝ企業CD
					if apintFcKbn = 0 then xKigyoCd = aplngKigyoCd

					'--- 勤怠締Fより締ﾃﾞｰﾀ（処理状況）取得
					If Not afGetShimeF_sub(xKigyoCd, xTenpoCdList) Then
						Call asEditError(99)
						Call cfCloseDatabase()
						Exit sub
					end if
					
					If CLng(apintSyoriFlg) = 1 or CLng(apintSyoriFlgPA) = 1 Then
						xFlg = false
					end if
				next
			end if
			if xFlg = true then
			'処理が終了
				'html 表示
				Call asMakeHtml_List()
			End If
		End If
		
		'DB接続解除
		Call cfCloseDatabase()

	End If
	If err<>0 Then
		'ここのエラーに捕まる場合、「On Error Resume Next」を外してIEのF12開発者ツールでコンソールログを見ること
		Call csOutputLogTxt(err.number, "asMain_list(list.asp):" & err.Description & ":" & err.Source, "Error", apstrID)
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		Call asEditError(99)
		Exit Sub
	End If

end sub
%>

<%
Function afGetData_List()
'************************************************************************
'*  関数名　　: Function afGetData_List() 
'*  版数　　　: 001
'*  機能概要　: 検索結果部メイン処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　: Rev 11.12.22 新勤怠管理対応 by 高木
'*            : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim objBASP

Dim xSelKigyo
Dim xSelFCOwner
Dim xKigyoCd
Dim xArrayKigyoCd
Dim xChkSyain
Dim xChkPA
Dim xMstKigyoData()

Dim xIdx
Dim xWorkChkPA

	afGetData_List = False

	'** 変数設定 **
	Set objBASP = Server.CreateObject("BASP21")
	aplngKigyoCd        = Trim(CStr(Session("wk_ComCD")))		'企業CD
	apstrShimeYotei     = Trim(CStr(Request("hidShimeM")))		'締対象月度
	aplngOwnerKigyoCD   = Trim(CStr(Request("selTenpo")))		'FC企業CD(通常：FCｵｰﾅｰ FCｼﾞｰ機能：FCｻﾞｰ)
	apintShimeJoken     = Trim(CStr(Request("hidrdoShime")))	'締単位(0:企業 1:直営/FC 2:FCｼﾞｰ機能時)
	If apintShimeJoken ="" Then
		if CLng(Right(Session("PROCID"),1)) = 1 then
			apintShimeJoken = 2
		else
			apintShimeJoken = 0
		end if
	End If
	apstrTenpoNm	    = objBASP.Base64(Trim(CStr(Request("selTenpoNm"))), 5)		'店舗ﾃﾞｰﾀ
	
	
	apstrID			= Trim(Cstr(Session("PROCID")))
	apstrUserId		= Trim(CStr(Session("LogonID")))
	apintFcKbn		= Trim(CLng(Right(Session("PROCID"),1)))
	apintTenpoKbn	= 9
	apstrKitenbi	= objBASP.Base64(Trim(CStr(Request("hidKitenbi"))), 5)

	apintTenpoChkFlg	= Trim(CStr(Request("hidrdoTenpoKakunin")))	'--- 店舗確認状況ﾌﾗｸﾞ	
	apintBtnFlg			= Trim(CStr(Request("hidBtnFlg")))	'--- 処理ﾎﾞﾀﾝﾌﾗｸﾞ
	
	apstrSettingKigyoCdList	= Trim(CStr(Request("hidSettingKigyoCdList")))
	apintKigyoSettingCount	= Trim(CStr(Request("hidKigyoSettingCount")))
	
	apintKintaiMstFlg		= Trim(CStr(Request("hidKintaiMstFlg")))
	apintKintaiChkKbnFlg	= Trim(CStr(Request("hidKintaiChkKbnFlg")))
	
	Set objBASP = Nothing
	

	select case apintShimeJoken
	case 0
		xSelKigyo	= 0
		xSelFCOwner = 0
	case 1
		xSelKigyo	= 0
		xSelFCOwner = aplngOwnerKigyoCD
	case 2
		xSelKigyo	= aplngOwnerKigyoCD
		xSelFCOwner = 0
	end select
	'--- 企業ﾃﾞｰﾀ取得SQL作成
	apstrGetKigyoSql = afGetKigyoSql(xSelKigyo,xSelFCOwner)
	'--- 勤怠確認区分取得SQL作成
	apstrKintaiChkSql = afGetKintaiChkSql(xSelKigyo,xSelFCOwner)
	
	if apintShimeJoken = 2 then 
	'--- FCｼﾞｰ機能時、企業リストの取得
		if Not(afGetKigyoData) then
			Exit Function
		end if
	end if
	
	'--- 企業のマスタ設定取得
	If Not (afGetTenpoKakuninData) Then
		Exit Function
	End If
			
	select case Request("hidPhase")
	case "1", "3"
	'ﾃﾞｰﾀ更新(1:締処理、3:締解除処理)
		
		xArrayKigyoCd	= split(apstrSettingKigyoCdList,",")
		xChkSyain		= split(Request("chkSyain"),",")
		xChkPA			= split(Request("chkPA"),",")
		
		'--- 表示企業分ループ
		for xIdx = 0 to apintKigyoSettingCount - 1
			
			'--- ﾏｽﾀ取得企業
			if apintFcKbn = 1 then
			'--- FCｼﾞｰ機能（引継ぎ企業のFC設定区分よりﾏｽﾀ取得企業を判断）
				
				'--- ﾏｽﾀ取得企業の取得
				if Not(afGetMstKigyoCd(afGetKintaiChkSql(xArrayKigyoCd(xIdx),aplngOwnerKigyoCD),xMstKigyoData)) then
					Exit Function
				end if
				
				if CLng(xMstKigyoData(1, 0)) = 1 then
					xKigyoCd = clng(xMstKigyoData(2, 0))	'--- FCｼﾞｰ企業CD
				else
					xKigyoCd = clng(xMstKigyoData(0, 0))	'--- FCｻﾞｰ企業CD
				end if
			else
			'--- 通常本部機能（引継ぎ企業CDがﾏｽﾀ取得企業）
				xKigyoCd = xArrayKigyoCd(xIdx)
			end if
		
			'対象企業のﾏｽﾀﾃﾞｰﾀ取得
			If Not afGetData(xKigyoCd) Then
				Exit Function
			End If
			
			If xChkSyain(xIdx) = "true" Then
				
				if xChkPA(xIdx) = "true" then
					xWorkChkPA = 1
				else
					xWorkChkPA = 0
				end if
				'--- 社員締/解除
				If Not afUpdate(0,apstrShimeYotei,apstrLastShime_Fr,apstrLastShime_To,xWorkChkPA,xArrayKigyoCd(xIdx),xIdx) Then
					Exit Function
				End If
			End If

			If xChkPA(xIdx) = "true" Then
				'--- PA締/解除
				If Not afUpdate(1,apstrShimeYotei,apstrLastShimePA_Fr,apstrLastShimePA_To,0,xArrayKigyoCd(xIdx),xIdx) Then
					Exit Function
				End If
			End If
		next
	
	case Else
	'対象データ検索
	End select

	afGetData_List = True

End Function
%>

<%
Function afGetData(rKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetData() 
'*  機能概要　: マスタデータ取得
'*  引数　　　: rKigyoCd	:企業ｺｰﾄﾞ
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.12.22 新規作成 by 高木
'*            : Rev 15.1.22  日付切替対応時の改修漏れ対応 by 土井
'*            : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql 
Dim xData()
Dim xCnt
Dim xSystemDate
Dim xSystemDate2
Dim xResultCode
	
	afGetData = False	'初期化
    
	xSql = "SELECT 日付切替時刻,締日,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA,日付切替区分 FROM M_勤怠基本 WHERE 企業CD = " & rKigyoCd'aplngKigyoCd
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetData(list.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
	    'ﾃﾞｰﾀ無し
		if clng(aplngKigyoCd) = clng(rKigyoCd) then
			apintGetShimeDataFlg = 9	'--- 処理終了
			Call asEditError(1)
			Exit Function
		else
			'--- ﾛｸﾞｲﾝ企業の設定を取得
			xSql = "SELECT 日付切替時刻,締日,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA,日付切替区分 FROM M_勤怠基本 WHERE 企業CD = " & aplngKigyoCd
            xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetData(list.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
			    'ﾃﾞｰﾀ無し
				Call asEditError(1)
				apintGetShimeDataFlg = 8	'--- 後処理継続
				Exit Function
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
			        'ｴﾗｰ
				    Call asEditError(99)
                Else
			        'ｴﾗｰ
				    Call asEditError(98)
                End If
				apintGetShimeDataFlg = 9	'--- 処理終了
				Exit Function
            End Select
		end if
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	        'ｴﾗｰ
		    Call asEditError(99)
        Else
	        'ｴﾗｰ
		    Call asEditError(98)
        End If
		apintGetShimeDataFlg = 9	'--- 処理終了
		Exit Function
    End Select

	apstrShimeDay    = xData(1,0)		'締日
	apintGetudoFlg   = xData(2,0)		'月度ﾌﾗｸﾞ
	apstrShimeDayPA  = xData(3,0)		'締日PA
	apintGetudoFlgPA = xData(4,0)		'月度ﾌﾗｸﾞPA
	xSystemDate      = cfSetDatetime	'システム日付
	
	'日付切替区分対応（日付切替時刻までを当日として扱うか、前日として扱うか）
	xSystemDate2=cfSetDatetime()
    If xData(0,0) = "00:00" Then
        xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
    Else        
        If xData(5,0) = "0" Then
            If Format(xSystemDate2,"HH:NN") < xData(0,0) Then
                xSystemDate = Format(DateAdd("d", -1, xSystemDate2),"YYYY/MM/DD")
            Else                
                xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
            End If            
        Else
            If Format(xSystemDate2,"HH:NN") < xData(0,0) Then
                xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
            Else
                xSystemDate = Format(DateAdd("d", 1, xSystemDate2),"YYYY/MM/DD")
            End If            
        End If    
    End If
	apstrToday=xSystemDate
	
	Call csGetGetudo(apstrToday,apstrShimeDay,apintGetudoFlg,apstrMonth)		'月度取得
	Call csGetGetudo(apstrToday,apstrShimeDayPA,apintGetudoFlgPA,apstrMonthPA)	'月度PA取得

	'締対象年月の開始日、終了日取得
    Call csGetGetudoDate(apstrShimeYotei,apstrShimeDay,apintGetudoFlg,apstrLastShime_Fr,apstrLastShime_To)			
	'締対象年月の開始日、終了日取得(パート/アルバイト)
    Call csGetGetudoDate(apstrShimeYotei,apstrShimeDayPA,apintGetudoFlgPA,apstrLastShimePA_Fr,apstrLastShimePA_To)	

	apintGetShimeDataFlg = 0	'--- 処理成功
	afGetData = True	'戻値ｾｯﾄ
			
End Function
%>

<%
Function afGetMstKigyoCd(vSql, ByRef rTempTbl())
'************************************************************************
'*  関数名　　: Function afGetMstKigyoCd() 
'*  機能概要　: ﾏｽﾀ取得企業の取得
'*  引数　　　: vSql	:ﾏｽﾀ取得企業取得SQL
'*  引数　　　: rTempTbl:ﾏｽﾀ取得企業取得ﾃﾞｰﾀ
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.12.22 新勤怠管理対応 by 高木
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql		'SQL文字列
Dim xTempCnt	'件数
Dim xResultCode

	afGetMstKigyoCd = false
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "		企業CD"
	xSql = xSql & "		,FC店舗設定"
	xSql = xSql & "		,設定対象企業CD"
	xSql = xSql & " FROM ("
	xSql = xSql & vSql
	xSql = xSql & "		 ) WK_ﾏｽﾀ取得企業"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "		企業CD"
	xSql = xSql & "		,FC店舗設定"
	xSql = xSql & "		,設定対象企業CD"
''	Call csOutputLogTxt(err.number, "afGetKigyoData(list.asp)" & ":【SQL】" & xSql, "Debug", apstrID)

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, rTempTbl, "afGetMstKigyoCd(list.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Call asEditError(-99)
		Exit Function
    End Select

	afGetMstKigyoCd = true

End Function
%>

<%
Function afGetKigyoData()
'************************************************************************
'*  関数名　　: Function afGetKigyoData() 
'*  機能概要　: 企業のマスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.12.22 新勤怠管理対応 by 高木
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql		'SQL文字列
Dim xTempCnt	'件数
Dim xResultCode

	afGetKigyoData = false
	
	xSql = apstrGetKigyoSql
''	Call csOutputLogTxt(err.number, "afGetKigyoData(list.asp)" & ":【SQL】" & xSql, "Debug", apstrID)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, apstrKigyoCdData, "afGetKigyoData(list.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		redim apstrKigyoCdData(0, 0)
		apstrKigyoCdData(0, 0) = aplngKigyoCd
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Call asEditError(-99)
		Exit Function
    End Select

	afGetKigyoData = true

End Function
%>

<%
Function afGetTenpoKakuninData()
'************************************************************************
'*  関数名　　: Function afGetTenpoKakuninData() 
'*  機能概要　: 企業のマスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.12.22 新勤怠管理対応 by 高木
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql		'SQL文字列
Dim xintKensu	'件数
Dim xResultCode
	
	afGetTenpoKakuninData = False
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "      WK_勤怠確認区分.企業CD"
	xSql = xSql & "     ,WK_勤怠確認区分.店舗CD"
	xSql = xSql & "     ,M_店舗.店舗名称"
	xSql = xSql & "     ,B_勤怠確認F.確認日時"
	xSql = xSql & "     ,B_勤怠確認F.確認日時PA"
	xSql = xSql & "     ,WK_勤怠確認区分.勤怠確認区分"
	xSql = xSql & "     ,WK_勤怠確認区分.FCｵｰﾅｰ企業CD"
	xSql = xSql & "     ,WK_勤怠確認区分.FC店舗設定"
	xSql = xSql & "     ,WK_勤怠確認区分.設定対象企業CD"
	xSql = xSql & "     ,B_勤怠確認F.月度"
	xSql = xSql & "     ,B_勤怠確認F.月度PA"
    xSql = xSql & "     ,CASE WHEN B_勤怠確認F.月度+'/01' >= B_勤怠確認F.月度PA+'/01'"
    xSql = xSql & "      THEN B_勤怠確認F.月度"
    xSql = xSql & "      ELSE B_勤怠確認F.月度PA"
    xSql = xSql & "      END AS 月度_大"
	xSql = xSql & " FROM"
	xSql = xSql & "     (" & apstrKintaiChkSql & ") WK_勤怠確認区分"
	xSql = xSql & "     LEFT JOIN B_勤怠確認F"
	xSql = xSql & "      ON WK_勤怠確認区分.企業CD = B_勤怠確認F.企業CD"
	xSql = xSql & "     AND WK_勤怠確認区分.店舗CD = B_勤怠確認F.店舗CD"
	xSql = xSql & "     LEFT JOIN M_店舗"
	xSql = xSql & "      ON WK_勤怠確認区分.企業CD = M_店舗.企業CD"
	xSql = xSql & "     AND WK_勤怠確認区分.店舗CD = M_店舗.店舗CD"
	if apintShimeJoken = 1 and aplngOwnerKigyoCD = "0" then
		xSql = xSql & " WHERE"
		xSql = xSql & "		WK_勤怠確認区分.FCｵｰﾅｰ企業CD = 0"
	end if
	xSql = xSql & "     ORDER BY"
	xSql = xSql & "			WK_勤怠確認区分.企業CD"
	xSql = xSql & "			,WK_勤怠確認区分.設定対象企業CD"
	xSql = xSql & "			,WK_勤怠確認区分.店舗CD"
''	Call csOutputLogTxt(err.number, "afGetTenpoKakuninData(list.asp)" & ":【SQL】" & xSql, "Debug", apstrID)


    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apintKintaiChkCnt, apstrKintaiChkData, "afGetTenpoKakuninData(list.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'ｴﾗｰ
		    apstrMessage = MSG_ERR001
        Else
		    'ｴﾗｰ
		    apstrMessage = MSG_ERR057
        End If
		Call asEditError(-99)
		Exit Function
    End Select
	
	'正常終了
	afGetTenpoKakuninData = True
	
End Function
%>

<%
Function afGetShimeF(vKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetShimeF() 
'*  機能概要　: 締ファイル取得
'*  引数　　　: vKigyoCd：企業ｺｰﾄﾞ（通常機能:ﾛｸﾞｲﾝ企業、FCｼﾞｰ機能:FCｻﾞｰ企業）
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　: Rev 11.12.22 新勤怠管理対応 by 高木
'*			　: Rev 14.9.19  締範囲内における研修者存在時に警告ﾌﾗｸﾞ by 藤本
'************************************************************************
Dim xTenpoCdList
Dim xTenpoGetKigyo

	'対象企業のﾏｽﾀﾃﾞｰﾀ取得
	If Not afGetData(aplngMstKigyoCd) Then
		Exit Function
	End If

	if apintFcKbn = 1 and aplngOwnerKigyoCD = "0" then
		xTenpoGetKigyo = vKigyoCd
	else
		xTenpoGetKigyo = aplngMstKigyoCd
	end if
	
	'--- 企業設定単位の店舗情報取得
	if Not(afGetKigyoSettingTenpoList(xTenpoGetKigyo, xTenpoCdList)) then
		exit function
	end if

	'--- 勤怠締Fより締ﾃﾞｰﾀ取得
	If Not(afGetShimeF_sub(vKigyoCd, xTenpoCdList)) Then Exit Function

	if apintBtnFlg = 1 then
	'--- 締解除処理
		
		'--- 勤怠締Fにﾃﾞｰﾀがない場合、"未締"とするための月度ｾｯﾄ
		'--- 社員
		apintShimeDataFlg = 0
		if apstrLastShime = "" then 
			apstrLastShime = Format(DateAdd("m", -1, apstrShimeYotei),"yyyy/mm")
		else
			apintShimeDataFlg = 1
		end if
		'--- PA
		apintShimeDataFlg_PA = 0
		if apstrLastShimePA = "" then 
			apstrLastShimePA = Format(DateAdd("m", -1, apstrShimeYotei),"yyyy/mm")
		else
			apintShimeDataFlg_PA = 1
		end if
		
	else
	'--- 締処理
	
		'------------------------------------------------------------------
		'-- 最終締日の取得(勤怠締Fにデータがない場合は、           --------
		'-- 勤怠 Or 応援から締日を判断　最旧データの1月度前を設定) --------
		'------------------------------------------------------------------
		'* 社員 *
		apintShimeDataFlg = 0
		'研修者存在判断（社員）
		If( Not afChkKensyusyaFromSyainM(0, vKigyoCd, xTenpoCdList))Then
			Exit Function
		End If
		If (apstrLastShime="" Or isnull(apstrLastShime)) Then
			If Not afGetKintaiF(0, vKigyoCd, xTenpoCdList) Then Exit Function
		else
			apintShimeDataFlg = 1
		End If
		'* PA *
		apintShimeDataFlg_PA = 0
		If( Not afChkKensyusyaFromSyainM(1, vKigyoCd, xTenpoCdList))Then
			Exit Function
		End If
		If (apstrLastShimePA="" Or isnull(apstrLastShimePA)) Then
			If Not afGetKintaiF(1, vKigyoCd, xTenpoCdList) Then Exit Function
		else
			apintShimeDataFlg_PA = 1
		End If
	end if	

	afGetShimeF = True	'戻値ｾｯﾄ
			
End Function
%>

<%
Function afGetShimeF_sub(vKigyoCd, vTenpoCd)
'************************************************************************
'*  関数名　　: Function afGetShimeF_sub() 
'*  機能概要　: 締ファイル取得
'*  引数　　　: vKigyoCd：企業ｺｰﾄﾞ（通常機能:ﾛｸﾞｲﾝ企業、FCｼﾞｰ機能:FCｻﾞｰ企業）
'*		　　　: vTenpoCd：店舗ｺｰﾄﾞ（指定無しの場合空文字、複数指定時はカンマ区切り）
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　: Rev 11.12.22 新勤怠管理対応 by 高木
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql 
Dim xData()
Dim xCnt
Dim xResultCode
	
	afGetShimeF_sub = False
	
	'値初期化
	apintSyoriFlg      = 0
	apintSyoriFlgPA    = 0
	apintSyoriResult   = 0
	apintSyoriResultPA = 0
	apstrLastShime     = ""
	apstrLastShimePA   = ""
	
	select case apintShimeJoken
	case 0, 1
	'企業、直営/FC
	
		if apintShimeJoken = 0 and vTenpoCd = "" then
		'--- 締単位【企業】で企業単位が１つの場合（店舗CD=0）
			xSql = " SELECT 締年月度,締年月度PA,処理中ﾌﾗｸﾞ,処理中ﾌﾗｸﾞPA,結果CD,結果CDPA"
			xSql = xSql & " FROM B_勤怠締F"
			xSql = xSql & " WHERE 企業CD = " & vKigyoCd 
			
		else
		'--- 締単位が企業で企業単位が複数ある場合、店舗分のﾃﾞｰﾀを作成
		'--- 直営/FC
			xSql = " SELECT MIN(締年月度) ,MIN(締年月度PA),"
			xSql = xSql & " WK_最終締.処理中ﾌﾗｸﾞ,WK_最終締.処理中ﾌﾗｸﾞPA,"
			xSql = xSql & " WK_最終締.結果CD,WK_最終締.結果CDPA"
			xSql = xSql & " FROM (SELECT M_店舗.企業CD,M_店舗.店舗CD,"
			xSql = xSql & "              CASE WHEN IsNUll(B_勤怠締F.締年月度,'')>=IsNUll(WK_企業締.締年月度,'')"
			xSql = xSql & "                   THEN IsNUll(B_勤怠締F.締年月度,'')"
			xSql = xSql & "                   ELSE IsNUll(WK_企業締.締年月度,'') END 締年月度,"
			xSql = xSql & "              CASE WHEN IsNUll(B_勤怠締F.締年月度PA,'')>=IsNUll(WK_企業締.締年月度PA,'')"
			xSql = xSql & "                   THEN IsNUll(B_勤怠締F.締年月度PA,'')"
			xSql = xSql & "                   ELSE IsNUll(WK_企業締.締年月度PA,'') END 締年月度PA,"
			xSql = xSql & "              IsNUll(B_勤怠締F.処理中ﾌﾗｸﾞ,0) 処理中ﾌﾗｸﾞ,"
			xSql = xSql & "              IsNUll(B_勤怠締F.処理中ﾌﾗｸﾞPA,0) 処理中ﾌﾗｸﾞPA,"
			xSql = xSql & "              IsNUll(B_勤怠締F.結果CD,0) 結果CD,"
			xSql = xSql & "              IsNUll(B_勤怠締F.結果CDPA,0) 結果CDPA"
			xSql = xSql & "         FROM M_店舗"
			xSql = xSql & "    LEFT JOIN B_勤怠締F"
			xSql = xSql & "           ON M_店舗.企業CD=B_勤怠締F.企業CD"
			xSql = xSql & "          AND  M_店舗.店舗CD=B_勤怠締F.店舗CD"
			xSql = xSql & "    LEFT JOIN (SELECT * FROM B_勤怠締F"
			xSql = xSql & "                WHERE 企業CD=" & vKigyoCd & " AND 店舗CD=0) WK_企業締"
			xSql = xSql & "           ON  M_店舗.企業CD=WK_企業締.企業CD"
			xSql = xSql & "        WHERE M_店舗.企業CD=" &  vKigyoCd 
			if apintShimeJoken = 1 then
				xSql = xSql & "      AND FCｵｰﾅｰ企業CD IN(" & aplngOwnerKigyoCD & ")"
			end if
			xSql = xSql & "			 AND M_店舗.店舗CD in (0, " & vTenpoCd & ")"
			xSql = xSql & "      ) WK_最終締"
			xSql = xSql & " GROUP BY WK_最終締.処理中ﾌﾗｸﾞ,WK_最終締.処理中ﾌﾗｸﾞPA,"
			xSql = xSql & " WK_最終締.結果CD,WK_最終締.結果CDPA	"
			xSql = xSql & " ORDER BY"
			xSql = xSql & "     WK_最終締.処理中ﾌﾗｸﾞ DESC"
			xSql = xSql & "     ,WK_最終締.処理中ﾌﾗｸﾞPA DESC"
		end if
		
	case 2	
	'FCｼﾞｰ機能時
		xSql = " SELECT"
		xSql = xSql & "     MIN( 締年月度 )"
		xSql = xSql & "     ,MIN( 締年月度PA )"
		xSql = xSql & "     ,WK_最終締.処理中ﾌﾗｸﾞ"
		xSql = xSql & "     ,WK_最終締.処理中ﾌﾗｸﾞPA"
		xSql = xSql & "     ,WK_最終締.結果CD"
		xSql = xSql & "     ,WK_最終締.結果CDPA"
		xSql = xSql & " FROM"
		xSql = xSql & "     ("
		xSql = xSql & "         SELECT"
		xSql = xSql & "             M_店舗.企業CD"
		xSql = xSql & "             ,M_店舗.店舗CD"
		xSql = xSql & "             ,CASE WHEN IsNUll( B_勤怠締F.締年月度 , '' ) >= IsNUll( WK_企業締.締年月度 , '' ) THEN IsNUll( B_勤怠締F.締年月度 , '' )"
		xSql = xSql & "             ELSE"
		xSql = xSql & "             IsNUll( WK_企業締.締年月度 , '' )"
		xSql = xSql & "             END"
		xSql = xSql & "             締年月度"
		xSql = xSql & "             ,CASE WHEN IsNUll( B_勤怠締F.締年月度PA , '' ) >= IsNUll( WK_企業締.締年月度PA , '' ) THEN IsNUll( B_勤怠締F.締年月度PA , '' )"
		xSql = xSql & "             ELSE"
		xSql = xSql & "             IsNUll( WK_企業締.締年月度PA , '' )"
		xSql = xSql & "             END"
		xSql = xSql & "             締年月度PA"
		xSql = xSql & "             ,IsNUll( B_勤怠締F.処理中ﾌﾗｸﾞ , 0 ) 処理中ﾌﾗｸﾞ"
		xSql = xSql & "             ,IsNUll( B_勤怠締F.処理中ﾌﾗｸﾞPA , 0 ) 処理中ﾌﾗｸﾞPA"
		xSql = xSql & "             ,IsNUll( B_勤怠締F.結果CD , 0 ) 結果CD"
		xSql = xSql & "             ,IsNUll( B_勤怠締F.結果CDPA , 0 ) 結果CDPA"
		xSql = xSql & "         FROM"
		xSql = xSql & "             M_店舗"
		xSql = xSql & "             LEFT JOIN"
		xSql = xSql & "             B_勤怠締F"
		xSql = xSql & "             ON"
		xSql = xSql & "                 M_店舗.企業CD = B_勤怠締F.企業CD"
		xSql = xSql & "             AND M_店舗.店舗CD = B_勤怠締F.店舗CD"
		xSql = xSql & "             LEFT JOIN"
		xSql = xSql & "             ("
		xSql = xSql & "                 SELECT"
		xSql = xSql & "                     *"
		xSql = xSql & "                 FROM"
		xSql = xSql & "                     B_勤怠締F"
		xSql = xSql & "                 WHERE"
		xSql = xSql & "                         企業CD = " & vKigyoCd
		xSql = xSql & "						AND 店舗CD = 0"
		xSql = xSql & "             )"
		xSql = xSql & "             WK_企業締"
		xSql = xSql & "             ON"
		xSql = xSql & "                 M_店舗.企業CD = WK_企業締.企業CD"
		xSql = xSql & "         WHERE"
		xSql = xSql & "                 M_店舗.企業CD = " & vKigyoCd
		if vTenpoCd <> "" then
			xSql = xSql & "			AND M_店舗.店舗CD in (" & vTenpoCd & ")"
		end if
		xSql = xSql & "     )"
		xSql = xSql & "     WK_最終締"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "     WK_最終締.処理中ﾌﾗｸﾞ"
		xSql = xSql & "     ,WK_最終締.処理中ﾌﾗｸﾞPA"
		xSql = xSql & "     ,WK_最終締.結果CD"
		xSql = xSql & "     ,WK_最終締.結果CDPA"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "     WK_最終締.処理中ﾌﾗｸﾞ DESC"
		xSql = xSql & "     ,WK_最終締.処理中ﾌﾗｸﾞPA DESC"
	end select
''	Call csOutputLogTxt(err.number, "afGetShimeF_sub(list.asp)" & ":【SQL】" & xSql, "Debug", apstrID)

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetShimeF_sub(list.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		apstrLastShime     = xData(0,0)	'締日
		apstrLastShimePA   = xData(1,0)	'締日PA	
		apintSyoriFlg      = xData(2,0)
		apintSyoriFlgPA    = xData(3,0)
		apintSyoriResult   = xData(4,0)
		apintSyoriResultPA = xData(5,0)
		apintGetShimeDataFlg = 0	'--- 処理成功
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'ｴﾗｰ
			apstrMessage = MSG_ERR001
        Else
		    'ｴﾗｰ
			apstrMessage = MSG_ERR057
        End If
		apintGetShimeDataFlg = 9	'--- 処理終了
		Exit Function
    End Select

	afGetShimeF_sub = True	'戻値ｾｯﾄ
	
End Function
%>

<%
Function afGetKintaiF(vShainKbn, vKigyoCd, vTenpoCd)
'************************************************************************
'*  関数名　　: Function afGetKintaiF() 
'*  機能概要　: 勤怠・応援データ取得
'*  引数　　　: vShainKbn	:社員区分 (0:社員 1:PA)
'*		　　　: vKigyoCd	:企業ｺｰﾄﾞ（通常機能:ﾛｸﾞｲﾝ企業、FCｼﾞｰ機能:FCｻﾞｰ企業）
'*		　　　: vTenpoCd	:店舗ｺｰﾄﾞ（指定無しの場合空文字、複数指定時はカンマ区切り）
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　: Rev 11.12.22 新勤怠管理対応（締ﾃﾞｰﾀがない場合の表示） by 高木
'*            : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xData()
Dim xCnt
Dim xSql
Dim xWhere
Dim xResultCode

	afGetKintaiF = False

	'取得条件を設定
	Select Case CLng(vShainKbn)
		Case 0
			xWhere = " AND M_社員.社員区分 = 0 "
		Case 1
			xWhere = " AND M_社員.社員区分 <> 0 "
	End Select

	xSql = "SELECT MIN(年月日)"
	xSql = xSql & " FROM (SELECT 年月日 "
	xSql = xSql & "       FROM B_勤怠F"
	xSql = xSql & "       INNER JOIN M_社員"
	xSql = xSql & "               ON B_勤怠F.企業CD = M_社員.企業CD"
	xSql = xSql & "              AND B_勤怠F.社員CD = M_社員.社員CD"
	xSql = xSql & "       WHERE B_勤怠F.企業CD = " & vKigyoCd & xWhere
	if vTenpoCd <> "" then
		xSql = xSql & "		AND B_勤怠F.店舗CD in (" & vTenpoCd & ")"
	end if
	xSql = xSql & "       UNION "
	xSql = xSql & "       SELECT 年月日 "
	xSql = xSql & "       FROM B_応援F"
	xSql = xSql & "       INNER JOIN M_社員"
	xSql = xSql & "               ON B_応援F.企業CD = M_社員.企業CD"
	xSql = xSql & "              AND B_応援F.社員CD = M_社員.社員CD "
	xSql = xSql & "       WHERE B_応援F.企業CD = " & vKigyoCd & xWhere
	if vTenpoCd <> "" then
		xSql = xSql & "		AND B_応援F.店舗CD in (" & vTenpoCd & ")"
	end if
	xSql = xSql & "      ) AS データ" 

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetKintaiF(list.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
		apintGetShimeDataFlg = 8	'--- 処理終了
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'ｴﾗｰ
			apstrMessage = MSG_ERR001
        Else
		    'ｴﾗｰ
			apstrMessage = MSG_ERR057
        End If
		apintGetShimeDataFlg = 9	'--- 処理終了
		Exit Function
    End Select

	If IsNull(xData(0,0)) Then
		xData(0,0) = apstrMonth
	else
		Select Case CLng(vShainKbn)
		Case 0
			apintShimeDataFlg = 1
		Case 1
			apintShimeDataFlg_PA = 1
		End Select
	End If

	Select Case CLng(vShainKbn)
		Case 0
			Call csGetGetudo(xData(0,0),apstrShimeDay,apintGetudoFlg,apstrLastShime)		'月度取得
			apstrLastShime = Format(dateadd("m",-1,apstrLastShime),"yyyy/mm")
		Case 1
			Call csGetGetudo(xData(0,0),apstrShimeDayPA,apintGetudoFlgPA,apstrLastShimePA)	'月度PA取得
			apstrLastShimePA = Format(dateadd("m",-1,apstrLastShimePA),"yyyy/mm")
	End Select

	apintGetShimeDataFlg = 0	'--- 処理成功
	afGetKintaiF = True

End Function
%>


<%
Function afChkKensyusyaFromSyainM(vShainKbn, vKigyoCd, vTenpoCd)
'************************************************************************
'*  関数名　　: Function afChkKensyusyaFromSyainM(vShainKbn, vKigyoCd, vTenpoCd)
'*  機能概要　: 指定店舗内で、締期間内に研修者がいるかどうかを判定する
'*            : vShainKbn	:社員区分 (0:社員 1:PA)
'*  引数　　　: vKigyoCd	:企業ｺｰﾄﾞ（通常機能:ﾛｸﾞｲﾝ企業、FCｼﾞｰ機能:FCｻﾞｰ企業）
'*		　　　: vTenpoCd	:店舗ｺｰﾄﾞ
'*  戻り値　　: true : 成功    false : 失敗
'*  備考　　　:
'*			　: Rev 14.9.19  新規作成 by 藤本
'*            : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xData()
Dim xCnt
Dim xSql
Dim xWhere
Dim xResultCode

	afChkKensyusyaFromSyainM = false
	
	'取得条件を設定(社員/PA)
	Select Case CLng(vShainKbn)
		Case 0
			xWhere = " AND M_社員.社員区分 = 0 "
		Case 1
			xWhere = " AND M_社員.社員区分 <> 0 "
	End Select

	xSql = "SELECT COUNT(*)"
	xSql = xSql & " , CASE "
	xSql = xSql & " WHEN COUNT(社員研修期間) > 0 "
	xSql = xSql & " OR COUNT(ﾊﾟｰﾄ研修期間) > 0 "
	xSql = xSql & " OR COUNT(ｱﾙﾊﾞｲﾄ研修期間) > 0 "
	xSql = xSql & " THEN 1 "
	xSql = xSql & " ELSE 0 "
	xSql = xSql & " END AS 基本M存在ﾌﾗｸﾞ "
	xSql = xSql & "       FROM M_社員"
	xSql = xSql & " LEFT JOIN ( " & apstrKintaiChkSql
	xSql = xSql & " ) WK_店舗別FCｵｰﾅｰﾘｽﾄ "
	xSql = xSql & " ON M_社員.企業CD = WK_店舗別FCｵｰﾅｰﾘｽﾄ.企業CD "
	xSql = xSql & " AND M_社員.店舗CD = WK_店舗別FCｵｰﾅｰﾘｽﾄ.店舗CD "
	xSql = xSql & " LEFT JOIN M_勤怠基本 "
	xSql = xSql & " ON M_勤怠基本.企業CD = ( CASE WHEN WK_店舗別FCｵｰﾅｰﾘｽﾄ.FC店舗設定 = 1 "
	xSql = xSql & "                            AND WK_店舗別FCｵｰﾅｰﾘｽﾄ.FCｵｰﾅｰ企業CD <> 0 THEN WK_店舗別FCｵｰﾅｰﾘｽﾄ.FCｵｰﾅｰ企業CD"
	xSql = xSql & "                                                                   ELSE WK_店舗別FCｵｰﾅｰﾘｽﾄ.企業CD END )"
	xSql = xSql & "       WHERE 退社年月日 >= " & "'" & apstrLastShime_Fr & "'"
	xSql = xSql & "         AND 入社年月日 <= " & "'" & apstrLastShime_To & "'"
	xSql = xSql & "         AND 研修者区分 = 1 " & xWhere
	xSql = xSql & "         AND M_社員.企業CD = " & vKigyoCd
	if( vTenpoCd <> "" )Then
		xSql = xSql & "     AND M_社員.店舗CD IN ( " & vTenpoCd & ")"
	End If

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afChkKensyusyaFromSyainM(list.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
		apintGetShimeDataFlg = 8	'--- 処理終了
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'ｴﾗｰ
			apstrMessage = MSG_ERR001
        Else
		    'ｴﾗｰ
			apstrMessage = MSG_ERR057
        End If
		apintGetShimeDataFlg = 9	'--- 処理終了
		Exit Function
    End Select	
	
	Select Case CLng(vShainKbn)
	Case 0
		If (IsNull(xData(0,0)) = False) Then
			If( CDbl(xData(0,0)) > 0 AND CDbl(xData(1,0)) = 1)Then 
				apintKensyuExistFlg = 1
			Else
				apintKensyuExistFlg = 0
			End If
		Else
			apintKensyuExistFlg = 0
		End If
	Case 1
		If (IsNull(xData(0,0)) = False) Then
			If( CDbl(xData(0,0)) > 0 AND CDbl(xData(1,0)) = 1)Then 
				apintKensyuExistFlg_PA = 1
			Else
				apintKensyuExistFlg_PA = 0
			End If
		Else
			apintKensyuExistFlg_PA = 0
		End If
	End Select
	
	afChkKensyusyaFromSyainM = True

End Function
%>


<%
Sub asMakeHtml_List()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_List() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　: Rev 11.12.22 新勤怠管理対応（締ﾃﾞｰﾀがない場合の表示） by 高木
'*			　: Rev 14.9.19  締範囲内における研修者存在時に警告メッセージ by 藤本
'*            : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
Dim xMessage			'上部表示ﾃｷｽﾄ

DIm xIdx
Dim xCount
Dim xKigyoCd
Dim xChokueiFlg

Dim xSettingKigyoCd
Dim xIdx2
Dim xCount_Syain
Dim xCount_PA


	'値初期化
	xMessage    = "　"
	xCount		= 0
	
	apstrSettingKigyoCdList = ""
	apintKigyoSettingCount = 0
	xSettingKigyoCd = ""

	'■個別JavaScript関数呼出
	call asCreateJavascript_list()
	
%>
<form name="frmShime" action="common.asp" target="_self" method="post">
	<table width="100%">
	<span id="KensyuExistMessage" style="color:red; padding-left:15px;"></span>
	<tr valign="middle">
		<td class="cell_center">
		<span class="font_blue"><%=xMessage%></span>
		<table align="center" width="800px" class="tbl_radius tbl_shadow tbl_border">
	<%
	if apintFcKbn = 1 then
		for xIdx = 0 to Ubound(apstrKigyoCdData, 2)

			if xIdx = 0 then
				xCount = xIdx
			end if

			'--- 勤怠ﾃﾞｰﾀ取得企業を指定
			aplngMstKigyoCd = apstrKigyoCdData(0, xIdx)
			if xCount <= Ubound(apstrKintaiChkData,2) then
				if clng(aplngMstKigyoCd) = clng(apstrKintaiChkData(0,xCount)) then
					if clng(apstrKintaiChkData(8, xCount)) <> 0 then
						'--- FCｼﾞｰ機能でﾛｸﾞｲﾝ企業の勤怠基本ﾏｽﾀが無い場合、FCｻﾞｰ企業がﾏｽﾀ取得企業となる
						if apintKintaiMstFlg = 0 then
							'--- FC店舗設定の企業（ﾛｸﾞｲﾝ企業）を勤怠ﾃﾞｰﾀ取得企業とする
							aplngMstKigyoCd = apstrKintaiChkData(8,xCount)
						end if
					end if
				end if
			end if

			'--- 締処理可能かの判断（社員・PA）：表示企業単位の確認区分、確認状況により可否を判断
			'--- 【勤怠確認区分=0】確認しない設定なので無条件で締処理可能
			'--- 【勤怠確認区分>0】企業単位の店舗確認状況が全て確認済みであれば締処理可能（ﾁｪｯｸ入力可）
			'--- apintKintaiChkKbnFlg（0：全表示企業が確認しない設定、1：確認する）
			apintShimeChkFlg	= 0
			apintShimeChkFlg_PA = 0
			if apintBtnFlg = 0 and apintKintaiChkKbnFlg = 1 _
					and CLng(apstrKintaiChkData(5,xCount)) > 0 and apintKintaiChkCnt > 0 then
				xIdx2 = xCount
				xSettingKigyoCd = apstrKigyoCdData(0, xIdx)
				'--- 画面表示企業単位でループ
				Do While clng(xSettingKigyoCd) = Clng(apstrKintaiChkData(0,xIdx2))
					xCount_Syain = 0
					xCount_PA	 = 0
					
					'--- 社員の「締確認月度 < 締対象年月」であれば締処理不可
					if IsNull(apstrKintaiChkData(9,xIdx2)) or apstrKintaiChkData(9,xIdx2) = "" _
							or apstrKintaiChkData(9,xIdx2) < apstrShimeYotei then 
						xCount_Syain = 1
					end if
					apintShimeChkFlg = apintShimeChkFlg + xCount_Syain
					
					'--- PAの「締確認月度 < 締対象年月」であれば締処理不可
					if IsNull(apstrKintaiChkData(10,xIdx2)) or apstrKintaiChkData(10,xIdx2) = "" _
							or apstrKintaiChkData(10,xIdx2) < apstrShimeYotei then 
						xCount_PA = 1
					end if
					apintShimeChkFlg_PA = apintShimeChkFlg_PA + xCount_PA

					'--- 社員・PAともに未確認があればﾙｰﾌﾟを抜ける
					if apintShimeChkFlg + apintShimeChkFlg_PA >= 2 then exit do

					xIdx2 = xIdx2 + 1
					if xIdx2 > Ubound(apstrKintaiChkData,2) then exit do
				loop
			end if

			If Not (asMakeHtml_List_Sub(apstrKigyoCdData(0, xIdx), xCount, apstrKigyoCdData(1, xIdx))) then
				Call asEditError(-99)
				exit sub
			end if
				
			'--- 企業単位の企業ｺｰﾄﾞﾘｽﾄ作成
			if xIdx > 0 then
				apstrSettingKigyoCdList = apstrSettingKigyoCdList & ","
			end if
			apstrSettingKigyoCdList = apstrSettingKigyoCdList & apstrKigyoCdData(0, xIdx)
				
			'--- 企業単位のｶｳﾝﾄ
			apintKigyoSettingCount = apintKigyoSettingCount + 1
		Next
	else
		
		if apintKintaiChkCnt > 0 then
			do until xCount > Ubound(apstrKintaiChkData,2)
				
				'--- 勤怠ﾃﾞｰﾀ取得企業を指定
				if clng(apstrKintaiChkData(8, xCount)) = 0 then
					'--- ﾛｸﾞｲﾝ企業
					aplngMstKigyoCd = aplngKigyoCd
				else
					'--- FC店舗設定の企業
					aplngMstKigyoCd = apstrKintaiChkData(8,xCount)
				end if
				
				'--- 締処理可能かの判断（社員・PA）：表示企業単位の確認区分、確認状況により可否を判断
				'--- 【勤怠確認区分=0】確認しない設定なので無条件で締処理可能
				'--- 【勤怠確認区分>0】企業単位の店舗確認状況が全て確認済みであれば締処理可能（ﾁｪｯｸ入力可）
				'--- apintKintaiChkKbnFlg（0：全表示企業が確認しない設定、1：確認する）
				apintShimeChkFlg	= 0
				apintShimeChkFlg_PA = 0
				if apintBtnFlg = 0 and apintKintaiChkKbnFlg = 1 _
						and CLng(apstrKintaiChkData(5,xCount)) > 0 and apintKintaiChkCnt > 0 then
					xIdx2 = xCount
					xSettingKigyoCd = Clng(apstrKintaiChkData(8,xIdx2))
					'--- 画面表示企業単位でループ
					Do While clng(xSettingKigyoCd) = Clng(apstrKintaiChkData(8,xIdx2))
						xCount_Syain = 0
						xCount_PA	 = 0
						
						'--- 社員の「締確認月度 < 締対象年月」であれば締処理不可
						if IsNull(apstrKintaiChkData(9,xIdx2)) or apstrKintaiChkData(9,xIdx2) = "" _
								or apstrKintaiChkData(9,xIdx2) < apstrShimeYotei then 
							xCount_Syain = 1
						end if
						apintShimeChkFlg = apintShimeChkFlg + xCount_Syain
							
						'--- PAの「締確認月度 < 締対象年月」であれば締処理不可
						if IsNull(apstrKintaiChkData(10,xIdx2)) or apstrKintaiChkData(10,xIdx2) = "" _
								or apstrKintaiChkData(10,xIdx2) < apstrShimeYotei then 
							xCount_PA = 1
						end if
						apintShimeChkFlg_PA = apintShimeChkFlg_PA + xCount_PA

						'--- 社員・PAともに締処理不可の場合ﾙｰﾌﾟを抜ける
						if apintShimeChkFlg + apintShimeChkFlg_PA >= 2 then exit do
							
						xIdx2 = xIdx2 + 1
						if xIdx2 > Ubound(apstrKintaiChkData,2) then exit do
					loop
				end if

				If Not (asMakeHtml_List_Sub(aplngKigyoCd, xCount, "")) then
					exit sub
				end if
				
				'--- 企業単位の企業ｺｰﾄﾞﾘｽﾄ作成
				if apintKigyoSettingCount > 0 then
					apstrSettingKigyoCdList = apstrSettingKigyoCdList & ","
				end if
				apstrSettingKigyoCdList = apstrSettingKigyoCdList & aplngMstKigyoCd 'xKigyoCd
				
				'--- 企業単位のｶｳﾝﾄ
				apintKigyoSettingCount = apintKigyoSettingCount + 1
				
			loop
		else
		'--- 店舗登録が無い場合（ありえない？）
			aplngMstKigyoCd = aplngKigyoCd
			apintShimeChkFlg	= 0
			apintShimeChkFlg_PA = 0

			If Not (asMakeHtml_List_Sub(aplngKigyoCd, xCount, "")) then
				Call asEditError(-99)
				exit sub
			end if
		
			'--- 企業単位の企業ｺｰﾄﾞﾘｽﾄ作成
			if apintKigyoSettingCount > 0 then
				apstrSettingKigyoCdList = apstrSettingKigyoCdList & ","
			end if
			apstrSettingKigyoCdList = apstrSettingKigyoCdList & aplngKigyoCd
				
			'--- 企業単位のｶｳﾝﾄ
			apintKigyoSettingCount = apintKigyoSettingCount + 1

		end if
	end if
	%>
			
		</table>
		</td>
	</tr>
	</table>

	<input type="hidden" name="hidPhase" id="hidPhase"	value="1">

	<input type="hidden" name="hidShimeM"	value="<%=apstrShimeYotei%>">
	<input type="hidden" name="hidrdoShime"	value="<%=apintShimeJoken%>">
	<input type="hidden" name="selTenpo"	value="<%=aplngOwnerKigyoCD%>">
	<input type="hidden" name="selTenpoNm"	value="<%=apstrTenpoNm%>">
	
	<input type="hidden" name="hidBtnFlg" id="hidBtnFlg" value="<%= apintBtnFlg %>">
	<input type="hidden" name="hidSettingKigyoCdList" id="hidSettingKigyoCdList" value="<%= apstrSettingKigyoCdList %>">
	<input type="hidden" name="hidKigyoSettingCount"  id="hidKigyoSettingCount"  value="<%= apintKigyoSettingCount %>">
	
	<input type="hidden" id="hidKensyuExistFlg" value="0">
	<input type="hidden" id="hidKensyuExistAndCheckedFlg" value="0">
	
	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>

<%
End Sub
%>
		
<%
Function asMakeHtml_List_Sub(vKigyoCd, rIdx, vKigyoNm)
'************************************************************************
'*  関数名　　: Function asMakeHtml_List_Sub() 
'*  機能概要　: HTML文作成
'*  引数　　　: vKigyoCd	:企業ｺｰﾄﾞ（通常機能:ﾛｸﾞｲﾝ企業、FCｼﾞｰ機能:FCｻﾞｰ企業）
'*		　　　: rIdx		:ｲﾝﾃﾞｯｸｽ
'*		　　　: vKigyoNm	:企業名称（FCｼﾞｰ機能時使用）
'*  戻り値　　: 無し
'*  備考　　　: 【ﾊﾞｯﾁ処理結果CD】コードの下1桁で締処理/締解除処理かの判断を行う
'*		　　　:					  コードの下1桁=0 [締処理]
'*		　　　:					  コードの下1桁=1 [締解除処理]
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　: Rev 11.12.22 新勤怠管理対応（締ﾃﾞｰﾀがない場合の表示） by 高木
'*			　: Rev 14.12.15 既存不具合対応(指マークにならない・PA処理月度表示) by 安田
'*            : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
'disabled , checked変数
Dim xShainDisabled		'社員ﾁｪｯｸﾎﾞｯｸｽdisabled
Dim xPADisabled			'PAﾁｪｯｸﾎﾞｯｸｽdisabled
Dim xBtnDisabled		'締実行ﾎﾞﾀﾝdisabled
Dim xShainChecked		'社員ﾁｪｯｸﾎﾞｯｸｽchecked
Dim xPAChecked			'PAﾁｪｯｸﾎﾞｯｸｽchecked
'ﾃｷｽﾄ設定変数
Dim xShainText			'社員表示ﾃｷｽﾄ
Dim xPAText				'PA表示ﾃｷｽﾄ
Dim xShainFontColor		'社員ﾌｫﾝﾄ色
Dim xPAFontColor		'PAﾌｫﾝﾄ色
Dim xShainBackClass		'社員背景色ｸﾗｽ名
Dim xPABackClass		'PA背景色ｸﾗｽ名

Dim xIdx
Dim xKigyoCdIdx
Dim xSyoriNm
Dim xShimeEndFlg		'--- 締済み判断ﾌﾗｸﾞ（0:未締、1:締済み）
Dim xShimeEndFlgPA		'--- PA締済み判断ﾌﾗｸﾞ（0:未締、1:締済み）
Dim xRow
Dim xCellHeaderFlg
Dim xKigyoCd
Dim xFCKigyoCd
Dim xKakuninDate
Dim xText
Dim xTextPA
Dim xCtrlShimeM			'--- 締年月度調整変数(社員)
Dim xCtrlShimeMPA		'--- 締年月度調整変数(PA)
Dim xKensyuExistFlg		'--- 研修者がいるかどうかの判定ﾌﾗｸﾞ

	asMakeHtml_List_Sub = false

	xShimeEndFlg	= 0
	xShimeEndFlgPA	= 0
	xCtrlShimeM		= 0
	xCtrlShimeMPA	= 0
	
	'勤怠締F取得
	if Not(afGetShimeF(vKigyoCd)) then
		select case apintGetShimeDataFlg
		case 8	'--- 処理失敗(後処理継続)
			asMakeHtml_List_Sub = true
			exit function
		case 9	'--- 処理失敗(処理終了)
			exit function
		case else
		end select
	else

		if apintBtnFlg = 1 then
			xSyoriNm = "締解除"
			
			if apintShimeDataFlg = 1 then
			'--- 社員締ﾃﾞｰﾀがある場合
				if CLng(apintSyoriResult) = 31 then
					xCtrlShimeM	= 1	'--- 【結果CD=31】の場合：締解除処理は成功のため月度比較調整のために使用
				end if
				xText	= Left(Format(DateAdd("m",xCtrlShimeM,apstrLastShime),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",xCtrlShimeM,apstrLastShime),"yyyy/mm"),2)
			end if

			if apintShimeDataFlg_PA = 1 then
			'--- PA締ﾃﾞｰﾀがある場合
				if CLng(apintSyoriResultPA) = 31 then
					xCtrlShimeMPA = 1	'--- 【結果CD=31】の場合：締解除処理は成功のため月度比較調整のために使用
				end if
				xTextPA = Left(Format(DateAdd("m",xCtrlShimeMPA,apstrLastShimePA),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",xCtrlShimeMPA,apstrLastShimePA),"yyyy/mm"),2)
			end if
		else
			xSyoriNm = "締処理"
			if apintShimeDataFlg = 1 then
			'--- 社員締ﾃﾞｰﾀがある場合
				xText	= Left(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),2)
			end if

			if apintShimeDataFlg_PA = 1 then
			'--- PA締ﾃﾞｰﾀがある場合
				xTextPA = Left(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),2)
			end if
		end if
		
		'社員ﾃﾞｰﾀ初期値(基本)
		xShainText      = "「" & Left(apstrShimeYotei,4) & "年" & Right(apstrShimeYotei,2) & "月度」の" & xSyoriNm & "を行います"
		xShainFontColor = ""
		xShainBackClass = "cell_field"
		xShainDisabled  = ""
		xShainChecked   = "checked"
		xBtnDisabled    = ""
		'社員データチェック
		If CLng(apintSyoriFlg) = 1 Then
			'--- 処理中
			xShainText      = xText & "月度分　処理中　～　時間をおいて再度検索してください</marquee>"
			xShainFontColor = "font_red"
			xShainDisabled  = "disabled"
			xShainChecked   = ""
		elseif apintShimeDataFlg = 0 then
			'--- 締ﾃﾞｰﾀなし
			xShainText = xSyoriNm & "対象がありません"
			xShainFontColor = "font_white"
			xShainBackClass = "cell_Shime_End"
			xShainDisabled  = "disabled"
			xShainChecked   = ""
		else

			if apintBtnFlg = 1 then
			'--- 締解除
				Select Case CLng(apintSyoriResult)
				Case 11
					xShainText      = xText & "月度の締処理時の履歴データが残ってないため<br>締解除はキャンセルされました</marquee>"
					xShainFontColor = "font_red"
				Case 21
					xShainText      = xText & "月度より後に締処理された従業員がありました<br>締解除はキャンセルされました</marquee>"
					xShainFontColor = "font_red"
				Case 31
					'--- 【結果CD=31】の場合「対象月度=締年月度+1月度」がメッセージ表示対象となる
					if apstrShimeYotei = format(DateAdd("m",xCtrlShimeM,apstrLastShime),"yyyy/mm") then
						xShainText      = xText & "月度解除時に従業員マスタの戻し処理を行いました<br>締時の設定に戻った従業員があります</marquee>"
						xShainFontColor = "font_white"
						xShainBackClass = "cell_Shime_End"
						xShainDisabled  = "disabled"
						xShainChecked   = ""
					end if
				Case 991
					xShainText      = xText & "月度の締解除処理でエラーがありました<br>締解除処理はキャンセルされました</marquee>"
					xShainFontColor = "font_red"
				End Select
			
			else
			'--- 締処理
				Select Case CLng(apintSyoriResult)
				Case 10
					xShainText      = xText & "月度の締処理で勤怠情報にエラーがありました<br>締処理はキャンセルされました</marquee>"
					xShainFontColor = "font_red"
				Case 20
					xShainText      = xText & "月度の締処理で応援情報にエラーがありました<br>締処理はキャンセルされました</marquee>"
					xShainFontColor = "font_red"
				Case 30
					xShainText      = xText & "月度の締処理で勤怠エラー情報に未確認データがありました<br>締処理はキャンセルされました</marquee>"
					xShainFontColor = "font_red"
				Case 40
					xShainText      = xText & "月度の締処理で応援先部署不明エラーがありました<br>締処理はキャンセルされました</marquee>"
					xShainFontColor = "font_red"
				Case 990
					xShainText      = xText & "月度の締処理でエラーがありました<br>締処理はキャンセルされました</marquee>"
					xShainFontColor = "font_red"
				End Select
			end if
			
			if apintBtnFlg = 1 then
			'--- 締解除検索
				if right(CLng(apintSyoriResult),1) <> 0 and apstrShimeYotei = format(DateAdd("m",xCtrlShimeM,apstrLastShime),"yyyy/mm") then
				else
					If apstrShimeYotei < apstrLastShime Then
					'締対象月分の翌月以降のデータが締められている場合
						xShainText      = "「" & Year(apstrLastShime) & "年" & Month(apstrLastShime) & "月度」を先に勤怠解除を行ってください"
						xShainFontColor = "font_red"
						xShainBackClass = "cell_field"
						xShainDisabled  = "disabled"
						xShainChecked   = ""
					ElseIf apstrShimeYotei > apstrLastShime Then
						xShainText = "未締"
						xShainFontColor = "font_white"
						xShainBackClass = "cell_Shime_End"
						xShainDisabled  = "disabled"
						xShainChecked   = ""
					End If
				end if
			else
			'--- 締検索
				If apstrToday <= apstrLastShime_To Then
				'締対象が当月分の場合
					xShainText      = "当月分以降の締めを行うことはできません"
					xShainFontColor = "font_red"
					xShainDisabled  = "disabled"
					xShainChecked   = ""
					xBtnDisabled    = "disabled"
				Else
					If apstrShimeYotei <= apstrLastShime Then
						xShimeEndFlg	= 1

						xShainText		= "締済み"
						xShainFontColor = "font_white"
						xShainBackClass = "cell_Shime_End"
						xShainDisabled  = "disabled"
						xShainChecked   = ""
						xBtnDisabled    = "disabled"
					Else
						If apstrShimeYotei > Format(DateAdd("m",1,apstrLastShime),"yyyy/mm") Then
						'締対象月の前月度以前のデータが締められていない場合
							xShainText      = "「" & Left(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShime),"yyyy/mm"),2)  & "月度」を先に勤怠締を行ってください"
							xShainFontColor = "font_red"
							xShainDisabled  = "disabled"
							xShainChecked   = ""
							xBtnDisabled    = "disabled"
						else
							'--- 店舗状況に未確認があればﾁｪｯｸ入力不可
							select case CLng(apstrKintaiChkData(5, rIdx))	'--- 勤怠確認区分
							case 1,3	'--- 従業員、店舗
								if apintShimeChkFlg > 0 or apintShimeChkFlg_PA > 0 then
									xShainDisabled  = "disabled"
									xShainChecked	= ""
								end if
							case else	'--- ﾁｪｯｸなし、社員/PA
								if apintShimeChkFlg > 0 then
									xShainDisabled  = "disabled"
									xShainChecked	= ""
								end if
							end select
						End If
					End If
				End If
			end if
		End If

		'P/Aﾃﾞｰﾀ初期値(基本)	
		xPAText      = "「" & Left(apstrShimeYotei,4) & "年" & Right(apstrShimeYotei,2) & "月度」の" & xSyoriNm & "を行います"
		xPAFontColor = ""
		xPABackClass = "cell_field"
		xPADisabled  = ""
		xPAChecked   = "checked"
		'P/Aデータチェック
		If CLng(apintSyoriFlgPA) = 1 Then
			'--- 処理中
			xPAText      = xTextPA & "月度分　処理中　～　時間をおいて再度検索してください</marquee>"
			xPAFontColor = "font_red"
			xPADisabled  = "disabled"
			xPAChecked   = ""
		elseif apintShimeDataFlg_PA = 0 then
			'--- 締ﾃﾞｰﾀなし
			xPAText		 = xSyoriNm & "対象がありません"
			xPAFontColor = "font_white"
			xPABackClass = "cell_Shime_End"
			xPADisabled  = "disabled"
			xPAChecked   = ""
		else
			if apintBtnFlg = 1 then
			'--- 締解除
				Select Case CLng(apintSyoriResultPA)
				Case 11
					xPAText      = xTextPA & "月度の締処理時の履歴データが残ってないため<br>締解除はキャンセルされました</marquee>"
					xPAFontColor = "font_red"
				Case 21
					xPAText      = xTextPA & "月度より後に締処理された従業員がありました<br>締解除はキャンセルされました</marquee>"
					xPAFontColor = "font_red"
				Case 31
					'--- 【結果CD=31】の場合「対象月度=締年月度+1月度」がメッセージ表示対象となる
					if apstrShimeYotei = format(DateAdd("m",xCtrlShimeMPA,apstrLastShimePA),"yyyy/mm") then
						xPAText      = xTextPA & "月度解除時に従業員マスタの戻し処理を行いました<br>締時の設定に戻った従業員があります</marquee>"
						xPAFontColor = "font_white"
						xPABackClass = "cell_Shime_End"
						xPADisabled  = "disabled"
						xPAChecked   = ""
					end if
				Case 991
					xPAText      = xTextPA & "月度の締解除処理でエラーがありました<br>締解除処理はキャンセルされました</marquee>"
					xPAFontColor = "font_red"
				End Select
			
			else
			'--- 締処理
				Select Case CLng(apintSyoriResultPA)
				Case 10
					xPAText      = xTextPA & "月度の締処理で勤怠情報にエラーがありました<br>締処理はキャンセルされました</marquee>"
					xPAFontColor = "font_red"
				Case 20
					xPAText      = xTextPA & "月度の締処理で応援情報にエラーがありました<br>締処理はキャンセルされました</marquee>"
					xPAFontColor = "font_red"
				Case 30
					xPAText      = xTextPA & "月度の締処理で勤怠エラー情報に未確認データがありました<br>締処理はキャンセルされました</marquee>"
					xPAFontColor = "font_red"
				Case 40
					xPAText      = xTextPA & "月度の締処理で応援先部署不明エラーがありました<br>締処理はキャンセルされました</marquee>"
					xPAFontColor = "font_red"
				Case 990
					xPAText      = xTextPA & "月度の締処理でエラーがありました<br>締処理はキャンセルされました</marquee>"
					xPAFontColor = "font_red"
				End Select
			end if

			if apintBtnFlg = 1 then
			'--- 締解除検索
				if right(CLng(apintSyoriResultPA),1) <> 0 and apstrShimeYotei = format(DateAdd("m",xCtrlShimeMPA,apstrLastShimePA),"yyyy/mm") then
				else
					If apstrShimeYotei < apstrLastShimePA Then
					'締対象月分の翌月以降のデータが締められている場合
						xPAText      = "「" & Year(apstrLastShimePA) & "年" & Month(apstrLastShimePA) & "月度」を先に勤怠解除を行ってください"
						xPAFontColor = "font_red"
						xPABackClass = "cell_field"
						xPADisabled  = "disabled"
						xPAChecked   = ""
					ElseIf apstrShimeYotei > apstrLastShimePA Then
						xPAText = "未締"
						xPAFontColor = "font_white"
						xPABackClass = "cell_Shime_End"
						xPADisabled  = "disabled"
						xPAChecked   = ""
					End If
				End If
			else
			'--- 締検索
				If apstrToday <= apstrLastShimePA_To Then
				'締対象が当月分以降の場合
					xPAText      = "当月分以降の締めを行うことはできません"
					xPAFontColor = "font_red"
					xPADisabled  = "disabled"
					xPAChecked   = ""
				Else
					If apstrShimeYotei <= apstrLastShimePA Then
						xShimeEndFlgPA	= 1

						xPAText			= "締済み"
						xPAFontColor = "font_white"
						xPABackClass = "cell_Shime_End"
						xPADisabled  = "disabled"
						xPAChecked   = ""
					Else
						If apstrShimeYotei > Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm") Then
						'締対象月の前月度以前のデータが締められていない場合
							xPAText      = "「" & Left(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),4) & "年" & Right(Format(DateAdd("m",1,apstrLastShimePA),"yyyy/mm"),2)  & "月度」を先に勤怠締を行ってください"
							xPAFontColor = "font_red"
							xPADisabled  = "disabled"
							xPAChecked   = ""
						Else
							xBtnDisabled=""

							'--- 店舗状況に未確認があればﾁｪｯｸ入力不可
							select case CLng(apstrKintaiChkData(5, rIdx))	'--- 勤怠確認区分
							case 1,3	'--- 従業員、店舗
								if apintShimeChkFlg > 0 or apintShimeChkFlg_PA > 0 then
									xPADisabled	= "disabled"
									xPAChecked	= ""
								end if
							case else	'--- ﾁｪｯｸなし、社員/PA
								if apintShimeChkFlg_PA > 0 then
									xPADisabled = "disabled"
									xPAChecked	= ""
								end if
							end select
						End If
					End If
				End If
			end if
		End If

		select case apintShimeJoken
		case 1
		'直営/FC
		%>	
			<tr>
				<td nowrap width="110px" style="height:30px;" class="cell_header cell_left">企業(E)</td>
				<td nowrap width="*" class="cell_field cell_left" colspan="3">
					<%= apstrTenpoNm %>
				</td>
			</tr>
		<%
		case 2
		%>
			<tr>
				<td nowrap width="110px" style="height:30px;" class="cell_header cell_left">企業(R)</td>
				<td nowrap width="*" class="cell_field cell_left" colspan="3">
					<%= vKigyoNm %>
				</td>
			</tr>
		<%
		End select
		%>

			<tr>
				<td nowrap width="110px" style="height:60px;" class="cell_header cell_left">社員</td>
				<td nowrap width="120px" class="cell_field cell_left">
					<%=Left(apstrLastShime_Fr,4)%>年<%=Mid(apstrLastShime_Fr,6,2)%>月<%=Right(apstrLastShime_Fr,2)%>日～<br>
					<%=Left(apstrLastShime_To,4)%>年<%=Mid(apstrLastShime_To,6,2)%>月<%=Right(apstrLastShime_To,2)%>日
				</td>
				<td nowrap width="530px" class="<%=xShainBackClass%> cell_left <%= xShainFontColor %>"><%=xShainText%></td>
				<td nowrap width="40px" class="cell_field cell_center">
					<input type="checkbox" id="chkSyain_<%= apintKigyoSettingCount %>" name="chkSyain" value="1" <%=xShainDisabled%> onclick="asSetShimeDis(<%= apintBtnFlg %>);" <%=xShainChecked%>>
				</td>
				<% If( xShainDisabled <> "disabled" )Then %>
					<input type="hidden" id="hidKensyuExistMeisaiFlgSyain_<%= apintKigyoSettingCount %>" value="<% = apintKensyuExistFlg %>">
				<% End If %>
			</tr>
			<tr>
				<td nowrap width="110px" style="height:60px;" class="cell_header cell_left">パート・アルバイト</td>
				<td nowrap width="120px" class="cell_field cell_left">
					<%=Left(apstrLastShimePA_Fr,4)%>年<%=Mid(apstrLastShimePA_Fr,6,2)%>月<%=Right(apstrLastShimePA_Fr,2)%>日～<br>
					<%=Left(apstrLastShimePA_To,4)%>年<%=Mid(apstrLastShimePA_To,6,2)%>月<%=Right(apstrLastShimePA_To,2)%>日
				</td>
				<td nowrap width="530px" class="<%=xPABackClass%> cell_left <%= xPAFontColor %>"><%=xPAText%></td>
				<td nowrap width="40px" class="cell_field cell_center">
					<input type="checkbox" id="chkPA_<%= apintKigyoSettingCount %>" name="chkPA" value="1"<%=xPADisabled%> onclick="asSetShimeDis(<%= apintBtnFlg %>);"  <%=xPAChecked%>>
				</td>
				<% If( xPADisabled <> "disabled" )Then %>
					<input type="hidden" id="hidKensyuExistMeisaiFlgPA_<%= apintKigyoSettingCount %>" value="<% = apintKensyuExistFlg_PA %>">
				<% End If %>
			</tr>
				
		<%	
		'--- 企業ｺｰﾄﾞ比較用変数ｾｯﾄ
		'--- 【xKigyoCdIdx】勤怠ﾃﾞｰﾀの企業CDｲﾝﾃﾞｯｸｽ（通常機能：FCｵｰﾅｰ企業CD、FCｼﾞｰ機能：企業CD）
		if apintFcKbn = 1 then
			xKigyoCd = vKigyoCd
			xKigyoCdIdx = 0
		else
			'--- 引継ぎ企業CD = ﾛｸﾞｲﾝ企業CD の場合、直営
			if clng(aplngMstKigyoCd) = clng(aplngKigyoCd) then
				xKigyoCd = 0
			else
				xKigyoCd = aplngMstKigyoCd
			end if
			xKigyoCdIdx = 8
		end if
			
		xCellHeaderFlg = 0
		xFCKigyoCd = apstrKintaiChkData(8, rIdx)

		'--- 画面表示企業単位でループ
		Do While clng(xKigyoCd) = Clng(apstrKintaiChkData(xKigyoCdIdx,rIdx))

			'--- 店舗情報表示の判断
			if apintTenpoChkFlg = 0 and apintKintaiChkCnt > rIdx then

				if xCellHeaderFlg = 0 then
					'--- xRow（対象店舗のrowspan）をセット
					xRow	= 0
					xIdx	= rIdx
					do While clng(xKigyoCd) = Clng(apstrKintaiChkData(xKigyoCdIdx,xIdx))
						xRow = xRow + 1
						xIdx = xIdx + 1

						if xIdx > Ubound(apstrKintaiChkData,2) then
							exit do
						end if
					Loop
				end if
				%>
				<tr>
					<%
					if xCellHeaderFlg = 0 then
					%>
						<td nowrap width="110px" class="cell_header cell_left" rowspan="<%= xRow %>">対象店舗</td>
					<%
						xCellHeaderFlg = 1
					end if
					%>
					<td nowrap width="*" colspan="3" class="cell_field_tbf080">
					<table width="100%">
						<tr>
							<td nowrap width="*" class="cell_field cell_left"><%= apstrKintaiChkData(2, rIdx) %></td>
							<%
							select case apstrKintaiChkData(5, rIdx)
							case "2"
							'--- 勤怠確認区分=2（社員/PA）				
								if apstrKintaiChkData(3, rIdx) = "" or Not(IsDate(apstrKintaiChkData(3, rIdx))) then
									xKakuninDate = ""
								else
									xKakuninDate = "( " & Format(apstrKintaiChkData(3, rIdx),"yyyy/mm/dd") & " )"
								end if
								
								'--- ■社員
								if (apstrShimeYotei > apstrKintaiChkData(9, rIdx)) or Not(IsDate(apstrKintaiChkData(9, rIdx))) then
								'--- 締対象年月より確認月度が小さくなる、または、確認月度が日付でない場合【未確認、ボタン非表示】
									xShainText      = "未確認"
									xShainFontColor = "font_red"
									xShainDisabled	= "none"
								elseif (apstrShimeYotei = apstrKintaiChkData(9, rIdx)) and (apstrShimeYotei = apstrKintaiChkData(11, rIdx)) _
										and xShimeEndFlg = 0 and CLng(apintSyoriFlg) <> 1 then
								'--- 締対象年月 = 確認月度、かつ、確認月度 = 確認月度(大):社員/PAの確認月度が大きい方、
								'--- かつ、未締【確認済み、ボタン表示】、かつ、処理中でない
									xShainText      = apstrKintaiChkData(9, rIdx) & "月度 確認済<br>" & xKakuninDate
									xShainFontColor = "font_blue"
									xShainDisabled	= ""
								else
									xShainText      = apstrKintaiChkData(9, rIdx) & "月度 確認済<br>" & xKakuninDate
									xShainFontColor = "font_blue"
									xShainDisabled	= "none"
								end if
								'--- ■PA
								if apstrKintaiChkData(4, rIdx) = "" or Not(IsDate(apstrKintaiChkData(4, rIdx))) then
									xKakuninDate = ""
								else
									xKakuninDate = "( " & Format(apstrKintaiChkData(4, rIdx),"yyyy/mm/dd") & " )"
								end if

								if (apstrShimeYotei > apstrKintaiChkData(10, rIdx)) or Not(IsDate(apstrKintaiChkData(10, rIdx))) then
								'--- 締対象年月より確認月度が小さくなる、または、確認月度が日付でない場合【未確認、ボタン非表示】
									xPAText			= "未確認"
									xPAFontColor	= "font_red"
									xPADisabled		= "none"
								elseif (apstrShimeYotei = apstrKintaiChkData(10, rIdx)) and (apstrShimeYotei = apstrKintaiChkData(11, rIdx)) _
										and xShimeEndFlgPA = 0 and CLng(apintSyoriFlgPA) <> 1 then
								'--- 締対象年月 = 確認月度、かつ、確認月度 = 確認月度(大):社員/PAの確認月度が大きい方、
								'--- かつ、未締【確認済み、ボタン表示】、かつ、処理中でない
									xPAText			= apstrKintaiChkData(10, rIdx) & "月度 確認済<br>" & xKakuninDate
									xPAFontColor	= "font_blue"
									xPADisabled		= ""
								else
									xPAText			= apstrKintaiChkData(10, rIdx) & "月度 確認済<br>" & xKakuninDate
									xPAFontColor	= "font_blue"
									xPADisabled		= "none"
								end if

								if apintBtnFlg = 0 then
								'--- 通常検索時、勤怠締確認情報表示
								%>
								<td nowrap width="225px" class="cell_field cell_left">
									<table width="100%">
									<tr>
										<td id="idShainKakunin_<%= rIdx %>" class="font_bold <%= xShainFontColor %>"><%=xShainText%></td>
										<td>
											<img src="<% = G_CON_IMG_BTN_EMPLOYEE_RELEASE %>" id="idBtnShainKaizyo_<%= rIdx %>"
											 onclick="afjKakuninKaizyo(0, <%= vKigyoCd %>, <%= apstrKintaiChkData(1, rIdx) %>, '<%= apstrShimeYotei %>', <%= apintKigyoSettingCount %>, <%= rIdx %>);"
											 alt="社員解除" class="img_right img_button" style="display:<%= xShainDisabled %>"/>
										</td>
									</tr>
									</table>
								</td>
								<td nowrap width="225px" class="cell_field cell_left">
									<table width="100%">
									<tr>
										<td id="idPAKakunin_<%= rIdx %>" class="font_bold <%= xPAFontColor %>"><%=xPAText%></td>
										<td>
											<img src="<% = G_CON_IMG_BTN_PA_RELEASE %>" id="idBtnPAKaizyo_<%= rIdx %>"
											 onclick="afjKakuninKaizyo(1, <%= vKigyoCd %>, <%= apstrKintaiChkData(1, rIdx) %>, '<%= apstrShimeYotei %>', <%= apintKigyoSettingCount %>, <%= rIdx %>);"
											 alt="PA解除" class="img_right img_button" style="display:<%= xPADisabled %>"/>
										</td>
									</tr>
									</table>
								</td>
								<%
								end if

							case "1", "3"
							'--- 勤怠確認区分<>2（1:従業員、3:店舗）
								if apstrKintaiChkData(3, rIdx) = "" or Not(IsDate(apstrKintaiChkData(3, rIdx))) then
									xKakuninDate = ""
								else
									xKakuninDate = "( " & Format(apstrKintaiChkData(3, rIdx),"yyyy/mm/dd") & " )"
								end if

								if (apstrShimeYotei > apstrKintaiChkData(9, rIdx)) _
									or (apstrShimeYotei > apstrKintaiChkData(10, rIdx)) _
										or Not(IsDate(apstrKintaiChkData(11, rIdx))) then
								'--- 締対象年月より確認月度の社員/PAどちらかが小さくなる、
								'--- または、確認月度(大):社員/PAの確認月度が大きい方が日付でない場合【未確認、ボタン非表示】
									xShainText      = "未確認"
									xShainFontColor = "font_red"
									xShainDisabled	= "none"
								elseif (apstrShimeYotei = apstrKintaiChkData(9, rIdx) _
									and apstrShimeYotei = apstrKintaiChkData(10, rIdx) _
									and (xShimeEndFlg = 0 or xShimeEndFlgPA = 0)) _
									and (CLng(apintSyoriFlg) <> 1 or CLng(apintSyoriFlg) <> 1) then
								'--- 締対象年月 = 確認月度の社員/PA両方
								'--- かつ、社員/PAどちらかが未締【確認済み、ボタン表示】
									xShainText      = apstrKintaiChkData(11, rIdx) & "月度 確認済" & xKakuninDate
									xShainFontColor = "font_blue"
									xShainDisabled	= ""
								else
									xShainText      = apstrKintaiChkData(11, rIdx) & "月度 確認済" & xKakuninDate
									xShainFontColor = "font_blue"
									xShainDisabled	= "none"
								end if

								if apintBtnFlg = 0 then
								'--- 通常検索時、勤怠締確認情報表示
								%>
								<td nowrap width="350px" class="cell_field cell_left">
									<table width="100%">
									<tr>
										<td id="idKakunin_<%= rIdx %>" class="font_bold <%= xShainFontColor %>"><%=xShainText%></td>
										<td>
											<img src="<% = G_CON_IMG_BTN_RELEASE %>" id="idBtnKaizyo_<%= rIdx %>"
											 onclick="afjKakuninKaizyo(2, <%= vKigyoCd %>, <%= apstrKintaiChkData(1, rIdx) %>, '<%= apstrShimeYotei %>', <%= apintKigyoSettingCount %>, <%= rIdx %>);"
											 alt="解除" class="img_right img_button" style="display:<%= xShainDisabled %>"/>
										</td>
									</tr>
									</table>
								</td>
								<%
								end if
									
							case else
							'--- 勤怠確認区分=0（なし）
							end select
							%>
						</tr>
					</table>
				</tr>	
				<%
			end if

			rIdx = rIdx + 1
					
			if rIdx > Ubound(apstrKintaiChkData,2) then
				exit do
			end if
		Loop
	End if

	asMakeHtml_List_Sub = true

End Function
%>

<%
Function afUpdate(vShainKbn,vShimeGetudo,vShimeDateFrom,vShimeDateTo,apFlg,vKigyoCd,rCount)
'************************************************************************
'*  関数名　　: Function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 締処理実行
'*  引数　　　: vShainKbn      :社員区分 (0:社員 1:PA)
'*  　　　　　: vShimeGetudo   :締対象年月
'*  　　　　　: vShimeDateFrom :締対象年月開始日
'*  　　　　　: vShimeDateFrom :締対象年月終了日
'*  　　　　　: vShimeDateFrom :締対象年月終了日
'*  　　　　　: vKigyoCd	   :企業設定単位の企業CD
'*  　　　　　: rCount		   :企業設定単位のｶｳﾝﾄ(作成日時の語尾に付加)
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　: Rev 11.12.22 新勤怠管理対応 by 高木
'*            : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xData()
Dim xCnt
Dim wshShell		'オブジェクト
Dim xCommand	
Dim xCreateDate
Dim xAddComm
Dim xCommandAdd
Dim xIdx

Dim xSessionID
Dim xKigyoCd
Dim xlngKigyoCd
Dim xTankaTenpoCd
Dim xSyoriFlg		'--- 処理ﾌﾗｸﾞ（0：締処理、1：締解除処理）
Dim xResultCode
Dim xResultCnt

	afUpdate = False

	'作成日時ｾｯﾄ
	xCreateDate = cfSetDatetime
	'--- 作成日時調整
	xCreateDate = DateAdd("s", rCount + 1, xCreateDate)
	xCreateDate = Format(xCreateDate, "yyyy/mm/dd") & " " & Format(xCreateDate, "hh:nn:ss")
	
	xSessionID = Cstr(vShainKbn) & Cstr(Session.SessionID)
		
	if apintFcKbn = 1 then
		xlngKigyoCd = vKigyoCd
	else
		xlngKigyoCd = aplngKigyoCd
	end if
	
	xSyoriFlg = 0
	if apintBtnFlg = 3 then xSyoriFlg = 1

	'--- 企業設定単位の店舗情報取得
	if Not(afGetKigyoSettingTenpoList(vKigyoCd, xTankaTenpoCd)) then
		exit function
	end if

	'--- MW_単価時間設定の登録
	if xSyoriFlg = 0 then
	'--- 締処理
	
		If Not(cfKintaiCommon_RegistTankaSettingWork(xSessionID, xCreateDate, xlngKigyoCd, xTankaTenpoCd, vShimeDateFrom, vShimeDateTo, False)) Then
			apstrMessage = MSG_ERR001
			apstrDetail = "cfKintaiCommon_RegistTankaSettingWork(list.asp):" & err.Description
			Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
			Call asEditError(-99)
			Exit Function
		End If
	else
	'--- 締解除処理
		
		'■ﾊﾞｯﾁ処理にて店舗ﾘｽﾄ取得のため店舗ﾘｽﾄ分のﾀﾞﾐｰﾃﾞｰﾀを登録
		'--- WM_単価時間設定(削除)
		xSql = ""
		xSql = xSql & "DELETE "
		xSql = xSql & "  FROM WM_単価時間設定"
		xSql = xSql & " WHERE SESSIONID =  '" & xSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & xCreateDate & "'"
		'SQL実行

        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afUpdate(list.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    Call asEditError(99)
            Else
			    Call asEditError(98)
            End If
			Exit Function
        End Select
		
		'--- WM_単価時間設定にﾀﾞﾐｰﾃﾞｰﾀ登録
		xSql = ""
		xSql = xSql & " INSERT INTO WM_単価時間設定"
		xSql = xSql & "     ( SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 年月日"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 業態CD"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & " ) "
		xSql = xSql & " SELECT"
		xSql = xSql & "		'" & xSessionId & "'"
		xSql = xSql & "     ,'" & xCreateDate & "'"
		xSql = xSql & "     ,'" & vShimeDateFrom & "'"
		xSql = xSql & "     , WK_店舗.企業CD"
		xSql = xSql & "     , 1"
		xSql = xSql & "     , WK_店舗.店舗CD"
		xSql = xSql & " FROM"
		'--- 閉店店舗対応
		xSql = xSql & "		(" & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenbi, xlngKigyoCd, 0)
		xSql = xSql & "     ) WK_店舗"
		if xTankaTenpoCd <> "" then
			xSql = xSql & " WHERE"
			xSql = xSql & "			店舗CD IN (" & xTankaTenpoCd & ")"
		end if
''		Call csOutputLogTxt(err.number, "afGetKigyoData(list.asp)" & ":【SQL】" & xSql, "Debug", apstrID)
		
        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afUpdate(list.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    Call asEditError(99)
            Else
			    Call asEditError(98)
            End If
			Exit Function
        End Select		
	end if
		
	select case apintShimeJoken
	case 0, 1
	'--- 企業、直営/FC
		If apintShimeJoken = 0 and apintKigyoSettingCount = 1 then
		'--- 締単位【企業】で企業単位が１つの場合（店舗CD=0）
			xSql = "SELECT 企業CD FROM B_勤怠締F WHERE 企業CD= " & xlngKigyoCd & " AND 店舗CD=0"

        
            xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afUpdate(list.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS

				xSql = ""
				xSql = xSql & " UPDATE B_勤怠締F SET "
				xSql = xSql & "    処理中ﾌﾗｸﾞ = (CASE WHEN " & vShainKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 1 END)"
				xSql = xSql & "    ,処理中ﾌﾗｸﾞPA = (CASE WHEN " & vShainKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 1 END)"
				xSql = xSql & "    ,ﾕｰｻﾞID = '" & Session("LogonID") & "'"
				xSql = xSql & "    ,更新日付 = '" & cfSetDatetime & "'"
				xSql = xSql & " WHERE 企業CD = " & xlngKigyoCd
            Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し
				xSql = ""
				xSql = xSql & " INSERT INTO B_勤怠締F ("
				xSql = xSql & " 企業CD"
				xSql = xSql & ",店舗CD"
				xSql = xSql & ",締年月度"
				xSql = xSql & ",締年月度PA"
				xSql = xSql & ",処理中ﾌﾗｸﾞ"
				xSql = xSql & ",処理中ﾌﾗｸﾞPA"
				xSql = xSql & ",結果CD"
				xSql = xSql & ",結果CDPA"
				xSql = xSql & ",ﾕｰｻﾞID"
				xSql = xSql & ",更新日付"
				xSql = xSql & ") VALUES ("
				xSql = xSql & xlngKigyoCd
				xSql = xSql & ",0"
				xSql = xSql & ",''"
				xSql = xSql & ",''"
				xSql = xSql & ",(CASE WHEN " & vShainKbn & " = 1 THEN 0 ELSE 1 END)"
				xSql = xSql & ",(CASE WHEN " & vShainKbn & " = 0 THEN 0 ELSE 1 END)"
				xSql = xSql & ",0"
				xSql = xSql & ",0"
				xSql = xSql & ",'" & Session("LogonID") & "'"
				xSql = xSql & ",'" & cfSetDatetime & "'"
				xSql = xSql & ")"
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
				    'ｴﾗｰ
					Call asEditError(99)
                Else
				    'ｴﾗｰ
					Call asEditError(98)
                End If
				Exit Function
            End Select
		Else
		'--- 締単位が企業で企業単位が複数ある場合、店舗分のﾃﾞｰﾀを作成
		'--- 直営/FC
			
			xSql = ""
			xSql = xSql & " INSERT INTO B_勤怠締F ("
			xSql = xSql & " 企業CD,店舗CD)"
			xSql = xSql & " SELECT M_店舗.企業CD,M_店舗.店舗CD"
			xSql = xSql & " FROM M_店舗"
			'--- 閉店店舗対応
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "		(" & cfGetSelectedTenpoSubQuery(apintFcKbn, xlngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenbi, 0, 0)
			xSql = xSql & "     ) WK_店舗"
			xSql = xSql & "		   ON M_店舗.企業CD = WK_店舗.企業CD"
			xSql = xSql & "		  AND M_店舗.店舗CD = WK_店舗.店舗CD"
			xSql = xSql & " LEFT JOIN (SELECT * FROM B_勤怠締F WHERE 企業CD=" & xlngKigyoCd & ") B_勤怠締"
			xSql = xSql & "        ON M_店舗.企業CD = B_勤怠締.企業CD"
			xSql = xSql & "       AND M_店舗.店舗CD = B_勤怠締.店舗CD"
			xSql = xSql & " WHERE M_店舗.企業CD = " & xlngKigyoCd
			if xSyoriFlg = 0 then
			'--- 締解除の場合は対象企業の全店舗分をﾃﾞｰﾀ作成するため条件なし
				if aplngOwnerKigyoCD > "0" then
				'--- 直営/FCの場合
					xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD IN(" & aplngOwnerKigyoCD & ")"
				end if
				xSql = xSql & "   AND M_店舗.店舗CD IN (" & xTankaTenpoCd & ")"
			end if
			xSql = xSql & "   AND B_勤怠締.企業CD IS NULL"

            xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afUpdate(list.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
				    Call asEditError(99)
                Else
				    Call asEditError(98)
                End If
				Exit Function
            End Select

			xSql = ""
			xSql = xSql & " UPDATE B_勤怠締F SET "
			xSql = xSql & "	   処理中ﾌﾗｸﾞ = (CASE WHEN " & vShainKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 1 END)"
			xSql = xSql & "    ,処理中ﾌﾗｸﾞPA = (CASE WHEN " & vShainKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 1 END)"
			xSql = xSql & "    ,ﾕｰｻﾞID = '" & Session("LogonID") & "'"
			xSql = xSql & "    ,更新日付 ='" & cfSetDatetime & "'"
			xSql = xSql & " WHERE 企業CD = " & xlngKigyoCd
			xSql = xSql & "   AND 店舗CD IN (SELECT M_店舗.店舗CD FROM M_店舗"
			'--- 閉店店舗対応
			xSql = xSql & "					 INNER JOIN"
			xSql = xSql & "						(" & cfGetSelectedTenpoSubQuery(apintFcKbn, xlngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenbi, 0, 0)
			xSql = xSql & "						) WK_店舗"
			xSql = xSql & "						ON M_店舗.企業CD = WK_店舗.企業CD"
			xSql = xSql & "						AND M_店舗.店舗CD = WK_店舗.店舗CD"
			if aplngOwnerKigyoCD <> "0" then
			'--- 直営/FCの場合
				xSql = xSql & "              WHERE M_店舗.FCｵｰﾅｰ企業CD IN(" & aplngOwnerKigyoCD & ")"
				if xSyoriFlg = 0 then
				'--- 締解除の場合は対象企業の全店舗分をﾃﾞｰﾀ作成するため条件なし
					xSql = xSql & "					   AND M_店舗.店舗CD IN (" & xTankaTenpoCd & ")"
				end if
			else
				xSql = xSql & "			 WHERE M_店舗.店舗CD IN (" & xTankaTenpoCd & ")"
			end if
			xSql = xSql & "                 )"
		end if

	case 2
	'--- FCｼﾞｰ機能
		xSql = ""
		xSql = xSql & " INSERT INTO B_勤怠締F ("
		xSql = xSql & " 企業CD,店舗CD)"
		xSql = xSql & " SELECT M_店舗.企業CD,M_店舗.店舗CD"
		xSql = xSql & " FROM M_店舗"
		'--- 閉店店舗対応（FCｻﾞｰ企業の勤怠締ﾌｧｲﾙを作成するため共通関数の引数を FC区分・選択企業CD：0固定、企業CD：FCｻﾞｰ企業CDとする）
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "		(" & cfGetSelectedTenpoSubQuery(0, xlngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenbi, 0, 0)
		xSql = xSql & "     ) WK_店舗"
		xSql = xSql & "		   ON M_店舗.企業CD = WK_店舗.企業CD"
		xSql = xSql & "		  AND M_店舗.店舗CD = WK_店舗.店舗CD"
		xSql = xSql & " LEFT JOIN (SELECT * FROM B_勤怠締F WHERE 企業CD=" & xlngKigyoCd & ") B_勤怠締"
		xSql = xSql & "        ON M_店舗.企業CD = B_勤怠締.企業CD"
		xSql = xSql & "       AND M_店舗.店舗CD = B_勤怠締.店舗CD"
		xSql = xSql & " WHERE M_店舗.企業CD = " & xlngKigyoCd
		if xSyoriFlg = 0 then
		'--- 締解除の場合は対象企業の全店舗分をﾃﾞｰﾀ作成するため条件なし
			xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD IN(" & aplngKigyoCd & ")"
			xSql = xSql & "   AND M_店舗.店舗CD IN (" & xTankaTenpoCd & ")"
		end if
		xSql = xSql & "   AND B_勤怠締.企業CD IS NULL"

        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "ng", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
	            Call asEditError(99)
            Else
				Call asEditError(98)
            End If
			Exit Function
        End Select

		xSql = ""
		xSql = xSql & " UPDATE B_勤怠締F SET "
		xSql = xSql & "     処理中ﾌﾗｸﾞ = (CASE WHEN " & vShainKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 1 END)"
		xSql = xSql & "    ,処理中ﾌﾗｸﾞPA = (CASE WHEN " & vShainKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 1 END)"
		xSql = xSql & "    ,ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xSql = xSql & "    ,更新日付 ='" & cfSetDatetime & "'"
		xSql = xSql & " WHERE 企業CD = " & xlngKigyoCd
		xSql = xSql & "   AND 店舗CD IN (SELECT M_店舗.店舗CD FROM M_店舗"
		'--- 閉店店舗対応
		xSql = xSql & "					 INNER JOIN"
		xSql = xSql & "						(" & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenbi, xlngKigyoCd, 0)
		xSql = xSql & "						) WK_店舗"
		xSql = xSql & "						ON M_店舗.企業CD = WK_店舗.企業CD"
		xSql = xSql & "						AND M_店舗.店舗CD = WK_店舗.店舗CD"
		xSql = xSql & "					 WHERE M_店舗.FCｵｰﾅｰ企業CD IN(" & aplngKigyoCd & ")"
		xSql = xSql & "				   AND M_店舗.店舗CD IN (" & xTankaTenpoCd & ")"
		xSql = xSql & "                 )"

	End select
		
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afUpdate(list.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	        Call asEditError(99)
        Else
		    Call asEditError(98)
        End If
		Exit Function
    End Select
	
	if apFlg="" then apFlg=0
	xCommand = Cstr(apFlg)
	xCommand = xCommand & RIGHT("00000000" & Cstr(xlngKigyoCd),8)
	xCommand = xCommand & Cstr(vShainKbn)
	xCommand = xCommand & Cstr(vShimeGetudo)
	xCommand = xCommand & Cstr(vShimeDateFrom)
	xCommand = xCommand & Cstr(vShimeDateTo)
	xCommand = xCommand & RIGHT("        " & Cstr(Session("LogonID")),8)
	xCommand = xCommand & ASPIT_TYPE
	xCommand = xCommand & Cstr(xCreateDate)
	xCommand = xCommand & LEFT(xSessionID & "                     ",21)
	xCommand = xCommand & Cstr(xSyoriFlg)		'--- 処理ﾌﾗｸﾞ：締処理
	xCommand = xCommand & Cstr(apstrKitenbi)	'--- 基点日

	If apintShimeJoken = 1 Then
	'直営/FC
		For xIdx = 1 To Len(aplngOwnerKigyoCD)+1
			If Mid(aplngOwnerKigyoCD,xIdx,1) = "," Or xIdx = Len(aplngOwnerKigyoCD)+1 Then
				xCommandAdd = xCommandAdd & RIGHT("00000000" & Cstr(xAddComm),8) 
				If Mid(aplngOwnerKigyoCD,xIdx+2,1) <> "" Then
					xCommandAdd = xCommandAdd & ","
					xAddComm = ""
				End If
			Else
				If Mid(aplngOwnerKigyoCD,xIdx,1) <> " " Then
					xAddComm = xAddComm & Trim(Mid(aplngOwnerKigyoCD,xIdx,1))
				End If
			End If
		Next
	elseif apintShimeJoken = 2 Then
	'--- FCｼﾞｰ機能
		xCommandAdd = RIGHT("00000000" & Cstr(aplngKigyoCd),8) 
	Else
		xCommandAdd = ""
	End If

	'勤怠締EXE実行
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "tbf080.exe " & xCommand & xCommandAdd

	Set wshShell=Nothing
	
	afUpdate = True

End Function
%> 

<%
Function afGetKigyoSettingTenpoList(vKigyoCd, rTankaTenpoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoSettingTenpoList() 
'*  機能概要　: 企業設定単位の店舗情報取得
'*  引数　　　: rKigyoCd		: 設定対象企業CD
'*		　　　: rTankaTenpoCd	: 取得店舗CDﾘｽﾄ
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.12.22 新勤怠管理対応 by 高木
'*            : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*			  : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql		'SQL文字列
Dim xintKensu	'件数
Dim xIdx
Dim xKigyoCd
Dim xTenpoCd
Dim xKigyoTaniFlg
Dim xResultCode
	
	afGetKigyoSettingTenpoList = False
	
	'--- 企業設定単位の店舗情報取得
	if clng(vKigyoCd) = clng(aplngKigyoCd) then
		xKigyoCd = 0
	else
		xKigyoCd = vKigyoCd
	end if

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     企業CD"
	xSql = xSql & "     ,店舗CD"
	xSql = xSql & "		,設定対象企業CD"
	xSql = xSql & "     ,FC店舗設定"
	xSql = xSql & " FROM"
	xSql = xSql & "     (" & apstrKintaiChkSql
	xSql = xSql & "     ) WK_店舗ﾘｽﾄ"
	select case apintShimeJoken
	case 1
	'--- 締単位が【直営】の場合、直営店舗のみ取得の条件絞込み
		if aplngOwnerKigyoCD = "0" then
			xSql = xSql & " WHERE"
			xSql = xSql & "			FCｵｰﾅｰ企業CD = " & xKigyoCd
		end if
	case 2
	'--- 【FCｼﾞｰ機能】企業選択なしの場合、対象企業の店舗取得
		if aplngOwnerKigyoCD = "0" then
			xSql = xSql & " WHERE"
			xSql = xSql & "			企業CD = " & xKigyoCd
		end if
	case else
	'--- 締単位が【企業】の場合、画面表示企業単位が複数企業分になるかを
	'--- 判断する必要があるため絞り込み条件を設定しない
	end select
	xSql = xSql & "     ORDER BY"
	xSql = xSql & "			企業CD"
	xSql = xSql & "			,設定対象企業CD"
	xSql = xSql & "			,店舗CD"
''	Call csOutputLogTxt(err.number, "afGetKigyoSettingTenpoList(list.asp)" & ":【SQL】" & xSql, "Debug", apstrID)

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xintKensu, apstrSettingTenpoCdList, "afGetKigyoSettingTenpoList(list.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		xTenpoCd = ""
		xKigyoTaniFlg = 1
		
		'--- 引数:xTenpoCdを作成（企業単位の店舗数分ループ処理）
		for xIdx = 0 to Ubound(apstrSettingTenpoCdList,2)

			if apintShimeJoken = 0 then
				'--- 締単位【企業】の場合、画面表示企業単位が複数企業分になるかの判断
				if CLng(apstrSettingTenpoCdList(3, xIdx)) = 1 then xKigyoTaniFlg = 0
				
				if clng(xKigyoCd) = clng(apstrSettingTenpoCdList(2, xIdx)) then
					if xTenpoCd <> "" then xTenpoCd = xTenpoCd & ","
					xTenpoCd = xTenpoCd & apstrSettingTenpoCdList(1, xIdx)
				end if
			else
				if xIdx > 0 then xTenpoCd = xTenpoCd & ","
				xTenpoCd = xTenpoCd & apstrSettingTenpoCdList(1, xIdx)
			end if
		next
		
		rTankaTenpoCd = xTenpoCd
		'--- 表示企業単位が１つの場合、引継ぎ店舗CD=""とする
		if apintShimeJoken = 0 and xKigyoTaniFlg = 1 then rTankaTenpoCd = ""
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'ｴﾗｰ
		    apstrMessage = MSG_ERR001
        Else
		    'ｴﾗｰ
		    apstrMessage = MSG_ERR057
        End If
		apintGetShimeDataFlg = 9	'--- 処理終了
		Call asEditError(-99)
		Exit Function
    End Select
	
	'正常終了
	afGetKigyoSettingTenpoList = True
	
End Function
%>