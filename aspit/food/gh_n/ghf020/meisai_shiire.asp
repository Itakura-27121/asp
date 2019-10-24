<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon2.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common/html.asp"-->
<!--#INCLUDE FILE="common/javascript.asp"-->
<!--#INCLUDE FILE="common/vbscript.asp"-->
<!--#INCLUDE FILE="common/UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_shiire.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2003/11/14 Ver 001 版数を001とする  by 山村
'*              : 2007/06/01 Ver 7.5.30 ログの出力追加  by 飯塚
'*              : 2011/03/25 Ver 003 iPhone/iPad対応 by 鈴木
'*              : Rev 11.10.5 複数部門入力対応(仕入先発注) by 田坂
'*              : Rev 11.11.9 ﾏﾙﾁ端末対応(ﾀﾌﾞﾚｯﾄ・ｽﾏﾎは自動発注不可) by 神田
'*              : Rev 11.11.14 複数部門入力対応(仕入先発注) 発注量追加 by 田坂
'*              : Rev 12.1.31 インクルードファイルの変更(haisocommon.asp ⇒ haisocommon2.asp) by 鈴木
'*              : Rev 12.6.12 発注ログ出力 by 鈴木
'*            　: Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************

'PCログオンの場合先にヘッダ出力
If cfEqDeviceType(G_CON_DEVICE_PC) Then
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<%
End If

	'変数宣言
	Dim agstrShiireName
	Dim agstrBackShiireTbl(1,0)
	Dim agstrNextShiireTbl(1,0)

	'DB接続
	If Not cfConnectDatabase() Then
		Call asMakeErrorHTML(99)
		Response.End()
	End If
	
	'メイン処理
	Call asMain	
	
	Call cfSrchWriteEndLog(False, agResWKTime)	
	
	'DB接続解除
	Call cfCloseDatabase

%>

<%	
Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'グローバル変数の初期化
	Call asSetGrobalNumber_Common(G_CON_PHASE_SHIIRE)
	
	If Not(afGetBottomShiire) Then
		Call asMakeErrorHTML(agintError)
		Exit Sub
	End If
	
	'棚卸日取得
	if agstrTanaoroshiDay = "" then
		if cstr(agintAutokbn)<>"0" then
			If Not afGetTanaoroshi_Common(aglngKigyoCd, aglngTenpoCd, aglngBumonCd) Then
				Exit Sub
			End If
		end if	
	end if
	
	'☆☆☆　Satus表示
	Call csSetPGSTATUS_Bar(1)

	'入力発注日が現在日以上かチェック
	If Not afChkHacchuDay_Common(agstrHacchuDay) Then 
		Call asMakeErrorHTML(agintError)
		Exit Sub
	End If
	
	'☆☆☆　Satus表示
	call csSetPGSTATUS_Bar(1)
	
	Select Case Request("hidPhase")
		Case "3"	'仕入先移動 or 再検索時
			If afIsZenBumon() Then
				'ワークテーブルを更新(全部門用)
				If Not afWkKoushin_ZenBumon(agstrWkID, agstrWkTime) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			Else
				'ワークテーブルを更新
				If Not afWkKoushin_Common(agstrWkID, agstrWkTime, aglngBumonCd) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			End If
			
			If Request("hidSyokiHyoji") = "1" And Request("hidSearchPhase") = "" Then
				'☆☆☆　Satus表示
				Call csSetPGSTATUS_F
				Call csClsPGSTATUS
				Call asMakeHTML_OnlyButton
			Else
				'再検索実行
				Call asHTMLReSearch_PC()
			End If

			Exit Sub
			
		Case "1"	'更新時処理
			If afIsZenBumon() Then
				'ワークテーブルを更新(全部門用)
				If Not afWkKoushin_ZenBumon(agstrWkID, agstrWkTime) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			Else
				'ワークテーブルを更新
				If Not afWkKoushin_Common(agstrWkID, agstrWkTime, aglngBumonCd) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			End If
			
			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(1)
			
			'操作ログ出力(更新開始)
			Call asPutUserActionLog_Update_Start()
			
			If afIsZenBumon() Then
				'データ更新(haisocommon.aspのafUpdData_ZenBumon)
				If Not afUpdData_ZenBumon() Then
					If agintError <> 0 Then
						Call csOutputLogTxt(err.number, "afUpdData_ZenBumon(meisai_shiire.asp):" & err.Description, "Error", "ghf020")
						Call asMakeErrorHTML(agintError)
					End If
					Exit Sub
				End If
			Else
				'データ更新(haisocommon.aspのafUpdData)
				If Not afUpdData() Then
					If agintError <> 0 Then
						Call csOutputLogTxt(err.number, "afUpdData(meisai_shiire.asp):" & err.Description, "Error", "ghf020")
						Call asMakeErrorHTML(agintError)
					End If
					Exit Sub
				End If
			End If
			
			'☆☆☆　Satus表示
			call csSetPGSTATUS_Bar(1)
			
			If CInt(agErrCnt) = 0 Then
				'更新終了HTML文作成
				Call asKoushinHTML(2,"")
			Else
				'締時刻エラーにより更新しなかった仕入先存在時
				Call asTimeoutHTML(1)
			End If
			Exit Sub
		
		Case "2"	'改ページ時処理
			If afIsZenBumon() Then
				'ワークテーブルを更新(全部門用)
				If Not afWkKoushin_ZenBumon(agstrWkID, agstrWkTime) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			Else
				'ワークテーブルを更新
				If Not afWkKoushin_Common(agstrWkID, agstrWkTime, aglngBumonCd) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			End If
			
			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(1)
		
		Case "8"	'▼▼▼ 自動計算反映処理
			If afIsZenBumon() Then
				'ワークテーブルを更新(全部門用)
				If Not afWkKoushin_ZenBumon(agstrWkID, agstrWkTime) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			Else
				'ワークテーブルを更新
				If Not afWkKoushin_Common(agstrWkID, agstrWkTime, aglngBumonCd) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
				
				'自動計算反映
				If Not afJidouKeisanHanei(agstrWkID, agstrWkTime, aglngBumonCd) Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			End If
			
			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(1)
			
		Case "9"	'Webkitの仕入先移動時
			'ワークテーブルを更新
			If Not afWkKoushin_Common(agstrWkID, agstrWkTime, aglngBumonCd) Then 
				Call asMakeErrorHTML(agintError)
				Exit Sub
			End If
			
			If agstrWkTime = "" Then
				agstrChkTime = cfSetDatetime()	'更新チェック時間
				agstrWkTime = agstrChkTime
			End If

			'自動発注区分・地区CDを取得
			If Not afGetAutoKbnChikuCd Then
				Exit Sub
			End If
			
			'仕入先(納品日)を決定する
			If Not afGetHaiso(agstrShiireCd) Then 
				If agintError <> 0 Then
					Call asMakeErrorHTML(agintError)
				End If
				Exit Sub
			End If
			
			'発注,実績データ取得
			If Not afGetHachuData() Then 
				Call asMakeErrorHTML(agintError)
				Exit Sub
			End If
		
		Case Else	'初回検索時
			If agstrWkTime = "" Then
				agstrChkTime = cfSetDatetime()	'更新チェック時間
				agstrWkTime = agstrChkTime
			End If
			
			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(1)
			
			'自動発注区分・地区CDを取得
			If Not afGetAutoKbnChikuCd Then
				Exit Sub
			End If

			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(1)
			
			'仕入先(納品日)を決定する
			If Not afGetHaiso(agstrShiireCd) Then 
				If agintError <> 0 Then
					Call asMakeErrorHTML(agintError)
				End If
				Exit Sub
			End If
			
			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(1)
			
			If afIsZenBumon() Then
				'発注,実績データ取得(全部門用)
				If Not afGetHachuData_ZenBumon() Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			Else
				'発注,実績データ取得
				If Not afGetHachuData() Then 
					Call asMakeErrorHTML(agintError)
					Exit Sub
				End If
			End If
			
			'☆☆☆　Satus表示
			Call csSetPGSTATUS_Bar(1)
		
	End Select
	
	If afIsZenBumon() Then
		'ワークテーブルからデータ取得(全部門用)
		If Not afGetDataTbl_ZenBumon() Then
			Call asMakeErrorHTML(agintError)
			Exit Sub
		End If
	Else
		'ワークテーブルからデータ取得
		If Not afGetDataTbl() Then
			Call asMakeErrorHTML(agintError)
			Exit Sub
		End If
	End If
	
	'☆☆☆　Satus表示
	Call csSetPGSTATUS_F
	Call csClsPGSTATUS

	If agintError <> 0 Then
		'明細無しHTML作成
		If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
			'ﾀﾌﾞﾚｯﾄ
			Call asMakeHTML_OnlyButton_iPad()
			Exit Sub
		End If
		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
			'ｽﾏｰﾄﾌｫﾝ
			Call asMakeHTML_OnlyButton_iPhone()
			Exit Sub
		End If
		'PC
		Call asMakeHTML_OnlyButton()

	Else
		'明細HTML作成
		If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
			'ﾀﾌﾞﾚｯﾄ
			Call asMakeHTML_iPad()
			Exit Sub
		End If
		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
			'ｽﾏｰﾄﾌｫﾝ
			Call asMakeHTML_iPhone()
			Exit Sub
		End If
		'PC
		Call asMakeHTML()

	End If
	
End Sub
%>

<%
Function afGetAutoKbnChikuCd()
'************************************************************************
'*  関数名　　: Function afGetAutoKbnChikuCd()
'*  機能概要　: 自動発注区分・地区CDの取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.9 新規作成 by 神田
'*          　: Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************
Dim xStr
Dim xTemp
Dim xTmpAry()

	afGetAutoKbnChikuCd = False

	'自動発注区分、地区CDの取得
	xStr = ""
	xStr = xStr & "SELECT 自動発注区分"
	xStr = xStr & "     , 地区CD"
	xStr = xStr & "  FROM M_店舗"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & "   AND 店舗CD = " & aglngTenpoCd 
	Select Case cfMkArraySearchData(xStr, xTemp, xTmpAry, False)
		Case SQL_DATA_NONE
			Call asMakeErrorHTML(98)
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetAutoKbnChikuCd(meisai_nouhin.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf020")
			Call asMakeErrorHTML(99)
			Exit Function
		Case SQL_SUCCESS
			'If cfEqDeviceType(G_CON_DEVICE_PC) Then
			'	'PCの場合
				agintAutokbn = xTmpAry(0,0)
			'Else
			'	'ﾀﾌﾞﾚｯﾄ・ｽﾏﾎの場合、『自動発注無し』で固定
			'	agintAutokbn = 0
			'End If
			aglngChikuCd=xTmpAry(1,0)
	End Select

	afGetAutoKbnChikuCd = True

End Function
%>

<%
Function afGetHaiso(pShiire)
'************************************************************************
'*  関数名		: afGetHaiso() 
'*  版数		: 001
'*  機能概要	: 仕入先(納品日)を決定する
'*  引数		: pShiire:仕入先CD
'*				: pFlg:再取得ﾌﾗｸﾞ (0:初回,1:再取得)
'*				: pSDate:最短納品日取得開始日
'*  戻り値		: True 成功, False 失敗
'*				: pNouhin:納品日
'*  備考		:
'*  更新履歴	: 2001/02/22 Ver 001 版数を001とする  by 志藤
'*				: 2003/04/08 Ver 002 納品日取得部大幅修正(旧削除)  by 山村
'*				: 2003/11/13 Ver 003 仕入先単位で納品日を取得する部分だけに変更  by 山村
'*				: Rev 11.10.5 複数部門入力対応(仕入先発注) by 田坂
'************************************************************************
	Dim xCnt
	Dim xCol
	Dim xRow
	Dim xIdx
	Dim xTemp
	Dim xNowTime
	Dim xChkTime
	Dim xNohinDay
	Dim apstrShiireTbl()			'仕入先配列

On Error Resume Next
	
	afGetHaiso = False
		
	'食材データ取得
	select case afDataGet() 
		case SQL_DATA_NONE
			afGetHaiso = true
			exit function
		case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHaiso(meisai_shiire.asp):" & err.Description & "afDataGet()にてエラー ", "Error","ghf020")
		    Call asKoushinHTML(97, "")
			exit function
	end select
	
	'締時間チェック 追加 2004/07/09 by yamamura --s
	xNowTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	xCnt = 0
	
	if agstrHaisoKbn = "1" then
	'配送部門
		xStr = "SELECT WK_対象仕入先.仕入先CD,M_配送.店舗名称,0 営業所CD,WK_対象仕入先.配送部門CD"
		xStr = xStr & ",当日納品日,納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7,当日納品区分,配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & " FROM (SELECT * FROM WH_発注状況一覧 "
		xStr = xStr & "       WHERE SESSIONID='" & agstrWkID & "'"
		xStr = xStr & "         AND 作成日時='" & Request("hidIchiranWkTime") & "'"
		xStr = xStr & "         AND 発注日='" & agstrHacchuDay & "'"
		xStr = xStr & "         AND 仕入先CD=999999999"
		xStr = xStr & "         AND 選択 = 1) AS WK_対象仕入先"
		xStr = xStr & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=2) AS M_配送"
		xStr = xStr & "   ON WK_対象仕入先.配送部門CD=M_配送.店舗CD"
	Else
		'仕入先
		xStr = "SELECT WK_対象仕入先.仕入先CD,M_企業仕入先.仕入先略称,isNull(M_仕入先営業所設定.営業所CD,0) 営業所CD,WK_対象仕入先.配送部門CD"
		xStr = xStr & ",当日納品日,納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7,当日納品区分,配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & " FROM (SELECT * FROM WH_発注状況一覧 "
		xStr = xStr & "       WHERE SESSIONID='" & agstrWkID & "'"
		xStr = xStr & "         AND 作成日時='" & Request("hidIchiranWkTime") & "'"
		xStr = xStr & "         AND 発注日='" & agstrHacchuDay & "'"
		xStr = xStr & "         AND 仕入先CD=" & pShiire
		xStr = xStr & "         AND 選択=1) AS WK_対象仕入先"
		xStr = xStr & " LEFT JOIN (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & aglngKigyoCd & ") AS M_企業仕入先"
		xStr = xStr & "   ON WK_対象仕入先.仕入先CD=M_企業仕入先.仕入先CD"
		xStr = xStr & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & ") AS M_仕入先営業所設定 "
		xStr = xStr & "ON WK_対象仕入先.仕入先CD = M_仕入先営業所設定.仕入先CD"
	end if
	'SQL実行
	select case cfMkArraySearchData(xStr,xTemp,apstrShiireTbl,false)
		case SQL_DATA_NONE
			call asKoushinHTML(99,"")
			exit function		
		case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHaiso(meisai_shiire.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf020")
			agintError = 99
			exit function
	end select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	for xRow = 0 to ubound(apstrShiireTbl,2)
		for xCol = 0 to 7
			xNohinDay=Format(dateadd("d",xCol,apstrDispBaseDay),"yyyy/mm/dd")
			if apstrShiireTbl(xCol+4,xRow)="To" or apstrShiireTbl(xCol+4,xRow)="RTo" then
				ReDim Preserve agstrNouhinTbl(8, xCnt)
				agstrNouhinTbl(0, xCnt) = apstrShiireTbl(0, xRow)				'仕入先CD
				agstrNouhinTbl(1, xCnt) = apstrShiireTbl(1, xRow)				'仕入先名
				agstrNouhinTbl(2, xCnt) = xNohinDay								'納品日
				agstrNouhinTbl(3, xCnt) = agstrToday							'発注日
				agstrNouhinTbl(4, xCnt) = apstrShiireTbl(2, xRow)				'営業所CD
				agstrNouhinTbl(5, xCnt) = ""									'締時間
				agstrNouhinTbl(6, xCnt) = apstrShiireTbl(3, xRow)				'配送部門CD
				agstrNouhinTbl(7, xCnt) = apstrShiireTbl(12, xRow)				'当日納品区分
				agstrNouhinTbl(8, xCnt) = apstrShiireTbl(13, xRow)				'配送ﾊﾟﾀｰﾝCD
				if clng(agstrNouhinTbl(6, xCnt))<>0 then
				'配送部門
					'締時間取得(日付込)　引数(企業,店舗,地区,配送部門,納品日,当日納品区分,配送ﾊﾟﾀｰﾝCD) 戻値(発注日+締時間)
					if not(cfGetHaisoHattyuDay(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,agstrNouhinTbl(6, xCnt),agstrNouhinTbl(2, xCnt),apstrShiireTbl(12, xRow),apstrShiireTbl(13, xRow),xChkTime)) then 
						agintError = 99
						exit function
					end if
				else
				'仕入先
					'締時間取得(日付込)　引数(企業,店舗,仕入先,営業所,納品日,当日納品区分,配送ﾊﾟﾀｰﾝCD) 戻値(発注日+締時間)
					if not(cfGetShiireHattyuDay(aglngKigyoCd,aglngTenpoCd,agstrNouhinTbl(0, xCnt),agstrNouhinTbl(4, xCnt),agstrNouhinTbl(2, xCnt),apstrShiireTbl(12, xRow),apstrShiireTbl(13, xRow),xChkTime)) then 
						agintError = 99
						exit function
					end if
				end if
				'締時間ﾁｪｯｸ
				if xNowTime >= xChkTime then
					call asKoushinHTML(6,"")
					exit function
				end if
				xCnt = xCnt + 1
			end if
		next
	next		

	If afIsZenBumon() Then
	'全部門入力の場合

		'部門を取得
		Dim xArrBumon()
		If Not afGetBumon(xArrBumon) Then
			Exit Function
		End If
		
		Dim xArrBumonCD()
		ReDim xArrBumonCD(Ubound(xArrBumon,2))
		'取得部門数分繰り返し
		For xIdx = 0 To UBound(xArrBumon,2)
			'部門コードの配列を生成
			xArrBumonCD(xIdx) = xArrBumon(0,xIdx)
		Next

		'WK作成(haisocommon.aspの関数呼出)
		If Not afInsToWk_ZenBumon(agstrWkTime,agstrWkID,xArrBumonCD) Then
			Exit Function
		End If
	Else
	'全部門入力でないの場合
		'WK作成(haisocommon.aspの関数呼出)
		If Not afInsToWk(agstrWkTime,agstrWkID,aglngBumonCd) Then
			Exit Function
		End If
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'正常終了
	afGetHaiso = True
		
End Function
%>

<%function afGetBottomShiire()
'************************************************************************
'*  関数名　　: function afGetBottomShiire() 
'*  版数　　　: 001
'*  機能概要　: 改ページボタンの仕入先・配送部門CD取得
'*  引数　　　: 
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2003/12/10 Ver 001 by 山村
'************************************************************************
	Dim xIdx 
	Dim xSql
	Dim xTemp
	Dim xAryTemp()

	afGetBottomShiire = false
	
	xSql = ""
	xSql = xSql & "SELECT M_企業仕入先.仕入先略称+'へ'"
	xSql = xSql & "     , (RIGHT('000'+CONVERT(VARCHAR,M_店舗仕入先選択.優先順位),4)+RIGHT('00000000'+CONVERT(VARCHAR,M_店舗仕入先選択.仕入先CD),8))"
	xSql = xSql & "     , M_店舗仕入先選択.仕入先CD"
	xSql = xSql & "     , M_店舗仕入先選択.優先順位"
	xSql = xSql & "     , 1"
	xSql = xSql & "  FROM M_店舗仕入先選択"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業仕入先"
	xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM WH_発注状況一覧"
	xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "           AND 作成日時 = '" & Request("hidIchiranWkTime") & "'"
	xSql = xSql & "           AND 発注日 = '" & agstrHacchuDay & "'"
	xSql = xSql & "           AND 選択 = 1"
	xSql = xSql & "           AND 仕入先CD <> 999999999"
	xSql = xSql & "       ) AS WH_指定仕入先"
	xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = WH_指定仕入先.仕入先CD"
	xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = " & aglngTenpoCd
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT '(本部)' + M_店舗.店舗名称+'へ'"
	xSql = xSql & "     , 'h' + convert(varchar,M_店舗.店舗CD)"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 2"
	xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "         WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "           AND 店舗区分 = 2"
	xSql = xSql & "       ) AS M_店舗 "
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM WH_発注状況一覧"
	xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "           AND 作成日時 = '" & Request("hidIchiranWkTime") & "'"
	xSql = xSql & "           AND 発注日 = '" & agstrHacchuDay & "'"
	xSql = xSql & "           AND 選択 = 1"
	xSql = xSql & "           AND 仕入先CD = 999999999"
	xSql = xSql & "           AND 配送部門CD <> " & aglngTenpoCd
	xSql = xSql & "       ) AS WH_指定仕入先 "
	xSql = xSql & "    ON M_店舗.店舗CD = WH_指定仕入先.配送部門CD"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       5,4,3"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xAryTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetBottomShiire(meisai_shiire.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			agintError = 99
			Exit Function
			
		Case SQL_DATA_NONE
			agstrShiireName = ""
			agstrBackShiireTbl(1,0)="0"
			agstrBackShiireTbl(0,0)="無し"
			agstrNextShiireTbl(1,0)="無し"
			agstrNextShiireTbl(0,0)="0"
			
		Case SQL_SUCCESS
			agstrShiireName = ""
			For xIdx = 0 To UBound(xAryTemp, 2)
				If CCur(xAryTemp(2, xIdx)) = CCur(agstrShiireCd) Then
					agstrShiireName = xAryTemp(0, xIdx)
					Exit For
				End If
			Next
			If xIdx = 0 Then
				agstrBackShiireTbl(1, 0) = "無し"
				agstrBackShiireTbl(0, 0) = ""
			Else
				agstrBackShiireTbl(1, 0) = xAryTemp(0, xIdx-1)
				agstrBackShiireTbl(0, 0) = xAryTemp(1, xIdx-1)
			End If
			If xIdx = UBound(xAryTemp, 2) Then
				agstrNextShiireTbl(1, 0) = "無し"
				agstrNextShiireTbl(0, 0) = "0"
			Else
				agstrNextShiireTbl(1, 0) = xAryTemp(0, xIdx+1)
				agstrNextShiireTbl(0, 0) = xAryTemp(1, xIdx+1)
			End If
			
	End Select
	
	'正常終了
	afGetBottomShiire = True

End Function
%>

<%
Sub asMakeHTML_OnlyButton()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_OnlyButton() 
'*  版数　　　: 001
'*  機能概要　: 初期検索表示無し時の仕入先移動ボタン押下後の画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/17 Ver 001 版数を001とする  by 志藤
'************************************************************************
	Dim xMsg

	if Request("hidSyokiHyoji")="1" and Request("hidPhase")="3" then
		xMsg = ""
	else
		xMsg = "検索データはありませんでした"
	end if

%>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraKensaku.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidDispPhase=<% = Request("hidDispPhase") %>";
	parent.fraKensaku.frmKensaku.hidPhase.value = "0";
}
//更新前チェック(ダミー)
function ChkKoushin()
{	
	return true;
}
function PushButton()
{
	frmKoushin.hidPhase.value=3;
	frmKoushin.selShiiresaki.value=parent.fraKensaku.frmKensaku.selShiiresaki.value;
	frmKoushin.selHBunrui.value=parent.fraKensaku.frmKensaku.selHBunrui.value;
	frmKoushin.submit();
}

//-->
</script>
</head>

<body OnLoad="CommandRedrawKoushinOK();idStatus.innerText=''">
<form action="meisai_shiire.asp" method="post" name="frmKoushin" target="fraMeisai"><!--データ更新フォーム-->
	<table height="100%" WIDTH="100%" ALIGN="left" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr height="25px">
		<td NOWRAP align="center" valign="top">
			<table align="center" border="0" cellPadding="0" cellSpacing="1" width="100%">
			<tr>
				<td width="90px">
					<%If agstrBackShiireTbl(1,0) = "無し" Then%>
					<input type="button" value="<% = agstrBackShiireTbl(1,0) %>" disabled style="HEIGHT: 23px; WIDTH: 150px">
					<%Else%>
					<input type="button" value="<% = agstrBackShiireTbl(1,0) %>" style="HEIGHT: 23px; WIDTH: 150px" onclick="if (ChkKoushin()){parent.fraKensaku.ChangeJoken('<% = agstrHBunruiCd %>','<% = agstrBackShiireTbl(0,0) %>');PushButton();}">
					<%End If%>
				</td>
				<td width="90px">
					<%If agstrNextShiireTbl(1,0) = "無し" Then%>
					<input type="button" value="<% = agstrNextShiireTbl(1,0) %>" disabled style="HEIGHT: 23px; WIDTH: 150px">
					<%Else%>
					<input type="button" value="<% = agstrNextShiireTbl(1,0) %>" style="HEIGHT: 23px; WIDTH: 150px" onclick="if (ChkKoushin()){parent.fraKensaku.ChangeJoken('<% = agstrHBunruiCd %>','<% = agstrNextShiireTbl(0,0) %>');PushButton();}">
					<%End If%>
				</td>
				<td width="100px">&nbsp;</td>
				<td NOWRAP align="center" width="300px"></td>	
				<td>&nbsp;</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr valign="center">
		<td align="center">
			<FONT color="red"><STRONG><%=xMsg%></strong></font>
			<input type="hidden" name="hidPhase"         value="1">
			<input type="hidden" name="frmName"          value="<%= agstrfrmName%>">
			<input type="hidden" name="hidKensu"         value="0">
			<input type="hidden" name="hidKigyoCd"       value="<%= aglngKigyoCd %>">
			<input type="hidden" name="hidTenpoCd"       value="<%= aglngTenpoCd %>">
			<input type="hidden" name="hidBumonCd"       value="<%= aglngBumonCd %>">
			<input type="hidden" name="hidHacchuDay"     value="<%= agstrHacchuDay %>">
			<input type="hidden" name="hidRecNum"        value="<%= aglngRecNum %>">
			<input type="hidden" name="hidTenpoHonbuFlg" value="<%= Request("hidTenpoHonbuFlg") %>">
			<!--
			<input type="hidden" name="selHBunrui"       value="<%= agstrHBunruiCd %>">
			<input type="hidden" name="selShiiresaki"    value="<%= agstrShiireCd %>">
			-->
			<input type="hidden" name="selHBunrui"       value="<%= Request("selHBunrui")  %>">
			<input type="hidden" name="selShiiresaki"    value="<%= Request("selShiiresaki") %>">
			<input type="hidden" name="hidWhereFlg"      value="<%= agstrHaisoKbn %>">
			<input type="hidden" name="selDaibunrui"     value="<%= aglngDaibunruiCd %>">
			<input type="hidden" name="txtSyokuzaiName"  value="<%= agstrSyokuzaiName %>">
			<input type="hidden" name="hidChkTime"       value="<%= agstrChkTime %>">
			<input type="hidden" name="hidWkTime"        value="<%= agstrWkTime %>">
			<input type="hidden" name="hidHJyokyoWkTime" value="<%= Request("hidHJyokyoWkTime")%>">
			<input type="hidden" name="hidZensyuRiyou"   value="<%= agstrZensyuRiyou %>">
			<input type="hidden" name="hidMenuHyoji"     value="<%= Request("hidMenuHyoji") %>">
			<input type="hidden" name="hidZumiKensaku"   value="<%= Request("hidZumiKensaku") %>">
			<input type="hidden" name="selKensu"         value="<%= Request("selKensu")%>">
			<input type="hidden" name="hidJkbn"          value="<%= agintAutokbn%>">
			<input type="hidden" name="hidIchiranTime"   value="<%= Request("hidIchiranTime")%>">
			<input type="hidden" name="hidIchiranWkTime" value="<%= Request("hidIchiranWkTime") %>">
			<input type="hidden" name="hidSyokiHyoji"    value="<%= Request("hidSyokiHyoji") %>">
			<input type="hidden" name="hidSearchPhase"   value="">
			<input type="hidden" name="hidDispPhase"     value="<%= Request("hidDispPhase")%>">
		</td>
	</tr>
	</table>
</form>
	
</body>	
</html>
<%
End sub
%>

<%
Sub asMakeHTML_OnlyButton_iPhone()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_OnlyButton_iPhone() 
'*  版数　　　: 001
'*  機能概要　: 初期検索表示無し時の仕入先移動ボタン押下後の画面表示(iPhone向け)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
%>
<html>
<head>
<%
' ヘッダ出力
Call asHTMLHeaderMeisai_Webkit(CInt(agDispPhase))
' スクリプト読込み
Call asJavascriptMeisai_Webkit
' スクリプト読込み - 丸め処理
Call csRoundNumber
%>
<script Language="JavaScript">
<!--
function PushButton(xShiireCode)
{
	document.frmKoushin.selShiiresaki.value = xShiireCode;
	document.frmKoushin.submit();
}
//-->
</script>
</head>
<body onLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<header class="global-header">
	<!--#INCLUDE FILE="arrowbtn/arrowbtn_meisai_noupdate_iphone.asp"-->
</header>

<%
'戻るフォーム
Call asHTMLReturnForm_Webkit()
%>

<div id="global-main">
	<table height="100%" width="100%" align="left">
	<tr valign="center" height="60px">
		<td align="left">
			<table width="100%">
			<%If agstrShiireName <> "" Then%>
			<tr>
				<td colspan="3" align="center">
					<%= Left(agstrShiireName, Len(agstrShiireName)-1)%>
				</td>
			</tr>
			<%End If%>
			<tr>
				<td style="width:49%">
					<%If agstrBackShiireTbl(1,0) = "無し" Then%>
					<input type="button" value="<% = agstrBackShiireTbl(1,0) %>" style="font-size:8pt; height:35px; width:100%;" disabled>
					<%Else%>
					<input type="button" value="<% = agstrBackShiireTbl(1,0) %>" style="font-size:8pt; height:35px; width:100%;" onclick="PushButton('<%= agstrBackShiireTbl(0,0)%>');">
					<%End If%>
				</td>
				<td style="width:2%">
				</td>
				<td style="width:49%">
					<%If agstrNextShiireTbl(1,0) = "無し" Then%>
					<input type="button" value="<% = agstrNextShiireTbl(1,0) %>" style="font-size:8pt; height:35px; width:100%;" disabled>
					<%Else%>
					<input type="button" value="<% = agstrNextShiireTbl(1,0) %>" style="font-size:8pt; height:35px; width:100%;" onclick="PushButton('<%= agstrNextShiireTbl(0,0)%>');">
					<%End If%>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr valign="center" height="*">
		<td align="center">
			<font color="red"><strong>検索データはありませんでした</strong></font>
		</td>
	</tr>
	</table>
</div>

<form action="meisai_shiire.asp" method="post" name="frmKoushin" target="_self">
	<input type="hidden" name="hidPhase"         value="9">
	<%Call asHTMLPostValues_Webkit()%>
</form>
</body>
</html>
<%
End sub
%>

<%
Sub asMakeHTML_OnlyButton_iPad()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_OnlyButton_iPad() 
'*  版数　　　: 001
'*  機能概要　: 初期検索表示無し時の仕入先移動ボタン押下後の画面表示(iPad向け)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
%>
<html>
<head>
<%
' ヘッダ出力
Call asHTMLHeaderMeisai_Webkit(CInt(agDispPhase))
' スクリプト読込み
Call asJavascriptMeisai_Webkit
' スクリプト読込み - 丸め処理
Call csRoundNumber
%>
<script Language="JavaScript">
<!--
function PushButton(xShiireCode)
{
	document.frmKoushin.selShiiresaki.value = xShiireCode;
	document.frmKoushin.submit();
}
//-->
</script>
</head>
<body>

<header class="global-header" style="height:40px;">
	<!--#INCLUDE FILE="arrowbtn/arrowbtn_meisai_noupdate_ipad.asp"-->
</header>

<%
'戻るフォーム
Call asHTMLReturnForm_Webkit()
%>

<div id="global-main">
	<table height="100%" width="100%" align="left">
	<tr valign="center" height="60px">
		<td align="left">
			<table width="100%" align="center">
			<%If agstrShiireName <> "" Then%>
			<tr>
				<td colspan="3" align="center">
					<%= Left(agstrShiireName, Len(agstrShiireName)-1)%>
				</td>
			</tr>
			<%End If%>
			<tr>
				<td width="49%" align="right">
					<%If agstrBackShiireTbl(1,0) = "無し" Then%>
					<input type="button" value="<% = agstrBackShiireTbl(1,0) %>" style="height:35px; width:300px;" disabled>
					<%Else%>
					<input type="button" value="<% = agstrBackShiireTbl(1,0) %>" style="height:35px; width:300px;" onclick="PushButton('<%= agstrBackShiireTbl(0,0)%>');">
					<%End If%>
				</td>
				<td width="2%">
				</td>
				<td width="49%" align="left">
					<%If agstrNextShiireTbl(1,0) = "無し" Then%>
					<input type="button" value="<% = agstrNextShiireTbl(1,0) %>" style="height:35px; width:300px;" disabled>
					<%Else%>
					<input type="button" value="<% = agstrNextShiireTbl(1,0) %>" style="height:35px; width:300px;" onclick="PushButton('<%= agstrNextShiireTbl(0,0)%>');">
					<%End If%>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr valign="center" height="*">
		<td align="center">
			<font color="red"><strong>検索データはありませんでした</strong></font>
		</td>
	</tr>
	</table>
</div>

<form action="meisai_shiire.asp" method="post" name="frmKoushin" target="_self">
	<input type="hidden" name="hidPhase"         value="9">
	<%Call asHTMLPostValues_Webkit()%>
</form>
</body>
</html>
<%
End sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/22 Ver 001 版数を001とする  by 志藤
'*			  : Rev 11.10.4 複数部門入力対応(仕入先発注) by 田坂
'*			  : Rev 11.11.14 複数部門入力対応(仕入先発注) 発注量追加 by 田坂
'*          　: Rev 13.2.25 適正在庫自動発注対応 by tamura
'************************************************************************
	Dim xButtonNext
	Dim xButtonBack
	Dim xIdx
	
	'改ページボタン表示判別
	Select Case agstrHyojiResult
		Case BUTTON_NONE	'ボタン無し
			xButtonBack="&nbsp;"
			xButtonNext="&nbsp;"
		Case BUTTON_NEXT	'次へボタン
			xButtonBack="&nbsp;"
			xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);'>"
		Case BUTTON_BACK	'前へボタン
			xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);'>"
			xButtonNext="&nbsp;"
		Case BUTTON_BOTH	'両ボタン
			xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);'>"
			xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);'>"
	End Select
%>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
var xHtml='';

	parent.fraTitle.idDay.innerText="<%=left(agstrToday,4) & "年" & mid(agstrToday,6,2) & "月" & right(agstrToday,2) & "日 (" & WeekDayName(WeekDay(agstrToday),true) & ")"%>";
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidDispPhase=<% = Request("hidDispPhase") %>&hidAutokbn=<%=agintAutokbn%>";
	parent.fraKensaku.document.frmKensaku.hidPhase.value = "0";
	xHtml = "<TABLE WIDTH=150px ALIGN=center BORDER=1 CELLSPACING=0 CELLPADDING=1 bordercolor=<% = ORDER_TABLE_BORDERCOLOR %> "
	xHtml = xHtml + "bordercolordark=<% = ORDER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>"
	xHtml = xHtml + "<tr><td bgcolor=<% = ORDER_TABLE_TITLE %> height=30px align=center><strong><font color=#ff9933>"
	<%if agstrTitleHyojiFlg = true then
		if cstr(agstrZensyuRiyou) = "1" then%>
			xHtml = xHtml + "前週実績分表示</font></strong></tr></td></table>"
		<%else%>
			xHtml = xHtml + "自動計算分表示</font></strong></tr></td></table>"
		<%end if
	else%>
		xHtml = ""
	<%end if%>
	parent.fraTitle.HacchuHyoji.innerHTML = xHtml;
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidDispPhase=<% = Request("hidDispPhase") %>&hidAutokbn=<%=agintAutokbn%>";
	parent.fraKensaku.document.frmKensaku.hidPhase.value = "0";
}
//データ修正済みフラグON
function KakuninOn()
{
	parent.fraTitle.KakuninFlg = true;
}
//指定ページへ移動
function MovePage(xNum)
{
	ajDisable(true);
	frmKoushin.hidPageHoukou.value=1;
	frmKoushin.hidPhase.value=2;
	frmKoushin.hidRecNum.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmKoushin.action="meisai_shiire.asp";
	frmKoushin.submit();
}
//カーソルを一番右へ(未使用)
function MoveCursor(xObj)
{
	var TxtRange;
		TxtRange = xObj.createTextRange();
		TxtRange.move("character",xObj.value.length);
		TxtRange.select();
}
function PushButton()
{
	frmKoushin.hidPhase.value=3;
	frmKoushin.selShiiresaki.value=parent.fraKensaku.frmKensaku.selShiiresaki.value;
	frmKoushin.selHBunrui.value=parent.fraKensaku.frmKensaku.selHBunrui.value;
	frmKoushin.action=frmKoushin.frmName.value;
	frmKoushin.submit();
}
//次(前)ページへ移動
function NextPage(xNum)
{
	ajDisable(true);
	if (ChkKoushin()){
		frmKoushin.hidPageHoukou.value=xNum;
		frmKoushin.action=frmKoushin.frmName.value;
		frmKoushin.hidPhase.value=2;frmKoushin.submit();
	}else{
	ajDisable(false);}
}
//ボタンdisabled処理
function ajDisable(bMode)
{
<%	Select Case agstrHyojiResult %>
<%		Case BUTTON_NEXT %>
			document.frmKoushin.btnNext.disabled = bMode;
<%		Case BUTTON_BACK %>
			document.frmKoushin.btnBack.disabled = bMode;
<%		Case BUTTON_BOTH %>
			document.frmKoushin.btnNext.disabled = bMode;
			document.frmKoushin.btnBack.disabled = bMode;
<%	End Select %>

	document.frmKoushin.selPage.disabled = bMode;
	parent.fraCommand.imgKensaku.disabled = bMode;
	parent.fraCommand.imgHacchuzumiKensaku.disabled = bMode;
	parent.fraCommand.imgKoushin.disabled = bMode;
	if(bMode == true) {
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
		parent.fraCommand.imgHacchuzumiKensaku.src="../images/hacchuzumi_disable.gif";
		parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	} else {
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
		parent.fraCommand.imgHacchuzumiKensaku.src="../images/hacchuzumi.gif";
		parent.fraCommand.imgKoushin.src="../images/koushin.gif";
	}
}
//-->
</script>
</head>

<%If afIsZenBumon() Then%>
<body OnLoad="CommandRedrawKoushinOK();SetHacchuryo_Sum();setWkTime();idStatus.innerText=''">
<%Else%>
<body OnLoad="CommandRedrawKoushinOK();document.frmKoushin.txtHacchuryo0.focus();setWkTime();idStatus.innerText=''">
<%End If%>
<form action="javascript:void(0);" method="post" name="frmKoushin" target="fraMeisai">
	<div id="Layer_Top" style="position:absolute; width:100%; height:25px; z-index:2;top: 0px;left:0px;">
		<table WIDTH="99%" height="28px" ALIGN="left" BORDER="0" CELLSPACING="0" CELLPADDING="0" background="../../common/images/gh.gif">
		<tr height="100%" valign="bottom">
			<td NOWRAP align="center" width="310px">
				<!--データ更新フォーム-->
				<table align="center" border="0" cellPadding="0" cellSpacing="1" width="100%">
				<tr>
					<td width="155px" align="right">
						<%If agstrBackShiireTbl(1,0)="無し" then%>
						<input type="button" value="<% = agstrBackShiireTbl(1,0) %>" disabled style="HEIGHT: 23px; WIDTH: 150px">
						<%Else%>
						<input type="button" value="<% = agstrBackShiireTbl(1,0) %>" style="HEIGHT: 23px; WIDTH: 150px" onclick="if (ChkKoushin()){parent.fraKensaku.ChangeJoken('<% = agstrHBunruiCd %>','<% = agstrBackShiireTbl(0,0) %>');PushButton();}">
						<%End If%>
					</td>
					<td width="155px" align="left">
						<%if agstrNextShiireTbl(1,0)="無し" then%>
						<input type="button" value="<% = agstrNextShiireTbl(1,0) %>" disabled style="HEIGHT: 23px; WIDTH: 150px">
						<%else%>
						<input type="button" value="<% = agstrNextShiireTbl(1,0) %>" style="HEIGHT: 23px; WIDTH: 150px" onclick="if (ChkKoushin()){parent.fraKensaku.ChangeJoken('<% = agstrHBunruiCd %>','<% = agstrNextShiireTbl(0,0) %>');PushButton();}">
						<%end if%>
						<input type="hidden" name="hidPageHoukou" value="0">
					</td>
				</tr>
				</table>
			</td>
			<!-- ボタン表示(ボタン全使用可) -->
			<td width="100px" align="right">
				<%=xButtonBack%>
			</td>
			<td NOWRAP align="center" width="300px">
				<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px">
				<tr>
					<td NOWRAP bgcolor="<% = ORDER_TABLE_TITLE %>" height="21px" align="center">
						<font color="white">件数：</font>
						<font color="white"><strong><% = aglngRecCnt %></strong></font>
						<font color="white">件（</font>
						<select name="selPage" style="width:45px;" onchange="ajDisable(true);if(ChkKoushin()){frmKoushin.hidSelPage.value=this.value;MovePage(frmKoushin.selPage.value);}else{frmKoushin.selPage.value=frmKoushin.hidSelPage.value;ajDisable(false);}">
							<%For xIdx = 1 To (CLng(aglngRecCnt)+CLng(agintHyojiKensu)-1)\CLng(agintHyojiKensu)%>
							<option value="<%=xIdx%>" <%If xIdx = CLng(aglngRecNum)/CLng(agintHyojiKensu)+1 Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%>
						</select>
						<input type="hidden" name="hidSelPage" value=<%=aglngSelPage%>>
						<font color="white"> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
						</font>
					</td>
				</tr>
				</table>
			</td>
			<td align="left">
				<%=xButtonNext%>
			</td>
			<td>
				&nbsp;
			</td>
			<%if cstr(agintAutokbn)<>"0" then%>
			<td align="right" nowrap>
				<b>
					<font color="red">
						棚卸日：
							<%if agstrTanaoroshiDay<>"" then%>
								<%=agstrTanaoroshiDay%>
							<%else%>
								なし
							<%end if%>
					</font>
				</b>
			</td>
			<%end if%>
		</tr>
		</table>
	</div>
	
	<%
	'共通の明細HTML出力
	Call asHTMLMeisai_PC()
	%>
	
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asMakeHTML_iPhone()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_iPhone() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成(iPhone向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xButtonNext
	Dim xButtonBack
	Dim xIdx
	
	'改ページボタン表示判別
	Select Case agstrHyojiResult
		Case BUTTON_NONE	'ボタン無し
			xButtonBack="&nbsp;"
			xButtonNext="&nbsp;"
		Case BUTTON_NEXT	'次へボタン
			xButtonBack="&nbsp;"
			xButtonNext="<input type='button' class='btnPageChange btnPageChangeColor' value='次のデータ' name='btnNext' onclick='NextPage(1);'>"
		Case BUTTON_BACK	'前へボタン
			xButtonBack="<input type='button' class='btnPageChange btnPageChangeColor' value='前のデータ' name='btnBack' onclick='NextPage(2);'>"
			xButtonNext="&nbsp;"
		Case BUTTON_BOTH	'両ボタン
			xButtonBack="<input type='button' class='btnPageChange btnPageChangeColor' value='前のデータ' name='btnBack' onclick='NextPage(2);'>"
			xButtonNext="<input type='button' class='btnPageChange btnPageChangeColor' value='次のデータ' name='btnNext' onclick='NextPage(1);'>"
	End Select
%>
<html>
<head>
<%
' ヘッダ出力
Call asHTMLHeaderMeisai_Webkit(CInt(agDispPhase))
' スクリプト読込み
Call asJavascriptMeisai_Webkit()
' スクリプト読込み - 丸め処理
Call csRoundNumber
%>
<script Language="JavaScript">
<!--
function PushButton(xShiireCode)
{
	if (ChkKoushin() == true) {
		document.frmKoushin.selShiiresaki.value = xShiireCode;
		document.frmKoushin.hidPhase.value = "9";
		document.frmKoushin.hidSearchPhase.value = "1";
		document.frmKoushin.action = frmKoushin.frmName.value;
		document.frmKoushin.submit();
	}
}
//-->
</script>
</head>
<body>

	<%' ヘッダ部%>
	<div id="header">
		<!--#INCLUDE FILE="arrowbtn/arrowbtn_meisai_iphone.asp"-->
	</div>

	<%
	'戻るフォームの作成
	Call asHTMLReturnForm_Webkit()
	%>

	<%' 明細部%>
	<div id="wrapper">
	    <div id="scroller">
			<table width="100%" align="left">
			<tr valign="center" height="60px">
				<td align="left">
					<table width="100%">
					<%If agstrShiireName <> "" Then%>
					<tr>
						<td colspan="3" align="center">
							<%= Left(agstrShiireName, Len(agstrShiireName)-1)%>
						</td>
					</tr>
					<%End If%>
					<tr>
						<td style="width:49%">
							<%If agstrBackShiireTbl(1,0) = "無し" Then%>
							<input type="button" value="<% = agstrBackShiireTbl(1,0) %>" style="font-size:8pt; height:35px; width:100%;" disabled>
							<%Else%>
							<input type="button" value="<% = agstrBackShiireTbl(1,0) %>" style="font-size:8pt; height:35px; width:100%;" onclick="PushButton('<%= agstrBackShiireTbl(0,0)%>');">
							<%End If%>
						</td>
						<td style="width:2%">
						</td>
						<td style="width:49%">
							<%If agstrNextShiireTbl(1,0) = "無し" Then%>
							<input type="button" value="<% = agstrNextShiireTbl(1,0) %>" style="font-size:8pt; height:35px; width:100%;" disabled>
							<%Else%>
							<input type="button" value="<% = agstrNextShiireTbl(1,0) %>" style="font-size:8pt; height:35px; width:100%;" onclick="PushButton('<%= agstrNextShiireTbl(0,0)%>');">
							<%End If%>
						</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
			<form action="javascript:void(0);" method="post" name="frmKoushin" target="_self">
				<input type="hidden" name="hidPageHoukou" value="0">
				<input type="hidden" name="hidSelPage"    value=<%= aglngSelPage%>>
				<input type="hidden" name="chkBtnDisp"    value=<%= Request("chkBtnDisp")%>>
				<%Call asHTMLMeisai_iPhone()%>
			</form>
	    </div>
	</div>
		
	<%'フッタ部%>
	<div id="footer">
	    <table height="100%" width="100%">
	    <tr>
	        <td width="5px">
	        </td>
	        <td width="100px" align="left">
	            <%=xButtonBack%>
	        </td>
	        <td width="*" align="center">
	            <font size="4pt" color="white"><%=aglngSelPage%> / <%= (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)%></font>
	        </td>
	        <td width="100px" align="right">
	            <%=xButtonNext%>
	        </td>
	        <td width="5px">
	        </td>
	    </tr>
	    </table>
	</div>
</body>
</html>
<%
End Sub
%>

<%
Sub asMakeHTML_iPad()
'************************************************************************
'*  関数名　　: Sub asMakeHTML_iPad() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成(iPad向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xButtonNext
	Dim xButtonBack
	Dim xIdx
	
	'改ページボタン表示判別
	Select Case agstrHyojiResult
		Case BUTTON_NONE	'ボタン無し
			xButtonBack="&nbsp;"
			xButtonNext="&nbsp;"
		Case BUTTON_NEXT	'次へボタン
			xButtonBack="&nbsp;"
			xButtonNext="<input type='button' class='btnPageChange btnPageChangeColor' value='次のデータ' name='btnNext' onclick='NextPage(1);'>"
		Case BUTTON_BACK	'前へボタン
			xButtonBack="<input type='button' class='btnPageChange btnPageChangeColor' value='前のデータ' name='btnBack' onclick='NextPage(2);'>"
			xButtonNext="&nbsp;"
		Case BUTTON_BOTH	'両ボタン
			xButtonBack="<input type='button' class='btnPageChange btnPageChangeColor' value='前のデータ' name='btnBack' onclick='NextPage(2);'>"
			xButtonNext="<input type='button' class='btnPageChange btnPageChangeColor' value='次のデータ' name='btnNext' onclick='NextPage(1);'>"
	End Select
%>
<html>
<head>
<%
' ヘッダ出力
Call asHTMLHeaderMeisai_Webkit(CInt(agDispPhase))
' スクリプト読込み
Call asJavascriptMeisai_Webkit
' スクリプト読込み - 丸め処理
Call csRoundNumber
%>
<script Language="JavaScript">
<!--
function PushButton(xShiireCode)
{
	if (ChkKoushin() == true) {
		document.frmKoushin.selShiiresaki.value = xShiireCode;
		document.frmKoushin.hidPhase.value = "9";
		document.frmKoushin.hidSearchPhase.value = "1";
		document.frmKoushin.action = frmKoushin.frmName.value;
		document.frmKoushin.submit();
	}
}
//-->
</script>
</head>
<body>

	<%'ヘッダ部%>
	<div id="header">
		<!--#INCLUDE FILE="arrowbtn/arrowbtn_meisai_ipad.asp"-->
	</div>

	<%
	'戻るフォームの作成
	Call asHTMLReturnForm_Webkit()
	%>

	<%'明細部%>
	<div id="wrapper">
	    <div id="scroller">
			<table width="100%" align="left">
			<tr valign="center" height="60px">
				<td align="left">
					<table width="100%" align="center">
					<%If agstrShiireName <> "" Then%>
					<tr>
						<td colspan="3" align="center">
							<%= Left(agstrShiireName, Len(agstrShiireName)-1)%>
						</td>
					</tr>
					<%End If%>
					<tr>
						<td width="49%" align="right">
							<%If agstrBackShiireTbl(1,0) = "無し" Then%>
							<input type="button" value="<% = agstrBackShiireTbl(1,0) %>" style="height:35px; width:300px;" disabled>
							<%Else%>
							<input type="button" value="<% = agstrBackShiireTbl(1,0) %>" style="height:35px; width:300px; background-color:lightgray;" onclick="PushButton('<%= agstrBackShiireTbl(0,0)%>');">
							<%End If%>
						</td>
						<td width="2%">
						</td>
						<td width="49%" align="left">
							<%If agstrNextShiireTbl(1,0) = "無し" Then%>
							<input type="button" value="<% = agstrNextShiireTbl(1,0) %>" style="height:35px; width:300px;" disabled>
							<%Else%>
							<input type="button" value="<% = agstrNextShiireTbl(1,0) %>" style="height:35px; width:300px; background-color:lightgray;" onclick="PushButton('<%= agstrNextShiireTbl(0,0)%>');">
							<%End If%>
						</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
			<form action="javascript:void(0);" method="post" name="frmKoushin" target="_self">
				<input type="hidden" name="hidPageHoukou" value="0">
				<input type="hidden" name="hidSelPage"    value=<%= aglngSelPage%>>
				<input type="hidden" name="chkBtnDisp"    value=<%= Request("chkBtnDisp")%>>
				<%Call asHTMLMeisai_iPad()%>
			</form>
	    </div>
	</div>
		
	<%'フッタ部%>
	<div id="footer">
	    <table height="100%" width="100%">
	    <tr>
	        <td width="15px">
	        </td>
	        <td width="150px" align="left">
	            <%=xButtonBack%>
	        </td>
	        <td width="*" align="center">
	            <font size="4pt" color="white"><%=aglngSelPage%> / <%= (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)%></font>
	        </td>
	        <td width="150px" align="right">
	            <%=xButtonNext%>
	        </td>
	        <td width="15px">
	        </td>
	    </tr>
	    </table>
	</div>
</body>
</html>
<%
End Sub
%>

<%
Sub asHTMLPostValues_Webkit()
'************************************************************************
'*  関数名　　: Sub asHTMLPostValues_Webkit() 
'*  版数　　　: 001
'*  機能概要　: POST値のHTML作成(Webkitブラウザ向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
%>
<input type="hidden" name="hidPageHoukou"    value="0">
<input type="hidden" name="hidRecNum"        value="0<%'= aglngRecNum%>">
<input type="hidden" name="frmName"          value="<%= agstrfrmName%>">
<input type="hidden" name="hidKensu"         value="0">
<input type="hidden" name="hidKigyoCd"       value="<%= aglngKigyoCd %>">
<input type="hidden" name="hidTenpoCd"       value="<%= aglngTenpoCd %>">
<input type="hidden" name="hidBumonCd"       value="<%= aglngBumonCd %>">
<input type="hidden" name="hidKamokuCd"      value="<%= aglngKamokuCd %>">
<input type="hidden" name="hidHacchuDay"     value="<%= agstrHacchuDay %>">
<input type="hidden" name="hidTenpoHonbuFlg" value="<%= Request("hidTenpoHonbuFlg") %>">
<!--
<input type="hidden" name="selHBunrui"       value="<%= agstrHBunruiCd %>">
<input type="hidden" name="selShiiresaki"    value="<%= agstrShiireCd %>">
-->
<input type="hidden" name="selHBunrui"       value="<%= Request("selHBunrui")  %>">
<input type="hidden" name="selShiiresaki"    value="<%= Request("selShiiresaki") %>">
<input type="hidden" name="hidWhereFlg"      value="<%= agstrHaisoKbn %>">
<input type="hidden" name="selDaibunrui"     value="<%= aglngDaibunruiCd %>">
<input type="hidden" name="txtSyokuzaiName"  value="<%= agstrSyokuzaiName %>">
<input type="hidden" name="hidChkTime"       value="<%= agstrChkTime %>">
<input type="hidden" name="hidWkTime"        value="<%= agstrWkTime %>">
<input type="hidden" name="hidHJyokyoWkTime" value="<%= Request("hidHJyokyoWkTime")%>">
<input type="hidden" name="hidZensyuRiyou"   value="<%= agstrZensyuRiyou %>">
<input type="hidden" name="hidMenuHyoji"     value="<%= Request("hidMenuHyoji") %>">
<input type="hidden" name="hidZumiKensaku"   value="<%= Request("hidZumiKensaku") %>">
<input type="hidden" name="selKensu"         value="<%= Request("selKensu")%>">
<input type="hidden" name="hidJkbn"          value="<%= agintAutokbn%>">
<input type="hidden" name="hidIchiranTime"   value="<%= Request("hidIchiranTime")%>">
<input type="hidden" name="hidIchiranWkTime" value="<%= Request("hidIchiranWkTime") %>">
<input type="hidden" name="hidSyokiHyoji"    value="<%= Request("hidSyokiHyoji") %>">
<input type="hidden" name="hidSearchPhase"   value="1">
<input type="hidden" name="hidDispPhase"     value="<%= Request("hidDispPhase")%>">
<input type="hidden" name="hidBaseDay"       value="<%= apstrDispBaseDay%>">
<input type="hidden" name="chkBtnDisp"       value="<%= Request("chkBtnDisp")%>">
<input type="hidden" name="hidSelPage"       value="<%= aglngSelPage%>">
<%
End Sub
%>


<%
Sub asMakeErrorHTML(vErrCd)
'************************************************************************
'*  関数名　　: Sub asMakeErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: vErrCd : エラーコード
'*  備考　　　:
'*  更新履歴　: 2011/04/11 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xMsg
	xMsg = afGetErrorMessage_Common(vErrCd)
	
	'HTML作成
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call asHTMLMeisaiError_iPad(xMsg)
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Call asHTMLMeisaiError_iPhone(xMsg)
		Exit Sub
	End If
	'PC
	Call asHTMLError_PC(vErrCd)

End Sub
%>
