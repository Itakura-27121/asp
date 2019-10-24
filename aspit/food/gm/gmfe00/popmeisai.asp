<%@ Language=VBScript %> <% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : popmeisai.asp
'*  版数            : 001
'*  機能概要        : 検索条件指定画面を表示
'*  備考            :
'*  更新履歴        : 2007/01/10 Rev6.12.27 新規作成 by 安倍
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp" -->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>オーダブック反映詳細</title>
</head>

<script Language="JavaScript">
<!--
	history.forward();
-->
</script>

<%
	Dim aglngScreenPhase				' 処理フェーズ(1:検索実行 2:検索処理終了 9:検索エラー 10:検索処理中)
	Dim agstrSessionId
	Dim agstrSakuseiJikan
	Dim aglngKigyoCd
	Dim aglngKensakuJyouken		' 検索条件(0:業態 1:店舗)
	Dim aglngKeyCd				' KEYCD(業態CD or 店舗CD)
	Dim agstrKeyNm				' KEY名称(業態名称 or 店舗名称)
	Dim aglngHattyuBunruiCd		' 発注分類CD
	Dim agstrHattyuBunruiNm		' 発注分類名称

	Dim aglngSyokuzaiKensu
	Dim aglngHyoujiKensu
	Dim aglngKensakuHoukou
	Dim aglngRcdNum
	Dim aglngMeisaiCnt

	Dim agstrResult
	Dim aglngOrderbookCnt
	Dim agstrOrderbookTbl()

	Dim agChkSentaku			' 表示食材: 選択チェック
	Dim agChkNoSentaku			' 表示食材: 未選択チェック
	Dim agChkShinki				' 表示食材: 新規追加チェック
	Dim agChkNoModify			' 表示食材: 変更無チェック
	Dim agChkDelete				' 表示食材: 削除チェック
	Dim agChkNone				' 表示食材: 未設定チェック
	Dim agChkAll				' 表示食材: 全てチェック

	Call csGetCookie()
	Call asMain

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	' セッションチェック
	If Not cfSessionChk Then Exit Sub

	aglngScreenPhase = Request("hidScreenPhase")
	agstrSessionId = Session.SessionId
	agstrSakuseiJikan = Request("hidSakuseiJikan")
	aglngKigyoCd = Request("hidKigyoCd")
	aglngKensakuJyouken = Request("hidKensakuJyouken")
	aglngKeyCd = Request("hidKeyCd")
	agstrKeyNm = Request("hidKeyNm")
	aglngHattyuBunruiCd = Request("hidHattyuBunruiCd")
	agstrHattyuBunruiNm = Request("hidHattyuBunruiNm")
	aglngSyokuzaiKensu = Request("hidSyokuzaiKensu")
	aglngHyoujiKensu = Request("selPopHyoujiKensu")


	If aglngHyoujiKensu = "" Then
		aglngHyoujiKensu = 15
	End If
	aglngKensakuHoukou = Request("hidKensakuHoukou")
	If aglngKensakuHoukou = "" Then
		aglngKensakuHoukou = 0
	End If
	aglngOrderbookCnt = Request("hidOrderbookCnt")
	aglngRcdNum = Request("hidRcdNum")
	If aglngRcdNum = "" Or IsNull(aglngRcdNum) Then
		aglngRcdNum = 0
	End If
	aglngMeisaiCnt = Request("hidMeisaiCnt")
	If aglngMeisaiCnt = "" Then aglngMeisaiCnt = -1

	agChkSentaku = Request("chkSentaku")
	If agChkSentaku = "" Then agChkSentaku = 0
	agChkNoSentaku = Request("chkNoSentaku")
	If agChkNoSentaku = "" Then agChkNoSentaku = 0
	agChkShinki = Request("chkShinki")
	If agChkShinki = "" Then agChkShinki = 0
	agChkNoModify = Request("chkNoModify")
	If agChkNoModify = "" Then agChkNoModify = 0
	agChkDelete = Request("chkDelete")
	If agChkDelete = "" Then agChkDelete = 0
	agChkNone = Request("chkNone")
	If agChkNone = "" Then agChkNone = 0
	agChkAll = Request("chkAll")
	If agChkAll = "" Then agChkAll = 0

	If Not cfConnectDatabase Then
		Call csOutputLogTxt(Err.Number, Err.Description, "Error", "gmfe00")
		Exit Sub
	End If

	Select Case aglngScreenPhase
		Case 1, 3		' 初期表示時(ポップアップ時)or再検索時
			If afGetSyokuzaiInfo = False Then
				Exit Sub
			End If
			Call asEditHTML()
		Case 2		' 画面遷移時
			' 選択状態の変化があったものを更新
			If afUpdateStatus = False Then
				Exit Sub
			End If

			If afGetSyokuzaiInfo = False Then
				Exit Sub
			End If
			Call asEditHTML()
		Case 4		' OB反映時
			' 現在画面表示中の選択状態の変化があるものを更新
			If afUpdateStatus = False Then
				Exit Sub
			End If

			' 操作監視履歴テーブルに開始を記録
			call cfSrchWriteLog(false, cfSetDatetime())

			objConn.BeginTrans
			' ｵｰﾀﾞﾌﾞｯｸの更新実行
			If afUpdateOrderbook = False Then
				objConn.RollbackTrans
				' 操作監視履歴テーブルに終了を記録
				Call cfSrchWriteEndLog(false, cfSetDatetime())
				Call asErrorHTML(3)
				Exit Sub
			End If

			objConn.CommitTrans
			' 操作監視履歴テーブルに終了を記録
			Call cfSrchWriteEndLog(false, cfSetDatetime())
			Call asErrorHTML(10)
		Case Else
			asErrorHTML(99)
			Exit Sub
	End Select

	Call cfCloseDatabase()
	Exit Sub
End Sub
%>

<%
Function afGetSyokuzaiInfo()
'************************************************************************
'*  関数名      : Function afGetSyokuzaiInfo
'*  版数        : 001
'*  機能概要    : OBに設定されている食材を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2007/01/11 Rev6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xWhere
	Dim xTable
	Dim xColumn
	Dim apTemp
	Dim agStartTime
	afGetSyokuzaiInfo = False

	If CLng(aglngKensakuJyouken) = 0 Then
		xTable = "VM_企業業態食材"
		xColumn = "業態CD"
	Else
		xTable = "VM_企業店舗食材"
		xColumn = "店舗CD"
	End If

	agStartTime = cfSetDatetime()

''	xSql = "select distinct " & xTable & ".企業食材CD, " & xTable & ".企業食材名称, isnull(" & xTable & ".規格, '') as 規格 "
''	xSql = xSql & ", isnull(WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.選択, 0) as 選択, isnull(WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.現選択, 0) as 現選択 "
''	xSql = xSql & ", isnull(WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.優先順位, 9999) as 優先順位, isnull(WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.現優先順位, 9999) as 現優先順位 "
''	xSql = xSql & ", isnull(" & xTable & ".仕入先CD, 0) as 仕入先CD, isnull(M_企業仕入先.仕入先略称, '') as 仕入先名称 "
''	xSql = xSql & ", isnull(WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.反映区分, 0) as 反映区分 "
''	xSql = xSql & " from " & xTable & " left join M_企業仕入先 on "
''	xSql = xSql & xTable & ".企業CD = M_企業仕入先.企業CD and " & xTable & ".仕入先CD = M_企業仕入先.仕入先CD "
''	If CLng(aglngKensakuJyouken) = 0 Then
''		xSql = xSql & " left join M_業態ｵｰﾀﾞﾌﾞｯｸ on "
''		xSql = xSql & xTable & ".企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
''		xSql = xSql & " and VM_企業業態食材.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
''		xSql = xSql & " and VM_企業業態食材.企業食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
''		xSql = xSql & " left join ( "
''		xSql = xSql & " select M_店舗.業態CD, M_ｵｰﾀﾞﾌﾞｯｸ.* from M_ｵｰﾀﾞﾌﾞｯｸ "
''		xSql = xSql & " left join M_店舗 on "
''		xSql = xSql & " M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD and M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_店舗.店舗CD "
''		xSql = xSql & " where M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & aglngKigyoCd & ") as M_ｵｰﾀﾞﾌﾞｯｸ on "
''		xSql = xSql & " VM_企業業態食材.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD and VM_企業業態食材.業態CD = M_ｵｰﾀﾞﾌﾞｯｸ.業態CD "
''		xSql = xSql & " and VM_企業業態食材.企業食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
''	Else
''		xSql = xSql & " left join ( "
''		xSql = xSql & " select M_店舗.店舗CD, M_業態ｵｰﾀﾞﾌﾞｯｸ.* from M_業態ｵｰﾀﾞﾌﾞｯｸ "
''		xSql = xSql & " left join M_店舗 on "
''		xSql = xSql & " M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD and M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_店舗.業態CD "
''		xSql = xSql & " where M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & aglngKigyoCd & ") as M_業態ｵｰﾀﾞﾌﾞｯｸ on "
''		xSql = xSql & " VM_企業店舗食材.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD and VM_企業店舗食材.店舗CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
''		xSql = xSql & " and VM_企業店舗食材.企業食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
''		xSql = xSql & " left join M_ｵｰﾀﾞﾌﾞｯｸ on "
''		xSql = xSql & " VM_企業店舗食材.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD and VM_企業店舗食材.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
''		xSql = xSql & " and VM_企業店舗食材.企業食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
''	End If
''	xSql = xSql & " left join (select * from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 "
''	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
''	xSql = xSql & " and KEY区分 = " & aglngKensakuJyouken & " and KEYCD = " & aglngKeyCd & " and 発注分類CD = " & aglngHattyuBunruiCd
''	xSql = xSql & ") as WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 on "
''	xSql = xSql & xTable & ".企業食材CD = WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.企業食材CD "
''	xSql = xSql & " where " & xTable & ".企業CD = " & aglngKigyoCd & " and " & xTable & "." & xColumn & " = " & aglngKeyCd
	xSql = " select distinct " & xTable & ".企業食材CD , " & xTable & ".企業食材名称 "
	xSql = xSql & ", isnull(case when " & xTable & ".新仕入先開始日 > '" & Left(agStartTime, 10) & "' then "
	xSql = xSql & " " & xTable & ".規格 else " & xTable & ".新規格 end, '') as 規格 "
	xSql = xSql & ", isnull(WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.選択, 0) as 選択, isnull(WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.現選択, 0) as 現選択 "
	xSql = xSql & ", isnull(WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.優先順位, 9999) as 優先順位, isnull(WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.現優先順位, 9999) as 現優先順位 "
	xSql = xSql & ", isnull(case when " & xTable & ".配送部門CD <> 0 then " & xTable & ".配送部門CD "
	xSql = xSql & " else case when " & xTable & ".新仕入先開始日 > '" & Left(agStartTime, 10) & "' then "
	xSql = xSql & " " & xTable & ".仕入先CD else " & xTable & ".新仕入先CD end end, 0) as 仕入先CD "
	xSql = xSql & ", isnull(case when " & xTable & ".配送部門CD <> 0 then "
	xSql = xSql & " '(配送)' + WK_配送部門.店舗名称 else M_企業仕入先.仕入先略称 end, '') as 仕入先名 "
	xSql = xSql & ", isnull(WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.反映区分, 0) as 反映区分 "
	xSql = xSql & " from " & xTable & " left join ( "
	xSql = xSql & " select * from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
	xSql = xSql & " and KEY区分 = " & aglngKensakuJyouken & " and KEYCD = " & aglngKeyCd & " and 発注分類CD = " & aglngHattyuBunruiCd & ") as WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 on "
	xSql = xSql & " " & xTable & ".企業CD = WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.企業CD and " & xTable & "." & xColumn & " = WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.KEYCD "
	xSql = xSql & " and " & xTable & ".企業食材CD = WM_ｵｰﾀﾞﾌﾞｯｸ作成支援.企業食材CD "
	xSql = xSql & " inner join M_企業仕入先 on "
	xSql = xSql & " " & xTable & ".企業CD = M_企業仕入先.企業CD "
	xSql = xSql & " and (case when " & xTable & ".新仕入先開始日 > '" & Left(agStartTime, 10) & "' then "
	xSql = xSql & " " & xTable & ".仕入先CD else " & xTable & ".新仕入先CD end) = M_企業仕入先.仕入先CD "
	xSql = xSql & " left join (select * from M_店舗 where 企業CD = " & aglngKigyoCd & " and 店舗区分 = 2) as WK_配送部門 on "
	xSql = xSql & " " & xTable & ".企業CD = WK_配送部門.企業CD and " & xTable & ".配送部門CD = WK_配送部門.店舗CD "
	If CLng(aglngKensakuJyouken) = 0 Then
		' 業態の場合
		xSql = xSql & " left join (select * from M_業態ｵｰﾀﾞﾌﾞｯｸ where 企業CD = " & aglngKigyoCd
		xSql = xSql & " and 業態CD = " & aglngKeyCd & " and 発注分類CD = " & aglngHattyuBunruiCd & ") as M_業態ｵｰﾀﾞﾌﾞｯｸ on "
		xSql = xSql & " " & xTable & ".企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD and " & xTable & ".業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
		xSql = xSql & " and " & xTable & ".企業食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
		xSql = xSql & " left join (select M_店舗.業態CD, M_ｵｰﾀﾞﾌﾞｯｸ.* from M_ｵｰﾀﾞﾌﾞｯｸ left join M_店舗 on "
		xSql = xSql & " M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD and M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_店舗.店舗CD "
		xSql = xSql & " where M_ｵｰﾀﾞﾌﾞｯｸ.企業CD =  " & aglngKigyoCd & " and M_店舗.業態CD = " & aglngKeyCd
		xSql = xSql & " and M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aglngHattyuBunruiCd & ") as M_ｵｰﾀﾞﾌﾞｯｸ on "
		xSql = xSql & " " & xTable & ".企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD and " & xTable & ".業態CD = M_ｵｰﾀﾞﾌﾞｯｸ.業態CD "
		xSql = xSql & " and " & xTable & ".企業食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
	Else
		' 店舗の場合
		xSql = xSql & " left join (select M_店舗.店舗CD, M_業態ｵｰﾀﾞﾌﾞｯｸ.* from M_業態ｵｰﾀﾞﾌﾞｯｸ "
		xSql = xSql & " left join M_店舗 on "
		xSql = xSql & " M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD and M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_店舗.業態CD "
		xSql = xSql & " where M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & aglngKigyoCd
		xSql = xSql & " and M_店舗.店舗CD = " & aglngKeyCd & " and M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aglngHattyuBunruiCd
		xSql = xSql & ") as M_業態ｵｰﾀﾞﾌﾞｯｸ on "
		xSql = xSql & " " & xTable & ".企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD and " & xTable & ".店舗CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
		xSql = xSql & " and " & xTable & ".企業食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
		xSql = xSql & " left join (select * from M_ｵｰﾀﾞﾌﾞｯｸ where 企業CD = " & aglngKigyoCd
		xSql = xSql & " and 店舗CD = " & aglngKeyCd & " and M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aglngHattyuBunruiCd & ") as M_ｵｰﾀﾞﾌﾞｯｸ on "
		xSql = xSql & " " & xTable & ".企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD and " & xTable & ".店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
		xSql = xSql & " and " & xTable & ".企業食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
	End If
	xSql = xSql & " where " & xTable & ".企業CD = " & aglngKigyoCd & " and " & xTable & "." & xColumn & " = " & aglngKeyCd

	If CStr(aglngScreenPhase) = "2" or CStr(aglngScreenPhase) = "3" Then
		' 仕入先
		If CStr(Request("selShiiresaki")) <> "" Then
			apTemp = Split(Request("selShiiresaki"), ",")
			If CStr(CLng(apTemp(0))) <> "0" Then
				xSql = xSql & " and " & xTable & ".仕入先CD in (" & Request("selShiiresaki") & ") "
			End If
		End If
		' 食材大分類
		If CStr(Request("selDaibunrui")) <> "" Then
			apTemp = Split(Request("selDaibunrui"), ",")
			If CStr(CLng(apTemp(0))) <> "0" Then
				xSql = xSql & " and " & xTable & ".大分類CD in (" & Request("selDaibunrui") & ") "
			End If
		End If
		' 食材中分類
		If CStr(Request("selTyubunrui")) <> "" Then
			apTemp = Split(Request("selTyubunrui"), ",")
			If CStr(CLng(apTemp(0))) <> "0" Then
				xSql = xSql & " and " & xTable & ".中分類CD in (" & Request("selTyubunrui") & ") "
			End If
		End If
		' 食材CDFrom
		If CStr(Request("txtSyokuzaiCdFrom")) <> "" Then
			xSql = xSql & " and " & xTable & ".企業食材CD >= '" & Request("txtSyokuzaiCdFrom") & "' "
		End If
		' 食材CDTo
		If CStr(Request("txtSyokuzaiCdTo")) <> "" Then
			xSql = xSql & " and " & xTable & ".企業食材CD <= '" & Request("txtSyokuzaiCdTo") & "' "
		End If
		' 食材名称
		If CStr(Request("txtSyokuzaiNm")) <> "" Then
			xSql = xSql & " and " & xTable & ".企業食材名称 like '%" & Request("txtSyokuzaiNm") & "%' "
		End If
	End If
	
	xWhere = ""
	If agChkAll = 1 Then
		' 全てが選択されている場合は全食材
	Else
		' 選択が選択されている場合
		If agChkSentaku = 1 Then
			xWhere = xWhere & " (選択 = 1) "
		End If
		' 未選択が選択されている場合
		If agChkNoSentaku = 1 Then
			If xWhere <> "" Then xWhere = xWhere & " or "
			xWhere = xWhere & " (選択 = 0 and 現選択 = 0) "
		End If
		' 新規追加が選択されている場合
		If agChkShinki = 1 Then
			If xWhere <> "" Then xWhere = xWhere & " or "
			xWhere = xWhere & " (選択 = 1 and 現選択 = 0) "
		End If
		' 変更無が選択されている場合
		If agChkNoModify = 1 Then
			If xWhere <> "" Then xWhere = xWhere & " or "
			xWhere = xWhere & " (選択 = 1 and 現選択 = 1) "
		End If
		' 削除が選択されている場合
		If agChkDelete = 1 Then
			If xWhere <> "" Then xWhere = xWhere & " or "
			xWhere = xWhere & " (選択 = 0 and 現選択 = 1) "
		End If
		' 未設定が選択されている場合
		If agChkNone = 1 Then
			If xWhere <> "" Then xWhere = xWhere & " or "
			xWhere = xWhere & " ((M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD is null and M_ｵｰﾀﾞﾌﾞｯｸ.食材CD is null) and 選択 = 0) "
		End If
	End If

	If xWhere <> "" Then
		xSql = xSql & " and (" & xWhere & ") "
	End If
	xSql = xSql & " order by 優先順位,  " & xTable & ".企業食材CD "

	agstrResult = cfMkSearchTbl(xSql, CInt(aglngKensakuHoukou), CInt(aglngHyoujiKensu), aglngRcdNum, aglngOrderbookCnt, agstrOrderbookTbl, false)
	Select Case CLng(agstrResult)
		Case SQL_DATA_NONE
			Call asErrorHTML(2)
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
		Case Else
			' 検索結果からWM_ｵｰﾀﾞﾌﾞｯｸ作成支援テーブルへの反映を実行
			If afUpdateWkOrderbook = False Then
				Exit Function
			End If
	End Select

	afGetSyokuzaiInfo = True
	Exit Function
End Function
%>
<%
Function afUpdateStatus()
'************************************************************************
'*  関数名      : Function afUpdateStatus
'*  版数        : 001
'*  機能概要    : 選択、優先順位の変更を反映
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2007/01/12 Rev6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xSentaku
	Dim xYuusen

	afUpdateStatus = False

	For xIdx = 0 To aglngMeisaiCnt
		' チェックボックスの状態から選択に設定する値を決定
		If Trim(CStr(Request("chkPopSentaku" & xIdx))) = "on" Then
			xSentaku = "1"
		Else
			xSentaku = "0"
		End If
		' 優先順位の値を設定
		If Trim(CStr(Request("txtYuusen" & xIdx))) = "" Then
			xYuusen = "9999"
		Else
			xYuusen = Request("txtYuusen" & xIdx)
		End If

		xSql = " update WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 set "
		xSql = xSql & " 選択 = " & xSentaku
		xSql = xSql & ", 優先順位 = " & xYuusen
		xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
		xSql = xSql & " and KEY区分 = " & aglngKensakuJyouken & " and KEYCD = " & aglngKeyCd
		xSql = xSql & " and 発注分類CD = " & aglngHattyuBunruiCd
		xSql = xSql & " and 企業食材CD = '" & Request("hidSyokuzaiCd" & xIdx) & "' "
		xSql = xSql & " and 仕入先CD = " & Request("hidShiiresakiCd" & xIdx)

		objConn.Execute xSql
		If Err <> 0 Then
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Exit Function
		End If
	Next 

	afUpdateStatus = True
	Exit Function
End Function
%>
<%
Function afUpdateWkOrderbook()
'************************************************************************
'*  関数名      : Function afUpdateWkOrderbook
'*  版数        : 001
'*  機能概要    : ｵｰﾀﾞﾌﾞｯｸに食材を反映
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2007/01/12 Rev6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xTemp()
	Dim xTempCnt

	afUpdateWkOrderbook = False

	For xIdx = 0 To UBound(agstrOrderbookTbl, 2)
		' まだワークに登録されていないかを調べる
		xSql = "select * from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 "
		xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
		xSql = xSql & " and KEY区分 = " & aglngKensakuJyouken & " and KEYCD = " & aglngKeyCd & " and 発注分類CD = " & aglngHattyuBunruiCd
		xSql = xSql & " and 企業食材CD = '" & agstrOrderbookTbl(0, xIdx) & "' "
		xSql = xSql & " and 仕入先CD = " & agstrOrderbookTbl(7, xIdx) 

		Select Case cfMkArraySearchData(xSql, xTempCnt, xTemp, false)
			Case SQL_DATA_NONE
				' 未登録であるのでWM_ｵｰﾀﾞﾌﾞｯｸ作成支援に追加
				xSql = "insert into WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 (SESSIONID, 作成日時, 企業CD "
				xSql = xSql & ", KEY区分, KEYCD, KEY名称, 発注分類CD, 発注分類名称 "
				xSql = xSql & ", 企業食材CD, 企業食材名称, 規格 "
				xSql = xSql & ", 仕入先CD, 仕入先名称 "
				xSql = xSql & ", 選択, 現選択, 優先順位, 現優先順位, 反映区分 "
				xSql = xSql & ") values ( "
				xSql = xSql & "'" & agstrSessionId & "', '" & agstrSakuseiJikan & "', " & aglngKigyoCd
				xSql = xSql & ", " & aglngKensakuJyouken & ", " & aglngKeyCd & ", '" & agstrKeyNm & "' "
				xSql = xSql & ", " & aglngHattyuBunruiCd & ", '" & agstrHattyuBunruiNm & "' "
				xSql = xSql & ", '" & agstrOrderbookTbl(0, xIdx) & "', '" & agstrOrderbookTbl(1, xIdx) & "', '" & agstrOrderbookTbl(2, xIdx) & "' "
				xSql = xSql & ", " & agstrOrderbookTbl(7, xIdx) & ", '" & agstrOrderbookTbl(8, xIdx) & "' "
				xSql = xSql & ", " & agstrOrderbookTbl(3, xIdx) & ", " & agstrOrderbookTbl(4, xIdx)
				xSql = xSql & ", " & agstrOrderbookTbl(5, xIdx) & ", " & agstrOrderbookTbl(6, xIdx) & ", " & agstrOrderbookTbl(9, xIdx)
				xSql = xSql & ") "

				objConn.Execute xSql
				If Err <> 0 Then
					Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
					Call asErrorHTML(1)
					Exit Function
				End If
			Case SQL_SUCCESS
				' 既に登録されているので無視
			Case Else
				Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
				Call asErrorHTML(99)
				Exit Function
		End Select
	Next

	afUpdateWkOrderbook = True
	Exit Function
End Function
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML
'*  版数        : 001
'*  機能概要    : 表示画面HTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/01/10 Rev6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xBtnHTML(1)
	Dim xIdx
	Dim xBGColor
	Dim xSentaku
	Dim xChecked
	Dim xYuusen
	Dim xShiiresaki

	xBtnHTML(0) = "<input type='button' name='btnPrev' value='前のデータへ' onclick='afMovePage(2);'>"
	xBtnHTML(1) = "<input type='button' name='btnNext' value='次のデータへ' onclick='afMovePage(1);'>"
	Select Case agstrResult
		Case BUTTON_NEXT	' 先頭ページ
			xBtnHTML(0) = "&nbsp;"
		Case BUTTON_BACK	' 最終ページ
			xBtnHTML(1) = "&nbsp;"
		Case BUTTON_BOTH
		Case Else
			xBtnHTML(0) = "&nbsp;"
			xBtnHTML(1) = "&nbsp;"
	End Select

%>
<script language="JavaScript">
<!--//
function afMovePage(apVal) {
	frmPopMeisai.hidKensakuHoukou.value=apVal;
	frmPopMeisai.submit();
	return true;
}
function afSelPage(apValue){
//alert(<%=aglngRcdNum%> + ' : ' + apValue + ' : ' + <%=aglngRcdNum%> * (apValue - 2));
	frmPopMeisai.hidKensakuHoukou.value=1;
	frmPopMeisai.hidRcdNum.value = <%=aglngHyoujiKensu%> * (apValue - 2);
	frmPopMeisai.submit();
	return true;
}
function afUpdateWk() {
	frmPopMeisai.hidScreenPhase.value = 4;
	frmPopMeisai.submit();
	return true;
}
// 優先順位の入力値チェック
function afCheckYuusen(apObj) {
	if(csFuncIsNumeric(apObj) == false){return false;};
}
// ボタン制御
function asDisable(apMode) {
	if(apMode == true) {
		parent.fraPopCommand.document.imgPopReflectOB.src = "./images/obhanei_disable.gif"
		parent.fraPopCommand.document.imgPopReflectOB.disabled = true;
	} else {
		parent.fraPopCommand.document.imgPopReflectOB.src = "./images/obhanei.gif"
		parent.fraPopCommand.document.imgPopReflectOB.disabled = false;
	}
}
//-->
<%
	Call csFuncIsNumeric()
%>
</script>
	<body onload="asDisable(false);">
		<form name="frmPopMeisai" method="post" action="popmeisai.asp" target="fraPopMeisai">
		<table width="700px" align="center" border="0" cellspacing="1" cellpadding="1"
				bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
				bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
				bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
				<td width="100px" align="center"><%= xBtnHTML(0) %></td>
				<td>
					<table width="300px" align="center" border="1" cellspacing="1" cellpadding="1"
						bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
						bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
						bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
						<td width="300px" align="center" bgcolor="<%= MASTER_TABLE_TITLE %>">
							<font color="white">件数：</font>
							<font color="white"><strong><%= aglngOrderbookCnt %></strong></font>
							<font color="white">件 (
								<select name="selPage" style="width:50px; text-align:right;" onchange="afSelPage(this.value);">
<%	For xIdx = 1 To (aglngOrderbookCnt + CInt(aglngHyoujiKensu) - 1) \ CInt(aglngHyoujiKensu) %>
<%		If xIdx = CLng(aglngRcdNum) / CLng(aglngHyoujiKensu) + 1 Then %>
									<option value="<%= xIdx %>" selected><%= xIdx %></option>
<%		Else %>
									<option value="<%= xIdx %>"><%= xIdx %></option>
<%		End If %>
<%	Next %>
								</select>
								/ <%= (aglngOrderbookCnt + CInt(aglngHyoujiKensu) - 1) \ CInt(aglngHyoujiKensu) %>ページ
							</font>
						</td>
					</table>
				</td>
				<td width="100px" align="center"><%= xBtnHTML(1) %></td>
				<td>
				<table width="150px" align="center" border="0" cellspacing="1" cellpadding="1">
					<td width="15px" bgcolor="<%=MASTER_TABLE_SUBFIELD%>"></td><td align="left">新規追加</td>
					<td width="15px" bgcolor="darkgray"></td><td align="left">削除</td>
				</table>
				</td>
			</tr>
		</table>
		<table align="center" width="950px" border="1" cellspacing="1" cellpadding="1"
				bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
				bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
				bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="23px">
				<td width="9%" bgcolor="<%= MASTER_TABLE_TITLE %>" align="center" nowrap><font color="white">食材ｺｰﾄﾞ</font></td>
				<td width="35%" bgcolor="<%= MASTER_TABLE_TITLE %>" align="center" nowrap><font color="white">食材名称</font></td>
				<td width="12%" bgcolor="<%= MASTER_TABLE_TITLE %>" align="center" nowrap><font color="white">規格</font></td>
				<td width="5%"  bgcolor="<%= MASTER_TABLE_TITLE %>" align="center" nowrap><font color="white">選択</font></td>
				<td width="8%"  bgcolor="<%= MASTER_TABLE_TITLE %>" align="center" nowrap><font color="white">優先順位</font></td>
				<td width="8%"  bgcolor="<%= MASTER_TABLE_TITLE %>" align="center" nowrap><font color="white">現優先順位</font></td>
				<td width="23%" bgcolor="<%= MASTER_TABLE_TITLE %>" align="center" nowrap><font color="white">仕入先名</font></td>
			</tr>
<%	For xIdx = 0 To UBound(agstrOrderbookTbl, 2) %>
		<!-- 選択の状態を取得 -->
<%		xSentaku = agstrOrderbookTbl(3, xIdx) %>
<%		Select Case CStr(agstrOrderbookTbl(4, xIdx)) %>
<%			Case "0"		' もともとｵｰﾀﾞﾌﾞｯｸに登録されていなかった %>
<%				If CStr(xSentaku) = "0" Then %>
					<!-- まったく選択されていない -->
<%					xBGColor = MASTER_TABLE_FIELD %>
<%				Else %>
					<!-- 新規追加 -->
<%					xBGColor = MASTER_TABLE_SUBFIELD %>
<%				End If %>
<%			Case Else		' もともとｵｰﾀﾞﾌﾞｯｸに登録されていた %>
<%				If CStr(xSentaku) = "0" Then %>
					<!-- 削除された -->
<%					xBGColor = "darkgray" %>
<%				Else %>
					<!-- 変更なし -->
<%					xBGColor = MASTER_TABLE_FIELD %>
<%				End If %>
<%		End Select %>
			<tr height="23px" bgcolor="<%= xBGColor %>">
				<!-- 食材コード -->
				<td width="9%" align="right"><%= agstrOrderbookTbl(0, xIdx)%></td>
				<!-- 食材名 -->
				<td width="35%" align="left" nowrap><%= agstrOrderbookTbl(1, xIdx)%></td>
				<!-- 規格 -->
<%	If agstrOrderbookTbl(2, xIdx) = "" Then %>
				<td width="12%" align="left" nowrap>&nbsp;</td>
<%	Else %>
				<td width="12%" align="left" nowrap><%= agstrOrderbookTbl(2, xIdx)%></td>
<%	End If %>
				<!-- 選択 -->
<%	If CStr(agstrOrderbookTbl(3, xIdx)) = "1" Then %>
<%		xChecked = "checked" %>
<%	Else %>
<%		xChecked = "" %>
<%	End If %>
				<td width="5%"  align="center">
					<input type="checkbox" name="chkPopSentaku<%=xIdx%>" <%=xChecked%> onclick="">
				</td>
				<!-- 優先順位 -->
<%	If CStr(agstrOrderbookTbl(5, xIdx)) = "9999" Then %>
<%		xYuusen = "" %>
<%	Else %>
<%		xYuusen = agstrOrderbookTbl(5, xIdx) %>
<%	End If %>
				<td width="8%"  align="center">
					<input type="text" name="txtYuusen<%=xIdx%>" value="<%= xYuusen%>" style="width:100%; text-align:right;" maxlength="4" onblur="afCheckYuusen(this);">
				</td>
				<!-- 現優先順位 -->
<%	If CStr(agstrOrderbookTbl(6, xIdx)) = "9999" Then %>
<%		xYuusen = "&nbsp" %>
<%	Else %>
<%		xYuusen = agstrOrderbookTbl(6, xIdx) %>
<%	End If %>
				<td width="8%"  align="right" nowrap><%= xYuusen%></td>
				<!-- 仕入先名 -->
<%	If CStr(agstrOrderbookTbl(8, xIdx)) = "" Then %>
<%		xShiiresaki = "&nbsp;" %>
<%	Else %>
<%		xShiiresaki = agstrOrderbookTbl(8, xIdx) %>
<%	End If %>
				<td width="23%" align="left" nowrap><%= xShiiresaki%></td>
			</tr>

			<input type="hidden" name="hidSyokuzaiCd<%=xIdx%>" value="<%=agstrOrderbookTbl(0, xIdx)%>">
			<input type="hidden" name="hidSyokuzaiNm<%=xIdx%>" value="<%=agstrOrderbookTbl(1, xIdx)%>">
			<input type="hidden" name="hidKikaku<%=xIdx%>" value="<%=agstrOrderbookTbl(2, xIdx)%>">
			<input type="hidden" name="hidShiiresakiCd<%=xIdx%>" value="<%=agstrOrderbookTbl(7, xIdx)%>">
			<input type="hidden" name="hidShiiresakiNm<%=xIdx%>" value="<%=agstrOrderbookTbl(8, xIdx)%>">
<%	Next %>
		</table>
			<input type="hidden" name="hidScreenPhase" value="2">
			<input type="hidden" name="hidKensakuHoukou" value="2">
			<input type="hidden" name="hidRcdNum" value="<%= aglngRcdNum %>">
			<input type="hidden" name="selPopHyoujiKensu" value="<%= aglngHyoujiKensu %>">
			<input type="hidden" name="hidOrderbookCnt" value="<%= aglngOrderbookCnt %>">
			<input type="hidden" name="hidMeisaiCnt" value="<%= UBound(agstrOrderbookTbl, 2)%>">

			<input type="hidden" name="hidSakuseiJikan" value="<%= agstrSakuseiJikan %>">
			<input type="hidden" name="hidKigyoCd" value="<%= aglngKigyoCd %>">
			<input type="hidden" name="hidKensakuJyouken" value="<%= aglngKensakuJyouken %>">
			<input type="hidden" name="hidKeyCd" value="<%= aglngKeyCd %>">
			<input type="hidden" name="hidKeyNm" value="<%= agstrKeyNm %>">
			<input type="hidden" name="hidHattyuBunruiCd" value="<%= aglngHattyuBunruiCd %>">
			<input type="hidden" name="hidHattyuBunruiNm" value="<%= agstrHattyuBunruiNm %>">
			<input type="hidden" name="hidSyokuzaiKensu" value="<%=aglngSyokuzaiKensu%>">

			<input type="hidden" name="chkSentaku" value="<%=agChkSentaku%>">
			<input type="hidden" name="chkNoSentaku" value="<%=agChkNoSentaku%>">
			<input type="hidden" name="chkShinki" value="<%=agChkShinki%>">
			<input type="hidden" name="chkNoModify" value="<%=agChkNoModify%>">
			<input type="hidden" name="chkDelete" value="<%=agChkDelete%>">
			<input type="hidden" name="chkNone" value="<%=agChkNone%>">
			<input type="hidden" name="chkAll" value="<%=agChkAll%>">

			<input type="hidden" name="selShiiresaki" value="<%=Request("selShiiresaki")%>">
			<input type="hidden" name="selDaibunrui" value="<%=Request("selDaibunrui")%>">
			<input type="hidden" name="selTyubunrui" value="<%=Request("selTyubunrui")%>">
			<input type="hidden" name="txtSyokuzaiCdFrom" value="<%=Request("txtSyokuzaiCdFrom")%>">
			<input type="hidden" name="txtSyokuzaiCdTo" value="<%=Request("txtSyokuzaiCdTo")%>">
			<input type="hidden" name="txtSyokuzaiNm" value="<%=Request("txtSyokuzaiNm")%>">
		</form>
	</body>
<%
	Exit Sub
End Sub
%>
<%
Function afUpdateOrderbook()
'************************************************************************
'*  関数名      : Function afUpdateOrderbook
'*  版数        : 001
'*  機能概要    : ｵｰﾀﾞﾌﾞｯｸ作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/01/14 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afUpdateOrderbook = False

	' 指定ｵｰﾀﾞﾌﾞｯｸを削除
	If aglngKensakuJyouken = 1 Then
		If afUpdateTenpoOrderbook = False Then
			Exit Function
		End If
	Else
		If afUpdateGyotaiOrderbook = False Then
			Exit Function
		End If
	End If

	afUpdateOrderbook = True
	Exit Function
End Function
%>
<%
Function afUpdateGyotaiOrderbook()
'************************************************************************
'*  関数名      : Function afUpdateGyotaiOrderbook
'*  版数        : 001
'*  機能概要    : 業態ｵｰﾀﾞﾌﾞｯｸ登録処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xTemp()
	Dim xTempCnt
	Dim xIdx

	On Error Resume Next
	afUpdateGyotaiOrderbook = False

	' 対象ｵｰﾀﾞﾌﾞｯｸを削除
	xSql = "delete from M_業態ｵｰﾀﾞﾌﾞｯｸ "
	xSql = xSql & " where 企業CD = " & aglngKigyoCd
	xSql = xSql & " and 業態CD = " & aglngKeyCd
	xSql = xSql & " and 発注分類CD = " & aglngHattyuBunruiCd
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
		Exit Function
	End If

	' 削除されたｵｰﾀﾞﾌﾞｯｸを再作成
	xSql = "select 企業食材CD, 優先順位 from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
	xSql = xSql & " and KEY区分 = " & aglngKensakuJyouken & " and KEYCD = " & aglngKeyCd
	xSql = xSql & " and 発注分類CD = " & aglngHattyuBunruiCd
	xSql = xSql & " and 選択 = 1 "
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTemp, false)
		Case SQL_SUCCESS, SQL_DATA_NONE
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Exit Function
	End Select
	
	For xIdx = 0 To xTempCnt - 1
		' 対象ｵｰﾀﾞﾌﾞｯｸを登録
		xSql = "insert into M_業態ｵｰﾀﾞﾌﾞｯｸ ( "
		xSql = xSql & " 企業CD, 業態CD, 発注分類CD "
		xSql = xSql & ", 食材CD, 優先順位 "
		xSql = xSql & ", ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & ") values ( "
		xSql = xSql & aglngKigyoCd & ", " & aglngKeyCd & ", " & aglngHattyuBunruiCd
		xSql = xSql & ", '" & xTemp(0, xIdx) & "', " & xTemp(1, xIdx)
		xSql = xSql & ", '" & Session("LogonID") & "', '" & cfSetDatetime() & "') ":
		objConn.Execute xSql
		If Err <> 0 Then
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Exit Function
		End If
	Next

	' ワークテーブルに反映を設定
	xSql = "update WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 set "
''	xSql = xSql & " 反映区分 = 2 "
	xSql = xSql & " 反映区分 = (case when (反映区分 = 0) or (反映区分 = 2) then 反映区分 + 1 else 反映区分 end) "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
	xSql = xSql & " and KEY区分 = " & aglngKensakuJyouken & " and KEYCD = " & aglngKeyCd
	xSql = xSql & " and 発注分類CD = " & aglngHattyuBunruiCd
''	xSql = xSql & " and 選択 = 1 "
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
		Exit Function
	End If

	afUpdateGyotaiOrderbook = True
End Function
%>
<%
Function afUpdateTenpoOrderbook()
'************************************************************************
'*  関数名      : Function afUpdateTenpoOrderbook
'*  版数        : 001
'*  機能概要    : ｵｰﾀﾞﾌﾞｯｸ登録処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xTemp()
	Dim xTempCnt
	Dim xIdx

	On Error Resume Next
	afUpdateTenpoOrderbook = False

	' 対象ｵｰﾀﾞﾌﾞｯｸを削除
	xSql = "delete from M_ｵｰﾀﾞﾌﾞｯｸ "
	xSql = xSql & " where 企業CD = " & aglngKigyoCd
	xSql = xSql & " and 店舗CD = " & aglngKeyCd
	xSql = xSql & " and 発注分類CD = " & aglngHattyuBunruiCd
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
		Exit Function
	End If

	' 削除されたｵｰﾀﾞﾌﾞｯｸを再作成
	xSql = "select 企業食材CD, 優先順位 from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
	xSql = xSql & " and KEY区分 = " & aglngKensakuJyouken & " and KEYCD = " & aglngKeyCd
	xSql = xSql & " and 発注分類CD = " & aglngHattyuBunruiCd
	xSql = xSql & " and 選択 = 1 "
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTemp, false)
		Case SQL_SUCCESS, SQL_DATA_NONE
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Exit Function
	End Select
	
	For xIdx = 0 To xTempCnt - 1
		' 対象ｵｰﾀﾞﾌﾞｯｸを登録
		xSql = "insert into M_ｵｰﾀﾞﾌﾞｯｸ ( "
		xSql = xSql & " 企業CD, 店舗CD, 発注分類CD "
		xSql = xSql & ", 食材CD, 優先順位 "
		xSql = xSql & ", ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & ") values ( "
		xSql = xSql & aglngKigyoCd & ", " & aglngKeyCd & ", " & aglngHattyuBunruiCd
		xSql = xSql & ", '" & xTemp(0, xIdx) & "', " & xTemp(1, xIdx)
		xSql = xSql & ", '" & Session("LogonID") & "', '" & cfSetDatetime() & "') ":
		objConn.Execute xSql
		If Err <> 0 Then
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Exit Function
		End If
	Next

	' ワークテーブルに反映を設定
	xSql = "update WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 set "
''	xSql = xSql & " 反映区分 = 2 "
	xSql = xSql & " 反映区分 = (case when (反映区分 = 0) or (反映区分 = 2) then 反映区分 + 1 else 反映区分 end) "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
	xSql = xSql & " and KEY区分 = " & aglngKensakuJyouken & " and KEYCD = " & aglngKeyCd
	xSql = xSql & " and 発注分類CD = " & aglngHattyuBunruiCd
''	xSql = xSql & " and 選択 = 1 "
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
		Exit Function
	End If

	afUpdateTenpoOrderbook = True
End Function
%>
<%
Sub asErrorHTML(apVal)
'************************************************************************
'*  関数名      : Sub asErrorHTML
'*  版数        : 001
'*  機能概要    : エラー画面表示
'*  引数        : apVal
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
%>
<script language="JavaScript">
<!--//
// ボタン制御
function asDisable(apMode) {
	if(apMode == true) {
		parent.fraPopCommand.document.imgPopReflectOB.src = "./images/obhanei_disable.gif"
		parent.fraPopCommand.document.imgPopReflectOB.disabled = true;
	} else {
		parent.fraPopCommand.document.imgPopReflectOB.src = "./images/obhanei.gif"
		parent.fraPopCommand.document.imgPopReflectOB.disabled = false;
	}
}
//-->
</script>
<%
	Dim xMsg

	Select Case apVal
		Case 1
			xMsg = "WKの作成に失敗しました"
		Case 2
			xMsg = "対象データがありません"
		Case 3
			xMsg = "登録処理に失敗しました"
		Case 10
			xMsg = "登録が完了しました"
		Case Else
			xMsg = "処理がタイムアウトになりました<br>時間を置いて再度実行してください"
	End Select
%>
<body onload="asDisable(true)">
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<td nowrap align="center">
			<center>
				<p align="center"><font color="red"><strong><%= xMsg %></strong></font></p>
			</center>
		</td>
		</table>
	</body>
</html>

<%
	Exit Sub
End Sub
%>

