<!-- UserActionLog.asp -->
<%
'************************************************************************
'*  ファイル名  : UserActionLog.asp
'*  機能概要    : 操作ログ関連関数
'*  備考        :
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'************************************************************************

Sub asPutUserActionLog(ByVal vContent)
'************************************************************************
'*  関数名      : asPutUserActionLog
'*  機能概要    : 操作ログ出力
'*  引数        : vContent  :出力内容
'*  備考        : 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
    Call csPutUserActionLog(SESSION("PROCID"), vContent)
End Sub

Sub asPutUserActionLog_Start()
'************************************************************************
'*  関数名      : asPutUserActionLog_Start
'*  機能概要    : 操作ログ出力(画面起動)
'*  引数        : なし
'*  備考        : 未検品一覧画面専用
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
    '操作ログ出力
    Call asPutUserActionLog("未検品一覧画面表示")
    Call asPutUserActionLog("  企業CD    ：" & Session("wk_ComCD"))
    Call asPutUserActionLog("  店舗CD    ：" & Session("wk_BrcCD"))
End Sub


Sub asPutUserActionLog_Search_Start(ByVal vShukkaKakutei _
									, ByVal vDenpyoKubun _
									, ByVal vShiireDate _
									, ByVal vCheckIzen _
									, ByVal vTenpoCode _
									, ByVal vShiireCode _
									, ByVal vBumonCode _
									, ByVal vTekiyou _
									, ByVal vBikou _
									, ByVal vHacchuSai _
									, ByVal vHaisoCode _
									, ByVal vDenpyoFlg _
									, ByVal vDenpyoNo_From _
									, ByVal vDenpyoNo_To _
									, ByVal vDenpyoNo)
'************************************************************************
'*  関数名      : asPutUserActionLog_Search_Start
'*  機能概要    : 操作ログ出力(検索開始)
'*  引数        : vShukkaKakutei：出荷確定
'*              : vDenpyoKubun  ：伝票区分
'*              : vShiireDate   ：仕入日
'*              : vCheckIzen    ："以前を含む"チェック
'*              : vTenpoCode    ：店舗CD
'*              : vShiireCode   ：仕入CD
'*              : vBumonCode    ：部門CD
'*              : vTekiyou      ：摘要
'*              : vBikou        ：備考
'*              : vHacchuSai    ：発注差異
'*              : vHaisoCode    ：配送パターンCD
'*              : vDenpyoFlg    ：伝票番号検索指定
'*              : vDenpyoNo_From：伝票番号(FROM)
'*              : vDenpyoNo_To  ：伝票番号(TO)
'*              : vDenpyoNo     ：伝票番号(複数指定)
'*  備考        : 
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'************************************************************************
Dim xTxtShukkaKakutei
Dim xTxtDenpyoKgn
Dim xTxtShiireDate
Dim xTxtTekiyou
Dim xTxtBikou
Dim xTxtHacchuSai

Dim xTxtShiireCode
Dim xTxtBumonCode
Dim xTxtHaisoCode
Dim xTxtDenpyoNo

	Select Case CLng(vShukkaKakutei)
		Case P_CON_KAKUTEI_KISAI
			xTxtShukkaKakutei = "済"
		Case P_CON_KAKUTEI_MISAI
			xTxtShukkaKakutei = "未"
		Case Else
			xTxtShukkaKakutei = "全て"
	End Select

	Select Case CLng(vDenpyoKubun)
		Case P_CON_DENPYO_HENPIN
			xTxtDenpyoKgn = "返品分のみ"
		Case P_CON_DENPYO_SINKI
			xTxtDenpyoKgn = "新規分のみ"
		Case Else
			xTxtDenpyoKgn = "全て"
	End Select

	xTxtShiireDate = ""
	If IsDate(vShiireDate) Then
		xTxtShiireDate = vShiireDate
		If CStr(vCheckIzen) = "1" Then
			xTxtShiireDate = xTxtShiireDate & "(以前を含む)"
		End If
	End If

	Select Case CLng(vTekiyou)
		Case P_CON_TEKIYO_ON
			xTxtTekiyou = "有"
		Case P_CON_TEKIYO_ON
			xTxtTekiyou = "無"
		Case Else
			xTxtTekiyou = "全て"
	End Select

	Select Case CLng(vBikou)
		Case P_CON_BIKO_ON
			xTxtBikou = "有"
		Case P_CON_BIKO_OFF
			xTxtBikou = "無"
		Case Else
			xTxtBikou = "全て"
	End Select

	Select Case CLng(vHacchuSai)
		Case P_CON_HACCHU_ON
			xTxtHacchuSai = "有"
		Case P_CON_HACCHU_OFF
			xTxtHacchuSai = "無"
		Case Else
			xTxtHacchuSai = "全て"
	End Select
	
	
	xTxtShiireCode = vShiireCode
	xTxtBumonCode = vBumonCode
	xTxtHaisoCode = vHaisoCode
	xTxtDenpyoNo = vDenpyoNo
	
	If vShiireCode = 0 Then
	    xTxtShiireCode = "選択無し"  
	End If
	
	If vBumonCode = 0 Then
	    xTxtBumonCode = "選択無し"  
	End If
	
	If vHaisoCode = -999 Then
	    xTxtHaisoCode = "選択無し"  
	End If
	
	Select Case vDenpyoFlg
	Case P_CON_DENPYO_VALUE     '値指定
        xTxtDenpyoNo = ""  
	    If vDenpyoNo_From <> 0 Then
	        xTxtDenpyoNo = vDenpyoNo_From  
	    End If
	    
	Case P_CON_DENPYO_RANGE    '範囲指定
        xTxtDenpyoNo = vDenpyoNo_From & " ～ " & vDenpyoNo_To

	Case Else                   '複数指定
        xTxtDenpyoNo = vDenpyoNo
    End Select

	Call asPutUserActionLog("検索処理開始")
	Call asPutUserActionLog("  出荷確定     ：" & xTxtShukkaKakutei)
	Call asPutUserActionLog("  伝票区分     ：" & xTxtDenpyoKgn)
	Call asPutUserActionLog("  仕入年月日   ：" & xTxtShiireDate)
	Call asPutUserActionLog("  店舗CD       ：" & vTenpoCode)
	Call asPutUserActionLog("  仕入先CD     ：" & xTxtShiireCode)
	Call asPutUserActionLog("  部門CD       ：" & xTxtBumonCode)
	Call asPutUserActionLog("  配送ﾊﾟﾀｰﾝCD  ：" & xTxtHaisoCode)
	Call asPutUserActionLog("  伝票番号     ：" & xTxtDenpyoNo)
	Call asPutUserActionLog("  摘要         ：" & xTxtTekiyou)
	Call asPutUserActionLog("  備考         ：" & xTxtBikou)
	Call asPutUserActionLog("  発注差異     ：" & xTxtHacchuSai)
End Sub

Sub asPutUserActionLog_Search_End(ByVal vSearchCount)
'************************************************************************
'*  関数名      : asPutUserActionLog_Search_End
'*  機能概要    : 操作ログ出力(検索終了)
'*  引数        : なし
'*  備考        : 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
    Call asPutUserActionLog("  検索処理終了 [" & vSearchCount & "件]")
End Sub

Sub asPutUserActionLog_Kenpin_Start()
'************************************************************************
'*  関数名      : asPutUserActionLog_Kenpin_Start
'*  機能概要    : 操作ログ出力(検品開始)
'*  引数        : 
'*  備考        : 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
    Call asPutUserActionLog("検品処理実行")
End Sub

Sub asPutUserActionLog_Kenpin(ByVal vKigyoCd, ByVal vDenpyoNum)
'************************************************************************
'*  関数名      : asPutUserActionLog_Kenpin
'*  機能概要    : 操作ログ出力(検品)
'*  引数        : vKigyoCd   ：企業CD
'*              : vDenpyoNum ：伝票番号	※カンマ区切り
'*  備考        : 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
Dim xDenpyoArray
Dim xIdx

	xDenpyoArray = Split(vDenpyoNum, ",")

	Call asPutUserActionLog("  企業CD  ：" & vKigyoCd)
	For xIdx = 0 To Ubound(xDenpyoArray)
		Call asPutUserActionLog("  伝票番号：" & xDenpyoArray(xIdx))
	Next
	Call asPutUserActionLog_Kenpin_End(Ubound(xDenpyoArray) + 1)
End Sub

Sub asPutUserActionLog_Kenpin_End(ByVal vUpdateCount)
'************************************************************************
'*  関数名      : asPutUserActionLog_Kenpin_End
'*  機能概要    : 操作ログ出力(検品終了)
'*  引数        : vUpdateCount：更新件数
'*  備考        : 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
    Call csPutUserActionLog(SESSION("PROCID"), "  検品処理終了 [" & vUpdateCount & "件]")
End Sub

%>
