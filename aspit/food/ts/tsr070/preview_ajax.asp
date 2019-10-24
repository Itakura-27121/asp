<%@  language="VBScript" %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsr070/const.asp"-->
<!--#INCLUDE FILE="../tsr070/meisai_vbs.asp"-->

<%
'************************************************************************
'*  ファイル名  : preview_ajax.asp
'*  機能概要    : 帳票出力処理のajax処理
'*  備考        : 縦の帳票も横の帳票もこのファイルで同じように処理するが、
'*              : 最終的にAjaxコールバックから呼ばれるpop_pdf.asp内で処理が分岐する
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	'POSTされた値を取得
	'--------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	
	apstrLogName		= apRequestDataMap.GetStr("strLogName")
	apstrPdfName		= ""
	apstrMessage		= ""
	apstrSourceId       = apRequestDataMap.GetStr("strSourceId")
	apstrSessionId	    = Session.SessionID                                 'セッションID
	If apstrSourceId    = "" Then
    	apstrSysDateTime    = cfSetDatetime()                                   '作成日時
	Else
	    apstrSysDateTime    = apRequestDataMap.GetStr("strSysDate")
	End If
	'-------------------------------------
	' システム値/前画面入力値取得
	'-------------------------------------

	apintFcMode         = apRequestDataMap.GetStr("idSelect_Common_Mode")
	apstrShiteiDateFrom = apRequestDataMap.GetStr("dateShiteiDateFrom")     '仕入日From
	apstrShiteiDateTo   = apRequestDataMap.GetStr("dateShiteiDateTo")       '仕入日To
	apintMeisai         = apRequestDataMap.GetInt("rdoMeisai",0)            '明細
	apintShutsuryokuTani= apRequestDataMap.GetInt("rdoShutsuryoku",0)       '出力単位
	apintKamoku         = apRequestDataMap.GetInt("rdoKamoku",2)            '科目
	apintChiku          = apRequestDataMap.GetInt("rdoChiku",1)             '地区
	apintGoukei         = apRequestDataMap.GetInt("rdoGoukei",1)            '合計
	apstrSelKigyoCd     = Replace(CStr(Request("idKigyoSelector")), " ", "")'選択企業
	apstrSelTenpoCd     = Replace(CStr(Request("idTenpoSelector")), " ", "")'選択店舗
	apintShukeiTani     = apRequestDataMap.GetInt("rdoShukei",0)            '集計単位
	apintKikan          = apRequestDataMap.GetInt("rdoKikan",0)             '期間指定

    If apstrSourceId = "imgSelectDataPreview" Then
        apstrSelectChikuCd          = apRequestDataMap.GetStr("selChiku_Meisai")
        apstrSelectTenpoCd			= apRequestDataMap.GetStr("selTenpo_Meisai")
        apstrSelectBumonCd			= apRequestDataMap.GetStr("selBumon_Meisai")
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
	Call asMain_Preview()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_Preview()
	
Sub asMain_Preview()
'************************************************************************
'*  関数名      : Sub asMain_Preview()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
	Dim xstrWorkCreateDate			'ワーク作成日時
	Dim xWhichRpt
	Dim objSvfAccessor
	
	xstrWorkCreateDate = cfSetDatetime()
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, xstrWorkCreateDate)
	End If
	
    If apstrSourceId = "" Then
	    '--------------------------------------------------------
	    ' 仕入日日次実績ファイルのデータチェック
	    '--------------------------------------------------------
	    If Not afIsExsistData() Then
		    Exit Sub
        End If
    	
	    '-------------------------------------
	    ' ワークテーブルに実績データ登録
	    '-------------------------------------
	    If Not afCreateWkData() Then
		    Exit Sub
	    End If

        '-------------------------------------
	    ' 比率、構成比を計算して更新
	    '-------------------------------------
	    If Not afUpdData() Then
		    Exit Sub
        End If
	End If
	
	'-------------------------------------
	' 帳票表示処理実行
	'-------------------------------------
	If Not afOpenRpt() Then
		Exit Sub
	End If
	
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, xstrWorkCreateDate)
	End If
	
	If apstrPdfName = "" Then
		'出力エラー
		apstrMessage = MSG_ERR055
		Call csInsErrRepLog(err.Description,err.number)
		Call csInsErrLog(1,err.Description)
	Else
		'正常終了
		apstrMessage = ""
	End If
	
End Sub




Function afOpenRpt()
'************************************************************************
'*  関数名　　: Function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 14.7.15 新規作成 by 末永
'************************************************************************
	Dim xobjSvf
	Dim xSql
	
	afOpenRpt = False
	
	'ﾜｰｸ抽出SQL
	xSql = ""
	xSql = xSql & "SELECT * , Right('0000000'+Convert(Varchar,企業CD), 8) + Right('0000'+Convert(Varchar,地区CD), 5) AS 改ページキー"
	xSql = xSql & "  FROM SVS_分類別仕入実績 WITH(NOLOCK)"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDateTime & "'"
	If apstrSourceId = "imgSelectDataPreview" Then
	    If apstrSelectChikuCd <> "" Then
    	    xSql = xSql & "   AND 地区CD = '" & apstrSelectChikuCd & "'"
	    End If
	    If apstrSelectTenpoCd <> "" Then
    	    xSql = xSql & "   AND 店舗CD = '" & apstrSelectTenpoCd & "'"
	    End If
	    If apstrSelectBumonCd <> "" Then
    	    xSql = xSql & "   AND 部門CD = '" & apstrSelectBumonCd & "'"
	    End If	    
	End If
    xSql = xSql & "ORDER BY CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END, 地区CD, 店舗CD, 部門CD, 科目CD, 大分類CD1"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			apstrMessage = MSG_ERR001
			Call csOutputLogTxt(err.number, "afOpenRpt(preview_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrLogName)
			Exit Function
		Case SQL_DATA_NONE
			apstrMessage = MSG_INF007
			Exit Function
	End Select

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "tsr070.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
		xobjSvf.AddItemAssign "出力単位名", "地区"
	Else
		xobjSvf.AddItemAssign "出力単位名", "業態"
	End If
	If apintKikan = P_CON_KIKAN_RANGE Then
    	xobjSvf.AddItemAssign "期間表示" , Left(apstrShiteiDateFrom, 4) & "年" & Mid(apstrShiteiDateFrom, 6, 2) & "月" & Right(apstrShiteiDateFrom, 2) & "日(" & WeekDayName(WeekDay(apstrShiteiDateFrom), True) & ")～" _
	    								  & Left(apstrShiteiDateTo, 4) & "年" & Mid(apstrShiteiDateTo, 6, 2) & "月" & Right(apstrShiteiDateTo, 2) & "日(" & WeekDayName(WeekDay(apstrShiteiDateTo), True) & ")"
	Else
		xobjSvf.AddItemAssign "期間表示" , Left(apstrShiteiDateFrom, 4) & "年" & Mid(apstrShiteiDateFrom, 6, 2) & "月" & Right(apstrShiteiDateFrom, 2) & "日(" & WeekDayName(WeekDay(apstrShiteiDateFrom), True) & ")"
	End If
	'帳票出力処理実行
	apstrPdfName = xobjSvf.Execute()
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
    
%>
<script language="javascript">
<!--
		ajPrevOn_Pop();

//-->
</script>
<%
				
	'正常終了
	afOpenRpt = True
	
End Function


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.15  新規作成 by 末永
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strMessage" : "<% = apstrMessage %>",
"strPdfName" : "<% = apstrPdfName %>"
}
<%
End Sub
%>
