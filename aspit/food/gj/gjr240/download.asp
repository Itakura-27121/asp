<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : download.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: ﾀﾞｳﾝﾛｰﾄﾞの実行
'*  備考　　　　　:
'*  更新履歴　　　: 2009/06/12 Rev 9.6.12 版数を001とする          by 北原
'*				  : 2010/06/07 Rev 10.6.7 検索条件の追加による修正 by 西野
'*				　: Rev 13.2.22 納品先追加対応(広島駅弁当) by 福岡
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title>受注予定照会</title>

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
<%
Dim agstrSessionID          'SESSIONID
Dim agstrDateTime           '引継日時
Dim asstrJoken              '出力条件(1;納品日集計2;納品日単位) 
Dim asstrRadData			'出力方法(1;食材別2;店舗別3;食材単位)
Dim asstrSort               '出力順(1;納品日店舗2;店舗納品日3;店舗食材納品日)
Dim agstrTblData()			'検索結果ﾃﾞｰﾀ
Dim aglngTotalData			'検索ﾃﾞｰﾀ総数

Dim apstrLblNouhinbiDate	'納品日ラベル

' Add -S- Rev 13.2.22
Dim agintTokusyuFlg			'食材特殊フォーマット使用フラグ (0:使用しない/1:使用する)
Dim agintNouhinFlg			'納品先使用フラグ               (0:使用しない/1:使用する)
' Add -E- Rev 13.2.22

	'ﾒｲﾝ
	Call Main
	
Sub Main()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not(cfConnectDatabase) Then 
		Call asDisplayMsg(99)
		Exit Sub
	End If
	
	agstrSessionID	= Request("hidSessionID")		'ｾｯｼｮﾝID
	agstrDateTime	= Request("hidDateTime")		'引継現在日時
	asstrJoken      = Request("rdbJoken")           '出力条件(1;納品日集計2;納品日単位) 
	asstrRadData    = Request("rdbDisp")            '出力方法(1;食材別2;店舗別3;食材単位)
	asstrSort       = Request("rdbSort")            '出力順(1;納品日店舗2;店舗納品日3;店舗食材納品日)

' Add -S- Rev 13.2.22
	agintTokusyuFlg	= CInt(Request("hidTokusyuFlg"))'食材特殊フォーマット使用フラグ (0:使用しない/1:使用する)
	agintNouhinFlg  = CInt(Request("hidNouhinFlg")) '納品先使用フラグ               (0:使用しない/1:使用する)
' Add -E- Rev 13.2.22
	
	'CSV出力
	'==出力条件:納品日集計==
	If asstrJoken = "1" Then
		If Not(afDownLoad) Then Exit Sub
	Else
	'==出力条件:納品日単位==
		If Not afGetLblNouhinbiDate() Then Exit Sub
		If Not(afDownLoadByNohinbi) Then Exit Sub
	End If
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	Call cfCloseDatabase
	
End Sub

Function afGetLblNouhinbiDate()
'************************************************************************
'*  関数名		: Function afGetLblNouhinbiDate()
'*  機能概要	: 納品日ラベル取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*	更新履歴	: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=2"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(download.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

Function afDownLoad()
'************************************************************************
'*  関数名		: afDownLoad() 
'*  版数		: 002
'*  機能概要	: 納品日集計ダウンロード実行
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2009/06/12 Ver 001 版数を001とする by 北原
'*				: 2010/03/18 Ver 002 SVF化 by 鈴木
'*				: 2010/06/07 Rev 10.6.7 検索条件の追加による修正 by 西野
'*			　　: Rev 13.2.22 納品先追加対応(広島駅弁当) by 福岡
'************************************************************************
	Dim xSql
	Dim apintRecCnt
	Dim agstrCsvData()
	Dim agstrTblData()		'検索結果ﾃﾞｰﾀ
	Dim aglngTotalData		'検索ﾃﾞｰﾀ総数
	
On Error Resume Next

	afDownLoad = False	'戻り値初期化
	
	'==出力条件:納品日集計==
	If asstrJoken = "1" Then

' Upd -S- Rev 13.2.22
'		Dim apstrHeadder(1,9)	'ﾍｯﾀﾞｰ情報
		Dim apstrHeadder()	'ﾍｯﾀﾞｰ情報
		If agintTokusyuFlg = 1 And agintNouhinFlg = 0 Then
			ReDim apstrHeadder(1,9+1)	'ﾍｯﾀﾞｰ情報		
		ElseIf agintTokusyuFlg = 0 And agintNouhinFlg = 1 Then
			ReDim apstrHeadder(1,9+4)	'ﾍｯﾀﾞｰ情報		
		ElseIf agintTokusyuFlg = 1 And agintNouhinFlg = 1 Then
			ReDim apstrHeadder(1,9+5)	'ﾍｯﾀﾞｰ情報		
		Else
			ReDim apstrHeadder(1,9)	'ﾍｯﾀﾞｰ情報				
		End If
' Upd -E- Rev 13.2.22

		'**ﾍｯﾀﾞｰ情報**
		apstrHeadder(0, 0)="食材コード"
		apstrHeadder(0, 1)="食材名称"
		apstrHeadder(0, 2)="規格"
		apstrHeadder(0, 3)="入数"
		apstrHeadder(0, 4)="単位"
		apstrHeadder(0, 5)="企業コード"
		apstrHeadder(0, 6)="企業略称"
		apstrHeadder(0, 7)="店舗コード"
		apstrHeadder(0, 8)="店舗名称"
		apstrHeadder(0, 9)="受注予定数量"
' Add -S- Rev 13.2.22
		If agintTokusyuFlg = 1 And agintNouhinFlg = 0 Then
			apstrHeadder(0, 10)="自社管理項目"
		ElseIf agintTokusyuFlg = 0 And agintNouhinFlg = 1 Then
			apstrHeadder(0, 10)="部門コード"
			apstrHeadder(0, 11)="納品先コード"
			apstrHeadder(0, 12)="納品先名称"
			apstrHeadder(0, 13)="納品先住所"
		ElseIf agintTokusyuFlg = 1 And agintNouhinFlg = 1 Then
			apstrHeadder(0, 10)="自社管理項目"
			apstrHeadder(0, 11)="部門コード"
			apstrHeadder(0, 12)="納品先コード"
			apstrHeadder(0, 13)="納品先名称"
			apstrHeadder(0, 14)="納品先住所"
		End If
' Add -E- Rev 13.2.22
		apstrHeadder(1, 0)="0"
		apstrHeadder(1, 1)="0"
		apstrHeadder(1, 2)="0"
		apstrHeadder(1, 3)="1"
		apstrHeadder(1, 4)="0"
		apstrHeadder(1, 5)="1"
		apstrHeadder(1, 6)="0"
		apstrHeadder(1, 7)="1"
		apstrHeadder(1, 8)="0"
		apstrHeadder(1, 9)="1"
' Add -S- Rev 13.2.22
		If agintTokusyuFlg = 1 And agintNouhinFlg = 0 Then
			apstrHeadder(1, 10)="0"
		ElseIf agintTokusyuFlg = 0 And agintNouhinFlg = 1 Then
			apstrHeadder(1, 10)="1"
			apstrHeadder(1, 11)="0"
			apstrHeadder(1, 12)="0"
			apstrHeadder(1, 13)="0"
		ElseIf agintTokusyuFlg = 1 And agintNouhinFlg = 1 Then
			apstrHeadder(1, 10)="0"
			apstrHeadder(1, 11)="1"
			apstrHeadder(1, 12)="0"
			apstrHeadder(1, 13)="0"
			apstrHeadder(1, 14)="0"
		End If
' Add -E- Rev 13.2.22
	
	End If
	
	'**ﾃﾞｰﾀ取得**
	Select Case asstrRadData
	Case "1","2" '食材別店舗単位 店舗別食材単位
		xSql = ""
		xSql = xSql & "SELECT "
		xSql = xSql & "       業者食材CD"
		xSql = xSql & "     , 業者食材名称"
		xSql = xSql & "     , 規格"
		xSql = xSql & "     , 入数"
		xSql = xSql & "     , 発注単位"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 企業名称"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 店舗名称"
		xSql = xSql & "     , SUM(受注予定数量) "
' Add -S- Rev 13.2.22
		If agintTokusyuFlg = 1 Then
			xSql = xSql & " , 自社管理項目"
		End If
		If agintNouhinFlg = 1 Then
			xSql = xSql & " , 部門CD"
			xSql = xSql & " , 納品先CD"
			xSql = xSql & " , 納品先名称"
			xSql = xSql & " , 納品先住所"
		End If
' Add -E- Rev 13.2.22
		xSql = xSql & "  FROM SVJ_受注予定照会"
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrDateTime & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "		  業者食材CD"
		xSql = xSql & "		, 業者食材名称"
		xSql = xSql & "		, 規格"
		xSql = xSql & "		, 入数"
		xSql = xSql & "		, 発注単位"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 企業名称"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 店舗名称"
' Add -S- Rev 13.2.22
		If agintTokusyuFlg = 1 Then
			xSql = xSql & " , 自社管理項目"
		End If
		If agintNouhinFlg = 1 Then
			xSql = xSql & " , 部門CD"
			xSql = xSql & " , 納品先CD"
			xSql = xSql & " , 納品先名称"
			xSql = xSql & " , 納品先住所"
		End If
' Add -E- Rev 13.2.22
		
		'==食材別店舗単位==
		If asstrRadData = "1" Then
			xSql = xSql & " ORDER BY"
			xSql = xSql & "		  業者食材CD"
			xSql = xSql & "		, 企業CD"
			xSql = xSql & "		, 店舗CD"
' Add -S- Rev 13.2.22
			If agintNouhinFlg = 1 Then
				xSql = xSql & " , 部門CD"
			End If
' Add -E- Rev 13.2.22
		Else
		'==店舗別食材単位==
			xSql = xSql & " ORDER BY"
			xSql = xSql & "		  企業CD"
			xSql = xSql & "		, 店舗CD"
' Add -S- Rev 13.2.22
			If agintNouhinFlg = 1 Then
				xSql = xSql & " , 部門CD"
			End If
' Add -E- Rev 13.2.22
			xSql = xSql & "		, 業者食材CD"
		End If
	
	Case "3" '食材単位
		xSql = ""
		xSql = xSql & "SELECT "
		xSql = xSql & "       業者食材CD"
		xSql = xSql & "     , 業者食材名称"
		xSql = xSql & "     , 規格"
		xSql = xSql & "     , 入数"
		xSql = xSql & "     , 発注単位"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , SUM(受注予定数量) "
' Add -S- Rev 13.2.22
		If agintTokusyuFlg = 1 Then
			xSql = xSql & " , 自社管理項目"
		End If
		If agintNouhinFlg = 1 Then
			xSql = xSql & " , 0"
			xSql = xSql & " , ''"
			xSql = xSql & " , ''"
			xSql = xSql & " , ''"
		End If
' Add -E- Rev 13.2.22
		xSql = xSql & "  FROM SVJ_受注予定照会"
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrDateTime & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "		  業者食材CD"
		xSql = xSql & "		, 業者食材名称"
		xSql = xSql & "		, 規格"
		xSql = xSql & "		, 入数"
		xSql = xSql & "		, 発注単位"
' Add -S- Rev 13.2.22
		If agintTokusyuFlg = 1 Then
			xSql = xSql & " , 自社管理項目"
		End If
' Add -E- Rev 13.2.22
		xSql = xSql & " ORDER BY"
		xSql = xSql & "		  業者食材CD"
	End Select
    
	'SQL実行
	Select case cfMkArraySearchData(xSql,aglngTotalData,agstrTblData,False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afDownLoad(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr240")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Exit Function
	End Select
	
	'**CSVﾀﾞｳﾝﾛｰﾄﾞ関数呼出**	
	Call csDownLoad(apstrHeadder,agstrTblData,"受注予定",False,False)
	
	'正常終了
	afDownLoad = True
	
End Function

Function afDownLoadByNohinbi()
'************************************************************************
'*  関数名		: afDownLoadByNohinbi() 
'*  機能概要	: 納品日単位ダウンロード実行
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/06/07 Ver 001 版数を001とする by 西野
'*				: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*			　　: Rev 13.2.22 納品先追加対応(広島駅弁当) by 福岡
'************************************************************************
	Dim xSql
	Dim apintRecCnt
	Dim agstrCsvData()
	Dim agstrTblData()		'検索結果ﾃﾞｰﾀ
	Dim aglngTotalData		'検索ﾃﾞｰﾀ総数
	
On Error Resume Next

	afDownLoadByNohinbi = False	'戻り値初期化
	
' Upd -S- Rev 13.2.22
'	Dim apstrHeadder(1,10)	'ﾍｯﾀﾞｰ情報
	Dim apstrHeadder()	'ﾍｯﾀﾞｰ情報
	If agintTokusyuFlg = 1 And agintNouhinFlg = 0 Then
		ReDim apstrHeadder(1,10+1)	'ﾍｯﾀﾞｰ情報		
	ElseIf agintTokusyuFlg = 0 And agintNouhinFlg = 1 Then
		ReDim apstrHeadder(1,10+4)	'ﾍｯﾀﾞｰ情報		
	ElseIf agintTokusyuFlg = 1 And agintNouhinFlg = 1 Then
		ReDim apstrHeadder(1,10+5)	'ﾍｯﾀﾞｰ情報		
	Else
		ReDim apstrHeadder(1,10)	'ﾍｯﾀﾞｰ情報				
	End If
' Upd -E- Rev 13.2.22

	'**ﾍｯﾀﾞｰ情報**
	apstrHeadder(0, 0)=apstrLblNouhinbiDate
	apstrHeadder(0, 1)="食材コード"
	apstrHeadder(0, 2)="食材名称"
	apstrHeadder(0, 3)="規格"
	apstrHeadder(0, 4)="入数"
	apstrHeadder(0, 5)="単位"
	apstrHeadder(0, 6)="企業コード"
	apstrHeadder(0, 7)="企業略称"
	apstrHeadder(0, 8)="店舗コード"
	apstrHeadder(0, 9)="店舗名称"
	apstrHeadder(0, 10)="受注予定数量"
' Add -S- Rev 13.2.22
	If agintTokusyuFlg = 1 And agintNouhinFlg = 0 Then
		apstrHeadder(0, 11)="自社管理項目"
	ElseIf agintTokusyuFlg = 0 And agintNouhinFlg = 1 Then
		apstrHeadder(0, 11)="部門コード"
		apstrHeadder(0, 12)="納品先コード"
		apstrHeadder(0, 13)="納品先名称"
		apstrHeadder(0, 14)="納品先住所"
	ElseIf agintTokusyuFlg = 1 And agintNouhinFlg = 1 Then
		apstrHeadder(0, 11)="自社管理項目"
		apstrHeadder(0, 12)="部門コード"
		apstrHeadder(0, 13)="納品先コード"
		apstrHeadder(0, 14)="納品先名称"
		apstrHeadder(0, 15)="納品先住所"
	End If
' Add -E- Rev 13.2.22
			
	apstrHeadder(1, 0)="0"
	apstrHeadder(1, 1)="0"
	apstrHeadder(1, 2)="0"
	apstrHeadder(1, 3)="0"
	apstrHeadder(1, 4)="1"
	apstrHeadder(1, 5)="0"
	apstrHeadder(1, 6)="1"
	apstrHeadder(1, 7)="0"
	apstrHeadder(1, 8)="1"
	apstrHeadder(1, 9)="0"
	apstrHeadder(1, 10)="1"
' Add -S- Rev 13.2.22
	If agintTokusyuFlg = 1 And agintNouhinFlg = 0 Then
		apstrHeadder(1, 11)="0"
	ElseIf agintTokusyuFlg = 0 And agintNouhinFlg = 1 Then
		apstrHeadder(1, 11)="1"
		apstrHeadder(1, 12)="0"
		apstrHeadder(1, 13)="0"
		apstrHeadder(1, 14)="0"
	ElseIf agintTokusyuFlg = 1 And agintNouhinFlg = 1 Then
		apstrHeadder(1, 11)="0"
		apstrHeadder(1, 12)="1"
		apstrHeadder(1, 13)="0"
		apstrHeadder(1, 14)="0"
		apstrHeadder(1, 15)="0"
	End If
' Add -E- Rev 13.2.22
	
	'**ﾃﾞｰﾀ取得**
	Select Case asstrRadData
	Case "1","2" '食材別店舗単位 店舗別食材単位
		xSql = ""
		xSql = xSql & "SELECT "
		xSql = xSql & "       納品日"
		xSql = xSql & "     , 業者食材CD"
		xSql = xSql & "     , 業者食材名称"
		xSql = xSql & "     , 規格"
		xSql = xSql & "     , 入数"
		xSql = xSql & "     , 発注単位"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 企業名称"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 店舗名称"
		xSql = xSql & "     , SUM(受注予定数量) "
' Add -S- Rev 13.2.22
		If agintTokusyuFlg = 1 Then
			xSql = xSql & " , 自社管理項目"
		End If
		If agintNouhinFlg = 1 Then
			xSql = xSql & " , 部門CD"
			xSql = xSql & " , 納品先CD"
			xSql = xSql & " , 納品先名称"
			xSql = xSql & " , 納品先住所"
		End If
' Add -E- Rev 13.2.22
		xSql = xSql & "  FROM SVJ_受注予定照会"
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrDateTime & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "		  納品日"
		xSql = xSql & "		, 業者食材CD"
		xSql = xSql & "		, 業者食材名称"
		xSql = xSql & "		, 規格"
		xSql = xSql & "		, 入数"
		xSql = xSql & "		, 発注単位"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 企業名称"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 店舗名称"
' Add -S- Rev 13.2.22
		If agintTokusyuFlg = 1 Then
			xSql = xSql & " , 自社管理項目"
		End If
		If agintNouhinFlg = 1 Then
			xSql = xSql & " , 部門CD"
			xSql = xSql & " , 納品先CD"
			xSql = xSql & " , 納品先名称"
			xSql = xSql & " , 納品先住所"
		End If
' Add -E- Rev 13.2.22
		'食材別店舗単位
		'==出力順:納品日店舗==
		If asstrRadData = "1" And asstrSort = "1" Then
			xSql = xSql & " ORDER BY"
			xSql = xSql & "		  納品日"
			xSql = xSql & "		, 業者食材CD"
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 店舗CD"
' Add -S- Rev 13.2.22
			If agintNouhinFlg = 1 Then
				xSql = xSql & " , 部門CD"
			End If
' Add -E- Rev 13.2.22
		End If
		'==出力順:店舗納品日==
		If asstrRadData = "1" And asstrSort = "2" Then
			xSql = xSql & " ORDER BY"
			xSql = xSql & "		  業者食材CD"
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 店舗CD"
' Add -S- Rev 13.2.22
			If agintNouhinFlg = 1 Then
				xSql = xSql & " , 部門CD"
			End If
' Add -E- Rev 13.2.22
			xSql = xSql & "		, 納品日"
		End If
		
		'店舗別食材単位
		'==出力順:納品日店舗==
		If asstrRadData = "2" And asstrSort = "1" Then
			xSql = xSql & " ORDER BY"
			xSql = xSql & "		  納品日"
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 店舗CD"
' Add -S- Rev 13.2.22
			If agintNouhinFlg = 1 Then
				xSql = xSql & " , 部門CD"
			End If
' Add -E- Rev 13.2.22
			xSql = xSql & "		, 業者食材CD"
		End If
		'==出力順:店舗納品日==
		If asstrRadData = "2" And asstrSort = "2" Then
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       企業CD"
			xSql = xSql & "     , 店舗CD"
' Add -S- Rev 13.2.22
			If agintNouhinFlg = 1 Then
				xSql = xSql & " , 部門CD"
			End If
' Add -E- Rev 13.2.22
			xSql = xSql & "		, 納品日"
			xSql = xSql & "		, 業者食材CD"
		End If
		'==出力順:店舗食材納品日==
		If asstrRadData = "2" And asstrSort = "3" Then
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       企業CD"
			xSql = xSql & "     , 店舗CD"
' Add -S- Rev 13.2.22
			If agintNouhinFlg = 1 Then
				xSql = xSql & " , 部門CD"
			End If
' Add -E- Rev 13.2.22
			xSql = xSql & "		, 業者食材CD"
			xSql = xSql & "		, 納品日"
		End If
		
	Case "3" '食材単位
		xSql = ""
		xSql = xSql & "SELECT "
		xSql = xSql & "       納品日"
		xSql = xSql & "     , 業者食材CD"
		xSql = xSql & "     , 業者食材名称"
		xSql = xSql & "     , 規格"
		xSql = xSql & "     , 入数"
		xSql = xSql & "     , 発注単位"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , SUM(受注予定数量) "
' Add -S- Rev 13.2.22
		If agintTokusyuFlg = 1 Then
			xSql = xSql & " , 自社管理項目"
		End If
		If agintNouhinFlg = 1 Then
			xSql = xSql & " , 0"
			xSql = xSql & " , ''"
			xSql = xSql & " , ''"
			xSql = xSql & " , ''"
		End If
' Add -E- Rev 13.2.22
		xSql = xSql & "  FROM SVJ_受注予定照会"
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrDateTime & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "		  納品日"
		xSql = xSql & "		, 業者食材CD"
		xSql = xSql & "		, 業者食材名称"
		xSql = xSql & "		, 規格"
		xSql = xSql & "		, 入数"
		xSql = xSql & "		, 発注単位"
' Add -S- Rev 13.2.22
		If agintTokusyuFlg = 1 Then
			xSql = xSql & " , 自社管理項目"
		End If
' Add -E- Rev 13.2.22
		xSql = xSql & " ORDER BY"
		xSql = xSql & "		  納品日"
		xSql = xSql & "		, 業者食材CD"
    End Select  

	'SQL実行
	Select case cfMkArraySearchData(xSql,aglngTotalData,agstrTblData,False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afDownLoad(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr240")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Exit Function
	End Select
	
	'**CSVﾀﾞｳﾝﾛｰﾄﾞ関数呼出**	
	Call csDownLoad(apstrHeadder,agstrTblData,"受注予定",False,False)
	
	'正常終了
	afDownLoadByNohinbi = True
	
End Function
%>

