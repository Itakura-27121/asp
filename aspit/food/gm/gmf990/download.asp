<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : download.asp
'*  機能概要    : ダウンロード処理用
'*  備考        :
'*  更新履歴    : 2007/04/12 Rev 7.4.12 新規登録 by 山村
'*              : 2010/12/09 Rev 10.12.9 固定長ﾀﾞｳﾝﾛｰﾄﾞ機能追加　by 神田
'*              : Rev 12.6.27 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>ダウンロードデータ作成中</title>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
function ajDisable()
{
	parent.opener.frmDLInfo.btnDownload.disabled=false;
}
//-->
</script>
</head>

<%
'グローバルSession変数定義
Dim aplngKigyoCd				'所属企業コード
Dim apstrSession				'SESSIONID
'グローバルRequest変数定義
Dim apintPhase					'フェイズ
Dim apstrWkTime					'作成日時
Dim apstrCsvNm					'DLファイル名

	Call asMain()
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/04/12 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Session/Request変数取得
	aplngKigyoCd=Session("WK_ComCD")
	apstrSession=Session.SessionID
	apintPhase=Request("hidPhase")
	apstrWkTime=Request("hidWkTime")
	apstrCsvNm=Request("txtDLName")
	if apstrCsvNm="" then
		If Request("rdoFileType")="0" Then
			apstrCsvNm="tenpomenu"
		else
			apstrCsvNm="tenpomenubumon"
		End If
	end if
	
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML(99)
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．フェイズ毎主処理
	Select Case CInt(apintPhase)
	Case 2
		'exe処理が終了待ち合わせ
		If Not(afChkFile()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Case 3
		'CABファイルのダウンロード
		If Not(afCSVDL()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Case else
		'DL開始：SQL作成⇒exe開始⇒ファイル作成待ち
		If Not(asMakeDLSQL()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
		If Not(afExeKick()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
		Call asLoopHTML
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９．DB接続解除
	Call cfCloseDatabase
	
End Sub


Function asMakeDLSQL
'************************************************************************
'*  関数名      : Function asMakeDLSQL()
'*  版数        : 001
'*  機能概要    : ダウンロードファイル生成用SQL文の作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/04/12 Ver 001 版数を001とする  by 山村
'*　　　　　　　: 2010/12/09 Rev 10.12.9 固定長ﾀﾞｳﾝﾛｰﾄﾞ機能追加　by 神田
'*              : Rev 12.6.27 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql
Dim xDLKoumoku
Dim xDLPlusKoumoku
Dim xDLPlusKoumokuNm
Dim xTsuikaKomoku
Dim xTenpoKeyNo

Dim xResultFlg
Dim xCnt
Dim xField()
Dim xSum
Dim	xIdx		'ｶｳﾝﾀ
Dim aglngDataCnt
Dim agstrTblData()
Dim xSelect
Dim xWhere
Dim xGroup
Dim xLoopCnt
Dim xAvg
Dim xFlg
Dim xBumon
Dim xHed
Dim xKeyNm
Dim xOutputType

On Error Resume Next
	
	asMakeDLSQL=False
	
	apstrWkTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	select case Request("rdoOutputPtn")
	case "0"
		xTsuikaKomoku = ",TBL_ﾒｲﾝ.店舗CD"
		xDLPlusKoumokuNm=",店舗CD"
		xTenpoKeyNo=11
	case "1"
		xTsuikaKomoku = ",M_店舗.店舗名称"
		xDLPlusKoumokuNm=",店舗名称"
		xTenpoKeyNo=11
	case "2"
		xTsuikaKomoku = ",TBL_ﾒｲﾝ.店舗CD,M_店舗.店舗名称"
		xDLPlusKoumokuNm=",店舗CD,店舗名称"
		xTenpoKeyNo=12
	case else
		xTsuikaKomoku = ""
		xTenpoKeyNo=10
	end select
	
	if Request("rdoTuika")="1" then
	'店舗情報を項目として表示する場合
		xDLPlusKoumoku=xTsuikaKomoku
		xTsuikaKomoku=""
	else
		xDLPlusKoumokuNm=""
	end if
	
	if Request("rdoMarge")="1" then
		xKeyNm=",1 架空CD"
	else
		xKeyNm=",TBL_ﾒｲﾝ.店舗CD"
	end if
	
	if apstrCsvNm="tenpomenu" then
		xDLKoumoku="予約日,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,売価,原価,原価率,発注ﾘｰﾄﾞﾀｲﾑ,消費税区分" & xDLPlusKoumokuNm
		xSql = "SELECT 予約日,ﾒﾆｭｰ部門CD"
		If Cstr(Request("rdoOutputType")) = "1" Then
			xSql = xSql & ",right('00000000' + ﾒﾆｭｰCD,8) as ﾒﾆｭｰCD"
		else
			xSql = xSql & ",ﾒﾆｭｰCD"
		end if
		xSql = xSql & ",ﾒﾆｭｰ名称,売価,原価,原価率,発注ﾘｰﾄﾞﾀｲﾑ,消費税区分" & xDLPlusKoumoku & xKeyNm & xTsuikaKomoku & " FROM M_店舗ﾒﾆｭｰ TBL_ﾒｲﾝ"
		if Request("rdoOutputPtn")<>"0" then
			xSql = xSql & " LEFT JOIN M_店舗"
			xSql = xSql &   " ON TBL_ﾒｲﾝ.企業CD=M_店舗.企業CD"
			xSql = xSql &  " AND TBL_ﾒｲﾝ.店舗CD=M_店舗.店舗CD"
		end if
		xSql = xSql & " WHERE TBL_ﾒｲﾝ.企業CD=" & aplngKigyoCd
		xSql = xSql & " AND TBL_ﾒｲﾝ.店舗CD IN (" & Request("selctedTenpo") & ")"
		if Request("selYear")<>"" then
			xSql = xSql & " AND 予約日<='" & Request("selYear") & "/" & Request("selMonth") & "/" & Request("selDay") & "'"
			xSql = xSql & " AND 新予約日>'" & Request("selYear") & "/" & Request("selMonth") & "/" & Request("selDay") & "'"
			xSql = xSql & " AND 終了日>='" & Request("selYear") & "/" & Request("selMonth") & "/" & Request("selDay") & "'"
	'add sta Rev 10.12.9
		'固定長時はｼｽﾃﾑ日付で取得
		elseif Cstr(Request("rdoOutputType")) = "1" then
			xSql = xSql & " AND 予約日<='" & Format(now,"yyyy/mm/dd") & "'"
			xSql = xSql & " AND 新予約日>'" & Format(now,"yyyy/mm/dd") & "'"
			xSql = xSql & " AND 終了日>='" & Format(now,"yyyy/mm/dd") & "'"
	'add end Rev 10.12.9
		end if
	'add sta Rev 10.12.9
		'固定長時はﾒﾆｭｰCDは3072まで
		If Cstr(Request("rdoOutputType")) = "1" Then
			xSql = xSql & " AND DATALENGTH(ﾒﾆｭｰCD) <= 4"
			xSql = xSql & " AND isnumeric(ﾒﾆｭｰCD) = 1"
			xSql = xSql & " AND right('0000' + ﾒﾆｭｰCD,4) >='0001'"
			xSql = xSql & " AND right('0000' + ﾒﾆｭｰCD,4) <='3072'"
		End If
	'add end Rev 10.12.9
		if Request("rdoMarge")="0" then
			xSql = xSql & " UNION ALL"
		else
			xSql = xSql & " UNION"
		end if
		xSql = xSql & " SELECT 新予約日,新ﾒﾆｭｰ部門CD"
		If Cstr(Request("rdoOutputType")) = "1" Then
			xSql = xSql & ",right('00000000' + ﾒﾆｭｰCD,8) as ﾒﾆｭｰCD"
		else
			xSql = xSql & ",ﾒﾆｭｰCD"
		end if
		xSql = xSql & ",新ﾒﾆｭｰ名称,新売価,新原価,新原価率,新発注ﾘｰﾄﾞﾀｲﾑ,新消費税区分" & xDLPlusKoumoku & xKeyNm & xTsuikaKomoku & " FROM M_店舗ﾒﾆｭｰ TBL_ﾒｲﾝ"
		if Request("rdoOutputPtn")<>"0" then
			xSql = xSql & " LEFT JOIN M_店舗"
			xSql = xSql &   " ON TBL_ﾒｲﾝ.企業CD=M_店舗.企業CD"
			xSql = xSql &  " AND TBL_ﾒｲﾝ.店舗CD=M_店舗.店舗CD"
		end if
		xSql = xSql & " WHERE TBL_ﾒｲﾝ.企業CD=" & aplngKigyoCd
		xSql = xSql & " AND TBL_ﾒｲﾝ.店舗CD IN (" & Request("selctedTenpo") & ")"
		xSql = xSql & " AND 新予約日<>'9999/99/99'"
		if Request("selYear")<>"" then
			xSql = xSql & " AND 新予約日<='" & Request("selYear") & "/" & Request("selMonth") & "/" & Request("selDay") & "'"
			xSql = xSql & " AND 終了日>='" & Request("selYear") & "/" & Request("selMonth") & "/" & Request("selDay") & "'"
	'add sta Rev 10.12.9
		'固定長時はｼｽﾃﾑ日付で取得
		elseif Cstr(Request("rdoOutputType")) = "1" then
			xSql = xSql & " AND 新予約日<='" & Format(now,"yyyy/mm/dd") & "'"
			xSql = xSql & " AND 終了日>='" & Format(now,"yyyy/mm/dd") & "'"
	'add end Rev 10.12.9
		end if
	'add sta Rev 10.12.9
		'固定長時はﾒﾆｭｰCDは3072まで
		If Cstr(Request("rdoOutputType")) = "1" Then
			xSql = xSql & " AND DATALENGTH(ﾒﾆｭｰCD) <= 4"
			xSql = xSql & " AND isnumeric(ﾒﾆｭｰCD) = 1"
			xSql = xSql & " AND right('0000' + ﾒﾆｭｰCD,4) >='0001'"
			xSql = xSql & " AND right('0000' + ﾒﾆｭｰCD,4) <='3072'"
		End If
	'add end Rev 10.12.9
		xSql = xSql & " ORDER BY"
		if Request("txtSort1")>Request("txtSort2") then
			if Request("txtSort2")>Request("txtSort3") then
				xSql = xSql & " 3,2," & xTenpoKeyNo
			elseif Request("txtSort1")>Request("txtSort3") then
				xSql = xSql & " 2,3," & xTenpoKeyNo
			else
				xSql = xSql & " 2," & xTenpoKeyNo & ",3"
			end if
		else
			if Request("txtSort2")<Request("txtSort3") then
				xSql = xSql & " " & xTenpoKeyNo & ",2,3"
			elseif Request("txtSort1")>Request("txtSort3") then
				xSql = xSql & " 3," & xTenpoKeyNo & ",2"
			else
				xSql = xSql & " " & xTenpoKeyNo & ",3,2"
			end if
		end if
		xSql = xSql & ",1"
		
	else
		xDLKoumoku="ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD" & xDLPlusKoumokuNm
		xSql = "SELECT ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD" & xDLPlusKoumoku & xKeyNm & xTsuikaKomoku & " FROM M_店舗ﾒﾆｭｰ部門 TBL_ﾒｲﾝ"
		if Request("rdoOutputPtn")<>"0" then
			xSql = xSql & " LEFT JOIN M_店舗"
			xSql = xSql &   " ON TBL_ﾒｲﾝ.企業CD=M_店舗.企業CD"
			xSql = xSql &  " AND TBL_ﾒｲﾝ.店舗CD=M_店舗.店舗CD"
		end if
		xSql = xSql & " WHERE TBL_ﾒｲﾝ.企業CD=" & aplngKigyoCd
		xSql = xSql & " AND TBL_ﾒｲﾝ.店舗CD IN (" & Request("selctedTenpo") & ")"
		if Request("rdoMarge")="1" then
			xSql = xSql & " GROUP BY " & xDLKoumoku 
		end if
		xSql = xSql & " ORDER BY"
		if Request("txtSort1")>Request("txtSort2") then
			xSql = xSql & " 1,4"
		else
			xSql = xSql & " 4,1"
		end if
	end if

	xSql = replace(xSql,"'","$")

'add sta Rev 10.12.9
	'固定長時、ﾍｯﾀﾞｰの表示・非表示制御
	If Cstr(Request("rdoOutputType")) = "1" Then
		If Cstr(Request("rdoHeaderType")) = "1" Then
			'非表示の場合、選択項目を空文字に
			xDLKoumoku = ""
		Else
			'表示の場合
			xDLKoumoku = "企業CD,店舗CD,予約日,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,売価,原価,原価率,発注ﾘｰﾄﾞﾀｲﾑ,消費税区分,備考"
		End If
	End If

	If Request("rdoOutputType") <> "" Then
		xOutputType = Trim(Request("rdoOutputType"))
	Else
		xOutputType = 0
	End If
'add end Rev 10.12.9

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．WM_CSVﾀﾞｳﾝﾛｰﾄﾞへの格納
	xStr = "INSERT INTO WM_CSVﾀﾞｳﾝﾛｰﾄﾞ " & _
		   "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目,ﾍｯﾀﾞ出力区分,ﾌｧｲﾙ出力形式) VALUES " & _
		   "('" & apstrSession & "','" & apstrWkTime & "','" & xSql & "'" & _
		   "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & xDLKoumoku & "',1," & xOutputType & ")"
	
	objConn.execute xStr
	
	If err<>0 Then
		call csOutputLogTxt(err.number, "asMakeDLSQL(download.asp):" & err.Description, "Error","gmf990")
		Call asErrorHTML(99)
		Exit Function
	End If
	
	asMakeDLSQL=True
	
End Function

Function afExeKick()
'************************************************************************
'*  関数名      : Function afExeKick()
'*  版数        : 001
'*  機能概要    : exe起動
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/04/12 Ver 001 版数を001とする  by 山村
'*　　　　　　　: 2010/12/09 Rev 10.12.9 Exe起動時引数に出力形式(0:CSV or 1:固定長)を追加　by 神田
'************************************************************************
Dim wshShell		'オブジェクト
Dim xCommand

	afExeKick = False
	
	xCommand = right("00000000000000000000" & session.SessionID,20)	'セッションID
	xCommand = xCommand & apstrWkTime					'更新日付
	
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gmf510.exe " & xCommand & ASPIT_TYPE
	Set wshShell=Nothing
	
	afExeKick = True
	
End Function

Function afChkFile()
'************************************************************************
'*  関数名      : Function afChkFile()
'*  版数        : 001
'*  機能概要    : exe処理が終了したかどうか確認する
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/04/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp()
Dim xCnt
Dim xSql

	afChkFile = False
	
	xSql = "SELECT 処理ﾌﾗｸﾞ FROM WM_CSVﾀﾞｳﾝﾛｰﾄﾞ"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSession & "' AND 作成日時 = '" & Request("hidWkTime") & "'"
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Case SQL_NG
		call csOutputLogTxt(err.number, "afChkFile(download.asp):" & err.Description, "Error","gmf990")
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_DEL,SQL_DATA_NONE
		Call asErrorHTML(2)
		Exit Function
	End Select
	Select Case CInt(xTemp(0,0))
	Case 0
		'処理ﾌﾗｸﾞ=0は処理中
		Call asLoopHTML
	Case Else
		'処理ﾌﾗｸﾞ=1は正常終了⇒フェイズ3（CABファイルDL）
		'処理ﾌﾗｸﾞ=0,1以外はエラー
		Call asErrorHTML(CInt(xTemp(0,0)))
	End Select
	
	afChkFile = True
	
End Function

Function afCSVDL()
'************************************************************************
'*  関数名      : Function afCSVDL()
'*  版数        : 001
'*  機能概要    : CABファイルのダウンロード
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/04/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xPath
Dim FileNm
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject

	xPath=CCur(apstrSession) & Replace(Replace(Replace(apstrWkTime,"/",""),":","")," ","")
	xPath = "c:\tempcab\" & xPath & "\"
	FileNm = apstrCsvNm & ".cab"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	If not FSO.FileExists(xPath & FileNm) Then
		afCSVDL = False
		call csOutputLogTxt(err.number, "afCSVDL(download.asp):" & err.Description, "Error","gmf990")
		Call asErrorHTML(3)
		Exit Function
	End If
	
	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(xPath & FileNm)
	
	Response.Buffer = TRUE
	Response.Clear
	
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	Response.AddHeader "content-disposition", "inline;filename="& FileNm
	Response.BinaryWrite Buffer
	FSO.deleteFile xPath & FileNm
	FSO.deletefolder left(xPath,len(xPath)-1)
	set objBASP=nothing
	Response.Flush 
	
	set FSO = nothing
	Response.Clear
	
	afCSVDL = True
	
End Function

Sub asLoopHTML()
'************************************************************************
'*  関数名      : Sub asLoopHTML()
'*  版数        : 001
'*  機能概要    : ファイル作成待ち
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/04/12 Ver 001 版数を001とする  by 山村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
	
%>
<body>
	<META HTTP-EQUIV="Refresh" CONTENT="10;URL=download.asp?hidPhase=2&hidWkTime=<%=apstrWkTime%>&txtDLName=<%=apstrCsvNm%>">
	<table WIDTH="100%" HEIGHT="100%">
	<tr VALIGN="middle">
		<td ALIGN="center">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0"
		 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="40px" VALIGN="middle">
			<td nowrap WIDTH="300px" ALIGN="center">
				<font color="red">
					<b><marquee>＜只今、対象データの圧縮ファイルを作成中です。しばらくお待ち下さい。＞</marquee></b>
				</font>
			</td>
		</tr>
		</table>
		</td>
	</tr>
	</table>
</body>
<%
End Sub

Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名      : Sub asErrorHTML(pErr)
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : pErr :エラーの種類
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/04/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ
Dim xOnload
	
	xOnload=""
	'エラー分別
	Select Case CInt(pErr)
	Case 1
		xMsg = "圧縮ファイルの作成が正常に終了しました"
		xOnload="frmDL.submit();"
	Case 3
		xMsg = "対象データがありませんでした"
	Case 2
		xMsg = "処理がタイムアウトになりました<br>対象データが多すぎる可能性があります<br>条件を絞り込んで再度実行してください"
	Case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	Case Else
		xMsg = "データの作成に失敗しました<br>時間をおいて再度実行してください"
	End Select
	
%>
<body onload="<%=xOnload%>" onunload="ajDisable();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = xMsg %><strong></font>
			<br><br>
			<input type="button" name="btnClose" value="閉じる" onclick="window.close();">
			<form name="frmDL" action="download.asp" target="_self" method="POST" onsubmit="return false" >
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
				<input type="hidden" name="txtDLName" value="<%=apstrCsvNm%>">
			</form>
		</td>
	</tr>
	</table>
	</center>
</body>
</html>
	
<%
End Sub
%>
