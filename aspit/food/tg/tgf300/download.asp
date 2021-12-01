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
'*  ファイル名  : meisai.asp
'*  機能概要    : 検索条件を表示
'*  備考        :
'*  更新履歴    : 2005/10/24 Rev 5.10.27 by 安倍 新規作成
'*              : 2005/12/09 Rev 5.12.9 by 安倍 ﾋﾟｯｷﾝｸﾞ日追加対応
'*              : 2005/12/12 Rev 5.12.9 by 安倍 振替元/先マージ機能追加対応
'*              : Rev 13.11.08 検索部に配送ﾊﾟﾀｰﾝ追加 by minenaga
'*              : Rev 14.02.21 新受発注移行判定追加 by Uchida
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<title>振替実績ダウンロードデータ作成中</title>
<script Language="JavaScript">
<!--
    //ブラウザの戻るボタンを無効化
    history.forward();

    function ajDisable() {
        parent.opener.frmDL.btnDL[0].disabled = false;
        parent.opener.frmDL.btnDL[1].disabled = false;
    }
//-->
</script>
</head>

<%
'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim apintComType				'ComType(ログイン情報 3:本部,4:店舗)
Dim apintPhase					'ﾌｪｰｽﾞ
Dim apstrKoumoku()				'DL項目
Dim apstrSession				'SESSIONID
Dim apstrWkTime					'作成日時
Dim apstrCsvNm					'DLファイル名
Dim apDmyTbl					'ダミーテーブルクエリ
'' add-sta 2005/12/12 by Abe
Dim xCount
Dim xDLKoumoku
'' add-end 2005/12/12 by Abe
Dim apintHaisoBumonFlg          'ログイン店舗が配送部門かのフラグ

'' add-sta 2005/12/12 by Abe
Const MARGE_MOTO_PLUS = 0		' 振替元にマージ時の振替元クエリ作成
Const MARGE_MOTO_MINUS = 1		' 振替元にマージ時の振替先クエリ作成
Const MARGE_SAKI_PLUS = 2		' 振替先マージ時の振替先クエリ作成
Const MARGE_SAKI_MINUS = 3		' 振替先にマージ時の振替元クエリ作成
'' add-end 2005/12/12 by Abe

	if cfSessionChk then 
		'データベース接続
		if cfConnectDatabase then
			call asMain()
			call cfCloseDatabase
		else
			call asErrorHTML(99)
		end if
	end if
	
Sub asMain()

    Dim xSql
    Dim xRet

	aplngKigyoCd=Session("WK_ComCD")
	aplngTenpoCd=Session("WK_BrcCD")
	apstrSession=Session.SessionID
	apintComType=Session("Wk_ComType")
	apintPhase=Request("hidPhase")
	apstrWkTime=Request("hidWkTime")
	apstrCsvNm=Replace(Replace(Request("txtDLName"),"'",""),"""","")
	
    If apintComType = 4 Then
	    '店舗ログイン時、ログイン店舗が配送部門か判定
	    xSql = "SELECT TOP 1 * " 
	    xSql = xSql & " FROM [M_店舗]"
	    xSql = xSql & " WHERE [企業CD] = " & aplngKigyoCd
	    xSql = xSql & "   AND [店舗CD] = " & aplngTenpoCd
	    xSql = xSql & "   AND [店舗区分] = 2 "

	    Select Case cfGetSearchData(xSql,xRet,false)
	    Case SQL_NG
	    'ｴﾗｰ
		    exit sub
	    Case SQL_DATA_NONE
	    '検索ﾃﾞｰﾀ無し
	        '通常店舗
		    apintHaisoBumonFlg = 0
	    Case SQL_SUCCESS
	        '配送部門
		    apintHaisoBumonFlg = 1
	    End Select
	Else
	    apintHaisoBumonFlg = 0
	End If
	
	if apstrCsvNm="" then
		apstrCsvNm="振替実績F"
	end if
	select case cint(apintPhase)
	case 1
		if Not(asMakeDLSQL()) then exit sub
		if Not(afExeKick()) then exit sub
		call asLoopHTML
	case 2
		if Not(afChkFile()) then exit sub
	case 3
		if Not(afCSVDL()) then exit sub
	end select
	
end sub


function asMakeDLSQL
'************************************************************************
'*  関数名　　: asMakeDLSQL
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/10/25 Rev 5.10.27 by 安倍 新規作成
'*            : Rev 13.11.08 検索部に配送ﾊﾟﾀｰﾝ追加 by minenaga
'*            : Rev 14.02.21 新受発注移行判定追加 by Uchida
'************************************************************************
Dim xResultFlg
Dim xCnt
Dim xField()
Dim xSum
Dim	xIdx		'ｶｳﾝﾀ
Dim aglngDataCnt
Dim agstrTblData()
Dim xGroup
Dim xSql
Dim xLoopCnt
Dim xAvg
Dim xFlg
Dim xWhere
Dim xBumon

	on error resume next
	
	asMakeDLSQL=false
	
	apstrWkTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	' CSV出力する項目名を取得
''	xSql = "SELECT dbo.syscolumns.name,dbo.syscolumns.colorder "
''	xSql = xSql & "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON "
''	xSql = xSql & "dbo.sysobjects.id=dbo.syscolumns.id "
''	xSql = xSql & "WHERE dbo.sysobjects.name= 'M_振替実績DL管理' "
''	xSql = xSql & "AND dbo.syscolumns.colorder IN (" & Request("chkKoumoku") & ") "
''	xSql = xSql & "ORDER BY dbo.syscolumns.colorder"
	xSql = "SELECT DL項目名, 表示順位 FROM M_振替実績DL管理 "
	xSql = xSql & " WHERE 表示順位 IN (" & Request("chkKoumoku") & ") "
	xSql = xSql & " ORDER BY 表示順位 "

	'検索データの取得
	xResultFlg = cfMkArraySearchData(xSql,xCnt,xField,false)
	if xResultFlg <> SQL_SUCCESS then
		exit function
	end if
	xSum = Split(Request("hidSum"),",")
	xAvg = Split(Request("hidAvg"),",")
	'SQL文作成
	xSql = ""
	xGroup = ""
	xIdx = 0

	Do until xIdx > xCnt - 1
		if xSql <> "" then
			xSql = xSql & ","
		end if
		xFlg=0
		if Request("hidSum")<>"" then
			for xLoopCnt=0 to ubound(xSum)
				if cint(xSum(xLoopCnt))=cint(xField(1,xIdx)) then
				'集計項目
					xSql = xSql & "SUM(" & xField(0,xIdx) & ")"
					xFlg=1
					exit for
				end if
			next
		end if
		' 集計対象の項目ならばクエリを集計方法に合わせて変更する
		if Request("hidAvg")<>"" then
			for xLoopCnt=0 to ubound(xAvg)
				if cint(xAvg(xLoopCnt))=cint(xField(1,xIdx)) then
				'集計項目
					select case Request("rdoAvg")
					case 0
						exit for
'' 平均は出力対象として画面にないのでコメントアウトしておきます
''					case 1
''						xSql = xSql & "AVG(" & xField(0,xIdx) & ")"
					case 2
						xSql = xSql & "MAX(" & xField(0,xIdx) & ")"
					case 3
						xSql = xSql & "MIN(" & xField(0,xIdx) & ")"
					end select
					xFlg=1
					exit for
				end if
			next
		end if

		' 集計対象項目があるならばGroup by 対象にする
		if xFlg<>1 then
			xSql = xSql & xField(0,xIdx)
			if xGroup <> "" then
				xGroup= xGroup & ","
			end if
			xGroup = xGroup & xField(0,xIdx)
		end if
		xDLKoumoku= xDLKoumoku & "," & xField(0,xIdx)
		xIdx = xIdx + 1
	loop
	
	if xGroup<>"" then
		xGroup = " GROUP BY " & xGroup 
	end if
	
	'検索条件クエリ作成
	'日付
'' chg-sta 2005/12/09 by Abe
	If CLng(Request("hidTaisyoDate")) = 0 Then
		xWhere = " AND 振替日 >= '" & request("hidFromDate") & "'"
		xWhere = xWhere & " AND 振替日 <= '" & request("hidToDate") & "'"
	Else
		xWhere = " AND ﾋﾟｯｷﾝｸﾞ日 >= '" & request("hidFromDate") & "'"
		xWhere = xWhere & " AND ﾋﾟｯｷﾝｸﾞ日 <= '" & request("hidToDate") & "'"
	End If
''	xWhere = " AND 振替日 >= '" & request("hidFromDate") & "'"
''	xWhere = xWhere & " AND 振替日 <= '" & request("hidToDate") & "'"
'' chg-end 2005/12/09 by Abe
	'対象区分
	Select Case Request("hidTaisyoKbn")
		Case "1"		' 発注分指定
			xWhere = xWhere & " AND 発注日 <> '' "
		Case "2"		' 振替入力分
			xWhere = xWhere & " AND (発注日 = '' OR 発注日 IS NULL) "
		Case "3"		' 管理番号入力分
			xWhere = xWhere & " AND 管理番号 <> 0"
	End Select

	'振替元地区
	If Left(request("selChikuMoto"),8) <> "NOSELECT" Then
		xWhere = xWhere & " AND 振替元地区CD IN (" & request("selChikuMoto") & ")"
	End If

	'振替先地区
	If Left(request("selChikuSaki"),8) <> "NOSELECT" Then
		xWhere = xWhere & " AND 振替先地区CD IN (" & request("selChikuSaki") & ")"
	End If

	'振替元業態
	if left(request("selGyotaiMoto"),8)<>"NOSELECT" then
		xWhere = xWhere & " AND 振替元業態CD IN (" & request("selGyotaiMoto") & ")"
	end if

	'振替先業態
	if left(request("selGyotaiSaki"),8)<>"NOSELECT" then
		xWhere = xWhere & " AND 振替先業態CD IN (" & request("selGyotaiSaki") & ")"
	end if

	'振替元店舗
	if left(request("selTenpoMoto"),8)<>"NOSELECT" then
		xWhere = xWhere & " AND 振替元店舗CD IN (" & request("selTenpoMoto") & ")"
	end if

	'振替先店舗
	if left(request("selTenpoSaki"),8)<>"NOSELECT" then
		xWhere = xWhere & " AND 振替先店舗CD IN (" & request("selTenpoSaki") & ")"
	end if
	
' add-sta 2014/02/21 新受発注移行判定追加 by Uchida
    '新受発注に移行している企業のみ
    If Cstr(request("hidIkoCompFlg")) = "1" then
	    ' Rev 13.11.08 配送ﾊﾟﾀｰﾝCDを追加 by minenaga
	    '配送ﾊﾟﾀｰﾝCD
	    if Cstr(request("selHaisoPattern")) = "0" then
	        xWhere = xWhere & " AND ( 配送ﾊﾟﾀｰﾝCD IS NULL OR 配送ﾊﾟﾀｰﾝCD = 0 ) "
	    elseif left(request("selHaisoPattern"),8)<>"NOSELECT" AND Cstr(request("selHaisoPattern")) <> "NODATA" then
		    xWhere = xWhere & " AND 配送ﾊﾟﾀｰﾝCD = " & request("selHaisoPattern") & " "
	    end if
    End If	
' add-end 2014/02/21 新受発注移行判定追加 by Uchida

	'振替元部門
	if left(request("selBumonMoto"),8)<>"NOSELECT" then
		xBumon = Split(Request("selBumonMoto"),",")
		xWhere = xWhere & " AND LEFT('000'+CONVERT(VARCHAR,振替元部門CD),4) + 振替元部門名称 IN ("
		for xIdx=0 to ubound(xBumon)
			if xIdx<>0 then
				xWhere = xWhere & ","
			end if
			xWhere = xWhere & "'" & Trim(xBumon(xIdx)) & "'"
		next
		xWhere = xWhere & ")"
	end if

	'振替先部門
	if left(request("selBumonSaki"),8)<>"NOSELECT" then
		xBumon = Split(Request("selBumonSaki"),",")
		xWhere = xWhere & " AND LEFT('000'+CONVERT(VARCHAR,振替先部門CD),4) + 振替先部門名称 IN ("
		for xIdx=0 to ubound(xBumon)
			if xIdx<>0 then
				xWhere = xWhere & ","
			end if
			xWhere = xWhere & "'" & Trim(xBumon(xIdx)) & "'"
		next
		xWhere = xWhere & ")"
	end if

	'科目CD
	if left(request("selKamoku"),8)<>"NOSELECT" then
		xWhere = xWhere & " AND 科目CD IN (" & request("selKamoku") & ")"
	end if

	'分類CD
	if left(request("selDBunrui"),8)<>"NOSELECT" then
		xWhere = xWhere & " AND CONVERT(varchar,大分類CD)+RIGHT('000'+CONVERT(varchar,中分類CD),4)"
		xWhere = xWhere & " IN (" & request("selDBunrui") & ")"
	end if

	'食材CDFrom
	if request("txtSyokuFrom")<>"" then
		xWhere = xWhere & " AND 企業食材CD >='" & request("txtSyokuFrom") & "'"
	end if

	'食材CDTo
	if request("txtSyokuTo")<>"" then
		xWhere = xWhere & " AND 企業食材CD <='" & request("txtSyokuTo") & "'"
	end if

	'食材名称
	if request("txtSyokuNm")<>"" then
		xWhere = xWhere & " AND 企業食材名称 LIKE '%" & request("txtSyokuNm") & "%'"
	end if
	
	' 管理番号 from
	If Request("txtKanriNumberFrom") <> "" Then
		xWhere = xWhere & " AND 管理番号 >= '" & Request("txtKanriNumberFrom") & "' "
	End If

	' 管理番号 to
	If Request("txtKanriNumberTo") <> "" Then
		xWhere = xWhere & " AND 管理番号 <= '" & Request("txtKanriNumberTo") & "' "
	End If

'' chg-sta 2005/12/12 by Abe
	xCount = 0
	' 検索用クエリをクエリバッファテーブルに登録
	xStr = "insert into WM_CSVﾀﾞｳﾝﾛｰﾄﾞ "
	xStr = xStr & "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目,ID) VALUES "
	xStr = xStr & " ('" & apstrSession & "','" & apstrWkTime & "',"
	xStr = xStr & " 'select " & Replace(xSql, "'", "$") & " from ('"
	xStr = xStr & "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & mid(xDLKoumoku,2) & "'," & xCount & ")"
	objConn.execute xStr
	If Err <> 0 Then
		Call asErrorHTML(99)
		Exit Function
	End If
	xCount = xCount + 1

	' ダミーテーブル部クエリをクエリバッファに登録
	If afCreateDmyTable = False Then
		Call asErrorHTML(99)
		Exit Function
	End If

	xStr = "insert into WM_CSVﾀﾞｳﾝﾛｰﾄﾞ "
	xStr = xStr & "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目,ID) VALUES "
	xStr = xStr & " ('" & apstrSession & "','" & apstrWkTime & "',"
	xStr = xStr & " ') W_DMY_TBL where 企業CD = " & aplngKigyoCd & Replace(xWhere, "'", "$") & Replace(xGroup, "'", "$") & "'"
	xStr = xStr & "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & mid(xDLKoumoku,2) & "'," & xCount & ")"
	objConn.execute xStr
	If Err <> 0 Then
		Call asErrorHTML(99)
		Exit Function
	End If

''	' ダミーテーブル作成
''	Call asCreateDmyTable
''
''	'最終的な検索クエリを生成
''	xSql = "SELECT " & xSql & " FROM (" & apDmyTbl & ") W_DMY_TBL "
''	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd & xWhere & xGroup
''
''	xSql = replace(xSql,"'","$")
''	
''	xStr = "INSERT INTO WM_CSVﾀﾞｳﾝﾛｰﾄﾞ " & _
''		   "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目) VALUES " & _
''		   "('" & apstrSession & "','" & apstrWkTime & "','" & xSql & "'" & _
''		   "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & mid(xDLKoumoku,2) & "')"
''	
''	objConn.execute xStr

''	if err<>0 then
''		call asErrorHTML(99)
''		exit function
''	end if
'' chg-end 2005/12/12 by Abe
	
	asMakeDLSQL=true
	
end function

function afExeKick()
'************************************************************************
'*  関数名　　: afExeKick 
'*  版数　　　: 001
'*  機能概要　: Exe起動
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/10/25 Rev 5.10.25 by 安倍 新規作成
'************************************************************************
Dim wshShell		'オブジェクト
Dim xCommand	

	afExeKick = false
	
	xCommand = right("00000000000000000000" & session.SessionID,20)	'セッションID
	xCommand = xCommand & apstrWkTime					'更新日付

	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gmf510.exe " & xCommand & ASPIT_TYPE
	Set wshShell=Nothing
	
	afExeKick = true
	
end function

function afChkFile()
'************************************************************************
'*  関数名　　: afChkFile 
'*  版数　　　: 001
'*  機能概要　: exe処理が終了したかどうか確認する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/10/25 Rev 5.10.25 by 安倍 新規作成
'************************************************************************
Dim xTemp()
Dim xCnt
Dim xSql

	afChkFile = false
	
	xSql = "SELECT 処理ﾌﾗｸﾞ FROM WM_CSVﾀﾞｳﾝﾛｰﾄﾞ WHERE SESSIONID = '" & apstrSession & "' AND 作成日時 = '" & Request("hidWkTime") & "'"
	'検索データの取得
	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		call asErrorHTML(99)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asErrorHTML(2)
		exit function
	end select
	select case cint(xTemp(0,0))
	case 0
		call asLoopHTML
	case else
		call asErrorHTML(cint(xTemp(0,0)))
	end select
	
	afChkFile = true
	
end function

function afCSVDL()
'************************************************************************
'*  関数名      : afCSVDL 
'*  機能概要    : CABファイルのダウンロード
'*  引数        : 無し
'*  戻り値      : ダウンロード成否
'*  備考        :
'*  更新履歴    : 2005/10/25 Rev 5.10.25 by 安倍 新規作成
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
Dim xPath
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject
Dim xFilePath

	xPath=ccur(apstrSession) & Replace(Replace(Replace(apstrWkTime,"/",""),":","")," ","")
	ReadDirectory = "c:\tempcab\" & xPath & "\"
	FileNm = apstrCsvNm & ".cab"
    xFilePath = ReadDirectory & FileNm
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
    'Call csOutputLogTxt(Err.Number, "afCSVDL(download.asp) " & Err.Description & "：xFilePath=" & xFilePath, "Debug", SESSION("PROCID"))
	if not FSO.FileExists(xFilePath) then
		afCSVDL = false
		call asErrorHTML(3)
		exit function
	end if
	
	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(xFilePath)
	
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
	FSO.deleteFile xFilePath
	FSO.deletefolder left(ReadDirectory,len(ReadDirectory)-1)
	set objBASP=nothing
	Response.Flush 
	
	set FSO = nothing
	Response.Clear 
	
	afCSVDL = true
	
end function

Sub asLoopHTML()
'************************************************************************
'*  関数名      : asLoopHTML 
'*  機能概要    : ファイル作成待ち
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2005/10/25 Rev 5.10.25 by 安倍 新規作成
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
	
%>
<body>
	<META HTTP-EQUIV="Refresh" CONTENT="10;URL=download.asp?hidPhase=2&hidWkTime=<%=apstrWkTime%>&txtDLName=<%=apstrCsvNm%>">
	<table height=100% width=100%><tr valign="middle"><td align="center">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" 
		bordercolor=<% = GG_TABLE_BORDERCOLOR %> bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %>>
		<tr height="40px" valign="middle" bgcolor="<% = GG_TABLE_FIELD %>">
			<td nowrap WIDTH="300px" ALIGN="center">
				<font color="red"><b><marquee>＜只今、対象データの圧縮ファイルを作成中です。しばらくお待ち下さい。＞</marquee></b></font>
			</td></tr>
		</table>
	</td></tr>
	</table>
</body>
<%
end Sub

Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(pErr) 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pErr :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/10/25 Rev 5.10.25 by 安倍 新規作成
'************************************************************************
Dim xMsg  'エラーメッセージ
Dim xOnload
	
	xOnload=""
	'エラー分別
	select case cint(pErr)
	case 1
		xMsg = "圧縮ファイルの作成が正常に終了しました"
		xOnload="frmDL.submit();"
	case 3
		xMsg = "対象データがありませんでした"
	case 2
		xMsg = "処理がタイムアウトになりました<br>対象データが多すぎる可能性があります。条件を絞り込んで再度実行してください"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case else
		xMsg = "データの作成に失敗しました<br>時間をおいて再度実行してください"
	end select
	
%>
<body onload="<%=xOnload%>" onunload="ajDisable();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = xMsg %><strong></font>
		<br><br>
		<input type="button" name="btnClose" value="閉じる" onclick="window.close();">
		<form name="frmDL" action="download.asp" target="_self" method="POST" onsubmit="return false" >
			<input type="hidden" name="hidPhase" value="3">
			<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
			<input type="hidden" name="txtDLName" value="<%=apstrCsvNm%>">
		</form>
	</td></tr>
	</table>
	
	</center>

</body>
</html>
	
<%
end sub
%>

<%
Function afCreateDmyTable()
'************************************************************************
'*  関数名　　: afCreateDmyTable
'*  版数　　　: 001
'*  機能概要　: CSV出力データ取得用テーブル作成クエリ文字列を生成
'*  引数　　　: なし
'*  戻り値　　: True: 正常  False: 異常
'*  備考　　　:
'*  更新履歴　: 2005/10/26 Rev 5.10.25 by 安倍 新規作成
'*            : 2005/12/09 Rev 5.12.9 by 安倍 ﾋﾟｯｷﾝｸﾞ日追加対応
'*            : 2005/12/12 Rev 5.12.9 by 安倍 振替元/先マージ機能追加対応
'************************************************************************
	afCreateDmyTable = False

	apDmyTbl = ""
	xStr = ""

	If CLng(Request("hidMargeKbn")) = 0 Then
		' マージ無しの場合
		Call asCreateDmyQuery(MARGE_MOTO_PLUS)

		' 作成したクエリをクエリバッファに保存
		xStr = "insert into WM_CSVﾀﾞｳﾝﾛｰﾄﾞ "
		xStr = xStr & "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目,ID) VALUES "
		xStr = xStr & " ('" & apstrSession & "','" & apstrWkTime & "',"
		xStr = xStr & " '" & Replace(apDmyTbl, "'", "$") & "'"
		xStr = xStr & "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & mid(xDLKoumoku,2) & "'," & xCount & ")"
		objConn.execute xStr
		If Err <> 0 Then
			Exit Function
		End If
		xCount = xCount + 1
	Else
		If CLng(Request("hidMargeKbn")) = 1 Then
			' 振替元にマージの場合
			Call asCreateDmyQuery(MARGE_MOTO_PLUS)
			' 作成したクエリをクエリバッファに保存
			xStr = "insert into WM_CSVﾀﾞｳﾝﾛｰﾄﾞ "
			xStr = xStr & "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目,ID) VALUES "
			xStr = xStr & " ('" & apstrSession & "','" & apstrWkTime & "',"
			xStr = xStr & " '" & Replace(apDmyTbl, "'", "$") & "'"
			xStr = xStr & "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & mid(xDLKoumoku,2) & "'," & xCount & ")"
			objConn.execute xStr
			If Err <> 0 Then
				Exit Function
			End If
			xCount = xCount + 1

			apDmyTbl = " UNION ALL "
			Call asCreateDmyQuery(MARGE_MOTO_MINUS)
			' 作成したクエリをクエリバッファに保存
			xStr = "insert into WM_CSVﾀﾞｳﾝﾛｰﾄﾞ "
			xStr = xStr & "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目,ID) VALUES "
			xStr = xStr & " ('" & apstrSession & "','" & apstrWkTime & "',"
			xStr = xStr & " '" & Replace(apDmyTbl, "'", "$") & "'"
			xStr = xStr & "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & mid(xDLKoumoku,2) & "'," & xCount & ")"
			objConn.execute xStr
			If Err <> 0 Then
				Exit Function
			End If
			xCount = xCount + 1
		Else
			' 振替先にマージの場合
			Call asCreateDmyQuery(MARGE_SAKI_PLUS)
			' 作成したクエリをクエリバッファに保存
			xStr = "insert into WM_CSVﾀﾞｳﾝﾛｰﾄﾞ "
			xStr = xStr & "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目,ID) VALUES "
			xStr = xStr & " ('" & apstrSession & "','" & apstrWkTime & "',"
			xStr = xStr & " '" & Replace(apDmyTbl, "'", "$") & "'"
			xStr = xStr & "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & mid(xDLKoumoku,2) & "'," & xCount & ")"
			objConn.execute xStr
			If Err <> 0 Then
				Exit Function
			End If
			xCount = xCount + 1

			apDmyTbl = " UNION ALL "
			Call asCreateDmyQuery(MARGE_SAKI_MINUS)
			' 作成したクエリをクエリバッファに保存
			xStr = "insert into WM_CSVﾀﾞｳﾝﾛｰﾄﾞ "
			xStr = xStr & "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目,ID) VALUES "
			xStr = xStr & " ('" & apstrSession & "','" & apstrWkTime & "',"
			xStr = xStr & " '" & Replace(apDmyTbl, "'", "$") & "'"
			xStr = xStr & "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & mid(xDLKoumoku,2) & "'," & xCount & ")"
			objConn.execute xStr
			If Err <> 0 Then
				Exit Function
			End If
			xCount = xCount + 1
		End If
	End If

	afCreateDmyTable = True
End Function

Sub asCreateDmyQuery(apMode)
'************************************************************************
'*  関数名　　: asCreateDmyTable
'*  版数　　　: 001
'*  機能概要　: CSV出力データ取得用テーブル作成クエリ文字列を生成
'*  引数　　　: apMode: MARGE_MOTO_PLUS:  振替元を基準にマージする際の振替元分抽出クエリを作成
'*            :       : MARGE_MOTO_MINUS: 振替元を基準にマージする際の振替先分抽出クエリを作成
'*            :       : MARGE_SAKI_PLUS:  振替先を基準にマージする際の振替先分抽出クエリを作成
'*            :       : MARGE_SAKI_MINUS: 振替先を基準にマージする際の振替元分抽出クエリを作成
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/12/12 Rev 5.12.9 by 安倍 新規作成
'*            : Rev 13.11.08 検索部に配送ﾊﾟﾀｰﾝ追加 by minenaga
'*            : Rev 14.02.21 新受発注移行判定追加 by Uchida
'************************************************************************
	apDmyTbl = apDmyTbl & " SELECT "
	apDmyTbl = apDmyTbl & " 	G_振替F.企業CD, M_企業.企業名称 "
'' chg-sta 2005/12/28 by Abe
	If apMode = MARGE_MOTO_PLUS Or apMode = MARGE_SAKI_MINUS Then
		apDmyTbl = apDmyTbl & " 	, W_M_振替元地区.地区CD AS 振替元地区CD, W_M_振替元地区.地区名称 AS 振替元地区名称 "
		apDmyTbl = apDmyTbl & " 	, W_M_振替先地区.地区CD AS 振替先地区CD, W_M_振替先地区.地区名称 AS 振替先地区名称 "
		apDmyTbl = apDmyTbl & " 	, W_M_振替元業態.業態CD AS 振替元業態CD, W_M_振替元業態.業態名称 AS 振替元業態名称 "
		apDmyTbl = apDmyTbl & " 	, W_M_振替先業態.業態CD AS 振替先業態CD, W_M_振替先業態.業態名称 AS 振替先業態名称 "
		apDmyTbl = apDmyTbl & " 	, G_振替F.振替元店舗CD AS 振替元店舗CD, W_M_振替元店舗.店舗名称 AS 振替元店舗名称 "
		apDmyTbl = apDmyTbl & " 	, G_振替F.振替先店舗CD AS 振替先店舗CD, W_M_振替先店舗.店舗名称 AS 振替先店舗名称 "
' mod-sta 2014/02/21 新受発注移行判定追加 by Uchida
        '新受発注に移行している企業のみ
        If Cstr(request("hidIkoCompFlg")) = "1" Then
            ''If apintHaisoBumonFlg = 0 then
            ''    '配送部門ログイン以外
            ''    apDmyTbl = apDmyTbl & " 	, NULL AS 配送ﾊﾟﾀｰﾝCD, NULL AS 配送ﾊﾟﾀｰﾝ名称"
            ''Else
            ''    '配送部門ログイン
	    ''	        ' Rev 13.11.08 配送ﾊﾟﾀｰﾝ追加 by minenaga ---START
	    apDmyTbl = apDmyTbl & " 	, ISNULL(W_M_振替元配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD, ISNULL(W_M_振替元配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称,'基本配送') 配送ﾊﾟﾀｰﾝ名称 "
            ''End If
        End If
' mod-end 2014/02/21 新受発注移行判定追加 by Uchida
		apDmyTbl = apDmyTbl & " 	, G_振替F.振替元部門CD AS 振替元部門CD, W_M_振替元部門.部門名称 AS 振替元部門名称 "
		apDmyTbl = apDmyTbl & " 	, G_振替F.振替先部門CD AS 振替先部門CD, W_M_振替先部門.部門名称 AS 振替先部門名称 "
	Else
		apDmyTbl = apDmyTbl & " 	, W_M_振替先地区.地区CD AS 振替元地区CD, W_M_振替先地区.地区名称 AS 振替元地区名称 "
		apDmyTbl = apDmyTbl & " 	, W_M_振替元地区.地区CD AS 振替先地区CD, W_M_振替元地区.地区名称 AS 振替先地区名称 "
		apDmyTbl = apDmyTbl & " 	, W_M_振替先業態.業態CD AS 振替元業態CD, W_M_振替先業態.業態名称 AS 振替元業態名称 "
		apDmyTbl = apDmyTbl & " 	, W_M_振替元業態.業態CD AS 振替先業態CD, W_M_振替元業態.業態名称 AS 振替先業態名称 "
' mod-sta 2014/02/21 新受発注移行判定追加 by Uchida
        '新受発注に移行している企業のみ
        If Cstr(request("hidIkoCompFlg")) = "1" Then
            ''If apintHaisoBumonFlg = 0 then
            ''    '配送部門ログイン以外
            ''    apDmyTbl = apDmyTbl & " 	, NULL AS 配送ﾊﾟﾀｰﾝCD, NULL AS 配送ﾊﾟﾀｰﾝ名称"
            ''Else
            ''    '配送部門ログイン
	    ''	        ' Rev 13.11.08 配送ﾊﾟﾀｰﾝ追加 by minenaga ---START
	    apDmyTbl = apDmyTbl & " 	, ISNULL(W_M_振替元配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD, ISNULL(W_M_振替元配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称,'基本配送') 配送ﾊﾟﾀｰﾝ名称 "
            ''End If
        End If
' mod-end 2014/02/21 新受発注移行判定追加 by Uchida
		apDmyTbl = apDmyTbl & " 	, G_振替F.振替先店舗CD AS 振替元店舗CD, W_M_振替先店舗.店舗名称 AS 振替元店舗名称 "
		apDmyTbl = apDmyTbl & " 	, G_振替F.振替元店舗CD AS 振替先店舗CD, W_M_振替元店舗.店舗名称 AS 振替先店舗名称 "
		apDmyTbl = apDmyTbl & " 	, G_振替F.振替先部門CD AS 振替元部門CD, W_M_振替先部門.部門名称 AS 振替元部門名称 "
		apDmyTbl = apDmyTbl & " 	, G_振替F.振替元部門CD AS 振替先部門CD, W_M_振替元部門.部門名称 AS 振替先部門名称 "
	End If
''	apDmyTbl = apDmyTbl & " 	, W_M_振替元地区.地区CD AS 振替元地区CD, W_M_振替元地区.地区名称 AS 振替元地区名称 "
''	apDmyTbl = apDmyTbl & " 	, W_M_振替先地区.地区CD AS 振替先地区CD, W_M_振替先地区.地区名称 AS 振替先地区名称 "
''	apDmyTbl = apDmyTbl & " 	, W_M_振替元業態.業態CD AS 振替元業態CD, W_M_振替元業態.業態名称 AS 振替元業態名称 "
''	apDmyTbl = apDmyTbl & " 	, W_M_振替先業態.業態CD AS 振替先業態CD, W_M_振替先業態.業態名称 AS 振替先業態名称 "
''	apDmyTbl = apDmyTbl & " 	, G_振替F.振替元店舗CD AS 振替元店舗CD, W_M_振替元店舗.店舗名称 AS 振替元店舗名称 "
''	apDmyTbl = apDmyTbl & " 	, G_振替F.振替先店舗CD AS 振替先店舗CD, W_M_振替先店舗.店舗名称 AS 振替先店舗名称 "
''	apDmyTbl = apDmyTbl & " 	, G_振替F.振替元部門CD AS 振替元部門CD, W_M_振替元部門.部門名称 AS 振替元部門名称 "
''	apDmyTbl = apDmyTbl & " 	, G_振替F.振替先部門CD AS 振替先部門CD, W_M_振替先部門.部門名称 AS 振替先部門名称 "
'' chg-end 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " 	, G_振替F.科目CD, W_M_科目.科目名称 "
	apDmyTbl = apDmyTbl & " 	, W_M_大分類.大分類CD, W_M_大分類.大分類名称 "
	apDmyTbl = apDmyTbl & " 	, W_M_中分類.中分類CD, W_M_中分類.中分類名称 "
	apDmyTbl = apDmyTbl & " 	, G_振替F.企業食材CD, W_M_企業食材.企業食材名称 "
	If apMode = MARGE_MOTO_PLUS Or apMode = MARGE_SAKI_PLUS Then
		' マージする側の値を求める
		apDmyTbl = apDmyTbl & " 	, G_振替F.振替数量, G_振替F.振替金額, G_振替F.振替単価 "
	Else
		' マージされる側の値を求める
		apDmyTbl = apDmyTbl & " 	, -(G_振替F.振替数量), -(G_振替F.振替金額), G_振替F.振替単価 "
	End If
	apDmyTbl = apDmyTbl & " 	, G_振替F.振替日, G_振替F.納品日, G_振替F.発注日 "
	apDmyTbl = apDmyTbl & " 	, G_振替F.ﾋﾟｯｷﾝｸﾞ日 "
	apDmyTbl = apDmyTbl & " 	, G_振替F.管理番号 "
	apDmyTbl = apDmyTbl & " FROM "
	apDmyTbl = apDmyTbl & " 	G_振替F "
	apDmyTbl = apDmyTbl & " LEFT JOIN M_企業 ON "
	apDmyTbl = apDmyTbl & " 	M_企業.企業CD = G_振替F.企業CD "
	apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 店舗CD, 店舗名称, 地区CD, 業態CD FROM M_店舗 "
	apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
	apDmyTbl = apDmyTbl & " 	) W_M_振替元店舗 ON "
	apDmyTbl = apDmyTbl & " 	W_M_振替元店舗.企業CD = G_振替F.企業CD AND "
'' chg-sta 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " 	W_M_振替元店舗.店舗CD = G_振替F.振替元店舗CD "
''	If apMode = MARGE_MOTO_PLUS Or apMode = MARGE_SAKI_MINUS Then
''		apDmyTbl = apDmyTbl & " 	W_M_振替元店舗.店舗CD = G_振替F.振替元店舗CD "
''	Else
''		apDmyTbl = apDmyTbl & " 	W_M_振替元店舗.店舗CD = G_振替F.振替先店舗CD "
''	End If
'' chg-end 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 店舗CD, 店舗名称, 地区CD, 業態CD FROM M_店舗 "
	apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
	apDmyTbl = apDmyTbl & " 	) W_M_振替先店舗 ON "
	apDmyTbl = apDmyTbl & " 	W_M_振替先店舗.企業CD = G_振替F.企業CD AND "
'' chg-sta 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " 	W_M_振替先店舗.店舗CD = G_振替F.振替先店舗CD "
''	If apMode = MARGE_MOTO_PLUS Or apMode = MARGE_SAKI_MINUS Then
''		apDmyTbl = apDmyTbl & " 	W_M_振替先店舗.店舗CD = G_振替F.振替先店舗CD "
''	Else
''		apDmyTbl = apDmyTbl & " 	W_M_振替先店舗.店舗CD = G_振替F.振替元店舗CD "
''	End If
'' chg-end 2005/12/28 by Abe

' mod-sta 2014/02/21 新受発注移行判定追加 by Uchida
    '新受発注に移行している企業のみ
    If Cstr(request("hidIkoCompFlg")) = "1" then
        ' Rev 13.11.08 配送ﾊﾟﾀｰﾝ追加 by minenaga ---START
        apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	    apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 配送ﾊﾟﾀｰﾝCD, 配送部門CD, 配送ﾊﾟﾀｰﾝ名称 FROM M_配送ﾊﾟﾀｰﾝ "
	    apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
    	
	    '選択時には条件に含める
	    if Cstr(request("selHaisoPattern")) = "0" then
	        apDmyTbl = apDmyTbl & " AND ( 配送ﾊﾟﾀｰﾝCD IS NULL OR 配送ﾊﾟﾀｰﾝCD = 0 ) "
	    elseif left(request("selHaisoPattern"),8)<>"NOSELECT" AND Cstr(request("selHaisoPattern")) <> "NODATA" then
		    apDmyTbl = apDmyTbl & " AND 配送ﾊﾟﾀｰﾝCD = " & request("selHaisoPattern")
	    end if
	    apDmyTbl = apDmyTbl & " 	) W_M_振替元配送ﾊﾟﾀｰﾝ ON "
	    apDmyTbl = apDmyTbl & " 	W_M_振替元配送ﾊﾟﾀｰﾝ.企業CD = G_振替F.企業CD "
	    apDmyTbl = apDmyTbl & " 	AND W_M_振替元配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD = G_振替F.配送ﾊﾟﾀｰﾝCD "
        ' Rev 13.11.08 配送ﾊﾟﾀｰﾝ追加 by minenaga ---END
    End If
' mod-end 2014/02/21 新受発注移行判定追加 by Uchida

	apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 地区CD, 地区名称 FROM M_地区 "
	apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
	apDmyTbl = apDmyTbl & " 	) W_M_振替元地区 ON "
	apDmyTbl = apDmyTbl & " 	W_M_振替元地区.企業CD = G_振替F.企業CD AND "
'' chg-sta 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " 	W_M_振替元地区.地区CD = W_M_振替元店舗.地区CD "
''	If apMode = MARGE_MOTO_PLUS Or apMode = MARGE_SAKI_MINUS Then
''		apDmyTbl = apDmyTbl & " 	W_M_振替元地区.地区CD = W_M_振替元店舗.地区CD "
''	Else
''		apDmyTbl = apDmyTbl & " 	W_M_振替元地区.地区CD = W_M_振替先店舗.地区CD "
''	End If
'' chg-end 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 地区CD, 地区名称 FROM M_地区 "
	apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
	apDmyTbl = apDmyTbl & " 	) W_M_振替先地区 ON "
	apDmyTbl = apDmyTbl & " 	W_M_振替先地区.企業CD = G_振替F.企業CD AND "
'' chg-sta 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " 	W_M_振替先地区.地区CD = W_M_振替先店舗.地区CD "
''	If apMode = MARGE_MOTO_PLUS Or apMode = MARGE_SAKI_MINUS Then
''		apDmyTbl = apDmyTbl & " 	W_M_振替先地区.地区CD = W_M_振替先店舗.地区CD "
''	Else
''		apDmyTbl = apDmyTbl & " 	W_M_振替先地区.地区CD = W_M_振替元店舗.地区CD "
''	End If
'' chg-end 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 業態CD, 業態名称 FROM M_業態 "
	apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
	apDmyTbl = apDmyTbl & " 	) W_M_振替元業態 ON "
	apDmyTbl = apDmyTbl & " 	W_M_振替元業態.企業CD = G_振替F.企業CD AND "
'' chg-sta 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " 	W_M_振替元業態.業態CD = W_M_振替元店舗.業態CD "
''	If apMode = MARGE_MOTO_PLUS Or apMode = MARGE_SAKI_MINUS Then
''		apDmyTbl = apDmyTbl & " 	W_M_振替元業態.業態CD = W_M_振替元店舗.業態CD "
''	Else
''		apDmyTbl = apDmyTbl & " 	W_M_振替元業態.業態CD = W_M_振替先店舗.業態CD "
''	End If
'' chg-end 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 業態CD, 業態名称 FROM M_業態 "
	apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
	apDmyTbl = apDmyTbl & " 	) W_M_振替先業態 ON "
	apDmyTbl = apDmyTbl & " 	W_M_振替先業態.企業CD = G_振替F.企業CD AND "
'' chg-sta 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " 	W_M_振替先業態.業態CD = W_M_振替先店舗.業態CD "
''	If apMode = MARGE_MOTO_PLUS Or apMode = MARGE_SAKI_MINUS Then
''		apDmyTbl = apDmyTbl & " 	W_M_振替先業態.業態CD = W_M_振替先店舗.業態CD "
''	Else
''		apDmyTbl = apDmyTbl & " 	W_M_振替先業態.業態CD = W_M_振替元店舗.業態CD "
''	End If
'' chg-end 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 店舗CD, 部門CD, 部門名称 FROM M_部門 "
	apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
	apDmyTbl = apDmyTbl & " 	) W_M_振替元部門 ON "
	apDmyTbl = apDmyTbl & " 	W_M_振替元部門.企業CD = G_振替F.企業CD AND "
'' chg-sta 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " 	W_M_振替元部門.店舗CD = G_振替F.振替元店舗CD AND "
	apDmyTbl = apDmyTbl & " 	W_M_振替元部門.部門CD = G_振替F.振替元部門CD "
''	If apMode = MARGE_MOTO_PLUS Or apMode = MARGE_SAKI_MINUS Then
''		apDmyTbl = apDmyTbl & " 	W_M_振替元部門.店舗CD = G_振替F.振替元店舗CD AND "
''		apDmyTbl = apDmyTbl & " 	W_M_振替元部門.部門CD = G_振替F.振替元部門CD "
''	Else
''		apDmyTbl = apDmyTbl & " 	W_M_振替元部門.店舗CD = G_振替F.振替先店舗CD AND "
''		apDmyTbl = apDmyTbl & " 	W_M_振替元部門.部門CD = G_振替F.振替先部門CD "
''	End If
'' chg-end 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 店舗CD, 部門CD, 部門名称 FROM M_部門 "
	apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
	apDmyTbl = apDmyTbl & " 	) W_M_振替先部門 ON "
	apDmyTbl = apDmyTbl & " 	W_M_振替先部門.企業CD = G_振替F.企業CD AND "
'' chg-sta 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " 	W_M_振替先部門.店舗CD = G_振替F.振替先店舗CD AND "
	apDmyTbl = apDmyTbl & " 	W_M_振替先部門.部門CD = G_振替F.振替先部門CD "
''	If apMode = MARGE_MOTO_PLUS Or apMode = MARGE_SAKI_MINUS Then
''		apDmyTbl = apDmyTbl & " 	W_M_振替先部門.店舗CD = G_振替F.振替先店舗CD AND "
''		apDmyTbl = apDmyTbl & " 	W_M_振替先部門.部門CD = G_振替F.振替先部門CD "
''	Else
''		apDmyTbl = apDmyTbl & " 	W_M_振替先部門.店舗CD = G_振替F.振替元店舗CD AND "
''		apDmyTbl = apDmyTbl & " 	W_M_振替先部門.部門CD = G_振替F.振替元部門CD "
''	End If
'' chg-end 2005/12/28 by Abe
	apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 科目CD, 科目名称 FROM M_科目 "
	apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
	apDmyTbl = apDmyTbl & " 	) W_M_科目 ON "
	apDmyTbl = apDmyTbl & " 	W_M_科目.企業CD = G_振替F.企業CD AND "
	apDmyTbl = apDmyTbl & " 	W_M_科目.科目CD = G_振替F.科目CD "
	apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 企業食材CD, 企業食材名称, 大分類CD, 中分類CD FROM M_企業食材 "
	apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
	apDmyTbl = apDmyTbl & " 	) W_M_企業食材 ON "
	apDmyTbl = apDmyTbl & " 	W_M_企業食材.企業CD = G_振替F.企業CD AND "
	apDmyTbl = apDmyTbl & " 	W_M_企業食材.企業食材CD = G_振替F.企業食材CD "
	apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 大分類CD, 大分類名称, 科目CD FROM M_大分類 "
	apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
	apDmyTbl = apDmyTbl & " 	) W_M_大分類 ON "
	apDmyTbl = apDmyTbl & " 	W_M_大分類.企業CD = G_振替F.企業CD AND "
'	apDmyTbl = apDmyTbl & " 	W_M_大分類.科目CD = G_振替F.科目CD AND "
	apDmyTbl = apDmyTbl & " 	W_M_大分類.大分類CD = W_M_企業食材.大分類CD "
	apDmyTbl = apDmyTbl & " LEFT JOIN ( "
	apDmyTbl = apDmyTbl & " 	SELECT 企業CD, 中分類CD, 中分類名称, 大分類CD FROM M_中分類 "
	apDmyTbl = apDmyTbl & " 	WHERE 企業CD = " & aplngKigyoCd
	apDmyTbl = apDmyTbl & " 	) W_M_中分類 ON "
	apDmyTbl = apDmyTbl & " 	W_M_中分類.企業CD = G_振替F.企業CD AND "
	apDmyTbl = apDmyTbl & " 	W_M_中分類.大分類CD = W_M_企業食材.大分類CD AND "
	apDmyTbl = apDmyTbl & " 	W_M_中分類.中分類CD = W_M_企業食材.中分類CD "
	apDmyTbl = apDmyTbl & " WHERE "
	apDmyTbl = apDmyTbl & " 	G_振替F.企業CD = " & aplngKigyoCd
	
' add-sta 2014/02/21 新受発注移行判定追加 by Uchida
    '新受発注に移行している企業のみ
    If Cstr(request("hidIkoCompFlg")) = "1" then
	    '選択時には条件に含める
	    if Cstr(request("selHaisoPattern")) = "0" then
	        apDmyTbl = apDmyTbl & " AND ( G_振替F.配送ﾊﾟﾀｰﾝCD IS NULL OR G_振替F.配送ﾊﾟﾀｰﾝCD = 0 ) "
	    elseif left(request("selHaisoPattern"),8)<>"NOSELECT" AND Cstr(request("selHaisoPattern")) <> "NODATA" then
		    apDmyTbl = apDmyTbl & " AND G_振替F.配送ﾊﾟﾀｰﾝCD = " & request("selHaisoPattern")
	    end if
	End If
' add-end 2014/02/21 新受発注移行判定追加 by Uchida
	
End Sub
%>
