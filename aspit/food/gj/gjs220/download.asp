<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名	: download.asp
'*  版数		: 001
'*  機能概要	: 検索条件を表示
'*  備考		:
'*  更新履歴　　: 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'*  更新履歴　　: 2009/04/16 Rev 9.4.16 日付が引き継がれるように修正  by 片平
'*  更新履歴　　: 2011/04/18 Rev 11.4.18 ユーザID単位での店舗情報保持機能追加  by 樋野
'*  更新履歴    : Rev 12.10.2 ログ埋め込み by 土井  
'************************************************************************
%>

<html>
<head>
<title></title>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<%

	Dim agstrDateTime
	Dim agintUserId							'ログオンユーザID

	call asMain()

    'データベース接続解除
	call cfCloseDatabase

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 002
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'*  更新履歴　: 2011/04/18 Rev 11.4.18 ユーザID単位での店舗情報保持機能追加  by 樋野
'*  更新履歴  : Rev 17.8.30 No.17_049  受注データダウンロード画面の抽出条件機能追加(イートアンド専用)(s-747) by 藤本
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	On Error Resume Next

	'ユーザID --110418追加
	agintUserId     = Session("LogonID")

	'データベース接続
	if Not(cfConnectDatabase) then 
		call csOutputLogTxt(err.number, "asMain(download.asp):データベース接続エラー " &  err.Description, "Error","gjs220")
		call asMessageHtml(999)
		exit sub
	end if

	select case trim(request("hidDLPhase"))
	case "0"
		
		'作成日時設定
		agstrDateTime = cfSetDatetime
		
		'操作監視履歴に開始を記録
		if PG_KANSHI = "ON" then
			call cfSrchWriteLog(false, agstrDateTime)	
		end If
		
		'内容セーブ
		if trim(request("chkSave")) <> "" then
			if afDataSave() = false then
				exit sub
			end if
		end if
			
		'抽出条件をワークに登録
		if afInsertWork() = false then
			exit sub
		end if
		
		'FTPフォルダ存在チェック
		if trim(request("hidButtonKubun")) = "2" then
			if afChkPath() = false then
				exit sub
			end if		
		end if
				
		'Exe起動用HTML表示
		call asEditExeKickHtml
		
	case "9999"
		
		'ファイルダウンロード
		if afFileDL() = false  then
			exit sub
		end if
			
	case else	
	
		'結果HTML表示
		call asMessageHtml(cint(request("hidDLPhase")))
		
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False, Request("hidDateTime"))
		end if		
		
	end select

End Sub
%>

<%
function afDataSave()
'************************************************************************
'*  関数名　　: function afDataSave() 
'*  版数　　　: 001
'*  機能概要　: 店舗選択内容を保存
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'*  更新履歴　: 2011/04/18 Rev 11.4.18 ユーザID単位での店舗情報保持機能追加  by 樋野
'************************************************************************
Dim xSql
Dim xTenpoTbl()
Dim xTenpoCnt
Dim xSelectTenpo
Dim xIdx
Dim xIdxS
Dim xFlg 

	afDataSave = false
	
	On Error Resume Next
	
	objConn.BeginTrans		'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	
	'DELETE
	xSql = "DELETE FROM M_受注ﾃﾞｰﾀDL店舗 "
	xSql = xSql & "WHERE 仕入先CD=" & Session("wk_ComCD")
	xSql = xSql & "  AND 指定ﾕｰｻﾞID = '" & agintUserId & "'"
	if trim(request("selEigyo"))<>"NOSELECT" then
		xSql = xSql & "  AND 営業所CD="  & trim(request("selEigyo"))
	end if
	if trim(request("selKigyo"))<>"NOSELECT" then
		xSql = xSql & " AND 企業CD=" & trim(request("selKigyo"))
	end if 	

	objConn.execute xSql	
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afDataSave(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gjs220")
		call asMessageHtml(999)
		objConn.RollbackTrans
		exit function
	end if
	
	xSelectTenpo = split(request("selTenpo"),", ")
	
	xSql = " SELECT M_店舗.企業CD,M_店舗.店舗CD,IsNull(M_仕入先営業所設定.営業所CD,0)"
	xSql = xSql & " ,right('0000000' + convert(varchar,M_店舗.企業CD), 8)"
	xSql = xSql & " +right('000' + convert(varchar,M_店舗.店舗CD),4)"
	xSql = xSql & " +right('00' + convert(varchar,IsNull(M_仕入先営業所設定.営業所CD,0)),3)"
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " INNER JOIN M_店舗仕入先選択"
	xSql = xSql & "   ON  M_店舗.企業CD = M_店舗仕入先選択.企業CD" 
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD" 
	xSql = xSql & " Left join (Select * from M_仕入先営業所設定 where 仕入先CD=" & Session("wk_ComCD") & ") M_仕入先営業所設定"
	xSql = xSql & "   On  M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
	xSql = xSql & "   And M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
	xSql = xSql & "   And M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
	'閉店対応
	xSql = xSql & " LEFT JOIN M_店舗詳細 "
	xSql = xSql & "   ON  M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 "
	xSql = xSql & "   ON  M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " LEFT JOIN M_受注ﾃﾞｰﾀDL店舗 "
	xSql = xSql & "   ON  M_店舗仕入先選択.仕入先CD = M_受注ﾃﾞｰﾀDL店舗.仕入先CD"
	xSql = xSql & "   AND IsNull(M_仕入先営業所設定.営業所CD,0) = M_受注ﾃﾞｰﾀDL店舗.営業所CD"
	xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_受注ﾃﾞｰﾀDL店舗.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = M_受注ﾃﾞｰﾀDL店舗.店舗CD"
	xSql = xSql & "   AND  M_受注ﾃﾞｰﾀDL店舗.指定ﾕｰｻﾞID = '" & agintUserId & "'"	
	xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD= " & Session("wk_ComCD")
	if request("selEigyo") <> "NOSELECT" then
		xSql = xSql & "   AND IsNull(M_仕入先営業所設定.営業所CD,0) = " & request("selEigyo") & " "	
	end if
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & format(now(),"yyyy/mm/dd") & "'"
	if trim(request("selKigyo"))<>"NOSELECT" then
		xSql = xSql & " AND M_店舗仕入先選択.企業CD=" & trim(request("selKigyo"))
	end if
	 
	select case cfMkArraySearchData(xSql,xTenpoCnt,xTenpoTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afDataSave(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gjs220")
		call asMessageHtml(999)
		objConn.RollbackTrans
		exit function
		
	case SQL_DATA_NONE
	case SQL_SUCCESS
	
		for xIdx = 0 to xTenpoCnt-1
			
			'選択されていたかチェック
			xFlg = 0
			for xIdxS = 0 to ubound(xSelectTenpo)
				if xTenpoTbl(3,xIdx) = xSelectTenpo(xIdxS) then
					xFlg = 1
					exit for
				end if
			Next
			
			'選択されていなかった場合のみINSERT	
			if xFlg = 0 then
				xSql = "insert into M_受注ﾃﾞｰﾀDL店舗 ("
				xSql = xSql & "仕入先CD,営業所CD,企業CD,店舗CD,指定ﾕｰｻﾞID,ﾕｰｻﾞID,更新日付"
				xSql = xSql & ") values ("
				xSql = xSql & " "  & Session("wk_ComCD")
				xSql = xSql & ","  & xTenpoTbl(2,xIdx)
				xSql = xSql & ","  & xTenpoTbl(0,xIdx)
				xSql = xSql & ","  & xTenpoTbl(1,xIdx)	
				xSql = xSql & ",'" & Session("LogonID") & "'"		'110418追加
				xSql = xSql & ",'" & Session("LogonID") & "'"
				xSql = xSql & ",'" & agstrDateTime & "')"		
			
				objConn.execute xSql
		
				if err<>0 then
					call csOutputLogTxt(err.number, "afDataSave(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gjs220")
					call asMessageHtml(999)
					objConn.RollbackTrans
					exit function
				end if
			end if
		
		next
	
	end select
	
	objConn.CommitTrans		'ｺﾐｯﾄ
	
	afDataSave = true

End function
%>


<%
function afInsertWork()
'************************************************************************
'*  関数名　　: function afInsertWork() 
'*  版数　　　: 001
'*  機能概要　: WJ_受注ﾃﾞｰﾀDL登録
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'*            : Rev 12.10.2 ログ埋め込み by 土井  
'*            : Rev 17.8.30 No.17_049  受注データダウンロード画面の抽出条件機能追加(イートアンド専用)(s-747) by 藤本
'************************************************************************
Dim xSql
Dim xTenpo
Dim xIdx
Dim xNouhinbi
Dim xJyutyubi
Dim xInsCount

	afInsertWork = false 
	
	On Error Resume Next
	
	'Rev 12.10.2 Request値ログ出力
	call csOutputLogTxt(0, "選択店舗件数：" & request("hidSelectTenpoCnt") & " 件", "Debug","gjs220")	
	call csOutputLogTxt(0, "選択店舗：" & request("selTenpo"), "Debug","gjs220")
	call csOutputLogTxt(0, "納品日：" & request("selNouhinY") & "/" & right("0" & request("selNouhinM"),2) & "/" & right("0" & request("selNouhinD"),2), "Debug","gjs220")
	call csOutputLogTxt(0, "受注日：" & request("selJyutyuY") & "/" & right("0" & request("selJyutyuM"),2) & "/" & right("0" & request("selJyutyuD"),2), "Debug","gjs220")
	
	xTenpo = split(request("selTenpo"),", ")
	
	select case trim(request("rdoDateKbn"))
	case "0"   '納品日指定
		xNouhinbi = request("selNouhinY") & "/" & right("0" & request("selNouhinM"),2) & "/" & right("0" & request("selNouhinD"),2)
		xJyutyubi = ""
	case "1"
		xNouhinbi = ""
		xJyutyubi = request("selJyutyuY") & "/" & right("0" & request("selJyutyuM"),2) & "/" & right("0" & request("selJyutyuD"),2)	
	case "2"
		xNouhinbi = request("selNouhinY") & "/" & right("0" & request("selNouhinM"),2) & "/" & right("0" & request("selNouhinD"),2)
		xJyutyubi = request("selJyutyuY") & "/" & right("0" & request("selJyutyuM"),2) & "/" & right("0" & request("selJyutyuD"),2)	
	end select
	
	xInsCount = 0

	xSql = "INSERT INTO WJ_受注ﾃﾞｰﾀDL ("
	xSql = xSql & "作成日時,SESSIONID,仕入先CD,営業所CD,納品日,受注日,企業CD,店舗CD,ボタンID "
	xSql = xSql & ") VALUES "

	for xIdx = 0 to ubound(xTenpo)
        If xIdx > 0 Then    
		    xSql = xSql & " , "
        End If
		xSql = xSql & " ("
		xSql = xSql & " '" & agstrDateTime & "'"
		xSql = xSql & ",'" & session.sessionid & "'"
		xSql = xSql & ","  & Session("wk_ComCD")
		xSql = xSql & ","  & right(xTenpo(xIdx),3)
		xSql = xSql & ",'" & xNouhinbi & "'"
		xSql = xSql & ",'" & xJyutyubi & "'"
		xSql = xSql & ","  & left(xTenpo(xIdx),8)
		xSql = xSql & ","  & mid(xTenpo(xIdx),9,4)
		xSql = xSql & ","  & Trim(Request("hidSpecialButtonId")) & ")"
	next

	objConn.execute xSql,xInsCount
	'Rev 12.10.2 ログ出力
	call csOutputLogTxt(0, "WJ_受注ﾃﾞｰﾀDL登録SQL：" & xSql, "Debug","gjs220")
		
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsertWork(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gjs220")
		call asMessageHtml(999)
		exit function
	end if

	'Rev 12.10.2 ログ出力
	call csOutputLogTxt(0, "WJ_受注ﾃﾞｰﾀDL登録件数：" & xInsCount & " 件", "Debug","gjs220")
	if clng(request("hidSelectTenpoCnt")) <> xInsCount Then
		'件数が一致しない場合はデータ作成処理を行わない
		call asMessageHtml(99)
		exit function
	end if
	
	afInsertWork = true
	
End function
%>


<%
function afChkPath()
'************************************************************************
'*  関数名　　: function afChkPath() 
'*  版数　　　: 001
'*  機能概要　: FTPフォルダ存在チェック
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xPath
Dim xEigyoTbl()
Dim xEigyoCnt
Dim xIdx

	afChkPath = false
	
	xSql = "SELECT distinct 営業所CD FROM WJ_受注ﾃﾞｰﾀDL "
	xSql = xSql & "WHERE SESSIONID='" & session.sessionid & "' "
	xSql = xSql & "  AND 作成日時='" & agstrDateTime & "'"

	select case cfMkArraySearchData(xSql,xEigyoCnt,xEigyoTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afDataSave(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gjs220")
		call asMessageHtml(999)
		objConn.RollbackTrans
		exit function
		
	case SQL_DATA_NONE
	case SQL_SUCCESS
	end select 

	for xIdx = 0 to xEigyoCnt -1
	
		xSql = "select isnull(受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ,'') from "
		if trim(xEigyoTbl(0,xIdx)) ="0" then
			xSql = xSql & "M_仕入先 "
			xSql = xSql & "WHERE 仕入先CD=" & Session("wk_ComCD")
		else
			xSql = xSql & "M_仕入先営業所 "
			xSql = xSql & "WHERE 仕入先CD=" & Session("wk_ComCD")		
			xSql = xSql & "  AND 営業所CD=" & trim(xEigyoTbl(0,xIdx))
		end if

		select case cfGetSearchData(xSql,xPath,false)
		case SQL_DATA_NONE
			call asMessageHtml(2)
			exit function
		case SQL_NG     'エラー
			call csOutputLogTxt(err.number, "afChkPath(download.asp):" & err.Description & "【SQL】" & xSql, "Error","gjs220")	
			call asMessageHtml(999)
			exit function
		case SQL_SUCCESS
			if trim(xPath) = "" then
				call asMessageHtml(2)
				exit function
			end if
		end select
				
	next
	
	afChkPath = true

End function
%>


<%
Sub asEditExeKickHtml()
'************************************************************************
'*  関数名　　: Sub asEditExeKickHtml() 
'*  版数　　　: 001
'*  機能概要　: Exe起動用HTML表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'*  更新履歴　: 2009/04/16 Rev 9.4.16 日付が引き継がれるように修正  by 片平
'*  更新履歴  : Rev 17.8.30 No.17_049  受注データダウンロード画面の抽出条件機能追加(イートアンド専用)(s-747)(hidButtonId から hidButtonKubunへ変更) by 藤本
'************************************************************************
Dim xExe

	'gjp220.exe に渡すパラメータ作成
	xExe = session.sessionid				            '0:ｾｯｼｮﾝID
	xExe = xExe & "," & agstrDateTime				    '1:作成日時
	xExe = xExe & "," & Request("rdoDateKbn")		    '2:日付指定
	xExe = xExe & "," & cint(Request("rdoFileType"))+1  '3:ファイル形式
	if trim(Request("rdoUpdMode")) ="0" then            '4:追記モード
		xExe = xExe & ",1"           
	else
		xExe = xExe & ",0"
	end if	
	xExe = xExe & "," & Request("hidButtonKubun")          '5:ボタン区分
	xExe = xExe & "," & ASPIT_TYPE                      '6:DB接続タイプ
	xExe = xExe & "," & Session("LogonID")			    '7:ﾛｸﾞｲﾝﾕｰｻﾞID

	'gjp220.exe 起動
	xEXE="gjp220.exe " & xExe
	
%>
<script language="JavaScript">
<!--

	//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示関数呼び出し
	csOpenStatusWin('<%=session.sessionid%>','<%=agstrDateTime%>',5,'<%=xEXE%>','<%=REFER_STYLESHEET%>');

	//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示関数
	var subWin
	function csOpenStatusWin(xSession,xCreDate,xCount,xExeData,xStyle){
		var url
		var option
		var intLeft
		var intTop

		intLeft = (screen.width - 400) / 2;
		intTop = (screen.height - 100) / 2;
		if(intLeft<0) intLeft = 0;
		if(intTop<0) intTop = 0;
		
		url = '../../common/status.asp';
		url = url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount 
		url = url + '&str_exe=' + xExeData + '&str_style=' + xStyle
		url = url + '&str_msg=受注データ作成中です。しばらくおまちください。'
		
		option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ','
		option = option + 'toolbar=no,menubar=no,scrollbars=no,'
		option = option + 'status=no,location=no,resizable=yes'

		subWin = window.open(url,'subWindow',option)

	}

	//EXE終了後の処理
	function csExecute(xFlg){		
		document.frmResult.hidDLPhase.value=xFlg;
		document.frmResult.submit();
	}

//-->
</script>

<body>

<%'EXE終了後にsubmitされるFORM%>
<form action="download.asp" method="POST" name="frmResult" target="_self" onsubmit="return false">

	<input type="hidden" name="hidDLPhase">
	<input type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
	<input type="hidden" name="rdoDateKbn" value="<%=Request("rdoDateKbn")%>">
	<input type="hidden" name="rdoFileType" value="<%=Request("rdoFileType")%>">
	<input type="hidden" name="rdoUpdMode" value="<%=Request("rdoUpdMode")%>">
	<input type="hidden" name="hidButtonKubun" value="<%=Request("hidButtonKubun")%>">
	<input type="hidden" name="hidSpecialButtonId" value="<%=Request("hidSpecialButtonId")%>">

		
<%'2009/04/16:ADD-start by katahira%>
	<input type="hidden" name="selNouhinY" value="<%=Request("selNouhinY")%>">
	<input type="hidden" name="selNouhinM" value="<%=Request("selNouhinM")%>">
	<input type="hidden" name="selNouhinD" value="<%=Request("selNouhinD")%>">
	<input type="hidden" name="selJyutyuY" value="<%=Request("selJyutyuY")%>">
	<input type="hidden" name="selJyutyuM" value="<%=Request("selJyutyuM")%>">
	<input type="hidden" name="selJyutyuD" value="<%=Request("selJyutyuD")%>">
<%'2009/04/16:ADD-end by katahira%>
	
</form>
</body>

<%
End Sub
%>

<%
Sub asMessageHtml(xMsgCd)
'************************************************************************
'*  関数名　　: Sub asMessageHtml() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: xMsgCd　メッセージコード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'*  更新履歴　: 2009/04/16 Rev 9.4.16 日付が引き継がれるように修正  by 片平
'*  更新履歴  : Rev 17.8.30 No.17_049  受注データダウンロード画面の抽出条件機能追加(イートアンド専用)(s-747) by 藤本
'************************************************************************
Dim apstrMsg
	
	select case cint(xMsgCd)
		case "1"
			apstrMsg="ダウンロードファイルが存在しません"
		case "2"
			apstrMsg="FTPサーバパスが設定されていません<br>管理者に連絡してください"
		case "100"
			if trim(Request("hidButtonKubun")) = "2" then
				apstrMsg="FTPサーバへの配置が正常に終了しました"
			else
				apstrMsg="ダウンロードが正常に終了しました"
			end if
		case "995"
			apstrMsg="FTPフォルダが存在しません<br>管理者に連絡してください"			
		case "999"
			apstrMsg="処理がタイムアウトになりました</br>時間をおいて再度実行してください"
		case "998"
			apstrMsg="受注データは存在しません"	
		case "997"
			apstrMsg="FTPサーバへの送信処理に失敗しました"
		case "996"
			apstrMsg="他のプログラムでFTPフォルダを使用中です<br>時間を置いて再度実行してください"						
		'Rev 12.10.2 ログ出力
		case "99"
			apstrMsg="画面選択店舗件数と引き渡し店舗件数が一致していません<br>再度条件指定からやり直してください"						
	end select
%>

<%if trim(Request("hidButtonKubun")) <> "2" and trim(request("hidDLPhase")) ="100" then 'ダウンロード時→再読込%>
<body onload="frmDL.submit()">

	<%'ダウンロード用FORM%>
	<form action="download.asp" method="POST" name="frmDL" target="_self" onsubmit="return false">
		<input type="hidden" name="hidDLPhase"  value="9999">
		<input type="hidden" name="hidDateTime" value="<%=Request("hidDateTime")%>">
		<input type="hidden" name="rdoDateKbn"  value="<%=Request("rdoDateKbn")%>">
		<input type="hidden" name="rdoFileType" value="<%=Request("rdoFileType")%>">
		<input type="hidden" name="rdoUpdMode"  value="<%=Request("rdoUpdMode")%>">
		<input type="hidden" name="hidButtonKubun" value="<%=Request("hidButtonKubun")%>">	
	    <input type="hidden" name="hidSpecialButtonId" value="<%=Request("hidSpecialButtonId")%>">
		
<%'2009/04/16:ADD-start by katahira%>
		<input type="hidden" name="selNouhinY" value="<%=Request("selNouhinY")%>">
		<input type="hidden" name="selNouhinM" value="<%=Request("selNouhinM")%>">
		<input type="hidden" name="selNouhinD" value="<%=Request("selNouhinD")%>">
		<input type="hidden" name="selJyutyuY" value="<%=Request("selJyutyuY")%>">
		<input type="hidden" name="selJyutyuM" value="<%=Request("selJyutyuM")%>">
		<input type="hidden" name="selJyutyuD" value="<%=Request("selJyutyuD")%>">
<%'2009/04/16:ADD-end by katahira%>	
	</form>
	
<%else%>

<body>
<%end if%>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="95%" width="100%">
	<tr align="center" height="40%">
		<td NOWRAP align="center" valign="bottom">
			<center><font color="red"><strong><%=apstrMsg%></strong></font></center>
		</td>
	</tr>
	<tr align="center" height="20px"><td NOWRAP align="center"></td></tr>	
	<tr align="center" height="40%">
		<td NOWRAP align="center" valign="top">
			<center>
			<input type="button" value="戻る" name="btnBack" onClick="frmBack.submit();" style="width:100px">
			</center>
		</td>
	</tr>
	</table>
	
	<%'戻る用FORM%>
	<form target="_self" name="frmBack" action="kensaku.asp">

<%'2009/04/16:ADD-start by katahira%>
		<input type="hidden" name="selNouhinY" value="<%=Request("selNouhinY")%>">
		<input type="hidden" name="selNouhinM" value="<%=Request("selNouhinM")%>">
		<input type="hidden" name="selNouhinD" value="<%=Request("selNouhinD")%>">
		<input type="hidden" name="selJyutyuY" value="<%=Request("selJyutyuY")%>">
		<input type="hidden" name="selJyutyuM" value="<%=Request("selJyutyuM")%>">
		<input type="hidden" name="selJyutyuD" value="<%=Request("selJyutyuD")%>">
<%'2009/04/16:ADD-end by katahira%>
	
	</form>
</body>
</html>
<%
end sub
%>


<%
Function afFileDL()
'************************************************************************
'*  関数名      : Function afFileDL()
'*  版数        : 001
'*  機能概要    : CABファイルのダウンロード
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'*              : Rev 17.8.30 No.17_049  受注データダウンロード画面の抽出条件機能追加(イートアンド専用)(s-747) by 藤本
'************************************************************************
Dim xPath
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject

	afFileDL = false

	xPath=session.SessionID & Replace(Replace(Replace(request("hidDateTime"),"/",""),":","")," ","")
	
	ReadDirectory = "c:\tempcab\" & xPath & "\"
	
	'ファイル形式
	select case trim(Request("rdoFileType"))
	case "0"   '受注DAT
		FileNm = "jyutyu.cab"
	case "1"   '仕入DAT
		FileNm = "shiire.cab"
	case "2"   'CSV
		FileNm = "S_Jyucyu.cab"			
	end select
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	If not FSO.FileExists(ReadDirectory & FileNm) Then
		afFileDL = False
		Call asMessageHtml(1)
		Exit Function
	End If
	
	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(ReadDirectory & FileNm)
	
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
	
	'一時フォルダ、ファイル削除
	'FSO.deleteFile ReadDirectory & FileNm
	'FSO.deletefolder left(ReadDirectory,len(ReadDirectory)-1)
	
	set objBASP=nothing
	Response.Flush 
	
	set FSO = nothing
	Response.Clear 
	'Response.Buffer = False
	
	afFileDL = True

End Function
%>
