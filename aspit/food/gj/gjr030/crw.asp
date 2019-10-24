<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">

<script language="javascript">
<!--    
    function asCloseWin()
        {
            top.window.close();
        }
-->
</script>
<%

Dim agstrSessionId
Dim agstrMakeDay
Dim xSQL

call main


sub main()

	On Error Resume Next
	
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	call csSetRPTSTATUS()
	
	'セッションID
	agstrSessionId = SESSION.SessionID
	'作成日
	agstrMakeDay = cfSetDatetime			

	'データベース接続
	call cfConnectDatabase

	xSQL=" select 企業伝票番号 from S_入出荷予定伝票HF" & _
	     " WHERE 仕入先CD=" & Session("wk_ComCD") & _
	     " AND 発注日='" & request("hidHattyubi") & "'" & _ 
	     " AND 店舗CD IN (" & request("hidChkValue") & ")" & _ 
	     " AND 企業CD=" & request("hidSelectKigyoCd")

	objRS.Open xSQL,objConn

	if objRS.EOF then
	    call asDataNoneHTML
	else
		
		objRs.close
		
		'ワークテーブルの作成
		xSQL = "execute PJ_受注確定照会_明細 '" & agstrSessionId & "','" & agstrMakeDay & "'," & Session("wk_ComCD") & "," & request("hidSelectKigyoCd") & ",'" & request("hidChkValue") & "','" & request("hidHattyubi") & "'"

		objConn.execute xSQL
		
		xSQL = " select 伝票番号 from WJ_受注確定照会" & _
		       " WHERE SESSIONID='" & agstrSessionId & "'" & _
		       " AND 作成日時='" & agstrMakeDay & "'" & _
		       " AND 店舗CD IN (" & request("hidChkValue") & ")" 
		
		objRS.Open xSQL,objConn
		
		if objRS.EOF then
			call asDataNoneHTML
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		end if
		
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

		Set rptServer = CreateObject(AR_GJR030 & ".ReportServer")
			
		iWhichRpt = CInt(Request.QueryString("cboReport"))


		rptServer.Report = cint(RPT_GJR030)
		rptServer.rptConnectString = DB_CONNECTSTRING_ARPT

		rptServer.EnhancedLogging=True
		rptServer.RptPath = server.MapPath("/") & "\rdf"

		rptServer.SQL = " select * from WJ_受注確定照会" & _
						" WHERE SESSIONID='" & agstrSessionId & "'" & _
						" AND 作成日時='" & agstrMakeDay & "'" & _
						" AND 店舗CD IN (" & request("hidChkValue") & ")" & _
						" ORDER BY 店舗CD,部門CD,伝票番号,納品日,行番号,食材CD"

		'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・企業CD)
		rptServer.PagePtn = Request("hidPage")
		rptServer.DatePtn = Request("hidDate")
		rptServer.timePtn = Request("hidTime")
		rptServer.gjr030_Hattyubi = Request("hidHattyubi")
		rptServer.gjr030_KigyoName = Request("hidKigyouNm")
		rptServer.gjr030_KigyoCD = Request("hidSelectKigyoCd")
			
		'レポートを作成します。
		bRunSuccess = rptServer.RunReport()

		fName = rptServer.FileName
				
		If  bRunSuccess  Then ' 成功
			
			'ActiveX Controlのコードを作成します。
			Call SendActiveXHTML()
			
		Else '<!-- rptServer.RunReport() 失敗 -->
			
			Call SendRunReportError()
		End If
			
		Set rptServer = Nothing

		Call CloseAndCleanup()

'★★★★ここまで★★★★★

	end if

	'データベース接続解除
	call cfCloseDatabase
    
end sub
%>

<%
Sub asDataNoneHTML()
'************************************************************************
'*  関数名　　: Sub asDataNone_HTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************

	'HTML作成
	%>
	<body onload="setTimeout('csClrRPTSTATUS()',3000)">
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
	<strong><font color="red" size=3 >検索データはありませんでした</font></strong>
	<p>
	<form target="RptFrame">
	<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
	</form>
	</TD>
	</TR>
	</TABLE>
	</body>
	</html>
	<%
end sub
%>

