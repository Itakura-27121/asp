<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: Kigyo_serch.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 14.3.28 新規作成 by 森川
'*                : Rev 24.1.24 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
%>

<%
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	If Not afSessionCheck() Then
	    Exit Sub
	End If
	'HTML文作成
%>
    <html>
    <head>
    <meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
    <meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
    <title>企業検索</title>
    </head>
    <frameset frameborder="YES" border="0" rows="150,*,70"> 
	    <frame name="fraHed" scrolling="auto" src="hed.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&isChoai=<%=Request.QueryString("isChoai")%>">
	    <frame name="fraBody" scrolling="auto" src="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>">
	    <frame name="fraBottom" scrolling="auto" src="bottom.asp?selKigyo=<%=Request.QueryString("selKigyo")%>">
    </frameset>
    </html>
<%
End Sub

function afSessionCheck()
'************************************************************************
'*  関数名      : function afSessionCheck()
'*  機能概要    : セッションチェック
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        : common配下のcfSessionChkをコピーして作成
'*  更新履歴　　: Rev 14.3.28 新規作成 by 森川
'************************************************************************
	Dim cpstrChk
	Dim cKigyoChk
	Dim cBrcChk
	Dim cUserChk
	
	cpstrChk = Session("ComType")
	
	if (cpstrChk="") then
		Response.Redirect ("../../../common/errorselect.asp?errorCd=0")
		afSessionCheck = false
	else
		afSessionCheck = true
	end if

	'Rev 10.11.21 add セッションチェックに企業、店舗、ユーザIDを追加する
	cKigyoChk = Session("ComCD")
	if (cKigyoChk="") then
		Response.Redirect ("../../../common/errorselect.asp?errorCd=0")
		afSessionCheck = false
	else
		afSessionCheck = true
	end if
	cBrcChk = Session("BrcCD")
	if (cBrcChk="") then
		Response.Redirect ("../../../common/errorselect.asp?errorCd=0")
		afSessionCheck = false
	else
		afSessionCheck = true
	end if
	cUserChk = Session("LogonID")
	if (cUserChk="") then
		Response.Redirect ("../../../common/errorselect.asp?errorCd=0")
		afSessionCheck = false
	else
		afSessionCheck = true
	end if
	'Rev 10.11.21 end
	
	'ログオンデバイスの判別
	Call csSessionSetLogonDevice
	'対応チェック
	Select Case Session("LogonDevice")
		Case G_CON_IPAD, G_CON_IPHONE
			If agstrMultiDeviceFlag <> "1" Then
				Response.Redirect ("../../../common/errorselect.asp?errorCd=4")
				afSessionCheck = false
			End If
	End Select
	
End function
%>