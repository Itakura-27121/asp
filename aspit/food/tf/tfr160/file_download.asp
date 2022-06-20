<%@ Language=VBScript %>
<% Option Explicit %>
<!-- file_download.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*	ファイル名		: file_download.asp
'*	機能概要		: ダウンロード処理を行なう
'*	備考			:
'*  更新履歴　　　  : Rev 12.12.10 新規作成 by 井上
'*                  : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
Dim xstrCsv    
Dim xintIdx_c
Dim xintIdx_r
Dim xpstrHeadder(1,7)	'ﾍｯﾀﾞｰ情報

    'ﾀﾞｳﾝﾛｰﾄﾞ
    Response.Expires = 0
    Response.Buffer = true
	
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/x-download"

    Response.AddHeader "Content-disposition", "attachment; filename=" & Trim(CStr(Request("hidDownloadFileName")))
	
	'ﾍｯﾀﾞｰ情報を設定
	xpstrHeadder(0, 0)="店舗名"
	xpstrHeadder(0, 1)="日付"
	xpstrHeadder(0, 2)="科目コード"
	xpstrHeadder(0, 3)="科目名"
	xpstrHeadder(0, 4)="購入先"
	xpstrHeadder(0, 5)="品名"
	xpstrHeadder(0, 6)="入金額"
	xpstrHeadder(0, 7)="出金額"
	xpstrHeadder(1, 0)="0"
	xpstrHeadder(1, 1)="0"
	xpstrHeadder(1, 2)="1"
	xpstrHeadder(1, 3)="0"
	xpstrHeadder(1, 4)="0"
	xpstrHeadder(1, 5)="0"
	xpstrHeadder(1, 6)="1"
	xpstrHeadder(1, 7)="1"
	
	'ﾃﾞｰﾀｸﾘｱ
	xstrCsv = ""
	'ﾍｯﾀﾞｰｾｯﾄ
	for xintIdx_c = 0 to ubound(xpstrHeadder,2)
		xstrCsv = xstrCsv & """" & xpstrHeadder(0,xintIdx_c) & ""","
    next
    xstrCsv = xstrCsv & VbNewLine
	
	'ｶｳﾝﾀ初期化
	xintIdx_r = 0
    Do until xintIdx_r > Clng(cfNullToZero(Request("hidRow")))
		for xintIdx_c = 0 to ubound(xpstrHeadder,2)
			'数値判断
			if cint(xpstrHeadder(1,xintIdx_c))=0 then
				'文字列
				xstrCsv = xstrCsv & """" & Trim(cstr(cfNullToDefault(Request("hidarrTempDataTbl_" & xintIdx_c & "_" & xintIdx_r),""))) & ""","
			else
				'数値
				xstrCsv = xstrCsv & Request("hidarrTempDataTbl_" & xintIdx_c & "_" & xintIdx_r) & ","
			end if
        next
        xstrCsv = xstrCsv & VbNewLine
        xintIdx_r = xintIdx_r + 1
	    Response.Write xstrCsv
	    Response.flush
		xstrCsv=""
    loop
%>
