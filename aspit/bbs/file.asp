<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : file.asp
'*  版数　　　　　: 001
'*  機能概要　　　: インラインフレーム用ファイルアップロード
'*  備考　　　　　:
'*  更新履歴	  : 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  更新履歴　　　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'*  更新履歴　    : Rev 15.2.16 ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞｻｰﾊﾞ対応 by 樋野
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="defaultConnection.asp"-->
<%
	'■ 変数宣言
	Dim apstrSysDate	'ワーク操作用作成日時
	Dim apstrFileName	'ファイル名
	Dim apintMode		'モード変数
						'  1:投稿入力画面
						'  2:回答入力画面
	Dim apstrtProcid			'PGIDを設定
	Dim apstrtSessionId			'SessionIdを設定
	Dim apstrtDelFlg			'削除ﾌﾗｸﾞを設定
	
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<META http-equiv="Pragma" content="no-cache"> 
<META http-equiv="Cache-Control" content="no-cache"> 
<META http-equiv="Expires" content="0"> 
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<STYLE type="text/css">
<!--
.vb { visibility: visible; } /* 表示する */ 
.hd { visibility: hidden; } /* 表示しない */ 
-->
</STYLE>
<script type="text/javascript" src="../food/common/javascript/jquery.js"></script>
<TITLE>ファイルアップロード</TITLE>
<SCRIPT Language="JavaScript">
<!--
// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
    history.forward();

// ファイル選択時処理
function afFileSelect() {

    document.getElementById("wait_marquee").style.visibility = "visible";

    document.frmFileUpload.submit();
}

-->
</SCRIPT>
</HEAD>
<%
	'メイン処理
	Call asMain()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'*  更新履歴　: Rev 15.2.16 ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞｻｰﾊﾞ対応 by 樋野
'************************************************************************	
	'引継ぎ値取得
	apstrSysDate = Request("hidSysDate")
	apintMode = CInt(Request("hidMode"))
	apstrtProcid	 = Request("hidProcid")			'PGIDを取得
	apstrtSessionId	 = Request("hidSessionID")		'SessionIDを取得
	apstrtDelFlg	 = Request("hidDelFlg")		    '削除ﾌﾗｸﾞを取得
	
	    '添付ファイルの名称取得
    If Not afGetTenpuFileName(apstrFileName) Then
	    '処理エラーの場合
	    Call asErrorHTML()
	    Exit Sub
    End If
	
	'HTML作成
	Call asMakeHTML()
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'*  更新履歴　: Rev 15.2.16 ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞｻｰﾊﾞ対応 by 樋野
'************************************************************************
Dim xStyle

	'Androidの場合、input type="file"の文字が切れるバグ対応
	xStyle = ""
	If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
		xStyle = "width:300px;"
	End If
%>
<BODY>
<%If apstrFileName = ""  Then%>
<%'登録用フォーム%>
<FORM action ="fileUpload.asp?hidMode=<%= apintMode%>&hidProcid=<%= apstrtProcid%>&hidSessionID=<%= apstrtSessionID%>&hidSysDate=<%= apstrSysDate%>" method="post" enctype="multipart/form-data" name="frmFileUpload" >
    <TABLE>
        <tr>
            <td>
                <INPUT type="file"   name="fileInput" id="inputFile"  size="60" style="<%=xStyle%>" onchange="afFileSelect();">
            </td>
             <td NOWRAP width="200px" id="wait_marquee" style="visibility:hidden;">            
                <marquee><font  size="4" color="#FD8679"><b>アップロード中です。しばらくお待ちください。</b></font></marquee>              
             </td>
        </tr>
    </TABLE>
	<INPUT type="hidden" name="hidSysDate" value="<%= apstrSysDate%>">
	<INPUT type="hidden" name="hidProcid"           value="<%= apstrtProcid%>">
	<INPUT type="hidden" name="hidSessionID"           value="<%= apstrtSessionID%>">
</FORM>
<%Else%>
<%'削除用フォーム%>
<FORM action ="fileUpload.asp?hidMode=<%= apintMode%>&hidProcid=<%= apstrtProcid%>&hidSessionID=<%= apstrtSessionID%>&hidSysDate=<%= apstrSysDate%>&hidDelFlg=1" method="post" name="frmFileDelete">
	<%= apstrFileName%>
	<INPUT type="submit" name="btnSubmit" style="width:50px;height:20px" value="削除">
	<INPUT type="hidden" name="hidSysDate"  value="<%= apstrSysDate%>">
	<INPUT type="hidden" name="hidFileName" value="<%= apstrFileName%>">
	<INPUT type="hidden" name="hidMode"     value="<%= apintMode%>">
	<INPUT type="hidden" name="hidDelFlg"   value="1">
	<INPUT type="hidden" name="hidProcid"           value="<%= apstrtProcid%>">
	<INPUT type="hidden" name="hidSessionID"           value="<%= apstrtSessionID%>">
</FORM>
<%End If%>
</BODY>
</HTML>
<%
End Sub
%>


<%
Function afGetTenpuFileName(ByRef rstrSileName)
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: rstrSileName:ﾌｧｲﾙ名
'*  戻り値　　: True:成功、False失敗
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'*  更新履歴　: Rev 15.2.16 ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞｻｰﾊﾞ対応 by 樋野
'************************************************************************
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempData()
	
	afGetTenpuFileName = False

	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT ﾌｧｲﾙ名"
	xSql = xSql & "  FROM WM_ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
	xSql = xSql & " WHERE SESSIONID = '" & apstrtSessionId & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL文実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempData, True)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(Err.number, "afGetTenpuFileName(file.asp):" & Err.Description & "【SQL】" & xSql, "Error", "bbs")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し
			rstrSileName = ""
		Case SQL_SUCCESS
			'データ取得成功
			rstrSileName = xarrTempData(0,0)
	End Select
	
	'正常終了
	afGetTenpuFileName = True
End Function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'************************************************************************
%>
<BODY>
処理がタイムアウトになりました<BR>
時間をおいて再度実行してください。
</BODY>
</HTML>
<%
End Sub
%>