<!-- Revision 11.6.23 vbs_html.asp -->
<%
'************************************************************************
'*  モジュール名	: 共通HTML関数
'*  版数			: 11.6.23
'*  機能概要		: 
'*  備考			: 
'*  更新履歴		: Rev 11.6.23 新規作成 by T.Yamamura
'************************************************************************
%>
<%
Sub csIncludeDetailAnalyzeJavascriptHtmlHeader()
'************************************************************************
'*  関数名		: Sub csIncludeCommonJavascriptHtmlHeader()
'*  版数		: 11.6.23
'*  機能概要	: 詳細分析Javascriptインクルードを行うHTMLヘッダ文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴		: Rev 11.6.23 新規作成 by T.Yamamura
'************************************************************************
%>
<link rel="StyleSheet" type="text/css" href="ss_frame.css">
<script type="text/javascript" src="../../../food/common_t/layer/detailanalyze/js_common.js"></script>
<script type="text/javascript" language="JavaScript">
</script>
<%
End Sub
%>

<%
Sub csDetailAnalyzeDivHtml()
'************************************************************************
'*  関数名		: Sub csCommonDivHtml()
'*  版数		: 11.6.23
'*  機能概要	: 詳細分析Divを書き出すHTML文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴		: Rev 11.6.23 新規作成 by T.Yamamura
'************************************************************************
%>
<%'詳細分析設定画面%>
<div id="divDetailAnalyze" class="PopupWrapper" style="width:95%; top:80px; left:10px; padding:10px; background-color:white;">
</div>
<%
End Sub
%>

<%
Sub csDetailAnalyzeHtml_NoFrame()
'************************************************************************
'*  関数名		: Sub csCommonDivHtml_NoFrame()
'*  版数		: 11.6.23
'*  機能概要	: 詳細分析Divを書き出すHTML文を作成(フレーム無し画面向け)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴		: Rev 11.6.23 新規作成 by T.Yamamura
'************************************************************************
%>
<%'ポップアップ表示時操作ブロック ※divだとwidth100%で少しはみ出るのを回避%>
<table id="idPopupBackgroundWrapper" class="PopupBackgroundWrapper">&nbsp;
<tr><td></td></tr>
</table>

<%'カレンダー表示%>
<div id="divCalender" class="PopupWrapper" style="width:350px; top:0px; left:0px; background-color:white;">
</div>
<%
End Sub
%>
