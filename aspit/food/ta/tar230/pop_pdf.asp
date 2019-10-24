<!-- pop_pdf.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<%
'************************************************************************
'*  ファイル名　  : pop_pdf.asp
'*  機能概要　　　: PDF画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.7.26 新規作成 by 池松
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************

	Dim xOtutPtn
	
	'縦か横の設定
	If CStr(Request("outPutKind")) = "1" Then
		'グラフ出力時…縦
		xOutPtn = 0
	Else
		'PDF帳票出力時…横
		xOutPtn = 1
	End If
	
	
	Call csShowPdf(Request("hidPdfName"), "予算実績表(店舗別)プレビュー", xOutPtn, "A4")
%>
