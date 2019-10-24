<!-- pop_pdf.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../thr060/const.asp"-->
<%
'************************************************************************
'*  ファイル名	: pop_pdf.asp
'*  機能概要	: PDF画面を表示
'*  備考		:
'*  更新履歴　　: Rev 13.9.18 新規作成 by 森川
'************************************************************************
 

	Call csShowPdf(Request("hidPdfName"), "本部受注照会" , "0", "A4")

%>
