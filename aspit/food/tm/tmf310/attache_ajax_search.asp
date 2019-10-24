<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->
<%
'************************************************************************
'*  ファイル名	: attache_ajax_search.asp
'*  機能概要	: 検索処理時のajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim apstrLogName	'ログ出力用名称
	Dim aplngKigyoCd
	Dim apintPhase
	Dim aplngGyotaiCd
	Dim aplngTenpoCd
	Dim apstrMenuCd
	Dim apstrRecipeKbn
	Dim apintAttacheSonzaiFlg
	Dim apstrTaisyobi
	Dim apstrOldNewKbn
	Dim apintGyotaiTenpoTransitionFlg
	
	'主処理
	Call asMain
	

Sub asMain

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'POSTされた値を取得
	Call asRequestSet
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
		
		
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'■添付資料初期画面
	Call asAttacheHtml
	
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

End Sub


Sub asAttacheHtml
'************************************************************************
'*	ファイル名	: Sub asAttacheHtml
'*	機能概要	: 添付資料画面
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
<div>
	<iframe src="attache_iframe.asp?hidPhase=<%=P_CON_SHORI_MODE_ATTACHE%>&hidAttacheSonzaiFlg=<%=apintAttacheSonzaiFlg%>&hidSelGyotaiCd=<%=aplngGyotaiCd%>&hidSelTenpoCd=<%=aplngTenpoCd%>&hidSelMenuCd=<%=apstrMenuCd%>&hidTaisyobi=<%=apstrTaisyobi%>&hidRecipeKbn=<%=apstrRecipeKbn%>&hidOldNewKbn=<%=apstrOldNewKbn%>&hidGyotaiTenpoTransitionFlg=<%=apintGyotaiTenpoTransitionFlg%>&hidLogName=<%=apstrLogName%>" name="ifra_Upload" 
	 scrolling="no" width="100%" height="70px" frameborder="0" marginheight=0 marginwidth=0 framespacing=0>
	</iframe>
	<input type="hidden" name="hidAttacheSelGyotaiCd" id="hidAttacheSelGyotaiCd" value="<%=aplngGyotaiCd%>">
	<input type="hidden" name="hidAttacheSelTenpoCd"  id="hidAttacheSelTenpoCd"  value="<%=aplngTenpoCd%>">
	<input type="hidden" name="hidAttacheSelMenuCd"   id="hidAttacheSelMenuCd"   value="<%=apstrMenuCd%>">
</div>
<div id="divAttacheAfter"></div>
<%
End Sub


Sub asRequestSet
'************************************************************************
'*	ファイル名	: Sub asRequestSet
'*	機能概要	: リクエスト値のセット
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	apintPhase            = CInt(Trim(CStr(Request("hidPhase"))))
	apstrLogName 		  = cfRequestToCStr("hidLogName")
	aplngGyotaiCd         = cfRequestToCStr("hidSelGyotaiCd")
	aplngTenpoCd          = cfRequestToCStr("hidSelTenpoCd")
	apstrMenuCd           = cfRequestToCStr("hidSelMenuCd")
	apstrRecipeKbn        = cfRequestToCStr("hidDefRecipeTani")
	apstrTaisyobi         = cfRequestToCStr("hidTaisyobi")
	apstrOldNewKbn        = cfRequestToCStr("hidOldNewKbn")
	apintAttacheSonzaiFlg = 0
	If cfRequestToCStr("hidAttacheSonzaiFlg") <> "" Then
		apintAttacheSonzaiFlg = CInt(Trim(CStr(Request("hidAttacheSonzaiFlg"))))
	End If
	apintGyotaiTenpoTransitionFlg = cfRequestToCInt("hidGyotaiTenpoTransitionFlg",0)
End Sub
%>

