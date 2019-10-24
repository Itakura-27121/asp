<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 16.5.18 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<%
'************************************************************************
'*	ファイル名	: default.asp
'*  機能概要	: 初期画面表示
'*  備考		:
'*  更新履歴	: Rev 7.11.7   新規作成 by 山村
'*  更新履歴　	: Rev 9.7.2    ポケットフーズ2次フェーズ対応 by M.Iiduka
'*              : Rev 16.5.18  価格0円登録可能対応 by tamura
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>キャンペーン商品設定</title>
</head>
<script Language="JavaScript">
<!--
history.forward(); 
//-->
</script>

<%
	SESSION("PROCID") = "GMFF00"
	'メイン
	call asMain
	
	
Sub asMain()


	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	call csCheckUseFunction(SESSION("PROCID"))

 	'kensaku.asp 日付部より遷移で全店or業態より遷移(業態・店舗選択画面)
	if (cint(request("hidPushFlg"))=0) and (cint(request("hidSetteiTaisyo"))<>1) then	%>
		<frameset rows="380px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
<%	else	%>
	<% if cint(request("hidSeniPhase"))=0 then	%>
		<frameset rows="375px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
	<% else	%>
		<frameset rows="380px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
	<% end if	%>
<%	end if	%>
		<frameset cols="*,480px,130px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" marginheight="5px" marginwidth="5px"
				src="poptitle.asp?hidSeniPhase=<%=request("hidSeniPhase")%>&
				hidTirasiCd=<%=request("hidTirasiCd")%>&
				hidKikan=<%=request("hidKikan")%>&
				hidTirasiNm=<%=Trim(request("hidTirasiNm"))%>&
				hidPushFlg=<%=request("hidPushFlg")%>&
				hidTaisyoCd=<%=request("hidTaisyoCd")%>&
				hidTaisyoNm=<%=Trim(request("hidTaisyoNm"))%>&
				hidSetteiTaisyo=<%=Trim(request("hidSetteiTaisyo"))%>&
				hidDateTime=<%=Trim(request("hidDateTime"))%>&
				hidBunrui=<%=Trim(request("hidBunrui"))%>&
				hidTirasiTaisyoKbn=<%=Trim(request("hidTirasiTaisyoKbn"))%>">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="no" src="../../null.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(左下)--><A HREF="../../gmfe90/command.asp">../../gmfe90/command.asp</A>
			<frame name="fraCommand" scrolling="no" 
			src="popcommand.asp?hidPushFlg=<%=request("hidPushFlg")%>&
			hidSetteiTaisyo=<%=Trim(request("hidSetteiTaisyo"))%>&
			hidSeniPhase=<%=request("hidSeniPhase")%>&
			hidTirasiTaisyoKbn=<%=Trim(request("hidTirasiTaisyoKbn"))%>" marginheight=5px marginwidth=5px>
		</frameset>
		<!--明細部分のファイル指定(右)-->
		<frame name="fraMeisai" scrolling="auto" src="../../null.asp" marginheight=5px marginwidth=5px>
	</frameset>
	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>
	<%
end sub
%>