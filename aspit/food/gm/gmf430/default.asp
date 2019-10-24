<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/02 Ver 001 版数を001とする  by 林田
'*  更新履歴　　　: 2002/04/08 Rev 1.2.0 ボタンを上部に追加  by miyagi 
'*  更新履歴　　　: 2002/08/01 Rev 2.2.0 企業食材マスタ更新可  by miyagi 
'*  更新履歴　　　: 2003/09/29 Rev 3.9.29 企業側から規格が変更できるように対応(設定企業のみ)　by Yamamura 
'*  更新履歴　　　: 2003/12/22 Rev 3.12.22 企業側から終了日が変更できるように対応　by Yamamura 
'*  更新履歴　　　: 2004/02/13 Rev 4.2.13 承認終了時のアラート削除,使用食材設定追加　by Yamamura 
'*  更新履歴　　　: 2004/03/26 Rev 4.3.26 削除できないバグ修正　by Yamamura 
'*  更新履歴　　　: 2004/03/31 Rev 4.3.31 取扱終了日の日付チェック追加　by Yamamura 
'*  更新履歴　　　: 2004/10/06 Rev 4.10.6 店舗登録のない業態がある場合の入力支援のバグ修正　by Yamamura 
'*  更新履歴　　　: 2005/03/11 Rev 5.3.11 配送区分等の追加　by Motono
'*  更新履歴　　　: 2009/10/30 Rev 9.10.30 商品情報登録/表示ボタン追加　by hashimoto 
'*	更新履歴	  : 2010/07/30 Rev 10.7.30 PB/NB区分を追加　by Kanda
'*  更新履歴	  : 2010/07/30 Rev 10.7.30 商品情報登録/表示ボタン位置変更　by Kanda
'*　更新履歴　　　: 2011/01/11 Rev 11.1.11 食材関連対応 by 神田
'*　更新履歴　　　: 2011/03/02 Rev 11.3.2 バグ修正(企業食材一覧より遷移時正しく動かない) by 山村
'*　更新履歴　　　: 2011/03/09 Rev 11.3.9 バグ修正(取扱終了日／業者取扱終了日のチェック他) by M.Iiduka
'*　更新履歴　　　: 2011/07/26 Rev 11.7.26 新仕入先開始日は更新不要(UPDATE項目から削除) by M.Iiduka
'*　更新履歴　　　: 2011/08/05 Rev 11.8.5 本部単価のチェック処理を修正(固定金額以外で0が許可されていた) by M.Iiduka
'*　更新履歴　　　: 2011/08/31 Rev 11.8.31 複数仕入先と紐付く食材を承認した際にgmf910を開こうとするが閉じてしまうバグ修正 by 鈴木
'*　更新履歴　　　: 2011/12/26 Rev 11.12.26 企業食材CDに全角・禁則文字を入れた場合(他エラーチェックにかからない)、登録ＯＫとなるバグ修正 by M.Iiduka
'*　更新履歴　　　: 2011/12/28 Rev 11.12.28 ↑２次バグ修正（hiddenセット処理を移動したが、承認前後で行うようにした）by M.Iiduka
'*　更新履歴　　　: 2012/04/13 Rev 12.4.13 商品情報取得部にASPIT使用期間を考慮 by 酒匂 
'*　更新履歴　　　: 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'*　        　　　: 2013/05/29 Rev 13.5.29  項目『ロス管理対象区分』追加 by 佐藤
'*                : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
%>

<html>
<!-- Revision 14.6.17 -->

<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%if request("hdnKidouFlg") <> "1" then%>
<title>食材承認</title>
<%else%>
<title>企業食材マスタ</title>
<%end if%>
</head>

<%
	SESSION("PROCID") = "GMF430"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()
Dim Kidou
	Kidou = request("hdnKidouFlg")
	if request("hdnKidouFlg") = "" then Kidou = 0
	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="80px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp?hidKidouFlg=<%=request("hdnKidouFlg")%>" 
				   marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" 
				   src="command.asp?hidKigyoCD=<%=Request("hdnKigyoCD")%>
								   &hidSyokuzaiCD=<%=Request("hdnSyokuzaiCD")%>
								   &hidSiiresakiCD=<%=Request("hdnSiiresakiCD")%>
								   &hidGyosyaSyokuzaiCD=<%=Request("hdnGyosyaSyokuzaiCD")%>
								   &hidID=<%=Request("hdnID")%>
								   &hidKidouFlg=<%=Kidou%>
								   &hidTankaFlg=<%=Request("hdnTankaFlg")%>
								   &hidKShokuCdFlg=<%=Request("hdnTankaFlg")%>
								   &hidCommandPhase=2" 
				   marginheight="15px" marginwidth="5px">
		</frameset>
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraMeisai" src="syonin.asp?hidKigyoCD=<%=Request("hdnKigyoCD")%>
												&hidSyokuzaiCD=<%=Request("hdnSyokuzaiCD")%>
												&hidSiiresakiCD=<%=Request("hdnSiiresakiCD")%>
												&hidGyosyaSyokuzaiCD=<%=Request("hdnGyosyaSyokuzaiCD")%>
												&hidID=<%=Request("hdnID")%> 
												&hidKidouFlg=<%=Kidou%>
												&hidprogID=GMF430
												&hidTankaFlg=<%=Request("hdnTankaFlg")%>
												&hidKShokuCdFlg=<%=Request("hdnTankaFlg")%>
												&selHyoujiList=1"
			 marginheight="5px" marginwidth="5px">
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
