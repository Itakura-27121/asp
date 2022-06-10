<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.6.10 default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../fmf050/default_js.asp"-->
<!--#INCLUDE FILE="../fmf050/meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : degfault.asp
'*  機能概要    : 初期画面を表示
'*  備考        : 
'*  更新履歴    : 2008/12/01 Rev 8.12.1   新規作成 by 山村
'*              : 2009/04/06 Rev 9.4.6    メーカーログイン対応
'*              :                         原産国検索にあいまい検索を追加
'*              :                         原産国に優先順位を追加
'*              :                         原材料原産地による検索を追加 by 鈴木
'*              : 2009/05/18 Rev 9.5.18   アレルゲン物質を含まない場合の検索条件連結をANDで行うよう修正
'*              :                         原材料・原材料原産地のあいまい検索への複数入力対応 by 鈴木
'*              : 2009/07/17 Rev 9.7.17   検索結果が検索上限数を超えてから条件入力画面に戻った場合、前回の入力条件を表示するように修正 by 鈴木
'*              : 2009/11/09 Rev 9.11.9   検索性の改善、企業登録情報への対応 by 鈴木
'*              : 2010/07/12 Rev 10.7.12  PB/NB分類項目追加　by 神田
'*              : 2010/09/09 Rev 10.9.9   商品関連有無リンク追加、原材料に「含まない」追加　by 樋野
'*              : 2010/10/18 Rev 10.10.18 商品情報検索にAND,OR,含まないの選択を追加
'*              :                         規格名検索を追加 by 鈴木
'*              : Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*              : Rev 12.3.21 DL可能最大商品数の設定に対応 by 鈴木
'*              : Rev 13.10.30 ASPIT使用終了日+1年を過ぎていないメーカーが検索されない不具合を修正 by 田坂
'*              : Rev 14.6.30 DL履歴は過去２か月分を表示 by 樋野
'*              : Rev 14.7.3  食の安心二次対応 by 鶴田
'*              : Rev 14.9.12 企業公開商品の抽出条件修正 by 末永
'*              : Rev 15.5.19  商品関連有無が画面で選択した企業/仕入先以外で関連付けされたものも対象となるバグ修正 by tamura
'*              : Rev 19.1.25  No.18_058 食の安心の改善要件(s-902)ｱﾚﾙｹﾞﾝ情報に*:後日登録を追加 by 酒匂
'*              : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.6.10  V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>商品データ照会</title>
</head>
<script language="javascript">
<!--
	history.forward(); 
//-->
</script>


<%
	SESSION("PROCID") = "FMF050"
	'メイン
	Call Main
%>

<%
Sub Main()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	If Request.QueryString("hidKbn") = 1 Then
	    Call csCheckUseFunctionFDB(SESSION("PROCID"))
    Else
	    Call csCheckUseFunction(SESSION("PROCID"))    
    End If	
%>
<frameset rows="55px,*" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset cols="*,250px" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp?hidKbn=<%=Request.QueryString("hidKbn")%>"  marginheight="5px" marginwidth="5px">
	</frameset>
	<frameset>
		<!--明細のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="meisai.asp?hidKbn=<%=Request.QueryString("hidKbn")%>" marginheight="5px" marginwidth="5px">
	</frameset>
</frameset>
	
<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>s
</noframes>
</html>
<%
End Sub
%>
