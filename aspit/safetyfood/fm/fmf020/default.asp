<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.6.3 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : FDB商品情報登録
'*  備考        :
'*  更新履歴    : 2008/12/18 Ver 8.12.18 新規作成  by 土井
'*              : 2009/04/07 Ver 8.4.7 　メーカー対応  by 土井
'*              : 2009/09/08 Rev 9.9.8 原材料のみ入力があり、配合の入力がない場合のバグ修正  by 山村
'*              : 2009/11/04 Rev 9.11.4 企業による商品登録など　by 橋本
'*              : 2010/06/15 Rev 10.6.15 WK保持時間の取得バグ修正 by M.Iiduka
'*              : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*              : 2010/08/23 Rev 10.8.23 食の安心改善対応（食材マスタ遷移機能追加他） by M.Iiduka
'*              : 2010/12/07 Rev 10.12.7 ﾒｰｶｰなりすまし仕入先ﾛｸﾞｲﾝ時閲覧バグ修正 by M.Iiduka
'*              : 2010/12/17 Rev 10.12.17 ﾒｰｶｰなりすまし仕入先ﾛｸﾞｲﾝ時閲覧時に画像がでないバグ修正 by M.Iiduka
'*              : 2010/12/22 Rev 10.12.22 レイアウト修正  by M.Iiduka
'*              : 2012/03/30 Rev 12.3.30 表入力ﾎﾟｯﾌﾟｱｯﾌﾟ画面の修正  by 土井
'*              : Rev 12.10.1  品質230対応にあわせて各所既存バグ修正 by 鈴木
'*              : Rev 12.11.8  JICFS選択画面上部のリンク押下後に小分類を選択するとjavascriptエラーが発生する不具合を修正 by 田坂
'*              : Rev 12.11.9  情報公開可能年月日を考慮してしまう不具合を修正 by 田坂
'*              : 2014/06/26 Rev 14.6.19 食の安心２次対応  by 鶴田
'*              : 2014/09/11 Rev 14.9.11 食の安心３次対応(ITF、内訳が未入力時にｴﾗｰﾁｪｯｸを行わないよう修正・常時表示項目を非公開にしたときﾚｲｱｳﾄが崩れるﾊﾞｸﾞ修正)  by 西野
'*              : Rev 16.3.2  全角チェックの不具合修正（"´¨±×÷°§¶"を2バイトとして数えるように修正） by 森川
'*              : Rev 16.5.27  16_019 FDB画像履歴データ削除対応 by 八太
'*              : Rev16.12.20    品質規格行数($区切り数)が検査項目/管理基準/検査頻度いずれか一致しない場合エラーとなる不具合修正 by tamura
'*              : Rev19.1.25 No.18_058 食の安心の改善要件(s-902)ﾏｽﾀｺｰﾄﾞﾘｽﾄのｺｰﾄﾞ値に*が含まれる場合のｾﾚｸﾄﾎﾞｯｸｽの表示順修正 by 酒匂
'*              : Rev 19.2.13 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) ASP画面遷移を一部PHP新画面へ切替 by 藤本
'*              : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'*              : Rev 21.7.16  【保守対応】 No.269 商品情報が登録できない(help-6895) by 鈴木
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.1.14  No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'*              : Rev 22.6.3   No.278 食の安心情報サービス　アレルゲン項目追加対応（s-1128） by 鈴木
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>商品情報登録</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "FMF020"
	'メイン
	Call asMain
	
Sub asMain()
	
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	Dim agHyojiFlg					'表示ﾌﾗｸﾞ
	Dim agSelectId					'ｾﾚｸﾄﾎﾞｯｸｽ選択値
	Dim agGyosyaCd					'業者ｺｰﾄﾞ
	Dim agMakerCd					'ﾒｰｶｰｺｰﾄﾞ
	Dim agMakerPrvCd				'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
	Dim agCmGoodsCd					'共通商品ｺｰﾄﾞ
	Dim agWkMakerCdKbn				'ﾒｰｶｰｺｰﾄﾞ区分
	Dim agWkMakerCd					'ﾒｰｶｰｺｰﾄﾞ
	Dim agWkMakerPrvCd				'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
	Dim agWkCmGoodsCd				'共通商品ｺｰﾄﾞ
	Dim agRepeadChk					'重複ｴﾗｰﾁｪｯｸﾌﾗｸﾞ
	Dim agITFCode
	Dim agSinkiFlg
	Dim agKosin
	Dim agJisyaSyohin				'自社登録商品
	Dim agGCd						'業者CD(食材ﾏｽﾀ)
	Dim agGSyokuzaiCd				'業者食材CD(食材ﾏｽﾀ)
	
	agHyojiFlg = 0
	agSelectId = 0
	agGyosyaCd = ""
	agMakerCd = ""
	agMakerPrvCd = ""
	agCmGoodsCd = ""
	agWkMakerCdKbn = ""
	agWkMakerCd = ""
	agWkMakerPrvCd = ""
	agWkCmGoodsCd = ""
	agRepeadChk = 0
	agITFCode = ""
	agSinkiFlg = 0
	agKosin = ""
	agJisyaSyohin = 0
	agGCd = 0
	agGSyokuzaiCd = ""	
	
	'引継ぎ情報の取得
	if Request("HyojiFlg") <> "" then
		'一覧より起動	
		agHyojiFlg = Request("HyojiFlg")
		agGyosyaCd = Request("GyosyaCd")
		agMakerCd = Request("MakerCd")
		agMakerPrvCd = Request("MakerPrvCd")
		agCmGoodsCd = Request("CmGoodsCd")
		agWkMakerCd = Request("MakerCd")
		agWkMakerPrvCd = Request("MakerPrvCd")
		agWkCmGoodsCd = Request("CmGoodsCd")
		agITFCode = Request("hidITFCode")
		agJisyaSyohin = Request("OwnRegistFlg")
		agGCd = Request("GCd")
		agGSyokuzaiCd = Request("GSyokuzaiCd")
	end if

	agSelectId = 0
	
	%>
<frameset rows="140px,*" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset cols="*,250px" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp?hidSentaku=1,1,0,0,0,0,0
													&hyojiFlg=<%=agHyojiFlg%>
													&selectID=<%=agSelectId%>
													&gyosyaCd=<%=agGyosyaCd%>
													&makerCd=<%=agMakerCd%>
													&makerPrvCd=<%=agMakerPrvCd%>
													&cmGoodsCd=<%=agCmGoodsCd%>
													&wkMakerCdKbn=<%=agWkMakerCdKbn%>
													&wkMakerCd=<%=agWkMakerCd%>
													&wkMakerPrvCd=<%=agWkMakerPrvCd%>
													&wkCmGoodsCd=<%=agWkCmGoodsCd%>
													&repeatChk=<%=agRepeadChk%>
													&ITFCode=<%=agITFCode%>
													&SinkiFlg=<%=agSinkiFlg%>
													&Kosin=<%=agKosin%>
													&JisyaSyohin=<%=agJisyaSyohin%>
													&GCd=<%=agGCd%>
													&GSyokuzaiCd=<%=agGSyokuzaiCd%>
													&hidflgSecretHin=<%=Request("hidflgSecretHin")%>
													&hidflgSecretKak=<%=Request("hidflgSecretKak")%>" 
													MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
	<frameset cols="250px,*" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--リストのファイル指定(下左)-->
		<frame name="fraList" scrolling="auto" src="list.asp?hidSentaku=1,1,0,0,0,0,0
													&hyojiFlg=<%=agHyojiFlg%>
													&selectID=<%=agSelectId%>" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--明細のファイル指定(下右)-->
			<frame name="fraMeisai" scrolling="no" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
</frameset>

<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
	<%
end sub
%>
