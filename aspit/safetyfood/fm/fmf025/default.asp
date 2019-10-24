<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : FDB商品情報登録(企業)
'*  備考            :
'*  更新履歴        : 2009/11/04 Ver 9.11.4 新規作成  by 橋本
'*					: 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*					: 2010/08/23 Rev 10.8.23 食の安心改善対応（食材マスタ遷移機能追加他） by M.Iiduka
'*					: 2014/05/08 Rev 14.5.8  食の安心１次対応 (DB項目追加他) by 鶴田
'*              	: 2014/06/26 Rev 14.6.19 食の安心２次対応  by 鶴田
'*                  : 2014/09/11 Rev 14.9.11 食の安心３次対応(ITF、内訳が未入力時にｴﾗｰﾁｪｯｸを行わないよう修正・常時表示項目を非公開にしたときﾚｲｱｳﾄが崩れるﾊﾞｸﾞ修正)  by 西野
'************************************************************************
%>

<!-- Revision 14.9.11 -->

<HTML>
<HEAD>
<META name="VI60_DefaultClientScript" Content="VBScript">

<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>商品情報登録</title>
</HEAD>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "FMF025"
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
	Dim agGCd					'業者CD(食材ﾏｽﾀ)
	Dim agGSyokuzaiCd			'業者食材CD(食材ﾏｽﾀ)
	
	Dim xSql
	Dim xData()
	Dim xTemp
	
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
	agGCd = 0
	agGSyokuzaiCd = ""
	
	'引継ぎ情報の取得
	if Request("HyojiFlg") <> "" then
		agHyojiFlg = Request("HyojiFlg")
		agGyosyaCd = Request("GyosyaCd")
		agMakerCd = Request("MakerCd")
		agMakerPrvCd = Request("MakerPrvCd")
		agCmGoodsCd = Request("cmGoodsCd")
		agWkMakerCd = Request("MakerCd")
		agWkMakerPrvCd = Request("MakerPrvCd")
		agWkCmGoodsCd = Request("cmGoodsCd")
		agITFCode = Request("hidITFCode")
		agGSyokuzaiCd = Request("GSyokuzaiCd")
		agGCd = Request("GCd")
		agGSyokuzaiCd = Request("GSyokuzaiCd")
	end if
	
	'企業食材ﾏｽﾀから商品情報登録ﾎﾞﾀﾝ押下時、すでにﾃﾞｰﾀが存在している場合もあるため(登録後にﾎﾞﾀﾝ押下時)
	'表示ﾌﾗｸﾞ再設定のためﾃﾞｰﾀ存在ﾁｪｯｸ
	if Request("HyojiFlg")="1" and agMakerCd = "" then
		xSql = "SELECT 業者CD,メーカーコード,メーカープライベートコード,共通商品コード,ITFコード,FDBFLG"
		xSql = xSql & " FROM M_FDB商品関連_企業"
		xSql = xSql & " WHERE 業者CD=" & agGCd
		xSql = xSql & " AND 業者食材CD='" & agGSyokuzaiCd & "'"
		xSql = xSql & " AND 企業CD=" & Session("wk_ComCd")

		Select case cfMkArraySearchData(xSql,xTemp,xData,true)
			case SQL_SUCCESS
				agHyojiFlg = 1
				if xData(5,0) = "1" then
					agGyosyaCd = 0
				else
					agGyosyaCd = xData(5,0)
				end if
				agMakerCd = xData(1,0)
				agMakerPrvCd = xData(2,0)
				agCmGoodsCd = xData(3,0)
				agWkMakerCd = xData(1,0)
				agWkMakerPrvCd = xData(2,0)
				agWkCmGoodsCd = xData(3,0)
				agITFCode = xData(4,0)
				
			case SQL_NG
				call csOutputLogTxt(err.number, "(default.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf025")
		end select
	end if
	
	%>
<frameset rows="140px,*" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset cols="*,250px" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="../fmf020/title.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="../fmf020/command.asp?hidSentaku=1,1,0,0,0,0,0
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
													&GCd=<%=agGCd%>
													&GSyokuzaiCd=<%=agGSyokuzaiCd%>" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	</frameset>
	<frameset cols="250px,*" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--リストのファイル指定(下左)-->
		<frame name="fraList" scrolling="auto" src="../fmf020/list.asp?hidSentaku=1,1,0,0,0,0,0
													&hyojiFlg=<%=agHyojiFlg%>
													&selectID=<%=agSelectId%>" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--明細のファイル指定(下右)-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp"  MARGINHEIGHT="5px" MARGINWIDTH="5px">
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
