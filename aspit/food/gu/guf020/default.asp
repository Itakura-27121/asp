<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : フレームを表示
'*  備考            :
'*  更新履歴        : 2000/01/24 Ver 001 版数を001とする  by 林田
'*                  : 2003/03/21 Rev 1.3.1 精算仕入日表示対応  by toho大森
'*                  : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
'*                  : 2010/07/27 Rev 10.7.27 金額表示区分追加  by 樋野
'*  　　　　　　　  : 2011/09/20 Rev 11.9.20 金額非表示対応 by y.ikematsu
'*				    : Rev 14.4.22 出荷訂正(新OR旧)画面起動判断処理追加 by 西野
'*				    : Rev 14.10.16 違算消込制御の買掛締ﾁｪｯｸTBL変更 by 西野
'*  　　　　　　　  : 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'*  　　　　　　　  : 2020/01/23 Rev 20.1.23 No.34 店舗価格、本部価格の表示の改修（s-1014) by 田中
'*				    : 2024/01/11 Rev 24.1.11 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'*				    : 2024/11/20 Rev 24.11.20 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）by 横尾
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 24.11.20 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>売掛明細照合</title>
</head>

<%

	SESSION("PROCID") = "GUF020"
	
	'メイン
	Call asMain
	
Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	'使用可能ユーザであるかどうかチェック
	'…しない。必ずポップアップでしか呼び出されないため。
	'Call csCheckUseFunction(SESSION("PROCID"))
	    
    Dim xIntOldFlg
    xIntOldFlg = afIsMode()

    Dim xIntChoaiFlg
    xIntChoaiFlg = 0
    if Request("isChoai") = "1" then
        xIntChoaiFlg = 1
    end if

	Dim xListAsp
	xListAsp = "list.asp?KigyoCD=" & Request("hdnKigyoCD")			'企業CD
	xListAsp = xListAsp & "&TenpoCD=" & Request("hdnTenpoCD")		'店舗CD
	xListAsp = xListAsp & "&Shiirebi=" & Request("hdnShiirebi")		'精算仕入日
	xListAsp = xListAsp & "&DenpyoNo=" & Request("hdnDenpyoNo")		'伝票番号
	xListAsp = xListAsp & "&Nouhinbi=" & Request("hdnNouhinbi")		'出荷日
	xListAsp = xListAsp & "&SaiKingaku=" & Request("hdnSai")		'差異金額
	xListAsp = xListAsp & "&Uriagebi=" & Request("hdnUriagebi")		'売上日
' --- add sta Rev 11.9.20 ---
	xListAsp = xListAsp & "&KingakuHyoji=" & Request("hdnKingakuHyoji") '金額表示ﾌﾗｸﾞ
' --- add end Rev 11.9.20 ---
    xListAsp = xListAsp & "&hdnSaiZeinuki=" & Request("hdnSaiZeinuki")  '差異税抜金額
    xListAsp = xListAsp & "&hdnSaiTax=" & Request("hdnSaiTax")	        '差異消費税
    xListAsp = xListAsp & "&hdnOldFlg=" & xIntOldFlg	        'レイアウト表示制御フラグ
' --- add end Rev 24.1.11 ---
    xListAsp = xListAsp & "&isChoai=" & xIntChoaiFlg		                        '帳合フラグ
    xListAsp = xListAsp & "&juchuShiiresakiCD=" & Request("hdnJuchuShiiresakiCD")   '受注仕入先CD
    xListAsp = xListAsp & "&juchuEigyoshoCD=" & Request("hdnJuchuEigyoshoCD")       '受注営業所CD

	Dim xCommandAsp
	xCommandAsp = "command.asp?KigyoCD=" & Request("hdnKigyoCD")		'企業CD
	xCommandAsp = xCommandAsp & "&TenpoCD=" & Request("hdnTenpoCD")		'店舗CD
	xCommandAsp = xCommandAsp & "&DenpyoNo=" & Request("hdnDenpyoNo")	'伝票番号
	xCommandAsp = xCommandAsp & "&SaiKingaku=" & Request("hdnSai")		'差異金額
	xCommandAsp = xCommandAsp & "&hdnOldFlg=" & xIntOldFlg	        'レイアウト表示制御フラグ
' --- add end Rev 24.1.11 ---
	xCommandAsp = xCommandAsp & "&isChoai=" & xIntChoaiFlg                                  '帳合フラグ
	xCommandAsp = xCommandAsp & "&juchuShiiresakiCD=" & Request("hdnJuchuShiiresakiCD")     '受注仕入先CD
	xCommandAsp = xCommandAsp & "&juchuEigyoshoCD=" & Request("hdnJuchuEigyoshoCD")         '受注営業所CD

	Dim xMeisaiAsp
	xMeisaiAsp = "meisai.asp?KigyoCD=" & Request("hdnKigyoCD")			'企業CD
	xMeisaiAsp = xMeisaiAsp & "&TenpoCD=" & Request("hdnTenpoCD")		'店舗CD
	xMeisaiAsp = xMeisaiAsp & "&DenpyoNo=" & Request("hdnDenpyoNo")		'伝票番号
	xMeisaiAsp = xMeisaiAsp & "&KingakuKbn=" & Request("hdnKingakuKbn")	'金額表示区分
' --- add sta Rev 11.9.20 ---
	xMeisaiAsp = xMeisaiAsp & "&KingakuHyoji=" & Request("hdnKingakuHyoji") '金額表示ﾌﾗｸﾞ
' --- add end Rev 11.9.20 ---   
    xMeisaiAsp = xMeisaiAsp & "&hdnOldFlg=" & xIntOldFlg	        'レイアウト表示制御フラグ
' --- add end Rev 24.1.11 ---
    xMeisaiAsp = xMeisaiAsp & "&isChoai=" & xIntChoaiFlg                                '帳合フラグ
    xMeisaiAsp = xMeisaiAsp & "&juchuShiiresakiCD=" & Request("hdnJuchuShiiresakiCD")   '受注仕入先CD

    'フレームのサイズ調整
    Dim xHeight
    if xIntOldFlg = 1 then
        xHeight = 165
    else
        xHeight = 190
    end if

    if xIntChoaiFlg = 1 then
        xHeight = xHeight + 35
    end if

%>
<frameset rows="<%=xHeight & "px,*"%>" frameborder="yes" border="1" framespacing="1" cols="*">
	<frameset cols="*,400px,120px" frameborder="yes" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="<% =xListAsp %>" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="<% =xCommandAsp %>" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="auto" src="<% =xMeisaiAsp %>" marginheight="5px" marginwidth="5px">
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

Function afIsMode()
'************************************************************************
'*  関数名      : Function afIsMode()
'*  版数        : 001
'*  機能概要    : 内税対応/未対応の判定
'*  戻り値      : 0:内税対応モード、1:内税非対応モード
'*  備考        :
'*  更新履歴    : 2019/05/27 Rev 19.05.27 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
    Dim xSql
    Dim xResult
	
	afIsMode = 0

    Dim xBaseDate
    If Len(Trim(Request("hdnShiirebi"))) = 0 then
        xBaseDate = Request("hdnUriagebi")
    Else
        xBaseDate = Request("hdnShiirebi")
    End If
	'SQL文
    xSql = " SELECT"  
    xSql = xSql & " COUNT(*)" 
    xSql = xSql & " FROM M_企業仕入先 S" 
    xSql = xSql & " LEFT JOIN M_ｺﾝﾄﾛｰﾙ M ON M.ID=1" 
    xSql = xSql & " WHERE S.企業CD = " & Clng(Request("hdnKigyoCD"))
    xSql = xSql & "  AND S.仕入先CD = " & Clng(Session("wk_ComCD"))
    xSql = xSql & "  AND '" & xBaseDate & "' < LEFT(DBO.FN_GETGETSUDOHANNI2(M.軽減税率開始日, S.締日,1),10)"
	If cfGetSearchData(xSql,xResult,True) = SQL_SUCCESS Then
		If xResult > 0 Then
			afIsMode = 1
		End If
	End If

End Function

%>

