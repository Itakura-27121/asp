<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.1.21 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「買掛明細照合」・初期アクセスファイル
'*  備考        : 
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 林田
'*              : 2003/03/25 Rev 1.3.1 売上日表示対応  by toho大森
'*              : Rev 6.10.13  違算消込機能追加 by T.Yoshimura
'*              : Rev 7.1.23   FCザー対応 by 香山
'*              : Rev 11.12.9  違算消込時に在庫Fの仕入数量更新処理を追加 by 鈴木
'*              : Rev 14.4.22  仕入訂正(新OR旧)画面起動判断処理追加 by 西野
'*              : Rev 15.11.19 No.15_062 棚卸評価単価の計上仕様改善 G_在庫Fの更新方法修正 by 吉村
'*              : Rev 16.10.12 違算消込で数量0に訂正した場合に、その月に他の仕入データが無いと最終仕入単価が0で更新される不具合修正 by 森川
'*			    : Rev 19.5.8   軽減税率対応(s-57)のため処理を追加 by 小川
'*              : Rev 19.7.31  【保守対応】LOOP JOIN 追加によるレスポンス対応 by tamura
'*              : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'フレームを表示
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>買掛明細照合</title>
</head>

<%

	SESSION("PROCID") = "GKF130"
	
	'メイン
	Call asMain
	
Sub asMain()

    Dim xIntOldFlg
    xIntOldFlg = afIsMode()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	'…しない。必ずポップアップでしか呼び出されないため。
	'Call csCheckUseFunction(SESSION("PROCID"))
	    
	Dim xListAsp
	xListAsp = "list.asp?hdnDenpyoNo=" & Request("hdnDenpyoNo")						'伝票番号
	xListAsp = xListAsp & "&hdnKigyoCD=" & Request("hdnKigyoCD")					'企業CD
	xListAsp = xListAsp & "&hdnTenpoCD=" & Request("hdnTenpoCD")					'店舗CD
	xListAsp = xListAsp & "&hdnShiiresakiCD=" & Request("hdnShiiresakiCD") 			'仕入先CD
	xListAsp = xListAsp & "&hdnKingakuKbn=" & Request("hdnKingakuKbn") 				'金額表示区分
	xListAsp = xListAsp & "&hdnProcID=" & Request("hdnProcID")                      '呼出元PROCID
    xListAsp = xListAsp & "&hdnOldFlg=" & xIntOldFlg	                            'レイアウト表示制御フラグ
%>
<% if xIntOldFlg = 1 then %>
<frameset rows="165px,*" frameborder="yes" border="1" framespacing="1" cols="*">
<% else %>
<frameset rows="185px,*" frameborder="yes" border="1" framespacing="1" cols="*">
<% end if %>

	<frameset cols="*,385px,120px" frameborder="yes" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraList" scrolling="no" src="<% =xListAsp %>" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
'*  更新履歴    : 2019/06/06 Rev 19.06.06 No.18_015 軽減税率対応(s-57) by 小川
'************************************************************************
    Dim xSql
    Dim xResult
	
	afIsMode = 0

    Dim xBaseDate
    If Len(Trim(Request("hdnSeisanbi"))) = 0 then
        xBaseDate = Request("hdnUriagebi")
    Else
        xBaseDate = Request("hdnSeisanbi")
    End If

	'SQL文
    xSql = " SELECT"  
    xSql = xSql & " COUNT(*)" 
    xSql = xSql & " FROM M_企業仕入先 S" 
    xSql = xSql & " LEFT JOIN M_ｺﾝﾄﾛｰﾙ M" 
    xSql = xSql & " ON M.ID=1"  
    xSql = xSql & " WHERE 企業CD = " & Clng(Request("hdnKigyoCD"))
    xSql = xSql & " AND 仕入先CD = " & Clng(Request("hdnShiiresakiCD"))
    xSql = xSql & " AND '" & xBaseDate & "' < LEFT(DBO.FN_GETGETSUDOHANNI2(M.軽減税率開始日, S.締日,1),10)"
	If cfGetSearchData(xSql,xResult,True) = SQL_SUCCESS Then
		If xResult > 0 Then
			afIsMode = 1
		End If
	End If

End Function

%>
