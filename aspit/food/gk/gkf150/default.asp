<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : フレームを表示（FCジー）
'*  備考            :
'*  更新履歴        : 2002/11/29 Ver 001 版数を001とする  by 山村
'*                  : 2003/03/25 Rev 1.1.0 売上日表示対応  by toho大森
'*                  : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*                  : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 19.05.21 -->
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

	SESSION("PROCID") = "GKF150"
	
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
	xListAsp = "list.asp?hdnSiireCD=" & Request("hdnSiireCD")		'仕入先CD
	xListAsp = xListAsp & "&hdnTenpoCD=" & Request("hdnTenpoCD")	'店舗CD
	xListAsp = xListAsp & "&hdnSeisanbi=" & Request("hdnSeisanbi")	'精算仕入日
	xListAsp = xListAsp & "&hdnDenpyoNo=" & Request("hdnDenpyoNo")	'伝票番号
	xListAsp = xListAsp & "&hdnNouhinbi=" & Request("hdnNouhinbi")	'仕入日（=出荷日）
	xListAsp = xListAsp & "&hdnSai=" & Request("hdnSai")			'差異金額
	xListAsp = xListAsp & "&hdnUriagebi=" & Request("hdnUriagebi")	'売上日
	xListAsp = xListAsp & "&hdnselKigyo=" & Request("hdnselKigyo")	'企業CD
    xListAsp = xListAsp & "&hdnSaiZeinuki=" & Request("hdnSaiZeinuki")  '差異税抜金額
    xListAsp = xListAsp & "&hdnSaiTax=" & Request("hdnSaiTax")	        '差異消費税
    xListAsp = xListAsp & "&hdnOldFlg=" & xIntOldFlg	        'レイアウト表示制御フラグ
	Dim xCommandAsp
	xCommandAsp = "command.asp?hdnselKigyo=" & Request("hdnselKigyo")		'企業CD
	xCommandAsp = xCommandAsp & "&hdnSiireCD=" & Request("hdnSiireCD")		'仕入先CD
	xCommandAsp = xCommandAsp & "&hdnTenpoCD=" & Request("hdnTenpoCD")		'店舗CD
	xCommandAsp = xCommandAsp & "&hdnDenpyoNo=" & Request("hdnDenpyoNo")	'伝票番号
	xCommandAsp = xCommandAsp & "&hdnSai=" & Request("hdnSai")				'差異金額
    xCommandAsp = xCommandAsp & "&hdnSaiZeinuki=" & Request("hdnSaiZeinuki")  '差異税抜金額
    xCommandAsp = xCommandAsp & "&hdnSaiTax=" & Request("hdnSaiTax")	        '差異消費税
    xCommandAsp = xCommandAsp & "&hdnOldFlg=" & xIntOldFlg	        'レイアウト表示制御フラグ
	Dim xMeisaiAsp
	xMeisaiAsp = "meisai.asp?hdnselKigyo=" & Request("hdnselKigyo")		'企業CD
	xMeisaiAsp = xMeisaiAsp & "&hdnSiireCD=" & Request("hdnSiireCD")	'仕入先CD
	xMeisaiAsp = xMeisaiAsp & "&hdnTenpoCD=" & Request("hdnTenpoCD")	'店舗CD
	xMeisaiAsp = xMeisaiAsp & "&hdnDenpyoNo=" & Request("hdnDenpyoNo")	'伝票番号
    xMeisaiAsp = xMeisaiAsp & "&hdnOldFlg=" & xIntOldFlg	        'レイアウト表示制御フラグ
%>
<% if xIntOldFlg = 1 then %>
<frameset rows="185px,*" frameborder="yes" border="1" framespacing="1" cols="*">
<% else %>
<frameset rows="210px,*" frameborder="yes" border="1" framespacing="1" cols="*">
<% end if %>
	<frameset cols="*,420px,120px" frameborder="yes" border="1" framespacing="1" rows="*">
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
'*  更新履歴    : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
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
    xSql = xSql & " WHERE 企業CD = " & Clng(Request("hdnselKigyo"))
    xSql = xSql & " AND 仕入先CD = " & Clng(Request("hdnSiireCD"))
    xSql = xSql & " AND '" & xBaseDate & "' < LEFT(DBO.FN_GETGETSUDOHANNI2(M.軽減税率開始日, S.締日,1),10)"
	If cfGetSearchData(xSql,xResult,True) = SQL_SUCCESS Then
		If xResult > 0 Then
			afIsMode = 1
		End If
	End If

End Function
%>


