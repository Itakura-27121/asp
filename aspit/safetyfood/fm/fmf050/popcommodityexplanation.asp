<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : popCommodityExplanation.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 商品関連有無の説明文を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/09/09 Rev 10.9.9 新規作成  by 樋野
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">

<script language="javascript">
<!--
	history.forward(); 
-->
</script>

<title><%=REQUEST("msgno") %>の説明</title>
</head>
<body>
<table class="tblCommand" style="color:red" align="left" height="80%" width="100%">
<tr align="left"><td nowrap align="left">
<%
SELECT CASE REQUEST("msgno")
    CASE "参照対象"
 %>
<strong>《参照対象》</strong><br><br valign="top">
参照対象とは、検索の際に参照する対象データを指します。<br><br>
<%If CStr(Session("WK_ComType")) = CON_SIIRE Then %>
<table style="color:red">
    <tr>
	    <td >≫全商品情報：</td><td class="auto-style1">食の安心の商品情報を対象に検索をおこないます。品質情報の登録が有るものが検索</td>
    </tr>
    <tr>
	    <td></td><td>の対象となります。</td>
    </tr>
</table>
<table style="color:red">
    <tr>
	    <td>≫企業食材マスタ登録分：</td><td>企業食材マスタを対象に検索をおこないます。品質情報の登録が無い
    </tr>
    <tr>
	    <td></td><td>ものも検索の対象となります。そのため、《商品関連有無》で「無」を選択すると、</td>
    </tr>
    <tr>
	    <td></td><td>商品情報の検索条件が反映されません。</td>
    </tr>
    <tr>
	    <td></td><td>（商品データダウンンロードのみ有効）</td>
    </tr>
</table>
<% Else %>
<table style="color:red">
    <tr>
	    <td >≫全商品情報：</td><td class="auto-style1">食の安心の商品情報を対象に検索をおこないます。品質情報の登録が有るものが検索</td>
    </tr>
    <tr>
	    <td></td><td>の対象となります。</td>
    </tr>
</table>
<table style="color:red">
    <tr>
	    <td>≫自社食材マスタ登録分：</td><td>自社の企業食材マスタを対象に検索をおこないます。品質情報の登録が無い
    </tr>
    <tr>
	    <td></td><td>ものも検索の対象となります。そのため、《商品関連有無》で「無」を選択すると、</td>
    </tr>
    <tr>
	    <td></td><td>商品情報の検索条件が反映されません。</td>
    </tr>
</table>
<%End if %>
<%  CASE "商品関連有無"  %>
<strong>《商品関連有無》</strong><br><br valign="top">
商品関連有無とは、食の安心の商品情報とアスピット上の食材マスタとの紐付けのことを指しています。<br><br>
≫有：食材マスタと関連付けされている商品情報を検索対象とします。<br>
≫無：食材マスタと関連付けされていない商品情報を検索対象とします。
<%  CASE "取扱食材基準日"  %>
<strong>《取扱食材基準日》</strong><br><br valign="top">
取扱食材基準日とは、設定した基準日時点に企業食材マスタで取扱可能となっている食材を対象とし<br>
検索します。<br><br>
「指定無し」ボタンで日付を空欄にすることで、取扱終了日を設定した食材も表示対象となります。
<%  CASE "必須項目絞込"  %>
<strong>《必須項目絞込》</strong><br><br valign="top">
必須項目絞込とは、ＡＳＰＩＴの必須項目に絞り込んで検索をおこないます。<br>
「選択」ボタンから自社の必須項目を設定することが可能です。<br><br>
≫全て入力済み：必須項目が全て入力済みの商品情報を検索対象とします。<br>
≫一部未入力：必須項目が一部未入力の商品情報も検索対象とします。<br>
<%If CStr(Session("WK_ComType")) = CON_SIIRE Then %>
≫外食企業の指定必須項目：外食企業の指定した必須項目を参照し、検索します。<br>
<%Elseif CStr(Session("WK_ComType")) = CON_MAKERKBN Then %>
>>取引先（卸業者）の指定必須項目：取引先（卸業者）の指定した必須項目を参照し、検索します。
<%End if %>

<%  CASE "最終更新日付"  %>
<strong>《最終更新日付》</strong><br><br valign="top">
最終更新日付とは、登録されている商品情報が最終更新された日付のことを指します。<br><br>
指定された日付以降の商品情報を検索対象とします。
<%  CASE "商品登録元"  %>
<strong>《商品登録元》</strong><br><br valign="top">
≫自社：自社で登録した商品情報を検索対象とします。<br>
<%If CStr(Session("WK_ComType")) <> CON_SIIRE Then %>
≫仕入先：仕入先が登録した商品情報を検索対象とします。<br>
<%End If%>
≫メーカー：メーカーが登録した商品情報を検索対象とします。
<%
END SELECT
%>
</td></tr>
<p>
<tr><td>
<center>
<%'閉じる%>
<br>
<input type="button" name="btnClose" value="閉じる" onclick="window.close();">
</center>
</td></tr></table>

</body>
</html>
