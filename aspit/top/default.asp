<%@ Language=VBScript %>
<% Option Explicit %>
<%
'ファイル説明（画面依存）
'　================================================================
'　|
'　|●category.asp
'　|　『portal/default.aspのフレーム左下』に割り当てられているasp
'　|　処理の実態はcategory_include.aspのasCategory_Main内
'　|
'　|●category_include.asp
'　|　ASPITからのお知らせ、掲示板、ログオフなどのグローバルメニューを表示するasp
'　|
'　|●common.asp
'　|　モジュールグローバル変数とモジュール共通関数のasp
'　|
'　|●default.asp
'　|　このファイル。説明用に配置
'　|
'　|●error.asp
'　|　ヘルプデスク情報なし、またはDBエラー時に表示する画面
'　|
'　|●filedownload.asp
'　|　未使用の可能性が高い
'　|
'　|●head.asp
'　|　『portal/default.aspのフレーム上部』に割り当てられているasp
'　|　処理の実態はhead_include.aspのasHead_Main内
'　|
'　|●head_include.asp
'　|　ログオンユーザ情報、パスワードの有効期限情報を表示するasp
'　|
'　|●news.asp
'　|　『portal/default.aspのフレーム右下』に割り当てられているasp
'　|　処理の実態はnews_include.aspのasNews_Main内
'　|
'　|●news_include.asp
'　|　メイン画面を表示するasp
'　|
'　|●null.asp
'　|　白紙ページ用のasp。未使用の可能性が高い
'　|
'　|●pop_osirase.asp
'　|　お知らせ画面ポップアップ表示用のasp
'　|
'　|●pop_pwhenkou.asp
'　|　パスワード変更ポップアップ表示用のasp
'　|
'　================================================================
%>
