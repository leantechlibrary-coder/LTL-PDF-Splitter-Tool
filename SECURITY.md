# セキュリティポリシー

## 脆弱性の報告

本ツール（PDF分割ツール）に脆弱性を見つけた場合は、公開のIssueには書かず、
GitHubの **Private vulnerability reporting** からご連絡ください。

リポジトリの「Security」タブ →「Report a vulnerability」

## 対象バージョン

Microsoft Store で配布している最新版のみを対象とします。

## 依存ライブラリについて

PDFの解析には PyMuPDF（MuPDF）を使用しています。MuPDF の脆弱性は
Dependabot アラートや pip-audit に表示されないことがあるため、
本リポジトリでは PyMuPDF を常に最新版へ更新する方針をとっています。
アプリの「About」画面で、使用中の PyMuPDF / MuPDF のバージョンを確認できます。
