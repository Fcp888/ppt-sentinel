#!/usr/bin/env bash
set -euo pipefail
rid=$1
tag=$2
project=src/Cli/PptSentinel.Cli.csproj
case "$(uname -s):$(uname -m):$rid" in
  Linux:x86_64:linux-x64|Linux:aarch64:linux-arm64|Darwin:x86_64:osx-x64|Darwin:arm64:osx-arm64) ;;
  *) echo "Unexpected runner for $rid"; exit 1 ;;
esac
mkdir -p dist qa
dotnet build "$project" -c Release -r "$rid" --self-contained true
dotnet publish "$project" -c Release -r "$rid" --self-contained true --no-build -o bin/publish
exe=bin/publish/ppt-sentinel
file "$exe"
"$exe" --lang en --help
"$exe" --lang en assets/Sample.pptx --report qa/en.html --pack qa | tee qa/en.log
grep -F 'Errors:0 Warnings:1' qa/en.log
grep -F 'lang="en"' qa/en.html
test -s qa/Sample_Stage-Kit/SHA256SUMS.txt
"$exe" --cli --lang zh assets/Sample.pptx --report qa/zh.html | tee qa/zh.log
grep -F '故障:0 注意:1' qa/zh.log
grep -F 'lang="zh-CN"' qa/zh.html
status=0
"$exe" --lang en --rehearse assets/Sample.pptx 2>qa/unsupported.log || status=$?
test "$status" = 1
grep -F 'requires desktop PowerPoint' qa/unsupported.log
cp README.md README_EN.md LICENSE ATTRIBUTIONS.md bin/publish/
archive="$PWD/dist/PPT-Sentinel-$tag-$rid"
cd bin/publish
if [[ $rid == osx-* ]]; then
  zip -q "$archive.zip" ppt-sentinel README.md README_EN.md LICENSE ATTRIBUTIONS.md
else
  tar -czf "$archive.tar.gz" ppt-sentinel README.md README_EN.md LICENSE ATTRIBUTIONS.md
fi
