#!/bin/sh
# Makes the old files of this folder from its flat sources with LibreOffice, and today's form of each as LibreOffice
# gives it. Run: sh make.sh
set -e
cd "$(dirname "$0")"
dir=$(mktemp -d)
to() { soffice "-env:UserInstallation=file://$dir" --headless --convert-to "$1" --outdir . "$2" > /dev/null 2>&1; }
to "doc:MS Word 97" winch.fodt
to rtf winch.fodt
# Styles and a font the text does not need, whose stock names are no words of this file.
sed -i -e '/^{.s2[0-9].sbasedon.*;}$/d' -e 's/Times [A-Z][a-z]* [A-Z][a-z]*/Georgia/g' -e 's/Liberation [A-Z][a-z]*/Georgia/g' winch.rtf
to odt winch.fodt
to "docx:MS Word 2007 XML" winch.doc
to "xls:MS Excel 97" tides.fods
to ods tides.fods
to xlsx tides.xls
to "ppt:MS PowerPoint 97" mooring.fodp
to odp mooring.fodp
to pptx mooring.ppt
gzip -9 -n -f mooring.ppt
rm -r "$dir"
