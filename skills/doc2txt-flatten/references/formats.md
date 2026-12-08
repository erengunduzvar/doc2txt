# Supported Formats (`doc2txt` v1.2.0+)

Run `d2t --list-exts --json` to query the exact live list from the installed binary.

## Text / Document / Web (`-> .txt`, UTF-8)
- **Word OOXML:** `.docx`, `.docm`, `.dotx`, `.dotm`
- **Word Legacy (Windows Office COM):** `.doc`, `.dot`
- **OpenDocument Text:** `.odt`, `.ott`
- **Rich Text & PDF:** `.rtf`, `.pdf`
- **Web & E-book:** `.html`, `.htm`, `.mht`, `.mhtml`, `.epub`

## Presentations (`-> .txt`, UTF-8)
- **PowerPoint OOXML:** `.pptx`, `.pptm`, `.ppsx`, `.ppsm`, `.potx`, `.potm`
- **PowerPoint Legacy (Windows Office COM):** `.ppt`, `.pps`, `.pot`
- **OpenDocument Presentation:** `.odp`, `.otp`

## Emails (`-> .txt`, UTF-8)
- **Outlook:** `.msg`, `.oft`
- **Standard RFC 822:** `.eml`

## Windows Binaries (`-> .txt`, UTF-8, Static Analysis)
- **PE / .NET Assemblies:** `.dll` (PE32/PE32+ headers, version info, section entropy, `.NET` assemblies/namespaces/types/methods/`#US` strings, exports, imports, extracted ASCII/UTF-16LE strings)

## Spreadsheets (`-> .csv`, UTF-8 or `--bom`)
- **Excel OOXML:** `.xlsx`, `.xlsm`, `.xltx`, `.xltm`
- **Excel Binary & Legacy:** `.xlsb`, `.xls`, `.xlt`
- **OpenDocument & Tab-Separated:** `.ods`, `.ots`, `.tsv`

## IBM i / AS/400, COBOL & Enterprise Source/Definitions (`-> .txt`, UTF-8, case-insensitive, CP1254-aware)
- **IBM i DDS & DB:** `.lf`, `.pf`, `.dspf`, `.prtf`, `.dds`, `.icff`
- **IBM i RPG & ILE:** `.rpg`, `.rpgle`, `.sqlrpgle`, `.sqlrpg`, `.rpg38`, `.rpg36`, `.bnd`, `.bnddir`
- **IBM i CL:** `.clp`, `.clle`, `.cl`
- **COBOL / Mainframe:** `.cbl`, `.cob`, `.cblle`, `.sqlcblle`, `.cpy`
- **JVM / SQL / Web-XML Definitions:** `.java`, `.sql`, `.jsp`, `.jspx`, `.kt`, `.kts`, `.groovy`, `.scala`, `.properties`, `.xml`, `.xsd`, `.xsl`, `.xslt`, `.wsdl`
