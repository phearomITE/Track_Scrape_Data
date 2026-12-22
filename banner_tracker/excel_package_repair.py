"""Repair known OOXML serialization defects without changing cell contents."""
from pathlib import Path
from xml.dom import minidom, Node
import copy
import os
import re
import tempfile
import zipfile

MAIN='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
DRAWING='http://schemas.openxmlformats.org/drawingml/2006/main'
XMLNS='http://www.w3.org/2000/xmlns/'


def repair_excel_package(path):
    """Remove dangling external defined names and repair DrawingML avLst.

    openpyxl can serialize the avLst child of a preserved logo's a:prstGeom
    in the spreadsheetDrawing namespace. Excel then repairs the drawing.
    All worksheet XML, formulas, images and valid defined names stay intact.
    """
    path=Path(path)
    replacements={}
    result={'removed_orphan_names':0,'fixed_drawing_elements':0}
    with zipfile.ZipFile(path) as original:
        if 'xl/workbook.xml' in original.namelist():
            document=minidom.parseString(original.read('xl/workbook.xml'))
            try:
                references=document.getElementsByTagNameNS(MAIN,'externalReference')
                link_count=len(references)
                for name in list(document.getElementsByTagNameNS(MAIN,'definedName')):
                    text=''.join(n.data for n in name.childNodes if n.nodeType in (Node.TEXT_NODE,Node.CDATA_SECTION_NODE))
                    # A defined-name string constant can legitimately contain
                    # brackets or the text #REF!; it is not a broken reference.
                    if re.fullmatch(r'"(?:[^"]|"")*"',text.strip()):
                        continue
                    indexes=[int(i) for i in re.findall(r'\[(\d+)\]',text)]
                    if '#REF!' in text.upper() or any(i<1 or i>link_count for i in indexes):
                        name.parentNode.removeChild(name);result['removed_orphan_names']+=1
                if result['removed_orphan_names']:
                    replacements['xl/workbook.xml']=document.toxml(encoding='utf-8')
            finally:document.unlink()
        for member in original.namelist():
            if not re.fullmatch(r'xl/drawings/drawing\d+\.xml',member):continue
            document=minidom.parseString(original.read(member));changed=0
            try:
                for geometry in document.getElementsByTagNameNS(DRAWING,'prstGeom'):
                    for child in list(geometry.childNodes):
                        if child.nodeType!=Node.ELEMENT_NODE or child.localName!='avLst':continue
                        if child.namespaceURI!=DRAWING:
                            document.renameNode(child,DRAWING,'a:avLst')
                            child.setAttributeNS(XMLNS,'xmlns:a',DRAWING);changed+=1
                        for guide in list(child.childNodes):
                            if guide.nodeType==Node.ELEMENT_NODE and guide.localName=='gd' and guide.namespaceURI!=DRAWING:
                                document.renameNode(guide,DRAWING,'a:gd')
                                guide.setAttributeNS(XMLNS,'xmlns:a',DRAWING);changed+=1
                if changed:replacements[member]=document.toxml(encoding='utf-8')
                result['fixed_drawing_elements']+=changed
            finally:document.unlink()
        if not replacements:return result
        fd,temporary=tempfile.mkstemp(dir=path.parent,suffix='.xlsx');os.close(fd)
        try:
            with zipfile.ZipFile(temporary,'w') as repaired:
                for info in original.infolist():
                    repaired.writestr(copy.copy(info),replacements.get(info.filename,original.read(info.filename)))
            # Close the source ZIP before atomic replacement (also supports Windows).
            original.close()
            os.replace(temporary,path)
        finally:Path(temporary).unlink(missing_ok=True)
    return result


def main():
    import argparse
    parser=argparse.ArgumentParser(description='Repair orphan names and logo DrawingML in an existing Excel export')
    parser.add_argument('workbook',type=Path)
    args=parser.parse_args()
    print(repair_excel_package(args.workbook))

if __name__=='__main__':main()
