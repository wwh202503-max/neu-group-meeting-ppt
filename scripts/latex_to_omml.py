"""Convert a JSON map of {id: latex} into {id: Office OMML XML} via KaTeX + MML2OMML.XSL.

Usage:
    python latex_to_omml.py formulas.json omml_out.json [--node D:\node\node.exe] [--katex <dir>]
"""

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from lxml import etree

DEFAULT_XSL = r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"
DEFAULT_NODE = shutil.which("node") or r"D:\node\node.exe"
DEFAULT_KATEX = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "node_modules", "katex")


def convert_all(formulas: dict, node_bin=DEFAULT_NODE, katex_path=DEFAULT_KATEX, xsl_path=DEFAULT_XSL) -> dict:
    if not os.path.exists(xsl_path):
        raise FileNotFoundError(f"MML2OMML.XSL not found: {xsl_path}")
    if not os.path.exists(node_bin):
        raise FileNotFoundError(f"Node.js binary not found: {node_bin}")
    if not os.path.exists(katex_path):
        raise FileNotFoundError(f"KaTeX package not found: {katex_path}. Install with `npm install katex` and pass --katex.")

    js_code = (
        "const fs=require('fs');"
        f"const katex=require({json.dumps(katex_path)});"
        "const inp=JSON.parse(fs.readFileSync(process.argv[2],'utf8'));"
        "const out={};"
        "for(const [k,tex] of Object.entries(inp)){"
        "  const html=katex.renderToString(tex,{output:'mathml',displayMode:true,throwOnError:true,strict:false});"
        "  const m=html.match(/<math[\\s\\S]*?<\\/math>/);"
        "  if(!m) throw new Error('No <math> for '+k);"
        "  out[k]=m[0].replace(/<annotation[\\s\\S]*?<\\/annotation>/g,'').replace(/<\\/?semantics>/g,'');"
        "}"
        "fs.writeFileSync(process.argv[3],JSON.stringify(out),'utf8');"
    )

    with tempfile.TemporaryDirectory() as td:
        in_p = os.path.join(td, "in.json")
        mml_p = os.path.join(td, "mml.json")
        js_p = os.path.join(td, "conv.js")
        with open(in_p, "w", encoding="utf-8") as f:
            json.dump(formulas, f, ensure_ascii=False)
        with open(js_p, "w", encoding="utf-8") as f:
            f.write(js_code)
        subprocess.run([node_bin, js_p, in_p, mml_p], check=True)
        with open(mml_p, "r", encoding="utf-8") as f:
            mml_map = json.load(f)

    xslt = etree.XSLT(etree.parse(xsl_path))
    omml_map = {}
    for k, mml in mml_map.items():
        res = xslt(etree.fromstring(mml.encode("utf-8")))
        root = res.getroot()
        if root is None:
            raise RuntimeError(f"Empty OMML output for {k}")
        omml_map[k] = etree.tostring(root, encoding="unicode")
    return omml_map


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input_json")
    ap.add_argument("output_json")
    ap.add_argument("--node", default=DEFAULT_NODE)
    ap.add_argument("--katex", default=DEFAULT_KATEX)
    ap.add_argument("--xsl", default=DEFAULT_XSL)
    args = ap.parse_args()
    with open(args.input_json, "r", encoding="utf-8") as f:
        formulas = json.load(f)
    omml = convert_all(formulas, args.node, args.katex, args.xsl)
    with open(args.output_json, "w", encoding="utf-8") as f:
        json.dump(omml, f, ensure_ascii=False, indent=2)
    print(f"Converted {len(omml)} formulas -> {args.output_json}")


if __name__ == "__main__":
    main()
