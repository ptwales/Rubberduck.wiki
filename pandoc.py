#!/bin/python

import os.path
import glob
import subprocess

if __name__ == '__main__':

    # Parent folder of this file
    pwd = os.path.dirname(os.path.realpath(__file__))
    # get markdown files
    markdown_files = glob.glob(os.path.join(pwd, '*.md'))

    out_file = "rubberduck.pdf"

    proc = ["pandoc", 
        "--from=markdown_github", 
        "--to=latex", 
        "-o", out_file]
    proc.extend(markdown_files)

    print("Creating: " + out_file)
    subprocess.call(proc)
