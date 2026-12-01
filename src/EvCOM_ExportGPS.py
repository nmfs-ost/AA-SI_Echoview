# -*- coding: utf-8 -*-
#+++++++++++++++++++++++++++++++++++++++++++++++++
# EvCOM_ExportGPS.py
# export GPS GPGGA from an EV file
#
# because this program uses GUIs created by PyQt5, it does not
# seem to work with Jupyter. Run from python
#
# Original code by Victoria Price
# modified by jech
# to run from inside a python kernel
# exec(open('EvCOM_ExportGPS.py').read())
#+++++++++++++++++++++++++++++++++++++++++++++++++

# import libraries
# EvCOM has utilities for using the COM scripting capabilities of Echoview
# in this case, the EvCOM.py needs to be in the same directory as this
# programs
import EvCOM
from pathlib import Path


if __name__=='__main__':
    numerrors = 0
    proname = 'EvCOM_ExportGPS'
    #****************************************************
    # variables to modify
    # the Sv echogram to get the data from
    svechogram = 'position GPS fixes (KM Binary)'
    # the file name extension for the output files
    fnext = '_GPS.csv'
    # file name prefix
    fnpre = 'test_'
    # output directory name
    odname = 'EV_GPS'
    #****************************************************
    
    # instantiate Echoview COM
    evApp = EvCOM.Utilities(numerrors)
    # get the files, this returns a tuple with the first list as a list of lists
    # with the filenames and the second list the file filter
    window_caption = 'Select EV Files'
    tmpfiles = evApp.getEvFiles(window_caption)
    # tmpfiles is a tuple, convert to a list and format as pathlib Path
    ev_files = list()
    for f in tmpfiles[0]:
        ev_files.append(Path(f))
    
    # create the output directory
    outdir = Path(evApp.selectDirectory('Select parent directory for the output files',
                                        ev_files[0].parent))
    outdir = outdir / odname
    #outdir = ev_files[0].parent / odname
    evApp.createDir(outdir)

    # create an error file for the error messages
    evApp.Errors.createErrorFile(proname, outdir)
    
    for fl in ev_files:
        # open an EV file
        print('Doing: ', str(fl))
        gonogo0 = evApp.openEvFile(fl)
        if not gonogo0:
            evApp.closeEvFile(fl)
        else:
            # select the echogram
            gonogo1 = evApp.getEvVarName(svechogram)
            if not gonogo1:
                evApp.closeEvFile(fl)
            else:
                outfile = Path(fnpre+str(fl.stem)+fnext)
                outfile = outdir / outfile
                # export the GPS data
                gonogo4 = evApp.exportEvGPS(outfile)
        # close the EV file
        evApp.closeEvFile(fl)
    
    
    # close the error file
    evApp.Errors.closeErrorFile()
    # close the Echoview COM
    evApp.closeEvCom()

### end of main
