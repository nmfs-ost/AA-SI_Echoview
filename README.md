# AA-SI_Echoview 
## About
[Echoview](https://echoview.com/) is a commercially-available software package used throughout NOAA to process active acoustic data. In Fisheries, Echoview is commonly used and can be an integral component to each Science Centers' data workflow. Echoview operates solely on the Windows operating system and requires a license to run. Most users are familiar with running Echoview on their local PC and Echoview provides training and good documention for using Echoview and we recommend users use those resources. 

The license can be accessed via a hardware key (aka "dongle") or a digital license. For local operation on a PC, most users have a hardware key. This allows one user at a time to use that license - i.e., the hardware key must be physically connected to the PC and must be given to another user to share that license. An advantage to the hardware key is that no internet connection is required to run Echoview. A disadvantage is that only one person can use it at a time and sharing that license requires providing the physical dongle to the other user. 

The AA-SI is transitioning Echoview to NOAA Fisheries' Google Cloud Windows Virtual Machine (VM), which uses a cloud license. In general, Echoview works similarly on the Windows VM as it does on the local PC, with a couple of exceptions. The digital licenses require an internet connection because the license validity is checked at run time to a license manager on the network. Advantages are that the license can be shared among users without physical transfer of the hardware key, and depending on how many "seats" the license has, can be used simultaneously among users. A disadvantage is that a network connection is required, which may not always be available - e.g., when at sea on a platform that does not have satellite communication. A digital license can be run on a PC, or in "the cloud". For purposes here, we will consider the cloud license as the digital license.

- [Cloud License](#Cloud-License)
- [Request and Setup a Windows VM](#Request-and-Setup-a-Windows-VM)
- [Create evi Files](#Create-evi-Files)
- [Utilities and Source Code](#Utilities-and-Source-Code)

## Cloud License
The AA-SI currently now has an annual cloud license that can be used by NOAA Fisheries Science Center FTEs and affiliates. There is one license per Science Center with one seat per license, meaning that only one person can use that license at a time. This is an annual license that expires in September 2027 (with the expectation that it will be renewed in out years). The cloud license can be set up on as many devices as you like. For example, a license can be set up on a local PC, the Fisheries OCIO Windows workstation (TBD) or the Passive Acoustics (PAM) Windows VM [AA-SI GitHub Windows VM repo](https://github.com/nmfs-ost/AA-SI_WindowsVM). Again, only one person/device at a time. </br>

The cloud-licensing instructions are found in the PDF document, "Echoview cloud licensing instructions.pdf" that can be accessed on the PAM VM via: "P:\Echoview\Echoview_CloudLicense_Guide.pdf" (on the "dev" GCS environment), the [AA-SI Echoview Cloud License Guide](https://github.com/nmfs-ost/AA-SI_Echoview/blob/main/docs/AA-SI_Echoview_CloudLicense_Guide.pdf), or [Echoview's user version](https://github.com/nmfs-ost/AA-SI_Echoview/blob/main/docs/Quick%20start%20guide%20for%20Echoview%20cloud%20license%2020261009%20-%20User.pdf). If you run Echoview and the license is not found or working, please see these instructions. </br>

Echoview essentially works the same on the AA-SI Windows VM as it does on a local PC, with one exception (that we've found so far) - that is the creation of .evi files. Navigate to the section [evi files](#evi-files) for more information. 

## Request and Setup a Windows VM
The [AA-SI GitHub Windows VM GitHub repo](https://github.com/nmfs-ost/AA-SI_WindowsVM) provides instructions on how to request and setup the Windows VM. 

## Create evi Files
When Echoview first reads a data file, or when the version of Echoview has changed such that the format of the .evi file changes, Echoview creates a .evi file. This file is used by Echoview to read a data file more efficiently and faster than an initial read. These .evi files are by default written to the same directory as the data files. On a local PC this is not a problem. On local networks, this process can slow down initial reads of data when/if there are network interuptions. However, reading data files and writing the .evi files from the Windows VM causes severe limitations. For example, in initial testing we found that it took 25 minutes to read one 200-MB EK60 .raw file! After the .evi file is written, data reading is as fast as on local PCs or networks for subsequent reads. We are working with Echoview to modify how and where they write the .evi files, but in the interim, Daniel Woodrich created an alternative method that works well, but requires a few more steps. </br>

1. Instructions are provided in this [idx fix document](./docs/Echoview_idx_files_issue_immediate_solution.pdf).
1. A version of the rclone_custom.conf file for the prod GCS bucket is [here](docs/rclone_custom_prod.conf.txt).
   1. Make sure you remove the ".txt" suffix!
1. Open a command prompt window by either clicking on the cmd prompt icon <img src="images/cmd.png" width="25" height="25"> in the taskbar or typing "command prompt" in the search field in the taskbar.
2. Type/copy the following command in the command prompt (note that I modified the name of the file at the end of the command to match the file that we have (i.e., "rclone_custom.conf" to "rclone_custom_prod.conf"): </br>
C:\Windows\rclone-v1.68.1-windows-amd64\rclone mount echoview-union: F: -o
UserName=pam_user --vfs-cache-mode full --vfs-cache-max-size 50G --file-perms 0777
--dir-perms 0777 --network-mode --config=C:\Users\pam_user\Desktop\rclone_custom_prod.conf
   1. You will see "The service rclone has been started" in the command prompt and you should see the "F:" drive mounted as "echoview-union" in your Windows Explorer.
   2. Essentially, the F drive is a "virtual mirror" of the GCS prod bucket. This provides a couple of advantages and disadvantages.
      1. **Use the F drive to add files to a EV file.** This is important! If you do not, you are taking advantage of this feature and your read time will be extremely slow.
      2. The .evi file will be written to the data directory on the F drive. But remember this is a virtual mirror and the .evi file does not exist anywhere else.
      3. You can save the EV file anywhere. We recommend not saving the EV file to the F drive, because, again, it exists in a virtual world. We are setting up the directory structure so that the EV files can be written to the GCS prod bucket in a way that does not interfere with the data structure. Stay tuned for more information.
      4. After the .evi file(s) have been written to the F drive, you will want to **copy/move them to the GCS prod data directory** where your files really reside. This is really important to have a permanent copy of the .evi files.
         1. Using the Windows Explorer, copy/move the .evi files from the F drive to the data drive on the Q drive (which should point to the prod bucket - see [Link to GCS prod Bucket](#Link-to-GCS-prod-Bucket) above.
1. Now, you can read your data files directly from the GCS prod bucket without using the F virtual mirror - i.e., you can close the F mount, read the data files directly from the GCS prod bucket, and your read times should be normal for files over a network.

## Utilities and Source Code
Source code for automating Echoview workflows can be found at: https://github.com/nmfs-ost/AA-SI_EchoviewCOMTools/tree/main

# Disclaimer
This repository is a scientific product and is not official communication of the National Oceanic and Atmospheric Administration, or the United States Department of Commerce. All NOAA GitHub project code is provided on an ‘as is’ basis and the user assumes responsibility for its use. Any claims against the Department of Commerce or Department of Commerce bureaus stemming from the use of this GitHub project will be governed by all applicable Federal law. Any reference to specific commercial products, processes, or services by service mark, trademark, manufacturer, or otherwise, does not constitute or imply their endorsement, recommendation or favoring by the Department of Commerce. The Department of Commerce seal and logo, or the seal and logo of a DOC bureau, shall not be used in any manner to imply endorsement of any commercial product or activity by DOC or the United States Government.



