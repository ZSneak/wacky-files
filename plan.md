***REQUIREMENTS***
- Mapbox Account (yes sorry😭)
- Mapbox Secret Token

***PLAN FOR WACKY_FILES***

**Uploading**:
- [x] have python script decode pixels from image and save them
- [ ] have the python script create a bat file and run it
- [ ] the bat file creates a vbscript file
- [ ] the vbscript file creates an empty Excel worksheet
- [ ] in the empty worksheet, the script changes the contents of the Cells
- [ ] (being decided in the python file): the location of the pixel information inside the excel doc is randomized, but the color info is stored in the color of the cell, and the location of the cell in the grid is determined by the text in the cell
- [ ] this is repeated at the bottom right corner of the file. this is for "security reasons"
- [ ] this file is translated to base64 or some sort of coding (optional pastebin extension)
- [ ] the file has "happenings" at the front of the file for easy testing of valididy
- [ ] the file is uploaded to pastebin
- [ ] the pastebin link is saved to a text file

**Downloading**:
- [ ] from a pastebin link, the text is extracted
- [ ] if the file starts with "happenings", the procedure continues
- [ ] it converts the base64 to a .xlsx file
- [ ] another python file decodes the excel file:
- [ ] the data is extracted from the top part of the xlsx file
- [ ] this is matched with the bottom part of the file for valididy reasons
- [ ] the data is used to construct the image
- [ ] the image is exported using putpixel((x, y), color)