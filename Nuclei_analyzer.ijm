/*
 * Some additions to your code structure
 * Let's loop through folders - we want to generate an array(list) of folders, each folder will contain the images from one neurosphere
 * We can force a structure: rootDir (contains->) /Treatment folders ( Group) / Cell Folders (Sample) /Images
 * Now I think the code will loop through all the folders and make the calculation for each - save a CSV for each
 * Also it makes a summary xlsx file with some nice data summary properties-
 * Batchmode will stop the images from being displayed on the screen while the analysis happens.
 * ROIs for the nuclei get saved in with the image files- can be checked later to confirm the analysis was good
 * 
 * Future directions: 
 * Can think to define ROIs not just for nuclei but also cytoplasm - maybe cellpose
 * Can run in 3D, if you get confocal images that would benefit from being able to know that a signal is really 'in' the nucleus and not just on top
 * Can run pearson correlation within the nuclei to see if one channel signal is linked to another channel 
 * Can make the script more generic, so that you can apply to other proteins with different names (like P21 or p53)
 * Can save some easy to view images to quickly check if the analysis worked well
 * 
 * Macro modifications provided by Ross Smith (2026) contact at ross.smith@igp.uu.se or come find him at BioVis offices
 */

#@ File (label="Select a root folder to process", style="directory") rootDir
#@ File (label="Select a folder to save output", style="directory") outputFolder
#@ String (label="Choose a title for the results file", value = "mokslas_yra_smagus") ResultTitle

//this code will make an ROI manager appear in batchmode, which it necessary for some codes (including this one)
roiManager("show none");
setBatchMode(false); // include this as default
setBatchMode(true); // but have this following after. This makes it so most of the images do not pop up on screen. 
// If you want to see images while you work with the code, just add to forward slashes in front of the batchMode True line in order to 'comment it out'


groupList = getFileList(rootDir);

summaryTable = "Summary";
if (isOpen(summaryTable))
    selectWindow(summaryTable);
else
    Table.create(summaryTable);

summaryRow = 0;

for (g = 0; g < groupList.length; g++) {

    groupName = groupList[g];
    groupPath = rootDir + File.separator + groupName;

    if (File.isDirectory(groupPath)) {

        print("====================================");
        print("Processing treatment group: " + groupName);

        // ------------------------------------------
        // GET SAMPLE SUBFOLDERS
        // ------------------------------------------

        sampleList = getFileList(groupPath);

        for (s = 0; s < sampleList.length; s++) {

            sampleName = sampleList[s];
            samplePath = groupPath + File.separator + sampleName;

            if (File.isDirectory(samplePath)) {

                print("------------------------------------");
                print("Processing sample: " + sampleName);

                processFolder(samplePath, groupName, sampleName);

            }
        }
    }
}

// --------------------------------------------------
// SAVE SUMMARY RESULTS
// --------------------------------------------------

summaryName = ResultTitle + "_Summary.csv";
summaryCsv = outputFolder + File.separator + summaryName;
Table.save(summaryCsv, "Summary");

open(summaryCsv);
IJ.renameResults(summaryName,"Results");
//can print results directly to Excel if plugin and excel are on the computer
run("Read and Write Excel", "no_count_column sheet=[Summary_Results] file=["+ outputFolder + File.separator + ResultTitle +"_Summary.xlsx]");

print("--Finished--");
setBatchMode(false); // return back to the default state


function processFolder(dir, treatmentGroup, sampleName) {

	groupName = substring(treatmentGroup, 0, lengthOf(treatmentGroup)-1);
	cellName = substring(sampleName, 0, lengthOf(sampleName)-1);
	
    list = getFileList(dir);

    dapiPath = "";
    mdm2Path = "";
    usp7Path = "";
    vinculinPath = "";

    // --------------------------------
    // FIND FILES
    // --------------------------------

    for (i = 0; i < list.length; i++) {

        path = dir + list[i];

        if (!File.isDirectory(path)) {

            if (endsWith(list[i], "_DAPI.tif"))
                dapiPath = path;

            if (endsWith(list[i], "_MDM2.tif"))
                mdm2Path = path;

            if (endsWith(list[i], "_USP7.tif"))
                usp7Path = path;

            if (endsWith(list[i], "_Vinculin.tif"))
                vinculinPath = path;
        }
    }

    // --------------------------------
    // CHECK REQUIRED FILES
    // --------------------------------

    if (dapiPath == "")
        return;

    // --------------------------------
    // PROCESS IMAGES
    // --------------------------------

    roiManager("Reset");

    open(dapiPath);
    dapiTitle = getTitle();

    open(mdm2Path);
    mdm2Title = getTitle();

    open(usp7Path);
    usp7Title = getTitle();

    open(vinculinPath);
    vinculinTitle = getTitle();

    // --------------------------------
    // STARDIST
    // --------------------------------

    selectWindow(dapiTitle);
    print(dapiTitle);

        run("8-bit");

        run("Command From Macro",
        "command=[de.csbdresden.stardist.StarDist2D], " +
        "args=['input':'" + dapiTitle + "', " +
        "'modelChoice':'Versatile (fluorescent nuclei)', " +
        "'normalizeInput':'true', " +
        "'percentileBottom':'1.0', " +
        "'percentileTop':'99.8', " +
        "'probThresh':'0.5', " +
        "'nmsThresh':'0.4', " +
        "'outputType':'Both', " +
        "'nTiles':'1', " +
        "'excludeBoundary':'2', " +
        "'roiPosition':'Automatic', " +
        "'verbose':'false', " +
        "'showCsbdeepProgress':'false', " +
        "'showProbAndDist':'false'], process=[false]");

    // --------------------------------
    // EXAMPLE SUMMARY MEASUREMENTS
    // --------------------------------

    roiCount = roiManager("count");

    // Measure MDM2 mean intensity
    selectWindow(mdm2Title);

    run("Set Measurements...", "mean redirect=None decimal=3");

    roiManager("Measure");

    mdm2Mean = 0;

    n = nResults;

    for (r = 0; r < n; r++) {
        mdm2Mean += getResult("Mean", r);
    }

    if (n > 0)
        mdm2Mean = mdm2Mean / n;
        
    saveAs("Results", outputFolder + File.separator +groupName+"_"+cellName+"-"+ "MDM2_measurements.csv");
    selectWindow("Results");
	run("Close");
        
    // Measure usp7 mean intensity    
    selectWindow(usp7Title);

    roiManager("Measure");

    usp7Mean = 0;

    n = nResults;

    for (r = 0; r < n; r++) {
        usp7Mean += getResult("Mean", r);
    }

    if (n > 0)
        usp7Mean = usp7Mean / n;
        
    saveAs("Results", outputFolder + File.separator +groupName+"_"+cellName+"-"+ "USP7_measurements.csv");
    selectWindow("Results");
	run("Close");
    
   // Measure Vinculin mean intensity
    selectWindow(vinculinTitle);
    
        roiManager("Measure");

    vinculinMean = 0;

    n = nResults;

    for (r = 0; r < n; r++) {
        vinculinMean += getResult("Mean", r);
    }

    if (n > 0)
        vinculinMean = vinculinMean / n;
        
    saveAs("Results", outputFolder + File.separator +groupName+"_"+cellName+"-"+ "Vinculin_measurements.csv");
    selectWindow("Results");
	run("Close");
 
    // Measure dapi mean intensity 
    selectWindow(dapiTitle);
  
    roiManager("Measure");

    dapiMean = 0;

    n = nResults;

    for (r = 0; r < n; r++) {
        dapiMean += getResult("Mean", r);
    }

    if (n > 0)
        dapiMean = dapiMean / n;
        
    saveAs("Results", outputFolder + File.separator +groupName+"_"+cellName+"-"+ "DAPI_measurements.csv");
    selectWindow("Results");
	run("Close");
        

    // --------------------------------
    // STORE SUMMARY ROW
    // --------------------------------

	Table.set("Treatment", summaryRow, treatmentGroup, summaryTable);
	Table.set("Sample", summaryRow, sampleName, summaryTable);
	Table.set("CellCount", summaryRow, roiCount, summaryTable);
	Table.set("MDM2_Mean", summaryRow, mdm2Mean, summaryTable);
	Table.set("USP7_Mean", summaryRow, usp7Mean, summaryTable);
	Table.set("Vinculin_Mean", summaryRow, vinculinMean, summaryTable);
	Table.set("DAPI_Mean", summaryRow, dapiMean, summaryTable);
	
	Table.update(summaryTable);

    summaryRow++;

    // --------------------------------
    // SAVE OPTIONAL PER-SAMPLE FILES
    // --------------------------------

    roiManager("Save", dir + File.separator + "ROIs.zip");

    // --------------------------------
    // CLEANUP
    // --------------------------------

    run("Close All");

    roiManager("Reset");
}
