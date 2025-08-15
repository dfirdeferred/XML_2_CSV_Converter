# Xml2CSVfunction.ps1

Converts xmls to csv and combines csvs with same Parent ID's into a combined csv.

Run the script to load the functions into memory, then run the function of your choice.

To combine related data into single files:

``` ConvertFrom-XmlToNestedCsv -XmlFilePath "<PATH TO PingCastle XML>" -OutputDirectory "<OUTPUT FOLDER PATH>" -CombineRelatedData -PreserveXmlAttributes ```

To keep separate files (original behavior)

``` ConvertFrom-XmlToNestedCsv -XmlFilePath "<PATH TO PingCastle XML>" -OutputDirectory "<OUTPUT FOLDER PATH>" -PreserveXmlAttributes ```



# xml2CSV2Excel.ps1:

This complete script will:

* Load the function into memory
* Process the XML file and create combined CSV files
* Create an Excel file called "All_Combined.xlsx" with each Combined CSV as a separate worksheet
* Format the Excel with headers, borders, and auto-fit columns

Run the script with the appropriate It will do everything in one go! The Excel file will have worksheets named after your PingCastle data sections like:

* HealthcheckData.ComputerAccountData
* HealthcheckData.UserAccountData
* HealthcheckData.RiskRules


``` xml2CSV2Excel.ps1 -XmlFilePath "<PATH TO PingCastle XML>" -OutputDirectory "<OUTPUT FOLDER PATH>" '''
