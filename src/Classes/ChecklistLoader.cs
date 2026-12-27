// Copyright (c) Cingulara LLC 2025 and Tutela LLC 2025. All rights reserved.
// Licensed under the GNU GENERAL PUBLIC LICENSE Version 3, 29 June 2007 license. See LICENSE file in the project root for full license information.

using System.Collections.Generic;
using openrmf_read_api.Models;
using System.Xml;
using System.Linq;
using Newtonsoft.Json;

namespace openrmf_read_api.Classes
{
    public static class ChecklistLoader
    {
        #region XML Checklist v2
        public static CHECKLIST LoadChecklist(string rawChecklist) {
            CHECKLIST myChecklist = new CHECKLIST();
            rawChecklist = rawChecklist.Replace("\t","");
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.LoadXml(rawChecklist);
            XmlNodeList assetList = xmlDoc.GetElementsByTagName("ASSET");
            XmlNodeList vulnList = xmlDoc.GetElementsByTagName("VULN");
            XmlNodeList stiginfoList = xmlDoc.GetElementsByTagName("STIG_INFO");
            // ensure all three are valid otherwise this XML is junk
            if (assetList != null && stiginfoList != null && vulnList != null) {
                // fill in the ASSET listing
                if (assetList.Count >= 1)
                    myChecklist.ASSET = getAssetListing(assetList.Item(0));
                // now get the STIG_INFO Listing
                if (stiginfoList.Count >= 1)
                    myChecklist.STIGS.iSTIG.STIG_INFO = getStigInfoListing(stiginfoList.Item(0));
                // now get the VULN listings until the end!
                if (vulnList.Count > 0) {
                    myChecklist.STIGS.iSTIG.VULN = getVulnerabilityListing(vulnList);
                }
            }            
            return myChecklist;
        }

        private static ASSET getAssetListing(XmlNode node) {
            ASSET asset = new ASSET();
            foreach (XmlElement child in node.ChildNodes)
            {
                switch (child.Name) {
                    case "ROLE":
                        asset.ROLE = child.InnerText;
                        break;
                    case "ASSET_TYPE":
                        asset.ASSET_TYPE = child.InnerText;
                        break;
                    case "MARKING": 
                        asset.MARKING = child.InnerText;
                        break;
                    case "HOST_NAME":
                        asset.HOST_NAME = child.InnerText;
                        break;
                    case "HOST_IP":
                        asset.HOST_IP = child.InnerText;
                        break;
                    case "HOST_MAC":
                        asset.HOST_MAC = child.InnerText;
                        break;
                    case "HOST_FQDN":
                        asset.HOST_FQDN = child.InnerText;
                        break;
                    case "TARGET_COMMENT":
                        asset.TARGET_COMMENT = child.InnerText;
                        break;
                    case "TECH_AREA":
                        asset.TECH_AREA = child.InnerText;
                        break;
                    case "TARGET_KEY":
                        asset.TARGET_KEY = child.InnerText;
                        break;
                    case "WEB_OR_DATABASE":
                        asset.WEB_OR_DATABASE = child.InnerText;
                        break;
                    case "WEB_DB_SITE":
                        asset.WEB_DB_SITE = child.InnerText;
                        break;
                    case "WEB_DB_INSTANCE":
                        asset.WEB_DB_INSTANCE = child.InnerText;
                        break;
                }
            }
            return asset;
        }

        private static STIG_INFO getStigInfoListing(XmlNode node) {
            STIG_INFO info = new STIG_INFO();
            SI_DATA data; // used for the name/value pairs

            // cycle through the children in STIG_INFO and get the SI_DATA
            foreach (XmlElement child in node.ChildNodes) {
                // get the SI_DATA record for SID_DATA and SID_NAME and then return them
                // each SI_DATA has 2
                data = new SI_DATA();
                foreach (XmlElement siddata in child.ChildNodes) {
                    if (siddata.Name == "SID_NAME")
                        data.SID_NAME = siddata.InnerText;
                    else if (siddata.Name == "SID_DATA")
                        data.SID_DATA = siddata.InnerText;
                }
                info.SI_DATA.Add(data);
            }            
            return info;
        }
 
        private static List<VULN> getVulnerabilityListing(XmlNodeList nodes) {
            List<VULN> vulns = new List<VULN>();
            VULN vuln;
            STIG_DATA data;
            foreach (XmlNode node in nodes) {
                vuln = new VULN();
                if (node.ChildNodes.Count > 0) {
                    foreach (XmlElement child in node.ChildNodes) {
                        data = new STIG_DATA();
                        if (child.Name == "STIG_DATA") {
                            foreach (XmlElement stigdata in child.ChildNodes) {
                                if (stigdata.Name == "VULN_ATTRIBUTE")
                                    data.VULN_ATTRIBUTE = stigdata.InnerText;
                                else if (stigdata.Name == "ATTRIBUTE_DATA")
                                    data.ATTRIBUTE_DATA = stigdata.InnerText;
                            }
                            vuln.STIG_DATA.Add(data);
                        }
                        else {
                            // switch on the fields left over to fill them in the VULN class 
                            switch (child.Name) {
                                case "STATUS":
                                    vuln.STATUS = child.InnerText;
                                    break;
                                case "FINDING_DETAILS":
                                    vuln.FINDING_DETAILS = child.InnerText;
                                    break;
                                case "COMMENTS":
                                    vuln.COMMENTS = child.InnerText;
                                    break;
                                case "SEVERITY_OVERRIDE":
                                    vuln.SEVERITY_OVERRIDE = child.InnerText;
                                    break;
                                case "SEVERITY_JUSTIFICATION":
                                    vuln.SEVERITY_JUSTIFICATION = child.InnerText;
                                    break;
                            }
                        }
                    }
                }
                vulns.Add(vuln);
            }
            return vulns;
        }
  
        public static string UpdateChecklistVulnerabilityOrder(string rawChecklist) {
            rawChecklist = rawChecklist.Replace("\t","");
            // load the CHECKLIST structure
            CHECKLIST myChecklist = LoadChecklist(rawChecklist);

            string finalChecklistFormat = "";
            bool badFormat = false;
            
            // test the first VULN as they should all be structured the same
            // if the first one is in the right order, off you go! just return the string
            if (myChecklist.STIGS.iSTIG.VULN != null && myChecklist.STIGS.iSTIG.VULN.Count > 0) {
                VULN checkVulnRecord = myChecklist.STIGS.iSTIG.VULN[0];
                if (checkVulnRecord != null ) {
                    if (checkVulnRecord.STIG_DATA.Count > 10) {
                        // check vuln_num
                        if (checkVulnRecord.STIG_DATA[0].VULN_ATTRIBUTE.ToLower() != "vuln_num")
                            badFormat = true;
                        // check severity
                        if (checkVulnRecord.STIG_DATA[1].VULN_ATTRIBUTE.ToLower() != "severity")
                            badFormat = true;
                        // check STIG ID
                        if (checkVulnRecord.STIG_DATA[4].VULN_ATTRIBUTE.ToLower() != "rule_ver")
                            badFormat = true;
                        // check rule title
                        if (checkVulnRecord.STIG_DATA[5].VULN_ATTRIBUTE.ToLower() != "rule_title")
                            badFormat = true;
                        // make sure the last one is CCI_REF
                        if (checkVulnRecord.STIG_DATA[checkVulnRecord.STIG_DATA.Count-1].VULN_ATTRIBUTE.ToLower() != "cci_ref")
                            badFormat = true;
                    }
                }
                else {
                    // send back what junk they sent you!!
                    return rawChecklist;
                }
            }

            // check that the CCI References do not have a space in them
            // if there are multiple 1 CCI_REF record per value -- Evalute-STIG was generating bad ones for the cisco config file scanner
            if (myChecklist.STIGS.iSTIG.VULN != null && myChecklist.STIGS.iSTIG.VULN.Count > 0 &&
                myChecklist.STIGS.iSTIG.VULN.Where(
                    z => z.STIG_DATA.Where(x => x.VULN_ATTRIBUTE == "CCI_REF" && x.ATTRIBUTE_DATA.Contains(" ")).FirstOrDefault() != null
                ).FirstOrDefault() != null
            ) {
                badFormat = true;
            }

            if (!badFormat) 
                return rawChecklist; // good to go!

            foreach (VULN currentVuln in myChecklist.STIGS.iSTIG.VULN) {
                // make the new one in the right order, copying data from the current one
                currentVuln.STIG_DATA = getCorrectSTIGDataRecordsOrdered(currentVuln.STIG_DATA);
                // go on to the next one
            }

            System.Xml.Serialization.XmlSerializer writer = new System.Xml.Serialization.XmlSerializer(typeof(CHECKLIST)); 
            using(System.IO.StringWriter textWriter = new System.IO.StringWriter())
            {
                writer.Serialize(textWriter, myChecklist);
                finalChecklistFormat = textWriter.ToString();
            }
            // strip out all the extra formatting crap and clean up the XML to be as simple as possible
            System.Xml.Linq.XDocument xDoc = System.Xml.Linq.XDocument.Parse(finalChecklistFormat, System.Xml.Linq.LoadOptions.PreserveWhitespace);
            // get the finalized checklist string format
            finalChecklistFormat = xDoc.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
            rawChecklist = finalChecklistFormat.Substring(finalChecklistFormat.IndexOf("<STIGS>")); 
            // save the rest but redo the top part up to the STIGS area so the XML looks pretty
            rawChecklist = string.Format("<?xml version=\"1.0\" encoding=\"UTF-8\"?><CHECKLIST><ASSET><ROLE>{0}</ROLE><ASSET_TYPE>{1}</ASSET_TYPE><MARKING>{2}</MARKING><HOST_NAME>{3}</HOST_NAME><HOST_IP>{4}</HOST_IP><HOST_MAC>{5}</HOST_MAC><HOST_FQDN>{6}</HOST_FQDN><TARGET_COMMENT>{12}</TARGET_COMMENT><TECH_AREA>{7}</TECH_AREA><TARGET_KEY>{8}</TARGET_KEY><WEB_OR_DATABASE>{9}</WEB_OR_DATABASE><WEB_DB_SITE>{10}</WEB_DB_SITE><WEB_DB_INSTANCE>{11}</WEB_DB_INSTANCE></ASSET>",
                myChecklist.ASSET.ROLE, myChecklist.ASSET.ASSET_TYPE, myChecklist.ASSET.MARKING,
                myChecklist.ASSET.HOST_NAME, myChecklist.ASSET.HOST_IP,
                myChecklist.ASSET.HOST_MAC, myChecklist.ASSET.HOST_FQDN, myChecklist.ASSET.TECH_AREA,
                myChecklist.ASSET.TARGET_KEY, myChecklist.ASSET.WEB_OR_DATABASE, myChecklist.ASSET.WEB_DB_SITE,
                myChecklist.ASSET.WEB_DB_INSTANCE, myChecklist.ASSET.TARGET_COMMENT).Trim() + rawChecklist.Trim();

            return RecordGenerator.CleanData(rawChecklist.Trim());
        }

        private static List<STIG_DATA> getCorrectSTIGDataRecordsOrdered (List<STIG_DATA> currentVulnData) {
            List<STIG_DATA> newOrderedData = new List<STIG_DATA>();
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Vuln_Num"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Severity"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Group_Title"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Rule_ID"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Rule_Ver"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Rule_Title"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Vuln_Discuss"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "IA_Controls"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Check_Content"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Fix_Text"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "False_Positives"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "False_Negatives"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Documentable"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Mitigations"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Potential_Impact"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Third_Party_Tools"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Mitigation_Control"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Responsibility"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Security_Override_Guidance"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Check_Content_Ref"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Weight"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "Class"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "STIGRef"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "TargetKey"));
            newOrderedData.Add(getSTIGDataFromList(currentVulnData, "STIG_UUID"));
            // Legacy ID can be multiples, so do 1 at a time
            newOrderedData.AddRange(getSTIGDataListFromCurrentList(currentVulnData, "LEGACY_ID"));
            // CCI REF can be multiple so do 1 at a time
            newOrderedData.AddRange(getSTIGDataCCIREFFromCurrentList(currentVulnData, "CCI_REF"));
            return newOrderedData;
        }

        // method to look through the listing and find the correct value pair
        private static STIG_DATA getSTIGDataFromList (List<STIG_DATA> currentVulnData, string attribute) {
            STIG_DATA newData = new STIG_DATA();
            // get the actual correct attribute/data combination
            if (currentVulnData.Where(z => z.VULN_ATTRIBUTE == attribute).FirstOrDefault() != null) {
                newData.VULN_ATTRIBUTE = attribute;
                newData.ATTRIBUTE_DATA = currentVulnData.Where(z => z.VULN_ATTRIBUTE == attribute).First().ATTRIBUTE_DATA;
            }
            else {
                newData.VULN_ATTRIBUTE = attribute;
                newData.ATTRIBUTE_DATA = "";
            }
            return newData;
        }

        // method to look through the listing and find the correct value pairs from 1 or more records
        private static List<STIG_DATA> getSTIGDataListFromCurrentList (List<STIG_DATA> currentVulnData, string attribute) {
            List<STIG_DATA> newDataList = new List<STIG_DATA>();
            STIG_DATA newData;
            // get the actual correct attribute/data combination
            foreach (STIG_DATA multipleId in currentVulnData.Where(z => z.VULN_ATTRIBUTE == attribute).ToList()) {
                newData = new STIG_DATA();
                newData.VULN_ATTRIBUTE = attribute;
                newData.ATTRIBUTE_DATA = multipleId.ATTRIBUTE_DATA;
                // add to the list we return
                newDataList.Add(newData);
            }
            return newDataList;
        }

        // method to look through the CCI_REF listing and find the correct value pairs from 1 or more records
        // also if more than one record based on spaces in between data, separate them out
        private static List<STIG_DATA> getSTIGDataCCIREFFromCurrentList (List<STIG_DATA> currentVulnData, string attribute) {
            List<STIG_DATA> newDataList = new List<STIG_DATA>();
            STIG_DATA newData;
            // get the actual correct attribute/data combination
            foreach (STIG_DATA multipleId in currentVulnData.Where(z => z.VULN_ATTRIBUTE == attribute).ToList()) {
                if (multipleId.ATTRIBUTE_DATA.IndexOf(" ") > 0) {
                    foreach (string cci in multipleId.ATTRIBUTE_DATA.Split(" ")) {
                        newData = new STIG_DATA();
                        newData.VULN_ATTRIBUTE = attribute;
                        newData.ATTRIBUTE_DATA = cci; // the individiual CCI_REF
                        // add to the list we return
                        newDataList.Add(newData);
                    }
                } 
                else {
                    newData = new STIG_DATA();
                    newData.VULN_ATTRIBUTE = attribute;
                    newData.ATTRIBUTE_DATA = multipleId.ATTRIBUTE_DATA;
                    // add to the list we return
                    newDataList.Add(newData);
                }
            }
            return newDataList;
        }

        public static List<BaselineScanResult> LoadMultipleChecklistTypes(string rawChecklist) {
            List<BaselineScanResult> checklistRecordsResult = new List<BaselineScanResult>();
            BaselineScanResult checklistResult;

            CHECKLIST myChecklist = new CHECKLIST();
            rawChecklist = rawChecklist.Replace("\t","");
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.LoadXml(rawChecklist);
            XmlNodeList assetList = xmlDoc.GetElementsByTagName("ASSET");
            XmlNodeList vulnList = xmlDoc.GetElementsByTagName("VULN");
            XmlNodeList stiginfoList = xmlDoc.GetElementsByTagName("STIG_INFO");
            XmlNodeList iStigList = xmlDoc.GetElementsByTagName("iSTIG");
            ASSET assetResults = new ASSET();
            STIG_INFO stigsResult = new STIG_INFO();
            List<VULN> vulnResults = new List<VULN>();
            SI_DATA titleInfo = new SI_DATA();
            // ensure all three are valid otherwise this XML is junk
            if (assetList != null && stiginfoList != null && vulnList != null && vulnList.Count > 0) {
                // get top level information for EVERY checklist whether 1 or 12
                if (assetList.Count >= 1)
                    assetResults = getAssetListing(assetList.Item(0));
                if (stiginfoList.Count >= 1)
                    stigsResult = getStigInfoListing(stiginfoList.Item(0));
                // get all of the VULN listings until the end
                if (vulnList.Count > 0) {
                    vulnResults = getVulnerabilityListing(vulnList);
                }
                // now cycle through all VULN records, based on the distinct STIGRef field iv V2
                var stigTypes = vulnResults.Select(v => v.STIG_DATA.Where(x => x.VULN_ATTRIBUTE == "STIGRef").Select(z => z.ATTRIBUTE_DATA).Distinct()).ToList();
                // get the unique listing of STIG types / CKL types
                IEnumerable<string> stigTypeResults = null;
                if (stigTypes != null) stigTypeResults = stigTypes.Select(x => x.FirstOrDefault()).Distinct();
                stigTypes = null; // clear out the memory
                // make sure this is not a list of 1 where the type is null, if so STIGRef is not there, try V3 exported to V2
                if (stigTypeResults != null && stigTypeResults.Count() > 0 && 
                    !(stigTypeResults.Count() == 1 && string.IsNullOrEmpty(stigTypeResults.First()))) { // this is a V2 original CKL
                    // create a checklist for each distinct STIGRef
                    foreach (string stigType in stigTypeResults) {
                        checklistResult = new BaselineScanResult();
                        myChecklist.ASSET = assetResults;
                        titleInfo = stigsResult.SI_DATA.Where(z => !string.IsNullOrWhiteSpace(z.SID_NAME) && z.SID_NAME.ToLower() == "title").FirstOrDefault();
                        if (titleInfo != null) {
                            // fix the title of the checklist STIG Type at the top level also
                            titleInfo.SID_DATA = stigType.Replace("SCAP Benchmark","").Replace(" SCAP","")
                                .Replace("Security Technical Implementation Guide", "STIG");
                            if (titleInfo.SID_DATA.EndsWith(" (STIG)"))
                                titleInfo.SID_DATA = titleInfo.SID_DATA.Replace(" (STIG)", "");
                            if (titleInfo.SID_DATA.IndexOf("- NIWC") > 0) {
                                // remove the NIWC Enhanced type of ending
                                titleInfo.SID_DATA = titleInfo.SID_DATA.Substring(0, titleInfo.SID_DATA.IndexOf("- NIWC")).Trim();
                            }
                            if (titleInfo.SID_DATA.IndexOf(" ::") > 0) {
                                // remove the NIWC Enhanced type of ending
                                titleInfo.SID_DATA = titleInfo.SID_DATA.Substring(0, titleInfo.SID_DATA.IndexOf(" ::")).Trim();
                            }
                        }
                        myChecklist.STIGS.iSTIG.STIG_INFO = stigsResult;
                        myChecklist.STIGS.iSTIG.VULN = vulnResults.Where(v => v.STIG_DATA.Where(x => x.VULN_ATTRIBUTE == "STIGRef" && x.ATTRIBUTE_DATA == stigType).FirstOrDefault() != null).ToList();
                        checklistResult.rawChecklist = MakeRawChecklistString(myChecklist);
                        checklistRecordsResult.Add(checklistResult); // add the raw string to the listing for parsing later in the routines
                    }
                }
                else { 
                    // if stigTypes is null, then check for multiple iSTIG and STIG_INFO in each lik V3 exported to V2, and then for each do a title grab
                    foreach(XmlNode iStigNode in iStigList) {
                        // get the STIGInfo one at a time
                        stiginfoList = iStigNode.SelectNodes("STIG_INFO");
                        stigsResult = getStigInfoListing(stiginfoList.Item(0));
                        if (stigsResult != null) {
                            checklistResult = new BaselineScanResult();
                            // asset should be the same all around
                            myChecklist.ASSET = assetResults;
                            // get the title of the checklist
                            titleInfo = stigsResult.SI_DATA.Where(z => !string.IsNullOrWhiteSpace(z.SID_NAME) && z.SID_NAME.ToLower() == "title").FirstOrDefault();
                            if (titleInfo == null || string.IsNullOrEmpty(titleInfo.SID_DATA))
                                continue; // skip to next
                            // fix the title of the checklist STIG Type at the top level also
                            titleInfo.SID_DATA = titleInfo.SID_DATA.Replace("SCAP Benchmark","").Replace(" SCAP","")
                                .Replace("Security Technical Implementation Guide", "STIG");
                            if (titleInfo.SID_DATA.EndsWith(" (STIG)"))
                                titleInfo.SID_DATA = titleInfo.SID_DATA.Replace(" (STIG)", "");
                            if (titleInfo.SID_DATA.IndexOf("- NIWC") > 0) {
                                // remove the NIWC Enhanced type of ending
                                titleInfo.SID_DATA = titleInfo.SID_DATA.Substring(0, titleInfo.SID_DATA.IndexOf("- NIWC")).Trim();
                            }
                            if (titleInfo.SID_DATA.IndexOf(" ::") > 0) {
                                // remove the NIWC Enhanced type of ending
                                titleInfo.SID_DATA = titleInfo.SID_DATA.Substring(0, titleInfo.SID_DATA.IndexOf(" ::")).Trim();
                            }
                            // put it all together
                            myChecklist.STIGS.iSTIG.STIG_INFO = stigsResult;
                            // get all VULN records under the iSTIG and after the STIG_INFO section
                            vulnList = iStigNode.SelectNodes("VULN");
                            if (vulnList.Count > 0) {
                                myChecklist.STIGS.iSTIG.VULN = getVulnerabilityListing(vulnList);
                            } 
                            else 
                                continue; // no VULNS
                            checklistResult.rawChecklist = MakeRawChecklistString(myChecklist);
                            checklistRecordsResult.Add(checklistResult); // add the raw string to the listing for parsing later in the routines
                        }
                    }
                } // how the STIG types are referenced depending on STIGViewer v2 or v3, single or combined CKL
            } // if asset list is not null or empty
            return checklistRecordsResult;
        }

        public static string MakeRawChecklistString (CHECKLIST checklistXMLData) {
            string rawTempData = "";
            System.Xml.Serialization.XmlSerializer writer = new System.Xml.Serialization.XmlSerializer(typeof(CHECKLIST)); 
            using(System.IO.StringWriter textWriter = new System.IO.StringWriter())
            {
                writer.Serialize(textWriter, checklistXMLData);
                rawTempData = textWriter.ToString();
            }
            // strip out all the extra formatting crap and clean up the XML to be as simple as possible
            System.Xml.Linq.XDocument xDoc = System.Xml.Linq.XDocument.Parse(rawTempData, System.Xml.Linq.LoadOptions.PreserveWhitespace);
            // save the new serialized checklist record to the database
            rawTempData = xDoc.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
            string strChecklist = rawTempData.Substring(rawTempData.IndexOf("<STIGS>")); // save the rest but redo the top part
            strChecklist = string.Format("<?xml version=\"1.0\" encoding=\"UTF-8\"?><CHECKLIST><ASSET><ROLE>{0}</ROLE><ASSET_TYPE>{1}</ASSET_TYPE><MARKING>{2}</MARKING><HOST_NAME>{3}</HOST_NAME><HOST_IP>{4}</HOST_IP><HOST_MAC>{5}</HOST_MAC><HOST_FQDN>{6}</HOST_FQDN><TARGET_COMMENT>{12}</TARGET_COMMENT><TECH_AREA>{7}</TECH_AREA><TARGET_KEY>{8}</TARGET_KEY><WEB_OR_DATABASE>{9}</WEB_OR_DATABASE><WEB_DB_SITE>{10}</WEB_DB_SITE><WEB_DB_INSTANCE>{11}</WEB_DB_INSTANCE></ASSET>",
                checklistXMLData.ASSET.ROLE, checklistXMLData.ASSET.ASSET_TYPE, checklistXMLData.ASSET.MARKING,
                checklistXMLData.ASSET.HOST_NAME, checklistXMLData.ASSET.HOST_IP,
                checklistXMLData.ASSET.HOST_MAC, checklistXMLData.ASSET.HOST_FQDN,checklistXMLData.ASSET.TECH_AREA,
                checklistXMLData.ASSET.TARGET_KEY, checklistXMLData.ASSET.WEB_OR_DATABASE, checklistXMLData.ASSET.WEB_DB_SITE,
                checklistXMLData.ASSET.WEB_DB_INSTANCE, checklistXMLData.ASSET.TARGET_COMMENT).Trim() + strChecklist.Trim();

            return RecordGenerator.CleanData(strChecklist.Trim());
        }

        #endregion

        #region JSON Checklist v3
        public static List<BaselineScanResult> LoadMultipleV3Checklists (V3Checklist uploadedChecklist) {
            List<BaselineScanResult> checklistRecordsResult = new List<BaselineScanResult>();
            V3Checklist singleChecklist; // put temporary single checklist into from possible, if combined uploaded checklist
            BaselineScanResult checklistResult; // individual result to add to the list returned, if combined uploaded checklist
            if (uploadedChecklist != null && uploadedChecklist.stigs != null && uploadedChecklist.stigs.Count > 0) {
                // for each stigs[x] listing, make a new chcklist result entry
                // for int i = 0 to < count of stigs[x] i++
                for (int i = 0; i < uploadedChecklist.stigs.Count; i++) {
                    singleChecklist = new V3Checklist();
                    // copy all data but the stig[x]
                    singleChecklist.active = uploadedChecklist.active;
                    singleChecklist.has_path = uploadedChecklist.has_path;
                    singleChecklist.id = uploadedChecklist.id;
                    singleChecklist.mode = uploadedChecklist.mode;
                    singleChecklist.target_data = uploadedChecklist.target_data;
                    // just make it empty
                    singleChecklist.stigs = new List<Stig>(); 
                    // copy the stig[i] data by adding the correct by record number 1, 2, 3, 4, etc.
                    singleChecklist.stigs.Add(uploadedChecklist.stigs.Skip(i).First());

                    singleChecklist.title = singleChecklist.stigs.First().stig_name.Trim();
                    if (string.IsNullOrEmpty(singleChecklist.title))
                        continue; // skip it and go to the next one
                    singleChecklist.title = singleChecklist.title.Replace("SCAP Benchmark","").Replace(" SCAP","")
                            .Replace("Security Technical Implementation Guide", "STIG");
                    if (singleChecklist.title.EndsWith(" (STIG)"))
                        singleChecklist.title = singleChecklist.title.Replace(" (STIG)", "");
                    if (singleChecklist.title.IndexOf("- NIWC") > 0) {
                        // remove the NIWC Enhanced type of ending
                        singleChecklist.title = singleChecklist.title.Substring(0, singleChecklist.title.IndexOf("- NIWC")).Trim();
                    }
                    if (singleChecklist.title.IndexOf(" ::") > 0) {
                        // remove the NIWC Enhanced type of ending
                        singleChecklist.title = singleChecklist.title.Substring(0, singleChecklist.title.IndexOf(" ::")).Trim();
                    }
                    // default for this type
                    checklistResult = new BaselineScanResult(){checklistType = ChecklistType.JSON}; 
                    // put into a string into the object
                    checklistResult.rawChecklist = JsonConvert.SerializeObject(singleChecklist); 
                    // add to the listing
                    checklistRecordsResult.Add(checklistResult);
                }
            }            
            return checklistRecordsResult;
        }
        #endregion
    }
}