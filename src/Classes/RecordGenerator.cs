// Copyright (c) Cingulara LLC 2025 and Tutela LLC 2025. All rights reserved.
// Licensed under the GNU GENERAL PUBLIC LICENSE Version 3, 29 June 2007 license. See LICENSE file in the project root for full license information.

using System.Collections.Generic;
using openrmf_read_api.Models;
using System.Xml.Serialization;
using System.Xml;
using System;
using Newtonsoft.Json;
using System.Linq;

namespace openrmf_read_api.Classes
{
    public static class RecordGenerator
    {        
        // Checklist common routines
        public static string DecodeHTML (string html) {
            if (!string.IsNullOrEmpty(html))
                return System.Web.HttpUtility.HtmlDecode(html);
            else 
                return "";
        }
        public static string CleanData(string rawdata)
        {
            return rawdata.Replace("\t", "").Replace(">\n<", "><");
        }
      
        public static string SanitizeData (string rawdata) {
            return rawdata.Replace("\t","");
        }

        public static string GenerateChecklistAssetSection(ASSET asset)
        {
            return string.Format("<CHECKLIST><ASSET><ROLE>{0}</ROLE><ASSET_TYPE>{1}</ASSET_TYPE><MARKING>{2}</MARKING><HOST_NAME>{3}</HOST_NAME><HOST_IP>{4}</HOST_IP><HOST_MAC>{5}</HOST_MAC><HOST_FQDN>{6}</HOST_FQDN><TARGET_COMMENT>{12}</TARGET_COMMENT><TECH_AREA>{7}</TECH_AREA><TARGET_KEY>{8}</TARGET_KEY><WEB_OR_DATABASE>{9}</WEB_OR_DATABASE><WEB_DB_SITE>{10}</WEB_DB_SITE><WEB_DB_INSTANCE>{11}</WEB_DB_INSTANCE></ASSET>",
                asset.ROLE, asset.ASSET_TYPE, asset.MARKING, asset.HOST_NAME, asset.HOST_IP,
                asset.HOST_MAC, asset.HOST_FQDN, asset.TECH_AREA, asset.TARGET_KEY,
                asset.WEB_OR_DATABASE, asset.WEB_DB_SITE, asset.WEB_DB_INSTANCE, asset.TARGET_COMMENT);
        }
        
        # region XML Checklist V2
        // this parses the text and system, generates the pieces, and returns the artifact to save
        public static Artifact MakeArtifactRecord(string rawChecklist) {
            Artifact newArtifact = new Artifact();
            newArtifact.created = DateTime.Now;
            newArtifact.updatedOn = DateTime.Now;
            newArtifact.rawChecklist = rawChecklist;
            newArtifact.hostName = "Unknown"; // default

            // parse the checklist and get the data needed
            rawChecklist = rawChecklist.Replace("\t","");
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.LoadXml(rawChecklist);
            newArtifact.CHECKLIST = ChecklistLoader.LoadChecklist(rawChecklist);

            XmlNodeList assetList = xmlDoc.GetElementsByTagName("ASSET");
            // get the host name from here
            foreach (XmlElement child in assetList.Item(0).ChildNodes)
            {
            switch (child.Name) {
                case "HOST_NAME":
                if (!string.IsNullOrEmpty(child.InnerText)) 
                    newArtifact.hostName = child.InnerText;
                break;
            }
            }
            // get the title and release which is a list of children of child nodes buried deeper :face-palm-emoji:
            XmlNodeList stiginfoList = xmlDoc.GetElementsByTagName("STIG_INFO");
            foreach (XmlElement child in stiginfoList.Item(0).ChildNodes) {
            if (child.FirstChild.InnerText == "releaseinfo")
                newArtifact.stigRelease = child.LastChild.InnerText;
            else if (child.FirstChild.InnerText == "title")
                newArtifact.stigType = child.LastChild.InnerText;
            else if (child.FirstChild.InnerText == "version")
                newArtifact.version = child.LastChild.InnerText;
            }

            // shorten the names a bit
            if (newArtifact != null && !string.IsNullOrEmpty(newArtifact.stigType)){
                newArtifact.stigType = UpdateSTIGTypes(newArtifact.stigType);
            }
            if (newArtifact != null && !string.IsNullOrEmpty(newArtifact.stigRelease)) {
                newArtifact.stigRelease = newArtifact.stigRelease.Replace("Release: ", "R"); // i.e. R11, R2 for the release number
                newArtifact.stigRelease = newArtifact.stigRelease.Replace("Benchmark Date:","dated");
            }

            if (!string.IsNullOrWhiteSpace(newArtifact.CHECKLIST.ASSET.WEB_OR_DATABASE) && newArtifact.CHECKLIST.ASSET.WEB_OR_DATABASE == "true") {
                newArtifact.isWebDatabase = true;                      
                if (!string.IsNullOrWhiteSpace(newArtifact.CHECKLIST.ASSET.WEB_DB_SITE))
                    newArtifact.webDatabaseSite = newArtifact.CHECKLIST.ASSET.WEB_DB_SITE.Trim();
                if (!string.IsNullOrWhiteSpace(newArtifact.CHECKLIST.ASSET.WEB_DB_INSTANCE))
                    newArtifact.webDatabaseInstance = newArtifact.CHECKLIST.ASSET.WEB_DB_INSTANCE.Trim();
            }
            return newArtifact;
        }
        # endregion XML Checklist V2

        #region Checklist General Methods
        public static string UpdateSTIGTypes(string checklistType)
        {
            if (string.IsNullOrEmpty(checklistType)) return "";
            return checklistType.Replace("MS Windows", "Windows")
                .Replace("SCAP Benchmark", "").Replace(" SCAP", "").Replace("Cisco IOS-XE", "Cisco IOS XE").Replace("Cisco NX-OS", "Cisco NX OS")
                .Replace("Cisco IOS-XR", "Cisco IOS XR").Replace("Microsoft Windows", "Windows").Replace("Microsoft Windows Defender", "Microsoft Defender")
                .Replace("Windows Defender", "Microsoft Defender").Replace("Windows Server 2012 MS", "Windows Server 2012/2012 R2 Member Server")
                .Replace("Windows Firewall with Advanced Security", "Windows Defender Firewall with Advanced Security")
                .Replace("Microsoft Windows Defender Firewall with Advanced Security", "Windows Defender Firewall with Advanced Security")
                .Replace("Microsoft Defender Firewall with Advanced Security", "Windows Defender Firewall with Advanced Security")
                .Replace("Security Technical Implementation Guide", "STIG").Replace("Windows 7", "WIN 7").Replace("Windows 8", "WIN 8")
                .Replace("Windows 10", "WIN 10").Replace("Windows 11", "WIN 11").Replace("Windows Server", "WIN SVR").Replace("Windows 2008", "WIN 2008")
                .Replace("Application Security and Development", "ASD").Replace("Windows 2012", "WIN 2012")
                .Replace("Microsoft Internet Explorer", "MSIE").Replace("Red Hat Enterprise Linux", "REL").Replace("MS SQL Server", "MSSQL")
                .Replace("Server", "SVR").Replace("Workstation", "WRK").Trim();
        }

        public static string GenerateChecklistStringFromXML(CHECKLIST cklFinal)
        {
            string finalXML = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.ROLE)) cklFinal.ASSET.ROLE = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.ASSET_TYPE)) cklFinal.ASSET.ASSET_TYPE = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.MARKING)) cklFinal.ASSET.MARKING = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.HOST_NAME)) cklFinal.ASSET.HOST_NAME = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.HOST_IP)) cklFinal.ASSET.HOST_IP = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.HOST_MAC)) cklFinal.ASSET.HOST_MAC = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.HOST_FQDN)) cklFinal.ASSET.HOST_FQDN = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.TARGET_COMMENT)) cklFinal.ASSET.TARGET_COMMENT = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.TECH_AREA)) cklFinal.ASSET.TECH_AREA = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.TARGET_KEY)) cklFinal.ASSET.TARGET_KEY = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.WEB_OR_DATABASE)) cklFinal.ASSET.WEB_OR_DATABASE = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.WEB_DB_SITE)) cklFinal.ASSET.WEB_DB_SITE = "";
            if (string.IsNullOrEmpty(cklFinal.ASSET.WEB_DB_INSTANCE)) cklFinal.ASSET.WEB_DB_INSTANCE = "";

            // clean up bad STIGRef data for older bug up to v2.8.4
            cklFinal = RecordGenerator.UpdateSTIGReleaseInformation(cklFinal);

            System.Xml.Serialization.XmlSerializer writer = new System.Xml.Serialization.XmlSerializer(typeof(CHECKLIST));
            using (System.IO.StringWriter textWriter = new System.IO.StringWriter())
            {
                writer.Serialize(textWriter, cklFinal);
                finalXML = textWriter.ToString();
            }
            // strip out all the extra formatting crap and clean up the XML to be as simple as possible
            System.Xml.Linq.XDocument xDoc = System.Xml.Linq.XDocument.Parse(finalXML, System.Xml.Linq.LoadOptions.PreserveWhitespace);
            // save the new serialized checklist record to the database
            finalXML = xDoc.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
            string rawChecklist = finalXML.Substring(finalXML.IndexOf("<STIGS>")); // save the rest but redo the top part
            rawChecklist = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + GenerateChecklistAssetSection(cklFinal.ASSET).Trim()
                + rawChecklist.Replace("\t", "").Replace("&0x", "&amp;0x").Replace(">\n<", "><").Trim();

            return rawChecklist.Trim();
        }

        public static CHECKLIST UpdateSTIGReleaseInformation(CHECKLIST ckl)
        {
            STIG_DATA sdReference;
            SI_DATA sdData;
            string title = "";
            sdData = ckl.STIGS.iSTIG.STIG_INFO.SI_DATA.Where(z => z.SID_NAME == "title").FirstOrDefault();
            if (sdData != null)
            {
                title = sdData.SID_DATA;
            }
            sdData = ckl.STIGS.iSTIG.STIG_INFO.SI_DATA.Where(z => z.SID_NAME == "version").FirstOrDefault();
            if (sdData != null)
            {
                title += " :: Version " + sdData.SID_DATA;
            }
            sdData = ckl.STIGS.iSTIG.STIG_INFO.SI_DATA.Where(z => z.SID_NAME == "releaseinfo").FirstOrDefault();
            if (sdData != null)
            {
                title += ", " + sdData.SID_DATA;
            }
            foreach (VULN v in ckl.STIGS.iSTIG.VULN)
            {
                if (v.STIG_DATA.Count > 0)
                {
                    sdReference = v.STIG_DATA.Where(x => x.VULN_ATTRIBUTE == "STIGRef").FirstOrDefault();
                    if (sdReference != null)
                    {
                        sdReference.ATTRIBUTE_DATA = title;
                        continue;
                    }
                }
            }
            return ckl;
        }

        public static string RevertChecklistTypeToOriginal(string checklistType)
        {
            if (string.IsNullOrEmpty(checklistType)) return "";
            return checklistType.Replace("WIN 7", "Windows 7").Replace("WIN 8", "Windows 8")
                .Replace("WIN 10", "Windows 10").Replace("WIN 11", "Windows 11").Replace("WIN SVR", "Windows Server")
                .Replace("WIN 2008", "Windows 2008").Replace("ASD", "Application Security and Development").Replace("WIN 2012", "Windows 2012")
                .Replace("MSIE", "Microsoft Internet Explorer").Replace("REL", "Red Hat Enterprise Linux").Replace("MSSQL", "MS SQL Server")
                .Replace("SVR", "Server").Replace("WRK", "Workstation").Trim();
        }

        private static SI_DATA CreateSIDataRecord(string siDataName, string siDataValue)
        {
            SI_DATA siData = new SI_DATA();
            if (!string.IsNullOrEmpty(siDataName)) siData.SID_NAME = siDataName;
            else siData.SID_NAME = "";
            if (!string.IsNullOrEmpty(siDataValue)) siData.SID_DATA = siDataValue;
            else siData.SID_DATA = "";
            return siData;
        }

        private static STIG_DATA CreateStigDataRecord(string siDataAttribute, string siDataValue)
        {
            STIG_DATA siData = new STIG_DATA();
            if (!string.IsNullOrEmpty(siDataAttribute)) siData.VULN_ATTRIBUTE = siDataAttribute;
            else siData.VULN_ATTRIBUTE = "";
            if (!string.IsNullOrEmpty(siDataValue)) siData.ATTRIBUTE_DATA = siDataValue;
            else siData.ATTRIBUTE_DATA = "";
            return siData;
        }
        #endregion

        #region JSON Checklist V3
        public static V3Checklist ConvertSCCJSONChecklistToJSONChecklist(SCCV3Checklist sccChecklist)
        {
            V3Checklist convertedJSONChecklist = new V3Checklist();
            convertedJSONChecklist.active = sccChecklist.active;
            convertedJSONChecklist.has_path = sccChecklist.has_path;
            convertedJSONChecklist.id = sccChecklist.id;
            convertedJSONChecklist.mode = sccChecklist.mode;
            convertedJSONChecklist.target_data = sccChecklist.target_data;
            convertedJSONChecklist.title = sccChecklist.title.Trim();
            // stig
            Stig jsonSTIG;
            Rule jsonRule;
            foreach (SCCStig sccStig in sccChecklist.stigs)
            {
                // make a new one and copy it over
                jsonSTIG = new Stig();
                jsonSTIG.stig_name = sccStig.stig_name;
                jsonSTIG.display_name = sccStig.display_name;
                jsonSTIG.stig_id = sccStig.stig_id;
                jsonSTIG.release_info = sccStig.release_info;
                jsonSTIG.version = sccStig.version;
                jsonSTIG.uuid = sccStig.uuid;
                jsonSTIG.reference_identifier = sccStig.reference_identifier;
                jsonSTIG.size = sccStig.size;
                foreach (SCCRule sccRule in sccStig.rules)
                {
                    // make a new one and copy it over
                    jsonRule = new Rule();
                    jsonRule.uuid = sccRule.uuid;
                    jsonRule.stig_uuid = sccRule.stig_uuid;
                    jsonRule.group_id = sccRule.group_id;
                    jsonRule.group_id_src = sccRule.group_id_src;
                    jsonRule.rule_id = sccRule.rule_id;
                    jsonRule.rule_id_src = sccRule.rule_id_src;
                    jsonRule.weight = sccRule.weight;
                    jsonRule.classification = sccRule.classification;
                    jsonRule.severity = sccRule.severity;
                    jsonRule.rule_version = sccRule.rule_version;
                    jsonRule.group_title = sccRule.group_title;
                    jsonRule.rule_title = sccRule.rule_title;
                    jsonRule.fix_text = sccRule.fix_text;
                    jsonRule.false_positives = sccRule.false_positives;
                    jsonRule.false_negatives = sccRule.false_negatives;
                    jsonRule.discussion = sccRule.discussion;
                    jsonRule.check_content = sccRule.check_content;
                    jsonRule.documentable = sccRule.documentable;
                    jsonRule.mitigations = sccRule.mitigations;
                    jsonRule.potential_impacts = sccRule.potential_impacts;
                    jsonRule.third_party_tools = sccRule.third_party_tools;
                    jsonRule.mitigation_control = sccRule.mitigation_control;
                    jsonRule.responsibility = sccRule.responsibility;
                    jsonRule.security_override_guidance = sccRule.security_override_guidance;
                    jsonRule.ia_controls = sccRule.ia_controls;
                    jsonRule.check_content_ref = sccRule.check_content_ref;
                    jsonRule.legacy_ids = sccRule.legacy_ids;
                    jsonRule.ccis = sccRule.ccis;
                    if (sccRule.group_tree != null)
                        jsonRule.group_tree.Add(sccRule.group_tree);
                    else
                        jsonRule.group_tree.Add(new GroupTree());
                    jsonRule.status = sccRule.status;
                    jsonRule.overrides = sccRule.overrides;
                    jsonRule.comments = sccRule.comments;
                    jsonRule.finding_details = sccRule.finding_details;
                    jsonRule.reference_identifier = jsonSTIG.reference_identifier;
                    // add the Rule in here
                    jsonSTIG.rules.Add(jsonRule);
                }
                convertedJSONChecklist.stigs.Add(jsonSTIG);
            }
            return convertedJSONChecklist;
        }

        public static Artifact MakeArtifactRecordFromJSON(string rawChecklist)
        {
            V3Checklist myJSONChecklist = JsonConvert.DeserializeObject<V3Checklist>(rawChecklist);
            if (myJSONChecklist == null || myJSONChecklist.stigs == null && myJSONChecklist.stigs.Count == 0)
            {
                return new Artifact();
            }
            Artifact newArtifact = new Artifact();
            newArtifact.created = DateTime.Now;
            newArtifact.hostName = ""; // default

            // parse the checklist and get the data needed

            newArtifact.rawChecklist = GenerateChecklistStringFromXML(ChecklistJSONtoXML(rawChecklist));
            newArtifact.hostName = myJSONChecklist.target_data.host_name;

            // get the title and release which is a list of children of child nodes buried deeper
            if (myJSONChecklist.stigs != null && myJSONChecklist.stigs.Count > 0)
            {
                if (myJSONChecklist.stigs.First() != null && !string.IsNullOrEmpty(myJSONChecklist.stigs.First().display_name))
                    newArtifact.stigType = RecordGenerator.RevertChecklistTypeToOriginal(myJSONChecklist.stigs.First().stig_name.Trim());
                else
                    newArtifact.stigType = myJSONChecklist.title.Trim();
            }
            else
                newArtifact.stigType = myJSONChecklist.title.Trim();
            newArtifact.version = myJSONChecklist.stigs.First().version;
            newArtifact.stigRelease = myJSONChecklist.stigs.First().release_info;
            if (myJSONChecklist.target_data != null)
            {
                newArtifact.isWebDatabase = myJSONChecklist.target_data.is_web_database;
                if (!string.IsNullOrEmpty(myJSONChecklist.target_data.web_db_site))
                    newArtifact.webDatabaseSite = myJSONChecklist.target_data.web_db_site;
                else
                    newArtifact.webDatabaseSite = "";
                if (!string.IsNullOrEmpty(myJSONChecklist.target_data.web_db_instance))
                    newArtifact.webDatabaseInstance = myJSONChecklist.target_data.web_db_instance;
                else
                    newArtifact.webDatabaseInstance = "";
            }

            // shorten the names a bit
            if (newArtifact != null && !string.IsNullOrEmpty(newArtifact.stigType))
            {
                newArtifact.stigType = UpdateSTIGTypes(newArtifact.stigType);
            }
            if (newArtifact != null && !string.IsNullOrEmpty(newArtifact.stigRelease))
            {
                newArtifact.stigRelease = newArtifact.stigRelease.Replace("Release: ", "R").Replace("Benchmark Date:", "dated"); // i.e. R11, R2 for the release number
            }

            if (!string.IsNullOrWhiteSpace(newArtifact.CHECKLIST.ASSET.WEB_OR_DATABASE) && newArtifact.CHECKLIST.ASSET.WEB_OR_DATABASE.ToLower() == "true")
            {
                newArtifact.isWebDatabase = true;
                if (!string.IsNullOrWhiteSpace(newArtifact.CHECKLIST.ASSET.WEB_DB_SITE))
                    newArtifact.webDatabaseSite = newArtifact.CHECKLIST.ASSET.WEB_DB_SITE.Trim();
                if (!string.IsNullOrWhiteSpace(newArtifact.CHECKLIST.ASSET.WEB_DB_INSTANCE))
                    newArtifact.webDatabaseInstance = newArtifact.CHECKLIST.ASSET.WEB_DB_INSTANCE.Trim();
            }
            newArtifact.CHECKLIST = new CHECKLIST(); // clear it out
            myJSONChecklist = null;
            return newArtifact;
        }
        // JSON *.cklb to XML *.ckl Converstion
        public static CHECKLIST ChecklistJSONtoXML(string rawJSONChecklist)
        {
            CHECKLIST convertedChecklist = new CHECKLIST();
            V3Checklist cklJSON;
            SI_DATA siData;
            VULN vulnData = new VULN();

            if (!string.IsNullOrWhiteSpace(rawJSONChecklist))
            {
                cklJSON = JsonConvert.DeserializeObject<V3Checklist>(rawJSONChecklist);
                if (cklJSON != null && cklJSON.stigs != null && cklJSON.stigs.Count == 1 && cklJSON.target_data != null)
                { // we at least have something
                    // make the ASSET area
                    #region ASSET
                    string stigUUID = "";
                    if (!string.IsNullOrEmpty(cklJSON.target_data.role))
                        convertedChecklist.ASSET.ROLE = cklJSON.target_data.role;
                    else
                        convertedChecklist.ASSET.ROLE = "";
                    if (!string.IsNullOrEmpty(cklJSON.target_data.target_type))
                        convertedChecklist.ASSET.ASSET_TYPE = cklJSON.target_data.target_type;
                    else
                        convertedChecklist.ASSET.ASSET_TYPE = "";
                    if (!string.IsNullOrEmpty(cklJSON.target_data.classification))
                        convertedChecklist.ASSET.MARKING = cklJSON.target_data.classification;
                    else
                        convertedChecklist.ASSET.MARKING = "";
                    if (!string.IsNullOrEmpty(cklJSON.target_data.host_name))
                        convertedChecklist.ASSET.HOST_NAME = cklJSON.target_data.host_name;
                    else
                        convertedChecklist.ASSET.HOST_NAME = "";
                    if (!string.IsNullOrEmpty(cklJSON.target_data.ip_address))
                        convertedChecklist.ASSET.HOST_IP = cklJSON.target_data.ip_address;
                    else
                        convertedChecklist.ASSET.HOST_IP = "";
                    if (!string.IsNullOrEmpty(cklJSON.target_data.mac_address))
                        convertedChecklist.ASSET.HOST_MAC = cklJSON.target_data.mac_address;
                    else
                        convertedChecklist.ASSET.HOST_MAC = "";
                    if (!string.IsNullOrEmpty(cklJSON.target_data.fqdn))
                        convertedChecklist.ASSET.HOST_FQDN = cklJSON.target_data.fqdn;
                    else
                        convertedChecklist.ASSET.HOST_FQDN = "";
                    if (!string.IsNullOrEmpty(cklJSON.target_data.comments))
                        convertedChecklist.ASSET.TARGET_COMMENT = cklJSON.target_data.comments;
                    else
                        convertedChecklist.ASSET.TARGET_COMMENT = "";
                    if (!string.IsNullOrEmpty(cklJSON.target_data.technology_area))
                        convertedChecklist.ASSET.TECH_AREA = cklJSON.target_data.technology_area;
                    else
                        convertedChecklist.ASSET.TECH_AREA = "";
                    convertedChecklist.ASSET.TARGET_KEY = ""; // just make empty string
                    if (!cklJSON.target_data.is_web_database)
                        convertedChecklist.ASSET.WEB_OR_DATABASE = "false";
                    else
                        convertedChecklist.ASSET.WEB_OR_DATABASE = "true";
                    if (!string.IsNullOrEmpty(cklJSON.target_data.web_db_site))
                        convertedChecklist.ASSET.WEB_DB_SITE = cklJSON.target_data.web_db_site;
                    else
                        convertedChecklist.ASSET.WEB_DB_SITE = "";
                    if (!string.IsNullOrEmpty(cklJSON.target_data.web_db_instance))
                        convertedChecklist.ASSET.WEB_DB_INSTANCE = cklJSON.target_data.web_db_instance;
                    else
                        convertedChecklist.ASSET.WEB_DB_INSTANCE = "";
                    #endregion
                    #region STIG_INFO
                    // add version
                    if (cklJSON.stigs.First() != null && !string.IsNullOrEmpty(cklJSON.stigs.First().version))
                        siData = CreateSIDataRecord("version", cklJSON.stigs.First().version);
                    else
                        siData = CreateSIDataRecord("version", "");
                    convertedChecklist.STIGS.iSTIG.STIG_INFO.SI_DATA.Add(siData);
                    // add classification
                    if (!string.IsNullOrEmpty(cklJSON.target_data.classification))
                        siData = CreateSIDataRecord("classification", cklJSON.target_data.classification);
                    else
                        siData = CreateSIDataRecord("classification", "");
                    convertedChecklist.STIGS.iSTIG.STIG_INFO.SI_DATA.Add(siData);
                    // add customname
                    convertedChecklist.STIGS.iSTIG.STIG_INFO.SI_DATA.Add(CreateSIDataRecord("customname", ""));
                    // add stigid
                    siData = new SI_DATA();
                    siData.SID_NAME = "stigid";
                    if (cklJSON.stigs.First() != null && !string.IsNullOrEmpty(cklJSON.stigs.First().stig_id))
                        siData = CreateSIDataRecord("stigid", cklJSON.stigs.First().stig_id);
                    else
                        siData = CreateSIDataRecord("stigid", "");
                    convertedChecklist.STIGS.iSTIG.STIG_INFO.SI_DATA.Add(siData);
                    // add description
                    convertedChecklist.STIGS.iSTIG.STIG_INFO.SI_DATA.Add(CreateSIDataRecord("description", ""));
                    // add releaseinfo
                    if (cklJSON.stigs.First() != null && !string.IsNullOrEmpty(cklJSON.stigs.First().release_info))
                        siData = CreateSIDataRecord("releaseinfo", cklJSON.stigs.First().release_info);
                    else
                        siData = CreateSIDataRecord("releaseinfo", "");
                    convertedChecklist.STIGS.iSTIG.STIG_INFO.SI_DATA.Add(siData);
                    // add title
                    siData = new SI_DATA();
                    siData.SID_NAME = "title";
                    if (cklJSON.stigs.First() != null && !string.IsNullOrEmpty(cklJSON.stigs.First().stig_name))
                        siData = CreateSIDataRecord("title", cklJSON.stigs.First().stig_name);
                    else
                        siData = CreateSIDataRecord("title", "");
                    convertedChecklist.STIGS.iSTIG.STIG_INFO.SI_DATA.Add(siData);
                    // add uuid
                    if (cklJSON.stigs.First() != null && !string.IsNullOrEmpty(cklJSON.stigs.First().uuid)) {
                        siData = CreateSIDataRecord("uuid", cklJSON.stigs.First().uuid);
                        stigUUID = cklJSON.stigs.First().uuid;
                    }
                    else {
                        siData = CreateSIDataRecord("uuid", "");
                        stigUUID = "";
                    }
                    convertedChecklist.STIGS.iSTIG.STIG_INFO.SI_DATA.Add(siData);
                    // add notice
                    convertedChecklist.STIGS.iSTIG.STIG_INFO.SI_DATA.Add(CreateSIDataRecord("notice", "terms-of-use"));
                    // add source
                    convertedChecklist.STIGS.iSTIG.STIG_INFO.SI_DATA.Add(CreateSIDataRecord("source", "Unknown"));
                    #endregion
                    foreach (Rule stigRule in cklJSON.stigs.First().rules)
                    {
                        vulnData = new VULN();
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Vuln_Num", stigRule.group_id));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Severity", stigRule.severity));
                        if (stigRule.group_tree != null && stigRule.group_tree.Count > 0 &&
                            stigRule.group_tree.FirstOrDefault() != null && !string.IsNullOrEmpty(stigRule.group_tree.FirstOrDefault().title))
                            vulnData.STIG_DATA.Add(CreateStigDataRecord("Group_Title", stigRule.group_tree.First().title));
                        else
                            vulnData.STIG_DATA.Add(CreateStigDataRecord("Group_Title", ""));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Rule_ID", stigRule.rule_id));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Rule_Ver", stigRule.rule_version));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Rule_Title", stigRule.rule_title));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Vuln_Discuss", stigRule.discussion));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("IA_Controls", stigRule.ia_controls));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Check_Content", stigRule.check_content));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Fix_Text", stigRule.fix_text));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("False_Positives", stigRule.false_positives));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("False_Negatives", stigRule.false_negatives));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Documentable", stigRule.documentable));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Mitigations", stigRule.mitigations));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Potential_Impact", stigRule.potential_impacts));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Third_Party_Tools", stigRule.third_party_tools));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Mitigation_Control", stigRule.mitigation_control));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Responsibility", stigRule.responsibility));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Security_Override_Guidance", stigRule.security_override_guidance));
                        if (stigRule.check_content_ref != null && stigRule.check_content_ref.name != null)
                            vulnData.STIG_DATA.Add(CreateStigDataRecord("Check_Content_Ref", stigRule.check_content_ref.name));
                        else
                            vulnData.STIG_DATA.Add(CreateStigDataRecord("Check_Content_Ref", ""));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Weight", stigRule.weight));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("Class", stigRule.classification));
                        vulnData.STIG_DATA.Add(CreateStigDataRecord("STIG_UUID", stigUUID));
                        if (stigRule.legacy_ids != null && stigRule.legacy_ids.Count > 0)
                        {
                            foreach (string legacyId in stigRule.legacy_ids)
                            {
                                vulnData.STIG_DATA.Add(CreateStigDataRecord("LEGACY_ID", legacyId));
                            }
                        }
                        if (stigRule.ccis != null && stigRule.ccis.Count > 0)
                        {
                            foreach (string cciId in stigRule.ccis)
                            {
                                vulnData.STIG_DATA.Add(CreateStigDataRecord("CCI_REF", cciId));
                            }
                        }
                        vulnData.STATUS = ConvertJSONChecklistStatusToXMLStatus(stigRule.status);

                        if (!string.IsNullOrEmpty(stigRule.finding_details))
                            vulnData.FINDING_DETAILS = stigRule.finding_details;
                        else
                            vulnData.FINDING_DETAILS = "";

                        if (!string.IsNullOrEmpty(stigRule.comments))
                            vulnData.COMMENTS = stigRule.comments;
                        else
                            vulnData.COMMENTS = "";
                        if (stigRule.overrides != null && stigRule.overrides.severity != null && stigRule.overrides.severity.severity != null)
                        {
                            vulnData.SEVERITY_OVERRIDE = stigRule.overrides.severity.severity;
                            if (stigRule.overrides.severity.reason != null && !string.IsNullOrEmpty(stigRule.overrides.severity.reason))
                                vulnData.SEVERITY_JUSTIFICATION = stigRule.overrides.severity.reason;
                            else
                                vulnData.SEVERITY_JUSTIFICATION = "";
                        }
                        else
                        { // make empty
                            vulnData.SEVERITY_OVERRIDE = "";
                            vulnData.SEVERITY_JUSTIFICATION = "";
                        }

                        // add to the VULN listing for this checklist CKL
                        convertedChecklist.STIGS.iSTIG.VULN.Add(vulnData);
                    }
                }
            }
            // return the XML
            return convertedChecklist;
        }

        // exchange JSON checklist status to XML checklist status string
        private static string ConvertJSONChecklistStatusToXMLStatus(string jsonStatus)
        {
            if (string.IsNullOrEmpty(jsonStatus))
                return "Not_Reviewed";
            string trimmed = jsonStatus.Trim();
            if (trimmed == "notafinding" || trimmed == "not_a_finding" || trimmed == "naf" || trimmed == "not a finding")
                return "NotAFinding";
            if (trimmed == "open")
                return "Open";
            if (trimmed == "not_applicable" || trimmed == "notapplicable" || trimmed == "na" || trimmed == "n/a" || trimmed == "not applicable")
                return "Not_Applicable";
            return "Not_Reviewed";
        }
        #endregion JSON Checklist V3
    }
}