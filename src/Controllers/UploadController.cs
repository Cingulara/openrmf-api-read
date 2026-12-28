// Copyright (c) Cingulara LLC 2025 and Tutela LLC 2025. All rights reserved.
// Licensed under the GNU GENERAL PUBLIC LICENSE Version 3, 29 June 2007 license. See LICENSE file in the project root for full license information.
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Mvc;
using System.IO;
using System.Text;
using Microsoft.AspNetCore.Http;
using System.Xml;
using Microsoft.Extensions.Options;
using Microsoft.Extensions.Logging;
using NATS.Client.Core;
using Microsoft.AspNetCore.Authorization;
using Newtonsoft.Json;

using openrmf_read_api.Data;
using openrmf_read_api.Models;
using openrmf_read_api.Classes;

namespace openrmf_read_api.Controllers
{
    [Route("/upload")]
    public class UploadController : Controller
    {
	    private readonly IArtifactRepository _artifactRepo;
	    private readonly ISystemGroupRepository _systemRepo;
      private readonly ILogger<UploadController> _logger;
      private readonly INatsClient _msgServer;

      public UploadController(IArtifactRepository artifactRepo, ILogger<UploadController> logger, IOptions<NATSServer> msgServer, ISystemGroupRepository systemRepo )
      {
          _logger = logger;
          _artifactRepo = artifactRepo;
          _systemRepo = systemRepo;
          _msgServer = msgServer.Value.connection;
      }

      /// <summary>
      /// POST Called from the OpenRMF UI (or external access) to create one or more checklist/artifact records within a system.
      /// </summary>
      /// <param name="checklistFiles">The CKL files to add into the system</param>
      /// <param name="systemGroupId">The system Id if adding to a current system</param>
      /// <param name="system">A new System title if creating a new system from checklists</param>
      /// <returns>
      /// HTTP Status showing they were created or that there is an error.
      /// </returns>
      /// <response code="200">Returns the newly updated item</response>
      /// <response code="400">If the item did not update correctly</response>
      /// <response code="404">If the ID passed in is not valid</response>
      [HttpPost]
      [Authorize(Roles = "Administrator,Editor,Assessor")]
      public async Task<IActionResult> UploadNewChecklist(List<IFormFile> checklistFiles, string systemGroupId, string system)
      {
        try {
          _logger.LogInformation("Calling UploadNewChecklist() with {0} checklists", checklistFiles.Count.ToString());
          if (checklistFiles.Count > 0) {

            // grab the user/system ID from the token if there which is *should* always be
            var claim = this.User.Claims.Where(x => x.Type == System.Security.Claims.ClaimTypes.NameIdentifier).FirstOrDefault();
            // make sure the SYSTEM GROUP is valid here and then add the files...
            SystemGroup sg;
            SystemGroup recordSystem = null;

            if (string.IsNullOrEmpty(systemGroupId)) {
              sg = new SystemGroup();
              sg.title = system;
              sg.created = DateTime.Now;
              if (claim != null && claim.Value != null) {
                sg.createdBy = Guid.Parse(claim.Value);
              }
              recordSystem = _systemRepo.AddSystemGroup(sg).GetAwaiter().GetResult();
            } else {
              sg = await _systemRepo.GetSystemGroup(systemGroupId);
              if (sg == null) {
                sg = new SystemGroup();
                sg.title = "None";
                sg.created = DateTime.Now;
                if (claim != null && claim.Value != null) {
                  sg.createdBy = Guid.Parse(claim.Value);
                }
              recordSystem = _systemRepo.AddSystemGroup(sg).GetAwaiter().GetResult();
              }
              else {
                sg.updatedOn = DateTime.Now;
                if (claim != null && claim.Value != null) {
                  sg.updatedBy = Guid.Parse(claim.Value);
                }
                var updated = _systemRepo.UpdateSystemGroup(systemGroupId, sg).GetAwaiter().GetResult();
              }
            }

            // result we send back
            UploadResult uploadResult = new UploadResult();
            bool updatedChecklist = false;
            List<BaselineScanResult> checklistRecords;
            string rawChecklist = string.Empty;
            // now go through the Checklists and set them up
            foreach(IFormFile file in checklistFiles) {
              try {
                  rawChecklist = string.Empty;
                  checklistRecords = new List<BaselineScanResult>();

                  if (file.FileName.ToLower().EndsWith(".xml")) {
                    // if an XML XCCDF SCAP scan file
                    _logger.LogInformation("UploadNewChecklist() parsing the SCAP Scan file for {0}.", file.FileName.ToLower());
                    using (var reader = new StreamReader(file.OpenReadStream()))
                    {
                      // read in the file
                      string xmlfile = reader.ReadToEnd();
                      // pull out the rule IDs and their results of pass or fail and the title/type of SCAP scan done
                      SCAPRuleResultSet results = SCAPScanResultLoader.LoadSCAPScan(xmlfile);
                      // get the rawChecklist data so we can move on
                      // generate a new checklist from a template based on the type and revision
                      checklistRecords = await SCAPScanResultLoader.GenerateChecklistData(results);
                    }
                  }
                  else if (file.FileName.ToLower().EndsWith(".ckl")) {
                    // if a CKL file
                    _logger.LogInformation("UploadNewChecklist() parsing the Checklist CKL file for {0}.", file.FileName.ToLower());
                    BaselineScanResult checklistFile = new BaselineScanResult();
                    using (var reader = new StreamReader(file.OpenReadStream()))
                    {
                        checklistFile.rawChecklist = reader.ReadToEnd();  
                    }
                    if (!string.IsNullOrEmpty(checklistFile.rawChecklist)) {
                      if (checklistFile.rawChecklist.Substring(0, 100).ToLower().IndexOf("evaluate-stig") > 0 || 
                            checklistFile.rawChecklist.Substring(0, 100).ToLower().IndexOf("evaluatestig") > 0) {
                            // sanitize this
                            checklistFile.rawChecklist = ChecklistLoader.UpdateChecklistVulnerabilityOrder(checklistFile.rawChecklist);
                            if (_logger.IsEnabled(LogLevel.Information)) 
                                _logger.LogInformation("Sanitizing Evaluate-STIG formatted Checklist " + file.FileName);
                        } 
                      checklistRecords = ChecklistLoader.LoadMultipleChecklistTypes(checklistFile.rawChecklist);
                    }
                  }
                  else if (file.FileName.ToLower().EndsWith(".cklb")) {
                    // if a CKL file
                    _logger.LogInformation("UploadNewChecklist() parsing the Checklist CKLB file for {0}.", file.FileName.ToLower());
                    BaselineScanResult checklistFile = new BaselineScanResult() { checklistType = ChecklistType.JSON };
                    using (var reader = new StreamReader(file.OpenReadStream()))
                            {
                                checklistFile.rawChecklist = reader.ReadToEnd();
                            }
                            if (!string.IsNullOrEmpty(checklistFile.rawChecklist)) {
                                V3Checklist uploadedV3Checklist = new V3Checklist();
                                try
                                {
                                    // any Evaluate-STIG cklb or ones we have saved out as cklb by default
                                    uploadedV3Checklist = JsonConvert.DeserializeObject<V3Checklist>(checklistFile.rawChecklist);
                                }
                                catch (Exception ex)
                                    {
                                    if (_logger.IsEnabled(LogLevel.Information))
                                        _logger.LogInformation("UploadChecklist({0}) converting the SCC formatted Checklist CKLB file {1} to generic JSON format. {2}", systemGroupId, file.FileName.ToLower(), ex.Message);
                                    // does not have the group_tree list, has a single record. So parse with that. Right now, that is the DISA SCC CKLB generated.
                                    SCCV3Checklist uploadedSCCJSONChecklist = JsonConvert.DeserializeObject<SCCV3Checklist>(checklistFile.rawChecklist);
                                    // now convert to our JSON Checklist and move on
                                    uploadedV3Checklist = RecordGenerator.ConvertSCCJSONChecklistToJSONChecklist(uploadedSCCJSONChecklist);
                                }                                
                                if (_logger.IsEnabled(LogLevel.Information))
                                    _logger.LogInformation("Adding Checklist {0} to the list to create a checklist in the system packages {1}", file.FileName, sg.title);
                                checklistRecords = ChecklistLoader.LoadMultipleV3Checklists(uploadedV3Checklist);
                                uploadedV3Checklist = null;
                            }
                  }
                  else {
                    // log this is a bad file
                    return BadRequest();
                  }

                  // cycle through all the data in the upload whether SCAP, CKL, or combined CKL
                  Artifact newArtifact = null;
                  Artifact oldArtifact = null; 
                  foreach (BaselineScanResult checklistRecord in checklistRecords) {
                      if (string.IsNullOrEmpty(checklistRecord.rawChecklist)) {
                        uploadResult.failed++;
                        uploadResult.failedUploads.Add(file.FileName);
                        continue; // it won't work
                      }

                      // clean up any odd data that can mess us up moving around, via JS, and such
                      _logger.LogInformation("UploadNewChecklist() sanitizing the checklist for {0}.", file.FileName.ToLower());
                      rawChecklist = RecordGenerator.SanitizeData(checklistRecord.rawChecklist);

                      // create the new record for saving into the DB
                      newArtifact = null;
                      oldArtifact = null; 
                      updatedChecklist = false;

                      // create the Artifact record for saving into the DB if not JSON, otherwise use the XML as is
                      if (checklistRecord.checklistType != ChecklistType.JSON) {
                          rawChecklist = RecordGenerator.CleanData(rawChecklist);
                          if (_logger.IsEnabled(LogLevel.Information))
                              _logger.LogInformation("UploadChecklist({0}) making a checklist record for the XML checklist {1}.", systemGroupId, file.FileName.ToLower());
                          // parse XML into a record format
                          newArtifact = RecordGenerator.MakeArtifactRecord(rawChecklist);
                      }
                      else if (checklistRecord.checklistType == ChecklistType.JSON) {
                          if (_logger.IsEnabled(LogLevel.Information))
                              _logger.LogInformation("UploadChecklist({0}) making a checklist record for the JSON checklist {1}.", systemGroupId, file.FileName.ToLower());
                          // parse JSON into a record format
                          newArtifact = RecordGenerator.MakeArtifactRecordFromJSON(rawChecklist);
                      }
                      else {
                          if (_logger.IsEnabled(LogLevel.Error))
                              _logger.LogError("UploadChecklist({0}) invalid format a checklist record for the checklist {1}.", systemGroupId, file.FileName.ToLower());
                          // get next
                          continue;
                      }

                      // add the system record ID to the Artifact to know how to query it
                      _logger.LogInformation("UploadNewChecklist() setting the title of the checklist {0}.", file.FileName.ToLower());
                      if (recordSystem != null) {
                        newArtifact.systemGroupId = recordSystem.InternalId.ToString();
                        // store the title for ease of use
                        newArtifact.systemTitle = recordSystem.title;
                      }
                      else {
                        newArtifact.systemGroupId = sg.InternalId.ToString();
                        // store the title for ease of use
                        newArtifact.systemTitle = sg.title;
                      }
                      
                      // if there is a hostname, see if this is an UPDATE or a new one based on the checklist type for this system
                      if (!string.IsNullOrEmpty(newArtifact.hostName) && newArtifact.hostName.ToLower() != "unknown") {
                        // we got this far, so it is a valid checklist. Let's see if it is an update or a new one that we uploaded
                        // v1.12 adds in the web or database 3 fields for uniqueness
                        oldArtifact = await _artifactRepo.GetArtifactBySystemHostnameAndTypeWithWebDatabase(newArtifact.systemGroupId, newArtifact.hostName, newArtifact.stigType, newArtifact.isWebDatabase, newArtifact.webDatabaseSite, newArtifact.webDatabaseInstance);
                        if (oldArtifact != null && oldArtifact.createdBy != Guid.Empty) {
                          _logger.LogInformation("UploadNewChecklist({0}) this is an update, not a new checklist", newArtifact.systemGroupId);
                          // this is an update of an older one, keep the createdBy intact
                          newArtifact.createdBy = oldArtifact.createdBy;
                          newArtifact.InternalId = oldArtifact.InternalId; // copy the ID over
                          // keep it a part of the same system group
                          oldArtifact.updatedBy = Guid.Parse(claim.Value);
                          oldArtifact.updatedOn = DateTime.Now;
                          updatedChecklist = true;
                        } else {
                          newArtifact.createdBy = Guid.Parse(claim.Value);
                          newArtifact.created = DateTime.Now;
                        }
                        //oldArtifact = null;
                      }

                      if (claim != null) { // get the value
                        _logger.LogInformation("UploadNewChecklist() setting the created by ID of the checklist {0}.", file.FileName.ToLower());
                        newArtifact.createdBy = Guid.Parse(claim.Value);
                        if (sg.createdBy == Guid.Empty)
                          sg.createdBy = Guid.Parse(claim.Value);
                        else 
                          sg.updatedBy = Guid.Parse(claim.Value);
                      }

                      // save the artifact record and checklist to the database
                      Artifact record = new Artifact();
                      if (!updatedChecklist || oldArtifact == null) {
                        _logger.LogInformation("UploadNewChecklist() saving the new checklist {0} to the database", file.FileName.ToLower());
                        record  = await _artifactRepo.AddArtifact(newArtifact);
                      }
                      else {
                        _logger.LogInformation("UploadNewChecklist() saving the updated checklist {0} to the database", file.FileName.ToLower());
                        // we need to update in place and copy the VULN information over
                        // we also only copy the Status and Finding Details if an XML SCAP XCCDF file; otherwise we copy all the fields
                        // then we call update in place
                        // get the checklist data loaded correctly
                        oldArtifact.CHECKLIST = ChecklistLoader.LoadChecklist(oldArtifact.rawChecklist);
                        newArtifact.CHECKLIST = ChecklistLoader.LoadChecklist(newArtifact.rawChecklist);
                        VULN oldVulnerability;
                        string vulnid = "";
                        foreach (VULN v in newArtifact.CHECKLIST.STIGS.iSTIG.VULN) {
                            vulnid = v.STIG_DATA.Where(z => z.VULN_ATTRIBUTE == "Vuln_Num").FirstOrDefault().ATTRIBUTE_DATA;
                            // if the vulnerability number/id matches, and 
                            //  1) it is either Open or Not a Finding from a SCAP; OR 
                            //  2) a checklist file finding from an uploaded CKL
                            if (oldArtifact.CHECKLIST.STIGS.iSTIG.VULN.Where(y => y.STIG_DATA.Where(z => z.VULN_ATTRIBUTE == "Vuln_Num").FirstOrDefault()
                              .ATTRIBUTE_DATA  == vulnid).FirstOrDefault() != null && 
                              (!file.FileName.ToLower().EndsWith(".xml") || v.STATUS.ToLower() == "notafinding" || v.STATUS.ToLower() == "open")) { 

                                // find the vulnerability
                                oldVulnerability = oldArtifact.CHECKLIST.STIGS.iSTIG.VULN.Where(y => y.STIG_DATA.Where(z => z.VULN_ATTRIBUTE == "Vuln_Num").FirstOrDefault().ATTRIBUTE_DATA == vulnid).FirstOrDefault();
                                if (v.STATUS.ToLower() == "notafinding")
                                    oldVulnerability.STATUS = "NotAFinding";
                                else if (v.STATUS.ToLower() == "open")
                                    oldVulnerability.STATUS = "Open";
                                else if (v.STATUS.ToLower() == "not_applicable")
                                    oldVulnerability.STATUS = "Not_Applicable";
                                else if (v.STATUS.ToLower() == "not_reviewed")
                                    oldVulnerability.STATUS = "Not_Reviewed";

                                if (!string.IsNullOrEmpty(v.FINDING_DETAILS)) oldVulnerability.FINDING_DETAILS = v.FINDING_DETAILS;
                                else oldVulnerability.FINDING_DETAILS = "";
                                if (!file.FileName.ToLower().EndsWith(".xml")) {
                                    if (!string.IsNullOrEmpty(v.COMMENTS)) oldVulnerability.COMMENTS = v.COMMENTS;
                                    else oldVulnerability.COMMENTS = "";
                                    if (!string.IsNullOrEmpty(v.SEVERITY_OVERRIDE)) oldVulnerability.SEVERITY_OVERRIDE = v.SEVERITY_OVERRIDE;
                                    else oldVulnerability.SEVERITY_OVERRIDE = "";
                                    if (!string.IsNullOrEmpty(v.SEVERITY_JUSTIFICATION)) oldVulnerability.SEVERITY_JUSTIFICATION = v.SEVERITY_JUSTIFICATION;
                                    else oldVulnerability.SEVERITY_JUSTIFICATION = "";
                                }
                            }
                            // cycle to the next one
                        }

                        // format the XML string
                        string newChecklistString = "";
                        System.Xml.Serialization.XmlSerializer xmlSerializer = new System.Xml.Serialization.XmlSerializer(oldArtifact.CHECKLIST.GetType());
                        using(StringWriter textWriter = new StringWriter())                
                        {
                            xmlSerializer.Serialize(textWriter, oldArtifact.CHECKLIST);
                            newChecklistString = textWriter.ToString();
                        }
                        // strip out all the extra formatting crap and clean up the XML to be as simple as possible
                        System.Xml.Linq.XDocument xDoc = System.Xml.Linq.XDocument.Parse(newChecklistString, System.Xml.Linq.LoadOptions.None);
                        // save the new serialized checklist record to the database
                        oldArtifact.rawChecklist = xDoc.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
                        // clear out the data we do not need now before saving this updated record
                        oldArtifact.CHECKLIST = new CHECKLIST();
                        // save the update                      
                        await _artifactRepo.UpdateArtifact(oldArtifact.InternalId.ToString(), oldArtifact);
                      }

                      _logger.LogInformation("UploadNewChecklist() saved the checklist {0} to the database.", file.FileName.ToLower());

                      // add to the number of successful uploads
                      uploadResult.successful++;

                      // publish to the openrmf save message the artifactId we can use
                      if (!updatedChecklist) {
                        _logger.LogInformation("UploadNewChecklist() publish a message on a new checklist {0} for the scoring of it.", file.FileName.ToLower());
                        await _msgServer.PublishAsync("openrmf.checklist.save.new", Encoding.UTF8.GetBytes(record.InternalId.ToString()));
                        // publish to update the system checklist count
                        _logger.LogInformation("UploadNewChecklist() publish a message on a new checklist {0} for updating the count of checklists in the system.", file.FileName.ToLower());
                        await _msgServer.PublishAsync("openrmf.system.count.add", Encoding.UTF8.GetBytes(record.systemGroupId));
                        await _msgServer.PingAsync();

                        // publish an audit event
                        _logger.LogInformation("UploadNewChecklist() publish an audit message on a new checklist {0}.", file.FileName.ToLower());
                        Audit newAudit = GenerateAuditMessage(claim, "add checklist");
                        newAudit.message = string.Format("UploadNewChecklist() uploaded a new checklist {0} {1} in system group ({2}) {3}.", file.FileName.ToLower(),record.title, sg.InternalId.ToString(), sg.title);
                        newAudit.url = "POST /";
                        await _msgServer.PublishAsync("openrmf.audit.upload", Encoding.UTF8.GetBytes(Compression.CompressString(JsonConvert.SerializeObject(newAudit))));
                        await _msgServer.PingAsync();
                      } else { // send a different message, this is an update
                        _logger.LogInformation("UploadNewChecklist({0}) publishing the updated checklist for scoring", oldArtifact.InternalId.ToString());
                        await _msgServer.PublishAsync("openrmf.checklist.save.update", Encoding.UTF8.GetBytes(oldArtifact.InternalId.ToString()));
                        await _msgServer.PingAsync();
                        _logger.LogInformation("Called UploadNewChecklist() with an updated checklist {0} successfully", oldArtifact.InternalId.ToString());
                        
                        // publish an audit event
                        _logger.LogInformation("UploadNewChecklist() publish an audit message on an updated checklist {0}.", file.FileName.ToLower());
                        Audit newAudit = GenerateAuditMessage(claim, "update checklist");
                        newAudit.message = string.Format("UploadNewChecklist() updated checklist {0} {1} with file {2} in system group ({3}) {4}.", oldArtifact.InternalId.ToString(), oldArtifact.title, file.FileName.ToLower(), sg.InternalId.ToString(), sg.title);
                        newAudit.url = "POST /";
                        await _msgServer.PublishAsync("openrmf.audit.upload", Encoding.UTF8.GetBytes(Compression.CompressString(JsonConvert.SerializeObject(newAudit))));
                        await _msgServer.PingAsync();
                      }
                  } // for each baseline SCAP to checklist, each checklist ckl, or each checklist in a combined CKL file
              }
              catch (Exception ex) {
                // add to the list of failed uploads
                uploadResult.failed++;
                uploadResult.failedUploads.Add(file.FileName);
                // log it
                _logger.LogError(ex, "UploadNewChecklist() error on checklist file not parsing right: {0}.", file.FileName.ToLower());
                // see if there are any left
              }
            }
            _logger.LogInformation("Called UploadNewChecklist() with {0} checklists successfully", checklistFiles.Count.ToString());
            return Ok(uploadResult);
          }
          else {              
            _logger.LogWarning("Called UploadNewChecklist() with NO checklists!");
            return BadRequest();
          }
        }
        catch (Exception ex) {
            _logger.LogError(ex, "Error uploading checklist file");
            return BadRequest();
        }
      }
    
      /// <summary>
      /// POST Called from the OpenRMF UI to create a new checklist in a system package from a template page.
      /// </summary>
      /// <param name="systemGroupId">The system Id if adding to a current system</param>
      /// <param name="templateId">The template Id to use</param>
      /// <returns>
      /// HTTP Status showing it was created or that there is an error.
      /// </returns>
      /// <response code="200">Returns the newly updated item</response>
      /// <response code="400">If the item did not create correctly</response>
      /// <response code="404">If the ID passed in is not valid</response>
      [HttpPost("{systemGroupId}/template/{templateId}")]
      [Authorize(Roles = "Administrator,Editor,Assessor")]
      public async Task<IActionResult> CreateNewChecklist(string systemGroupId, string templateId)
      {
          try {
              // grab the user/system ID from the token if there which is *should* always be
              var claim = this.User.Claims.Where(x => x.Type == System.Security.Claims.ClaimTypes.NameIdentifier).FirstOrDefault();
              // make sure the SYSTEM GROUP is valid here and then add the checklist
              SystemGroup sg = await _systemRepo.GetSystemGroup(systemGroupId);
              if (sg == null) {
                  _logger.LogWarning("CreateNewChecklist() passed an invalid systemGroupId {0}.", systemGroupId);
                  return NotFound();
              }

              // go get this as a template ID and if not valid, return NotFound() as well
              string rawChecklist =  await NATSClient.GetArtifactByTemplateTitle(templateId);
              if (string.IsNullOrEmpty(rawChecklist)) {
                  _logger.LogWarning("CreateNewChecklist() passed an invalid templateId {0}.", templateId);
                  return NotFound();
              }
              rawChecklist = RecordGenerator.SanitizeData(rawChecklist);

              // create the new record for saving into the DB
              Artifact newArtifact = RecordGenerator.MakeArtifactRecord(rawChecklist);
              // add the system record ID to the Artifact to know how to query it
              _logger.LogInformation("CreateNewChecklist() setting the title of the checklist {0}.", newArtifact.title);
              newArtifact.systemGroupId = sg.InternalId.ToString();
              // store the title for ease of use
              newArtifact.systemTitle = sg.title;
              newArtifact.created = DateTime.Now;

              if (claim != null) { // get the value
                  _logger.LogInformation("CreateNewChecklist() setting the created by ID of the checklist {0}.", newArtifact.title);
                  newArtifact.createdBy = Guid.Parse(claim.Value);
                  sg.updatedBy = Guid.Parse(claim.Value);
              }

              // save the artifact record and checklist to the database
              _logger.LogInformation("CreateNewChecklist() saving the new checklist {0} to the database", newArtifact.title);
              Artifact record  = await _artifactRepo.AddArtifact(newArtifact);
              _logger.LogInformation("CreateNewChecklist() saved the checklist {0} to the database.", newArtifact.title);

              sg.updatedOn = DateTime.Now;
              var updated = _systemRepo.UpdateSystemGroup(systemGroupId, sg).GetAwaiter().GetResult();

              // publish to the openrmf save message the artifactId we can use
              if (record != null)
              _logger.LogInformation("CreateNewChecklist() publish a message on a new checklist {0} for the scoring of it.", record.title);
              await _msgServer.PublishAsync("openrmf.checklist.save.new", Encoding.UTF8.GetBytes(record.InternalId.ToString()));
              // publish to update the system checklist count
              _logger.LogInformation("CreateNewChecklist() publish a message on a new checklist {0} for updating the count of checklists in the system.", newArtifact.title);
              await _msgServer.PublishAsync("openrmf.system.count.add", Encoding.UTF8.GetBytes(record.systemGroupId));
              await _msgServer.PingAsync();

              // publish an audit event
              _logger.LogInformation("CreateNewChecklist() publish an audit message on a new checklist {0}.", newArtifact.title);
              Audit newAudit = GenerateAuditMessage(claim, "add checklist");
              newAudit.message = string.Format("CreateNewChecklist() created a new checklist {0} in system group ({1}) {2}.", record.title, sg.InternalId.ToString(), sg.title);
              newAudit.url = string.Format("POST /{0}/template/{1}", systemGroupId, templateId);
              await _msgServer.PublishAsync("openrmf.audit.upload", Encoding.UTF8.GetBytes(Compression.CompressString(JsonConvert.SerializeObject(newAudit))));
              await _msgServer.PingAsync();

              _logger.LogInformation("Called CreateNewChecklist() for checklist {0} successfully", newArtifact.title);
              return Ok();

          }
          catch (Exception ex) {
              _logger.LogError(ex, "Error creating checklist from template");
              return BadRequest();
          }
      }

      private Audit GenerateAuditMessage(System.Security.Claims.Claim claim, string action) {
        Audit audit = new Audit();
        audit.program = "Upload API";
        audit.created = DateTime.Now;
        audit.action = action;
        if (claim != null) {
          audit.userid = claim.Value;
          var fullname = claim.Subject.Claims.Where(x => x.Type == "name").FirstOrDefault();
          if (fullname != null) 
            audit.fullname = fullname.Value;
          var username = claim.Subject.Claims.Where(x => x.Type == "preferred_username").FirstOrDefault();
          if (username != null) 
            audit.username = username.Value;
          var useremail = claim.Subject.Claims.Where(x => x.Type.Contains("emailaddress")).FirstOrDefault();
          if (useremail != null) 
            audit.email = useremail.Value;
        }
        return audit;
      }
    }
}
