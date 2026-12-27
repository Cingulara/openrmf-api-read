using System;
using System.Collections.Generic;
using System.Xml.Serialization;

namespace openrmf_read_api.Models
{
    // example to use it: V3Checklist myDeserializedClass = JsonConvert.DeserializeObject<V3Checklist>(myJsonResponse);
    public class V3Checklist
    {
        public V3Checklist() {
            stigs = new List<Stig>();
            target_data = new TargetData();
            active = true;
        }

        public string title { get; set; }
        public string id { get; set; }
        public List<Stig> stigs { get; set; }
        public bool active { get; set; }
        public int mode { get; set; }
        public bool has_path { get; set; }
        public TargetData target_data { get; set; }
    }

    public class CheckContentRef
    {
        public string href { get; set; }
        public string name { get; set; }
    }

    public class GroupTree
    {
        public string id { get; set; }
        public string title { get; set; }
        public string description { get; set; }
    }

    public class Overrides
    {
        public Overrides() {
        }

        public Severity severity { get; set; }
    }

    public class Rule
    {
        public Rule() {
            check_content_ref = new CheckContentRef();
            legacy_ids = new List<string>();
            ccis = new List<string>();
            group_tree = new List<GroupTree>();
            group_id_src = "";
            group_id = "";
            classification = "Unclassified";
            documentable = "false";
        }
        public string group_id_src { get; set; }
        public List<GroupTree> group_tree { get; set; }
        public string group_id { get; set; }
        public string severity { get; set; }
        public string group_title { get; set; }
        public string rule_id_src { get; set; }
        public string rule_id { get; set; }
        public string rule_version { get; set; }
        public string rule_title { get; set; }
        public string fix_text { get; set; }
        public string weight { get; set; }
        public string check_content { get; set; }
        public CheckContentRef check_content_ref { get; set; }
        public string classification { get; set; }
        public string discussion { get; set; }
        public string false_positives { get; set; }
        public string false_negatives { get; set; }
        public string documentable { get; set; }
        public string security_override_guidance { get; set; }
        public string potential_impacts { get; set; }
        public string third_party_tools { get; set; }
        public string ia_controls { get; set; }
        public string responsibility { get; set; }
        public string mitigations { get; set; }
        public string mitigation_control { get; set; }
        public List<string> legacy_ids { get; set; }
        public List<string> ccis { get; set; }
        public string reference_identifier { get; set; }
        public string uuid { get; set; }
        public string stig_uuid { get; set; }
        public string status { get; set; }
        public Overrides overrides { get; set; }
        public string comments { get; set; }
        public string finding_details { get; set; }
    }

    public class Severity
    {

        public string severity { get; set; }
        public string reason { get; set; }
    }

    public class Stig
    {
        public Stig() {
            rules = new List<Rule>();
            reference_identifier = "";
        }

        public string stig_name { get; set; }
        public string display_name { get; set; }
        public string stig_id { get; set; }
        public string release_info { get; set; }
        public string version { get; set; }
        public string uuid { get; set; }
        public string reference_identifier { get; set; }
        public int size { get; set; }
        public List<Rule> rules { get; set; }
    }

    public class TargetData
    {
        public string target_type { get; set; }
        public string host_name { get; set; }
        public string ip_address { get; set; }
        public string mac_address { get; set; }
        public string fqdn { get; set; }
        public string comments { get; set; }
        public string role { get; set; }
        public bool is_web_database { get; set; }
        public string technology_area { get; set; }
        public string web_db_site { get; set; }
        public string web_db_instance { get; set; }
        public string classification { get; set; }
    }
}
