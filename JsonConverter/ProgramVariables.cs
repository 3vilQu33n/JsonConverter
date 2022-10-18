namespace JsonConverter
{
    public struct ExcelVariables
        {
            public struct Sites
            {
                public const string worksheetName = "Sites";
                public const string name = "name";
                public const string addressLine = "addressLine";
                public const string postalCode = "postalCode";
                public const string city = "city";
                public const string country = "country";
                public const string latitude = "latitude";
                public const string longitude = "longitude";
                public const string siteType = "siteType";
                public const string subpage = "subpage";
            }
            
            public struct Devices
            {
                public const string worksheetName = "Devices";
                public const string adapter = "adapter";
                public const string name = "name";
                public const string alias = "alias";
                public const string description = "description";
                public const string site = "site";
                public const string areaPath = "areaPath";
                public const string orgUnitPath = "orgUnitPath";
                public const string visible = "visible";
                public const string active = "active";
                public const string deviceType = "deviceType";
                public const string manufacturer = "manufacturer";
                public const string model = "model";
                public const string hwVersion = "hwVersion";
                public const string swVersion = "swVersion";
                public const string configuration = "configuration";
                public const string userName = "userName";
                public const string roleNames = "roleNames";
                public const string overwriteEventPriorityValue = "overwriteEventPriorityValue";
                public const string suppressionMode = "suppressionMode";
                public const string suppressAlarm = "suppressAlarm";
                public const string suppressionStartDate = "suppressionStartDate";
                public const string suppressionEndDate = "suppressionEndDate";
                public const string entityName = "entityName";
                public const string measureGroup = "measureGroup";
                public const string measureType = "measureType";
            }
            
            public struct OrgUnits
            {
                public const string worksheetName = "OrgUnits";
                public const string path = "path";
                public const string alias = "alias";
                public const string page = "page";
            }

            public struct UserAssignments
            {
                public const string worksheetName = "UserAssignments";
                public const string entityName = "entityName";
                public const string entityType = "entityType";
                public const string userName = "userName";
                public const string roleNames = "roleNames";
                public const string rolePackageName = "rolePackageName";
            }
            
            public struct MeasureAggregations
            {
                public const string worksheetName = "MeasureAggregations";
                public const string entityName = "entityName";
                public const string entityType = "entityType";
                public const string measureGroup = "measureGroup";
                public const string measureType = "measureType";
            }

            public struct Areas
            {
                public const string worksheetName = "Areas";
                public const string siteName = "siteName";
                public const string path = "path";
                public const string page = "page";
            }
            
            public struct Adapters
            {
                public const string name = "name";
                public const string configuration = "configuration";
                public const string enabled = "enabled";
                public const string adapterType = "adapterType";
                public const string timeZone = "timeZone";
                public const string traceTravel = "traceTravel";
                public const string serverName = "serverName";
                public const string ownerName = "ownerName";
            }
        }
}