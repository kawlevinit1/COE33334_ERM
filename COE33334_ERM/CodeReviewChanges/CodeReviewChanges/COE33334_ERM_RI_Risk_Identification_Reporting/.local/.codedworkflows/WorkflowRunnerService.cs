using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using UiPath.CodedWorkflows;
using UiPath.CodedWorkflows.Interfaces;
using UiPath.Activities.Contracts;
using COE33334_ERM_RI_Risk_Identification_Reporting;

[assembly: WorkflowRunnerServiceAttribute(typeof(COE33334_ERM_RI_Risk_Identification_Reporting.WorkflowRunnerService))]
namespace COE33334_ERM_RI_Risk_Identification_Reporting
{
    public class WorkflowRunnerService
    {
        private readonly ICodedWorkflowServices _services;
        public WorkflowRunnerService(ICodedWorkflowServices services)
        {
            _services = services;
        }

        /// <summary>
        /// Invokes the Main.xaml
        /// </summary>
        public (string out_SurveyCreation, string out_SurveyApproved, string out_SurveySentCSuites, string out_ResponseCaptured, string out_ConsolidatedSurveyCreated, string out_ConsolidatedSurveyApproved) Main(string in_strTaskName, System.Collections.Generic.Dictionary<string, string> in_Config, string in_strRiskOwnerName)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Main.xaml", new Dictionary<string, object>{{"in_strTaskName", in_strTaskName}, {"in_Config", in_Config}, {"in_strRiskOwnerName", in_strRiskOwnerName}}, default, default, default, GetAssemblyName());
            return ((string)result["out_SurveyCreation"], (string)result["out_SurveyApproved"], (string)result["out_SurveySentCSuites"], (string)result["out_ResponseCaptured"], (string)result["out_ConsolidatedSurveyCreated"], (string)result["out_ConsolidatedSurveyApproved"]);
        }

        /// <summary>
        /// Invokes the Main.xaml
        /// </summary>
		/// <param name="isolated">Indicates whether to isolate executions (run them within a different process)</param>
        public (string out_SurveyCreation, string out_SurveyApproved, string out_SurveySentCSuites, string out_ResponseCaptured, string out_ConsolidatedSurveyCreated, string out_ConsolidatedSurveyApproved) Main(string in_strTaskName, System.Collections.Generic.Dictionary<string, string> in_Config, string in_strRiskOwnerName, System.Boolean isolated)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Main.xaml", new Dictionary<string, object>{{"in_strTaskName", in_strTaskName}, {"in_Config", in_Config}, {"in_strRiskOwnerName", in_strRiskOwnerName}}, default, isolated, default, GetAssemblyName());
            return ((string)result["out_SurveyCreation"], (string)result["out_SurveyApproved"], (string)result["out_SurveySentCSuites"], (string)result["out_ResponseCaptured"], (string)result["out_ConsolidatedSurveyCreated"], (string)result["out_ConsolidatedSurveyApproved"]);
        }

        /// <summary>
        /// Invokes the Structure/SME_Follow_Up.xaml
        /// </summary>
        public void SME_Follow_Up(System.Collections.Generic.Dictionary<string, string> in_Config, string in_taskName)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Structure\SME_Follow_Up.xaml", new Dictionary<string, object>{{"in_Config", in_Config}, {"in_taskName", in_taskName}}, default, default, default, GetAssemblyName());
        }

        /// <summary>
        /// Invokes the Structure/SME_Follow_Up.xaml
        /// </summary>
		/// <param name="isolated">Indicates whether to isolate executions (run them within a different process)</param>
        public void SME_Follow_Up(System.Collections.Generic.Dictionary<string, string> in_Config, string in_taskName, System.Boolean isolated)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Structure\SME_Follow_Up.xaml", new Dictionary<string, object>{{"in_Config", in_Config}, {"in_taskName", in_taskName}}, default, isolated, default, GetAssemblyName());
        }

        /// <summary>
        /// Invokes the Structure/SurveyReporting.xaml
        /// </summary>
        public void SurveyReporting(System.Collections.Generic.Dictionary<string, string> in_Config, string in_taskName, string in_strRiskOwnerName)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Structure\SurveyReporting.xaml", new Dictionary<string, object>{{"in_Config", in_Config}, {"in_taskName", in_taskName}, {"in_strRiskOwnerName", in_strRiskOwnerName}}, default, default, default, GetAssemblyName());
        }

        /// <summary>
        /// Invokes the Structure/SurveyReporting.xaml
        /// </summary>
		/// <param name="isolated">Indicates whether to isolate executions (run them within a different process)</param>
        public void SurveyReporting(System.Collections.Generic.Dictionary<string, string> in_Config, string in_taskName, string in_strRiskOwnerName, System.Boolean isolated)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Structure\SurveyReporting.xaml", new Dictionary<string, object>{{"in_Config", in_Config}, {"in_taskName", in_taskName}, {"in_strRiskOwnerName", in_strRiskOwnerName}}, default, isolated, default, GetAssemblyName());
        }

        /// <summary>
        /// Invokes the Structure/C_Suite_Follow_Up.xaml
        /// </summary>
        public void C_Suite_Follow_Up(System.Collections.Generic.Dictionary<string, string> in_Config)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Structure\C_Suite_Follow_Up.xaml", new Dictionary<string, object>{{"in_Config", in_Config}}, default, default, default, GetAssemblyName());
        }

        /// <summary>
        /// Invokes the Structure/C_Suite_Follow_Up.xaml
        /// </summary>
		/// <param name="isolated">Indicates whether to isolate executions (run them within a different process)</param>
        public void C_Suite_Follow_Up(System.Collections.Generic.Dictionary<string, string> in_Config, System.Boolean isolated)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Structure\C_Suite_Follow_Up.xaml", new Dictionary<string, object>{{"in_Config", in_Config}}, default, isolated, default, GetAssemblyName());
        }

        /// <summary>
        /// Invokes the Structure/SME_Follow_Up_Second.xaml
        /// </summary>
        public void SME_Follow_Up_Second(System.Collections.Generic.Dictionary<string, string> in_Config, string in_taskName)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Structure\SME_Follow_Up_Second.xaml", new Dictionary<string, object>{{"in_Config", in_Config}, {"in_taskName", in_taskName}}, default, default, default, GetAssemblyName());
        }

        /// <summary>
        /// Invokes the Structure/SME_Follow_Up_Second.xaml
        /// </summary>
		/// <param name="isolated">Indicates whether to isolate executions (run them within a different process)</param>
        public void SME_Follow_Up_Second(System.Collections.Generic.Dictionary<string, string> in_Config, string in_taskName, System.Boolean isolated)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Structure\SME_Follow_Up_Second.xaml", new Dictionary<string, object>{{"in_Config", in_Config}, {"in_taskName", in_taskName}}, default, isolated, default, GetAssemblyName());
        }

        /// <summary>
        /// Invokes the Structure/DataTableToHtmlText.xaml
        /// </summary>
        public string DataTableToHtmlText(System.Data.DataTable in_dt_InputDatatable)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Structure\DataTableToHtmlText.xaml", new Dictionary<string, object>{{"in_dt_InputDatatable", in_dt_InputDatatable}}, default, default, default, GetAssemblyName());
            return (string)result["out_strHtmlText"];
        }

        /// <summary>
        /// Invokes the Structure/DataTableToHtmlText.xaml
        /// </summary>
		/// <param name="isolated">Indicates whether to isolate executions (run them within a different process)</param>
        public string DataTableToHtmlText(System.Data.DataTable in_dt_InputDatatable, System.Boolean isolated)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Structure\DataTableToHtmlText.xaml", new Dictionary<string, object>{{"in_dt_InputDatatable", in_dt_InputDatatable}}, default, isolated, default, GetAssemblyName());
            return (string)result["out_strHtmlText"];
        }

        private string GetAssemblyName()
        {
            var assemblyProvider = _services.Container.Resolve<ILibraryAssemblyProvider>();
            return assemblyProvider.GetLibraryAssemblyName(GetType().Assembly);
        }
    }
}