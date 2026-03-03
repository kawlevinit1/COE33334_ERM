using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using UiPath.CodedWorkflows;
using UiPath.CodedWorkflows.Interfaces;
using UiPath.Activities.Contracts;
using COE33334_ERM_WorkdayDB;

[assembly: WorkflowRunnerServiceAttribute(typeof(COE33334_ERM_WorkdayDB.WorkflowRunnerService))]
namespace COE33334_ERM_WorkdayDB
{
    public class WorkflowRunnerService
    {
        private readonly ICodedWorkflowServices _services;
        public WorkflowRunnerService(ICodedWorkflowServices services)
        {
            _services = services;
        }

        /// <summary>
        /// Invokes the COE33334_ERM_RS_SMEUpdationRecord/Main.xaml
        /// </summary>
		/// <param name="isolated">Indicates whether to isolate executions (run them within a different process)</param>
        public void COE33334_ERM_RS_SMEUpdationRecord_Main(System.Boolean isolated)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"COE33334_ERM_RS_SMEUpdationRecord\Main.xaml", new Dictionary<string, object> { }, default, isolated, default, GetAssemblyName());
        }

        /// <summary>
        /// Invokes the COE33334_ERM_RS_SMEUpdationRecord/Main.xaml
        /// </summary>
        public void COE33334_ERM_RS_SMEUpdationRecord_Main()
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"COE33334_ERM_RS_SMEUpdationRecord\Main.xaml", new Dictionary<string, object> { }, default, default, default, GetAssemblyName());
        }

        /// <summary>
        /// Invokes the Main.xaml
        /// </summary>
		/// <param name="isolated">Indicates whether to isolate executions (run them within a different process)</param>
        public void Main(System.Boolean isolated)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Main.xaml", new Dictionary<string, object> { }, default, isolated, default, GetAssemblyName());
        }

        /// <summary>
        /// Invokes the Main.xaml
        /// </summary>
        public void Main()
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Main.xaml", new Dictionary<string, object> { }, default, default, default, GetAssemblyName());
        }

        /// <summary>
        /// Invokes the SystemExceptionCatch.xaml
        /// </summary>
		/// <param name="isolated">Indicates whether to isolate executions (run them within a different process)</param>
        public int SystemExceptionCatch(System.Collections.Generic.Dictionary<string, string> in_Config, string in_ExceptionSource, string in_ExceptionMessage, int maxRetries, int io_NumberofRetries, System.Boolean isolated)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"SystemExceptionCatch.xaml", new Dictionary<string, object> { { "in_Config", in_Config }, { "in_ExceptionSource", in_ExceptionSource }, { "in_ExceptionMessage", in_ExceptionMessage }, { "maxRetries", maxRetries }, { "io_NumberofRetries", io_NumberofRetries } }, default, isolated, default, GetAssemblyName());
            return (int)result["io_NumberofRetries"];
        }

        /// <summary>
        /// Invokes the SystemExceptionCatch.xaml
        /// </summary>
        public int SystemExceptionCatch(System.Collections.Generic.Dictionary<string, string> in_Config, string in_ExceptionSource, string in_ExceptionMessage, int maxRetries, int io_NumberofRetries)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"SystemExceptionCatch.xaml", new Dictionary<string, object> { { "in_Config", in_Config }, { "in_ExceptionSource", in_ExceptionSource }, { "in_ExceptionMessage", in_ExceptionMessage }, { "maxRetries", maxRetries }, { "io_NumberofRetries", io_NumberofRetries } }, default, default, default, GetAssemblyName());
            return (int)result["io_NumberofRetries"];
        }

        private string GetAssemblyName()
        {
            var assemblyProvider = _services.Container.Resolve<ILibraryAssemblyProvider>();
            return assemblyProvider.GetLibraryAssemblyName(GetType().Assembly);
        }
    }
}