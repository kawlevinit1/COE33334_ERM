using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using UiPath.CodedWorkflows;
using UiPath.CodedWorkflows.Interfaces;
using UiPath.Activities.Contracts;
using COE33334_ERM_RI_Read_Individual_Responses;

[assembly: WorkflowRunnerServiceAttribute(typeof(COE33334_ERM_RI_Read_Individual_Responses.WorkflowRunnerService))]
namespace COE33334_ERM_RI_Read_Individual_Responses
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
        public (System.Data.DataTable out_DanielDines, System.Data.DataTable out_AshimGupta, System.Data.DataTable out_BradBrubaker, System.Data.DataTable out_MichaelAtalla, System.Data.DataTable out_RaghuMalpani, System.Data.DataTable out_GrahamSheldon, System.Data.DataTable out_HiteshRamani, System.Data.DataTable out_BrandonDeer, System.Data.DataTable out_AgiGaraba, System.Data.DataTable out_ScottRoberts, System.Data.DataTable out_MihaiFaur, System.Data.DataTable out_MarkGibbs, System.Data.DataTable out_BenFietchner, System.Data.DataTable out_PreviousYearSurvey, System.Data.DataTable out_ConsolidatedComments) Main()
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Main.xaml", new Dictionary<string, object>{}, default, default, default, GetAssemblyName());
            return ((System.Data.DataTable)result["out_DanielDines"], (System.Data.DataTable)result["out_AshimGupta"], (System.Data.DataTable)result["out_BradBrubaker"], (System.Data.DataTable)result["out_MichaelAtalla"], (System.Data.DataTable)result["out_RaghuMalpani"], (System.Data.DataTable)result["out_GrahamSheldon"], (System.Data.DataTable)result["out_HiteshRamani"], (System.Data.DataTable)result["out_BrandonDeer"], (System.Data.DataTable)result["out_AgiGaraba"], (System.Data.DataTable)result["out_ScottRoberts"], (System.Data.DataTable)result["out_MihaiFaur"], (System.Data.DataTable)result["out_MarkGibbs"], (System.Data.DataTable)result["out_BenFietchner"], (System.Data.DataTable)result["out_PreviousYearSurvey"], (System.Data.DataTable)result["out_ConsolidatedComments"]);
        }

        /// <summary>
        /// Invokes the Main.xaml
        /// </summary>
		/// <param name="isolated">Indicates whether to isolate executions (run them within a different process)</param>
        public (System.Data.DataTable out_DanielDines, System.Data.DataTable out_AshimGupta, System.Data.DataTable out_BradBrubaker, System.Data.DataTable out_MichaelAtalla, System.Data.DataTable out_RaghuMalpani, System.Data.DataTable out_GrahamSheldon, System.Data.DataTable out_HiteshRamani, System.Data.DataTable out_BrandonDeer, System.Data.DataTable out_AgiGaraba, System.Data.DataTable out_ScottRoberts, System.Data.DataTable out_MihaiFaur, System.Data.DataTable out_MarkGibbs, System.Data.DataTable out_BenFietchner, System.Data.DataTable out_PreviousYearSurvey, System.Data.DataTable out_ConsolidatedComments) Main(System.Boolean isolated)
        {
            var result = _services.WorkflowInvocationService.RunWorkflow(@"Main.xaml", new Dictionary<string, object>{}, default, isolated, default, GetAssemblyName());
            return ((System.Data.DataTable)result["out_DanielDines"], (System.Data.DataTable)result["out_AshimGupta"], (System.Data.DataTable)result["out_BradBrubaker"], (System.Data.DataTable)result["out_MichaelAtalla"], (System.Data.DataTable)result["out_RaghuMalpani"], (System.Data.DataTable)result["out_GrahamSheldon"], (System.Data.DataTable)result["out_HiteshRamani"], (System.Data.DataTable)result["out_BrandonDeer"], (System.Data.DataTable)result["out_AgiGaraba"], (System.Data.DataTable)result["out_ScottRoberts"], (System.Data.DataTable)result["out_MihaiFaur"], (System.Data.DataTable)result["out_MarkGibbs"], (System.Data.DataTable)result["out_BenFietchner"], (System.Data.DataTable)result["out_PreviousYearSurvey"], (System.Data.DataTable)result["out_ConsolidatedComments"]);
        }

        private string GetAssemblyName()
        {
            var assemblyProvider = _services.Container.Resolve<ILibraryAssemblyProvider>();
            return assemblyProvider.GetLibraryAssemblyName(GetType().Assembly);
        }
    }
}