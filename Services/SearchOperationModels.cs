using System;
using System.Collections.Generic;
using XlPilot.Models;

namespace XlPilot.Services
{
    internal enum SearchExecutionPhase
    {
        Started,
        Batch,
        Completed,
        Canceled,
        Failed
    }

    internal enum SearchActivationSource
    {
        Mouse,
        KeyboardNavigation,
        Programmatic
    }

    internal enum SearchActivationStatus
    {
        Applied,
        Skipped,
        Failed
    }

    internal sealed class SearchActivationRequest
    {
        public SearchActivationRequest(int activationId, SearchActivationSource source)
        {
            ActivationId = activationId;
            Source = source;
        }

        public int ActivationId { get; }

        public SearchActivationSource Source { get; }

        public bool AllowsCoalescing => Source == SearchActivationSource.KeyboardNavigation;
    }

    internal sealed class SearchActivationCompletion
    {
        public SearchActivationCompletion(
            int activationId,
            SearchActivationSource source,
            SearchActivationStatus status,
            Exception error = null)
        {
            ActivationId = activationId;
            Source = source;
            Status = status;
            Error = error;
        }

        public int ActivationId { get; }

        public SearchActivationSource Source { get; }

        public SearchActivationStatus Status { get; }

        public Exception Error { get; }
    }

    internal sealed class SearchExecutionUpdate
    {
        public SearchExecutionUpdate(
            int requestId,
            SearchExecutionPhase phase,
            IReadOnlyList<SearchResultItem> resultsBatch,
            int totalResults,
            string statusText,
            Exception error = null)
        {
            RequestId = requestId;
            Phase = phase;
            ResultsBatch = resultsBatch ?? Array.Empty<SearchResultItem>();
            TotalResults = totalResults;
            StatusText = statusText ?? string.Empty;
            Error = error;
        }

        public int RequestId { get; }

        public SearchExecutionPhase Phase { get; }

        public IReadOnlyList<SearchResultItem> ResultsBatch { get; }

        public int TotalResults { get; }

        public string StatusText { get; }

        public Exception Error { get; }
    }

    internal enum ReplaceAllExecutionPhase
    {
        Started,
        Progress,
        Completed,
        Failed
    }

    internal sealed class ReplaceAllExecutionUpdate
    {
        public ReplaceAllExecutionUpdate(
            ReplaceAllExecutionPhase phase,
            int updatedCellCount,
            string statusText,
            Exception error = null)
        {
            Phase = phase;
            UpdatedCellCount = updatedCellCount;
            StatusText = statusText ?? string.Empty;
            Error = error;
        }

        public ReplaceAllExecutionPhase Phase { get; }

        public int UpdatedCellCount { get; }

        public string StatusText { get; }

        public Exception Error { get; }
    }
}
