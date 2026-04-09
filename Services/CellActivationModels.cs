using System;

namespace XlPilot.Services
{
    internal sealed class CellActivationCompletion
    {
        public CellActivationCompletion(bool isSuccess, Exception error = null)
        {
            IsSuccess = isSuccess;
            Error = error;
        }

        public bool IsSuccess { get; }

        public Exception Error { get; }
    }
}
