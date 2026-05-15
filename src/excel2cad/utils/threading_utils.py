import pythoncom


class _ComMessageFilter:
    def HandleInComingCall(self, *args):
        return pythoncom.SERVERCALL_ISHANDLED

    def RetryRejectedCall(self, task_callee, tick_count, reject_type):
        if reject_type == pythoncom.SERVERCALL_RETRYLATER:
            return 200
        return -1

    def MessagePending(self, task_callee, tick_count, pending_type):
        return pythoncom.PENDINGMSG_WAITDEFPROCESS


def run_with_com(func, *args, **kwargs):
    pythoncom.CoInitialize()
    old_filter = None
    if hasattr(pythoncom, "CoRegisterMessageFilter"):
        old_filter = pythoncom.CoRegisterMessageFilter(_ComMessageFilter())
    try:
        return func(*args, **kwargs)
    finally:
        if hasattr(pythoncom, "CoRegisterMessageFilter"):
            pythoncom.CoRegisterMessageFilter(old_filter)
        pythoncom.CoUninitialize()
