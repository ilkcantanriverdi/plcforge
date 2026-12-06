using System;
using System.Collections.Concurrent;
using System.Threading;

namespace TiaWincc {
// One long-lived STA owns all TIA objects from attachment through disposal.
public sealed class StaWorker {
 readonly BlockingCollection<Action> queue=new BlockingCollection<Action>();
 readonly Thread thread;
 public int ThreadId {get;private set;}
 public StaWorker(){var ready=new ManualResetEvent(false);thread=new Thread(()=>{ThreadId=Thread.CurrentThread.ManagedThreadId;ready.Set();foreach(var action in queue.GetConsumingEnumerable())action();});thread.IsBackground=true;thread.Name="TIA V21 Openness STA";thread.SetApartmentState(ApartmentState.STA);thread.Start();ready.WaitOne();ready.Dispose();}
 public void Post(Action action){queue.Add(action);}
 public void VerifyAccess(){if(Thread.CurrentThread.ManagedThreadId!=ThreadId)throw new InvalidOperationException("Openness erişimi yalnızca kendisine ait STA iş parçacığında yapılabilir.");}
 public void Complete(){queue.CompleteAdding();}
}
}
