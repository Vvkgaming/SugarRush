using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace MathSim23.Game
{
    public class SugarRushServerLogs : RandomLogManager
    {
        protected SugarRushServerDI dep;
        public SugarRushServerLogs(SugarRushServerDI dep) : base(dep)
        {
            this.dep = dep;
        }
    }
}
