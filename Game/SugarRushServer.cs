

namespace MathSim23.Game
{
    public class SugarRushServer : TumblingClusterServer
    {
        protected SugarRushServerDI dep;
        public SugarRushServer(SugarRushServerDI dep) : base(dep)
        {
            this.dep = dep;
        }
    }
}
