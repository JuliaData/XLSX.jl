
#
# aqua.jl - package-level checks with Aqua.jl: method ambiguities, unbound type
# parameters, undefined exports, stale or uncapped dependencies, type piracy, and
# tasks left running when the package is loaded. All together take about 15 seconds.
#

using Aqua: Aqua

@testset "Aqua" begin
    Aqua.test_all(XLSX; undocumented_names=true)
end
