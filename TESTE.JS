Ext.define('App.view.sistema.97505838000179_e2_adm_compras_retencao_de_iss', { 
    extend: 'Use.relatorio.view.PanelFiltro',
    alias: 'widget.rel-97505838000179_e2_adm_compras_retencao_de_iss', 
    
    initComponent: function () { 
        var me = this; 
        
        me.items = [
            {
                xtype: 'use-filtro-periodo',
                reference: 'dataEntrada',
                periodoValue: 'all',
                width: 475
            }
        ]; 
        
        me.callParent();
    },

    getFiltrosExtras: function() {
        var me = this,
            dataEntrada = me.down('[reference=dataEntrada]').getValues(),
            dataEntradaIni = Ext.Date.format(dataEntrada.beginDate, "d/m/Y"),
            dataEntradaFin = Ext.Date.format(dataEntrada.endDate, "d/m/Y"),
            paramArray = [];

        paramArray.push(
            {
                Nome: 'data_inicial',
                Valor: dataEntradaIni
            },
            {
                Nome: 'data_final',
                Valor: dataEntradaFin
            }
        );

        return paramArray;
    }
});




Ext.define('App.view.sistema.97505838000179_e2_adm_compras_relatorio_em_homologacao__retencao_de_in', { 
    extend: 'Use.relatorio.view.PanelFiltro',
    alias: 'widget.rel-97505838000179_e2_adm_compras_relatorio_em_homologacao__retencao_de_in', 
    

    initComponent: function () { 
        var me = this; 
        
        me.items = [
            {
                xtype: 'use-filtro-periodo',
                reference: 'dataEntrada',
                periodoValue: 'all',
                width: 475
            }
        ]; 
        
        me.callParent();
    },

    getFiltrosExtras: function() {
        var me = this,
            dataEntrada = me.down('[reference=dataEntrada]').getValues(),
            dataEntradaIni = Ext.Date.format(dataEntrada.beginDate, "d/m/Y"),
            dataEntradaFin = Ext.Date.format(dataEntrada.endDate, "d/m/Y"),
            paramArray = [];

        paramArray.push(
            {
                Nome: 'data_inicial',
                Valor: dataEntradaIni
            },
            {
                Nome: 'data_final',
                Valor: dataEntradaFin
            }
        );

        return paramArray;
    }
});