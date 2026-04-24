const formatCurrency = (val) => {
  return new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' }).format(val);
};

console.log("val=1000:", formatCurrency(1000));
console.log("val=0:", formatCurrency(0));
console.log("val=null:", formatCurrency(null));
console.log("val=undefined:", formatCurrency(undefined));
console.log("val=NaN:", formatCurrency(NaN));
