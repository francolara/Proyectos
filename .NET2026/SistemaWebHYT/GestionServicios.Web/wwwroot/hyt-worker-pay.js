// Firma: FRANCO LARA | Create date: 09/12/2026 | Habilita el sueldo total mensual según el tipo de trabajador.
const kind = document.getElementById('workers-kind-1');
const totalSalaryField = document.getElementById('worker-total-salary-field');
const totalSalary = document.getElementById('worker-total-salary');

function syncTotalSalary() {
    const onPayroll = kind.value === 'PLANILLA';
    totalSalaryField.hidden = !onPayroll;
    totalSalary.disabled = !onPayroll;
}

kind.addEventListener('change', syncTotalSalary);
syncTotalSalary();
