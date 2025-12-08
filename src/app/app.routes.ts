import { Routes } from '@angular/router';
import { HomePage } from './views/home-page/home-page'; 
import { ConvertingPage } from './views/converting-page/converting-page';

export const routes: Routes = [
    {path: '', component: HomePage},
    {
        path: 'convert',
        component: ConvertingPage
    }
];
